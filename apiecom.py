from __future__ import annotations

import time
import gspread
import pandas as pd
from dataclasses import dataclass
from google.oauth2.service_account import Credentials
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC


LOGIN_URL = "https://app.apiecomm.com.br/Portal/login.php"
HUB_URL = "https://app.apiecomm.com.br/Portal/Portal.php/HUB-Produtos"

# ====== PREENCHA ======
EMAIL = "SEU_EMAIL_AQUI"
SENHA = "SUA_SENHA_AQUI"

SKU = "1003"  # exemplo
CATEGORIA_TEXTO = "Ferramentas > Ferramentas Manuais > Corte e Desbaste > Escovas de Arame > Escova de Aco"

# Acesso à planilha do Google Sheets
scope = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

creds = Credentials.from_service_account_file("credenciais.json", scopes=scope)
client = gspread.authorize(creds)

spreadsheet = client.open_by_key("1XRbe6K59fWY6s7FC-DarJkZkYMnMvH0JRFBEgnePYBU")
worksheet = spreadsheet.worksheet("ML ES")

dados = worksheet.get_all_records()
df = pd.DataFrame(dados)

@dataclass
class HubSelectors:
    login_email: tuple = (By.ID, "loginEmail")
    login_password: tuple = (By.ID, "loginSenha")
    login_button: tuple = (By.XPATH, "//button[@type='submit' and contains(., 'Entrar')]")

    buscar_produto: tuple = (By.ID, "buscarProduto")
    btn_buscar: tuple = (By.XPATH, "//button[contains(@onclick, \"fBuscarProduto('busca')\")]")

    # Tabela: abre o produto clicando no link do SKU
    def sku_link(self, sku: str) -> tuple:
        return (By.XPATH, f"//table//a[normalize-space()='{sku}']")

    # Campo Categoria Global (readonly) + botão editar
    cat_global_input: tuple = (By.ID, "prodDescGlobalCat")
    cat_global_edit_btn: tuple = (By.XPATH, "//button[contains(@onclick,'alterarCat(0)')]")

    # Aba Canais de venda
    tab_marketplaces: tuple = (By.XPATH, "//a[@href='#marketplaces' and contains(., 'Canais de venda')]")

    # Botões de editar categoria de marketplaces específicos
    mp_649_edit_btn: tuple = (By.XPATH, "//button[contains(@onclick,'alterarCat(649, 0, 0)')]")
    mp_650_edit_btn: tuple = (By.XPATH, "//button[contains(@onclick,'alterarCat(650, 0, 0)')]")

    # Salvar
    btn_salvar: tuple = (By.XPATH, "//button[contains(@onclick,'salveProduct()') and contains(., 'Salvar')]")

    # Aba Atributos (depois)
    tab_atributos: tuple = (By.XPATH, "//a[@href='#atributos' and contains(., 'Atributos')]")


def make_driver(headless: bool = False) -> webdriver.Chrome:
    opts = Options()
    if headless:
        opts.add_argument("--headless=new")
    opts.add_argument("--start-maximized")
    opts.add_argument("--disable-notifications")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    driver = webdriver.Chrome(options=opts)
    return driver


def w(driver, timeout=20):
    return WebDriverWait(driver, timeout)


def safe_click(driver, locator, timeout=20):
    el = w(driver, timeout).until(EC.element_to_be_clickable(locator))
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
    el.click()
    return el


def safe_type(driver, locator, text: str, timeout=20, clear=True, press_enter=False):
    el = w(driver, timeout).until(EC.visibility_of_element_located(locator))
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
    if clear:
        el.clear()
        # alguns inputs não limpam bem
        el.send_keys(Keys.CONTROL, "a")
        el.send_keys(Keys.DELETE)
    el.send_keys(text)
    if press_enter:
        el.send_keys(Keys.ENTER)
    return el


def login(driver, sel: HubSelectors):
    driver.get(LOGIN_URL)
    safe_type(driver, sel.login_email, EMAIL)
    safe_type(driver, sel.login_password, SENHA)
    safe_click(driver, sel.login_button)

    # espera entrar no portal (qualquer elemento característico do pós-login)
    w(driver, 25).until(lambda d: "Portal.php" in d.current_url)


def go_to_hub(driver):
    driver.get(HUB_URL)
    w(driver, 25).until(EC.visibility_of_element_located((By.ID, "buscarProduto")))


def search_and_open_product(driver, sel: HubSelectors, sku: str):
    safe_type(driver, sel.buscar_produto, sku, press_enter=False)
    safe_click(driver, sel.btn_buscar)

    # espera o link do sku aparecer e clica
    safe_click(driver, sel.sku_link(sku), timeout=25)

    # agora estamos na página do produto (URL com /HUB-Produtos/<id>)
    w(driver, 25).until(lambda d: "/HUB-Produtos/" in d.current_url)


# ====== ESSA PARTE DEPENDE DO MODAL (alterarCat) ======
def pick_category_in_modal(driver, category_text: str):
    modal = (By.CSS_SELECTOR, ".modal.show, .modal.in")
    w(driver, 25).until(EC.visibility_of_element_located(modal))
    input_search = (By.CSS_SELECTOR, ".modal.show input[type='text'], .modal.in input[type='text']")
    safe_type(driver, input_search, category_text, timeout=10, clear=True)
    time.sleep(0.6)  # às vezes a busca é ajax

    # selecione o primeiro resultado (ajuste!)
    first_result = (By.CSS_SELECTOR, ".modal.show .list-group-item, .modal.in .list-group-item")
    safe_click(driver, first_result, timeout=10)

    # confirmar (ajuste!)
    btn_ok = (By.XPATH, "//div[contains(@class,'modal') and (contains(@class,'show') or contains(@class,'in'))]//button[contains(.,'OK') or contains(.,'Selecionar') or contains(.,'Salvar')]")
    safe_click(driver, btn_ok, timeout=10)

    # espera modal sumir
    w(driver, 15).until(EC.invisibility_of_element_located(modal))


def set_global_category(driver, sel: HubSelectors, category_text: str):
    safe_click(driver, sel.cat_global_edit_btn, timeout=15)
    pick_category_in_modal(driver, category_text)

    # opcional: validar que o campo readonly foi preenchido (se ele exibir o texto)
    # pode ser que ele preencha um texto "bonito" diferente do seu category_text.
    w(driver, 20).until(lambda d: d.find_element(*sel.cat_global_input).get_attribute("value").strip() != "")


def set_marketplaces_category(driver, sel: HubSelectors, category_text: str):
    safe_click(driver, sel.tab_marketplaces, timeout=15)
    time.sleep(0.5)

    # marketplace 649
    safe_click(driver, sel.mp_649_edit_btn, timeout=15)
    pick_category_in_modal(driver, category_text)

    # marketplace 650
    safe_click(driver, sel.mp_650_edit_btn, timeout=15)
    pick_category_in_modal(driver, category_text)


def save_and_refresh(driver, sel: HubSelectors):
    safe_click(driver, sel.btn_salvar, timeout=20)

    # aqui pode ter toast/alert — se existir, dá pra esperar um “salvo”
    # como você pediu “dar F5”, fazemos refresh.
    time.sleep(1.5)
    driver.refresh()

    # garante que voltou
    w(driver, 25).until(lambda d: "/HUB-Produtos/" in d.current_url)


def main():
    sel = HubSelectors()
    driver = make_driver(headless=False)

    try:
        login(driver, sel)
        go_to_hub(driver)
        search_and_open_product(driver, sel, SKU)

        set_global_category(driver, sel, CATEGORIA_TEXTO)
        set_marketplaces_category(driver, sel, CATEGORIA_TEXTO)
        save_and_refresh(driver, sel)

        print("✅ Categoria aplicada (global + marketplaces) e produto salvo + refresh.")
        # Próximo passo: aba atributos (depois)
        # safe_click(driver, sel.tab_atributos)

        input("Enter para fechar...")
    finally:
        driver.quit()


if __name__ == "__main__":
    main()
