from __future__ import annotations

import argparse
import json
import os
import time
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

import mysql.connector
from mysql.connector import Error as MySQLError

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC


LOGIN_URL = "https://app.apiecomm.com.br/Portal/login.php"
HUB_LIST_URL = "https://app.apiecomm.com.br/Portal/Portal.php/HUB-Produtos"


# -------------------------
# MySQL helpers
# -------------------------
@dataclass
class MySQLCfg:
    host: str
    user: str
    password: str
    database: str = "BancoDeProdutos"
    port: int = 3306


def mysql_connect(cfg: MySQLCfg):
    return mysql.connector.connect(
        host=cfg.host,
        user=cfg.user,
        password=cfg.password,
        database=cfg.database,
        port=cfg.port,
        autocommit=True,
    )


def upsert_product(
    conn,
    sku: str,
    *,
    category_global: str,
    source: str,
    source_url: str,
    title: Optional[str] = None,
    brand: Optional[str] = None,
    gtin: Optional[str] = None,
    family: Optional[str] = None,
    description: Optional[str] = None,
) -> int:
    """
    Garante que existe em `produtos` e retorna produto_id.
    Pela tua DDL: UNIQUE KEY uk_sku (sku)
    """
    sql = """
    INSERT INTO produtos (sku, gtin, brand, title, description, family, category_global, source, source_url)
    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
    ON DUPLICATE KEY UPDATE
        gtin = COALESCE(VALUES(gtin), gtin),
        brand = COALESCE(VALUES(brand), brand),
        title = COALESCE(VALUES(title), title),
        description = COALESCE(VALUES(description), description),
        family = COALESCE(VALUES(family), family),
        category_global = VALUES(category_global),
        source = VALUES(source),
        source_url = VALUES(source_url),
        updated_at = CURRENT_TIMESTAMP
    """
    cur = conn.cursor()
    cur.execute(
        sql,
        (sku, gtin, brand, title, description, family, category_global, source, source_url),
    )

    cur.execute("SELECT id FROM produtos WHERE sku=%s LIMIT 1", (sku,))
    row = cur.fetchone()
    if not row:
        raise RuntimeError("Falha ao obter produto_id após upsert.")
    return int(row[0])


def save_snapshot(conn, produto_id: int, marketplace: str, raw_html: str):
    sql = """
    INSERT INTO hub_snapshot (produto_id, marketplace, raw_html)
    VALUES (%s, %s, %s)
    """
    cur = conn.cursor()
    cur.execute(sql, (produto_id, marketplace, raw_html))


def replace_attributes(
    conn,
    produto_id: int,
    marketplace: str,
    attrs: List[Dict[str, str]],
    *,
    filled_by: str = "scraper",
    confidence: float = 1.0,
):
    """
    Remove os atributos antigos daquele produto/marketplace e insere os novos.
    """
    cur = conn.cursor()
    cur.execute(
        "DELETE FROM atributos_produto WHERE produto_id=%s AND marketplace=%s",
        (produto_id, marketplace),
    )

    sql = """
    INSERT INTO atributos_produto
      (produto_id, marketplace, attribute_key, attribute_value, attribute_type, filled_by, confidence)
    VALUES
      (%s, %s, %s, %s, %s, %s, %s)
    """
    data = []
    for a in attrs:
        data.append(
            (
                produto_id,
                marketplace,
                a.get("key", "")[:150],
                (a.get("value", "") or "")[:500],
                (a.get("type", "text") or "text")[:50],
                filled_by,
                confidence,
            )
        )
    if data:
        cur.executemany(sql, data)


# -------------------------
# Selenium helpers
# -------------------------
def make_driver(headless: bool = False) -> webdriver.Chrome:
    opts = Options()
    if headless:
        opts.add_argument("--headless=new")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--window-size=1400,900")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--lang=pt-BR")
    return webdriver.Chrome(options=opts)


def wait_click(driver, by, value, timeout=20):
    return WebDriverWait(driver, timeout).until(EC.element_to_be_clickable((by, value)))


def wait_present(driver, by, value, timeout=20):
    return WebDriverWait(driver, timeout).until(EC.presence_of_element_located((by, value)))


def safe_text(el) -> str:
    try:
        return (el.text or "").strip()
    except Exception:
        return ""


def scroll_to_bottom_until_stable(driver, max_rounds: int = 40, sleep_sec: float = 0.35):
    """
    Como você disse: scroll é da página (window).
    Isso força carregar conteúdo lazy na aba atributos.
    """
    last_h = 0
    same_count = 0
    for _ in range(max_rounds):
        h = driver.execute_script("return document.body.scrollHeight;")
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(sleep_sec)

        h2 = driver.execute_script("return document.body.scrollHeight;")
        if h2 == last_h:
            same_count += 1
        else:
            same_count = 0
        last_h = h2

        # 2 leituras seguidas iguais -> estabilizou
        if same_count >= 2:
            break

    # volta pro topo (opcional, mas ajuda a não “bugar” tooltip)
    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(0.1)


# -------------------------
# Hub logic
# -------------------------
def login(driver, email: str, senha: str):
    driver.get(LOGIN_URL)

    email_in = wait_present(driver, By.ID, "loginEmail", 25)
    pass_in = wait_present(driver, By.ID, "loginSenha", 25)

    email_in.clear()
    email_in.send_keys(email)
    pass_in.clear()
    pass_in.send_keys(senha)

    # botão "Entrar"
    btn = wait_click(driver, By.CSS_SELECTOR, "button[type='submit'].btn.btn-primary", 25)
    btn.click()

    # pós-login: espera um elemento típico do portal (ou a URL do hub)
    WebDriverWait(driver, 30).until(lambda d: "Portal.php" in d.current_url)


def goto_hub_list(driver):
    driver.get(HUB_LIST_URL)
    wait_present(driver, By.ID, "buscarProduto", 25)


def search_sku(driver, sku: str):
    box = wait_present(driver, By.ID, "buscarProduto", 25)
    box.clear()
    box.send_keys(sku)
    box.send_keys(Keys.ENTER)
    time.sleep(1.0)  # o hub costuma atualizar via JS


def open_product_from_results(driver, sku: str) -> bool:
    """
    Tenta achar um link na listagem que contenha exatamente o SKU (coluna 1003 etc).
    Retorna True se abriu.
    """
    # normalmente o SKU aparece num <a> dentro da tabela
    links = driver.find_elements(By.CSS_SELECTOR, "table a")
    sku_norm = sku.strip()

    for a in links:
        txt = safe_text(a)
        if txt == sku_norm:
            try:
                a.click()
                WebDriverWait(driver, 20).until(lambda d: "/HUB-Produtos/" in d.current_url)
                return True
            except Exception:
                pass

    # fallback: tenta achar qualquer href /HUB-Produtos/<id> na linha que contenha o sku
    rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
    for r in rows:
        if sku_norm in safe_text(r):
            try:
                a = r.find_element(By.CSS_SELECTOR, "a[href*='/Portal/Portal.php/HUB-Produtos/']")
                a.click()
                WebDriverWait(driver, 20).until(lambda d: "/HUB-Produtos/" in d.current_url)
                return True
            except Exception:
                continue

    return False


def get_categoria_global(driver) -> str:
    """
    Na página do produto:
    <input id="prodDescGlobalCat" readonly ... value="...">
    """
    try:
        el = wait_present(driver, By.ID, "prodDescGlobalCat", 15)
        v = (el.get_attribute("value") or "").strip()
        return v
    except Exception:
        return ""


def open_tab_atributos(driver):
    """
    Clica na aba atributos pelo href="#atributos" (como no teu HTML).
    """
    try:
        tab = wait_click(driver, By.CSS_SELECTOR, 'a[href="#atributos"]', 15)
        tab.click()
    except Exception:
        # fallback: procura por texto "Atributos"
        tabs = driver.find_elements(By.CSS_SELECTOR, 'a[data-toggle="tab"]')
        for t in tabs:
            if "atribut" in safe_text(t).lower():
                t.click()
                break

    # espera o container da aba aparecer
    time.sleep(0.6)


def collect_attributes_from_current_page(driver) -> List[Dict[str, str]]:
    """
    Varre inputs/selects/textarea dentro da aba atributos.
    Captura:
      - key: name ou id (fallback)
      - type: text/number/boolean/enum
      - value: value / selected option
    Também tenta achar label “próximo” (mas guarda dentro da key como fallback).
    """
    attrs: List[Dict[str, str]] = []

    # o painel da aba costuma ter id="atributos" (div.tab-pane)
    # se não achar, varre o DOM todo (último recurso).
    containers = driver.find_elements(By.CSS_SELECTOR, "#atributos")
    root = containers[0] if containers else None

    def scope_find(css: str):
        if root:
            return root.find_elements(By.CSS_SELECTOR, css)
        return driver.find_elements(By.CSS_SELECTOR, css)

    # inputs / selects / textareas
    fields = []
    fields.extend(scope_find("input"))
    fields.extend(scope_find("select"))
    fields.extend(scope_find("textarea"))

    seen = set()

    for el in fields:
        try:
            tag = el.tag_name.lower()
            el_type = (el.get_attribute("type") or "").lower()
            name = (el.get_attribute("name") or "").strip()
            _id = (el.get_attribute("id") or "").strip()

            key = name or _id
            if not key:
                # fallback: algo único por xpath parcial
                key = el.get_attribute("outerHTML")[:80].strip()
            key = key.strip()
            if not key:
                continue

            # evita duplicar
            uniq = (tag, el_type, key)
            if uniq in seen:
                continue
            seen.add(uniq)

            # tenta label pelo "for=id"
            label_txt = ""
            if _id:
                labs = driver.find_elements(By.CSS_SELECTOR, f'label[for="{_id}"]')
                if labs:
                    label_txt = safe_text(labs[0])

            # fallback label: sobe até .form-group e pega <label>
            if not label_txt:
                try:
                    grp = el.find_element(By.XPATH, "./ancestor::*[contains(@class,'form-group')][1]")
                    labs2 = grp.find_elements(By.CSS_SELECTOR, "label")
                    if labs2:
                        label_txt = safe_text(labs2[0])
                except Exception:
                    pass

            # value
            value = ""
            atype = "text"

            if tag == "select":
                atype = "enum"
                try:
                    opt = el.find_element(By.CSS_SELECTOR, "option:checked")
                    value = (opt.get_attribute("value") or "").strip() or safe_text(opt)
                except Exception:
                    value = (el.get_attribute("value") or "").strip()

            elif tag == "textarea":
                atype = "text"
                value = (el.get_attribute("value") or "").strip()

            else:
                # input
                if el_type in ("checkbox",):
                    atype = "boolean"
                    value = "1" if el.is_selected() else "0"
                elif el_type in ("radio",):
                    atype = "boolean"
                    value = "1" if el.is_selected() else "0"
                elif el_type in ("number",):
                    atype = "number"
                    value = (el.get_attribute("value") or "").strip()
                else:
                    atype = "text"
                    value = (el.get_attribute("value") or "").strip()

            # Se tiver label, adiciona no key pra facilitar análise depois (sem mudar teu schema)
            # Ex: "LIGHT_COLOR|Cor da luz"
            if label_txt and label_txt.lower() not in key.lower():
                key_out = f"{key}|{label_txt}"
            else:
                key_out = key

            attrs.append({"key": key_out[:150], "type": atype, "value": value[:500]})

        except Exception:
            continue

    return attrs


# -------------------------
# Main loop
# -------------------------
def load_skus(path: str) -> List[str]:
    out: List[str] = []
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            s = line.strip()
            if not s:
                continue
            out.append(s)
    return out


def crawl_one(driver, conn, sku: str) -> Tuple[bool, str]:
    """
    Retorna (ok, msg).
    """
    try:
        goto_hub_list(driver)
        search_sku(driver, sku)

        opened = open_product_from_results(driver, sku)
        if not opened:
            return False, "SKU não encontrado na listagem."

        product_url = driver.current_url

        # categoria global
        cat = get_categoria_global(driver)

        # atributos
        open_tab_atributos(driver)
        # força carregar tudo via scroll
        scroll_to_bottom_until_stable(driver)

        # coleta atributos (depois do scroll!)
        attrs = collect_attributes_from_current_page(driver)

        # snapshot html
        raw_html = driver.page_source or ""

        # salva no mysql
        produto_id = upsert_product(
            conn,
            sku,
            category_global=cat,
            source="hub",
            source_url=product_url,
        )
        save_snapshot(conn, produto_id, "hub", raw_html)
        replace_attributes(conn, produto_id, "hub", attrs, filled_by="scraper", confidence=1.0)

        return True, f"OK: cat='{cat}' attrs={len(attrs)}"
    except Exception as e:
        return False, f"Erro: {e}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--email", required=True, help="Login do hub")
    ap.add_argument("--senha", required=True, help="Senha do hub")
    ap.add_argument("--skus-file", required=True, help="Arquivo txt com 1 SKU por linha")
    ap.add_argument("--headless", action="store_true", help="Rodar sem abrir o Chrome")
    ap.add_argument("--mysql-host", default="127.0.0.1")
    ap.add_argument("--mysql-user", default="root")
    ap.add_argument("--mysql-pass", default="")
    ap.add_argument("--mysql-db", default="BancoDeProdutos")
    ap.add_argument("--mysql-port", type=int, default=3306)
    ap.add_argument("--start", type=int, default=0)
    ap.add_argument("--limit", type=int, default=0, help="0 = sem limite")

    args = ap.parse_args()

    cfg = MySQLCfg(
        host=args.mysql_host,
        user=args.mysql_user,
        password=args.mysql_pass,
        database=args.mysql_db,
        port=args.mysql_port,
    )

    skus = load_skus(args.skus_file)
    if args.start:
        skus = skus[args.start:]
    if args.limit and args.limit > 0:
        skus = skus[:args.limit]

    conn = mysql_connect(cfg)
    driver = make_driver(headless=args.headless)

    try:
        login(driver, args.email, args.senha)

        ok_count = 0
        fail_count = 0

        for i, sku in enumerate(skus, start=1):
            ok, msg = crawl_one(driver, conn, sku)
            if ok:
                ok_count += 1
                print(f"[{i}/{len(skus)}] {sku} -> {msg}")
            else:
                fail_count += 1
                print(f"[{i}/{len(skus)}] {sku} -> FAIL: {msg}")

        print(f"\nFinalizado. OK={ok_count} FAIL={fail_count}")

    finally:
        try:
            driver.quit()
        except Exception:
            pass
        try:
            conn.close()
        except Exception:
            pass


if __name__ == "__main__":
    main()
