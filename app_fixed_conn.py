# app.py
from __future__ import annotations

import io
import re
import json
import ssl
import pandas as pd
import requests
import streamlit as st
import mysql.connector
from PIL import Image
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Any, Optional, Tuple, List
from urllib.parse import urlparse
from bs4 import BeautifulSoup
from mysql.connector import Error as MySQLError

# ========================= CONFIG =========================
MAX_TITLE_CHARS = 60

MIN_IMG_PX = 1080
MAX_IMG_PX = 2500

# Diretório de imagens por código
IMAGES_DIR = Path("images_by_code")
IMAGES_DIR.mkdir(exist_ok=True, parents=True)

# Colunas comuns no Excel (ajuste se necessário)
SKU_COLUMNS = ["SKU", "Sku", "Código", "Codigo", "Cod", "Cód.", "COD", "Código do Produto", "Produto"]
NAME_COLUMNS = ["Nome", "NOME", "Descrição", "Descricao", "Descrição do Produto", "Descricao do Produto", "Titulo", "Título"]
BRAND_COLUMNS = ["Marca", "MARCA", "Brand"]
FAMILY_COLUMNS = ["Familia", "Família", "FAMILIA", "Linha", "Categoria", "Classe"]
GTIN_COLUMNS = ["GTIN", "EAN", "Codigo de Barras", "Código de Barras", "CodBarras", "BarCode"]
DESC_COLUMNS = ["Descrição curta", "Descricao curta", "DESC_CURTA", "DescricaoCurta", "Resumo", "Short Description"]

DESCRITOR_COLS = [
    "Descritor", "Descritor pré-definido - 1", "Descritor pré-definido - 2", "Descritor pré-definido - 3",
    "Descritor pre-definido - 1", "Descritor pre-definido - 2", "Descritor pre-definido - 3"
]

DIM_COLS = {
    "comprimento": ["Comprimento", "Comprimento do produto", "Comprimento (mm)", "Length", "COMP"],
    "largura": ["Largura", "Largura do produto", "Largura (mm)", "Width", "LARG"],
    "altura": ["Altura", "Altura do produto", "Altura (mm)", "Height", "ALT"],
    "espessura": ["Espessura", "Espessura do produto", "Espessura (mm)"],
    "peso_liq": ["Peso Líquido", "Peso Liquido", "Peso (kg)", "Peso", "PESO"],
    "peso_bruto": ["Peso Bruto", "Peso bruto"],
}

PROIBIDAS_TITULO = {
    "original", "premium", "top", "promoção", "promocao", "oferta", "grátis", "gratis"
}

# “lixos” comuns vindos de marketplace
MP_BAD_TOKENS = {
    "-", "–", "—", "|", "•", "r$", "frete", "grátis", "gratis", "oferta", "promoção", "promocao",
    "mercado", "livre", "ml", "amazon"
}

# ========================= UTILS =========================
def clean_add_payload(payload: str) -> str:
    payload = normalize_str(payload)
    payload = re.sub(r"(?i)\b(o|a|os|as)\b", "", payload).strip()
    payload = re.sub(r"(?i)\b(c[oó]digo|codigo|sku|ean|gtin)\b", "", payload).strip()
    return normalize_str(payload)


def normalize_keep_newlines(s: str) -> str:
    """Normaliza espaços preservando \n (layout da descrição)."""
    s = (s or "").replace("\r\n", "\n").replace("\r", "\n")
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in s.split("\n")]
    # remove linhas vazias só no começo/fim (não no meio)
    while lines and lines[0] == "":
        lines.pop(0)
    while lines and lines[-1] == "":
        lines.pop()
    return "\n".join(lines)

def normalize_str(s: str) -> str:
    s = (s or "").replace("\u00a0", " ").strip()
    return re.sub(r"\s+", " ", s)

def strip_quotes(s: str) -> str:
    s = normalize_str(s)
    if (s.startswith('"') and s.endswith('"')) or (s.startswith("'") and s.endswith("'")):
        return s[1:-1].strip()
    return s

def fix_mojibake(text: str) -> str:
    """Tenta corrigir casos tipo 'A√ßo' (mojibake)."""
    if not text:
        return text
    t = text
    suspicious = ["√", "�", "Ã", "Â", "¢", "£", "¤"]
    if any(ch in t for ch in suspicious):
        for enc in ("latin1", "cp1252"):
            try:
                t2 = t.encode(enc, errors="ignore").decode("utf-8", errors="ignore")
                if t2 and t2 != t:
                    return t2
            except Exception:
                pass
    return t

def smart_title_case(token: str) -> str:
    token = normalize_str(token)
    if not token:
        return token

    # siglas/acrônimos
    if re.fullmatch(r"[A-Z0-9]{2,}", token):
        return token

    # padrões: IP65, IRC80, LED
    if re.fullmatch(r"(IP|IRC|LED)\d{0,3}", token.upper()):
        return token.upper()

    # 5600lm -> 5600Lm
    if re.fullmatch(r"\d+(LM|lm)", token):
        return token[:-2] + "Lm"

    # default: Primeira letra maiúscula, resto minúsculo
    return token[:1].upper() + token[1:].lower()

def title_case_phrase(phrase: str) -> str:
    parts = [p for p in normalize_str(phrase).split(" ") if p]
    return normalize_str(" ".join(smart_title_case(p) for p in parts))

def remove_ci(text: str, needle: str) -> str:
    if not needle:
        return normalize_str(text)
    return normalize_str(re.sub(re.escape(needle), "", text, flags=re.IGNORECASE))

def replace_ci(text: str, old: str, new: str) -> str:
    if not old:
        return normalize_str(text)
    return normalize_str(re.sub(re.escape(old), new, text, flags=re.IGNORECASE))

def remove_duplicates_keep_order(text: str) -> str:
    parts = text.split()
    seen = set()
    out = []
    for p in parts:
        k = p.lower()
        if k in seen:
            continue
        seen.add(k)
        out.append(p)
    return normalize_str(" ".join(out))

def normalize_brand(brand: str) -> str:
    brand = fix_mojibake(brand or "")
    brand = normalize_str(brand)
    if not brand:
        return ""
    # se vier como OSRAM/LEDVANCE etc mantém
    if re.fullmatch(r"[A-Z0-9]{2,}", brand):
        return brand
    return title_case_phrase(brand)

def move_brand_to_end(title: str, brand: str) -> str:
    if not brand:
        return title
    # remove como palavra (não substring “dentro” de outra palavra)
    t = re.sub(rf"(?i)\b{re.escape(brand)}\b", "", title)
    t = normalize_str(t)
    return normalize_str(f"{t} {brand}") if t else brand

def remove_lonely_letters(title: str) -> str:
    """Remove tokens soltos tipo 'M' 'X' etc."""
    parts = title.split()
    out = []
    for p in parts:
        if re.fullmatch(r"[A-Za-z]", p):
            continue
        out.append(p)
    return normalize_str(" ".join(out))

def remove_code_like_tokens(title: str, code: str) -> str:
    """Remove código (igual) e números longos (8+ dígitos) do título."""
    t = title
    if code:
        t = re.sub(rf"\b{re.escape(code)}\b", "", t)
    t = re.sub(r"\b\d{8,}\b", "", t)
    return normalize_str(t)

def clean_marketplace_title(raw: str) -> str:
    """Remove preço e lixo de marketplace, mas sem inventar nada."""
    t = fix_mojibake(raw or "")
    t = normalize_str(t)

    # remove preço típico: "- R$ 13,23" ou "R$ 13,23"
    t = re.sub(r"[-–—]\s*R\$\s*[\d\.,]+", "", t, flags=re.IGNORECASE)
    t = re.sub(r"\bR\$\s*[\d\.,]+\b", "", t, flags=re.IGNORECASE)

    # separadores
    t = t.replace("|", " ").replace("•", " ")
    t = normalize_str(t)

    # remove tokens ruins
    parts = []
    for p in t.split():
        if p.lower() in MP_BAD_TOKENS:
            continue
        parts.append(p)
    t = normalize_str(" ".join(parts))
    return remove_duplicates_keep_order(t)

def shorten_title_smart(title: str, limit: int = MAX_TITLE_CHARS) -> Tuple[str, List[str]]:
    """
    Encurta tentando remover o menos importante primeiro.
    Importante: tenta "encaixar" melhor (ex: tirar E27 se faltar 3 chars).
    """
    logs: List[str] = []
    t = normalize_str(title)
    if len(t) <= limit:
        return t, logs

    # ordem (menos importante -> mais importante)
    removable_patterns = [
        (r"\bIRC\d+\b", "Removi IRC para caber."),
        (r"\bIP\d+\b", "Removi IP para caber."),
        (r"\bE\d{2}\b", "Removi soquete (E..) para caber."),
        (r"\bBIVOLT\b|\b(110|127|220)V\b", "Removi tensão para caber."),
        (r"\b\d{2,5}Lm\b|\b\d{2,5}lm\b", "Removi lúmens para caber."),
    ]

    def try_remove_once(s: str, pattern: str) -> Optional[str]:
        m = re.search(pattern, s, flags=re.IGNORECASE)
        if not m:
            return None
        s2 = (s[:m.start()] + " " + s[m.end():])
        return normalize_str(s2)

    for pattern, msg in removable_patterns:
        while len(t) > limit:
            t2 = try_remove_once(t, pattern)
            if not t2 or t2 == t:
                break
            t = t2
            logs.append(msg)
        if len(t) <= limit:
            return t, logs

    # palavras fracas
    weak = {"de", "da", "do", "das", "dos", "para", "com", "e", "em"}
    parts = [p for p in t.split() if p.lower() not in weak]
    t2 = normalize_str(" ".join(parts))
    if t2 != t and len(t2) <= limit:
        logs.append("Removi palavras fracas para caber.")
        return t2, logs
    t = t2

    # último recurso: tira tokens do fim
    parts = t.split()
    while len(" ".join(parts)) > limit and len(parts) > 1:
        removed = parts.pop()
        logs.append(f'Removi "{removed}" do fim (último recurso).')

    t_final = normalize_str(" ".join(parts))
    if len(t_final) > limit:
        t_final = t_final[:limit].rstrip()
        logs.append("Cortei caracteres no final (caso extremo).")

    return t_final, logs

def build_title_from_name(name: str, brand: str, code: str = "") -> Tuple[str, List[str]]:
    logs: List[str] = []

    t = clean_marketplace_title(name)
    t = remove_code_like_tokens(t, code)
    t = remove_lonely_letters(t)

    t = title_case_phrase(t)

    brand_norm = normalize_brand(brand)
    if brand_norm:
        t = move_brand_to_end(t, brand_norm)
        logs.append("Padronizei marca no final (Title Case/Acrônimo).")

    t = remove_duplicates_keep_order(t)
    t, short_logs = shorten_title_smart(t, MAX_TITLE_CHARS)
    logs.extend(short_logs)
    return t, logs

def _normalize_specs_tokens(tokens: List[str]) -> List[str]:
    """
    Normaliza tokens técnicos comuns:
    - 2,0CV -> 2CV
    - 2 cv -> 2CV
    - mantém AP25-150, D147, etc
    """
    out = []
    for t in tokens:
        tt = t.strip()
        if not tt:
            continue

        # 2,0CV / 2.0CV / 2 CV -> 2CV
        m = re.fullmatch(r"(\d+(?:[.,]\d+)?)\s*(cv|CV)", tt, flags=re.IGNORECASE)
        if m:
            num = m.group(1).replace(",", ".")
            # se der 2.0 -> 2
            if num.endswith(".0"):
                num = num[:-2]
            out.append(f"{num}CV")
            continue

        # 220V / 127V etc: mantém padrão
        m = re.fullmatch(r"(\d{2,3})\s*(v|V)", tt, flags=re.IGNORECASE)
        if m:
            out.append(f"{m.group(1)}V")
            continue

        # IP65, IRC80, LED -> já tem smart_title_case que trata, aqui só mantém
        out.append(tt)

    return out


def _pick_principal_from_db(raw_title: str, brand: str, conn) -> str:
    """
    Tenta inferir 'principal' (tipo do produto) usando títulos similares no DB.
    Heurística MVP: pega a 1ª palavra mais comum dos títulos similares.
    """
    if not conn:
        return ""

    try:
        sims = db_find_similar_products(
            conn,
            brand=normalize_str(brand),
            category_global="",           # geralmente você ainda não tem categoria aqui
            title=normalize_str(raw_title),
            top_k=40,
        )
        if not sims:
            return ""

        # coleta primeiras palavras dos títulos
        first_words = []
        for r in sims:
            t = normalize_str(str(r.get("title") or ""))
            t = clean_marketplace_title(t)
            t = remove_ci(t, brand)
            t = title_case_phrase(t)
            parts = [p for p in t.split() if p]
            if parts:
                fw = parts[0]
                # ignora coisas muito fracas
                if len(fw) >= 3 and fw.lower() not in STOPWORDS_PT:
                    first_words.append(fw)

        if not first_words:
            return ""

        from collections import Counter
        principal = Counter([w.lower() for w in first_words]).most_common(1)[0][0]
        return title_case_phrase(principal)
    except Exception:
        return ""


def build_title_company_style(raw_title: str, brand: str, conn=None, code: str = "") -> Tuple[str, List[str]]:
    """
    Gera título padrão empresa: {principal} {modelo+specs} {Marca}
    - 'principal' tenta vir do DB (similares)
    - 'modelo+specs' vem do título bruto limpo
    - marca sempre por último (Title Case / acrônimo preservado)
    """
    logs: List[str] = []

    brand_norm = normalize_brand(brand)

    # base limpa (sem lixo de marketplace / preço / etc)
    t = clean_marketplace_title(raw_title)
    t = remove_code_like_tokens(t, code)
    t = remove_lonely_letters(t)

    # remove marca do meio (vai pro final)
    if brand_norm:
        t = re.sub(rf"(?i)\b{re.escape(brand_norm)}\b", "", t)
        t = normalize_str(t)

    # tenta inferir principal do DB
    principal = _pick_principal_from_db(t, brand_norm, conn)
    if principal:
        logs.append(f"DB: principal inferido como '{principal}'.")
    else:
        # fallback: primeira palavra do título limpo
        parts = [p for p in t.split() if p]
        principal = title_case_phrase(parts[0]) if parts else ""
        if principal:
            logs.append(f"Fallback: principal='{principal}' (primeira palavra).")

    # remove o principal do restante pra virar modelo/specs
    rest = t
    if principal:
        rest = re.sub(rf"(?i)\b{re.escape(principal)}\b", "", rest)
        rest = normalize_str(rest)

    # tokeniza e limpa “palavras proibidas” e stopwords
    tokens = []
    for tok in rest.split():
        low = tok.lower()
        if low in STOPWORDS_PT:
            continue
        if low in PROIBIDAS_TITULO:
            continue
        tokens.append(tok)

    tokens = _normalize_specs_tokens(tokens)
    rest_final = title_case_phrase(" ".join(tokens))
    rest_final = remove_duplicates_keep_order(rest_final)

    # monta: Principal + (resto) + Marca
    title_parts = []
    if principal:
        title_parts.append(title_case_phrase(principal))
    if rest_final:
        title_parts.append(rest_final)
    if brand_norm:
        title_parts.append(brand_norm)

    out = normalize_str(" ".join(title_parts))
    out = remove_duplicates_keep_order(out)

    out, short_logs = shorten_title_smart(out, MAX_TITLE_CHARS)
    logs.extend(short_logs)

    return out, logs

# ========================= HELPERS =========================
def find_first_col(df: pd.DataFrame, candidates: List[str]) -> Optional[str]:
    cols_lower = {str(c).strip().lower(): c for c in df.columns}
    for cand in candidates:
        key = cand.strip().lower()
        if key in cols_lower:
            return cols_lower[key]
    return None

def find_any_dim_col(df: pd.DataFrame, names: List[str]) -> Optional[str]:
    cols_lower = {str(c).strip().lower(): c for c in df.columns}
    for n in names:
        key = n.strip().lower()
        if key in cols_lower:
            return cols_lower[key]
    return None

def safe_get(row: pd.Series, col: Optional[str]) -> str:
    if not col:
        return ""
    v = row.get(col, "")
    if pd.isna(v):
        return ""
    return normalize_str(str(v))

def normalize_code_input(s: str) -> str:
    s = normalize_str(s)
    s = re.sub(r"(?i)\b(sku|ean|gtin|c[oó]digo)\b", "", s)
    s = normalize_str(s)
    return s

def load_catalog(file) -> pd.DataFrame:
    df = pd.read_excel(file, engine="openpyxl")
    df.columns = [normalize_str(str(c)) for c in df.columns]
    return df

def find_product_row(df: pd.DataFrame, code: str) -> Optional[pd.Series]:
    code = normalize_code_input(code)

    sku_col = find_first_col(df, SKU_COLUMNS)
    gtin_col = find_first_col(df, GTIN_COLUMNS)

    candidates_cols = [c for c in [sku_col, gtin_col] if c]

    if not candidates_cols:
        raise ValueError("Não achei coluna SKU/GTIN no Excel. Ajuste SKU_COLUMNS/GTIN_COLUMNS.")

    code_u = code.strip().upper()
    digits_in = re.sub(r"\D", "", code_u)

    for col in candidates_cols:
        series = df[col].astype(str).str.strip()
        series_u = series.str.upper()

        # match direto
        mask = series_u == code_u
        if mask.any():
            return df[mask].iloc[0]

        # match por dígitos
        if digits_in:
            series_digits = series_u.str.replace(r"\D", "", regex=True)
            mask2 = series_digits == digits_in
            if mask2.any():
                return df[mask2].iloc[0]

    return None

def supplier_build_search_url(site: Dict[str, str], code: str) -> str:
    tpl = (site.get("search_template") or "").strip()
    if tpl and "{code}" in tpl:
        return tpl.replace("{code}", requests.utils.quote(code))
    base = (site.get("base_url") or "").rstrip("/")
    # fallback genérico (não garante, mas tenta)
    return f"{base}/search?q={requests.utils.quote(code)}"


# ========================= AUTO-BUSCA =========================
def discover_search_endpoint(base_url: str) -> Optional[Tuple[str, str]]:
    """Tenta descobrir automaticamente como o site faz busca.
    Estratégia:
    - baixa a home (base_url)
    - procura <form> com input de search/text e acha (action, nome do parâmetro)
    Retorna (action_url, query_param) ou None.
    """
    base_url = normalize_str(base_url).rstrip("/")
    if not base_url:
        return None
    try:
        html = fetch_html(base_url)
    except Exception:
        return None

    soup = BeautifulSoup(html, "lxml")

    # tenta achar forms prováveis
    forms = soup.find_all("form")
    for f in forms:
        # input candidato
        inp = f.find("input", attrs={"type": re.compile(r"^(search|text)$", re.I)})
        if not inp:
            continue
        name = (inp.get("name") or "").strip()
        if not name:
            continue

        action = (f.get("action") or "").strip()
        method = (f.get("method") or "get").strip().lower()

        # a maioria é GET; se for POST, a gente tenta mesmo assim em GET (muitos aceitam)
        if not action:
            action = base_url + "/search"

        # resolve relativo
        if action.startswith("/"):
            action = base_url + action
        elif not action.startswith("http"):
            action = base_url + "/" + action.lstrip("/")

        return (action, name)

    # fallback: padrões comuns
    common = [
        (base_url + "/search", "q"),
        (base_url + "/busca", "q"),
        (base_url + "/busca", "s"),
        (base_url + "/pesquisa", "q"),
        (base_url + "/pesquisa", "s"),
    ]
    return common[0] if common else None

def try_supplier_auto_find_product_url(site: Dict[str, str], code: str) -> str:
    """Quando não existe search_template, tenta 'se virar' sozinho:
    - descobre endpoint de busca na home
    - abre página de resultados
    - escolhe o 1º link com cara de produto (heurística)
    Pode retornar URL de produto OU de busca (se não der pra ir mais fundo).
    """
    code = normalize_code_input(code)
    if not site or not code:
        return ""

    base = normalize_str(site.get("base_url") or "").rstrip("/")
    if not base:
        return ""

    disc = discover_search_endpoint(base)
    if not disc:
        return ""

    action, param = disc
    search_url = f"{action}?{param}={requests.utils.quote(code)}"

    try:
        html = fetch_html(search_url)
    except Exception:
        return search_url  # pelo menos devolve a busca

    soup = BeautifulSoup(html, "lxml")

    # heurística: links que contenham o código OU pareçam página de produto
    candidates = []
    for a in soup.select("a[href]"):
        href = (a.get("href") or "").strip()
        if not href:
            continue

        txt = normalize_str(a.get_text(" ", strip=True))
        score = 0

        if code and code.lower() in href.lower():
            score += 3
        if code and code.lower() in txt.lower():
            score += 2

        if re.search(r"(?i)produt|product|item|sku|p/", href):
            score += 1

        # ignora âncoras/JS
        if href.startswith("#") or href.lower().startswith("javascript:"):
            continue

        # resolve relativo
        if href.startswith("/"):
            href = base + href
        elif not href.startswith("http"):
            href = base + "/" + href.lstrip("/")

        # limita ao domínio do fornecedor
        try:
            if urlparse(href).hostname and urlparse(href).hostname not in (urlparse(base).hostname or ""):
                pass
        except Exception:
            pass

        if score >= 2:
            candidates.append((score, href))

    if not candidates:
        return search_url

    candidates.sort(key=lambda x: x[0], reverse=True)
    return candidates[0][1]


def ml_search_first_result(code: str) -> str:
    # pesquisa simples por lista
    search_url = f"https://lista.mercadolivre.com.br/{requests.utils.quote(code)}"
    html = fetch_html(search_url)
    soup = BeautifulSoup(html, "lxml")

    # pega primeiro resultado que tenha /MLB ou /produto
    for a in soup.select("a[href]"):
        href = a.get("href") or ""
        if ("mercadolivre.com.br/" in href) and (("/p/" in href) or ("/MLB" in href)):
            return href
    # fallback: qualquer link do ML válido
    for a in soup.select("a[href]"):
        href = a.get("href") or ""
        if "mercadolivre.com.br/" in href:
            return href
    return ""

@dataclass

class Product:
    codigo: str
    name: str
    brand: str
    family_field: str
    gtin: str
    desc_short: str
    descritores: List[str] = field(default_factory=list)
    dim: Dict[str, str] = field(default_factory=dict)

def row_to_product(df: pd.DataFrame, row: pd.Series, code_hint: str = "") -> Product:
    sku_col = find_first_col(df, SKU_COLUMNS)
    name_col = find_first_col(df, NAME_COLUMNS)
    brand_col = find_first_col(df, BRAND_COLUMNS)
    family_col = find_first_col(df, FAMILY_COLUMNS)
    gtin_col = find_first_col(df, GTIN_COLUMNS)
    desc_col = find_first_col(df, DESC_COLUMNS)

    sku = safe_get(row, sku_col)
    gtin = safe_get(row, gtin_col)

    codigo = normalize_str(code_hint) or sku or gtin

    name = fix_mojibake(safe_get(row, name_col))
    brand = normalize_brand(safe_get(row, brand_col))
    family_field = safe_get(row, family_col)
    desc_short = fix_mojibake(safe_get(row, desc_col))

    descritores = []
    for c in DESCRITOR_COLS:
        col = find_first_col(df, [c])
        if col:
            v = safe_get(row, col)
            if v:
                descritores.append(fix_mojibake(v))

    dim = {}
    for key, candidates in DIM_COLS.items():
        col = find_any_dim_col(df, candidates)
        if col:
            v = safe_get(row, col)
            if v:
                dim[key] = v

    return Product(
        codigo=codigo,
        name=name,
        brand=brand,
        family_field=family_field,
        gtin=gtin,
        desc_short=desc_short,
        descritores=descritores,
        dim=dim,
    )


# ========================= DESCRIÇÃO PADRÃO =========================
def build_description_from_product(p: Product) -> str:
    # Você disse: descrição tá OK — então mantém o padrão simples e confiável
    info_lines = []
    if p.brand:
        info_lines.append(f"Marca: {p.brand}")
    if p.codigo:
        info_lines.append(f"Código: {p.codigo}")
    if p.gtin and p.gtin != p.codigo:
        info_lines.append(f"GTIN/EAN: {p.gtin}")

    dims_lines = []
    mapping = {
        "comprimento": "Comprimento do produto",
        "largura": "Largura do produto",
        "altura": "Altura do produto",
        "espessura": "Espessura do produto",
        "peso_liq": "Peso Líquido",
        "peso_bruto": "Peso Bruto",
    }
    for k, label in mapping.items():
        if p.dim.get(k):
            dims_lines.append(f"{label}: {p.dim[k]}")

    full_title_for_desc = normalize_str(p.name)

    parts = [
        full_title_for_desc,
        "",
        "Informações do Produto:",
        "",
        "Confira abaixo as informações técnicas do produto.",
        "",
        "Informações Técnicas:",
        "\n".join(info_lines) if info_lines else "—",
        "",
        "Dimensões:",
        "\n".join(dims_lines) if dims_lines else "—",
    ]
    return "\n".join(parts)


# ========================= REQUESTS =========================
class TLSAdapter(requests.adapters.HTTPAdapter):
    def __init__(self, ssl_context=None, **kwargs):
        self.ssl_context = ssl_context
        super().__init__(**kwargs)

    def init_poolmanager(self, connections, maxsize, block=False, **pool_kwargs):
        from urllib3.poolmanager import PoolManager
        pool_kwargs["ssl_context"] = self.ssl_context
        self.poolmanager = PoolManager(num_pools=connections, maxsize=maxsize, block=block, **pool_kwargs)

def needs_relaxed_ssl(url: str) -> bool:
    host = (urlparse(url).hostname or "").lower()
    return host.endswith("vonder.com.br")

def make_session(relax_ssl: bool = False) -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                      "(KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36"
    })
    if relax_ssl:
        ctx = ssl.create_default_context()
        ctx.set_ciphers("DEFAULT@SECLEVEL=1")
        s.mount("https://", TLSAdapter(ssl_context=ctx))
    return s

def fetch_html(url: str, timeout: int = 25) -> str:
    sess = make_session(relax_ssl=needs_relaxed_ssl(url))
    r = sess.get(url, timeout=timeout)
    r.raise_for_status()
    if not r.encoding:
        r.encoding = r.apparent_encoding
    return fix_mojibake(r.text)


# ========================= EXTRATOR =========================
def parse_jsonld(soup: BeautifulSoup) -> List[Dict[str, Any]]:
    items: List[Dict[str, Any]] = []
    for tag in soup.find_all("script", attrs={"type": "application/ld+json"}):
        raw = tag.get_text(strip=True)
        if not raw:
            continue
        raw = fix_mojibake(raw)
        try:
            data = json.loads(raw)
            if isinstance(data, list):
                items.extend([x for x in data if isinstance(x, dict)])
            elif isinstance(data, dict):
                items.append(data)
        except Exception:
            continue
    return items

def pick_product_from_jsonld(items: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    for it in items:
        t = it.get("@type")
        if isinstance(t, list) and any(str(x).lower() == "product" for x in t):
            return it
        if isinstance(t, str) and t.lower() == "product":
            return it
    return None

def extract_product_from_soup(soup: BeautifulSoup, code_hint: str = "") -> Product:
    jsonlds = parse_jsonld(soup)
    prod = pick_product_from_jsonld(jsonlds) or {}

    name = fix_mojibake(str(prod.get("name") or "")).strip()
    if not name:
        title_tag = soup.find("title")
        if title_tag:
            name = fix_mojibake(title_tag.get_text(" ", strip=True))

    brand = ""
    b = prod.get("brand")
    if isinstance(b, dict):
        brand = b.get("name", "") or ""
    elif isinstance(b, str):
        brand = b
    brand = normalize_brand(brand)

    gtin = normalize_str(str(prod.get("gtin13") or prod.get("gtin") or ""))
    codigo = normalize_str(code_hint) or gtin

    desc = fix_mojibake(str(prod.get("description") or "")).strip()

    descritores: List[str] = []
    if desc:
        descritores.append(desc[:200].strip())

    return Product(
        codigo=codigo,
        name=name,
        brand=brand,
        family_field="",
        gtin=gtin or codigo,
        desc_short=desc,
        descritores=descritores,
        dim={},
    )

def extract_product_from_url(url: str, code_hint: str = "") -> Product:
    html = fetch_html(url)
    soup = BeautifulSoup(html, "lxml")

    jsonlds = parse_jsonld(soup)
    prod = pick_product_from_jsonld(jsonlds) or {}

    name = fix_mojibake(str(prod.get("name") or "")).strip()
    if not name:
        title_tag = soup.find("title")
        if title_tag:
            name = fix_mojibake(title_tag.get_text(" ", strip=True))

    brand = ""
    b = prod.get("brand")
    if isinstance(b, dict):
        brand = b.get("name", "") or ""
    elif isinstance(b, str):
        brand = b
    brand = normalize_brand(brand)

    gtin = normalize_str(str(prod.get("gtin13") or prod.get("gtin") or ""))
    codigo = normalize_str(code_hint) or gtin

    desc = fix_mojibake(str(prod.get("description") or "")).strip()

    # descritores (opcional, não inventa)
    descritores: List[str] = []
    if desc:
        descritores.append(desc[:200].strip())

    return Product(
        codigo=codigo,
        name=name,
        brand=brand,
        family_field="",
        gtin=gtin or codigo,
        desc_short=desc,
        descritores=descritores,
        dim={},
    )
        

def is_mercadolivre(url: str) -> bool:
    host = (urlparse(url).hostname or "").lower()
    return "mercadolivre" in host or "mercadolibre" in host

def _deep_find_breadcrumb_names(obj) -> List[str]:
    """
    Procura recursivamente estruturas tipo:
      breadcrumbs: [{name/label/text: "..."}...]
    em JSONs grandes (estado do Mercado Livre).
    """
    found: List[str] = []

    def grab_from_list(lst):
        names = []
        for item in lst:
            if isinstance(item, dict):
                for k in ("name", "label", "text", "title"):
                    v = item.get(k)
                    if isinstance(v, str) and v.strip():
                        names.append(normalize_str(fix_mojibake(v)))
                        break
            elif isinstance(item, str) and item.strip():
                names.append(normalize_str(fix_mojibake(item)))
        return names

    def walk(x):
        nonlocal found
        if isinstance(x, dict):
            # chaves comuns
            for key in ("breadcrumbs", "breadcrumb", "breadCrumb", "bread_crumb", "categoryPath", "category_path"):
                if key in x and isinstance(x[key], list):
                    names = grab_from_list(x[key])
                    if len(names) >= 2:
                        found = names
                        return True

            # alguns estados trazem isso como "path": [...]
            if "path" in x and isinstance(x["path"], list):
                names = grab_from_list(x["path"])
                if len(names) >= 2:
                    found = names
                    return True

            for v in x.values():
                if walk(v):
                    return True

        elif isinstance(x, list):
            for item in x:
                if walk(item):
                    return True

        return False

    walk(obj)
    return found

def is_shopee(url: str) -> bool:
    host = (urlparse(url).hostname or "").lower()
    return "shopee." in host

def extract_shopee_global_category(soup: BeautifulSoup) -> str:
    """
    Shopee:
    1) JSON-LD BreadcrumbList
    2) HTML breadcrumbs
    3) Estado em scripts (fallback)
    """
    # 1) JSON-LD BreadcrumbList
    jsonlds = parse_jsonld(soup)
    for it in jsonlds:
        t = it.get("@type")
        if isinstance(t, list):
            t = " ".join([str(x) for x in t])
        if str(t).lower() != "breadcrumblist":
            continue

        items = it.get("itemListElement") or []
        names = []
        for el in items:
            if not isinstance(el, dict):
                continue
            name = el.get("name") or ""
            name = normalize_str(fix_mojibake(str(name)))
            if name:
                names.append(name)

        names = [n for n in names if n.lower() not in {"home", "início", "inicio"}]
        if len(names) >= 2:
            return " > ".join(names)

    # 2) HTML breadcrumbs (selectors comuns)
    selectors = [
        "nav[aria-label='breadcrumb'] a",
        "nav[aria-label*='Bread'] a",
        "ol.breadcrumb li a",
        "ul.breadcrumb li a",
        "[class*='breadcrumb'] a",
        "[data-testid*='breadcrumb'] a",
    ]
    for sel in selectors:
        els = soup.select(sel)
        names = []
        for e in els:
            txt = normalize_str(fix_mojibake(e.get_text(" ", strip=True)))
            if txt and txt.lower() not in {"home", "início", "inicio"}:
                names.append(txt)
        # evita pegar coisa aleatória: precisa ter pelo menos 2 níveis
        if len(names) >= 2:
            # remove duplicadas mantendo ordem
            seen = set()
            out = []
            for n in names:
                k = n.lower()
                if k in seen:
                    continue
                seen.add(k)
                out.append(n)
            return " > ".join(out)

    # 3) Fallback: procurar breadcrumb em JSON grande em <script>
    # (usa o mesmo helper do ML: _deep_find_breadcrumb_names)
    scripts = soup.find_all("script")
    for s in scripts:
        raw = s.string or s.get_text() or ""
        raw = raw.strip()
        if not raw:
            continue

        # pistas comuns em páginas modernas
        if "__NEXT_DATA__" not in raw and "__INITIAL_STATE__" not in raw and "initialState" not in raw:
            continue

        m = re.search(r"({.*})", raw, flags=re.DOTALL)
        if not m:
            continue

        blob = m.group(1).strip().rstrip(";")
        blob = fix_mojibake(blob)

        try:
            data = json.loads(blob)
        except Exception:
            continue

        names = _deep_find_breadcrumb_names(data)
        names = [n for n in names if n.lower() not in {"home", "início", "inicio"}]
        if len(names) >= 2:
            return " > ".join(names)

    return ""

def extract_ml_global_category(soup: BeautifulSoup) -> str:
    jsonlds = parse_jsonld(soup)
    for it in jsonlds:
        t = it.get("@type")
        if isinstance(t, list):
            t = " ".join([str(x) for x in t])
        if str(t).lower() != "breadcrumblist":
            continue

        items = it.get("itemListElement") or []
        names = []
        for el in items:
            if not isinstance(el, dict):
                continue
            name = el.get("name") or ""
            name = normalize_str(fix_mojibake(str(name)))
            if name:
                names.append(name)

        names = [n for n in names if n.lower() not in {"home", "início", "inicio"}]
        if len(names) >= 2:
            return " > ".join(names)

    selectors = [
        "nav[aria-label='Breadcrumb'] a",
        "nav[aria-label*='Bread'] a",
        "nav[aria-label*='navega'] a",
        "ol.andes-breadcrumb__container a",
        "ol.andes-breadcrumb a",
        "nav.breadcrumb a",
        "ol.breadcrumb li a",
    ]
    for sel in selectors:
        els = soup.select(sel)
        names = []
        for e in els:
            txt = normalize_str(fix_mojibake(e.get_text(" ", strip=True)))
            if txt and txt.lower() not in {"home", "início", "inicio"}:
                names.append(txt)
        if len(names) >= 2:
            return " > ".join(names)

    scripts = soup.find_all("script")
    for s in scripts:
        raw = s.string or s.get_text() or ""
        raw = raw.strip()
        if not raw:
            continue

        # pistas típicas
        if "__PRELOADED_STATE__" not in raw and "__INITIAL_STATE__" not in raw and "preloadedState" not in raw:
            continue

        m = re.search(r"({.*})", raw, flags=re.DOTALL)
        if not m:
            continue

        blob = m.group(1)

        blob = blob.strip().rstrip(";")
        blob = fix_mojibake(blob)

        try:
            data = json.loads(blob)
        except Exception:
            continue

        names = _deep_find_breadcrumb_names(data)
        names = [n for n in names if n.lower() not in {"home", "início", "inicio"}]
        if len(names) >= 2:
            return " > ".join(names)

    return ""


# ========================= COMANDOS =========================
def split_multi_commands(cmd: str) -> List[str]:
    """
    Divide:
      "troca X por Y e remove Z, também abrevia ..." -> [cmd1, cmd2, cmd3]
    """
    raw = normalize_str(cmd)
    if not raw:
        return []
    # separadores comuns
    parts = re.split(r"\s*(?:,|;|\be\b|\btamb[ée]m\b|\bal[eé]m disso\b)\s*", raw, flags=re.IGNORECASE)
    parts = [p.strip() for p in parts if p.strip()]
    return parts

def parse_case_directive(cmd_low: str) -> str:
    if re.search(r"\btudo\s+mai[úu]scul[oa]\b", cmd_low) or re.search(r"\bem\s+mai[úu]scul[oa]\b", cmd_low):
        return "upper"
    if re.search(r"\btudo\s+min[úu]scul[oa]\b", cmd_low) or re.search(r"\bem\s+min[úu]scul[oa]\b", cmd_low):
        return "lower"
    if re.search(r"\bcom\s+g\s+mai[úu]scul[oa]\b", cmd_low) or re.search(r"\bg\s+mai[úu]scul[oa]\b", cmd_low):
        return "first_upper"
    return "none"

def apply_case(text: str, mode: str) -> str:
    if not text:
        return text
    if mode == "upper":
        return text.upper()
    if mode == "lower":
        return text.lower()
    if mode == "first_upper":
        return text[:1].upper() + text[1:].lower()
    return text

def remove_case_phrases(s: str) -> str:
    s = re.sub(r"\bcom\s+g\s+mai[úu]scul[oa]\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\bg\s+mai[úu]scul[oa]\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\btudo\s+mai[úu]scul[oa]\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\btudo\s+min[úu]scul[oa]\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\bem\s+mai[úu]scul[oa]\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\bem\s+min[úu]scul[oa]\b", "", s, flags=re.IGNORECASE)
    return normalize_str(s)

def parse_position(cmd_low: str) -> str:
    if re.search(r"\b(no|na)?\s*(in[ií]cio|come[cç]o)\b", cmd_low):
        return "inicio"
    if re.search(r"\b(no|na)?\s*(final|fim)\b", cmd_low):
        return "final"
    return "final"

def remove_position_phrases(s: str) -> str:
    s = re.sub(r"\b(no|na)?\s*(final|fim)\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\b(no|na)?\s*(in[ií]cio|come[cç]o)\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\b(do|da)?\s*(t[ií]tulo|descri[cç][aã]o|descricao)\b", "", s, flags=re.IGNORECASE)
    return normalize_str(s)

def clean_remove_target(s: str) -> str:
    """Limpa o alvo do comando 'remove ...' tirando frases de posição/campo."""
    s = normalize_str(s or "")
    s = remove_case_phrases(s)
    s = remove_position_phrases(s)
    s = re.sub(r"(?i)\b(do|da|dos|das|no|na|nos|nas)\b", "", s).strip()
    return normalize_str(s)


def contains_token_ci(text: str, token: str) -> bool:
    if not token:
        return False
    return re.search(rf"(?i)\b{re.escape(token)}\b", text) is not None

def remove_lonely_letter_specific(title: str, letter: str) -> str:
    letter = normalize_str(letter)
    if not letter or len(letter) != 1:
        return title
    return normalize_str(re.sub(rf"(?i)\b{re.escape(letter)}\b", "", title))

def _extract_digits_code(payload: str) -> Optional[str]:
    """Se payload vier como 'o código 123' -> retorna '123'."""
    if not payload:
        return None
    m = re.search(r"(?i)\b(c[oó]digo|codigo)\s*(\d{4,})\b", payload)
    return m.group(2) if m else None

def _insert_after_anchor(text: str, anchor: str, insertion: str, *, what: str) -> Tuple[str, bool]:
    """Insere 'insertion' logo depois do primeiro 'anchor' (como palavra)."""
    if not anchor or not insertion:
        return text, False
    flags = re.IGNORECASE
    # procura anchor como palavra, preservando o resto
    m = re.search(rf"(?i)\b{re.escape(anchor)}\b", text)
    if not m:
        return text, False

    if what == "descrição":
        # mantém o mesmo espaçamento da linha onde achou
        before = text[:m.end()]
        after = text[m.end():]
        out = before + " " + insertion + after
        out = normalize_keep_newlines(out)
        return out, True
    else:
        out = text[:m.end()] + " " + insertion + text[m.end():]
        out = normalize_str(out)
        return out, True

def apply_text_edit(text: str, cmd: str, logs: List[str], *, what: str) -> str:
    """
    Editor de texto (título/descrição) com regras:
    - Descrição SEMPRE preserva quebras de linha (não pode virar 1 linha).
    - Título é 1 linha normalizada.
    - Suporta: remover, trocar, abreviar, adicionar (inicio/final), e adicionar depois de X.
    """
    cmd = fix_mojibake(cmd or "")
    cmd_low = cmd.lower().strip()
    out = fix_mojibake(text or "")

    norm = normalize_keep_newlines if what == "descrição" else normalize_str

    # 1) remover caractere específico: ex "remove a /"
    mchar = re.search(r"(remove|remover|tira|tirar|sem)\s+(a|o)?\s*['\"]?([^\w\s])['\"]?", cmd_low, flags=re.IGNORECASE)
    if mchar:
        ch = mchar.group(3)
        out2 = norm(out.replace(ch, " "))
        if out2 != out:
            out = out2
            logs.append(f'Ajuste ({what}): removi "{ch}".')

    # 2) remover letra sozinha
    mlonely = re.search(r"remove\s+a\s+letra\s+([a-zA-Z])\s+que\s+est[aá]\s+sozinha", cmd_low, flags=re.IGNORECASE)
    if mlonely and what != "descrição":
        letter = mlonely.group(1)
        out2 = remove_lonely_letter_specific(out, letter)
        if out2 != out:
            out = out2
            logs.append(f'Ajuste ({what}): removi a letra solta "{letter}".')

    # 3) remover algo (substring)
    m_rm = re.search(
        r"(tira|tirar|remove|remover|retira|retirar|apaga|apagar|exclui|excluir)\s+(o|a|os|as)?\s*['\"]?(.+?)['\"]?\s*(da|do|das|dos)?\s*(t[ií]tulo|descri[cç][aã]o|descricao)?$",
        cmd_low, flags=re.IGNORECASE
    )
    if m_rm:
        target = normalize_str(m_rm.group(3))
        target = clean_remove_target(target)  # remove 'do título', 'da descrição', etc.
        target = strip_quotes(target)
        if target:
            if what == "descrição":
                out2 = re.sub(re.escape(target), "", out, flags=re.IGNORECASE)
                out2 = normalize_keep_newlines(out2)
            else:
                out2 = remove_ci(out, target)

            if out2.lower() != out.lower():
                out = out2
                logs.append(f'Ajuste ({what}): removi "{target}".')
            else:
                logs.append(f'Ajuste ({what}): não achei "{target}" para remover.')

    # 4) trocar/substituir/altera
    m2 = re.search(
        r"(troca|trocar|substitui|substituir|altera|alterar)\s+['\"]?(.+?)['\"]?\s+(por)\s+['\"]?(.+?)['\"]?$",
        cmd, flags=re.IGNORECASE
    )
    if m2:
        old = strip_quotes(normalize_str(m2.group(2)))
        new_raw = strip_quotes(normalize_str(m2.group(4)))

        case_mode = parse_case_directive(new_raw.lower())
        new_clean = clean_add_payload(new_raw)  # limpa lixo (do título, no final, etc)
        new_final = apply_case(new_clean, case_mode)

        if what == "descrição":
            out2 = re.sub(re.escape(old), new_final, out, flags=re.IGNORECASE)
            out2 = normalize_keep_newlines(out2)
        else:
            out2 = replace_ci(out, old, new_final)

        if out2.lower() != out.lower():
            out = out2
            logs.append(f'Ajuste ({what}): troquei "{old}" por "{new_final}".')
        else:
            logs.append(f'Ajuste ({what}): não achei "{old}" para trocar.')

    # 5) abrevia X para Y (fallback explícito)
    m_ab = re.search(r"\b(abrevia|abreviar)\b\s+['\"]?(.+?)['\"]?\s+(para|pra)\s+['\"]?(.+?)['\"]?$", cmd, flags=re.IGNORECASE)
    if m_ab:
        old = strip_quotes(normalize_str(m_ab.group(2)))
        new_raw = strip_quotes(normalize_str(m_ab.group(4)))
        case_mode = parse_case_directive(new_raw.lower())
        new_final = apply_case(clean_add_payload(new_raw), case_mode)

        if what == "descrição":
            out2 = re.sub(re.escape(old), new_final, out, flags=re.IGNORECASE)
            out2 = normalize_keep_newlines(out2)
        else:
            out2 = replace_ci(out, old, new_final)

        if out2.lower() != out.lower():
            out = out2
            logs.append(f'Ajuste ({what}): abreviação "{old}" -> "{new_final}".')

    # 6) adicionar (inicio/final) ou "depois de X"
    if re.search(r"\b(adiciona|adicionar|coloca|colocar|inclui|incluir)\b", cmd_low):
        m_add = re.search(r"\b(adiciona|adicionar|coloca|colocar|inclui|incluir)\b\s+(.+)$", cmd, flags=re.IGNORECASE)
        if m_add:
            payload_raw = normalize_str(m_add.group(2))

            # âncora: "depois de Manual" / "após Manual"
            anchor = ""
            man = re.search(r"(?i)\b(depois\s+de|ap[oó]s)\s+['\"]?(.+?)['\"]?$", payload_raw)
            if man:
                anchor = strip_quotes(normalize_str(man.group(2)))
                payload_raw = payload_raw[:man.start()].strip()

            where = parse_position(payload_raw.lower())
            case_mode = parse_case_directive(payload_raw.lower())

            payload_clean = clean_add_payload(payload_raw)
            payload_clean = strip_quotes(payload_clean)
            payload_clean = apply_case(payload_clean, case_mode)

            # "o código 123" -> "123"
            code_digits = _extract_digits_code(payload_clean)
            if code_digits:
                payload_clean = code_digits

            if payload_clean:
                if anchor:
                    out2, ok = _insert_after_anchor(out, anchor, payload_clean, what=what)
                    if ok:
                        out = out2
                        logs.append(f'Ajuste ({what}): adicionei "{payload_clean}" depois de "{anchor}".')
                    else:
                        logs.append(f'Ajuste ({what}): não achei "{anchor}" para inserir depois; usei posição padrão.')
                        anchor = ""  # cai pro fluxo padrão

                if not anchor:
                    if what == "descrição":
                        if where == "inicio":
                            out = normalize_keep_newlines(f"{payload_clean}\n{out}")
                            logs.append(f'Ajuste ({what}): adicionei "{payload_clean}" no início.')
                        else:
                            out = normalize_keep_newlines(f"{out}\n{payload_clean}")
                            logs.append(f'Ajuste ({what}): adicionei "{payload_clean}" no final.')
                    else:
                        if where == "inicio":
                            out = normalize_str(f"{payload_clean} {out}")
                            logs.append(f'Ajuste ({what}): adicionei "{payload_clean}" no início.')
                        else:
                            out = normalize_str(f"{out} {payload_clean}")
                            logs.append(f'Ajuste ({what}): adicionei "{payload_clean}" no final.')

    return out

# ========================= DRAFT =========================
@dataclass
class Draft:
    codigo: str
    brand: str
    title: str
    description: str
    logs: List[str] = field(default_factory=list)
    source_url: str = ""
    from_excel: bool = False
    global_category: str = ""
    hub_attributes: List[Dict[str, str]] = field(default_factory=list)

def build_draft_from_product(p: Product, source_url: str = "", from_excel: bool = False) -> Draft:
    title, title_logs = build_title_from_name(p.name, p.brand, code=p.codigo)

    desc = build_description_from_product(p)

    return Draft(
        codigo=p.codigo,
        brand=normalize_brand(p.brand),
        title=title,
        description=desc,
        logs=title_logs,
        source_url=source_url,
        from_excel=from_excel
    )


# ========================= URL NORMALIZER =========================
def normalize_url_input(raw: str) -> Tuple[str, str]:
    """Retorna (url, moved_code) - se veio só dígitos, vira moved_code."""
    raw = normalize_str(raw)
    if not raw:
        return "", ""

    if re.fullmatch(r"\d{6,}", raw):
        return "", raw

    if raw.startswith("www."):
        raw = "https://" + raw

    if "://" not in raw and re.search(r"\.[a-z]{2,}/", raw):
        raw = "https://" + raw

    return raw, ""


# ========================= IMAGE HELPER =========================
def code_dir(code: str) -> Path:
    c = normalize_str(code) or "sem_codigo"
    p = IMAGES_DIR / c
    p.mkdir(exist_ok=True, parents=True)
    return p


def _image_index_from_name(name: str) -> int:
    # Espera padrão: CODIGO_1.png, CODIGO_2.png ...
    m = re.search(r"_(\d+)\.png$", name.lower())
    return int(m.group(1)) if m else 10**9


def list_images(code: str) -> List[Path]:
    p = code_dir(code)
    imgs = sorted(p.glob(f"{normalize_str(code)}_*.png"), key=lambda x: _image_index_from_name(x.name))
    return imgs


def _validate_png_and_size(file_bytes: bytes) -> Tuple[bool, str]:
    try:
        with Image.open(io.BytesIO(file_bytes)) as im:
            if (im.format or "").upper() != "PNG":
                return False, "Arquivo não é PNG."

            w, h = im.size
            if w < MIN_IMG_PX or h < MIN_IMG_PX:
                return False, f"Imagem menor que {MIN_IMG_PX}px (atual: {w}x{h})."
            if w > MAX_IMG_PX or h > MAX_IMG_PX:
                return False, f"Imagem maior que {MAX_IMG_PX}px (atual: {w}x{h})."

        return True, ""
    except Exception:
        return False, "Não consegui ler a imagem (arquivo corrompido ou formato inválido)."


def _next_index(code: str) -> int:
    imgs = list_images(code)
    if not imgs:
        return 1
    return max(_image_index_from_name(p.name) for p in imgs) + 1


def save_uploaded_images(code: str, files) -> Tuple[int, List[str]]:
    code = normalize_str(code)
    p = code_dir(code)

    saved = 0
    errors: List[str] = []
    idx = _next_index(code)

    for f in files:
        name = (f.name or "").strip()
        if not name.lower().endswith(".png"):
            errors.append(f"{name}: recusado (somente .png).")
            continue

        data = f.read()
        ok, msg = _validate_png_and_size(data)
        if not ok:
            errors.append(f"{name}: recusado ({msg})")
            continue

        out = p / f"{code}_{idx}.png"
        out.write_bytes(data)
        idx += 1
        saved += 1

    return saved, errors


def delete_image(path: Path) -> None:
    try:
        path.unlink(missing_ok=True)
    except Exception:
        pass


# ========================= MYSQL HELPERS =========================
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

def db_get_product_by_code(conn, code: str) -> Optional[Dict[str, str]]:
    """Busca em `produtos` pelo SKU/GTIN. Retorna dict com campos úteis ou None."""
    code = normalize_code_input(code)
    if not code:
        return None

    digits = re.sub(r"\D", "", code)
    cur = conn.cursor(dictionary=True)

    # tenta match direto
    cur.execute(
        """SELECT id, sku, gtin, brand, title, description, family, category_global
             FROM produtos
             WHERE sku = %s OR gtin = %s
             LIMIT 1""",
        (code, code),
    )
    row = cur.fetchone()
    if row:
        return row

    # tenta match por dígitos
    if digits:
        cur.execute(
            """SELECT id, sku, gtin, brand, title, description, family, category_global
                 FROM produtos
                 WHERE REPLACE(REPLACE(REPLACE(REPLACE(sku,'-',''),' ',''),'.',''),'/','') = %s
                    OR REPLACE(REPLACE(REPLACE(REPLACE(gtin,'-',''),' ',''),'.',''),'/','') = %s
                 LIMIT 1""",
            (digits, digits),
        )
        row = cur.fetchone()
        if row:
            return row

    return None

def db_fetch_product_by_code(conn, code: str) -> Optional[Dict[str, Any]]:
    """Busca por sku ou gtin (exato ou só dígitos)."""
    if not conn:
        return None
    code = normalize_code_input(code)
    if not code:
        return None
    digits = re.sub(r"\D", "", code)

    cur = conn.cursor(dictionary=True)
    # 1) sku exato
    cur.execute("SELECT * FROM produtos WHERE sku=%s LIMIT 1", (code,))
    row = cur.fetchone()
    if row:
        return row

    # 2) gtin exato
    cur.execute("SELECT * FROM produtos WHERE gtin=%s LIMIT 1", (code,))
    row = cur.fetchone()
    if row:
        return row

    # 3) tenta por dígitos (gtin/sku podem ter máscara)
    if digits:
        cur.execute(
            """SELECT * FROM produtos
                 WHERE REPLACE(REPLACE(REPLACE(REPLACE(sku,'-',''),' ',''),'.',''),'/','')=%s
                    OR REPLACE(REPLACE(REPLACE(REPLACE(gtin,'-',''),' ',''),'.',''),'/','')=%s
                 LIMIT 1""",
            (digits, digits),
        )
        row = cur.fetchone()
        if row:
            return row

    return None


def db_fetch_attributes(conn, produto_id: int, marketplace: str = "hub") -> List[Dict[str, str]]:
    if not conn or not produto_id:
        return []
    cur = conn.cursor(dictionary=True)
    cur.execute(
        """SELECT attribute_key, attribute_value, attribute_type
             FROM atributos_produto
             WHERE produto_id=%s AND marketplace=%s
             ORDER BY attribute_key""",
        (produto_id, marketplace),
    )
    rows = cur.fetchall() or []
    out: List[Dict[str, str]] = []
    for r in rows:
        out.append({
            "key": (r.get("attribute_key") or ""),
            "value": (r.get("attribute_value") or ""),
            "type": (r.get("attribute_type") or "text"),
        })
    return out


def try_db_fetch_bundle(code: str) -> Tuple[Optional[Dict[str, Any]], List[Dict[str, str]], str]:
    """Retorna (produto_row, attrs, msg)."""
    if not is_mysql_enabled():
        return None, [], "MySQL desativado."
    try:
        conn = mysql_connect_from_state()
        if not conn:
            return None, [], "Sem conexão MySQL."
        row = db_fetch_product_by_code(conn, code)
        if not row:
            return None, [], "Não encontrei no banco."
        attrs = db_fetch_attributes(conn, int(row["id"]), marketplace="hub")
        return row, attrs, f"OK (id={row['id']} attrs={len(attrs)})"
    except Exception as e:
        return None, [], f"Erro MySQL: {e}"


def apply_db_bundle_to_draft(
    d: Draft,
    row: Dict[str, Any],
    attrs: List[Dict[str, str]],
    *,
    overwrite_text_fields: bool = False,
) -> Draft:
    """Aplica dados do banco ao draft sem estragar edições do usuário."""

    cat = normalize_str(str(row.get("category_global") or ""))
    if cat and (overwrite_text_fields or not (d.global_category or "").strip()):
        d.global_category = cat
        d.logs.append("DB: carreguei Categoria Global do banco.")

    if overwrite_text_fields:
        if row.get("brand"):
            d.brand = normalize_brand(str(row.get("brand")))
        if row.get("title"):
            d.title = normalize_str(str(row.get("title")))
        if row.get("description"):
            d.description = str(row.get("description") or "")
        d.logs.append("DB: sobrescrevi marca/título/descrição com dados do banco.")
    else:
        if not (d.brand or "").strip() and row.get("brand"):
            d.brand = normalize_brand(str(row.get("brand")))
            d.logs.append("DB: preenchi Marca do banco (estava vazia).")
        if not (d.title or "").strip() and row.get("title"):
            d.title = normalize_str(str(row.get("title")))
            d.logs.append("DB: preenchi Título do banco (estava vazio).")
        if not (d.description or "").strip() and row.get("description"):
            d.description = str(row.get("description") or "")
            d.logs.append("DB: preenchi Descrição do banco (estava vazia).")

    d.hub_attributes = attrs or []
    if attrs:
        d.logs.append(f"DB: carreguei {len(attrs)} atributos do HUB do banco.")
    else:
        d.logs.append("DB: sem atributos do HUB para este produto.")

    return d



def is_mysql_enabled() -> bool:
    """Retorna True se os campos mínimos do MySQL foram preenchidos."""
    host = (st.session_state.get("mysql_host") or "").strip()
    user = (st.session_state.get("mysql_user") or "").strip()
    db = (st.session_state.get("mysql_db") or "").strip()
    return bool(host and user and db)


def mysql_connect_from_state():
    """Abre uma conexão nova usando os dados do sidebar (para testes rápidos)."""
    cfg = MySQLCfg(
        host=st.session_state.get("mysql_host", "127.0.0.1"),
        user=st.session_state.get("mysql_user", "root"),
        password=st.session_state.get("mysql_pass", ""),
        database=st.session_state.get("mysql_db", "BancoDeProdutos"),
        port=int(st.session_state.get("mysql_port", 3306)),
    )
    return mysql_connect(cfg)


# ========================= MYSQL CONNECTION GUARD =========================
def mysql_conn_is_alive(conn) -> bool:
    try:
        return conn is not None and getattr(conn, "is_connected", lambda: False)()
    except Exception:
        return False

def mysql_get_conn():
    """Retorna uma conexão MySQL válida (ou None).
    No Streamlit, a cada digitação o script reexecuta. Se a conexão caiu,
    QUALQUER cursor() levanta OperationalError e derruba a sessão (vira 'Connection error' no browser).
    """
    conn = st.session_state.get("mysql_conn")
    if conn is None:
        return None
    try:
        # ping com reconnect=True tenta reabrir se caiu
        if hasattr(conn, "ping"):
            conn.ping(reconnect=True, attempts=2, delay=1)
        if mysql_conn_is_alive(conn):
            return conn
    except Exception:
        pass
    # se chegou aqui, tá morta
    try:
        conn.close()
    except Exception:
        pass
    st.session_state["mysql_conn"] = None
    return None
def sync_draft_text_inputs():
    """Mantém os campos editáveis em sincronia com o draft."""
    d: Optional[Draft] = st.session_state.get("draft")
    if not d:
        return
    st.session_state.title_text = d.title
    st.session_state.desc_text = d.description
    st.session_state.global_category_text = d.global_category


# ========================= STREAMLIT APP =========================
def init_state():
    # Gerais
    st.session_state.setdefault("df", None)
    st.session_state.setdefault("df_extra", None)
    st.session_state.setdefault("draft", None)
    st.session_state.setdefault("last_error", "")
    st.session_state.setdefault("last_db_msg", "")
    st.session_state.setdefault("code_in", "")
    st.session_state.setdefault("url_in", "")
    st.session_state.setdefault("cmd_in", "")

    # MySQL (opcional) — defaults pro VPS (mude se quiser)
    st.session_state.setdefault("mysql_host", "69.10.56.46")
    st.session_state.setdefault("mysql_port", 3306)
    st.session_state.setdefault("mysql_user", "appuser")
    st.session_state.setdefault("mysql_pass", "")
    st.session_state.setdefault("mysql_db", "bancodeprodutos")
    st.session_state.setdefault("mysql_auto_lookup", True)
    st.session_state.setdefault("mysql_overwrite_text", False)

    # conexões guardadas
    st.session_state.setdefault("mysql_conn", None)
    st.session_state.setdefault("mysql_cfg", None)

def _ensure_section(desc: str, section_title: str) -> str:
    """Garante que existe a seção. Se não existir, adiciona no final."""
    desc = fix_mojibake(desc or "")
    if re.search(rf"(?im)^{re.escape(section_title)}\s*$", desc):
        return desc
    return normalize_keep_newlines(desc) + "\n\n" + section_title + "\n—"

def _append_line_under_section(desc: str, section_title: str, line: str) -> str:
    desc = _ensure_section(desc, section_title)
    line = normalize_str(fix_mojibake(line))
    if not line:
        return desc

    lines = desc.splitlines()
    out = []
    i = 0
    while i < len(lines):
        out.append(lines[i])
        if re.fullmatch(rf"{re.escape(section_title)}\s*", lines[i].strip(), flags=re.IGNORECASE):
            # inserir após o header, pulando linhas vazias
            j = i + 1
            while j < len(lines) and lines[j].strip() == "":
                out.append(lines[j])
                j += 1

            # se tem "—" como placeholder, substitui
            if j < len(lines) and lines[j].strip() == "—":
                out.append(line)
                i = j + 1
                continue

            # evita duplicar
            blob = "\n".join(lines[i+1:i+10]).lower()
            if line.lower() not in blob:
                out.append(line)
            i = j
            continue
        i += 1

    return normalize_keep_newlines("\n".join(out))

def _remove_code_from_desc_start(desc: str, code: str) -> str:
    """Remove o código se ele aparecer nas primeiras linhas (começo da descrição)."""
    if not code:
        return desc
    desc = fix_mojibake(desc or "")
    lines = desc.splitlines()

    # mexe só no comecinho (primeiras 3 linhas não vazias)
    non_empty_idx = [i for i, ln in enumerate(lines) if ln.strip()][:3]
    for i in non_empty_idx:
        lines[i] = re.sub(rf"\b{re.escape(code)}\b", "", lines[i])
        lines[i] = re.sub(r"[ \t]+", " ", lines[i]).strip()


    return "\n".join(lines)

def _parse_dims_text(payload: str) -> Dict[str, str]:
    """
    Extrai padrões tipo:
      '14cm de largura, 2cm de altura'
    Retorna dict: {'largura': '14cm', 'altura': '2cm'}
    """
    payload = normalize_str(fix_mojibake(payload))
    dims = {}

    # separa por vírgula
    parts = [p.strip() for p in re.split(r"[;,]+", payload) if p.strip()]
    for p in parts:
        m = re.search(r"(\d+(?:[\.,]\d+)?)\s*(mm|cm|m)?\s*(?:de\s+)?(largura|altura|comprimento|espessura|profundidade|peso)", p, flags=re.IGNORECASE)
        if not m:
            continue
        val = m.group(1).replace(",", ".")
        unit = (m.group(2) or "").lower()
        key = m.group(3).lower()

        if unit:
            v = f"{val}{unit}"
        else:
            v = val

        dims[key] = v
    return dims

def _apply_description_structured(desc: str, cmd: str, code: str, logs: List[str]) -> str:
    cmd_low = cmd.lower()

    # remove código do começo
    if ("remove" in cmd_low or "tira" in cmd_low) and ("começo" in cmd_low or "inicio" in cmd_low) and ("descrição" in cmd_low or "descricao" in cmd_low):
        # tenta achar um número no comando; se não achar, usa o code
        mnum = re.search(r"\b\d{6,}\b", cmd_low)
        code_to_remove = mnum.group(0) if mnum else code
        before = desc
        desc = _remove_code_from_desc_start(desc, code_to_remove)
        if desc != before:
            logs.append("Ajuste (descrição): removi número do começo da descrição.")


    # adiciona em informações técnicas
    m_it = re.search(r"(adiciona|adicionar|inclui|incluir|coloca|colocar)\s+em\s+inform(a|ã)o(?:es)?\s+t[eé]cnic(a|as)\s+(?:da\s+descri[cç][aã]o|descricao)\s+(.+)$", cmd, flags=re.IGNORECASE)
    if m_it:
        payload = m_it.group(3).strip()
        payload = title_case_phrase(payload)
        desc = _append_line_under_section(desc, "Informações Técnicas", payload)
        logs.append(f'Ajuste (descrição): adicionei em Informações Técnicas: "{payload}".')

    # adiciona dimensões
    m_dim = re.search(r"(adiciona|adicionar|inclui|incluir|coloca|colocar)\s+(?:as\s+)?dimens[oõ]es\s*:\s*(.+)$", cmd, flags=re.IGNORECASE)
    if m_dim:
        payload = m_dim.group(2).strip()
        dims = _parse_dims_text(payload)
        if dims:
            mapping = {
                "comprimento": "Comprimento do produto",
                "largura": "Largura do produto",
                "altura": "Altura do produto",
                "espessura": "Espessura do produto",
                "profundidade": "Profundidade do produto",
                "peso": "Peso",
            }
            for k, v in dims.items():
                line = f"{mapping.get(k, k.title())}: {v}"
                desc = _append_line_under_section(desc, "Dimensões", line)
            logs.append("Ajuste (descrição): adicionei dimensões no bloco Dimensões.")
        else:
            logs.append("Ajuste (descrição): não consegui entender as dimensões informadas (use: '14cm de largura, 2cm de altura').")

    return desc


def apply_commands_to_draft(d: Draft, cmd: str) -> Draft:
    cmd = fix_mojibake(cmd or "")
    cmds = split_multi_commands(cmd)
    if not cmds:
        return d

    for c in cmds:
        clow = c.lower()

        # decide alvo
        is_desc = ("descrição" in clow) or ("descricao" in clow)
        is_title = ("título" in clow) or ("titulo" in clow) or not is_desc  # default título

        if is_title:
            d.title = apply_text_edit(d.title, c, d.logs, what="título")
            # pós-normalização padrão empresa
            d.title = fix_mojibake(d.title)
            d.title = remove_lonely_letters(d.title)
            d.title = remove_code_like_tokens(d.title, d.codigo)
            d.title = title_case_phrase(d.title)
            if d.brand:
                d.title = move_brand_to_end(d.title, normalize_brand(d.brand))
            d.title = remove_duplicates_keep_order(d.title)
            d.title, more = shorten_title_smart(d.title, MAX_TITLE_CHARS)
            d.logs.extend(more)

        if is_desc:
            # primeiro tenta comandos estruturados (infos técnicas / dimensões / remover código no começo)
            d.description = _apply_description_structured(d.description, c, d.codigo, d.logs)

            # depois cai no editor genérico (remove/troca/adiciona etc)
            d.description = apply_text_edit(d.description, c, d.logs, what="descrição")
            d.description = fix_mojibake(d.description)

    return d

def on_apply_commands():
    d: Optional[Draft] = st.session_state.get("draft")
    if d is None:
        return
    cmd = (st.session_state.get("cmd_in") or "").strip()
    if not cmd:
        return

    d = apply_commands_to_draft(d, cmd)

    st.session_state.draft = d
    st.session_state.title_text = d.title
    st.session_state.desc_text = d.description
    st.session_state.cmd_in = ""


# ========================= DB + SIMILIRADADE =========================

STOPWORDS_PT = {
    "a","o","os","as","de","da","do","das","dos","para","pra","com","e","em","no","na","nos","nas",
    "por","sem","um","uma","uns","umas","ao","aos","à","às"
}


def _tokenize_for_similarity(text: str) -> List[str]:
    text = fix_mojibake(text or "")
    text = re.sub(r"[^0-9A-Za-zÀ-ÿ]+", " ", text)
    toks = [t.lower() for t in text.split() if t]
    out = []
    for t in toks:
        if t in STOPWORDS_PT:
            continue
        if len(t) <= 2 and not t.isdigit():
            continue
        out.append(t)
    return out


def ensure_supplier_sites_table(conn) -> None:
    conn = conn if mysql_conn_is_alive(conn) else None
    if not conn:
        return
    try:
        if hasattr(conn, "ping"):
            conn.ping(reconnect=True, attempts=1, delay=0)
        cur = conn.cursor()
    except Exception:
        return
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS supplier_sites (
          id BIGINT AUTO_INCREMENT PRIMARY KEY,
          name VARCHAR(120) NOT NULL,
          display_name VARCHAR(120) NULL,
          base_url VARCHAR(500) NOT NULL,
          search_template VARCHAR(700) NULL,
          is_active BOOLEAN DEFAULT TRUE,
          created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
          updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
          UNIQUE KEY uk_supplier_name (name)
        )
        """
    )


def db_list_supplier_sites(conn) -> List[Dict[str, str]]:
    conn = conn if mysql_conn_is_alive(conn) else None
    if not conn:
        return []
    try:
        if hasattr(conn, "ping"):
            conn.ping(reconnect=True, attempts=1, delay=0)
        cur = conn.cursor(dictionary=True)
    except Exception:
        return []
    cur.execute("""
        SELECT name, COALESCE(display_name, name) AS label, base_url, search_template
        FROM supplier_sites
        WHERE is_active=TRUE
        ORDER BY label
    """)
    return list(cur.fetchall() or [])

def db_upsert_supplier_site(conn, *, name: str, display_name: str, base_url: str, search_template: str):
    name = normalize_str(name)
    display_name = normalize_str(display_name)
    base_url = normalize_str(base_url)
    search_template = normalize_str(search_template)
    if not name or not base_url:
        return
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO supplier_sites (name, display_name, base_url, search_template, is_active)
        VALUES (%s, %s, %s, %s, TRUE)
        ON DUPLICATE KEY UPDATE
          display_name=VALUES(display_name),
          base_url=VALUES(base_url),
          search_template=VALUES(search_template),
          is_active=TRUE
        """,
        (name, display_name or None, base_url, search_template or None),
    )



def _ensure_scheme(url: str) -> str:
    url = normalize_str(url)
    if not url:
        return ""
    if url.startswith("www."):
        url = "https://" + url
    if "://" not in url and re.search(r"\.[a-z]{2,}(/|$)", url, re.I):
        url = "https://" + url
    return url

def _pick_best_product_link(html: str, base_url: str, code: str) -> str:
    """Dada uma página de busca/listagem, tenta achar o melhor link de produto de forma genérica."""
    base_url = _ensure_scheme(base_url).rstrip("/")
    code = normalize_code_input(code)
    if not html:
        return ""
    soup = BeautifulSoup(html, "lxml")

    candidates = []
    for a in soup.select("a[href]"):
        href = (a.get("href") or "").strip()
        if not href or href.startswith("#") or href.lower().startswith("javascript:"):
            continue

        text = normalize_str(a.get_text(" ", strip=True))
        score = 0

        # match forte: código no href
        if code and code.lower() in href.lower():
            score += 8
        # match médio: código no texto
        if code and code.lower() in text.lower():
            score += 4

        # padrões comuns de página de produto
        if re.search(r"(?i)(/p/|/produto|/product|/item|sku=|productId=)", href):
            score += 2

        # evita links de navegação de busca
        if re.search(r"(?i)(/search|\bsearch\b|\bresult\b|filter=|sort=|page=)", href):
            score -= 2

        # resolve relativo
        if href.startswith("/"):
            href = base_url + href
        elif not href.startswith("http"):
            href = base_url + "/" + href.lstrip("/")

        # mesmo domínio (quando possível)
        try:
            bhost = urlparse(base_url).hostname or ""
            hhost = urlparse(href).hostname or ""
            if bhost and hhost and bhost not in hhost:
                score -= 5
        except Exception:
            pass

        if score >= 3:
            candidates.append((score, href))

    if not candidates:
        return ""

    candidates.sort(key=lambda x: x[0], reverse=True)
    return candidates[0][1]

def try_supplier_find_product_url(site: Dict[str, str], code: str) -> str:
    """Resolve uma URL de produto a partir do fornecedor de forma genérica.

    Regra:
    - Se houver search_template/base_url com {code}, monta a URL.
    - Se a URL for de busca/listagem, tenta abrir e capturar o melhor link de produto.
    - Se não houver template, tenta auto-descoberta.
    """
    code = normalize_code_input(code)
    if not site or not code:
        return ""

    tmpl = _ensure_scheme(site.get("search_template") or "")
    base = _ensure_scheme(site.get("base_url") or "")

    search_url = ""

    # 1) template com {code}
    if tmpl and "{code}" in tmpl:
        search_url = tmpl.replace("{code}", requests.utils.quote(code))
    # 1b) alguns usuários usam {query}
    elif tmpl and "{query}" in tmpl:
        search_url = tmpl.replace("{query}", requests.utils.quote(code))
    # 2) base_url com {code}
    elif base and "{code}" in base:
        search_url = base.replace("{code}", requests.utils.quote(code))

    # 3) auto-descoberta (melhor do que falhar)
    if not search_url:
        return try_supplier_auto_find_product_url(site, code)

    search_url = _ensure_scheme(search_url)

    # Se já parece página de produto (match forte), devolve direto
    if re.search(r"(?i)(/p/|/produto|/product|/item)", search_url) and code in search_url:
        return search_url

    # Caso comum: search_template aponta para busca -> tenta achar o produto nos resultados
    try:
        html = fetch_html(search_url)
        best = _pick_best_product_link(html, base or search_url, code)
        if best:
            return best
    except Exception:
        pass

    return search_url


def build_title_from_db_pattern(conn, d: Draft, fallback: str) -> str:
    """MVP: aprende padrão olhando títulos parecidos no BancoDeProdutos e monta:
    Tipo + Modelo + Specs + Marca
    """
    raw = normalize_str(d.title or fallback or "")
    brand = normalize_brand(d.brand or "")

    # puxa similares
    sims = db_find_similar_products(
        conn,
        brand=normalize_str(brand),
        category_global=normalize_str(st.session_state.get("global_category_text", "")),
        title=raw,
        top_k=30,
    )
    titles = [normalize_str(x.get("title") or "") for x in sims[:20] if x.get("title")]

    from collections import Counter

    def first_strong_word(t: str) -> str:
        toks = _tokenize_for_similarity(t)
        return toks[0] if toks else ""

    tipo = Counter([first_strong_word(t) for t in titles if first_strong_word(t)]).most_common(1)
    tipo = tipo[0][0] if tipo else ""

    # modelo: token alfanumérico comum (HYDROBLOC, AP25-150, etc)
    model = ""
    m = re.search(r"\b[A-Za-z]{3,}[A-Za-z0-9\-\/]{2,}\b", raw)
    if m:
        model = m.group(0)

    # specs úteis (bem MVP)
    specs = []
    up = raw.upper().replace(",", ".")
    mm = re.findall(r"\b\d+(?:\.\d+)?\s*CV\b", up)
    if mm:
        specs.append(mm[0].replace(" ", ""))
    mm = re.findall(r"\bAP\d+\-\d+\b", up)
    if mm:
        specs.append(mm[0])
    mm = re.findall(r"\b(127|220)\s*V\b", up)
    if mm:
        specs.append(mm[0] + "V")

    tipo_fmt = title_case_phrase(tipo) if tipo else ""
    model_fmt = title_case_phrase(model) if model else ""
    specs_fmt = normalize_str(" ".join(specs))
    brand_fmt = title_case_phrase(brand) if brand else ""

    parts = [p for p in [tipo_fmt, model_fmt, specs_fmt, brand_fmt] if p]
    out = normalize_str(" ".join(parts))

    if len(out) < 8:
        out = title_case_phrase(clean_marketplace_title(raw))
        out = move_brand_to_end(out, brand_fmt)

    return out[:MAX_TITLE_CHARS].strip()


def db_find_exact_product(conn, code: str) -> Optional[Dict[str, Any]]:
    code = normalize_code_input(code)
    if not code:
        return None

    digits = re.sub(r"\D", "", code)

    cur = conn.cursor(dictionary=True)
    # tenta sku exato
    cur.execute("SELECT * FROM produtos WHERE sku=%s LIMIT 1", (code,))
    row = cur.fetchone()
    if row:
        return row

    # tenta gtin exato
    cur.execute("SELECT * FROM produtos WHERE gtin=%s LIMIT 1", (code,))
    row = cur.fetchone()
    if row:
        return row

    # tenta por dígitos
    if digits:
        cur.execute(
            """
            SELECT * FROM produtos
            WHERE REPLACE(REPLACE(REPLACE(gtin,'-',''),' ',''),'.','') = %s
               OR REPLACE(REPLACE(REPLACE(sku,'-',''),' ',''),'.','') = %s
            LIMIT 1
            """,
            (digits, digits),
        )
        row = cur.fetchone()
        if row:
            return row

    return None


def db_fetch_candidates(conn, *, brand: str, category_global: str, title: str, limit: int = 300) -> List[Dict[str, Any]]:
    """Busca candidatos por filtros simples (LIKE) e devolve linhas de produtos."""
    brand_n = normalize_str(brand)
    cat_n = normalize_str(category_global)
    title_n = normalize_str(title)

    cur = conn.cursor(dictionary=True)

    clauses = []
    params: List[Any] = []

    if cat_n:
        clauses.append("category_global LIKE %s")
        params.append(f"%{cat_n.split('>')[-1].strip()}%")

    if brand_n:
        clauses.append("brand LIKE %s")
        params.append(f"%{brand_n}%")

    # pega palavras fortes do título
    toks = _tokenize_for_similarity(title_n)
    for t in toks[:4]:
        clauses.append("title LIKE %s")
        params.append(f"%{t}%")

    where = " OR ".join(clauses) if clauses else "1=1"

    sql = f"SELECT id, sku, gtin, brand, title, family, category_global, source, source_url FROM produtos WHERE {where} ORDER BY updated_at DESC LIMIT %s"
    params.append(int(limit))

    cur.execute(sql, tuple(params))
    return list(cur.fetchall() or [])


def _score_similarity(query_title: str, row_title: str) -> float:
    q = set(_tokenize_for_similarity(query_title))
    r = set(_tokenize_for_similarity(row_title))
    if not q or not r:
        return 0.0
    inter = len(q & r)
    union = len(q | r)
    return inter / union if union else 0.0


def db_find_similar_products(conn, *, brand: str, category_global: str, title: str, top_k: int = 25) -> List[Dict[str, Any]]:
    cands = db_fetch_candidates(conn, brand=brand, category_global=category_global, title=title, limit=400)
    scored = []
    for row in cands:
        s = _score_similarity(title, row.get("title") or "")
        # bônus leve pra mesma marca e mesma última categoria
        if brand and row.get("brand") and normalize_str(row["brand"]).lower() == normalize_str(brand).lower():
            s += 0.08
        if category_global and row.get("category_global"):
            if normalize_str(category_global).split(">")[-1].strip().lower() == normalize_str(row["category_global"]).split(">")[-1].strip().lower():
                s += 0.05
        scored.append((s, row))
    scored.sort(key=lambda x: x[0], reverse=True)
    out = []
    for s, row in scored[:top_k]:
        row = dict(row)
        row["sim_score"] = round(float(s), 4)
        out.append(row)
    return out


def db_fetch_attributes_for_products(conn, produto_ids: List[int], marketplace: str = "hub") -> List[Dict[str, Any]]:
    if not produto_ids:
        return []
    cur = conn.cursor(dictionary=True)
    # IN com placeholders
    ph = ",".join(["%s"] * len(produto_ids))
    sql = f"""
      SELECT produto_id, attribute_key, attribute_value, attribute_type
      FROM atributos_produto
      WHERE marketplace=%s AND produto_id IN ({ph})
    """
    cur.execute(sql, tuple([marketplace] + produto_ids))
    return list(cur.fetchall() or [])


def aggregate_attribute_suggestions(rows: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Agrupa e calcula valor mais comum e taxa de preenchimento."""
    from collections import defaultdict, Counter

    by_key: Dict[str, List[str]] = defaultdict(list)
    type_by_key: Dict[str, str] = {}

    for r in rows:
        k = normalize_str(str(r.get("attribute_key") or ""))
        v = normalize_str(str(r.get("attribute_value") or ""))
        t = normalize_str(str(r.get("attribute_type") or "text"))
        if not k:
            continue
        type_by_key.setdefault(k, t or "text")
        # guarda inclusive vazios (pra medir preenchimento), mas não conta no "mais comum"
        by_key[k].append(v)

    suggestions: List[Dict[str, Any]] = []
    for k, vals in by_key.items():
        total = len(vals)
        non_empty = [v for v in vals if v]
        fill_rate = (len(non_empty) / total) if total else 0
        most_common_val = ""
        if non_empty:
            most_common_val = Counter(non_empty).most_common(1)[0][0]
        suggestions.append(
            {
                "attribute_key": k,
                "attribute_type": type_by_key.get(k, "text"),
                "suggested_value": most_common_val,
                "fill_rate": round(fill_rate, 4),
                "samples": min(total, 999999),
            }
        )

    # ordena por maior utilidade: mais "preenchido" e com valor sugerido
    suggestions.sort(key=lambda x: (x["fill_rate"], 1 if x["suggested_value"] else 0), reverse=True)
    return suggestions


def try_prefill_from_db(conn, d: Draft) -> Draft:
    """Se achar produto exato no DB, preenche categoria_global se vazia e retorna."""
    if not conn or not d or not d.codigo:
        return d
    row = db_find_exact_product(conn, d.codigo)
    if not row:
        return d

    # preenche categoria global no draft via session_state (campo editável)
    cat = normalize_str(str(row.get("category_global") or ""))
    if cat and not normalize_str(st.session_state.get("global_category_text", "")):
        st.session_state.global_category_text = cat

    return d

# ========================= UI: PAGINAS =========================

def page_fornecedores(conn):
    st.subheader("🏭 Fornecedores (atalhos de site)")
    st.caption("Salve fornecedores para reutilizar na busca (use Search Template sempre que possível).")

    if not conn:
        st.info("Conecte no MySQL na sidebar para gerenciar fornecedores.")
        return

    ensure_supplier_sites_table(conn)

    sites = db_list_supplier_sites(conn)
    if sites:
        st.write("**Fornecedores cadastrados**")
        for s in sites:
            st.write(f"• {s.get('label')}: {s.get('base_url')}")
    else:
        st.info("Nenhum fornecedor salvo ainda.")

    st.divider()
    st.write("**Adicionar/atualizar fornecedor**")

    c1, c2 = st.columns([1, 2])
    with c1:
        nm = st.text_input("Nome interno (chave)", key="sup_name", placeholder="ex: ksb")
        display = st.text_input("Nome exibido", key="sup_display", placeholder="ex: KSB")
    with c2:
        base = st.text_input("Base URL", key="sup_url", placeholder="https://www.site.com.br/")
        tmpl = st.text_input("Search template (opcional)", key="sup_tmpl", placeholder="ex: https://site.com.br/busca?q={code}")

    if st.button("Salvar fornecedor"):
        if not nm or not base:
            st.warning("Informe Nome interno e Base URL.")
            return

        db_upsert_supplier_site(
            conn,
            name=nm,
            display_name=display or nm,
            base_url=base,
            search_template=tmpl or "",
        )
        st.success("Fornecedor salvo.")
        st.rerun()


def page_similaridade(conn, d: Optional[Draft]):
    st.subheader("🧠 Similaridade e Atributos do Banco")

    if not conn:
        st.info("Conecte no MySQL na sidebar.")
        return

    if not d:
        st.info("Crie um anúncio (pelo Excel ou por link) para buscar similares.")
        return

    # base do query
    q_title = normalize_str(st.session_state.get("title_text", d.title))
    q_brand = normalize_str(d.brand)
    q_cat = normalize_str(st.session_state.get("global_category_text", ""))

    st.write(f"**Consulta:** marca='{q_brand or '—'}' | categoria='{q_cat or '—'}'")

    top_k = st.slider("Quantidade de similares", 5, 50, 25)
    sims = db_find_similar_products(conn, brand=q_brand, category_global=q_cat, title=q_title, top_k=top_k)

    if not sims:
        st.warning("Não encontrei produtos parecidos no banco ainda.")
        return

    # mostra tabela
    import pandas as _pd

    df_s = _pd.DataFrame(sims)
    st.dataframe(df_s[["sim_score", "sku", "brand", "title", "category_global", "source"]], use_container_width=True)

    # seleção pra gerar sugestão de atributos
    st.divider()
    st.write("**Gerar sugestão de atributos a partir dos similares**")
    # por padrão, pega top 10
    n_use = st.slider("Usar quantos do topo", 3, min(30, len(sims)), min(10, len(sims)))
    ids = [int(x["id"]) for x in sims[:n_use] if x.get("id")]

    rows = db_fetch_attributes_for_products(conn, ids, marketplace="hub")
    sugg = aggregate_attribute_suggestions(rows)

    if not sugg:
        st.warning("Achei produtos similares, mas ainda não há atributos no banco para eles.")
        return

    df_a = _pd.DataFrame(sugg)
    st.dataframe(df_a, use_container_width=True, height=420)

    # salva em session_state para exportar junto
    st.session_state.attr_suggestions = sugg

    st.caption("Dica: isso serve como 'pré-preenchimento'. O bot do Selenium pode usar esses valores como defaults quando estiver criando/atualizando no HUB.")

# ========================= MAIN =========================

def main():
    st.set_page_config(page_title="Gerador de Anúncios", layout="wide")
    init_state()

    st.title("Gerador de Anúncios (Fornecedor → Fallback ML + Banco)")

    # ================= SIDEBAR =================
    with st.sidebar:
        st.header("🗄️ MySQL (opcional)")

        # defaults (sem brigar com session_state)
        st.session_state.setdefault("mysql_host", "69.10.56.46")
        st.session_state.setdefault("mysql_port", 3306)
        st.session_state.setdefault("mysql_user", "appuser")
        st.session_state.setdefault("mysql_pass", "")
        st.session_state.setdefault("mysql_db", "bancodeprodutos")
        st.session_state.setdefault("mysql_autoconnect", True)

        st.text_input("Host", key="mysql_host")
        st.number_input("Port", key="mysql_port", step=1)
        st.text_input("User", key="mysql_user")
        st.text_input("Password", key="mysql_pass", type="password")
        st.text_input("Database", key="mysql_db")
        st.checkbox("Auto-connect ao abrir", key="mysql_autoconnect")

        def _close_conn():
            c = st.session_state.get("mysql_conn")
            try:
                if c:
                    c.close()
            except Exception:
                pass
            st.session_state.mysql_conn = None

        def _connect_conn(show_success: bool = True):
            _close_conn()
            cfg = MySQLCfg(
                host=(st.session_state.mysql_host or "").strip(),
                user=(st.session_state.mysql_user or "").strip(),
                password=st.session_state.mysql_pass or "",
                database=(st.session_state.mysql_db or "").strip(),
                port=int(st.session_state.mysql_port or 3306),
            )
            c = mysql_connect(cfg)
            st.session_state.mysql_conn = c
            try:
                ensure_supplier_sites_table(c)
            except Exception:
                pass
            if show_success:
                st.success("Conectado.")
            return c

        # auto-connect só 1x
        if st.session_state.mysql_autoconnect and st.session_state.get("mysql_conn") is None:
            try:
                _connect_conn(show_success=False)
            except Exception:
                st.session_state.mysql_conn = None

        col1, col2, col3 = st.columns(3)
        with col1:
            if st.button("Conectar"):
                try:
                    _connect_conn(show_success=True)
                except Exception as e:
                    st.session_state.mysql_conn = None
                    st.error(f"Falha ao conectar: {e}")

        with col2:
            if st.button("Desconectar"):
                _close_conn()
                st.info("Desconectado.")

        with col3:
            if st.button("Testar"):
                try:
                    tmp = _connect_conn(show_success=False)
                    cur = tmp.cursor()
                    cur.execute("SELECT COUNT(*) FROM produtos")
                    total = cur.fetchone()[0]
                    st.success(f"OK! produtos={total}")
                except Exception as e:
                    st.error(f"Teste falhou: {e}")

        conn = mysql_get_conn()
        db_ok = conn is not None

        st.caption("✅ Conectado." if db_ok else "ℹ️ Sem DB (continua funcionando).")

        st.divider()
        with st.expander("🏭 Fornecedores (salvar/renomear)", expanded=False):
            if not conn:
                st.info("Conecte no MySQL acima para gerenciar fornecedores.")
            else:
                ensure_supplier_sites_table(conn)
                sites = db_list_supplier_sites(conn)
                if sites:
                    for s in sites:
                        st.write(f"• **{s.get('label')}** — {s.get('base_url')}")
                else:
                    st.caption("Nenhum fornecedor salvo ainda.")

                st.write("**Adicionar/atualizar**")
                nm = st.text_input("Nome interno", key="sup_name", placeholder="ex: ksb")
                display = st.text_input("Nome exibido", key="sup_display", placeholder="ex: KSB")
                base = st.text_input("Base URL", key="sup_url", placeholder="https://www.site.com.br/")
                tmpl = st.text_input("Search template", key="sup_tmpl", placeholder="https://site.com.br/busca?q={code}")

                if st.button("Salvar fornecedor"):
                    if not nm or not base:
                        st.warning("Informe Nome interno e Base URL.")
                    else:
                        db_upsert_supplier_site(
                            conn,
                            name=nm,
                            display_name=display or nm,
                            base_url=base,
                            search_template=tmpl or "",
                        )
                        st.success("Fornecedor salvo.")
                        st.rerun()

        st.divider()
        st.header("📎 Apoio")
        st.file_uploader("PDF (opcional)", type=["pdf"], key="pdf_uploader")

    # ================= FONTE DO PRODUTO =================
    st.subheader("1) Fonte do produto")

    c1, c2 = st.columns([1, 2])
    with c1:
        st.text_input("Código/SKU/EAN", key="code_in", placeholder="Ex: 5042336")
    with c2:
        st.text_input(
            "Pesquisa (URL manual, opcional)",
            key="url_in",
            placeholder="Cole uma URL OU selecione um fornecedor e clique Buscar",
        )

    sites = db_list_supplier_sites(conn) if conn else []
    supplier_labels = ["(URL manual)"] + [s["label"] for s in sites]
    st.selectbox("Fornecedor (principal)", supplier_labels, key="supplier_pick")

    if st.button("🔎 Buscar e montar anúncio"):
        code = normalize_code_input(st.session_state.get("code_in", ""))
        manual_url = normalize_str(st.session_state.get("url_in", ""))

        # PDF apoio -> texto
        extra_blob = ""
        pdf_file = st.session_state.get("pdf_uploader")
        if pdf_file is not None:
            try:
                import PyPDF2  # type: ignore
                reader = PyPDF2.PdfReader(pdf_file)
                parts = []
                for pg in reader.pages[:10]:
                    parts.append((pg.extract_text() or "").strip())
                extra_blob = "\n".join([p for p in parts if p])
            except Exception:
                extra_blob = ""

        pick = st.session_state.get("supplier_pick", "(URL manual)")
        chosen_site = None
        if pick != "(URL manual)":
            chosen_site = next((s for s in sites if s["label"] == pick), None)

        p: Optional[Product] = None
        source_url = ""

        # 0) DB primeiro (se conectado) — isso evita depender de scraping quando já temos no SQL
        if conn and code and st.session_state.get("mysql_auto_lookup", True):
            row, attrs, msg = try_db_fetch_bundle(code)
            st.session_state.last_db_msg = msg
            if row:
                # monta draft do DB (sem inventar)
                p = Product(
                    codigo=normalize_str(str(row.get("sku") or row.get("gtin") or code)),
                    name=fix_mojibake(str(row.get("title") or "")) or code,
                    brand=normalize_brand(str(row.get("brand") or "")),
                    family_field=normalize_str(str(row.get("family") or "")),
                    gtin=normalize_str(str(row.get("gtin") or "")),
                    desc_short=fix_mojibake(str(row.get("description") or "")),
                    descritores=[],
                    dim={},
                )
                source_url = normalize_str(str(row.get("source_url") or ""))  # opcional
                d = build_draft_from_product(p, source_url=source_url, from_excel=False)

                d = apply_db_bundle_to_draft(
                    d,
                    row=row,
                    attrs=attrs,
                    overwrite_text_fields=bool(st.session_state.get("mysql_overwrite_text", False)),
                )

                # PDF apoio entra se descrição veio fraca
                if extra_blob and len((d.description or "").strip()) < 80:
                    d.description = normalize_keep_newlines((d.description or "").strip() + "\n\n" + extra_blob[:1200])
                    d.logs.append("PDF: anexei texto de apoio na descrição (MVP).")

                st.session_state.draft = d
                sync_draft_text_inputs()

        # 1) fornecedor escolhido (principal)
        if chosen_site and code:
            supplier_url = try_supplier_find_product_url(chosen_site, code)
            if supplier_url:
                try:
                    source_url = supplier_url
                    p = extract_product_from_url(source_url, code_hint=code)
                except Exception:
                    p = None

        # 2) URL manual (se fornecida)
        if p is None and manual_url:
            try:
                source_url = manual_url
                p = extract_product_from_url(source_url, code_hint=code)
            except Exception:
                p = None

        # 3) fallback Mercado Livre automático
        if p is None:
            if not code:
                st.error("Não achei no DB/fornecedor/URL manual. Informe um código para buscar em marketplaces.")
                st.stop()

            ml_url = ml_search_first_result(code)
            if ml_url:
                source_url = ml_url
                try:
                    p = extract_product_from_url(source_url, code_hint=code)
                except Exception:
                    p = None

        # 4) fallback extra: Shopee (se ML falhar)
        if p is None and code:
            try:
                sh_url = f"https://shopee.com.br/search?keyword={requests.utils.quote(code)}"
                source_url = sh_url
                p = extract_product_from_url(source_url, code_hint=code)
            except Exception:
                p = None

        if p is None:
            st.error("Não consegui extrair dados do produto (DB/fornecedor/URL/manual/marketplaces).")
            st.stop()

        d = build_draft_from_product(p, source_url=source_url, from_excel=False)

        # PDF apoio entra se descrição veio fraca
        if extra_blob and len((d.description or "").strip()) < 80:
            d.description = normalize_keep_newlines((d.description or "").strip() + "\n\n" + extra_blob[:1200])
            d.logs.append("PDF: anexei texto de apoio na descrição (MVP).")

        # Similaridade/atributos durante a busca
        if conn:
            try:
                sims = db_find_similar_products(
                    conn,
                    brand=normalize_str(d.brand),
                    category_global=normalize_str(d.global_category),
                    title=normalize_str(d.title),
                    top_k=25,
                )
                ids = [int(x["id"]) for x in sims[:10] if x.get("id")]
                rows = db_fetch_attributes_for_products(conn, ids, marketplace="hub")
                st.session_state.attr_suggestions = aggregate_attribute_suggestions(rows)
                d.logs.append(f"DB: similares={len(sims)} | attrs_sugeridos={len(st.session_state.attr_suggestions)}")
            except Exception as e:
                d.logs.append(f"DB: falha na similaridade/atributos: {e}")

            # título "nosso" baseado em padrão do DB (não copia do fornecedor)
            try:
                d.title = build_title_from_db_pattern(conn, d, fallback=d.title)
                d.logs.append("Título: gerei pelo padrão do BancoDeProdutos (MVP).")
            except Exception:
                pass

        st.session_state.draft = d

    d: Optional[Draft] = st.session_state.get("draft")
    if not d:
        st.info("Selecione um fornecedor (com template) ou cole uma URL manual e clique em **Buscar e montar anúncio**.")
        return

    # ======= HEADER =======
    st.divider()
    st.subheader("🧾 Anúncio em edição")
    cols = st.columns([1.2, 1.2, 2.6])
    cols[0].write(f"**Código:** {d.codigo or '—'}")
    cols[1].write(f"**Marca:** {d.brand or '—'}")
    src = d.source_url if d.source_url else "—"
    cols[2].write(f"**Fonte:** {src}")

    # ======= CATEGORIA GLOBAL =======
    st.divider()
    st.markdown("### 🧭 Categoria global")
    st.session_state.setdefault("global_category_text", "")
    st.text_input(
        "Categoria global (editável)",
        key="global_category_text",
        placeholder="Ex: Casa, Móveis e Decoração > Iluminação Residencial > Lâmpadas",
    )

    # ======= EDITORES =======
    st.divider()
    left, right = st.columns([1, 1])

    with left:
        st.markdown("### 📝 Título")
        st.session_state.setdefault("title_text", d.title)
        st.session_state.setdefault("desc_text", d.description)

        st.text_input("Título (editável)", key="title_text")
        st.caption(f"{len(st.session_state.title_text)}/{MAX_TITLE_CHARS}")

        st.markdown("### 📄 Descrição")
        st.text_area("Descrição (editável)", key="desc_text", height=320)

        d.title = fix_mojibake(st.session_state.title_text)
        d.description = fix_mojibake(st.session_state.desc_text)
        st.session_state.draft = d

    with right:
        st.markdown("### 🧠 Sugestões do Banco (atributos)")
        if conn:
            if st.button("Recalcular sugestão (DB)"):
                sims = db_find_similar_products(
                    conn,
                    brand=normalize_str(d.brand),
                    category_global=normalize_str(st.session_state.get("global_category_text", "")),
                    title=normalize_str(st.session_state.title_text),
                    top_k=25,
                )
                ids = [int(x["id"]) for x in sims[:10] if x.get("id")]
                rows = db_fetch_attributes_for_products(conn, ids, marketplace="hub")
                st.session_state.attr_suggestions = aggregate_attribute_suggestions(rows)

            sugg = st.session_state.get("attr_suggestions")
            if sugg:
                import pandas as _pd
                st.dataframe(_pd.DataFrame(sugg).head(60), use_container_width=True, height=420)
            else:
                st.info("Sem sugestões ainda.")
        else:
            st.info("Conecte no MySQL para ver sugestões.")

    # ======= COMANDOS =======
    st.divider()
    st.markdown("### 🧠 Comandos (título e/ou descrição)")
    st.caption('Exemplos: "remove o 3599535580 do título"; "remove o 3599535580 do começo da descrição".')
    st.text_input("Digite um comando e aperte Aplicar", key="cmd_in")
    st.button("Aplicar comandos", on_click=on_apply_commands)

    # ======= IMAGENS =======
    st.divider()
    st.markdown("### 🖼️ Imagens (upload manual por código)")
    st.caption("Regras: apenas PNG; largura/altura entre 1080 e 2500 px; ordem pelo sufixo _1, _2, _3...")

    img_cols = st.columns([1.5, 2.5])
    with img_cols[0]:
        st.write("**Upload**")
        files = st.file_uploader(
            "Envie imagens (PNG)",
            type=["png"],
            accept_multiple_files=True,
            key="img_uploader",
        )
        if st.button("Salvar imagens neste código"):
            if not d.codigo:
                st.error("Sem código no draft. Informe um código antes.")
            elif files:
                save_uploaded_images(d.codigo, files)
                st.success("Imagens salvas.")
                st.rerun()
            else:
                st.warning("Nenhuma imagem selecionada.")

    with img_cols[1]:
        st.write("**Imagens salvas para este código**")
        imgs = list_images(d.codigo)
        if not imgs:
            st.info("Nenhuma imagem salva ainda.")
        else:
            for pth in imgs:
                c1, c2 = st.columns([3, 1])
                with c1:
                    st.image(str(pth), caption=pth.name, use_container_width=True)
                with c2:
                    if st.button("Remover", key=f"del_{pth.as_posix()}"):
                        delete_image(pth)
                        st.rerun()

    # ======= LOGS =======
    st.divider()
    st.markdown("### 🧾 Logs / decisões")
    if d.logs:
        for l in d.logs[-80:]:
            st.write(f"• {l}")
    else:
        st.write("—")

    # ======= DOWNLOAD =======
    st.divider()
    out = {
        "codigo": d.codigo,
        "brand": d.brand,
        "title": d.title,
        "description": d.description,
        "source_url": d.source_url,
        "category_global": st.session_state.get("global_category_text", ""),
        "attribute_suggestions": st.session_state.get("attr_suggestions", []),
    }
    st.download_button(
        "⬇️ Baixar JSON",
        data=json.dumps(out, ensure_ascii=False, indent=2).encode("utf-8"),
        file_name=f"{d.codigo or 'anuncio'}.json",
        mime="application/json",
    )

if __name__ == "__main__":
    main()
