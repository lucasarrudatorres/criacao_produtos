# app.py
from __future__ import annotations

import re
import json
import ssl
from PIL import Image
import io
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Any, Optional, Tuple, List
from urllib.parse import urlparse

import pandas as pd
import requests
import streamlit as st
from bs4 import BeautifulSoup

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
    s = (s or "").replace("\r\n", "\n").replace("\r", "\n")
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in s.split("\n")]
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
    """
    Título padrão da empresa:
    - Sem preço/código no título
    - Sem tokens lixo
    - Sem letras sozinhas
    - Marca no final (Title Case / acrônimo preservado)
    """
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


# ========================= EXCEL HELPERS =========================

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

        mask = series_u == code_u
        if mask.any():
            return df[mask].iloc[0]

        if digits_in:
            series_digits = series_u.str.replace(r"\D", "", regex=True)
            mask2 = series_digits == digits_in
            if mask2.any():
                return df[mask2].iloc[0]

    return None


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


# =========================
# COMANDOS (Título e Descrição)
# =========================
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

# =========================
# DRAFT
# =========================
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


# =========================
# URL NORMALIZER
# =========================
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


# =========================
# IMAGE MANAGER
# =========================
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


# =========================
# STREAMLIT APP
# =========================
def init_state():
    if "df" not in st.session_state:
        st.session_state.df = None
    if "draft" not in st.session_state:
        st.session_state.draft = None
    if "last_error" not in st.session_state:
        st.session_state.last_error = ""
    if "code_in" not in st.session_state:
        st.session_state.code_in = ""
    if "url_in" not in st.session_state:
        st.session_state.url_in = ""
    if "cmd_in" not in st.session_state:
        st.session_state.cmd_in = ""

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


def main():
    st.set_page_config(page_title="Gerador de Anúncios", layout="wide")
    init_state()

    st.title("Gerador de Anúncios(API ECOMM)")

    # ============ SIDEBAR ============
    with st.sidebar:
        up = st.file_uploader("all_products.xlsx", type=["xlsx"])
        if up is not None:
            try:
                st.session_state.df = load_catalog(up)
                st.success("Excel carregado.")
            except Exception as e:
                st.error(f"Erro ao ler Excel: {e}")

        st.divider()

        st.text_input("Código/EAN/SKU", key="code_in", placeholder="Ex: 3599535580")

        colA, colB = st.columns(2)
        with colA:
            if st.button("Criar pelo Excel"):
                try:
                    if st.session_state.df is None:
                        raise ValueError("Carregue um Excel primeiro (ou use extração por link).")
                    code = normalize_code_input(st.session_state.code_in)
                    if not code:
                        raise ValueError("Informe um código/EAN/SKU.")
                    row = find_product_row(st.session_state.df, code)
                    if row is None:
                        raise ValueError("Não encontrei no Excel. Use extração por link (abaixo).")
                    p = row_to_product(st.session_state.df, row, code_hint=code)
                    st.session_state.draft = build_draft_from_product(p, from_excel=True)
                    st.session_state.last_error = ""
                    st.rerun()
                except Exception as e:
                    st.session_state.last_error = str(e)

        with colB:
            if st.button("Limpar anúncio"):
                st.session_state.draft = None
                st.session_state.last_error = ""
                st.rerun()

        st.divider()
        st.text_input("URL do produto", key="url_in", placeholder="Cole a URL do produto (ideal: página do produto)")

        if st.button("Extrair do link"):
            try:
                url_norm, moved_code = normalize_url_input(st.session_state.url_in)

                # se colou só dígitos no campo URL, joga pro código
                if moved_code and not st.session_state.code_in:
                    st.session_state.code_in = moved_code

                if not url_norm:
                    raise ValueError("Você colou um código no campo URL. Cole um link válido (https://...).")

                parsed = urlparse(url_norm)
                if not parsed.scheme or not parsed.netloc:
                    raise ValueError(f"URL inválida: {url_norm}")

                code_hint = normalize_code_input(st.session_state.code_in)

                html = fetch_html(url_norm)
                soup = BeautifulSoup(html, "lxml")

                # Produto
                p = extract_product_from_soup(soup, code_hint=code_hint)

                # Categoria ML
                global_cat = ""
                if is_mercadolivre(url_norm):
                    global_cat = extract_ml_global_category(soup)
                elif is_shopee(url_norm):
                    global_cat = extract_shopee_global_category(soup)

                d = build_draft_from_product(p, source_url=url_norm, from_excel=False)
                d.global_category = global_cat
                st.session_state.draft = d
                st.session_state.global_category_text = d.global_category or ""
                st.session_state.last_error = ""
                st.rerun()

            except Exception as e:
                st.session_state.last_error = str(e)

    # ============ MAIN ============
    if st.session_state.last_error:
        st.error(st.session_state.last_error)

    d: Optional[Draft] = st.session_state.draft
    if not d:
        st.info("Carregue um Excel e crie pelo código, ou cole um link de produto e clique em **Extrair do link**.")
        return

    # Header do draft
    st.subheader("🧾 Anúncio em edição")
    cols = st.columns([1.2, 1.2, 2.6])
    cols[0].write(f"**Código:** {d.codigo or '—'}")
    cols[1].write(f"**Marca:** {d.brand or '—'}")
    src = d.source_url if d.source_url else ("Excel" if d.from_excel else "—")
    cols[2].write(f"**Fonte:** {src}")

    st.divider()
    st.markdown("### 🗂️ Categoria Global")

    if "global_category_text" not in st.session_state:
        st.session_state.global_category_text = d.global_category or ""

    st.text_input(
        "Categoria Global (editável)",
        key="global_category_text",
        placeholder="Ex: Ferramentas > Ferramentas Manuais > Corte e Desbaste > ...",
        help="Se o link for do Mercado Livre, tento preencher automaticamente. Você pode corrigir aqui."
    )

    # sincroniza no draft
    d.global_category = normalize_str(fix_mojibake(st.session_state.global_category_text))
    st.session_state.draft = d

    # Editor de título e descrição
    st.divider()
    left, right = st.columns([1, 1])

    with left:
        # garante que os campos do editor estão carregados
        if "title_text" not in st.session_state:
            st.session_state.title_text = d.title
        if "desc_text" not in st.session_state:
            st.session_state.desc_text = d.description

        st.markdown("### 📝 Título")
        st.text_input(
            "Título (editável)",
            key="title_text",
            help="Você pode editar direto aqui; comandos também atualizam aqui.",
        )
        st.caption(f"{len(st.session_state.title_text)}/{MAX_TITLE_CHARS}")

        st.markdown("### 📄 Descrição")
        st.text_area(
            "Descrição (editável)",
            key="desc_text",
            height=320,
            help="Você pode editar direto aqui; comandos com 'descrição' mexem aqui.",
        )
        # sincroniza o draft com o que o usuário digitou nos campos
        d.title = fix_mojibake(st.session_state.title_text)
        d.description = fix_mojibake(st.session_state.desc_text)
        st.session_state.draft = d


    # Comandos
    st.divider()
    st.markdown("### 🧠 Comandos (título e/ou descrição)")
    st.caption('Exemplos: "remove o 3599535580 do título"; "remove a letra M que está sozinha do título"; '
               '"Troca LEDVANCE do começo pro final e remove E27, também abrevia Lâmpada para Lamp". '
               'Para descrição, inclua a palavra "descrição" no comando.')

    st.text_input("Digite um comando e aperte Aplicar", key="cmd_in")
    st.button("Aplicar comandos", on_click=on_apply_commands)

    # Imagens
    st.divider()
    st.markdown("### 🖼️ Imagens")

    img_cols = st.columns([1.5, 2.5])
    with img_cols[0]:
        st.write("**Upload**")
        files = st.file_uploader(
            "Envie imagens apenas PNG",
            type=["png"],
            accept_multiple_files=True,
            key="img_uploader",
        )
        if st.button("Salvar imagens neste SKU"):
            if not d.codigo:
                st.error("Sem código no draft. Informe um código antes.")
            elif files:
                saved, errors = save_uploaded_images(d.codigo, files)

                if saved:
                    st.success(f"{saved} imagem(ns) salva(s) no padrão {d.codigo}_N.png.")

                if errors:
                    st.error("Algumas imagens foram recusadas:")
                    for e in errors:
                        st.write(f"• {e}")

                st.rerun()
            else:
                st.warning("Nenhuma imagem selecionada.")

    with img_cols[1]:
        st.write("**Imagens salvas para este SKU**")
        imgs = list_images(d.codigo)
        if not imgs:
            st.info("Nenhuma imagem salva ainda.")
        else:
            for p in imgs:
                c1, c2 = st.columns([3, 1])
                with c1:
                    st.image(str(p), caption=p.name, use_container_width=True)
                with c2:
                    if st.button("Remover", key=f"del_{p.as_posix()}"):
                        delete_image(p)
                        st.rerun()

    # Logs
    st.divider()
    st.markdown("### 🧾 Logs / decisões")
    if d.logs:
        for l in d.logs[-50:]:
            st.write(f"• {l}")
    else:
        st.write("—")

    # Download JSON
    st.divider()
    out = {
        "codigo": d.codigo,
        "brand": d.brand,
        "title": d.title,
        "description": d.description,
        "source_url": d.source_url,
        "global_category": d.global_category,
    }
    
    st.download_button(
        "⬇️ Baixar JSON",
        data=json.dumps(out, ensure_ascii=False, indent=2).encode("utf-8"),
        file_name=f"{d.codigo or 'anuncio'}.json",
        mime="application/json",
    )

if __name__ == "__main__":
    main()
