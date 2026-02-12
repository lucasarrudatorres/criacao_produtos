from __future__ import annotations

import re
import argparse
from dataclasses import dataclass, field
from typing import Dict, Any, Optional, Tuple, List

import pandas as pd


# =========================
# CONFIG / REGRAS DO MVP
# =========================

MAX_TITLE_CHARS = 60

PROIBIDAS_TITULO = {
    "original", "premium", "top", "promoção", "promocao", "oferta", "grátis", "gratis"
}

# Tentativas comuns de colunas (ajuste conforme seu excel)
SKU_COLUMNS = ["SKU", "Sku", "Código", "Codigo", "Cod", "Cód.", "COD", "Código do Produto", "Produto"]
NAME_COLUMNS = ["Nome", "NOME", "Descrição", "Descricao", "Descrição do Produto", "Descricao do Produto", "Titulo"]
BRAND_COLUMNS = ["Marca", "MARCA"]
FAMILY_COLUMNS = ["Familia", "Família", "FAMILIA", "Linha", "Categoria", "Classe"]
GTIN_COLUMNS = ["GTIN", "EAN", "Codigo de Barras", "Código de Barras", "CodBarras", "BarCode"]
DESC_COLUMNS = ["Descrição curta", "Descricao curta", "DESC_CURTA", "DescricaoCurta", "Resumo", "Short Description"]

# Dimensões/peso - tenta achar qualquer uma dessas
DIM_COLS = {
    "comprimento": ["Comprimento", "Comprimento do produto", "Comprimento (mm)", "Length", "COMP"],
    "largura": ["Largura", "Largura do produto", "Largura (mm)", "Width", "LARG"],
    "altura": ["Altura", "Altura do produto", "Altura (mm)", "Height", "ALT"],
    "espessura": ["Espessura", "Espessura do produto", "Espessura (mm)"],
    "peso_liq": ["Peso Líquido", "Peso Liquido", "Peso (kg)", "Peso", "PESO"],
    "peso_bruto": ["Peso Bruto", "Peso bruto"],
}

# Descritores
DESCRITOR_COLS = [
    "Descritor",
    "Descritor pré-definido - 1", "Descritor pré-definido - 2", "Descritor pré-definido - 3",
    "Descritor pre-definido - 1", "Descritor pre-definido - 2", "Descritor pre-definido - 3"
]


# =========================
# UTIL BÁSICO
# =========================

def normalize_str(s: str) -> str:
    s = (s or "").strip()
    return re.sub(r"\s+", " ", s)

def normalize_keep_newlines(s: str) -> str:
    """Normaliza espaços preservando quebras de linha."""
    s = (s or "").replace("\r\n", "\n").replace("\r", "\n")
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in s.split("\n")]
    # remove vazias no começo/fim
    while lines and lines[0] == "":
        lines.pop(0)
    while lines and lines[-1] == "":
        lines.pop()
    return "\n".join(lines)

def strip_quotes(s: str) -> str:
    s = normalize_str(s)
    if (s.startswith('"') and s.endswith('"')) or (s.startswith("'") and s.endswith("'")):
        return s[1:-1].strip()
    return s

def find_first_col(df: pd.DataFrame, candidates: List[str]) -> Optional[str]:
    cols_lower = {c.lower(): c for c in df.columns}
    for cand in candidates:
        if cand.lower() in cols_lower:
            return cols_lower[cand.lower()]
    return None

def find_any_dim_col(df: pd.DataFrame, names: List[str]) -> Optional[str]:
    cols_lower = {c.lower(): c for c in df.columns}
    for n in names:
        if n.lower() in cols_lower:
            return cols_lower[n.lower()]
    return None

def safe_get(row: pd.Series, col: Optional[str]) -> str:
    if not col:
        return ""
    v = row.get(col, "")
    if pd.isna(v):
        return ""
    return normalize_str(str(v))

def title_case_keep_acronyms(text: str) -> str:
    return normalize_str(text)

def parse_position(cmd_low: str) -> str:
    # retorna "inicio" ou "final" (default final)
    if re.search(r"\b(no|na)?\s*(in[ií]cio|come[cç]o)\b", cmd_low):
        return "inicio"
    if re.search(r"\b(no|na)?\s*(final|fim)\b", cmd_low):
        return "final"
    return "final"

def parse_case_directive(cmd_low: str) -> str:
    """
    retorna: "first_upper" | "upper" | "lower" | "none"
    """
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

def remove_position_phrases(s: str) -> str:
    s = re.sub(r"\b(no|na)?\s*(final|fim)\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\b(no|na)?\s*(in[ií]cio|come[cç]o)\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\b(do|da)?\s*t[ií]tulo\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\b(da|do)?\s*descri[cç][aã]o\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\bdescricao\b", "", s, flags=re.IGNORECASE)
    return normalize_str(s)

def contains_token_ci(text: str, token: str) -> bool:
    if not token:
        return False
    return re.search(rf"(?i)\b{re.escape(token)}\b", text) is not None


# =========================
# TEXTO: REMOVE/REPLACE
# =========================

def remove_ci(text: str, needle: str) -> str:
    """Remove substring (case-insensitive) e normaliza espaços (1 linha)."""
    if not needle:
        return normalize_str(text)
    return normalize_str(re.sub(re.escape(needle), "", text, flags=re.IGNORECASE))

def replace_ci(text: str, old: str, new: str) -> str:
    """Substitui substring (case-insensitive) e normaliza espaços (1 linha)."""
    if not old:
        return normalize_str(text)
    return normalize_str(re.sub(re.escape(old), new, text, flags=re.IGNORECASE))

def remove_token_word_ci(text: str, token: str) -> str:
    """Remove token como palavra (não substring)."""
    if not token:
        return text
    out = re.sub(rf"(?i)\b{re.escape(token)}\b", "", text)
    return normalize_str(out)

def remove_duplicates_keep_order(title: str) -> str:
    parts = title.split()
    seen = set()
    out = []
    for p in parts:
        key = p.lower()
        if key in seen:
            continue
        seen.add(key)
        out.append(p)
    return normalize_str(" ".join(out))

def remove_single_letter_tokens(title: str, allow: Optional[set] = None) -> str:
    """Remove tokens de 1 letra (ex: 'M') que geralmente não fazem sentido no título."""
    allow = {a.lower() for a in (allow or set())}
    parts = title.split()
    out = []
    for p in parts:
        if len(p) == 1 and p.isalpha() and p.lower() not in allow:
            continue
        out.append(p)
    return normalize_str(" ".join(out))

def format_brand(brand: str) -> str:
    b = normalize_str(brand)
    if not b:
        return b
    # Se tudo em maiúsculo, vira "Ledvance"
    if b.isupper():
        return b[:1].upper() + b[1:].lower()
    # Se várias palavras, capitaliza
    words = b.split()
    if len(words) > 1:
        return " ".join(w[:1].upper() + w[1:].lower() for w in words if w)
    return b

def move_brand_to_end(title: str, brand: str) -> str:
    """Tira a marca de onde estiver (como substring) e coloca UMA vez no final."""
    if not brand:
        return title
    t = remove_ci(title, brand)
    t = normalize_str(t)
    if t:
        return normalize_str(f"{t} {brand}")
    return brand

def split_multi_commands(cmd: str) -> List[str]:
    """Divide '... e ... , ... ; ... também ...' em subcomandos."""
    s = normalize_str(cmd)
    s = re.sub(r"\s+(tamb[eé]m)\s+", " | ", s, flags=re.IGNORECASE)
    s = s.replace(";", " | ").replace(",", " | ")
    s = re.sub(r"\s+e\s+", " | ", s, flags=re.IGNORECASE)
    parts = [normalize_str(p) for p in s.split("|")]
    return [p for p in parts if p]


# =========================
# DESCRIÇÃO: EDIÇÃO (preserva \n)
# =========================

def apply_text_edit(text: str, cmd: str, logs: List[str], what: str = "texto") -> str:
    cmd_low = cmd.lower().strip()
    out = text

    # remover "/"
    if "/" in cmd and (("tira" in cmd_low) or ("remove" in cmd_low) or ("sem" in cmd_low)):
        out2 = out.replace("/", " ")
        out2 = normalize_keep_newlines(out2) if what == "descrição" else normalize_str(out2)
        if out2 != out:
            out = out2
            logs.append(f'Ajuste ({what}): removi "/" .')

    # remover algo (substring)
    m = re.search(
        r"(tira|tirar|remove|remover|retira|retirar|apaga|apagar|exclui|excluir)\s+(o|a|os|as)?\s*['\"]?(.+?)['\"]?\s*(da|do|das|dos)?\s*(descri[cç][aã]o|descricao|t[ií]tulo)?$",
        cmd_low, flags=re.IGNORECASE
    )
    if m:
        target = normalize_str(m.group(3))
        target = re.sub(r"\b(do|da|dos|das|no|na|nos|nas|descricao|descrição|titulo|título)\b", "", target, flags=re.IGNORECASE).strip()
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

    # trocar/substituir (com "G maiúsculo" etc)
    m2 = re.search(
        r"(troca|trocar|substitui|substituir|altera|alterar)\s+['\"]?(.+?)['\"]?\s+(por)\s+['\"]?(.+?)['\"]?$",
        cmd, flags=re.IGNORECASE
    )
    if m2:
        old = strip_quotes(normalize_str(m2.group(2)))
        new_raw = strip_quotes(normalize_str(m2.group(4)))

        case_mode = parse_case_directive(new_raw.lower())
        new_clean = remove_case_phrases(new_raw)
        new_clean = remove_position_phrases(new_clean)
        new_clean = strip_quotes(new_clean)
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

    # abrevia X para Y
    m_ab = re.search(r"\b(abrevia|abreviar)\b\s+['\"]?(.+?)['\"]?\s+(para|pra)\s+['\"]?(.+?)['\"]?$", cmd, flags=re.IGNORECASE)
    if m_ab:
        old = strip_quotes(normalize_str(m_ab.group(2)))
        new_raw = strip_quotes(normalize_str(m_ab.group(4)))
        case_mode = parse_case_directive(new_raw.lower())
        new_final = apply_case(remove_case_phrases(new_raw), case_mode)
        if what == "descrição":
            out2 = re.sub(re.escape(old), new_final, out, flags=re.IGNORECASE)
            out2 = normalize_keep_newlines(out2)
        else:
            out2 = replace_ci(out, old, new_final)
        if out2.lower() != out.lower():
            out = out2
            logs.append(f'Ajuste ({what}): abreviação "{old}" -> "{new_final}".')

    # adicionar/colocar/incluir (inicio/final) + caixa
    if re.search(r"\b(adiciona|adicionar|coloca|colocar|inclui|incluir)\b", cmd_low):
        m_add = re.search(r"\b(adiciona|adicionar|coloca|colocar|inclui|incluir)\b\s+(.+)$", cmd, flags=re.IGNORECASE)
        if m_add:
            payload = normalize_str(m_add.group(2))

            where = parse_position(payload.lower())
            case_mode = parse_case_directive(payload.lower())

            target = payload
            target = remove_position_phrases(target)
            target = remove_case_phrases(target)
            target = strip_quotes(target)

            target = apply_case(target, case_mode)

            if target:
                if what == "descrição":
                    if where == "inicio":
                        out = normalize_keep_newlines(f"{target}\n{out}")
                        logs.append(f'Ajuste ({what}): adicionei "{target}" no início.')
                    else:
                        out = normalize_keep_newlines(f"{out}\n{target}")
                        logs.append(f'Ajuste ({what}): adicionei "{target}" no final.')
                else:
                    # título (1 linha)
                    if where == "inicio":
                        out = normalize_str(f"{target} {out}")
                        logs.append(f'Ajuste ({what}): adicionei "{target}" no início.')
                    else:
                        out = normalize_str(f"{out} {target}")
                        logs.append(f'Ajuste ({what}): adicionei "{target}" no final.')

    return out


# =========================
# EXTRAÇÃO DE ATRIBUTOS
# =========================

@dataclass
class Extracted:
    potencia_w: Optional[int] = None
    temp_k: Optional[int] = None
    tensao_v: Optional[str] = None  # "110V", "220V", "BIVOLT"
    lumens: Optional[int] = None
    soquete: Optional[str] = None   # "E27", "E14", etc.
    formato: Optional[str] = None   # "Bulbo", "Globo", "Refletor", etc.
    ip: Optional[str] = None        # "IP65"
    dimerizavel: bool = False
    cor_luz: Optional[str] = None   # "Branco Quente", "Branco Frio", etc.

def extract_from_text(text: str) -> Extracted:
    t = (text or "")
    t_norm = " " + t.upper() + " "

    ex = Extracted()

    m = re.search(r"\b(\d{1,4})\s*W\b", t_norm)
    if m:
        ex.potencia_w = int(m.group(1))

    m = re.search(r"\b(\d{4})\s*K\b", t_norm)
    if m:
        ex.temp_k = int(m.group(1))

    if re.search(r"\bBI\s*VOLT\b|\bBIVOLT\b", t_norm):
        ex.tensao_v = "BIVOLT"
    else:
        m = re.search(r"\b(110|127|220)\s*V\b", t_norm)
        if m:
            ex.tensao_v = f"{m.group(1)}V"

    m = re.search(r"\b(\d{2,5})\s*LM\b", t_norm)
    if m:
        ex.lumens = int(m.group(1))

    m = re.search(r"\bE\s?(\d{2})\b", t_norm)
    if m:
        ex.soquete = f"E{m.group(1)}"

    m = re.search(r"\bIP\s?(\d{2})\b", t_norm)
    if m:
        ex.ip = f"IP{m.group(1)}"

    if re.search(r"\bDIMERIZ", t_norm) or re.search(r"\bDIMMABLE\b", t_norm):
        ex.dimerizavel = True

    if " GLOBO " in t_norm:
        ex.formato = "Globo"
    elif " BULBO " in t_norm:
        ex.formato = "Bulbo"
    elif " BOLINHA " in t_norm:
        ex.formato = "Bolinha"
    elif " TUBULAR " in t_norm or " TUBO " in t_norm:
        ex.formato = "Tubular"
    elif " REFLETOR " in t_norm:
        ex.formato = "Refletor"

    if "LUZ QUENTE" in t_norm:
        ex.cor_luz = "Branco Quente"
    elif "LUZ FRIA" in t_norm:
        ex.cor_luz = "Branco Frio"
    elif "LUZ NEUTRA" in t_norm:
        ex.cor_luz = "Branco Neutro"

    return ex

def infer_family(name: str, family_field: str) -> str:
    blob = f"{family_field} {name}".upper()
    if "REFLETOR" in blob:
        return "REFLETOR"
    if "LAMP" in blob or "LÂMP" in blob:
        return "LAMPADA"
    return "OUTRO"

def cor_luz_from_descritores(descritores: List[str]) -> Optional[str]:
    blob = " ".join([d.upper() for d in descritores if d])
    if "BRANCO-QUENTE" in blob or "BRANCO QUENTE" in blob or "2700K" in blob or "3000K" in blob:
        return "Branco Quente"
    if "BRANCO-FRIO" in blob or "BRANCO FRIO" in blob or "6500K" in blob:
        return "Branco Frio"
    if "NEUTRO" in blob or "4000K" in blob:
        return "Branco Neutro"
    return None


# =========================
# TÍTULO: GERAÇÃO + ENCURTAR INTELIGENTE
# =========================

def clean_title_tokens(tokens: List[str]) -> List[str]:
    out = []
    for tok in tokens:
        tok_norm = normalize_str(tok)
        if not tok_norm:
            continue
        if tok_norm.lower() in PROIBIDAS_TITULO:
            continue
        out.append(tok_norm)
    return out

def token_priority(tok: str) -> int:
    """Menor = menos importante (remove primeiro)."""
    u = tok.upper()
    if re.fullmatch(r"IRC\d+", u):
        return 1
    if re.fullmatch(r"IP\d+", u):
        return 2
    if re.fullmatch(r"E\d{2}", u):  # E27
        return 3
    if re.fullmatch(r"\d{2,5}LM", u):
        return 4
    if re.fullmatch(r"\d{4}K", u):
        return 5
    if re.fullmatch(r"\d{1,4}W", u):
        return 6
    if u in {"BIVOLT", "110V", "127V", "220V"}:
        return 7
    return 50

def smart_shorten_title(title: str, limit: int = MAX_TITLE_CHARS) -> Tuple[str, List[str]]:
    logs: List[str] = []
    t = normalize_str(title)
    if len(t) <= limit:
        return t, logs

    parts = t.split()

    def join_len(tokens: List[str]) -> int:
        return len(" ".join(tokens))

    # 1) tenta remover 1 token que faça encaixe justo
    best = None
    for i, tok in enumerate(parts):
        cand = parts[:i] + parts[i+1:]
        if not cand:
            continue
        L = join_len(cand)
        if L <= limit:
            score = limit - L  # quanto sobrou
            prio = token_priority(tok)
            key = (score, prio)
            if best is None or key < best[0]:
                best = (key, cand, tok)

    if best is not None:
        _, cand, removed = best
        logs.append(f'Removi "{removed}" para caber melhor no limite.')
        return normalize_str(" ".join(cand)), logs

    # 2) tenta remover 2 tokens (resolve casos comuns)
    n = len(parts)
    best2 = None
    for i in range(n):
        for j in range(i + 1, n):
            cand = [parts[k] for k in range(n) if k not in {i, j}]
            if not cand:
                continue
            L = join_len(cand)
            if L <= limit:
                removed_a, removed_b = parts[i], parts[j]
                score = limit - L
                prio = min(token_priority(removed_a), token_priority(removed_b))
                key = (score, prio)
                if best2 is None or key < best2[0]:
                    best2 = (key, cand, f"{removed_a} + {removed_b}")

    if best2 is not None:
        _, cand, removed = best2
        logs.append(f'Removi "{removed}" para caber melhor no limite.')
        return normalize_str(" ".join(cand)), logs

    # 3) fallback: remove do fim
    while join_len(parts) > limit and len(parts) > 1:
        removed = parts.pop()
        logs.append(f'Removi "{removed}" do fim para caber no limite.')

    out = normalize_str(" ".join(parts))
    if len(out) > limit:
        out = out[:limit].rstrip()
        logs.append("Cortei caracteres no final (caso extremo).")
    return out, logs

def build_title_lampada(brand: str, ex: Extracted) -> str:
    tokens = ["Lampada", "Led"]  # sem acento aqui só pra ficar consistente
    if ex.formato:
        tokens.append(ex.formato)
    if ex.potencia_w is not None:
        tokens.append(f"{ex.potencia_w}W")
    if ex.temp_k is not None:
        tokens.append(f"{ex.temp_k}K")
    if ex.lumens is not None:
        tokens.append(f"{ex.lumens}Lm")
    if ex.soquete:
        tokens.append(ex.soquete)
    if ex.tensao_v:
        tokens.append(ex.tensao_v)
    if ex.ip:
        tokens.append(ex.ip)
    if ex.dimerizavel:
        tokens.append("Dim")

    tokens = clean_title_tokens(tokens)
    title = title_case_keep_acronyms(" ".join(tokens))
    # marca sempre no final (aplicada depois no pipeline geral)
    if brand:
        title = normalize_str(f"{title} {brand}")
    return title

def build_title_refletor(brand: str, ex: Extracted) -> str:
    tokens = ["Refletor", "Led"]
    if ex.potencia_w is not None:
        tokens.append(f"{ex.potencia_w}W")
    if ex.temp_k is not None:
        tokens.append(f"{ex.temp_k}K")
    if ex.lumens is not None:
        tokens.append(f"{ex.lumens}Lm")
    if ex.tensao_v:
        tokens.append(ex.tensao_v)
    if ex.ip:
        tokens.append(ex.ip)

    tokens = clean_title_tokens(tokens)
    title = title_case_keep_acronyms(" ".join(tokens))
    if brand:
        title = normalize_str(f"{title} {brand}")
    return title

def pad_title_to_limit(base_title: str, family: str, ex: Extracted, limit: int = MAX_TITLE_CHARS) -> Tuple[str, List[str]]:
    """
    Tenta aproximar o título de 60 caracteres adicionando características úteis,
    sem inventar, e sem passar do limite.
    """
    logs: List[str] = []
    title = normalize_str(base_title)
    if len(title) >= limit:
        return title, logs

    candidates: List[str] = []

    # ordem “do mais útil pro menos”, mas sem ferrar título
    if family in {"LAMPADA", "REFLETOR"}:
        if ex.ip and ex.ip.lower() not in title.lower():
            candidates.append(ex.ip)
        if ex.soquete and ex.soquete.lower() not in title.lower():
            candidates.append(ex.soquete)
        if ex.tensao_v and ex.tensao_v.lower() not in title.lower():
            candidates.append(ex.tensao_v)
        if ex.temp_k and f"{ex.temp_k}k".lower() not in title.lower():
            candidates.append(f"{ex.temp_k}K")
        if ex.lumens and "lm" not in title.lower():
            candidates.append(f"{ex.lumens}Lm")

    for c in candidates:
        c = normalize_str(c)
        if not c:
            continue
        trial = normalize_str(title + " " + c)
        if len(trial) <= limit:
            title = trial
            logs.append(f'Adicionei "{c}" para aproximar de {limit} caracteres.')
        if len(title) == limit:
            break

    return title, logs


# =========================
# DESCRIÇÃO: GERAÇÃO
# =========================

def headline_from_family(family: str) -> str:
    if family == "LAMPADA":
        return "ILUMINAÇÃO EFICIENTE E ECONÔMICA"
    if family == "REFLETOR":
        return "ILUMINAÇÃO FORTE E DURÁVEL"
    return "INFORMAÇÕES DO PRODUTO"

def story_from_family(family: str, brand: str, ex: Extracted) -> str:
    if family == "LAMPADA":
        bits = []
        bits.append("Produto ideal para iluminação residencial e comercial, com boa eficiência luminosa e baixo consumo.")
        if ex.temp_k:
            if ex.temp_k <= 3500:
                bits.append("Temperatura de cor mais aconchegante, indicada para ambientes de descanso e conforto visual.")
            elif ex.temp_k >= 6000:
                bits.append("Temperatura de cor mais branca/fria, indicada para áreas de trabalho e maior sensação de claridade.")
        if ex.dimerizavel:
            bits.append("Permite ajuste de intensidade quando utilizada com dimmer compatível.")
        if brand:
            bits.append(f"Marca: {brand}.")
        return "\n\n".join(bits)

    if family == "REFLETOR":
        bits = []
        bits.append("Refletor indicado para áreas externas e internas, oferecendo boa iluminação e praticidade na instalação.")
        if ex.ip:
            bits.append(f"Índice de proteção informado no produto: {ex.ip}.")
        if ex.temp_k:
            bits.append(f"Temperatura de cor: {ex.temp_k}K.")
        if brand:
            bits.append(f"Marca: {brand}.")
        return "\n\n".join(bits)

    return "Confira abaixo as informações técnicas do produto."

def format_info_tecnicas(brand: str, sku: str, gtin: str, ex: Extracted, extra: Dict[str, str]) -> str:
    lines = []
    if brand:
        lines.append(f"Marca: {brand}")
    if sku:
        lines.append(f"SKU/Código: {sku}")
    if gtin:
        lines.append(f"GTIN/EAN: {gtin}")

    if ex.potencia_w is not None:
        lines.append(f"Potência: {ex.potencia_w}W")
    if ex.tensao_v:
        lines.append(f"Tensão: {ex.tensao_v}")
    if ex.temp_k is not None:
        lines.append(f"Temperatura de cor: {ex.temp_k}K")
    if ex.cor_luz:
        lines.append(f"Cor da luz: {ex.cor_luz}")
    if ex.lumens is not None:
        lines.append(f"Fluxo luminoso: {ex.lumens} lm")
    if ex.soquete:
        lines.append(f"Soquete: {ex.soquete}")
    if ex.ip:
        lines.append(f"Índice de proteção: {ex.ip}")
    if ex.dimerizavel:
        lines.append("Dimerizável: Sim")

    for k, v in extra.items():
        if v:
            lines.append(f"{k}: {v}")

    return "\n".join(lines)

def format_dimensoes(dim: Dict[str, str]) -> str:
    lines = []
    mapping = {
        "comprimento": "Comprimento do produto",
        "largura": "Largura do produto",
        "altura": "Altura do produto",
        "espessura": "Espessura do produto",
        "peso_liq": "Peso Líquido",
        "peso_bruto": "Peso Bruto",
    }
    for key, label in mapping.items():
        v = dim.get(key, "")
        if v:
            lines.append(f"{label}: {v}")
    return "\n".join(lines)

def build_description(full_title: str, family: str, brand: str, sku: str, gtin: str,
                      ex: Extracted, dim: Dict[str, str], extra: Dict[str, str]) -> str:
    headline = headline_from_family(family)
    story = story_from_family(family, brand, ex)
    info = format_info_tecnicas(brand, sku, gtin, ex, extra)
    dims = format_dimensoes(dim)

    parts = []
    parts.append("Descrição")
    parts.append(full_title)
    parts.append("")
    parts.append(headline)
    parts.append("")
    parts.append(story)
    parts.append("")
    parts.append("Informações Técnicas")
    parts.append(info if info else "—")
    parts.append("")
    parts.append("Dimensões")
    parts.append(dims if dims else "—")

    return "\n".join(parts)


# =========================
# CATÁLOGO
# =========================

@dataclass
class Product:
    sku: str
    name: str
    brand: str
    family_field: str
    gtin: str
    desc_short: str
    descritores: List[str] = field(default_factory=list)
    dim: Dict[str, str] = field(default_factory=dict)
    raw: Dict[str, Any] = field(default_factory=dict)

def load_catalog(path: str) -> pd.DataFrame:
    df = pd.read_excel(path, engine="openpyxl")
    df.columns = [normalize_str(str(c)) for c in df.columns]
    return df

def normalize_sku_input(s: str) -> str:
    s = normalize_str(s).upper()
    s = s.replace("SKU", "").strip()
    return s

def find_product_row(df: pd.DataFrame, sku: str) -> Optional[pd.Series]:
    sku_col = find_first_col(df, SKU_COLUMNS)
    if not sku_col:
        raise ValueError(f"Não achei coluna de SKU. Ajuste SKU_COLUMNS. Colunas atuais: {list(df.columns)[:30]}...")

    sku_in = normalize_sku_input(sku)

    series = df[sku_col].astype(str).str.strip().str.upper()
    mask = series == sku_in
    if mask.any():
        return df[mask].iloc[0]

    digits_in = re.sub(r"\D", "", sku_in)
    if digits_in:
        series_digits = series.str.replace(r"\D", "", regex=True)
        mask2 = series_digits == digits_in
        if mask2.any():
            return df[mask2].iloc[0]

    return None

def row_to_product(df: pd.DataFrame, row: pd.Series) -> Product:
    sku_col = find_first_col(df, SKU_COLUMNS)
    name_col = find_first_col(df, NAME_COLUMNS)
    brand_col = find_first_col(df, BRAND_COLUMNS)
    family_col = find_first_col(df, FAMILY_COLUMNS)
    gtin_col = find_first_col(df, GTIN_COLUMNS)
    desc_col = find_first_col(df, DESC_COLUMNS)

    sku = safe_get(row, sku_col)
    name = safe_get(row, name_col)
    brand = safe_get(row, brand_col)
    family_field = safe_get(row, family_col)
    gtin = safe_get(row, gtin_col)
    desc_short = safe_get(row, desc_col)

    descritores = []
    for c in DESCRITOR_COLS:
        col = find_first_col(df, [c])
        if col:
            v = safe_get(row, col)
            if v:
                descritores.append(v)

    dim = {}
    for key, candidates in DIM_COLS.items():
        col = find_any_dim_col(df, candidates)
        if col:
            v = safe_get(row, col)
            if v:
                dim[key] = v

    raw = {k: ("" if pd.isna(v) else v) for k, v in row.to_dict().items()}
    return Product(
        sku=sku, name=name, brand=brand, family_field=family_field,
        gtin=gtin, desc_short=desc_short, descritores=descritores, dim=dim, raw=raw
    )


# =========================
# SESSÃO / CHAT
# =========================

@dataclass
class Draft:
    sku: str
    family: str
    brand: str
    extracted: Extracted
    title: str
    description: str
    logs: List[str] = field(default_factory=list)

    # regra: por padrão marca no final
    brand_enforced: bool = True


def postprocess_title(title: str, d: Draft, logs: Optional[List[str]] = None) -> str:
    """Normaliza título com regras padrão."""
    title = normalize_str(title)

    # remove / e outros espaços estranhos
    title = title.replace("/", " ")
    title = normalize_str(title)

    # remove tokens 1 letra
    title2 = remove_single_letter_tokens(title)
    if title2 != title and logs is not None:
        logs.append('Padronização: removi tokens de 1 letra (ex: "M").')
    title = title2

    # remove duplicadas
    title = remove_duplicates_keep_order(title)

    # marca no final (se estiver ligado)
    if d.brand and d.brand_enforced:
        title = move_brand_to_end(title, d.brand)

    # encurta inteligente
    title, short_logs = smart_shorten_title(title, MAX_TITLE_CHARS)
    if logs is not None:
        logs.extend(short_logs)

    return title


def build_draft(p: Product) -> Draft:
    family = infer_family(p.name, p.family_field)

    # marca formatada (Ledvance, Philips, Osram...)
    brand_fmt = format_brand(p.brand)

    combined = " ".join([p.name, p.desc_short] + p.descritores)
    ex = extract_from_text(combined)
    ex.cor_luz = cor_luz_from_descritores(p.descritores) or ex.cor_luz

    if family == "LAMPADA":
        base_title = build_title_lampada(brand_fmt, ex)
    elif family == "REFLETOR":
        base_title = build_title_refletor(brand_fmt, ex)
    else:
        # geral: usa nome do produto + marca no final
        base_title = title_case_keep_acronyms(" ".join(clean_title_tokens([p.name, brand_fmt])))

    logs: List[str] = []

    # 1) pad (tenta chegar perto de 60 sem passar)
    padded, pad_logs = pad_title_to_limit(base_title, family, ex, MAX_TITLE_CHARS)
    logs.extend(pad_logs)

    # 2) pós-processamento padrão (marca no final, remove M solto, etc)
    d0 = Draft(
        sku=p.sku,
        family=family,
        brand=brand_fmt,
        extracted=ex,
        title=padded,
        description="",
        logs=[],
        brand_enforced=True
    )
    final_title = postprocess_title(padded, d0, logs=logs)

    # descrição
    full_title_for_desc = normalize_str(p.name)
    extra = {}
    desc = build_description(
        full_title=full_title_for_desc,
        family=family,
        brand=brand_fmt,
        sku=p.sku,
        gtin=p.gtin,
        ex=ex,
        dim=p.dim,
        extra=extra
    )

    return Draft(
        sku=p.sku,
        family=family,
        brand=brand_fmt,
        extracted=ex,
        title=final_title,
        description=desc,
        logs=logs,
        brand_enforced=True
    )


def chars_info(s: str) -> str:
    return f"{len(s)}/{MAX_TITLE_CHARS}"

def print_draft(d: Draft) -> None:
    ex = d.extracted
    print("\n" + "🔍 Análise do produto")
    print(f"- Família: {d.family}")
    if ex.formato: print(f"- Formato: {ex.formato}")
    if ex.potencia_w is not None: print(f"- Potência: {ex.potencia_w}W")
    if ex.temp_k is not None: print(f"- Temperatura: {ex.temp_k}K")
    if ex.tensao_v: print(f"- Tensão: {ex.tensao_v}")
    if ex.lumens is not None: print(f"- Lúmens: {ex.lumens}lm")
    if ex.soquete: print(f"- Soquete: {ex.soquete}")
    if ex.ip: print(f"- IP: {ex.ip}")
    if ex.dimerizavel: print(f"- Dimerizável: Sim")
    if ex.cor_luz: print(f"- Cor luz: {ex.cor_luz}")

    print("\n📝 Título sugerido (" + chars_info(d.title) + "):")
    print(d.title)

    print("\n📄 Descrição sugerida:")
    print(d.description)

    if d.logs:
        print("\n📌 Observações:")
        for l in d.logs:
            print(f"- {l}")

    print("\n❓ Posso prosseguir ou deseja ajustes? (ex: 'ajuste titulo: ...' | 'troca X por Y' | '... e ...')")


# =========================
# AJUSTES (título + descrição) com múltiplas ações
# =========================

def apply_one_title_command(d: Draft, title: str, cmd: str) -> Tuple[str, bool]:
    """
    Aplica UM subcomando no título.
    Retorna (novo_title, brand_enforced_changed?)
    """
    cmd_low = cmd.lower().strip()
    brand_flag_changed = False

    # liga/desliga regra da marca
    if re.search(r"\bsem\s+marca\b", cmd_low):
        if d.brand_enforced:
            d.brand_enforced = False
            d.logs.append("Ajuste: desativei a regra de marca obrigatória no título (sem marca).")
            brand_flag_changed = True

    if ("marca" in cmd_low and "final" in cmd_low) or ("marca" in cmd_low and "fim" in cmd_low):
        if not d.brand_enforced:
            d.brand_enforced = True
            brand_flag_changed = True
        if d.brand:
            title = move_brand_to_end(title, d.brand)
            d.logs.append("Ajuste: movi a marca para o final (uma vez).")

    # remover "/" explicitamente
    if "/" in cmd:
        title2 = title.replace("/", " ")
        title2 = normalize_str(title2)
        if title2.lower() != title.lower():
            title = title2
            d.logs.append('Ajuste: removi "/" do título.')

    # "remove a letra M que está sozinha"
    m_lonely = re.search(r"\bletra\s+['\"]?([a-zA-Z])['\"]?\b.*\bsozinha\b", cmd_low)
    if m_lonely:
        letter = m_lonely.group(1)
        before = title
        title = remove_single_letter_tokens(title) if not letter else normalize_str(re.sub(rf"(?i)\b{re.escape(letter)}\b", "", title))
        title = normalize_str(title)
        if title != before:
            d.logs.append(f'Ajuste: removi a letra "{letter}" quando estava sozinha no título.')

    # remover algo (token como palavra)
    m_rm = re.search(r"(tira|tirar|remove|remover|retira|retirar|apaga|apagar|exclui|excluir)\s+(o|a|os|as)?\s*['\"]?(.+?)['\"]?\s*(do|da|dos|das)?\s*(t[ií]tulo)?$", cmd_low, flags=re.IGNORECASE)
    if m_rm:
        target = normalize_str(m_rm.group(3))
        target = re.sub(r"\b(do|da|dos|das|no|na|nos|nas|titulo|título)\b", "", target, flags=re.IGNORECASE).strip()
        target = strip_quotes(target)
        if target:
            # se removeu a marca, desliga regra (pra não recolocar automaticamente)
            if d.brand and target.lower() == d.brand.lower():
                d.brand_enforced = False
                brand_flag_changed = True
                d.logs.append("Ajuste: você removeu a marca; vou parar de recolocar automaticamente (até você pedir).")

            before = title
            title2 = remove_token_word_ci(title, target)
            if title2.lower() != before.lower():
                title = title2
                d.logs.append(f'Ajuste: removi "{target}" do título.')
            else:
                # fallback: tenta substring
                title2 = remove_ci(title, target)
                if title2.lower() != before.lower():
                    title = title2
                    d.logs.append(f'Ajuste: removi "{target}" do título (substring).')
                else:
                    d.logs.append(f'Não achei "{target}" no título para remover.')

    # trocar/substituir
    m2 = re.search(r"(troca|trocar|substitui|substituir|altera|alterar)\s+['\"]?(.+?)['\"]?\s+(por)\s+['\"]?(.+?)['\"]?$", cmd, flags=re.IGNORECASE)
    if m2:
        old = strip_quotes(normalize_str(m2.group(2)))
        new_raw = strip_quotes(normalize_str(m2.group(4)))

        case_mode = parse_case_directive(new_raw.lower())
        new_clean = remove_case_phrases(new_raw)
        new_clean = remove_position_phrases(new_clean)
        new_clean = strip_quotes(new_clean)
        new_final = apply_case(new_clean, case_mode)

        before = title
        title2 = re.sub(rf"(?i)\b{re.escape(old)}\b", new_final, title)  # tenta word
        if title2.lower() == before.lower():
            title2 = re.sub(re.escape(old), new_final, title, flags=re.IGNORECASE)  # substring
        title2 = normalize_str(title2)

        if title2.lower() != before.lower():
            title = title2
            d.logs.append(f'Ajuste: troquei "{old}" por "{new_final}" no título.')
        else:
            d.logs.append(f'Não achei "{old}" no título para trocar.')

    # abrevia X para Y
    m_ab = re.search(r"\b(abrevia|abreviar)\b\s+['\"]?(.+?)['\"]?\s+(para|pra)\s+['\"]?(.+?)['\"]?$", cmd, flags=re.IGNORECASE)
    if m_ab:
        old = strip_quotes(normalize_str(m_ab.group(2)))
        new_raw = strip_quotes(normalize_str(m_ab.group(4)))
        case_mode = parse_case_directive(new_raw.lower())
        new_final = apply_case(remove_case_phrases(new_raw), case_mode)

        before = title
        title2 = re.sub(rf"(?i)\b{re.escape(old)}\b", new_final, title)
        title2 = normalize_str(title2)
        if title2.lower() != before.lower():
            title = title2
            d.logs.append(f'Ajuste: abreviação "{old}" -> "{new_final}" no título.')

    # adicionar (inicio/final) + caixa
    if re.search(r"\b(adiciona|adicionar|coloca|colocar|inclui|incluir)\b", cmd_low):
        m_add = re.search(r"\b(adiciona|adicionar|coloca|colocar|inclui|incluir)\b\s+(.+)$", cmd, flags=re.IGNORECASE)
        if m_add:
            payload = normalize_str(m_add.group(2))

            where = parse_position(payload.lower())
            case_mode = parse_case_directive(payload.lower())

            target = payload
            target = remove_position_phrases(target)
            target = remove_case_phrases(target)
            target = strip_quotes(target)

            # se pedir "a marca", religa e usa a marca formatada
            if d.brand and re.fullmatch(r"(?i)(a\s+)?marca", target):
                d.brand_enforced = True
                brand_flag_changed = True
                target = d.brand

            target = apply_case(target, case_mode)

            if target:
                # se for a marca, religa regra
                if d.brand and target.lower() == d.brand.lower():
                    d.brand_enforced = True
                    brand_flag_changed = True

                if contains_token_ci(title, target):
                    d.logs.append(f'Ajuste: "{target}" já estava no título (não dupliquei).')
                else:
                    if where == "inicio":
                        title = normalize_str(f"{target} {title}")
                        d.logs.append(f'Ajuste: adicionei "{target}" no início do título.')
                    else:
                        title = normalize_str(f"{title} {target}")
                        d.logs.append(f'Ajuste: adicionei "{target}" no final do título.')

    # pedido “preencher/chegar em 60”
    if any(x in cmd_low for x in ["60", "caracter", "preencher", "chegar em 60", "completar"]):
        # tenta pad (não inventa; só usa coisas extraídas)
        padded, pad_logs = pad_title_to_limit(title, d.family, d.extracted, MAX_TITLE_CHARS)
        if padded != title:
            title = padded
        d.logs.extend(pad_logs)

    return title, brand_flag_changed


def apply_adjustment(d: Draft, cmd: str) -> Draft:
    cmd_low_full = cmd.lower().strip()

    # Se tiver várias ações no mesmo pedido, processa em sequência
    subcmds = split_multi_commands(cmd) if ((" e " in cmd_low_full) or ("," in cmd) or (";" in cmd) or ("tamb" in cmd_low_full)) else [cmd]

    for one in subcmds:
        one_low = one.lower().strip()

        # Decide alvo: descrição ou título
        is_desc = ("descrição" in one_low) or ("descricao" in one_low)

        if is_desc:
            d.description = apply_text_edit(d.description, one, d.logs, what="descrição")
            continue

        # Caso não mencione nada, assume título (como seu fluxo atual)
        title = d.title
        title, _ = apply_one_title_command(d, title, one)

        # Pós-processamento sempre (remove M, marca final se ligado, limite 60)
        d.title = postprocess_title(title, d, logs=d.logs)

    return d


# =========================
# LOOP
# =========================

def chat_loop(df: pd.DataFrame) -> None:
    print("=== Gerador de Anúncios (MVP) ===")
    print("Comandos:")
    print("  criar <SKU>")
    print("  ajuste titulo: ...")
    print("  confirmar")
    print("  sair")
    print()
    print("Dicas de ajuste:")
    print('  - "troca X por Y" | "remove X do titulo" | "abrevia Lampada para Lamp"')
    print('  - múltiplos: "troca X por Y e remove E27 e abrevia Lampada para Lamp"')
    print('  - descrição: inclua "descricao" no texto, ex: "na descricao troca X por Y"')
    print()

    current: Optional[Draft] = None

    while True:
        try:
            user = input("> ").strip()
        except (KeyboardInterrupt, EOFError):
            print("\nSaindo.")
            break

        if not user:
            continue

        low = user.lower()

        if low in {"sair", "exit", "quit"}:
            print("Saindo.")
            break

        # aceita "cria o sku 20680" / "crie sku 20680"
        if re.match(r"^(cria|crie|criar)\b", low):
            m = re.search(r"(sku)?\s*([A-Za-z]*\s*\d+|\d+)$", user.strip(), flags=re.IGNORECASE)
            if m:
                sku = normalize_str(m.group(2))
                user = f"criar {sku}"
                low = user.lower()

        if low.startswith("criar "):
            sku = normalize_str(user.split(" ", 1)[1])
            row = find_product_row(df, sku)
            if row is None:
                print(f"Não encontrei SKU '{sku}'.")
                continue
            p = row_to_product(df, row)
            current = build_draft(p)
            print_draft(current)
            continue

        if low.startswith("ajuste"):
            if current is None:
                print("Nenhum anúncio em andamento. Use: criar <SKU>")
                continue
            current = apply_adjustment(current, user)
            print("\n✅ Ajuste aplicado.")
            print("\n📝 Título (" + chars_info(current.title) + "):")
            print(current.title)
            print("\nDeseja mais algum ajuste ou 'confirmar'?")
            continue

        if low == "confirmar":
            if current is None:
                print("Nada para confirmar. Use: criar <SKU>")
                continue
            print("\n✅ Confirmado! (MVP) Eu NÃO publico nada.")
            print("Você pode copiar e colar:")
            print("\n--- TÍTULO (" + chars_info(current.title) + ") ---")
            print(current.title)
            print("\n--- DESCRIÇÃO ---")
            print(current.description)
            print("\n(Quando vocês quiserem, a gente cria a exportação CSV/Excel e depois automatiza o HUB.)")
            continue

        # Se já tem draft e o usuário falou algo que parece ajuste (linguagem natural), tenta aplicar
        if current is not None:
            current = apply_adjustment(current, user)
            print("\n✅ Ajuste aplicado.")
            print("\n📝 Título (" + chars_info(current.title) + "):")
            print(current.title)
            print("\nDeseja mais algum ajuste ou 'confirmar'?")
        else:
            print("Comando não reconhecido. Use: criar <SKU> | confirmar | sair")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--file", required=True, help="Caminho do all_products.xlsx")
    args = ap.parse_args()

    df = load_catalog(args.file)
    chat_loop(df)


if __name__ == "__main__":
    main()