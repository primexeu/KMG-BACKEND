import io
import os
import re
import json
import math
import itertools
from datetime import datetime
import pandas as pd
import numpy as np
import pdfplumber
import streamlit as st
from dotenv import load_dotenv
load_dotenv()  # Load environment variables from .env file
import smtplib
import ssl
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
import requests
### ADDED: Imports for Excel styling
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

load_dotenv()

# ===========
# API KEY (static, no UI)
# ===========
# Note: Hardcoding keys is not recommended for production. Use Streamlit secrets or environment variables.
HARDCODED_OPENAI_API_KEY = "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"  # or use st.secrets / .env

# ===========
# Laravel API Configuration
# ===========
LARAVEL_API_URL = os.getenv('LARAVEL_API_URL', '')
LARAVEL_API_ENDPOINT = os.getenv('LARAVEL_API_ENDPOINT', '/api/upload-files')
LARAVEL_API_TOKEN = os.getenv('LARAVEL_API_TOKEN', '')
LARAVEL_USE_INTAKE = os.getenv('LARAVEL_USE_INTAKE', 'false').lower() in ('1', 'true', 'yes')
LARAVEL_SIGNATURE_KEY = os.getenv('LARAVEL_SIGNATURE_KEY', '')


# =========================
# --- PAGE / THEME ---
# =========================
st.set_page_config(page_title="Order ↔ AB Reconciler", page_icon="🧾", layout="wide")

# =========================
# --- SIDEBAR ---
# =========================
st.sidebar.title("Einstellungen")
model_name = st.sidebar.text_input("Modell", value="gpt-4o")
accept_threshold = st.sidebar.slider("Grenzwert für Cross-Code-Annahme", 0, 100, 55)

# =========================
# --- FILE UPLOADERS (PDFs only) ---
# =========================
st.title("🧩 Bestellung ↔ Auftragsbestätigung — PDFs → Positionen → Excel")
st.markdown("Lade **beide PDFs** hoch. Die App extrahiert Positionen, gleicht sie ab und exportiert einen sauberen Excel-Report.")

col_pdf1, col_pdf2 = st.columns(2)
with col_pdf1:
    order_pdf = st.file_uploader("Bestellung (PDF)", type=["pdf"], key="order_pdf")
with col_pdf2:
    ab_pdf = st.file_uploader("Auftragsbestätigung (PDF)", type=["pdf"], key="ab_pdf")

run = st.button("▶️ Vergleich starten", use_container_width=True)

# =========================
# --- OPENAI CLIENT HELPERS ---
# =========================
def _resolve_api_key() -> str:
    if HARDCODED_OPENAI_API_KEY:
        return HARDCODED_OPENAI_API_KEY.strip()
    try:
        k = st.secrets.get("openai_api_key", "")
        if k:
            return k.strip()
    except Exception:
        pass
    k = os.getenv("OPENAI_API_KEY", "")
    return k.strip()

def init_openai_client():
    api_key = _resolve_api_key()
    if not api_key:
        st.error(
            "Kein OpenAI-API-Key gefunden. Setze einen der folgenden Wege:\n"
            " • In HARDCODED_OPENAI_API_KEY (oben im Skript)\n"
            " • In .streamlit/secrets.toml als openai_api_key\n"
            " • In .env / Umgebung als OPENAI_API_KEY"
        )
        st.stop()
    try:
        import openai
        client = openai.OpenAI(api_key=api_key)
        return client
    except Exception as e:
        st.error(f"OpenAI-Client konnte nicht initialisiert werden: {e}")
        st.stop()

def gpt_json(client, system, user, model):
    resp = client.chat.completions.create(
        model=model,
        messages=[{"role": "system", "content": system}, {"role": "user", "content": user}],
        response_format={"type": "json_object"},
        temperature=0.0,
    )
    return json.loads(resp.choices[0].message.content)

def gpt_text(client, system, user, model):
    resp = client.chat.completions.create(
        model=model,
        messages=[{"role": "system", "content": system}, {"role": "user", "content": user}],
        temperature=0.0,
    )
    return resp.choices[0].message.content

# =========================
# --- CORE LOGIC ---
# =========================
def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip().lower().replace(" ", "_") for c in df.columns]

    # Erwartete Spalten (WG/Price nur in AB) + neue Felder
    for col in [
        'pos', 'typ_nr', 'a', 'stueck', 'breite', 'tiefe', 'hoehe',
        'artikeltext', 'wg', 'price', 'price_netto', 'kurzbezeichnung', 'page_no'
    ]:
        if col not in df.columns:
            df[col] = np.nan

    # mögliche Varianten → page_no
    if 'page_no' not in df.columns:
        for alt in ['page', 'page_nr', 'pageno']:
            if alt in df.columns:
                df['page_no'] = df[alt]
                break

    df['pos'] = df['pos'].astype(str).str.strip()
    df['typ_nr'] = df['typ_nr'].astype(str).str.strip()

    df['a'] = df['a'].astype(str).str.strip().str.lower()
    df['a'] = df['a'].replace({'left': 'l', 'right': 'r', 'links': 'l', 'rechts': 'r'})
    df['a'] = df['a'].replace({'l': 'L', 'r': 'R'})
    df['a'] = df['a'].where(df['a'].isin(['L', 'R']), np.nan)

    for col in ['stueck', 'breite', 'tiefe', 'hoehe']:
        df[col] = pd.to_numeric(df[col], errors='coerce')

    df['artikeltext'] = df['artikeltext'].astype(str).str.strip()
    df['kurzbezeichnung'] = df['kurzbezeichnung'].astype(str).str.strip()
    # Preise lassen wir als String (Komma/Punkt, Währung etc.)
    return df

def load_items_from_disk(order_pdf_filename: str):
    """
    Loads item data from Excel files.
    The order Excel filename is derived from the uploaded order PDF filename.
    The confirmation Excel filename is static ('order_confirmation.xlsx').
    """
    # Construct the order details Excel path from the PDF filename
    base_name, _ = os.path.splitext(order_pdf_filename)
    od_path = f"{base_name}.xlsx"
    oc_path = "order_confirmation.xlsx" # This remains static

    st.info(f"Suche nach Bestelldaten in: `{od_path}`")

    if os.path.exists(od_path) and os.path.exists(oc_path):
        df_order = normalize_columns(pd.read_excel(od_path))
        df_conf  = normalize_columns(pd.read_excel(oc_path))
        df_order['_src'] = 'order'
        df_conf['_src'] = 'confirmation'
        return df_order, df_conf
    return None, None

def demo_items():
    df_order = pd.DataFrame([
        {"pos":"2","typ_nr":"115","stueck":1,"a":"L","breite":10,"artikeltext":"US-Passleiste Demo","kurzbezeichnung":"UPK10","page_no":1},
        {"pos":"7","typ_nr":"22009","stueck":1,"a":"L","breite":40,"artikeltext":"Unterschrank Demo","kurzbezeichnung":"US40","page_no":1},
    ])
    df_conf = pd.DataFrame([
        {"pos":"1.1","typ_nr":"115","stueck":1,"a":"R","breite":25,"tiefe":561,"hoehe":720,"artikeltext":"Passleiste 25 x 561 x 720","wg":"M","price":"46","price_netto":"","kurzbezeichnung":"UPK10","page_no":2},
        {"pos":"1.3","typ_nr":"22009","stueck":1,"a":"L","breite":400,"tiefe":561,"hoehe":720,"artikeltext":"Unterschrank 400 x 561 x 720","wg":"M","price":"459","price_netto":"","kurzbezeichnung":"US40","page_no":2},
    ])
    df_order = normalize_columns(df_order); df_order['_src'] = 'order'
    df_conf  = normalize_columns(df_conf);  df_conf['_src']  = 'confirmation'
    return df_order, df_conf

def serialize_row_for_gpt(row: pd.Series, tag: str):
    def s(v):
        if pd.isna(v):
            return None
        return float(v) if isinstance(v, (int, float, np.integer, np.floating)) else str(v)
    return {
        "tag": tag,
        "typ_nr": s(row.get('typ_nr')),
        "stueck": s(row.get('stueck')),
        "a": s(row.get('a')),
        "artikeltext": s(row.get('artikeltext')),
        "breite": s(row.get('breite')),
        "tiefe": s(row.get('tiefe')),
        "hoehe": s(row.get('hoehe')),
    }

# ---------- Utility: comparisons & detailed reasons ----------
### MODIFIED: Added a tolerance parameter to check for differences up to 3mm.
def are_dimensions_equal(v1, v2, tolerance=3.0):
    """Checks if two dimension values are numerically equal within a given tolerance."""
    if pd.isna(v1) or pd.isna(v2):
        return True # Treat missing value as non-conflicting
    try:
        x = float(v1)
        y = float(v2)
    except (ValueError, TypeError):
        return str(v1) == str(v2) # Fallback for non-numeric strings
    
    # Check if the absolute difference is within the tolerance
    return abs(x - y) <= tolerance

def is_special_cuttable_item(orow: dict, crow: dict) -> bool:
    """Checks if the item is a type that can be ordered smaller."""
    order_text = str(orow.get('artikeltext', '')).lower()
    conf_text = str(crow.get('artikeltext', '')).lower()
    special_keywords = ['besteckeinsatz', 'passleiste']
    for keyword in special_keywords:
        if keyword in order_text or keyword in conf_text:
            return True
    return False

def is_passleiste(orow: dict, crow: dict) -> bool:
    """Checks if the item is a 'Passleiste' where L/R doesn't matter."""
    order_text = str(orow.get('artikeltext', '')).lower()
    conf_text = str(crow.get('artikeltext', '')).lower()
    return 'passleiste' in order_text or 'passleiste' in conf_text

def fmt_num(v, unit="mm"):
    if pd.isna(v):
        return "—"
    try:
        f = float(v)
        if f.is_integer():
            s = f"{int(f)}"
        else:
            s = f"{f}"
        return f"{s} {unit}"
    except Exception:
        return str(v)

### MODIFIED: This function now uses the new are_dimensions_equal with tolerance.
def build_detailed_reason(orow: dict, crow: dict) -> str:
    """Create a precise, compact reason describing exactly which fields differ."""
    diffs = []
    is_special = is_special_cuttable_item(orow, crow)
    is_item_passleiste = is_passleiste(orow, crow)

    # Maße
    for attr, label in [('breite', 'Breite'), ('tiefe', 'Tiefe'), ('hoehe', 'Höhe')]:
        ov, cv = orow.get(attr), crow.get(attr)
        if pd.notna(ov) and pd.notna(cv):
            is_different = False
            try:
                if is_special:
                    if float(ov) > float(cv):
                        is_different = True
                elif not are_dimensions_equal(ov, cv): # This now checks with 10mm tolerance
                    is_different = True
            except (ValueError, TypeError):
                if str(ov) != str(cv):
                    is_different = True
            if is_different:
                diffs.append(f"{label}: {fmt_num(ov)} (Bestellung) vs {fmt_num(cv)} (AB)")

    # Ausrichtung
    oa, ca = orow.get('a'), crow.get('a')
    if not is_item_passleiste:
        if pd.notna(oa) and pd.notna(ca) and str(oa).upper() != str(ca).upper():
            diffs.append(f"Ausrichtung: {oa} (Bestellung) vs {ca} (AB)")

    # Stückzahl
    os_, cs_ = orow.get('stueck'), crow.get('stueck')
    if pd.notna(os_) and pd.notna(cs_):
        try:
            if int(float(os_)) != int(float(cs_)):
                diffs.append(f"Stück: {os_} (Bestellung) vs {cs_} (AB)")
        except Exception:
            if str(os_) != str(cs_):
                diffs.append(f"Stück: {os_} (Bestellung) vs {cs_} (AB)")

    return "Keine Übereinstimmung → " + "; ".join(diffs) if diffs else ""

### MODIFIED: This function now uses the new are_dimensions_equal with tolerance.
def hard_dimension_conflict(orow, crow):
    is_special = is_special_cuttable_item(orow, crow)
    for attr in ['breite', 'tiefe', 'hoehe']:
        v_conf = crow.get(attr)
        v_order = orow.get(attr)
        if pd.notna(v_conf) and pd.notna(v_order):
            try:
                if is_special:
                    if float(v_order) > float(v_conf):
                        return True
                elif not are_dimensions_equal(v_conf, v_order): # This now checks with 10mm tolerance
                    return True
            except (ValueError, TypeError):
                if str(v_conf) != str(v_order):
                    return True
    return False

def needs_dimension_review(orow, crow, tolerance=3.0):
    """Checks if any dimension differs by a small, reviewable amount."""
    is_special = is_special_cuttable_item(orow, crow)
    if is_special:
        return False # The special rule has its own logic, don't flag for review here.

    for attr in ['breite', 'tiefe', 'hoehe']:
        v_conf = crow.get(attr)
        v_order = orow.get(attr)
        if pd.notna(v_conf) and pd.notna(v_order):
            try:
                diff = abs(float(v_conf) - float(v_order))
                if 0 < diff <= tolerance:
                    return True # Difference is small but not zero, requires review
            except (ValueError, TypeError):
                pass # Non-numeric values, ignore
    return False


# ---------- Prompts (DE) ----------
### MODIFIED: Updated the prompt to mention the 10mm tolerance rule.
def build_pair_scoring_prompt(order_item, confirmation_item):
    instruction = """
Du bewertest ein mögliches Paar aus GENAU EINER Bestellposition und GENAU EINER AB-Position.

Regeln:
- Beschreiben beide im Kern dasselbe Produkt? Dann höher bewerten.
- WICHTIGES MAßE-GESETZ: Wenn BEIDE Seiten ein Maß (breite, tiefe, hoehe) angeben, ist eine Abweichung von bis zu 10mm akzeptabel. Weicht es um MEHR als 10mm ab, ist das ein echter Konflikt.
- SONDERREGEL (Maße): Für 'Besteckeinsatz' und 'Passleiste' ist es akzeptabel, wenn die Maße in der Bestellung kleiner fuer 10 cm den Maßen in der AB sind. Ein Konflikt besteht nur, wenn die Bestellung GRÖSSER ist als die AB.
- SONDERREGEL (Ausrichtung): Für 'Passleiste' ist die L/R-Seite ('a') irrelevant und sollte bei der Bewertung ignoriert werden. Für alle anderen Artikel ist sie wichtig.
- Text („artikeltext“) dient als Kontext, aber Zahlen/Specs haben Vorrang gegenüber vager Textähnlichkeit.
- Codes (typ_nr) dürfen sich unterscheiden.

Gib STRIKTES JSON zurück:
{
  "match_quality": <Zahl 0..100>,
  "preliminary_verdict": "Übereinstimmung" | "Prüfung erforderlich" | "Keine Übereinstimmung",
  "notes": "kurzer Hinweis (DE)"
}
""".strip()
    payload = {"order_item": order_item, "confirmation_item": confirmation_item}
    return instruction, json.dumps(payload, ensure_ascii=False, indent=2)

### MODIFIED: Updated the prompt to mention the 10mm tolerance rule.
def build_final_verdict_prompt(order_item, confirmation_item):
    instruction = """
Vergleiche eine Bestellzeile (Quelle 2) mit einer AB-Zeile (Quelle 1).

Streng zu beachten (REGELN):
1.  **MAßE-REGEL:** Wenn BEIDE Seiten ein Maß (breite, tiefe, hoehe) haben, ist eine Abweichung von bis zu 10mm akzeptabel. Weicht es um MEHR als 10mm ab, dann: KEINE ÜBEREINSTIMMUNG.
2.  **SONDERREGEL (Maße):** Für 'Besteckeinsatz' und 'Passleiste' ist es akzeptabel, wenn die Maße in der Bestellung kleiner fuer 10 cm den Maßen in der AB sind. Ein Konflikt besteht nur, wenn die Bestellung GRÖSSER ist als die AB.
3.  **SONDERREGEL (Ausrichtung):** Für 'Passleiste' ist die L/R-Seite ('a') irrelevant und sollte bei der Bewertung ignoriert werden. Für alle anderen Artikel ist sie wichtig.
4.  **AUSRICHTUNG (Normal):** Für alle anderen Artikel muss die L/R-Seite ('a') übereinstimmen.
5.  **FEHLENDE WERTE:** Fehlende tiefe/hoehe auf der AB-Seite ist akzeptabel.

Gib exakt zurück:
URTEIL: Übereinstimmung | Prüfung erforderlich | Keine Übereinstimmung
BEGRÜNDUNG: ein kurzer deutscher Satz.
""".strip()
    payload = {"order_item": order_item, "confirmation_item": confirmation_item}
    return instruction, json.dumps(payload, ensure_ascii=False, indent=2)

def best_assignment_by_scores(score_matrix):
    n_o = len(score_matrix)
    n_c = len(score_matrix[0]) if n_o > 0 else 0
    if n_o == 0 or n_c == 0:
        return []
    if n_o <= 8 and n_c <= 8:
        best = None
        conf_indices = list(range(n_c))
        for perm in itertools.permutations(conf_indices, r=min(n_o, n_c)):
            total = sum(score_matrix[i][perm[i]] for i in range(min(n_o, n_c)))
            if (best is None) or (total > best[0]):
                best = (total, list(perm))
        assign = [(i, best[1][i]) for i in range(min(n_o, n_c))]
        return assign
    try:
        from scipy.optimize import linear_sum_assignment
        max_score = max(max(row) for row in score_matrix)
        cost = [[max_score - s for s in row] for row in score_matrix]
        row_ind, col_ind = linear_sum_assignment(cost)
        return list(zip(row_ind.tolist(), col_ind.tolist()))
    except Exception:
        pass
    used_c = set()
    assignment = []
    for i in range(n_o):
        row = score_matrix[i]
        best_j = None
        best_s = -1
        for j, s in enumerate(row):
            if j in used_c:
                continue
            if s > best_s:
                best_s = s
                best_j = j
        if best_j is not None:
            used_c.add(best_j)
            assignment.append((i, best_j))
    return assignment

def row_from_results_side(r, side):
    # side 'f1' (AB) oder 'f2' (Bestellung)
    return {
        'typ_nr': r.get(f'typ_nr_{side}'),
        'stueck': r.get(f'stueck_{side}'),
        'a': r.get(f'a_{side}'),
        'breite': r.get(f'breite_{side}'),
        'tiefe': r.get(f'tiefe_{side}'),
        'hoehe': r.get(f'hoehe_{side}'),
        'artikeltext': r.get(f'artikeltext_{side}'),
        'pos': r.get(f'pos_{side}'),
        'wg': r.get(f'wg_{side}'),
        'price': r.get(f'price_{side}'),
        'price_netto': r.get(f'price_netto_{side}'),
        'kurzbezeichnung': r.get(f'kurzbezeichnung_{side}'),
        'page_no': r.get(f'page_no_{side}'),
    }

def serialize_side_result(r, side, tag):
    return serialize_row_for_gpt(pd.Series(row_from_results_side(r, side)), tag)

def cross_typ_reconcile(results, client, model, accept_threshold=55):
    conf_only = [(i, r) for i, r in enumerate(results) if r.get('verdict') == 'Fehlt in Bestellung']
    order_only = [(i, r) for i, r in enumerate(results) if r.get('verdict') == 'Fehlt in Auftragsbestätigung']
    if not conf_only or not order_only:
        return results

    conf_payloads = [serialize_side_result(r, 'f1', 'confirmation') for _, r in conf_only]
    order_payloads = [serialize_side_result(r, 'f2', 'order') for _, r in order_only]

    score_matrix = []
    for o_payload in order_payloads:
        row_scores = []
        for c_payload in conf_payloads:
            sys, usr = build_pair_scoring_prompt(o_payload, c_payload)
            data = gpt_json(client, sys, usr, model)
            row_scores.append(float(data.get("match_quality", 0.0)))
        score_matrix.append(row_scores)

    assignment = best_assignment_by_scores(score_matrix)
    to_remove = set()
    new_rows = []

    for (oi, cj) in assignment:
        if score_matrix[oi][cj] < accept_threshold:
            continue
        order_idx, order_r = order_only[oi]
        conf_idx, conf_r = conf_only[cj]
        orow = row_from_results_side(order_r, 'f2')
        crow = row_from_results_side(conf_r, 'f1')

        is_item_passleiste = is_passleiste(orow, crow)

        hard_conf = hard_dimension_conflict(orow, crow)
        a_mismatch = False
        if not is_item_passleiste:
            a_mismatch = (
                pd.notna(orow.get('a')) and pd.notna(crow.get('a')) and str(orow['a']).upper() != str(crow['a']).upper()
            )

               # --- REPLACE WITH THIS BLOCK ---
        if hard_conf or a_mismatch:
            verdict = "Keine Übereinstimmung"
            reason = build_detailed_reason(orow, crow)
            if not reason:
                reason = "Abweichung festgestellt."
        elif needs_dimension_review(orow, crow):
            verdict = "Prüfung erforderlich"
            reason = "Maße weichen geringfügig ab (innerhalb der 3mm-Toleranz)."
        else:
            o_payload = serialize_side_result(order_r, 'f2', 'order')
            c_payload = serialize_side_result(conf_r, 'f1', 'confirmation')
            sys, usr = build_final_verdict_prompt(o_payload, c_payload)
            text = gpt_text(client, sys, usr, model)
            vmatch = re.search(r'(?i)^\s*URTEIL\s*:\s*(Übereinstimmung|Prüfung erforderlich|Keine Übereinstimmung)\b', text)
            rmatch = re.search(r'(?i)BEGRÜNDUNG\s*:\s*(.+)', text, re.DOTALL)
            verdict = vmatch.group(1).strip() if vmatch else "Prüfung erforderlich"
            reason_llm = rmatch.group(1).strip() if rmatch else text.strip()
            extra = build_detailed_reason(orow, crow)
            reason = f"{reason_llm}  {extra}".strip() if extra else reason_llm

        new_rows.append({
            'typ_nr_f1': crow['typ_nr'], 'typ_nr_f2': orow['typ_nr'],
            'kurzbezeichnung_f1': crow.get('kurzbezeichnung'), 'kurzbezeichnung_f2': orow.get('kurzbezeichnung'),
            'stueck_f1': crow['stueck'], 'stueck_f2': orow['stueck'],
            'a_f1': crow['a'], 'a_f2': orow['a'],
            'breite_f1': crow['breite'], 'breite_f2': orow['breite'],
            'tiefe_f1': crow['tiefe'], 'tiefe_f2': orow['tiefe'],
            'hoehe_f1': crow['hoehe'], 'hoehe_f2': orow['hoehe'],
            'artikeltext_f1': crow['artikeltext'], 'artikeltext_f2': orow['artikeltext'],
            'pos_f1': crow.get('pos'), 'pos_f2': orow.get('pos'),
            'wg_f1': crow.get('wg'),
            'price_f1': crow.get('price'),
            'price_netto_f1': crow.get('price_netto'),
            'page_no_f1': crow.get('page_no'), 'page_no_f2': orow.get('page_no'),
            'verdict': verdict, 'reason': reason
        })
        to_remove.update([order_idx, conf_idx])

    if not new_rows:
        return results
    keep = [r for i, r in enumerate(results) if i not in to_remove]
    keep.extend(new_rows)
    return keep

# ---------- Utility to get PDF text ----------
def _pdf_text_from_bytes(pdf_bytes, pages_to_read: int):
    chunks = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for i, page in enumerate(pdf.pages):
            if i >= pages_to_read:
                break
            t = page.extract_text() or ""
            chunks.append(t)
    return "\n".join(chunks)

# ---------- NEW: Header parsing & comparison with GPT ----------

def build_header_extraction_prompt(pdf_text: str, fields: list[str]):
    """Creates a prompt to extract specific header fields from text using GPT."""
    system = """
Du bist ein Experte für die Extraktion von Daten aus PDF-Dokumenten.
Extrahiere die Werte für die folgenden Felder aus dem bereitgestellten Text.
Wenn ein Wert für ein Feld nicht gefunden wird, gib `null` zurück.
Gib das Ergebnis STRIKT als JSON-Objekt zurück, bei dem die Schlüssel die exakten Feldnamen sind, wie sie angefordert wurden.
"""
    user = f"""
**Zu extrahierende Felder:**
{json.dumps(fields, ensure_ascii=False, indent=2)}

**Dokumententext:**
---
{pdf_text}
---
"""
    return system, user

def extract_header_with_gpt(client, model: str, pdf_text: str, fields: list[str]) -> dict:
    """Uses GPT to extract header data from PDF text."""
    sys, usr = build_header_extraction_prompt(pdf_text, fields)
    try:
        extracted_data = gpt_json(client, sys, usr, model)
        # Ensure all requested fields are in the output dict, even if null
        result = {field: extracted_data.get(field) for field in fields}
        return result
    except Exception as e:
        st.warning(f"Fehler bei der Extraktion der Kopfzeile mit GPT: {e}")
        # Return a dictionary with null values as a fallback
        return {field: None for field in fields}

def build_header_comparison_prompt_new(order_data: dict, ab_data: dict, field_mapping: dict):
    """Creates a prompt for GPT to compare extracted header data field-by-field."""
    comparison_items = []
    for display_name, (order_key, ab_key) in field_mapping.items():
        comparison_items.append({
            "field_label": display_name,
            "order_value": order_data.get(order_key),
            "ab_value": ab_data.get(ab_key)
        })

    system = """
Du bist ein Experte für den Abgleich von Küchenbestellungen und Auftragsbestätigungen. Dein Ziel ist es, die *semantische* Übereinstimmung zu finden, nicht nur die textliche.

**Leitprinzip:** Konzentriere dich auf die Kernaussage. Geringfügige textliche Abweichungen, Abkürzungen oder redundante Wörter sind oft akzeptabel.

**BEWERTUNGSREGELN:**

1.  **"Übereinstimmung" (Grün):**
    *   Die Werte sind identisch (Groß-/Kleinschreibung ignorieren).
    *   Die Kernaussage ist identisch, auch wenn Wörter fehlen/hinzugefügt wurden (z.B. "Programm 317 Touch" vs. "317 Touch"; "Nobilia 2025" vs. "2025").
    *   Es werden gängige Abkürzungen verwendet (z.B. "Lacklam." für "Lacklaminat"; "sm" für "supermatt"; "NB" für "Nachbildung").
    *   Die Werte sind bekannte Synonyme in diesem Kontext (z.B. "1 Waagerecht/Waagerecht" und "01 Quer" bedeuten beide eine horizontale Griffausrichtung).
    *   Eine Seite enthält eine kleine, unwesentliche Zusatzinformation, die der anderen nicht widerspricht (z.B. "D Dekorkante, matt" vs. "Dekor-Kante").

2.  **"Prüfung erforderlich" (Orange):**
    *   Ein Wert ist vorhanden, der andere fehlt komplett.
    *   Die Werte sind sehr ähnlich, aber es gibt einen Unterschied, der eine Bedeutung haben könnte.
    *   Die Werte sind konzeptionell unterschiedlich, aber nicht unbedingt ein harter Konflikt (z.B. ein vager Lieferwunsch wie "So schnell wie möglich" vs. ein konkretes Datum wie "KW37/2025").

3.  **"Keine Übereinstimmung" (Rot):**
    *   Die Werte widersprechen sich fundamental (z.B. "070 Seidengrau" vs. "036 Weiß"; "Griff A" vs. "Griff B").

**Anweisung:**
Bewerte jedes Feldpaar nach diesen Regeln. Gib STRIKTES JSON im vorgegebenen Schema zurück. 'verdict' und 'reason' MÜSSEN auf Deutsch sein. Erstelle auch eine kurze Gesamtbewertung.
"""
    user = json.dumps({
        "items_to_compare": comparison_items,
        "required_output_schema": {
            "rows": [{
                "field": "string (der 'field_label' aus dem Input)",
                "order_value": "string|null",
                "confirmation_value": "string|null",
                "verdict": "Übereinstimmung|Prüfung erforderlich|Keine Übereinstimmung",
                "reason": "kurzer deutscher Satz"
            }],
            "overall": {
                "verdict": "Übereinstimmung|Prüfung erforderlich|Keine Übereinstimmung",
                "reason": "kurze deutsche Zusammenfassung"
            }
        }
    }, ensure_ascii=False, indent=2)

    return system, user

def compare_headers_with_gpt_new(client, model: str, order_header: dict, ab_header: dict, field_mapping: dict):
    """Uses GPT to compare two header dictionaries based on a field mapping."""
    sys, usr = build_header_comparison_prompt_new(order_header, ab_header, field_mapping)
    try:
        data = gpt_json(client, sys, usr, model)
        rows = data.get("rows", [])
        overall = data.get("overall", {})
        return rows, overall
    except Exception as e:
        st.warning(f"Fehler beim Kopfzeilenvergleich mit GPT: {e}")
        return [], {}

# =========================
# --- PIPELINE ---
# =========================

### MODIFIED: This function now checks for dimension differences > 10mm for styling.
def are_values_different(v1, v2, is_numeric_dim=False, is_special_item=False):
    """Helper function to check for differences for styling purposes."""
    if pd.isna(v1) and pd.notna(v2): return True
    if pd.notna(v1) and pd.isna(v2): return True
    if pd.isna(v1) and pd.isna(v2): return False

    if is_numeric_dim:
        try:
            fv1 = float(v1)
            fv2 = float(v2)
            if is_special_item:
                return fv1 > fv2
            else:
                # Check if difference is greater than 10mm
                return abs(fv1 - fv2) > 10.0
        except (ValueError, TypeError):
             return str(v1).strip().upper() != str(v2).strip().upper()
    else:
        try:
            if int(float(v1)) != int(float(v2)):
                return True
            return False
        except (ValueError, TypeError):
            return str(v1).strip().upper() != str(v2).strip().upper()

def auto_size_columns(worksheet):
    """Helper function to auto-size columns in Excel."""
    for col in worksheet.columns:
        max_length = 0
        column_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                if cell.value:
                    is_merged = any(
                        s.min_row <= cell.row <= s.max_row and s.min_col <= cell.column <= s.max_col
                        for s in worksheet.merged_cells.ranges
                    )
                    if not is_merged and len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = (max_length + 2)
        worksheet.column_dimensions[column_letter].width = min(adjusted_width, 60)

def is_special_cuttable_item_from_df_row(row: pd.Series) -> bool:
    """Checks if the item is special based on artikeltext in the final DataFrame."""
    order_text = str(row.get('Artikeltext (Bestellung)', '')).lower()
    conf_text = str(row.get('Artikeltext (AB)', '')).lower()
    special_keywords = ['besteckeinsatz', 'passleiste']
    for keyword in special_keywords:
        if keyword in order_text or keyword in conf_text:
            return True
    return False

def is_passleiste_from_df_row(row: pd.Series) -> bool:
    """Checks if the item is Passleiste based on artikeltext in the final DataFrame."""
    order_text = str(row.get('Artikeltext (Bestellung)', '')).lower()
    conf_text = str(row.get('Artikeltext (AB)', '')).lower()
    return 'passleiste' in order_text or 'passleiste' in conf_text

def apply_styling_to_item_sheet(worksheet, dataframe, urteil_col_name, styles):
    """Applies conditional formatting to a worksheet based on its DataFrame."""
    if dataframe.empty:
        return

    cols_map = {col_name: i + 1 for i, col_name in enumerate(dataframe.columns)}
    
    for r_idx, row in dataframe.iterrows():
        excel_row = dataframe.index.get_loc(r_idx) + 2
        verdict = row.get(urteil_col_name)
        is_special = is_special_cuttable_item_from_df_row(row)
        is_item_passleiste = is_passleiste_from_df_row(row)

        fill_style = None
        if verdict == 'Fehlt in Auftragsbestätigung':
            fill_style = styles['purple_fill']
        elif verdict == 'Fehlt in Bestellung':
            fill_style = styles['blue_fill']
        
        if fill_style:
            for c_idx in range(1, len(dataframe.columns) + 1):
                worksheet.cell(row=excel_row, column=c_idx).fill = fill_style
            continue

        # Font styling based on verdict
        font_style = None
        if verdict == 'Übereinstimmung':
            special_rule_triggered = False
            # Check if it's a special item where dimensions might differ acceptably
            if is_special:
                for dim in ['Breite', 'Tiefe', 'Höhe']:
                    order_col, ab_col = f'{dim} (Bestellung)', f'{dim} (AB)'
                    # Check if dimensions exist and are numerically different
                    if pd.notna(row.get(order_col)) and pd.notna(row.get(ab_col)):
                        try:
                            if float(row.get(order_col)) != float(row.get(ab_col)):
                                special_rule_triggered = True
                                break # Found a difference, no need to check other dims
                        except (ValueError, TypeError):
                            pass # Values are not numeric, rule doesn't apply
            
            if special_rule_triggered:
                font_style = styles['dark_green_font']
            else:
                font_style = styles['green_font']

        elif verdict == 'Keine Übereinstimmung':
            font_style = styles['red_font']
        elif verdict == 'Prüfung erforderlich':
            font_style = styles['orange_font']

        if font_style:
            worksheet.cell(row=excel_row, column=cols_map[urteil_col_name]).font = font_style
            if 'Begründung' in cols_map:
                worksheet.cell(row=excel_row, column=cols_map['Begründung']).font = font_style

        if verdict in ['Keine Übereinstimmung', 'Prüfung erforderlich']:
            check_pairs = [
                ('Stück (Bestellung)', 'Stück (AB)', False),
                ('Ausrichtung (Bestellung)', 'Ausrichtung (AB)', False),
                ('Breite (Bestellung)', 'Breite (AB)', True),
                ('Tiefe (Bestellung)', 'Tiefe (AB)', True),
                ('Höhe (Bestellung)', 'Höhe (AB)', True),
            ]
            for col2, col1, is_dim in check_pairs:
                if 'Ausrichtung' in col1 and is_item_passleiste:
                    continue

                if col1 in row and col2 in row and are_values_different(row[col1], row[col2], is_numeric_dim=is_dim, is_special_item=is_special):
                    worksheet.cell(row=excel_row, column=cols_map[col1]).font = styles['red_font']
                    worksheet.cell(row=excel_row, column=cols_map[col2]).font = styles['red_font']

# =========================
# --- EMAIL FUNCTIONALITY (using dedicated email service) ---
# =========================
def send_mismatch_email(order_header: dict, ab_header: dict, items_df: pd.DataFrame, summary_stats: dict):
    """Send mismatch email using the dedicated email service"""
    try:
        from email_service import EmailService
        
        # Create email service instance
        email_service = EmailService()
        
        # Send mismatch email
        success, message = email_service.send_mismatch_email(
            order_header=order_header,
            ab_header=ab_header, 
            items_df=items_df,
            summary_stats=summary_stats
        )
        
        if success:
            if "No mismatches found" in message:
                st.info("✅ Keine Abweichungen gefunden - E-Mail wird nicht gesendet.")
            else:
                st.success(f"📧 {message}")
            return True
        else:
            st.error(f"❌ E-Mail konnte nicht gesendet werden: {message}")
            return False
            
    except ImportError:
        st.error("❌ Email service module not found. Please ensure email_service.py is in the same directory.")
        return False
    except Exception as e:
        st.error(f"❌ Fehler beim Senden der E-Mail: {str(e)}")
        print(f"[app.py email] send error: {e}")
        return False

# =========================
# --- LARAVEL FILE UPLOAD ---
# =========================
def send_files_to_laravel(order_pdf_bytes: bytes, ab_pdf_bytes: bytes, order_filename: str, ab_filename: str, comparison_id: str = None, metadata: dict = None):
    """
    Send uploaded PDF files to Laravel API endpoint.
    
    Supports both /api/upload-files and /api/intake endpoints.
    Returns: (success: bool, message: str)
    """
    if not LARAVEL_API_URL:
        print("[app.py laravel] LARAVEL_API_URL not configured, skipping file upload")
        return False, "LARAVEL_API_URL not configured"
    
    import tempfile
    import uuid as uuid_module
    
    if not comparison_id:
        comparison_id = str(uuid_module.uuid4())
    
    try:
        laravel_endpoint = f"{LARAVEL_API_URL.rstrip('/')}{LARAVEL_API_ENDPOINT}"
        print(f"[app.py laravel] Sending files to: {laravel_endpoint}")
        
        # Save files temporarily (in memory with BytesIO)
        order_file_io = io.BytesIO(order_pdf_bytes)
        ab_file_io = io.BytesIO(ab_pdf_bytes)
        
        if LARAVEL_USE_INTAKE:
            # Format for /api/intake endpoint
            files = [
                ('files[]', (order_filename, order_file_io, 'application/pdf')),
                ('files[]', (ab_filename, ab_file_io, 'application/pdf')),
            ]
            
            data = {
                'idempotency_key': comparison_id,
                'source': 'nobilia-streamlit-app',
                'payload[comparison_id]': comparison_id,
                'payload[order_filename]': order_filename,
                'payload[ab_filename]': ab_filename,
                'payload[uploaded_at]': datetime.now().isoformat(),
                'payload[file_names][0]': order_filename,
                'payload[file_names][1]': ab_filename,
            }
            
            # Only add type if configured (Laravel may have strict validation)
            intake_type = os.getenv('LARAVEL_INTAKE_TYPE', '')
            if intake_type:
                data['type'] = intake_type
            
            if metadata:
                for k, v in metadata.items():
                    if k != 'files':
                        data[f'payload[{k}]'] = str(v)
            
            headers = {'Accept': 'application/json'}
            
            if LARAVEL_SIGNATURE_KEY:
                import hmac
                import hashlib
                payload_str = json.dumps(data, sort_keys=True)
                signature = hmac.new(
                    LARAVEL_SIGNATURE_KEY.encode(),
                    payload_str.encode(),
                    hashlib.sha256
                ).hexdigest()
                headers['X-Signature'] = f'sha256={signature}'
            
            if LARAVEL_API_TOKEN:
                headers['Authorization'] = f'Bearer {LARAVEL_API_TOKEN}'
        else:
            # Format for /api/upload-files endpoint (default)
            files = [
                ('files[]', (order_filename, order_file_io, 'application/pdf')),
                ('files[]', (ab_filename, ab_file_io, 'application/pdf')),
            ]
            
            data = {
                'metadata[comparison_id]': comparison_id,
                'metadata[order_filename]': order_filename,
                'metadata[ab_filename]': ab_filename,
                'metadata[uploaded_at]': datetime.now().isoformat(),
            }
            
            # Only add type if configured (Laravel may have strict validation)
            metadata_type = os.getenv('LARAVEL_METADATA_TYPE', '')
            if metadata_type:
                data['metadata[type]'] = metadata_type
            
            if metadata:
                for k, v in metadata.items():
                    if k != 'files':
                        data[f'metadata[{k}]'] = str(v)
            
            headers = {'Accept': 'application/json'}
            if LARAVEL_API_TOKEN:
                headers['Authorization'] = f'Bearer {LARAVEL_API_TOKEN}'
        
        # Send POST request
        response = requests.post(
            laravel_endpoint,
            files=files,
            data=data,
            headers=headers,
            timeout=60
        )
        
        if response.ok:
            success_msg = f"Files sent to Laravel successfully. Response: {response.status_code}"
            print(f"[app.py laravel] ✅ {success_msg}")
            try:
                response_data = response.json()
                print(f"[app.py laravel] Response: {json.dumps(response_data, indent=2)}")
            except:
                print(f"[app.py laravel] Response text: {response.text[:200]}")
            return True, success_msg
        else:
            error_msg = f"Laravel API returned {response.status_code}: {response.text[:200]}"
            print(f"[app.py laravel] ❌ {error_msg}")
            return False, error_msg
            
    except requests.exceptions.RequestException as e:
        error_msg = f"Failed to send files to Laravel: {str(e)}"
        print(f"[app.py laravel] ❌ {error_msg}")
        return False, error_msg
    except Exception as e:
        error_msg = f"Unexpected error sending files to Laravel: {str(e)}"
        print(f"[app.py laravel] ❌ {error_msg}")
        return False, error_msg

# =========================
# --- API UPDATE HELPER ---
# =========================
def _clean_for_json(obj):
    if isinstance(obj, dict):
        return {k: _clean_for_json(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_clean_for_json(x) for x in obj]
    try:
        if pd.isna(obj):
            return None
    except Exception:
        pass
    if isinstance(obj, (np.integer, np.floating)):
        return obj.item()
    return obj

def send_results_to_laravel(results_data: dict, comparison_id: str = None) -> tuple:
    """
    Send comparison results to Laravel API endpoint.
    
    The results should include comparison_id in metadata to link with uploaded files.
    Returns: (success: bool, message: str)
    """
    if not LARAVEL_API_URL:
        print("[app.py laravel] LARAVEL_API_URL not configured, skipping results upload")
        return False, "LARAVEL_API_URL not configured"
    
    # Extract comparison_id from metadata if not provided
    if not comparison_id and isinstance(results_data, dict):
        data = results_data.get('data', results_data)
        if isinstance(data, dict):
            metadata = data.get('metadata', {})
            comparison_id = metadata.get('comparison_id')
    
    if not comparison_id:
        print("[app.py laravel] ⚠️ No comparison_id found in results, cannot link to files")
        return False, "No comparison_id in results"
    
    try:
        # Laravel endpoint for results (typically /api/update)
        laravel_results_endpoint = os.getenv('LARAVEL_RESULTS_ENDPOINT', '/api/update')
        laravel_endpoint = f"{LARAVEL_API_URL.rstrip('/')}{laravel_results_endpoint}"
        print(f"[app.py laravel] Sending results to: {laravel_endpoint}")
        print(f"[app.py laravel] Comparison ID: {comparison_id}")
        
        headers = {
            'Accept': 'application/json',
            'Content-Type': 'application/json',
        }
        
        if LARAVEL_API_TOKEN:
            headers['Authorization'] = f'Bearer {LARAVEL_API_TOKEN}'
        
        # Send results as JSON
        response = requests.post(
            laravel_endpoint,
            json=results_data,
            headers=headers,
            timeout=30
        )
        
        if response.ok:
            success_msg = f"Results sent to Laravel successfully. Response: {response.status_code}"
            print(f"[app.py laravel] ✅ {success_msg}")
            try:
                response_data = response.json()
                print(f"[app.py laravel] Response: {json.dumps(response_data, indent=2)}")
            except:
                print(f"[app.py laravel] Response text: {response.text[:200]}")
            return True, success_msg
        else:
            error_msg = f"Laravel API returned {response.status_code}: {response.text[:200]}"
            print(f"[app.py laravel] ❌ {error_msg}")
            return False, error_msg
            
    except requests.exceptions.RequestException as e:
        error_msg = f"Failed to send results to Laravel: {str(e)}"
        print(f"[app.py laravel] ❌ {error_msg}")
        return False, error_msg
    except Exception as e:
        error_msg = f"Unexpected error sending results to Laravel: {str(e)}"
        print(f"[app.py laravel] ❌ {error_msg}")
        return False, error_msg

def convert_streamlit_results_to_api_format(order_header: dict,
                                            ab_header: dict,
                                            header_rows: list,
                                            header_overall: dict,
                                            items_df: pd.DataFrame,
                                            summary_stats: dict,
                                            comparison_id: str = None,
                                            order_number: str = None,
                                            ab_number: str = None) -> dict:
    def g(v):
        return None if (isinstance(v, float) and pd.isna(v)) else v

    def row_to_api(r: pd.Series) -> dict:
        return {
            'typ_nr_f1': g(r.get('Typ-Nr. (AB)')),
            'typ_nr_f2': g(r.get('Typ-Nr. (Bestellung)')),
            'kurzbezeichnung_f1': g(r.get('Kurzbezeichnung (AB)')),
            'kurzbezeichnung_f2': g(r.get('Kurzbezeichnung (Bestellung)')),
            'pos_f1': g(r.get('Pos. (AB)')),
            'pos_f2': g(r.get('Pos. (Bestellung)')),
            'verdict': g(r.get('Urteil')),
            'reason': g(r.get('Begründung')),
            'artikeltext_f1': g(r.get('Artikeltext (AB)')),
            'artikeltext_f2': g(r.get('Artikeltext (Bestellung)')),
            'stueck_f1': g(r.get('Stück (AB)')),
            'stueck_f2': g(r.get('Stück (Bestellung)')),
            'a_f1': g(r.get('Ausrichtung (AB)')),
            'a_f2': g(r.get('Ausrichtung (Bestellung)')),
            'breite_f1': g(r.get('Breite (AB)')),
            'breite_f2': g(r.get('Breite (Bestellung)')),
            'tiefe_f1': g(r.get('Tiefe (AB)')),
            'tiefe_f2': g(r.get('Tiefe (Bestellung)')),
            'hoehe_f1': g(r.get('Höhe (AB)')),
            'hoehe_f2': g(r.get('Höhe (Bestellung)')),
            'wg_f1': g(r.get('WG (AB)')),
            'price_f1': g(r.get('Preis Brutto (AB)')),
            'price_netto_f1': g(r.get('Preis Netto (AB)')),
            'page_no_f1': g(r.get('Seite (AB)')),
            'page_no_f2': g(r.get('Seite (Bestellung)')),
        }

    items_comparison = [row_to_api(row) for _, row in items_df.iterrows()]

    # Extract order_number and ab_number from headers if not provided
    if not order_number and isinstance(order_header, dict):
        order_number = order_header.get('bestellung') or order_header.get('Bestellung')
    
    if not ab_number and isinstance(ab_header, dict):
        ab_number = ab_header.get('ab_nr') or ab_header.get('AB-Nr') or ab_header.get('ab_number')

    data = {
        'order_header': order_header or {},
        'ab_header': ab_header or {},
        'header_comparison': {
            'rows': header_rows or [],
            'overall': header_overall or {}
        },
        'items_comparison': items_comparison,
        'summary': {
            'total_items': int(summary_stats.get('total_items', 0)),
            'matches': int(summary_stats.get('matches', 0)),
            'mismatches': int(summary_stats.get('mismatches', 0)),
            'review_required': int(summary_stats.get('review_required', 0)),
            'missing_in_order': int(summary_stats.get('missing_in_order', 0)),
            'missing_in_confirmation': int(summary_stats.get('missing_in_confirmation', 0)),
            'demo_data_used': bool(summary_stats.get('demo_data_used', False)),
        },
        'metadata': {
            'comparison_id': comparison_id,
            'order_number': order_number,
            'ab_number': ab_number,
            'generated_at': datetime.now().isoformat(),
        }
    }
    return _clean_for_json({'success': True, 'data': data})

def post_results_to_api(full_envelope: dict) -> bool:
    base = os.getenv('API_BASE_URL', 'http://localhost:5000')
    url = f"{base.rstrip('/')}/api/update"
    try:
        print(f"[app.py api] posting results to {url} …")
        resp = requests.post(url, json=full_envelope, timeout=15)
        print(f"[app.py api] response {resp.status_code}: {resp.text[:200]}")
        return resp.ok
    except Exception as e:
        print(f"[app.py api] post error: {e}")
        return False


def run_pipeline(order_pdf_file, ab_pdf_file, model, accept_threshold):
    client = init_openai_client()
    progress = st.progress(0)
    log = st.empty()

    # Get bytes and name from the uploaded file objects
    order_pdf_bytes = order_pdf_file.getvalue()
    ab_pdf_bytes = ab_pdf_file.getvalue()
    order_pdf_name = order_pdf_file.name
    ab_pdf_name = ab_pdf_file.name if hasattr(ab_pdf_file, 'name') else 'ab_confirmation.pdf'

    # Send files to Laravel immediately after upload
    import uuid as uuid_module
    comparison_id = str(uuid_module.uuid4())
    with st.status("📤 Sende Dateien an Laravel...", expanded=False) as status:
        laravel_success, laravel_msg = send_files_to_laravel(
            order_pdf_bytes=order_pdf_bytes,
            ab_pdf_bytes=ab_pdf_bytes,
            order_filename=order_pdf_name,
            ab_filename=ab_pdf_name,
            comparison_id=comparison_id,
            metadata={'source': 'streamlit_ui', 'model': model, 'accept_threshold': accept_threshold}
        )
        if laravel_success:
            status.update(label="✅ Dateien an Laravel gesendet", state="complete")
            st.success(f"📤 {laravel_msg}")
        else:
            status.update(label="⚠️ Laravel Upload übersprungen", state="complete")
            if "not configured" not in laravel_msg.lower():
                st.warning(f"⚠️ Laravel Upload: {laravel_msg}")

    # 1) Header extraction via GPT
    with st.status("🔎 Kopfzeilen aus PDFs extrahieren…", expanded=False) as status:
        # Define the fields to extract and the mapping for comparison
        ORDER_FIELDS_TO_EXTRACT = [
            "Katalog", "Programm", "Front-Kombination", "Korpusfarbe außen",
            "Korpusfarbe innen", "Griff-Kombination", "Grifflage", "Sockelfarbe",
            "Arbeitsplatten-Farbe", "Arbeitsplatten-Kantenausf.", "Arbeitsplatten-Kantenfarbe", "Lieferdatum"
        ]
        AB_FIELDS_TO_EXTRACT = [
            "Kollektion", "Programm", "Frontausführung", "Korpusfarbe",
            "Korpusfarbe innen", "Griff", "Bohrbild", "Sockelfarbe",
            "Arbeitsplattendekor", "Arbeitsplattenkante", "Kantenfarbe", "Liefertermin"
        ]
        # Maps the user-facing field name to the keys in the extracted data dicts
        FIELD_MAPPING = {
            "Katalog / Kollektion": ("Katalog", "Kollektion"),
            "Programm": ("Programm", "Programm"),
            "Front": ("Front-Kombination", "Frontausführung"),
            "Korpusfarbe außen": ("Korpusfarbe außen", "Korpusfarbe"),
            "Korpusfarbe innen": ("Korpusfarbe innen", "Korpusfarbe innen"),
            "Griff": ("Griff-Kombination", "Griff"),
            "Grifflage / Bohrbild": ("Grifflage", "Bohrbild"),
            "Sockelfarbe": ("Sockelfarbe", "Sockelfarbe"),
            "Arbeitsplatten-Dekor": ("Arbeitsplatten-Farbe", "Arbeitsplattendekor"),
            "Arbeitsplatten-Kante": ("Arbeitsplatten-Kantenausf.", "Arbeitsplattenkante"),
            "Kantenfarbe": ("Arbeitsplatten-Kantenfarbe", "Kantenfarbe"),
            "Lieferdatum / Liefertermin": ("Lieferdatum", "Liefertermin"),
        }

        # Extract text from first page of each PDF
        order_pdf_text = _pdf_text_from_bytes(order_pdf_bytes, pages_to_read=2)
        ab_pdf_text = _pdf_text_from_bytes(ab_pdf_bytes, pages_to_read=1)

        # Use GPT to extract headers
        log.write("Extrahiere Kopfzeile aus Bestellung...")
        order_hdr = extract_header_with_gpt(client, model, order_pdf_text, ORDER_FIELDS_TO_EXTRACT)
        log.write("Extrahiere Kopfzeile aus Auftragsbestätigung...")
        ab_hdr = extract_header_with_gpt(client, model, ab_pdf_text, AB_FIELDS_TO_EXTRACT)

        status.update(label="✅ Kopfzeilen sind extrahiert", state="complete")
    progress.progress(20); log.write("Headers gelesen.")

    # 2) Daten laden
    with st.status("🧰 Positionen laden…", expanded=False) as status:
        df_order, df_conf = load_items_from_disk(order_pdf_name)
        demo_used = False
        if df_order is None or df_conf is None:
            df_order, df_conf = demo_items()
            demo_used = True
        status.update(label=("✅ Demo-Positionen (Excel nicht gefunden)" if demo_used else "✅ Positionen aus Excel geladen"), state="complete")
    progress.progress(40); log.write("Positionen bereit.")

    # 3) Scoring/Zuordnung innerhalb typ_nr
    results = []
    all_typ = sorted(set(df_conf['typ_nr']).union(set(df_order['typ_nr'])))
    total_groups = max(len(all_typ), 1)
    for idx, typ in enumerate(all_typ, start=1):
        log.write(f"Scoring typ_nr {typ} ({idx}/{len(all_typ)})")

        conf_group = df_conf[df_conf['typ_nr'] == typ].copy().reset_index(drop=True)
        order_group = df_order[df_order['typ_nr'] == typ].copy().reset_index(drop=True)

        if len(conf_group) == 0 and len(order_group) == 0:
            continue

        if len(conf_group) == 0:
            for _, orow in order_group.iterrows():
                results.append({
                    'typ_nr_f1': np.nan, 'typ_nr_f2': orow['typ_nr'],
                    'kurzbezeichnung_f1': np.nan, 'kurzbezeichnung_f2': orow.get('kurzbezeichnung'),
                    'stueck_f1': np.nan, 'stueck_f2': orow['stueck'],
                    'a_f1': np.nan, 'a_f2': orow['a'],
                    'breite_f1': np.nan, 'breite_f2': orow['breite'],
                    'tiefe_f1': np.nan, 'tiefe_f2': orow['tiefe'],
                    'hoehe_f1': np.nan, 'hoehe_f2': orow['hoehe'],
                    'artikeltext_f1': np.nan, 'artikeltext_f2': orow['artikeltext'],
                    'pos_f1': np.nan, 'pos_f2': orow['pos'],
                    'wg_f1': np.nan,
                    'price_f1': np.nan,
                    'price_netto_f1': np.nan,
                    'page_no_f1': np.nan, 'page_no_f2': orow.get('page_no'),
                    'verdict': 'Fehlt in Auftragsbestätigung',
                    'reason': f"typ_nr '{typ}'{(' ' + str(orow['a'])) if pd.notna(orow['a']) else ''} in der Bestellung vorhanden, aber nicht in der AB."
                })
            progress.progress(40 + int(40 * idx / total_groups))
            continue

        if len(order_group) == 0:
            for _, crow in conf_group.iterrows():
                results.append({
                    'typ_nr_f1': crow['typ_nr'], 'typ_nr_f2': np.nan,
                    'kurzbezeichnung_f1': crow.get('kurzbezeichnung'), 'kurzbezeichnung_f2': np.nan,
                    'stueck_f1': crow['stueck'], 'stueck_f2': np.nan,
                    'a_f1': crow['a'], 'a_f2': np.nan,
                    'breite_f1': crow['breite'], 'breite_f2': np.nan,
                    'tiefe_f1': crow['tiefe'], 'tiefe_f2': np.nan,
                    'hoehe_f1': crow['hoehe'], 'hoehe_f2': np.nan,
                    'artikeltext_f1': crow['artikeltext'], 'artikeltext_f2': np.nan,
                    'pos_f1': crow['pos'], 'pos_f2': np.nan,
                    'wg_f1': crow.get('wg'),
                    'price_f1': crow.get('price'),
                    'price_netto_f1': crow.get('price_netto'),
                    'page_no_f1': crow.get('page_no'), 'page_no_f2': np.nan,
                    'verdict': 'Fehlt in Bestellung',
                    'reason': f"typ_nr '{typ}'{(' ' + str(crow['a'])) if pd.notna(crow['a']) else ''} in der AB vorhanden, aber nicht in der Bestellung."
                })
            progress.progress(40 + int(40 * idx / total_groups))
            continue

        order_payloads = [serialize_row_for_gpt(orow, "order") for _, orow in order_group.iterrows()]
        conf_payloads  = [serialize_row_for_gpt(crow, "confirmation") for _, crow in conf_group.iterrows()]

        score_matrix = []
        for i, orow_payload in enumerate(order_payloads):
            row_scores = []
            for j, crow_payload in enumerate(conf_payloads):
                sys, usr = build_pair_scoring_prompt(orow_payload, crow_payload)
                data = gpt_json(client, sys, usr, model)
                row_scores.append(float(data.get("match_quality", 0.0)))
            score_matrix.append(row_scores)

        assignment = best_assignment_by_scores(score_matrix)
        used_conf_js = set(j for _, j in assignment)

        for (oi, cj) in assignment:
            orow_series = order_group.iloc[oi]
            crow_series = conf_group.iloc[cj]
            orow = orow_series.to_dict()
            crow = crow_series.to_dict()
            
            o_payload = order_payloads[oi]
            c_payload = conf_payloads[cj]

            is_item_passleiste = is_passleiste(orow, crow)

            hard_conf = hard_dimension_conflict(orow, crow)
            a_mismatch = False
            if not is_item_passleiste:
                a_mismatch = (
                    pd.notna(orow.get('a')) and pd.notna(crow.get('a')) and
                    str(orow['a']).upper() != str(crow['a']).upper()
                )

                       # --- REPLACE WITH THIS BLOCK ---
            if hard_conf or a_mismatch:
                verdict = "Keine Übereinstimmung"
                reason = build_detailed_reason(orow, crow)
                if not reason:
                    reason = "Abweichung festgestellt."
            elif needs_dimension_review(orow, crow):
                verdict = "Prüfung erforderlich"
                reason = "Maße weichen geringfügig ab (innerhalb der 3mm-Toleranz)."
            else:
                sys, usr = build_final_verdict_prompt(o_payload, c_payload)
                text = gpt_text(client, sys, usr, model)
                vmatch = re.search(r'(?i)^\s*URTEIL\s*:\s*(Übereinstimmung|Prüfung erforderlich|Keine Übereinstimmung)\b', text)
                rmatch = re.search(r'(?i)BEGRÜNDUNG\s*:\s*(.+)', text, re.DOTALL)
                verdict = vmatch.group(1).strip() if vmatch else "Prüfung erforderlich"
                reason_llm = rmatch.group(1).strip() if rmatch else text.strip()
                extra = build_detailed_reason(orow, crow)
                reason = f"{reason_llm}  {extra}".strip() if extra else reason_llm

            results.append({
                'typ_nr_f1': crow['typ_nr'], 'typ_nr_f2': orow['typ_nr'],
                'kurzbezeichnung_f1': crow.get('kurzbezeichnung'), 'kurzbezeichnung_f2': orow.get('kurzbezeichnung'),
                'stueck_f1': crow['stueck'], 'stueck_f2': orow['stueck'],
                'a_f1': crow['a'], 'a_f2': orow['a'],
                'breite_f1': crow['breite'], 'breite_f2': orow['breite'],
                'tiefe_f1': crow['tiefe'], 'tiefe_f2': orow['tiefe'],
                'hoehe_f1': crow['hoehe'], 'hoehe_f2': orow['hoehe'],
                'artikeltext_f1': crow['artikeltext'], 'artikeltext_f2': orow['artikeltext'],
                'pos_f1': crow['pos'], 'pos_f2': orow['pos'],
                'wg_f1': crow.get('wg'),
                'price_f1': crow.get('price'),
                'price_netto_f1': crow.get('price_netto'),
                'page_no_f1': crow.get('page_no'), 'page_no_f2': orow.get('page_no'),
                'verdict': verdict, 'reason': reason
            })

        for j, crow in conf_group.iterrows():
            if j not in used_conf_js:
                results.append({
                    'typ_nr_f1': crow['typ_nr'], 'typ_nr_f2': np.nan,
                    'kurzbezeichnung_f1': crow.get('kurzbezeichnung'), 'kurzbezeichnung_f2': np.nan,
                    'stueck_f1': crow['stueck'], 'stueck_f2': np.nan,
                    'a_f1': crow['a'], 'a_f2': np.nan,
                    'breite_f1': crow['breite'], 'breite_f2': np.nan,
                    'tiefe_f1': crow['tiefe'], 'tiefe_f2': np.nan,
                    'hoehe_f1': crow['hoehe'], 'hoehe_f2': np.nan,
                    'artikeltext_f1': crow['artikeltext'], 'artikeltext_f2': np.nan,
                    'pos_f1': crow['pos'], 'pos_f2': np.nan,
                    'wg_f1': crow.get('wg'),
                    'price_f1': crow.get('price'),
                    'price_netto_f1': crow.get('price_netto'),
                    'page_no_f1': crow.get('page_no'), 'page_no_f2': np.nan,
                    'verdict': 'Fehlt in Bestellung',
                    'reason': f"typ_nr '{typ}'{(' ' + str(crow['a'])) if pd.notna(crow['a']) else ''} auf AB-Seite unverknüpft."
                })

        assigned_orders = set(oi for (oi, _) in assignment)
        for i, orow in order_group.iterrows():
            if i not in assigned_orders:
                results.append({
                    'typ_nr_f1': np.nan, 'typ_nr_f2': orow['typ_nr'],
                    'kurzbezeichnung_f1': np.nan, 'kurzbezeichnung_f2': orow.get('kurzbezeichnung'),
                    'stueck_f1': np.nan, 'stueck_f2': orow['stueck'],
                    'a_f1': np.nan, 'a_f2': orow['a'],
                    'breite_f1': np.nan, 'breite_f2': orow['breite'],
                    'tiefe_f1': np.nan, 'tiefe_f2': orow['tiefe'],
                    'hoehe_f1': np.nan, 'hoehe_f2': orow['hoehe'],
                    'artikeltext_f1': np.nan, 'artikeltext_f2': orow['artikeltext'],
                    'pos_f1': np.nan, 'pos_f2': orow['pos'],
                    'wg_f1': np.nan,
                    'price_f1': np.nan,
                    'price_netto_f1': np.nan,
                    'page_no_f1': np.nan, 'page_no_f2': orow.get('page_no'),
                    'verdict': 'Fehlt in Auftragsbestätigung',
                    'reason': f"typ_nr '{typ}'{(' ' + str(orow['a'])) if pd.notna(orow['a']) else ''} auf Bestellseite unverknüpft."
                })

        progress.progress(40 + int(40 * idx / total_groups))

    # 4) Cross-Typ
    with st.status("🧠 Cross-Code-Abgleich…", expanded=False) as status:
        results = cross_typ_reconcile(results, client, model, accept_threshold=accept_threshold)
        status.update(label="✅ Cross-Code abgeschlossen", state="complete")
    progress.progress(85); log.write("Cross-Code done.")

    # 5) Kopfzeilen-Vergleich (DE-Inhalte)
    with st.status("📑 Kopfzeilen vergleichen…", expanded=False) as status:
        header_rows, header_overall = compare_headers_with_gpt_new(client, model, order_hdr, ab_hdr, FIELD_MAPPING)
        status.update(label="✅ Kopfvergleich fertig", state="complete")
    progress.progress(92)

    # ---- Localize header sheets' COLUMN NAMES to German ----
    header_rows_df = pd.DataFrame(header_rows)
    if not header_rows_df.empty:
        header_rows_df = header_rows_df.rename(columns={
            "field": "Feld",
            "order_value": "Wert (Bestellung)",
            "confirmation_value": "Wert (AB)",
            "verdict": "Urteil",
            "reason": "Begründung",
        })
    else:
        header_rows_df = pd.DataFrame(columns=["Feld", "Wert (Bestellung)", "Wert (AB)", "Urteil", "Begründung"])

    header_summary_df = pd.DataFrame([header_overall]) if header_overall else pd.DataFrame([{}])
    header_summary_df = header_summary_df.rename(columns={
        "verdict": "Urteil",
        "reason": "Begründung",
    })
    for col in ["Urteil", "Begründung"]:
        if col not in header_summary_df.columns:
            header_summary_df[col] = np.nan

    # 6) Excel bauen
    internal_cols = [
        'typ_nr_f2', 'kurzbezeichnung_f2', 'typ_nr_f1', 'kurzbezeichnung_f1',
        'pos_f2', 'pos_f1',
        'verdict', 'reason',
        'artikeltext_f2', 'artikeltext_f1',
        'stueck_f2', 'stueck_f1',
        'a_f2', 'a_f1',
        'breite_f2', 'breite_f1',
        'tiefe_f2', 'tiefe_f1',
        'hoehe_f2', 'hoehe_f1',
        'wg_f1', 'price_f1', 'price_netto_f1',
        'page_no_f2', 'page_no_f1'
    ]
    items_df_all = pd.DataFrame(results)
    items_df = items_df_all[[c for c in internal_cols if c in items_df_all.columns]]

    de_headers = {
        'typ_nr_f1': 'Typ-Nr. (AB)', 'typ_nr_f2': 'Typ-Nr. (Bestellung)',
        'kurzbezeichnung_f1': 'Kurzbezeichnung (AB)', 'kurzbezeichnung_f2': 'Kurzbezeichnung (Bestellung)',
        'pos_f1': 'Pos. (AB)', 'pos_f2': 'Pos. (Bestellung)',
        'verdict': 'Urteil', 'reason': 'Begründung',
        'artikeltext_f1': 'Artikeltext (AB)', 'artikeltext_f2': 'Artikeltext (Bestellung)',
        'stueck_f1': 'Stück (AB)', 'stueck_f2': 'Stück (Bestellung)',
        'a_f1': 'Ausrichtung (AB)', 'a_f2': 'Ausrichtung (Bestellung)',
        'breite_f1': 'Breite (AB)', 'breite_f2': 'Breite (Bestellung)',
        'tiefe_f1': 'Tiefe (AB)', 'tiefe_f2': 'Tiefe (Bestellung)',
        'hoehe_f1': 'Höhe (AB)', 'hoehe_f2': 'Höhe (Bestellung)',
        'wg_f1': 'WG (AB)',
        'price_f1': 'Preis Brutto (AB)', 'price_netto_f1': 'Preis Netto (AB)',
        'page_no_f1': 'Seite (AB)', 'page_no_f2': 'Seite (Bestellung)',
    }
    items_df = items_df.rename(columns=de_headers)
    urteil_col = 'Urteil'
    wg_col = 'WG (AB)'

    df_match = items_df[items_df[urteil_col] == 'Übereinstimmung'].copy()
    df_mismatch = items_df[items_df[urteil_col] == 'Keine Übereinstimmung'].copy()
    df_review = items_df[items_df[urteil_col] == 'Prüfung erforderlich'].copy()
    df_missing_in_ab = items_df[items_df[urteil_col] == 'Fehlt in Auftragsbestätigung'].copy()
    df_missing_in_order = items_df[items_df[urteil_col] == 'Fehlt in Bestellung'].copy()

    rows_for_wg = items_df[items_df[urteil_col].isin(['Übereinstimmung', 'Keine Übereinstimmung'])].copy()
    sort_cols = [c for c in [wg_col, 'Pos. (Bestellung)', 'Pos. (AB)'] if c in rows_for_wg.columns]
    if sort_cols:
        rows_for_wg = rows_for_wg.sort_values(sort_cols, na_position='last')

    styles = {
        'green_font': Font(color="008000"),
        'dark_green_font': Font(color="006400", bold=True),
        'red_font': Font(color="FF0000", bold=True),
        'orange_font': Font(color="FFA500"),
        'purple_fill': PatternFill(start_color="E6E6FA", end_color="E6E6FA", fill_type="solid"),
        'blue_fill': PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid"),
        'bold_font': Font(bold=True)
    }

    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        items_df.to_excel(writer, sheet_name="Positionen_Vergleich", index=False)
        
        df_match.to_excel(writer, sheet_name="Übereinstimmung_Vergleich", index=False)
        df_mismatch.to_excel(writer, sheet_name="Keine Übereinstimmung_Vergleich", index=False)
        df_review.to_excel(writer, sheet_name="Prüfung_erforderlich_Vergleich", index=False)
        df_missing_in_ab.to_excel(writer, sheet_name="Fehlt_in_AB_Vergleich", index=False)
        df_missing_in_order.to_excel(writer, sheet_name="Fehlt_in_Bestellung_Vergleich", index=False)

        header_rows_df.to_excel(writer, sheet_name="Kopf_Vergleich", index=False)
        header_summary_df.to_excel(writer, sheet_name="Kopf_Zusammenfassung", index=False)

        ws_header = writer.sheets["Kopf_Vergleich"]
        header_cols_map = {col_name: i + 1 for i, col_name in enumerate(header_rows_df.columns)}
        if "Urteil" in header_cols_map:
            for r_idx, row in header_rows_df.iterrows():
                excel_row = r_idx + 2
                verdict = row.get("Urteil")
                font_style = None
                if verdict == 'Übereinstimmung': font_style = styles['green_font']
                elif verdict == 'Keine Übereinstimmung': font_style = styles['red_font']
                elif verdict == 'Prüfung erforderlich': font_style = styles['orange_font']
                
                if font_style:
                    ws_header.cell(row=excel_row, column=header_cols_map["Urteil"]).font = font_style
                    ws_header.cell(row=excel_row, column=header_cols_map["Begründung"]).font = font_style
                
                if verdict in ['Keine Übereinstimmung', 'Prüfung erforderlich']:
                    ws_header.cell(row=excel_row, column=header_cols_map["Wert (Bestellung)"]).font = styles['red_font']
                    ws_header.cell(row=excel_row, column=header_cols_map["Wert (AB)"]).font = styles['red_font']

        ws_summary = writer.sheets["Kopf_Zusammenfassung"]
        summary_cols_map = {col_name: i + 1 for i, col_name in enumerate(header_summary_df.columns)}
        if not header_summary_df.empty and "Urteil" in summary_cols_map:
            verdict = header_summary_df.iloc[0].get("Urteil")
            font_style = None
            if verdict == 'Übereinstimmung': font_style = styles['green_font']
            elif verdict == 'Keine Übereinstimmung': font_style = styles['red_font']
            elif verdict == 'Prüfung erforderlich': font_style = styles['orange_font']
            
            if font_style:
                ws_summary.cell(row=2, column=summary_cols_map["Urteil"]).font = font_style
                ws_summary.cell(row=2, column=summary_cols_map["Begründung"]).font = font_style

        apply_styling_to_item_sheet(writer.sheets["Positionen_Vergleich"], items_df, urteil_col, styles)
        apply_styling_to_item_sheet(writer.sheets["Übereinstimmung_Vergleich"], df_match, urteil_col, styles)
        apply_styling_to_item_sheet(writer.sheets["Keine Übereinstimmung_Vergleich"], df_mismatch, urteil_col, styles)
        apply_styling_to_item_sheet(writer.sheets["Prüfung_erforderlich_Vergleich"], df_review, urteil_col, styles)
        apply_styling_to_item_sheet(writer.sheets["Fehlt_in_AB_Vergleich"], df_missing_in_ab, urteil_col, styles)
        apply_styling_to_item_sheet(writer.sheets["Fehlt_in_Bestellung_Vergleich"], df_missing_in_order, urteil_col, styles)
        
        sheet_name_wg = "Nach_WG"
        startrow = 0
        if rows_for_wg.empty:
            pd.DataFrame([{"Hinweis": "Keine Datensätze mit Urteil ‚Übereinstimmung‘ oder ‚Keine Übereinstimmung‘."}])\
              .to_excel(writer, sheet_name=sheet_name_wg, index=False, startrow=startrow)
        else:
            for wg_value, sub_df in rows_for_wg.groupby(wg_col, dropna=False):
                label = f"WG: {wg_value}" if pd.notna(wg_value) else "WG: (leer)"
                header_df = pd.DataFrame([[label]])
                header_df.to_excel(writer, sheet_name=sheet_name_wg, index=False, header=False, startrow=startrow)
                ws2 = writer.sheets[sheet_name_wg]
                ws2.cell(row=startrow + 1, column=1).font = styles['bold_font']
                ws2.merge_cells(start_row=startrow + 1, start_column=1, end_row=startrow + 1, end_column=len(sub_df.columns))
                startrow += 1

                sub_df.to_excel(writer, sheet_name=sheet_name_wg, index=False, startrow=startrow)
                
                sub_cols_map = {col_name: i + 1 for i, col_name in enumerate(sub_df.columns)}
                for r_idx, row in sub_df.iterrows():
                    excel_row = startrow + 2 + sub_df.index.get_loc(r_idx)
                    verdict = row.get(urteil_col)
                    is_special = is_special_cuttable_item_from_df_row(row)
                    is_item_passleiste = is_passleiste_from_df_row(row)
                    
                                        # --- REPLACE WITH THIS BLOCK ---
                    font_style = None
                    if verdict == 'Übereinstimmung':
                        special_rule_triggered = False
                        if is_special:
                            for dim in ['Breite', 'Tiefe', 'Höhe']:
                                order_col, ab_col = f'{dim} (Bestellung)', f'{dim} (AB)'
                                if pd.notna(row.get(order_col)) and pd.notna(row.get(ab_col)):
                                    try:
                                        if float(row.get(order_col)) != float(row.get(ab_col)):
                                            special_rule_triggered = True
                                            break
                                    except (ValueError, TypeError):
                                        pass
                        
                        if special_rule_triggered:
                            font_style = styles['dark_green_font']
                        else:
                            font_style = styles['green_font']

                    elif verdict == 'Keine Übereinstimmung':
                        font_style = styles['red_font']
                    
                    if font_style:
                        ws2.cell(row=excel_row, column=sub_cols_map[urteil_col]).font = font_style
                        ws2.cell(row=excel_row, column=sub_cols_map['Begründung']).font = font_style
                    
                    if verdict == 'Keine Übereinstimmung':
                        check_pairs = [
                            ('Stück (Bestellung)', 'Stück (AB)', False), ('Ausrichtung (Bestellung)', 'Ausrichtung (AB)', False),
                            ('Breite (Bestellung)', 'Breite (AB)', True), ('Tiefe (Bestellung)', 'Tiefe (AB)', True),
                            ('Höhe (Bestellung)', 'Höhe (AB)', True),
                        ]
                        for col2, col1, is_dim in check_pairs:
                            if 'Ausrichtung' in col1 and is_item_passleiste:
                                continue
                            
                            if col1 in row and col2 in row and are_values_different(row[col1], row[col2], is_numeric_dim=is_dim, is_special_item=is_special):
                                ws2.cell(row=excel_row, column=sub_cols_map[col1]).font = styles['red_font']
                                ws2.cell(row=excel_row, column=sub_cols_map[col2]).font = styles['red_font']

                startrow += len(sub_df) + 2

              # --- START: Corrected 'Unterkategorien' Section ---
        sheet_name_cat = "Unterkategorien"
        
        # Define categories and their keywords
        categories = {
            "ZV": "Besteckein",
            "Abdeckboden": "Abdeckboden",
            "Arbeitsplatte": "Arbeitsplatte",
            "Nischen": "Nischenverkleidung",
            "Sockel": "Sockelblende",
            "Unterschrank": "Unterschrank"
        }

        # Write the main column headers once at the top
        items_df.head(0).to_excel(writer, sheet_name=sheet_name_cat, index=False)
        ws_cat = writer.sheets[sheet_name_cat]

        current_excel_row = 2 
        category_fill = styles['blue_fill']
        category_font = styles['bold_font']
        cols_map = {col_name: i + 1 for i, col_name in enumerate(items_df.columns)}

        # Keep track of indices that have been assigned to a category
        used_indices = set()

        # --- Loop 1: Process all defined categories ---
        for category_name, keyword in categories.items():
            sub_df = items_df[items_df['Artikeltext (AB)'].str.contains(keyword, case=False, na=False)].copy()

            if sub_df.empty:
                continue
            
            used_indices.update(sub_df.index)

            # Write and style the category header
            category_header_cell = ws_cat.cell(row=current_excel_row, column=1, value=category_name)
            category_header_cell.fill = category_fill
            category_header_cell.font = category_font
            ws_cat.merge_cells(start_row=current_excel_row, start_column=1, end_row=current_excel_row, end_column=len(items_df.columns))
            current_excel_row += 1

            # Write the data and apply styling
            sub_df.to_excel(writer, sheet_name=sheet_name_cat, index=False, header=False, startrow=current_excel_row - 1)
            
            for r_offset, (r_idx, row_data) in enumerate(sub_df.iterrows()):
                excel_row_to_style = current_excel_row + r_offset
                verdict = row_data.get(urteil_col)
                is_special = is_special_cuttable_item_from_df_row(row_data)
                is_item_passleiste = is_passleiste_from_df_row(row_data)

                fill_style = None
                if verdict == 'Fehlt in Auftragsbestätigung': fill_style = styles['purple_fill']
                elif verdict == 'Fehlt in Bestellung': fill_style = styles['blue_fill']
                
                if fill_style:
                    for c_idx in range(1, len(items_df.columns) + 1): 
                        ws_cat.cell(row=excel_row_to_style, column=c_idx).fill = fill_style
                    continue

                               # --- REPLACE WITH THIS BLOCK ---
                font_style = None
                if verdict == 'Übereinstimmung':
                    special_rule_triggered = False
                    if is_special:
                        for dim in ['Breite', 'Tiefe', 'Höhe']:
                            order_col, ab_col = f'{dim} (Bestellung)', f'{dim} (AB)'
                            if pd.notna(row_data.get(order_col)) and pd.notna(row_data.get(ab_col)):
                                try:
                                    if float(row_data.get(order_col)) != float(row_data.get(ab_col)):
                                        special_rule_triggered = True
                                        break
                                except (ValueError, TypeError):
                                    pass
                    
                    if special_rule_triggered:
                        font_style = styles['dark_green_font']
                    else:
                        font_style = styles['green_font']

                elif verdict == 'Keine Übereinstimmung':
                    font_style = styles['red_font']
                elif verdict == 'Prüfung erforderlich':
                    font_style = styles['orange_font']
                
                if font_style:
                    ws_cat.cell(row=excel_row_to_style, column=cols_map[urteil_col]).font = font_style
                    if 'Begründung' in cols_map: 
                        ws_cat.cell(row=excel_row_to_style, column=cols_map['Begründung']).font = font_style

                if verdict in ['Keine Übereinstimmung', 'Prüfung erforderlich']:
                    check_pairs = [('Stück (Bestellung)', 'Stück (AB)', False), ('Ausrichtung (Bestellung)', 'Ausrichtung (AB)', False), ('Breite (Bestellung)', 'Breite (AB)', True), ('Tiefe (Bestellung)', 'Tiefe (AB)', True), ('Höhe (Bestellung)', 'Höhe (AB)', True)]
                    for col2, col1, is_dim in check_pairs:
                        if 'Ausrichtung' in col1 and is_item_passleiste: continue
                        if col1 in row_data and col2 in row_data and are_values_different(row_data[col1], row_data[col2], is_numeric_dim=is_dim, is_special_item=is_special):
                            ws_cat.cell(row=excel_row_to_style, column=cols_map[col1]).font = styles['red_font']
                            ws_cat.cell(row=excel_row_to_style, column=cols_map[col2]).font = styles['red_font']

            current_excel_row += len(sub_df)
            current_excel_row += 1 

        # --- Loop 2: Process the 'Sonstiges' (Miscellaneous) category ---
        sonstiges_df = items_df[~items_df.index.isin(used_indices)].copy()
        
        if not sonstiges_df.empty:
            category_header_cell = ws_cat.cell(row=current_excel_row, column=1, value="Sonstiges")
            category_header_cell.fill = category_fill
            category_header_cell.font = category_font
            ws_cat.merge_cells(start_row=current_excel_row, start_column=1, end_row=current_excel_row, end_column=len(items_df.columns))
            current_excel_row += 1

            sonstiges_df.to_excel(writer, sheet_name=sheet_name_cat, index=False, header=False, startrow=current_excel_row - 1)

            for r_offset, (r_idx, row_data) in enumerate(sonstiges_df.iterrows()):
                excel_row_to_style = current_excel_row + r_offset
                verdict = row_data.get(urteil_col)
                is_special = is_special_cuttable_item_from_df_row(row_data)
                is_item_passleiste = is_passleiste_from_df_row(row_data)
                
                fill_style = None
                if verdict == 'Fehlt in Auftragsbestätigung': fill_style = styles['purple_fill']
                elif verdict == 'Fehlt in Bestellung': fill_style = styles['blue_fill']

                if fill_style:
                    for c_idx in range(1, len(items_df.columns) + 1): 
                        ws_cat.cell(row=excel_row_to_style, column=c_idx).fill = fill_style
                    continue

                                # --- REPLACE WITH THIS BLOCK ---
                font_style = None
                if verdict == 'Übereinstimmung':
                    special_rule_triggered = False
                    if is_special:
                        for dim in ['Breite', 'Tiefe', 'Höhe']:
                            order_col, ab_col = f'{dim} (Bestellung)', f'{dim} (AB)'
                            if pd.notna(row_data.get(order_col)) and pd.notna(row_data.get(ab_col)):
                                try:
                                    if float(row_data.get(order_col)) != float(row_data.get(ab_col)):
                                        special_rule_triggered = True
                                        break
                                except (ValueError, TypeError):
                                    pass
                    
                    if special_rule_triggered:
                        font_style = styles['dark_green_font']
                    else:
                        font_style = styles['green_font']

                elif verdict == 'Keine Übereinstimmung':
                    font_style = styles['red_font']
                elif verdict == 'Prüfung erforderlich':
                    font_style = styles['orange_font']
                
                if font_style:
                    ws_cat.cell(row=excel_row_to_style, column=cols_map[urteil_col]).font = font_style
                    if 'Begründung' in cols_map: 
                        ws_cat.cell(row=excel_row_to_style, column=cols_map['Begründung']).font = font_style
                
                if verdict in ['Keine Übereinstimmung', 'Prüfung erforderlich']:
                    check_pairs = [('Stück (Bestellung)', 'Stück (AB)', False), ('Ausrichtung (Bestellung)', 'Ausrichtung (AB)', False), ('Breite (Bestellung)', 'Breite (AB)', True), ('Tiefe (Bestellung)', 'Tiefe (AB)', True), ('Höhe (Bestellung)', 'Höhe (AB)', True)]
                    for col2, col1, is_dim in check_pairs:
                        if 'Ausrichtung' in col1 and is_item_passleiste: continue
                        if col1 in row_data and col2 in row_data and are_values_different(row_data[col1], row_data[col2], is_numeric_dim=is_dim, is_special_item=is_special):
                            ws_cat.cell(row=excel_row_to_style, column=cols_map[col1]).font = styles['red_font']
                            ws_cat.cell(row=excel_row_to_style, column=cols_map[col2]).font = styles['red_font']
        # --- END: Corrected 'Unterkategorien' Section ---
        
        # This loop should be next
        for sheet_name in writer.sheets:
            auto_size_columns(writer.sheets[sheet_name])
        # ...









        for sheet_name in writer.sheets:
            auto_size_columns(writer.sheets[sheet_name])

    out.seek(0)

    # --- Email sending using dedicated email service ---
    try:
        # Build summary stats from items_df
        summary_stats = {
            'total_items': int(len(items_df)),
            'matches': int((items_df['Urteil'] == 'Übereinstimmung').sum()),
            'mismatches': int((items_df['Urteil'] == 'Keine Übereinstimmung').sum()),
            'review_required': int((items_df['Urteil'] == 'Prüfung erforderlich').sum()),
            'missing_in_order': int((items_df['Urteil'] == 'Fehlt in Bestellung').sum()),
            'missing_in_confirmation': int((items_df['Urteil'] == 'Fehlt in Auftragsbestätigung').sum()),
        }

        # Send email using the dedicated email service
        from email_service import EmailService
        email_service = EmailService()
        
        # Send mismatch email with Excel attachment
        success, message = email_service.send_mismatch_email(
            order_header=order_hdr,
            ab_header=ab_hdr,
            items_df=items_df,
            summary_stats=summary_stats,
            excel_data=out.getvalue()
        )
        
        if success:
            if "No mismatches found" in message:
                st.info("✅ Keine Abweichungen gefunden - E-Mail wird nicht gesendet.")
            else:
                st.success(f"📧 {message}")
        else:
            st.warning(f"⚠️ E-Mail konnte nicht gesendet werden: {message}")
            
    except ImportError:
        st.warning("⚠️ Email service module not found. E-Mail wird nicht gesendet.")
    except Exception as e:
        print(f"[app.py email] send error: {e}")
        st.warning(f"⚠️ E-Mail konnte nicht gesendet werden: {e}")

    # --- Post results to API with UI + terminal notifications ---
    try:
        summary_stats = {
            'total_items': int(len(items_df)),
            'matches': int((items_df['Urteil'] == 'Übereinstimmung').sum()),
            'mismatches': int((items_df['Urteil'] == 'Keine Übereinstimmung').sum()),
            'review_required': int((items_df['Urteil'] == 'Prüfung erforderlich').sum()),
            'missing_in_order': int((items_df['Urteil'] == 'Fehlt in Bestellung').sum()),
            'missing_in_confirmation': int((items_df['Urteil'] == 'Fehlt in Auftragsbestätigung').sum()),
            'demo_data_used': demo_used,
        }
        # Extract order_number and ab_number from headers for linking
        order_number = None
        ab_number = None
        if isinstance(order_hdr, dict):
            order_number = order_hdr.get('bestellung') or order_hdr.get('Bestellung')
        if isinstance(ab_hdr, dict):
            ab_number = ab_hdr.get('ab_nr') or ab_hdr.get('AB-Nr') or ab_hdr.get('ab_number')
        
        # Use the SAME comparison_id from file upload to link files to results
        api_envelope = convert_streamlit_results_to_api_format(
            order_hdr, ab_hdr, header_rows, header_overall, items_df, summary_stats,
            comparison_id=comparison_id,  # ← CRITICAL: Same ID used in file upload
            order_number=order_number,
            ab_number=ab_number
        )
        
        # Send results to Flask API (for local processing/logging)
        posted = post_results_to_api(api_envelope)
        if posted:
            st.info("📡 API-Update gesendet (POST /api/update).")
            print("[app.py api] update posted successfully")
        else:
            st.warning("⚠️ Konnte API nicht erreichen – Ergebnisse lokal.")
            print("[app.py api] update failed")
        
        # Send results to Laravel with comparison_id for linking
        laravel_success, laravel_msg = send_results_to_laravel(api_envelope, comparison_id=comparison_id)
        if laravel_success:
            st.success(f"📤 Ergebnisse an Laravel gesendet (comparison_id: {comparison_id})")
            print(f"[app.py laravel] ✅ Results sent to Laravel: {laravel_msg}")
        else:
            if "not configured" not in laravel_msg.lower():
                st.warning(f"⚠️ Laravel Results Upload: {laravel_msg}")
            print(f"[app.py laravel] ⚠️ Results upload: {laravel_msg}")
    except Exception as e:
        st.warning(f"⚠️ Fehler beim API-Update: {e}")
        print(f"[app.py api] exception: {e}")

    progress.progress(100)
    st.success("Fertig! Du kannst die Excel-Datei unten herunterladen.")
    st.download_button(
        "⬇️ Vergleich als Excel herunterladen",
        data=out,
        file_name="vergleich_bestellung_ab.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

# =========================
# --- RUN ---
# =========================
if run:
    if not (order_pdf and ab_pdf):
        st.warning("Bitte beide PDFs hochladen.")
    else:
        run_pipeline(order_pdf, ab_pdf, model_name, accept_threshold)