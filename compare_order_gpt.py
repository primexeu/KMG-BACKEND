import os
import json
import re
import pandas as pd
import numpy as np
from tqdm import tqdm

# =========================
# --- CONFIGURATION ---
# =========================

# File paths (keep your existing names)
FILE_PATH_1 = 'order_confirmation.xlsx'
FILE_PATH_2 = 'order_details.xlsx'
OUTPUT_FILE = 'comparison_results.xlsx'  # you can change if you want a new file

# OpenAI API (prefer env var). If you really want to hardcode, set DEFAULT_API_KEY below.
DEFAULT_API_KEY = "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"
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY", DEFAULT_API_KEY)

# Model name (your code used "gpt-5-chat-latest")
OPENAI_MODEL = "gpt-5-chat-latest"

# =========================
# --- UTILITIES ---
# =========================

def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip().lower().replace(" ", "_") for c in df.columns]
    # Ensure expected columns exist
    for col in ['typ_nr','a','stueck','breite','tiefe','hoehe','artikeltext']:
        if col not in df.columns:
            df[col] = np.nan
    # Normalize types
    df['typ_nr'] = df['typ_nr'].astype(str).str.strip()
    # Normalize side 'a'
    df['a'] = df['a'].astype(str).str.strip().str.lower()
    df['a'] = df['a'].replace({'left': 'l', 'right': 'r'})
    df['a'] = df['a'].replace({'l':'L','r':'R'})
    df['a'] = df['a'].where(df['a'].isin(['L','R']), np.nan)

    # Numerics
    for col in ['stueck','breite','tiefe','hoehe']:
        df[col] = pd.to_numeric(df[col], errors='coerce')

    # Text normalization for fuzzy checks if needed later
    df['artikeltext_norm'] = (
        df['artikeltext'].astype(str)
        .str.lower().str.replace(r'\s+', ' ', regex=True).str.strip()
    )
    return df

def load_and_prepare(filepath: str, source_tag: str) -> pd.DataFrame:
    try:
        df = pd.read_excel(filepath)
    except FileNotFoundError:
        raise FileNotFoundError(f"Error: The file '{filepath}' was not found.")
    df = normalize_columns(df)
    df['_src'] = source_tag
    return df

def compute_duplicate_sensitive_keys(df1: pd.DataFrame, df2: pd.DataFrame):
    """
    We only switch to 'join on L/R + occurrence index' for typ_nr values
    that occur more than once in EITHER file. Otherwise, we behave exactly like
    the original merge (join on typ_nr).
    """
    c1 = df1['typ_nr'].value_counts()
    c2 = df2['typ_nr'].value_counts()
    # typ_nr that appear more than once in either file
    dupe_typ = set(c1[c1 > 1].index).union(set(c2[c2 > 1].index))
    return dupe_typ

def assign_join_keys(df: pd.DataFrame, dupe_typ: set, suffix: str) -> pd.DataFrame:
    """
    Build a composite join key that:
      - For non-duplicate typ_nr: key = typ_nr | "" | 0   (so it matches original behavior)
      - For duplicate typ_nr:     key = typ_nr | a | occ, where occ is cumcount within (typ_nr, a)
    """
    df = df.copy()
    # Whether this row's typ_nr is a "duplicate-typ"
    df['_use_a'] = df['typ_nr'].isin(dupe_typ)

    # Group key: typ_nr + (a if duplicate typ_nr else '')
    df['_group_key'] = df['typ_nr'] + '|' + np.where(df['_use_a'], df['a'].fillna(''), '')

    # Occurrence index within the group_key
    df['_occ'] = df.groupby('_group_key').cumcount()

    # Final join key string (helps to have a single column to merge on)
    df[f'_join_key_{suffix}'] = df['typ_nr'] + '|' + np.where(df['_use_a'], df['a'].fillna(''), '') + '|' + df['_occ'].astype(str)
    return df

def parse_verdict_and_reason(text: str):
    """
    The model outputs natural language but starts with:
        VERDICT: Match/Needs Review/Mismatch
        REASON: <free text>

    This function extracts those parts robustly.
    """
    if not isinstance(text, str):
        return "API Error", "Invalid model response."

    verdict_match = re.search(r'(?i)^\s*VERDICT\s*:\s*(Match|Needs Review|Mismatch)\b', text)
    reason_match = re.search(r'(?i)REASON\s*:\s*(.+)', text, re.DOTALL)

    verdict = verdict_match.group(1).title().strip() if verdict_match else "Needs Review"
    reason = reason_match.group(1).strip() if reason_match else text.strip()
    return verdict, reason

def simple_relaxed_compare(row):
    """
    Deterministic fallback:
    - "Match" if all overlapping attributes agree (ignore missing tiefe/hoehe on confirmation),
      and artikeltext looks similar enough.
    - "Needs Review" if no obvious conflicts but info is incomplete.
    - "Mismatch" if a clear conflict exists.
    """
    conflicts = []

    # helper
    def eq(v1, v2):
        if pd.isna(v1) and pd.isna(v2): 
            return True
        if pd.isna(v1) or pd.isna(v2):
            return True  # treat missing on one side as ok for relaxed compare
        return str(v1) == str(v2)

    # relaxed attrs (tiefe/hoehe can be missing in confirmation and still OK)
    relaxed_attrs = ['stueck', 'a', 'breite', 'tiefe', 'hoehe']
    for attr in relaxed_attrs:
        v1 = row.get(f'{attr}_f1', np.nan)
        v2 = row.get(f'{attr}_f2', np.nan)
        if not eq(v1, v2):
            conflicts.append(f"{attr}: {v1} vs {v2}")

    # artikeltext relaxed
    t1 = str(row.get('artikeltext_f1','') or '').lower().strip()
    t2 = str(row.get('artikeltext_f2','') or '').lower().strip()
    text_conflict = False
    if t1 and t2:
        s1, s2 = set(t1.split()), set(t2.split())
        overlap = len(s1 & s2) / max(1, len(s1 | s2))
        text_conflict = overlap < 0.4  # slightly lenient

    if conflicts or text_conflict:
        return "Mismatch", "Conflicts: " + "; ".join(conflicts) + ("; artikeltext differs materially" if text_conflict else "")
    # If no conflicts detected:
    # Check if any side has extra data only (informationally incomplete but consistent):
    missing_bits = []
    for attr in relaxed_attrs:
        v1 = row.get(f'{attr}_f1', np.nan)
        v2 = row.get(f'{attr}_f2', np.nan)
        if pd.isna(v1) and pd.notna(v2):
            missing_bits.append(f"{attr} missing on Confirmation")
        elif pd.isna(v2) and pd.notna(v1):
            missing_bits.append(f"{attr} missing on Order")
    if missing_bits:
        # Under relaxed policy this can still be "Match" unless there were conflicts.
        return "Match", "Data consistent where present; " + ", ".join(missing_bits)

    return "Match", "All key attributes consistent (relaxed)."

# =========================
# --- OPENAI CLIENT ---
# =========================

def init_openai_client():
    if not OPENAI_API_KEY:
        raise RuntimeError("CRITICAL ERROR: OpenAI API key missing. Set OPENAI_API_KEY env var.")
    try:
        import openai
        client = openai.OpenAI(api_key=OPENAI_API_KEY)
        return client
    except Exception as e:
        raise RuntimeError(f"Failed to initialize OpenAI client: {e}")

def ai_compare_row(row, client):
    """
    Natural-language prompt with lenient logic:
    - If text is basically the same and numeric attributes line up where available, call it MATCH
    - Missing tiefe/hoehe in confirmation is OK
    - Only call MISMATCH on clear, material differences
    """
    def to_str(v): return "" if pd.isna(v) else str(v)

    prompt = f"""
You are comparing an order confirmation (Source 1) with the original order (Source 2).
Be practical and lenient:
- If the two lines describe essentially the same item, treat it as a MATCH even if Source 1 omits some details like tiefe or hoehe.
- If breite (and other present attributes) align and only tiefe/hoehe are missing in Source 1, it's still a MATCH.
- Use NEEDS REVIEW only if you are unsure (minor ambiguity without clear conflict).
- Use MISMATCH only for clear, material differences (e.g., conflicting numeric values that would change what is built, or obviously different products).

Return in this exact format (no extra lines before VERDICT):
VERDICT: Match | Needs Review | Mismatch
REASON: one or two short sentences in natural language explaining your judgment.

Data to compare:
| Column      | Source 1 (Confirmation) | Source 2 (Order) |
|-------------|--------------------------|------------------|
| typ_nr      | {to_str(row.get('typ_nr_f1', row.get('typ_nr_f2')))} | {to_str(row.get('typ_nr_f2', row.get('typ_nr_f1')))} |
| stueck      | {to_str(row.get('stueck_f1'))} | {to_str(row.get('stueck_f2'))} |
| a (L/R)     | {to_str(row.get('a_f1'))} | {to_str(row.get('a_f2'))} |
| artikeltext | "{to_str(row.get('artikeltext_f1'))}" | "{to_str(row.get('artikeltext_f2'))}" |
| breite      | {to_str(row.get('breite_f1'))} | {to_str(row.get('breite_f2'))} |
| tiefe       | {to_str(row.get('tiefe_f1'))} | {to_str(row.get('tiefe_f2'))} |
| hoehe       | {to_str(row.get('hoehe_f1'))} | {to_str(row.get('hoehe_f2'))} |
""".strip()

    try:
        response = client.chat.completions.create(
            model=OPENAI_MODEL,
            messages=[
                {"role": "system", "content": "You are a meticulous but pragmatic data auditor. Start your answer with 'VERDICT:' and then 'REASON:'. Keep it natural language and concise."},
                {"role": "user", "content": prompt}
            ],
            temperature=0.0
        )
        text = response.choices[0].message.content
        return parse_verdict_and_reason(text)
    except Exception as e:
        # Fallback to deterministic relaxed logic
        v, r = simple_relaxed_compare(row)
        return v, f"[Fallback] {r}"

# =========================
# --- MAIN ---
# =========================

if __name__ == "__main__":
    print("Loading and preparing data...")
    df1 = load_and_prepare(FILE_PATH_1, 'confirmation')
    df2 = load_and_prepare(FILE_PATH_2, 'order')

    print("Computing duplicate-sensitive join keys...")
    dupe_typ = compute_duplicate_sensitive_keys(df1, df2)
    df1k = assign_join_keys(df1, dupe_typ, 'f1')
    df2k = assign_join_keys(df2, dupe_typ, 'f2')

    # Merge:
    # For unique typ_nr -> keys become "typ_nr||0" on both sides (so acts like join on typ_nr).
    # For duplicated typ_nr -> keys become "typ_nr|a|occurrence", pairing L/L 1st-to-1st, R/R 2nd-to-2nd, etc.
    print("Merging data using duplicate-aware strategy...")
    merged = pd.merge(
        df1k.add_suffix('_f1'), 
        df2k.add_suffix('_f2'),
        left_on=['_join_key_f1_f1'],
        right_on=['_join_key_f2_f2'],
        how='outer',
        indicator=True
    )

    # Initialize verdict/reason columns
    merged['verdict'] = ''
    merged['reason'] = ''

    # Try to init OpenAI client; if it fails, we’ll use deterministic fallback throughout
    client = None
    try:
        client = init_openai_client()
        print("OpenAI client initialized.")
    except Exception as e:
        print(str(e))
        print("Proceeding with deterministic fallback comparisons only.")

    print("Analyzing rows...")
    for idx in tqdm(merged.index, desc="Processing rows"):
        row = merged.loc[idx]

        if row['_merge'] == 'both':
            # AI comparison (or deterministic fallback inside)
            verdict, reason = ai_compare_row(row, client) if client else simple_relaxed_compare(row)
            merged.at[idx, 'verdict'] = verdict
            merged.at[idx, 'reason']  = reason

        elif row['_merge'] == 'left_only':
            merged.at[idx, 'verdict'] = 'Missing in Order'
            tnr = row.get('typ_nr_f1', '')
            aside = row.get('a_f1', '')
            merged.at[idx, 'reason']  = f"typ_nr '{tnr}'{(' ' + str(aside)) if pd.notna(aside) else ''} found in Confirmation but not in Order."

        elif row['_merge'] == 'right_only':
            merged.at[idx, 'verdict'] = 'Missing in Confirmation'
            tnr = row.get('typ_nr_f2', '')
            aside = row.get('a_f2', '')
            merged.at[idx, 'reason']  = f"typ_nr '{tnr}'{(' ' + str(aside)) if pd.notna(aside) else ''} found in Order but not in Confirmation."

    print("\nAnalysis complete. Saving results...")

    # Final column selection (preserve your original output shape)
    final_columns = [
        # keys
        'typ_nr_f1', 'typ_nr_f2',
        # outputs
        'verdict', 'reason',
        # context
        'artikeltext_f1', 'artikeltext_f2',
        'stueck_f1', 'stueck_f2',
        'a_f1', 'a_f2',
        'breite_f1', 'breite_f2',
        'tiefe_f1', 'tiefe_f2',
        'hoehe_f1', 'hoehe_f2'
    ]
    final_columns = [c for c in final_columns if c in merged.columns]
    final_df = merged[final_columns].copy()
    final_df.to_excel(OUTPUT_FILE, index=False)

    print(f"Results saved to '{OUTPUT_FILE}'.")
    print("\n--- First 5 rows of the result ---")
    print(final_df.head())
