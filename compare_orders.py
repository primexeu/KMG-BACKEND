import pandas as pd
import openai
import os
import json
from tqdm import tqdm # Optional: for a nice progress bar

# --- CONFIGURATION ---
# PASTE YOUR OPENAI API KEY HERE
# This is the only line you need to change.
API_KEY = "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"


# Define the paths to your Excel files
# These names must match the files you created in Step 1
FILE_PATH_1 = 'order_confirmation.xlsx' 
FILE_PATH_2 = 'order_details.xlsx' 
OUTPUT_FILE = 'comparison_results.xlsx'

# --- 1. DATA LOADING AND PREPARATION ---

def load_and_prepare_data(filepath):
    """Loads an Excel file and prepares the 'typ_nr' column for merging."""
    try:
        df = pd.read_excel(filepath)
        if 'typ_nr' in df.columns:
            # Standardize the join key: convert to string and remove whitespace
            df['typ_nr'] = df['typ_nr'].astype(str).str.strip()
            return df
        else:
            print(f"Error: 'typ_nr' column not found in {filepath}")
            return None
    except FileNotFoundError:
        print(f"Error: The file '{filepath}' was not found.")
        return None

# --- 2. GPT-4o COMPARISON FUNCTION ---

def get_ai_comparison(row, client):
    """
    Sends a row of merged data to the OpenAI API for comparison and returns
    a verdict and reason.
    """
    def to_str(value):
        # Converts values to string for the prompt, handling empty cells
        return "" if pd.isna(value) else str(value)

    prompt = f"""
    **SYSTEM INSTRUCTION:**
    You are a meticulous Data Auditor comparing an order confirmation (Source 1) with the original order (Source 2). Your task is to find discrepancies. Your entire output must be a single, valid JSON object.

    **COMPARISON CRITERIA:**
    - **Match:** The core product, quantity (stueck), L/R orientation (a), and all dimensions (breite, tiefe, hoehe) are functionally identical. Minor text variations are acceptable.
    - **Mismatch:** Declare a mismatch if there is any significant difference in quantity, L/R orientation, a key product feature, or any dimension. Be specific about what is different.

    **INPUT DATA:**
    | Column      | Source 1 (Confirmation) | Source 2 (Order)       |
    | :---------- | :---------------------- | :--------------------- |
    | stueck      | {to_str(row['stueck_f1'])}      | {to_str(row['stueck_f2'])}      |
    | a (L/R)     | {to_str(row['a_f1'])}           | {to_str(row['a_f2'])}           |
    | artikeltext | "{to_str(row['artikeltext_f1'])}" | "{to_str(row['artikeltext_f2'])}" |
    | breite      | {to_str(row['breite_f1'])}      | {to_str(row['breite_f2'])}      |
    | tiefe       | {to_str(row['tiefe_f1'])}       | {to_str(row['tiefe_f2'])}       |
    | hoehe       | {to_str(row['hoehe_f1'])}       | {to_str(row['hoehe_f2'])}       |

    **REQUIRED OUTPUT FORMAT (JSON ONLY):**
    {{
      "verdict": "[Match/Mismatch]",
      "reason": "State the exact difference found or confirm consistency."
    }}
    """
    
    try:
        response = client.chat.completions.create(
            model="gpt-5-chat-latest",
            messages=[
                {"role": "system", "content": "You are a data auditing assistant that only responds with JSON."},
                {"role": "user", "content": prompt}
            ],
            response_format={"type": "json_object"},
            temperature=0.0
        )
        result = json.loads(response.choices[0].message.content)
        return result.get("verdict", "Error"), result.get("reason", "Could not parse AI response.")
    except Exception as e:
        print(f"An error occurred with the OpenAI API call: {e}")
        return "API Error", str(e)


# --- 3. MAIN EXECUTION LOGIC ---

if __name__ == "__main__":
    if not API_KEY or "YOUR_OPENAI_API_KEY_HERE" in API_KEY:
        print("CRITICAL ERROR: Your OpenAI API Key is missing. Please edit the script and add it to the API_KEY variable.")
        exit()
        
    print("Initializing OpenAI client...")
    try:
        client = openai.OpenAI(api_key=API_KEY)
    except Exception as e:
        print(f"Failed to initialize OpenAI client: {e}")
        exit()

    print("Loading and preparing data...")
    df1 = load_and_prepare_data(FILE_PATH_1)
    df2 = load_and_prepare_data(FILE_PATH_2)

    if df1 is None or df2 is None:
        print("Execution stopped due to file loading errors.")
        exit()

    print("Merging data on 'typ_nr'...")
    merged_df = pd.merge(
        df1, df2, on='typ_nr', how='outer', suffixes=('_f1', '_f2'), indicator=True
    )

    merged_df['verdict'] = ''
    merged_df['reason'] = ''

    print("Analyzing rows...")
    for index in tqdm(merged_df.index, desc="Processing rows"):
        row = merged_df.loc[index]
        
        if row['_merge'] == 'both':
            verdict, reason = get_ai_comparison(row, client)
            merged_df.loc[index, 'verdict'] = verdict
            merged_df.loc[index, 'reason'] = reason
            
        elif row['_merge'] == 'left_only':
            merged_df.loc[index, 'verdict'] = 'Missing in Order'
            merged_df.loc[index, 'reason'] = f"typ_nr '{row['typ_nr']}' was found in the Confirmation but not in the Order Details."
            
        elif row['_merge'] == 'right_only':
            merged_df.loc[index, 'verdict'] = 'Missing in Confirmation'
            merged_df.loc[index, 'reason'] = f"typ_nr '{row['typ_nr']}' was found in the Order Details but not in the Confirmation."

    print("\nAnalysis complete.")
    
    # --- 4. CLEANUP AND SAVE RESULTS ---
    final_columns = [
        'typ_nr', 'verdict', 'reason', 'artikeltext_f1', 'artikeltext_f2',
        'stueck_f1', 'stueck_f2', 'a_f1', 'a_f2', 'breite_f1', 'breite_f2', 
        'tiefe_f1', 'tiefe_f2', 'hoehe_f1', 'hoehe_f2'
    ]
    final_columns = [col for col in final_columns if col in merged_df.columns]
    final_df = merged_df[final_columns]

    final_df.to_excel(OUTPUT_FILE, index=False)
    
    print(f"\nResults have been saved to '{OUTPUT_FILE}'")
    print("\n--- First 5 rows of the result ---")
    print(final_df.head())