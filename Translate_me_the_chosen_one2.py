# This code has been written by Florian Demir (Sustainability Data Analyst)
# Optimized version using deep-translator batch translation
# Python version: 3.13.3

import pandas as pd
from deep_translator import GoogleTranslator
from datetime import datetime

# 1. Define input and output paths
input_path = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\normalized_emission_factor_mapping_with_spend_euro.xlsx"
output_path = rf"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\normalized_emission_factor_mapping_translated_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

# 2. Load the Excel file (all sheets)
xls = pd.ExcelFile(input_path)
translator = GoogleTranslator(source="auto", target="en")

# 3. Function to batch translate a list of values
def translate_column(values):
    cleaned = [str(v) if pd.notna(v) else "" for v in values]
    try:
        translated = translator.translate_batch(cleaned)
        return [t if t else None for t in translated]
    except Exception:
        return values  # fallback if batch fails

# 4. Process all sheets
translated_sheets = {}
for sheet_name in xls.sheet_names:
    df = pd.read_excel(xls, sheet_name=sheet_name)

    df_translated = df.copy()
    for col in df.columns:
        df_translated[col] = translate_column(df[col].tolist())

    translated_sheets[sheet_name] = df_translated

# 5. Save into new Excel file
with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    for sheet_name, df in translated_sheets.items():
        df.to_excel(writer, sheet_name=sheet_name, index=False)

print(f" Translation completed. File saved to: {output_path}")
