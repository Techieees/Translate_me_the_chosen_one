# This code has been written by Florian Demir (Sustainability Data Analyst)
# Translates only specific rows in one sheet, but keeps all sheets in the output
# Python version: 3.13.3

import pandas as pd
from deep_translator import GoogleTranslator
from datetime import datetime

# 1. Define input and output paths
input_path = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\normalized_emission_factor_mapping_with_spend_euro.xlsx"
output_path = rf"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\normalized_emission_factor_mapping_translated_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

# 2. Load all sheets
xls = pd.ExcelFile(input_path)
translator = GoogleTranslator(source="auto", target="en")

# 3. Target sheet name and filter condition
target_sheet = "Scope 3 Cat 1 Services Spend"
target_files = ["MC Prefab.xlsx", "Mecwide Nordics.xlsx"]

# 4. Store translated sheets
translated_sheets = {}

for sheet_name in xls.sheet_names:
    df = pd.read_excel(xls, sheet_name=sheet_name)

    if sheet_name == target_sheet and "Source_File" in df.columns:
        df_translated = df.copy()

        # only translate rows matching condition
        condition = df["Source_File"].isin(target_files)

        for col in df.columns:
            if col != "Source_File":  # skip Source_File column
                mask = condition & df[col].notna()
                if mask.any():
                    values_to_translate = df.loc[mask, col].astype(str).tolist()
                    try:
                        translated = translator.translate_batch(values_to_translate)
                        df_translated.loc[mask, col] = translated
                    except Exception:
                        pass  # fallback: keep original
        translated_sheets[sheet_name] = df_translated
    else:
        # all other sheets unchanged
        translated_sheets[sheet_name] = df

# 5. Save all sheets into output
with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    for sheet_name, df in translated_sheets.items():
        df.to_excel(writer, sheet_name=sheet_name, index=False)

print(f" Translation completed. File saved to: {output_path}")
