# This code has been written by Florian Demir (Sustainability Data Analyst)
# Translates only specific rows & specific columns in multiple sheets, keeps all sheets in output
# Python version: 3.13.3

import pandas as pd
from deep_translator import GoogleTranslator
from datetime import datetime

# 1. Define input and output paths
input_path = r"C:\Users\FlorianDemir\Desktop\Desktop- August\normalized_emission_factor_mapping_with_spend_euro_20260427_133441.xlsx"
output_path = rf"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\normalized_emission_factor_mapping_translated_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

# 2. Load all sheets
xls = pd.ExcelFile(input_path)
translator = GoogleTranslator(source="auto", target="en")

# 3. Target sheets, files, and columns
target_sheet1 = "Scope 3 Cat 1 Services Spend"
target_sheet2 = "Scope 3 Cat 1 Goods Spend"
target_sheet3 = "Scope 1 Fuel Usage Activity"
target_sheet4 = "Scope 3 Cat 8 Fuel Usage Activi"

target_files1 = ["MC Prefab.xlsx", "Mecwide Nordics.xlsx", "DC Piping.xlsx",]
target_files2 = ["MC Prefab.xlsx", "Mecwide Nordics.xlsx", "DC Piping.xlsx", "Velox.xlsx"]
target_files3 = ["Velox.xlsx"]
target_files4 = ["Velox.xlsx"]

columns_to_translate1 = ["Service Provided", "Service Provider Function"]
columns_to_translate2 = ["Product type", "Product description"]
columns_to_translate3 = ["Vehicle Type"]
columns_to_translate4 = ["Vehicle Type"]

# 4. Store translated sheets
translated_sheets = {}

for sheet_name in xls.sheet_names:
    df = pd.read_excel(xls, sheet_name=sheet_name)

    # --- Scope 3 Cat 1 Services Spend ---
    if sheet_name == target_sheet1 and "Source_File" in df.columns:
        df_translated = df.copy()
        condition = df["Source_File"].isin(target_files1)

        for col in columns_to_translate1:
            if col in df.columns:
                mask = condition & df[col].notna()
                if mask.any():
                    values_to_translate = df.loc[mask, col].astype(str).tolist()
                    try:
                        translated = translator.translate_batch(values_to_translate)
                        df_translated.loc[mask, col] = translated
                    except Exception:
                        pass
        translated_sheets[sheet_name] = df_translated

    # --- Scope 3 Cat 1 Goods Spend ---
    elif sheet_name == target_sheet2 and "Source_File" in df.columns:
        df_translated = df.copy()
        condition = df["Source_File"].isin(target_files2)

        for col in columns_to_translate2:
            if col in df.columns:
                mask = condition & df[col].notna()
                if mask.any():
                    values_to_translate = df.loc[mask, col].astype(str).tolist()
                    try:
                        translated = translator.translate_batch(values_to_translate)
                        df_translated.loc[mask, col] = translated
                    except Exception:
                        pass
        translated_sheets[sheet_name] = df_translated

    # --- Scope 1 Fuel Usage Activity ---
    elif sheet_name == target_sheet3 and "Source_File" in df.columns:
        df_translated = df.copy()
        condition = df["Source_File"].isin(target_files3)

        for col in columns_to_translate3:
            if col in df.columns:
                mask = condition & df[col].notna()
                if mask.any():
                    values_to_translate = df.loc[mask, col].astype(str).tolist()
                    try:
                        translated = translator.translate_batch(values_to_translate)
                        df_translated.loc[mask, col] = translated
                    except Exception:
                        pass
        translated_sheets[sheet_name] = df_translated

    # --- Scope 3 Cat 8 Fuel Usage Activity ---
    elif sheet_name == target_sheet4 and "Source_File" in df.columns:
        df_translated = df.copy()
        condition = df["Source_File"].isin(target_files4)

        for col in columns_to_translate4:
            if col in df.columns:
                mask = condition & df[col].notna()
                if mask.any():
                    values_to_translate = df.loc[mask, col].astype(str).tolist()
                    try:
                        translated = translator.translate_batch(values_to_translate)
                        df_translated.loc[mask, col] = translated
                    except Exception:
                        pass
        translated_sheets[sheet_name] = df_translated

    else:
        # keep unchanged
        translated_sheets[sheet_name] = df

# 5. Save all sheets
with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    for sheet_name, df in translated_sheets.items():
        df.to_excel(writer, sheet_name=sheet_name, index=False)

print(f" Translation completed. File saved to: {output_path}")
