# This code has been written by Florian Demir (Sustainability Data Analyst)
# It translates all cell values in an Excel file (except headers) into English
# Python version: 3.13.3

from datetime import datetime
import pandas as pd
from deep_translator import GoogleTranslator

# 1. Define input and output paths
input_path = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\normalized_emission_factor_mapping_with_spend_euro.xlsx"
output_path = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\normalized_emission_factor_mapping_translated_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

# 2. Load the Excel file (all sheets)
xls = pd.ExcelFile(input_path)
translator = GoogleTranslator(source='auto', target='en')


def datetime_now():
    from datetime import datetime
    return datetime.now()

def datetime_now_str():
    return datetime.now(). strftime('%Y%m%d_%H%M%S')

def translate_value(val):
    if pd.isna(val): # skip Nan
        return val
    try:
        # Convert to string, translate, then return
        return translator.translate(str(val))
    except Exception:
        return val # fallback if translation fails


translated_sheets = {}
for sheet_name in xls.sheet_names:
    df = pd.read_excel(xls, sheet_name=sheet_name)
    
    # Keep headers as they are, translate only cell values
    
    df_translated = df.applymap(lambda x: translate_value(x))
    translated_sheets[sheet_name] = df_translated
    
    #Save into new Excel file
with pd.ExcelWriter(output_path, engine = 'openpyxl') as writer:
    for sheet_name, df in translated_sheets.items():
        df.to_excel(writer, sheet_name=sheet_name, index=False)



















# 3. Function to translate a single value
def translate_value(val):
    if pd.isna(val):  # skip NaN
        return val
    try:
        # Convert to string, translate, then return
        return translator.translate(str(val))
    except Exception:
        return val  # fallback if translation fails

# 4. Process all sheets
translated_sheets = {}
for sheet_name in xls.sheet_names:
    df = pd.read_excel(xls, sheet_name=sheet_name)

    # Keep headers as they are, translate only cell values
    df_translated = df.applymap(lambda x: translate_value(x))

    translated_sheets[sheet_name] = df_translated

# 5. Save into new Excel file
with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    for sheet_name, df in translated_sheets.items():
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        


print(f" Translation completed. File saved to: {output_path}")
