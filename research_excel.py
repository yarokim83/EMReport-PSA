import pandas as pd
import os

def analyze_excel(file_path):
    print(f"--- Analyzing: {os.path.basename(file_path)} ---")
    try:
        engine = 'xlrd' if file_path.endswith('.xls') else None
        df = pd.read_excel(file_path, engine=engine)
        print(f"Columns ({len(df.columns)}):")
        for i, col in enumerate(df.columns):
            print(f"  {i}: {col}")
        
        # Check if index 6 exists
        if len(df.columns) > 6:
            print(f"  Col 6 (G) Title: {df.columns[6]}")
            # print(f"  First row (index 6): {df.iloc[0, 6]}")
        else:
            print("  Col 6 (G) does not exist.")
            
    except Exception as e:
        print(f"Error analyzing {file_path}: {e}")

excel_dir = r'c:\Users\baewoong.kim\.gemini\EMReport\Excel'
for f in os.listdir(excel_dir):
    if f.endswith('.xls') or f.endswith('.xlsx'):
        analyze_excel(os.path.join(excel_dir, f))
