import pandas as pd
import re
import sys
import os

sys.stdout.reconfigure(encoding='utf-8')

# Read datasets
file_path = 'HPNT QC TC WORK ITEM LIST.xlsx'
df_qc = pd.read_excel(file_path, sheet_name='QC')
df_tc = pd.read_excel(file_path, sheet_name='TC')

# Some columns might have spaces at the end, so let's strip them
df_qc.columns = [c.strip() for c in df_qc.columns]
df_tc.columns = [c.strip() for c in df_tc.columns]

# Read Component types and standardize
df_comp = pd.read_excel(file_path, sheet_name='Component type')
df_comp = df_comp.dropna(subset=['component', 'Full name'])
df_comp['component'] = df_comp['component'].astype(str).str.strip()
df_comp['Full name'] = df_comp['Full name'].astype(str).str.strip()

# Create a mapping list from the component sheet
comps = df_comp[['component', 'Full name']].drop_duplicates().to_dict('records')

# Helper function to remove special chars and lowercase
def clean_text(text):
    if pd.isna(text):
        return ""
    # remove special chars and parentheses content, then lower
    text = str(text).lower()
    text = re.sub(r'\(.*?\)', '', text)  # remove (H), (G), etc.
    text = re.sub(r'[^a-zA-Z0-9\s]', ' ', text)
    return text.strip()

# Custom manual overrides for ambiguous names
MANUAL_OVERRIDES = {
    'fls': 'LS', # Limit Switch
    'arck': 'SS', 
    'cps': 'SS', # Sensor
    'tps': 'SPS', # SPS/Scanner
    '안티콜리젼': 'SS',
    'remote manager': 'CT', # PC
    'plc': 'CP', # Control Panel
    'web server': 'CT', 
    'acb': 'EW', # Electrical Component
    'afe': 'EW',
    'panel(1)': 'CP',
    'cmms pc': 'CT',
    'door': 'OT',
    'pin': 'SH',
    'wheel': 'GD',
    'rail': 'RL',
    'sheave': 'RS',
    'spreader': 'SPR',
    'twist lock': 'TW',
    'load cell': 'LU',
    '드라이브': 'CP',
    '인버터': 'CP'
}

def map_component(eqp, item, desc):
    item_clean = clean_text(item)
    eqp_clean = clean_text(eqp)
    
    # 1. Custom Overrides first
    for k, v in MANUAL_OVERRIDES.items():
        if k in item_clean or k in str(item).lower():
            return v, next((c['Full name'] for c in comps if c['component'] == v), 'Manual Override')

    # 2. Heuristic word match on Component Full Names
    # Prioritize Work Item because it's more specific
    search_texts = [item_clean, eqp_clean]
    
    best_match_code = 'OT'
    best_match_name = 'Others'
    best_score = 0
    
    for search_t in search_texts:
        if not search_t: continue
        search_words = set(search_t.split())
        
        for comp in comps:
            f_name_clean = clean_text(comp['Full name'])
            f_words = set(f_name_clean.split())
            
            # Count how many words intersect
            intersect = search_words.intersection(f_words)
            if intersect and len(intersect) > best_score:
                best_score = len(intersect)
                best_match_code = comp['component']
                best_match_name = comp['Full name']
                
        if best_score > 0:
            return best_match_code, best_match_name
            
    # Fallback to OT
    return 'OT', 'Others'

out_records = []

# Process QC
for _, row in df_qc.iterrows():
    if pd.isna(row.get('EQP DESCRIPTION')): continue
    comp_code, comp_name = map_component(row.get('EQP DESCRIPTION'), row.get('WORK ITEM'), row.get('WORK ITEM DESCRIPTION', ''))
    out_records.append({
        'CRANE TYPE': 'QC',
        'EQP DESCRIPTION': row.get('EQP DESCRIPTION'),
        'WORK ITEM': row.get('WORK ITEM'),
        'WORK ITEM DESCRIPTION': row.get('WORK ITEM DESCRIPTION', ''),
        'COMPONENT_TYPE_CODE': comp_code,
        'COMPONENT_FULL_NAME': comp_name
    })

# Process TC
for _, row in df_tc.iterrows():
    if pd.isna(row.get('EQP DESCRIPTION')): continue
    comp_code, comp_name = map_component(row.get('EQP DESCRIPTION'), row.get('WORK ITEM'), row.get('WORK ITEM DESCRIPTION', ''))
    # Prevent exact duplicates from showing up unnecesarily if the layout allows
    out_records.append({
        'CRANE TYPE': 'TC',
        'EQP DESCRIPTION': row.get('EQP DESCRIPTION'),
        'WORK ITEM': row.get('WORK ITEM'),
        'WORK ITEM DESCRIPTION': row.get('WORK ITEM DESCRIPTION', ''),
        'COMPONENT_TYPE_CODE': comp_code,
        'COMPONENT_FULL_NAME': comp_name
    })

df_out = pd.DataFrame(out_records)
out_file = 'Component_Mapped_List.xlsx'
df_out.to_excel(out_file, index=False)
print(f'Successfully wrote mapping to {out_file} with {len(df_out)} items.')

# Analyze coverage
total = len(df_out)
unmapped = len(df_out[df_out['COMPONENT_TYPE_CODE'] == 'OT'])
print(f"Total mapped: {total - unmapped} / {total} ({(total-unmapped)/total*100:.1f}%)")
