import pandas as pd
import sys
import os
import glob
import xlrd
import re

def get_qc_categories():
    # Priority 1: Technical Codes (Specific & Unique)
    return {
        # TTDS: Absolute top priority – must precede Twin and SPD
        'TTDS': ['ttds', '컨테이너감지', '20피트감지', '컨테이너 감지'],
        'Twin': ['twin', '트윈'],
        'SPD': ['spd', 'spreader', 'flipper', '스프레더', '스프레다', '플리퍼', '트림', '스큐', 'trim', 'skew', 'spr', 'spss', '리스트', 'list', '헤드', 'headblock', 'head'],
        'Camera': ['camera', 'cctv', '카메라', 'cnrs'],
        'SPSS': ['spss', 'scanner', '스캐너'],
        'CPS': ['cps', 'cable protection', '씨피에스'],
        
        # Priority 2: Specific Machinery Parts
        'Twistlock': ['twistlock', 'twist lock', 'tl', 'cone', '트위스트', '트위스트락', '콘', '락', 'lock'],
        'AFE': ['afe', 'active front end'],
        'BOOM': ['boom', '붐'],
        'GCR': ['gcr', '케이블릴', 'cable reel', 'e-chain', '이체인'],
        'Festoon': ['festoon', '페스툰'],
        'Backreach': ['backreach', 'back reach', '백리치'],
        
        # Priority 3: Large Assembly
        'Trolley': ['trolley', '횡행', '트롤리', '횡횅'],
        'Gantry': ['gantry', 'gocr', '주행', '갠트리', 'wheel', '휠'],
        'Hoist': ['hoist', 'hoisting', '호이스트', '권상', 'erc', '전자캠', 'cam'],
        
        # Priority 4: Infrastructure & Generic
        'Air-Condition': ['에어컨', 'air con', '냉방', '환풍', 'ac', '냉동기', 'fan', '팬'],
        'Cabin': ['cabin', 'cab', '캐빈', '운전실'],
        'E-Room': ['e-room', 'eroom', 'electric room', 'electrical room', 'e-house', '이룸', 'e룸', '전기실', '기계실', 'machine room', 'drive', '드라이브', 'pc', 'light', '라이트', '컴퓨터', 'monitor', '모니터', '조명', '불능', '메인', 'main switch', '스위치', 'switch', 'ozd', '통신', 'communication', 'sm321', '카드', 'card', '엔코더', 'encoder', 'driver', '드라이버', 'inverter', '인버터', '브레이크', 'brake', '케이블', 'cable', '센서', 'sensor']
    }

def get_armgc_categories():
    # Priority 1: Technical Codes for ARMGC (TC)
    return {
        'M/M': ['m/m', 'man machine', 'man-machine', '마이크로모션', 'micro motion', 'micromotion', '마이크로 모션'],
        'FLS': ['fls'],  # FLS must be its own category before SPD/SPSS steal it
        'SPSS': ['spss', 'scanner', '스캐너'],  # SPSS before SPD so SPSS items don't go to SPD
        'SPD': ['spd', 'spreader', '스프레더', '스프레다', 'flipper', '플리퍼', 'trim', 'skew', '트림', '스큐', 'landing', '랜딩', 'head', '헤드', 'load-cell', 'load cell', '로드셀', 'arck', 'telescopic', 'telescopin', '적재', 'loading', '40fit', 'als', 'lub', 'telescopi', '텔레스코피', '착상', '텔레스코픽', 'srp', 'spr', '텔레스코프'],
        'Camera': ['camera', 'cctv', '카메라', 'cnrs'],
        'TPS': ['tps', 'trailer', 'position'],
        'Anticollision': ['anticollision', 'anti-collision', 'collision', '안티', '안티콜리젼', '칼바'],
        'CPS': ['cps', 'cable protection', 'lidar', '라이더'],
        
        # Priority 2: Specific Machinery
        'Twistlock': ['twistlock', 'tl', 'cone', '트위스트', '락', 'lock'],
        'GCR': ['gcr', 'cable reel', '케이블릴', 'e-chain', '이체인', 'chain'],
        'AFE': ['afe', 'active front end'],
        'Drive': ['drive', '드라이브', 'inverter', '인버터', 'driver', '인버커'],
        'ERC': ['erc', 'electronic cam', '전자캠', 'cam'],
        'Cal-bar': ['cal-bar', 'calbar', 'cal bar', '캘리브레이션', '캘바', 'cal.bar'],
        
        # Priority 3: Large Assembly
        'Gantry': ['gantry', '갠트리', '주행', 'driving', 'wheel', '휠', '고정핀', 'pin', 'rfid', 'photo', '포토', 'min distance', '최소거리', 'bumper', '범퍼', 'rcc'],
        'Trolley': ['trolley', '트롤리', '횡행'],
        'Hoist': ['hoist', '호이스트', '권상'],
        
        # Priority 4: Infrastructure
        'Air-Condition': ['에어컨', 'air con', '냉방', '환풍', 'ac', '냉동기', 'fan', '팬'],
        'Cabin': ['cabin'],
        'E-Room': ['e-room', 'eroom', '전기실', 'e-house', 'pc', 'light', '라이트', '조명', 'machine room', '기계실', '광통신', 'optical', '고압반', 'high voltage', '전광판', 'display', 'board', '표시기', 'indicator', 'sm321', '카드', 'card', 'cmms', 'remote manager', 'remote', 'plc', 'mc', 'tx link', 'web server', '웹서버', 'acb', 'ups', 'tr', 'rcc', 'panel', '판넬', '제어반', '브레이크', 'brake', '케이블', 'cable', '센서', 'sensor', '터미널', 'terminal']
    }

def classify_row(row, req_comment_col, work_desc_col, categories):
    req_comment = str(row.get(req_comment_col, ''))
    work_desc = str(row.get(work_desc_col, ''))
    text = (req_comment + " " + work_desc).lower()
    
    # Absolute override: TTDS must win over Twin
    if 'ttds' in text:
        return 'TTDS'
    
    # M/M must escape E-Room override - check crane type context
    if '마이크로모션' in text or 'm/m' in text or 'micro motion' in text:
        return 'M/M'
    
    # Backreach must be caught before E-Room catches '차단기' in '백리치 오일압력'
    if '백리치' in text:
        return 'Backreach'
    
    # Absolute overrides to prevent keyword stealing
    if "릴레이" in text or "relay" in text or "차단기" in text or "터미널" in text or "콘센트" in text:
        return 'E-Room'
        
    # keyword priority check
    for category, keywords in categories.items():
        for keyword in keywords:
            if keyword in text:
                return category
    
    return 'Unclassified'

STOPWORDS = {'점검', '확인', '및', '후', '테스트', 'test', '등', '시', '발생', '정상', '작업', '불량', '실시', '교체', '조치', '불능', '이상', '상태', '작동', '요청'}

# Add Synonym Dictionary for Intelligent Mapping Evolution
SYNONYM_DICT = {
    "twistlock_sensor": ["센서", "sensor", "리미트", "limit", "동작이상", "에러", "작동", "불량", "잠김", "통신"],
    "twistlock_mech": ["핀", "pin", "플레이트", "비파괴", "가이드", "균열", "crack", "패드", "pad"],
    "spreader_cable": ["케이블", "cable", "릴", "reel", "단선"],
    "spreader_mech": ["플리퍼", "flipper", "유압", "oil", "실린더", "cylinder"]
}

# Bilingual Technical Synonyms (Korean -> English) for Stage 2 Scoring
BILINGUAL_TECHNICAL_MAP = {
    '케이블': 'cable', '모터': 'motor', '브레이크': 'brake', '감속기': 'reducer',
    '엔코더': 'encoder', '릴': 'reel', '드라이브': 'drive', '필터': 'filter',
    '센서': 'sensor', '판넬': 'panel', '패널': 'panel', '스위치': 'switch',
    '유압': 'hyd', '실린더': 'cylinder', '리미트': 'limit', '호이스트': 'hoist',
    '권상': 'hoist', '주행': 'gantry', '횡행': 'trolley', '바퀴': 'wheel',
    '휠': 'wheel', '레일': 'rail', '조명': 'light', '라이트': 'light',
    '에어컨': 'ac', '냉동기': 'air', '전기실': 'e-room', '기계실': 'machine',
    '카메라': 'camera', '화면': 'monitor', '변합기': 'tr', '배터리': 'battery',
    '퓨즈': 'fuse', '카드': 'card', '인버터': 'inverter', '변속기': 'drive',
    '리모트': 'remote', '통신': 'link', '안티': 'collision', '충돌': 'collision',
    '플리퍼': 'flipper', '트위스트락': 'twist', '락': 'lock', '콘': 'cone',
    '트림': 'trim', '스큐': 'skew', '스프레더': 'spreader', '와이어': 'wire',
    '로프': 'rope', '체인': 'chain', '시브': 'sheave', '커플링': 'coupling',
    '오일': 'oil', '그리스': 'grease', '윤활': 'lub', '펌프': 'pump',
    '밸브': 'valve', '탱크': 'tank', '게이지': 'gauge', '볼트': 'bolt',
    '백리치': 'backreach', '차단기': 'acb', '릴레이': 'relay', '마스터': 'master',
    '프로그램': 'program', '플씨': 'plc', '스톰': 'storm', '방풍': 'storm', 
    '완충기': 'buffer', '범퍼': 'buffer', '리시버': 'receiver', '버퍼': 'buffer',
    '마이크로': 'micro', '모션': 'motion', '웹서버': 'server', '전광판': 'panel',
    '얹힘': 'twist', '칼바': 'anti', '보정스위치': 'collision', '접점': 'contact', '거리': 'distance',
    'rfid': 'anti', '모듈': 'collision', '터미널': 'terminal', '동기': 'plc', '텔레스코프': 'telescopic',
    '서지': 'afe', 'remote': 'panel', 'manager': 'panel', 'tx link': 'panel',
    '착상': 'landing', '주행브레이크': 'storm', '주행 브레이크': 'storm brake'
}

def get_words(text):
    if pd.isna(text):
        return set()
    text = str(text).lower()
    words = re.findall(r'[가-힣A-Za-z0-9/]+', text)
    return set(w for w in words if len(w) > 1 and w not in STOPWORDS)

def match_task_list(work_desc, task_words_list, expected_category="", crane_type="QC"):
    if pd.isna(work_desc) or str(work_desc).strip() == "":
        return "", "", "", ""
        
    w_words = get_words(str(work_desc))
    w_str_lower = str(work_desc).lower()
    
    # -------------------------------------------------------------
    # STAGE 1: Hierarchical Funneling (깔때기 필터링)
    # -------------------------------------------------------------
    # Bridge Map split by Crane Type
    QC_BRIDGE = {
        'e-room': ['전기실', '기계실', '전실', 'panel', 'acb', 'ups', 'afe', 'tr', 'cmms', '환풍', 'door', 'rcc', '판넬', '릴레이', 'relay', 'scr', 'afr', 'acr'],
        'twistlock': ['twist lock', 'twistlock'],
        'ttds': ['ttds', 'twinlift', '컨테이너감지', '20피트'],
        'twin': ['twinlift', 'twin lift'],
        'spd': ['spreader', 'spr', 'cable(spd)', 'cable reel(spd)', 'telescopic', 'electric system', 'hyd', 'flipper', 'structure', 'landing', '착상', 'load cell'],
        'cps': ['cps', 'photo'],
        'gantry': ['gantry', 'storm brake', 'storm brake(g)', 'brake(g)', 'buffer', 'cable reel(g)', 'wheel(g)', 'end buffer', 'anti-collision(g)'],
        'trolley': ['trolley', 'sheave(t)', 'drum(t)', 'wheel(t)', 'rail(t)', 'encoder(t)', 'panel(t)', 'motor(t)'],
        'hoist': ['hoist', 'erc', 'wire rope(h)', 'drum brake', 'sheave(h)', 'kbt', 'drum(h)', 'motor(h)'],
        'cabin': ['cabin', 'boom cabin'],
        'afe': ['afe'],
        'boom': ['boom', 'boom/hoist', 'pylon', 'hinge roller'],
        'backreach': ['backreach', 'back reach'],
        'gcr': ['cable reel', 'catenary', 'e-chain', 'chain', 'video link', 'fiber cable'],
        'festoon': ['festoon'],
        'camera': ['camera', 'cctv', 'cnrs'],
        'spss': ['spss', 'scanner', 'fls'],
        'anticollision': ['anti-collision', 'anti collision', 'collision', '안티'],
        'm/m': ['micro motion', 'm/m', 'mm'],
        'air-condition': ['air-condition', 'aircondition', '냉동기', '에어컨'],
    }
    
    TC_BRIDGE = {
        'e-room': ['전기실', '기계실', '전실', 'panel', 'acb', 'ups', 'afe', 'tr', 'cmms', '환풍', 'door', 'rcc', '판넬', 'automation', 'web server', 'server', 'tx link', 'plc', 'remote manager', '전광판', '데이터 터미널', '케이블 릴 이상'],
        'twistlock': ['twist lock', 'twist', 'cone', 'lock'],
        'short': ['short'],
        'twin': ['twinlift', 'twin'],
        'spd': ['spreader', 'headblock', 'head block', 'telescopic', 'flipper', 'spr', 'arck'],
        'fls': ['fls'],
        'cps': ['cps', 'photo', 'lidar'],
        'gantry': ['gantry', 'safety', 'manhole', 'rcc', 'rfid', 'cable reel(g)', 'wheel(g)', 'drive(g)', 'brake(g)', 'reducer(g)', 'anti-collision', '주행 엔코더', '주행엔코더', 'encoder(g)', '쳨 브레이크', '휘브레이크'],
        'trolley': ['trolley', 'spss', 'jib crane', 'service crane', 'panel(t)', 'motor(t)', 'wheel(t)', 'rail(t)', 'encoder(t)', '회합'],
        'hoist': ['hoist', 'erc', 'motor(h)', 'sheave(h)', 'wire rope(h)', 'drum(h)'],
        'afe': ['afe', 'ups', 'acb', 'tr'],
        'gcr': ['cable reel', 'e-chain', 'chain', 'video link', 'fiber cable', '케이블릴', '이체인'],
        'camera': ['camera', 'cctv', 'cnrs'],
        'spss': ['spss', '스캐너'],
        'anticollision': ['anti-collision', 'anti collision', 'collision', 'gantry', '안티콜리젼', '안티 콜리젼', '칼바'],
        'm/m': ['headblock', 'micro motion', 'm/m', '마이크로모션'],
        'air-condition': ['air-condition', 'air conditioner'],
        'tps': ['tps'],
        'cal-bar': ['e-chain', 'calibrate', 'calibration', 'cps', 'photo', 'anti-collision'],
    }
    
    BRIDGE_SELECTOR = TC_BRIDGE if crane_type == "ARMGC" else QC_BRIDGE
    
    filtered_tasks = task_words_list
    cat_low = expected_category.lower()
    
    if expected_category and expected_category != "기타" and expected_category != "Unclassified":
        strict_candidates = []
        
        # Get the bridge search terms for this category
        bridge_terms = BRIDGE_SELECTOR.get(cat_low, [cat_low])
        
        for t_tuple in task_words_list:
            eqp_val = str(t_tuple[2]).strip().lower()
            item_val = str(t_tuple[3]).strip().lower()
            
            # Use specific match logic for ARMGC HeadBlock vs Spreader
            if cat_low == 'm/m':
                if 'headblock' in eqp_val:
                    strict_candidates.append(t_tuple)
                continue
            
            matched = False
            # Check direct category match against EQP/ITEM
            if (cat_low in eqp_val or eqp_val in cat_low and eqp_val) or \
               (cat_low in item_val or item_val in cat_low and item_val):
                matched = True
            
            # Check bridge terms against EQP/ITEM
            if not matched:
                for term in bridge_terms:
                    if (term in eqp_val or eqp_val in term and eqp_val) or \
                       (term in item_val or item_val in term and item_val):
                        matched = True
                        break
            
            if matched:
                strict_candidates.append(t_tuple)
                    
        if strict_candidates:
            filtered_tasks = strict_candidates

    # -------------------------------------------------------------
    # STAGE 2: Precision Scoring (초정밀 타겟팅)
    # -------------------------------------------------------------
    best_task = ""
    best_eqp = ""
    best_item = ""
    best_code = ""
    best_comp = ""
    best_score = -1
    
    # Expand input words with bilingual synonyms for cross-language matching
    # Support substring matching to handle fused Korean words like 주행브레이크 (gantry + brake)
    expanded_w_words = set(w_words)
    for ko_key, en_val in BILINGUAL_TECHNICAL_MAP.items():
        if ko_key in w_str_lower:
            expanded_w_words.add(en_val)
            
    # If funnel worked, we might only be looping over 2-5 items now!
    for t_tuple in filtered_tasks:
        t_text = t_tuple[0]
        t_words = t_tuple[1]
        eqp_val = str(t_tuple[2]).strip().lower()
        item_val = str(t_tuple[3]).strip().lower()
        
        # Base morphological intersection with bilingual support
        score = len(expanded_w_words.intersection(t_words))
        
        # Exact Technical Code Word Bonus (Lock-on)
        critical_codes = {"m/m", "cnrs", "spss", "spr", "l/s", "ac", "ups", "afe", "cps", "rcc", "rfid", "tps", "fls", "erc", "gcr"}
        for word in w_words:
            if word in critical_codes and word in t_words:
                score += 10000 
        
        # Specific phrase bonus
        if "micro motion" in w_str_lower and "micro motion" in t_text.lower():
            score += 5000
        
        # Storm brake phrase bonus - 주행브레이크/주행 브레이크 should hit Storm Brake(G) not Cable Reel
        if ("storm" in expanded_w_words or "브레이크" in w_str_lower) and "storm" in t_text.lower():
            score += 3000
        if ("주행" in w_str_lower and "브레이크" in w_str_lower) and "storm" in t_text.lower():
            score += 5000
            
        # Reverse substring check (fallback for mangled words)
        for t_word in t_words:
            if len(t_word) > 1 and t_word in w_str_lower:
                score += 1
        
        # Intelligent Category Rules Mapping
        if "twist" in cat_low or "twist" in item_val:
            if "센서" in t_text or "limit" in t_text.lower() or "동작" in t_text:
                if any(s in w_str_lower for s in SYNONYM_DICT["twistlock_sensor"]):
                    score += 1000
            elif "핀" in t_text or "플레이트" in t_text or "가이드" in t_text:
                if any(s in w_str_lower for s in SYNONYM_DICT["twistlock_mech"]):
                    score += 1000
                    
        elif "spr" in cat_low or "spreader" in cat_low or "spreader" in eqp_val:
            if "케이블" in t_text or "릴" in t_text:
                if any(s in w_str_lower for s in SYNONYM_DICT["spreader_cable"]):
                    score += 1000
            elif "플리퍼" in t_text or "실린더" in t_text or "유압" in t_text:
                if any(s in w_str_lower for s in SYNONYM_DICT["spreader_mech"]):
                    score += 1000
                
        if score > best_score:
            best_score = score
            best_task = t_text
            best_eqp = t_tuple[2]
            best_item = t_tuple[3]
            best_code = t_tuple[4]
            best_comp = t_tuple[5]
            
    # Unclassified category threshold penalty
    if expected_category == "Unclassified" and best_score < 0.5:
        return "", "", "", ""
        
    # Valid output threshold
    if best_score >= 0.01:
        return best_eqp, best_item, best_code, best_comp
    
    return "", "", "", ""

def process_single_file(file_path, output_dir=None, crane_type='QC', mapping_path=None):
    if output_dir is None:
        output_dir = os.path.dirname(file_path)
    
    print(f"Processing as {crane_type}...")
    
    if crane_type == 'ARMGC':
        categories = get_armgc_categories()
    else:
        categories = get_qc_categories()
        
    try:
        print(f"Reading {file_path}...")
        
        # Use ExcelFile to explicitly handle the file format
        if file_path.lower().endswith('.xls'):
            excel_file = pd.ExcelFile(file_path, engine='xlrd')
        else:
            excel_file = pd.ExcelFile(file_path)
        
        df = pd.read_excel(excel_file)
        
        # Add logic to find header row if it's not the first row
        header_row_idx = None
        
        # First check if current columns already look like headers
        col_str = ' '.join([str(c).lower().replace(' ', '') for c in df.columns])
        if 'requestcomment' not in col_str and 'workdescription' not in col_str:
            # Search first 10 rows for the headers
            for idx, row in df.head(10).iterrows():
                row_str = ' '.join([str(x).lower().replace(' ', '') for x in row.values])
                if 'requestcomment' in row_str and 'workdescription' in row_str:
                    header_row_idx = idx
                    break
                    
            if header_row_idx is not None:
                # Promote to header
                df.columns = df.iloc[header_row_idx]
                df = df.iloc[header_row_idx + 1:].reset_index(drop=True)

        # Map target columns ignoring spaces and case
        req_comment_col = None
        work_desc_col = None
        
        for col in df.columns:
            clean_col = str(col).lower().strip()
            if 'requestcomment' in clean_col.replace(' ', ''):
                req_comment_col = col
            elif 'workdescription' in clean_col.replace(' ', ''):
                work_desc_col = col

        missing_columns = []
        if not req_comment_col:
            missing_columns.append('Request Comment')
        if not work_desc_col:
            missing_columns.append('Work Description')

        if missing_columns:
            return False, f"Missing columns in {os.path.basename(file_path)}: {missing_columns}"

        # Load Task List Mapping if provided
        task_words_list = []
        if mapping_path and os.path.exists(mapping_path):
            print(f"Loading task list mapping from: {mapping_path}")
            try:
                sheet_name = 'TC' if crane_type == 'ARMGC' else 'QC'
                df_map = pd.read_excel(mapping_path, sheet_name=sheet_name)
                
                desc_col = None
                eqp_col = None
                item_col = None
                code_col = None
                comp_type_col = None
                for col in df_map.columns:
                    c_low = str(col).lower().replace(' ', '')
                    if 'workitemdescription' in c_low:
                        desc_col = col
                    elif 'eqpdescription' in c_low:
                        eqp_col = col
                    elif 'workitemcode' in c_low or ('task' in c_low and 'list' in c_low):
                        code_col = col
                    elif 'workitem' == c_low or ('workitem' in c_low and 'description' not in c_low and 'code' not in c_low):
                        item_col = col
                    elif 'componenttype' in c_low:
                        comp_type_col = col
                        
                # Fallback to the first column if not found
                if not desc_col:
                    desc_col = df_map.columns[0]
                    
                # Iterate rows to build rich context
                for _, row in df_map.iterrows():
                    desc_val = row.get(desc_col, "")
                    if pd.isna(desc_val) or not str(desc_val).strip():
                        continue
                    desc_val = str(desc_val).strip()
                    
                    eqp_val = str(row.get(eqp_col, "")) if eqp_col and not pd.isna(row.get(eqp_col)) else ""
                    item_val = str(row.get(item_col, "")) if item_col and not pd.isna(row.get(item_col)) else ""
                    code_val = str(row.get(code_col, "")) if code_col and not pd.isna(row.get(code_col)) else ""
                    comp_type_val = str(row.get(comp_type_col, "")) if comp_type_col and not pd.isna(row.get(comp_type_col)) else ""
                    
                    # Combine words for fallback overlap matching
                    combined_text = f"{eqp_val} {item_val} {desc_val}"
                    combined_words = get_words(combined_text)
                    
                    # Store 6-tuple for strict 2-tier funnel: (Desc, Words Set, EQP Description, Work Item, Work Code, Component Type)
                    task_words_list.append((desc_val, combined_words, eqp_val, item_val, code_val, comp_type_val))
            except Exception as e:
                print(f"Warning: Could not load task mapping: {e}")

        # Apply classification
        print("Classifying data...")
        df['Category'] = df.apply(lambda row: classify_row(row, req_comment_col, work_desc_col, categories), axis=1)

        if task_words_list:
            print("Matching Task List items...")
            
            # Find the actual "Task List" column name (case-insensitive, ignoring spaces)
            task_list_col_name = None
            for col in df.columns:
                if 'tasklist' in str(col).lower().replace(' ', ''):
                    task_list_col_name = col
                    break
            
            # if we didn't find one that matches Task List, fallback to creating 'Task List'
            if not task_list_col_name:
                task_list_col_name = 'Task List'
                
            # Apply the ultra-fast intelligent vector mapping
            print("Applying rule-based NLP task list mapping...")
            df['Combined_Desc'] = "[요청사항] " + df[req_comment_col].fillna('').astype(str) + " / [작업내용] " + df[work_desc_col].fillna('').astype(str)
            
            # Use zip(*apply) to directly unpack the tuple into four separate columns!
            df['Component'], df['Work Item'], df[task_list_col_name], df['Component Type Code'] = zip(*df.apply(
                lambda row: match_task_list(str(row.get('Combined_Desc', "")).strip(), task_words_list, expected_category=row.get('Category', ""), crane_type=crane_type), 
                axis=1
            ))

        base_name = os.path.basename(file_path)

        # Save the result with timestamp to avoid permission errors
        import time
        timestamp = time.strftime("%Y%m%d_%H%M%S")
        output_name = f"classified_{os.path.splitext(base_name)[0]}_{timestamp}.xlsx"
        output_path = os.path.join(output_dir, output_name)
        
        df.to_excel(output_path, index=False)
        print(f"Successfully saved to {output_path}")
        return True, output_path

    except Exception as e:
        print(f"Error processing {file_path}: {e}")
        return False, str(e)

def process_excel_files():
    # Target directory: verify where the user wants it. 
    target_dir = r'C:\Users\baewoong.kim\.gemini\EMReport\Excel'
    output_dir = r'C:\Users\baewoong.kim\.gemini\EMReport\Excel'
    
    # Find all Excel files (wildcard for both .xls and .xlsx)
    excel_files = glob.glob(os.path.join(target_dir, "*.xls*"))
    # Filter out already classified files and temporary files
    excel_files = [f for f in excel_files if not os.path.basename(f).startswith('classified_') and not os.path.basename(f).startswith('~$')]

    if not excel_files:
        print("No Excel files found.")
        return

    print(f"Found {len(excel_files)} file(s). Processing...")

    for file_path in excel_files:
        success, msg = process_single_file(file_path, output_dir)
        if not success:
            print(f"Skipping {os.path.basename(file_path)}: {msg}")

if __name__ == "__main__":
    process_excel_files()
