import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import sys
import os
 
# === CONFIGURATION ===
 
# Meraki MS switch SKU patterns - these are definitively cloud-managed
MS_SWITCH_CATEGORIES = {
    'MS425': {'tier': 'aggregation', 'weight': 10, 'fabric_role': 'Leaf/Border (C9300X path)', 'series': 'MS400', 'replacement': 'C9300X-12Y/24Y-M'},
    'MS450': {'tier': 'aggregation', 'weight': 9, 'fabric_role': 'Spine/Border (high-perf agg)', 'series': 'MS400', 'replacement': 'C9300X'},
    'MS420': {'tier': 'aggregation', 'weight': 8, 'fabric_role': 'Leaf/Border (legacy agg)', 'series': 'MS400', 'replacement': 'C9300X'},
    'MS410': {'tier': 'aggregation', 'weight': 9, 'fabric_role': 'Leaf/Border (C9300-M path)', 'series': 'MS400', 'replacement': 'C9300-24S/48S-M'},
    'MS390': {'tier': 'distribution', 'weight': 7, 'fabric_role': 'Leaf (C9300-M path)', 'series': 'MS390', 'replacement': 'C9300-M'},
    'MS355': {'tier': 'distribution', 'weight': 6, 'fabric_role': 'Access/Distribution', 'series': 'MS350', 'replacement': 'C9300-M'},
    'MS350': {'tier': 'distribution', 'weight': 6, 'fabric_role': 'Access/Distribution', 'series': 'MS350', 'replacement': 'C9300-M'},
    'MS250': {'tier': 'access', 'weight': 3, 'fabric_role': 'L2 Access', 'series': 'MS250', 'replacement': 'C9300-M'},
    'MS225': {'tier': 'access', 'weight': 2, 'fabric_role': 'L2 Access', 'series': 'MS225', 'replacement': 'MS130/C9200'},
    'MS210': {'tier': 'access', 'weight': 2, 'fabric_role': 'L2 Access', 'series': 'MS210', 'replacement': 'MS130/C9200'},
    'MS150': {'tier': 'access', 'weight': 2, 'fabric_role': 'L2 Access (SGT-capable)', 'series': 'MS150', 'replacement': 'Current'},
    'MS130': {'tier': 'access', 'weight': 2, 'fabric_role': 'L2 Access (SGT-capable)', 'series': 'MS130', 'replacement': 'Current'},
    'MS125': {'tier': 'access', 'weight': 1, 'fabric_role': 'L2 Access', 'series': 'MS125', 'replacement': 'MS130'},
    'MS120': {'tier': 'access', 'weight': 1, 'fabric_role': 'L2 Access', 'series': 'MS120', 'replacement': 'MS130'},
}
 
# Catalyst switches - present but management platform UNKNOWN from this data
CATALYST_PATTERNS = ['C9500', 'C9400', 'C9300X', 'C9300L', 'C9300-', 'C9300M', 'C9350', 'C9200']
 
# Broader Meraki estate patterns (non-switch) to gauge ecosystem commitment
MERAKI_ESTATE_PATTERNS = {
    'MR': 'Wireless AP',
    'CW': 'Catalyst Wireless AP',
    'MX': 'Security Appliance',
    'MV': 'Smart Camera',
    'MT': 'Sensor',
    'MG': 'Cellular Gateway',
    'Z': 'Teleworker Gateway',
    'LIC-': 'License',
    'MA-': 'Accessory/Module',
    'vMX': 'Virtual MX',
}
 
SKU_MATCH_ORDER = sorted(MS_SWITCH_CATEGORIES.keys(), key=len, reverse=True)
CATALYST_MATCH_ORDER = sorted(CATALYST_PATTERNS, key=len, reverse=True)
 
 
def classify_ms_switch(product_id):
    if not isinstance(product_id, str):
        return None
    pid = product_id.upper().strip()
    for pattern in SKU_MATCH_ORDER:
        if pattern.upper() in pid:
            return pattern
    return None
 
 
def classify_catalyst(product_id):
    if not isinstance(product_id, str):
        return None
    pid = product_id.upper().strip()
    for pattern in CATALYST_MATCH_ORDER:
        if pattern.upper() in pid:
            return pattern
    return None
 
 
def classify_meraki_estate(product_id):
    if not isinstance(product_id, str):
        return None
    pid = product_id.upper().strip()
    if classify_ms_switch(product_id):
        return None
    if classify_catalyst(product_id):
        return None
    for pattern, label in MERAKI_ESTATE_PATTERNS.items():
        if pattern.upper() in pid:
            return label
    return None
 
 
def parse_ldos_date(date_str):
    if pd.isna(date_str) or not isinstance(date_str, str):
        return None
    date_str = date_str.strip()
    for fmt in ('%d/%m/%Y', '%m/%d/%Y', '%Y-%m-%d', '%d-%m-%Y'):
        try:
            return datetime.strptime(date_str, fmt)
        except ValueError:
            continue
    return None
 
 
def months_until(target_date, reference_date=None):
    if reference_date is None:
        reference_date = datetime.now()
    if target_date is None:
        return None
    return round((target_date - reference_date).days / 30.44)
 
 
def ldos_urgency_score(months_to_ldos):
    if months_to_ldos is None:
        return 0
    if months_to_ldos <= 0:
        return 10
    elif months_to_ldos <= 6:
        return 9
    elif months_to_ldos <= 12:
        return 8
    elif months_to_ldos <= 18:
        return 7
    elif months_to_ldos <= 24:
        return 5
    elif months_to_ldos <= 36:
        return 3
    elif months_to_ldos <= 48:
        return 2
    return 1
 
 
def calculate_ldos_clustering(ldos_dates):
    valid = sorted([d for d in ldos_dates if d is not None])
    if len(valid) < 2:
        return 0
    range_months = (valid[-1] - valid[0]).days / 30.44
    if range_months <= 6:
        return 10
    elif range_months <= 12:
        return 8
    elif range_months <= 18:
        return 6
    elif range_months <= 24:
        return 4
    return 2
 
 
def assign_tier(score):
    if score >= 70:
        return 'Tier 1 - Immediate Fabric Opportunity'
    elif score >= 45:
        return 'Tier 2 - Strong Candidate'
    elif score >= 25:
        return 'Tier 3 - Architecture Upgrade Opportunity'
    return 'Tier 4 - Nurture / Educate'
 
 
MERAKI_PREFIXES = ['MS', 'MR', 'MX', 'MV', 'MT', 'MG', 'Z1', 'Z3', 'Z4',
                   'LIC-MS', 'LIC-MR', 'LIC-MX', 'LIC-MV', 'LIC-MT', 'LIC-MG',
                   'LIC-Z', 'MA-', 'VMX', 'CW', 'LIC-CW',
                   'LIC-ENT', 'LIC-SEC', 'LIC-ADV']
 
 
def is_meraki_sku(pid):
    if not isinstance(pid, str):
        return False
    pid_upper = pid.upper().strip()
    return any(pid_upper.startswith(p) for p in MERAKI_PREFIXES)
 
 
def process_data(input_file):
    print(f"Reading {input_file}...")
    try:
        df = pd.read_csv(input_file, dtype=str, low_memory=False)
    except Exception:
        df = pd.read_csv(input_file, dtype=str, encoding='latin-1', low_memory=False)
 
    col_customer = 'Install Site Gu Name'
    col_sku = 'Product Id'
    col_ldos = 'Last Support Dt'
    col_site_id = 'Install Site Gu Id'
    col_site_city = 'Install Site City'
    col_site_state = 'Install Site State'
    col_country = 'Install Country'
    col_list_price = 'Product List Price'
 
    required = [col_customer, col_sku, col_ldos]
    missing = [c for c in required if c not in df.columns]
    if missing:
        print(f"ERROR: Missing required columns: {missing}")
        print(f"Available columns: {list(df.columns)}")
        sys.exit(1)
 
    available_cols = {c: c in df.columns for c in [
        col_site_id, col_site_city, col_site_state, col_country, col_list_price
    ]}
 
    print(f"Total rows: {len(df)}")
 
    df['_ms_cat'] = df[col_sku].apply(classify_ms_switch)
    df['_cat_cat'] = df[col_sku].apply(classify_catalyst)
    df['_estate'] = df[col_sku].apply(classify_meraki_estate)
    df['_ldos'] = df[col_ldos].apply(parse_ldos_date)
 
    ms_df = df[df['_ms_cat'].notnull()].copy()
    cat_df = df[df['_cat_cat'].notnull()].copy()
    estate_df = df[df['_estate'].notnull()].copy()
 
    print(f"Meraki MS switch rows: {len(ms_df)}")
    print(f"Catalyst rows (mgmt unknown): {len(cat_df)}")
    print(f"Other Meraki estate rows: {len(estate_df)}")
 
    if len(ms_df) > 0:
        ms_df['_tier'] = ms_df['_ms_cat'].map(lambda x: MS_SWITCH_CATEGORIES[x]['tier'])
        ms_df['_mo_ldos'] = ms_df['_ldos'].apply(months_until)
 
    customers = {}
    for customer in df[col_customer].dropna().str.strip().unique():
        if not customer:
            continue
 
        cust_all = df[df[col_customer].str.strip() == customer]
        cust_ms = ms_df[ms_df[col_customer].str.strip() == customer] if len(ms_df) > 0 else pd.DataFrame()
        cust_cat = cat_df[cat_df[col_customer].str.strip() == customer] if len(cat_df) > 0 else pd.DataFrame()
        cust_estate = estate_df[estate_df[col_customer].str.strip() == customer] if len(estate_df) > 0 else pd.DataFrame()
 
        total_ms = len(cust_ms)
        total_catalyst = len(cust_cat)
        if total_ms == 0 and total_catalyst == 0:
            continue
 
        ms_counts = cust_ms['_ms_cat'].value_counts().to_dict() if total_ms > 0 else {}
        tier_counts = cust_ms['_tier'].value_counts().to_dict() if total_ms > 0 else {}
        cat_counts = cust_cat['_cat_cat'].value_counts().to_dict() if total_catalyst > 0 else {}
        estate_counts = cust_estate['_estate'].value_counts().to_dict() if len(cust_estate) > 0 else {}
 
        # Build FULL Meraki SKU list with counts
        meraki_skus = {}
        for _, row in cust_all.iterrows():
            pid = row.get(col_sku, '')
            if is_meraki_sku(pid):
                pid = pid.strip()
                meraki_skus[pid] = meraki_skus.get(pid, 0) + 1
        meraki_sku_list = '; '.join(
            [f"{s} (x{c})" if c > 1 else s for s, c in sorted(meraki_skus.items())]
        )
 
        # LDOS
        ldos_dates = cust_ms['_ldos'].dropna().tolist() if total_ms > 0 else []
        months_list = list(cust_ms['_mo_ldos'].dropna()) if total_ms > 0 else []
        earliest_ldos = min(ldos_dates) if ldos_dates else None
        avg_mo = np.mean(months_list) if months_list else None
 
        # Sites
        site_count = 0
        locations = ''
        if available_cols.get(col_site_id):
            site_count = len(cust_all[col_site_id].dropna().unique())
        if available_cols.get(col_site_city) and available_cols.get(col_site_state):
            locs = cust_all.apply(lambda r: f"{r.get(col_site_city,'')}, {r.get(col_site_state,'')}", axis=1).unique()
            locs = [l for l in locs if l.strip() != ', ']
            locations = '; '.join(locs[:5])
            if len(locs) > 5:
                locations += f' (+{len(locs)-5} more)'
 
        # Spend
        ms_spend = 0
        total_meraki_spend = 0
        if available_cols.get(col_list_price):
            if total_ms > 0:
                ms_spend = pd.to_numeric(cust_ms[col_list_price], errors='coerce').sum()
            meraki_rows = cust_all[cust_all[col_sku].apply(is_meraki_sku)]
            total_meraki_spend = pd.to_numeric(meraki_rows[col_list_price], errors='coerce').sum()
 
        country = ''
        if available_cols.get(col_country):
            country = ', '.join(cust_all[col_country].dropna().unique()[:3])
 
        # === SCORING ===
        has_ms425 = ms_counts.get('MS425', 0)
        has_ms410 = ms_counts.get('MS410', 0)
        has_ms420 = ms_counts.get('MS420', 0)
        has_ms450 = ms_counts.get('MS450', 0)
        agg_count = has_ms425 + has_ms410 + has_ms420 + has_ms450
 
        agg_score = min(30, agg_count * 5)
        ms425_bonus = min(10, has_ms425 * 3)
 
        # Catalyst signal - REDUCED weight, mgmt unknown
        cat_c9500 = cat_counts.get('C9500', 0)
        cat_c9300x = cat_counts.get('C9300X', 0)
        cat_other = sum(v for k, v in cat_counts.items() if k not in ('C9500', 'C9300X'))
        catalyst_signal = min(10, cat_c9500 * 2 + cat_c9300x * 2 + cat_other * 1)
 
        # Ecosystem depth
        eco_types = len(estate_counts)
        has_wifi = 'Wireless AP' in estate_counts or 'Catalyst Wireless AP' in estate_counts
        has_sec = 'Security Appliance' in estate_counts
        ecosystem_score = min(15, eco_types * 3 + (5 if has_wifi else 0) + (3 if has_sec else 0))
 
        # Volume
        if total_ms >= 100: volume_score = 20
        elif total_ms >= 50: volume_score = 15
        elif total_ms >= 20: volume_score = 10
        elif total_ms >= 10: volume_score = 5
        elif total_ms >= 3: volume_score = 2
        else: volume_score = 1
 
        # Arch depth
        has_agg = tier_counts.get('aggregation', 0) > 0
        has_dist = tier_counts.get('distribution', 0) > 0
        has_acc = tier_counts.get('access', 0) > 0
        arch_score = sum([has_agg, has_dist, has_acc]) * 5
 
        # LDOS
        urgency = ldos_urgency_score(avg_mo) if avg_mo is not None else 0
        ldos_score = round(urgency * 1.5)
        cluster_score = calculate_ldos_clustering(ldos_dates)
 
        # Multi-site
        site_score = min(10, site_count * 2) if site_count > 1 else 0
 
        # Spend
        if total_meraki_spend >= 500000: spend_score = 10
        elif total_meraki_spend >= 200000: spend_score = 7
        elif total_meraki_spend >= 100000: spend_score = 5
        elif total_meraki_spend >= 50000: spend_score = 3
        else: spend_score = 0
 
        composite = (agg_score + ms425_bonus + catalyst_signal + ecosystem_score +
                     volume_score + arch_score + ldos_score + cluster_score +
                     site_score + spend_score)
 
        # Summaries
        ms_parts = [f"{s}:{ms_counts[s]}" for s in
                    ['MS425','MS450','MS420','MS410','MS390','MS355','MS350',
                     'MS250','MS225','MS210','MS150','MS130','MS125','MS120']
                    if ms_counts.get(s, 0) > 0]
 
        cat_parts = [f"{s}:{cat_counts[s]}" for s in CATALYST_MATCH_ORDER if cat_counts.get(s, 0) > 0]
        cat_summary = ', '.join(cat_parts)
        if cat_summary:
            cat_summary += ' [mgmt platform unknown]'
 
        estate_parts = [f"{k}:{v}" for k, v in sorted(estate_counts.items(), key=lambda x: -x[1])]
 
        if composite >= 70: action = 'ENGAGE NOW - Present fabric architecture during refresh planning'
        elif composite >= 45: action = 'PRIORITIZE - Schedule fabric discovery session'
        elif composite >= 25: action = 'DEVELOP - Educate on fabric benefits, align with refresh'
        else: action = 'MONITOR - Track LDOS, build awareness'
 
        customers[customer] = {
            'customer': customer, 'country': country, 'locations': locations,
            'site_count': site_count, 'total_ms': total_ms,
            'ms_summary': ', '.join(ms_parts),
            'ms425': has_ms425, 'ms410_420_450': has_ms410+has_ms420+has_ms450,
            'ms390': ms_counts.get('MS390',0),
            'ms350_355': ms_counts.get('MS350',0)+ms_counts.get('MS355',0),
            'access_ms': sum(ms_counts.get(s,0) for s in ['MS250','MS225','MS210','MS150','MS130','MS125','MS120']),
            'total_catalyst': total_catalyst, 'cat_summary': cat_summary,
            'total_estate': len(cust_estate), 'estate_summary': ', '.join(estate_parts),
            'all_meraki_skus': meraki_sku_list,
            'earliest_ldos': earliest_ldos.strftime('%d/%m/%Y') if earliest_ldos else 'N/A',
            'avg_mo_ldos': round(avg_mo, 1) if avg_mo is not None else 'N/A',
            'ms_spend': round(ms_spend, 2) if ms_spend > 0 else 'N/A',
            'total_meraki_spend': round(total_meraki_spend, 2) if total_meraki_spend > 0 else 'N/A',
            'agg_score': agg_score, 'ms425_bonus': ms425_bonus,
            'catalyst_signal': catalyst_signal, 'ecosystem_score': ecosystem_score,
            'volume_score': volume_score, 'arch_score': arch_score,
            'ldos_score': ldos_score, 'cluster_score': cluster_score,
            'site_score': site_score, 'spend_score': spend_score,
            'composite': composite, 'tier': assign_tier(composite),
            'action': action,
        }
 
    print(f"Customers profiled: {len(customers)}")
    return customers
 
 
def build_excel(customers, output_file):
    wb = Workbook()
    hf = Font(name='Arial', bold=True, size=11, color='FFFFFF')
    hfill = PatternFill('solid', fgColor='2F5496')
    sfill = PatternFill('solid', fgColor='4472C4')
    t1 = PatternFill('solid', fgColor='C6EFCE')
    t2 = PatternFill('solid', fgColor='FFEB9C')
    t3 = PatternFill('solid', fgColor='FCE4D6')
    t4 = PatternFill('solid', fgColor='F2F2F2')
    af = PatternFill('solid', fgColor='FFF2CC')
    tf = Font(name='Arial', size=10)
    bf = Font(name='Arial', size=10, bold=True)
    gf = Font(name='Arial', size=10, bold=True, color='006100')
    yf = Font(name='Arial', size=10, bold=True, color='9C6500')
    xf = Font(name='Arial', size=10, color='808080')
    bd = Border(left=Side('thin','D9D9D9'), right=Side('thin','D9D9D9'),
                top=Side('thin','D9D9D9'), bottom=Side('thin','D9D9D9'))
    ca = Alignment(horizontal='center', vertical='center')
    wa = Alignment(horizontal='left', vertical='center', wrap_text=True)
 
    sc = sorted(customers.values(), key=lambda x: x['composite'], reverse=True)
 
    def tier_fill(t):
        if 'Tier 1' in t: return t1
        if 'Tier 2' in t: return t2
        if 'Tier 3' in t: return t3
        return t4
 
    def score_font(s):
        if s >= 70: return gf
        if s >= 45: return yf
        return xf
 
    def write_header(ws, headers, fill=hfill):
        for ci, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=ci, value=h)
            c.font, c.fill, c.alignment, c.border = hf, fill, ca, bd
        ws.freeze_panes = 'A2'
 
    # === SHEET 1: RANKINGS ===
    ws1 = wb.active
    ws1.title = 'Customer Rankings'
    h1 = ['#', 'Customer', 'Tier', 'Score', 'MS Switches', 'MS425', 'MS410/420/450',
          'MS390', 'MS350/355', 'Access MS', 'Catalyst (unkn mgmt)', 'Meraki Estate',
          'Sites', 'Earliest LDOS', 'Avg Mo LDOS', 'MS Summary', 'Catalyst Summary',
          'Estate Summary', 'Action']
    write_header(ws1, h1)
    ws1.auto_filter.ref = f'A1:{get_column_letter(len(h1))}1'
 
    for ri, c in enumerate(sc, 2):
        row = [ri-1, c['customer'], c['tier'], c['composite'], c['total_ms'],
               c['ms425'], c['ms410_420_450'], c['ms390'], c['ms350_355'],
               c['access_ms'], c['total_catalyst'], c['total_estate'],
               c['site_count'], c['earliest_ldos'], c['avg_mo_ldos'],
               c['ms_summary'], c['cat_summary'], c['estate_summary'], c['action']]
        for ci, val in enumerate(row, 1):
            cell = ws1.cell(row=ri, column=ci, value=val)
            cell.font, cell.border = tf, bd
            if ci == 3: cell.fill, cell.font = tier_fill(c['tier']), bf
            elif ci == 4: cell.font, cell.alignment = score_font(c['composite']), ca
            elif ci == 11: cell.fill = af
            elif ci in (1,5,6,7,8,9,10,11,12,13): cell.alignment = ca
            elif ci >= 16: cell.alignment = wa
 
    for i, w in enumerate([5,38,36,6,9,6,13,7,10,9,20,13,5,13,12,35,40,45,52], 1):
        ws1.column_dimensions[get_column_letter(i)].width = w
 
    # === SHEET 2: MERAKI ESTATE ===
    ws2 = wb.create_sheet('Meraki Estate Detail')
    h2 = ['#', 'Customer', 'Score', 'Tier', 'All Meraki SKUs (with counts)',
          'MS Spend (List)', 'Total Meraki Spend', 'Wireless APs', 'Security',
          'Cameras', 'Sensors', 'Country', 'Locations']
    write_header(ws2, h2, sfill)
 
    for ri, c in enumerate(sc, 2):
        ec = {}
        for p in c['estate_summary'].split(', '):
            if ':' in p:
                k, v = p.rsplit(':', 1)
                ec[k.strip()] = int(v) if v.strip().isdigit() else 0
        row = [ri-1, c['customer'], c['composite'], c['tier'], c['all_meraki_skus'],
               c['ms_spend'], c['total_meraki_spend'],
               ec.get('Wireless AP',0)+ec.get('Catalyst Wireless AP',0),
               ec.get('Security Appliance',0), ec.get('Smart Camera',0),
               ec.get('Sensor',0), c['country'], c['locations']]
        for ci, val in enumerate(row, 1):
            cell = ws2.cell(row=ri, column=ci, value=val)
            cell.font, cell.border = tf, bd
            if ci == 5: cell.alignment = wa
            elif ci in (3,6,7,8,9,10,11): cell.alignment = ca
 
    for i, w in enumerate([5,38,6,36,90,15,17,10,9,8,8,12,50], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
 
    # === SHEET 3: SCORE BREAKDOWN ===
    ws3 = wb.create_sheet('Score Breakdown')
    h3 = ['#', 'Customer', 'Total', 'Tier', 'Agg (30)', 'MS425 (10)',
          'Cat Signal (10)', 'Ecosystem (15)', 'Volume (20)', 'Arch (15)',
          'LDOS Urg (15)', 'LDOS Clust (10)', 'Sites (10)', 'Spend (10)']
    write_header(ws3, h3, sfill)
 
    for ri, c in enumerate(sc, 2):
        row = [ri-1, c['customer'], c['composite'], c['tier'],
               c['agg_score'], c['ms425_bonus'], c['catalyst_signal'],
               c['ecosystem_score'], c['volume_score'], c['arch_score'],
               c['ldos_score'], c['cluster_score'], c['site_score'], c['spend_score']]
        for ci, val in enumerate(row, 1):
            cell = ws3.cell(row=ri, column=ci, value=val)
            cell.font, cell.border = tf, bd
            if ci >= 3: cell.alignment = ca
            if ci == 7: cell.fill = af
 
    for i, w in enumerate([5,38,7,36,9,10,13,13,11,9,12,13,10,10], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w
 
    # === SHEET 4: METHODOLOGY ===
    ws4 = wb.create_sheet('Methodology')
    ws4.cell(row=1, column=1, value='EVPN Fabric Customer Profiler v2').font = Font(name='Arial', bold=True, size=14, color='2F5496')
    ws4.cell(row=2, column=1, value=f'Generated: {datetime.now().strftime("%d/%m/%Y %H:%M")}  |  Customers: {len(sc)}').font = xf
 
    sr = 4
    for ci, h in enumerate(['Tier', 'Count', 'Description'], 1):
        ws4.cell(row=sr, column=ci).font, ws4.cell(row=sr, column=ci).fill = hf, hfill
        ws4.cell(row=sr, column=ci).border = bd
        ws4.cell(row=sr, column=ci, value=h)
 
    tc = {}
    for c in sc: tc[c['tier']] = tc.get(c['tier'], 0) + 1
 
    tier_meta = [
        ('Tier 1 - Immediate Fabric Opportunity', 'Score 70+. Aggregation-layer + multi-tier + urgent LDOS. Engage now.', t1),
        ('Tier 2 - Strong Candidate', 'Score 45-69. Significant MS footprint with refresh drivers. Schedule discovery.', t2),
        ('Tier 3 - Architecture Upgrade Opportunity', 'Score 25-44. Moderate footprint. Educate on fabric with refresh.', t3),
        ('Tier 4 - Nurture / Educate', 'Score <25. Smaller footprint or distant LDOS. Build awareness.', t4),
    ]
    for i, (tier, desc, fill) in enumerate(tier_meta):
        r = sr + 1 + i
        ws4.cell(row=r, column=1, value=tier).font, ws4.cell(row=r, column=1).fill = bf, fill
        ws4.cell(row=r, column=1).border = bd
        ws4.cell(row=r, column=2, value=tc.get(tier, 0)).font = tf
        ws4.cell(row=r, column=2).alignment, ws4.cell(row=r, column=2).border = ca, bd
        ws4.cell(row=r, column=3, value=desc).font = tf
        ws4.cell(row=r, column=3).alignment, ws4.cell(row=r, column=3).border = wa, bd
 
    mr = sr + 7
    ws4.cell(row=mr, column=1, value='Scoring Components (max 155 points)').font = Font(name='Arial', bold=True, size=12, color='2F5496')
 
    meth = [
        ['Component', 'Max', 'Logic'],
        ['Aggregation Presence', '30', 'MS410/420/425/450 count x5 (cap 30). Strongest signal: customer has tiered campus.'],
        ['MS425 Bonus', '10', 'MS425 count x3 (cap 10). Direct C9300X replacement = primary fabric leaf/border.'],
        ['Catalyst Signal', '10', 'C9500 x2 + C9300X x2 + other x1 (cap 10). REDUCED WEIGHT: management platform unknown from IB data. Could be Meraki, Catalyst Center, or CLI. Flagged amber.'],
        ['Meraki Ecosystem', '15', '3pts per Meraki product type + 5 for wireless + 3 for security. Deep Meraki estate = platform commitment.'],
        ['Switch Volume', '20', '100+ MS = 20, 50+ = 15, 20+ = 10, 10+ = 5, 3+ = 2. Scale where fabric adds value.'],
        ['Architecture Depth', '15', '5pts per MS tier (agg, dist, access). Multi-tier = natural fabric fit.'],
        ['LDOS Urgency', '15', 'Avg months to LDOS. Past = 15, <6mo = 13.5, <12mo = 12, etc.'],
        ['LDOS Clustering', '10', 'How tightly grouped LDOS dates are. Tight = big refresh = architecture window.'],
        ['Multi-Site', '10', '2pts per site (cap 10). Multi-site = more value from unified fabric mgmt.'],
        ['Meraki Spend', '10', 'Total Meraki list price. $500K+ = 10, $200K+ = 7, $100K+ = 5, $50K+ = 3.'],
        ['', '', ''],
        ['KEY CAVEAT', '', 'Catalyst switches in IB data have UNKNOWN management platform. They may be Meraki Dashboard, Catalyst Center, or CLI managed. Catalyst Signal score is weighted lower (max 10 vs 30 for MS aggregation) to account for this. Always verify management platform before including in fabric discussions.'],
        ['', '', ''],
        ['MERAKI ESTATE TAB', '', 'The "Meraki Estate Detail" tab lists ALL Meraki SKUs per customer (MR, MX, MV, MT, MG, Z-series, licenses, accessories). Use this to gauge total platform commitment and identify cross-sell/upsell alongside fabric conversations.'],
    ]
    for i, row in enumerate(meth):
        r = mr + 1 + i
        for ci, val in enumerate(row, 1):
            cell = ws4.cell(row=r, column=ci, value=val)
            if i == 0: cell.font, cell.fill = hf, sfill
            elif val in ('KEY CAVEAT', 'MERAKI ESTATE TAB'):
                cell.font = Font(name='Arial', size=10, bold=True, color='C00000')
            elif 'Catalyst Signal' in str(row[0]): cell.fill = af; cell.font = tf
            else: cell.font = tf
            cell.border = bd
            if ci == 3: cell.alignment = wa
        if i > 0: ws4.row_dimensions[r].height = 45
 
    ws4.column_dimensions['A'].width = 30
    ws4.column_dimensions['B'].width = 6
    ws4.column_dimensions['C'].width = 100
 
    wb.save(output_file)
    print(f"Saved: {output_file}")
 
 
def main():
    if len(sys.argv) < 2:
        print("Usage: python evpn_profiler.py <input_csv> [output_xlsx]")
        print("\nProfiles customers for EVPN fabric readiness.")
        print("Required columns: 'Install Site Gu Name', 'Product Id', 'Last Support Dt'")
        sys.exit(1)
 
    inp = sys.argv[1]
    if not os.path.exists(inp):
        print(f"ERROR: {inp} not found"); sys.exit(1)
 
    out = sys.argv[2] if len(sys.argv) > 2 else 'evpn_fabric_customer_profiles.xlsx'
    custs = process_data(inp)
    if not custs:
        print("No customers found."); sys.exit(1)
 
    build_excel(custs, out)
    tiers = {}
    for c in custs.values(): tiers[c['tier']] = tiers.get(c['tier'], 0) + 1
    print(f"\n{len(custs)} customers:")
    for t in sorted(tiers): print(f"  {t}: {tiers[t]}")
 
 
if __name__ == '__main__':
    main()
