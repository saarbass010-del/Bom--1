import io
from html import escape

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, InlineFont, TextBlock
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="BOM Compare Program Pro", page_icon="🛠️", layout="wide")

# สถานะเรียงจากร้ายแรงสุด (ใช้สีเดียวกันทุกที่)
MISS_ZN = '🔴 Missing in ZN'
MISS_BCM = '🔴 Missing in BCM'
QTY = '🟠 Qty Mismatch'
ART = '🟠 ZN Article Mismatch'
DESIG = '🟡 Designator Mismatch'
NO_MAP = '🟡 No ZN Mapping'
MATCH = '✅ Match'
ZPP_COLS = ['ZZ inventory-managed material', 'Blue Chips material number']
ORDER = [MISS_ZN, MISS_BCM, ART, QTY, DESIG, NO_MAP, MATCH]
FILL = {'🔴': '#f8d0d0', '🟠': '#fde0c2', '🟡': '#fff3c4'}


def clean_code(value):
    text = '' if pd.isna(value) else str(value).strip()
    return text[:-2] if text.endswith('.0') else text


def zpp_pairs(zpp_df):
    """คู่เลขทั้งหมดใน ZPP099: (คอลัมน์ A เลข Zollner, คอลัมน์ C เลข BCM) สแกนทุกบรรทัด"""
    if zpp_df is None:
        return set()
    return {(clean_code(a), clean_code(c)) for a, c in zpp_df[ZPP_COLS].itertuples(index=False, name=None)
            if clean_code(a) and clean_code(c)}


def split_codes(text):
    return [x for x in str(text).split(', ') if x]


def merge_vlookup_fail(result, pairs):
    """รวมแถว 'ไม่มีใน ZN' กับ 'ไม่มีใน BCM' ของ FG เดียวกัน ถ้าคู่เลขมีใน ZPP099

    จับคู่เฉพาะแถวที่ Designator ซ้อนกันอย่างน้อย 1 ตัว (หรือว่างทั้งคู่) และจับได้ครั้งเดียว
    """
    def desig(text):
        return {x.strip() for x in str(text).split(',') if x.strip()}

    bcm_only = result[~result['Has_ZN']]
    zn_only = result[result['Has_ZN'] & (result['BCM_Article_Clean'] == '') & (result['Qty_BCM'] == 0)]
    candidates = []
    for i, b in bcm_only.iterrows():
        for j, z in zn_only[zn_only['BCM FG'] == b['BCM FG']].iterrows():
            found = [a for a in split_codes(b['BCM_Article_Clean'])
                     if any((art, a) in pairs for art in split_codes(z['Zollner_Articles']))]
            left, right = desig(b['BCM_Designator']), desig(z['Zollner_Designator'])
            if found and (left & right or not (left or right)):
                score = (left == right, len(left & right), b['Qty_BCM'] == z['Qty_Zollner'])
                candidates.append((score, i, j, found))

    used = set()
    for _, i, j, found in sorted(candidates, key=lambda c: c[0], reverse=True):
        if i in used or j in used:
            continue
        used |= {i, j}
        z = result.loc[j]
        for column in ['Zollner_Articles', 'Qty_Zollner', 'Zollner_Designator']:
            result.loc[i, column] = z[column]
        result.loc[i, 'Has_ZN'] = True
        result.loc[i, 'Bad_Qty'] = result.loc[i, 'Bad_Qty'] or z['Bad_Qty']
        zn_listed = z['AltItemGroup'].replace('(ZN only) ', '')
        result.loc[i, 'Vlookup'] = (f"Vlookup fail: ZN listed BCM {zn_listed} ({z['Zollner_Articles']}), "
                                    f"ZPP099 also matches BCM {', '.join(found)}")
    return result.drop(index=[j for j in zn_only.index if j in used]).reset_index(drop=True)


def add_alternates(result, bcm_df, zpp_df):
    """เรียงตัวหลักไว้หน้าตัวรอง และหาเลข Zollner ของตัวรองจาก ZPP099

    ค้น 'Blue Chips material number' ด้วยเลข BCM ของตัวรอง
    แล้วใช้เฉพาะคอลัมน์ 'ZZ inventory-managed material' เป็นเลข Zollner
    """
    lookup = {}
    if zpp_df is not None:
        for inv, bcm_no in zpp_df[ZPP_COLS].itertuples(index=False, name=None):
            inv, bcm_no = clean_code(inv), clean_code(bcm_no)
            if inv and inv not in lookup.setdefault(bcm_no, []):
                lookup[bcm_no].append(inv)

    usage = (pd.to_numeric(bcm_df['Usage probability'], errors='coerce').fillna(0)
             if 'Usage probability' in bcm_df.columns else pd.Series(0, index=bcm_df.index))
    groups = {key: part for key, part in bcm_df.assign(_usage=usage).groupby(['BCM FG', 'AltItemGroup'])}

    rows = []
    for _, row in result.iterrows():
        bcm_main, bcm_alt, zn_alt, unverified = [], [], [], []
        zn_main = [x for x in str(row['Zollner_Articles']).split(', ') if x]
        part = groups.get((row['BCM FG'], row['AltItemGroup']))
        if part is not None:
            part = part.sort_values('_usage', ascending=False, kind='stable')
            top = part['_usage'].max()
            is_main = part['_usage'] == top if top > 0 else part.index == part.index[0]
            mains = set(part.loc[is_main, 'BCM_Article_Clean'])
            for main_flag, (_, item) in zip(is_main, part.iterrows()):
                code, shown = item['BCM_Article_Clean'], item['Display_Article']
                target = bcm_main if main_flag else bcm_alt
                if shown and shown not in bcm_main + bcm_alt:
                    target.append(shown)
                if main_flag or zpp_df is None or not zn_main:
                    continue
                zn_code = clean_code(item['ZN art.']) if 'ZN art.' in part.columns else ''
                hits = lookup.get(code, [])
                if not hits or (zn_code and zn_code not in hits):
                    unverified.append(code)
                for number in hits:
                    if number not in zn_main + zn_alt:
                        zn_alt.append(number)
        rows.append({'BCM_Main': ', '.join(bcm_main), 'BCM_Alt': ', '.join(bcm_alt),
                     'ZN_Main': ', '.join(zn_main), 'ZN_Alt': ', '.join(zn_alt),
                     'Unverified': ', '.join(unverified)})
    return result.join(pd.DataFrame(rows, index=result.index))


def rich(main, alt):
    """ตัวหลักเป็นตัวหนา ตัวรองเป็นตัวบาง ภายในช่องเดียวกัน"""
    if not main and not alt:
        return '—'
    blocks = []
    if main:
        blocks.append(TextBlock(InlineFont(rFont='Calibri', sz=11, b=True), main))
    if alt:
        blocks.append(TextBlock(InlineFont(rFont='Calibri', sz=11, b=False),
                                (', ' if main else '') + alt))
    return CellRichText(blocks)


def compare(bcm_df, zollner_df, zpp_df=None):
    """ตรรกะเปรียบเทียบ: แยกจากหน้าจอ เพื่อให้ตรวจและทดสอบได้"""
    def find_bcm_article_col_idx(df):
        for idx, col in enumerate(df.columns):
            c_lower = str(col).strip().lower()
            if 'bcm article' in c_lower or 'bcm_article' in c_lower:
                return idx
        for idx, col in enumerate(df.columns):
            c_lower = str(col).strip().lower()
            if 'article' in c_lower or 'component' in c_lower:
                return idx
        return 6

    def find_alt_item_group_idx(df):
        for idx, col in enumerate(df.columns):
            c_lower = str(col).strip().lower()
            if 'altitemgroup' in c_lower or 'alt item group' in c_lower or 'alt_item_group' in c_lower:
                return idx
        return len(df.columns) - 1

    def find_bcm_zn_mapping_col_idx(df):
        bcm_art_idx = find_bcm_article_col_idx(df)
        alt_group_idx = find_alt_item_group_idx(df)

        for idx in range(bcm_art_idx + 1, min(alt_group_idx, len(df.columns))):
            col_name = str(df.columns[idx]).strip().lower()
            if 'zn' in col_name or 'zollner' in col_name or 'art' in col_name:
                return idx
        if bcm_art_idx + 1 < len(df.columns):
            return bcm_art_idx + 1
        return None

    bcm_art_idx = find_bcm_article_col_idx(bcm_df)
    bcm_article_col = bcm_df.columns[bcm_art_idx]

    bcm_qty_col = None
    for col in ['Component quantity', 'Usage probability']:
        if col in bcm_df.columns:
            bcm_qty_col = col
            break

    zn_article_col = 'BCM Article' if 'BCM Article' in zollner_df.columns else ('Component' if 'Component' in zollner_df.columns else None)
    zn_qty_col = 'Component Quantity' if 'Component Quantity' in zollner_df.columns else ('Component quantity' if 'Component quantity' in zollner_df.columns else None)

    if not bcm_qty_col or not bcm_article_col or not zn_article_col:
        raise ValueError("Required Article or Quantity column not found")
    if not zn_qty_col:
        raise ValueError("'Component Quantity' column not found in sheet ZN")
    if 'AltItemGroup' not in bcm_df.columns:
        raise ValueError("'AltItemGroup' column not found in sheet BCM")

    bcm_mapping_col_idx = find_bcm_zn_mapping_col_idx(bcm_df)

    bcm_df['BCM_Article_Clean'] = bcm_df[bcm_article_col].fillna('').astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    bcm_df['Display_Article'] = bcm_df['BCM_Article_Clean']

    # FIX: รายการที่ไม่มี AltItemGroup ให้เป็นกลุ่มเดี่ยว (เดิมถูก groupby ตัดทิ้ง)
    no_group = bcm_df['AltItemGroup'].isna() | (bcm_df['AltItemGroup'].astype(str).str.strip() == '')
    bcm_df['AltItemGroup'] = bcm_df['AltItemGroup'].astype(object)
    bcm_df.loc[no_group, 'AltItemGroup'] = '(No group) ' + bcm_df.loc[no_group, 'BCM_Article_Clean']
    bcm_df['AltItemGroup'] = bcm_df['AltItemGroup'].astype(str).str.replace(r'\.0$', '', regex=True)

    missing_mapping_df = pd.DataFrame(columns=['BCM FG', 'AltItemGroup', 'Missing_ZN_Mapping'])

    if bcm_mapping_col_idx is not None:
        mapping_values = bcm_df.iloc[:, bcm_mapping_col_idx].astype(str).str.strip().str.lower()
        is_missing = bcm_df.iloc[:, bcm_mapping_col_idx].isna() | (mapping_values == '') | (mapping_values == 'nan') | (mapping_values == 'none')

        bcm_df.loc[is_missing, 'Display_Article'] = bcm_df.loc[is_missing, 'BCM_Article_Clean'].apply(
            lambda x: f"[{x}]" if x and x.lower() != 'nan' else x
        )

        missing_rows = bcm_df[is_missing].copy()
        if not missing_rows.empty:
            missing_mapping_df = missing_rows.groupby(['BCM FG', 'AltItemGroup'])['BCM_Article_Clean'].apply(
                lambda x: ', '.join(sorted(set([str(i) for i in x if str(i) and str(i).lower() != 'nan'])))
            ).reset_index()
            missing_mapping_df.rename(columns={'BCM_Article_Clean': 'Missing_ZN_Mapping'}, inplace=True)

    # --- Match Key Logic ---
    def desig_key(value):
        text = '' if pd.isna(value) else str(value).replace(';', ',').replace(' ', '')
        return ','.join(sorted(x for x in text.split(',') if x))

    bad_qty = {}
    for frame, col in ((bcm_df, bcm_qty_col), (zollner_df, zn_qty_col)):
        numbers = pd.to_numeric(frame[col], errors='coerce')
        frame['_bad_qty'] = numbers.isna()
        frame[col] = numbers.fillna(0)
        frame['_dk'] = frame['Designator'].map(desig_key) if 'Designator' in frame.columns else ''

    bcm_map = bcm_df[['BCM FG', 'BCM_Article_Clean', 'AltItemGroup', bcm_qty_col, '_dk']].drop_duplicates()
    bcm_map = bcm_map.sort_values(by=['BCM FG', 'BCM_Article_Clean', bcm_qty_col, '_dk', 'AltItemGroup'],
                                  ascending=[True, True, False, True, True])
    bcm_map['Rank'] = bcm_map.groupby(['BCM FG', 'BCM_Article_Clean']).cumcount() + 1
    bcm_map['Match_Key'] = bcm_map['BCM FG'] + "_" + bcm_map['BCM_Article_Clean'] + "_" + bcm_map['Rank'].astype(str)

    zollner_prep = zollner_df.copy()
    zollner_prep[zn_article_col] = zollner_prep[zn_article_col].fillna('').astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    zollner_prep = zollner_prep.sort_values(by=['BCM FG', zn_article_col, zn_qty_col, '_dk'],
                                            ascending=[True, True, False, True])
    zollner_prep['Rank'] = zollner_prep.groupby(['BCM FG', zn_article_col]).cumcount() + 1
    zollner_prep['Match_Key'] = zollner_prep['BCM FG'] + "_" + zollner_prep[zn_article_col] + "_" + zollner_prep['Rank'].astype(str)

    zollner_prep = zollner_prep.drop(columns=['AltItemGroup'], errors='ignore')
    zollner_mapped = pd.merge(zollner_prep, bcm_map[['Match_Key', 'AltItemGroup']], on='Match_Key', how='left')

    # FIX: รายการที่มีเฉพาะใน ZN ต้องแสดงด้วย (เดิมถูกตัดทิ้งเพราะไม่มี AltItemGroup)
    first_group = bcm_map.drop_duplicates(['BCM FG', 'BCM_Article_Clean']).set_index(['BCM FG', 'BCM_Article_Clean'])['AltItemGroup']
    keys = pd.MultiIndex.from_frame(zollner_mapped[['BCM FG', zn_article_col]])
    spare = zollner_mapped['AltItemGroup'].isna() & keys.isin(first_group.index)
    zollner_mapped.loc[spare, 'AltItemGroup'] = first_group.reindex(keys[spare]).to_numpy()
    zn_only = zollner_mapped['AltItemGroup'].isna()
    zollner_mapped.loc[zn_only, 'AltItemGroup'] = '(ZN only) ' + zollner_mapped.loc[zn_only, zn_article_col]

    def clean_join_display(series):
        items = set()
        for val in series.dropna():
            s_val = str(val).strip()
            if s_val and s_val.lower() not in ['nan', 'none']:
                items.add(s_val)
        sorted_items = sorted(items, key=lambda s: s.replace('[', '').replace(']', '').strip())
        return ', '.join(sorted_items)

    def clean_join(series):
        items = set()
        for val in series.dropna():
            s_val = str(val).strip()
            if s_val and s_val.lower() not in ['nan', 'none']:
                items.add(s_val)
        return ', '.join(sorted(items))

    def clean_designators(series):
        items = set()
        for val in series.dropna():
            s_val = str(val).replace(';', ',').replace(' ', '')
            for part in s_val.split(','):
                p = part.strip()
                if p and p.lower() not in ['nan', 'none']:
                    items.add(p)
        return ', '.join(sorted(items))

    for frame in (bcm_df, zollner_mapped):
        if 'Designator' not in frame.columns:
            frame['Designator'] = ''

    bcm_grouped = bcm_df.groupby(['BCM FG', 'AltItemGroup'], as_index=False).agg({
        bcm_qty_col: 'max', 
        'Display_Article': clean_join_display, 
        'BCM_Article_Clean': clean_join,   
        'Designator': clean_designators
    })
    bcm_grouped.rename(columns={bcm_qty_col: 'Qty_BCM', 'Designator': 'BCM_Designator'}, inplace=True)

    zn_comp_col = 'ZN art.' if 'ZN art.' in zollner_df.columns else ('Component' if 'Component' in zollner_df.columns else zn_article_col)
    def group_qty(frame, article_col, qty_col):
        keys = ['BCM FG', 'AltItemGroup', article_col]
        rows = frame.drop_duplicates(keys + [qty_col, '_dk'])
        return rows.groupby(keys)[qty_col].sum().groupby(level=[0, 1]).max()

    def set_qty(grouped, frame, article_col, qty_col, name):
        totals = group_qty(frame, article_col, qty_col)
        grouped[name] = totals.reindex(pd.MultiIndex.from_frame(grouped[['BCM FG', 'AltItemGroup']])).to_numpy()

    zollner_grouped = zollner_mapped.groupby(['BCM FG', 'AltItemGroup'], as_index=False).agg({
        zn_qty_col: 'max',
        zn_comp_col: clean_join,
        'Designator': clean_designators
    })
    zollner_grouped.rename(columns={zn_qty_col: 'Qty_Zollner', zn_comp_col: 'Zollner_Articles', 'Designator': 'Zollner_Designator'}, inplace=True)

    set_qty(bcm_grouped, bcm_df, 'BCM_Article_Clean', bcm_qty_col, 'Qty_BCM')
    set_qty(zollner_grouped, zollner_mapped, zn_article_col, zn_qty_col, 'Qty_Zollner')
    zollner_grouped['_has_zn'] = True
    result_df = pd.merge(bcm_grouped, zollner_grouped, on=['BCM FG', 'AltItemGroup'], how='outer')
    result_df = pd.merge(result_df, missing_mapping_df, on=['BCM FG', 'AltItemGroup'], how='left')
    result_df['Has_ZN'] = result_df['_has_zn'].notna()
    bad = set()
    for frame in (bcm_df, zollner_mapped):
        bad |= set(map(tuple, frame.loc[frame['_bad_qty'], ['BCM FG', 'AltItemGroup']].to_numpy()))
    result_df['Bad_Qty'] = [key in bad for key in zip(result_df['BCM FG'], result_df['AltItemGroup'])]

    # เทียบรายแถว: เลข ZN ในชีต ZN ต้องตรงกับ Mapping ของ BCM Article เดียวกัน
    mapped, wrong, fixed = {}, {}, {}
    pairs = zpp_pairs(zpp_df)
    if bcm_mapping_col_idx is not None:
        for fg, article, value in zip(bcm_df['BCM FG'], bcm_df['BCM_Article_Clean'], bcm_df.iloc[:, bcm_mapping_col_idx]):
            if clean_code(value):
                mapped.setdefault((fg, article), set()).add(clean_code(value))
    columns = zip(zollner_mapped['BCM FG'], zollner_mapped['AltItemGroup'],
                  zollner_mapped[zn_article_col], zollner_mapped[zn_comp_col])
    for fg, group, article, value in columns:
        code, allowed = clean_code(value), mapped.get((fg, article))
        if code and allowed and code not in allowed:
            if (code, article) in pairs:
                fixed.setdefault((fg, group), []).append(f'{code} with BCM {article}')
                continue
            wrong.setdefault((fg, group), []).append((code, article, ', '.join(sorted(allowed))))
    keys = list(zip(result_df['BCM FG'], result_df['AltItemGroup']))
    result_df['Wrong_ZN'] = ['; '.join(f'ZN uses {c} for {a}, but BCM mapping is {m}' for c, a, m in wrong.get(k, [])) for k in keys]
    result_df.fillna({'Display_Article': '', 'BCM_Article_Clean': '', 'Zollner_Articles': ''}, inplace=True)
    result_df.fillna({'Qty_BCM': 0, 'Qty_Zollner': 0, 'Missing_ZN_Mapping': '', 'BCM_Designator': '', 'Zollner_Designator': ''}, inplace=True)

    result_df['Qty_BCM'] = pd.to_numeric(result_df['Qty_BCM'], errors='coerce').fillna(0).round(3)
    result_df['Qty_Zollner'] = pd.to_numeric(result_df['Qty_Zollner'], errors='coerce').fillna(0).round(3)

    result_df['Vlookup'] = [f"Vlookup fail: {', '.join(fixed[k])} found in ZPP099" if k in fixed else '' for k in keys]
    # เงื่อนไข 1 และ 2
    result_df = merge_vlookup_fail(result_df, pairs)

    def parse_desig_set(desig_str):
        if pd.isna(desig_str): return set()
        return set([x.strip() for x in str(desig_str).split(',') if x.strip() and x.strip().lower() not in ['nan', 'none']])

    def get_remark(row):
        remarks = []
        zn_art = str(row['Zollner_Articles']).strip().lower()
        if pd.isna(row['Zollner_Articles']) or zn_art == '' or zn_art in ['nan', 'none']:
            remarks.append('ZN did not provide an Article')
        if str(row['Missing_ZN_Mapping']).strip() != '':
            remarks.append(f'Missing ZN Mapping for BCM: [{row["Missing_ZN_Mapping"]}]')

        b_desig = parse_desig_set(row['BCM_Designator'])
        z_desig = parse_desig_set(row['Zollner_Designator'])
        if b_desig != z_desig and (b_desig or z_desig):
            diff_bcm = z_desig - b_desig
            diff_zn = b_desig - z_desig
            desig_msgs = []
            if diff_bcm:
                desig_msgs.append(f"Missing in BCM: {','.join(sorted(diff_bcm))}")
            if diff_zn:
                desig_msgs.append(f"Missing in ZN: {','.join(sorted(diff_zn))}")
            remarks.append(f"Designator Mismatch ({' | '.join(desig_msgs)})")

        return ' | '.join(remarks)

    def get_issues(row):
        if not row['Has_ZN']:
            return [MISS_ZN]
        if row['BCM_Article_Clean'] == '' and row['Qty_BCM'] == 0:
            return [MISS_BCM]
        found = []
        if row['Zollner_Articles'] == '': found.append(MISS_ZN)
        if row['Missing_ZN_Mapping'] != '': found.append(NO_MAP)
        if row['Wrong_ZN']: found.append(ART)
        if row['Qty_BCM'] != row['Qty_Zollner'] or row['Bad_Qty']: found.append(QTY)
        if parse_desig_set(row['BCM_Designator']) != parse_desig_set(row['Zollner_Designator']):
            found.append(DESIG)
        return found

    issues = result_df.apply(get_issues, axis=1)
    result_df['Status'] = issues.map(lambda x: min(x, key=ORDER.index) if x else MATCH)
    result_df['All_Issues'] = issues.map(' + '.join)
    result_df['Remark'] = result_df.apply(get_remark, axis=1)

    def diff(a, b):
        return ', '.join(sorted(parse_desig_set(a) - parse_desig_set(b)))

    result_df['Only_BCM'] = [diff(a, b) for a, b in zip(result_df['BCM_Designator'], result_df['Zollner_Designator'])]
    result_df['Only_ZN'] = [diff(b, a) for a, b in zip(result_df['BCM_Designator'], result_df['Zollner_Designator'])]
    result_df['Qty_Diff'] = (result_df['Qty_Zollner'] - result_df['Qty_BCM']).round(3)
    result_df = result_df.sort_values(
        ['Status', 'BCM FG', 'AltItemGroup'],
        key=lambda s: s.map(ORDER.index) if s.name == 'Status' else s,
        ignore_index=True)

    checks = {
        'Article column (BCM)': bcm_article_col,
        'ZN mapping column (BCM)': bcm_df.columns[bcm_mapping_col_idx] if bcm_mapping_col_idx is not None else '-',
        'Quantity column (BCM)': bcm_qty_col,
        'Article column used for matching (ZN)': zn_article_col,
        'Article column displayed (ZN)': zn_comp_col,
        'Quantity column (ZN)': zn_qty_col,
        'Row count BCM / ZN': f'{len(bcm_df)} / {len(zollner_df)}',
        'BCM rows without AltItemGroup': int(no_group.sum()),
        'ZN rows not matched to BCM': int(zn_only.sum()),
        'Vlookup fail (rechecked in ZPP099)': int((result_df['Vlookup'] != '').sum()),
    }
    result_df = add_alternates(result_df, bcm_df, zpp_df)
    checks['Sheet ZPP099'] = 'Used to verify alternate numbers' if zpp_df is not None else 'Not found (alternates not added)'
    checks['Groups with alternate numbers added'] = int((result_df['ZN_Alt'] != '').sum())
    checks['Groups with alternates not verified in ZPP099'] = int((result_df['Unverified'] != '').sum())
    return result_df, checks

@st.cache_data(show_spinner="Reading file...")
def load(data):
    xls = pd.ExcelFile(io.BytesIO(data))
    names = {n.strip().lower(): n for n in xls.sheet_names}
    if 'bcm' not in names or 'zn' not in names:
        raise ValueError("Sheet 'BCM' or 'ZN' not found in the file")
    bcm_df = pd.read_excel(xls, sheet_name=names['bcm'])
    zollner_df = pd.read_excel(xls, sheet_name=names['zn'])

    bcm_df.columns = [str(c).strip() for c in bcm_df.columns]
    zollner_df.columns = [str(c).strip() for c in zollner_df.columns]

    bcm_fg_col = None
    for col in ['BCM FG', 'FG', 'Material']:
        if col in bcm_df.columns:
            bcm_df.rename(columns={col: 'BCM FG'}, inplace=True)
            bcm_fg_col = 'BCM FG'
            break

    zn_fg_col = None
    for col in ['BCM FG', 'FG']:
        if col in zollner_df.columns:
            zollner_df.rename(columns={col: 'BCM FG'}, inplace=True)
            zn_fg_col = 'BCM FG'
            break

    if not bcm_fg_col or not zn_fg_col:
        raise ValueError(f"BCM FG column not found (BCM columns: {list(bcm_df.columns)})")

    bcm_df['BCM FG'] = bcm_df['BCM FG'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    zollner_df['BCM FG'] = zollner_df['BCM FG'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    zpp_df = None
    if 'zpp099' in names:
        zpp_df = pd.read_excel(xls, sheet_name=names['zpp099'], dtype=str)
        zpp_df.columns = [str(c).strip() for c in zpp_df.columns]
        missing = [c for c in ZPP_COLS if c not in zpp_df.columns]
        if missing:
            raise ValueError(f"Sheet ZPP099 is missing columns: {', '.join(missing)}")
    return bcm_df, zollner_df, zpp_df


def row_color(row):
    color = FILL.get(str(row['Status'])[0])
    return [f'background-color: {color}; color: #000' if color and c == 'Status' else '' for c in row.index]


def fg_summary(result):
    table = pd.crosstab(result['BCM FG'], result['Status']).reindex(columns=ORDER, fill_value=0)
    table.insert(0, 'To Check', table.drop(columns=MATCH).sum(axis=1))
    table.insert(0, 'Total', table['To Check'] + table[MATCH])
    return table.sort_values('To Check', ascending=False).reset_index()


# สีประจำฝั่ง: (หัวตาราง, พื้นอ่อน)
BCM_COLOR = ('1F4E79', 'EAF2FB')
ZN_COLOR = ('375623', 'EEF6E9')
NEUTRAL = ('404040', 'FFFFFF')

MEANING = {
    MISS_ZN: 'In BCM but not in ZN (no row, or article is blank)',
    MISS_BCM: 'In ZN but not in BCM',
    QTY: 'Quantities differ',
    ART: 'ZN article differs from BCM mapping',
    DESIG: 'Designators differ',
    NO_MAP: 'BCM has no ZN mapping',
    MATCH: 'Data matches, no action needed',
}

# (หัวคอลัมน์, ความกว้าง, ฝั่ง); ฝั่ง None = ช่องว่างคั่น
LAYOUT = [('BCM FG', 13, 'key'), ('Group', 18, 'key'), ('Result', 24, 'key'), ('', 2, None),
          ('Article (bold = main)', 30, 'bcm'), ('Qty', 9, 'bcm'), ('Designator', 30, 'bcm'), ('', 2, None),
          ('Article (bold = main)', 40, 'zn'), ('Qty', 9, 'zn'), ('Designator', 30, 'zn'), ('', 2, None),
          ('Difference', 48, 'key')]


def explain(row):
    notes = [row['Vlookup']] if row['Vlookup'] else []
    if row['Unverified']:
        notes.append(f"Alternates not verified in ZPP099: {row['Unverified']}")
    if row['Status'] in (MATCH, MISS_BCM) or not row['Has_ZN']:
        return '\n'.join([MEANING[row['Status']]] + notes)
    if row['Zollner_Articles'] == '':
        notes.append('ZN did not provide an article')
    if row['Missing_ZN_Mapping'] != '':
        notes.append(f"No mapping: {row['Missing_ZN_Mapping']}")
    if row['Wrong_ZN']:
        notes.append(row['Wrong_ZN'])
    if row['Bad_Qty']:
        notes.append('Quantity in file is blank or not a number')
    if row['Qty_BCM'] != row['Qty_Zollner']:
        notes.append(f"Qty BCM {row['Qty_BCM']:g} / ZN {row['Qty_Zollner']:g}")
    if row['Only_BCM']:
        notes.append(f"Only in BCM: {row['Only_BCM']}")
    if row['Only_ZN']:
        notes.append(f"Only in ZN: {row['Only_ZN']}")
    return '\n'.join(notes)


def put(ws, r, c, value, fill=None, bold=False, color='000000', size=11, align='left'):
    cell = ws.cell(r, c, value)
    if isinstance(value, str):
        cell.data_type = 's'  # ข้อความจากไฟล์ต้องไม่ถูกตีความเป็นสูตร
    cell.font = Font(bold=bold, color=color, size=size)
    cell.alignment = Alignment(horizontal=align, vertical='top', wrap_text=True)
    if fill:
        cell.fill = PatternFill('solid', fgColor=fill.lstrip('#'))
    return cell


def border(cell):
    line = Side(style='thin', color='BFBFBF')
    cell.border = Border(left=line, right=line, top=line, bottom=line)


def header(ws, r):
    """หัวตาราง 2 ชั้น: ชั้นบนบอกฝั่ง ชั้นล่างบอกชื่อคอลัมน์"""
    for first, last, title, colors in [(1, 3, 'Item', NEUTRAL), (5, 7, 'BCM (Bluechips)', BCM_COLOR),
                                       (9, 11, 'ZN (Zollner)', ZN_COLOR), (13, 13, 'Summary', NEUTRAL)]:
        for c in range(first, last + 1):
            border(put(ws, r, c, title if c == first else None, colors[0], True, 'FFFFFF', 12, 'center'))
        if last > first:
            ws.merge_cells(start_row=r, start_column=first, end_row=r, end_column=last)
    for c, (name, width, side) in enumerate(LAYOUT, 1):
        ws.column_dimensions[get_column_letter(c)].width = width
        if side:
            colors = {'bcm': BCM_COLOR, 'zn': ZN_COLOR, 'key': NEUTRAL}[side]
            border(put(ws, r + 1, c, name, 'D9D9D9' if side == 'key' else colors[1], True, align='center'))


def data_row(ws, r, row):
    values = [row['BCM FG'], row['AltItemGroup'], row['Status'], None,
              rich(row['BCM_Main'], row['BCM_Alt']), row['Qty_BCM'], row['BCM_Designator'] or '—', None,
              rich(row['ZN_Main'], row['ZN_Alt']), row['Qty_Zollner'], row['Zollner_Designator'] or '—', None,
              explain(row)]
    # ช่องที่เป็นต้นเหตุของปัญหาจะถูกระบายสีเหลืองส้ม
    marked = set()
    if row['Has_ZN'] and row['Status'] not in (MATCH, MISS_BCM):
        if row['Qty_BCM'] != row['Qty_Zollner']:
            marked |= {6, 10}
        if row['Only_BCM'] or row['Only_ZN']:
            marked |= {7, 11}
        if row['Zollner_Articles'] == '':
            marked.add(9)
        if row['Missing_ZN_Mapping'] != '':
            marked.add(5)
    if row['Wrong_ZN']:
        marked |= {5, 9}
    if row['Bad_Qty']:
        marked |= {6, 10}
    if not row['Has_ZN']:
        marked |= {9, 10, 11}
    if row['Status'] == MISS_BCM:
        marked |= {5, 6, 7}
    for c, (value, (_, _, side)) in enumerate(zip(values, LAYOUT), 1):
        if not side:
            continue
        fill = {'bcm': BCM_COLOR[1], 'zn': ZN_COLOR[1], 'key': None}[side]
        if c == 3:
            fill = FILL.get(row['Status'][0], '#e2f0d9')
        if c in marked:
            fill = 'FFD966'
        cell = put(ws, r, c, value, fill, bold=c in marked or c == 3,
                   align='center' if c in (6, 10) else 'left')
        border(cell)


def page_setup(ws):
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0


def to_excel(result, selected_fg):
    book = Workbook()

    # ชีต 1: สรุป
    ws = book.active
    ws.title = 'Summary'
    put(ws, 1, 1, 'BOM Comparison Report: BCM vs ZN', bold=True, size=18).alignment = Alignment()
    put(ws, 2, 1, f'FG: {selected_fg}').alignment = Alignment()
    total, ok = len(result), int((result['Status'] == MATCH).sum())
    put(ws, 3, 1, f'Total checked: {total} | Match: {ok} | To check: {total - ok}',
        bold=True, size=13).alignment = Alignment()

    def table(start, headers, rows):
        for c, name in enumerate(headers, 1):
            border(put(ws, start, c, name, NEUTRAL[0], True, 'FFFFFF', align='center'))
        for r, values in enumerate(rows, start + 1):
            for c, value in enumerate(values, 1):
                fill = FILL.get(str(value)[:1], '#e2f0d9' if value == MATCH else None)
                border(put(ws, r, c, value, fill))
        return start + len(rows) + 2

    put(ws, 5, 1, '1) Results by type', bold=True, size=13).alignment = Alignment()
    counts = result['Status'].value_counts()
    nxt = table(6, ['Result', 'Items', 'Meaning'],
                [[s, int(counts.get(s, 0)), MEANING[s]] for s in ORDER])
    put(ws, nxt, 1, '2) Summary by FG', bold=True, size=13).alignment = Alignment()
    summary = fg_summary(result)
    nxt = table(nxt + 1, ['BCM FG', 'Total', 'To Check'],
                summary[['BCM FG', 'Total', 'To Check']].values.tolist())
    put(ws, nxt, 1, 'How to read: sheet "To Check" lists only items with issues | Dark yellow cells show the difference | '
        'BCM is blue, ZN is green | [code] = no mapping | Article cell: bold = main, regular = alternate').alignment = Alignment()
    for letter, width in zip('ABC', (28, 18, 44)):
        ws.column_dimensions[letter].width = width
    page_setup(ws)

    # ชีต 2: เฉพาะที่ต้องตรวจ แยกเป็นหัวข้อ
    ws = book.create_sheet('To Check')
    header(ws, 1)
    ws.freeze_panes = 'D3'
    ws.print_title_rows = '1:2'
    r = 3
    for status_name in ORDER[:-1]:
        part = result[result['Status'] == status_name]
        if part.empty:
            continue
        r += 1
        put(ws, r, 1, f'{status_name} ({len(part)} items): {MEANING[status_name]}',
            FILL[status_name[0]], True, size=13).alignment = Alignment(vertical='center')
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(LAYOUT))
        ws.row_dimensions[r].height = 22
        r += 1
        for _, row in part.iterrows():
            data_row(ws, r, row)
            r += 1
    if r == 3:
        put(ws, 3, 1, 'No items to check').alignment = Alignment()
    page_setup(ws)

    # ชีต 3: ทุกรายการ กรอง/ค้นหาได้
    ws = book.create_sheet('All Items')
    header(ws, 1)
    ordered = result.sort_values(['BCM FG', 'AltItemGroup'])
    for r, (_, row) in enumerate(ordered.iterrows(), 3):
        data_row(ws, r, row)
    ws.freeze_panes = 'D3'
    ws.print_title_rows = '1:2'
    ws.auto_filter.ref = f'A2:{get_column_letter(len(LAYOUT))}{len(result) + 2}'
    page_setup(ws)

    output = io.BytesIO()
    book.save(output)
    return output.getvalue()


def codes_html(main, alt):
    """ตัวหลักตัวหนา ตัวรองตัวบาง ในช่องเดียวกัน"""
    parts = []
    if main:
        parts.append(f'<b>{escape(main)}</b>')
    if alt:
        parts.append(f'<span>{escape(alt)}</span>')
    return ', '.join(parts) or '—'


def table_html(view):
    """ตารางบนจอ หน้าตาเดียวกับรายงาน Excel"""
    body = []
    for _, row in view.iterrows():
        status = row['Status']
        marked = set()
        if not row['Has_ZN']:
            marked = {'za', 'zq', 'zd'}
        elif status == MISS_BCM:
            marked = {'ba', 'bq', 'bd'}
        elif status != MATCH:
            if row['Qty_BCM'] != row['Qty_Zollner']:
                marked |= {'bq', 'zq'}
            if row['Only_BCM'] or row['Only_ZN']:
                marked |= {'bd', 'zd'}
            if row['Zollner_Articles'] == '':
                marked.add('za')
            if row['Missing_ZN_Mapping'] != '':
                marked.add('ba')
            if row['Wrong_ZN']:
                marked |= {'ba', 'za'}
            if row['Bad_Qty']:
                marked |= {'bq', 'zq'}

        def td(content, side='', key=''):
            css = side + (' mark' if key in marked else '')
            return f'<td class="{css}">{content}</td>'

        color = FILL.get(status[0], '#e2f0d9')
        body.append(
            '<tr>'
            + td(escape(str(row['BCM FG']))) + td(escape(str(row['AltItemGroup'])))
            + f'<td style="background:{color}"><b>{status}</b></td><td class="gap"></td>'
            + td(codes_html(row['BCM_Main'], row['BCM_Alt']), 'bcm', 'ba')
            + td(f"{row['Qty_BCM']:g}", 'bcm num', 'bq')
            + td(escape(row['BCM_Designator']) or '—', 'bcm', 'bd')
            + '<td class="gap"></td>'
            + td(codes_html(row['ZN_Main'], row['ZN_Alt']), 'zn', 'za')
            + td(f"{row['Qty_Zollner']:g}", 'zn num', 'zq')
            + td(escape(row['Zollner_Designator']) or '—', 'zn', 'zd')
            + '<td class="gap"></td>'
            + td(escape(explain(row)).replace('\n', '<br>'))
            + '</tr>')

    sub = ''.join(f'<th class="{side}">{name}</th>' for name, side in
                  [('Article', 'bcm'), ('Qty', 'bcm'), ('Designator', 'bcm')])
    sub_zn = sub.replace('bcm', 'zn')
    return (
        '<div class="bom"><table><thead>'
        '<tr class="top"><th colspan="3">Item</th><th class="gap"></th>'
        '<th colspan="3" class="hbcm">BCM (Bluechips)</th><th class="gap"></th>'
        '<th colspan="3" class="hzn">ZN (Zollner)</th><th class="gap"></th><th>Summary</th></tr>'
        '<tr class="second"><th>BCM FG</th><th>Group</th><th>Result</th><th class="gap"></th>'
        + sub + '<th class="gap"></th>' + sub_zn
        + '<th class="gap"></th><th>Difference</th></tr></thead><tbody>'
        + ''.join(body) + '</tbody></table></div>')


TABLE_CSS = """<style>
.bom {max-height: 70vh; overflow: auto; border: 1px solid #bbb; background: #fff; color: #000;}
.bom table {border-collapse: separate; border-spacing: 0; width: 100%; min-width: 1250px; font-size: 13px;}
.bom th, .bom td {border: 0; border-right: 1px solid #ccc; border-bottom: 1px solid #ccc;
    padding: 5px 7px; vertical-align: top; text-align: left; color: #000;}
.bom th {position: sticky; height: 30px; text-align: center; z-index: 1; background: #d9d9d9;}
.bom tr.top th {top: 0; background: #404040; color: #fff;}
.bom tr.second th {top: 30px;}
.bom tr.top th.hbcm {background: #1f4e79;} .bom tr.top th.hzn {background: #375623;}
.bom .bcm {background: #eaf2fb;} .bom .zn {background: #eef6e9;}
.bom td.mark {background: #ffd966;}
.bom .num {text-align: center;}
.bom .gap {width: 8px; min-width: 8px; padding: 0; background: #fff !important;}
.bom b {font-weight: 700;} .bom td span {font-weight: 300;}
</style>"""


@st.cache_data(show_spinner="Comparing...")
def run_compare(data, wanted):
    bcm_df, zn_df, zpp_df = load(data)
    return compare(bcm_df[bcm_df['BCM FG'].isin(wanted)].copy(),
                   zn_df[zn_df['BCM FG'].isin(wanted)].copy(), zpp_df)


@st.cache_data(show_spinner="Building report...")
def excel_report(data, wanted, selected_fg):
    return to_excel(run_compare(data, wanted)[0], selected_fg)


st.title("🛠️ BOM Compare Program Pro")
st.caption("BOM comparison: Bluechips (BCM) vs Zollner (ZN)")

uploaded_file = st.file_uploader("Upload an Excel file with sheets BCM and ZN", type=["xlsx"])
if not uploaded_file:
    st.stop()

try:
    bcm_all, zn_all, zpp_all = load(uploaded_file.getvalue())
    fgs = sorted(f for f in set(bcm_all['BCM FG']) | set(zn_all['BCM FG']) if f and f.lower() != 'nan')
    selected_fg = st.selectbox("Select BCM FG", ["All FGs"] + fgs)
    wanted = fgs if selected_fg == "All FGs" else [selected_fg]
    # คำนวณใหม่อัตโนมัติ ผลจึงไม่หายเมื่อกดตัวกรอง
    result, checks = run_compare(uploaded_file.getvalue(), wanted)
except Exception as e:
    st.error(f"Processing failed: {e}")
    st.stop()

# --- ภาพรวม ---
status = result['Status']
total, ok = len(result), int((status == MATCH).sum())
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Total Groups", total)
c2.metric("✅ Match", f"{ok} ({ok / total:.0%})" if total else 0)
c3.metric("🔴 Missing Items", int(status.str.startswith('🔴').sum()))
c4.metric("🟠 Code / Qty Mismatch", int(status.str.startswith('🟠').sum()))
c5.metric("🟡 Data Mismatch", int(status.str.startswith('🟡').sum()))

with st.expander("Check that the columns were read correctly"):
    st.table(pd.DataFrame({'Value': [str(v) for v in checks.values()]}, index=list(checks)))

tab_list, tab_fg = st.tabs(["📋 Items", "📊 Summary by FG"])

with tab_fg:
    st.dataframe(fg_summary(result), hide_index=True)

with tab_list:
    present = [s for s in ORDER if s in set(status)]
    f1, f2 = st.columns([3, 2])
    chosen = f1.multiselect("Status (default: issues only)", present,
                            default=[s for s in present if s != MATCH])
    query = f2.text_input("Search Article / Designator / Group").strip().lower()

    view = result[result['Status'].isin(chosen)]
    if query and len(view):
        searched = ['AltItemGroup', 'BCM_Article_Clean', 'Zollner_Articles', 'ZN_Alt', 'BCM_Designator', 'Zollner_Designator', 'Vlookup']
        text = view[searched].astype(str).agg(' '.join, axis=1).str.lower()
        view = view[text.str.contains(query, regex=False)]

    if ok == total and total:
        st.success("All items match")
    st.caption(f"Showing {len(view)} of {total} items · bold = main, regular = alternate")

    if len(view):
        per_page = 50
        pages = (len(view) - 1) // per_page + 1
        page = st.number_input(f"Page (of {pages})", 1, pages, 1) if pages > 1 else 1
        st.html(TABLE_CSS + table_html(view.iloc[(page - 1) * per_page: page * per_page]))

st.download_button("📥 Download Excel Report (all items)", excel_report(uploaded_file.getvalue(), wanted, selected_fg),
                   file_name=f"BOM_Comparison_{selected_fg}_Pro_Report.xlsx",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                   type="primary")
