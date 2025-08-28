import os
import re
import sys
import pandas as pd
import numpy as np
from openpyxl import load_workbook

try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    try:
        import importlib
        importlib.reload(sys)
    except Exception:
        pass


def main():
    """
    完整的解析/格式化/写回逻辑（原 generate_final_summary_ultimate_v5 移植并改名为 main）。
    """
    def find_file_for(table_number):
        try:
            cwd_files = [f for f in os.listdir('.') if os.path.isfile(f) and f.lower().endswith('.xlsx') and not f.startswith('~$')]
        except Exception:
            cwd_files = []

        if table_number == 1:
            keywords = ['表1', '表一', '表 1']
        else:
            keywords = ['表2', '表二', '表 2']

        candidates = [f for f in cwd_files if any(k in f for k in keywords)]
        priority_keywords = ['综合', '测评', '汇总', '综测', '成绩']
        for pk in priority_keywords:
            for f in candidates:
                if pk in f:
                    return f

        if len(candidates) == 1:
            return candidates[0]

        for f in candidates:
            if re.search(r'20\d{2}', f):
                return f

        for f in cwd_files:
            if re.search(r'表\s*%d' % table_number, f):
                return f

        fallbacks = {
            1: '张三+2023级表1：北京理工大学睿信书院综合测评表（2025版）.xlsx',
            2: '张三+2023级表2：北京理工大学睿信书院个人及班级综测成绩汇总版.xlsx'
        }
        fb = fallbacks.get(table_number)
        if fb and os.path.exists(fb):
            return fb
        return None

    source_excel_file = find_file_for(1) or '张三+2023级表1：北京理工大学睿信书院综合测评表（2025版）.xlsx'
    template_xlsx_file = find_file_for(2) or '张三+2023级表2：北京理工大学睿信书院个人及班级综测成绩汇总版.xlsx'
    output_filename = '综测成绩汇总表_最终生成版.csv'

    print(f"自动识别到源文件: {source_excel_file}")
    print(f"自动识别到模板文件: {template_xlsx_file}")

    print(f"开始处理，正在读取主文件: {source_excel_file}...")
    try:
        df_template = pd.read_excel(template_xlsx_file, header=2)
    except Exception as e:
        print(f"致命错误：读取模板文件 '{template_xlsx_file}' 时出错: {e}")
        return

    try:
        df_sheet1 = pd.read_excel(source_excel_file, sheet_name='Sheet1', header=None)
        df_sheet2 = pd.read_excel(source_excel_file, sheet_name='Sheet2', header=None)
    except Exception as e:
        print(f"致命错误：读取主 Excel 文件或其Sheet时出错。请确保文件存在且包含Sheet1和Sheet2。错误: {e}")
        return

    level_to_score = {'国际级': 70, '国家级': 70, '省部级': 40, '学校级': 20, '院级': 10}
    rank_to_coeff = {}
    for _, row in df_sheet2.iterrows():
        rank_str, coeff_val = str(row.iloc[0]), pd.to_numeric(row.iloc[1], errors='coerce')
        if '系数' in rank_str and not pd.isna(coeff_val):
            rank_to_coeff[rank_str.split('/')[0]] = coeff_val
    print("评分规则从 Sheet2 加载完成。")

    info_row = df_sheet1.iloc[2]
    student_info = {'年级': info_row[2], '班级': info_row[4], '专业': info_row[7], '姓名': info_row[10], '学号': info_row[13]}

    detailed_activities = []
    current_table = None
    table_headers = {
        '实践创新赛事名称': 'B1_B2', 
        '所在学生组织(或班号)': 'C1', 
        '实践名称\n（每项参与基准分5分）': 'C2', 
        '活动名称': 'C3', 
        '志愿服务活动名称': 'C4'
    }

    def is_valid_name(value):
        s_value = str(value).strip()
        return s_value not in ['', 'nan'] and '名称' not in s_value and '组织' not in s_value
    
    coeff_to_author = {'1.0': '第一作者', '0.8': '第二/三作者', '0.5': '其他作者'}
    
    def find_date_in_row(row):
        candidate_idxs = list(range(3, min(len(row), 12)))
        for i in candidate_idxs:
            try:
                val = row.iloc[i]
            except Exception:
                continue
            if val is None: continue
            if isinstance(val, str) and val.strip() in ['', 'nan']: continue
            try:
                dt = pd.to_datetime(val, errors='coerce')
                if not pd.isna(dt):
                    return val
            except Exception:
                pass
            try:
                num = pd.to_numeric(val, errors='coerce')
                if not pd.isna(num):
                    try:
                        dt2 = pd.to_datetime(num, unit='d', origin='1899-12-30', errors='coerce')
                        if not pd.isna(dt2):
                            return val
                    except Exception:
                        pass
            except Exception:
                pass
        return None

    def find_proof_in_row(row):
        for i in range(0, len(row)):
            try:
                val = row.iloc[i]
            except Exception:
                continue
            if val is None: continue
            sval = str(val).strip()
            if sval in ['', 'nan', '0']: continue
            if any(k in sval for k in ['证明', '有电子证明', '纸质证明', '扫描件', '证书']):
                return val
        try:
            joined = ' '.join([str(x).strip() for x in list(row.values) if str(x).strip() not in ['', 'nan']])
            m = re.search(r'([\u4e00-\u9fff\w\s]{0,50}?(证明|证书|扫描件|有电子证明|纸质证明)[\u4e00-\u9fff\w\s]{0,50}?)', joined)
            if m:
                return m.group(1)
        except Exception:
            pass
        return None
    
    for idx, row in df_sheet1.iterrows():
        found_header = False
        for col_idx in [1, 2]: 
            if col_idx < len(row):
                header_cell_val = str(row.iloc[col_idx]).strip()
                if header_cell_val in table_headers:
                    current_table = table_headers[header_cell_val]
                    found_header = True
                    break
        if found_header: continue

        if current_table and row.notna().sum() > 2:
            try:
                name = row.iloc[2]
                if not is_valid_name(name): continue
                
                if current_table == 'B1_B2':
                    if '分/次' in str(row.iloc[6]):
                        clean_type = re.sub(r'\（.*?\）', '', str(row.iloc[6]))
                        detailed_activities.append({'Category': 'B1', 'Name': name, 'Date': row.iloc[4], 'Type': clean_type, 'Status': row.iloc[8], 'Score': row.iloc[10], 'Proof': row.iloc[11]})
                    elif is_valid_name(row.iloc[4]) and is_valid_name(row.iloc[6]):
                        level, rank_str, part_coeff_str = str(row.iloc[4]), str(row.iloc[6]), str(row.iloc[10])
                        base_score = level_to_score.get(level, 0)
                        rank_coeff = rank_to_coeff.get(rank_str.split('/')[0], 0)
                        part_coeff = pd.to_numeric(part_coeff_str, errors='coerce')
                        part_coeff = 0 if pd.isna(part_coeff) else float(part_coeff)
                        calculated_score = base_score * rank_coeff * part_coeff
                        author = coeff_to_author.get(str(part_coeff), '参与/作者')
                        found_date = find_date_in_row(row)
                        found_date = found_date if found_date is not None else row.iloc[4]
                        detailed_activities.append({'Category': 'B2', 'Name': name, 'Date': found_date, 'Level': level, 'Rank': rank_str, 'Author': author, 'Score': calculated_score, 'Proof': row.iloc[11]})
                
                elif current_table == 'C1':
                    pos_val = ''
                    try:
                        if len(row) > 8 and str(row.iloc[8]).strip() not in ['', 'nan']:
                            pos_val = row.iloc[8]
                        else:
                            pos_val = row.iloc[7] if len(row) > 7 else ''
                    except Exception:
                        try:
                            pos_val = row.iloc[7]
                        except Exception:
                            pos_val = ''

                    role_text = ''
                    try:
                        parts = []
                        for ci in (5, 6, 7):
                            if ci < len(row):
                                v = row.iloc[ci]
                                if v is None: continue
                                sv = str(v).strip()
                                if sv in ['', 'nan']: continue
                                parts.append(sv)
                        role_text = ' '.join(parts)
                    except Exception:
                        role_text = ''

                    role_map = [
                        (['部长团'], '部长'),
                        (['书记处', '主席团'], '主席'),
                        (['优秀干事'], '优秀干事'),
                        (['班长', '团支书'], '班长'),
                        (['其他班团委员'], '班委'),
                        (['层长'], '层长')
                    ]
                    mapped_role = ''
                    rt = role_text
                    if rt:
                        for keys, val in role_map:
                            for k in keys:
                                if k in rt:
                                    mapped_role = val
                                    break
                            if mapped_role:
                                break

                    name_with_role = str(name).strip()
                    if mapped_role:
                        name_with_role = f"{name_with_role}{mapped_role}"

                    detailed_activities.append({'Category': 'C1', 'Name': name_with_role, 'Date': row.iloc[4], 'Position': pos_val, 'Score': row.iloc[9], 'Proof': row.iloc[11], 'sheet_row_idx': idx})
                elif current_table == 'C2':
                    award_status, role_str = str(row.iloc[7]), str(row.iloc[5]).split('/')[0]
                    score = 0
                    if '仅参与' in award_status:
                        if '团长' in role_str: score = 5
                        elif '队员' in role_str: score = 4
                    else: score = row.iloc[11]
                    proof_val = row.iloc[10]
                    if (pd.isna(proof_val) or str(proof_val).strip() in ['', 'nan', '0']):
                        pf = find_proof_in_row(row)
                        proof_val = pf if pf is not None else ''
                    detailed_activities.append({'Category': 'C2', 'Name': str(name).strip('"'), 'Date': row.iloc[4], 'Role': role_str, 'Award': award_status, 'Score': score, 'Proof': proof_val})
                elif current_table == 'C3':
                    part_score = row.iloc[5] if len(row) > 5 else row.iloc[8] if len(row) > 8 else 0
                    award_name = ''
                    for ai in range(7, 13):
                        try:
                            if ai < len(row):
                                cand = row.iloc[ai]
                                if cand is None: continue
                                sc = str(cand).strip()
                                if sc in ['', 'nan']: continue
                                if any(k in sc for k in ['奖', '级', '名', '等第', '荣誉', '一等奖', '二等奖']):
                                    award_name = sc
                                    break
                        except Exception:
                            continue
                    proof_val = row.iloc[11] if len(row) > 11 else ''
                    if (pd.isna(proof_val) or str(proof_val).strip() in ['', 'nan', '0']):
                        pf = find_proof_in_row(row)
                        proof_val = pf if pf is not None else ''
                    detailed_activities.append({'Category': 'C3', 'Name': str(name).strip('"'), 'Date': row.iloc[4], 'Team_Status': str(row.iloc[6]).split('/')[0], 'Participation_Score': part_score, 'Award_Score': row.iloc[10] if len(row) > 10 else 0, 'Score': row.iloc[11] if len(row) > 11 else 0, 'Proof': proof_val, 'Award': award_name})
                elif current_table == 'C4':
                    raw_date = row.iloc[4] if len(row) > 4 else None
                    raw_hours = row.iloc[5] if len(row) > 5 else None
                    use_date = raw_date
                    use_hours = raw_hours
                    try:
                        parsed_hours_dt = pd.to_datetime(raw_hours, errors='coerce')
                    except Exception:
                        parsed_hours_dt = pd.NaT
                    if not pd.isna(parsed_hours_dt) and (pd.isna(raw_date) or pd.to_numeric(raw_date, errors='coerce') is pd.NA or pd.isna(pd.to_numeric(raw_date, errors='coerce'))):
                        use_date = raw_hours
                        use_hours = raw_date
                    hours_candidate = None
                    if len(row) > 7 and not pd.isna(row.iloc[7]) and str(row.iloc[7]).strip() not in ['', 'nan']:
                        hours_candidate = row.iloc[7]
                    elif len(row) > 8 and not pd.isna(row.iloc[8]) and str(row.iloc[8]).strip() not in ['', 'nan']:
                        hours_candidate = row.iloc[8]
                    else:
                        hours_candidate = use_hours

                    try:
                        use_hours_num = float(hours_candidate)
                    except Exception:
                        use_hours_num = None

                    score_val = row.iloc[9] if len(row) > 9 else 0
                    try:
                        score_num = float(score_val)
                    except Exception:
                        score_num = 0

                    if use_hours_num is None:
                        use_hours_num = score_num * 2

                    detailed_activities.append({'Category': 'C4', 'Name': name, 'Date': use_date, 'Hours': use_hours_num, 'Score': score_num, 'Proof': row.iloc[11] if len(row) > 11 else ''})
            except (IndexError, KeyError, ValueError): continue
    
    df_activities = pd.DataFrame(detailed_activities).fillna('')
    try:
        uniq_cats = list(df_activities['Category'].unique())
    except Exception:
        uniq_cats = '(无法读取 Category 列)'
    numeric_cols = [col for col in df_activities.columns if 'Score' in col]
    for col in numeric_cols:
        df_activities[col] = pd.to_numeric(df_activities[col], errors='coerce').fillna(0)
    print("学生信息与活动列表解析完成。(已省略详细行级输出)")

    def format_score(score):
        try:
            score = float(score)
        except Exception:
            return '0'
        return str(int(score)) if score == int(score) else f"{score:.2f}"

    def format_date(date_str, precision='day'):
        try:
            if date_str is None:
                return "日期未提供"
            if isinstance(date_str, str) and date_str.strip() == '':
                return "日期未提供"
            if isinstance(date_str, (int, float, np.integer, np.floating)) and not pd.isna(date_str):
                try:
                    dt = pd.to_datetime(date_str, unit='d', origin='1899-12-30')
                except Exception:
                    dt = pd.to_datetime(date_str, errors='coerce')
            else:
                dt = pd.to_datetime(date_str, errors='coerce')
            if pd.isna(dt):
                return "日期未提供"
            if precision == 'day':
                return dt.strftime('%Y年%m月%d日')
            return dt.strftime('%Y年%m月')
        except Exception:
            return "日期未提供"

    def format_and_sum(df, category, format_str, date_precision='day'):
        try:
            cat_series = df['Category'].astype(str).str.strip().str.upper()
            target = str(category).strip().upper()
            cat_df = df[cat_series == target].copy()
        except Exception:
            cat_df = df[df['Category'] == category].copy()
        if cat_df.empty:
            return "", 0
        cat_df['counter'] = range(1, len(cat_df) + 1)
        strings = []
        total_score = 0
        for _, row in cat_df.iterrows():
            row_dict = row.to_dict()
            for key, value in row.items():
                if 'Score' in key:
                    row_dict[key + '_str'] = format_score(value)
            for k, v in list(row_dict.items()):
                try:
                    if isinstance(v, str):
                        s = v.strip()
                        s = re.sub(r'\s{2,}', ' ', s)
                        s = s.replace('统计学期内 ', '统计学期内')
                        s = s.replace(' 参与且完成', '参与且完成')
                        row_dict[k] = s
                except Exception:
                    continue

            def normalize_award(aw_raw):
                try:
                    if aw_raw is None:
                        return ''
                    s = str(aw_raw).strip()
                    if s in ['', 'nan']:
                        return ''
                    s_low = s.replace('，', ',')
                    if '仅参与' in s_low or '无获奖' in s_low:
                        return '仅参与且无获奖'
                    level = None
                    if '省' in s_low or '省部级' in s_low:
                        level = '省部级'
                    elif '校' in s_low:
                        level = '校级'
                    elif '院' in s_low:
                        level = '院级'
                    prize = None
                    if any(k in s_low for k in ['一等奖', '第1', '1名']):
                        prize = '一等奖'
                    elif any(k in s_low for k in ['二等奖', '第2', '2名']):
                        prize = '二等奖'
                    elif any(k in s_low for k in ['三等奖', '第3', '3名']):
                        prize = '三等奖'
                    else:
                        m = re.search(r'第?\s*([1-9])', s_low)
                        if m:
                            n = int(m.group(1))
                            if n == 1:
                                prize = '一等奖'
                            elif n in (2, 3):
                                prize = '二等奖'
                            else:
                                prize = '三等奖'
                    if level and prize:
                        return f"{level}{prize}"
                    if prize:
                        return prize
                    return s.replace(',', '').replace('，', '')
                except Exception:
                    return str(aw_raw)

            proof_val = row_dict.get('Proof', '')
            try:
                pv_s = str(proof_val).strip()
            except Exception:
                pv_s = ''
            proof_keywords = ['证明', '证书', '扫描件', '有电子证明', '纸质证明']
            if category == 'C3':
                if pv_s in ['', 'nan', '0']:
                    row_dict['Proof_str'] = ''
                else:
                    row_dict['Proof_str'] = '有证明'
            else:
                if pv_s in ['', 'nan', '0'] or not any(k in pv_s for k in proof_keywords):
                    row_dict['Proof_str'] = ''
                else:
                    if '有电子证明' in pv_s:
                        row_dict['Proof_str'] = '有证明'
                    else:
                        row_dict['Proof_str'] = pv_s.replace(',', '，')

            row_dict['Date_str'] = format_date(row_dict.get('Date'), precision=date_precision)
            if category == 'B2' and (row_dict['Date_str'] == '日期未提供' or row_dict['Date_str'] == ''):
                values = []
                for v in row_dict.values():
                    if v is None: continue
                    sv = str(v).strip()
                    if sv not in ['', 'nan']:
                        values.append(sv)
                search_text = ' '.join(values)
                # 如果 B2 的 Date_str 缺失，尝试从整行文本中匹配日期（不输出调试信息）
                date_match = None
                m = re.search(r'(\d{4})[\年\-/](\d{1,2})[\月\-/]?(\d{1,2})?', search_text)
                if m:
                    y = m.group(1)
                    mo = m.group(2)
                    d = m.group(3) if m.group(3) else '01'
                    date_match = f"{y}-{mo.zfill(2)}-{str(d).zfill(2)}"
                else:
                    m2 = re.search(r'(\d{4})[\年\-/](\d{1,2})', search_text)
                    if m2:
                        y = m2.group(1); mo = m2.group(2)
                        date_match = f"{y}-{mo.zfill(2)}-01"
                if date_match:
                    row_dict['Date_str'] = format_date(date_match, precision='day')

            if 'Rank' in row_dict:
                row_dict['Rank'] = str(row_dict['Rank']).split('（')[0].split('/')[0]

            if 'Award' in row_dict:
                try:
                    aw = row_dict.get('Award', '')
                    row_dict['Award'] = normalize_award(aw)
                except Exception:
                    pass

            if category == 'C3':
                try:
                    part = float(row_dict.get('Participation_Score', 0) or 0)
                except Exception:
                    part = 0
                if part == 0:
                    part = 3
                try:
                    award = float(row_dict.get('Award_Score', 0) or 0)
                except Exception:
                    award = 0
                calc_score = part + award
                try:
                    existing_score = float(row_dict.get('Score', 0) or 0)
                except Exception:
                    existing_score = 0
                final_score = existing_score if existing_score != 0 else calc_score
                row_dict['Score'] = final_score
                row_dict['Score_str'] = format_score(final_score)
                try:
                    total_score += float(final_score)
                except Exception:
                    pass
            else:
                try:
                    total_score += float(row_dict.get('Score', 0) or 0)
                except Exception:
                    pass

            if 'Hours' in row_dict:
                try:
                    hnum = float(row_dict.get('Hours', 0) or 0)
                    hint = int(round(hnum))
                    row_dict['Hours_str'] = str(hint)
                except Exception:
                    row_dict['Hours_str'] = str(row_dict.get('Hours', '0'))

            if 'Participation_Score_str' not in row_dict:
                try:
                    row_dict['Participation_Score_str'] = format_score(row_dict.get('Participation_Score', 0))
                except Exception:
                    row_dict['Participation_Score_str'] = '0'
            if 'Award_Score_str' not in row_dict:
                try:
                    row_dict['Award_Score_str'] = format_score(row_dict.get('Award_Score', 0))
                except Exception:
                    row_dict['Award_Score_str'] = '0'

            out = format_str.format(**row_dict)
            out = out.replace(',', '，')
            out = re.sub(r'，{2,}', '，', out)
            out = re.sub(r'，\s*，', '，', out)
            out = re.sub(r'，\s*[-+]?[0-9]*\.?[0-9]+(?:[eE][-+]?[0-9]+)?\s*(?=，)', '，', out)
            out = re.sub(r'，\s*[-+]?[0-9]*\.?[0-9]+(?:[eE][-+]?[0-9]+)?\s*$', '', out)
            out = re.sub(r'(?<=奖)\s*[-+]?[0-9]*\.?[0-9]+(?:[eE][-+]?[0-9]+)?', '', out)
            out = re.sub(r'，\s*$', '', out)
            out = out.strip()
            strings.append(f"{row_dict['counter']}、{out}")

        return "\n".join(strings), total_score

    summaries, totals = {}, {}
    summaries['B1'], totals['B1'] = format_and_sum(df_activities, 'B1', "{Name}，{Date_str}，{Type}，{Status}，{Proof_str}，{Score_str}分")
    summaries['B2'], totals['B2'] = format_and_sum(df_activities, 'B2', "{Name}，{Date_str}，{Level}，{Rank}，{Author}，{Proof_str}，{Score_str}分")
    summaries['C1'], totals['C1'] = format_and_sum(df_activities, 'C1', "{Name}，{Position}，{Date_str}，{Proof_str}，{Score_str}分", date_precision='month')
    summaries['C2'], totals['C2'] = format_and_sum(df_activities, 'C2', "{Name}实践项目，{Date_str}，{Role}，{Award}，{Proof_str}，{Score_str}分", date_precision='month')
    summaries['C3'], totals['C3'] = format_and_sum(df_activities, 'C3', "{Name}，{Date_str}，{Team_Status}，{Award}，{Proof_str}，参与分{Participation_Score_str}分，获奖分{Award_Score_str}分，单项总分{Score_str}分", date_precision='month')
    summaries['C4'], totals['C4'] = format_and_sum(df_activities, 'C4', "{Name}，{Date_str}，{Hours_str}小时，{Proof_str}，{Score_str}分", date_precision='month')
    print("各项总分计算与文本格式化完成。")

    b1_capped = min(totals.get('B1', 0), 40)
    b2_capped = min(totals.get('B2', 0), 100)
    c1_capped = min(totals.get('C1', 0), 40)
    c2_capped = min(totals.get('C2', 0), 20)
    c3_capped = min(totals.get('C3', 0), 30)
    c4_capped = min(totals.get('C4', 0), 10)
    b_total_capped = min(totals.get('B1', 0) + totals.get('B2', 0), 100)
    c_total_capped = min(c1_capped + c2_capped + c3_capped + c4_capped, 100)

    new_row_df = pd.DataFrame(columns=df_template.columns)
    new_row_df.loc[0] = [None] * len(df_template.columns)

    def find_template_col(columns, keywords=None, prefer_index=None):
        def norm(s):
            return re.sub(r'\s+', '', str(s)).lower() if s is not None else ''

        cols = list(columns)
        if prefer_index is not None and 0 <= prefer_index < len(cols):
            return cols[prefer_index]

        if not keywords:
            return None

        for kw in keywords:
            for c in cols:
                try:
                    if str(c).strip() == str(kw).strip():
                        return c
                except Exception:
                    continue

        norm_cols = {norm(c): c for c in cols}
        for kw in keywords:
            nkw = norm(kw)
            if nkw in norm_cols:
                return norm_cols[nkw]
            for k, orig in norm_cols.items():
                if nkw and (nkw in k or k in nkw):
                    return orig
        return None

    def set_new_col(keywords, value, prefer_index=None):
        col = find_template_col(df_template.columns, keywords=keywords, prefer_index=prefer_index)
        if col is not None:
            new_row_df.at[0, col] = value
        else:
            print(f"[WARN] 未找到模板列匹配关键词: {keywords}")

    set_new_col(['序号'], 1, prefer_index=0)
    set_new_col(['统计学期', '统计 学期'], '2024-2025（2）')
    set_new_col(['姓名'], student_info['姓名'])
    set_new_col(['学号（请填写正确学号）', '学号'], student_info['学号'])
    set_new_col(['书院年级', '书院年级  '], student_info['年级'])
    set_new_col(['行政班级', '行政 班级'], student_info['班级'])
    set_new_col(['辅导员'], '')
    set_new_col(['专业'], student_info['专业'])

    duty_val = ''
    try:
        c1_rows = [r for r in detailed_activities if r.get('Category') == 'C1' and r.get('sheet_row_idx') is not None]
        if c1_rows:
            sheet_idx = c1_rows[0].get('sheet_row_idx')
            try:
                if df_sheet1.shape[1] > 8 and 0 <= sheet_idx < df_sheet1.shape[0]:
                    v = df_sheet1.iat[sheet_idx, 8]
                    if v is not None and str(v).strip() not in ['', 'nan']:
                        duty_val = v
            except Exception:
                duty_val = ''
    except Exception:
        duty_val = ''
    if duty_val in ['', None]:
        try:
            name_to_find = student_info.get('姓名')
            found = False
            for ridx, rrow in df_sheet1.iterrows():
                try:
                    if str(rrow.iloc[2]).strip() == str(name_to_find).strip():
                        if df_sheet1.shape[1] > 8:
                            v2 = rrow.iloc[8]
                            if v2 is not None and str(v2).strip() not in ['', 'nan']:
                                duty_val = v2
                                found = True
                                break
                except Exception:
                    continue
            if not found:
                if df_sheet1.shape[1] > 8:
                    for r in range(min(8, df_sheet1.shape[0])):
                        try:
                            v3 = df_sheet1.iat[r, 8]
                        except Exception:
                            v3 = None
                        if v3 is None: continue
                        if str(v3).strip() in ['', 'nan']: continue
                        duty_val = v3
                        break
        except Exception:
            pass
    try:
        duty_str = '' if pd.isna(duty_val) else str(duty_val).strip()
    except Exception:
        duty_str = str(duty_val).strip() if duty_val is not None else ''

    duty_col = find_template_col(df_template.columns, keywords=['职务', '正职', '副职', '职称'])
    if duty_col:
        new_row_df.at[0, duty_col] = duty_str
    else:
        try:
            if len(df_template.columns) > 13:
                new_row_df.at[0, df_template.columns[13]] = duty_str
        except Exception:
            pass

    set_new_col(['比赛详情', '活动名称、开始时间'], summaries.get('B1'))
    set_new_col(['B1总分', 'B1总分(≤40)'], b1_capped)
    set_new_col(['赛事名称', '比赛详情（赛事名称'] , summaries.get('B2'))
    set_new_col(['B2总分', 'B2总分(≤100)'], b2_capped)
    set_new_col([str(df_template.columns[12])], b_total_capped, prefer_index=12)

    set_new_col(['社会实践详情', '组织名称、职务'], summaries.get('C1'))
    set_new_col(['C1总分', 'C1总分(≤40)'], c1_capped)
    set_new_col(['社会实践详情2', '实践名称、开始时间'], summaries.get('C2'))
    set_new_col(['C2总分', 'C2总分(≤20)'], c2_capped)
    set_new_col(['文体活动详情', '活动名称、活动时间'], summaries.get('C3'))
    set_new_col(['C3总分', 'C3总分(≤30)'], c3_capped)
    set_new_col(['志愿服务详情', '志愿服务活动名称'], summaries.get('C4'))
    set_new_col(['C4总分', 'C4总分(≤10)'], c4_capped)
    set_new_col([str(df_template.columns[21])], c_total_capped, prefer_index=21)
    
    df_final = pd.concat([df_template.iloc[:1], new_row_df, df_template.iloc[1:]]).reset_index(drop=True)

    # (已移除调试列映射输出)

    actual_output = None

    excel_template_file = template_xlsx_file
    try:
        wb = load_workbook(excel_template_file)
        ws = wb.active
        header_row = 3
        write_row = 5
        col_map = {}
        for col in range(1, ws.max_column + 1):
            h3 = None
            h2 = None
            try:
                h3 = ws.cell(row=header_row, column=col).value
            except Exception:
                h3 = None
            try:
                h2 = ws.cell(row=header_row - 1, column=col).value
            except Exception:
                h2 = None
            chosen = h3 if (h3 is not None and str(h3).strip() != '') else h2
            if chosen is None:
                continue
            hstr = str(chosen).strip()
            if hstr == '':
                continue
            col_map[hstr] = col
    # 已识别模板列映射，准备写入

        def norm(s):
            if s is None:
                return ''
            return re.sub(r'\s+', '', str(s)).strip()

        for i, cname in enumerate(df_template.columns):
            col_idx = i + 1 if i + 1 <= ws.max_column else None
            if col_idx is None:
                cstr = str(cname)
                nc = norm(cstr)
                for header_name, idx in col_map.items():
                    if norm(header_name) == nc:
                        col_idx = idx
                        break
            if col_idx is None:
                print(f"[WARN] 无法确定写回 Excel 的列索引: '{cname}' (模板列数={ws.max_column}, idx={i})")
                continue
            val = new_row_df.iloc[0].get(cname, '')
            try:
                if pd.isna(val):
                    write_val = ''
                elif isinstance(val, (np.integer,)):
                    write_val = int(val)
                elif isinstance(val, (np.floating,)):
                    write_val = int(val) if float(val).is_integer() else float(val)
                else:
                    write_val = val
            except Exception:
                write_val = val
            ws.cell(row=write_row, column=col_idx, value=write_val)

        try:
            wb.save(excel_template_file)
            excel_output = excel_template_file
        except PermissionError:
            import time
            ts_xlsx = f"综测成绩汇总表_最终生成版_{int(time.time())}.xlsx"
            wb.save(ts_xlsx)
            excel_output = ts_xlsx
        print(f"已将结果写入 Excel 模板：'{excel_output}' (第{write_row}行)")
    except FileNotFoundError:
        print(f"Excel 模板文件未找到：{excel_template_file}，已跳过写入 xlsx 的步骤。")
    except Exception as e:
        print(f"写入 Excel 模板时发生错误：{e}")

    print("-" * 50)
    if actual_output:
        print(f"成功！已生成最终文件：'{actual_output}'")
    else:
        print("已跳过生成 CSV 输出（按用户要求）；仅写回 Excel 模板的第5行。如需 CSV，请告知。")
    print(f"B1总分: {totals.get('B1', 0)} -> 上限后得分: {b1_capped}")
    print(f"B2计算总分: {totals.get('B2', 0):.2f} -> 上限后得分: {b2_capped}")
    print(f"B项最终得分 (上限100): {b_total_capped}")
    print(f"C项最终得分 (上限100): {c_total_capped}")
    print("-" * 50)


if __name__ == '__main__':
    main()
