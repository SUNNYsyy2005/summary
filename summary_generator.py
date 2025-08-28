import os
import re
import sys
import pandas as pd
import numpy as np
from openpyxl import load_workbook

# 尝试将标准输出设置为 UTF-8，减少 Windows 控制台中文乱码问题
try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    try:
        import importlib
        importlib.reload(sys)
    except Exception:
        pass

def generate_final_summary_ultimate_v5():
    """
    本函数根据用户所有详细反馈进行最终修正，旨在全自动处理综测数据。
    它将智能地从单个Excel文件中分别读取Sheet1和Sheet2，以确保所有计算和格式的精确无误。
    此版本彻底修复了所有已知的列内容合并、格式错误和分数计算问题。
    """
    # --- 文件名定义（智能识别） ---
    def find_file_for(table_number):
        """在当前工作目录中查找最可能对应表1/表2的 xlsx 文件名。
        支持类似“人名+年级表1...、表2...”的变体；若找到多个候选，使用简单启发式优先级选择。
        返回匹配到的文件名或 None。"""
        try:
            # 忽略 Excel 自动生成的临时文件（以 '~$' 开头）和非 xlsx 文件
            cwd_files = [f for f in os.listdir('.') if os.path.isfile(f) and f.lower().endswith('.xlsx') and not f.startswith('~$')]
        except Exception:
            cwd_files = []

        # 目标关键词集合（宽松匹配）
        if table_number == 1:
            keywords = ['表1', '表一', '表 1']
        else:
            keywords = ['表2', '表二', '表 2']

        candidates = [f for f in cwd_files if any(k in f for k in keywords)]

        # 优先匹配包含业务关键词的文件名
        priority_keywords = ['综合', '测评', '综测', '汇总', '个人及班级', '个人及班级综测']
        for pk in priority_keywords:
            for f in candidates:
                if pk in f:
                    return f

        # 如果只有一个候选则返回
        if len(candidates) == 1:
            return candidates[0]

        # 若有多个候选，优先包含年份字符串的文件
        for f in candidates:
            if re.search(r'20\d{2}', f):
                return f

        # 如果没有候选，尝试更宽松的正则匹配（例如包含“表1”或“表2”的变体）
        for f in cwd_files:
            if re.search(r'表\s*%d' % table_number, f):
                return f

        # 回退到已知的硬编码文件名（兼容旧版本）
        fallbacks = {
            1: '张三+2023级表1：北京理工大学睿信书院综合测评表（2025版）.xlsx',
            2: '张三+2023级表2：北京理工大学睿信书院个人及班级综测成绩汇总版.xlsx'
        }
        fb = fallbacks.get(table_number)
        if fb and os.path.exists(fb):
            return fb
        # 找不到则返回 None
        return None

    source_excel_file = find_file_for(1) or '宋宇阳+2023级表1：北京理工大学睿信书院综合测评表（2025版）.xlsx'
    template_xlsx_file = find_file_for(2) or '宋宇阳+2023级表2：北京理工大学睿信书院个人及班级综测成绩汇总版.xlsx'
    output_filename = '综测成绩汇总表_最终生成版.csv'

    print(f"自动识别到源文件: {source_excel_file}")
    print(f"自动识别到模板文件: {template_xlsx_file}")

    print(f"开始处理，正在读取主文件: {source_excel_file}...")
    # 先读取模板文件并打印列名（提前输出，便于调试模板规则）
    try:
        df_template = pd.read_excel(template_xlsx_file, header=2)
    except Exception as e:
        print(f"致命错误：读取模板文件 '{template_xlsx_file}' 时出错: {e}")
        return

    # --- 步骤 1: 从单个Excel文件的不同Sheet加载数据和规则 ---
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
    
    # --- 步骤 2: 解析学生信息和各项活动 ---
    info_row = df_sheet1.iloc[2]
    student_info = {'年级': info_row[2], '班级': info_row[4], '专业': info_row[7], '姓名': info_row[10], '学号': info_row[13]}

    detailed_activities = []
    current_table = None
    # 使用更精确的表头来识别表格
    table_headers = {
        '实践创新赛事名称': 'B1_B2', 
        '所在学生组织(或班号)': 'C1', 
        '实践名称\n（每项参与基础分5分）': 'C2', 
        '活动名称': 'C3', 
        '志愿服务活动名称': 'C4'
    }

    def is_valid_name(value):
        s_value = str(value).strip()
        return s_value not in ['', 'nan'] and '名称' not in s_value and '组织' not in s_value
    
    coeff_to_author = {'1.0': '第一作者', '0.8': '第二/三作者', '0.5': '其他作者'}
    
    def find_date_in_row(row):
        """尝试在一行中查找第一个可以被解析为日期的单元格值，返回原始值或 None。"""
        candidate_idxs = list(range(3, min(len(row), 12)))  # 检查第3列到第11列的可能字段
        for i in candidate_idxs:
            try:
                val = row.iloc[i]
            except Exception:
                continue
            if val is None: continue
            # 空白或 'nan'
            if isinstance(val, str) and val.strip() in ['', 'nan']: continue
            # 尝试直接解析为日期
            try:
                dt = pd.to_datetime(val, errors='coerce')
                if not pd.isna(dt):
                    return val
            except Exception:
                pass
            # 如果是数字形式的日期序列号，也尝试解析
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
        """在一行中回退查找包含证明相关词的单元格或片段，返回第一个匹配的原始单元格值或 None。"""
        # 先逐列检查完整单元格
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
        # 若未逐列命中，尝试把整行拼成文本再查找包含证明的短语并返回该短语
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
        # 遍历所有可能的表头单元格 (B列和C列)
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
                        clean_type = re.sub(r'（.*?）', '', str(row.iloc[6]))
                        detailed_activities.append({'Category': 'B1', 'Name': name, 'Date': row.iloc[4], 'Type': clean_type, 'Status': row.iloc[8], 'Score': row.iloc[10], 'Proof': row.iloc[11]})
                    elif is_valid_name(row.iloc[4]) and is_valid_name(row.iloc[6]):
                        level, rank_str, part_coeff_str = str(row.iloc[4]), str(row.iloc[6]), str(row.iloc[10])
                        base_score = level_to_score.get(level, 0)
                        rank_coeff = rank_to_coeff.get(rank_str.split('/')[0], 0)
                        part_coeff = pd.to_numeric(part_coeff_str, errors='coerce')
                        part_coeff = 0 if pd.isna(part_coeff) else float(part_coeff)
                        calculated_score = base_score * rank_coeff * part_coeff
                        author = coeff_to_author.get(str(part_coeff), '参与作者')
                        # ensure B2 includes a sensible Date: 在整行中找第一个可解析的日期
                        found_date = find_date_in_row(row)
                        found_date = found_date if found_date is not None else row.iloc[4]
                        detailed_activities.append({'Category': 'B2', 'Name': name, 'Date': found_date, 'Level': level, 'Rank': rank_str, 'Author': author, 'Score': calculated_score, 'Proof': row.iloc[11]})
                
                elif current_table == 'C1':
                    # Position (职务) 优先取 I 列（index 8），若为空再取 H 列（index 7）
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

                    # 从 F/G/H (index 5/6/7) 的合并单元格中提取具体职务关键词并映射为规范职务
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

                    # 关键词映射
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

                    # 将职务直接追加到组织名称后，不使用额外逗号（满足用户要求）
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
                    # Participation score prefers F列 (index 5); fallback to existing column if needed
                    part_score = row.iloc[5] if len(row) > 5 else row.iloc[8] if len(row) > 8 else 0
                    # 尝试从行内常见列位置提取获奖名称（若存在）
                    award_name = ''
                    for ai in range(7, 13):
                        try:
                            if ai < len(row):
                                cand = row.iloc[ai]
                                if cand is None: continue
                                sc = str(cand).strip()
                                if sc in ['', 'nan']: continue
                                # 简单规则：包含“奖/级/名/等级/荣誉/一等奖/二等奖”等关键词即认为是获奖名称
                                if any(k in sc for k in ['奖', '级', '名', '等', '荣誉', '一等奖', '二等奖']):
                                    award_name = sc
                                    break
                        except Exception:
                            continue
                    # L 列为第12列，index=11，优先读取 L 列作为证明字段
                    proof_val = row.iloc[11] if len(row) > 11 else ''
                    if (pd.isna(proof_val) or str(proof_val).strip() in ['', 'nan', '0']):
                        pf = find_proof_in_row(row)
                        proof_val = pf if pf is not None else ''
                    detailed_activities.append({'Category': 'C3', 'Name': str(name).strip('"'), 'Date': row.iloc[4], 'Team_Status': str(row.iloc[6]).split('/')[0], 'Participation_Score': part_score, 'Award_Score': row.iloc[10] if len(row) > 10 else 0, 'Score': row.iloc[11] if len(row) > 11 else 0, 'Proof': proof_val, 'Award': award_name})
                elif current_table == 'C4':
                    # C4: smart-detect Date vs Hours because some sheets put them in different columns
                    raw_date = row.iloc[4] if len(row) > 4 else None
                    raw_hours = row.iloc[5] if len(row) > 5 else None
                    # if raw_hours looks like a datetime and raw_date looks numeric, swap them
                    use_date = raw_date
                    use_hours = raw_hours
                    try:
                        # treat as date if pandas can parse it and it's not numeric-like
                        parsed_hours_dt = pd.to_datetime(raw_hours, errors='coerce')
                    except Exception:
                        parsed_hours_dt = pd.NaT
                    # if parsed_hours_dt is a valid Timestamp and raw_date is numeric-like or empty, swap
                    if not pd.isna(parsed_hours_dt) and (pd.isna(raw_date) or pd.to_numeric(raw_date, errors='coerce') is pd.NA or pd.isna(pd.to_numeric(raw_date, errors='coerce'))):
                        use_date = raw_hours
                        use_hours = raw_date
                    # 优先从 H/I 列(index 7/8) 获取小时（有些表格把小时放在合并单元格里）
                    hours_candidate = None
                    if len(row) > 7 and not pd.isna(row.iloc[7]) and str(row.iloc[7]).strip() not in ['', 'nan']:
                        hours_candidate = row.iloc[7]
                    elif len(row) > 8 and not pd.isna(row.iloc[8]) and str(row.iloc[8]).strip() not in ['', 'nan']:
                        hours_candidate = row.iloc[8]
                    else:
                        hours_candidate = use_hours

                    # normalize hours to numeric if possible,否则后面会用 score*2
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
                        # 如果无法直接获得小时，则根据得分*2推断小时
                        use_hours_num = score_num * 2

                    detailed_activities.append({'Category': 'C4', 'Name': name, 'Date': use_date, 'Hours': use_hours_num, 'Score': score_num, 'Proof': row.iloc[11] if len(row) > 11 else ''})
            except (IndexError, KeyError, ValueError): continue
    
    df_activities = pd.DataFrame(detailed_activities).fillna('')
    # 计算 Category 唯一值（不打印，保留以备后续使用）
    try:
        uniq_cats = list(df_activities['Category'].unique())
    except Exception:
        uniq_cats = '(无法读取 Category 列)'
    numeric_cols = [col for col in df_activities.columns if 'Score' in col]
    for col in numeric_cols:
        df_activities[col] = pd.to_numeric(df_activities[col], errors='coerce').fillna(0)
    print("学生信息与活动列表解析完成。(已省略详细行级输出)")

    # --- 步骤 3: 格式化所有数据 ---
    def format_score(score):
        try:
            score = float(score)
        except Exception:
            return '0'
        return str(int(score)) if score == int(score) else f"{score:.2f}"

    def format_date(date_str, precision='day'):
        # 兼容各种类型输入：datetime、字符串、以及Excel序列号(数字)
        try:
            if date_str is None:
                return "日期未提供"
            # 如果是空字符串或只含空白
            if isinstance(date_str, str) and date_str.strip() == '':
                return "日期未提供"
            # 处理 Excel 序列号（数字）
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
        # 防御性匹配：统一字符串化并去除空白后匹配，避免隐性空白或大小写导致匹配失败
        try:
            cat_series = df['Category'].astype(str).str.strip().str.upper()
            target = str(category).strip().upper()
            cat_df = df[cat_series == target].copy()
        except Exception:
            # 退回到最简单的比较
            cat_df = df[df['Category'] == category].copy()
        if cat_df.empty:
            # 打印诊断信息：前20条原始 Category 值和前5行数据预览
            try:
                raw_vals = list(df['Category'].astype(str).head(20))
            except Exception:
                raw_vals = '(无法读取 Category 原始值)'
            print(f"[FORMAT_DEBUG] 匹配类别 '{category}' 结果为空。样本 Category 值（前20）: {raw_vals}")
            try:
                print("[FORMAT_DEBUG] 活动表前5行预览:")
                print(df.head(5).to_string())
            except Exception:
                pass
            return "", 0
        cat_df['counter'] = range(1, len(cat_df) + 1)
        strings = []
        total_score = 0
        for _, row in cat_df.iterrows():
            row_dict = row.to_dict()
            # 格式化所有包含Score的列为可读字符串
            for key, value in row.items():
                if 'Score' in key:
                    row_dict[key + '_str'] = format_score(value)
            # 规范化字符串字段：去除多余空白并清理中文中不必要的空格
            for k, v in list(row_dict.items()):
                try:
                    if isinstance(v, str):
                        s = v.strip()
                        # 合并多个空格
                        s = re.sub(r'\s{2,}', ' ', s)
                        # 特殊替换：去掉中文短语内部多余空格（例如 '统计学期内 参与且完成' -> '统计学期内参与且完成'）
                        s = s.replace('统计学期内 ', '统计学期内')
                        s = s.replace(' 参与且完成', '参与且完成')
                        row_dict[k] = s
                except Exception:
                    continue

            # 定义并使用奖项规范化函数：把原始长描述映射为统一短语，如 '省部级一等奖'/'校级二等奖'/'院级三等奖' 或 '仅参与无获奖'
            def normalize_award(aw_raw):
                try:
                    if aw_raw is None:
                        return ''
                    s = str(aw_raw).strip()
                    if s in ['', 'nan']:
                        return ''
                    s_low = s.replace('，', ',')
                    # 仅参与情况
                    if '仅参与' in s_low or '无获奖' in s_low:
                        return '仅参与无获奖'
                    # 识别层级：省/校/院
                    level = None
                    if '省' in s_low or '省部级' in s_low:
                        level = '省部级'
                    elif '校' in s_low:
                        level = '校级'
                    elif '院' in s_low:
                        level = '院级'
                    # 识别名次/等级
                    prize = None
                    # 第一类关键词
                    if any(k in s_low for k in ['一等奖', '第1', '第1名', '1名', '第1名']):
                        prize = '一等奖'
                    elif any(k in s_low for k in ['二等奖', '第2', '第2名', '第2、3名', '2、3']):
                        prize = '二等奖'
                    elif any(k in s_low for k in ['三等奖', '第3', '第3名', '第4', '第4名', '第4名及以后', '第4名及以']):
                        prize = '三等奖'
                    else:
                        # 退而求其次：根据数字推断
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
                    # 如果只识别到了奖项词但找不到层级，尝试直接返回奖项
                    if prize:
                        return prize
                    # 默认返回原始但去掉逗号
                    return s.replace(',', '').replace('，', '')
                except Exception:
                    return str(aw_raw)

            # 规范证明字段：
            # - 对于 C3，用户指定证明通常位于 L 列（已在解析阶段读取到 'Proof'），
            #   因此只要该字段非空就视为存在证明并显示为 '有证明'（避免漏报）。
            # - 对于其它类别，仍然使用关键词检测以避免把数字/分数误判为证明。
            proof_val = row_dict.get('Proof', '')
            try:
                pv_s = str(proof_val).strip()
            except Exception:
                pv_s = ''
            proof_keywords = ['证明', '证书', '扫描件', '有电子证明', '纸质证明']
            if category == 'C3':
                # C3 优先：只要 L 列有内容（非空、非'0'），就视为有证明
                if pv_s in ['', 'nan', '0']:
                    row_dict['Proof_str'] = ''
                else:
                    row_dict['Proof_str'] = '有证明'
            else:
                # 其他类别仍需关键词匹配来判定
                if pv_s in ['', 'nan', '0'] or not any(k in pv_s for k in proof_keywords):
                    row_dict['Proof_str'] = ''
                else:
                    # 若包含'有电子证明'则统一为'有证明'，否则保留原文（逗号替换为中文逗号）
                    if '有电子证明' in pv_s:
                        row_dict['Proof_str'] = '有证明'
                    else:
                        row_dict['Proof_str'] = pv_s.replace(',', '，')

            row_dict['Date_str'] = format_date(row_dict.get('Date'), precision=date_precision)
            # 当B2缺失日期时，尝试从其他字段回退解析日期（支持 YYYY-MM-DD, YYYY/MM/DD, YYYY年MM月DD日, YYYY-MM）
            if category == 'B2' and (row_dict['Date_str'] == '日期未提供' or row_dict['Date_str'] == ''):
                # 尝试在整行文本中搜索可能的日期信息，扩大回退字段范围
                values = []
                for v in row_dict.values():
                    if v is None: continue
                    sv = str(v).strip()
                    if sv not in ['', 'nan']:
                        values.append(sv)
                search_text = ' '.join(values)
                # 调试输出：当 B2 的 Date_str 仍为 '日期未提供' 时，打印原始 Date 与行内容片段
                try:
                    if row_dict.get('Date_str') == '日期未提供':
                        raw = row_dict.get('Date')
                        print(f"[DEBUG_B2_DATE_MISS] 原始Date={raw!r} (type={type(raw).__name__}); 搜索文本（前200）={search_text[:200]}")
                except Exception:
                    print(f"[DEBUG_B2_DATE_MISS] 原始Date打印失败; 搜索文本（前200）={search_text[:200]}")
                date_match = None
                m = re.search(r'(\d{4})[年\-/](\d{1,2})[月\-/]?(\d{1,2})?', search_text)
                if m:
                    y = m.group(1)
                    mo = m.group(2)
                    d = m.group(3) if m.group(3) else '01'
                    date_match = f"{y}-{mo.zfill(2)}-{str(d).zfill(2)}"
                else:
                    m2 = re.search(r'(\d{4})[年\-/](\d{1,2})', search_text)
                    if m2:
                        y = m2.group(1); mo = m2.group(2)
                        date_match = f"{y}-{mo.zfill(2)}-01"
                if date_match:
                    row_dict['Date_str'] = format_date(date_match, precision='day')

            if 'Rank' in row_dict:
                row_dict['Rank'] = str(row_dict['Rank']).split('（')[0].split('/')[0]

            # 清理 Award 字段内的逗号（例如 '仅参与，无获奖' -> '仅参与无获奖'）以避免输出中出现多余的逗号
            if 'Award' in row_dict:
                try:
                    aw = row_dict.get('Award', '')
                    row_dict['Award'] = normalize_award(aw)
                except Exception:
                    pass

            # 对于 C3：如果 Score 缺失或为0，则尝试用 Participation_Score + Award_Score 计算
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

            # 格式化 Hours 为整数字符串（供 C4 输出使用）
            if 'Hours' in row_dict:
                try:
                    hnum = float(row_dict.get('Hours', 0) or 0)
                    hint = int(round(hnum))
                    row_dict['Hours_str'] = str(hint)
                except Exception:
                    row_dict['Hours_str'] = str(row_dict.get('Hours', '0'))

            # 确保参与/获奖字符串也存在（避免 format 报错）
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

            # 清理格式化输出，移除空字段导致的多余逗号和空格，并删除不应该出现在中间或后缀的孤立数字
            out = format_str.format(**row_dict)
            # 先把 ASCII 逗号统一为中文逗号，减少后续多样性问题
            out = out.replace(',', '，')
            # 合并连续逗号
            out = re.sub(r'，{2,}', '，', out)
            out = re.sub(r'，\s*，', '，', out)
            # 删除中间位于两个逗号或逗号与文本之间的孤立数字（例如 '，7.800000000000001，' 或 '，7.800000000000001，'）
            out = re.sub(r'，\s*[-+]?[0-9]*\.?[0-9]+(?:[eE][-+]?[0-9]+)?\s*(?=，)', '，', out)
            # 删除逗号后接孤立数字并位于结尾的情况
            out = re.sub(r'，\s*[-+]?[0-9]*\.?[0-9]+(?:[eE][-+]?[0-9]+)?\s*$', '', out)
            # 如果数字直接跟在奖项后面（无额外逗号隔开），也尝试删除（例如 '院级三等奖7.8' -> '院级三等奖'）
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
    # 把证明放在参与/获奖分之前，便于阅读
    # 把获奖信息插入到 C3 的输出，并在输出前统一规范字符串空白（在 format_and_sum 中处理）
    summaries['C3'], totals['C3'] = format_and_sum(df_activities, 'C3', "{Name}，{Date_str}，{Team_Status}，{Award}，{Proof_str}，参与分{Participation_Score_str}分，获奖分{Award_Score_str}分，单项总分{Score_str}分", date_precision='month')
    # 使用 Hours_str 保证小时为整数显示
    summaries['C4'], totals['C4'] = format_and_sum(df_activities, 'C4', "{Name}，{Date_str}，{Hours_str}小时，{Proof_str}，{Score_str}分", date_precision='month')
    print("各项总分计算与文本格式化完成。")

    # --- 日志输出 2: 打印最终汇总内容 ---
    print("\n" + "="*28 + " 各项格式化汇总内容 " + "="*28)
    for key, value in summaries.items():
        print(f"--- {key} 汇总内容 ---\n{value}\n")
    print("="*75 + "\n")

    # --- 步骤 4: 写入最终的汇总文件 ---
    # df_template 已在脚本开头预先读取并打印列名

    # 应用各项得分上限
    b1_capped = min(totals.get('B1', 0), 40)
    b2_capped = min(totals.get('B2', 0), 100)
    c1_capped = min(totals.get('C1', 0), 40)
    c2_capped = min(totals.get('C2', 0), 20)
    c3_capped = min(totals.get('C3', 0), 30)
    c4_capped = min(totals.get('C4', 0), 10)
    b_total_capped = min(totals.get('B1', 0) + totals.get('B2', 0), 100)
    c_total_capped = min(c1_capped + c2_capped + c3_capped + c4_capped, 100)

    # 最终修正BUG：创建一个新的DataFrame来保证列的正确对齐
    new_row_df = pd.DataFrame(columns=df_template.columns)
    new_row_df.loc[0] = [None] * len(df_template.columns)  # 创建一个空行

    # 通用列查找函数：优先按索引匹配，其次按关键词（去空白）匹配列名
    def find_template_col(columns, keywords=None, prefer_index=None):
        def norm(s):
            return re.sub(r'\s+', '', str(s)).lower() if s is not None else ''

        cols = list(columns)
        if prefer_index is not None and 0 <= prefer_index < len(cols):
            return cols[prefer_index]

        if not keywords:
            return None

        # 尝试精确匹配任何一个关键词
        for kw in keywords:
            for c in cols:
                try:
                    if str(c).strip() == str(kw).strip():
                        return c
                except Exception:
                    continue

        # 归一化匹配：去掉所有空白后比较
        norm_cols = {norm(c): c for c in cols}
        for kw in keywords:
            nkw = norm(kw)
            # 完全相等
            if nkw in norm_cols:
                return norm_cols[nkw]
            # 子串匹配
            for k, orig in norm_cols.items():
                if nkw and (nkw in k or k in nkw):
                    return orig
        return None

    def set_new_col(keywords, value, prefer_index=None):
        col = find_template_col(df_template.columns, keywords=keywords, prefer_index=prefer_index)
        if col is not None:
            new_row_df.at[0, col] = value
        else:
            # 如果找不到对应列，静默跳过（避免抛错），但保留日志以便后续排查
            print(f"[WARN] 未找到模板列匹配关键词: {keywords}")

    set_new_col(['序号'], 1, prefer_index=0)
    set_new_col(['统计学期', '统计 学期'], '2024-2025（2）')
    set_new_col(['姓名'], student_info['姓名'])
    set_new_col(['学号（请填写正确学号）', '学号'], student_info['学号'])
    # 书院年级可能在模板中包含额外空格/换行，使用关键词 '书院年级'
    set_new_col(['书院年级', '书院年级  '], student_info['年级'])
    set_new_col(['行政班级', '行政 班级'], student_info['班级'])
    set_new_col(['辅导员'], '')
    set_new_col(['专业'], student_info['专业'])

    # 从与 C1 对应的原始 sheet 行的 I 列提取职务（优先）
    duty_val = ''
    try:
        # 查找 df_activities / detailed_activities 中的第一个 C1 条目的 sheet_row_idx
        c1_rows = [r for r in detailed_activities if r.get('Category') == 'C1' and r.get('sheet_row_idx') is not None]
        if c1_rows:
            sheet_idx = c1_rows[0].get('sheet_row_idx')
            # 从 df_sheet1 对应行读取 I 列（index 8）
            try:
                if df_sheet1.shape[1] > 8 and 0 <= sheet_idx < df_sheet1.shape[0]:
                    v = df_sheet1.iat[sheet_idx, 8]
                    if v is not None and str(v).strip() not in ['', 'nan']:
                        duty_val = v
            except Exception:
                duty_val = ''
    except Exception:
        duty_val = ''
    # 回退策略：如果仍未找到，则按姓名在表中查找对应行的 I 列或按前几行回退
    if duty_val in ['', None]:
        try:
            # 优先按姓名匹配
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
                # 最后回退到前几行查找第一个非空的 I 列值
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

    # 优先匹配包含职务相关关键词的模板列
    duty_col = find_template_col(df_template.columns, keywords=['职务', '正职', '副职', '职称'])
    if duty_col:
        new_row_df.at[0, duty_col] = duty_str
    else:
        # 回退写入 N 列（pandas 列索引13 -> Excel 列N）如果存在
        try:
            if len(df_template.columns) > 13:
                new_row_df.at[0, df_template.columns[13]] = duty_str
        except Exception:
            pass

    # 细节文本列：使用包含关键词的匹配
    set_new_col(['比赛详情', '活动名称、时间、竞赛类型'], summaries.get('B1'))
    set_new_col(['B1总分', 'B1总分(≤40)', 'B1总分\n(≤40)'], b1_capped)
    set_new_col(['赛事名称', '比赛详情（赛事名称'], summaries.get('B2'))
    set_new_col(['B2总分', 'B2总分(≤100)', 'B2总分\n(≤100)'], b2_capped)
    # B项总分（M列）优先按索引12，如果模板结构改变会退回关键词匹配
    set_new_col([str(df_template.columns[12])], b_total_capped, prefer_index=12)

    set_new_col(['社会工作详情', '组织名称、职务'], summaries.get('C1'))
    set_new_col(['C1总分', 'C1总分(≤40)', 'C1总分\n(≤40)'], c1_capped)
    set_new_col(['社会实践详情', '实践名称、开始时间'], summaries.get('C2'))
    set_new_col(['C2总分', 'C2总分(≤20)', 'C2总分\n(≤20)'], c2_capped)
    set_new_col(['文体活动详情', '活动名称、活动时间'], summaries.get('C3'))
    set_new_col(['C3总分', 'C3总分(≤30)', 'C3总分\n(≤30)'], c3_capped)
    set_new_col(['志愿服务详情', '志愿服务活动名称'], summaries.get('C4'))
    set_new_col(['C4总分', 'C4总分(≤10)', 'C4总分\n(≤10)'], c4_capped)
    # C项总分（V列）优先按索引21
    set_new_col([str(df_template.columns[21])], c_total_capped, prefer_index=21)
    
    df_final = pd.concat([df_template.iloc[:1], new_row_df, df_template.iloc[1:]]).reset_index(drop=True)

    # 调试信息：显示模板关键列（E/M/V）在 df_template.columns 中的名称及将要写入的值
    try:
        targets = {'E': 4, 'M': 12, 'V': 21}
        for label, idx in targets.items():
            if idx < len(df_template.columns):
                colname = df_template.columns[idx]
                val = new_row_df.iloc[0].get(colname, '<missing>')
            else:
                colname = '<out_of_range>'
                val = '<n/a>'
            print(f"[DEBUG_COL] {label} -> df_template.columns[{idx}] = '{colname}' ; value to write = '{val}'")
    except Exception:
        pass

    # 根据用户要求：不再生成 CSV 输出，保持仅写回 Excel 模板（若需要可恢复此行为）
    actual_output = None

    # 额外：将相同内容写入 Excel 模板的第5行对应列（使用智能识别到的 template_xlsx_file）
    excel_template_file = template_xlsx_file
    try:
        wb = load_workbook(excel_template_file)
        ws = wb.active
        header_row = 3  # CSV 读取时使用 header=2 -> Excel 中的第3行是表头（1-based）
        write_row = 5   # 用户要求写入第5行
        # 构建表头到列号的映射（优先读取第3行；若为空则回退读取第2行）
        col_map = {}
        # 调试输出：打印第2行和第3行每列内容，便于排查合并单元格导致的空值
        #print(f"开始扫描 Excel 模板头行（header_row={header_row}，回退行={header_row-1}） 共列={ws.max_column}")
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
            # 以第3行优先，若为空则使用第2行
            chosen = h3 if (h3 is not None and str(h3).strip() != '') else h2
            # 打印每列的头信息（便于排查）
            #print(f"col {col}: row{header_row}='{h3}' | row{header_row-1}='{h2}' -> chosen='{chosen}'")
            if chosen is None:
                continue
            hstr = str(chosen).strip()
            if hstr == '':
                continue
            col_map[hstr] = col
        # 仅打印列映射的摘要信息以避免大量控制台输出
        try:
            print(f"已识别 Excel 模板头列数: {len(col_map)} (将按匹配写入第{write_row}行)")
        except Exception:
            pass

        # 从 new_row_df（已对齐于 df_template.columns）获取值并写入对应 Excel 列
        # 使用归一化匹配：去掉换行和多余空白后进行比对，以避免 Excel 单元格与 pandas 读取时的细微差异导致匹配失败
        def norm(s):
            if s is None:
                return ''
            return re.sub(r'\s+', '', str(s)).strip()

        # 优先按 df_template.columns 的位置写回（index -> Excel 列号），这样可以保证像 E/M/V 这类固定位置的列被写入。
        for i, cname in enumerate(df_template.columns):
            # Excel 列号按 1-based 计算
            col_idx = i + 1 if i + 1 <= ws.max_column else None
            # 如果超出 Excel 表的列数或未找到，则回退到基于列名的匹配
            if col_idx is None:
                # 尝试基于 header 名称匹配（归一化）
                cstr = str(cname)
                nc = norm(cstr)
                for header_name, idx in col_map.items():
                    if norm(header_name) == nc:
                        col_idx = idx
                        break
            # 如果仍然找不到列索引，则跳过写入该列
            if col_idx is None:
                print(f"[WARN] 无法确定写回 Excel 的列索引: '{cname}' (模板列数={ws.max_column}, idx={i})")
                continue
            val = new_row_df.iloc[0].get(cname, '')
            # 将 pandas/np 类型转换为原生 Python 简单类型
            try:
                if pd.isna(val):
                    write_val = ''
                elif isinstance(val, (np.integer,)):
                    write_val = int(val)
                elif isinstance(val, (np.floating,)):
                    # 如果是整数值则写整数，否则写浮点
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
    # 始终打印摘要信息（即使不生成 CSV 也要输出汇总结果）
    if actual_output:
        print(f"成功！已生成最终文件：'{actual_output}'")
    else:
        print("已跳过生成 CSV 输出（按用户要求）；如需导出请重新启用相关代码。")
    print(f"B1总分: {totals.get('B1', 0)} -> 上限后得分: {b1_capped}")
    print(f"B2计算总分: {totals.get('B2', 0):.2f} -> 上限后得分: {b2_capped}")
    print(f"B项最终得分 (上限100): {b_total_capped}")
    print(f"C项最终得分 (上限100): {c_total_capped}")
    print("-" * 50)

if __name__ == "__main__":
    generate_final_summary_ultimate_v5()