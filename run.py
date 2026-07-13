import streamlit as st
import pandas as pd
import os
import time
from collections import defaultdict
import io
import chardet
from io import StringIO

# --- 应用配置与标题 ---
st.set_page_config(page_title="半自动记账与追加工具", layout="centered")
st.title("🧾 半自动记账与追加工具")

DEFAULT_LEDGER_FILE = os.environ.get("KMOT_LEDGER_FILE", "开销明细.xlsx")

# --- 初始化会话状态 (Session State) ---
if 'stage' not in st.session_state:
    st.session_state.stage = 'upload_source'
if 'source_records' not in st.session_state:
    st.session_state.source_records = []
if 'current_index' not in st.session_state:
    st.session_state.current_index = 0
if 'daily_summary' not in st.session_state:
    st.session_state.daily_summary = None
if 'final_df_for_download' not in st.session_state:
    st.session_state.final_df_for_download = None
if 'min_date' not in st.session_state:
    st.session_state.min_date = None
if 'max_date' not in st.session_state:
    st.session_state.max_date = None
if 'conflicting_records' not in st.session_state:
    st.session_state.conflicting_records = []
if 'purely_new_records' not in st.session_state:
    st.session_state.purely_new_records = []
if 'action_history' not in st.session_state:
    st.session_state.action_history = []
# --- (新功能) ---
if 'current_note' not in st.session_state:
    st.session_state.current_note = ''
if 'ledger_file' not in st.session_state:
    st.session_state.ledger_file = DEFAULT_LEDGER_FILE
# --- (新功能结束) ---

with st.sidebar:
    st.text_input(
        "账本文件名",
        key="ledger_file",
        help="默认读取当前目录下的开销明细.xlsx，也可以填写相对路径或绝对路径。",
    )


# --- 核心工具函数 ---

def get_ledger_file():
    """返回当前要读写的账本路径。"""
    ledger_file = str(st.session_state.get("ledger_file", DEFAULT_LEDGER_FILE)).strip()
    return ledger_file or DEFAULT_LEDGER_FILE

def reset_app():
    """重置整个应用流程，返回到初始上传界面"""
    keys_to_reset = [
        'stage', 'source_records', 'current_index', 'daily_summary', 
        'final_df_for_download', 'min_date', 'max_date', 
        'conflicting_records', 'purely_new_records', 'action_history',
        'current_note' # (新功能)
    ]
    for key in keys_to_reset:
        if key in st.session_state:
            del st.session_state[key]
    st.rerun()

# --- 数据适配层函数 ---

def parse_original_excel(uploaded_file, skip_rows):
    """解析旧版Excel格式文件"""
    df = pd.read_excel(uploaded_file, skiprows=skip_rows, header=0)
    df.columns = [str(col).strip() for col in df.columns]
    df.dropna(how='all', inplace=True)
    required_cols = ['交易时间', '金额(元)', '收/支']
    if not all(col in df.columns for col in required_cols):
        st.error(f"Excel文件缺少必要的列。请确保文件包含: {', '.join(required_cols)}")
        return None
    return df.to_dict('records')

def parse_new_csv(uploaded_file, skip_rows):
    """
    解析新版CSV格式文件，并将其转换为内部标准格式。
    - 采用了您提供的更健壮的编码处理逻辑。
    """
    raw_data = uploaded_file.getvalue()
    result = chardet.detect(raw_data)
    detected_encoding = result['encoding']
    confidence = result.get('confidence', 0)
    
    st.info(f"Chardet detected encoding: '{detected_encoding}' with {confidence*100:.0f}% confidence.")

    # 关键修复：将 GB2312/GBK 升级到兼容性更强的 gb18030
    if detected_encoding in ['GB2312', 'GBK']:
        detected_encoding = 'gb18030'
        st.info(f"Upgraded encoding to '{detected_encoding}' for better compatibility.")
    
    if not detected_encoding:
        st.warning("Could not detect file encoding. Falling back to UTF-8.")
        detected_encoding = 'utf-8'

    try:
        # 使用 'replace' 错误处理策略作为最后一道保险
        string_data = raw_data.decode(detected_encoding, errors='replace')
    except Exception as e:
        st.error(f"Failed to decode the file using the encoding '{detected_encoding}'. Error: {e}")
        return None

    string_io_file = StringIO(string_data)
    
    df = pd.read_csv(string_io_file, skiprows=skip_rows)
    
    df.columns = [str(col).strip() for col in df.columns]
    required_cols = ['记录时间', '金额', '收支类型']
    if not all(col in df.columns for col in required_cols):
        st.error(f"CSV文件缺少必要的列。请确保文件包含: {', '.join(required_cols)}")
        return None

    standardized_records = []
    for _, row in df.iterrows():
        details_parts = [row.get('分类'), row.get('备注'), row.get('标签')]
        valid_details = [str(part) for part in details_parts if part and pd.notna(part)]
        combined_details = ", ".join(valid_details)

        income_expense_type = row['收支类型']
        status = '待定' if income_expense_type == '不计收支' else ('收入' if income_expense_type == '收入' else '支出')

        record = {
            '交易时间': row['记录时间'],
            '金额(元)': f"¥{row['金额']}",
            '收/支': status,
            '交易对方': '', 
            '商品': combined_details,
        }
        standardized_records.append(record)
    return standardized_records

# --- 其他核心函数 ---
def daily_record_factory():
    return {"收入": {"total": 0.0, "details": []}, "早饭": {"total": 0.0, "details": []},"午饭": {"total": 0.0, "details": []}, "晚饭": {"total": 0.0, "details": []},"学业开支": {"total": 0.0, "details": []}, "其他": {"total": 0.0, "details": []}}

# --- (新功能) ---
# (1) 分类支出，并从 session_state 读取最新备注
def classify_expense(category, record):
    """分类支出，并智能合并备注"""
    try:
        date = pd.to_datetime(record['交易时间']).strftime('%Y-%m-%d')
        amount = float(str(record['金额(元)']).replace('¥', '').strip())
        
        # (2) 智能拼接原始详情和用户备注
        original_description = record.get('商品', '')
        note = str(st.session_state.get('current_note', '')).strip()

        if note:
            # 如果有原始详情，则拼接；否则只用备注
            if original_description:
                description = f"{original_description} ({note})"
            else:
                description = note
        else:
            # 没有备注，使用原始详情，或提供默认值
            description = original_description or '无有效详情'
        # --- (拼接逻辑结束) ---

        st.session_state.daily_summary[date][category]['total'] += amount
        st.session_state.daily_summary[date][category]['details'].append(description)
        st.session_state.action_history.append({"date": date,"category": category,"amount": amount,"description": description})
        st.session_state.current_index += 1
        
        # (3) 处理成功后，清空备注框
        st.session_state.current_note = '' 
        
    except (KeyError, IndexError, ValueError) as e:
        st.error(f"处理记录时出错: {e}。该条记录可能缺少关键字段或格式不正确。")
        st.session_state.current_index += 1
        # (4) 处理失败跳过时，也清空备注框
        st.session_state.current_note = '' 

def undo_last_action():
    """撤销上一步操作"""
    if not st.session_state.action_history:
        st.warning("没有可撤销的操作。")
        return
    last_action = st.session_state.action_history.pop()
    date, category, amount, description = last_action['date'], last_action['category'], last_action['amount'], last_action['description']
    if date in st.session_state.daily_summary and category in st.session_state.daily_summary[date]:
        summary = st.session_state.daily_summary[date][category]
        summary['total'] -= amount
        if description in summary['details']:
            summary['details'].remove(description)
    if st.session_state.current_index > 0:
        st.session_state.current_index -= 1
    
    # (5) 撤销时也清空备注框
    st.session_state.current_note = ''

def skip_and_clear_note():
    """(新功能) 跳过此条并清空备注"""
    st.session_state.current_index += 1
    st.session_state.current_note = ''
# --- (新功能结束) ---

def set_income_expense_type(new_type):
    current_idx = st.session_state.current_index
    st.session_state.source_records[current_idx]['收/支'] = new_type

def perform_final_update(records_to_process, excel_file=None):
    if excel_file is None:
        excel_file = get_ledger_file()

    categories = ['收入', '早饭', '午饭', '晚饭', '学业开支', '其他']
    df_existing = pd.DataFrame()

    if os.path.exists(excel_file):
        try:
            df_existing = pd.read_excel(excel_file, engine='openpyxl')
            
            # --- 关键修复 ---
            # 在处理数据之前，将所有读取到的 NaN 值（包括空的详情单元格）
            # 预先转换为空字符串 ""，防止后续拼接时出现 "nan"
            df_existing = df_existing.fillna('')
            # --- 修复结束 ---

            df_existing.dropna(subset=['日期'], inplace=True)
            # 确保 '日期' 列是字符串类型以便进行 .str.contains
            df_existing = df_existing[~df_existing['日期'].astype(str).str.contains('汇总统计')]
            df_existing['日期'] = pd.to_datetime(df_existing['日期']).dt.strftime('%Y-%m-%d')
        except Exception: 
            pass # 如果文件为空或损坏，则 df_existing 保持为空，逻辑继续

    # 将现有的 DataFrame 转换为字典以便快速查找和更新
    existing_data_map = {row['日期']: row.to_dict() for index, row in df_existing.iterrows()}

    for record in records_to_process:
        date = record['日期']
        if date in existing_data_map:
            # --- 更新现有日期 ---
            for cat in categories:
                if cat in record: # 如果新数据中有这个分类 (例如 '早饭')
                    # 累加金额
                    # (existing_data_map[date].get(cat, 0.0) or 0.0) 确保了即使读到的是 '' 也能转为 0.0
                    existing_total = pd.to_numeric(existing_data_map[date].get(cat, 0.0), errors='coerce') or 0.0
                    existing_data_map[date][cat] = existing_total + record[cat]['total']
                    
                    # 拼接详情
                    details_key = f"{cat}_详情"
                    # (existing_data_map[date].get(details_key, "") or "") 确保了即使读到的是 None 或 '' 也是空字符串
                    existing_details = existing_data_map[date].get(details_key, "") or ""
                    new_details = "; ".join(record[cat]['details'])

                    # 智能拼接：只有当两者都有内容时才加分号
                    if existing_details and new_details:
                        existing_data_map[date][details_key] = f"{existing_details}; {new_details}"
                    else:
                        existing_data_map[date][details_key] = existing_details or new_details
        else:
            # --- 添加新日期 ---
            new_row = {'日期': date}
            for cat in categories:
                new_row[cat] = record.get(cat, {}).get('total', 0.0)
                new_row[f'{cat}_详情'] = "; ".join(record.get(cat, {}).get('details', []))
            existing_data_map[date] = new_row

    # --- 重新组合 DataFrame ---
    df_combined = pd.DataFrame(list(existing_data_map.values()))

    if df_combined.empty:
        st.info("没有数据可供写入。")
        return None

    # --- 格式化和排序 ---
    df_combined['日期'] = pd.to_datetime(df_combined['日期'])
    df_combined.sort_values(by='日期', inplace=True, ascending=True)
    df_combined['日期'] = df_combined['日期'].dt.strftime('%Y-%m-%d')

    numeric_cols = categories
    for col in numeric_cols:
        if col in df_combined.columns: 
            df_combined[col] = pd.to_numeric(df_combined[col], errors='coerce').fillna(0.0)
            
    # 再次确保所有详情列都是字符串，以防万一
    for col in [f"{cat}_详情" for cat in categories]:
        if col in df_combined.columns: 
            df_combined[col] = df_combined[col].fillna('').astype(str)

    # --- 计算统计数据 ---
    expense_columns = ['早饭', '午饭', '晚饭', '学业开支', '其他']
    # 确保只对存在的列求和
    expense_columns_exist = [col for col in expense_columns if col in df_combined.columns]
    
    total_income = df_combined['收入'].sum() if '收入' in df_combined.columns else 0.0
    total_expense = df_combined[expense_columns_exist].sum().sum()
    net_balance = total_income - total_expense
    
    total_days = len(df_combined)
    average_daily_expense = total_expense / total_days if total_days > 0 else 0

    # --- 创建汇总行 ---
    spacer_row = pd.DataFrame([{}]) # 空行
    summary_row = pd.DataFrame([
        {
            '日期': '--- 汇总统计 ---',
            '收入': '总收入:', '收入_详情': f"{total_income:.2f}",
            '早饭': '总开销:', '早饭_详情': f"{total_expense:.2f}",
            '午饭': '净结余:', '午饭_详情': f"{net_balance:.2f}",
            '晚饭': '平均日开销:', '晚饭_详情': f"{average_daily_expense:.2f}",
            '学业开支': '记账总天数:', '学业开支_详情': total_days
        }
    ])

    final_df = pd.concat([df_combined, spacer_row, summary_row], ignore_index=True)
    
    # --- 调整列顺序并填充 ---
    column_order = ['日期'] + [col for cat in categories for col in (cat, f'{cat}_详情')]
    # 使用 reindex 确保所有期望的列都存在，不存在的列会用 NaN 填充
    final_df = final_df.reindex(columns=column_order)
    # 最后再填充一次，确保 reindex 产生的新列也被填充为空字符串
    final_df.fillna('', inplace=True)

    # --- 写入 Excel ---
    try:
        final_df.to_excel(excel_file, sheet_name='收支总览', index=False, engine='openpyxl')
        st.success(f"🎉 成功！'{excel_file}' 已更新。")
    except Exception as e:
        st.error(f"写入 '{excel_file}' 失败: {e}")
        return None
        
    return final_df


# --- 流程一：上传与识别 ---
if st.session_state.get('stage', 'upload_source') == 'upload_source':
    st.header("第一步: 上传源数据")
    st.info("请上传账单文件。支持旧版Excel格式和新版CSV格式。")
    uploaded_file = st.file_uploader("选择一个 .xlsx 或 .csv 文件", type=['xlsx', 'csv'])
    
    skip_rows = st.number_input("请输入需要跳过的文件顶部行数", min_value=0, value=0, help="程序将跳过指定行数，并使用紧随其后的一行作为表头。")

    if uploaded_file:
        try:
            records = None
            if uploaded_file.name.endswith('.csv'):
                st.write("检测到CSV文件，正在按新格式解析...")
                records = parse_new_csv(uploaded_file, skip_rows)
            elif uploaded_file.name.endswith('.xlsx'):
                st.write("检测到Excel文件，正在按旧格式解析...")
                records = parse_original_excel(uploaded_file, skip_rows)
            
            if records is not None:
                for rec in records:
                    rec['交易时间'] = pd.to_datetime(rec['交易时间'], errors='coerce')
                records = [rec for rec in records if pd.notna(rec['交易时间'])]
                
                if not records:
                    st.error("在文件中没有找到有效的数据行，请检查文件内容或“跳过的行数”设置。")
                else:
                    st.session_state.min_date = min(rec['交易时间'] for rec in records).date()
                    st.session_state.max_date = max(rec['交易时间'] for rec in records).date()
                    st.session_state.source_records = records
                    st.session_state.stage = 'date_filter'
                    st.rerun()
        except Exception as e:
            st.error(f"文件解析失败，请检查文件格式或“跳过的行数”设置。错误: {e}")

# --- 流程二：选择日期范围 ---
elif st.session_state.stage == 'date_filter':
    st.header("第二步: 选择要处理的日期范围")
    if st.session_state.min_date and st.session_state.max_date:
        st.info(f"已识别文件中的日期范围为 {st.session_state.min_date} 到 {st.session_state.max_date}。")
        start_date = st.date_input("开始日期", value=st.session_state.min_date, min_value=st.session_state.min_date, max_value=st.session_state.max_date)
        end_date = st.date_input("结束日期", value=st.session_state.max_date, min_value=st.session_state.min_date, max_value=st.session_state.max_date)
        if st.button("筛选并开始分类", use_container_width=True):
            filtered_records = [rec for rec in st.session_state.source_records if start_date <= rec['交易时间'].date() <= end_date]
            if not filtered_records:
                st.warning("所选日期范围内没有找到任何记录，请重新选择。")
            else:
                st.session_state.source_records = filtered_records
                st.session_state.daily_summary = defaultdict(daily_record_factory)
                st.session_state.stage = 'classify'
                st.success(f"已筛选出 {len(filtered_records)} 条记录。")
                time.sleep(1)
                st.rerun()
    else:
        st.error("无法识别日期范围，请检查上传的文件。"); st.button("返回", on_click=reset_app)

# --- 流程三：分类交易记录 ---
elif st.session_state.stage == 'classify':
    total_records = len(st.session_state.source_records)
    current_idx = st.session_state.current_index
    if current_idx >= total_records:
        st.session_state.stage = 'finalize'
        st.rerun()
    record = st.session_state.source_records[current_idx]
    st.header("第三步: 分类交易记录")
    st.progress((current_idx + 1) / total_records, text=f"进度: {current_idx + 1} / {total_records}")
    with st.expander("点击查看当前交易详情", expanded=True):
        st.info(f"""
        - **交易时间**: {record.get('交易时间', 'N/A').strftime('%Y-%m-%d %H:%M:%S')}
        - **详情**: {record.get('商品', 'N/A')}
        - **收/支**: {record.get('收/支', 'N/A')}
        - **金额**: {record.get('金额(元)', 'N/A')}
        """)
    
    # --- (新功能) ---
    # 添加备注输入框，并将其值绑定到 session_state
    st.text_input("添加备注 (可选):", key='current_note', placeholder="例如：和朋友聚餐")
    # --- (新功能结束) ---

    transaction_type = record.get('收/支')
    if transaction_type == '待定':
        st.warning("该记录为“不计收支”，请先定义其类型：")
        col1, col2 = st.columns(2)
        with col1:
            st.button("记为支出", on_click=set_income_expense_type, args=('支出',), use_container_width=True, type="primary")
        with col2:
            st.button("记为收入", on_click=set_income_expense_type, args=('收入',), use_container_width=True)
    
    elif transaction_type == '支出':
        st.write("请为该笔 **支出** 选择一个分类:")
        cols = st.columns(5)
        categories = ["早饭", "午饭", "晚饭", "学业开支", "其他"]
        for i, category in enumerate(categories):
            with cols[i]:
                # --- (新功能) ---
                # 将 st.session_state.current_note 作为参数传递
                st.button(
                    category, 
                    on_click=classify_expense, 
                    args=(category, record), # 修改点
                    use_container_width=True, 
                    key=f"cat_{i}_{current_idx}"
                )
                # --- (新功能结束) ---

    elif transaction_type == '收入':
        st.success("检测到收入项，将自动记录。")
        # --- (新功能) ---
        # 将 st.session_state.current_note 作为参数传递
        st.button(
            "记录为收入", 
            on_click=classify_expense, 
            args=("收入", record), # 修改点
            use_container_width=True, 
            type="primary"
        )
        # --- (新功能结束) ---
        
    st.write("---")
    col1, col2 = st.columns(2)
    with col1:
        # --- (新功能) ---
        # "跳过"按钮现在使用新的辅助函数
        st.button(
            "跳过此条", 
            on_click=skip_and_clear_note, # 修改点
            key=f"skip_{current_idx}", 
            use_container_width=True
        )
        # --- (新功能结束) ---
    with col2:
        st.button(
            "↩️ 回到上一步", 
            on_click=undo_last_action, 
            use_container_width=True, 
            disabled=(not st.session_state.action_history)
        )

# --- 流程四、五、六 ---
elif st.session_state.stage == 'finalize':
    st.header("第四步: 完成分类，准备更新总账本")
    st.success(f"所有筛选的记录都已处理完毕！")
    output_records = []
    if st.session_state.daily_summary:
        for date, summary in sorted(st.session_state.daily_summary.items()):
            new_record = {"日期": date}
            for category, data in summary.items():
                if data["total"] != 0: new_record[category] = data
            if len(new_record) > 1: output_records.append(new_record)
    with st.expander("点击预览新分类的数据"): st.json(output_records)
    if st.button("下一步：检查与现有账本的冲突", use_container_width=True):
        excel_file = get_ledger_file()
        existing_dates = []
        if os.path.exists(excel_file):
            try:
                df_existing = pd.read_excel(excel_file, engine='openpyxl')
                if not df_existing.empty:
                    df_existing.dropna(subset=['日期'], inplace=True)
                    df_existing = df_existing[~df_existing['日期'].astype(str).str.contains('汇总统计')]
                    existing_dates = pd.to_datetime(df_existing['日期']).dt.strftime('%Y-%m-%d').tolist()
            except Exception: st.warning("无法读取现有Excel文件，所有数据将被视为新数据。")
        conflicts = [rec for rec in output_records if rec['日期'] in existing_dates]
        new_data = [rec for rec in output_records if rec['日期'] not in existing_dates]
        st.session_state.conflicting_records, st.session_state.purely_new_records = conflicts, new_data
        if not conflicts:
            st.info("检测完毕：没有发现日期冲突。将直接追加新记录。")
            with st.spinner("正在更新..."):
                final_df = perform_final_update(st.session_state.purely_new_records)
                if final_df is not None: st.session_state.final_df_for_download = final_df
                st.session_state.stage = 'done'
                st.rerun()
        else:
            st.session_state.stage = 'resolve_conflicts'; st.rerun()

elif st.session_state.stage == 'resolve_conflicts':
    st.header("第五步: 处理日期冲突")
    st.warning(f"检测到 **{len(st.session_state.conflicting_records)}** 个日期在现有账本中已存在。")
    st.info("您可以选择将新数据【合并】到现有记录中，或【跳过】这些日期的更新。")
    for record in st.session_state.conflicting_records:
        with st.expander(f"冲突日期: {record['日期']}"):
            st.write("**新分类的数据详情:**"); st.json(record)
    col1, col2 = st.columns(2)
    with col1:
        if st.button("✅ 合并所有冲突记录", use_container_width=True, help="将新旧数据合并更新"):
            with st.spinner("正在合并更新..."):
                all_records_to_process = st.session_state.purely_new_records + st.session_state.conflicting_records
                final_df = perform_final_update(all_records_to_process)
                if final_df is not None: st.session_state.final_df_for_download = final_df
                st.session_state.stage = 'done'; st.rerun()
    with col2:
        if st.button("⏭️ 跳过冲突，只追加新日期", use_container_width=True, help="放弃冲突日期的数据，只添加不存在的日期"):
            with st.spinner("正在追加新日期记录..."):
                final_df = perform_final_update(st.session_state.purely_new_records)
                if final_df is not None: st.session_state.final_df_for_download = final_df
                st.session_state.stage = 'done'; st.rerun()

elif st.session_state.stage == 'done':
    st.header("🎉 第六步: 任务完成！")
    if 'final_df_for_download' in st.session_state and st.session_state.final_df_for_download is not None:
        output_buffer = io.BytesIO()
        with pd.ExcelWriter(output_buffer, engine='openpyxl') as writer:
            st.session_state.final_df_for_download.to_excel(writer, index=False, sheet_name='收支总览')
        download_name = f"{os.path.splitext(os.path.basename(get_ledger_file()))[0]}_updated.xlsx"
        st.download_button(label=f"📥 下载更新后的 '{download_name}'", data=output_buffer.getvalue(),file_name=download_name,mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    else:
        st.info("操作已完成，但没有生成新的Excel文件（可能因为没有新数据可追加）。")
    st.button("处理下一个文件", on_click=reset_app, use_container_width=True)
