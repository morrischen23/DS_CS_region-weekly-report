# -*- coding: utf-8 -*-
"""
Created on Fri Jun 26 11:08:03 2026
@author: morris.chen
"""

import pandas as pd
import numpy as np
import win32com.client as win32
import pywintypes
import os
import re
import json
from datetime import datetime, timedelta
from openpyxl.styles import Font
from dateutil.relativedelta import relativedelta

# --- 設定 ---
BASE_PATH = r"D:\\OPENCODE\\TAC週報\\據點一年移動逾期週報"
MAIN_FILE_NAME = "據點分析.xlsx"
STATS_FILE_NAME = "通路統計表.xlsx"

# 排序清單
DS_SORT_ORDER = "北一、北二、北三、北四、北五、北六、新北、桃一、桃二、桃三、桃四、桃五、竹苗、中一、中二、中三、中四、中五、彰投、雲嘉、南一、南二、南三、南四、高一、高二、高三、高四、屏東".split("、")
CS_SORT_ORDER = ["北區電銷一課", "北區電銷二課", "北區電銷三課", "北區電銷四課",
                 "中區電銷一課", "中區電銷二課", "中區電銷三課",
                 "南區電銷一課", "南區電銷二課", "南區電銷三課"]

def normalize_columns(df):
    """清除所有欄位名稱中除了中文、英文、數字以外的字元"""
    original_cols = df.columns.tolist()
    new_cols = [re.sub(r'[^\u4e00-\u9fa5a-zA-Z0-9]', '', col) for col in original_cols]
    df.columns = new_cols
    return df

def run_all_data_processing():
    print("即將執行【自動化流水線：數據清洗至網頁戰情室產出】...")
    file_path = os.path.join(BASE_PATH, MAIN_FILE_NAME)
    today_str = datetime.now().strftime('%Y%m%d')

    if not os.path.exists(file_path):
        print(f"❌ 錯誤：找不到主檔案 {file_path}")
        return

    print("步驟 1-2: 讀取【逾期明細】並複製為【資料清洗】...")
    df_raw = pd.read_excel(file_path, sheet_name="逾期明細")
    df_raw = normalize_columns(df_raw)
    df_cleaned = df_raw.copy()

    print("步驟 3: 進行資料清洗與新增欄位...")
    df_cleaned = process_overdue_details(df_cleaned)
    df_cleaned = delete_specified_columns(df_cleaned)

    print("步驟 4: 計算統計期間...")
    period_info = calculate_periods(df_cleaned)
    if not period_info:
        print("❌ 錯誤：無法計算統計期間。")
        return

    p_texts, p_dates = period_info["text"], period_info["dates"]

    print("步驟 5-9: 產出各分析報表及需關注名單...")
    reports = {}
    reports["DS"] = generate_general_report(df_cleaned, 'DS', DS_SORT_ORDER, p_dates["g1_start"], p_dates["g1_end"])
    reports["CS"] = generate_general_report(df_cleaned, 'CS', CS_SORT_ORDER, p_dates["g1_start"], p_dates["g1_end"])
    reports["OA"] = generate_general_report(df_cleaned, 'OA', None, p_dates["g1_start"], p_dates["g1_end"])
    reports["DS呆帳"] = generate_baddebt_report(df_cleaned, 'DS', DS_SORT_ORDER, p_dates["g2_start"], p_dates["g2_end"])
    reports["CS呆帳"] = generate_baddebt_report(df_cleaned, 'CS', CS_SORT_ORDER, p_dates["g2_start"], p_dates["g2_end"])
    reports["OA呆帳"] = generate_baddebt_report(df_cleaned, 'OA', None, p_dates["g2_start"], p_dates["g2_end"])

    reports["BOTTOM20車行(件數)"] = generate_bottom_car_dealers(df_cleaned, p_dates["g1_start"], p_dates["g1_end"], sort_by='件數')
    reports["BOTTOM20車行(比率)"] = generate_bottom_car_dealers(df_cleaned, p_dates["g1_start"], p_dates["g1_end"], sort_by='比率')
    reports["BOTTOM DS業務人員"] = generate_bottom_ds_staff(df_cleaned, p_dates["g1_start"], p_dates["g1_end"])
    reports["BOTTOM CS業務人員"] = generate_bottom_cs_staff(df_cleaned, p_dates["g1_start"], p_dates["g1_end"])
    reports["BOTTOM DS業務人員(件數)"] = generate_bottom_ds_staff(df_cleaned, p_dates["g1_start"], p_dates["g1_end"], sort_by='件數')
    reports["BOTTOM CS業務人員(件數)"] = generate_bottom_cs_staff(df_cleaned, p_dates["g1_start"], p_dates["g1_end"], sort_by='件數')

    print(f"步驟 10: 將報表覆寫回原檔案【{MAIN_FILE_NAME}】及全通路總明細備份...")
    export_final_reports(file_path, df_raw, df_cleaned, reports, p_texts)

    all_detail_path = os.path.join(BASE_PATH, "逾期明細EXCEL檔", f"TAC各通路逾期明細_{today_str}.xlsx")
    os.makedirs(os.path.dirname(all_detail_path), exist_ok=True)
    export_backup_report(all_detail_path, df_cleaned, reports, p_texts)
    print(f"  - 成功產出總明細: {all_detail_path}")

    print("步驟 11: 更新 Excel 通路統計表 (含六張 BOTTOM 工作表)...")
    update_statistics_file(BASE_PATH, reports, p_texts)

    print("步驟 11.5: 產出明細 Excel 附件...")
    attach_date_mask = (df_cleaned['立約年月'] >= p_dates['g1_start']) & (df_cleaned['立約年月'] <= p_dates['g1_end'])
    attach_delay_mask = (pd.to_numeric(df_cleaned['延遲天數'], errors='coerce') >= 11)
    base_attach_df = df_cleaned[attach_date_mask & attach_delay_mask].copy()
    cs_cols = ["審件編號", "合約編號", "分期本金", "期數", "業務別", "剩餘本金", "延遲天數", "欠款始期", "已繳款期數", "據點人員1", "業務員姓名", "撥款對象名稱", "間接通路商名稱", "徵審人員", "申覆人員", "核准員", "通路商1", "逾期區間", "立約年月"]
    export_sorted_attachment(base_attach_df, 'CS', ['CALL CENTER', 'CS水平群組', '加盟通路'], CS_SORT_ORDER, '據點人員1', '業務員姓名', cs_cols, BASE_PATH)
    ds_cols = ["審件編號", "合約編號", "分期本金", "期數", "業務別", "剩餘本金", "延遲天數", "欠款始期", "已繳款期數", "據點人員", "業務員姓名", "撥款對象名稱", "間接通路商名稱", "徵審人員", "申覆人員", "核准員", "通路商1", "逾期區間", "立約年月"]
    export_sorted_attachment(base_attach_df, 'DS', ['DS', 'DS行將群組', 'DS行將組'], DS_SORT_ORDER, '通路商1', '據點人員', ds_cols, BASE_PATH)

    print("步驟 12: 產出綜合網頁戰情室 (含矩陣觀察名單、需關注專區、歷史熱力圖)...")
    try:
        drill_data = build_bottom_drill_details(df_cleaned, p_dates["g1_start"], p_dates["g1_end"])
    except Exception as e:
        print(f"⚠️ 鑽取明細建構失敗，將以空明細產出戰情室: {e}")
        drill_data = {"car": {}, "ds": {}, "cs": {}}
    generate_combined_dashboard(reports, BASE_PATH, today_str, drill_data=drill_data)

    print("🎉 流水線任務全數達陣！綜合戰情室及各項明細 Excel 皆已順利產出。")

def process_overdue_details(df):
    for col in ['通路商', '據點人員', '通路群組', '合約狀態', '業務員姓名', '業務別']:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip().replace('nan', '')
    df['通路商1'] = np.where(df['通路商'].str.contains('DS', case=False, na=False), df['通路商'].str[-2:], df['通路商'])
    conditions = [
        df['通路商1'].isin(["北一", "北二", "北三", "北四", "北五", "北六", "新北"]),
        df['通路商1'].isin(["桃一", "桃二", "桃三", "桃四", "桃五", "竹苗"]),
        df['通路商1'].isin(["中一", "中二", "中三", "中四", "彰投", "雲嘉"]),
        df['通路商1'].isin(["南一", "南二", "南三", "南四", "高一", "高二", "高三", "高四", "屏東"])
    ]
    df['區部'] = np.select(conditions, ["北一區", "北二區", "中區", "南區"], default="其他")
    df['據點人員1'] = np.where(df['通路商'].isin(["CS裕富", "祥碩"]), df['通路商'], df['據點人員'])
    delay_days = pd.to_numeric(df['延遲天數'], errors='coerce').fillna(0)
    yq_conditions = [ df['合約狀態'] == "呆帳", delay_days < 11, (delay_days >= 11) & (delay_days <= 30) ]
    df['逾期區間'] = np.select(yq_conditions, ["呆帳", "正常", "11-30天"], default="31-180天")
    if '立約年月' not in df.columns:
        year = pd.to_numeric(df.get('銷貨年'), errors='coerce').fillna(0)
        month = pd.to_numeric(df.get('銷貨月'), errors='coerce').fillna(0)
        day = pd.to_numeric(df.get('銷貨日'), errors='coerce').fillna(0)
        valid_mask = (year > 0) & (month > 0) & (day > 0)
        date_str = (year.astype(int).astype(str) + '-' + month.astype(int).astype(str) + '-' + day.astype(int).astype(str))
        df['立約年月'] = pd.to_datetime(date_str, errors='coerce', format='%Y-%m-%d').where(valid_mask)
    else:
        df['立約年月'] = pd.to_datetime(df['立約年月'], errors='coerce')
    return df

def delete_specified_columns(df):
    cols_to_drop = [c for c in "地區別 實質利率 批售金額 市價金額 客戶ID 業務別群組 通路商代號 逾期狀態 結清狀態 據點人員代碼 業務員ID 轉呆年 轉呆月 轉呆日 轉呆金額 撥款對象ID 貸款銀行 廠牌 車型代號 車種 車輛排氣量 出廠年份 對保人員 間接通路商簡短地址 牌照類別 設定車別 通訊地郵遞區號 通訊地縣市 牌照號碼 間接供應商 行動電話數量 代償銀行 抵押物通路群組 抵押物通路商代號 抵押物通路商 對保人員ID 對保人員名稱 牌照類別照會 自動徵審Q件 申覆轄區 借舊前貸已繳期數 備註 逾期30天以上付款次數 逾期11天以上次數三期內 逾期11天以上次數六期內 逾期11天以上次數12期內".split() if c in df.columns]
    return df.drop(columns=cols_to_drop)

def calculate_periods(df):
    valid_dates = df['立約年月'].dropna()
    if valid_dates.empty: return None
    max_date = valid_dates.max()
    
    g1_end = max_date - relativedelta(months=1) - pd.Timedelta(days=11)
    g1_start = datetime(g1_end.year - 1, g1_end.month, 1)
    
    g2_end = g1_start - pd.Timedelta(days=1)
    g2_start = datetime(2023, 11, 1)
    
    period_1 = f"立約期間：{g1_start.strftime('%Y/%m/%d')} ~ {g1_end.strftime('%Y/%m/%d')}"
    period_2 = f"立約期間：{g2_start.strftime('%Y/%m/%d')} ~ {g2_end.strftime('%Y/%m/%d')}"
    
    return {"text": {"DS": period_1, "CS": period_1, "OA": period_1, 
                     "DS呆帳": period_2, "CS呆帳": period_2, "OA呆帳": period_2,
                     "BOTTOM20車行(件數)": period_1, "BOTTOM20車行(比率)": period_1, 
                     "BOTTOM DS業務人員": period_1, "BOTTOM CS業務人員": period_1,
                     "BOTTOM DS業務人員(件數)": period_1, "BOTTOM CS業務人員(件數)": period_1}, 
            "dates": {"g1_start": g1_start, "g1_end": g1_end, "g2_start": g2_start, "g2_end": g2_end}}

def generate_general_report(df, report_type, sort_order, start_date, end_date):
    date_mask = (df['立約年月'] >= start_date) & (df['立約年月'] <= end_date)
    if report_type == 'DS':
        group_mask, group_col = df['通路群組'].isin(['DS', 'DS行將群組', 'DS行將組']), '通路商1'
    elif report_type == 'CS':
        group_mask, group_col = df['通路群組'].isin(['CALL CENTER', 'CS水平群組', '加盟通路']) & (~df['據點人員1'].isin(['CS裕富', '祥碩'])), '據點人員1'
    elif report_type == 'OA':
        group_mask, group_col = df['通路群組'].isin(['OA', 'ODS']), '通路商1'
    sub_df = df[date_mask & group_mask].copy()
    base_cols = ['通路商1', '>10件數', '>10比率', '>30件數', '>30比率', '首六11+件數', '首六11+比率', '首六31+件數', '首六31+比率', '總件數']
    if sub_df.empty: return pd.DataFrame(columns=base_cols)
    delay_days, debt_start = pd.to_numeric(sub_df['延遲天數'], errors='coerce'), pd.to_numeric(sub_df['欠款始期'], errors='coerce')
    sub_df['總件數'], sub_df['>10件數'], sub_df['>30件數'] = 1, (delay_days > 10).astype(int), (delay_days > 30).astype(int)
    sub_df['首六11+件數'], sub_df['首六31+件數'] = ((debt_start <= 6) & (delay_days >= 11)).astype(int), ((debt_start <= 6) & (delay_days >= 31)).astype(int)
    agg_df = sub_df.groupby(group_col).agg({'總件數': 'sum', '>10件數': 'sum', '>30件數': 'sum', '首六11+件數': 'sum', '首六31+件數': 'sum'}).reset_index()
    for col in ['>10', '>30', '首六11+', '首六31+']:
        agg_df[f'{col}比率'] = (agg_df[f'{col}件數'] / agg_df['總件數']).fillna(0)
    if sort_order:
        order_dict = {val: i for i, val in enumerate(sort_order)}
        agg_df['\_sort_key'] = agg_df[group_col].map(lambda x: order_dict.get(x, 9999))
        agg_df = agg_df.sort_values(['\_sort_key', group_col]).drop(columns=['\_sort_key'])
    else:
        agg_df = agg_df.sort_values(group_col)
    if not agg_df.empty:
        sum_row = agg_df[['>10件數', '>30件數', '首六11+件數', '首六31+件數', '總件數']].sum()
        sum_row[group_col], total_c = '合計', sum_row['總件數']
        sum_row['>10比率'], sum_row['>30比率'] = (sum_row['>10件數'] / total_c if total_c else 0), (sum_row['>30件數'] / total_c if total_c else 0)
        sum_row['首六11+比率'], sum_row['首六31+比率'] = (sum_row['首六11+件數'] / total_c if total_c else 0), (sum_row['首六31+件數'] / total_c if total_c else 0)
        agg_df = pd.concat([agg_df, pd.DataFrame([sum_row])], ignore_index=True)
    if group_col != '通路商1': agg_df = agg_df.rename(columns={group_col: '通路商1'})
    return agg_df[base_cols]

def generate_baddebt_report(df, report_type, sort_order, start_date, end_date):
    date_mask = (df['立約年月'] >= start_date) & (df['立約年月'] <= end_date)
    if report_type == 'DS':
        group_mask, group_col = df['通路群組'].isin(['DS', 'DS行將群組', 'DS行將組']), '通路商1'
    elif report_type == 'CS':
        group_mask, group_col = df['通路群組'].isin(['CALL CENTER', 'CS水平群組', '加盟通路']) & (~df['據點人員1'].isin(['CS裕富', '祥碩'])), '據點人員1'
    elif report_type == 'OA':
        group_mask, group_col = df['通路群組'].isin(['OA', 'ODS']), '通路商1'
    sub_df = df[date_mask & group_mask].copy()
    base_cols = ['通路商1', '30+件數', '30+逾期比', '呆帳件數', '呆帳比', '總件數', '(逾+呆)比']
    if sub_df.empty: return pd.DataFrame(columns=base_cols)
    sub_df['30+件數'], sub_df['呆帳件數'], sub_df['總件數'] = (sub_df['逾期區間'] == '31-180天').astype(int), (sub_df['逾期區間'] == '呆帳').astype(int), 1
    
    agg_df = sub_df.groupby(group_col).agg({'30+件數': 'sum', '呆帳件數': 'sum', '總件數': 'sum'}).reset_index()
    agg_df['30+逾期比'] = (agg_df['30+件數'] / agg_df['總件數']).fillna(0)
    agg_df['呆帳比'] = (agg_df['呆帳件數'] / agg_df['總件數']).fillna(0)
    agg_df['(逾+呆)比'] = ((agg_df['30+件數'] + agg_df['呆帳件數']) / agg_df['總件數']).fillna(0)
    
    if sort_order:
        order_dict = {val: i for i, val in enumerate(sort_order)}
        agg_df['\_sort_key'] = agg_df[group_col].map(lambda x: order_dict.get(x, 9999))
        agg_df = agg_df.sort_values(['\_sort_key', group_col]).drop(columns=['\_sort_key'])
    else:
        agg_df = agg_df.sort_values(group_col)
    if not agg_df.empty:
        sum_row = agg_df[['30+件數', '呆帳件數', '總件數']].sum()
        sum_row[group_col], total_c = '合計', sum_row['總件數']
        sum_row['30+逾期比'] = (sum_row['30+件數'] / total_c if total_c else 0)
        sum_row['呆帳比'] = (sum_row['呆帳件數'] / total_c if total_c else 0)
        sum_row['(逾+呆)比'] = ((sum_row['30+件數'] + sum_row['呆帳件數']) / total_c if total_c else 0)
        agg_df = pd.concat([agg_df, pd.DataFrame([sum_row])], ignore_index=True)
    if group_col != '通路商1': agg_df = agg_df.rename(columns={group_col: '通路商1'})
    return agg_df[base_cols]

def generate_bottom_car_dealers(df, start_date, end_date, sort_by='件數'):
    date_mask = (df['立約年月'] >= start_date) & (df['立約年月'] <= end_date)
    group_mask = df['通路群組'].isin(['DS', 'DS行將群組', 'DS行將組'])
    biz_mask = df['業務別'].astype(str).str.strip().isin(['中古車帳款收買', '中古車貸款'])
    sub_df = df[date_mask & group_mask & biz_mask].copy()
    
    if '間接通路商名稱' in sub_df.columns:
        sub_df = sub_df[sub_df['間接通路商名稱'].astype(str).str.strip() != '私人買賣']

    sub_df['間接通路商代碼'] = sub_df['間接通路商代碼'].astype(str).str.strip()
    sub_df = sub_df[~sub_df['間接通路商代碼'].isin(['', 'nan', 'None'])]
    
    target_cols = ['間接通路商代碼', '間接通路商名稱', '撥款對象名稱', '31+件數', '31+比率', '總件數']
    if sub_df.empty: return pd.DataFrame(columns=target_cols)
    
    delay_days = pd.to_numeric(sub_df['延遲天數'], errors='coerce').fillna(0)
    sub_df['31+件數'] = (delay_days > 30).astype(int)
    sub_df['總件數'] = 1
    
    agg_df = sub_df.groupby('間接通路商代碼').agg({
        '間接通路商名稱': 'first',
        '撥款對象名稱': 'first',
        '31+件數': 'sum',
        '總件數': 'sum'
    }).reset_index()
    
    agg_df['31+比率'] = (agg_df['31+件數'] / agg_df['總件數']).fillna(0)
    
    if sort_by == '件數':
        agg_df = agg_df.sort_values(by=['31+件數', '31+比率', '總件數'], ascending=[False, False, False]).head(20).reset_index(drop=True)
    else: 
        agg_df = agg_df.sort_values(by=['31+比率', '31+件數', '總件數'], ascending=[False, False, False]).head(20).reset_index(drop=True)
        
    return agg_df[target_cols]

def generate_bottom_ds_staff(df, start_date, end_date, sort_by='比率'):
    date_mask = (df['立約年月'] >= start_date) & (df['立約年月'] <= end_date)
    group_mask = df['通路群組'].isin(['DS', 'DS行將群組', 'DS行將組'])
    sub_df = df[date_mask & group_mask].copy()
    
    sub_df['據點人員\_clean'] = sub_df['據點人員1'].astype(str).str.strip().str.strip('XxＸｘ')
    sub_df = sub_df[~sub_df['據點人員\_clean'].isin(['', 'nan', 'None'])]
    
    target_cols = ['據點人員', '課別', '31+件數', '31+比率', '總件數']
    if sub_df.empty: return pd.DataFrame(columns=target_cols)
    
    delay_days = pd.to_numeric(sub_df['延遲天數'], errors='coerce').fillna(0)
    sub_df['31+件數'] = (delay_days > 30).astype(int)
    sub_df['總件數'] = 1
    
    agg_df = sub_df.groupby('據點人員\_clean').agg({
        '通路商1': 'first',
        '31+件數': 'sum',
        '總件數': 'sum'
    }).reset_index().rename(columns={'據點人員\_clean': '據點人員', '通路商1': '課別'})
    
    agg_df['31+比率'] = (agg_df['31+件數'] / agg_df['總件數']).fillna(0)
    if sort_by == '件數':
        agg_df = agg_df.sort_values(by=['31+件數', '31+比率', '總件數'], ascending=[False, False, False]).head(20).reset_index(drop=True)
    else:
        agg_df = agg_df.sort_values(by=['31+比率', '31+件數', '總件數'], ascending=[False, False, False]).head(20).reset_index(drop=True)
    return agg_df[target_cols]

def generate_bottom_cs_staff(df, start_date, end_date, sort_by='比率'):
    date_mask = (df['立約年月'] >= start_date) & (df['立約年月'] <= end_date)
    group_mask = df['通路群組'].isin(['CALL CENTER', 'CS水平群組', '加盟通路']) & (~df['據點人員1'].isin(['CS裕富', '祥碩']))
    sub_df = df[date_mask & group_mask].copy()
    
    sub_df['業務員\_clean'] = sub_df['業務員姓名'].astype(str).str.strip().str.strip('XxＸｘ')
    sub_df = sub_df[~sub_df['業務員\_clean'].isin(['', 'nan', 'None'])]
    
    target_cols = ['業務員姓名', '課別', '31+件數', '31+比率', '總件數']
    if sub_df.empty: return pd.DataFrame(columns=target_cols)
    
    delay_days = pd.to_numeric(sub_df['延遲天數'], errors='coerce').fillna(0)
    sub_df['31+件數'] = (delay_days > 30).astype(int)
    sub_df['總件數'] = 1
    
    agg_df = sub_df.groupby('業務員\_clean').agg({
        '據點人員1': 'first',
        '31+件數': 'sum',
        '總件數': 'sum'
    }).reset_index().rename(columns={'業務員\_clean': '業務員姓名', '據點人員1': '課別'})
    
    agg_df['31+比率'] = (agg_df['31+件數'] / agg_df['總件數']).fillna(0)
    if sort_by == '件數':
        agg_df = agg_df.sort_values(by=['31+件數', '31+比率', '總件數'], ascending=[False, False, False]).head(20).reset_index(drop=True)
    else:
        agg_df = agg_df.sort_values(by=['31+比率', '31+件數', '總件數'], ascending=[False, False, False]).head(20).reset_index(drop=True)
    return agg_df[target_cols]

def _fmt_drill_date(v):
    try:
        if pd.isna(v):
            return ""
        if isinstance(v, (pd.Timestamp, datetime)):
            return v.strftime('%Y/%m/%d')
        return str(v)
    except Exception:
        return str(v)

def build_bottom_drill_details(df, start_date, end_date):
    """需關注名單鑽取明細：每組 key -> 31+(延遲>30)案件的審件編號清單。

    回傳結構: {"car": {code: [row...]}, "ds": {staff: [row...]}, "cs": {staff: [row...]}}
    row 欄位: 審件編號/合約編號/延遲天數/欠款始期/立約年月 + 群組識別欄位，皆為字串化安全值。
    篩選條件與 generate_bottom_* 完全一致，確保點列看到的明細與彙總表對得上。
    """
    drill = {"car": {}, "ds": {}, "cs": {}}
    if df is None or df.empty:
        return drill
    try:
        date_mask = (df['立約年月'] >= start_date) & (df['立約年月'] <= end_date)
    except Exception:
        return drill

    def _rows(sub, extra_cols):
        delay = pd.to_numeric(sub.get('延遲天數'), errors='coerce').fillna(0)
        sub = sub.copy()
        sub['_delay_num'] = delay
        sub = sub[sub['_delay_num'] > 30]
        records = []
        for _, r in sub.iterrows():
            item = {
                "審件編號": str(r.get('審件編號', '')) if not pd.isna(r.get('審件編號', '')) else "",
                "合約編號": str(r.get('合約編號', '')) if not pd.isna(r.get('合約編號', '')) else "",
                "延遲天數": str(int(float(r.get('延遲天數', 0)))) if str(r.get('延遲天數', '')).strip() not in ('', 'nan', 'None') else "",
                "欠款始期": str(r.get('欠款始期', '')) if not pd.isna(r.get('欠款始期', '')) else "",
                "立約年月": _fmt_drill_date(r.get('立約年月', '')),
            }
            for c in extra_cols:
                v = r.get(c, '')
                item[c] = "" if pd.isna(v) else str(v)
            records.append(item)
        try:
            records.sort(key=lambda x: float(x.get('延遲天數') or 0), reverse=True)
        except Exception:
            pass
        return records

    # --- 車行 (DS群組 + 中古車業務 + 排除私人買賣/空代碼) ---
    try:
        gm = df['通路群組'].isin(['DS', 'DS行將群組', 'DS行將組'])
        bm = df['業務別'].astype(str).str.strip().isin(['中古車帳款收買', '中古車貸款'])
        sub = df[date_mask & gm & bm].copy()
        if '間接通路商名稱' in sub.columns:
            sub = sub[sub['間接通路商名稱'].astype(str).str.strip() != '私人買賣']
        sub['間接通路商代碼'] = sub['間接通路商代碼'].astype(str).str.strip()
        sub = sub[~sub['間接通路商代碼'].isin(['', 'nan', 'None'])]
        for code, grp in sub.groupby('間接通路商代碼'):
            drill["car"][str(code)] = _rows(grp, ['間接通路商名稱', '撥款對象名稱', '通路商1', '據點人員1'])
    except Exception:
        pass

    # --- DS業務人員 (clean 去 Xx) ---
    try:
        gm = df['通路群組'].isin(['DS', 'DS行將群組', 'DS行將組'])
        sub = df[date_mask & gm].copy()
        sub['據點人員_clean'] = sub['據點人員1'].astype(str).str.strip().str.strip('XxＸｘ')
        sub = sub[~sub['據點人員_clean'].isin(['', 'nan', 'None'])]
        for staff, grp in sub.groupby('據點人員_clean'):
            drill["ds"][str(staff)] = _rows(grp, ['通路商1', '業務員姓名', '間接通路商名稱'])
    except Exception:
        pass

    # --- CS業務人員 (clean 去 Xx) ---
    try:
        gm = df['通路群組'].isin(['CALL CENTER', 'CS水平群組', '加盟通路']) & (~df['據點人員1'].isin(['CS裕富', '祥碩']))
        sub = df[date_mask & gm].copy()
        sub['業務員_clean'] = sub['業務員姓名'].astype(str).str.strip().str.strip('XxＸｘ')
        sub = sub[~sub['業務員_clean'].isin(['', 'nan', 'None'])]
        for staff, grp in sub.groupby('業務員_clean'):
            drill["cs"][str(staff)] = _rows(grp, ['據點人員1', '通路商1', '間接通路商名稱'])
    except Exception:
        pass

    return drill

def export_final_reports(output_file, df_raw, df_cleaned, reports_dict, periods_dict):
    try:
        with pd.ExcelWriter(output_file, engine='openpyxl', datetime_format='yyyy/mm/dd') as writer:
            df_raw.to_excel(writer, sheet_name="逾期明細", index=False)
            df_cleaned.to_excel(writer, sheet_name="資料清洗", index=False)
            for sheet_name, report_df in reports_dict.items():
                report_df.to_excel(writer, sheet_name=sheet_name, index=False)
                worksheet = writer.sheets[sheet_name]
                period_text = periods_dict.get(sheet_name, "")
                if period_text:
                    cell = worksheet.cell(row=1, column=len(report_df.columns) + 2)
                    cell.value, cell.font = period_text, Font(bold=True, color="FF0000")
                for col_idx in [i + 1 for i, col in enumerate(report_df.columns) if '比' in col]:
                    for row_idx in range(2, len(report_df) + 2):
                        worksheet.cell(row=row_idx, column=col_idx).number_format = '0.00%'
    except PermissionError:
        print(f"\\n❌ 錯誤：檔案【{os.path.basename(output_file)}】目前正在被其他程式開啟。")
        raise

def export_backup_report(output_file, df_cleaned, reports_dict, periods_dict):
    try:
        with pd.ExcelWriter(output_file, engine='openpyxl', datetime_format='yyyy/mm/dd') as writer:
            df_cleaned.to_excel(writer, sheet_name="逾期明細", index=False)
            for sheet_name, report_df in reports_dict.items():
                report_df.to_excel(writer, sheet_name=sheet_name, index=False)
                worksheet = writer.sheets[sheet_name]
                period_text = periods_dict.get(sheet_name, "")
                if period_text:
                    cell = worksheet.cell(row=1, column=len(report_df.columns) + 2)
                    cell.value, cell.font = period_text, Font(bold=True, color="FF0000")
                for col_idx in [i + 1 for i, col in enumerate(report_df.columns) if '比' in col]:
                    for row_idx in range(2, len(report_df) + 2):
                        worksheet.cell(row=row_idx, column=col_idx).number_format = '0.00%'
    except PermissionError:
        print(f"\\n❌ 錯誤：檔案【{os.path.basename(output_file)}】目前正在被其他程式開啟。")
        raise

def update_statistics_file(base_path, reports_dict, periods_dict):
    excel, wb = None, None
    try:
        excel = win32.Dispatch("Excel.Application")
        excel.Visible, excel.DisplayAlerts = False, False
        stats_file_path = os.path.join(base_path, STATS_FILE_NAME)
        if not os.path.exists(stats_file_path): return
        wb = excel.Workbooks.Open(stats_file_path)
        
        for prefix in ["CS", "DS", "OA"]:
            general_df = reports_dict.get(prefix)
            if general_df is not None and not general_df.empty:
                data_dict = general_df.set_index('通路商1').to_dict('index')
                for sheet_name, col1_name, col2_name in [(f"{prefix}11+", '>10件數', '>10比率'), (f"{prefix}31+", '>30件數', '>30比率'), (f"{prefix}首六11+", '首六11+件數', '首六11+比率'), (f"{prefix}首六31+", '首六31+件數', '首六31+比率')]:
                    try:
                        if not any(ws.Name == sheet_name for ws in wb.Worksheets): continue
                        ws_target = wb.Worksheets(sheet_name)
                        ws_target.Range("B:C").Insert(Shift=-4161)
                        ws_target.Columns("D:E").Copy()
                        ws_target.Columns("B:C").PasteSpecial(Paste=-4122)
                        excel.CutCopyMode = False
                        ws_target.Range("B1:C1").Merge()
                        d1_val = ws_target.Range("D1").Value
                        ws_target.Range("B1").Value = (datetime(d1_val.year, d1_val.month, d1_val.day) + timedelta(days=7)).strftime('%Y/%m/%d') if isinstance(d1_val, pywintypes.TimeType) or isinstance(d1_val, datetime) else d1_val
                        ws_target.Range("B1").HorizontalAlignment = -4108
                        ws_target.Range("B2").Value, ws_target.Range("C2").Value = ws_target.Range("D2").Value, ws_target.Range("E2").Value
                        last_row = ws_target.Cells(ws_target.Rows.Count, "A").End(-4162).Row
                        if last_row > 1:
                            for r_idx, row_val in enumerate(ws_target.Range(f"A2:A{last_row}").Value):
                                if row_val[0] and str(row_val[0]).strip() in data_dict:
                                    row_data = data_dict[str(row_val[0]).strip()]
                                    ws_target.Cells(r_idx + 2, 2).Value, ws_target.Cells(r_idx + 2, 3).Value = row_data[col1_name], row_data[col2_name]
                    except Exception: pass
            
            bad_df = reports_dict.get(f"{prefix}呆帳")
            if bad_df is not None and not bad_df.empty:
                try:
                    sheet_name = f"{prefix}一年以上呆帳"
                    if not any(ws.Name == sheet_name for ws in wb.Worksheets): continue
                    bad_data_dict = bad_df.set_index('通路商1').to_dict('index')
                    ws_target = wb.Worksheets(sheet_name)
                    ws_target.Range("B:D").Insert(Shift=-4161)
                    ws_target.Columns("E:G").Copy()
                    ws_target.Columns("B:D").PasteSpecial(Paste=-4122)
                    excel.CutCopyMode = False
                    ws_target.Range("B1:D1").Merge()
                    e1_val = ws_target.Range("E1").Value
                    if isinstance(e1_val, pywintypes.TimeType) or isinstance(e1_val, datetime): ws_target.Range("B1").Value = (datetime(e1_val.year, e1_val.month, e1_val.day) + timedelta(days=7)).strftime('%Y/%m/%d')
                    ws_target.Range("B2:D2").Merge()
                    matches = re.findall(r'(\d{4}/\d{2})/\d{2}', periods_dict.get(f"{prefix}呆帳", ""))
                    if len(matches) == 2: ws_target.Range("B2").Value = f"{matches[0]}-{matches}"
                    ws_target.Range("B1").HorizontalAlignment, ws_target.Range("B2").HorizontalAlignment = -4108, -4108
                    ws_target.Range("B3").Value, ws_target.Range("C3").Value, ws_target.Range("D3").Value = "30+", "呆帳", "逾+呆"
                    last_row = ws_target.Cells(ws_target.Rows.Count, "A").End(-4162).Row
                    if last_row >= 4:
                        for r_idx, row_val in enumerate(ws_target.Range(f"A4:A{last_row}").Value):
                            if row_val[0] and str(row_val[0]).strip() in bad_data_dict:
                                row_data = bad_data_dict[str(row_val[0]).strip()]
                                ws_target.Cells(r_idx + 4, 2).Value, ws_target.Cells(r_idx + 4, 3).Value, ws_target.Cells(r_idx + 4, 4).Value = row_data['30+逾期比'], row_data['呆帳比'], row_data['(逾+呆)比']
                except Exception: pass
        bottom_sheets = ["BOTTOM20車行(件數)", "BOTTOM20車行(比率)", "BOTTOM DS業務人員", "BOTTOM CS業務人員", "BOTTOM DS業務人員(件數)", "BOTTOM CS業務人員(件數)"]
        for b_name in bottom_sheets:
            b_df = reports_dict.get(b_name)
            if b_df is not None and not b_df.empty:
                try:
                    ws_b = None
                    for s in wb.Worksheets:
                        if s.Name == b_name:
                            ws_b = s
                            break
                    if ws_b is None:
                        ws_b = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
                        ws_b.Name = b_name
                    
                    ws_b.Cells.Clear()
                    for c_idx, c_name in enumerate(b_df.columns, 1):
                        cell = ws_b.Cells(1, c_idx)
                        cell.Value = c_name
                        cell.Font.Bold = True
                    for r_idx, r_row in enumerate(b_df.values, 2):
                        for c_idx, val in enumerate(r_row, 1):
                            cell = ws_b.Cells(r_idx, c_idx)
                            cell.Value = val
                            if '比' in b_df.columns[c_idx - 1]:
                                cell.NumberFormat = "0.00%"
                    p_text = periods_dict.get(b_name, "")
                    p_cell = ws_b.Cells(1, len(b_df.columns) + 2)
                    p_cell.Value = p_text
                    p_cell.Font.Bold = True
                    p_cell.Font.Color = 255
                    ws_b.Columns.AutoFit()
                except Exception as e:
                    print(f"⚠️ 更新 {b_name} 至通路統計表時發生問題: {e}")
        wb.Save()
    finally:
        if wb: wb.Close(SaveChanges=False)
        if excel: excel.Quit()

def export_sorted_attachment(df_target, report_type, group_filter, sort_list, sort_col1, sort_col2, output_cols, base_path):
    df_attach = df_target[df_target['通路群組'].isin(group_filter)].copy()
    if df_attach.empty: return None
    
    for c in output_cols:
        if c not in df_attach.columns: df_attach[c] = ""
    df_attach = df_attach[output_cols]
    
    order_dict = {val: i for i, val in enumerate(sort_list)}
    df_attach['\_sort_key'] = df_attach[sort_col1].map(lambda x: order_dict.get(x, 9999))
    df_attach['延遲天數\_num'] = pd.to_numeric(df_attach['延遲天數'], errors='coerce').fillna(0)
    
    df_attach = df_attach.sort_values(by=['\_sort_key', sort_col2, '延遲天數\_num'], ascending=[True, True, False])
    df_attach = df_attach.drop(columns=['\_sort_key', '延遲天數\_num'])
    
    file_path = os.path.join(base_path, f"{report_type}11+明細.xlsx")
    with pd.ExcelWriter(file_path, engine='openpyxl', datetime_format='yyyy/mm/dd') as writer:
        df_attach.to_excel(writer, sheet_name='工作表1', index=False)
        ws = writer.sheets['工作表1']
        for row in ws.iter_rows(min_row=1, max_row=1):
            for cell in row:
                cell.font = Font(bold=True)
    print(f"  - 成功產出明細附件: {file_path}")
    return file_path

def extract_excel_history(file_path):
    all_data = {}
    if not os.path.exists(file_path): 
        print("⚠️ 警告：找不到通路統計表，跳過歷史資料擷取。")
        return all_data

    xls = pd.ExcelFile(file_path)
    
    for prefix in ['DS', 'CS', 'OA']:
        channel_data = {}
        for metric in ['11+', '31+', '首六11+', '首六31+']:
            sheet_name = f"{prefix}{metric}"
            if sheet_name in xls.sheet_names:
                df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
                if len(df) < 3: continue 
                
                dates, ratio_cols, count_cols = [], [], []
                for c in range(1, len(df.columns)):
                    val_row1 = str(df.iloc[1,c]).strip()
                    if '比' in val_row1:
                        date_val = str(df.iloc[0, c]).strip()
                        if date_val == 'nan' or not date_val: date_val = str(df.iloc[0, c-1]).strip()
                        if date_val and date_val != 'nan':
                            if ' ' in date_val: date_val = date_val.split()[0]
                            dates.append(date_val)
                            ratio_cols.append(c)
                            count_cols.append(c-1)
                
                if not dates: continue
                branches = [b for b in df.iloc[2:, 0].dropna().astype(str) if not any(k in b for k in ['均', '平', '前月'])]
                
                matrix_ratio, matrix_count = [], []
                for b in branches:
                    try: row_idx = df[df[0] == b].index[0]
                    except IndexError: continue
                    r_data = [pd.to_numeric(df.iloc[row_idx, rc], errors='coerce') for rc in ratio_cols]
                    c_data = [pd.to_numeric(df.iloc[row_idx, cc], errors='coerce') for cc in count_cols]
                    matrix_ratio.append([float(x) if not pd.isna(x) else 0.0 for x in r_data])
                    matrix_count.append([int(x) if not pd.isna(x) else 0 for x in c_data])
                
                channel_data[metric] = {"dates": dates, "branches": branches, "matrix_ratio": matrix_ratio, "matrix_count": matrix_count}
        
        sheet_name = f"{prefix}一年以上呆帳"
        if sheet_name in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
            if len(df) >= 4:
                dates, start_cols = [], []
                for c in range(1, len(df.columns)):
                    if str(df.iloc[2, c]).strip() == '30+':
                        date_val = str(df.iloc[0, c]).strip()
                        if date_val == 'nan' or not date_val: date_val = str(df.iloc[0, c-1]).strip() if c>0 else 'nan'
                        if date_val and date_val != 'nan':
                            dates.append(date_val)
                            start_cols.append(c)
                
                if dates:
                    branches = [b for b in df.iloc[3:, 0].dropna().astype(str) if not any(k in b for k in ['均', '平', '前月'])]
                    for sub_metric, offset in [('30+逾期比', 0), ('呆帳比', 1), ('(逾+呆)比', 2)]:
                        matrix_ratio, matrix_count = [], []
                        for b in branches:
                            try: row_idx = df[df[0] == b].index[0]
                            except IndexError: continue
                            r_data = [pd.to_numeric(df.iloc[row_idx, sc + offset], errors='coerce') for sc in start_cols]
                            matrix_ratio.append([float(x) if not pd.isna(x) else 0.0 for x in r_data])
                            matrix_count.append([-1 for _ in r_data])
                            
                        channel_data[sub_metric] = {"dates": dates, "branches": branches, "matrix_ratio": matrix_ratio, "matrix_count": matrix_count}
                        
        if channel_data:
            all_data[prefix] = channel_data
            
    return all_data

def generate_combined_dashboard(reports_dict, base_path, today_str, drill_data=None):
    metrics_list = ['>10比率', '>30比率', '首六11+比率', '首六31+比率']
    thresholds_ds = {'>10比率': 0.025, '>30比率': 0.010, '首六11+比率': 0.010, '首六31+比率': 0.005}
    thresholds_cs = {'>10比率': 0.030, '>30比率': 0.015, '首六11+比率': 0.015, '首六31+比率': 0.0075}
    
    obs_channels = {}
    for prefix in ['DS', 'CS']:
        df = reports_dict.get(prefix)
        if df is None or df.empty: 
            obs_channels[prefix] = f"""
            <div class='channel-container'>
                <h3 class='channel-title'>{prefix} 體系</h3>
                <p style='color:#7f8c8d; text-align:center;'>尚無資料</p>
            </div>
            """
            continue
            
        active_thresholds = thresholds_cs if prefix == 'CS' else thresholds_ds
        branch_violations = {}
        
        for _, row in df.iterrows():
            branch = str(row['通路商1']).strip()
            if branch in ['合計'] or '均' in branch or '平' in branch or '前月' in branch:
                continue
            
            violations = {}
            total_violations = 0
            for metric in metrics_list:
                val = row.get(metric, 0)
                limit = active_thresholds[metric]
                if val >= limit:
                    violations[metric] = f"{val*100:.2f}%"
                    total_violations += 1
            if total_violations > 0:
                branch_violations[branch] = (total_violations, violations)
                
        sorted_branches = sorted(branch_violations.items(), key=lambda x: x[1][0], reverse=True)
        
        if not sorted_branches:
            obs_channels[prefix] = f"""
            <div class='channel-container'>
                <h3 class='channel-title'>{prefix} 體系</h3>
                <div style="padding: 15px; background: #e8f8f5; border-radius: 6px; text-align: center; color: #27ae60; font-weight: bold;">
                    本週無任何據點超標 🎉
                </div>
            </div>
            """
            continue
            
        table_headers = f"<th style='background-color: #34495e; color: white;'>{prefix} 體系</th>"
        for b_name, (count, _) in sorted_branches:
            table_headers += f"<th style='background-color: #34495e; color: white;'>{b_name}<br><span style='font-size:12px; color:#f5b041;'>(超標 {count} 項)</span></th>"
        
        table_rows = ""
        for metric in metrics_list:
            row_cells = f"<td style='background-color: #ecf0f1; font-weight: bold; color: #2c3e50;'>{metric}</td>"
            for b_name, (_, viols) in sorted_branches:
                val = viols.get(metric, "")
                if val:
                    row_cells += f"<td style='background-color: #FDE8E8; color: #9B1C1C;'>{val}</td>"
                else:
                    row_cells += "<td>-</td>"
            table_rows += f"<tr>{row_cells}</tr>"
            
        obs_channels[prefix] = f"""
        <div class='channel-container'>
            <h3 class='channel-title'>{prefix} 體系</h3>
            <div style="overflow-x: auto;">
                <table class="grid-table">
                    <thead><tr>{table_headers}</tr></thead>
                    <tbody>{table_rows}</tbody>
                </table>
            </div>
        </div>
        """

    import html as _html

    def render_clean_bottom_table(df_target, drill_group=""):
        if df_target is None or df_target.empty:
            return "<p style='color:#7f8c8d; text-align:center;'>尚無資料</p>"
        headers = "".join(f"<th>{c}</th>" for c in df_target.columns)
        rows_html = ""
        for row in df_target.values:
            key_val = "" if pd.isna(row[0]) else str(row[0])
            key_esc = _html.escape(key_val, quote=True)
            cells = ""
            for idx, val in enumerate(row):
                col_name = df_target.columns[idx]
                if '比率' in col_name or '比' in col_name:
                    try:
                        cells += f"<td>{float(val)*100:.2f}%</td>"
                    except Exception:
                        cells += f"<td>{val}</td>"
                else:
                    cells += f"<td>{val}</td>"
            rows_html += (
                f"<tr class='drill-row' data-group='{drill_group}' data-key=\"{key_esc}\" "
                f"onclick=\"showDrill('{drill_group}', this.getAttribute('data-key'))\" "
                f"title='點擊查看31+審件編號明細'>{cells}</tr>"
            )

        return f"""
        <div style="overflow-x: auto;">
            <table class="grid-table drill-table">
                <thead><tr>{headers}</tr></thead>
                <tbody>{rows_html}</tbody>
            </table>
        </div>
        """
    bottom_sections = {
        "DS-車行(以件數計)": render_clean_bottom_table(reports_dict.get("BOTTOM20車行(件數)"), "car"),
        "DS-車行(以比率計)": render_clean_bottom_table(reports_dict.get("BOTTOM20車行(比率)"), "car"),
        "DS-業務人員": render_clean_bottom_table(reports_dict.get("BOTTOM DS業務人員"), "ds"),
        "CS-業務人員": render_clean_bottom_table(reports_dict.get("BOTTOM CS業務人員"), "cs"),
        "DS-業務人員(以件數計)": render_clean_bottom_table(reports_dict.get("BOTTOM DS業務人員(件數)"), "ds"),
        "CS-業務人員(以件數計)": render_clean_bottom_table(reports_dict.get("BOTTOM CS業務人員(件數)"), "cs")
    }
    if drill_data is None:
        drill_data = {"car": {}, "ds": {}, "cs": {}}
    drill_json_str = json.dumps(drill_data, ensure_ascii=False).replace("</", "<\\/")
    
    stats_file_path = os.path.join(base_path, STATS_FILE_NAME)
    json_data = extract_excel_history(stats_file_path)
    
    js_options_channel = ""
    json_str = "{}"
    if json_data:
        js_options_channel = "".join(f'<option value="{k}">{k}</option>' for k in json_data.keys())
        json_str = json.dumps(json_data, ensure_ascii=False)
    else:
        print("⚠️ 警告：無法載入歷史資料，熱力圖將無法顯示。")
        
    html_content = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="utf-8">
        <title>TAC各據點一年內移動平均逾期</title>
        <script src="https://cdn.plot.ly/plotly-2.24.1.min.js"></script>
        <style>
            body {{ font-family: 'Calibri', 'Microsoft JhengHei', sans-serif; background: #f0f2f5; margin: 0; padding: 20px; }}
            .container {{ max-width: 1400px; margin: 0 auto; }}
            .main-title {{ text-align: center; color: #2c3e50; font-weight: 900; margin-bottom: 25px; font-size: 28px; }}
            
            .nav-tabs {{ display: flex; justify-content: center; gap: 10px; margin-bottom: 25px; flex-wrap: wrap; }}
            .tab-btn {{ padding: 12px 24px; font-size: 16px; font-weight: bold; border: none; border-radius: 6px; cursor: pointer; background: #e2e8f0; color: #475569; transition: all 0.3s ease; }}
            .tab-btn.active {{ background: #2c3e50; color: white; box-shadow: 0 4px 10px rgba(0,0,0,0.15); }}
            
            .page-view {{ display: none; background: white; padding: 30px; border-radius: 10px; box-shadow: 0 4px 15px rgba(0,0,0,0.08); margin-bottom: 30px; }}
            .page-view.active {{ display: block; }}
            
            .section-title {{ text-align: center; margin-bottom: 25px; font-weight: 900; }}
            
            .grid-table {{ width: 100%; border-collapse: collapse; margin-top: 10px; box-shadow: 0 2px 5px rgba(0,0,0,0.05); }}
            .grid-table th, .grid-table td {{ padding: 12px 15px; text-align: center; border: 1px solid #dcdde1; min-width: 90px; }}
            .grid-table th {{ background-color: #34495e; color: white; font-size: 15px; font-weight: bold; }}
            .grid-table td {{ font-size: 14px; background-color: #ffffff; color: #2c3e50; }}
            .grid-table tr:hover td {{ background-color: #f8fafc; }}

            .channel-container {{ margin-bottom: 30px; }}
            .channel-title {{ color: #2c3e50; border-left: 5px solid #3498db; padding-left: 10px; margin-bottom: 15px; font-size: 20px; }}

            #page1 .grid-table td {{
                font-weight: bold;
                font-size: 1.3em;
            }}
            #page1 .grid-table td:first-child {{
                font-weight: bold;
                font-size: 1.0em;
            }}
            #page1 .grid-table td[style*="color: #9B1C1C"] {{
                background-color: #FDE8E8;
                color: #9B1C1C;
                font-weight: bold;
            }}

            #page2 .grid-table td {{
                font-weight: bold;
                font-size: 1.3em;
            }}
            #page2 .drill-row {{ cursor: pointer; }}
            #page2 .drill-row:hover td {{ background-color: #fef9e7; }}
            .drill-modal {{ display: none; position: fixed; z-index: 9999; left: 0; top: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.45); }}
            .drill-modal-content {{ background: #fff; margin: 6% auto; padding: 0; border-radius: 10px; width: 90%; max-width: 900px; max-height: 80%; display: flex; flex-direction: column; box-shadow: 0 8px 30px rgba(0,0,0,0.3); }}
            .drill-modal-header {{ padding: 14px 20px; background: #2c3e50; color: #fff; border-radius: 10px 10px 0 0; display: flex; justify-content: space-between; align-items: center; }}
            .drill-modal-body {{ padding: 15px 20px; overflow: auto; }}
            .drill-close {{ cursor: pointer; font-size: 22px; font-weight: bold; }}
            .drill-table {{ width: 100%; border-collapse: collapse; }}
            .drill-table th, .drill-table td {{ border: 1px solid #dcdde1; padding: 8px 10px; text-align: center; font-size: 14px; }}
            .drill-table th {{ background: #34495e; color: #fff; }}

            .control-panel {{ background: #f8f9fa; padding: 15px; border-radius: 8px; border: 1px solid #e9ecef; display: flex; gap: 20px; justify-content: center; flex-wrap: wrap; margin-bottom: 20px; }}
            .control-group {{ display: flex; flex-direction: column; }}
            .control-group label {{ font-size: 15px; color: #333; margin-bottom: 5px; font-weight: bold; }}
            .control-group select {{ padding: 8px; border: 1px solid #ccc; border-radius: 4px; font-size: 15px; font-weight: bold; font-family: 'Calibri', 'Microsoft JhengHei'; }}
            
            .heatmap-block {{ background: white; border-radius: 8px; padding: 15px; overflow-x: auto; width: 100%; box-sizing: border-box; border: 1px solid #e9ecef; margin-bottom: 25px; }}
            .sub-title {{ color: #2c3e50; border-left: 5px solid #2980b9; padding-left: 10px; margin: 15px 0 10px 0; font-size: 18px; }}
        </style>
    </head>
    <body>
        <div class="container">
            <h1 class="main-title">TAC各據點一年內移動平均逾期</h1>
            <div class="nav-tabs">
                <button class="tab-btn active" onclick="switchMainPage(1)">1) 當週通路逾期觀察名單</button>
                <button class="tab-btn" onclick="switchMainPage(2)">2) 需關注名單專區</button>
                <button class="tab-btn" onclick="switchMainPage(3)">3) 歷史趨勢熱力圖</button>
            </div>
            
            <div id="page1" class="page-view active">
                <h2 class="section-title" style="color: #c0392b;">🚨 當週通路逾期觀察名單 ({datetime.now().strftime("%Y/%m/%d")})</h2>
                {obs_channels.get('DS', '')}
                {obs_channels.get('CS', '')}
            </div>

            <div id="page2" class="page-view">
                <h2 class="section-title" style="color: #d35400;">🎯 2) 需關注名單專區 (31+ 逾期排行)</h2>
                <p style="text-align:center; color:#7f8c8d;">💡 點擊任一列可查看該名單 31+ (延遲&gt;30天) 案件的審件編號明細</p>
                <div class="control-panel">
                    <div class="control-group">
                        <label>關注項目切換選單</label>
                        <select id="bottomSelect" onchange="toggleBottomView()">
                            <option value="DS-車行(以件數計)" selected>DS-車行(以件數計)</option>
                            <option value="DS-車行(以比率計)">DS-車行(以比率計)</option>
                            <option value="DS-業務人員">DS-業務人員(以比率計)</option>
                            <option value="CS-業務人員">CS-業務人員(以比率計)</option>
                            <option value="DS-業務人員(以件數計)">DS-業務人員(以件數計)</option>
                            <option value="CS-業務人員(以件數計)">CS-業務人員(以件數計)</option>
                        </select>
                    </div>
                </div>
                <div id="sec_bottom_dealers_count">
                    <h4 style="color: #2c3e50; border-left: 4px solid #f39c12; padding-left: 8px;">🚗 DS - 車行 (以件數計 / 31+ 逾期排行 TOP 20)</h4>
                    {bottom_sections.get("DS-車行(以件數計)", "")}
                </div>
                <div id="sec_bottom_dealers_ratio" style="display: none;">
                    <h4 style="color: #2c3e50; border-left: 4px solid #f39c12; padding-left: 8px;">🚗 DS - 車行 (以比率計 / 31+ 逾期排行 TOP 20)</h4>
                    {bottom_sections.get("DS-車行(以比率計)", "")}
                </div>
                <div id="sec_bottom_ds_staff" style="display: none;">
                    <h4 style="color: #2c3e50; border-left: 4px solid #f39c12; padding-left: 8px;">👔 DS - 業務人員 (以比率計 / 31+ 逾期排行 TOP 20)</h4>
                    {bottom_sections.get("DS-業務人員", "")}
                </div>
                <div id="sec_bottom_cs_staff" style="display: none;">
                    <h4 style="color: #2c3e50; border-left: 4px solid #f39c12; padding-left: 8px;">📞 CS - 業務人員 (以比率計 / 31+ 逾期排行 TOP 20)</h4>
                    {bottom_sections.get("CS-業務人員", "")}
                </div>
                <div id="sec_bottom_ds_staff_count" style="display: none;">
                    <h4 style="color: #2c3e50; border-left: 4px solid #f39c12; padding-left: 8px;">👔 DS - 業務人員 (以件數計 / 31+ 逾期排行 TOP 20)</h4>
                    {bottom_sections.get("DS-業務人員(以件數計)", "")}
                </div>
                <div id="sec_bottom_cs_staff_count" style="display: none;">
                    <h4 style="color: #2c3e50; border-left: 4px solid #f39c12; padding-left: 8px;">📞 CS - 業務人員 (以件數計 / 31+ 逾期排行 TOP 20)</h4>
                    {bottom_sections.get("CS-業務人員(以件數計)", "")}
                </div>
                <div id="drillModal" class="drill-modal" onclick="if(event.target===this) closeDrill()">
                    <div class="drill-modal-content">
                        <div class="drill-modal-header">
                            <span id="drillTitle" style="font-weight:bold;">31+ 明細</span>
                            <span class="drill-close" onclick="closeDrill()">&times;</span>
                        </div>
                        <div class="drill-modal-body">
                            <div style="margin-bottom:10px;">
                                <button onclick="copyDrillNos()" style="padding:6px 14px; cursor:pointer;">複製審件編號</button>
                                <span id="drillCount" style="margin-left:12px; color:#555;"></span>
                            </div>
                            <div id="drillBody"></div>
                        </div>
                    </div>
                </div>
            </div>

            <div id="page3" class="page-view">
                <h2 class="section-title" style="color: #2c3e50;">📈 一年移動平均逾期 歷史趨勢熱力圖</h2>
                <div class="control-panel">
                    <div class="control-group">
                        <label>通路選擇</label>
                        <select id="channelSelect" onchange="initDateDropdowns()">
                            {js_options_channel}
                        </select>
                    </div>
                    <div class="control-group">
                        <label>開始日期(最新)</label>
                        <select id="startDate" onchange="renderAllHeatmaps()"></select>
                    </div>
                    <div class="control-group">
                        <label>結束日期(最舊)</label>
                        <select id="endDate" onchange="renderAllHeatmaps()"></select>
                    </div>
                </div>
                <div class="heatmap-block">
                    <h3 class="sub-title">📌 指標 1：一年內 11+ 移動平均逾期</h3>
                    <div id="chart_11"></div>
                </div>
                <div class="heatmap-block">
                    <h3 class="sub-title">📌 指標 2：一年內 31+ 移動平均逾期</h3>
                    <div id="chart_31"></div>
                </div>
                <div class="heatmap-block">
                    <h3 class="sub-title">📌 指標 3：首六 11+ 移動平均逾期</h3>
                    <div id="chart_s6_11"></div>
                </div>
                <div class="heatmap-block">
                    <h3 class="sub-title">📌 指標 4：首六 31+ 移動平均逾期</h3>
                    <div id="chart_s6_31"></div>
                </div>
            </div>
        </div>
        <script>
            function switchMainPage(pageIdx) {{
                document.querySelectorAll('.tab-btn').forEach((btn, idx) => {{
                    btn.classList.toggle('active', (idx + 1) === pageIdx);
                }});
                document.querySelectorAll('.page-view').forEach((page, idx) => {{
                    page.classList.toggle('active', (idx + 1) === pageIdx);
                }});
                
                if (pageIdx === 3) {{
                    setTimeout(() => {{ initDateDropdowns(); }}, 50);
                }}
            }}
            
            function toggleBottomView() {{
                const val = document.getElementById('bottomSelect').value;
                document.getElementById('sec_bottom_dealers_count').style.display = (val === 'DS-車行(以件數計)') ? 'block' : 'none';
                document.getElementById('sec_bottom_dealers_ratio').style.display = (val === 'DS-車行(以比率計)') ? 'block' : 'none';
                document.getElementById('sec_bottom_ds_staff').style.display = (val === 'DS-業務人員') ? 'block' : 'none';
                document.getElementById('sec_bottom_cs_staff').style.display = (val === 'CS-業務人員') ? 'block' : 'none';
                document.getElementById('sec_bottom_ds_staff_count').style.display = (val === 'DS-業務人員(以件數計)') ? 'block' : 'none';
                document.getElementById('sec_bottom_cs_staff_count').style.display = (val === 'CS-業務人員(以件數計)') ? 'block' : 'none';
            }}

            const drillData = {drill_json_str};
            let _lastDrillNos = [];
            function escHtml(s) {{
                return String(s ?? '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
            }}
            function showDrill(group, key) {{
                const titleMap = {{car: '車行', ds: 'DS業務人員', cs: 'CS業務人員'}};
                const rows = (drillData[group] && drillData[group][key]) || [];
                _lastDrillNos = rows.map(r => r['審件編號']).filter(Boolean);
                document.getElementById('drillTitle').textContent = `31+ 明細｜${{titleMap[group] || group}}：${{key}}（${{rows.length}}件）`;
                document.getElementById('drillCount').textContent = `共 ${{rows.length}} 件 31+ 案件，僅列延遲>30天`;
                const body = document.getElementById('drillBody');
                if (!rows.length) {{
                    body.innerHTML = '<p style="color:#888; text-align:center;">此名單無 31+ (延遲>30天) 明細</p>';
                }} else {{
                    const cols = Object.keys(rows[0]);
                    let h = '<div style="overflow-x:auto;"><table class="drill-table"><thead><tr>' + cols.map(c => `<th>${{escHtml(c)}}</th>`).join('') + '</tr></thead><tbody>';
                    rows.forEach(r => {{
                        h += '<tr>' + cols.map(c => `<td>${{escHtml(r[c])}}</td>`).join('') + '</tr>';
                    }});
                    h += '</tbody></table></div>';
                    body.innerHTML = h;
                }}
                document.getElementById('drillModal').style.display = 'block';
            }}
            function closeDrill() {{
                document.getElementById('drillModal').style.display = 'none';
            }}
            function copyDrillNos() {{
                if (!_lastDrillNos.length) {{ alert('無可複製的審件編號'); return; }}
                const txt = _lastDrillNos.join('\\n');
                if (navigator.clipboard && navigator.clipboard.writeText) {{
                    navigator.clipboard.writeText(txt).then(() => alert(`已複製 ${{_lastDrillNos.length}} 筆審件編號`), () => alert('複製失敗，請手動選取'));
                }} else {{
                    const ta = document.createElement('textarea');
                    ta.value = txt; document.body.appendChild(ta); ta.select();
                    try {{ document.execCommand('copy'); alert(`已複製 ${{_lastDrillNos.length}} 筆審件編號`); }} catch(e) {{ alert('複製失敗'); }}
                    document.body.removeChild(ta);
                }}
            }}
            document.addEventListener('keydown', (e) => {{ if (e.key === 'Escape') closeDrill(); }});
            
            const dbData = {json_str};
            
            function initDateDropdowns() {{
                const channel = document.getElementById('channelSelect').value;
                if (!dbData[channel] || !dbData[channel]['11+']) return;
                
                const datesNewToOld = dbData[channel]['11+'].dates;
                
                const startSelect = document.getElementById('startDate');
                const endSelect = document.getElementById('endDate');
                startSelect.innerHTML = ''; endSelect.innerHTML = '';
                
                datesNewToOld.forEach((d) => {{
                    startSelect.appendChild(new Option(d, d));
                    endSelect.appendChild(new Option(d, d));
                }});
                
                startSelect.selectedIndex = 0; 
                endSelect.selectedIndex = Math.min(datesNewToOld.length - 1, 11);

                renderAllHeatmaps();
            }}

            function renderSingleMetric(channel, metric, chartDivId) {{
                const chartDiv = document.getElementById(chartDivId);
                if (!dbData[channel] || !dbData[channel][metric]) {{
                    chartDiv.innerHTML = '<p style="text-align:center;color:#888;">此通路無此指標數據</p>';
                    return;
                }}
                const dataObj = dbData[channel][metric];
                
                const allDates = dataObj.dates;
                const startVal = document.getElementById('startDate').value;
                const endVal = document.getElementById('endDate').value;
                
                let startIdx = allDates.indexOf(startVal);
                let endIdx = allDates.indexOf(endVal);

                if (startIdx === -1 || endIdx === -1 || startIdx > endIdx) {{
                    startIdx = 0;
                    endIdx = Math.min(allDates.length - 1, 11);
                }}

                const filteredDates = allDates.slice(startIdx, endIdx + 1);
                const filteredMatrixRatio = dataObj.matrix_ratio.map(row => row.slice(startIdx, endIdx + 1));
                const filteredMatrixCount = dataObj.matrix_count.map(row => row.slice(startIdx, endIdx + 1));
                const originalBranches = dataObj.branches;
                
                let limit = 0.05; 
                if (channel === 'CS') {{
                    if (metric === '11+') limit = 0.030;      
                    else if (metric === '31+') limit = 0.015; 
                    else if (metric === '首六11+') limit = 0.015;                         
                    else if (metric === '首六31+') limit = 0.0075;                        
                }} else {{
                    if (metric === '11+') limit = 0.025;      
                    else if (metric === '31+') limit = 0.010; 
                    else if (metric === '首六11+') limit = 0.010;                         
                    else if (metric === '首六31+') limit = 0.005;                         
                }}
                
                let finalYLabels = [];
                let finalZValues = [];
                let finalText = [];

                let totalRowData = null;
                let branchRows = [];

                originalBranches.forEach((b, idx) => {{
                    if (b === '合計') {{
                        totalRowData = {{
                            y: '合計',
                            ratio: filteredMatrixRatio[idx],
                            count: filteredMatrixCount[idx]
                        }};
                    }} else {{
                        branchRows.push({{
                            y: b,
                            ratio: filteredMatrixRatio[idx],
                            count: filteredMatrixCount[idx]
                        }});
                    }}
                }});

                branchRows.reverse();
                
                if (totalRowData) {{
                    branchRows.push(totalRowData);
                }}
                
                let currentMaxRatio = limit;
                branchRows.forEach(row => {{
                    if (row.y !== '合計') {{
                        row.ratio.forEach(val => {{
                            if (val > currentMaxRatio) currentMaxRatio = val;
                        }});
                    }}
                }});
                let redMaxBound = Math.max(currentMaxRatio, limit * 1.5);

                branchRows.forEach(row => {{
                    finalYLabels.push(row.y);
                    let zRow = [];
                    let textRow = [];
                    for (let j = 0; j < row.ratio.length; j++) {{
                        let rVal = row.ratio[j];
                        let ratio = (rVal * 100).toFixed(2) + "%";
                        let count = row.count[j];
                        let displayText = count === -1 || count === 0 ? ratio : ratio + " (" + count + ")";
                        
                        let fontColor = '#ffffff';
                        if (row.y === '合計') {{
                            zRow.push(-1); // Special value for solid blue color
                        }} else {{
                            let normVal = 0.0;
                            if (rVal < limit) {{
                                // 二色版：未超標一律綠色系，越接近limit綠色越深 (norm 0→0.75)
                                normVal = (limit > 0) ? (rVal / limit) * 0.75 : 0.0;
                                fontColor = (rVal < limit * 0.55) ? '#000000' : '#ffffff';
                            }} else {{
                                // 二色版：踩線即正紅 (norm 0.80)，超標越多越深紅 (norm→1.0)；紅色系一律白字
                                let overRatio = (redMaxBound > limit) ? ((rVal - limit) / (redMaxBound - limit)) : 0.0;
                                overRatio = Math.min(1.0, overRatio);
                                normVal = 0.80 + overRatio * 0.20;
                                fontColor = '#ffffff';
                            }}
                            zRow.push(normVal);
                        }}
                        textRow.push(`<span style="color:${{fontColor}};">${{displayText}}</span>`);
                    }}
                    finalZValues.push(zRow);
                    finalText.push(textRow);
                }});

                const trace = {{
                    x: filteredDates,
                    y: finalYLabels,
                    z: finalZValues,
                    text: finalText,
                    type: 'heatmap',
                    zauto: false, zmin: -1, zmax: 1.0,
                    colorscale: [
                        // 二色版：綠(未超標漸層 norm 0→0.75) / 紅(超標漸層 norm 0.80→1.0)
                        // 注意 zmin=-1,zmax=1，色階=(norm+1)/2：norm 0→0.50，norm 0.75→0.875，norm 0.80→0.90
                        [0.0, '#2B6CB0'],   // 合計列專用深藍 (z=-1)
                        [0.50, '#E8F5E9'],  // ratio 0%：最淺綠
                        [0.6875, '#A5D6A7'],// ratio 50% limit：淺綠
                        [0.80, '#2E7D32'],  // ratio 80% limit：中綠
                        [0.870, '#1B5E20'], // limit前一刻：最深綠
                        [0.876, '#FFCDD2'], // 分界淺紅開始 (norm 0.75附近過渡)
                        [0.90, '#FF0000'],  // 正紅 =limit (norm 0.80)
                        [0.95, '#C62828'],  // 超標加深：暗紅
                        [1.0, '#7F0000']    // 遠超標：深酒紅
                    ],
                    showscale: false,
                    texttemplate: "%{{text}}",
                    textfont: {{ size: 14, family: "Calibri, Microsoft JhengHei", weight: "bold" }},
                    hovertemplate: "<b>日期:</b> %{{x}}<br><b>據點:</b> %{{y}}<br><b>比例(件數):</b> %{{text}}<extra></extra>"
                }};

                const dynamicWidth = Math.max(800, filteredDates.length * 110 + 200);
                const layout = {{
                    font: {{ family: 'Calibri, Microsoft JhengHei', size: 15, weight: 'bold' }},
                    width: dynamicWidth,
                    height: Math.max(260, finalYLabels.length * 35 + 80),
                    xaxis: {{ title: '', tickangle: -45, side: 'top', type: 'category' }},
                    yaxis: {{ automargin: true, dtick: 1 }},
                    margin: {{ l: 140, r: 40, t: 70, b: 20 }}
                }};

                Plotly.newPlot(chartDivId, [trace], layout);
            }}

            function renderAllHeatmaps() {{
                const channel = document.getElementById('channelSelect').value;
                renderSingleMetric(channel, '11+', 'chart_11');
                renderSingleMetric(channel, '31+', 'chart_31');
                renderSingleMetric(channel, '首六11+', 'chart_s6_11');
                renderSingleMetric(channel, '首六31+', 'chart_s6_31');
            }}
            
            window.onload = function() {{
                switchMainPage(1); 
                toggleBottomView();

                if (document.getElementById('channelSelect').value) {{
                    initDateDropdowns();
                }} else if (document.getElementById('channelSelect').options.length > 0) {{
                    document.getElementById('channelSelect').selectedIndex = 0;
                    initDateDropdowns();
                }}
            }};
        </script>
    </body>
    </html>
    """
    
    html_dir = os.path.join(base_path, "逾期分析HTML檔")
    os.makedirs(html_dir, exist_ok=True)
    output_path = os.path.join(html_dir, f"TAC各據點一年移動平均逾期週報_{today_str}.html")
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(html_content)
    print(f"  - 成功產出綜合戰情室儀表板: {output_path}")

def generate_observation_list(reports_dict, base_path, today_str):
    pass

def generate_interactive_dashboard(base_path):
    pass

if __name__ == "__main__":
    run_all_data_processing()
