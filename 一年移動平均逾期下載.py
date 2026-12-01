


import os
import glob
from datetime import datetime, timedelta
import pandas as pd

def consolidate_files_to_excel():
    # --- 設定 ---
    base_source_path = r"\\tacInstFile01\mountFiles\publicReport\徵信部\\"
    export_path = r"D:\OPENCODE\TAC週報\據點一年移動逾期週報\\"
    file_pattern = "*逾期案件匯出*.*"
    master_workbook_name = "據點分析"
    master_sheet_name = "逾期明細"
    
    final_output_file_name = f"{master_workbook_name}.xlsx" 
    deduplicate_column_header = "合約編號"
    # --- --- ---

    # --- 處理使用者輸入日期 ---
    user_input = input("請輸入下載日期 (格式 YYYYMMDD，若直接按 Enter 則預設為當日): ").strip()
    
    if user_input == "":
        base_date = datetime.now()
        print(f"已預設基準日為當日：{base_date.strftime('%Y%m%d')}")
    else:
        try:
            base_date = datetime.strptime(user_input, "%Y%m%d")
            print(f"已設定基準日為：{base_date.strftime('%Y%m%d')}")
        except ValueError:
            print("❌ 錯誤：日期格式輸入不正確！請使用 YYYYMMDD 格式 (例如 20260626)。")
            return

    # 目標資料夾為「基準日期的前一天」
    target_date = base_date - timedelta(days=1)
    date_str = target_date.strftime("%Y%m%d")
    print(f"👉 準備讀取前一天的資料夾：{date_str}")

    # --- 準備路徑 ---
    source_path = os.path.join(base_source_path, date_str)

    if not os.path.exists(source_path):
        print("❌ 錯誤：找不到來源資料夾！")
        print(f"請確認路徑是否存在：\n{source_path}")
        return

    # --- 開始匯整資料 ---
    search_pattern = os.path.join(source_path, file_pattern)
    file_list = glob.glob(search_pattern)

    if not file_list:
        print(f"在 {source_path} 中找不到符合的檔案。")
        return

    print("開始讀取並合併檔案...")
    df_list = []
    
    for file in file_list:
        try:
            ext = os.path.splitext(file)[1].lower()
            if ext == '.csv':
                try:
                    df = pd.read_csv(file, encoding='utf-8')
                except UnicodeDecodeError:
                    df = pd.read_csv(file, encoding='cp950')
            else:
                df = pd.read_excel(file)
                
            if not df.empty:
                df_list.append(df)
                print(f"✅ 成功讀取: {os.path.basename(file)}")
        except Exception as e:
            print(f"⚠️ 讀取檔案 {file} 時發生錯誤: {e}")

    if not df_list:
        print("所有檔案皆為空或無法讀取。")
        return

    # 合併所有 DataFrame
    master_df = pd.concat(df_list, ignore_index=True)

    # --- 根據 "合約編號" 刪除重覆列 ---
    if deduplicate_column_header in master_df.columns:
        master_df.drop_duplicates(subset=[deduplicate_column_header], keep='first', inplace=True)
        print("已完成資料去重。")
    else:
        print(f"⚠️ 警告: 在資料中找不到欄位 '{deduplicate_column_header}'。未執行刪除重覆資料的操作。")

    # --- 儲存主工作簿 ---
    if not os.path.exists(export_path):
        try:
            os.makedirs(export_path)
        except Exception as e:
            print(f"建立匯出資料夾失敗: {e}")

    final_path = os.path.join(export_path, final_output_file_name)

    try:
        # 💡 核心修改：判斷檔案是否存在，以決定寫入模式
        if os.path.exists(final_path):
            print("👉 發現既有檔案，正在覆寫【逾期明細】並保留其他工作表...")
            # mode='a' 代表附加，if_sheet_exists='replace' 代表只替換同名工作表
            with pd.ExcelWriter(final_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                master_df.to_excel(writer, sheet_name=master_sheet_name, index=False)
        else:
            print("👉 檔案不存在，建立新檔案...")
            # 檔案不存在時直接建立
            with pd.ExcelWriter(final_path, engine='openpyxl') as writer:
                master_df.to_excel(writer, sheet_name=master_sheet_name, index=False)

        print("\n🎉 任務完成！")
        print(f"所有資料已成功合併至：\n{final_path}")
        
    except PermissionError:
        print(f"\n❌ 錯誤：檔案【{master_workbook_name}.xlsx】目前被開啟中，請關閉後再執行！")
    except Exception as e:
        print(f"\n❌ 指定的路徑 '{export_path}' 儲存失敗！({e})")
        # 嘗試改存至桌面
        try:
            desktop = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            fallback_path = os.path.join(desktop, final_output_file_name)
            if os.path.exists(fallback_path):
                with pd.ExcelWriter(fallback_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                    master_df.to_excel(writer, sheet_name=master_sheet_name, index=False)
            else:
                master_df.to_excel(fallback_path, sheet_name=master_sheet_name, index=False)
            print(f"👉 檔案已改存至您的桌面：{fallback_path}")
        except Exception as ex:
            print(f"儲存至桌面也失敗: {ex}")

if __name__ == "__main__":
    consolidate_files_to_excel()
