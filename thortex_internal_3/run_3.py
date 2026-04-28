import os
import sys
import glob
import json

# 🎯 1. 使用相對路徑將上一層目錄 (a/ 根目錄) 加入系統路徑
# 這樣才能匯入外面的共用 py 檔
sys.path.append("..")

from test_pdf import ask_ai_about_pdf
from excel_handler import batch_save_to_excel
from word_handler import process_all_word_files

# 🌟 修正1：修正拼字錯誤，並整合成一行匯入
from rule import parse_and_clean_json, TASK_PROMPT

def main():
    # 🎯 2. 使用相對路徑設定資料夾與檔案位置
    internal_dir = "../internal"               # 往上一層找 internal
    output_pdf_dir = "../internal_3"           # 往上一層找 internal_3
    excel_file = "../廠內維修施工單 範例 (更新).xlsx" # 往上一層找 Excel

    # 專屬設定區
    keyword = "PMX 工件維修 材料、程序、檢查記錄"
    sheet_name = "PMX廠內 工件維修 材料、程序、檢查記錄 範例"

    if not os.path.exists(internal_dir):
        print(f"❌ 找不到原始資料夾：{internal_dir} (請確認你是否在 thortex_internal_2 目錄下執行程式)")
        return

    # 確保輸出資料夾存在
    os.makedirs(output_pdf_dir, exist_ok=True)

    # 每次執行前清空舊的 PDF
    for old_file in glob.glob(os.path.join(output_pdf_dir, "*.pdf")):
        try: os.remove(old_file)
        except: pass

    # --- 3. 呼叫 Word 處理器 ---
    print(f"🚀 開始處理 Word 檔案 (目標: {keyword})...")
    new_pdf_paths = process_all_word_files(internal_dir, output_pdf_dir, keyword)

    if not new_pdf_paths:
        print(f"⚠️ 沒有產生任何新的 PDF，請確認是否有 Word 檔，且包含關鍵字「{keyword}」。")
        return

    all_processed_data = []

    # --- 4. 處理 PDF 與 AI 分析 ---
    for pdf_path in new_pdf_paths:
        source_filename = os.path.basename(pdf_path)
        print(f"\n{'-'*40}\n📄 正在分析: {source_filename}")
        
        # 1. 呼叫 AI 解析 PDF
        pdf_data = ask_ai_about_pdf(pdf_path, TASK_PROMPT)
        
        # 🌟 【新增】印出 AI 原始回傳的資料
        print("\n🤖 [DEBUG] AI 原始回傳的 JSON 資料：")
        if pdf_data:
            print(json.dumps(pdf_data, ensure_ascii=False, indent=4))
        else:
            print("⚠️ AI 沒有回傳任何資料 (None)")

        # 2. 進行資料清洗與欄位對齊
        cleaned_data = parse_and_clean_json(pdf_data, source_filename)

        if cleaned_data:
            # 🌟 【新增】印出準備要寫進 Excel 的最終資料
            print("\n🧹 [DEBUG] 清洗後準備寫入 Excel 的對齊資料：")
            print(json.dumps(cleaned_data, ensure_ascii=False, indent=4))
            
            all_processed_data.append(cleaned_data)
            print("\n✅ 資料清洗成功，已加入待寫入佇列。")
        else:
            print("\n❌ 清洗失敗，這筆資料為空。")

    # --- 5. 寫入 Excel ---
    if all_processed_data:
        print(f"\n{'-'*40}\n💾 準備寫入 Excel 工作表: {sheet_name}")
        batch_save_to_excel(excel_file, sheet_name, all_processed_data)

if __name__ == "__main__":
    main()