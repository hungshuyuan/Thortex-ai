# main.py (替換最前面的路徑設定與檔案清理部分)

import os
import json
import glob
from test_pdf import ask_ai_about_pdf
from in_2_new import parse_and_clean_json
from excel_handler import batch_save_to_excel
from word_handler import process_all_word_files

def main():
    # --- 1. 設定路徑 ---
    base_dir = os.path.dirname(os.path.abspath(__file__))
    internal_dir = os.path.join(base_dir, "internal")      # 原始 Word 放這
    internal_2_dir = os.path.join(base_dir, "internal_2")  # 🌟 新的 PDF 存這
    excel_file = os.path.join(base_dir, "廠內維修施工單 範例 (更新).xlsx")
    sheet_name = "廠內 工件維修記錄表 範例"

    if not os.path.exists(internal_dir):
        print(f"❌ 找不到原始資料夾：{internal_dir}")
        return

    # 🌟 如果 internal_2 不存在，程式自動幫你建立一個！
    if not os.path.exists(internal_2_dir):
        os.makedirs(internal_2_dir)
        print(f"📁 已自動建立輸出資料夾：{internal_2_dir}")

    # 🌟 每次執行前，把 internal_2 裡面的舊 PDF 清理乾淨，確保沒有殘留
    old_pdfs = glob.glob(os.path.join(internal_2_dir, "*.pdf"))
    for old_file in old_pdfs:
        try:
            os.remove(old_file)
        except Exception:
            pass

    # --- 2. 前置處理 Word ---
    target_keyword = "廠內 工件維修記錄表(表格4)"  # 請換成你要的關鍵字
    
    # 🌟 同時傳入 input (internal) 和 output (internal_2) 的路徑
    new_pdf_paths = process_all_word_files(internal_dir, internal_2_dir, target_keyword)

    if not new_pdf_paths:
        print("⚠️ 沒有產生任何新的 PDF，請確認是否有 Word 檔，且包含關鍵字。")
        return

    print(f"📂 共擷取出 {len(new_pdf_paths)} 張目標表單，準備交給 AI 處理...")
    all_processed_data = []

    # --- 3. 批次處理 PDF ---
    for pdf_path in new_pdf_paths:
        source_filename = os.path.basename(pdf_path)
        
        print(f"\n{'-'*40}")
        # 這裡的 pdf_path 現在指向的就是 internal_2 裡面的檔案了
        print(f"📄 正在處理: {source_filename} ...")

        # 呼叫 API 取得 AI 分析結果
        pdf_data = ask_ai_about_pdf(pdf_path)
        
        # ... 後面的程式碼 (資料清洗與存入 Excel) 完全不用動 ...
        
        print("\n" + "="*50)
        print("🤖 AI 輸出的原始內容 (pdf_data)：")
        print(json.dumps(pdf_data, indent=4, ensure_ascii=False) if pdf_data else "❌ pdf_data 是空的 (None)")
        print("="*50 + "\n")
        
        cleaned_data = parse_and_clean_json(pdf_data, source_filename)

        if cleaned_data:
            all_processed_data.append(cleaned_data)
            print("✅ 資料清洗成功，已加入待寫入佇列。")
        else:
            print(f"⚠️ {source_filename} 處理失敗，跳過此檔案。")

    # --- 4. 批次寫入 Excel ---
    print(f"\n{'-'*40}")
    print("💾 準備將所有資料寫入 Excel...")
    batch_save_to_excel(excel_file, sheet_name, all_processed_data)

if __name__ == "__main__":
    main()