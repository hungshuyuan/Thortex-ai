import os
import fitz  # pymupdf
import tempfile
import shutil
from docx2pdf import convert

def extract_pdf_pages_by_keyword(pdf_path, output_dir, keyword, base_filename):
    doc = fitz.open(pdf_path)
    generated_pdfs = []

    for page_num in range(len(doc)):
        page = doc[page_num]
        text = page.get_text("text")

        if keyword in text:
            new_doc = fitz.open()
            new_doc.insert_pdf(doc, from_page=page_num, to_page=page_num)

            new_filename = f"{base_filename}_擷取_p{page_num + 1}.pdf"
            new_filepath = os.path.join(output_dir, new_filename)
            
            new_doc.save(new_filepath)
            new_doc.close()
            
            generated_pdfs.append(new_filepath)
            print(f"✅ 找到關鍵字「{keyword}」，已存入：{new_filepath}")

    doc.close()
    return generated_pdfs

def process_all_word_files(input_dir, output_dir, keyword):
    word_files = [f for f in os.listdir(input_dir) if f.lower().endswith(('.docx', '.doc'))]
    all_generated_pdfs = []

    if not word_files:
        return all_generated_pdfs  
    
    print(f"\n📝 發現 {len(word_files)} 個 Word 檔案，準備批次處理...")
    
    # 🎯 關鍵修正：建立暫存資料夾，進行一次性批次轉換
    with tempfile.TemporaryDirectory() as temp_dir:
        temp_word_paths = []
        for wf in word_files:
            src = os.path.join(input_dir, wf)
            dst = os.path.join(temp_dir, wf)
            shutil.copy2(src, dst)
            temp_word_paths.append((dst, os.path.splitext(wf)[0]))
            
        print("🔄 正在啟動 Word 批次轉換為 PDF (檔案越多需要越久時間，請稍候)...")
        try:
            # 傳入整個資料夾，讓 docx2pdf 內部最佳化轉換，不重複開關 Word
            convert(temp_dir)
        except Exception as e:
            print(f"❌ 批次轉換 PDF 時發生錯誤：{e}")
            # 不直接 return，繼續嘗試處理有轉換成功的部分
            
        print("🔍 開始掃描關鍵字並擷取目標頁面...")
        for temp_word_path, base_filename in temp_word_paths:
            # docx2pdf 預設會產生同檔名的 .pdf 在同目錄
            temp_pdf_path = os.path.splitext(temp_word_path)[0] + ".pdf"
            
            if not os.path.exists(temp_pdf_path):
                print(f"⚠️ 找不到轉換後的 PDF：{base_filename}.pdf，跳過。")
                continue
                
            new_pdfs = extract_pdf_pages_by_keyword(temp_pdf_path, output_dir, keyword, base_filename)
            all_generated_pdfs.extend(new_pdfs)

    print("-" * 40)
    return all_generated_pdfs