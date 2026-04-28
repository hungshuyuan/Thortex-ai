import re
import json

TASK_PROMPT = """
請幫我將這張表單（施工工序與檢查紀錄）的內容轉換為 JSON 格式。
請只輸出純 JSON 格式的資料。絕對不要加上任何解釋、問候語或 Markdown 標記，確保你的輸出可以直接被程式解析。

### Note
- 全部以中文輸出
- 關於「合格與否」的判斷：請觀察表單上對應的欄位是否有打勾（）、打叉（✖）、圈選或任何標記。若判定為合格請輸出 "合格"，若為不合格請輸出 "不合格"。若無標記則輸出 null。
- 表格多列資料處理：對於「施工工序」或「變更紀錄」等可能有多筆紀錄的欄位，若有多列資料，請將它們合併為一個 Array，或用換行符號（\n）組合成單一字串。
- Missing fields or non-applicable fields can be omitted or set as `null` if they are not present in the PDF.
- 輸出的欄位（請嚴格遵守以下層級與命名，確保可對應 Excel 欄位）：
  工件編號
  施工工序-材料/程序
  施工工序-施工人員
  材料及施工程序變更紀錄-變動項目
  材料及施工程序變更紀錄-主管簽核
  未按規定施工記錄
  備註
  中途檢查點1
  中途檢查點1-第1次檢查-合格與否
  中途檢查點1-第1次檢查-原因
  中途檢查點1-第1次檢查-檢查者
  中途檢查點1-第2次檢查-合格與否
  中途檢查點1-第2次檢查-原因
  中途檢查點1-第2次檢查-檢查者
  中途檢查點2
  中途檢查點2-第1次檢查-合格與否
  中途檢查點2-第1次檢查-原因
  中途檢查點2-第1次檢查-檢查者
  中途檢查點2-第2次檢查-合格與否
  中途檢查點2-第2次檢查-原因
  中途檢查點2-第2次檢查-檢查者
  工件出廠檢查
  工件出廠檢查-第1次檢查-合格與否
  工件出廠檢查-第1次檢查-原因
  工件出廠檢查-第1次檢查-檢查者
  工件出廠檢查-第2次檢查-合格與否
  工件出廠檢查-第2次檢查-原因
  工件出廠檢查-第2次檢查-檢查者
"""


def parse_and_clean_json(pdf_data, source_filename):
    if not pdf_data:
        return None

    parsed_data = pdf_data

    # --- 1. 超強容錯的輔助函數 ---

    # 處理陣列轉換字串 (適用於多列的施工人員、材料程序等)
    def format_list(data_list, separator="\n"):
        if isinstance(data_list, list):
            # 過濾掉空白並用換行符號連接
            return separator.join([str(i).strip() for i in data_list if str(i).strip()])
        elif isinstance(data_list, str):
            return data_list.strip()
        return str(data_list or "").strip()

    # 🎯 萬能遞迴搜尋：不管藏在第幾層，只要 Key 對了就抓出來！
    def deep_search(data, target_key):
        if isinstance(data, dict):
            for k, v in data.items():
                if k == target_key: return v
                result = deep_search(v, target_key)
                if result is not None: return result
        elif isinstance(data, list):
            for item in data:
                result = deep_search(item, target_key)
                if result is not None: return result
        return None

    # --- 2. 建立並回傳 Excel 資料字典 ---
    # 這裡的 Key 完全對應新設計的 Prompt 與你的 Excel 欄位標題
    
    export_data = {
        "來源檔名": source_filename,
        
        # 基本資料與多列紀錄
        "工件編號": deep_search(parsed_data, "工件編號"),
        "施工工序-材料/程序": format_list(deep_search(parsed_data, "施工工序-材料/程序")),
        "施工工序-施工人員": format_list(deep_search(parsed_data, "施工工序-施工人員")),
        "材料及施工程序變更紀錄-變動項目": format_list(deep_search(parsed_data, "材料及施工程序變更紀錄-變動項目")),
        "材料及施工程序變更紀錄-主管簽核": deep_search(parsed_data, "材料及施工程序變更紀錄-主管簽核"),
        "未按規定施工記錄": format_list(deep_search(parsed_data, "未按規定施工記錄")),
        "備註": format_list(deep_search(parsed_data, "備註")),

        # 中途檢查點 1
        "中途檢查點1": deep_search(parsed_data, "中途檢查點1"),
        "中途檢查點1-第1次檢查-合格與否": deep_search(parsed_data, "中途檢查點1-第1次檢查-合格與否"),
        "中途檢查點1-第1次檢查-原因": deep_search(parsed_data, "中途檢查點1-第1次檢查-原因"),
        "中途檢查點1-第1次檢查-檢查者": deep_search(parsed_data, "中途檢查點1-第1次檢查-檢查者"),
        "中途檢查點1-第2次檢查-合格與否": deep_search(parsed_data, "中途檢查點1-第2次檢查-合格與否"),
        "中途檢查點1-第2次檢查-原因": deep_search(parsed_data, "中途檢查點1-第2次檢查-原因"),
        "中途檢查點1-第2次檢查-檢查者": deep_search(parsed_data, "中途檢查點1-第2次檢查-檢查者"),

        # 中途檢查點 2
        "中途檢查點2": deep_search(parsed_data, "中途檢查點2"),
        "中途檢查點2-第1次檢查-合格與否": deep_search(parsed_data, "中途檢查點2-第1次檢查-合格與否"),
        "中途檢查點2-第1次檢查-原因": deep_search(parsed_data, "中途檢查點2-第1次檢查-原因"),
        "中途檢查點2-第1次檢查-檢查者": deep_search(parsed_data, "中途檢查點2-第1次檢查-檢查者"),
        "中途檢查點2-第2次檢查-合格與否": deep_search(parsed_data, "中途檢查點2-第2次檢查-合格與否"),
        "中途檢查點2-第2次檢查-原因": deep_search(parsed_data, "中途檢查點2-第2次檢查-原因"),
        "中途檢查點2-第2次檢查-檢查者": deep_search(parsed_data, "中途檢查點2-第2次檢查-檢查者"),

        # 工件出廠檢查
        "工件出廠檢查": deep_search(parsed_data, "工件出廠檢查"),
        "工件出廠檢查-第1次檢查-合格與否": deep_search(parsed_data, "工件出廠檢查-第1次檢查-合格與否"),
        "工件出廠檢查-第1次檢查-原因": deep_search(parsed_data, "工件出廠檢查-第1次檢查-原因"),
        "工件出廠檢查-第1次檢查-檢查者": deep_search(parsed_data, "工件出廠檢查-第1次檢查-檢查者"),
        "工件出廠檢查-第2次檢查-合格與否": deep_search(parsed_data, "工件出廠檢查-第2次檢查-合格與否"),
        "工件出廠檢查-第2次檢查-原因": deep_search(parsed_data, "工件出廠檢查-第2次檢查-原因"),
        "工件出廠檢查-第2次檢查-檢查者": deep_search(parsed_data, "工件出廠檢查-第2次檢查-檢查者"),
    }
    
    # --- 3. 終極防呆：清空 None 值與去除頭尾空白 ---
    for key in export_data:
        if export_data[key] is None or str(export_data[key]).lower() == "null":
            export_data[key] = ""
        else:
            export_data[key] = str(export_data[key]).strip()
            
    return export_data