import re
import json

TASK_PROMPT = """
請幫我將這張「PUMP 維修紀錄」表單的內容轉換為 JSON 格式。
請只輸出純 JSON 格式的資料。絕對不要加上任何解釋、問候語或 Markdown 標記（如 ```json），確保你的輸出可以直接被程式解析。

### 📝 擷取規則與注意事項

1. **基本文字擷取**：
   - 提取底線（___）上填寫的文字或數字。
   - 若欄位空白、未填寫或無法辨識，請統一輸出 "" (空字串)，絕對不要輸出 null 或 [None]。

2. **核取方塊 (Checkboxes) 判斷**：
   - 觀察表單上的選項（包含方框打勾 、打叉 ✖、塗黑、手寫打勾等）。
   - 【泵殼材質】與【葉輪材質】：輸出被勾選的項目名稱（如 "鑄鐵"）。若勾選「其它」，請輸出後面橫線上填寫的文字。
   - 【備品註記方式】：判斷是勾選「業主提供」還是「公司代料」。

3. **複雜巢狀資料處理 (重要！)**：
   為了配合後端資料庫格式，以下三個欄位必須輸出為 **JSON Array (陣列)** 格式。請只擷取「有填寫數據或有勾選」的項目，完全空白的項目請直接忽略。

   - **點檢項目-備品資料**：
     請將有資料的備品轉換為以下物件格式並放入陣列：
     [
       {
         "備品名稱 (如: 機械軸封)": {
           "註記方式": "業主提供 或 公司代料",
           "型號/材質": "擷取填寫的值",
           "尺寸": "擷取填寫的值",
           "數量": "擷取填寫的值"
         }
       }
     ]

   - **組裝尺寸檢查-項目紀錄** & **測試項目-項目紀錄**：
     將有填寫「紀錄」數值的項目轉換為以下物件格式並放入陣列：
     [
       {
         "項目": "如: 1. 葉輪軸心磨損同心度檢測",
         "紀錄": "擷取填寫的值"
       }
     ]

### 🎯 預期輸出的 JSON 欄位結構 (Keys 請務必完全一致)

{
    "工件編號": "",
    "PUMP資料-記錄日期": "",
    "PUMP資料-吸入口徑": "",
    "PUMP資料-出入口徑": "",
    "PUMP資料-馬力": "",
    "PUMP資料-輸送流體": "",
    "PUMP資料-操作溫度": "",
    "PUMP資料-操作壓力": "",
    "PUMP資料-泵殼材質": "",
    "PUMP資料-葉輪材質": "",
    "點檢項目-記錄日期": "",
    "點檢項目-外觀及內部目視檢查": "",
    "點檢項目-備品資料": [],
    "點檢項目-其他": "",
    "組裝尺寸檢查-記錄日期": "",
    "組裝尺寸檢查-項目紀錄": [],
    "測試項目-記錄日期": "",
    "測試項目-項目紀錄": [],
    "備註": "",
    "檢查者": "",
    "會同檢查者": ""
}
"""


def parse_and_clean_json(pdf_data, source_filename):
    if not pdf_data:
        return None

    parsed_data = pdf_data

    # --- 1. 超強容錯的輔助函數 ---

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

    # 🎯 處理一般字串與清理雜質
    def format_str(data):
        if data is None:
            return ""
        if isinstance(data, list):
            if not data: return ""
            return "\n".join([str(i).strip() for i in data if str(i).strip()])
        
        s_data = str(data).strip()
        # 清除 AI 可能產生的無效佔位符
        if s_data.lower() in ["null", "none", "[none]", "[]", "['', '', '']"]:
            return ""
        return s_data

    # 🎯 專門處理陣列：將其轉換為帶有排版的 JSON 字串 (給 Excel 寫入用)
    def format_json_array(data):
        if not data: # 遇到 None 或 空陣列 [] 直接回傳空白
            return ""
        if isinstance(data, (list, dict)):
            # 轉換為排版過 (indent=2) 的 JSON 字串，完美還原你圖片中的格式
            return json.dumps(data, ensure_ascii=False, indent=2)
        return str(data).strip()

    # --- 2. 建立並回傳 Excel 資料字典 ---
    # 這裡的 Key 完全對應我們剛寫好的「PUMP 維修紀錄」Prompt 輸出
    
    export_data = {
        "來源檔名": source_filename,
        
        # --- 基本資料 ---
        "工件編號": format_str(deep_search(parsed_data, "工件編號")),
        
        # --- PUMP 資料 ---
        "PUMP資料-記錄日期": format_str(deep_search(parsed_data, "PUMP資料-記錄日期")),
        "PUMP資料-吸入口徑": format_str(deep_search(parsed_data, "PUMP資料-吸入口徑")),
        "PUMP資料-出入口徑": format_str(deep_search(parsed_data, "PUMP資料-出入口徑")),
        "PUMP資料-馬力": format_str(deep_search(parsed_data, "PUMP資料-馬力")),
        "PUMP資料-輸送流體": format_str(deep_search(parsed_data, "PUMP資料-輸送流體")),
        "PUMP資料-操作溫度": format_str(deep_search(parsed_data, "PUMP資料-操作溫度")),
        "PUMP資料-操作壓力": format_str(deep_search(parsed_data, "PUMP資料-操作壓力")),
        "PUMP資料-泵殼材質": format_str(deep_search(parsed_data, "PUMP資料-泵殼材質")),
        "PUMP資料-葉輪材質": format_str(deep_search(parsed_data, "PUMP資料-葉輪材質")),
        
        # --- 點檢項目 ---
        "點檢項目-記錄日期": format_str(deep_search(parsed_data, "點檢項目-記錄日期")),
        "點檢項目-外觀及內部目視檢查": format_str(deep_search(parsed_data, "點檢項目-外觀及內部目視檢查")),
        "點檢項目-備品資料": format_json_array(deep_search(parsed_data, "點檢項目-備品資料")), # 🌟 轉換為 JSON 字串
        "點檢項目-其他": format_str(deep_search(parsed_data, "點檢項目-其他")),
        
        # --- 組裝尺寸檢查 ---
        "組裝尺寸檢查-記錄日期": format_str(deep_search(parsed_data, "組裝尺寸檢查-記錄日期")),
        "組裝尺寸檢查-項目紀錄": format_json_array(deep_search(parsed_data, "組裝尺寸檢查-項目紀錄")), # 🌟 轉換為 JSON 字串
        
        # --- 測試項目 ---
        "測試項目-記錄日期": format_str(deep_search(parsed_data, "測試項目-記錄日期")),
        "測試項目-項目紀錄": format_json_array(deep_search(parsed_data, "測試項目-項目紀錄")), # 🌟 轉換為 JSON 字串
        
        # --- 簽核與備註 ---
        "備註": format_str(deep_search(parsed_data, "備註")),
        "檢查者": format_str(deep_search(parsed_data, "檢查者")),
        "會同檢查者": format_str(deep_search(parsed_data, "會同檢查者")),
    }
    
    return export_data