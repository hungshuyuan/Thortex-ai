import re
import json

TASK_PROMPT ="""
        請幫我將這張施工單的內容轉換為 JSON 格式。
        請只輸出純 JSON 格式的資料。絕對不要加上任何解釋、問候語或 Markdown 標記，確保你的輸出可以直接被程式解析。
         ### Note
        - 全部以中文輸出
        - 施工內容: "流測"、"現場拆卸"、"coating"、"動平衡"、"組裝、"現場安裝"、"其它"等值取決於表單中複選框是否被選中（`true`）或未選中（`false`）。
        - 施工範圍: The listed scope of work (工件載運, 葉輪修補, 葉輪動平衡校正) are directly mapped as an array.
        - 工件交期: 請觀察表單上的選項「特急件(1~3天)」、「急件(3~7天)」、「正常(30天)」，判斷哪一項有被標記（包含方框打勾 、打叉 ✖、塗黑、圈選等）。請精確輸出該選項的完整字串。若三者皆未被勾選，或無法辨識，請輸出 null（不加引號的 JSON null 型態）。
        - Missing fields or non-applicable fields can be omitted or set as `null` if they are not present in the PDF.
        - 輸出的欄位：業主訂單編號  工件編號    業主    工程名稱    單位    業主單位聯絡人姓名  業主單位聯絡人電話  業主單位聯絡人分機  業主單位聯絡人手機  承包商  施工內容    工件可載回日期  可進廠維修日期  工件交期    業主指定天數    操作條件        施工範圍    備註    業務人員    未稅金額    人力預估-人 人力預估-天數   人力預估-預估時間   人力預估-實際時間   組長    組員    交貨日期    交（送）貨者    發票資料-日期   發票資料-發票號碼   發票資料-金額   照片資料夾名稱  損壞檢查    工件維修記錄    施工備註    業務支出
        """


def parse_and_clean_json(pdf_data, source_filename):
    if not pdf_data:
        return None

    parsed_data = pdf_data

    # --- 1. 超強容錯的輔助函數 ---

    # 處理 True/False 的勾選清單
    def format_checkboxes(data_dict, mapping):
        if not isinstance(data_dict, dict): return ""
        return "、".join([mapping.get(k, k) for k, v in data_dict.items() if v])

    # 處理陣列轉換字串
    def format_list(data_list, separator="\n"):
        if isinstance(data_list, list):
            return separator.join([str(i).strip() for i in data_list if str(i).strip()])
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

    # 🎯 萬能紀錄轉換器 (已升級 JSON 串列輸出)
    def format_records(record_data):
        if not record_data: return ""
        
        items = []
        
        # 1. 萃取所有項目，放入 items 陣列中
        if isinstance(record_data, dict):
            for k, v in record_data.items():
                val = str(v).strip()
                if val and val != "無":
                    items.append(f"{k}. {val}" if str(k).isdigit() else f"{val}")
                    
        elif isinstance(record_data, list):
            for item in record_data:
                if isinstance(item, dict):
                    for k, v in item.items():
                        val = str(v).strip()
                        if val and val.lower() != "null" and val != "無":
                            if str(k).isdigit() and not val.startswith(str(k)):
                                items.append(f"{k}. {val}")
                            else:
                                items.append(val)
                elif isinstance(item, str):
                    val = item.strip()
                    if val and not re.fullmatch(r'\d+\.', val) and val.lower() != "null":
                        items.append(val)
                        
        elif isinstance(record_data, str):
            # 如果 AI 給的是一整包純文字，我們試著用換行符號切開
            val = record_data.strip()
            if val and val.lower() != "null" and val != "無":
                for line in val.split('\n'):
                    if line.strip():
                        items.append(line.strip())

        # 如果完全沒抓到東西，回傳空字串
        if not items:
            return ""

        # 2. 🎯 將 items 轉換為你要求的 JSON 串列格式
        # 建立 [{"tableText": "第一行"}, {"tableText": "第二行"}] 的結構
        json_list = [{"tableText": item} for item in items]
        
        # 3. 使用 json.dumps 轉成漂亮排版的字串，確保中文不會變亂碼 (ensure_ascii=False)
        return json.dumps(json_list, ensure_ascii=False, indent=2)

    # --- 2. 智慧資料提取 ---
    
    construction_mapping = {
        "flowMetering": "流測", "fieldDismantle": "現場拆卸", 
        "coating": "coating", "dynamicBalance": "動平衡", 
        "assembly": "組裝", "onSiteInstallation": "現場安裝", "other": "其它"
    }
    construction_text = format_checkboxes(deep_search(parsed_data, "施工內容"), construction_mapping)

    # 交期已在 Prompt 中限定字串，直接抓取即可，不需要再跑迴圈拆字典
    delivery_term = deep_search(parsed_data, "工件交期") or ""

    # 把包裹在內層的字典整個抓出來
    hr_dict = deep_search(parsed_data, "人力預估") or {}
    invoice_dict = deep_search(parsed_data, "發票資料") or {}

    # --- 3. 建立並回傳 Excel 資料字典 ---
    
    export_data = {
        "來源檔名": source_filename,
        "業主訂單編號": deep_search(parsed_data, "業主訂單編號"),
        "工件編號": deep_search(parsed_data, "工件編號"),
        "業主": deep_search(parsed_data, "業主"),
        "工程名稱": deep_search(parsed_data, "工程名稱"),
        "單位": deep_search(parsed_data, "單位"),
        
        # 修正：對齊 AI 輸出的正確 Key 名稱
        "業主單位聯絡人姓名": deep_search(parsed_data, "業主單位聯絡人姓名"),
        "業主單位聯絡人電話": deep_search(parsed_data, "業主單位聯絡人電話"),
        "業主單位聯絡人分機": deep_search(parsed_data, "業主單位聯絡人分機"),
        "業主單位聯絡人手機": deep_search(parsed_data, "業主單位聯絡人手機"),
        
        "承包商": deep_search(parsed_data, "承包商"),
        "施工內容": construction_text,
        "工件可載回日期": deep_search(parsed_data, "工件可載回日期") or deep_search(parsed_data, "可載回日期"),
        "可進廠維修日期": deep_search(parsed_data, "可進廠維修日期"),
        
        # 修正：直接讀取工件交期字串
        "工件交期": delivery_term,
        "業主指定天數": deep_search(parsed_data, "業主指定天數"),
        "操作條件": deep_search(parsed_data, "操作條件"),
        
        "施工範圍": format_list(deep_search(parsed_data, "施工範圍")),
        "備註": format_list(deep_search(parsed_data, "備註")),
        
        "業務人員": deep_search(parsed_data, "業務人員"),
        "未稅金額": deep_search(parsed_data, "未稅金額"),
        
        # 修正：對齊人力預估裡面的 Key
        "人力預估-人": deep_search(parsed_data, "人力預估-人") or hr_dict.get("人", hr_dict.get("人數", "")),
        "人力預估-天數": deep_search(parsed_data, "人力預估-天數") or hr_dict.get("天數", hr_dict.get("天数", "")),
        "人力預估-預估時間": deep_search(parsed_data, "人力預估-預估時間") or hr_dict.get("預估時間", hr_dict.get("預估小時", "")),
        "人力預估-實際時間": deep_search(parsed_data, "人力預估-實際時間") or hr_dict.get("實際時間", hr_dict.get("實際小時", "")),
        
        "組長": deep_search(parsed_data, "組長"),
        "組員": format_list(deep_search(parsed_data, "組員"), separator="、"),
        
        "交貨日期": deep_search(parsed_data, "交貨日期"),
        
        # 修正：增加全形/半形括號防呆
        "交（送）貨者": deep_search(parsed_data, "交（送）貨者") or deep_search(parsed_data, "交(送)貨者") or deep_search(parsed_data, "交貨人員"),
        
        # 修正：對齊發票資料裡面的 Key
        "發票資料-日期": deep_search(parsed_data, "發票資料-日期") or invoice_dict.get("日期", invoice_dict.get("發票日期", "")),
        "發票資料-發票號碼": deep_search(parsed_data, "發票資料-發票號碼") or invoice_dict.get("發票號碼", ""),
        "發票資料-金額": deep_search(parsed_data, "發票資料-金額") or invoice_dict.get("金額", invoice_dict.get("發票金額", "")),
        "照片資料夾名稱": deep_search(parsed_data, "照片資料夾名稱"),
        
        # 呼叫已經升級的無敵轉換器
        "損壞檢查": format_records(deep_search(parsed_data, "損壞檢查")),
        "工件維修記錄": format_records(deep_search(parsed_data, "工件維修記錄")),
        "施工備註": format_records(deep_search(parsed_data, "施工備註")),
        
        "業務支出": deep_search(parsed_data, "業務支出")
    }
    
    # 將所有 None 取代為空字串，防止 Excel 報錯，並順手清掉頭尾空白
    for key in export_data:
        if export_data[key] is None:
            export_data[key] = ""
        else:
            export_data[key] = str(export_data[key]).strip()
            
    return export_data