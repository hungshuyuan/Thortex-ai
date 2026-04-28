import re
import json

TASK_PROMPT = """
請幫我將這張「領料 用量記錄」表單的內容轉換為 JSON 格式。
請只輸出純 JSON 格式的資料。絕對不要加上任何解釋、問候語或 Markdown 標記（如 ```json），確保你的輸出可以直接被程式解析。

### 📝 擷取規則與注意事項

1. **工件編號**：提取表單右上角「工件編號：」後方的文字。
2. **表格資料擷取 (重要！)**：
   - 請將表格中**有填寫資料**的橫列（Row）逐一提取，並放入名為「紀錄」的陣列 (Array) 中。
   - **絕對不要**將完全空白的橫列輸出到 JSON 中。
3. **核取方塊 (領退項目) 判斷**：
   - 觀察「領/退」欄位，判斷哪一個方框被勾選（包含 ☑、打勾、塗黑等）。
   - 若勾選「領」，請輸出 "領"；若勾選「退」，請輸出 "退"。若無法辨識，請輸出 "退"。
4. **空值處理**：
   - 若表格內的某個欄位（例如「備註」）空白未填，請統一輸出 "" (空字串)，絕對不要輸出 null 或 [None]。

### 🎯 預期輸出的 JSON 結構範例 (Keys 請務必完全一致)

{
  "工件編號": "擷取到的編號",
  "紀錄": [
    {
      "日期": "",
      "領退項目": "",
      "品名": "",
      "包裝": "",
      "數量": "",
      "申請人": "",
      "經辦人": "",
      "材料簽收": "",
      "備註": ""
    },
    {
      "日期": "",
      "領退項目": "",
      "品名": "",
      ...
    }
  ]
}
"""


def parse_and_clean_json(pdf_data, source_filename):
    if not pdf_data:
        return None

    workpiece_id = str(pdf_data.get("工件編號", "")).strip()
    records = pdf_data.get("紀錄", [])

    # 準備對應 Excel 標題的字典
    columns = {
        "日期": [], "領退項目": [], "品名": [], "包裝": [], 
        "數量": [], "申請人": [], "經辦人": [], "材料簽收": [], "備註": []
    }

    if isinstance(records, list):
        for row in records:
            for key in columns.keys():
                val = str(row.get(key, "")).strip()
                if val.lower() in ["null", "none", "[none]", "[]", "['', '', '']"]:
                    val = ""
                # 防呆佔位符：確保 \n 分割後空值還在，才能維持左右欄位對齊
                if not val:
                    val = " " 
                columns[key].append(val)

    export_data = {
        "來源檔名": source_filename,
        "工件編號": workpiece_id,
    }

    # 用 \n 把同一個工件的多筆紀錄接起來
    for key, val_list in columns.items():
        if any(str(v).strip() for v in val_list):
            export_data[key] = "\n".join(val_list)
        else:
            export_data[key] = ""

    return export_data