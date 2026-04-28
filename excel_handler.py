import openpyxl
from openpyxl.cell.cell import MergedCell

# 🧹 新增一個過濾器，專門清除 AI 產生的無效佔位符
def clean_ai_value(val):
    # 情況 1：如果傳進來真的是 Python 的 list
    if isinstance(val, list):
        # 檢查列表裡是不是全空字串或 None
        if all(not str(i).strip() or str(i).strip().lower() == 'none' for i in val):
            return ""
        val = str(val) # 如果裡面有東西，轉字串繼續處理

    s_val = str(val).strip()
    
    # 情況 2：對付已經被轉成字串的假陣列 (例如 "['', '', '']")
    # 把括號、引號、逗號、空格全部拔掉，看看還剩什麼
    check_str = s_val.lower().replace('[', '').replace(']', '').replace("'", "").replace('"', "").replace(',', '').replace(' ', '')
    
    # 如果拔掉符號後什麼都不剩 (代表原本是 ['', ''])，或者只剩下 none 的組合
    if check_str in ["", "none", "nonenonenone", "null", "nonenone"]:
        return ""
        
    return s_val

def batch_save_to_excel(excel_file, sheet_name, data_list):
    if not data_list:
        print("⚠️ 沒有資料需要寫入 Excel。")
        return

    try:
        wb = openpyxl.load_workbook(excel_file)
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            print(f"❌ 在檔案中找不到工作表：{sheet_name}")
            return
    except Exception as e:
        print(f"❌ 開啟 Excel 時發生錯誤：{e}")
        return

    # 🎯 修正 1：終極 3 層標題讀取 (兼容新舊版表單)
    header_map = {}
    last_row1_val = ""
    last_row2_val = ""

    for col_idx in range(1, ws.max_column + 1):
        val1 = str(ws.cell(row=1, column=col_idx).value or "").strip()
        val2 = str(ws.cell(row=2, column=col_idx).value or "").strip()
        val3 = str(ws.cell(row=3, column=col_idx).value or "").strip()
        
        # 處理合併儲存格的標題向右延伸
        if val1 and val1 not in ["None", ""]: last_row1_val = val1
        else: val1 = last_row1_val
            
        if val2 and val2 not in ["None", ""]: last_row2_val = val2
        else: val2 = last_row2_val
            
        v1_clean = val1.replace("、", "及") 
        v2_clean = val2.replace("、", "及")
        v3_clean = val3.replace("、", "及")

        # 建立多重對應，確保 AI 的 Key 怎麼組都抓得到
        if v3_clean and v3_clean != "None":
            header_map[v3_clean] = col_idx                   # 格式如: 備品資料
            if v2_clean and v2_clean != "None":
                header_map[f"{v2_clean}-{v3_clean}"] = col_idx # 格式如: 點檢項目-備品資料
        
        if v2_clean and v2_clean != "None":
            header_map[v2_clean] = col_idx                   # 格式如: PUMP資料
            if v1_clean and v1_clean != "None":
                header_map[f"{v1_clean}-{v2_clean}"] = col_idx # 格式如: 施工工序-材料/程序
                
        if v1_clean and v1_clean != "None":
            header_map[v1_clean] = col_idx                   # 格式如: 工件編號

    if "工件編號" not in header_map:
        print("❌ 標題解析失敗，找不到「工件編號」對應的欄位！")
        return
    workpiece_col_idx = header_map["工件編號"]

    # 🎯 修正 2：改從「第 4 列」開始掃描資料 (避開第 3 列的標題)
    existing_records = {}
    occupied_rows = set()  
    actual_max_row = 3 # 基準線拉到第 3 列

    for row_idx in range(4, ws.max_row + 1): # <--- 這裡改為 4
        cell = ws.cell(row=row_idx, column=workpiece_col_idx)
        is_merged = False
        
        for merged_range in ws.merged_cells.ranges:
            if cell.coordinate in merged_range:
                is_merged = True
                for r in range(merged_range.min_row, merged_range.max_row + 1):
                    occupied_rows.add(r)
                actual_max_row = max(actual_max_row, merged_range.max_row)
                top_left_val = ws.cell(row=merged_range.min_row, column=merged_range.min_col).value
                if top_left_val and str(top_left_val).strip() and str(top_left_val) != "None":
                    existing_records[str(top_left_val).strip()] = merged_range.min_row
                break
        
        if not is_merged:
            val = cell.value
            if val and str(val).strip() and str(val) != "None":
                existing_records[str(val).strip()] = row_idx
                occupied_rows.add(row_idx)
                actual_max_row = max(actual_max_row, row_idx)

    empty_rows = [r for r in range(4, actual_max_row + 1) if r not in occupied_rows] # <--- 這裡也改為 4
    empty_rows.sort()
    next_new_row = actual_max_row + 1

   # 3. 批次寫入 / 覆蓋每一筆資料
    multi_row_columns = [
        "施工工序-材料/程序",
        "施工工序-施工人員",
        "材料及施工程序變更紀錄-變動項目",
        "材料及施工程序變更紀錄-主管簽核",
        "未按規定施工記錄",
        # 👇 新增以下「領料紀錄」專用的欄位
        "日期",
        "領退項目",
        "項目",
        "品名",
        "包裝",
        "數量",
        "申請人",
        "經辦人",
        "材料簽收",
        "備註"
    ]

    for data in data_list:
        workpiece_id = str(data.get("工件編號", "")).strip()

        # 🎯 步驟 A：清洗資料並計算所需列數
        parsed_multi_data = {}
        max_lines = 1

        for k, v in data.items():
            # ✨ 使用我們新建的過濾器，把 [None, None] 變成空白
            clean_v = clean_ai_value(v) 
            
            if k in multi_row_columns:
                # ⚠️ 修正：直接 split，絕對不能刪除空行，否則同一筆紀錄的左右欄位會錯位！
                lines = clean_v.split('\n') if clean_v else []
                parsed_multi_data[k] = lines
                if len(lines) > max_lines:
                    max_lines = len(lines)
            else:
                parsed_multi_data[k] = clean_v

        # 🎯 步驟 B：決定目標起始列
        if workpiece_id and workpiece_id in existing_records:
            start_row = existing_records[workpiece_id]
            print(f"🔄 覆蓋已存在工件: {workpiece_id} (第 {start_row} 列，共需 {max_lines} 列)")
        else:
            if empty_rows:
                start_row = empty_rows.pop(0)
                print(f"♻️ 填補空白列: 新工件 {workpiece_id} (第 {start_row} 列，共需 {max_lines} 列)")
            else:
                start_row = next_new_row
                next_new_row += max_lines
                print(f"➕ 新增工件至底部: {workpiece_id} (第 {start_row} 列，共需 {max_lines} 列)")
            
            if workpiece_id:
                existing_records[workpiece_id] = start_row

        end_row = start_row + max_lines - 1

        # 🎯 步驟 C：寫入資料與動態合併儲存格
        for key, value in parsed_multi_data.items():
            search_key = key.replace("、", "及") 
            
            if search_key in header_map:
                col_idx = header_map[search_key]

                if key in multi_row_columns:
                    for i, line_val in enumerate(value):
                        cell = ws.cell(row=start_row + i, column=col_idx)
                        for merged_range in list(ws.merged_cells.ranges):
                            if cell.coordinate in merged_range:
                                ws.unmerge_cells(str(merged_range))
                        cell.value = line_val
                else:
                    write_val = value 
                    
                    cell = ws.cell(row=start_row, column=col_idx)
                    for merged_range in list(ws.merged_cells.ranges):
                        if cell.coordinate in merged_range:
                            ws.unmerge_cells(str(merged_range))
                    
                    ws.cell(row=start_row, column=col_idx, value=write_val)
                    
                    if max_lines > 1:
                        try:
                            ws.merge_cells(start_row=start_row, start_column=col_idx, end_row=end_row, end_column=col_idx)
                            ws.cell(row=start_row, column=col_idx).alignment = openpyxl.styles.Alignment(vertical='center', horizontal='center')
                        except Exception:
                            pass 

    try:
        wb.save(excel_file)
        print(f"🎉 成功將 {len(data_list)} 筆資料寫入 Excel！")
    except PermissionError:
        print("❌ 儲存失敗！請確認 Excel 檔案是否正被開啟中，請關閉後再試一次。")
    except Exception as e:
        print(f"❌ 儲存 Excel 時發生錯誤：{e}")