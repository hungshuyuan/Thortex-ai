import base64
import httpx
import json
import re
import fitz  # pymupdf

def ask_ai_about_pdf(pdf_path,prompt_text):
    try:
        doc = fitz.open(pdf_path)
    except Exception as e:
        print(f"❌ 無法開啟 PDF 檔案：{e}")
        return None

    content = []
    for page in doc:
        pix = page.get_pixmap(dpi=150)
        img_bytes = pix.tobytes("jpeg")
        b64 = base64.b64encode(img_bytes).decode()
        content.append({
            "type": "image_url",
            "image_url": {"url": f"data:image/jpeg;base64,{b64}"}
        })

    content.append({
        "type": "text",
        "text": prompt_text

    })

    payload = {
        "model": "qwen2.5vl:72b",
        "messages": [{"role": "user", "content": content}]
    }

    # 加入 API Key 的 Headers
    headers = {
        "Authorization": "Bearer QzExMzExODIxMjoxNzc0ODY3NDQ2OjQxMDI5MDIzYjU5MDBlYjMyMWUyYzY0MTM3Njc4OGVlOWQ1ZjQyZDFjNjE2MjFjN2FmNTUxNjczMTkzZDU0OTc=",
        "Content-Type": "application/json"
    }

    try:
        resp = httpx.post(
            "https://b225.54ucl.com/capystar/v1/chat/completions",
            json=payload,
            headers=headers,  # 這裡傳入 headers
            timeout=300
        )
        print(f"伺服器狀態碼: {resp.status_code}")

        if resp.status_code == 200:
            result = resp.json()
            
            # 確保 API 回傳格式如預期
            if "choices" in result and len(result["choices"]) > 0:
                # 1. 提取 AI 實際回傳的文字內容
                ai_text = result["choices"][0]["message"]["content"].strip()

                # 2. 使用正規表達式，直接抓取第一對大括號 { ... } 或中括號 [ ... ] 裡面的所有內容
                json_match = re.search(r'(\{.*\}|\[.*\])', ai_text, re.DOTALL)

                if json_match:
                    clean_json_str = json_match.group(1)
                else:
                    # 如果找不到括號，就直接用原始字串試試看
                    clean_json_str = ai_text

                # 3. 嘗試將清理後的字串解析為真正的 JSON
                try:
                    parsed_json = json.loads(clean_json_str)
                    print("\n🤖 成功解析 AI 回傳的 JSON 資料！")
                    return parsed_json
                except json.JSONDecodeError as e:
                    print(f"❌ 解析 JSON 失敗：{e}")
                    print(f"AI 輸出的原始字串為：\n{ai_text}")
                    print(f"嘗試解析的乾淨字串為：\n{clean_json_str}")
                    return None
            else:
                print("❌ API 回傳了意料之外的格式：", result)
                return None
        else:
            print(f"❌ 請求失敗！狀態碼：{resp.status_code}")
            print(f"伺服器實際回傳內容：\n{resp.text}")
            return None

    except httpx.RequestError as e:
        print(f"❌ 網路請求發生錯誤：{e}")
        return None
    except Exception as e:
        print(f"❌ 發生未知的錯誤：{e}")
        return None