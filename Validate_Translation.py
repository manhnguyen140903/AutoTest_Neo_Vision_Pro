# Cài thư viện nếu chưa có:
# pip install pandas openpyxl requests

import pandas as pd
import requests
import json
import re

# --- CẤU HÌNH API KEY VÀ URL ---
API_KEY = "AIzaSyBuvttgHdSCvnv48pgGVNKZTW3g-PpuYwU"   # <-- thay bằng API key của bạn
API_URL = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={API_KEY}"

headers = {"Content-Type": "application/json"}

# --- ĐỌC FILE EXCEL ---
file_path = r"C:\Users\Admin\Documents\DATA TEST\Auto test\New Microsoft Excel Worksheet.xlsx"  # chỉnh lại đường dẫn file của bạn
df = pd.read_excel(file_path)
# Ép kiểu dữ liệu của các cột mới về string
df = df.astype({
    "official translation": "string",
    "score": "string",
    "detail error": "string",
    "ranking": "string"
}, errors="ignore")

# --- VÒNG LẶP QUA TỪNG HÀNG ---
for idx, row in df.iterrows():
    source_text = row["source_text"]
    user_translation = row["user_translation"]
    google_translation = row["google_translation"]
    chatgpt_translation = row["chatgpt_translation"]

    prompt = f"""
    You are a professional and absolutely accurate translation evaluator. 
    Your task is to compare and grade the translations.

    **Original text (source):**
    {source_text}

    **Three translations:**
    1. User system translation: {user_translation}
    2. Google Translate: {google_translation}
    3. ChatGPT translation: {chatgpt_translation}

    **Requirements:**
    1. Re-translate the source text into Vietnamese, producing the most accurate translation possible (gold standard).
    2. Compare each translation with the gold standard according to the following criteria (ignore line breaks, treat as continuous text):
       - Grammar correctness.
       - Semantic accuracy.
       - Tone and register.
       - Naturalness.
    3. Point out the errors or shortcomings in each translation.
    4. Grade each translation on a scale of 0–10 
       (Grammar 2 points, Semantics 5 points, Tone 1 point, Naturalness 2 points).
    5. Rank the three translations from best to worst.

    **Expected output in VIETNAMESE: return data strictly in JSON format with exactly 3 fields**
    - official translation: The gold-standard translation (your translation).
    - score: Detailed scoring table for the 3 translations.
    - detail error: Summary analysis of errors for each translation.
    """

    payload = {
        "contents": [
            {"parts": [{"text": prompt}]}
        ],
        "generationConfig": {"temperature": 0.0}
    }

    try:
        response = requests.post(API_URL, headers=headers, data=json.dumps(payload))
        response.raise_for_status()
        data = response.json()

        if "candidates" in data and len(data["candidates"]) > 0:
            generated_text = data["candidates"][0]["content"]["parts"][0]["text"]
            print(f"Kết quả: {generated_text}")
            try:
                # Loại bỏ ```json và ```
                clean_text = re.sub(r"^```json\s*|\s*```$", "", generated_text.strip(), flags=re.DOTALL)
                result = json.loads(clean_text)
            except Exception as e:
                print(f"Lỗi parse JSON tại hàng {idx}: {e}")
                result = {
                    "official translation": "",
                    "score": "",
                    "detail error": "",
                    "ranking": generated_text  # fallback: giữ nguyên text
                }

            # official translation
            df.loc[idx, "official translation"] = str(result.get("official translation", ""))

            # score
            df.loc[idx, "score"] = json.dumps(result.get("score", {}), ensure_ascii=False)

            # detail error (chấp nhận cả detail_error và detail error)
            df.loc[idx, "detail error"] = json.dumps(
                result.get("detail error", result.get("detail_error", {})),
                ensure_ascii=False
            )

            # ranking (ghép list thành chuỗi)
            ranking = result.get("ranking", [])
            if isinstance(ranking, list):
                df.loc[idx, "ranking"] = " > ".join(ranking)
            else:
                df.loc[idx, "ranking"] = str(ranking)


        else:
            print(f"Hàng {idx}: Không có dữ liệu trả về từ API")

    except Exception as e:
        print(f"Lỗi khi xử lý hàng {idx}: {e}")

# --- LƯU LẠI FILE ---
output_path = file_path.replace(".xlsx", "_evaluated.xlsx")
df.to_excel(output_path, index=False)
print(f"Đã lưu kết quả vào: {output_path}")
