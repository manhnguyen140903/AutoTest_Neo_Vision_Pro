# pip install pandas openpyxl requests
import pandas as pd
import requests
import json
import re
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont

# --- CẤU HÌNH API ---
API_KEY = "AIzaSyAV2yL0QK5tpO7Yj8fBg_uRITC93ch0ugs"   # <-- thay bằng API key của bạn
API_URL = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={API_KEY}"
headers = {"Content-Type": "application/json"}

# --- ĐỌC FILE EXCEL ---
file_path = r"C:\Users\Admin\Documents\DATA TEST\Auto test\New2.xlsx"
df = pd.read_excel(file_path)

# Tạo cột mới nếu chưa có
for col in ["percent", "detail error", "highlighted_actual"]:
    if col not in df.columns:
        df[col] = ""

# --- VÒNG LẶP QUA TỪNG HÀNG ---
for idx, row in df.iterrows():
    expected = str(row.get("expected transcription", "")).strip()
    actual = str(row.get("actual transcription", "")).strip()

    prompt = f"""
You are a judge for evaluating the accuracy of a speech recognition system.

**Input Requirements:**

  - **Expected transcription:** `{expected}`
  - **Actual transcription:** `{actual}`

**Task:**

1.  **Compare and Categorize:**

      - Compare each word in the `actual transcription` to the `expected transcription` at the same position.
      - Categorize words into three groups:
          - **Wrong:** A word in the `actual` transcription that differs from the `expected` transcription at the same position.
          - **Missing:** A word present in the `expected` transcription but not in the `actual` transcription.
          - **Extra:** A word present in the `actual` transcription but not in the `expected` transcription.

2.  **Calculate the Percentage: absolutely accurate credit requirements**

      - Use the following formula to calculate the percentage of correct words:
      - `(Total words in expected - number of wrong words - number of missing words - number of extra words) / Total words in expected * 100`
      - Round the result to two decimal places.

**Output Format:**
ONLY Respond in JSON format with two main fields in VIETNAMESE:

  - **`percent`**: The accuracy percentage.
  - **`detail_error`**: An object containing lists for wrong( include expected and actual), missing, and extra words.

<!-- end list -->
    """

    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": 0.0}
    }

    try:
        response = requests.post(API_URL, headers=headers, data=json.dumps(payload))
        response.raise_for_status()
        data = response.json()

        if "candidates" in data and len(data["candidates"]) > 0:
            generated_text = data["candidates"][0]["content"]["parts"][0]["text"]
            print(f"✅ Kết qủa: {generated_text}")
            try:
                clean_text = re.sub(r"^```json\s*|\s*```$", "", generated_text.strip(), flags=re.DOTALL)
                result = json.loads(clean_text)
            except Exception as e:
                print(f"Lỗi parse JSON tại hàng {idx}: {e}")
                result = {"percent": 0, "detail error": {}}

            # lấy detail_error/detail error
            detail_error = (
                result.get("detail error")
                or result.get("detail_error")
                or {}
            )

            df.loc[idx, "percent"] = result.get("percent", 0)
            df.loc[idx, "detail error"] = json.dumps(detail_error, ensure_ascii=False)
            df.loc[idx, "full content"] = generated_text
        else:
            print(f"Hàng {idx}: Không có dữ liệu trả về từ API")

    except Exception as e:
        print(f"Lỗi khi xử lý hàng {idx}: {e}")

# --- LƯU FILE ---
output_path = file_path.replace(".xlsx", "_validated.xlsx")
df.to_excel(output_path, index=False)
print(f"✅ Đã lưu kết quả vào: {output_path}")

# --- HIGHLIGHT LỖI TRONG FILE EXCEL ---
wb = load_workbook(output_path)
ws = wb.active

# Xác định cột actual transcription
actual_col = None
for i, col in enumerate(df.columns, start=1):
    if col == "actual transcription":
        actual_col = i
        break

if actual_col:
    for idx, row in df.iterrows():
        actual = str(row["actual transcription"])
        try:
            detail_error = json.loads(row["detail error"])
        except:
            detail_error = {}

        words = actual.split()
        rt = CellRichText()

        wrong_list = detail_error.get("wrong", [])
        missing_list = detail_error.get("missing", [])
        extra_list = detail_error.get("extra", [])

        used_wrong = []

        for w in words:
            if (
                    (w in wrong_list and used_wrong.count(w) < wrong_list.count(w))
                    or (w in extra_list)
            ):
                rt.append(TextBlock(InlineFont(color="FF0000", b=True), w + " "))
                used_wrong.append(w)
            else:
                rt.append(TextBlock(InlineFont(color="000000"), w + " "))

        # highlight từ thiếu (missing) → thêm cuối
        for m in missing_list:
            rt.append(TextBlock(InlineFont(color="FF0000", b=True), f"[{m}] "))

        ws.cell(row=idx + 2, column=actual_col).value = rt

wb.save(output_path)
print(f"✅ Đã highlight lỗi trong file: {output_path}")
