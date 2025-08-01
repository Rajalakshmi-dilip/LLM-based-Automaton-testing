import openpyxl
import time
import random
import os
from playwright.sync_api import sync_playwright
from openai import OpenAI
from datetime import datetime
from dotenv import load_dotenv
load_dotenv()

# Setup OpenAI API
client = OpenAI(api_key=os.getenv("OPENAI_API_KEY"))
model = "gpt-4o"

# Prepare screenshot and report directories
screenshot_dir = "screenshots"
os.makedirs(screenshot_dir, exist_ok=True)
report_rows = []

# Load Excel
file_path = "input.xlsx"
wb = openpyxl.load_workbook(file_path)
ws = wb.active

# Add "AI Result" header if not present
if ws.cell(row=1, column=ws.max_column).value != "AI Result":
    ws.cell(row=1, column=ws.max_column + 1).value = "AI Result"
result_column_index = ws.max_column

# Retry config
MAX_RETRIES = 3

# Page loading function
def get_page_text_with_retry(page, url, label="Page"):
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            print(f"🔄 Attempt {attempt} loading {label}...")
            page.goto(url, timeout=20000)
            page.wait_for_selector("body", timeout=10000)
            time.sleep(1)
            return page.inner_text("body")
        except Exception as e:
            print(f"⚠️ Attempt {attempt} failed for {label}: {e}")
            if attempt == MAX_RETRIES:
                raise
            time.sleep(2)

# Loop through input rows
for row in ws.iter_rows(min_row=2, values_only=False):
    product_id = str(row[0].value).strip() if row[0].value else ""
    url = str(row[1].value).strip() if row[1].value else ""
    language_code = str(row[2].value).strip() if row[2].value else "en"
    result_cell = ws.cell(row=row[0].row, column=result_column_index)

    if not product_id or not url:
        result_cell.value = "Invalid data"
        report_rows.append((product_id, url, "Invalid data", ""))
        continue

    flix_url = f"https://media.flixcar.com/delivery/inpage/show/6/{language_code}/{product_id}?pn=ffd"
    screenshot_path = ""

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page(user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/114.0 Safari/537.36")

            try:
                flix_content = get_page_text_with_retry(page, flix_url, label="FLIX Page")
                time.sleep(1)
                url_content = get_page_text_with_retry(page, url, label="Target URL")
            except Exception as e:
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                screenshot_path = f"{screenshot_dir}/error_{product_id}_{timestamp}.png"
                page.screenshot(path=screenshot_path)
                print(f"📸 Screenshot saved: {screenshot_path}")
                result_cell.value = "Page Error"
                report_rows.append((product_id, url, "Page Error", screenshot_path))
                browser.close()
                continue

            browser.close()

    except Exception as e:
        print(f"🚫 Final error loading pages for product ID {product_id}: {e}")
        result_cell.value = "Page Error"
        report_rows.append((product_id, url, "Page Error", ""))
        continue

    # AI Comparison
    prompt = f"""
You are comparing product descriptions from two web pages. Respond with only one of the following words:
- "Match": if both pages describe the same product with similar information
- "No Match": if both pages show product descriptions but refer to different products
- "General": if the second page (URL page) is a homepage or category page and the URL does NOT contain any specific product description
- "Page Error": if the second page shows a login/sign-in prompt, an error message, or is not accessible

Description 1 (FLIX Page): {flix_content[:3000]}
Description 2 (URL Page): {url_content[:3000]}
"""

    try:
        response = client.chat.completions.create(
            model=model,
            messages=[{"role": "user", "content": prompt}],
            temperature=0
        )
        result = response.choices[0].message.content.strip()
        print(f"✅ Row {row[0].row} Result: {result}")

        if result in ["Match", "No Match", "General", "Page Error"]:
            result_cell.value = result
        else:
            result = "AI Error"
            result_cell.value = result

        report_rows.append((product_id, url, result, ""))

    except Exception as e:
        print(f"💥 OpenAI error: {e}")
        result_cell.value = "AI Error"
        report_rows.append((product_id, url, "AI Error", ""))

    time.sleep(random.uniform(1.5, 3.5))

# Save output Excel
output_file_path = "output.xlsx"
wb.save(output_file_path)
print("✅ Completed. Check output.xlsx for results.")

# Generate HTML Report
html_report = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <title>Flixmedia AI Report</title>
    <style>
        body { font-family: Arial; background-color: #f4f4f4; padding: 20px; }
        table { width: 100%; border-collapse: collapse; background: white; box-shadow: 0 0 10px rgba(0,0,0,0.1); }
        th, td { border: 1px solid #ccc; padding: 10px; text-align: left; }
        th { background-color: #007bff; color: white; }
        tr:nth-child(even) { background-color: #f9f9f9; }
        a { color: #007bff; text-decoration: none; }
    </style>
</head>
<body>
    <h1>📝 Flixmedia AI Comparison Report</h1>
    <table>
        <tr>
            <th>Product ID</th>
            <th>URL</th>
            <th>Result</th>
            <th>Screenshot</th>
        </tr>
"""

for product_id, url, result, screenshot in report_rows:
    screenshot_link = f'<a href="{screenshot}">View</a>' if screenshot else "-"
    html_report += f"""
        <tr>
            <td>{product_id}</td>
            <td><a href="{url}" target="_blank">Link</a></td>
            <td>{result}</td>
            <td>{screenshot_link}</td>
        </tr>
    """

html_report += """
    </table>
</body>
</html>
"""

# Save HTML report
with open("report.html", "w", encoding="utf-8") as f:
    f.write(html_report)

print("📄 HTML report generated: report.html")
