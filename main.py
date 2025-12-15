import openpyxl
import os
import json
import asyncio
import matplotlib.pyplot as plt
from collections import defaultdict
from playwright.async_api import async_playwright
from datetime import datetime
from dotenv import load_dotenv
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
from elsai_model.openai import OpenAIConnector

load_dotenv()

# --- Setup OpenAIConnector ---
llm = OpenAIConnector()

# ================= DIRECTORIES =================
screenshot_dir = "screenshots"
charts_dir = "charts"
os.makedirs(screenshot_dir, exist_ok=True)
os.makedirs(charts_dir, exist_ok=True)

report_rows = []

# ================= LOAD EXCEL =================
file_path = "input.xlsx"
wb = openpyxl.load_workbook(file_path)
ws = wb.active

# ================= HEADERS =================
headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]

def find_or_append_header(name):
    if name in headers:
        return headers.index(name) + 1
    col = ws.max_column + 1
    ws.cell(row=1, column=col).value = name
    headers.append(name)
    return col

result_column_index = find_or_append_header("AI Result")
reasoning_column_index = find_or_append_header("AI Reasoning")
manual_column_index = find_or_append_header("Manual Result")
date_column_index = find_or_append_header("Execution Date")

# Column formatting
ws.column_dimensions[get_column_letter(reasoning_column_index)].width = 80
ws.column_dimensions[get_column_letter(result_column_index)].width = 18

ws.cell(row=1, column=reasoning_column_index).alignment = Alignment(wrap_text=True)
ws.cell(row=1, column=result_column_index).alignment = Alignment(wrap_text=True)

# ================= CONFIG =================
MAX_RETRIES = 3
CONCURRENCY_LIMIT = 10

# ================= PAGE LOAD =================
async def get_page_text_with_retry(page, url, label):
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            await page.goto(url, timeout=20000)
            await page.wait_for_selector("body", timeout=10000)
            return await page.evaluate("document.body.innerText")
        except Exception as e:
            if attempt == MAX_RETRIES:
                raise
            await asyncio.sleep(1)

# ================= PROCESS ROW =================
async def process_row(browser, row_data, semaphore):
    async with semaphore:
        row_num, product_id, url, language_code = row_data

        if not product_id or not url:
            return (row_num, "Invalid data", "Missing product_id or URL", "")

        flix_url = f"https://media.flixcar.com/delivery/inpage/show/6/{language_code}/{product_id}?pn=ffd"
        screenshot_path = ""

        try:
            page_flix = await browser.new_page()
            page_url = await browser.new_page()

            try:
                flix_text, url_text = await asyncio.gather(
                    get_page_text_with_retry(page_flix, flix_url, "FLIX"),
                    get_page_text_with_retry(page_url, url, "URL")
                )
            except Exception as e:
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                screenshot_path = f"{screenshot_dir}/error_{product_id}_{timestamp}.png"
                try:
                    await page_flix.screenshot(path=screenshot_path)
                except:
                    pass
                return (row_num, "Page Error", str(e), screenshot_path)
            finally:
                await page_flix.close()
                await page_url.close()

        except Exception as e:
            return (row_num, "Page Error", str(e), screenshot_path)

        with open("prompt_template.txt", "r", encoding="utf-8") as f:
            prompt_template = f.read()

        prompt = prompt_template.format(
            flix_content=flix_text[:3000],
            url_content=url_text[:3000]
        )

        try:
            response = await llm.invoke(prompt)
            content = response.strip() if isinstance(response, str) else str(response)

            try:
                parsed = json.loads(content)
            except json.JSONDecodeError:
                start = content.find("{")
                end = content.rfind("}") + 1
                parsed = json.loads(content[start:end])

            return (
                row_num,
                parsed.get("label", "AI Error"),
                parsed.get("explanation", ""),
                screenshot_path
            )

        except Exception as e:
            return (row_num, "AI Error", str(e), screenshot_path)

# ================= BAR CHART =================
def generate_bar_chart(data, title, filename):
    if not data:
        return

    keys = sorted(data.keys())
    values = [data[k] for k in keys]

    plt.figure(figsize=(10, 5))
    plt.bar(keys, values)
    plt.title(title)
    plt.ylabel("Mismatch Count")
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()
    plt.savefig(filename)
    plt.close()

# ================= MAIN =================
async def main():
    rows_to_process = []

    for row in ws.iter_rows(min_row=2):
        rows_to_process.append((
            row[0].row,
            str(row[0].value).strip() if row[0].value else "",
            str(row[1].value).strip() if row[1].value else "",
            str(row[2].value).strip() if row[2].value else "en"
        ))

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        sem = asyncio.Semaphore(CONCURRENCY_LIMIT)

        results = await asyncio.gather(
            *[process_row(browser, r, sem) for r in rows_to_process]
        )

        await browser.close()

    # ================= WRITE EXCEL =================
    daily = defaultdict(int)
    weekly = defaultdict(int)
    monthly = defaultdict(int)

    for row_num, ai_label, ai_reason, screenshot in results:
        ws.cell(row=row_num, column=result_column_index).value = ai_label
        ws.cell(row=row_num, column=reasoning_column_index).value = ai_reason

        manual = ws.cell(row=row_num, column=manual_column_index).value
        date_cell = ws.cell(row=row_num, column=date_column_index)

        if not date_cell.value:
            date_cell.value = datetime.today()

        if manual and manual != ai_label:
            d = date_cell.value
            daily[d.strftime("%Y-%m-%d")] += 1
            weekly[d.strftime("%Y-W%U")] += 1
            monthly[d.strftime("%Y-%m")] += 1

        product_id = ws.cell(row=row_num, column=1).value
        url = ws.cell(row=row_num, column=2).value
        report_rows.append((product_id, url, ai_label, screenshot, ai_reason))

    wb.save("output.xlsx")

    # ================= GENERATE CHARTS =================
    generate_bar_chart(daily, "Daily Failure Trend", f"{charts_dir}/daily_failure.png")
    generate_bar_chart(weekly, "Weekly Failure Trend", f"{charts_dir}/weekly_failure.png")
    generate_bar_chart(monthly, "Monthly Failure Trend", f"{charts_dir}/monthly_failure.png")

    print("📊 Charts generated successfully")

    # ================= HTML REPORT =================
    html = """
    <html><head><title>AI Comparison Report</title></head><body>
    <h2>Flixmedia AI Report</h2>
    <table border="1" cellpadding="8">
    <tr><th>Product</th><th>URL</th><th>Result</th><th>Screenshot</th><th>Reason</th></tr>
    """

    for p, u, r, s, reason in report_rows:
        link = f'<a href="{s}">View</a>' if s else "-"
        html += f"<tr><td>{p}</td><td><a href='{u}'>Link</a></td><td>{r}</td><td>{link}</td><td>{reason}</td></tr>"

    html += "</table></body></html>"

    with open("report.html", "w", encoding="utf-8") as f:
        f.write(html)

    print("✅ Execution completed")

# ================= RUN =================
if __name__ == "__main__":
    asyncio.run(main())
