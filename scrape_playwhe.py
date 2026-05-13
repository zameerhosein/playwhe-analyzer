import re
import time
import argparse
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from bs4 import BeautifulSoup

BASE_URL = "https://www.nlcbplaywhelotto.com/nlcb-play-whe-results/"
MONTHS = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
START_YEAR = 1994
MARKS = {
    1:"Centipede", 2:"Old Lady", 3:"Caraille", 4:"Dead Man", 5:"Parson Man",
    6:"Belly", 7:"Hog", 8:"Tiger", 9:"Cattle", 10:"Monkey", 11:"Corbeau",
    12:"King", 13:"Crapaud", 14:"Money", 15:"Sick Woman", 16:"Jamette",
    17:"Pigeon", 18:"Water Boat", 19:"Horse", 20:"Dog", 21:"Mouth", 22:"Rat",
    23:"House", 24:"Queen", 25:"Morocoy", 26:"Fowl", 27:"Little Snake",
    28:"Red Fish", 29:"Opium Man", 30:"House Cat", 31:"Parrot", 32:"Shrimps",
    33:"Spider", 34:"Blind Man", 35:"Big Snake", 36:"Donkey",
}


def start_browser(headless=True):
    options = Options()
    if headless:
        options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1280,900")
    options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
    service = Service(ChromeDriverManager().install())
    return webdriver.Chrome(service=service, options=options)


def parse_results(driver):
    rows = []
    try:
        time.sleep(2)
        soup = BeautifulSoup(driver.page_source, "html.parser")
        lines = [l.strip() for l in soup.get_text(separator="\n").split("\n") if l.strip()]

        day_names = {"Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"}
        time_slots = {"Morning","Midday","Afternoon","Evening"}

        current_date = None
        current_day = None
        i = 0

        while i < len(lines):
            line = lines[i]

            date_match = re.match(r"(\d{1,2})[-/](\w{3})[-/](\d{2,4})", line)
            if date_match:
                d, m, y = date_match.groups()
                yr = int(y) if len(y) == 4 else 2000 + int(y)
                try:
                    current_date = datetime.strptime(f"{d}-{m}-{yr}", "%d-%b-%Y")
                except:
                    pass

            if line in day_names:
                current_day = line

            if line in time_slots:
                draw_time = line
                draw_num = ""
                number = ""
                mark = ""

                for j in range(i + 1, min(i + 15, len(lines))):
                    l2 = lines[j]

                    dn = re.match(r"Draw\s*#?\s*(\d+)", l2, re.IGNORECASE)
                    if dn:
                        draw_num = dn.group(1)
                        continue

                    nm = re.match(r"^(\d{1,2})\s+([A-Za-z][A-Za-z\s]{1,25})$", l2)
                    if nm and not number:
                        number = nm.group(1)
                        mark = nm.group(2).strip()
                        break

                    if re.match(r"^\d{1,2}$", l2) and not number:
                        number = l2
                        mark = MARKS.get(int(l2), "")
                        break

                    if l2 in time_slots or re.match(r"\d{1,2}[-/]\w{3}[-/]\d{2,4}", l2):
                        break

                if number and current_date:
                    rows.append({
                        "Draw #": draw_num,
                        "Date": current_date.strftime("%d-%b-%Y"),
                        "Day": current_day or current_date.strftime("%A"),
                        "Draw Time": draw_time,
                        "Number": int(number),
                        "Mark": mark
                    })

            i += 1

    except Exception as e:
        print(f"    Error reading page: {e}")

    return rows


def get_month(driver, year, month):
    try:
        driver.get(BASE_URL)
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.NAME, "playwhe_month"))
        )
        time.sleep(1)

        Select(driver.find_element(By.NAME, "playwhe_month")).select_by_visible_text(MONTHS[month - 1])
        Select(driver.find_element(By.NAME, "playwhe_year")).select_by_value(str(year))
        driver.find_element(By.NAME, "dateBtn").click()

        time.sleep(2)
        return parse_results(driver)

    except Exception as e:
        print(f"    Could not load {MONTHS[month-1]} {year}: {e}")
        return []


def save_to_excel(all_rows, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Play Whe Results"

    header_font = Font(name="Arial", bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1A4F8A")
    header_align = Alignment(horizontal="center", vertical="center")

    headers = ["Draw #", "Date", "Day", "Draw Time", "Number", "Mark"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    row_fill = PatternFill("solid", fgColor="EBF1F8")
    row_font = Font(name="Arial", size=10)
    center = Alignment(horizontal="center")

    for ri, row in enumerate(all_rows, 2):
        values = [row["Draw #"], row["Date"], row["Day"], row["Draw Time"], row["Number"], row["Mark"]]
        for ci, val in enumerate(values, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font = row_font
            cell.alignment = center
            if ri % 2 == 0:
                cell.fill = row_fill

    for i, w in enumerate([10, 14, 12, 12, 10, 16], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A2"

    summary = wb.create_sheet("Summary")
    summary["A1"] = "Play Whe Results Summary"
    summary["A1"].font = Font(name="Arial", bold=True, size=14)
    summary["A3"] = "Total draws:"
    summary["B3"] = len(all_rows)
    summary["A4"] = "Date range:"
    summary["B4"] = f"{all_rows[0]['Date']} to {all_rows[-1]['Date']}" if all_rows else ""
    summary["A5"] = "Generated:"
    summary["B5"] = datetime.now().strftime("%d-%b-%Y %H:%M")

    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--from-year", type=int, default=START_YEAR)
    parser.add_argument("--to-year", type=int, default=datetime.now().year)
    parser.add_argument("--output", default="playwhe_results.xlsx")
    parser.add_argument("--show-browser", action="store_true")
    args = parser.parse_args()

    now = datetime.now()

    print(f"Play Whe Scraper")
    print(f"Scraping {args.from_year} to {args.to_year}")
    print(f"Output: {args.output}")
    print(f"Starting browser...\n")

    driver = start_browser(headless=not args.show_browser)
    all_rows = []
    no_data = 0
    done = 0

    total_months = sum(
        (now.month if y == now.year else 12)
        for y in range(args.from_year, args.to_year + 1)
    )

    try:
        for year in range(args.from_year, args.to_year + 1):
            max_month = now.month if year == now.year else 12
            for month in range(1, max_month + 1):
                done += 1
                pct = done / total_months * 100
                print(f"  [{pct:5.1f}%] Fetching {MONTHS[month-1]} {year}...", end="", flush=True)

                rows = get_month(driver, year, month)
                if rows:
                    all_rows.extend(rows)
                    print(f" {len(rows)} draws")
                else:
                    no_data += 1
                    print(" (no data)")

    finally:
        driver.quit()

    print(f"\nDone. {len(all_rows)} draws collected, {no_data} months with no data.")

    if all_rows:
        print(f"Saving to {args.output}...")
        save_to_excel(all_rows, args.output)
        print(f"Saved. Open {args.output} in Excel.")
    else:
        print("No data was collected.")


if __name__ == "__main__":
    main()