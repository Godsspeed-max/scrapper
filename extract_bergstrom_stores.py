import csv
import re
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait

LOCATIONS_URL = "https://www.bergstromauto.com/locations.html"
OUTPUT_CSV = Path(__file__).parent / "bergstrom_locations.csv"
OUTPUT_XLSX = Path(__file__).parent / "bergstrom_locations.xlsx"

FIELDNAMES = [
    "store_code",
    "Business Name",
    "Address",
    "Phone",
    "Operating Hours",
    "google_map_link",
    "Website",
    "Latitude",
    "Longitude",
]

DAYS_SHORT = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
DAYS_FULL = [
    "monday",
    "tuesday",
    "wednesday",
    "thursday",
    "friday",
    "saturday",
    "sunday",
]


def create_driver(eager: bool = False) -> webdriver.Chrome:
    """Create a configured headless Chrome WebDriver instance."""
    options = Options()
    options.add_argument("--headless=new")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")
    options.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    )
    if eager:
        options.page_load_strategy = "eager"
    driver = webdriver.Chrome(options=options)
    driver.set_page_load_timeout(20)
    return driver


def extract_coords_from_url(url: str | None) -> tuple[float | None, float | None]:
    """Extract (latitude, longitude) from a Google Maps URL if present."""
    if not url:
        return None, None
    # Prefer exact pin coordinates (!3dLAT!4dLNG) over viewport center (@LAT,LNG)
    pin_match = re.search(r"!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)", url)
    if pin_match:
        return float(pin_match.group(1)), float(pin_match.group(2))
    center_match = re.search(r"@(-?\d+\.\d+),(-?\d+\.\d+)", url)
    if center_match:
        return float(center_match.group(1)), float(center_match.group(2))
    return None, None


def clean_phone(raw_phone: str) -> str:
    """Extract formatted phone number from text like 'Body Shop: (920) 749-5800'."""
    match = re.search(r"\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4}", raw_phone)
    return match.group(0).strip() if match else raw_phone.strip()


def format_grouped_hours(day_hours: list[str]) -> str:
    """Group consecutive days with identical hours into a concise string."""
    if len(day_hours) != 7:
        return ""
    groups: list[tuple[int, int, str]] = []
    start = 0
    for i in range(1, 7):
        if day_hours[i] != day_hours[start]:
            groups.append((start, i - 1, day_hours[start]))
            start = i
    groups.append((start, 6, day_hours[start]))

    parts = []
    for s, e, hrs in groups:
        day_label = DAYS_SHORT[s] if s == e else f"{DAYS_SHORT[s]}-{DAYS_SHORT[e]}"
        parts.append(f"{day_label}: {hrs}")
    return ", ".join(parts)


def parse_sales_hours(body_text: str) -> str:
    """Parse Monday-Sunday Sales hours from a dealership hours/contact page."""
    lines = [ln.strip() for ln in body_text.splitlines() if ln.strip()]
    start_idx = 0
    for idx, ln in enumerate(lines):
        low = ln.lower()
        if low in ("sales", "sales hours") or "hours of operation" in low:
            start_idx = idx
            break

    time_range_re = re.compile(
        r"(\d{1,2}(?::\d{2})?\s*[ap]m)\s*[-–to]*\s*(\d{1,2}(?::\d{2})?\s*[ap]m)",
        re.IGNORECASE,
    )
    closed_re = re.compile(r"\bclosed\b", re.IGNORECASE)

    extracted: list[str] = []
    for ln in lines[start_idx : start_idx + 45]:
        low = ln.lower()
        if any(stop in low for stop in ("service hours", "parts hours")) and len(extracted) >= 7:
            break
        m = time_range_re.search(ln)
        if m:
            open_t = re.sub(r"\s+", "", m.group(1)).upper()
            close_t = re.sub(r"\s+", "", m.group(2)).upper()
            extracted.append(f"{open_t} - {close_t}")
        elif closed_re.search(ln) and "open closed" not in low:
            extracted.append("Closed")
        if len(extracted) == 7:
            break

    if len(extracted) == 7:
        return format_grouped_hours(extracted)
    return ""


def fetch_hours_for_batch(items: list[tuple[int, str]]) -> dict[int, str]:
    """Fetch operating hours for a batch of (index, url) pairs using one driver."""
    results: dict[int, str] = {}
    if not items:
        return results
    driver = create_driver(eager=True)
    try:
        for idx, url in items:
            try:
                driver.get(url)
                WebDriverWait(driver, 6).until(
                    lambda d: "monday" in d.find_element(By.TAG_NAME, "body").text.lower()
                )
                body_text = driver.find_element(By.TAG_NAME, "body").text
                results[idx] = parse_sales_hours(body_text)
            except Exception:
                try:
                    body_text = driver.find_element(By.TAG_NAME, "body").text
                    results[idx] = parse_sales_hours(body_text)
                except Exception:
                    results[idx] = ""
    finally:
        driver.quit()
    return results


def parse_locations_html(html: str) -> tuple[list[dict], list[tuple[int, str]]]:
    """Parse store cards from locations.html and return (rows, hours_urls)."""
    soup = BeautifulSoup(html, "html.parser")
    cards = soup.select("div.grid-item.location")
    rows: list[dict] = []
    hours_tasks: list[tuple[int, str]] = []

    for idx, card in enumerate(cards):
        name_el = card.select_one("h3.location__name")
        business_name = (
            re.sub(r"\s+", " ", name_el.get_text(" ", strip=True)) if name_el else ""
        )

        addr_a = card.select_one("li.location__address address a")
        address = (
            re.sub(r"\s+", " ", addr_a.get_text(" ", strip=True)) if addr_a else ""
        )
        map_link = addr_a.get("href") if addr_a else None
        lat, lng = extract_coords_from_url(map_link)

        phone_a = card.select_one("li.location__phone a")
        phone = clean_phone(phone_a.get_text(" ", strip=True)) if phone_a else ""

        website = ""
        hours_url = ""
        for a in card.select("ul.location__options a[href]"):
            label = a.get_text(" ", strip=True).lower()
            if "visit site" in label:
                website = a["href"].strip()
            elif "view hours" in label:
                hours_url = a["href"].strip()

        if hours_url:
            hours_tasks.append((idx, hours_url))

        rows.append(
            {
                "store_code": 1001 + idx,
                "Business Name": business_name,
                "Address": address,
                "Phone": phone,
                "Operating Hours": "",
                "google_map_link": map_link,
                "Website": website,
                "Latitude": lat,
                "Longitude": lng,
            }
        )

    return rows, hours_tasks


def save_csv(rows: list[dict], path: Path) -> None:
    """Save extracted store rows to CSV."""
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=FIELDNAMES)
        writer.writeheader()
        writer.writerows(rows)


def save_excel(rows: list[dict], path: Path) -> None:
    """Save extracted store rows to an Excel (.xlsx) workbook."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Bergstrom Locations"

    ws.append(FIELDNAMES)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for row in rows:
        ws.append([row.get(col) for col in FIELDNAMES])

    for col_cells in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col_cells)
        col_letter = col_cells[0].column_letter
        ws.column_dimensions[col_letter].width = min(max_len + 3, 60)

    wb.save(path)


def main() -> None:
    print(f"Loading {LOCATIONS_URL} with Selenium...")
    driver = create_driver(eager=False)
    try:
        driver.get(LOCATIONS_URL)
        WebDriverWait(driver, 15).until(
            lambda d: len(d.find_elements(By.CSS_SELECTOR, "div.grid-item.location")) > 0
        )
        time.sleep(2)
        html = driver.page_source
    finally:
        driver.quit()

    rows, hours_tasks = parse_locations_html(html)
    print(f"Found {len(rows)} store locations; fetching hours for {len(hours_tasks)} stores...")

    # Split hours URLs across 4 worker browsers for faster extraction
    num_workers = 4
    batches = [hours_tasks[i::num_workers] for i in range(num_workers)]
    with ThreadPoolExecutor(max_workers=num_workers) as pool:
        futures = [pool.submit(fetch_hours_for_batch, b) for b in batches if b]
        for fut in as_completed(futures):
            for idx, hrs in fut.result().items():
                rows[idx]["Operating Hours"] = hrs

    save_csv(rows, OUTPUT_CSV)
    save_excel(rows, OUTPUT_XLSX)
    print(f"Saved {len(rows)} stores to:")
    print(f"  CSV:   {OUTPUT_CSV}")
    print(f"  Excel: {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()
