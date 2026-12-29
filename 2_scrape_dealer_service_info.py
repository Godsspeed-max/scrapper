"""
Step 2: Scrape Service Phone & Service Hours from each dealer's website
(using nissan_dealers_raw.json produced by Step 1) and save to nissan_dealers.xlsx.

Requirements:
    pip install selenium openpyxl
"""

import json
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font
from selenium import webdriver
from selenium.webdriver.chrome.options import Options

BASE_DIR = Path(__file__).resolve().parent
RAW_JSON = BASE_DIR / "nissan_dealers_raw.json"
CACHE_JSON = BASE_DIR / "service_info_cache.json"
OUT_XLSX = BASE_DIR / "nissan_dealers.xlsx"

DAY_NAMES = {1: "Mon", 2: "Tue", 3: "Wed", 4: "Thu", 5: "Fri", 6: "Sat", 7: "Sun"}
DAY_NAME_TO_NUM = {
    "monday": 1, "mon": 1, "mo": 1,
    "tuesday": 2, "tue": 2, "tues": 2, "tu": 2,
    "wednesday": 3, "wed": 3, "we": 3,
    "thursday": 4, "thu": 4, "thur": 4, "thurs": 4, "th": 4,
    "friday": 5, "fri": 5, "fr": 5,
    "saturday": 6, "sat": 6, "sa": 6,
    "sunday": 7, "sun": 7, "su": 7,
}


def normalize_time(t_str):
    if not t_str:
        return ""
    s = str(t_str).strip()
    m = re.match(r"^(\d{1,2}):(\d{2})\s*([ap]m)$", s, re.IGNORECASE)
    if m:
        hh = int(m.group(1))
        mm = m.group(2)
        ampm = m.group(3).upper()
        return f"{hh:02d}:{mm} {ampm}"
    m24 = re.match(r"^(\d{1,2}):(\d{2})(?::\d{2})?$", s)
    if m24:
        hh = int(m24.group(1))
        mm = m24.group(2)
        ampm = "AM" if hh < 12 else "PM"
        hh12 = hh % 12
        if hh12 == 0:
            hh12 = 12
        return f"{hh12:02d}:{mm} {ampm}"
    return s


def group_day_map(day_map):
    if not day_map:
        return "", [""] * 7
    per_day = [day_map.get(i, "Closed") for i in range(1, 8)]
    groups = []
    start_day = 1
    current_val = per_day[0]
    for day in range(2, 8):
        val = per_day[day - 1]
        if val != current_val:
            label = DAY_NAMES[start_day] if start_day == day - 1 else f"{DAY_NAMES[start_day]}-{DAY_NAMES[day - 1]}"
            groups.append(f"{label}: {current_val}")
            start_day = day
            current_val = val
    label = DAY_NAMES[start_day] if start_day == 7 else f"{DAY_NAMES[start_day]}-{DAY_NAMES[7]}"
    groups.append(f"{label}: {current_val}")
    return " | ".join(groups), per_day


def format_operating_hours(hours_list):
    day_map = {}
    for item in hours_list or []:
        wd = item.get("weekDay")
        start = normalize_time(item.get("start"))
        end = normalize_time(item.get("end"))
        day_map[wd] = f"{start} to {end}" if (start and end) else "Closed"
    return group_day_map(day_map)


def format_schema_hours(specs):
    day_map = {}
    if isinstance(specs, dict):
        specs = [specs]
    for spec in specs or []:
        if not isinstance(spec, dict):
            continue
        opens = normalize_time(spec.get("opens"))
        closes = normalize_time(spec.get("closes"))
        days = spec.get("dayOfWeek")
        if isinstance(days, str):
            days = [days]
        if not isinstance(days, list):
            continue
        val = f"{opens} to {closes}" if (opens and closes and opens != closes) else "Closed"
        for d in days:
            key = str(d).split("/")[-1].strip().lower()
            num = DAY_NAME_TO_NUM.get(key)
            if num:
                day_map[num] = val
    if not day_map:
        return ""
    grouped, _ = group_day_map(day_map)
    return grouped


def format_phone(raw_phone):
    if not raw_phone:
        return ""
    digits = re.sub(r"\D", "", str(raw_phone))
    if len(digits) == 11 and digits.startswith("1"):
        digits = digits[1:]
    if len(digits) == 10:
        return f"({digits[:3]}) {digits[3:6]}-{digits[6:]}"
    return str(raw_phone).strip()


def extract_service_from_html_and_text(html, txt):
    service_phone = ""
    service_hours = ""

    lds = re.findall(r'<script[^>]+type=["\']application/ld\+json["\'][^>]*>(.*?)</script>', html or "", re.S | re.I)
    nodes = []
    for ld in lds:
        try:
            obj = json.loads(ld)
            if isinstance(obj, list):
                nodes.extend(obj)
            elif isinstance(obj, dict):
                nodes.append(obj)
                if isinstance(obj.get("@graph"), list):
                    nodes.extend(obj["@graph"])
                if isinstance(obj.get("department"), list):
                    nodes.extend(obj["department"])
                elif isinstance(obj.get("department"), dict):
                    nodes.append(obj["department"])
        except Exception:
            pass

    for node in nodes:
        if not isinstance(node, dict):
            continue
        ntype = node.get("@type")
        ntype_str = " ".join(str(x) for x in ntype) if isinstance(ntype, list) else str(ntype or "")
        nname = str(node.get("name") or "")
        if "AutoRepair" in ntype_str or re.search(r"\bservice\b", nname, re.I):
            if not service_phone and node.get("telephone"):
                service_phone = format_phone(node.get("telephone"))
            if not service_hours and node.get("openingHoursSpecification"):
                service_hours = format_schema_hours(node.get("openingHoursSpecification"))
            if not service_hours and isinstance(node.get("openingHours"), list):
                service_hours = " | ".join(str(x) for x in node["openingHours"])

    if not service_phone and txt:
        m = re.search(
            r'(?:Service(?:\s+Department)?|Schedule\s+Service)\s*[:\-]?\s*(\+?1?[\s.-]?\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4})',
            txt, re.I
        )
        if m:
            service_phone = format_phone(m.group(1))

    return service_phone, service_hours


def make_driver():
    opts = Options()
    opts.page_load_strategy = "eager"
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_argument("--window-size=1280,800")
    opts.add_argument("--blink-settings=imagesEnabled=false")
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option("useAutomationExtension", False)
    d = webdriver.Chrome(options=opts)
    d.set_page_load_timeout(15)
    d.set_script_timeout(10)
    return d


_thread_local = threading.local()
_drivers = []
_drivers_lock = threading.Lock()


def get_thread_driver():
    if not hasattr(_thread_local, "driver") or _thread_local.driver is None:
        d = make_driver()
        _thread_local.driver = d
        with _drivers_lock:
            _drivers.append(d)
    return _thread_local.driver


def reset_thread_driver():
    d = getattr(_thread_local, "driver", None)
    if d is not None:
        try:
            d.quit()
        except Exception:
            pass
        _thread_local.driver = None


def fetch_dealer_service(dealer):
    did = dealer["id"]
    url = (dealer.get("websiteURL") or "").strip()
    if not url:
        return did, {"servicePhone": "", "serviceHours": "", "status": "no_url"}
    if not url.startswith("http"):
        url = "https://" + url

    for attempt in range(2):
        driver = get_thread_driver()
        try:
            try:
                driver.get(url)
            except Exception as nav_err:
                if any(k in str(nav_err).lower() for k in ("no such window", "invalid session", "disconnected")):
                    raise
            time.sleep(2.5)
            html = driver.page_source or ""
            txt = ""
            try:
                txt = driver.execute_script("return document.body ? document.body.innerText : '';") or ""
            except Exception:
                pass
            s_phone, s_hours = extract_service_from_html_and_text(html, txt)
            return did, {"servicePhone": s_phone, "serviceHours": s_hours, "status": "ok"}
        except Exception as e:
            if attempt == 0 and any(k in str(e).lower() for k in ("no such window", "invalid session", "disconnected", "timeout")):
                reset_thread_driver()
                continue
            return did, {"servicePhone": "", "serviceHours": "", "status": f"err:{e}"}


def save_to_excel(dealers, cache, out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Nissan Dealers"

    headers = [
        "id", "name", "addressLine1", "addressLine2", "city", "state", "stateCode",
        "postalCode", "phoneNumber", "operating_hours", "servicePhone", "serviceHours",
        "websiteURL", "inventoryWebsiteURL", "isEcomDealer", "mapURL",
        "latitude", "longitude", "spokenLanguages", "services",
        "hours_mon", "hours_tue", "hours_wed", "hours_thu", "hours_fri", "hours_sat", "hours_sun",
        "matched_zip", "matched_city", "matched_state"
    ]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    sorted_dealers = sorted(dealers, key=lambda d: (
        (d.get("address") or {}).get("stateCode") or "",
        (d.get("address") or {}).get("city") or "",
        d.get("name") or ""
    ))

    for d in sorted_dealers:
        addr = d.get("address") or {}
        geo = d.get("geolocation") or {}
        hours = d.get("hoursOfOperation") or []
        grouped_hours, day_hours = format_operating_hours(hours)
        svc = cache.get(d.get("id") or "", {})
        row = [
            d.get("id") or "",
            d.get("name") or "",
            addr.get("addressLine1") or "",
            addr.get("addressLine2") or "",
            addr.get("city") or "",
            addr.get("state") or "",
            addr.get("stateCode") or "",
            str(addr.get("postalCode") or ""),
            d.get("phoneNumber") or "",
            grouped_hours,
            svc.get("servicePhone") or "",
            svc.get("serviceHours") or "",
            d.get("websiteURL") or "",
            d.get("inventoryWebsiteURL") or "",
            bool(d.get("isEcomDealer")),
            d.get("mapURL") or "",
            geo.get("latitude"),
            geo.get("longitude"),
            ", ".join(d.get("spokenLanguages") or []),
            ", ".join(d.get("services") or []),
            *day_hours,
            str(d.get("_matched_zip") or ""),
            d.get("_matched_city") or "",
            d.get("_matched_state") or ""
        ]
        ws.append(row)
        ws.cell(row=ws.max_row, column=8).number_format = "@"
        ws.cell(row=ws.max_row, column=28).number_format = "@"

    ws.freeze_panes = "A2"
    wb.save(out_path)


def main():
    with open(RAW_JSON, "r", encoding="utf-8") as f:
        dealers = json.load(f)

    cache = {}
    if CACHE_JSON.exists():
        with open(CACHE_JSON, "r", encoding="utf-8") as f:
            cache = json.load(f)

    todo = [
        d for d in dealers
        if d.get("id") and cache.get(d["id"], {}).get("status") not in ("ok", "no_url")
    ]
    print(f"Total dealers: {len(dealers)} | Cached: {len(cache)} | Todo: {len(todo)}", flush=True)

    lock = threading.Lock()
    done_count = 0
    try:
        with ThreadPoolExecutor(max_workers=4) as pool:
            futures = [pool.submit(fetch_dealer_service, d) for d in todo]
            for fut in as_completed(futures):
                did, info = fut.result()
                with lock:
                    cache[did] = info
                    done_count += 1
                    if done_count % 25 == 0 or done_count == len(todo):
                        with_phone = sum(1 for v in cache.values() if v.get("servicePhone"))
                        with_hrs = sum(1 for v in cache.values() if v.get("serviceHours"))
                        print(
                            f"Service enrich: {done_count}/{len(todo)} | Total cached: {len(cache)} | "
                            f"With servicePhone: {with_phone} | With serviceHours: {with_hrs}",
                            flush=True
                        )
                        with open(CACHE_JSON, "w", encoding="utf-8") as f:
                            json.dump(cache, f, ensure_ascii=False, indent=2)
                        save_to_excel(dealers, cache, OUT_XLSX)
    finally:
        for d in _drivers:
            try:
                d.quit()
            except Exception:
                pass

    save_to_excel(dealers, cache, OUT_XLSX)
    print(f"Saved final Excel to {OUT_XLSX}", flush=True)


if __name__ == "__main__":
    main()
