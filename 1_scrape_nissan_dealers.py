"""
Step 1: Scrape all Nissan USA dealers from https://www.nissanusa.com/dealer-locator.html
using Selenium and a spatial grid built from uszips.xlsx.

Requirements:
    pip install selenium openpyxl

Outputs (in the same directory as this script):
    - nissan_dealers_raw.json
    - nissan_dealers.xlsx
"""

import json
import re
import time
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from selenium import webdriver
from selenium.webdriver.chrome.options import Options

BASE_DIR = Path(__file__).resolve().parent
ZIPS_XLSX = BASE_DIR / "uszips.xlsx"  # Place uszips.xlsx in this folder (or update path)
OUT_XLSX = BASE_DIR / "nissan_dealers.xlsx"
OUT_JSON = BASE_DIR / "nissan_dealers_raw.json"
DONE_ZIPS_PATH = BASE_DIR / "done_zips.json"

GRAPHQL_QUERY = """query getDealersBaseInfoByLatLng($market: Market!, $location: Geolocation!, $size: Int, $radius: Int, $isMarketingDealer: Boolean) {
  getDealersByLatLng(
    market: $market
    location: $location
    isMarketingDealer: $isMarketingDealer
    size: $size
    radius: $radius
  ) {
    id
    name
    address {
      addressLine1
      addressLine2
      city
      state
      stateCode
      postalCode
      __typename
    }
    hoursOfOperation {
      weekDay
      start
      end
      __typename
    }
    phoneNumber
    distance {
      km
      miles
      __typename
    }
    services
    websiteURL
    inventoryWebsiteURL
    isEcomDealer
    mapURL
    spokenLanguages
    geolocation {
      latitude
      longitude
      __typename
    }
    __typename
  }
}"""

JS_FETCH_ONE = r"""
const pt = arguments[0];
const gqlQuery = arguments[1];
const callback = arguments[arguments.length - 1];

(async () => {
  const body = {
    operationName: "getDealersBaseInfoByLatLng",
    variables: {
      market: {
        lang: "en",
        region: "us",
        brand: "nissan",
        application: "inventory"
      },
      location: {
        latitude: pt.lat,
        longitude: pt.lng
      },
      size: 100,
      radius: 805,
      isMarketingDealer: false
    },
    query: gqlQuery
  };

  try {
    const resp = await fetch("https://graphql.nissanusa.com/graphql", {
      method: "POST",
      headers: {
        "accept": "*/*",
        "app-edge-cache-tag": "NGST-NISSAN-NNA-EN, NGST-NNA-NISSAN-EN-GQL, NGST-NNA-NISSAN-EN-GQL-GETDEALERSBASEINFOBYLATLNG",
        "content-type": "application/json",
        "x-api-key": "da2-3gadjirlkbfdzg7fiosg4tewl4"
      },
      body: JSON.stringify(body)
    });
    if (!resp.ok) {
      callback({ ok: false, status: resp.status, error: "HTTP " + resp.status });
      return;
    }
    const data = await resp.json();
    const list = data && data.data && data.data.getDealersByLatLng;
    if (!Array.isArray(list)) {
      callback({ ok: false, status: resp.status, error: "Invalid payload" });
      return;
    }
    callback({ ok: true, dealers: list });
  } catch (err) {
    callback({ ok: false, status: 0, error: String(err) });
  }
})();
"""

DAY_NAMES = {1: "Mon", 2: "Tue", 3: "Wed", 4: "Thu", 5: "Fri", 6: "Sat", 7: "Sun"}


def load_spatial_grid(xlsx_path: Path):
    """Load uszips.xlsx and deduplicate into ~1.0-degree lat/lng grid cells."""
    wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb.active
    rows = ws.iter_rows(values_only=True)
    header = [str(c).strip().lower() if c is not None else "" for c in next(rows)]

    col_zip = header.index("zip")
    col_lat = header.index("lat")
    col_lng = header.index("lng")
    col_city = header.index("city") if "city" in header else None
    col_state = header.index("state_id") if "state_id" in header else None

    grid = {}
    for r in rows:
        if r[col_zip] is None or r[col_lat] is None or r[col_lng] is None:
            continue
        zip_str = str(r[col_zip]).strip().zfill(5)
        try:
            lat = float(r[col_lat])
            lng = float(r[col_lng])
        except (TypeError, ValueError):
            continue
        cell = (round(lat), round(lng))
        if cell not in grid:
            grid[cell] = {
                "zip": zip_str,
                "lat": lat,
                "lng": lng,
                "city": str(r[col_city] or "") if col_city is not None else "",
                "state": str(r[col_state] or "") if col_state is not None else "",
            }
    wb.close()
    return list(grid.values())


def normalize_time(t_str):
    if not t_str:
        return ""
    s = t_str.strip()
    m = re.match(r"^(\d{1,2}):(\d{2})\s*([ap]m)$", s, re.IGNORECASE)
    if m:
        hh = int(m.group(1))
        mm = m.group(2)
        ampm = m.group(3).upper()
        return f"{hh:02d}:{mm} {ampm}"
    return s


def format_operating_hours(hours_list):
    """Format hoursOfOperation as 'Mon-Fri: 09:00 AM to 08:00 PM | Sat: 09:00 AM to 06:00 PM | Sun: Closed'."""
    day_map = {}
    for item in hours_list or []:
        wd = item.get("weekDay")
        start = normalize_time(item.get("start"))
        end = normalize_time(item.get("end"))
        day_map[wd] = f"{start} to {end}" if (start and end) else "Closed"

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


def save_to_excel(dealers, out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Nissan Dealers"

    headers = [
        "id", "name", "addressLine1", "addressLine2", "city", "state", "stateCode",
        "postalCode", "phoneNumber", "operating_hours", "websiteURL", "inventoryWebsiteURL",
        "isEcomDealer", "mapURL", "latitude", "longitude", "spokenLanguages", "services",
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
        ws.cell(row=ws.max_row, column=26).number_format = "@"

    ws.freeze_panes = "A2"
    wb.save(out_path)


def create_driver():
    options = Options()
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--window-size=1280,800")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)
    driver = webdriver.Chrome(options=options)
    driver.set_script_timeout(30)
    driver.get("https://www.nissanusa.com/dealer-locator.html")
    time.sleep(5)
    return driver


def main():
    grid_points = load_spatial_grid(ZIPS_XLSX)

    dealers_by_id = {}
    if OUT_JSON.exists():
        with open(OUT_JSON, "r", encoding="utf-8") as f:
            for d in json.load(f):
                if d.get("id"):
                    dealers_by_id[d["id"]] = d

    done_zips = set()
    if DONE_ZIPS_PATH.exists():
        with open(DONE_ZIPS_PATH, "r", encoding="utf-8") as f:
            done_zips = set(json.load(f))

    remaining = [pt for pt in grid_points if pt["zip"] not in done_zips]
    print(f"Grid points: {len(grid_points)} | Done: {len(done_zips)} | Remaining: {len(remaining)}", flush=True)

    driver = create_driver()
    consecutive_403 = 0
    failed_points = []

    try:
        for idx, pt in enumerate(remaining, 1):
            res = driver.execute_async_script(JS_FETCH_ONE, pt, GRAPHQL_QUERY)
            if not res.get("ok"):
                if res.get("status") == 403:
                    consecutive_403 += 1
                    wait_sec = min(45 * consecutive_403, 180)
                    print(f"[{idx}/{len(remaining)}] HTTP 403. Waiting {wait_sec}s & restarting Chrome...", flush=True)
                    driver.quit()
                    time.sleep(wait_sec)
                    driver = create_driver()
                    res = driver.execute_async_script(JS_FETCH_ONE, pt, GRAPHQL_QUERY)
                else:
                    time.sleep(2)
                    res = driver.execute_async_script(JS_FETCH_ONE, pt, GRAPHQL_QUERY)

            if res.get("ok"):
                consecutive_403 = 0
                for d in res.get("dealers", []):
                    did = d.get("id")
                    if did and did not in dealers_by_id:
                        d["_matched_zip"] = pt["zip"]
                        d["_matched_city"] = pt["city"]
                        d["_matched_state"] = pt["state"]
                        dealers_by_id[did] = d
                done_zips.add(pt["zip"])
            else:
                failed_points.append({"zip": pt["zip"], "error": res.get("error")})

            if idx % 25 == 0 or idx == len(remaining):
                print(f"Progress: {idx}/{len(remaining)} | Unique dealers: {len(dealers_by_id)} | Failed: {len(failed_points)}", flush=True)
                with open(OUT_JSON, "w", encoding="utf-8") as f:
                    json.dump(list(dealers_by_id.values()), f, ensure_ascii=False, indent=2)
                with open(DONE_ZIPS_PATH, "w", encoding="utf-8") as f:
                    json.dump(sorted(done_zips), f)
                save_to_excel(list(dealers_by_id.values()), OUT_XLSX)

            time.sleep(0.5)

        dealers = list(dealers_by_id.values())
        with open(OUT_JSON, "w", encoding="utf-8") as f:
            json.dump(dealers, f, ensure_ascii=False, indent=2)
        save_to_excel(dealers, OUT_XLSX)
        print(f"Finished. Total unique dealers: {len(dealers)} | Saved to {OUT_XLSX}", flush=True)
    finally:
        try:
            driver.quit()
        except Exception:
            pass


if __name__ == "__main__":
    main()
