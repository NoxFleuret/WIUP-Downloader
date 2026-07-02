"""
Download WIUP data from ESDM Geoportal in paginated chunks,
combine all results into a single JSON file, and export to Excel.
"""

import json
import time
import urllib.request
import urllib.error
from datetime import datetime, timezone, timedelta

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

BASE_URL = (
    "https://geoportal.esdm.go.id/monaresia/sharing/servers/"
    "3b305b4113384b41b7490479e0702093/rest/services/Pusat/"
    "WIUP_Publish/MapServer/0/query"
    "?f=json&where=1%3D1&returnGeometry=false"
    "&spatialRel=esriSpatialRelIntersects"
    "&geometry=&geometryType=esriGeometryEnvelope"
    "&inSR=102100&outFields=*"
    "&orderByFields=objectid%20ASC"
    "&outSR=102100&resultOffset={offset}&resultRecordCount={record_count}"
)

# ── Configuration ──────────────────────────────────────────
OUTPUT_FILE = "wiup_combined.json"
EXCEL_OUTPUT_FILE = "wiup_combined.xlsx"
START_OFFSET = 0
END_OFFSET = 10000
STEP = 100            # offset increment per request
RECORD_COUNT = 100    # number of records per request (resultRecordCount)
DELAY_SECONDS = 1     # polite delay between requests
# ───────────────────────────────────────────────────────────


def convert_to_excel(json_path, excel_path):
    """Read the combined JSON file and export features to an Excel file."""
    if not HAS_OPENPYXL:
        print("openpyxl not installed. Run: pip install openpyxl")
        return

    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    features = data.get("features", [])
    if not features:
        print("No features to export.")
        return

    # Collect all unique attribute keys (preserving order from first appearance)
    headers = []
    seen = set()
    for feat in features:
        for key in feat.get("attributes", {}):
            if key not in seen:
                headers.append(key)
                seen.add(key)

    wb = Workbook()
    ws = wb.active
    ws.title = "WIUP Data"

    # ── Header row styling ──
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")

    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    # Columns that contain epoch timestamps (milliseconds)
    EPOCH_COLUMNS = {"tgl_berlaku", "tgl_akhir"}
    WIB = timezone(timedelta(hours=7))  # UTC+7 (WIB)

    # ── Data rows ──
    for row_idx, feat in enumerate(features, start=2):
        attrs = feat.get("attributes", {})
        for col_idx, header in enumerate(headers, start=1):
            value = attrs.get(header)
            # Convert epoch ms → readable date for timestamp columns
            if header in EPOCH_COLUMNS and value is not None:
                try:
                    dt = datetime.fromtimestamp(value / 1000, tz=WIB)
                    # ArcGIS date-only fields land at 17:00 WIB;
                    # round to nearest day to get the intended date
                    if dt.hour >= 12:
                        dt += timedelta(days=1)
                    value = dt.strftime("%Y-%m-%d")
                except (ValueError, TypeError, OSError):
                    pass  # keep original value if conversion fails
            ws.cell(row=row_idx, column=col_idx, value=value)

    # ── Auto-fit column widths ──
    for col_idx, header in enumerate(headers, start=1):
        max_len = len(str(header))
        for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx, max_row=min(50, ws.max_row)):
            for cell in row:
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = min(max_len + 2, 50)

    # Freeze header row
    ws.freeze_panes = "A2"

    wb.save(excel_path)
    print(f"Excel saved to {excel_path} ({len(features)} rows)")


def download_all():
    all_features = []
    fields = None
    total_requests = (END_OFFSET - START_OFFSET) // STEP + 1

    for i, offset in enumerate(range(START_OFFSET, END_OFFSET + 1, STEP)):
        url = BASE_URL.format(offset=offset, record_count=RECORD_COUNT)
        print(f"[{i + 1}/{total_requests}] Downloading offset={offset} ...", end=" ")

        retries = 3
        for attempt in range(retries):
            try:
                req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
                with urllib.request.urlopen(req, timeout=30) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                break
            except (urllib.error.URLError, urllib.error.HTTPError, TimeoutError) as e:
                if attempt < retries - 1:
                    print(f"retry {attempt + 1}...", end=" ")
                    time.sleep(3)
                else:
                    print(f"FAILED after {retries} attempts: {e}")
                    data = None

        if data is None:
            continue

        # Check for server-side errors
        if "error" in data:
            print(f"Server error: {data['error'].get('message', 'Unknown')}")
            continue

        features = data.get("features", [])
        print(f"got {len(features)} features")

        # Capture field definitions from the first successful response
        if fields is None and "fields" in data:
            fields = data["fields"]

        all_features.extend(features)

        # Stop early if server returned fewer features than requested
        if len(features) < RECORD_COUNT:
            print(f"  → Received fewer than {RECORD_COUNT} features, likely end of data.")
            break

        if offset < END_OFFSET:
            time.sleep(DELAY_SECONDS)

    # Build combined output
    combined = {
        "objectIdFieldName": "objectid",
        "fields": fields or [],
        "features": all_features,
        "totalFeaturesDownloaded": len(all_features),
    }

    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(combined, f, ensure_ascii=False, indent=2)

    print(f"\nDone! {len(all_features)} features saved to {OUTPUT_FILE}")

    # Convert to Excel
    convert_to_excel(OUTPUT_FILE, EXCEL_OUTPUT_FILE)


if __name__ == "__main__":
    download_all()
