# WIUP Data Downloader

Download **WIUP (Wilayah Izin Usaha Pertambangan)** data from the [ESDM Geoportal](https://geoportal.esdm.go.id) ArcGIS REST API, combine paginated results into a single JSON file, and export to Excel.

## Data Source

| Field | Value |
|---|---|
| **Portal** | Geoportal ESDM — Monaresia |
| **Service** | `Pusat/WIUP_Publish/MapServer/0` |
| **Format** | ArcGIS REST API (JSON) |

---

## Requirements

- **Python** 3.7+
- **openpyxl** (for Excel export)

```bash
pip install openpyxl
```

---

## Usage

```bash
python download_wiup.py
```

The script will:

1. **Download** all features in paginated chunks from the API
2. **Combine** them into a single `wiup_combined.json`
3. **Export** to `wiup_combined.xlsx` with formatted headers and date conversion

---

## Configuration

All settings are defined as constants at the top of `download_wiup.py`:

| Variable | Default | Description |
|---|---|---|
| `OUTPUT_FILE` | `wiup_combined.json` | Combined JSON output filename |
| `EXCEL_OUTPUT_FILE` | `wiup_combined.xlsx` | Excel output filename |
| `START_OFFSET` | `0` | First `resultOffset` value |
| `END_OFFSET` | `10000` | Last `resultOffset` value |
| `STEP` | `100` | Offset increment per request |
| `RECORD_COUNT` | `100` | Records per request (`resultRecordCount`) |
| `DELAY_SECONDS` | `1` | Delay between requests (seconds) |

---

## Output Files

### `wiup_combined.json`

All features merged into a single JSON structure:

```json
{
  "objectIdFieldName": "objectid",
  "fields": [ ... ],
  "features": [ ... ],
  "totalFeaturesDownloaded": 1234
}
```

### `wiup_combined.xlsx`

Formatted Excel workbook with:

- **Styled header row** — bold white text on blue background
- **Frozen header** — stays visible while scrolling
- **Auto-fitted columns** — widths sized to content
- **Date conversion** — `tgl_berlaku` and `tgl_akhir` columns converted from Unix epoch (ms) to `YYYY-MM-DD`

---

## Features

- ✅ Paginated downloading with configurable page size
- ✅ Automatic retry (3 attempts per request) on network errors
- ✅ Early stop when fewer records than expected are returned
- ✅ Polite delay between requests to avoid rate limiting
- ✅ Epoch timestamp → human-readable date conversion
- ✅ No external dependencies for downloading (uses `urllib` from stdlib)

---

## Date Conversion Note

The `tgl_berlaku` (start date) and `tgl_akhir` (end date) fields are stored as **Unix epoch milliseconds** by the ArcGIS REST API. The script converts these to `YYYY-MM-DD` format in the Excel output.

Some timestamps from ArcGIS land at `17:00 WIB (UTC+7)` instead of midnight due to internal storage conventions. The script handles this by rounding to the nearest day (`hour ≥ 12 → next day`).

| Epoch (ms) | UTC | WIB | Output |
|---|---|---|---|
| `1708819200000` | 2024-02-25 00:00 | 2024-02-25 07:00 | **2024-02-25** |
| `1478512800000` | 2016-11-07 10:00 | 2016-11-07 17:00 | **2016-11-08** |

---

## 📄 License

This project is licensed under the MIT License - see the `LICENSE` file for details.