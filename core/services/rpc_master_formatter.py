from __future__ import annotations

import calendar
from pathlib import Path
from copy import copy
import datetime as dt
import re
from dataclasses import dataclass
from io import BytesIO
from typing import Dict, Iterable, List, Optional, Tuple

import openpyxl
from openpyxl.styles import PatternFill


@dataclass(frozen=True)
class MasterRow:
    nld_date: Optional[dt.date]
    nld_week: Optional[int]
    customer_po: Optional[str]
    rpc_number: Optional[int]
    city: Optional[str]
    customer_name: Optional[str]
    mix_flag: str
    bucket_type: str
    quantity: int
    due_by: Optional[dt.date]
    due_week: Optional[int]


# Master sheet columns (1-indexed) based on your example

LAYOUT = Path(__file__).resolve().parents[2] / "rpc_templates" / "master_layout.xlsx"

BUCKETTYPE_TO_COLUMN: Dict[str, int] = {
    # Classic
    "10ltr Wide Classic": 10,
    "High Quality Classic": 9,
    # NextGen
    "Next Gen 10ltr": 12,
    "Next Gen 10ltr HQ": 11,
    "NG High Quality": 11,
    "4 ltr vase": 14,
    "10ltr Wide Classic +": 9,
    # Shapes
    "5ltr Round": 13,
    "5ltr Vase": 15,
    "5 ltr Vase": 15,
    "5 liter vase": 15,
    "7 ltr vase": 16,
    "7ltr Vase": 16,
    "7-ltr Vase": 16,
    "7 ltr vase HQ": 17,
    "7-ltr Vase HQ": 17,
    "10ltr Conical": 18,
    "10ltr Conical NG": 19,
    "13ltr Conical": 20,
    "8 liter round": 21,
    "8 ltr round": 21,
    "8ltr round": 21,
    "8 ltr round NG": 22,
    "8 liter round NG": 22,
    "13ltr NG": 23,
    "13ltr NextGen": 23,
    "3 liter round": 24,
    # Maxima
    "Maxima Buckets": 25,
    "Maxima Lids": 25,
    "Maxima Sets": 25,
    "Maxima Black Buckets": 28,
    "Maxima Black Lids": 29,
    "Maxima White Buckets": 30,
    "Maxima White Lids": 31,
    "Amalia Black Buckets": 32,
    "Amalia Black Lids": 33,
    "Amalia White Buckets": 34,
    "Amalia White Lids": 35,
    "Maxima Color Buckets": 36,
    "Maxima Color Lids": 37,
    "Amalia Color Buckets": 38,
    "Amalia Color Lids": 39,
    # NIR Grey wide
    "8 liter wide NIR grey": 26,
    "10 liter wide NIR grey": 27,
}


# Bucket Type cell colors (matches your "bucket types and corresponding colors.xlsx").
# Any rgb value of "00000000" in the source sheet indicates no explicit fill; we skip those.
BUCKETTYPE_COLOR_RGB: Dict[str, str] = {
    "10ltr Wide Classic": "FFFCE4D6",
    "Next Gen 10ltr": "FFD9E1F2",
    "Next Gen 10ltr HQ": "FFF4B084",
    "5ltr Round": "FFFF33CC",
    "5ltr Vase": "FFD0CECE",
    "4 ltr vase": "FFF1F3A1",
    "10 liter wide NIR grey": "FFBFBFBF",
    "8 liter wide NIR grey": "FFA9D08E",
    "7 ltr vase HQ": "FF00B050",
    "10ltr Conical": "FFFFF2CC",
    "10ltr Conical NG": "FF9999FF",
    "13ltr Conical": "FF00B0F0",
    "8 liter round": "FF66FFCC",
    "8 ltr round": "FF66FFCC",
    "8ltr round": "FF66FFCC",
    "8 ltr round NG": "FFC65911",
    "8 liter round NG": "FFC65911",
    "13ltr NG": "FF0070C0",
    "3 liter round": "FFC6E0B4",
    "Maxima Buckets": "FFFF9999",
    "Maxima Lids": "FFFF9999",
    "Maxima Sets": "FFFF9999",
    "Amalia Buckets": "FFFF9999",
}

# Row highlight fills from your example master spreadsheet
NLD_CELL_RGB = "FFE2EFDA"      # light green used on NLD date cells
RPCNUM_CELL_RGB = "FFC6E0B4"   # light green used on RPC# cells


def bucket_color(label):
    if label.startswith(("Maxima ", "Amalia ")):
        return "FFFF9999"
    return BUCKETTYPE_COLOR_RGB.get(label)


def _safe_int(x) -> Optional[int]:
    try:
        if x is None:
            return None
        if isinstance(x, int):
            return x
        if isinstance(x, float):
            return int(x)
        s = str(x).strip()
        if not s:
            return None
        return int(float(s))
    except Exception:
        return None


def _parse_first_int(text: str) -> Optional[int]:
    if not text:
        return None
    m = re.search(r"(\d{3,})", str(text))
    return int(m.group(1)) if m else None


def _date_parts(value):
    """Return (year or None, month, day). Never read a week number as a year."""
    if isinstance(value, dt.date):
        return value.year, value.month, value.day
    text = re.sub(r"(?<=\d)(?:st|nd|rd|th)\b", "", str(value), flags=re.I)
    text = re.split(r"\b(?:week|wk)\b", text, flags=re.I)[0]
    match = re.search(r"\b(\d{4})[-/](\d{1,2})[-/](\d{1,2})\b", text)
    if match:
        return tuple(map(int, match.groups()))
    match = re.search(r"\b(\d{1,2})[/-](\d{1,2})(?:[/-](\d{4}|\d{2}))?\b", text)
    if match:
        month, day, year = match.groups()
    else:
        month_pat = r"(?P<month>jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?"
        day_pat = r"(?P<day>\d{1,2})"
        sep = r"[\s-]+"
        suffix = r"\b(?:[,\s-]+(?P<year>\d{4}|\d{2})\b)?"
        for pattern in (day_pat + sep + month_pat, month_pat + sep + day_pat):
            match = re.search(r"\b" + pattern + suffix, text, re.I)
            if match:
                break
        else:
            return None
        day, year = match.group("day", "year")
        month = dt.datetime.strptime(match["month"].title(), "%b").month
    return (int(year) + (2000 if len(year) == 2 else 0) if year else None,
            int(month), int(day))


def _resolve(parts, anchor, backwards=False):
    if not parts:
        return None
    year, month, day = parts
    if year is None:
        year = anchor.year
        if backwards and (month, day) > (anchor.month, anchor.day):
            year -= 1
        elif not backwards and (month, day) < (anchor.month, anchor.day):
            year += 1
    return dt.date(year, month, day)


def rpc_dates(ws):
    order = _date_parts(ws["A6"].value)
    anchor = dt.date(*order) if order and order[0] else None
    fields = {}
    for row in ws.iter_rows(min_col=4, max_col=7, values_only=True):
        label = str(row[0] or "").strip()
        match = re.search(r"^(nld)\b|\b(delivery)\b", label, re.I)
        if not match:
            continue
        key = match[0].lower()
        parts = _date_parts(label)
        if not parts and label.rstrip(":").lower() == key:
            parts = next((p for v in row[1:] if (p := _date_parts(v))), None)
        if parts:
            fields.setdefault(key, parts)
    for key, coordinate in (("nld", "D25"), ("delivery", "D27")):
        value = ws[coordinate].value
        if isinstance(value, dt.date):
            fields.setdefault(key, _date_parts(value))
    nld, due = fields.get("nld"), fields.get("delivery")
    if due and due[0] and nld and not nld[0]:
        delivery = dt.date(*due)
        return _resolve(nld, delivery, backwards=True), delivery
    # Without an order date, use the current year only for undated legacy RPCs.
    anchor = anchor or dt.date(dt.date.today().year, 1, 1)
    pickup = _resolve(nld, anchor)
    return pickup, _resolve(due, pickup or anchor)


def _to_week(d: Optional[dt.date]) -> Optional[int]:
    if not d:
        return None
    return int(d.isocalendar().week)


# Transit-time lookup (Average Days, Fastest Delivery)
# Provided by you; if a city is missing, output "unknown".
# Keys are normalized (lowercase, stripped).
CITY_TRANSIT_TIMES: Dict[str, Tuple[float, float]] = {
    "avondale": (47.0, 42.0),
    "belfair": (47.6, 43.0),
    "buford": (34.1, 22.0),
    "canby": (47.1, 38.0),
    "carlsbad": (50.3, 37.0),
    "carpinteria": (46.0, 40.0),
    "coppell": (36.9, 25.0),
    "dayton": (27.7, 24.0),
    "doral": (30.5, 22.0),
    "doraville": (36.6, 22.0),
    "egg harbor city": (30.0, 22.0),
    "bensenville/egv": (34.8, 24.0),
    "franklin park": (25.5, 24.0),
    "garland": (42.0, 28.0),
    "gilroy": (59.9, 39.0),
    "hyde park": (29.8, 21.0),
    "indianapolis": (36.5, 31.0),
    "itasca": (41.6, 29.0),
    "jessup": (28.5, 28.0),
    "joliet": (34.0, 25.0),
    "kansas city": (38.0, 25.0),
    "lebanon": (21.0, 21.0),
    "lombard": (37.1, 21.0),
    "long beach": (51.9, 45.0),
    "los angeles": (49.0, 42.0),
    "louisville": (39.2, 24.0),
    "mechanicsburg": (29.9, 17.0),
    "miami": (30.7, 21.0),
    "mickleton": (34.0, 27.0),
    "oxnard": (49.1, 35.0),
    "phoenix": (48.3, 38.0),
    "salt lake city": (58.0, 58.0),
    "vernon": (47.7, 35.0),
    "wilmington": (28.0, 28.0),
}


def _normalize_city_key(city: Optional[str]) -> Optional[str]:
    if not city:
        return None
    return re.sub(r"\s+", " ", str(city)).strip().lower()


def get_transit_times(city: Optional[str]) -> Tuple[object, object]:
    """Return (avg_days, fastest_days). If unknown, returns ("unknown", "unknown")."""
    key = _normalize_city_key(city)
    if not key:
        return "unknown", "unknown"
    val = CITY_TRANSIT_TIMES.get(key)
    if not val:
        return "unknown", "unknown"
    return val[0], val[1]


def _normalize_bucket_type(raw: str) -> str:
    s = (raw or "").strip()
    s = re.sub(r"\s+", " ", s)
    return s


def infer_master_bucket_type(rpc_bucket_type: str) -> str:
    """Best-effort mapping from RPC 'Soort emmer' values to your master 'Bucket Type' taxonomy."""
    raw = _normalize_bucket_type(rpc_bucket_type)
    low = raw.lower()

    # "#" in your RPC sheet denotes HQ
    is_hq = ("#" in raw) or ("hq" in low)

    if "maxima" in low or "amalia" in low:
        brand = "Maxima" if "maxima" in low else "Amalia"
        item = "Lids" if "lid" in low or "deksel" in low else "Buckets"
        if "set" in low:
            return brand + " Sets"
        if "black" in low or "zwart" in low:
            color = "Black"
        elif "white" in low or re.search(r"\bwit\b", low):
            color = "White"
        elif re.search(r"\b(colou?r\w*|green|blue|pink|red|yellow|purple|orange|grey|gray|groen|blauw)\b", low):
            color = "Color"
        else:
            return f"{brand} {item}"
        return f"{brand} {color} {item}"

    # NIR wide grey
    if "nir" in low and "wide" in low:
        if re.search(r"\b8(?!\d)", low):
            return "8 liter wide NIR grey"
        if "10" in low:
            return "10 liter wide NIR grey"

    low = low.replace("nextgen", "next gen")
    if "10" in low and "conical" in low and ("next gen" in low or "ng" in low):
        return "10ltr Conical NG"
    # Next Gen 10
    if "next gen" in low or re.search(r"\bng\b", low):
        if "10" in low:
            return "Next Gen 10ltr HQ" if is_hq else "Next Gen 10ltr"
        if "13" in low:
            return "13ltr NG"

    # Conical
    if "conical" in low:
        if "13" in low:
            return "13ltr Conical"
        return "10ltr Conical NG" if ("ng" in low or "next gen" in low) else "10ltr Conical"

    # Vase
    if "vase" in low:
        if re.search(r"\b4(?=\s*[- ]?l)", low):
            return "4 ltr vase"
        if re.search(r"\b7(?!\d)", low):
            return "7 ltr vase HQ" if is_hq else "7 ltr vase"
        return "5ltr Vase"

    # Round
    if "round" in low:
        if re.search(r"\b8(?!\d)", low):
            return "8 ltr round NG" if ("ng" in low or "next gen" in low) else "8 liter round"
        if re.search(r"\b3(?!\d)", low):
            return "3 liter round"
        return "5ltr Round"

    # Classic wide 10
    if "+" in low and ("classic" in low or "n6" in low):
        return "10ltr Wide Classic +"
    if "classic" in low:
        return "High Quality Classic" if is_hq else "10ltr Wide Classic"

    # Fallback: return raw (still useful for later manual correction)
    return raw


def parse_rpc_order_xlsx(file_bytes: bytes) -> Tuple[Dict[str, object], List[MasterRow]]:
    """Parse an RPC order sheet into aggregated MasterRow entries."""
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
    ws = wb.active

    # RPC number + city from the title line if present
    title = str(ws.cell(1, 1).value or "")
    rpc_number = _parse_first_int(title)

    # Customer PO#
    customer_po = None
    for r in range(1, 15):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and "po" in v.lower() and "#" in v:
            customer_po = v.split("#", 1)[1].strip() or None
            break

    nld_date, due_by = rpc_dates(ws)

    nld_week = _to_week(nld_date)
    due_week = _to_week(due_by)

    # Customer name: your template places it at row ~25 col 4, but search safely
    customer_name = None
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 4).value
        if isinstance(v, str) and v.strip() and not re.search(r"\b(nld|delivery)\b", v, re.I):
            # heuristic: customer line is a standalone name, followed by address rows
            if r >= 20 and r <= 40 and ws.cell(r + 1, 4).value and ws.cell(r + 2, 4).value:
                customer_name = v.strip()
                break

    # City: try filename-ish from title, else from address line row with comma
    city = None
    m = re.search(r"#\d+\s+(.+)$", title)
    if m:
        city = m.group(1).strip()
    if not city:
        for line in (32, 27):
            address = ws.cell(line, 4).value
            if isinstance(address, str) and "," in address and "delivery" not in address.lower():
                city = address.split(",")[0].strip()
                break

    # Find line-item header row
    header_row = None
    for r in range(1, ws.max_row + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, 10)]
        if any(isinstance(x, str) and x.strip() == "Soort emmer" for x in row_vals):
            header_row = r
            break

    if not header_row:
        return (
            {
                "rpc_number": rpc_number,
                "city": city,
                "customer_name": customer_name,
                "customer_po": customer_po,
                "nld_date": nld_date,
                "due_by": due_by,
            },
            [],
        )

    # Data columns based on your template (row below header labels)
    # A: Pallets, D: Soort emmer, G: Totaal
    totals_by_type: Dict[str, int] = {}
    for r in range(header_row + 1, ws.max_row + 1):
        soort = ws.cell(r, 4).value
        total = ws.cell(r, 7).value
        if soort is None and total is None:
            continue
        if soort is None:
            # stop once we've passed the line table
            if r > header_row + 3:
                break
            continue

        bucket_type = infer_master_bucket_type(str(soort))
        if bucket_type in {"Maxima Buckets", "Maxima Lids", "Amalia Buckets", "Amalia Lids"}:
            color = ws.cell(r, 5).value
            if isinstance(color, str) and color.strip():
                bucket_type = infer_master_bucket_type(f"{soort} {color}")
        qty = _safe_int(total) or 0
        if qty <= 0:
            continue
        totals_by_type[bucket_type] = totals_by_type.get(bucket_type, 0) + qty

    # "MIX" is only present when the RPC includes multiple bucket types.
    mix_flag = "MIX" if len(totals_by_type) > 1 else ""

    rows: List[MasterRow] = []
    for bucket_type, qty in sorted(totals_by_type.items(), key=lambda x: x[0].lower()):
        rows.append(
            MasterRow(
                nld_date=nld_date,
                nld_week=nld_week,
                customer_po=customer_po,
                rpc_number=rpc_number,
                city=city,
                customer_name=customer_name,
                mix_flag=mix_flag,
                bucket_type=bucket_type,
                quantity=int(qty),
                due_by=due_by,
                due_week=due_week,
            )
        )

    meta = {
        "rpc_number": rpc_number,
        "city": city,
        "customer_name": customer_name,
        "customer_po": customer_po,
        "nld_date": nld_date,
        "nld_week": nld_week,
        "due_by": due_by,
        "due_week": due_week,
    }
    return meta, rows


def master_values(row):
    values = [None] * 46
    po = row.customer_po
    if po and str(po).isdigit() and not str(po).startswith("0") and len(str(po)) < 16:
        po = int(po)
    values[:8] = [row.nld_date, row.nld_week, None, po, row.rpc_number,
                  row.city, row.customer_name, row.mix_flag]
    col = BUCKETTYPE_TO_COLUMN.get(row.bucket_type)
    if col:
        values[col - 1] = row.quantity
    values[40:] = [row.quantity, row.bucket_type, row.due_by, row.due_week,
                   *get_transit_times(row.city)]
    return values


def insertion_row(first, labels, dates, pickup):
    """Keep new rows within the matching month when the sheet has section bars."""
    sections = {}
    for offset, label in enumerate(labels):
        parts = str(label or "").strip().lower().split()
        if len(parts) not in (1, 2):
            continue
        for m in range(1, 13):
            if parts[0] == calendar.month_name[m].lower():
                if len(parts) == 1 or parts[1].isdigit():
                    sections[offset] = (m, int(parts[1]) if len(parts) == 2 else None)
                break
    start, stop = 0, len(dates)
    if sections:
        matches = []
        for pos, (month, year) in sections.items():
            end = next((i for i in sections if i > pos), len(dates))
            years = {d.year for d in dates[pos+1:end] if d and d.month == month}
            if month == pickup.month and (year == pickup.year or
                    (year is None and (not years or pickup.year in years))):
                matches.append((pos + 1, end))
        if len(matches) != 1:
            raise ValueError("Cannot identify a unique NLD month section. Review the download.")
        start, stop = matches[0]
    for i in range(start, stop):
        if dates[i] and dates[i] > pickup:
            return first + i
        if sections and str(labels[i]).strip().upper().startswith("PROJECTION"):
            return first + i
    return first + stop


def graph_values(row):
    values = master_values(row)
    for i in (0, 42):
        if values[i]:
            values[i] = (values[i] - dt.date(1899, 12, 30)).days
    return values


def build_master_format_workbook(rows: Iterable[MasterRow]) -> bytes:
    wb = openpyxl.load_workbook(LAYOUT)
    ws = wb.active
    styles = [cell._style for cell in ws[3]]
    last_month = None
    index = 1
    for row in rows:
        month = row.nld_date.strftime("%B %Y") if row.nld_date else "No NLD"
        if month != last_month:
            index += 1
            for col in range(1, 47):
                cell = ws.cell(index, col)
                cell._style = ws.cell(2, col)._style
                cell.value = month
            last_month = month
        index += 1
        for col, value in enumerate(master_values(row), 1):
            cell = ws.cell(index, col)
            cell._style = styles[col - 1]
            cell.value = value
            if isinstance(value, str):
                cell.data_type = "s"
        color = bucket_color(row.bucket_type)
        if color:
            cell = ws.cell(index, 42)
            cell._style = copy(cell._style)
            cell.fill = PatternFill("solid", fgColor=color)
    out = BytesIO()
    wb.save(out)
    return out.getvalue()
