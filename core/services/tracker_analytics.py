"""Pure analytics calculations and conservative extraction of discharge-port forecasts.

Keep ETA forecasts separate from the editable tracker ETA (which can refer to rail,
transshipment, or the final customer destination).
"""
from collections import Counter, defaultdict
from datetime import date, timedelta
import re
from statistics import mean


def _key(value):
    return " ".join(re.findall(r"[^\W_]+", str(value or "").casefold(), flags=re.UNICODE))


# Common alternate terminal/city labels, not a restrictive list of supported ports.
_PORT_ALIASES = {
    "new york": "New York / New Jersey",
    "new york new jersey": "New York / New Jersey",
    "newark": "New York / New Jersey",
    "port newark container terminal": "New York / New Jersey",
    "new york ny": "New York / New Jersey",
    "port newark": "New York / New Jersey",
    "elizabeth": "New York / New Jersey",
    "ny nj": "New York / New Jersey",
    "norfolk": "Norfolk",
    "portsmouth virginia": "Norfolk",
    "virginia international gateway": "Norfolk",
    "norfolk international terminals": "Norfolk",
    "savannah": "Savannah",
    "garden city terminal": "Savannah",
    "los angeles": "Los Angeles",
    "long beach": "Long Beach",
    "miami": "Miami",
    "miami south florida": "Miami",
    "south florida container terminal": "Miami",
    "portmiami": "Miami",
    "port everglades": "Port Everglades",
    "fort lauderdale": "Port Everglades",
    "charleston": "Charleston",
    "houston": "Houston",
    "oakland": "Oakland",
    "seattle": "Seattle",
    "tacoma": "Tacoma",
    "jacksonville": "Jacksonville",
    "baltimore": "Baltimore",
    "rotterdam": "Rotterdam",
    "antwerp": "Antwerp",
    "hamburg": "Hamburg",
    "bremerhaven": "Bremerhaven",
    "felixstowe": "Felixstowe",
    "shanghai": "Shanghai",
    "ningbo": "Ningbo",
    "singapore": "Singapore",
    "hong kong": "Hong Kong",
    "busan": "Busan",
    "piraeus": "Piraeus",
    "montreal": "Montreal",
}
_INLAND = {"chicago", "dallas", "fort worth", "memphis", "kansas city", "atlanta", "denver", "columbus",
           "indianapolis", "st louis", "saint louis", "louisville", "cincinnati", "detroit",
           "minneapolis", "salt lake city", "omaha", "phoenix"}


def port_label(raw):
    """Normalize common port/terminal variants. Unknown ports remain eligible."""
    if not isinstance(raw, str) or not raw.strip():
        return ""
    parts = [p.strip() for p in raw.split(",") if p.strip()]
    if not parts:
        return ""
    first = parts[0]
    if _key(first) in _PORT_ALIASES:
        return _PORT_ALIASES[_key(first)]
    # Facility, city, state, country is common in JSONCargo.
    if len(parts) > 1 and re.search(r"\b(terminal|gateway|facility|depot|ramp|yard|term)\b", first, re.I):
        first = parts[1]
    first = re.sub(r"^port of\s+", "", first, flags=re.I)
    first = re.split(r"\s+(?:container\s+terminal|terminal|container|rail|ramp|depot|yard|facility|term)\b", first, maxsplit=1, flags=re.I)[0].strip()
    first = re.sub(r"\s+(?:united states(?: of america)?|usa|united kingdom)$", "", first, flags=re.I).strip()
    key = _key(first)
    if not key or key in _INLAND or key in {"unknown", "n a", "none", "null", "port", "destination"}:
        return ""
    return _PORT_ALIASES.get(key, first.title() if first.isupper() or first.islower() else first)[:200]


def parse_day(raw):
    if not raw:
        return None
    try:
        return date.fromisoformat(str(raw).strip()[:10])
    except (TypeError, ValueError):
        return None


def discharge_forecast(data):
    """Return (port, date) only for forecasts confidently tied to discharge.

    Do not interpret an inland final ETA or the timestamp of the last movement
    as a forecast for the ocean port. A passed ETA can still be a valid
    overdue forecast while the container is at sea.
    """
    if not isinstance(data, dict):
        return None
    port = port_label(data.get("discharging_port"))
    if not port:
        return None

    def matches(raw):
        return _key(port_label(raw)) == _key(port)

    status = _key(data.get("container_status"))
    # Rail/truck after the ocean leg, or delivery after discharge.
    if any(term in status for term in ("on rail", "by rail", "on truck", "by truck", "delivered", "gate out", "gated out", "empty return")):
        return None
    if matches(data.get("last_location")) and any(term in status for term in ("discharg", "arriv", "unload")):
        return None

    explicit = parse_day(data.get("eta_discharge"))
    if explicit:
        return port, explicit
    if matches(data.get("next_location")):
        next_eta = parse_day(data.get("eta_next_destination"))
        if next_eta:
            return port, next_eta

    final = next((data.get(field) for field in (
        "final_destination", "final_destination_port", "final_destination_city",
        "destination", "delivery_to", "delivered_to", "consignee_city", "shipped_to"
    ) if data.get(field)), None)
    if not matches(final):
        return None
    # The same timestamp at a different last location may be stale, not a
    # new forecast for the ocean port.
    for field in ("eta_final_destination", "eta_destination", "eta"):
        eta = parse_day(data.get(field))
        if not eta:
            continue
        last_date = parse_day(data.get("timestamp_of_last_location"))
        last = data.get("last_location")
        if last and not matches(last) and eta == last_date:
            continue
        return port, eta
    return None


_CARRIER_NAMES = {
    "maersk": "Maersk", "maersk line": "Maersk", "hapag lloyd": "Hapag-Lloyd",
    "hmm": "HMM", "hyundai merchant marine": "HMM", "one": "ONE", "ocean network express": "ONE",
    "evergreen": "Evergreen", "evergreen marine": "Evergreen", "msc": "MSC",
    "mediterranean shipping company": "MSC", "cma cgm": "CMA CGM", "cosco": "COSCO",
    "cosco shipping": "COSCO", "zim": "ZIM", "yang ming": "Yang Ming",
    "oocl": "OOCL", "pil": "PIL", "wan hai": "Wan Hai",
}


def carrier_label(raw, *, demo=False):
    key = _key(raw)
    if not key or key in {"unknown", "n a", "none", "null", "not available"}:
        return ""
    if key in _CARRIER_NAMES:
        return _CARRIER_NAMES[key]
    # Do not expose arbitrary user-entered free text to demo visitors.
    return "Other carrier" if demo else key.upper()


def _avg(values):
    return round(mean(values), 1) if values else None


def _pct(n, d):
    return round(100 * n / d, 1) if d else None


def window_start(today, period):
    # A trailing quarter is 90 calendar days, inclusive of today.
    return today - timedelta(days=89) if period == "quarter" else None


def shipment_metrics(orders, *, today, start, carrier_for):
    """One order/container is one delivered shipment; only exact dates qualify."""
    delivered = 0
    undated = 0
    dated = 0
    days_late = []
    on_time = 0
    eligible = 0
    carrier_groups = defaultdict(list)
    unknown_carrier = 0
    months = Counter()
    earliest = None
    for order in orders:
        if (order["status"] or "").strip().casefold() != "delivered":
            continue
        actual = order["actual_delivery_date"]
        if not actual or actual > today:
            undated += 1
            if start is None:
                delivered += 1
            continue
        if start and actual < start:
            continue
        delivered += 1
        dated += 1
        month = actual.replace(day=1)
        months[month] += 1
        earliest = min(earliest, month) if earliest else month
        requested = order["requested_date"]
        if not requested or order["requested_asap"] or (order["requested_date_text"] or "").strip():
            continue
        eligible += 1
        diff = (actual - requested).days
        on_time += diff <= 0
        if diff > 0:
            days_late.append(diff)
        carrier = carrier_for(order)
        if carrier:
            carrier_groups[carrier].append(diff)
        else:
            unknown_carrier += 1
    leaders = []
    for name, diffs in carrier_groups.items():
        successes = sum(d <= 0 for d in diffs)
        leaders.append({"name": name, "sample": len(diffs), "on_time": successes,
                        "late": len(diffs) - successes, "rate": _pct(successes, len(diffs)),
                        "avg_delay": _avg([d for d in diffs if d > 0])})
    # Use exact ratios for ordering, not display-rounding; sample size breaks ties.
    leaders.sort(key=lambda r: (-r["on_time"] / r["sample"], -r["sample"], r["name"].casefold()))
    volume = []
    peak = max(months.values(), default=0)
    current = start.replace(day=1) if start else earliest
    while current and current <= today:
        count = months[current]
        volume.append({"label": current.strftime("%b %Y"), "count": count,
                       "width": round(100 * count / peak) if peak else 0})
        current = (current.replace(day=28) + timedelta(days=4)).replace(day=1)
    return {"delivered": delivered, "dated": dated, "undated": undated, "eligible": eligible,
            "on_time": on_time, "on_time_rate": _pct(on_time, eligible), "late": len(days_late),
            "avg_delay": _avg(days_late), "no_requested_date": dated - eligible,
            "unknown_carrier": unknown_carrier, "leaders": leaders, "volume": volume}


def port_metrics(observations, *, today, start):
    """Group same-shipment, same-discharge-port snapshots, with one pre-window baseline.

    A single observation establishes coverage, not evidence of a stable ETA.
    Volatility is the cumulative absolute movement in days per comparable
    shipment, including both earlier and later revisions.
    """
    groups = defaultdict(list)
    for obs in observations:
        observed = obs["observed_day"]
        if observed > today:
            continue
        groups[(obs["container_id"], obs.get("tracking_reference", ""), _key(obs["port"]))].append(obs)
    ports = {}
    for (_, _, port_key), series in groups.items():
        series.sort(key=lambda obs: (obs["observed_at"], obs["id"]))
        period = [o for o in series if start is None or o["observed_day"] >= start]
        if not period:
            continue
        label = period[-1]["port"]
        row = ports.setdefault(port_key, {"port": label, "observed": 0, "movements": [],
                                           "revisions": [], "slippage": [], "shifted": 0, "over_seven": 0})
        row["observed"] += 1
        prior = [o for o in series if start and o["observed_day"] < start]
        selected = ([prior[-1]] if prior else []) + period
        if len(selected) < 2:
            continue
        diffs = [(b["eta"] - a["eta"]).days for a, b in zip(selected, selected[1:])]
        net = (selected[-1]["eta"] - selected[0]["eta"]).days
        row["movements"].append(sum(abs(d) for d in diffs))
        row["revisions"].append(sum(d != 0 for d in diffs))
        row["slippage"].append(net)
        row["shifted"] += any(d != 0 for d in diffs)
        row["over_seven"] += net > 7
    result = []
    for row in ports.values():
        n = len(row["movements"])
        result.append({"port": row["port"], "observed": row["observed"], "sample": n,
                       "avg_movement": _avg(row["movements"]), "avg_revisions": _avg(row["revisions"]),
                       "avg_slippage": _avg(row["slippage"]), "changed_rate": _pct(row["shifted"], n),
                       "over_seven_rate": _pct(row["over_seven"], n)})
    return sorted(result, key=lambda r: (r["avg_movement"] is None,
                                         -(r["avg_movement"] or 0), -r["sample"], r["port"].casefold()))
