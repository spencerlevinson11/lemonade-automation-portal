"""Denkers text confirmations. Do not retain files or call a tracking provider."""
from collections import Counter
from datetime import date, datetime
from hashlib import sha256
import json
import re
import unicodedata

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.core.exceptions import PermissionDenied
from django.db import transaction
from django.shortcuts import get_object_or_404, redirect
from django.urls import reverse
from django.utils import timezone
from django.views.decorators.http import require_POST

from .demo_tracker import is_demo_user
from .models import BookingImport, Company, OrderContainer, JSONCARGO_SHIPPING_LINE_CHOICES

DAY = r"\d{1,2} [A-Za-z]{3} \d{4}"
TIME = r"(?: \d{1,2}:\d{2})?"
RPC = r"RPC[ ]*#?[ ]*(\d{1,64})(?= |$)"
FIELDS = {"loading_date": "Loading", "etd": "ETD", "eta": "ETA", "eta_city": "ETA city", "carrier": "Carrier",
          "booking_number": "Booking number", "bill_of_lading_number": "MB/L",
          "container_number": "Container number", "status": "Status"}


class Skip(Exception):
    """Expected validation failure safe to show in an upload receipt."""


def one(pattern, text, field):
    found = list(re.finditer(pattern, text, re.I | re.M))
    if len(found) != 1:
        raise Skip(f"Missing or ambiguous {field}.")
    return found[0]


def identifiers(general, route):
    """Only read labeled carrier references and container-specific cells."""
    fields = {}
    for label, key in (("Carrier shipment number", "booking_number"),
                       ("MB/L number", "bill_of_lading_number")):
        # The house B/L and the forwarder's reference are different identifiers.
        values = set()
        for raw in re.findall(r"\b" + re.escape(label) + r" *: *([^\n]*)", general, re.I):
            value = raw.strip()
            if value.upper() in {"", "-", "—", "TBA", "TBD", "N/A", "PENDING"}:
                continue
            if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9./_-]{0,127}", value):
                raise Skip(f"Check {label} manually.")
            values.add(value)
        if len(values) > 1:
            raise Skip(f"Conflicting {label} values.")
        if values:
            fields[key] = values.pop()

    cells = re.findall(r"\bContainer number(?:\(s\)|s)? *: *(.*?)(?= (?:Date|Reference\(s\)):|\n|$)",
                       route, re.I)
    # The second page can repeat the equipment ID in the Type / Number / Seal table.
    table = re.split(r"^Type Number Seal number\b[^\n]*\n", route, flags=re.M | re.I)
    for section in table[1:]:
        cells.extend(re.findall(r"^\d{2}['’] [^\n]*?(\b[A-Z]{3}U[ -]?\d{6}[ -]?\d\b)",
                                section, re.M | re.I))
    numbers = {re.sub(r"[ -]", "", token.upper()) for cell in cells
               for token in re.findall(r"\b[A-Z]{3}U[ -]?\d{6}[ -]?\d\b", cell, re.I)}
    if len(numbers) == 1:
        fields["container_number"] = next(iter(numbers))
    return fields, sorted(numbers)


def pickup_date(text, route, rpc):
    """Read only the pickup block, including the side-by-side terminal layout."""
    heading = one(r"^(?:Pick-up terminal )?Pick-up$", route, "pickup section")
    block = re.split(r"^(?:Drop-off terminal|Delivery|Type Number Seal number)\b",
                     route[heading.end():], maxsplit=1, flags=re.M | re.I)[0]
    date_line = one(r"\bDate: (" + DAY + ")" + TIME + r"(?= |$)", block, "pickup date")
    # Terminal references may be booking numbers. Only explicit RPC/# labels
    # in the pickup block can identify the shipment.
    refs = re.findall(r"\bReference\(s\): *(?:RPC *#? *|# *)([0-9]+)(?= |$)",
                      block, re.M | re.I)
    if refs:
        if refs != [rpc]:
            raise Skip("Conflicting or ambiguous pickup RPC.")
    else:
        # Some confirmations omit the pickup reference completely. Require a
        # second explicit RPC in the shipper details before using the date.
        if re.search(r"\bReference\(s\):", block, re.I):
            raise Skip("Unrecognized pickup reference.")
        shipper = re.split(r"^General information$", text, maxsplit=1, flags=re.M | re.I)[0]
        check = one(r"\bRef: *" + RPC, shipper, "shipper RPC for unreferenced pickup")
        if check[1] != rpc:
            raise Skip("Shipper RPC does not match.")
    return date_line[1]


def parse(text):
    text = "\n".join(" ".join(row.split()) for row in text.splitlines() if row.strip())
    issued = one(r"\bDate: (\d{4}-\d\d-\d\d)$", text, "issue date")[1]
    reference = one(r"^Our reference: ([A-Za-z0-9_-]{1,64})$", text, "booking reference")[1]
    header = one(r"^Your reference: " + RPC + r"(.*)$", text, "header RPC")
    rpc = header[1]
    if set(re.findall(RPC, text, re.I | re.M)) != {rpc}:
        raise Skip("Conflicting RPC numbers.")
    top = one(r"^Booking confirmation\n([\s\S]*?)^Cargo(?: Parties)?$", text, "confirmation header")[1].strip()
    remark = ""
    if top:
        remark = one(r"\ARemarks?:?\s*([\s\S]*)\Z", top, "remark")[1].strip()
    general = one(r"^General information\n([\s\S]+?)^Routing information$", text, "general information")
    # Match only a labeled carrier, never the vessel, B/L or container prefix.
    lines = re.findall(r"^Carrier *: *(.*)$", general[1], re.I | re.M)
    line = lines[0] if len(lines) == 1 else ""
    if re.match(r"^(?:OOCL|Orient Overseas Container Line)\b", line, re.I):
        line = "COSCO"  # Use the existing COSCO shipping line (0017).
    matches = [(sid, label.split(" (")[0]) for sid, label in JSONCARGO_SHIPPING_LINE_CHOICES
               if sid and re.match(re.escape(label.split(" (")[0]) + r"\b", line, re.I)]
    carrier_fields = {}
    if len(matches) == 1:
        sid, carrier = matches[0]
        carrier_fields = dict(shipping_line_id=sid, carrier=carrier)
    route = text[general.end():]
    pickup = pickup_date(text, route, rpc)
    departure = one(r"^Departure: (" + DAY + r")\b", route, "departure")
    arrival = one(r"^Arrival: (" + DAY + ")" + TIME + r" ([^,\n]{1,128}), [A-Z]{2}$", route, "arrival and city")
    try:
        loading, etd, eta = [datetime.strptime(value, "%d %b %Y").date()
                             for value in (pickup, departure[1], arrival[1])]
        issued = date.fromisoformat(issued)
    except ValueError:
        raise Skip("Invalid date.")
    if not loading <= etd <= eta:
        raise Skip("Check the sequence of loading, departure and arrival dates.")
    ids, numbers = identifiers(general[1], route)
    return dict(reference_label=header[2].strip(), container_numbers=numbers, rpc=rpc, reference=reference, issued=issued, remark=remark,
                fields=dict(loading_date=loading, etd=etd, eta=eta, eta_city=arrival[2].strip(),
                            **carrier_fields, **ids))


def read_confirmation(upload):
    from pypdf import PdfReader
    if upload.read(5) != b"%PDF-":
        raise Skip("A PDF is required.")
    upload.seek(0)
    try:
        reader = PdfReader(upload)
        if reader.is_encrypted or not 1 <= len(reader.pages) <= 8:
            raise Skip("Use an unlocked PDF with up to eight pages.")
        text = "\n".join(page.extract_text(extraction_mode="layout") for page in reader.pages)
    except Skip:
        raise
    except Exception:
        raise Skip("Could not read this PDF.")
    if not text.strip():
        raise Skip("Use a text PDF instead of a scan.")
    return parse(text)


def company_for(user):
    if user.is_superuser or is_demo_user(user):
        raise PermissionDenied
    return get_object_or_404(Company, owner=user)


def active(company):
    return OrderContainer.objects.filter(company=company, is_archived=False,
        actual_delivery_date__isnull=True).exclude(status__iregex=r"^\s*delivered\s*$")


def clean_reference(value):
    text = unicodedata.normalize("NFKC", value or "")
    text = "".join(c for c in text if unicodedata.category(c) != "Cf")
    return " ".join(text.casefold().split())


def split_rpc(value):
    """Read a complete leading RPC ID, never a PO, substring or split shipment."""
    match = re.fullmatch(
        r"(?:rpc(?:\s+(?:order|number|no\.?))?)?[\s#:.‐‑–—-]*"
        r"([0-9]+)(?:\.0+)?(?:[\s,:_‐‑–—-]+(.+)|(\(.+\)))?",
        clean_reference(value))
    if not match:
        return "", ""
    return match[1], (match[2] or match[3] or "").strip(" ()")


def city_key(label):
    # The forwarder may spell a doubled letter only once (Coppel / Coppell).
    # Apply this to city text only, never to the digits of a shipment number.
    return re.sub(r"([a-z])\1+", r"\1", "".join(c for c in label if c.isalpha()))


def rpc_matches(value, data):
    number, label = split_rpc(value)
    if number != data["rpc"]:
        return False
    if not label:
        return True
    # Allow a state abbreviation and optional ZIP following a city. Never
    # interpret a second RPC, e.g. 6316-6317, as a location.
    labels = [label]
    state = re.fullmatch(r"(.+?)[,\s]+[a-z]{2}(?:\s+\d{5}(?:-\d{4})?)?", label)
    if state:
        labels.append(state[1])
    expected = {city_key(clean_reference(place)) for place in
                (data.get("reference_label"), data["fields"]["eta_city"]) if place}
    return any(city_key(city) and city_key(city) in expected
               for city in labels if not any(c.isdigit() for c in city))


def find_order(company, data):
    rpc = data["rpc"]
    # Identify numeric duplicates BEFORE checking the city. A location must
    # never decide between two active shipments with the same RPC number.
    pool = OrderContainer.objects.filter(company=company, is_archived=False).exclude(
        status__iexact="delivered").order_by("pk")
    ids = [pk for pk, value in pool.values_list("pk", "rpc_number") if split_rpc(value)[0] == rpc]
    if not ids:
        closed = OrderContainer.objects.filter(company=company).exclude(pk__in=pool).filter(
            rpc_number__contains=rpc).values_list("rpc_number", flat=True)
        if any(split_rpc(value)[0] == rpc for value in closed):
            raise Skip(f"RPC #{rpc} — no active match. Found only delivered or archived orders.")
        raise Skip(f"RPC #{rpc} — no active match in {company.name}. Check the RPC number field "
                   "and the signed-in account. PO numbers are not used.")
    if len(ids) > 1:
        raise Skip(f"RPC #{rpc} — multiple active matches. Check for duplicate RPCs.")
    order = pool.select_for_update().filter(pk=ids[0]).first()
    if not order or split_rpc(order.rpc_number)[0] != rpc:
        raise Skip(f"RPC #{rpc} — order changed. Refresh and retry.")
    if not rpc_matches(order.rpc_number, data):
        raise Skip(f"RPC #{rpc} — check the RPC field. Tracker: {order.rpc_number!r}. "
                   f"Booking: {rpc} {data.get('reference_label', '')}. No changes made.")
    if order.actual_delivery_date or order.status.strip().casefold() == "delivered":
        raise Skip(f"RPC #{rpc} — found the order, but it has an actual delivery date or delivered "
                   "status. Check both fields before importing.")
    return order


@transaction.atomic
def apply_booking(company, data):
    rpc = data["rpc"]
    order = find_order(company, data)
    # Keep fingerprints compatible with confirmations imported before this fix.
    revision = {k: v for k, v in data.items() if k != "reference_label"}
    digest = sha256(json.dumps(revision, sort_keys=True, default=str).encode()).hexdigest()
    history = order.booking_imports
    if history.filter(fingerprint=digest).exists():
        raise Skip(f"RPC #{rpc} — already imported.")
    if history.filter(issued__gt=data["issued"]).exists():
        raise Skip(f"RPC #{rpc} — a newer confirmation has already been imported.")
    changes = {}
    fields = data["fields"].copy()
    # Keep the original status untouched, including punctuation and any transit notes.
    status_text = clean_reference(order.status)
    in_transit = re.search(r"(?<![^\W_])in[\W_]*transit(?![^\W_])", status_text)
    if not in_transit and order.status != "booking confirmed":
        fields["status"] = "booking confirmed"
    for key, label in FIELDS.items():
        old = order.carrier_display if key == "carrier" else getattr(order, key)
        if key not in fields:
            if key == "container_number" and data["container_numbers"]:
                changes[label] = "Multiple numbers. Choose manually: " + ", ".join(data["container_numbers"])
            elif key == "carrier":
                changes[label] = "Missing or unrecognized. " + (f"Kept {old}." if old else "Select manually.")
            elif key == "status":
                changes[label] = old
            else:
                changes[label] = f"Not listed · kept {old or '—'}"
            continue
        changes[label] = f"{old or '—'} → {fields[key]}" if old != fields[key] else str(fields[key])
    if data["remark"]:
        note = f"[{timezone.localdate()}] {data['reference']} — {data['remark']}"
        fields["notes"] = (order.notes + "\n" if order.notes else "") + note
        changes["Remark"] = data["remark"]
    for key, value in fields.items():
        setattr(order, key, value)
    order.save(update_fields=[*fields, "updated_at"])
    history.create(reference=data["reference"], issued=data["issued"], fingerprint=digest, changes=changes)
    receipt = f"RPC #{rpc} updated · {order.eta_city} · ETA {order.eta}"
    if len(data["container_numbers"]) > 1:
        receipt += " · Multiple containers. Check the number manually."
    elif not data["container_numbers"]:
        receipt += " · No container number found. Existing value retained."
    if "carrier" not in fields:
        receipt += " · Carrier missing or unrecognized. Check shipping line."
    return receipt


@login_required
@require_POST
def upload(request):
    company = company_for(request.user)
    files = request.FILES.getlist("confirmations")
    if not 1 <= len(files) <= 10 or sum(f.size for f in files) > 10 * 1024**2:
        messages.error(request, "Choose 1–10 booking PDFs totaling up to 10 MB.")
        return redirect("order_tracker")
    parsed = []
    for file in files:
        try:
            parsed.append((file.name, read_confirmation(file)))
        except Skip as exc:
            messages.error(request, f"{file.name} skipped — {exc}")
    counts = Counter(data["rpc"] for _, data in parsed)
    updated = False
    for name, data in parsed:
        try:
            if counts[data["rpc"]] > 1:
                raise Skip(f"Multiple files for RPC #{data['rpc']}. Upload the latest one alone.")
            receipt = apply_booking(company, data)
            messages.success(request, f"{name} — {receipt}")
            updated = True
        except Skip as exc:
            messages.error(request, f"{name} skipped — {exc}")
    return redirect(reverse("order_tracker") + ("?booking_review=1" if updated else ""))


@login_required
@require_POST
@transaction.atomic
def review(request, pk):
    order = get_object_or_404(active(company_for(request.user)).select_for_update(), pk=pk)
    pending = order.booking_imports.filter(reviewed_at=None)
    latest = pending.order_by("-pk").first()
    if latest and str(latest.pk) == request.POST.get("revision"):
        pending.update(reviewed_at=timezone.now())
        messages.success(request, f"{latest.reference} marked reviewed.")
    else:
        messages.error(request, "The booking changed or was already reviewed. Check the current order.")
    return redirect(reverse("order_tracker") + "?booking_review=1#orderList")

