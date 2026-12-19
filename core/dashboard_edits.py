"""Shared dashboard editor. Only changed orders are posted, with original values."""
import json
import re
from copy import deepcopy
from datetime import date

from django.core.exceptions import ValidationError
from django.db import transaction
from django.http import JsonResponse
from django.utils import timezone

from . import demo_tracker as demo
from .forms import (OrderContainerForm, OrderContainerLineForm, OrderContainerTagForm,
                    RetrieverOrderContainerLineForm)
from .models import Company, OrderContainer, JSONCARGO_SHIPPING_LINE_CHOICES
from .services.tracker_customer_options import is_retriever_company


def serial(value):
    if isinstance(value, bool):
        return value
    if isinstance(value, date):
        return value.isoformat()
    return str(value) if value is not None else ""


def snapshot(order, temporary, retriever):
    fields = list(OrderContainerForm.Meta.fields)
    if retriever:
        fields.remove("origin_country")
    fields.append("carrier")
    row = {k: serial(getattr(order, k)) for k in fields}
    keys = (RetrieverOrderContainerLineForm if retriever else OrderContainerLineForm).base_fields
    row["lines"] = [dict({k: serial(getattr(line, k)) for k in keys},
                         id="" if temporary else str(line.pk)) for line in order.dashboard_contents]
    if temporary:
        row["tags"] = [dict(id="", name=t["name"], color=t["color"]) for t in order.demo_tags]
    else:
        row["tags"] = [dict(id=str(t.pk), name=t.name, color=t.color) for t in order.tags.all()]
    return row


def editor_data(active, delivered, temporary, retriever):
    return dict(rows={str(c.pk): snapshot(c, temporary, retriever) for c in active + delivered},
                carriers=JSONCARGO_SHIPPING_LINE_CHOICES, retriever=retriever, demo=temporary)


def require(condition, message="Invalid dashboard edit. Refresh the page and try again."):
    if not condition:
        raise ValidationError(message)


def children(order, key, values, temporary, retriever):
    require(isinstance(values, list))
    if key == "lines":
        form_class = RetrieverOrderContainerLineForm if retriever else OrderContainerLineForm
    else:
        form_class = OrderContainerTagForm
    manager = getattr(order, key)
    existing = {} if temporary else {str(obj.pk): obj for obj in manager.all()}
    result = []
    for row in values:
        require(isinstance(row, dict) and set(row) == set(form_class.base_fields) | {"id"})
        require(all(isinstance(v, str) for v in row.values()))
        pk = row["id"]
        require(not pk or pk in existing)
        obj = existing.pop(pk) if pk else None
        form = form_class(row, instance=obj)
        if not form.is_valid():
            raise ValidationError("Check " + key + ": " + " ".join(
                str(msg) for errors in form.errors.values() for msg in errors))
        data = form.cleaned_data
        if key == "tags":
            require(re.fullmatch(r"#[0-9a-fA-F]{6}", data["color"]), "Choose a valid tag color.")
        else:
            require(data["pallets"] * data["units_per_pallet"] <= 2147483647,
                    "Content quantity exceeds the supported total.")
        if temporary:
            result.append(data)
        elif obj is None or form.has_changed():
            child = form.save(commit=False)
            child.container = order
            child.save()
    for obj in existing.values():
        obj.delete()
    return result


def clean_patch(order, changes, company):
    # Reuse field validators without revalidating unrelated legacy data.
    form = OrderContainerForm(instance=order, company=company)
    fields = form.fields
    fields["carrier"] = OrderContainer._meta.get_field("carrier").formfield()
    cleaned = {}
    for key, value in changes.items():
        if key in ("lines", "tags"):
            continue
        require(isinstance(value, bool) if key == "requested_asap" else isinstance(value, str))
        try:
            cleaned[key] = fields[key].clean(value)
        except ValidationError as exc:
            raise ValidationError(key.replace("_", " ").capitalize() + ": " + exc.messages[0])
    if {"requested_date", "requested_date_text", "requested_asap"} & cleaned.keys():
        require(sum(bool(cleaned.get(k, getattr(order, k))) for k in
                    ("requested_date", "requested_date_text", "requested_asap")) <= 1,
                "Choose a requested date, text window or ASAP.")
    if "actual_delivery_date" in cleaned or "status" in cleaned:
        actual = cleaned.get("actual_delivery_date", order.actual_delivery_date)
        if actual:
            require(actual <= timezone.localdate(), "Actual delivery cannot be in the future.")
            require("status" not in cleaned or cleaned["status"].casefold() == "delivered",
                    "Clear the actual date before changing the status away from Delivered.")
            cleaned["status"] = "Delivered"
    return cleaned


def save_demo_row(overlay, cleaned):
    fields = overlay.setdefault("fields", {})
    for key, value in cleaned.items():
        alias = {"assigned_to": "owner", "origin_country": "origin"}.get(key, key)
        if alias in ("owner", "origin", "status", "eta", "eta_city", "estimated_delivery_date"):
            overlay.pop(alias, None)
        fields[key] = str(serial(value))


@transaction.atomic
def apply_batch(request, batch, temporary):
    require(isinstance(batch, dict) and batch)
    require(all(re.fullmatch(r"[1-9][0-9]{0,17}", key) for key in batch))
    user = request.user
    require(temporary == demo.is_demo_user(user))
    qs = OrderContainer.objects.filter(pk__in=batch.keys()).order_by("pk")
    if temporary:
        source = demo._source_company()
        require(source is not None)
        overlays = deepcopy(request.session.get(demo.SESSION_KEY, {}))
        created = deepcopy(demo._session_created(request))
        originals = list(qs.filter(company=source).prefetch_related("lines"))
        active, done = demo.make_demo_containers(request, originals, [])
        rows = [c for c in active + done if not c.is_archived]
        for pk in batch.keys() & created.keys():
            if not overlays.get(pk, {}).get("archived"):
                obj = demo._demo_container(request, int(pk), source)
                obj.demo_tags = overlays.get(pk, {}).get("tags", [])
                rows.append(obj)
        aliases = demo.demo_item_aliases(source)
        for c in rows:
            c.dashboard_contents = demo.demo_dashboard_contents(request, c, aliases)
    else:
        if not user.is_superuser:
            qs = qs.filter(company__owner=user)
        rows = list(qs.filter(is_archived=False).select_for_update().select_related("company")
                    .prefetch_related("lines", "tags", "company__owner"))
        for c in rows:
            c.dashboard_contents = c.lines.all()
    require(len(rows) == len(batch), "An order is unavailable or archived. Refresh before saving.")
    for order in rows:
        pk = str(order.pk)
        entry = batch[pk]
        require(isinstance(entry, dict))
        before, changes = entry.get("before"), entry.get("changes")
        require(isinstance(before, dict) and isinstance(changes, dict) and changes)
        retriever = not temporary and not user.is_superuser and is_retriever_company(order.company)
        current = snapshot(order, temporary, retriever)
        require(changes.keys() <= current.keys())
        check = set(changes)
        for group in ({"status", "actual_delivery_date"}, {"requested_date", "requested_asap", "requested_date_text"}):
            if check & group:
                check.update(group & current.keys())
        label = order.rpc_number or pk
        require(all(k in before and before[k] == current[k] for k in check),
                f"Order {label} changed since you opened it. Refresh and review your edits.")
        try:
            cleaned = clean_patch(order, changes, None if temporary else order.company)
            if temporary:
                overlay = overlays.setdefault(pk, {})
                if pk in created:
                    created[pk].update({k: str(serial(v)) for k, v in cleaned.items()})
                save_demo_row(overlay, cleaned)
            for key in ("lines", "tags"):
                if key in changes:
                    values = children(order, key, changes[key], temporary, retriever)
                    if temporary:
                        overlay[key] = values
            if not temporary:
                for key, value in cleaned.items():
                    setattr(order, key, value)
                order.save(update_fields=[*cleaned, "updated_at"])
        except ValidationError as exc:
            raise ValidationError(f"Order {label}: {exc.messages[0]}") from exc
    if temporary:
        request.session[demo.SESSION_KEY] = overlays
        request.session[demo.DEMO_CREATED_KEY] = created


def save_dashboard(request, temporary=False):
    try:
        batch = json.loads(request.POST["dashboard_edits"])
        apply_batch(request, batch, temporary)
    except (ValueError, TypeError, OverflowError):
        return JsonResponse({"error": "Invalid edit data. Check the dates and quantities."}, status=400)
    except ValidationError as exc:
        return JsonResponse({"error": exc.messages[0]}, status=400)
    from django.contrib import messages
    messages.success(request, f"Saved {len(batch)} order(s)." + (" Demo session only." if temporary else ""))
    return JsonResponse({"ok": True})
