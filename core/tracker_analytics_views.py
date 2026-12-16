from django.conf import settings
from django.contrib.auth.decorators import login_required
from django.shortcuts import get_object_or_404, render
from django.utils import timezone
from django.views.decorators.http import require_safe

from .demo_tracker import is_demo_user, _source_company
from .models import Company, OrderContainer, OrderContainerPortETAObservation, JSONCARGO_SHIPPING_LINE_PARAM_BY_ID
from .services.tracker_analytics import carrier_label, shipment_metrics, port_metrics, window_start


@login_required
@require_safe
def order_tracker_analytics_view(request):
    """Read-only company analytics, following dashboard tenancy rules."""
    demo_mode = is_demo_user(request.user)
    if demo_mode:
        source = _source_company()
        orders = (OrderContainer.objects.filter(company=source) if source
                  else OrderContainer.objects.none())
    elif request.user.is_superuser:
        # The existing superuser dashboard is cross-company.
        orders = OrderContainer.objects.all()
    else:
        company = get_object_or_404(Company, owner=request.user)
        orders = OrderContainer.objects.filter(company=company)

    period = "all" if request.GET.get("period") == "all" else "quarter"
    today = timezone.localdate()
    start = window_start(today, period)

    def carrier_for(order):
        raw = JSONCARGO_SHIPPING_LINE_PARAM_BY_ID.get(order["shipping_line_id"]) or order["carrier"]
        return carrier_label(raw, demo=demo_mode)

    # Read-only historical view. Keep the original actual dates untouched.
    include_estimates = request.GET.get("basis") != "confirmed"
    fields = ["status", "actual_delivery_date", "estimated_delivery_date", "requested_date",
              "requested_asap", "requested_date_text", "shipping_line_id", "carrier"]
    if not demo_mode:
        fields.extend(["id", "rpc_number", "customer_name", "is_archived"])
    coverage = dict(total=0, confirmed=0, estimates=0, missing=0, used=0, scored=0)
    review = []

    def delivery_rows():
        for row in orders.values(*fields).iterator():
            if row["status"].strip().casefold() != "delivered":
                continue
            coverage["total"] += 1
            actual = row["actual_delivery_date"]
            estimate = row["estimated_delivery_date"]
            if actual and actual <= today:
                coverage["confirmed"] += 1
            else:
                usable = not actual and estimate and estimate <= today
                coverage["estimates" if usable else "missing"] += 1
                if not demo_mode:
                    review.append(row)
                if include_estimates and usable:
                    if not start or estimate >= start:
                        coverage["used"] += 1
                    # Pass a separate calculation row. Never save this value.
                    row = dict(row, actual_delivery_date=estimate, using_estimate=True)
            yield row

    shipment = shipment_metrics(delivery_rows(), today=today, start=start, carrier_for=carrier_for)
    coverage["scored"] = shipment["estimated_scored"]
    show_ports = getattr(settings, "SHOW_TRACKER_ETA_VOLATILITY", False)
    ports = []
    if show_ports:
        # Include archived orders and pre-window snapshots to give the first
        # observed change during the quarter the correct opening baseline.
        observations = OrderContainerPortETAObservation.objects.filter(container__in=orders).values(
            "id", "container_id", "port", "tracking_reference", "eta", "observed_at"
        ).order_by("observed_at", "id")

        def dated_observations():
            for observation in observations.iterator():
                observation["observed_day"] = timezone.localdate(observation["observed_at"])
                yield observation

        ports = port_metrics(dated_observations(), today=today, start=start)
    return render(request, "core/order_tracker_analytics.html", {
        "period": period, "start": start, "today": today, "demo_mode": demo_mode,
        "shipment": shipment, "show_ports": show_ports, "ports": ports, "coverage": coverage, "review": review,
        "basis": "mixed" if include_estimates else "confirmed",
    })

