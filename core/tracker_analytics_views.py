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

    shipment = shipment_metrics(
        orders.values("status", "actual_delivery_date", "requested_date", "requested_asap",
                      "requested_date_text", "shipping_line_id", "carrier").iterator(),
        today=today, start=start, carrier_for=carrier_for,
    )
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
        "shipment": shipment, "ports": ports,
    })
