from django.db import migrations, models
import django.db.models.deletion
import django.utils.timezone


def restore_retained_port_forecasts(apps, schema_editor):
    """Recover only surviving payloads with a trustworthy provider timestamp.

    Pending records can have been overwritten and cleared previously. Do not
    invent the missing history or use decision/archive timestamps as observations.
    """
    from core.services.tracker_analytics import discharge_forecast
    from django.utils import timezone

    Update = apps.get_model("core", "OrderContainerTrackingUpdate")
    Observation = apps.get_model("core", "OrderContainerPortETAObservation")
    alias = schema_editor.connection.alias
    now = timezone.now()
    batch = []
    seen = set()
    updates = Update.objects.using(alias).exclude(kind="error").filter(
        source_last_updated__isnull=False, source_last_updated__lte=now
    ).select_related("container").order_by("container_id", "source_last_updated", "id")
    for update in updates.iterator(chunk_size=500):
        payload = update.source_payload
        if not isinstance(payload, dict):
            continue
        data = payload.get("data")
        if not isinstance(data, dict):
            data = payload
        result = discharge_forecast(data)
        if not result:
            continue
        port, eta = result
        reference = (update.container.container_number or "").strip().upper()
        # A booking fallback sometimes checked a different associated container.
        # Never attribute that different physical shipment's forecast to this order.
        fallback = payload.get("jsoncargo_booking_fallback")
        if isinstance(fallback, dict):
            attempts = fallback.get("attempts") or []
            if attempts and isinstance(attempts[-1], dict):
                looked_up = str(attempts[-1].get("tracking_reference") or "").strip().upper()
                if looked_up and looked_up != reference:
                    continue
        payload_reference = str(data.get("container_number") or "").strip().upper()
        if payload_reference and reference and payload_reference != reference:
            continue
        reference = (reference or payload_reference)[:32]
        # Exclude duplicate snapshots; each retained timestamp is an observation.
        identity = (update.container_id, reference, port.casefold(), eta, update.source_last_updated)
        if identity in seen:
            continue
        seen.add(identity)
        batch.append(Observation(container_id=update.container_id, port=port, tracking_reference=reference,
                                 eta=eta, observed_at=update.source_last_updated))
        if len(batch) >= 500:
            Observation.objects.using(alias).bulk_create(batch)
            batch = []
    if batch:
        Observation.objects.using(alias).bulk_create(batch)


class Migration(migrations.Migration):
    dependencies = [("core", "0033_ordercontainerline_mould_number")]
    operations = [
        migrations.AddField(
            model_name="ordercontainer", name="actual_delivery_date",
            field=models.DateField(blank=True, null=True),
        ),
        migrations.CreateModel(
            name="OrderContainerPortETAObservation",
            fields=[
                ("id", models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name="ID")),
                ("port", models.CharField(max_length=200)),
                ("tracking_reference", models.CharField(blank=True, default="", max_length=32)),
                ("eta", models.DateField()),
                ("observed_at", models.DateTimeField(default=django.utils.timezone.now)),
                ("container", models.ForeignKey(on_delete=django.db.models.deletion.CASCADE,
                                               related_name="port_eta_observations", to="core.ordercontainer")),
            ],
            options={"ordering": ["observed_at", "id"],
                     "indexes": [models.Index(fields=["container", "port", "observed_at"],
                                              name="order_port_eta_history_idx")]},
        ),
        migrations.RunPython(restore_retained_port_forecasts, migrations.RunPython.noop),
    ]
