from datetime import date, datetime, time, timedelta
from importlib import import_module
from types import SimpleNamespace
from unittest.mock import patch

from django.apps import apps
from django.contrib.auth import get_user_model
from django.db import connection
from django.test import SimpleTestCase, TestCase, override_settings
from django.urls import reverse
from django.utils import timezone

from core.forms import OrderContainerForm
from core.models import (Company, OrderContainer, OrderContainerPortETAObservation,
                         OrderContainerTrackingUpdate)
from core.services.jsoncargo_order_tracker import sync_one_container
from core.services.tracker_analytics import discharge_forecast, port_metrics, window_start


def aware(day):
    return timezone.make_aware(datetime.combine(day, time(12)))


class ForecastExtractionTests(SimpleTestCase):
    def test_uses_specific_discharge_eta_not_inland_eta(self):
        self.assertEqual(discharge_forecast({
            "discharging_port": "Virginia International Gateway,Norfolk,Virginia,United States",
            "eta_discharge": "2026-12-20", "shipped_to": "Chicago",
            "eta_final_destination": "2026-12-25",
        }), ("Norfolk", date(2026, 12, 20)))

    def test_rejects_ambiguous_inland_and_stale_dates(self):
        for data in (
            {"discharging_port": "Norfolk", "shipped_to": "Chicago", "eta_final_destination": "2026-12-20"},
            {"discharging_port": "Chicago", "eta_discharge": "2026-12-20"},
            {"discharging_port": "Norfolk", "last_location": "Norfolk", "container_status": "Discharged",
             "eta_discharge": "2026-12-20"},
            {"discharging_port": "Norfolk", "shipped_to": "Norfolk", "last_location": "Rotterdam",
             "timestamp_of_last_location": "2026-12-20", "eta_final_destination": "2026-12-20"},
            {"discharging_port": "Norfolk", "eta_final_destination": "2026-12-20"},
        ):
            self.assertIsNone(discharge_forecast(data), data)

    def test_global_ports_and_next_location_match(self):
        self.assertEqual(discharge_forecast({
            "discharging_port": "Santos, Brazil", "next_location": "Port of Santos",
            "eta_next_destination": "2026-12-20", "eta_final_destination": "2026-12-25",
        }), ("Santos", date(2026, 12, 20)))

    def test_volatility_keeps_opening_baseline_and_isolates_ports(self):
        today = date(2026, 12, 16)
        start = window_start(today, "quarter")
        values = [
            (1, "Norfolk", start - timedelta(days=1), date(2026, 12, 20)),
            (1, "Norfolk", start, date(2026, 12, 22)),
            (1, "Norfolk", today, date(2026, 12, 21)),
            (2, "Norfolk", today, date(2026, 12, 21)),  # one observation is not stable history
            (1, "Miami", today, date(2026, 12, 31)),   # different port must not be a revision
            (3, "Norfolk", start - timedelta(days=10), date(2026, 12, 19)),  # no in-window data
        ]
        observations = [{"id": i, "container_id": pk, "port": port, "observed_day": day,
                         "observed_at": aware(day), "eta": eta}
                        for i, (pk, port, day, eta) in enumerate(values)]
        rows = port_metrics(observations, today=today, start=start)
        self.assertEqual(rows[0]["port"], "Norfolk")
        self.assertEqual(rows[0]["observed"], 2)
        self.assertEqual(rows[0]["sample"], 1)
        self.assertEqual(rows[0]["avg_movement"], 3)
        self.assertEqual(rows[0]["avg_revisions"], 2)
        self.assertEqual(rows[0]["avg_slippage"], 1)
        self.assertIsNone(rows[1]["avg_movement"])
        all_time = port_metrics(observations, today=today, start=None)
        self.assertEqual(all_time[0]["observed"], 3)


class AnalyticsIntegrationTests(TestCase):
    def setUp(self):
        users = get_user_model()
        self.owner = users.objects.create_user(username="RetrieverPackaging")
        self.demo = users.objects.create_user(username="LemonadeStandEx")
        self.other = users.objects.create_user(username="Other")
        self.company = Company.objects.create(name="Private source company", owner=self.owner)
        self.other_company = Company.objects.create(name="Different company", owner=self.other)
        Company.objects.create(name="Demo", owner=self.demo)
        self.today = timezone.localdate()
        self.client.force_login(self.owner)
        self.url = reverse("order_tracker_analytics")

    def order(self, **kwargs):
        defaults = {"company": self.company, "customer_name": "Private customer",
                    "status": "Delivered", "shipping_line_id": "0010",
                    "actual_delivery_date": self.today, "requested_date": self.today}
        defaults.update(kwargs)
        return OrderContainer.objects.create(**defaults)

    def test_periods_archives_and_exact_due_dates(self):
        quarter_start = window_start(self.today, "quarter")
        self.order(is_archived=True, actual_delivery_date=quarter_start, requested_date=quarter_start)
        self.order(shipping_line_id="0010", requested_date=self.today - timedelta(days=4))
        self.order(shipping_line_id="0011", requested_date=self.today + timedelta(days=1))
        self.order(actual_delivery_date=quarter_start - timedelta(days=1), requested_date=quarter_start)
        self.order(requested_asap=True)
        self.order(requested_date_text="Early December")
        self.order(actual_delivery_date=None, estimated_delivery_date=self.today)
        self.order(status="In transit")
        self.order(company=self.other_company, shipping_line_id="0017")

        response = self.client.get(self.url, {"basis": "confirmed"})
        self.assertEqual(response.status_code, 200)
        metrics = response.context["shipment"]
        self.assertEqual(metrics["delivered"], 5)
        self.assertEqual(metrics["dated"], 5)
        self.assertEqual(metrics["eligible"], 3)
        self.assertEqual(metrics["on_time_rate"], 66.7)
        self.assertEqual(metrics["avg_delay"], 4)
        self.assertEqual(metrics["undated"], 1)
        self.assertEqual([r["name"] for r in metrics["leaders"]], ["Hapag-Lloyd", "Maersk"])
        self.assertEqual(sum(m["count"] for m in metrics["volume"]), 5)
        response = self.client.get(self.url, {"period": "all", "basis": "confirmed"})
        metrics = response.context["shipment"]
        self.assertEqual(metrics["delivered"], 7)
        self.assertEqual(metrics["eligible"], 4)
        self.assertEqual(metrics["on_time_rate"], 75.0)
        self.assertNotContains(response, "COSCO")
        self.assertContains(response, "Monthly container volume")
        self.assertContains(response, "Carrier performance leaderboard")

    @override_settings(SHOW_TRACKER_ETA_VOLATILITY=True)
    def test_demo_mirror_and_tenant_isolation(self):
        order = self.order()
        self.order(shipping_line_id="", carrier="Private free text carrier")
        other = self.order(company=self.other_company, shipping_line_id="0015")
        for obj, port in [(order, "Norfolk"), (other, "Santos")]:
            OrderContainerPortETAObservation.objects.create(container=obj, port=port, eta=self.today)
        with patch("core.services.jsoncargo.fetch_container_tracking") as fetch:
            self.client.force_login(self.demo)
            response = self.client.get(self.url)
            self.assertEqual(response.status_code, 200)
            self.assertContains(response, "Maersk")
            self.assertContains(response, "Norfolk")
            self.assertNotContains(response, "Private")
            self.assertNotContains(response, "Santos")
            self.assertNotContains(response, "MSC")
            self.assertContains(response, "Other carrier")
            self.assertEqual(self.client.post(self.url).status_code, 403)
            self.assertContains(self.client.get(reverse("order_tracker")), "Analytics")
            fetch.assert_not_called()
        self.client.force_login(self.other)
        response = self.client.get(self.url)
        self.assertContains(response, "MSC")
        self.assertContains(response, "Santos")
        self.assertNotContains(response, "Norfolk")

    def test_mark_delivered_actual_date_and_reopen(self):
        order = self.order(status="In transit", actual_delivery_date=None)
        url = reverse("order_container_toggle_delivered", args=[order.pk])
        self.client.post(url, {"actual_delivery_date": (self.today + timedelta(days=1)).isoformat()})
        order.refresh_from_db()
        self.assertEqual(order.status, "In transit")
        actual = self.today - timedelta(days=2)
        self.client.post(url, {"actual_delivery_date": actual.isoformat()})
        order.refresh_from_db()
        self.assertEqual(order.status, "Delivered")
        self.assertEqual(order.actual_delivery_date, actual)
        self.client.post(url)
        order.refresh_from_db()
        self.assertEqual(order.status, "In transit")
        self.assertIsNone(order.actual_delivery_date)
        # An unknown date remains unknown, rather than silently using today.
        self.client.post(url)
        order.refresh_from_db()
        self.assertIsNone(order.actual_delivery_date)

    def test_order_editor_can_backfill_and_validate_actual_date(self):
        order = self.order(actual_delivery_date=None)
        data = {"customer_name": order.customer_name, "status": "Delivered",
                "actual_delivery_date": self.today.isoformat()}
        form = OrderContainerForm(data=data, instance=order, company=self.company)
        self.assertTrue(form.is_valid(), form.errors)
        form.save()
        order.refresh_from_db()
        self.assertEqual(order.actual_delivery_date, self.today)
        form = OrderContainerForm(data={**data, "actual_delivery_date": (self.today + timedelta(days=1)).isoformat()},
                                  instance=order, company=self.company)
        self.assertFalse(form.is_valid())

    @override_settings(SHOW_TRACKER_ETA_VOLATILITY=True)
    def test_sync_history_is_independent_of_pending_updates(self):
        order = self.order(status="In transit", actual_delivery_date=None, container_number="TEST1234567")
        def payload(eta):
            return {"data": {"discharging_port": "Norfolk", "next_location": "Norfolk",
                             "eta_next_destination": eta.isoformat(), "container_status": "In transit"}}
        with patch("core.services.jsoncargo_order_tracker.fetch_container_tracking") as fetch:
            fetch.return_value = (payload(self.today + timedelta(days=10)), None)
            sync_one_container(order, api_key="test-key")
            sync_one_container(order, api_key="test-key")
            self.assertEqual(order.port_eta_observations.count(), 1)
            fetch.return_value = (payload(self.today + timedelta(days=13)), None)
            sync_one_container(order, api_key="test-key")
            self.assertEqual(order.port_eta_observations.count(), 2)
            self.assertEqual(fetch.call_count, 3)
        self.client.post(reverse("order_tracker_clear_jsoncargo_updates"))
        self.assertFalse(order.tracking_updates.exists())
        self.assertEqual(order.port_eta_observations.count(), 2)
        row = self.client.get(self.url).context["ports"][0]
        self.assertEqual(row["avg_movement"], 3)
        self.assertEqual(row["avg_revisions"], 1)

    def test_backfill_recovers_only_retained_timestamped_port_forecasts(self):
        order = self.order()
        payload = {"data": {"discharging_port": "Miami", "eta_discharge": self.today.isoformat()}}
        OrderContainerTrackingUpdate.objects.create(container=order, source_payload=payload,
                                                    source_last_updated=aware(self.today - timedelta(days=1)))
        OrderContainerTrackingUpdate.objects.create(container=order, source_payload=payload)
        OrderContainerTrackingUpdate.objects.create(container=order, source_payload=payload,
                                                    kind="error", source_last_updated=aware(self.today - timedelta(days=2)))
        restore = import_module("core.migrations.0034_tracker_analytics").restore_retained_port_forecasts
        restore(apps, SimpleNamespace(connection=connection))
        self.assertEqual(order.port_eta_observations.count(), 1)
        self.assertEqual(order.port_eta_observations.first().port, "Miami")

    def test_historical_estimates_are_optional_scoped_and_read_only(self):
        old = self.order(actual_delivery_date=None, estimated_delivery_date=self.today,
                         requested_date=self.today - timedelta(days=3), is_archived=True)
        self.order(actual_delivery_date=None, estimated_delivery_date=self.today+timedelta(days=2))
        self.order(actual_delivery_date=None, estimated_delivery_date=self.today-timedelta(days=95))
        self.order(actual_delivery_date=None, estimated_delivery_date=None, archived_at=timezone.now())
        self.order(estimated_delivery_date=self.today-timedelta(days=120))
        self.order(company=self.other_company, customer_name="Another tenant", actual_delivery_date=None)
        response = self.client.get(self.url)
        self.assertContains(response, "Estimated on-time rate")
        self.assertNotContains(response, "Another tenant")
        self.assertEqual(response.context["shipment"]["leaders"][0]["rate"], 50)
        self.assertEqual(response.context["shipment"]["avg_delay"], 3)
        self.assertEqual(response.context["coverage"]["missing"], 2)
        self.assertEqual(response.context["coverage"]["used"], 1)
        old.refresh_from_db()
        self.assertIsNone(old.actual_delivery_date)
        strict = self.client.get(self.url, {"basis":"confirmed"})
        self.assertEqual(strict.context["shipment"]["on_time_rate"], 100)
        self.assertEqual(strict.context["shipment"]["delivered"], 1)
        all_time = self.client.get(self.url, {"period":"all"})
        self.assertEqual(all_time.context["shipment"]["delivered"], 5)
        self.assertEqual(all_time.context["shipment"]["dated"], 3)
        self.client.force_login(self.demo)
        demo = self.client.get(self.url)
        self.assertNotContains(demo, "Private customer")
        self.assertEqual(demo.context["review"], [])
        self.assertEqual(demo.context["shipment"]["on_time_rate"], 50)

    def test_month_end_early_late_and_sparse_history(self):
        for day in [date(2024, 1, 20), date(2024, 2, 29), date(2024, 3, 1)]:
            self.order(actual_delivery_date=day, requested_date=None, requested_date_text="February 2024")
        self.order(actual_delivery_date=date(2024, 7, 1), requested_date=date(2024, 7, 10))
        response = self.client.get(self.url, {"period": "all", "basis": "confirmed"})
        stats = response.context["shipment"]
        self.assertEqual(stats["on_time_rate"], 75)
        self.assertEqual(stats["leaders"][0]["rate"], 75)
        self.assertEqual(stats["avg_delay"], 1)
        self.assertEqual([v["label"] for v in stats["volume"]], ["Jan 2024", "Feb 2024", "Mar 2024", "Jul 2024"])
        self.assertNotContains(response, "ETA volatility")
        self.assertEqual(response.context["ports"], [])

    def test_month_estimate_and_year_rollover(self):
        from core.services.tracker_analytics import requested_deadline
        for text, delivered, expected in [
            ("Jan", date(2025,12,31), date(2026,1,31)),
            ("December", date(2026,1,1), date(2025,12,31)),
            ("2024-02", self.today, date(2024,2,29)),
            ("9/2026", self.today, date(2026,9,30)),
            ("Sept. 2026", self.today, date(2026,9,30)),
            ("Early December", self.today, None),
        ]:
            self.assertEqual(requested_deadline(dict(requested_date_text=text, requested_asap=False), delivered), expected)
        self.order(actual_delivery_date=None, estimated_delivery_date=self.today,
                   requested_date=None, requested_date_text=self.today.strftime("%B"))
        response = self.client.get(self.url)
        self.assertEqual(response.context["coverage"]["scored"], 1)
        self.assertEqual(response.context["shipment"]["on_time_rate"], 100)
        self.assertNotContains(response, "ETA volatility")
        self.assertTrue(any(m["count"] == 0 for m in response.context["shipment"]["volume"]))


    def test_full_editor_confirms_active_order_and_keeps_estimate_separate(self):
        order = self.order(status="In transit", actual_delivery_date=None)
        url = reverse("order_container_edit", args=[order.pk])
        actual = self.today - timedelta(days=1)
        estimate = self.today - timedelta(days=3)
        data = {"customer_name": order.customer_name, "status": "In transit",
                "requested_date": self.today.isoformat(), "shipping_line_id": "0010",
                "actual_delivery_date": actual.isoformat(),
                "estimated_delivery_date": estimate.isoformat()}
        for prefix in ("lines", "tags", "docs"):
            data[prefix + "-TOTAL_FORMS"] = "0"
            data[prefix + "-INITIAL_FORMS"] = "0"
        response = self.client.post(url, data, follow=True)
        self.assertContains(response, 'value="' + actual.isoformat() + '"')
        order.refresh_from_db()
        self.assertEqual(order.status, "Delivered")
        self.assertEqual(order.actual_delivery_date, actual)
        self.assertEqual(order.estimated_delivery_date, estimate)
        confirmed = self.client.get(self.url, {"basis": "confirmed"})
        self.assertEqual(confirmed.context["shipment"]["eligible"], 1)
        self.assertEqual(confirmed.context["coverage"]["used"], 0)
        data.update(status="Delivered", actual_delivery_date="")
        self.assertEqual(self.client.post(url, data).status_code, 302)
        order.refresh_from_db()
        self.assertIsNone(order.actual_delivery_date)
        self.assertEqual(order.estimated_delivery_date, estimate)
        self.assertEqual(self.client.get(self.url).context["coverage"]["used"], 1)
        self.assertEqual(self.client.get(self.url, {"basis": "confirmed"}).context["shipment"]["eligible"], 0)

    def test_editor_does_not_silently_discard_confirmations(self):
        order = self.order()
        data = {"customer_name": order.customer_name, "status": "Delivered"}
        form = OrderContainerForm(data, instance=order, company=self.company)
        self.assertTrue(form.is_valid(), form.errors)
        self.assertEqual(form.save().actual_delivery_date, self.today)
        data.update(status="In transit", actual_delivery_date=self.today.isoformat())
        form = OrderContainerForm(data, instance=order, company=self.company)
        self.assertFalse(form.is_valid())
        self.assertIn("actual_delivery_date", form.errors)
        order.refresh_from_db()
        data["actual_delivery_date"] = ""
        form = OrderContainerForm(data, instance=order, company=self.company)
        self.assertTrue(form.is_valid(), form.errors)
        self.assertIsNone(form.save().actual_delivery_date)

