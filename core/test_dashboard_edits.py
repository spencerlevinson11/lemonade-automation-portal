from datetime import timedelta
import json
from django.contrib.auth import get_user_model
from django.test import TestCase
from django.urls import reverse
from django.utils import timezone
from .models import Company, OrderContainer, OrderContainerLine


class DashboardEditsTests(TestCase):
    def setUp(self):
        self.user, self.other, self.demo = [get_user_model().objects.create_user(username=name)
                                         for name in ("RetrieverPackaging", "Other", "LemonadeStandEx")]
        self.company, other, _ = [Company.objects.create(owner=u, name=u.username)
                                  for u in (self.user, self.other, self.demo)]
        self.a, self.b, self.c = [OrderContainer.objects.create(
            company=co, customer_name="Sensitive customer", status=status, notes="Sensitive notes",
            estimated_delivery_date=timezone.localdate()) for co, status in
            [(self.company, "Booked"), (self.company, "Delivered"), (other, "Booked")]]
        self.line = OrderContainerLine.objects.create(container=self.a, item_description="Sensitive item",
                                                       pallets=2, units_per_pallet=50, mould_number="N1")
        self.client.force_login(self.user)
        self.today = timezone.localdate()
        self.rows = self.read()

    def read(self):
        response = self.client.get(reverse("order_tracker"))
        self.assertContains(response, "Edit all fields")
        return response.context["dashboard_editor"]["rows"]

    def save(self, changes, demo=False):
        data = {str(order.pk): dict(before=self.rows.get(str(order.pk), {}), changes=patch)
                for order, patch in changes.items()}
        return self.client.post(reverse("order_tracker_demo_action" if demo else "order_tracker_bulk_update"),
                                {"dashboard_edits": json.dumps(data)})

    def test_dates_lines_tags_and_delivered(self):
        line = self.rows[str(self.a.pk)]["lines"][0]
        result = self.save({self.a:dict(status="At dock", eta=str(self.today), etd="2026-01-01",
                                         requested_date_text="December", assigned_to="Jaime",
                                         lines=[dict(line, pallets="4", mould_number="N2")],
                                         tags=[dict(id="", name="Rush", color="#aabbcc")]),
                            self.b:dict(actual_delivery_date=str(self.today), notes="Arrived")})
        self.assertEqual(result.status_code, 200, result.content)
        self.line.refresh_from_db()
        self.a.refresh_from_db()
        self.b.refresh_from_db()
        self.assertEqual((self.line.total_units, self.line.mould_number), (200, "N2"))
        self.assertEqual(self.a.tags.get().name,"Rush")
        self.assertEqual((self.a.status, self.a.eta, str(self.a.etd)), ("At dock", self.today, "2026-01-01"))
        self.assertEqual(self.b.actual_delivery_date,self.today)
        self.assertEqual(self.b.notes, "Arrived")

    def test_confirm_and_reopen(self):
        self.assertEqual(self.save({self.a:dict(actual_delivery_date=str(self.today))}).status_code,200)
        self.a.refresh_from_db()
        self.assertEqual(self.a.status, "Delivered")
        self.rows=self.read()
        self.assertEqual(self.save({self.a:dict(status="Booked")}).status_code,400)
        self.assertEqual(self.save({self.a:dict(status="Booked", actual_delivery_date="")}).status_code,200)
        self.a.refresh_from_db()
        self.assertIsNone(self.a.actual_delivery_date)
        self.assertEqual(self.a.estimated_delivery_date,self.today)

    def test_rollback_scope_and_conflicts(self):
        for order, patch in [(self.b, dict(actual_delivery_date=str(self.today+timedelta(days=1)))),
                             (self.c, dict(status="Delivered")), (self.b, dict(company_id="12"))]:
            self.assertEqual(self.save({self.a:dict(status="Changed"), order:patch}).status_code,400)
            self.a.refresh_from_db()
            self.assertEqual(self.a.status, "Booked")
        OrderContainer.objects.filter(pk=self.a.pk).update(status="Newer status")
        self.assertEqual(self.save({self.a:dict(status="Old edit")}).status_code,400)
        self.assertEqual(self.save({self.a:dict(eta_city="Miami")}).status_code,200)
        self.a.refresh_from_db()
        self.assertEqual(self.a.status,"Newer status")
        OrderContainer.objects.filter(pk=self.a.pk).update(is_archived=True)
        self.assertEqual(self.save({self.a:dict(status="Edited")}).status_code,400)

    def test_demo(self):
        self.client.force_login(self.demo)
        self.rows=self.read()
        self.assertNotIn("Sensitive",json.dumps(self.rows))
        row=self.rows[str(self.a.pk)]
        self.assertNotIn("mould_number",row["lines"][0])
        response=self.save({self.a:dict(status="At dock",etd="2026-10-01",lines=[dict(row["lines"][0],pallets="8")])},True)
        self.assertEqual(response.status_code,200,response.content)
        updated=self.read()[str(self.a.pk)]
        self.assertEqual((updated["status"],updated["etd"],updated["lines"][0]["pallets"]),("At dock","2026-10-01","8"))
        self.a.refresh_from_db()
        self.line.refresh_from_db()
        self.assertEqual((self.a.status,self.line.pallets),("Booked",2))

    def test_other_account(self):
        self.client.force_login(self.other)
        self.rows=self.read()
        self.assertEqual(list(self.rows),[str(self.c.pk)])
        result=self.save({self.c:dict(origin_country="Spain",assigned_to="Alex",shipping_line_id="0014")})
        self.assertEqual(result.status_code,200,result.content)
        self.c.refresh_from_db()
        self.assertEqual(self.c.origin_country,"Spain")

    def test_demo_actual_is_temporary_and_does_not_prefill_source_dates(self):
        self.b.actual_delivery_date = self.today
        self.b.save()
        self.client.force_login(self.demo)
        self.rows = self.read()
        self.assertEqual(self.rows[str(self.b.pk)]["actual_delivery_date"], "")
        result = self.save({self.a: {"actual_delivery_date": str(self.today)}}, True)
        self.assertEqual(result.status_code, 200, result.content)
        draft = self.read()[str(self.a.pk)]
        self.assertEqual(draft["actual_delivery_date"], str(self.today))
        self.assertEqual(draft["status"], "Delivered")
        self.a.refresh_from_db()
        self.assertIsNone(self.a.actual_delivery_date)
        self.assertEqual(self.a.status, "Booked")
