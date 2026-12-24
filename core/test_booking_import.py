from datetime import date
from io import BytesIO

from django.contrib.auth import get_user_model
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase
from django.urls import reverse
from django.utils import timezone
from reportlab.pdfgen.canvas import Canvas

from .models import BookingImport, Company, OrderContainer


def pdf(rpc="6415", issued="2026-12-22", pickup=None, arrival="11 Feb 2027", remark="New ETA.", equipment=(), refs=(), carrier="Yang Ming (Netherlands)"):
    out = BytesIO()
    canvas = Canvas(out)
    for rows in [
        [f"Date: {issued}", "Our reference: TEST27", f"Your reference: RPC #{rpc} Itasca",
         "Booking confirmation", *(["Remark", remark] if remark else []), "Cargo Parties",
         "General information", *refs, *([f"Carrier: {carrier}"] if carrier is not None else []), "B.V. - YMLU",
         "Routing information", "Departure: 23 Jan 2027 17:00 Rotterdam, NL",
         f"Arrival: {arrival} Norfolk, US", "Place of delivery: - Chicago, US"],
        ["Pick-up", *equipment, "Date: 14 Jan 2027 09:00", f"Reference(s): RPC #{pickup or rpc}"],
    ]:
        for i, row in enumerate(rows):
            canvas.drawString(50, 760 - i*20, row)
        canvas.showPage()
    canvas.save()
    return SimpleUploadedFile("sample.pdf", out.getvalue(), content_type="application/pdf")


class BookingTests(TestCase):
    def setUp(self):
        self.user = get_user_model().objects.create_user(username="RetrieverPackaging")
        self.company = Company.objects.create(owner=self.user, name="Sample")
        self.order = OrderContainer.objects.create(company=self.company, rpc_number="RPC #6415",
            customer_name="Sample", notes="Keep", estimated_delivery_date=date(2027, 2, 20),
            status="Booked", tracker_checked=True)
        self.client.force_login(self.user)

    def send(self, *files):
        return self.client.post(reverse("booking_upload"), {"confirmations": list(files)}, follow=True)

    def test_pdf_and_persistent_review(self):
        other = OrderContainer.objects.create(company=self.company, rpc_number="64150", customer_name="Other")
        page = self.send(pdf(), SimpleUploadedFile("invalid.pdf", b"bad"))
        self.assertContains(page, "invalid.pdf skipped")
        self.assertContains(page, "Mark reviewed")
        self.assertEqual([x.pk for x in page.context["containers"]], [self.order.pk])
        self.order.refresh_from_db()
        o = self.order
        self.assertEqual((o.loading_date, o.etd, o.eta, o.eta_city),
            (date(2027,1,14), date(2027,1,23), date(2027,2,11), "Norfolk"))
        self.assertEqual((o.carrier, o.shipping_line_id), ("Yang Ming", "0019"))
        self.assertEqual(o.notes, f"Keep\n[{timezone.localdate()}] TEST27 — New ETA.")
        self.assertEqual((o.status, o.estimated_delivery_date, o.tracker_checked), ("booking confirmed", date(2027,2,20), True))
        other.save()
        page = self.client.get(reverse("order_tracker"), {"sort":"booking"})
        self.assertEqual([x.pk for x in page.context["containers"]], [o.pk, other.pk])
        self.client.post(reverse("booking_review", args=[o.pk]), {"revision": o.booking_imports.get().pk})
        self.assertContains(self.send(pdf()), "already imported")
        self.assertFalse(o.booking_imports.filter(reviewed_at=None).exists())
        o.refresh_from_db()
        self.assertEqual(o.notes.count("New ETA."), 1)

    def test_revisions_and_stale_review(self):
        self.send(pdf(remark=""))
        self.order.refresh_from_db()
        self.assertEqual(self.order.notes, "Keep")
        old = self.order.booking_imports.get()
        self.send(pdf(issued="2026-12-23", arrival="12 Feb 2027"))
        self.assertContains(self.send(pdf(issued="2026-12-21")), "newer confirmation")
        self.client.post(reverse("booking_review", args=[self.order.pk]), {"revision": old.pk})
        self.assertEqual(BookingImport.objects.filter(reviewed_at=None).count(), 2)

    def test_unsafe_matches(self):
        self.assertContains(self.send(pdf(pickup="6290")), "Conflicting RPC")
        self.assertContains(self.send(pdf(), pdf()), "Multiple files")
        self.assertContains(self.send(pdf(arrival="01 Jan 2027")), "sequence")
        dup = OrderContainer.objects.create(company=self.company, rpc_number="6415", customer_name="Duplicate")
        self.assertContains(self.send(pdf()), "multiple active")
        dup.status="Delivered"
        dup.save()
        self.order.is_archived=True
        self.order.save()
        self.assertContains(self.send(pdf()), "no active match")
        self.assertFalse(BookingImport.objects.exists())

    def test_tenant_isolation(self):
        other = get_user_model().objects.create_user(username="Other")
        Company.objects.create(owner=other, name="Other")
        self.client.force_login(other)
        self.assertContains(self.send(pdf()), "no active match")
        self.assertEqual(self.client.post(reverse("booking_review", args=[self.order.pk])).status_code,404)
        for name in ("LemonadeStandEx", "admin"):
            self.client.force_login(get_user_model().objects.create_user(username=name,is_superuser=name=="admin"))
            self.assertEqual(self.send(pdf()).status_code, 403)
        self.assertFalse(BookingImport.objects.exists())

    def test_carrier_references_and_equipment(self):
        self.order.status = "In transit"
        self.order.save()
        self.send(pdf(refs=["Mode: Ocean - FCL Carrier shipment number: TBRE0065200",
                            "Incoterm: CFR MB/L number: YMJAT650101852", "HB/L number: HOUSE123"],
                      equipment=["Container number(s): TCNU4848947", "Container number(s): tcnu 484894-7"]))
        self.order.refresh_from_db()
        o = self.order
        self.assertEqual((o.booking_number, o.bill_of_lading_number, o.container_number, o.status),
                         ("TBRE0065200", "YMJAT650101852", "TCNU4848947", "In transit"))
        self.assertEqual("In transit", o.booking_imports.get().changes["Status"])

    def test_missing_numbers_preserve_existing_and_normalize_confirmed_case(self):
        o = self.order
        o.status, o.booking_number, o.bill_of_lading_number, o.container_number = (
            "Booking confirmed", "ABC", "MASTER", "TCNU4848947")
        o.save()
        self.send(pdf(refs=["Carrier shipment number: -", "HB/L number: HOUSE"]))
        o.refresh_from_db()
        self.assertEqual((o.status, o.booking_number, o.bill_of_lading_number, o.container_number),
                         ("booking confirmed", "ABC", "MASTER", "TCNU4848947"))

    def test_multiple_containers_need_manual_choice(self):
        self.assertContains(self.send(pdf(equipment=["Container number(s): TCNU4848947, ABCU1234567"])),
                            "Multiple containers")
        self.order.refresh_from_db()
        self.assertEqual(self.order.container_number, "")
        self.assertIn("ABCU1234567", self.order.booking_imports.get().changes["Container number"])

    def test_rpc_formats_and_location(self):
        from .booking_import import rpc_matches
        data = {"rpc":"6290","reference_label":"Miami","fields":{"eta_city":"Miami"}}
        for value in ("6290", "RPC #6290 Miami", "RPC#: 6290", "RPC Order #6290", "6290.0",
                      "\u200b6290\u00a0", "RPC-6290", "6290 - Miami", "6290 (Miami)"):
            self.assertTrue(rpc_matches(value, data), value)
        for value in ("16290", "62901", "PO 6290", "6290-1", "6290 / 6291", "6290A", "6290 Dallas"):
            self.assertFalse(rpc_matches(value, data), value)

    def test_reference_location_can_differ_from_port(self):
        self.order.rpc_number = "RPC #6415 Itasca"
        self.order.save()
        self.assertContains(self.send(pdf()), "RPC #6415 updated")
        self.order.refresh_from_db()
        self.assertEqual(self.order.eta_city, "Norfolk")

    def test_delivery_conflict_preserves_order(self):
        self.order.actual_delivery_date = date(2026, 1, 1)
        self.order.save()
        self.assertContains(self.send(pdf()), "actual delivery date or delivered")
        self.assertFalse(BookingImport.objects.exists())

    def test_formatted_duplicate_is_ambiguous(self):
        OrderContainer.objects.create(company=self.company, rpc_number="6415 Itasca", customer_name="Other")
        self.assertContains(self.send(pdf()), "multiple active matches")
        self.assertFalse(BookingImport.objects.exists())


    def test_transit_status_preserved_during_booking_update(self):
        for i, status in enumerate(("in transit", "IN-TRANSIT", "In_Transit", "in/transit",
                                    "InTransit", " In  Transit ", "in–transit", "In transit - delayed")):
            with self.subTest(status=status):
                rpc = str(7200 + i)
                order = OrderContainer.objects.create(company=self.company, rpc_number=rpc,
                    customer_name="Test", status=status)
                self.send(pdf(rpc=rpc))
                order.refresh_from_db()
                self.assertEqual(order.status, status)
                self.assertEqual(order.eta_city, "Norfolk")
                self.assertEqual(order.booking_imports.get(reviewed_at=None).changes["Status"], status)

    def test_oocl_three_page_booking(self):
        out = BytesIO()
        doc = Canvas(out)
        for rows in (
            ["Date: 2026-12-23", "Our reference: DINOE2700196", "Your reference: RPC #6403 Garland",
             "Booking confirmation", "Cargo Parties", "General information",
             "Mode: Ocean - FCL Carrier shipment number: 2348156420",
             "Incoterm: DAP MB/L number: OOLU2348156420", "HB/L number: RSECOE2700196",
             "Carrier: OOCL Netherlands", "Branch - OOLU", "Vessel: CMA CGM LAMARTINE",
             "Routing information", "Departure: 24 Jan 2027 Rotterdam, NL",
             "Arrival: 21 Feb 2027 Houston, US", "Pick-up terminal Delivery", "Garland, TX"],
            ["Pick-up", "Date: 20 Jan 2027 08:00", "Reference(s): RPC #6403"],
            ["Type Number Seal number Colli Volume Weight Description", "40' high cube 22 60m³ 11100kg"],
        ):
            for i, row in enumerate(rows):
                doc.drawString(48, 760 - 20*i, row)
            doc.showPage()
        doc.save()
        self.order.po_number = "6403"
        self.order.save()
        o = OrderContainer.objects.create(company=self.company, rpc_number="6403 Garland",
            customer_name="Test", location_name="Garland", status="IN-TRANSIT", shipping_line_id="0019",
            container_number="TCNU4848947", estimated_delivery_date=date(2027, 2, 25))
        self.assertContains(self.send(SimpleUploadedFile("oocl.pdf", out.getvalue())), "RPC #6403 updated")
        o.refresh_from_db()
        self.assertEqual((o.carrier, o.shipping_line_id, o.jsoncargo_shipping_line_param()), ("COSCO", "0017", "COSCO"))
        self.assertEqual((o.loading_date, o.etd, o.eta), (date(2027,1,20), date(2027,1,24), date(2027,2,21)))
        self.assertEqual((o.eta_city, o.location_name), ("Houston", "Garland"))
        self.assertEqual((o.booking_number, o.bill_of_lading_number), ("2348156420", "OOLU2348156420"))
        self.assertEqual((o.status, o.container_number, o.estimated_delivery_date),
                         ("IN-TRANSIT", "TCNU4848947", date(2027,2,25)))
        self.assertTrue(o.booking_imports.filter(reviewed_at=None).exists())
        self.assertFalse(self.order.booking_imports.exists())

    def test_oocl_selects_cosco_with_and_without_container(self):
        for i, equipment in enumerate(((), ("Container number(s): TCNU4848947",))):
            rpc = str(8000 + i)
            order = OrderContainer.objects.create(company=self.company, rpc_number=rpc, customer_name="Test")
            page = self.send(pdf(rpc=rpc, equipment=equipment, carrier="OOCL Netherlands"))
            order.refresh_from_db()
            self.assertEqual(order.shipping_line_id, "0017")
            self.assertEqual(order.container_number, "TCNU4848947" if equipment else "")
            self.assertContains(page, "Carrier: COSCO")
            editor = page.context["dashboard_editor"]
            self.assertEqual(editor["rows"][str(order.pk)]["shipping_line_id"], "0017")
            self.assertIn(("0017", "COSCO (0017)"), editor["carriers"])
            self.assertNotIn("OOCL", dict(editor["carriers"]))
            detail = self.client.get(reverse("order_container_edit", args=[order.pk]))
            self.assertContains(detail, 'value="0017" selected')

    def test_unknown_or_missing_carrier_imports_rest(self):
        for i, line in enumerate(("Unlisted Line", None, "")):
            rpc = str(8200 + i)
            order = OrderContainer.objects.create(company=self.company, rpc_number=rpc, customer_name="Test")
            page = self.send(pdf(rpc=rpc, carrier=line, refs=["Vessel: CMA CGM LAMARTINE"]))
            self.assertContains(page, "Carrier missing or unrecognized")
            order.refresh_from_db()
            self.assertEqual((order.shipping_line_id, order.carrier), ("", ""))
            self.assertEqual(order.eta_city, "Norfolk")
            self.assertIn("Select manually", order.booking_imports.get().changes["Carrier"])

    def test_unknown_carrier_preserves_existing_selection(self):
        self.order.shipping_line_id = "0019"
        self.order.save()
        page = self.send(pdf(carrier="Unlisted Line"))
        self.order.refresh_from_db()
        self.assertEqual(self.order.shipping_line_id, "0019")
        self.assertContains(page, "Carrier: Yang Ming")
        self.assertEqual(self.order.eta_city, "Norfolk")


    def test_rolled_bookings_rpc_fields_only(self):
        from .booking_import import apply_booking, parse
        decoy = OrderContainer.objects.create(company=self.company, rpc_number="63160",
            po_number="6316", customer_name="Other", notes="6356")
        for rpc, label, stored, day, arrival, port in (
            ("6316", "Coppel", "6316 Coppell", 6, 30, "Houston"),
            ("6356", "Joliet", "6356 Joliet, IL 60436", 8, 24, "Norfolk"),
        ):
            order = OrderContainer.objects.create(company=self.company, rpc_number=stored,
                customer_name="Sample", estimated_delivery_date=date(2027,1,27))
            data = parse(f"""Date: 2026-12-23
Our reference: TEST{rpc}
Your reference: RPC #{rpc} {label}
Booking confirmation
Remark
Booking rolled by carrier
*NEW* loading date {day}-1-2027 09:00
Cargo Parties
General information
Carrier: Maersk Line C/O - MAEU
Routing information
Departure: 11 Jan 2027 Rotterdam, NL
Arrival: {arrival} Jan 2027 {port}, US
Place of delivery: 31 Jan 2027 Chicago, US
Pick-up
Date: 0{day} Jan 2027 09:00
Reference(s): RPC #{rpc}""")
            apply_booking(self.company, data)
            order.refresh_from_db()
            self.assertEqual(order.loading_date, date(2027, 1, day))
            self.assertEqual((order.eta_city, order.eta), (port, date(2027,1,arrival)))
            self.assertEqual(order.estimated_delivery_date, date(2027,1,27))
            self.assertIn("*NEW* loading date", order.notes)
            self.assertTrue(order.booking_imports.filter(reviewed_at=None).exists())
        self.assertFalse(decoy.booking_imports.exists())

    def test_duplicate_number_different_cities_is_ambiguous(self):
        OrderContainer.objects.create(company=self.company, rpc_number="6415 Dallas", customer_name="Other")
        self.assertContains(self.send(pdf()), "multiple active matches")
        self.assertFalse(BookingImport.objects.exists())


    def test_evergreen_pickup_variants(self):
        from .booking_import import parse, Skip
        template = """Date: 2026-12-24
Our reference: TEST27
Your reference: RPC #6411 Lebanon
Booking confirmation
Cargo Parties
Ref:RPC #6411 Lebanon
General information
Carrier: Evergreen Shipping
Routing information
Departure: 08 Jan 2027 Rotterdam, NL
Arrival: 30 Jan 2027 Charleston, US
Place of delivery: - Nashville, US
Pick-up terminal Delivery
Reference(s): 560600217775
Pick-up
Date: 04 Jan 2027 10:00
{ref}
Drop-off terminal
Date: 05 Jan 2027 14:00
Reference(s): 560600217775"""
        for ref in ("", "Reference(s): #6411", "Reference(s): RPC #6411"):
            with self.subTest(ref=ref):
                data = parse(template.format(ref=ref))
                self.assertEqual(data["rpc"], "6411")
                self.assertEqual(data["fields"]["loading_date"], date(2027, 1, 4))
                self.assertEqual(data["fields"]["eta_city"], "Charleston")
        for invalid in (
            template.format(ref="Reference(s): #6412"),
            template.format(ref="Reference(s): 560600217775"),
            template.format(ref="").replace("Ref:RPC #6411 Lebanon", ""),
            template.format(ref="").replace("Ref:RPC #6411", "Ref:RPC #6412"),
            template.format(ref="Date: 05 Jan 2027 10:00"),
            template.format(ref="").replace("Date: 04 Jan 2027 10:00", ""),
        ):
            with self.assertRaises(Skip):
                parse(invalid)
