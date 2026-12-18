from datetime import date
from io import BytesIO
from unittest import TestCase
import openpyxl
from core.services import rpc_master_formatter as fmt


class FormatterTests(TestCase):
    def setUp(self):
        self.w = openpyxl.load_workbook(fmt.LAYOUT.with_name("RPC_template_Bensenville.xlsx"))
        self.s = self.w.active
        for key, value in {"A1":"RPC Order #2026 Miami", "A6":"Thursday, December 17, 2026",
                           "A7":"Customer PO# 00123", "D25":"NLD February 01, 2027 - week 5 or asap",
                           "D27":"Delivery March 18, 2027 - week 11", "D14":"4 liter vase",
                           "G14":1200, "D15":"Maxima Green Lids", "G15":720}.items():
            self.s[key] = value

    def test_export(self):
        buf = BytesIO()
        self.w.save(buf)
        meta, rows = fmt.parse_rpc_order_xlsx(buf.getvalue())
        self.assertEqual(len(rows), 2)
        sheet = openpyxl.load_workbook(BytesIO(fmt.build_master_format_workbook(rows))).active
        self.assertEqual([sheet[k].value for k in ("N3","AK4","AO4","B3","AR3","D3")],
                         [1200,720,720,5,11,"00123"])
        self.assertEqual(sheet["A3"].value.date(), date(2027,2,1))
        self.assertEqual(sheet["AQ3"].value.date(), date(2027,3,18))
        self.assertEqual(sheet["AP3"].fill.fgColor.rgb,"FFF1F3A1")
        self.assertEqual(sheet["AP4"].fill.fgColor.rgb,"FFFF9999")
        self.assertEqual(fmt.graph_values(rows[0])[42],openpyxl.utils.datetime.to_excel(date(2027,3,18)))
        self.assertEqual(sheet["AT1"].value, "Fastest Transit")

    def test_dates(self):
        for pickup, delivery, expected in [
            ("NLD Dec 28th - week 53","Miami Delivery January 5th - week 1",(date(2026,12,28),date(2027,1,5))),
            ("NLD Jan 2","Delivery 2/14/2027",(date(2027,1,2),date(2027,2,14))),
            ("NLD 29-Feb-28","Delivery 2028-03-30",(date(2028,2,29),date(2028,3,30))),
            ("NLD ASAP","Delivery ASAP",(None,None)),
            (date(2025,12,31),date(2026,1,5),(date(2025,12,31),date(2026,1,5))),
            ("NLD December 27, 2027","Delivery January 10, 2028",(date(2027,12,27),date(2028,1,10))),
        ]:
            with self.subTest(pickup=pickup):
                self.s["D25"], self.s["D27"] = pickup, delivery
                self.assertEqual(fmt.rpc_dates(self.s), expected)

    def test_columns(self):
        headers = openpyxl.load_workbook(fmt.LAYOUT).active
        for i in range(28,40):
            self.assertEqual(fmt.BUCKETTYPE_TO_COLUMN[fmt.infer_master_bucket_type(headers.cell(1,i).value)],i)
        for label, col in [("5 liter vase",15),("10 ltr conical Next Gen",19),
                           ("10 liter wide NIR Grey classic x 2800",27),("8 liter wide NIR grey",26),
                           ("Maxima Lids White",31),("Amalia Black Buckets",32)]:
            self.assertEqual(fmt.BUCKETTYPE_TO_COLUMN[fmt.infer_master_bucket_type(label)],col)

    def test_month_sections(self):
        labels = ["December", 46387, "January", 46400, "PROJECTION", "February"]
        dates = [None,date(2026,12,31),None,date(2027,1,13),None,None]
        self.assertEqual(fmt.insertion_row(2, labels, dates, date(2027,1,15)),6)
        self.assertEqual(fmt.insertion_row(2, labels, dates, date(2027,1,10)),5)
        with self.assertRaises(ValueError):
            fmt.insertion_row(2, labels, dates, date(2028,1,15))
