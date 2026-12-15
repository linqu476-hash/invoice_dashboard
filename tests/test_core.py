"""Tests of the service layer with SYNTHETIC data only (no customer data).   python -m unittest discover -s tests -v"""
import datetime
import io
import json
import os
import sqlite3
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from invoicing import extract, shipmarks  # noqa: E402

_TMP = tempfile.mkdtemp()
os.environ["INVOICE_DB_PATH"] = str(Path(_TMP) / "test.sqlite3")
from app_core import runner, store, uploads  # noqa: E402


def fresh_db():
    p = Path(os.environ["INVOICE_DB_PATH"])
    if p.exists():
        p.unlink()


def make_master(country="UNITED KINGDOM", cus="999001", date=datetime.datetime(2026, 10, 19)):
    rows = [dict(inv="SC900001", date=date, po=4500000001 + i, cpo="AA1", art=f"KU{i}", cus=cus, country=country,
                 desc="UNISEX SHORTS 100%POLYESTER(100%RECYCLED) KNITTED", hts=6104630000, amount=20.0 + i, qty=2,
                 nw=1.3 if i == 0 else None, gw=1.85 if i == 0 else None, mode="Air Express") for i in range(2)]
    p = Path(_TMP) / "m.xlsx"
    extract.write_master(rows, p)
    return p.read_bytes()


def make_si(cus, name="Acme AG", street="Platz 1", city="1234 Zug", country="Switzerland"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "overall information"
    for row in (["sold to", cus], [], ["consignee", None, "on invoice", "on customs documents"], ["name", None, "x", name],
                ["street and street number", None, "x", street], ["ZIP code and city", None, "x", city], ["country", None, "x", country], ["notify party"]):
        ws.append(row)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def make_plan(with_doc=True, lines=None):
    """Tiny SYNTHETIC packing plan, 1 carton per invoice. lines = (PO, price, qty, merchandise, document[, invoice]); Total Document = Merchandise + surcharge."""
    wb = openpyxl.Workbook()
    ws = wb.active
    head = ["INV.NO.", "PO Number", "Gps Customer Number", "COUNTRY", "DESCRIPTION", "HTS CODE1:", "Price Per Unit",
            "Ordered Quantity", "Total Merchandise Amount"] + (["Total Document Amount"] if with_doc else []) + ["CARTON NO.", "Customer Request Date (CRD)"]
    ws.append(head)
    lines = lines or [(4500000001, 15.85, 1, 15.85, 15.90), (4500000002, 20.46, 1, 20.46, 20.51), (4500000003, 17.37, 3, 52.11, 52.18)]
    prev, k = None, 0
    for po, price, q, merch, doc, *extra in lines:
        inv, desc = (extra + [None, None])[:2]
        desc = desc or "UNISEX SHORTS"
        if po == "CARTON":                                                  # end of a carton of the same invoice
            k += 1
            ws.append([None] * (len(head) - 2) + [k, None])
            continue
        inv = inv or "SC900002"
        if prev and inv != prev:
            k += 1
            ws.append([None] * (len(head) - 2) + [k, None])                # carton total row of the previous invoice
            k = 0
        prev = inv
        ws.append([inv, po, "999001", "UNITED KINGDOM", desc, 6104630000, price, q, merch] + ([doc] if with_doc else []) + [None, datetime.datetime(2026, 12, 17)])
    ws.append([None] * (len(head) - 2) + [k + 1, None])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


class SurchargeTests(unittest.TestCase):
    """SURCHARGE = Total Document Amount - Total Merchandise Amount: own master column; the Build option adds it to AMOUNT."""

    def master(self, with_doc=True, lines=None):
        from app_core import packing_uploads
        return packing_uploads.build_master_multi([("plan.xlsx", make_plan(with_doc, lines))])

    def prices(self, run):
        """[(PO, qty, price, amount)] of the first invoice, in printed order."""
        return [(l["po"], l["qty"], l["price"], l["amount"]) for g in run["result"]["invoices"][0]["groups"] for l in g["lines"]]

    def test_master_has_surcharge_column_and_amount_unchanged(self):
        m = self.master()
        self.assertEqual((m["amount"], m["surcharge"]), (88.42, 0.17))
        ws = openpyxl.load_workbook(io.BytesIO(m["master"])).active
        self.assertEqual(ws.cell(1, 15).value, "SURCHARGE")
        self.assertEqual([ws.cell(r, 10).value for r in (2, 3, 4)], [15.85, 20.46, 52.11])      # AMOUNT = merchandise
        self.assertEqual([ws.cell(r, 15).value for r in (2, 3, 4)], [0.17, None, None])               # TOTAL of the invoice, first PO line only
        self.assertTrue(runner.master_has_surcharge(m["master"]))
        self.assertTrue(any("0.17" in n and "Add surcharge" in n for n in m["notes"]))

    def test_plan_without_document_column(self):
        m = self.master(with_doc=False)
        self.assertEqual(m["surcharge"], 0.0)
        self.assertTrue(any("SURCHARGE column of the master is empty" in n for n in m["notes"]))
        self.assertEqual(m["amount"], 88.42)

    def test_build_off_and_on(self):
        fresh_db()
        m = self.master()["master"]
        off = runner.build_invoices(m, "MASTER_INVOICE.xlsx")
        self.assertEqual(off["result"]["totals"]["amount"], 88.42)
        self.assertFalse(off["result"]["surcharge"]["on"])
        self.assertEqual(off["result"]["validation"]["differences"], [])
        on = runner.build_invoices(m, "MASTER_INVOICE.xlsx", surcharge=True)
        r = on["result"]
        self.assertEqual(r["totals"]["amount"], 88.59)                                         # = sum of Total Document Amount
        self.assertEqual((r["surcharge"]["on"], r["surcharge"]["lines"], r["surcharge"]["amount"]), (True, 1, 0.17))                  # 1 PO line takes the total of 3
        self.assertEqual(r["validation"]["differences"], [])                                  # master total (with surcharge) = invoice total
        # the TOTAL surcharge (0.05 + 0.05 + 0.07 = 0.17) is in the unit price of the FIRST PO line only, the other lines keep their price
        self.assertEqual(self.prices(on), [("4500000001", 1, 16.02, 16.02), ("4500000002", 1, 20.46, 20.46), ("4500000003", 3, 17.37, 52.11)])
        self.assertEqual([w for i in r["invoices"] for w in i["warnings"]], [])
        again = runner.rebuild(on)
        self.assertEqual(again["result"]["totals"]["amount"], 88.59)                           # rebuild keeps the option

    def test_master_total_per_invoice_on_first_po_line(self):
        lines = [(4500000031, 15.85, 1, 15.85, 15.90), (4500000032, 20.46, 1, 20.46, 20.51), (4500000033, 10.00, 1, 10.00, 10.10, "SC900003"),
                 (4500000034, 12.00, 1, 12.00, 12.03, "SC900003")]
        m = self.master(lines=lines)
        ws = openpyxl.load_workbook(io.BytesIO(m["master"])).active
        data = [(ws.cell(r, 1).value, ws.cell(r, 15).value) for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value]      # spacer rows skipped
        self.assertEqual(data,
                         [("SC900002", 0.1), ("SC900002", None), ("SC900003", 0.13), ("SC900003", None)])
        self.assertEqual(m["surcharge"], 0.23)

    def test_all_cartons_of_an_invoice_total_on_the_very_first_po(self):
        fresh_db()
        lines = [(4500000041, 15.85, 1, 15.85, 15.90), (4500000042, 20.46, 1, 20.46, 20.51), ("CARTON", 0, 0, 0, 0),
                 (4500000043, 10.00, 1, 10.00, 10.20), (4500000044, 12.00, 1, 12.00, 12.03), ("CARTON", 0, 0, 0, 0),
                 (4500000045, 8.00, 1, 8.00, 8.04)]
        m = self.master(lines=lines)
        ws = openpyxl.load_workbook(io.BytesIO(m["master"])).active
        data = [(ws.cell(r, 1).value, ws.cell(r, 3).value, ws.cell(r, 15).value) for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value]
        self.assertEqual([d[0] for d in data], ["SC900002", "SC900002", "SC900002-1", "SC900002-1", "SC900002-2"])        # 3 cartons
        self.assertEqual([d[2] for d in data], [0.37, None, None, None, None])        # 0.05 + 0.05 + 0.20 + 0.03 + 0.04 = 0.37 on the very first PO only
        self.assertEqual(m["surcharge"], 0.37)
        run = runner.build_invoices(m["master"], "m.xlsx", surcharge=True)             # the 3 cartons merge into one invoice
        prices = [(l["po"], l["price"]) for i in run["result"]["invoices"] for g in i["groups"] for l in g["lines"]]
        self.assertEqual(len(run["result"]["invoices"]), 1)
        self.assertEqual(prices[0], ("4500000041", 16.22))                            # 15.85 + 0.37
        self.assertEqual(sorted(p for _, p in prices), [8.0, 10.0, 12.0, 16.22, 20.46])   # every other PO keeps its own price
        self.assertEqual(run["result"]["totals"]["amount"], 66.31 + 0.37)
        self.assertEqual(run["result"]["validation"]["differences"], [])

    MIXED = [(4500000051, 15.85, 1, 15.85, 15.90, "SC900002", "WOMEN'S JACKET 100%POLYESTER(100%RECYCLED) WOVEN"),
             (4500000052, 20.46, 1, 20.46, 20.51, "SC900002", "WOMEN'S PULLOVER 100%POLYESTER(71%RECYCLED) KNITTED"),
             (4500000053, 10.00, 1, 10.00, 10.10, "SC900002", "WOMEN'S JACKET 100%POLYESTER(100%RECYCLED) WOVEN"),
             (4500000054, 12.00, 1, 12.00, 12.03, "SC900002", "WOMEN'S TOP 100%POLYESTER(100%RECYCLED) KNITTED")]

    def test_mixed_carton_stays_one_invoice_and_is_reported(self):
        from app_core import packing_uploads
        m = self.master(lines=self.MIXED)
        ws = openpyxl.load_workbook(io.BytesIO(m["master"])).active
        self.assertEqual({ws.cell(r, 1).value for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value}, {"SC900002"})       # ONE carton = ONE invoice
        self.assertEqual([(x["inv"], x["chosen"], [l["fabric"] for l in x["lines"]]) for x in m["mixed"]],
                         [("SC900002", None, ["WOVEN", "KNITTED", "WOVEN", "KNITTED"])])
        self.assertEqual(packing_uploads.FABRICS, ("WOVEN", "KNITTED"))
        run = runner.build_invoices(m["master"], "m.xlsx")                              # a master that was not fixed is warned about
        self.assertTrue(any(i["code"] == "mixed_fabric_SC900002" for i in run["result"]["validation"]["issues"]))

    def test_fabric_choice_changes_the_description_of_the_whole_invoice(self):
        from app_core import packing_uploads
        from invoicing import engine
        fresh_db()
        for choice in ("WOVEN", "KNITTED"):
            m = packing_uploads.build_master_multi([("plan.xlsx", make_plan(lines=self.MIXED))], fabric={"SC900002": choice})
            ws = openpyxl.load_workbook(io.BytesIO(m["master"])).active
            descs = [ws.cell(r, 8).value for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value]
            self.assertEqual({engine.fabric_type(d) for d in descs}, {choice})
            self.assertEqual(m["mixed"][0]["chosen"], choice)
            self.assertTrue(any("was changed to " + choice in n for n in m["notes"]))
            run = runner.build_invoices(m["master"], "m.xlsx")
            self.assertEqual(len(run["result"]["invoices"]), 1)
            self.assertFalse(any(i["code"].startswith("mixed_fabric") for i in run["result"]["validation"]["issues"]))
        self.assertEqual(ws.cell(2, 9).value, 6104630000)                                  # the HTS code is not changed

    def test_switch_fabric(self):
        from app_core.packing_uploads import switch_fabric
        self.assertEqual(switch_fabric("WOMEN'S PULLOVER 100%POLYESTER(71%RECYCLED) KNITTED", "WOVEN"), "WOMEN'S PULLOVER 100%POLYESTER(71%RECYCLED) WOVEN")
        self.assertEqual(switch_fabric("WOMEN'S JACKET 87%POLYAMIDE/13%ELASTANE (KNITTED)", "WOVEN"), "WOMEN'S JACKET 87%POLYAMIDE/13%ELASTANE (WOVEN)")
        self.assertEqual(switch_fabric("UNISEX JACKET 100%POLYESTER(100%RECYCLED)MWOVEN", "KNITTED"), "UNISEX JACKET 100%POLYESTER(100%RECYCLED)KNITTED")
        self.assertEqual(switch_fabric("UNISEX TIGHTS KNITTED", "KNITTED"), "UNISEX TIGHTS KNITTED")

    def test_samples_marker_is_removed_from_the_description(self):
        from invoicing import engine, extract as ex
        for raw in ("\u2018Samples\u2019  WOMEN'S T-SHIRT 100%POLYESTER(100%RECYCLED) KNITTED", "'Samples' WOMEN'S T-SHIRT 100%POLYESTER(100%RECYCLED) KNITTED",
                    "\u201cSAMPLE\u201d WOMEN'S T-SHIRT 100%POLYESTER(100%RECYCLED) KNITTED", "Samples WOMEN'S T-SHIRT 100%POLYESTER(100%RECYCLED) KNITTED"):
            self.assertEqual(ex.strip_sample(raw), "WOMEN'S T-SHIRT 100%POLYESTER(100%RECYCLED) KNITTED")
            self.assertEqual(engine.clean_desc(raw), "WOMEN'S T-SHIRT 100%POLYESTER(100%RECYCLED) KNITTED")
        self.assertEqual(ex.strip_sample("MEN'S JACKET WOVEN"), "MEN'S JACKET WOVEN")             # nothing to remove
        self.assertEqual(ex.strip_sample("UNISEX RESAMPLES KIT"), "UNISEX RESAMPLES KIT")          # only the marker, not words that contain it
        m = self.master(lines=[(4500000071, 15.85, 1, 15.85, 15.90, "SC900002", "\u2018Samples\u2019  WOMEN'S JACKET 100%POLYESTER(100%RECYCLED) WOVEN")])
        ws = openpyxl.load_workbook(io.BytesIO(m["master"])).active
        self.assertEqual(ws.cell(2, 8).value, "WOMEN'S JACKET 100%POLYESTER(100%RECYCLED) WOVEN")
        self.assertTrue(any("'Samples' was removed from the description of 1 line" in n for n in m["notes"]))

    def test_one_fabric_carton_has_no_question(self):
        W = "WOMEN'S JACKET 100%POLYESTER(100%RECYCLED) WOVEN"
        m = self.master(lines=[(4500000061, 15.85, 1, 15.85, 15.90, "SC900002", W), (4500000062, 20.46, 1, 20.46, 20.51, "SC900002", W)])
        self.assertEqual(m["mixed"], [])

    def test_each_invoice_gets_its_total_on_its_first_po_only(self):
        fresh_db()
        lines = [(4500000031, 15.85, 1, 15.85, 15.90), (4500000032, 20.46, 1, 20.46, 20.51), (4500000033, 10.00, 1, 10.00, 10.10, "SC900003"),
                 (4500000034, 12.00, 1, 12.00, 12.03, "SC900003")]
        run = runner.build_invoices(self.master(lines=lines)["master"], "m.xlsx", surcharge=True)
        inv = {i["no"]: [(l["po"], l["price"]) for g in i["groups"] for l in g["lines"]] for i in run["result"]["invoices"]}
        self.assertEqual(inv, {"SC900002": [("4500000031", 15.95), ("4500000032", 20.46)], "SC900003": [("4500000033", 10.13), ("4500000034", 12.0)]})
        self.assertEqual(run["result"]["totals"]["amount"], 58.31 + 0.23)
        self.assertEqual(run["result"]["validation"]["differences"], [])
        self.assertEqual([w for i in run["result"]["invoices"] for w in i["warnings"]], [])

    def test_first_line_with_more_than_one_piece(self):
        fresh_db()
        lines = [(4500000011, 17.37, 3, 52.11, 52.18), (4500000012, 20.46, 1, 20.46, 20.51), (4500000013, 15.85, 1, 15.85, 15.90)]
        run = runner.build_invoices(self.master(lines=lines)["master"], "m.xlsx", surcharge=True)
        self.assertEqual(run["result"]["totals"]["amount"], 88.59)
        # first line has 3 pcs: the first 1-piece line takes the whole surcharge, and a note says so
        self.assertEqual(self.prices(run), [("4500000011", 3, 17.37, 52.11), ("4500000012", 1, 20.63, 20.63), ("4500000013", 1, 15.85, 15.85)])
        self.assertTrue(any("because the first PO line 4500000011 has 3 pcs" in w for i in run["result"]["invoices"] for w in i["warnings"]))

    def test_no_single_piece_line_splits_the_first_line(self):
        fresh_db()
        lines = [(4500000021, 17.37, 3, 52.11, 52.18), (4500000022, 10.00, 2, 20.00, 20.04)]
        run = runner.build_invoices(self.master(lines=lines)["master"], "m.xlsx", surcharge=True)
        self.assertEqual(run["result"]["totals"]["amount"], 72.22)
        self.assertEqual(self.prices(run), [("4500000021", 2, 17.37, 34.74), ("", 1, 17.48, 17.48), ("4500000022", 2, 10.0, 20.0)])
        self.assertTrue(any("split off the first PO line" in w for i in run["result"]["invoices"] for w in i["warnings"]))

    def test_option_ignored_when_master_has_no_surcharge_column(self):
        fresh_db()
        wb = openpyxl.load_workbook(io.BytesIO(self.master()["master"]))
        wb.active.delete_cols(15)                                                   # an older master: 14 columns, no SURCHARGE
        b = io.BytesIO()
        wb.save(b)
        self.assertFalse(runner.master_has_surcharge(b.getvalue()))
        run = runner.build_invoices(b.getvalue(), "old.xlsx", surcharge=True)
        self.assertFalse(run["result"]["surcharge"]["on"])
        self.assertEqual(run["result"]["totals"]["amount"], 88.42)


class StoreTests(unittest.TestCase):
    def setUp(self):
        fresh_db()

    def test_manual_rules(self):
        with self.assertRaises(ValueError):
            store.save_consignee("", "n", "addr")            # customer number required
        with self.assertRaises(ValueError):
            store.save_consignee("35", "n", "")              # address required
        store.save_consignee("35", "Acme", "1 Road")
        with self.assertRaises(ValueError):
            store.save_consignee("000035", "x", "y")         # 000035 = 35
        self.assertIn("35", store.consignee_table())

    def test_si_added_unchanged_replaced(self):
        item = store.read_si_bytes("SI-400447.xlsx", make_si("400447"))
        self.assertEqual(store.save_si_consignee(item)[0], "added")
        self.assertEqual(store.save_si_consignee(item)[0], "unchanged")
        self.assertEqual(store.save_si_consignee(dict(item, name="NEW"))[0], "replaced")
        self.assertEqual(len(store.consignees()), 1)
        self.assertEqual(store.consignees()[0]["country"], "SWITZERLAND")

    def test_si_without_customer_number_is_refused(self):
        with self.assertRaises(shipmarks.MarksError):
            store.save_si_consignee(dict(country="X", name="n", address="a", customer_no=""))

    def test_marks_replace_and_conflicts(self):
        store.save_mark("859015", "ACME\nBERLIN")
        store.save_mark("0859015", "ACME2")                   # same number: replaced, not duplicated
        self.assertEqual(len(store.marks()), 1)
        self.assertEqual(store.marks_table()["859015"], "ACME2")
        with self.assertRaises(ValueError):
            store.save_mark("", "x")

    def test_backup_roundtrip(self):
        store.save_consignee("35", "Acme", "1 Road")
        store.save_mark("35", "MARKS")
        data = json.loads(json.dumps(store.export_data()))
        store.import_data(data, replace=True)
        self.assertEqual((len(store.consignees()), len(store.marks())), (1, 1))
        store.import_data(data)                               # merge: no duplicates
        self.assertEqual((len(store.consignees()), len(store.marks())), (1, 1))
        with self.assertRaises(ValueError):
            store.import_data({"nope": 1})

    def test_import_django_db(self):
        p = Path(_TMP) / "old.sqlite3"
        p.unlink(missing_ok=True)
        c = sqlite3.connect(p)
        c.executescript("CREATE TABLE dashboard_consignee(id INTEGER PRIMARY KEY, country TEXT, customer_no TEXT, name TEXT, address TEXT, marks TEXT);"
                        "CREATE TABLE dashboard_shippingmark(id INTEGER PRIMARY KEY, customer_no TEXT, marks TEXT, note TEXT, source TEXT, updated TEXT);"
                        "INSERT INTO dashboard_consignee VALUES(1,'DENMARK','400447','N','A','');"
                        "INSERT INTO dashboard_shippingmark VALUES(1,'859015','M','','f.xls','2026-10-15');")
        c.commit()
        c.close()
        self.assertEqual(store.import_django_db(p), dict(consignees=1, shippingmarks=1))
        with self.assertRaises(ValueError):
            c = sqlite3.connect(Path(_TMP) / "other.sqlite3")
            c.execute("CREATE TABLE x(a)")
            c.commit()
            c.close()
            store.import_django_db(Path(_TMP) / "other.sqlite3")


class UploadTests(unittest.TestCase):
    def setUp(self):
        fresh_db()

    def test_zip_and_plain_and_bad_files(self):
        z = io.BytesIO()
        with zipfile.ZipFile(z, "w") as zf:
            zf.writestr("a/SI-111111.xlsx", make_si("111111"))
            zf.writestr("__MACOSX/._SI-111111.xlsx", b"x")
            zf.writestr("readme.txt", b"hi")
        res = uploads.save_si_uploads([("pack.zip", z.getvalue()), ("SI-222222.xlsx", make_si("222222")),
                                       ("notes.pdf", b"x"), ("bad.xlsx", b"not excel"), ("empty.zip", b"nope")])
        self.assertEqual((res["added"], res["failed"], res["total"]), (2, 3, 5))
        self.assertEqual(len(store.consignees()), 2)


class PipelineTests(unittest.TestCase):
    def setUp(self):
        fresh_db()

    def test_build_missing_then_fixable_then_rebuild(self):
        run = runner.build_invoices(make_master(country="GERMANY", cus="999001"), "m.xlsx")
        r = run["result"]
        self.assertEqual(r["totals"]["invoices"], 1)
        self.assertTrue(run["report_pdf"].startswith(b"%PDF"))
        self.assertIn(r["files"]["zip"], run["files"])
        self.assertEqual([m["customer_no"] for m in runner.missing_consignees(r)], ["999001"])
        self.assertEqual(runner.fixable(r), [])
        store.save_consignee("999001", "Test Co", "1 Street\nBerlin")
        store.save_mark("999001", "TEST MARKS")
        self.assertEqual(runner.fixable(r), ["SC900001"])
        run2 = runner.rebuild(run)
        self.assertTrue(run2["result"]["invoices"][0]["consignee_ok"])
        self.assertEqual(runner.missing_consignees(run2["result"]), [])

    def test_invalid_master_lists_problems_and_builds_nothing(self):
        wb = openpyxl.Workbook()
        wb.active.append(["INV NO", "PO NO"])                 # required columns missing
        b = io.BytesIO()
        wb.save(b)
        with self.assertRaises(runner.InvalidMaster) as cm:
            runner.build_invoices(b.getvalue(), "bad.xlsx")
        self.assertTrue(cm.exception.problems)

    def test_not_an_excel_file(self):
        with self.assertRaises(runner.InvalidMaster):
            runner.build_invoices(b"a,b,c\n1,2,3\n", "renamed.xlsx")

    def test_size_limit(self):
        with self.assertRaises(ValueError):
            runner.build_invoices(b"x" * (runner.MAX_BYTES + 1), "huge.xlsx")


class FastMergeTests(unittest.TestCase):
    """engine._merge / _unmerge / _copy_sheet only skip work: the sheet must be the same as with the openpyxl methods
    (this also catches an openpyxl upgrade that changes the internals they rely on)."""

    @staticmethod
    def _state(ws):
        cells = []
        for (r, c), x in sorted(ws._cells.items()):
            b = x.border
            cells.append((r, c, type(x).__name__, x.value, b.left.style, b.right.style, b.top.style, b.bottom.style, x.protection.locked))
        return cells, sorted(str(m) for m in ws.merged_cells.ranges)

    def test_same_sheet_as_openpyxl(self):
        from invoicing import engine
        slow, fast = (openpyxl.load_workbook(engine_template()) for _ in range(2))
        s_ws = slow.copy_worksheet(slow.active)
        f_ws = engine._copy_sheet(fast, fast.active)
        self.assertEqual(self._state(s_ws), self._state(f_ws))
        for ws, fast_mode in ((s_ws, False), (f_ws, True)):
            old = [m for m in ws.merged_cells.ranges if m.min_row >= 25]
            if fast_mode:
                engine._unmerge(ws, old)
                engine._merge(ws, 30, 30, 3, 18)
                engine._merge(ws, 31, 33, 3, 10)
            else:
                for m in old:
                    ws.unmerge_cells(str(m))
                ws.merge_cells(start_row=30, end_row=30, start_column=3, end_column=18)
                ws.merge_cells(start_row=31, end_row=33, start_column=3, end_column=10)
        self.assertEqual(self._state(s_ws), self._state(f_ws))


def engine_template():
    from app_core.runner import TEMPLATE_XLSX
    return TEMPLATE_XLSX


if __name__ == "__main__":
    unittest.main()
