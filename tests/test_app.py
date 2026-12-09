"""Uji aplikasi (Flask test client, data sementara). Jalankan: python -m unittest discover -s tests"""
import hashlib
import importlib
import io
import os
import re
import shutil
import sys
import tempfile
import unittest
import zipfile

import openpyxl
from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SAMPLE = os.path.join(ROOT, "sample", "contoh_pajak.xlsx")
sys.path.insert(0, ROOT)


def png_bytes(color=(200, 60, 60), size=(640, 900)):
    buf = io.BytesIO()
    Image.new("RGB", size, color).save(buf, "PNG")
    return buf.getvalue()


class AppCase(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        os.environ["PAJAK_DATA_DIR"] = self.tmp
        os.environ["PAJAK_NO_BROWSER"] = "1"
        for m in ("app",):
            sys.modules.pop(m, None)
        self.app = importlib.import_module("app")
        self.c = self.app.app.test_client()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    # helpers
    def upload(self, path=SAMPLE):
        with open(path, "rb") as fh:
            return self.c.post("/api/upload", data={"file": (fh, "x.xlsx")}, content_type="multipart/form-data").get_json()

    def state(self):
        return self.c.get("/api/state").get_json()

    def add(self, **kw):
        body = {"kind": "expense", "date": "2026-11-05", "category": "Transport", "name": "Grab", "amount": 45000, **kw}
        r = self.c.post("/api/tx", json=body)
        self.assertEqual(r.status_code, 200, r.get_json())
        return r.get_json()["id"]

    def proof(self, tid, name="struk.png", data=None):
        return self.c.post(f"/api/tx/{tid}/proofs", data={"files": (io.BytesIO(data or png_bytes()), name)},
                           content_type="multipart/form-data")


class Entries(AppCase):
    def test_manual_entry_in_rupiah_and_calc(self):
        r = self.upload(); self.assertEqual(r["added"], 69)
        before = self.state()["summary"]
        tid = self.add(amount=45_000)   # Rp45.000, bukan 45.000 ribu
        e = next(x for x in self.state()["expenses"] if x["id"] == tid)
        self.assertEqual(e["amount"], 45_000); self.assertTrue(e["manual"])
        self.assertEqual(self.state()["summary"]["deductible"], before["deductible"] + 45_000)

    def test_default_income_type_is_taxable(self):
        self.assertEqual(next(iter(self.state()["income_types"])), "taxable")   # urutan JSON dipertahankan
        tid = self.add(kind="income", category="Klien", name="", amount=70_000_000)
        i = next(x for x in self.state()["incomes"] if x["id"] == tid)
        self.assertEqual((i["type"], i["status"]), ("taxable", "partial"))      # Rp70 jt > PTKP 54 jt -> sebagian kena pajak

    def test_validation(self):
        self.assertEqual(self.c.post("/api/tx", json={"kind": "expense", "date": "bukan", "category": "A", "amount": 5}).status_code, 400)
        self.assertEqual(self.c.post("/api/tx", json={"kind": "expense", "date": "2026-01-01", "category": "", "amount": 5}).status_code, 400)
        self.assertEqual(self.c.post("/api/tx", json={"kind": "expense", "date": "2026-01-01", "category": "A", "amount": -5}).status_code, 400)
        self.assertEqual(self.c.post("/api/tx", json={"kind": "x", "date": "2026-01-01", "category": "A", "amount": 5}).status_code, 400)

    def test_edit_and_delete_manual_only(self):
        self.upload()
        tid = self.add()
        self.proof(tid)
        self.assertEqual(self.c.put(f"/api/tx/{tid}", json={"amount": 60_000, "name": "Gojek"}).status_code, 200)
        e = next(x for x in self.state()["expenses"] if x["id"] == tid)
        self.assertEqual((e["amount"], e["name"]), (60_000, "Gojek"))
        excel_id = next(x["id"] for x in self.state()["expenses"] if not x["manual"])
        self.assertEqual(self.c.put(f"/api/tx/{excel_id}", json={"amount": 1}).status_code, 200)   # kini boleh disunting (disimpan sebagai suntingan)
        self.assertEqual(self.c.delete(f"/api/tx/{excel_id}").status_code, 400)
        self.assertEqual(self.c.delete(f"/api/tx/{tid}").status_code, 200)
        self.assertFalse(os.path.exists(os.path.join(self.tmp, "proofs", tid)))
        self.assertNotIn(tid, [x["id"] for x in self.state()["expenses"]])

    def test_proof_type_and_size_rules(self):
        tid = self.add()
        self.assertEqual(self.proof(tid, "a.html", b"<script>").status_code, 400)
        self.assertEqual(self.proof(tid).status_code, 200)
        p = self.state()["expenses"][0]["proofs"][0]
        r = self.c.get(f"/api/proofs/{p['id']}"); self.assertEqual((r.status_code, r.mimetype), (200, "image/png"))


class EditExcelRows(AppCase):
    def test_edit_excel_row_survives_reupload_and_reset(self):
        self.upload()
        t = next(x for x in self.state()["expenses"] if x["name"].startswith("Kuota") and x["date"] == "2026-03-10")
        self.assertEqual(t["amount"], 222_000)
        r = self.c.put(f"/api/tx/{t['id']}", json={"date": t["date"], "amount": 222_300, "category": t["orig_category"], "name": t["name"]})
        self.assertEqual(r.status_code, 200, r.get_json())
        up = self.upload()
        self.assertEqual((up["added"], up["removed"], up["changed"]), (0, 0, 0))
        e = next(x for x in self.state()["expenses"] if x["id"] == t["id"])
        self.assertEqual((e["amount"], e["edited"], e["orig"]["amount"]), (222_300, ["amount"], 222_000))
        self.c.post(f"/api/tx/{t['id']}/reset-edit")
        e = next(x for x in self.state()["expenses"] if x["id"] == t["id"])
        self.assertEqual((e["amount"], e["edited"]), (222_000, []))

    def test_edit_to_same_value_is_not_an_edit(self):
        self.upload()
        t = self.state()["incomes"][0]
        self.c.put(f"/api/tx/{t['id']}", json={"date": t["date"], "amount": t["amount"], "category": "Blood Money"})
        self.assertEqual(next(x for x in self.state()["incomes"] if x["id"] == t["id"])["edited"], [])

    def test_alias_shows_new_name_without_changing_data(self):
        self.upload()
        cats = {x["category"] for x in self.state()["incomes"]}
        self.assertEqual(cats, {"Freelance ME"})
        d = self.app.sqlite3.connect(os.path.join(self.tmp, "pajak.db"))
        self.assertTrue(d.execute("SELECT 1 FROM transactions WHERE category='Blood Money'").fetchone())
        self.c.post("/api/settings", json={"label_aliases": ""})
        self.assertEqual({x["category"] for x in self.state()["incomes"]}, {"Blood Money"})


class DuplicateGuard(AppCase):
    def test_excel_rows_identical_to_manual_entries_are_skipped(self):
        self.upload()
        st = self.state()
        e = next(x for x in st["expenses"] if x["name"] == "Claude Pro 1 mo")
        # hapus baris Excel dari DB, ganti jadi entri manual identik (seperti hasil impor dari PDF)
        d = self.app.sqlite3.connect(os.path.join(self.tmp, "pajak.db"))
        d.execute("DELETE FROM transactions WHERE id=?", (e["id"],)); d.commit()
        self.add(date=e["date"], category=e["orig_category"], name=e["name"], amount=e["amount"])
        r = self.upload()
        self.assertEqual((r["added"], r["skipped_duplicates"]), (0, 1))
        self.assertEqual(sum(1 for x in self.state()["expenses"] if x["name"] == "Claude Pro 1 mo"), 1)


class ExcelMerge(AppCase):
    def modified_excel(self, mutate):
        wb = openpyxl.load_workbook(SAMPLE)
        mutate(wb)
        path = os.path.join(self.tmp, "mod.xlsx"); wb.save(path)
        return path

    def test_reupload_keeps_manual_proofs_and_overrides(self):
        self.upload()
        manual = self.add()
        excel_exp = next(x["id"] for x in self.state()["expenses"] if x["name"] == "Claude Pro 1 mo")
        self.proof(excel_exp)
        self.c.post(f"/api/tx/{excel_exp}/override", json={"pct": 50, "treatment": "direct", "note": "campur"})
        r = self.upload()
        self.assertEqual((r["added"], r["removed"], r["changed"]), (0, 0, 0))
        st = self.state()
        self.assertIn(manual, [x["id"] for x in st["expenses"]])
        e = next(x for x in st["expenses"] if x["id"] == excel_exp)
        self.assertEqual((len(e["proofs"]), e["pct"], e["note"]), (1, 50, "campur"))

    def test_amount_edit_in_excel_keeps_proof(self):
        self.upload()
        iid = next(x["id"] for x in self.state()["incomes"] if x["date"] == "2026-11-18")
        self.proof(iid)
        def mut(wb):
            ws = wb["Freelance ME"]
            for row in ws.iter_rows(min_row=2):
                if row[0].value == "2026 11 18":
                    row[2].value = 40000
        r = self.upload(self.modified_excel(mut))
        self.assertEqual((r["changed"], r["added"], r["removed"]), (1, 0, 0))
        i = next(x for x in self.state()["incomes"] if x["id"] == iid)
        self.assertEqual((i["amount"], len(i["proofs"])), (40_000_000, 1))

    def test_new_and_removed_rows(self):
        self.upload()
        gone_id = next(x["id"] for x in self.state()["expenses"] if x["name"] == "Claude Pro 1 mo")
        self.proof(gone_id)
        def mut(wb):
            ws = wb["Sheet2"]
            for row in ws.iter_rows(min_row=2):
                if row[2].value == "Claude Pro 1 mo":
                    ws.delete_rows(row[0].row); break
            ws.append(["2026 12 03", "Transport", "Baru", 7])
        r = self.upload(self.modified_excel(mut))
        self.assertEqual((r["added"], r["removed"], r["removed_with_proofs"]), (1, 1, 1))
        self.assertNotIn(gone_id, [x["id"] for x in self.state()["expenses"]])
        self.assertEqual(self.c.get("/api/proofs/1").status_code, 200)   # bukti tetap tersimpan
        self.upload()                                                    # baris kembali -> bukti kembali
        e = next(x for x in self.state()["expenses"] if x["id"] == gone_id)
        self.assertEqual(len(e["proofs"]), 1)

    def test_legacy_id_migration(self):
        parsed = importlib.import_module("tax").parse_workbook(SAMPLE)
        r0 = next(r for r in parsed["rows"] if r["kind"] == "income")
        legacy = hashlib.sha1(f"{r0['kind']}|{r0['date']}|{r0['category']}|{r0['name']}|{r0['amount']}|{r0['legacy_occ']}".encode()).hexdigest()[:12]
        d = self.app.sqlite3.connect(self.app.DB_PATH); d.executescript(self.app.SCHEMA)
        d.execute("INSERT INTO transactions VALUES (?,?,?,?,?,?,?,1,'old')", (legacy, "income", r0["date"], r0["category"], "", r0["amount"], 0))
        d.execute("INSERT INTO proofs (tx_id, filename, stored, size, uploaded_at) VALUES (?, 'a.png', 'a.png', 1, 'x')", (legacy,))
        d.commit(); d.close()
        os.makedirs(os.path.join(self.tmp, "proofs", legacy)); open(os.path.join(self.tmp, "proofs", legacy, "a.png"), "wb").write(png_bytes())
        self.upload()
        inc = next(x for x in self.state()["incomes"] if x["date"] == r0["date"])
        self.assertNotEqual(inc["id"], legacy); self.assertEqual(len(inc["proofs"]), 1)
        self.assertEqual(self.c.get(f"/api/proofs/{inc['proofs'][0]['id']}").status_code, 200)


class Projects(AppCase):
    def test_save_modify_open_roundtrip(self):
        self.upload(); tid = self.add(); self.proof(tid)
        snap = self.c.get("/api/project/save").data
        self.assertTrue(zipfile.ZipFile(io.BytesIO(snap)).namelist()[0] == "manifest.json")
        self.c.delete(f"/api/tx/{tid}")
        self.c.post("/api/settings", json={"tax_year": 2025})
        r = self.c.post("/api/project/open", data={"file": (io.BytesIO(snap), "p.pajakproj")}, content_type="multipart/form-data")
        self.assertEqual(r.status_code, 200, r.get_json())
        st = self.state()
        self.assertEqual(st["settings"]["tax_year"], 2026)
        e = next(x for x in st["expenses"] if x["id"] == tid)
        self.assertEqual(len(e["proofs"]), 1)
        self.assertEqual(self.c.get(f"/api/proofs/{e['proofs'][0]['id']}").status_code, 200)
        self.assertTrue(self.c.get("/api/project/info").get_json()["backups"])   # cadangan otomatis dibuat

    def test_malicious_bundles_rejected(self):
        self.upload()
        def post(zbytes):
            return self.c.post("/api/project/open", data={"file": (io.BytesIO(zbytes), "p.pajakproj")}, content_type="multipart/form-data")
        snap = self.c.get("/api/project/save").data
        for evil in ("../../evil.txt", "proofs/../../evil.txt", "/abs.txt", "proofs/a/b/c.png"):
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w") as z:
                for n in zipfile.ZipFile(io.BytesIO(snap)).namelist():
                    z.writestr(n, zipfile.ZipFile(io.BytesIO(snap)).read(n))
                z.writestr(evil, "x")
            r = post(buf.getvalue()); self.assertEqual(r.status_code, 400, evil)
        self.assertEqual(post(b"bukan zip").status_code, 400)
        self.assertEqual(self.state()["summary"]["income_count"], 11)           # data tetap utuh
        self.assertFalse(os.path.exists(os.path.join(self.tmp, "..", "evil.txt")))


class Pdf(AppCase):
    def pages(self, pdf):
        return len(re.findall(rb"/Type\s*/Page\b", pdf))

    def test_report_pages_and_layout(self):
        self.upload()
        st = self.state()
        ids = [e["id"] for e in st["expenses"] if e["status"] in ("deductible", "partial", "asset")][:3]
        for i, tid in enumerate(ids):
            self.proof(tid, f"b{i}.png", png_bytes((50 * i, 90, 200)))
        self.proof(ids[0], "b0b.png"); self.proof(ids[0], "b0c.png"); self.proof(ids[0], "b0d.png")   # 4 bukti -> 2 halaman
        r = self.c.get("/api/report.pdf?scope=expense&missing=0")
        self.assertEqual((r.status_code, r.mimetype), (200, "application/pdf"), r.data[:200])
        self.assertTrue(r.data.startswith(b"%PDF"))
        n = self.pages(r.data)
        self.assertGreaterEqual(n, 3 + 4)    # >=3 halaman laporan + 4 halaman lampiran
        mb = self.c.get("/api/report.pdf?scope=expense&missing=1")
        self.assertGreater(self.pages(mb.data), n)
        self.assertTrue(os.listdir(os.path.join(self.tmp, "reports")))

    def test_report_without_data(self):
        self.assertEqual(self.c.get("/api/report.pdf").status_code, 400)

    def test_bad_image_does_not_break_report(self):
        self.upload()
        tid = next(e["id"] for e in self.state()["expenses"] if e["status"] == "deductible")
        self.proof(tid, "rusak.png", b"bukan gambar")
        self.assertEqual(self.c.get("/api/report.pdf").status_code, 200)


if __name__ == "__main__":
    unittest.main()
