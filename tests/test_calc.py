"""Uji perhitungan pajak. Jalankan: python -m unittest discover -s tests"""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import tax  # noqa: E402

SAMPLE = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "sample", "contoh_pajak.xlsx")
RULES = {k: {"pct": v[0], "reason": v[1]} for k, v in tax.DEFAULT_RULES.items()}


def inc(i, date, amt):
    return {"id": f"i{i}", "kind": "income", "date": date, "category": "Klien", "name": "", "amount": amt, "seq": i}


def exp(i, date, cat, amt, name="x"):
    return {"id": f"e{i}", "kind": "expense", "date": date, "category": cat, "name": name, "amount": amt, "seq": 100 + i}


class Progressive(unittest.TestCase):
    def test_brackets(self):
        self.assertEqual(tax.progressive_tax(0), 0)
        self.assertEqual(tax.progressive_tax(6_000_000), 300_000)
        self.assertEqual(tax.progressive_tax(60_000_000), 3_000_000)
        self.assertEqual(tax.progressive_tax(64_000_000), 3_600_000)       # contoh percakapan
        self.assertEqual(tax.progressive_tax(250_000_000), 3_000_000 + 28_500_000)
        self.assertEqual(tax.progressive_tax(300_000_000), 31_500_000 + 12_500_000)

    def test_pkp_floor_to_thousand(self):
        self.assertEqual(tax.progressive_tax(6_000_999), 300_000)


class Compute(unittest.TestCase):
    S = {"unit": 1, "tax_year": 2026, "ptkp_status": "TK/0"}

    def run_calc(self, txs, **s):
        return tax.compute(txs, {}, RULES, {**self.S, **s}, {})

    def test_under_ptkp_is_zero(self):
        r = self.run_calc([inc(1, "2026-03-01", 40_000_000)])
        self.assertEqual(r["summary"]["tax"], 0)
        self.assertEqual(r["incomes"][0]["status"], "untaxed")

    def test_conversation_examples(self):
        self.assertEqual(self.run_calc([inc(1, "2026-03-01", 60_000_000)])["summary"]["tax"], 300_000)
        self.assertEqual(self.run_calc([inc(1, "2026-03-01", 76_000_000)])["summary"]["tax"], 1_100_000)
        # Rp120 juta, biaya Rp2 juta -> PKP 64 juta -> Rp3,6 juta
        r = self.run_calc([inc(1, "2026-03-01", 120_000_000), exp(1, "2026-03-02", "Job app", 2_000_000)])
        self.assertEqual(r["summary"]["pkp"], 64_000_000)
        self.assertEqual(r["summary"]["tax"], 3_600_000)

    def test_row_taxes_sum_to_annual(self):
        txs = [inc(i, f"2026-0{i}-10", 30_000_000) for i in range(1, 6)] + [exp(1, "2026-02-01", "Job app", 1_234_567)]
        r = self.run_calc(txs)
        self.assertEqual(sum(i["tax"] for i in r["incomes"]), r["summary"]["tax"])
        for i in r["incomes"]:
            self.assertEqual(i["untaxed_ptkp"] + i["untaxed_cost"] + i["taxable"], i["amount"])
        self.assertTrue(all(i["tax"] >= 0 for i in r["incomes"]))

    def test_out_of_year_and_nonobject(self):
        txs = [inc(1, "2025-12-31", 99_000_000), inc(2, "2026-06-01", 80_000_000), exp(1, "2027-01-10", "Comms", 5_000_000)]
        r = tax.compute(txs, {"i2": {"income_type": "gift_family"}}, RULES, self.S, {})
        self.assertEqual(r["summary"]["gross"], 0)
        self.assertEqual(r["summary"]["nonobject"], 80_000_000)
        self.assertEqual(r["incomes"][0]["status"], "outofyear")
        self.assertEqual(r["expenses"][0]["status"], "outofyear")

    def test_partial_category_and_asset(self):
        r = self.run_calc([inc(1, "2026-01-05", 200_000_000), exp(1, "2026-02-01", "Comms", 1_000_000),
                           exp(2, "2026-09-25", "Work xpense", 3_809_000)])
        comms, asset = r["expenses"]
        self.assertEqual(comms["deductible"], 500_000)             # 50%
        self.assertEqual(asset["status"], "asset")                  # >= Rp2 juta -> disusutkan
        self.assertEqual(asset["deductible"], round(3_809_000 / 4 * 4 / 12))  # Sep-Des = 4 bulan
        self.assertTrue(comms["needs_proof"])

    def test_charity_not_deductible_and_proof_flag(self):
        r = tax.compute([inc(1, "2026-01-05", 100_000_000), exp(1, "2026-02-01", "Charity", 50_000)], {}, RULES, self.S,
                        {"e1": [{"id": 1}]})
        self.assertEqual(r["expenses"][0]["status"], "no")
        self.assertEqual(r["summary"]["deductible"], 0)

    def test_ptkp_status(self):
        r = self.run_calc([inc(1, "2026-03-01", 70_000_000)], ptkp_status="K/0")
        self.assertEqual(r["summary"]["pkp"], 11_500_000)


class SampleFile(unittest.TestCase):
    def test_parse_and_compute_sample(self):
        p = tax.parse_workbook(SAMPLE)
        kinds = {s["kind"]: s["rows"] for s in p["sheets"]}
        self.assertEqual(kinds, {"income": 11, "expense": 58})
        txs = [{**r, "id": f"{r['kind']}{i}", "seq": i} for i, r in enumerate(p["rows"])]
        r = tax.compute(txs, {}, RULES, {"tax_year": 2026, "unit": 1000}, {})
        s = r["summary"]
        self.assertEqual(s["gross"], 111_647_000)
        # hitung mandiri biaya yang dapat dikurangkan
        import openpyxl
        ws = openpyxl.load_workbook(SAMPLE, data_only=True)["Sheet2"]
        exp_d = 0.0
        for row in ws.iter_rows(min_row=2, values_only=True):
            d, cat, _, amt = row[:4]
            ds = d.strftime("%Y-%m-%d") if hasattr(d, "strftime") else d.replace(" ", "-")
            if not ds.startswith("2026") or not amt:
                continue
            a = amt * 1000
            if cat == "Charity":
                continue
            pct = {"Comms": .5}.get(cat, 1)
            if a >= 2_000_000:
                a = a / 4 * (13 - int(ds[5:7])) / 12
            exp_d += round(a * pct)
        self.assertAlmostEqual(s["deductible"], exp_d, delta=15)   # selisih pembulatan per baris
        pkp = s["gross"] - s["ptkp"] - s["deductible"]
        self.assertEqual(s["tax"], tax.progressive_tax(pkp))


if __name__ == "__main__":
    unittest.main()


class TestAssetCarryOver(unittest.TestCase):
    def test_depreciation_across_years(self):
        rules = {"Work xpense": {"pct": 100, "reason": "x"}}
        exp = {2025: ("outofyear", 0), 2026: ("asset", 1_250_000), 2027: ("asset", 7_500_000),
               2030: ("asset", 6_250_000), 2031: ("no", 0)}
        for y, (st, ded) in exp.items():
            t = {"id": "x", "date": "2026-11-10", "category": "Work xpense", "name": "MacBook",
                 "amount": 30_000_000, "manual": True}
            r = tax._expense_calc(t, {}, rules, {**tax.DEFAULT_SETTINGS, "tax_year": y}, {})
            self.assertEqual((r["status"], r["deductible"]), (st, ded), y)
