"""Logika murni: membaca Excel dan menghitung pajak (tanpa Flask/DB agar mudah diuji)."""
import datetime as dt
import math
import re

import openpyxl

# ---------------------------------------------------------------- konstanta
PTKP_STATUS = {
    "TK/0": 54_000_000, "TK/1": 58_500_000, "TK/2": 63_000_000, "TK/3": 67_500_000,
    "K/0": 58_500_000, "K/1": 63_000_000, "K/2": 67_500_000, "K/3": 72_000_000,
}

# Pasal 17 ayat (1) huruf a UU PPh (batas atas lapisan, tarif)
BRACKETS = [
    (60_000_000, 0.05),
    (250_000_000, 0.15),
    (500_000_000, 0.25),
    (5_000_000_000, 0.30),
    (math.inf, 0.35),
]

DEFAULT_SETTINGS = {
    "tax_year": 2026,
    "unit": 1000,            # angka di Excel dalam ribu rupiah
    "ptkp_status": "TK/0",
    "tax_credit": 0,         # pajak yang sudah dipotong/dibayar (rupiah)
    "asset_threshold": 2_000_000,
    "asset_years": 4,        # kelompok 1: 4 tahun, garis lurus 25%/tahun
    "asset_categories": ["Work xpense"],
    "label_aliases": {"Blood Money": "Freelance ME"},   # nama tampilan; data asli tidak diubah  # kategori yang otomatis disusutkan bila >= ambang
}

DEFAULT_RULES = {
    "Comms": (50, "Kuota/internet untuk bekerja = biaya untuk mendapatkan, menagih, dan memelihara "
                  "penghasilan (Pasal 6 ayat 1 UU PPh). Karena dipakai campuran dengan keperluan "
                  "pribadi, hanya porsi kerja yang dikurangkan. Ubah persentase sesuai pemakaian nyata."),
    "Transport": (100, "Perjalanan untuk keperluan kerja (ke tempat kerja/klien) = biaya Pasal 6 ayat 1 "
                       "UU PPh. Perjalanan pribadi tidak boleh dikurangkan: set 0% pada transaksi yang bukan untuk kerja."),
    "Space rent": (100, "Sewa tempat kerja (coworking/kafe) = biaya Pasal 6 ayat 1 UU PPh. Pada kafe, "
                        "pembelian makanan/minuman rentan dianggap konsumsi pribadi (Pasal 9 UU PPh); "
                        "simpan struk dan pastikan tujuannya kerja."),
    "Job app": (100, "Biaya aplikasi/platform pencari kerja = biaya untuk mendapatkan penghasilan (Pasal 6 ayat 1 UU PPh)."),
    "Work xpense": (100, "Langganan/peralatan kerja = biaya Pasal 6 ayat 1 UU PPh. Barang berwujud dengan "
                         "masa manfaat lebih dari 1 tahun disusutkan (Pasal 11 UU PPh), tidak dibiayakan sekaligus."),
    "Charity": (0, "Sumbangan/persembahan pada dasarnya bukan biaya (Pasal 9 ayat 1 huruf g UU PPh). Pengecualian "
                   "hanya sumbangan keagamaan yang sifatnya wajib dan disalurkan lewat lembaga yang diakui "
                   "(PP 60/2010). Verifikasi ke KPP sebelum mengurangkan."),
}
UNKNOWN_RULE = (0, "Kategori baru: belum ada aturan. Tentukan persentase yang dapat dikurangkan di tab Pengaturan, "
                   "atau atur per transaksi.")

INCOME_TYPES = {
    "taxable": "Kena pajak (penghasilan pekerjaan bebas)",
    "gift_family": "Bukan objek pajak: hibah/bantuan keluarga sedarah garis lurus 1 derajat",
    "nonobject_other": "Bukan objek pajak: lainnya (jelaskan di catatan)",
}
INCOME_TYPE_REASON = {
    "gift_family": "Bantuan/hibah dari orang tua atau anak kandung bukan objek PPh (Pasal 4 ayat 3 huruf a UU PPh), "
                   "dengan syarat bukan imbalan atas pekerjaan/jasa. Tetap dilaporkan di SPT sebagai penghasilan bukan objek pajak.",
    "nonobject_other": "Ditandai sebagai penghasilan bukan objek pajak (Pasal 4 ayat 3 UU PPh). Tetap dilaporkan di SPT; "
                       "pastikan alasannya tercatat di catatan transaksi.",
}


# ---------------------------------------------------------------- pajak
def ptkp_for(status):
    return PTKP_STATUS.get(status, PTKP_STATUS["TK/0"])


def _floor_pkp(pkp):
    """PKP dibulatkan ke bawah hingga ribuan rupiah penuh."""
    return int(math.floor(max(pkp, 0) / 1000) * 1000)


def progressive_tax(pkp):
    pkp = _floor_pkp(pkp)
    tax, lower = 0.0, 0
    for upper, rate in BRACKETS:
        if pkp > lower:
            tax += (min(pkp, upper) - lower) * rate
        lower = upper
    return int(round(tax))


def bracket_breakdown(pkp):
    pkp = _floor_pkp(pkp)
    out, lower = [], 0
    for upper, rate in BRACKETS:
        amt = max(0, min(pkp, upper) - lower) if pkp > lower else 0
        out.append({"from": lower, "to": None if upper == math.inf else upper,
                    "rate": rate, "base": int(amt), "tax": int(round(amt * rate))})
        lower = upper
    return out


def _overlap(a1, a2, b1, b2):
    return max(0, min(a2, b2) - max(a1, b1))


def rp(n):
    return "Rp{:,.0f}".format(n).replace(",", ".")


# ---------------------------------------------------------------- baca Excel
def _norm(s):
    return re.sub(r"[^a-z0-9]+", " ", str(s).strip().lower()).strip()


ROLE_SETS = {
    "date": {"date", "tanggal", "tgl", "yyyy mm dd", "dd mm yyyy"},
    "amount": {"amt", "amount", "jumlah", "nominal", "biaya", "cost", "penghasilan", "pendapatan"},
    "category": {"kategori", "category"},
    "name": {"nama", "name", "deskripsi", "description", "keterangan", "source", "sumber", "klien", "client"},
}
DATE_FORMATS = ["%Y %m %d", "%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%d-%m-%Y", "%d %m %Y"]


def parse_date(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 30000 < v < 80000:  # serial Excel
        return (dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))).date()
    s = re.sub(r"\s+", " ", str(v).strip())
    for f in DATE_FORMATS:
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return "bad"


def parse_amount(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.strip().replace(" ", "").replace(",", ""))
        except ValueError:
            return None
    return None


def parse_workbook(path):
    """Kembalikan {'rows': [...], 'warnings': [...], 'sheets': [...]}.
    Sheet dengan kolom Kategori dianggap biaya; selain itu penghasilan."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    rows, warnings, sheets = [], [], []
    seen, seen_legacy = {}, {}
    for ws in wb.worksheets:
        data = list(ws.iter_rows(values_only=True))
        header_idx, roles = None, {}
        for i, r in enumerate(data[:10]):
            m = {}
            for j, cell in enumerate(r):
                if cell is None:
                    continue
                n = _norm(cell)
                for role, keys in ROLE_SETS.items():
                    if n in keys and role not in m.values():
                        m[j] = role
                        break
            if "date" in m.values() and "amount" in m.values():
                header_idx, roles = i, m
                break
        if header_idx is None:
            warnings.append(f"Sheet '{ws.title}' dilewati: kolom tanggal dan jumlah/biaya tidak ditemukan.")
            continue
        inv = {v: k for k, v in roles.items()}
        kind = "expense" if "category" in inv else "income"
        n_rows = 0
        for ridx in range(header_idx + 1, len(data)):
            r = data[ridx]
            get = lambda role: (r[inv[role]] if role in inv and inv[role] < len(r) else None)
            amount = parse_amount(get("amount"))
            d = parse_date(get("date"))
            label = f"{ws.title} baris {ridx + 1}"
            if amount is None:
                if any(c not in (None, "") for c in r) and get("amount") not in (None, ""):
                    warnings.append(f"{label}: jumlah '{get('amount')}' bukan angka, baris dilewati.")
                continue
            if d == "bad":
                warnings.append(f"{label}: format tanggal '{get('date')}' tidak dikenali; dianggap tanpa tanggal.")
                d = None
            elif d is None:
                warnings.append(f"{label}: tanggal kosong; transaksi tetap dihitung di tahun pajak terpilih.")
            name = str(get("name") or "").strip()
            if kind == "income":
                category = name or "Penghasilan"
                name = ""
            else:
                category = str(get("category") or "Lainnya").strip()
            key = (kind, d.isoformat() if d else "", category, name)
            occ = seen.get(key, 0)
            seen[key] = occ + 1
            lkey = key + (round(amount, 6),)
            locc = seen_legacy.get(lkey, 0)
            seen_legacy[lkey] = locc + 1
            rows.append({"kind": kind, "date": d.isoformat() if d else None, "category": category,
                         "name": name, "amount": amount, "occ": occ, "legacy_occ": locc,
                         "source": f"{ws.title}!{ridx + 1}"})
            n_rows += 1
        sheets.append({"name": ws.title, "kind": kind, "rows": n_rows})
    wb.close()
    if not rows:
        warnings.append("Tidak ada transaksi yang bisa dibaca dari file ini.")
    return {"rows": rows, "warnings": warnings, "sheets": sheets}


# ---------------------------------------------------------------- hitung
def _in_year(date_iso, year):
    return date_iso is None or int(date_iso[:4]) == year


def _sort_key(t):
    return (t["date"] or "9999-12-31", t["seq"])


def _mult(t, s):
    return 1 if (t.get("manual") or t.get("amt_full")) else s["unit"]


def _expense_calc(t, ov, rules, s, proofs):
    year = int(s["tax_year"])
    amount = int(round(t["amount"] * _mult(t, s)))
    cat = (ov.get("category") or "").strip() or t["category"]
    rule = rules.get(cat) or {"pct": UNKNOWN_RULE[0], "reason": UNKNOWN_RULE[1]}
    treatment = ov.get("treatment") or "auto"
    pct = ov.get("pct")
    pct = rule["pct"] if pct is None else pct
    r = {"id": t["id"], "date": t["date"], "category": cat, "orig_category": t["category"], "name": t["name"],
         "amount": amount, "pct": pct, "treatment": treatment, "note": ov.get("note") or "",
         "proofs": proofs.get(t["id"], []), "deductible": 0, "ov_pct": ov.get("pct"),
         "manual": bool(t.get("manual"))}
    y = int(t["date"][:4]) if t["date"] else year
    short, basis = "", ""
    auto_cats = {c.strip().lower() for c in s["asset_categories"]}
    as_asset = treatment == "asset" or (treatment == "auto" and amount >= s["asset_threshold"]
                                        and cat.lower() in auto_cats)
    years = max(1, int(s["asset_years"]))
    # bulan penyusutan yang jatuh di tahun pajak (mulai bulan perolehan, selama years*12 bulan)
    months = 0
    if as_asset and t["date"] and y <= year:
        start = y * 12 + int(t["date"][5:7]) - 1
        months = max(0, min(start + years * 12, year * 12 + 12) - max(start, year * 12))
    if amount <= 0:
        r.update(status="zero"); short = "Biaya Rp0: tidak berpengaruh pada perhitungan."
    elif as_asset and y > year:
        r.update(status="outofyear"); short = f"Tanggal di luar tahun pajak {year}: tidak dihitung."
    elif y != year and not as_asset:
        r.update(status="outofyear"); short = f"Tanggal di luar tahun pajak {year}: tidak dihitung."
    elif treatment == "none" or pct <= 0:
        r.update(status="no")
        short = "Ditandai tidak dapat dikurangkan." if treatment == "none" else "Dapat dikurangkan 0%."
        short += " Tidak mengurangi penghasilan kena pajak."
        basis = rule["reason"]
    elif as_asset:
        if months <= 0:
            r.update(status="no"); short = "Masa penyusutan aset sudah habis."
        else:
            ded = int(round(amount / years * months / 12 * pct / 100))
            r.update(status="asset", deductible=ded)
            where = "dibeli tahun ini" if y == year else f"dibeli {t['date'][:7]}, lanjutan penyusutan"
            short = (f"Aset/barang tahan lama ({where}): disusutkan garis lurus {years} tahun "
                     f"(Pasal 11 UU PPh), {months}/12 bulan di {year} = {rp(ded)} dari {rp(amount)}.")
            basis = rule["reason"]
    else:
        ded = int(round(amount * pct / 100))
        full = pct >= 100
        r.update(status="deductible" if full else "partial", deductible=ded)
        short = ("Dapat dikurangkan penuh" if full else f"Dapat dikurangkan {pct:g}%") + f" ({rp(ded)} dari {rp(amount)})."
        basis = rule["reason"]
    r.update(reason_short=short, basis=basis, reason=(short + " " + basis).strip())
    r["needs_proof"] = r["status"] in ("deductible", "partial", "asset") and not r["proofs"]
    return r


def compute(txs, overrides, rules, settings, proofs):
    """txs: list dict (id, kind, date, category, name, amount, seq)."""
    s = {**DEFAULT_SETTINGS, **settings}
    year = int(s["tax_year"])
    ptkp = ptkp_for(s["ptkp_status"])

    expenses = [_expense_calc(t, overrides.get(t["id"], {}), rules, s, proofs)
                for t in sorted((t for t in txs if t["kind"] == "expense"), key=_sort_key)]
    D = sum(e["deductible"] for e in expenses)

    incomes, cum, nonobj = [], 0, 0
    for t in sorted((t for t in txs if t["kind"] == "income"), key=_sort_key):
        ov = overrides.get(t["id"], {})
        amount = int(round(t["amount"] * _mult(t, s)))
        itype = ov.get("income_type") or "taxable"
        r = {"id": t["id"], "date": t["date"], "category": t["category"], "amount": amount, "type": itype,
             "manual": bool(t.get("manual")),
             "note": ov.get("note") or "", "proofs": proofs.get(t["id"], []), "untaxed_ptkp": 0, "untaxed_cost": 0,
             "taxable": 0, "tax": 0, "net": amount, "reason": ""}
        if amount <= 0:
            r.update(status="zero", reason="Jumlah Rp0.")
        elif not _in_year(t["date"], year):
            r.update(status="outofyear", reason=f"Tanggal di luar tahun pajak {year}: tidak dihitung.")
        elif itype != "taxable":
            nonobj += amount
            r.update(status="nonobject", reason=INCOME_TYPE_REASON.get(itype, ""))
        else:
            cb, ca = cum, cum + amount
            u_p = _overlap(cb, ca, 0, ptkp)
            u_c = _overlap(cb, ca, ptkp, ptkp + D)
            tx = amount - u_p - u_c
            tax = progressive_tax(max(0, ca - ptkp - D)) - progressive_tax(max(0, cb - ptkp - D))
            cum = ca
            parts = []
            if u_p:
                parts.append(f"{rp(u_p)} tertutup PTKP {s['ptkp_status']} ({rp(ptkp)}/tahun, Pasal 7 UU PPh)")
            if u_c:
                parts.append(f"{rp(u_c)} tertutup biaya usaha yang dapat dikurangkan (Pasal 6 ayat 1 UU PPh)")
            if tx:
                parts.append(f"{rp(tx)} kena pajak (pajak {rp(tax)})")
            status = "untaxed" if tx == 0 else ("taxed" if not (u_p or u_c) else "partial")
            r.update(untaxed_ptkp=u_p, untaxed_cost=u_c, taxable=tx, tax=tax, net=amount - tax, status=status,
                     reason="; ".join(parts) + ".")
        incomes.append(r)

    G = cum
    pkp = max(0, G - ptkp - D)
    total_tax = progressive_tax(pkp)
    credit = int(s["tax_credit"])
    by_cat = {}
    for e in expenses:
        if e["status"] in ("outofyear", "zero"):
            continue
        c = by_cat.setdefault(e["category"], {"category": e["category"], "total": 0, "deductible": 0, "n": 0})
        c["total"] += e["amount"]; c["deductible"] += e["deductible"]; c["n"] += 1
    unproven = [e for e in expenses if e["needs_proof"]]
    summary = {
        "tax_year": year, "ptkp_status": s["ptkp_status"], "ptkp": ptkp, "gross": G, "nonobject": nonobj,
        "deductible": D, "expense_total": sum(e["amount"] for e in expenses if e["status"] not in ("outofyear", "zero")),
        "pkp": _floor_pkp(pkp), "tax": total_tax, "credit": credit, "payable": total_tax - credit,
        "net_after_tax": G - total_tax, "effective_rate": (total_tax / G) if G else 0,
        "brackets": bracket_breakdown(pkp),
        "split": {"ptkp": min(G, ptkp), "cost": _overlap(0, G, ptkp, ptkp + D), "taxable": max(0, G - ptkp - D)},
        "cost_by_category": sorted(by_cat.values(), key=lambda c: -c["deductible"]),
        "unproven_count": len(unproven), "unproven_amount": sum(e["deductible"] for e in unproven),
        "income_count": len(incomes), "expense_count": len(expenses),
    }
    return {"summary": summary, "incomes": incomes, "expenses": expenses}
