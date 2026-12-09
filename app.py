#!/usr/bin/env python3
"""Kalkulator pajak freelance: upload Excel, hitung pajak, keterangan per transaksi, bukti per transaksi.

Jalankan:  chmod +x app.py && ./app.py     (atau: python3 app.py)
Pertama kali dijalankan, app.py membuat folder .venv dan memasang flask + openpyxl sendiri
(dibutuhkan koneksi internet sekali saja). Setelah itu browser terbuka otomatis.
"""
import os
import subprocess
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
_VENV = os.path.join(_HERE, ".venv")
_VPY = os.path.join(_VENV, "Scripts" if os.name == "nt" else "bin", "python" + (".exe" if os.name == "nt" else ""))
_MARK = os.path.join(_VENV, ".deps_ok")


def _in_venv():
    return os.path.realpath(sys.prefix) == os.path.realpath(_VENV)


def _bootstrap():
    """Pastikan flask & openpyxl tersedia tanpa menyentuh Python sistem (aman untuk Homebrew/PEP 668)."""
    if not _in_venv() and os.path.exists(_MARK) and os.path.exists(_VPY):
        os.execv(_VPY, [_VPY, os.path.abspath(__file__), *sys.argv[1:]])
    try:
        import flask, openpyxl, reportlab, PIL  # noqa: F401
        return
    except ImportError:
        pass
    if os.environ.get("PAJAK_BOOTSTRAP"):
        sys.exit("Gagal memasang dependensi. Coba hapus folder .venv lalu jalankan ulang.")
    try:
        if not os.path.exists(_VPY):
            print("Pertama kali: membuat lingkungan Python (.venv) ...", flush=True)
            subprocess.check_call([sys.executable, "-m", "venv", _VENV])
        print("Memasang flask dan openpyxl (perlu internet, sekali saja) ...", flush=True)
        subprocess.check_call([_VPY, "-m", "pip", "install", "-q", "-r", os.path.join(_HERE, "requirements.txt")])
    except (subprocess.CalledProcessError, OSError) as e:
        sys.exit(f"Pemasangan gagal ({e}). Pastikan internet aktif, lalu jalankan ulang ./app.py")
    for extra in ("pypdfium2", "pillow-heif"):  # opsional: bukti PDF & foto HEIC iPhone di laporan; gagal pun tidak apa-apa
        subprocess.call([_VPY, "-m", "pip", "install", "-q", extra], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    open(_MARK, "w").close()
    os.environ["PAJAK_BOOTSTRAP"] = "1"
    os.execv(_VPY, [_VPY, os.path.abspath(__file__), *sys.argv[1:]])


if __name__ == "__main__":
    _bootstrap()
sys.path.insert(0, _HERE)

import datetime as dt
import hashlib
import io
import json
import os
import shutil
import sqlite3
import tempfile
import threading
import time
import uuid
import webbrowser
import zipfile
from urllib.parse import urlparse

import openpyxl
from flask import Flask, abort, g, jsonify, request, send_file, send_from_directory
from openpyxl.styles import Alignment, Font, PatternFill
from werkzeug.exceptions import HTTPException
from werkzeug.utils import secure_filename

import report
import tax

BASE = _HERE
DATA_DIR = os.environ.get("PAJAK_DATA_DIR", os.path.join(BASE, "data"))
PROOF_DIR = os.path.join(DATA_DIR, "proofs")
DB_PATH = os.path.join(DATA_DIR, "pajak.db")
ALLOWED_PROOF = {".pdf", ".png", ".jpg", ".jpeg", ".webp", ".gif", ".heic"}
BACKUP_DIR = os.path.join(DATA_DIR, "backups")
REPORT_DIR = os.path.join(DATA_DIR, "reports")
MAX_UPLOAD_MB = 25          # per file bukti / per file Excel
MAX_PROJECT_MB = 1024       # bundel proyek (.pajakproj)
PROJECT_EXT = ".pajakproj"

for _d in (PROOF_DIR, BACKUP_DIR, REPORT_DIR):
    os.makedirs(_d, exist_ok=True)
app = Flask(__name__, static_folder=os.path.join(BASE, "static"), static_url_path="/static")
app.json.sort_keys = False  # urutan JSON mengikuti urutan di kode (mis. "kena pajak" harus jadi pilihan pertama)
app.config["MAX_CONTENT_LENGTH"] = MAX_PROJECT_MB * 1024 * 1024  # batas per file dicek di tiap rute


# ------------------------------------------------------------------ database
SCHEMA = """
CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS transactions (
  id TEXT PRIMARY KEY, kind TEXT, date TEXT, category TEXT, name TEXT, amount REAL,
  seq INTEGER, active INTEGER DEFAULT 1, source TEXT);
CREATE TABLE IF NOT EXISTS overrides (
  tx_id TEXT PRIMARY KEY, category TEXT, treatment TEXT, pct REAL, income_type TEXT, note TEXT);
CREATE TABLE IF NOT EXISTS proofs (
  id INTEGER PRIMARY KEY AUTOINCREMENT, tx_id TEXT, filename TEXT, stored TEXT, size INTEGER, uploaded_at TEXT);
CREATE TABLE IF NOT EXISTS rules (category TEXT PRIMARY KEY, pct REAL, reason TEXT);
"""


EDIT_COLS = ("f_date", "f_category", "f_name", "f_amount")   # suntingan di aplikasi atas entri dari Excel


def _migrate(conn):
    have = {r[1] for r in conn.execute("PRAGMA table_info(overrides)")}
    for c in EDIT_COLS:
        if c not in have:
            conn.execute(f"ALTER TABLE overrides ADD COLUMN {c} {'REAL' if c == 'f_amount' else 'TEXT'}")


def db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
        g.db.executescript(SCHEMA)
        _migrate(g.db)
    return g.db


@app.teardown_appcontext
def close_db(_):
    d = g.pop("db", None)
    if d:
        d.close()


def get_settings():
    s = dict(tax.DEFAULT_SETTINGS)
    for r in db().execute("SELECT key, value FROM settings"):
        s[r["key"]] = json.loads(r["value"])
    return s


def get_rules():
    d = db()
    if not d.execute("SELECT 1 FROM rules LIMIT 1").fetchone():
        d.executemany("INSERT INTO rules VALUES (?,?,?)",
                      [(k, v[0], v[1]) for k, v in tax.DEFAULT_RULES.items()])
        d.commit()
    return {r["category"]: {"pct": r["pct"], "reason": r["reason"]} for r in d.execute("SELECT * FROM rules")}


# ------------------------------------------------------------------ keamanan lokal
@app.before_request
def guard():
    host = (request.host or "").split(":")[0]
    if host not in ("127.0.0.1", "localhost", "[::1]"):
        abort(403)  # cegah DNS rebinding
    if request.method not in ("GET", "HEAD", "OPTIONS"):
        origin = request.headers.get("Origin")
        if origin and urlparse(origin).netloc != request.host:
            abort(403)  # cegah permintaan lintas situs


@app.errorhandler(HTTPException)
def http_error(e):
    if request.path.startswith("/api/"):
        return jsonify(error=e.description or e.name), e.code
    return e


@app.after_request
def headers(resp):
    resp.headers["X-Content-Type-Options"] = "nosniff"
    return resp


# ------------------------------------------------------------------ state
def build_state():
    d = db()
    txs = [dict(r) for r in d.execute("SELECT * FROM transactions WHERE active=1")]
    ov = {r["tx_id"]: dict(r) for r in d.execute("SELECT * FROM overrides")}
    settings = get_settings()
    unit = int(settings.get("unit", 1))
    aliases = {k.strip().lower(): v for k, v in (settings.get("label_aliases") or {}).items() if k.strip() and v}
    meta = {}
    for t in txs:
        t["manual"] = t["source"] == "manual"
        o = ov.get(t["id"], {})
        orig = {"date": t["date"], "category": t["category"], "name": t["name"],
                "amount": int(round(t["amount"] * (1 if t["manual"] else unit)))}
        edited = []
        if not t["manual"]:
            if o.get("f_date"): t["date"] = o["f_date"]; edited.append("date")
            if o.get("f_category"): t["category"] = o["f_category"]; edited.append("category")
            if o.get("f_name") is not None: t["name"] = o["f_name"]; edited.append("name")
            if o.get("f_amount") is not None: t["amount"] = o["f_amount"]; t["amt_full"] = True; edited.append("amount")
        if "category" not in edited and t["category"].strip().lower() in aliases:
            t["category"] = aliases[t["category"].strip().lower()]
        meta[t["id"]] = {"edited": edited, "orig": orig}
    proofs = {}
    for r in d.execute("SELECT * FROM proofs ORDER BY id"):
        proofs.setdefault(r["tx_id"], []).append(
            {"id": r["id"], "filename": r["filename"], "size": r["size"], "uploaded_at": r["uploaded_at"],
             "image": os.path.splitext(r["filename"])[1].lower() in (".png", ".jpg", ".jpeg", ".webp", ".gif")})
    rules = get_rules()
    result = tax.compute(txs, ov, rules, settings, proofs)
    for row in result["incomes"] + result["expenses"]:
        row.update(meta.get(row["id"], {"edited": [], "orig": None}))
    result.update(settings=settings, rules=rules, ptkp_options=tax.PTKP_STATUS,
                  income_types=tax.INCOME_TYPES, has_data=bool(txs),
                  categories=sorted({e["category"] for e in result["expenses"]} | set(rules)))
    return result


@app.get("/")
def index():
    return send_from_directory(app.static_folder, "index.html")


@app.get("/api/state")
def api_state():
    return jsonify(build_state())


# ------------------------------------------------------------------ upload excel (merge)
def _tx_key(r):
    """ID stabil: tidak memuat jumlah, jadi mengedit jumlah di Excel tidak memutus bukti/catatan."""
    return hashlib.sha1(f"{r['kind']}|{r['date']}|{r['category']}|{r['name']}|{r['occ']}".encode()).hexdigest()[:12]


def _legacy_key(r):
    """ID versi lama (memuat jumlah) untuk migrasi otomatis data yang sudah ada."""
    return hashlib.sha1(f"{r['kind']}|{r['date']}|{r['category']}|{r['name']}|{r['amount']}|{r['legacy_occ']}".encode()).hexdigest()[:12]


def _rename_tx(d, old, new):
    d.execute("UPDATE transactions SET id=? WHERE id=?", (new, old))
    d.execute("UPDATE overrides SET tx_id=? WHERE tx_id=?", (new, old))
    d.execute("UPDATE proofs SET tx_id=? WHERE tx_id=?", (new, old))
    src, dst = os.path.join(PROOF_DIR, old), os.path.join(PROOF_DIR, new)
    if os.path.isdir(src) and not os.path.exists(dst):
        os.rename(src, dst)


@app.post("/api/upload")
def api_upload():
    f = request.files.get("file")
    if not f or not f.filename.lower().endswith((".xlsx", ".xlsm")):
        return jsonify(error="Unggah file Excel (.xlsx)."), 400
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "in.xlsx")
        f.save(path)
        if os.path.getsize(path) > MAX_UPLOAD_MB * 1024 * 1024:
            return jsonify(error=f"File Excel terlalu besar (maks. {MAX_UPLOAD_MB} MB)."), 400
        try:
            parsed = tax.parse_workbook(path)
        except Exception as e:  # file rusak / bukan xlsx
            return jsonify(error=f"File tidak bisa dibaca: {e}"), 400
    if not parsed["rows"]:
        return jsonify(error="Tidak ada transaksi terbaca.", warnings=parsed["warnings"]), 400
    d = db()
    existing = {r["id"]: dict(r) for r in d.execute("SELECT * FROM transactions")}
    seen, added, kept, changed, dup = set(), 0, 0, 0, 0
    unit = int(get_settings().get("unit", 1))
    manual_pool = {}   # entri manual identik (mis. hasil impor dari PDF) -> baris Excel yang sama tidak diduplikasi
    for t in existing.values():
        if t["source"] == "manual" and t["active"]:
            k = (t["kind"], t["date"], t["category"].strip().lower(), (t["name"] or "").strip().lower(), int(round(t["amount"])))
            manual_pool[k] = manual_pool.get(k, 0) + 1
    for seq, r in enumerate(parsed["rows"]):
        tid, legacy = _tx_key(r), _legacy_key(r)
        if tid not in existing and legacy in existing and legacy not in seen and existing[legacy]["source"] != "manual":
            _rename_tx(d, legacy, tid)
            existing[tid] = {**existing.pop(legacy), "id": tid}
        if tid in existing:
            kept += 1
            if abs(existing[tid]["amount"] - r["amount"]) > 1e-9:
                changed += 1
            d.execute("UPDATE transactions SET amount=?, seq=?, active=1, source=? WHERE id=?",
                      (r["amount"], seq, r["source"], tid))
        else:
            k = (r["kind"], r["date"], r["category"].strip().lower(), (r["name"] or "").strip().lower(), int(round(r["amount"] * unit)))
            if manual_pool.get(k, 0) > 0:
                manual_pool[k] -= 1
                dup += 1
                continue
            added += 1
            d.execute("""INSERT INTO transactions (id, kind, date, category, name, amount, seq, active, source)
                         VALUES (?,?,?,?,?,?,?,1,?)""",
                      (tid, r["kind"], r["date"], r["category"], r["name"], r["amount"], seq, r["source"]))
        seen.add(tid)
    # baris Excel yang hilang disembunyikan (bukti & catatan tetap tersimpan); entri manual tidak tersentuh
    gone = [i for i, t in existing.items() if t["source"] != "manual" and t["active"] and i not in seen]
    gone_with_proofs = 0
    for i in gone:
        d.execute("UPDATE transactions SET active=0 WHERE id=?", (i,))
        if d.execute("SELECT 1 FROM proofs WHERE tx_id=?", (i,)).fetchone():
            gone_with_proofs += 1
    d.commit()
    return jsonify(ok=True, sheets=parsed["sheets"], warnings=parsed["warnings"], added=added,
                   kept=kept - changed, changed=changed, removed=len(gone), removed_with_proofs=gone_with_proofs,
                   skipped_duplicates=dup)


# ------------------------------------------------------------------ entri manual
def _clean_entry(b, partial=False):
    out = {}
    if not partial or "date" in b:
        try:
            out["date"] = dt.date.fromisoformat(str(b.get("date", ""))).isoformat()
        except ValueError:
            raise ValueError("Tanggal wajib diisi (format YYYY-MM-DD).")
    if not partial or "category" in b:
        out["category"] = str(b.get("category", "")).strip()[:80]
        if not out["category"]:
            raise ValueError("Kategori/sumber wajib diisi.")
    if "name" in b or not partial:
        out["name"] = str(b.get("name", "")).strip()[:200]
    if not partial or "amount" in b:
        try:
            out["amount"] = float(b.get("amount"))
        except (TypeError, ValueError):
            raise ValueError("Jumlah harus berupa angka (rupiah).")
        if not (0 < out["amount"] < 1e13):
            raise ValueError("Jumlah harus lebih dari 0.")
    return out


@app.post("/api/tx")
def api_tx_create():
    b = request.get_json(force=True) or {}
    kind = b.get("kind")
    if kind not in ("income", "expense"):
        return jsonify(error="Jenis harus penghasilan atau biaya."), 400
    try:
        e = _clean_entry(b)
    except ValueError as ex:
        return jsonify(error=str(ex)), 400
    itype = b.get("income_type") if kind == "income" else None
    if itype and itype not in tax.INCOME_TYPES:
        return jsonify(error="Jenis penghasilan tidak valid."), 400
    if kind == "income":
        e["name"] = ""
    tid = "m" + uuid.uuid4().hex[:11]
    d = db()
    d.execute("""INSERT INTO transactions (id, kind, date, category, name, amount, seq, active, source)
                 VALUES (?,?,?,?,?,?,?,1,'manual')""",
              (tid, kind, e["date"], e["category"], e["name"], e["amount"], 1_000_000 + int(time.time())))
    note = str(b.get("note", "")).strip()[:1000]
    if itype or note:
        d.execute("INSERT INTO overrides (tx_id, treatment, income_type, note) VALUES (?, 'auto', ?, ?)", (tid, itype, note))
    d.commit()
    return jsonify(ok=True, id=tid)


def _manual_or_400(tid):
    row = _tx_or_404(tid)
    if row["source"] != "manual":
        abort(400, description="Hanya entri manual yang bisa diubah/dihapus. Untuk data dari Excel, ubah di file Excel lalu unggah ulang.")
    return row


@app.put("/api/tx/<tid>")
def api_tx_update(tid):
    row = _tx_or_404(tid)
    try:
        e = _clean_entry(request.get_json(force=True) or {}, partial=True)
    except ValueError as ex:
        return jsonify(error=str(ex)), 400
    if row["source"] != "manual":
        return _edit_excel_row(row, e)
    if row["kind"] == "income":
        e.pop("name", None)
    if e:
        sets = ", ".join(f"{k}=?" for k in e)
        db().execute(f"UPDATE transactions SET {sets} WHERE id=?", (*e.values(), tid))
        db().commit()
    return jsonify(ok=True)


def _edit_excel_row(row, e):
    """Entri dari Excel: nilai asli tidak diubah; suntingan disimpan terpisah dan bertahan saat Excel diunggah ulang."""
    unit = int(get_settings().get("unit", 1))
    orig = {"date": row["date"], "category": row["category"], "name": row["name"],
            "amount": int(round(row["amount"] * unit))}
    if row["kind"] == "income":
        e.pop("name", None)
    vals = {}
    for key, col in (("date", "f_date"), ("category", "f_category"), ("name", "f_name")):
        if key in e:
            vals[col] = None if e[key] == orig[key] else e[key]
    if "amount" in e:
        vals["f_amount"] = None if int(round(e["amount"])) == orig["amount"] else int(round(e["amount"]))
    d = db()
    d.execute("INSERT INTO overrides (tx_id, treatment) VALUES (?, 'auto') ON CONFLICT(tx_id) DO NOTHING", (row["id"],))
    if vals:
        sets = ", ".join(f"{c}=?" for c in vals)
        d.execute(f"UPDATE overrides SET {sets} WHERE tx_id=?", (*vals.values(), row["id"]))
    d.commit()
    return jsonify(ok=True)


@app.post("/api/tx/<tid>/reset-edit")
def api_tx_reset_edit(tid):
    _tx_or_404(tid)
    d = db()
    d.execute("UPDATE overrides SET f_date=NULL, f_category=NULL, f_name=NULL, f_amount=NULL WHERE tx_id=?", (tid,))
    d.commit()
    return jsonify(ok=True)


@app.delete("/api/tx/<tid>")
def api_tx_delete(tid):
    _manual_or_400(tid)
    d = db()
    d.execute("DELETE FROM transactions WHERE id=?", (tid,))
    d.execute("DELETE FROM overrides WHERE tx_id=?", (tid,))
    d.execute("DELETE FROM proofs WHERE tx_id=?", (tid,))
    d.commit()
    shutil.rmtree(os.path.join(PROOF_DIR, tid), ignore_errors=True)
    return jsonify(ok=True)


# ------------------------------------------------------------------ pengaturan & aturan
@app.post("/api/settings")
def api_settings():
    body = request.get_json(force=True) or {}
    clean = {}
    try:
        if "tax_year" in body:
            clean["tax_year"] = int(body["tax_year"])
        if "unit" in body:
            if int(body["unit"]) not in (1, 1000, 1_000_000):
                raise ValueError("satuan")
            clean["unit"] = int(body["unit"])
        if "ptkp_status" in body:
            if body["ptkp_status"] not in tax.PTKP_STATUS:
                raise ValueError("status PTKP")
            clean["ptkp_status"] = body["ptkp_status"]
        for k in ("tax_credit", "asset_threshold"):
            if k in body:
                clean[k] = max(0, int(float(body[k])))
        if "asset_categories" in body:
            cats = body["asset_categories"]
            if isinstance(cats, str):
                cats = cats.split(",")
            clean["asset_categories"] = [str(c).strip() for c in cats if str(c).strip()]
        if "label_aliases" in body:
            al = body["label_aliases"]
            if isinstance(al, str):
                al = dict(ln.split("=>", 1) for ln in al.splitlines() if "=>" in ln)
            clean["label_aliases"] = {str(k).strip()[:80]: str(v).strip()[:80] for k, v in al.items()
                                      if str(k).strip() and str(v).strip()}
        if "asset_years" in body:
            clean["asset_years"] = min(20, max(1, int(body["asset_years"])))
    except (ValueError, TypeError) as e:
        return jsonify(error=f"Nilai tidak valid: {e}"), 400
    d = db()
    for k, v in clean.items():
        d.execute("INSERT INTO settings VALUES (?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                  (k, json.dumps(v)))
    d.commit()
    return jsonify(ok=True)


@app.post("/api/rules")
def api_rules():
    b = request.get_json(force=True) or {}
    cat = str(b.get("category", "")).strip()
    if not cat:
        return jsonify(error="Kategori kosong."), 400
    try:
        pct = min(100.0, max(0.0, float(b.get("pct", 0))))
    except (ValueError, TypeError):
        return jsonify(error="Persentase tidak valid."), 400
    get_rules()
    db().execute("INSERT INTO rules VALUES (?,?,?) ON CONFLICT(category) DO UPDATE SET pct=excluded.pct, "
                 "reason=excluded.reason", (cat, pct, str(b.get("reason", "")).strip()))
    db().commit()
    return jsonify(ok=True)


# ------------------------------------------------------------------ override per transaksi
def _tx_or_404(tid):
    row = db().execute("SELECT * FROM transactions WHERE id=?", (tid,)).fetchone()
    if not row:
        abort(404)
    return row


@app.post("/api/tx/<tid>/override")
def api_override(tid):
    tx = _tx_or_404(tid)
    b = request.get_json(force=True) or {}
    pct = b.get("pct")
    try:
        pct = None if pct in (None, "") else min(100.0, max(0.0, float(pct)))
    except (ValueError, TypeError):
        return jsonify(error="Persentase tidak valid."), 400
    treatment = b.get("treatment") or "auto"
    if treatment not in ("auto", "direct", "asset", "none"):
        return jsonify(error="Perlakuan tidak valid."), 400
    itype = b.get("income_type") or None
    if itype and itype not in tax.INCOME_TYPES:
        return jsonify(error="Jenis penghasilan tidak valid."), 400
    cat = (b.get("category") or "").strip() or None
    if tx["kind"] == "income":
        cat, treatment, pct = None, "auto", None
    else:
        itype = None
    db().execute("""INSERT INTO overrides (tx_id, category, treatment, pct, income_type, note) VALUES (?,?,?,?,?,?)
                    ON CONFLICT(tx_id) DO UPDATE SET category=excluded.category, treatment=excluded.treatment,
                    pct=excluded.pct, income_type=excluded.income_type, note=excluded.note""",
                 (tid, cat, treatment, pct, itype, (b.get("note") or "").strip()[:1000]))
    db().commit()
    return jsonify(ok=True)


# ------------------------------------------------------------------ bukti transaksi
@app.post("/api/tx/<tid>/proofs")
def api_proof_upload(tid):
    _tx_or_404(tid)
    files = request.files.getlist("files")
    if not files:
        return jsonify(error="Tidak ada file."), 400
    saved, errors = 0, []
    folder = os.path.join(PROOF_DIR, tid)
    os.makedirs(folder, exist_ok=True)
    for f in files:
        name = secure_filename(f.filename or "") or "bukti"
        ext = os.path.splitext(name)[1].lower()
        if ext not in ALLOWED_PROOF:
            errors.append(f"{f.filename}: jenis file tidak diizinkan (boleh: {', '.join(sorted(ALLOWED_PROOF))}).")
            continue
        stored = f"{uuid.uuid4().hex[:10]}{ext}"
        path = os.path.join(folder, stored)
        f.save(path)
        if os.path.getsize(path) > MAX_UPLOAD_MB * 1024 * 1024:
            os.remove(path)
            errors.append(f"{f.filename}: lebih dari {MAX_UPLOAD_MB} MB.")
            continue
        db().execute("INSERT INTO proofs (tx_id, filename, stored, size, uploaded_at) VALUES (?,?,?,?,?)",
                     (tid, name, stored, os.path.getsize(path), time.strftime("%Y-%m-%d %H:%M")))
        saved += 1
    db().commit()
    return jsonify(ok=saved > 0, saved=saved, errors=errors), (200 if saved else 400)


@app.get("/api/proofs/<int:pid>")
def api_proof_get(pid):
    row = db().execute("SELECT * FROM proofs WHERE id=?", (pid,)).fetchone()
    if not row:
        abort(404)
    return send_from_directory(os.path.join(PROOF_DIR, row["tx_id"]), row["stored"],
                               download_name=row["filename"], as_attachment=request.args.get("dl") == "1")


@app.delete("/api/proofs/<int:pid>")
def api_proof_delete(pid):
    row = db().execute("SELECT * FROM proofs WHERE id=?", (pid,)).fetchone()
    if not row:
        abort(404)
    try:
        os.remove(os.path.join(PROOF_DIR, row["tx_id"], row["stored"]))
    except OSError:
        pass
    db().execute("DELETE FROM proofs WHERE id=?", (pid,))
    db().commit()
    return jsonify(ok=True)


# ------------------------------------------------------------------ laporan PDF
@app.get("/api/report.pdf")
def api_report():
    st = build_state()
    if not st["has_data"]:
        return jsonify(error="Belum ada data untuk dilaporkan."), 400
    scope = tuple(x for x in (request.args.get("scope") or "expense,income").split(",") if x in ("expense", "income"))
    paths = {r["id"]: os.path.join(PROOF_DIR, r["tx_id"], r["stored"]) for r in db().execute("SELECT * FROM proofs")}
    try:
        pdf = report.build_report(st, paths.get, scope=scope, include_missing=request.args.get("missing") == "1")
    except Exception as e:
        app.logger.exception("Gagal membuat PDF")
        return jsonify(error=f"Gagal membuat PDF: {type(e).__name__}: {e}"), 500
    name = f"laporan_pajak_{st['summary']['tax_year']}_{time.strftime('%Y%m%d-%H%M')}.pdf"
    with open(os.path.join(REPORT_DIR, name), "wb") as fh:  # salinan tersimpan di data/reports/
        fh.write(pdf)
    return send_file(io.BytesIO(pdf), as_attachment=True, download_name=name, mimetype="application/pdf")


# ------------------------------------------------------------------ simpan / buka proyek
def make_bundle(dest_path):
    """Tulis bundel proyek (.pajakproj = zip: manifest.json, pajak.db, proofs/...) ke dest_path."""
    with tempfile.TemporaryDirectory() as tmp:
        snap = os.path.join(tmp, "pajak.db")
        src = sqlite3.connect(DB_PATH)
        dst = sqlite3.connect(snap)
        with dst:
            src.backup(dst)  # salinan konsisten walau ada penulisan
        src.close(); dst.close()
        with zipfile.ZipFile(dest_path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("manifest.json", json.dumps({"format": "pajakproj", "version": 1,
                                                    "created": time.strftime("%Y-%m-%d %H:%M:%S")}))
            z.write(snap, "pajak.db")
            for root, _, files in os.walk(PROOF_DIR):
                for fn in files:
                    full = os.path.join(root, fn)
                    z.write(full, os.path.join("proofs", os.path.relpath(full, PROOF_DIR)).replace(os.sep, "/"))


def restore_bundle(zip_path):
    """Ganti seluruh data dengan isi bundel. Data lama dicadangkan otomatis lebih dulu."""
    if not zipfile.is_zipfile(zip_path):
        raise ValueError("Bukan file proyek yang valid.")
    tmp = tempfile.mkdtemp(prefix="restore-", dir=DATA_DIR)
    try:
        with zipfile.ZipFile(zip_path) as z:
            names = z.namelist()
            if "manifest.json" not in names or "pajak.db" not in names:
                raise ValueError("Isi file tidak dikenali (manifest.json / pajak.db tidak ada).")
            if json.loads(z.read("manifest.json")).get("format") != "pajakproj":
                raise ValueError("Format proyek tidak dikenali.")
            if sum(i.file_size for i in z.infolist()) > 4 * MAX_PROJECT_MB * 1024 * 1024:
                raise ValueError("Isi file terlalu besar.")
            for i in z.infolist():
                n = i.filename
                parts = n.split("/")
                ok = n in ("manifest.json", "pajak.db") or (parts[0] == "proofs" and len(parts) == 3 and all(parts[1:]))
                if not ok or ".." in parts or n.startswith("/") or "\\" in n:
                    raise ValueError(f"Isi file tidak aman: {n}")
                target = os.path.join(tmp, *parts)
                os.makedirs(os.path.dirname(target), exist_ok=True)
                with z.open(i) as src, open(target, "wb") as out:
                    shutil.copyfileobj(src, out)
        chk = sqlite3.connect(os.path.join(tmp, "pajak.db"))
        try:
            have = {r[0] for r in chk.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            if not {"transactions", "overrides", "proofs", "rules", "settings"} <= have:
                raise ValueError("Database dalam file proyek tidak lengkap.")
            if chk.execute("PRAGMA quick_check").fetchone()[0] != "ok":
                raise ValueError("Database dalam file proyek rusak.")
        finally:
            chk.close()
        backup = os.path.join(BACKUP_DIR, f"otomatis-sebelum-buka-{time.strftime('%Y%m%d-%H%M%S')}{PROJECT_EXT}")
        make_bundle(backup)
        g.pop("db", None)
        shutil.rmtree(PROOF_DIR, ignore_errors=True)
        newproofs = os.path.join(tmp, "proofs")
        if os.path.isdir(newproofs):
            shutil.move(newproofs, PROOF_DIR)
        else:
            os.makedirs(PROOF_DIR)
        os.replace(os.path.join(tmp, "pajak.db"), DB_PATH)
        return os.path.basename(backup)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _backups():
    out = []
    for n in sorted(os.listdir(BACKUP_DIR), reverse=True):
        if n.endswith(PROJECT_EXT):
            out.append({"name": n, "size": os.path.getsize(os.path.join(BACKUP_DIR, n))})
    return out


@app.get("/api/project/save")
def api_project_save():
    name = f"proyek-pajak-{time.strftime('%Y%m%d-%H%M')}{PROJECT_EXT}"
    path = os.path.join(BACKUP_DIR, name)
    make_bundle(path)  # satu salinan juga tersimpan di data/backups/
    return send_file(path, as_attachment=True, download_name=name, mimetype="application/zip")


@app.post("/api/project/open")
def api_project_open():
    f = request.files.get("file")
    if not f or not f.filename.lower().endswith(PROJECT_EXT):
        return jsonify(error=f"Pilih file proyek ({PROJECT_EXT})."), 400
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "in.zip")
        f.save(path)
        try:
            backup = restore_bundle(path)
        except (ValueError, zipfile.BadZipFile, json.JSONDecodeError) as e:
            return jsonify(error=str(e)), 400
    return jsonify(ok=True, backup=backup)


@app.get("/api/project/info")
def api_project_info():
    n_proofs = db().execute("SELECT COUNT(*) FROM proofs").fetchone()[0]
    return jsonify(data_dir=DATA_DIR, backups=_backups(), proofs=n_proofs,
                   reports=sorted(os.listdir(REPORT_DIR), reverse=True)[:5])


@app.post("/api/project/restore-backup")
def api_project_restore_backup():
    name = (request.get_json(force=True) or {}).get("name", "")
    if name not in {b["name"] for b in _backups()}:
        return jsonify(error="Cadangan tidak ditemukan."), 404
    try:
        backup = restore_bundle(os.path.join(BACKUP_DIR, name))
    except (ValueError, zipfile.BadZipFile) as e:
        return jsonify(error=str(e)), 400
    return jsonify(ok=True, backup=backup)


# ------------------------------------------------------------------ ekspor laporan Excel
STATUS_ID = {"taxed": "Kena pajak", "partial": "Sebagian kena pajak", "untaxed": "Tidak kena pajak",
             "nonobject": "Bukan objek pajak", "outofyear": "Di luar tahun pajak", "zero": "Rp0",
             "deductible": "Dapat dikurangkan", "asset": "Disusutkan (aset)", "no": "Tidak dapat dikurangkan"}


@app.get("/api/export.xlsx")
def api_export():
    st = build_state()
    s = st["summary"]
    wb = openpyxl.Workbook()
    head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="2F4858")

    def sheet(ws, headers, rows, widths):
        ws.append(headers)
        for c in ws[1]:
            c.font, c.fill = head_font, head_fill
        for r in rows:
            ws.append(r)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(vertical="top", wrap_text=True)
        ws.freeze_panes = "A2"

    ws = wb.active
    ws.title = "Ringkasan"
    lines = [("Tahun pajak", s["tax_year"]), ("Status PTKP", s["ptkp_status"]), ("Penghasilan bruto (kena pajak)", s["gross"]),
             ("Penghasilan bukan objek pajak", s["nonobject"]), ("PTKP", s["ptkp"]), ("Biaya dapat dikurangkan", s["deductible"]),
             ("PKP", s["pkp"]), ("PPh terutang", s["tax"]), ("Kredit pajak", s["credit"]), ("PPh kurang/(lebih) bayar", s["payable"]),
             ("Bersih setelah pajak", s["net_after_tax"])]
    sheet(ws, ["Item", "Nilai"], lines, [38, 22])
    for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):
        for c in row:
            if isinstance(c.value, int) and c.value > 3000:
                c.number_format = '#,##0'
    ws2 = wb.create_sheet("Penghasilan")
    sheet(ws2, ["Tanggal", "Sumber", "Jumlah", "Tertutup PTKP", "Tertutup biaya", "Kena pajak", "Pajak", "Bersih",
                "Status", "Keterangan/alasan", "Catatan", "Jumlah bukti"],
          [[i["date"], i["category"], i["amount"], i["untaxed_ptkp"], i["untaxed_cost"], i["taxable"], i["tax"], i["net"],
            STATUS_ID.get(i["status"], i["status"]), i["reason"], i["note"], len(i["proofs"])] for i in st["incomes"]],
          [12, 18, 14, 14, 14, 14, 12, 14, 18, 70, 30, 10])
    ws3 = wb.create_sheet("Biaya")
    sheet(ws3, ["Tanggal", "Kategori", "Nama", "Biaya", "Dapat dikurangkan", "Status", "Keterangan/alasan", "Catatan", "Jumlah bukti"],
          [[e["date"], e["category"], e["name"], e["amount"], e["deductible"], STATUS_ID.get(e["status"], e["status"]),
            e["reason"], e["note"], len(e["proofs"])] for e in st["expenses"]],
          [12, 14, 28, 14, 16, 22, 80, 30, 10])
    for w in (ws2, ws3):
        for row in w.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value, int) and c.value > 3000:
                    c.number_format = '#,##0'
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"laporan_pajak_{s['tax_year']}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    url = f"http://127.0.0.1:{port}"
    print(f"Berjalan di {url}  (data tersimpan di {DATA_DIR})\nTekan Ctrl+C untuk berhenti.", flush=True)
    if not os.environ.get("PAJAK_NO_BROWSER"):
        threading.Timer(1.0, webbrowser.open, args=(url,)).start()
    try:
        app.run(host="127.0.0.1", port=port, debug=False)
    except OSError as e:
        sys.exit(f"Port {port} dipakai program lain. Jalankan dengan port lain: PORT=5001 ./app.py ({e})")
