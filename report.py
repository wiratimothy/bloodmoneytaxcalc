"""Laporan PDF A4 portrait: ringkasan, daftar transaksi, dan lampiran bukti (1 transaksi per halaman,
gambar bukti di ~30% bagian bawah halaman)."""
import datetime as dt
import io
import os
from xml.sax.saxutils import escape

from PIL import Image, ImageOps
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.platypus import (BaseDocTemplate, Flowable, Frame, FrameBreak, NextPageTemplate, PageBreak,
                                PageTemplate, Paragraph, Spacer, Table, TableStyle)

W, H = A4
MARGIN = 42.5                       # 15 mm
CONTENT_W = W - 2 * MARGIN
ZONE_TOP = 0.32 * H                 # zona bukti: ~30% bawah halaman
ZONE_BOTTOM = 34
INK, MUTED, LINE = colors.HexColor("#1d2327"), colors.HexColor("#5d676d"), colors.HexColor("#c9c6bc")
ACCENT, SOFT = colors.HexColor("#1f5f5b"), colors.HexColor("#f1efe9")

STATUS_ID = {"taxed": "Kena pajak", "partial": "Sebagian kena pajak", "untaxed": "Tidak kena pajak",
             "nonobject": "Bukan objek pajak", "outofyear": "Di luar tahun pajak", "zero": "Rp0",
             "deductible": "Dapat dikurangkan", "asset": "Disusutkan (aset)", "no": "Tidak dapat dikurangkan"}
FONTS = [
    ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
    ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
]
_font_state = {}


def _setup_fonts():
    if _font_state:
        return _font_state
    for reg, bold in FONTS:
        if os.path.exists(reg) and os.path.exists(bold):
            try:
                pdfmetrics.registerFont(TTFont("AppFont", reg))
                pdfmetrics.registerFont(TTFont("AppFont-Bold", bold))
                _font_state.update(reg="AppFont", bold="AppFont-Bold", unicode=True)
                return _font_state
            except Exception:  # font rusak: coba berikutnya
                pass
    _font_state.update(reg="Helvetica", bold="Helvetica-Bold", unicode=False)
    return _font_state


def T(s, limit=None):
    """Teks aman untuk PDF + escape untuk Paragraph."""
    s = "" if s is None else str(s)
    if limit and len(s) > limit:
        s = s[:limit - 1].rstrip() + "…"
    if not _setup_fonts()["unicode"]:
        s = s.replace("≥", ">=").replace("…", "...").encode("cp1252", "replace").decode("cp1252")
    return escape(s)


def rp(n):
    n = int(round(n or 0))
    return ("-" if n < 0 else "") + "Rp" + "{:,}".format(abs(n)).replace(",", ".")


def first_sentence(t):
    i = (t or "").find(". ")
    return t if i < 0 else t[:i + 1]


# ------------------------------------------------------------------ gambar bukti
def load_proof_image(path, filename):
    """Kembalikan (bytes JPEG, None) atau (None, pesan)."""
    ext = os.path.splitext(filename)[1].lower()
    try:
        if ext == ".pdf":
            try:
                import pypdfium2 as pdfium
            except ImportError:
                return None, "Bukti berupa PDF; pasang pypdfium2 agar halaman pertamanya tampil."
            doc = pdfium.PdfDocument(path)
            img = doc[0].render(scale=1.8).to_pil()
        else:
            if ext == ".heic":
                try:
                    import pillow_heif
                    pillow_heif.register_heif_opener()
                except ImportError:
                    return None, "Format HEIC: pasang pillow-heif atau konversi ke JPG."
            img = Image.open(path)
            img = ImageOps.exif_transpose(img)
        if img.mode in ("RGBA", "LA", "P"):
            img = img.convert("RGBA")
            bg = Image.new("RGB", img.size, "white")
            bg.paste(img, mask=img.split()[-1])
            img = bg
        else:
            img = img.convert("RGB")
        img.thumbnail((1700, 1700))
        buf = io.BytesIO()
        img.save(buf, "JPEG", quality=84)
        return buf.getvalue(), None
    except Exception as e:  # file rusak
        return None, f"Gambar tidak bisa dibuka ({type(e).__name__})."


class ProofZone(Flowable):
    """Menggambar 1-3 gambar bukti berdampingan di dalam zona bawah halaman."""

    def __init__(self, items, placeholder=False):
        super().__init__()
        self.items, self.placeholder = items, placeholder  # items: [(jpeg_bytes|None, filename, pesan|None)]

    def wrap(self, aw, ah):
        self.width, self.height = aw, ah
        return aw, ah

    def draw(self):
        c, f = self.canv, _setup_fonts()
        w, h = self.width, self.height
        if not self.items:
            c.setStrokeColor(LINE); c.setDash(3, 3); c.rect(0, 0, w, h, stroke=1, fill=0); c.setDash()
            c.setFillColor(MUTED); c.setFont(f["reg"], 10)
            c.drawCentredString(w / 2, h / 2, "Belum ada bukti gambar untuk transaksi ini")
            return
        n, gap, cap = len(self.items), 10, 16
        cw, ch = (w - gap * (n - 1)) / n, h - cap
        for i, (data, name, msg) in enumerate(self.items):
            x0 = i * (cw + gap)
            c.setStrokeColor(LINE); c.setLineWidth(0.6); c.rect(x0, cap, cw, ch, stroke=1, fill=0)
            if data:
                ir = ImageReader(io.BytesIO(data))
                iw, ih = ir.getSize()
                sc = min((cw - 8) / iw, (ch - 8) / ih)
                dw, dh = iw * sc, ih * sc
                c.drawImage(ir, x0 + (cw - dw) / 2, cap + (ch - dh) / 2, dw, dh)
            else:
                p = Paragraph(T(msg or "Bukti tidak dapat ditampilkan."), ParagraphStyle(
                    "m", fontName=f["reg"], fontSize=8, textColor=MUTED, alignment=1, leading=10))
                _, ph = p.wrap(cw - 16, ch)
                p.drawOn(c, x0 + 8, cap + (ch - ph) / 2)
            c.setFillColor(MUTED); c.setFont(f["reg"], 7)
            label = name if len(name) <= 48 else name[:45] + "..."
            c.drawCentredString(x0 + cw / 2, 4, T_plain(label))


def T_plain(s):
    if not _setup_fonts()["unicode"]:
        s = s.encode("cp1252", "replace").decode("cp1252")
    return s


class SplitBar(Flowable):
    def __init__(self, parts, width, height=16):
        super().__init__()
        self.parts, self.width, self.height = parts, width, height  # [(nilai, warna)]

    def wrap(self, aw, ah):
        return self.width, self.height

    def draw(self):
        total = sum(v for v, _ in self.parts) or 1
        x = 0
        for v, col in self.parts:
            w = self.width * v / total
            if w > 0:
                self.canv.setFillColor(col); self.canv.rect(x, 0, w, self.height, stroke=0, fill=1)
            x += w


class NumberedCanvas(rl_canvas.Canvas):
    footer = ""

    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self._saved = []

    def showPage(self):
        self._saved.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        n = len(self._saved)
        for st in self._saved:
            self.__dict__.update(st)
            f = _setup_fonts()
            self.setFont(f["reg"], 7.5); self.setFillColor(MUTED)
            self.drawCentredString(W / 2, 16, T_plain(f"{self.footer}  ·  Halaman {self._pageNumber} dari {n}"))
            super().showPage()
        super().save()


# ------------------------------------------------------------------ pembangun laporan
def build_report(state, proof_path, scope=("expense", "income"), include_missing=False, now=None):
    """state: hasil build_state(); proof_path(pid) -> path file bukti atau None."""
    f = _setup_fonts()
    now = now or dt.datetime.now()
    s, st = state["summary"], state["settings"]
    year = s["tax_year"]

    base = dict(fontName=f["reg"], textColor=INK)
    sty = {
        "title": ParagraphStyle("title", fontName=f["bold"], fontSize=17, leading=21, textColor=INK, spaceAfter=2),
        "sub": ParagraphStyle("sub", fontSize=9, leading=12, textColor=MUTED, **{k: v for k, v in base.items() if k != "textColor"}),
        "h2": ParagraphStyle("h2", fontName=f["bold"], fontSize=11, leading=14, textColor=ACCENT, spaceBefore=12, spaceAfter=5),
        "body": ParagraphStyle("body", fontSize=9, leading=12.5, **base),
        "small": ParagraphStyle("small", fontSize=7, leading=9, **base),
        "smallm": ParagraphStyle("smallm", fontName=f["reg"], fontSize=7, leading=9, textColor=MUTED),
        "tag": ParagraphStyle("tag", fontName=f["bold"], fontSize=8, leading=10, textColor=ACCENT),
        "etitle": ParagraphStyle("etitle", fontName=f["bold"], fontSize=15, leading=19, textColor=INK, spaceAfter=4),
        "lbl": ParagraphStyle("lbl", fontName=f["bold"], fontSize=8.5, leading=11, textColor=MUTED),
        "val": ParagraphStyle("val", fontSize=9.5, leading=12.5, **base),
        "right": ParagraphStyle("right", fontSize=7, leading=9, alignment=2, **base),
    }
    P = lambda text, style="small": Paragraph(T(text), sty[style])
    PR = lambda text: Paragraph(T(text), sty["right"])

    def grid(extra=()):
        return TableStyle([
            ("FONTNAME", (0, 0), (-1, -1), f["reg"]), ("FONTSIZE", (0, 0), (-1, -1), 7),
            ("BACKGROUND", (0, 0), (-1, 0), ACCENT), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), f["bold"]), ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LINEBELOW", (0, 0), (-1, -1), 0.3, LINE), ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3), ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3),
            *extra])

    def hdr(labels, right=()):
        return [Paragraph(T(l), ParagraphStyle("th", fontName=f["bold"], fontSize=7, leading=9, textColor=colors.white,
                                               alignment=2 if i in right else 0)) for i, l in enumerate(labels)]

    story = []
    # ---------------- halaman ringkasan
    story += [Paragraph(T(f"Laporan Perhitungan PPh Orang Pribadi"), sty["title"]),
              Paragraph(T(f"Tahun pajak {year}  ·  Status PTKP {s['ptkp_status']}  ·  Dibuat {now.strftime('%d-%m-%Y %H:%M')}"), sty["sub"]),
              Paragraph(T("Perhitungan dengan pembukuan (biaya nyata), bukan NPPN. Alat bantu, bukan nasihat pajak."), sty["sub"]),
              Spacer(1, 10), Paragraph("Ringkasan", sty["h2"])]
    rows = [("Penghasilan bruto (kena pajak)", rp(s["gross"])), ("Penghasilan bukan objek pajak", rp(s["nonobject"])),
            (f"PTKP {s['ptkp_status']}", rp(s["ptkp"])), ("Biaya yang dapat dikurangkan", rp(s["deductible"])),
            ("Penghasilan kena pajak (PKP)", rp(s["pkp"])), ("PPh terutang setahun", rp(s["tax"])),
            ("Kredit pajak (sudah dipotong/dibayar)", rp(s["credit"])), ("PPh kurang / (lebih) bayar", rp(s["payable"])),
            ("Bersih setelah pajak", rp(s["net_after_tax"])), ("Tarif efektif terhadap bruto", f"{s['effective_rate'] * 100:.2f}%")]
    t = Table([[Paragraph(T(a), sty["body"]), Paragraph(T(b), ParagraphStyle("v", parent=sty["body"], alignment=2, fontName=f["bold"]))] for a, b in rows],
              colWidths=[CONTENT_W * 0.62, CONTENT_W * 0.38])
    t.setStyle(TableStyle([("LINEBELOW", (0, 0), (-1, -1), 0.3, LINE), ("BACKGROUND", (0, 5), (-1, 5), SOFT),
                           ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
    sp = s["split"]
    story += [t, Spacer(1, 10), Paragraph("Dari penghasilan bruto, berapa yang kena pajak?", sty["h2"]),
              SplitBar([(sp["ptkp"], colors.HexColor("#365b8a")), (sp["cost"], colors.HexColor("#2c6e49")),
                        (sp["taxable"], colors.HexColor("#8a5a00"))], CONTENT_W), Spacer(1, 4),
              Paragraph(T(f"Biru: tertutup PTKP {rp(sp['ptkp'])}   ·   Hijau: tertutup biaya {rp(sp['cost'])}   ·   "
                          f"Cokelat: kena pajak (PKP) {rp(sp['taxable'])}"), sty["smallm"])]
    brk = [hdr(["Lapisan PKP", "Tarif", "Dasar", "Pajak"], right=(1, 2, 3))]
    for b in s["brackets"]:
        if b["base"] > 0:
            brk.append([P(f"{rp(b['from'])} – {rp(b['to']) if b['to'] else 'ke atas'}"), PR(f"{b['rate'] * 100:g}%"), PR(rp(b["base"])), PR(rp(b["tax"]))])
    if len(brk) > 1:
        bt = Table(brk, colWidths=[CONTENT_W * .46, CONTENT_W * .12, CONTENT_W * .21, CONTENT_W * .21])
        bt.setStyle(grid()); story += [Paragraph("Pajak per lapisan tarif (Pasal 17)", sty["h2"]), bt]
    cats = [hdr(["Kategori biaya", "Transaksi", "Total", "Dikurangkan"], right=(1, 2, 3))]
    for c in s["cost_by_category"]:
        cats.append([P(c["category"]), PR(str(c["n"])), PR(rp(c["total"])), PR(rp(c["deductible"]))])
    cats.append([P("Total"), PR(""), PR(rp(s["expense_total"])), PR(rp(s["deductible"]))])
    ct = Table(cats, colWidths=[CONTENT_W * .40, CONTENT_W * .14, CONTENT_W * .23, CONTENT_W * .23])
    ct.setStyle(grid([("FONTNAME", (0, len(cats) - 1), (-1, len(cats) - 1), f["bold"]), ("BACKGROUND", (0, len(cats) - 1), (-1, len(cats) - 1), SOFT)]))
    story += [Paragraph("Biaya per kategori", sty["h2"]), ct]
    story.append(Paragraph("Status bukti", sty["h2"]))
    n_exp_deduct = sum(1 for e in state["expenses"] if e["status"] in ("deductible", "partial", "asset"))
    story.append(Paragraph(T(f"{n_exp_deduct - s['unproven_count']} dari {n_exp_deduct} biaya yang dikurangkan sudah memiliki bukti. "
                             f"{s['unproven_count']} biaya ({rp(s['unproven_amount'])}) belum memiliki bukti. "
                             "Simpan dokumen pendukung selama 10 tahun."), sty["body"]))
    story.append(Paragraph(T("Cara alokasi: penghasilan dialokasikan berurutan menurut tanggal; lebih dulu tertutup PTKP, lalu biaya, "
                             "sisanya kena pajak. Penghasilan yang tertutup PTKP/biaya tetap wajib dilaporkan di SPT Tahunan."), sty["smallm"]))

    # ---------------- daftar penghasilan
    story += [PageBreak(), Paragraph("Daftar penghasilan", sty["h2"])]
    inc = [hdr(["Tanggal", "Sumber", "Jumlah", "Tertutup PTKP", "Tertutup biaya", "Kena pajak", "Pajak", "Bukti", "Status"], right=(2, 3, 4, 5, 6))]
    spans, extra = [], []
    for i in state["incomes"]:
        inc.append([P(i["date"] or "—"), P(i["category"]), PR(rp(i["amount"])), PR(rp(i["untaxed_ptkp"])), PR(rp(i["untaxed_cost"])),
                    PR(rp(i["taxable"])), PR(rp(i["tax"])), P(str(len(i["proofs"])) if i["proofs"] else "–"), P(STATUS_ID.get(i["status"], i["status"]))])
        r = len(inc)
        txt = i["reason"] + (f" Catatan: {i['note']}" if i["note"] else "")
        inc.append([Paragraph(T(txt, 420), sty["smallm"])] + [""] * 8)
        spans.append(("SPAN", (0, r), (-1, r))); extra += [("TOPPADDING", (0, r), (-1, r), 0), ("LINEBELOW", (0, r - 1), (-1, r - 1), 0, colors.white)]
    inc.append([P("Total"), P(""), PR(rp(sum(i["amount"] for i in state["incomes"]))), PR(rp(sum(i["untaxed_ptkp"] for i in state["incomes"]))),
                PR(rp(sum(i["untaxed_cost"] for i in state["incomes"]))), PR(rp(sum(i["taxable"] for i in state["incomes"]))),
                PR(rp(sum(i["tax"] for i in state["incomes"]))), P(""), P("")])
    it = Table(inc, colWidths=[50, 58, 64, 64, 58, 64, 54, 30, 68], repeatRows=1)
    it.setStyle(grid(spans + extra + [("FONTNAME", (0, len(inc) - 1), (-1, len(inc) - 1), f["bold"]), ("BACKGROUND", (0, len(inc) - 1), (-1, len(inc) - 1), SOFT)]))
    story.append(it)

    # ---------------- daftar biaya
    story += [PageBreak(), Paragraph("Daftar biaya dan keterangannya", sty["h2"])]
    ex = [hdr(["Tanggal", "Kategori", "Nama", "Biaya", "Dikurangkan", "Status", "Bukti", "Keterangan"], right=(3, 4))]
    for e in state["expenses"]:
        why = e["reason_short"] + (f" Dasar: {first_sentence(e['basis'])}" if e["basis"] else "") + (f" Catatan: {e['note']}" if e["note"] else "")
        ex.append([P(e["date"] or "—"), P(e["category"]), P(e["name"]), PR(rp(e["amount"])), PR(rp(e["deductible"])),
                   P("Dikurangkan sebagian" if e["status"] == "partial" else STATUS_ID.get(e["status"], e["status"])),
                   P(str(len(e["proofs"])) if e["proofs"] else ("tidak ada" if e["needs_proof"] else "–")),
                   Paragraph(T(why, 330), sty["smallm"])])
    cnt = [e for e in state["expenses"] if e["status"] not in ("outofyear", "zero")]
    ex.append([P("Total"), P(""), P(""), PR(rp(sum(e["amount"] for e in cnt))), PR(rp(sum(e["deductible"] for e in cnt))), P(""), P(""), P("")])
    et = Table(ex, colWidths=[50, 46, 58, 56, 60, 56, 28, 156], repeatRows=1)
    et.setStyle(grid([("FONTNAME", (0, len(ex) - 1), (-1, len(ex) - 1), f["bold"]), ("BACKGROUND", (0, len(ex) - 1), (-1, len(ex) - 1), SOFT)]))
    story.append(et)

    # ---------------- lampiran bukti: 1 transaksi per halaman, gambar di zona bawah
    ev = []
    if "expense" in scope:
        ev += [("Biaya", e) for e in state["expenses"] if e["status"] in ("deductible", "partial", "asset")]
    if "income" in scope:
        ev += [("Penghasilan", i) for i in state["incomes"] if i["status"] in ("taxed", "partial", "untaxed", "nonobject")]
    ev.sort(key=lambda x: (x[0] != "Biaya", x[1]["date"] or "9999", x[1]["id"]))
    if not include_missing:
        ev = [x for x in ev if x[1]["proofs"]]
    pages = []
    for kind, it_ in ev:
        files = [(p, proof_path(p["id"])) for p in it_["proofs"]]
        chunks = [files[i:i + 3] for i in range(0, len(files), 3)] or [[]]
        for ci, ch in enumerate(chunks):
            pages.append((kind, it_, ch, ci, len(chunks)))
    total = len(pages)
    ev_start = len(story)
    for n, (kind, it_, ch, ci, nch) in enumerate(pages, 1):
        isb = kind == "Biaya"
        title = f"{it_['category']}: {it_['name']}" if isb and it_["name"] else it_["category"]
        story += [Paragraph(T(f"LAMPIRAN BUKTI {n} DARI {total}  ·  {kind.upper()}" + (f"  ·  lanjutan {ci + 1}/{nch}" if nch > 1 else "")), sty["tag"]),
                  Spacer(1, 3), Paragraph(T(title), sty["etitle"])]
        facts = [("Tanggal", it_["date"] or "—"), ("Jumlah transaksi", rp(it_["amount"]))]
        if isb:
            facts += [("Dapat dikurangkan", f"{rp(it_['deductible'])} ({it_['pct']:g}%)"), ("Status", "Dikurangkan sebagian" if it_["status"] == "partial" else STATUS_ID.get(it_["status"], it_["status"]))]
        else:
            facts += [("Tertutup PTKP", rp(it_["untaxed_ptkp"])), ("Tertutup biaya", rp(it_["untaxed_cost"])), ("Kena pajak", rp(it_["taxable"])),
                      ("Pajak atas transaksi ini", rp(it_["tax"])), ("Status", STATUS_ID.get(it_["status"], it_["status"]))]
        ft = Table([[Paragraph(T(a), sty["lbl"]), Paragraph(T(b), sty["val"])] for a, b in facts], colWidths=[CONTENT_W * .30, CONTENT_W * .70])
        ft.setStyle(TableStyle([("LINEBELOW", (0, 0), (-1, -1), 0.3, LINE), ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
        story += [ft, Spacer(1, 8), Paragraph("Keterangan dan alasan", sty["lbl"]),
                  Paragraph(T(it_["reason_short"] if isb else it_["reason"], 700), sty["body"])]
        if isb and it_["basis"]:
            story += [Spacer(1, 4), Paragraph("Dasar aturan", sty["lbl"]), Paragraph(T(it_["basis"], 700), sty["body"])]
        if it_["note"]:
            story += [Spacer(1, 4), Paragraph("Catatan", sty["lbl"]), Paragraph(T(it_["note"], 500), sty["body"])]
        items = []
        for p, path in ch:
            if path and os.path.exists(path):
                data, msg = load_proof_image(path, p["filename"])
            else:
                data, msg = None, "File bukti tidak ditemukan di komputer."
            items.append((data, p["filename"], msg))
        story += [FrameBreak(), ProofZone(items)]
        story += [NextPageTemplate("ev" if n < total else "main"), PageBreak()] if n < total else []
    if total:  # peralihan dari halaman laporan ke template lampiran
        story[ev_start:ev_start] = [NextPageTemplate("ev"), PageBreak()]

    # ---------------- dokumen
    buf = io.BytesIO()
    doc = BaseDocTemplate(buf, pagesize=A4, leftMargin=MARGIN, rightMargin=MARGIN, topMargin=MARGIN, bottomMargin=MARGIN,
                          title=f"Laporan PPh OP {year}", author="Kalkulator Pajak Freelance")

    def deco(canv, _doc, ev_page):
        canv.saveState()
        canv.setStrokeColor(ACCENT); canv.setLineWidth(1.2); canv.line(MARGIN, H - 30, W - MARGIN, H - 30)
        canv.setFont(f["reg"], 7.5); canv.setFillColor(MUTED)
        canv.drawString(MARGIN, H - 26, T_plain(f"Laporan PPh Orang Pribadi — Tahun Pajak {year}"))
        if ev_page:
            canv.setStrokeColor(LINE); canv.setDash(4, 3); canv.line(MARGIN, ZONE_TOP + 4, W - MARGIN, ZONE_TOP + 4); canv.setDash()
            canv.setFillColor(ACCENT); canv.setFont(f["bold"], 8)
            canv.drawString(MARGIN, ZONE_TOP + 9, "BUKTI TRANSAKSI")
        canv.restoreState()

    main_frame = Frame(MARGIN, 34, CONTENT_W, H - 34 - 48, id="m", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    top_frame = Frame(MARGIN, ZONE_TOP + 22, CONTENT_W, H - 48 - ZONE_TOP - 22, id="t", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    zone_frame = Frame(MARGIN, ZONE_BOTTOM, CONTENT_W, ZONE_TOP - ZONE_BOTTOM, id="z", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    doc.addPageTemplates([PageTemplate("main", [main_frame], onPage=lambda c, d: deco(c, d, False)),
                          PageTemplate("ev", [top_frame, zone_frame], onPage=lambda c, d: deco(c, d, True))])

    class _Canvas(NumberedCanvas):
        footer = f"Tahun pajak {year}  ·  {st['ptkp_status']}"
    doc.build(story, canvasmaker=_Canvas)
    return buf.getvalue()
