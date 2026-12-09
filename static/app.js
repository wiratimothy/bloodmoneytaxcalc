"use strict";
const $ = (s) => document.querySelector(s);
const fmt = (n) => (n < 0 ? "-" : "") + "Rp" + new Intl.NumberFormat("id-ID").format(Math.abs(Math.round(n || 0)));
const fmtDate = (d) => (d ? d : "—");

function h(tag, props, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (v === null || v === undefined || v === false) continue;
    if (k === "class") el.className = v;
    else if (k.startsWith("on")) el.addEventListener(k.slice(2), v);
    else if (k in el && k !== "list") el[k] = v;
    else el.setAttribute(k, v === true ? "" : v);
  }
  const add = (c) => {
    if (c === null || c === undefined || c === false) return;
    if (Array.isArray(c)) return c.forEach(add);
    el.append(c instanceof Node ? c : document.createTextNode(String(c)));
  };
  kids.forEach(add);
  return el;
}

async function api(path, opts = {}) {
  const res = await fetch(path, opts);
  let data = {};
  try { data = await res.json(); } catch (_) { /* bukan JSON */ }
  if (!res.ok) throw new Error(data.error || `Gagal (${res.status})`);
  return data;
}
const send = (method, path, body) => api(path, { method, headers: { "Content-Type": "application/json" }, body: JSON.stringify(body || {}) });
const post = (path, body) => send("POST", path, body);

let S = null, tab = "ringkasan", importWarnings = [];
const filt = { inc: { status: "", q: "" }, exp: { status: "", cat: "", q: "", noproof: false } };

let toastTimer;
function toast(msg, ms = 4500) {
  const t = $("#toast");
  t.textContent = msg; t.hidden = false;
  clearTimeout(toastTimer); toastTimer = setTimeout(() => (t.hidden = true), ms);
}

async function load() { S = await api("/api/state"); render(); }

// ------------------------------------------------------------ upload excel
async function uploadExcel(file) {
  if (!file) return;
  const fd = new FormData(); fd.append("file", file);
  try {
    const r = await api("/api/upload", { method: "POST", body: fd });
    importWarnings = r.warnings || [];
    const parts = [`${r.added} baru`, `${r.kept} tetap`];
    if (r.changed) parts.push(`${r.changed} jumlah berubah`);
    if (r.skipped_duplicates) parts.push(`${r.skipped_duplicates} dilewati karena sudah ada sebagai entri manual yang identik`);
    if (r.removed) parts.push(`${r.removed} tidak ada lagi di Excel, disembunyikan` + (r.removed_with_proofs ? ` (${r.removed_with_proofs} punya bukti yang tetap tersimpan)` : ""));
    toast("Excel diproses: " + parts.join(", ") + ". Entri manual, catatan, dan bukti dipertahankan.", 10000);
    tab = "ringkasan";
    await load();
  } catch (e) { toast(e.message, 7000); }
}
$("#addBtn").addEventListener("click", () => openAdd(tab === "penghasilan" ? "income" : "expense"));
$("#pdfBtn").addEventListener("click", () => { if (S && S.has_data) openPdf(); else toast("Belum ada data untuk dilaporkan."); });
$("#excelInput").addEventListener("change", (e) => { uploadExcel(e.target.files[0]); e.target.value = ""; });
// ------------------------------------------------------------ bukti: seret-lepas & tempel (Cmd/Ctrl+V)
const IMG_OK = /\.(pdf|png|jpe?g|webp|gif|heic)$/i;
let hoverProof = null;   // transaksi di bawah kursor pada kolom Bukti (target tempel)
const stamp = () => new Date().toISOString().replace(/[-:T]/g, "").slice(0, 14).replace(/^(\d{8})(\d{6})$/, "$1-$2");
function toProofFiles(list) {
  return [...list].filter((f) => f && (f.type.startsWith("image/") || f.type === "application/pdf" || IMG_OK.test(f.name))).map((f, i) => {
    if (f.name && !/^image\.\w+$/i.test(f.name)) return f;                       // nama asli (mis. Screenshot ...png)
    const ext = (f.type.split("/")[1] || "png").replace("jpeg", "jpg");
    return new File([f], `tempel-${stamp()}${i ? "-" + (i + 1) : ""}.${ext}`, { type: f.type });
  });
}
async function uploadProofs(kind, id, files, via) {
  const fs = toProofFiles(files);
  if (!fs.length) { toast("Tidak ada gambar/PDF yang bisa dipakai sebagai bukti."); return; }
  const fd = new FormData(); fs.forEach((f) => fd.append("files", f));
  try {
    const r = await api(`/api/tx/${id}/proofs`, { method: "POST", body: fd });
    const item = [...S.incomes, ...S.expenses].find((x) => x.id === id);
    const label = item ? `${item.category}${item.name ? ": " + item.name : ""} (${fmtDate(item.date)})` : "transaksi";
    toast(r.errors?.length ? r.errors.join(" ") : `${r.saved} bukti ${via} ke ${label}.`, 6000);
  } catch (e) { toast(e.message, 7000); }
  await load();
  if ($("#modal").open && current && current.id === id) openTx(current.kind, id);
}
const dropTarget = (e) => {
  if ($("#modal").open) return e.target.closest("#modal") && current ? { kind: current.kind, id: current.id } : null;
  const tr = e.target.closest && e.target.closest("tr[data-tx]");
  return tr ? { kind: tr.dataset.kind, id: tr.dataset.tx } : null;
};
let overEl = null;
const setOver = (el) => { if (overEl !== el) { overEl?.classList.remove("proof-over"); overEl = el; el?.classList.add("proof-over"); } };
addEventListener("dragover", (e) => {
  e.preventDefault();   // jangan biarkan browser membuka file yang dijatuhkan
  const t = dropTarget(e);
  setOver(t ? (e.target.closest("#modal .proofzone") || e.target.closest("tr[data-tx]")) : null);
});
addEventListener("dragleave", (e) => { if (!e.relatedTarget) setOver(null); });
addEventListener("drop", (e) => {
  e.preventDefault(); setOver(null);
  const files = e.dataTransfer.files;
  const t = dropTarget(e);
  if (t) { uploadProofs(t.kind, t.id, files, "diunggah"); return; }
  if ($("#modal").open) return;
  const f = files[0];
  if (f && /\.xlsx?m?$/i.test(f.name)) uploadExcel(f);
});
addEventListener("paste", (e) => {
  const files = [...(e.clipboardData?.files || [])].filter((f) => f.type.startsWith("image/") || f.type === "application/pdf");
  if (!files.length) return;                                   // teks biasa: biarkan perilaku normal
  const t = $("#modal").open ? (current ? { kind: current.kind, id: current.id } : null) : hoverProof;
  if (!t) { toast("Untuk menempel bukti: buka transaksi, atau arahkan kursor ke kolom Bukti barisnya lalu tekan ⌘V / Ctrl+V."); return; }
  e.preventDefault();
  uploadProofs(t.kind, t.id, files, "ditempel");
});
document.addEventListener("mouseover", (e) => {
  const td = e.target.closest && e.target.closest("td.proofcell");
  const tr = td && td.closest("tr[data-tx]");
  hoverProof = tr ? { kind: tr.dataset.kind, id: tr.dataset.tx } : null;
});

// ------------------------------------------------------------ komponen kecil
const STATUS = {
  taxed: "Kena pajak", partial: "Sebagian kena pajak", untaxed: "Tidak kena pajak", nonobject: "Bukan objek pajak",
  outofyear: "Di luar tahun pajak", zero: "Rp0", deductible: "Dapat dikurangkan", asset: "Disusutkan (aset)", no: "Tidak dapat dikurangkan",
};
const badge = (st, kind) => h("span", { class: "badge b-" + st }, kind === "expense" && st === "partial" ? "Dikurangkan sebagian" : STATUS[st] || st);
const firstSentence = (t) => { const i = (t || "").indexOf(". "); return i < 0 ? (t || "") : t.slice(0, i + 1); };

function proofBtn(item, kind) {
  const n = item.proofs.length;
  const needs = item.needs_proof;
  const cls = n ? "proof ok" : needs ? "proof none" : "proof na";
  return h("button", { class: cls, title: "Kelola bukti. Seret gambar ke baris ini, atau arahkan kursor ke sini lalu tekan ⌘V untuk menempel", onclick: (e) => { e.stopPropagation(); openTx(kind, item.id); } },
    n ? `📎 ${n}` : needs ? "Belum ada" : "+ bukti");
}

const manualTag = (x) => (x.manual ? h("span", { class: "badge b-nonobject", style: "margin-left:6px" }, "manual")
  : (x.edited && x.edited.length ? h("span", { class: "badge b-nonobject", style: "margin-left:6px" }, "diedit") : null));
function th(label, num) { return h("th", { class: num ? "num" : "" }, label); }
function td(content, cls = "") { return h("td", { class: cls }, content); }

// ------------------------------------------------------------ render utama
function render() {
  $("#yearChip").textContent = `Tahun pajak ${S.settings.tax_year}`;
  const tabs = [["ringkasan", "Ringkasan"], ["penghasilan", `Penghasilan (${S.summary.income_count})`],
                ["biaya", `Biaya & keterangan (${S.summary.expense_count})`], ["pengaturan", "Pengaturan & proyek"]];
  $("#tabs").replaceChildren(...tabs.map(([id, label]) =>
    h("button", { class: "tab", role: "tab", "aria-selected": String(tab === id), onclick: () => { tab = id; render(); } }, label)));
  const view = $("#view");
  if (!S.has_data && tab !== "pengaturan") return view.replaceChildren(emptyState());
  view.replaceChildren(({ ringkasan: viewSummary, penghasilan: viewIncome, biaya: viewExpense, pengaturan: viewSettings })[tab]());
}

function emptyState() {
  return h("div", { class: "drop" },
    h("h2", {}, "Unggah Excel penghasilan & biaya Anda"),
    h("p", {}, "Tarik file .xlsx ke sini atau klik tombol “Unggah Excel” di kanan atas."),
    h("p", { class: "note" }, "Format yang dikenali: sheet penghasilan dengan kolom ", h("code", {}, "DATE · Source · AMT"),
      " dan sheet biaya dengan kolom ", h("code", {}, "tanggal · Kategori · Nama · Biaya"),
      ". Kolom lain (mis. GROSS TOTAL) diabaikan karena dihitung ulang. Satuan angka bisa diatur di Pengaturan (default: ribu rupiah)."),
    h("div", { class: "filters", style: "justify-content:center" },
      h("label", { class: "btn primary", for: "excelInput" }, "Pilih file Excel"),
      h("button", { class: "btn", onclick: () => openAdd("income") }, "Atau tambah entri manual")),
    h("p", { class: "note" }, "Sudah punya file proyek (.pajakproj)? Buka lewat tab Pengaturan & proyek."));
}

// ------------------------------------------------------------ ringkasan
function viewSummary() {
  const s = S.summary;
  const frag = h("div", {});
  if (importWarnings.length) {
    frag.append(h("div", { class: "alert" }, `${importWarnings.length} peringatan saat impor:`,
      h("ul", {}, importWarnings.slice(0, 8).map((w) => h("li", {}, w)), importWarnings.length > 8 ? h("li", {}, `…dan ${importWarnings.length - 8} lainnya`) : null)));
  }
  if (s.unproven_count) {
    frag.append(h("div", { class: "alert bad" },
      `${s.unproven_count} biaya yang Anda kurangkan (${fmt(s.unproven_amount)}) belum punya bukti. Tanpa bukti, biaya bisa ditolak saat pemeriksaan. `,
      h("button", { class: "btn small", onclick: () => { tab = "biaya"; filt.exp.noproof = true; render(); } }, "Lihat biaya tanpa bukti")));
  }
  const card = (label, value, cls = "") => h("div", { class: "card " + cls }, h("div", { class: "label" }, label), h("div", { class: "value" }, value));
  frag.append(h("div", { class: "cards" },
    card("Penghasilan bruto (kena pajak)", fmt(s.gross)),
    card(`PTKP ${s.ptkp_status}`, fmt(s.ptkp)),
    card("Biaya dapat dikurangkan", fmt(s.deductible)),
    card("Penghasilan kena pajak (PKP)", fmt(s.pkp)),
    card("PPh terutang setahun", fmt(s.tax), "hero"),
    card(s.credit ? "Kurang/(lebih) bayar" : "Bersih setelah pajak", fmt(s.credit ? s.payable : s.net_after_tax))));

  const sp = s.split, tot = Math.max(1, sp.ptkp + sp.cost + sp.taxable);
  const pct = (v) => (v / tot * 100).toFixed(2) + "%";
  frag.append(h("div", { class: "panel" }, h("h2", {}, "Dari penghasilan bruto Anda, berapa yang kena pajak?"),
    h("div", { class: "bar" }, h("span", { class: "s-ptkp", style: `width:${pct(sp.ptkp)}` }),
      h("span", { class: "s-cost", style: `width:${pct(sp.cost)}` }), h("span", { class: "s-tax", style: `width:${pct(sp.taxable)}` })),
    h("div", { class: "legend" },
      h("span", {}, h("i", { style: "background:var(--info)" }), `Tertutup PTKP: ${fmt(sp.ptkp)}`),
      h("span", {}, h("i", { style: "background:var(--ok)" }), `Tertutup biaya: ${fmt(sp.cost)}`),
      h("span", {}, h("i", { style: "background:var(--warn)" }), `Kena pajak (PKP): ${fmt(sp.taxable)}`)),
    h("p", { class: "note" }, `Tarif efektif ${(s.effective_rate * 100).toFixed(2)}% dari penghasilan bruto. `,
      s.nonobject ? `Di luar angka ini ada penghasilan bukan objek pajak ${fmt(s.nonobject)} (tetap dilaporkan di SPT). ` : "",
      "Penghasilan yang tertutup PTKP/biaya tetap wajib dilaporkan di SPT Tahunan.")));

  const brk = h("table", {}, h("thead", {}, h("tr", {}, th("Lapisan PKP"), th("Tarif", 1), th("Dasar", 1), th("Pajak", 1))),
    h("tbody", {}, s.brackets.filter((b) => b.base > 0).map((b) => h("tr", {},
      td(`${fmt(b.from)} – ${b.to ? fmt(b.to) : "ke atas"}`), td(`${b.rate * 100}%`, "num"), td(fmt(b.base), "num"), td(fmt(b.tax), "num")))),
    h("tfoot", {}, h("tr", {}, td("Total"), td("", ""), td(fmt(s.pkp), "num"), td(fmt(s.tax), "num"))));
  const cat = h("table", {}, h("thead", {}, h("tr", {}, th("Kategori biaya"), th("Transaksi", 1), th("Total", 1), th("Dikurangkan", 1))),
    h("tbody", {}, s.cost_by_category.map((c) => h("tr", {}, td(c.category), td(c.n, "num"), td(fmt(c.total), "num"), td(fmt(c.deductible), "num")))),
    h("tfoot", {}, h("tr", {}, td("Total"), td(""), td(fmt(s.expense_total), "num"), td(fmt(s.deductible), "num"))));
  frag.append(h("div", { class: "grid2" },
    h("div", { class: "panel" }, h("h2", {}, "Pajak per lapisan tarif (Pasal 17)"), s.pkp ? brk : h("p", { class: "note" }, "PKP Rp0: tidak ada pajak terutang.")),
    h("div", { class: "panel" }, h("h2", {}, "Biaya per kategori"), s.cost_by_category.length ? cat : h("p", { class: "note" }, "Belum ada biaya."))));

  frag.append(h("p", { class: "note" },
    "Cara hitung: pajak dihitung atas total tahun pajak (pembukuan, bukan NPPN). Penghasilan dialokasikan berurutan menurut tanggal: " +
    "lebih dulu tertutup PTKP, lalu biaya, sisanya kena pajak. Perhitungan ini alat bantu, bukan nasihat pajak; " +
    "konfirmasikan hal yang meragukan ke KPP, Kring Pajak 1500200, atau konsultan pajak."));
  return frag;
}

// ------------------------------------------------------------ penghasilan
function viewIncome() {
  const f = filt.inc;
  const rows = S.incomes.filter((i) => (!f.status || i.status === f.status) &&
    (!f.q || (i.category + " " + i.reason + " " + i.note).toLowerCase().includes(f.q.toLowerCase())));
  const sum = (k) => rows.reduce((a, r) => a + r[k], 0);
  const filters = h("div", { class: "filters" },
    h("select", { onchange: (e) => { f.status = e.target.value; render(); } },
      h("option", { value: "" }, "Semua status"),
      ["taxed", "partial", "untaxed", "nonobject", "outofyear"].map((v) => h("option", { value: v, selected: f.status === v }, STATUS[v]))),
    h("input", { type: "search", placeholder: "Cari…", value: f.q, oninput: (e) => { f.q = e.target.value; const p = e.target.selectionStart; render(); const el = document.querySelector("input[type=search]"); el.focus(); el.setSelectionRange(p, p); } }),
    h("span", { class: "note" }, "Klik baris untuk mengubah jenis penghasilan, menambah catatan, dan mengunggah bukti."));
  const table = h("div", { class: "tablewrap" }, h("table", {},
    h("thead", {}, h("tr", {}, th("Tanggal"), th("Sumber"), th("Jumlah", 1), th("Tertutup PTKP", 1), th("Tertutup biaya", 1),
      th("Kena pajak", 1), th("Pajak", 1), th("Bersih", 1), th("Status"), th("Bukti"), th("Keterangan / alasan"))),
    h("tbody", {}, rows.map((i) => h("tr", { class: "clickable", "data-tx": i.id, "data-kind": "income", onclick: () => openTx("income", i.id) },
      td(fmtDate(i.date), "nowrap"), td([i.category, manualTag(i)], "nowrap"), td(fmt(i.amount), "num"), td(fmt(i.untaxed_ptkp), "num"), td(fmt(i.untaxed_cost), "num"),
      td(fmt(i.taxable), "num"), td(fmt(i.tax), "num"), td(fmt(i.net), "num"), td(badge(i.status)),
      td(proofBtn(i, "income"), "proofcell"), td([i.reason, i.note ? h("div", {}, "Catatan: " + i.note) : null], "reason")))),
    h("tfoot", {}, h("tr", {}, td("Total"), td(""), td(fmt(sum("amount")), "num"), td(fmt(sum("untaxed_ptkp")), "num"), td(fmt(sum("untaxed_cost")), "num"),
      td(fmt(sum("taxable")), "num"), td(fmt(sum("tax")), "num"), td(fmt(sum("net")), "num"), td(""), td(""), td("")))));
  return h("div", {}, filters, table);
}

// ------------------------------------------------------------ biaya
function viewExpense() {
  const f = filt.exp;
  const rows = S.expenses.filter((e) => (!f.status || e.status === f.status) && (!f.cat || e.category === f.cat) &&
    (!f.noproof || e.needs_proof) && (!f.q || (e.name + " " + e.category + " " + e.reason + " " + e.note).toLowerCase().includes(f.q.toLowerCase())));
  const cats = [...new Set(S.expenses.map((e) => e.category))];
  const filters = h("div", { class: "filters" },
    h("div", { class: "chips" },
      h("button", { class: "chipbtn", "aria-pressed": String(!f.cat), onclick: () => { f.cat = ""; render(); } }, "Semua"),
      cats.map((c) => h("button", { class: "chipbtn", "aria-pressed": String(f.cat === c), onclick: () => { f.cat = c; render(); } }, c))),
    h("select", { onchange: (e) => { f.status = e.target.value; render(); } },
      h("option", { value: "" }, "Semua status"),
      ["deductible", "partial", "asset", "no", "outofyear", "zero"].map((v) => h("option", { value: v, selected: f.status === v }, v === "partial" ? "Dikurangkan sebagian" : STATUS[v]))),
    h("button", { class: "chipbtn", "aria-pressed": String(f.noproof), onclick: () => { f.noproof = !f.noproof; render(); } }, "Hanya tanpa bukti"),
    h("input", { type: "search", placeholder: "Cari…", value: f.q, oninput: (e) => { f.q = e.target.value; const p = e.target.selectionStart; render(); const el = document.querySelector("input[type=search]"); el.focus(); el.setSelectionRange(p, p); } }));
  const tot = (k) => rows.filter((r) => !["outofyear", "zero"].includes(r.status)).reduce((a, r) => a + r[k], 0);
  const table = h("div", { class: "tablewrap" }, h("table", {},
    h("thead", {}, h("tr", {}, th("Tanggal"), th("Kategori"), th("Nama"), th("Biaya", 1), th("Dikurangkan", 1), th("Status"), th("Bukti"), th("Alasan / dasar"))),
    h("tbody", {}, rows.map((e) => h("tr", { class: "clickable", "data-tx": e.id, "data-kind": "expense", onclick: () => openTx("expense", e.id) },
      td(fmtDate(e.date), "nowrap"), td(e.category), td([e.name, manualTag(e)]), td(fmt(e.amount), "num"), td(fmt(e.deductible), "num"), td(badge(e.status, "expense")),
      td(proofBtn(e, "expense"), "proofcell"), td([e.reason_short, e.basis ? h("div", {}, "Dasar: " + firstSentence(e.basis)) : null, e.note ? h("div", {}, "Catatan: " + e.note) : null], "reason")))),
    h("tfoot", {}, h("tr", {}, td("Total"), td(""), td(""), td(fmt(tot("amount")), "num"), td(fmt(tot("deductible")), "num"), td(""), td(""), td("")))));
  return h("div", {}, filters, table);
}

// ------------------------------------------------------------ pengaturan
function viewSettings() {
  const s = S.settings;
  const inp = (id, label, val, type = "number", extra = {}) => [h("label", { class: "f", for: id }, label), h("input", { id, type, value: val, ...extra })];
  const form = h("div", { class: "panel" }, h("h2", {}, "Pengaturan perhitungan"),
    h("div", { class: "row2" },
      h("div", {}, inp("s_year", "Tahun pajak", s.tax_year),
        h("label", { class: "f", for: "s_ptkp" }, "Status PTKP"),
        h("select", { id: "s_ptkp" }, Object.entries(S.ptkp_options).map(([k, v]) => h("option", { value: k, selected: s.ptkp_status === k }, `${k} — ${fmt(v)}`))),
        h("label", { class: "f", for: "s_unit" }, "Satuan angka di Excel"),
        h("select", { id: "s_unit" }, [[1, "Rupiah penuh"], [1000, "Ribu rupiah"], [1000000, "Juta rupiah"]].map(([v, l]) => h("option", { value: v, selected: s.unit === v }, l)))),
      h("div", {}, inp("s_credit", "Pajak yang sudah dipotong/dibayar (Rp, kredit pajak)", s.tax_credit),
        inp("s_thr", "Ambang aset disusutkan (Rp per barang)", s.asset_threshold),
        inp("s_acat", "Kategori yang otomatis disusutkan (pisahkan dengan koma)", s.asset_categories.join(", "), "text"),
        inp("s_years", "Masa manfaat aset (tahun; kelompok 1 = 4)", s.asset_years),
        h("label", { class: "f", for: "s_alias" }, "Ganti nama tampilan (satu per baris: nama lama => nama baru)"),
        h("textarea", { id: "s_alias", rows: 2 }, Object.entries(s.label_aliases || {}).map(([k, v]) => `${k} => ${v}`).join("\n")))),
    h("p", { class: "note" }, "Biaya tunggal ≥ ambang pada kategori di atas dianggap aset dan disusutkan garis lurus (prorata bulan di tahun pertama). Bisa diubah per transaksi."),
    h("button", { class: "btn primary", onclick: async () => {
      try {
        await post("/api/settings", { tax_year: $("#s_year").value, ptkp_status: $("#s_ptkp").value, unit: $("#s_unit").value,
          tax_credit: $("#s_credit").value, asset_threshold: $("#s_thr").value, asset_categories: $("#s_acat").value, asset_years: $("#s_years").value, label_aliases: $("#s_alias").value });
        toast("Pengaturan disimpan."); await load();
      } catch (e) { toast(e.message, 6000); }
    } }, "Simpan pengaturan"));

  const cats = Object.keys(S.rules).sort();
  const newCat = h("input", { placeholder: "Kategori baru", id: "r_new" });
  const rules = h("div", { class: "panel" }, h("h2", {}, "Aturan kategori biaya"),
    h("p", { class: "note" }, "Persentase = porsi biaya yang dapat dikurangkan. Berlaku untuk semua transaksi kategori itu kecuali diubah per transaksi."),
    h("div", { class: "tablewrap" }, h("table", {},
      h("thead", {}, h("tr", {}, th("Kategori"), th("% dikurangkan"), th("Alasan / dasar"), th(""))),
      h("tbody", {}, cats.map((c) => {
        const pct = h("input", { type: "number", min: 0, max: 100, step: "any", value: S.rules[c].pct, style: "width:80px" });
        const why = h("textarea", {}, S.rules[c].reason);
        return h("tr", {}, td(c), td(pct), td(why), td(h("button", { class: "btn small", onclick: async () => {
          try { await post("/api/rules", { category: c, pct: pct.value, reason: why.value }); toast(`Aturan ${c} disimpan.`); await load(); } catch (e) { toast(e.message); }
        } }, "Simpan")));
      })))),
    h("div", { class: "filters", style: "margin-top:12px" }, newCat,
      h("button", { class: "btn", onclick: async () => {
        if (!newCat.value.trim()) return;
        try { await post("/api/rules", { category: newCat.value, pct: 100, reason: "" }); await load(); } catch (e) { toast(e.message); }
      } }, "Tambah kategori")));
  return h("div", {}, projectPanel(), form, rules);
}

// ------------------------------------------------------------ proyek (simpan / buka)
function projectPanel() {
  const info = h("div", { class: "note" }, "Memuat…");
  const list = h("div", {});
  const openInput = h("input", { type: "file", accept: ".pajakproj", hidden: true, onchange: async (e) => {
    const f = e.target.files[0]; e.target.value = "";
    if (!f) return;
    if (!confirm(`Buka proyek "${f.name}"?\n\nSeluruh data saat ini diganti. Cadangan data saat ini dibuat otomatis lebih dulu.`)) return;
    const fd = new FormData(); fd.append("file", f);
    try { const r = await api("/api/project/open", { method: "POST", body: fd }); toast(`Proyek dibuka. Cadangan data sebelumnya: ${r.backup}`, 9000); tab = "ringkasan"; await load(); }
    catch (err) { toast(err.message, 8000); }
  } });
  api("/api/project/info").then((i) => {
    info.replaceChildren(`Data tersimpan otomatis di ${i.data_dir} (${S.summary.income_count + S.summary.expense_count} transaksi aktif, ${i.proofs} file bukti). `,
      "Setiap perubahan langsung tersimpan, jadi aplikasi bisa ditutup dan dibuka lagi kapan saja.");
    list.replaceChildren(i.backups.length ? h("div", {},
      h("label", { class: "f" }, "Cadangan di komputer ini"),
      h("ul", { class: "files" }, i.backups.slice(0, 8).map((b) => h("li", {}, h("span", { class: "grow" }, b.name),
        h("span", { class: "note" }, `${(b.size / 1048576).toFixed(1)} MB`),
        h("button", { class: "btn small", onclick: async () => {
          if (!confirm(`Pulihkan dari ${b.name}? Data saat ini diganti (dicadangkan otomatis).`)) return;
          try { await post("/api/project/restore-backup", { name: b.name }); toast("Cadangan dipulihkan."); await load(); } catch (err) { toast(err.message, 7000); }
        } }, "Pulihkan"))))) : "");
  }).catch(() => info.replaceChildren(""));
  return h("div", { class: "panel" }, h("h2", {}, "Proyek"), info,
    h("p", { class: "note" }, "File proyek (.pajakproj) berisi seluruh transaksi, catatan, pengaturan, dan gambar bukti dalam satu file database. Hanya bisa dibuka lewat aplikasi ini; Excel tidak diperlukan untuk membukanya."),
    h("div", { class: "filters" },
      h("a", { class: "btn primary", href: "/api/project/save" }, "Simpan proyek"),
      h("button", { class: "btn", onclick: () => openInput.click() }, "Buka proyek…"), openInput), list);
}

// ------------------------------------------------------------ tambah entri manual
function openAdd(kind) {
  const m = $("#modal");
  let k = kind || "expense";
  const body = h("div", { class: "mbody" });
  const incCats = [...new Set(S ? S.incomes.map((i) => i.category) : [])];
  const draw = (keepDate) => {
    const isInc = k === "income";
    const date = keepDate || new Date().toISOString().slice(0, 10);
    const save = async (after) => {
      const payload = { kind: k, date: $("#a_date").value, amount: $("#a_amt").value, category: $("#a_cat").value,
        name: isInc ? "" : $("#a_name").value, note: $("#a_note").value };
      if (isInc) payload.income_type = $("#a_type").value;
      try {
        const r = await post("/api/tx", payload);
        toast("Entri ditambahkan."); await load();
        if (after === "again") draw(payload.date);
        else if (after === "proof") openTx(k, r.id);
        else m.close();
      } catch (e) { toast(e.message, 6000); }
    };
    body.replaceChildren(
      h("div", { class: "chips" }, [["expense", "Biaya"], ["income", "Penghasilan"]].map(([v, l]) =>
        h("button", { class: "chipbtn", "aria-pressed": String(k === v), onclick: () => { k = v; draw(date); } }, l))),
      h("div", { class: "row2" },
        h("div", {}, h("label", { class: "f", for: "a_date" }, "Tanggal"), h("input", { id: "a_date", type: "date", value: date })),
        h("div", {}, h("label", { class: "f", for: "a_amt" }, "Jumlah (Rp, rupiah penuh)"), h("input", { id: "a_amt", type: "number", min: 1, step: "any", placeholder: "mis. 45000" }))),
      h("label", { class: "f", for: "a_cat" }, isInc ? "Sumber / klien" : "Kategori"),
      h("input", { id: "a_cat", list: "a_cats", placeholder: isInc ? "mis. Klien X" : "mis. Transport" }),
      h("datalist", { id: "a_cats" }, (isInc ? incCats : S.categories).map((c) => h("option", { value: c }))),
      ...(isInc ? [h("label", { class: "f", for: "a_type" }, "Jenis penghasilan"),
               h("select", { id: "a_type" }, Object.entries(S.income_types).map(([v, l]) => h("option", { value: v, selected: v === "taxable" }, l)))]
            : [h("label", { class: "f", for: "a_name" }, "Nama / keterangan"), h("input", { id: "a_name", placeholder: "mis. Grab ke kafe" })]),
      h("label", { class: "f", for: "a_note" }, "Catatan (opsional)"), h("textarea", { id: "a_note" }),
      h("div", { class: "filters", style: "margin-top:12px" },
        h("button", { class: "btn primary", onclick: () => save("close") }, "Simpan"),
        h("button", { class: "btn", onclick: () => save("again") }, "Simpan & tambah lagi"),
        h("button", { class: "btn", onclick: () => save("proof") }, "Simpan & tambah bukti")));
  };
  draw();
  m.replaceChildren(h("div", { class: "mhead" }, h("div", {}, h("h2", {}, "Tambah entri manual"),
    h("div", { class: "note" }, "Jumlah dimasukkan dalam rupiah penuh, terlepas dari satuan file Excel.")),
    h("button", { class: "btn small", onclick: () => m.close() }, "Tutup")), body);
  if (!m.open) m.showModal();
}

// ------------------------------------------------------------ laporan PDF
function openPdf() {
  const m = $("#modal");
  const proofPages = (rows, ok) => rows.filter((r) => ok.includes(r.status) && r.proofs.length).reduce((a, r) => a + Math.ceil(r.proofs.length / 3), 0);
  const cExp = h("input", { type: "checkbox", id: "p_exp", checked: true }), cInc = h("input", { type: "checkbox", id: "p_inc", checked: true }),
        cMiss = h("input", { type: "checkbox", id: "p_miss" });
  const est = h("p", { class: "note" });
  const upd = () => {
    const n = (cExp.checked ? proofPages(S.expenses, ["deductible", "partial", "asset"]) : 0) +
              (cInc.checked ? proofPages(S.incomes, ["taxed", "partial", "untaxed", "nonobject"]) : 0);
    est.textContent = `Perkiraan: ± ${n + 3} halaman A4 (3 halaman ringkasan/daftar + ${n} halaman lampiran bukti${cMiss.checked ? ", belum termasuk halaman tanpa bukti" : ""}).`;
  };
  [cExp, cInc, cMiss].forEach((c) => c.addEventListener("change", upd)); upd();
  const row = (c, text) => h("label", { style: "display:flex;gap:8px;align-items:flex-start;margin:8px 0" }, c, h("span", {}, text));
  const go = h("button", { class: "btn primary", onclick: async () => {
    const scope = [cExp.checked ? "expense" : "", cInc.checked ? "income" : ""].filter(Boolean).join(",");
    const q = new URLSearchParams({ scope, missing: cMiss.checked ? "1" : "0" });
    go.disabled = true; go.textContent = "Membuat PDF…";
    try {
      const res = await fetch("/api/report.pdf?" + q);
      if (!res.ok) { const j = await res.json().catch(() => ({})); throw new Error(j.error || `Gagal (${res.status})`); }
      const blob = await res.blob();
      const name = (res.headers.get("Content-Disposition") || "").match(/filename="?([^";]+)/)?.[1] || "laporan_pajak.pdf";
      const a = h("a", { href: URL.createObjectURL(blob), download: name }); document.body.append(a); a.click(); a.remove();
      toast("PDF dibuat. Salinannya juga tersimpan di folder data/reports."); m.close();
    } catch (e) { toast(e.message, 9000); go.disabled = false; go.textContent = "Buat PDF"; }
  } }, "Buat PDF");
  m.replaceChildren(h("div", { class: "mhead" }, h("div", {}, h("h2", {}, "Laporan PDF (A4, portrait)"),
    h("div", { class: "note" }, "Halaman 1–3: ringkasan, daftar penghasilan, dan daftar biaya beserta alasannya. Setelah itu satu transaksi per halaman, dengan gambar bukti di sekitar 30% bagian bawah halaman.")),
    h("button", { class: "btn small", onclick: () => m.close() }, "Tutup")),
    h("div", { class: "mbody" },
      h("label", { class: "f" }, "Lampiran bukti untuk"),
      row(cExp, "Biaya yang dikurangkan (kuota, transportasi, sewa tempat, dll.)"),
      row(cInc, "Penghasilan"),
      row(cMiss, "Sertakan juga halaman kosong untuk transaksi yang belum punya bukti"),
      est, h("div", { style: "margin-top:12px" }, go)));
  if (!m.open) m.showModal();
}

// ------------------------------------------------------------ modal transaksi
let current = null;
function openTx(kind, id) {
  current = { kind, id };
  const item = (kind === "income" ? S.incomes : S.expenses).find((x) => x.id === id);
  if (!item) return;
  const m = $("#modal");
  const close = () => m.close();
  const isInc = kind === "income";
  const title = isInc ? `Penghasilan: ${item.category}` : `${item.category}: ${item.name || "(tanpa nama)"}`;

  let fields;
  if (isInc) {
    const sel = h("select", { id: "m_type" }, Object.entries(S.income_types).map(([k, v]) => h("option", { value: k, selected: item.type === k }, v)));
    fields = [h("label", { class: "f", for: "m_type" }, "Jenis penghasilan"), sel];
  } else {
    const rule = S.rules[item.category];
    fields = [
      h("div", { class: "row2" },
        h("div", {}, h("label", { class: "f", for: "m_cat" }, "Kategori"), h("input", { id: "m_cat", list: "cats", value: item.category }),
          h("datalist", { id: "cats" }, S.categories.map((c) => h("option", { value: c })))),
        h("div", {}, h("label", { class: "f", for: "m_pct" }, "% dapat dikurangkan"),
          h("input", { id: "m_pct", type: "number", min: 0, max: 100, step: "any", value: item.ov_pct ?? "", placeholder: `default kategori: ${rule ? rule.pct : 0}%` }))),
      h("label", { class: "f", for: "m_tr" }, "Perlakuan"),
      h("select", { id: "m_tr" }, [["auto", "Otomatis"], ["direct", "Biaya langsung (dikurangkan sekaligus)"], ["asset", "Aset: disusutkan"], ["none", "Tidak dapat dikurangkan"]]
        .map(([v, l]) => h("option", { value: v, selected: item.treatment === v }, l))),
    ];
  }
  const edBox = (() => {
    const man = !!item.manual;
    const edited = item.edited || [];
    const o = item.orig || {};
    const lbl = { date: "Tanggal", category: isInc ? "Sumber" : "Kategori", name: "Nama", amount: "Jumlah" };
    const origText = (f) => f === "date" ? fmtDate(o.date) : f === "amount" ? fmt(o.amount) : o[f];
    const info = man ? null : h("div", { class: "note", style: "margin:4px 0 8px" },
      edited.length ? ["Disunting di aplikasi (nilai di Excel: ", edited.map((f) => `${lbl[f]} ${origText(f)}`).join("; "), "). Suntingan bertahan saat Excel diunggah ulang."]
                    : "Data dari Excel. Perubahan disimpan di aplikasi saja; file Excel Anda tidak diubah dan suntingan bertahan saat Excel diunggah ulang.");
    const amt = h("input", { id: "e_amt", type: "number", min: 1, step: "any", value: item.amount });
    return h("div", { class: "reasonbox" }, h("b", {}, man ? "Entri manual: data dapat diubah" : "Edit data entri"), info,
      h("div", { class: "row2" },
        h("div", {}, h("label", { class: "f", for: "e_date" }, "Tanggal"), h("input", { id: "e_date", type: "date", value: item.date || "" })),
        h("div", {}, h("label", { class: "f", for: "e_amt" }, "Jumlah (Rp, rupiah penuh)"), amt,
          h("button", { class: "btn small", style: "margin-top:4px", type: "button",
            onclick: () => { const v = parseFloat(amt.value); if (v > 0) amt.value = Math.ceil(v / 100 - 1e-9) * 100; } }, "Bulatkan ke atas Rp100"))),
      h("label", { class: "f", for: "e_cat" }, isInc ? "Sumber / klien" : "Kategori (data dasar)"), h("input", { id: "e_cat", value: item.category }),
      isInc ? null : [h("label", { class: "f", for: "e_name" }, "Nama"), h("input", { id: "e_name", value: item.name })],
      h("div", { class: "filters", style: "margin-top:10px" },
        h("button", { class: "btn", onclick: async () => {
          const body = { date: $("#e_date").value, amount: $("#e_amt").value, category: $("#e_cat").value };
          if (!isInc) body.name = $("#e_name").value;
          try { await send("PUT", `/api/tx/${id}`, body); toast("Data diperbarui."); await load(); openTx(kind, id); } catch (e) { toast(e.message, 6000); }
        } }, "Simpan data"),
        !man && edited.length ? h("button", { class: "btn", onclick: async () => {
          try { await send("POST", `/api/tx/${id}/reset-edit`, {}); toast("Dikembalikan ke nilai Excel."); await load(); openTx(kind, id); } catch (e) { toast(e.message, 6000); }
        } }, "Kembalikan ke nilai Excel") : null,
        man ? h("button", { class: "btn danger", onclick: async () => {
          if (!confirm("Hapus entri manual ini beserta bukti dan catatannya? Tidak bisa dibatalkan.")) return;
          try { await send("DELETE", `/api/tx/${id}`); toast("Entri dihapus."); m.close(); await load(); } catch (e) { toast(e.message, 6000); }
        } }, "Hapus entri") : null));
  })();
  const note = h("textarea", { id: "m_note", placeholder: isInc ? "Mis. klien, nomor invoice, atau alasan bukan objek pajak" : "Mis. tujuan kerja (bertemu klien X, kerja dari kafe)" }, item.note);

  const proofList = h("ul", { class: "files" });
  const fillProofs = () => {
    const fresh = (isInc ? S.incomes : S.expenses).find((x) => x.id === id);
    proofList.replaceChildren(...(fresh.proofs.length ? fresh.proofs.map((p) => h("li", {},
      p.image ? h("img", { class: "thumb", src: `/api/proofs/${p.id}`, alt: "" }) : h("div", { class: "thumb" }),
      h("a", { class: "grow", href: `/api/proofs/${p.id}`, target: "_blank", rel: "noopener", title: p.filename }, p.filename),
      h("span", { class: "note" }, `${(p.size / 1024).toFixed(0)} KB · ${p.uploaded_at}`),
      h("button", { class: "btn small danger", onclick: async () => {
        if (!confirm(`Hapus bukti ${p.filename}?`)) return;
        await api(`/api/proofs/${p.id}`, { method: "DELETE" }); await load(); openTx(kind, id);
      } }, "Hapus"))) : [h("li", { class: "note" }, "Belum ada bukti untuk transaksi ini.")]));
  };
  fillProofs();
  const fileInput = h("input", { type: "file", multiple: true, accept: ".pdf,.png,.jpg,.jpeg,.webp,.gif,.heic", onchange: async (e) => {
    const fd = new FormData(); [...e.target.files].forEach((f) => fd.append("files", f));
    try { const r = await api(`/api/tx/${id}/proofs`, { method: "POST", body: fd }); if (r.errors?.length) toast(r.errors.join(" "), 7000); else toast(`${r.saved} bukti terunggah.`); }
    catch (err) { toast(err.message, 7000); }
    await load(); openTx(kind, id);
  } });

  m.replaceChildren(
    h("div", { class: "mhead" }, h("div", {}, h("h2", {}, title),
      h("div", { class: "note" }, `${fmtDate(item.date)} · ${fmt(item.amount)}${isInc ? "" : ` · dikurangkan ${fmt(item.deductible)}`}`), badge(item.status, kind)),
      h("button", { class: "btn small", onclick: close }, "Tutup")),
    h("div", { class: "mbody" },
      h("div", { class: "reasonbox" }, item.reason),
      edBox,
      ...fields,
      h("label", { class: "f", for: "m_note" }, "Catatan"), note,
      h("div", { style: "margin-top:10px" }, h("button", { class: "btn primary", onclick: async () => {
        const body = { note: note.value };
        if (isInc) body.income_type = $("#m_type").value;
        else Object.assign(body, { category: $("#m_cat").value, pct: $("#m_pct").value, treatment: $("#m_tr").value });
        try { await post(`/api/tx/${id}/override`, body); toast("Tersimpan."); await load(); openTx(kind, id); } catch (e) { toast(e.message, 6000); }
      } }, "Simpan perubahan")),
      h("h2", { style: "margin-top:20px" }, isInc ? "Bukti penerimaan" : "Bukti transaksi"),
      h("p", { class: "note" }, isInc ? "Mis. rekening koran, invoice, atau payout platform." : "Mis. struk, bukti transfer, atau tangkapan layar pembayaran. PDF/PNG/JPG, maks. 25 MB."),
      proofList,
      h("div", { class: "proofzone", tabindex: "0", role: "button", title: "Klik untuk memilih file",
        onclick: () => fileInput.click(), onkeydown: (e) => { if (e.key === "Enter" || e.key === " ") fileInput.click(); } },
        h("b", {}, "Seret gambar ke sini"), " · tempel dengan ", h("kbd", {}, "⌘V"), " / ", h("kbd", {}, "Ctrl+V"), " · atau klik untuk memilih file"),
      fileInput));
  if (!m.open) m.showModal();
}
$("#modal").addEventListener("click", (e) => { if (e.target === $("#modal")) $("#modal").close(); });

load().catch((e) => toast(e.message, 8000));
