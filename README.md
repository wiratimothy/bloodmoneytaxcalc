# Kalkulator Pajak Freelance

Aplikasi web lokal (Python + Flask). Semua data tersimpan di komputer Anda, folder `data/`
(`pajak.db`, gambar bukti di `data/proofs/`, laporan PDF di `data/reports/`, cadangan di `data/backups/`).
Hanya bisa dibuka dari komputer ini (127.0.0.1).

## Menjalankan (Mac/Linux)
```
cd pajak-app
chmod +x app.py
./app.py
```
- Pertama kali: `app.py` membuat `.venv` dan memasang flask, openpyxl, reportlab, pillow sendiri (perlu internet,
  sekali saja). Python Homebrew tidak perlu diubah. Setelah itu browser terbuka otomatis di http://127.0.0.1:5000.
- Ctrl+C di terminal untuk berhenti. Port bentrok: `PORT=5001 ./app.py`. Tanpa buka browser otomatis: `PAJAK_NO_BROWSER=1 ./app.py`.
- Bermasalah saat pemasangan? Hapus folder `.venv`, lalu jalankan ulang. Windows: `python app.py`.

## Cara kerja sehari-hari
- **Tersimpan otomatis.** Setiap perubahan langsung masuk database. Tutup aplikasi, buka lagi kapan saja, data tetap ada.
- **Excel tidak wajib.** Isi data lewat **+ Tambah entri** (penghasilan atau biaya, jumlah dalam rupiah penuh), atau unggah Excel.
- **Excel bisa diperbarui berkali-kali.** Unggah ulang file yang sudah ditambah baris atau diedit: baris baru ditambahkan,
  jumlah yang berubah diperbarui, sedangkan entri manual, catatan, pengaturan per transaksi, dan bukti dipertahankan.
  Baris yang hilang dari Excel hanya disembunyikan (bukti tetap tersimpan, kembali bila barisnya muncul lagi).
  Identitas transaksi = tanggal + kategori/sumber + nama (urutan kemunculan). Mengubah jumlah aman; mengubah tanggal,
  kategori, atau nama dianggap transaksi baru.
- **Mengedit entri dari Excel.** Klik baris mana pun, ubah tanggal, jumlah (rupiah penuh), kategori/sumber, atau nama, lalu
  *Simpan data*. File Excel tidak diubah; suntingan disimpan di aplikasi, ditandai "diedit", dan bertahan saat Excel diunggah ulang.
  *Kembalikan ke nilai Excel* membatalkannya. Tombol *Bulatkan ke atas Rp100* membantu menyamakan jumlah dengan bukti bayar.
- **Ganti nama tampilan.** Tab Pengaturan, kolom "Ganti nama tampilan" (`nama lama => nama baru`). Default: `Blood Money => Freelance ME`.
  Data asli tidak diubah; nama baru dipakai di tampilan, laporan PDF, dan ekspor.
- **Bukti: seret, tempel, atau pilih file.** Seret screenshot atau file ke baris mana pun di tab Penghasilan/Biaya, atau arahkan
  kursor ke kolom *Bukti* lalu tekan ⌘V (Ctrl+V di Windows) untuk menempel gambar yang disalin ke clipboard (mis. screenshot
  Mac: ⌃⇧⌘4). Di jendela transaksi, seret atau tempel kapan saja. Aplikasi menyebutkan transaksi tujuan setelah unggah.
- **Bukti per transaksi.** Klik baris transaksi, lalu unggah PNG/JPG/WEBP/GIF/HEIC/PDF (maks. 25 MB per file).
  Biaya yang dikurangkan tanpa bukti ditandai merah.
- **Keterangan.** Tiap transaksi punya status, alasan, dan dasar aturan; bisa diubah per transaksi (kategori, persentase,
  perlakuan, catatan). Entri manual juga bisa diedit atau dihapus.

## Simpan dan buka proyek
Tab **Pengaturan & proyek**: **Simpan proyek** mengunduh satu file `.pajakproj` berisi seluruh transaksi, catatan,
pengaturan, dan gambar bukti. **Buka proyek** mengembalikan isinya (data saat ini dicadangkan otomatis lebih dulu).
Cocok untuk menyimpan versi sementara, memindahkan ke komputer lain, atau kembali ke kondisi sebelumnya.
Satu salinan tiap penyimpanan juga ada di `data/backups/`.

## Laporan PDF (A4 portrait)
Tombol **Laporan PDF**: halaman ringkasan, daftar penghasilan, daftar biaya beserta alasan, lalu **lampiran bukti:
satu transaksi per halaman**, detail di atas dan gambar bukti di sekitar 30% bagian bawah halaman (maks. 3 gambar
berdampingan; lebih dari 3 berlanjut ke halaman berikutnya). Pilihan: lampirkan biaya yang dikurangkan dan/atau
penghasilan, serta halaman kosong untuk transaksi tanpa bukti. Bukti PDF dan foto HEIC ikut tampil bila
`pypdfium2`/`pillow-heif` terpasang (dicoba otomatis saat pemasangan pertama).

## Cara hitung
- Pembukuan (biaya nyata), bukan NPPN. PKP = penghasilan bruto kena pajak - biaya dapat dikurangkan - PTKP,
  dibulatkan ke bawah ribuan rupiah, lalu tarif progresif Pasal 17 (5/15/25/30/35%).
- Penghasilan dialokasikan berurutan menurut tanggal: PTKP dulu, lalu biaya, sisanya kena pajak.
  Total pajak per transaksi = pajak setahun.
- Biaya/penghasilan di luar tahun pajak dan penghasilan bukan objek pajak tidak dihitung.
- Satuan angka Excel default: ribu rupiah (ubah di Pengaturan). Entri manual selalu rupiah penuh.

## Asumsi default yang perlu Anda tinjau (tab Pengaturan)
- Comms (kuota) dikurangkan 50%; Charity 0%; kategori lain 100%.
- Barang kategori "Work xpense" >= Rp2.000.000 disusutkan 4 tahun (garis lurus, prorata bulan).
- Penghasilan luar negeri dikonversi dengan kurs pajak (KMK) sebelum dimasukkan.

Alat bantu ini bukan nasihat pajak. Konfirmasikan hal yang meragukan ke KPP, Kring Pajak 1500200,
atau konsultan pajak. Simpan dokumen pendukung 10 tahun.

## Uji
`python -m unittest discover -s tests` (butuh flask, openpyxl, reportlab, pillow)
