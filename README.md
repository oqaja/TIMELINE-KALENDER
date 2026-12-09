# Timeline Produksi Konten — Shoe Police

Kalender produksi konten. Klik tanggal untuk menambah konten, klik konten untuk edit/hapus, dan drag & drop konten untuk memindahkan tanggal.

- Field: semua kolom KALENDER KONTEN (DASHBOARD KULTURAMA) — Judul, Jenis, Brand Tap In, Akun, Segmen, Jam Up & Status & Post ID per platform, Producer, Designer, Editor, Talent, Writing/Shooting/Production, Catatan, Event ID
- Warna per brand tap in (bisa diganti), atau warna per jenis konten
- Satu file `index.html`, tanpa build

Catatan: versi GitHub Pages menyimpan data di browser masing-masing (localStorage), jadi data tidak otomatis sinkron antar perangkat.

## Sinkron ke Google Sheet

Data disimpan di Google Sheet "TIMELINE KALENDER — Shoe Police" (tab KONTEN dan BRAND), jadi bisa dibuka dari device mana pun.

Setup sekali:
1. Buka Sheet-nya → **Ekstensi → Apps Script**.
2. Hapus isi `Code.gs`, tempel isi file [`apps-script/Code.gs`](apps-script/Code.gs), simpan.
3. **Deploy → Deployment baru** → jenis **Aplikasi web**, Jalankan sebagai **Saya**, Akses **Siapa saja** → Deploy, izinkan akses.
4. Salin URL yang berakhiran `/exec`, tempel di tombol ⚙ di kalender (atau isi `SHEET_API` di `index.html`).

Konten juga bisa ditambah langsung di Sheet: isi TANGGAL (yyyy-mm-dd), JUDUL KONTEN, JENIS KONTEN, BRAND TAP IN, kosongkan ID (terisi otomatis).

## Konten vs Preview (sejak 2 Nov 2026)

- **Konten** dibaca & ditulis langsung ke DASHBOARD KULTURAMA V1 → KALENDER KONTEN (struktur kolom di sana tidak diubah; baris dikenali lewat EVENT ID atau judul + tanggal, dan yang ditulis hanya sel yang berubah).
- **Preview** cuma disimpan di tab KONTEN pada Sheet TIMELINE KALENDER — tidak pernah masuk KALENDER KONTEN. Tampil bergaris dengan label PV.
- Kalender menarik KALENDER KONTEN per rentang bulan (bulan sebelum s/d sesudah yang dibuka).
- Akun yang men-deploy Apps Script harus punya akses edit ke DASHBOARD KULTURAMA V1.

## Auto-nyambung + PIN edit

- URL Web App sudah ditanam di `index.html` (`SHEET_API`), jadi kalender langsung nyambung di browser/device mana pun.
- Semua perubahan (tambah/edit/hapus/warna/opsi) wajib PIN. PIN **tidak** ada di kode — atur di Apps Script → ⚙ Setelan project → Properti skrip → `EDIT_PIN`.
- Tanpa `EDIT_PIN`, script menolak semua perubahan (kalender cuma bisa dilihat). Salah PIN 10x → dikunci 15 menit.
- PIN diminta sekali per browser, lalu diingat. Hapus lewat ⚙ → "Lupain PIN".

## Invoice Maker (`invoice.html`)

Bikin invoice PT Kulturama Virtua Solusindo / Shoe Police sesuai template, langsung jadi PDF A4. Buka dari tab **Invoice ↗** di kalender.

- No. Ref otomatis `YYYYMM` + urutan 3 digit (naik tiap download PDF), bisa diedit manual.
- Klien bisa disimpan & dipilih ulang. Item bisa ditambah / dihapus / diurutkan; harga boleh kosong untuk item satu paket.
- Diskon & PPN 11%/12% opsional (muncul baris Subtotal/Diskon/PPN).
- Item banyak → otomatis lanjut ke halaman berikutnya; Grand Total, tanda tangan & bank di halaman terakhir.
- Nama marketing, rekening, NPWP, kontak diingat di browser. Semua data invoice disimpan di browser (localStorage), tidak ke Sheet.
- Gambar template (kop, stempel, tanda tangan, dll) ada di folder `invoice-assets/`.

### Wajib tersimpan di Drive dulu

Tombol **Simpan & Download PDF** ngirim salinan PDF ke folder Drive invoice lewat Apps Script. File baru di-download **setelah** Drive bilang berhasil. Kalau gagal, nggak ada download (ada tombol Coba lagi). PIN sama dengan PIN edit kalender.

- Folder: `INVOICE_FOLDER_ID` di `apps-script/Code.gs` (bisa ditimpa lewat Properti skrip `INVOICE_FOLDER_ID`).
- Nama file sama (download ulang setelah diedit) → versi lama dipindah ke Sampah Drive, yang baru disimpan.

Setup sekali setelah update script:
1. Buka Apps Script, ganti isi `Code.gs` dengan isi [`apps-script/Code.gs`](apps-script/Code.gs), simpan.
2. Pilih fungsi **izinDrive** di toolbar, klik **Run**, lalu izinkan akses Google Drive.
3. **Deploy → Kelola deployment → ✏ Edit → Versi: Versi baru → Deploy** (URL `/exec` tetap sama).

## Loader Apps Script (update otomatis dari GitHub)

Isi Apps Script cukup [`apps-script/Loader.gs`](apps-script/Loader.gs) (ditempel sekali). Loader ngambil `apps-script/Code.gs` terbaru dari repo ini dan ngejalaninnya, jadi tiap perubahan di `Code.gs` yang di-push ke `main` kepakai sendiri paling lambat ±1 jam (pemicu `updateOtomatis` tiap jam, dipasang oleh **izinSemua**) — **tanpa copas & tanpa Deploy ulang**. Mau langsung: Run `updateSekarang` atau buka `<URL exec>?update=1`. Hasil baca Sheet disimpan sementara 60 detik (dianggap basi tiap ada yang nyimpen lewat app), jadi edit langsung di Google Sheet kebaca di app paling lambat ±1 menit.

Setup sekali:
1. Apps Script → hapus semua isi `Code.gs`, tempel isi `Loader.gs`, simpan.
2. Pilih fungsi **izinSemua** → **Run** → izinkan semua akses.
3. **Deploy → Kelola deployment → ✏ Edit → Versi baru → Deploy** (URL `/exec` tetap).

- Butuh update saat itu juga? Run **updateSekarang**.
- GitHub down → dipakai salinan terakhir (disimpan di Properti skrip `LOADER_SRC_*`; jangan dihapus).
- Fitur baru yang butuh izin Google jenis baru (Gmail, Calendar, Drive tulis, dll) harus ada pemanggilannya di `Loader.gs` (lihat `izinDriveTulis_`), lalu Run **izinSemua** + Deploy versi baru. Google nentuin izin dari kode yang kelihatan di Apps Script, bukan dari kode yang diambil dari GitHub.

## Tombol "Bikin Brief" (tab Ide SP)

Ide yang udah **Masuk bank** (Status `ambil`) punya tombol **📝 Bikin Brief**. Klik → Apps Script nulis `antri · <waktu>` di kolom **L "Brief"** tab *Ide Konten SP* (dulu *Ide Konten SMO*). Scheduled task **Content Writer Shoe Police** (tiap jam, 07.07–22.07 WIB) cuma ngerjain baris yang `antri`.

Isi kolom Brief & tampilannya di kartu:
- kosong → 📝 Bikin Brief
- `antri · …` → ⏳ Antri brief (masih bisa **Batal**)
- `proses · …` → ✍️ Lagi dibikin…
- `<link doc> — <Jenis>` → 📄 Lihat brief ↗
- `gagal: <alasan>` → ⚠ Brief gagal + Coba lagi

Butuh `SCRIPT_VER` ≥ 6 (Loader update sendiri ±1 jam, atau Run `updateSekarang`).

### Langsung jalan (tanpa nunggu run per jam)
1. claude.ai/code/routines → buka **Content Writer Shoe Police** → ✏ Edit → **Add another trigger** → **API** → **Generate token**. Salin URL `/fire` dan token-nya (token cuma muncul sekali).
2. Apps Script → ⚙ Setelan project → Properti skrip → tambah `BRIEF_FIRE_URL` (URL tadi) dan `BRIEF_FIRE_TOKEN` (token tadi).
3. Selesai. Klik Bikin Brief → agent langsung dicolek (jeda min. 2 menit antar colekan). Tanpa 2 properti itu, antrian tetap dikerjain run per jam.

## Tab Ide SP & Ide NSP
- **Ide SP** baca tab *Ide Konten SP* (nama lama *Ide Konten SMO* masih dikenali Apps Script). Ada tombol Bikin Brief.
- **Ide NSP** baca tab *Ide Konten NSP* (riset tren NSP + riset material NSP). Bisa Skip / Masukin bank konten, tanpa tombol Bikin Brief.
- Butuh Apps Script versi 7 (`SCRIPT_VER = 7`); kepakai sendiri ±1 jam setelah push, atau Run `updateSekarang`.

## Komentar YT (Data → Komentar YT)

Komentar YouTube channel SP 30 hari terakhir, dari tab `Youtube Sp Comments` di spreadsheet "Shoe Police - Content Insights" (ditarik workflow *SP YouTube - Comments Tracker* di `oqaja/ops-pipeline-core`).

- Tulis balasan di komentar mana pun → **Simpan ke antrian** (masuk tab `Youtube Sp Balasan`, STATUS `Antri`).
- **Kirim semua balasan** → nyolek workflow *SP YouTube - Kirim Balasan Komentar* (event `kirim-balasan-yt`, pakai `GH_DISPATCH_TOKEN` yang sama dengan "Upload sekarang"). Balasan dikirim atas nama channel SP.
- Status: `Antri` → `Terkirim` / `Gagal` (alasan di CATATAN). Antrian bisa diedit atau dibatalin sebelum dikirim.
- Komentar yang udah dibalas channel (dari sini atau dari YouTube Studio) otomatis ketandai "Udah dibalas".
- Akun yang men-deploy Apps Script harus punya akses edit ke spreadsheet "Shoe Police - Content Insights".
