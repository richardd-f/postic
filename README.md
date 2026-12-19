# MailForge — Dynamic HTML Email Automation Sender (Excel ke Gmail SMTP)

Aplikasi CLI dan **Web UI lokal** berbasis Python untuk mengisi template email HTML (hasil export RGE Studio maupun template custom lainnya) secara otomatis dari file Excel (`.xlsx`), mem-preview hasilnya, lalu mengirimkannya ke masing-masing penerima melalui **Gmail SMTP (App Password)**.

Seluruh variabel template bersifat **100% dinamis (zero-hardcode)**: aplikasi memindai semua placeholder berformat `{{NAMA_VARIABEL}}` dari file HTML dan subject email menggunakan regex tanpa perlu mengubah satu baris kode Python saat ada kolom atau variabel baru.

---

## Fitur Utama

1. **Zero-Hardcode Placeholder Engine** (`email_engine.py`)
   - Memindai placeholder `{{NAMA_VARIABEL}}` di `template.html` dan `EMAIL_SUBJECT` secara otomatis (case-insensitive).
   - Men-escape nilai HTML dengan aman (`html.escape`) agar karakter `&`, `<`, `>` tidak merusak struktur email, sedangkan `EMAIL_SUBJECT` tetap menggunakan teks asli.
2. **CLI Lengkap** (`main.py`)
   - `--init-excel` : Scan `template.html` dan buat file Excel kosong berisi kolom `email` + semua placeholder yang terdeteksi.
   - `--preview` *(default)* : Jalankan pre-flight check dan render semua baris ke `output_preview/01_<nama_atau_email>.html` tanpa mengirim email.
   - `--send` : Kirim email HTML via Gmail SMTP SSL (`smtp.gmail.com:465`), jeda antar email configurable, progress terminal `[OK]`/`[FAILED]`, dan log otomatis ke `send_log.csv`.
   - `--ui` : Jalankan antarmuka web lokal di browser.
3. **Web UI Lokal** (`app.py` + `web/`)
   - Tambah template HTML baru (upload `.html` + gambar, upload `.zip` export RGE Studio, atau paste kode HTML) dengan deteksi placeholder otomatis.
   - Drag-and-drop file `.xlsx` dengan validasi pre-flight real-time.
   - Live preview Desktop & Mobile per penerima (navigasi Sebelumnya/Berikutnya atau klik baris).
   - Daftar penerima dengan pencarian, centang seleksi, konfirmasi alamat email sebelum kirim, progress pengiriman langsung, dan viewer `send_log.csv`.
4. **Mode Gambar Hibrida (Embed vs URL Langsung)**
   - Saat `--preview` CLI: path relatif `images/...` otomatis diarahkan ke `../images/...` agar tampil benar di browser.
   - Saat Web UI preview: gambar disajikan melalui route lokal `/assets/<template_id>/...`.
   - Saat `--send` (dapat dipilih di Web UI, `.env`, atau flag `--image-mode`):
     - **`embed` *(default)***: gambar lokal (`images/...`) **dan** URL gambar dari Excel (`http://` / `https://`) otomatis diunduh (di-cache per batch agar URL sama hanya diunduh sekali) dan disematkan langsung ke email sebagai inline **MIME CID** (`cid:...`). Jika URL gagal diunduh / bukan file gambar / melebihi 10 MB, baris tersebut langsung ditandai **`FAILED`**.
     - **`url`**: URL gambar eksternal dari Excel tetap memakai link eksternal. Untuk gambar lokal `images/...`, dipakai `ASSET_BASE_URL` jika diisi di `.env`, atau fallback CID embed jika kosong.

---

## Struktur Proyek

```text
EmailGenerator/
├── .env.example          # Contoh konfigurasi Gmail SMTP, Subject, delay, dan aset
├── .gitignore            # Abaikan .env, output_preview/, send_log.csv, cache Python
├── requirements.txt      # Dependensi Python (openpyxl, python-dotenv, flask)
├── index.html            # File asli hasil export RGE Studio (tidak diubah)
├── images/               # Aset gambar template utama
├── template.html         # Template aktif dengan placeholder dinamis {{...}}
├── templates/            # Penyimpanan template tambahan yang diunggah lewat Web UI
├── data.xlsx             # Contoh data penerima & variabel
├── email_engine.py       # Mesin dinamis (regex, Excel, validasi, CID, SMTP, log)
├── main.py               # Entry point CLI (--init-excel, --preview, --send, --ui)
├── app.py                # Server Flask untuk Web UI lokal
├── web/                  # Antarmuka Web UI (index.html, styles.css, app.js)
├── tests/                # Unit & API tests (SMTP di-mock, tidak mengirim email asli)
└── output_preview/       # Folder hasil render dry-run (dibuat otomatis)
```

---

## Instalasi

Pastikan Python **3.10+** sudah terpasang, lalu jalankan:

```powershell
python -m pip install -r requirements.txt
```

Salin `.env.example` menjadi `.env`:

```powershell
Copy-Item .env.example .env
```

Isi konfigurasi di file `.env`:

```dotenv
GMAIL_USER=nama.anda@gmail.com
GMAIL_APP_PASSWORD=xxxx xxxx xxxx xxxx
SENDER_NAME=Student Affairs Universitas Ciputra
EMAIL_SUBJECT=Selamat atas Prestasi {{WINNER_NAME}}!
SEND_DELAY_SECONDS=2.5
IMAGE_MODE=embed
ASSET_BASE_URL=
SMTP_HOST=smtp.gmail.com
SMTP_PORT=465
```

> **Catatan:** Jangan pernah meng-commit file `.env` ke Git. File `.env` sudah masuk ke `.gitignore`.

---

## Cara Membuat Google App Password (Gmail)

Gmail mewajibkan **App Password** (16 digit) — **bukan** password login Google biasa:

1. Buka [myaccount.google.com/security](https://myaccount.google.com/security).
2. Pastikan **2-Step Verification (Verifikasi 2 Langkah)** dalam keadaan **Aktif**.
3. Di kotak pencarian atas halaman akun Google, ketik **App passwords** (Sandi aplikasi), lalu buka menunya.
4. Beri nama aplikasi, misalnya `MailForge`, lalu klik **Create / Buat**.
5. Salin 16 karakter password yang muncul dan tempelkan ke `GMAIL_APP_PASSWORD` di file `.env` (spasi boleh dibiarkan atau dihapus, aplikasi otomatis membersihkannya).

---

## Cara Penggunaan (CLI)

### 1. Buat Template Excel Otomatis
```powershell
python main.py --init-excel
```
Jika `data.xlsx` sudah ada dan ingin ditimpa:
```powershell
python main.py --init-excel --force
```

### 2. Preview / Dry-Run (Default)
```powershell
python main.py
# atau eksplisit:
python main.py --preview
```
Buka file HTML hasil render di folder `output_preview/` menggunakan browser untuk memeriksa tata letak dan isi data.

### 3. Kirim Email via Gmail SMTP
```powershell
python main.py --send
```
Program akan menampilkan pre-flight check dan daftar alamat penerima, lalu meminta konfirmasi `ya` sebelum mulai mengirim. Gunakan `--yes` untuk melewati konfirmasi interaktif.

### Opsi CLI Tambahan
- `--template path/ke/template.html`
- `--excel path/ke/data.xlsx`
- `--output-dir folder_preview`
- `--log-file path/ke/send_log.csv`
- `--env-file path/ke/.env`
- `--image-mode embed|url` (default `embed`)

---

## Cara Penggunaan (Web UI)

Anda cukup **double-click** file [run_app.bat](run_app.bat), atau jalankan perintah berikut untuk membuka antarmuka web lokal di browser:

```powershell
python main.py --ui
```

Secara default aplikasi berjalan di `http://127.0.0.1:5000` (ubah port dengan `--port 8080`, atau matikan auto-open browser dengan `--no-browser`).

Alur kerja di Web UI:
1. Pilih template dari dropdown atas, atau klik **Template Baru** untuk mengunggah `.html` / `.zip` export RGE Studio (atau paste kode HTML langsung).
2. Klik **Format Excel** jika ingin mengunduh file `.xlsx` kosong sesuai variabel template yang sedang aktif.
3. Seret & lepas (drag-and-drop) file `.xlsx` ke kotak upload (atau klik **Muat data.xlsx**).
4. Periksa status pre-flight check, centang/hapus centang penerima, lalu klik baris mana saja untuk melihat preview Desktop/Mobile di panel kanan.
5. Klik **Kirim ke N Penerima** untuk memeriksa ulang daftar lengkap email tujuan, lalu konfirmasi pengiriman dan pantau progress langsung.

---

## Menambah Variabel / Placeholder Baru Tanpa Ubah Kode

1. Buka `template.html` (atau buat template baru lewat Web UI).
2. Tambahkan placeholder baru dengan format `{{NAMA_VARIABEL}}`, misalnya `{{TANGGAL_LOMBA}}`.
3. Tambahkan kolom `TANGGAL_LOMBA` (huruf besar/kecil bebas) di file Excel, atau jalankan `python main.py --init-excel --force` untuk membuat Excel baru otomatis.
4. Jalankan `--preview` atau unggah ulang Excel di Web UI — variabel langsung terdeteksi dan ter-render.

---

## Catatan Teknis Gambar Statis di Gmail

- **Default (`ASSET_BASE_URL` kosong):** Gambar lokal disematkan sebagai lampiran inline MIME CID (`cid:...`). Tag `<img src="cid:...">` tampil dengan baik di Gmail dan sebagian besar email client, **tetapi**:
  - Beberapa email client (termasuk Gmail web) sering mengabaikan CSS `background-image: url('cid:...')` pada tabel header/divider.
  - Ukuran setiap email bertambah sebesar total ukuran file gambar lokal (~2,1 MB untuk `template.html` bawaan).
- **Rekomendasi produksi (`ASSET_BASE_URL` diisi):** Unggah isi folder `images/` ke hosting publik (CDN, web kampus, object storage, atau GitHub Pages), lalu isi `ASSET_BASE_URL=https://domain-anda.com/email-assets` di `.env`. Semua gambar termasuk `background-image` akan tampil ringan dan konsisten di Gmail.

---

## Menjalankan Pengujian

Semua pengujian otomatis memakai mock SMTP (tidak pernah mengirim email sungguhan):

```powershell
python -m pytest -v
```
