# E-Rapor SMP Kristen 1 YPK Malang

Aplikasi rapor berbasis Google Apps Script + Google Sheets. Repositori ini
menyimpan kodenya dan mengirimkannya ke Apps Script secara otomatis.

## Isi repositori

| Berkas | Keterangan |
|---|---|
| `src/Code.gs` | Seluruh logika aplikasi (server) |
| `src/Index.html` | Seluruh tampilan aplikasi (klien) |
| `src/Database.gs` | Hanya `doGet()` dan `include()` — pintu masuk aplikasi web |
| `src/appsscript.json` | Pengaturan proyek dan izin (scope) |
| `.clasp.json` | Penghubung folder `src` dengan proyek Apps Script |
| `.github/workflows/deploy.yml` | Deploy otomatis saat ada perubahan di `main` |
| `deploy.ps1` / `deploy.sh` | Deploy manual dari komputer |

> **Jangan menempelkan isi `Code.gs` ke `Database.gs`.** Apps Script memakai satu
> ruang nama bersama, jadi deklarasi yang sama di dua berkas menimbulkan galat
> `Identifier 'SPREADSHEET_ID' has already been declared`.

---

## Persiapan sekali saja

### 1. Pasang clasp dan masuk ke akun Google

```bash
npm install -g @google/clasp@2.4.2
clasp login
```

Jalankan ini memakai akun Google yang memiliki proyek Apps Script-nya
(`smp4ypk1@gmail.com`). Perintah `clasp login` membuat berkas kredensial:

- Windows: `C:\Users\<nama>\.clasprc.json`
- Linux/macOS: `~/.clasprc.json`

### 2. Nyalakan Apps Script API

Buka <https://script.google.com/home/usersettings> lalu nyalakan
**Google Apps Script API**. Tanpa ini `clasp push` ditolak.

### 3. Ambil tiga nilai yang dibutuhkan

**SCRIPT_ID** — dari alamat editor Apps Script:

```
https://script.google.com/home/projects/<SCRIPT_ID>/edit
```

**DEPLOYMENT_ID** — buka editor Apps Script → **Deploy → Manage deployments**,
salin id deployment yang sedang dipakai (diawali `AKfycb`). Atau:

```bash
clasp deployments
```

Nilai inilah yang membuat **alamat aplikasi tidak berubah** setiap kali deploy.

**CLASP_CREDENTIALS** — seluruh isi berkas `.clasprc.json` tadi:

```powershell
# Windows PowerShell
Get-Content "$HOME\.clasprc.json" | Set-Clipboard
```

```bash
# Linux/macOS
cat ~/.clasprc.json
```

### 4. Simpan sebagai Secret di GitHub

Repositori → **Settings → Secrets and variables → Actions → New repository secret**:

| Nama Secret | Isi |
|---|---|
| `CLASP_CREDENTIALS` | seluruh isi `.clasprc.json` |
| `SCRIPT_ID` | id proyek Apps Script |
| `DEPLOYMENT_ID` | id deployment yang dipakai sekarang |

Isi `.clasprc.json` setara dengan kunci masuk ke akun Google Anda untuk Apps
Script. Simpan hanya sebagai Secret, jangan pernah ikut ter-commit — berkas itu
sudah didaftarkan di `.gitignore`.

---

## Cara memakai

### Deploy otomatis

Setiap `git push` ke cabang `main` yang menyentuh folder `src/` akan:

1. mengirim kode ke Apps Script (`clasp push`),
2. memperbarui deployment yang sudah ada, sehingga **alamat aplikasi tetap sama**.

```bash
git add src/
git commit -m "Perbaiki deskripsi rapor"
git push
```

Bisa juga dijalankan tanpa commit lewat tab **Actions → Deploy ke Apps Script →
Run workflow**.

### Deploy manual dari komputer

```powershell
# Windows
.\deploy.ps1
.\deploy.ps1 -Keterangan "Tambah menu Kokurikuler"
.\deploy.ps1 -HanyaPush          # kirim kode saja, belum dipublikasikan
```

```bash
# Linux/macOS
DEPLOYMENT_ID=AKfycb... ./deploy.sh "Tambah menu Kokurikuler"
```

### Mengambil kode terbaru dari Apps Script ke repositori

Bila ada perubahan yang diketik langsung di editor Apps Script:

```bash
clasp pull
git add src/ && git commit -m "Selaraskan dengan editor Apps Script" && git push
```

---

## Yang TIDAK disimpan di repositori ini

Hal-hal berikut tersimpan di Google Spreadsheet, bukan di kode, jadi aman dari
GitHub dan tidak ikut tertimpa saat deploy:

- **API Key Gemini** (tiga kunci) — sheet `DB_Pengaturan`
- Seluruh data nilai, siswa, guru, kokurikuler, dan pemetaan mapel
- Kata sandi admin (hanya tersimpan sebagai ringkasan/hash) dan sesi login
- Logo, tanda tangan, dan stempel — sheet `DB_Aset`

Artinya deploy tidak pernah menghapus data sekolah; yang tergantikan hanya kode.

---

## Bila gagal

| Pesan | Penyebab dan jalan keluar |
|---|---|
| `User has not enabled the Apps Script API` | Nyalakan di <https://script.google.com/home/usersettings> |
| `Invalid credentials` / `invalid_grant` | Kredensial kedaluwarsa. Jalankan `clasp login` lagi, lalu perbarui Secret `CLASP_CREDENTIALS` |
| `Script function not found: doGet` | `src/Database.gs` tidak ikut terkirim atau isinya terhapus |
| `Identifier ... has already been declared` | Isi `Code.gs` tertempel juga di berkas lain |
| Alamat aplikasi berubah | `DEPLOYMENT_ID` salah atau kosong, sehingga dibuat deployment baru |

## Setelah deploy pertama

1. Buka aplikasinya, masuk sebagai admin.
2. Menu **Pengaturan** → lengkapi identitas sekolah, dan tekan **Uji Koneksi AI**
   bila memakai deskripsi rapor dengan AI.
3. Menu **Data Mapel** → tombol **Isi dari Data Mapel** untuk tiap tingkat kelas.
