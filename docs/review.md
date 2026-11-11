# Review: README.md (Fase 5)

Ditulis oleh DeepSeek Harness terhadap commit `511c78f` + `README.md` dari Codex.
Diff Codex: **hanya `README.md`** (30 baris, file baru). Nol file terlacak berubah — batas dipatuhi.

---

## Temuan

### 1. README tidak menyebut file Excel sumbernya — [TINGGI]

README mengajarkan `python skp_otomatis.py` seolah langsung jalan. Padahal skrip mencari `data_skp.xlsx` di folder kerja, dan **folder ini tidak punya file `.xlsx` sama sekali**.

- Bukti kode: `skp_otomatis.py:19` (`FILE_EXCEL = "data_skp.xlsx"`), `:165-176` (pesan "File Excel ... tidak ditemukan")
- Bukti lapangan: `Get-ChildItem *.xlsx` → kosong

Akibat: pengguna baru mengikuti README, menjalankan perintah pertama, dan langsung kena error. README-nya benar tapi tidak cukup untuk berhasil.

Saran: satu paragraf "Sebelum menjalankan: siapkan `data_skp.xlsx` di folder ini, atau tunjuk file lain dengan `--file=namafile.xlsx`."

### 2. README tidak menyebut syarat browser port 9222 — [TINGGI]

Skrip tidak membuka browsernya sendiri; ia **menempel ke browser yang sudah berjalan** dengan remote debugging di `localhost:9222`, lalu memastikan halamannya halaman `pengukuran/harian`.

- Bukti kode: `skp_otomatis.py:814` (`connect_over_cdp("http://localhost:9222")`), `:822-824` (`STOPPED: open the Daily Activities page`)
- Bukti kode: `:809` (gagal bila browser tidak menjawab remote debugging)

Akibat: ini langkah paling mudah gagal dan paling tidak jelas bagi pemula, tapi sama sekali tidak ada di README.

Saran: bagian "Persiapan" yang menyebut browser harus dibuka dengan remote debugging dan halaman Aktivitas Harian sudah terbuka.

### 3. README tidak menjelaskan `--simpan` dan arti mode uji — [TINGGI]

Default aplikasi ini adalah **mode uji**: tanpa `--simpan`, tidak ada yang tersimpan ke E-Kinerja. README tidak menyebut `--simpan` sama sekali, jadi README hanya mengajarkan dua perintah yang keduanya tidak menyimpan apa pun.

- Bukti kode: `skp_otomatis.py:69` (`--simpan ... tanpa opsi ini = mode uji`), `:112` (`SIMPAN = ARGS.simpan`)

Ini soal keselamatan, bukan kelengkapan: pengguna bisa mengira sudah menginput padahal belum, atau sebaliknya menyalakan `--simpan` tanpa sadar akibatnya.

Saran: satu baris tegas — "Tanpa `--simpan` aplikasi hanya menguji dan tidak menyimpan. Tambahkan `--simpan` hanya kalau sudah yakin."

### 4. `pip install -r requirements-build.txt` adalah daftar dependency build — [SEDANG]

README memakai file itu sebagai langkah "pasang dependency" untuk menjalankan aplikasi. Isinya termasuk `pyinstaller` (khusus membangun `.exe`).

- Bukti: `requirements-build.txt` → pandas, openpyxl, playwright, pyinstaller
- Bukti mesin ini: pandas 3.1.1 ✅, openpyxl 3.1.5 ✅, playwright ✅, **pyinstaller belum terpasang**

Akibat: perintahnya tetap berhasil, tapi memasang satu paket besar yang tidak dibutuhkan hanya untuk menjalankan. Nama filenya sendiri (`-build`) sudah menandakan ini bukan daftar runtime.

Saran: sebutkan bahwa tiga paket pertama cukup untuk menjalankan; `pyinstaller` hanya untuk build.

### 5. Opsi penting lain tidak terdokumentasi — [RENDAH]

`--file`, `--sheet`, `--daftar-sheet`, `--batas`, `--version` tidak disebut. Yang paling berjasa mencegah kebingungan adalah `--file` (untuk Excel bernama lain) dan `--daftar-sheet`.

- Bukti kode: `skp_otomatis.py:71-96`

### 6. Inno Setup disebut "dibutuhkan" tanpa cara mendapatkannya — [RENDAH]

README menyebut "Build membutuhkan Python 3.11+ dan Inno Setup 6" tanpa tautan atau perintah pemasangan. `build_installer.bat:44` memberi pesan yang sama informatifnya.

---

## Yang sudah benar

- Judul, satu paragraf identitas aplikasi, dan kedua jalur build akurat terhadap `build.ps1` dan `build_installer.bat`.
- `--cek` dijelaskan tepat sesuai bantuan aslinya (`skp_otomatis.py:64-66`).
- Tidak ada emoji, tidak ada klaim karangan, tidak menyentuh file lain, tidak melakukan `git commit`.

## Catatan di luar README (tidak diusulkan diperbaiki hari ini)

- `build.ps1:5-10` mencari Python 3.11/3.12/3.13, sedangkan mesin ini punya 3.14.7. Ada fallback ke `python.exe` di `:11-14`, jadi build tetap mungkin — tapi jalur utamanya tidak menyebut 3.14.
