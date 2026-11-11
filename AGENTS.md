<!-- antislop:start -->
## antislop
For UI, copy, people, mobile layout, or code comments work, read these installed skill files directly (use these paths even if a same-named global skill exists):
- Core filter, always on: `antislop`: `.codex/skills/antislop/SKILL.md`
- UI / visual: `antislop-ui`: `.codex/skills/antislop-ui/SKILL.md`
Before starting, follow the core's "Two Usage Modes" section in strict order: explicit session instruction first, then global preference, then ask. A session instruction always wins. For a resolved mode, say `antislop active: <mode> (session override).` or `antislop active: <mode> (global preference).` once before presenting findings or making edits, using the actual mode and source. Acknowledging the user's request without naming the source does not replace this notice.
Only an explicit choice of antislop during or after selects a session mode. A request to review, audit, or avoid file edits does not select a mode; read the global preference in that case. Another skill's mode does not select antislop's mode.
If the mode is unresolved, ask during/after and end the response; wait for the answer before any UI review, planning, or concept. For read-only tasks, put the active-mode notice only at the start of the final answer, never in progress messages. For editing tasks, announce before the first edit and omit it from the final answer.
To update antislop later: `npx antislop-ai --update`, or run `npx antislop-ai` and pick Overwrite them.
<!-- antislop:end -->

# AGENTS.md

Aturan untuk semua agent di repo ini (Codex, DeepSeek Harness, lainnya).
Baca sampai habis sebelum menyentuh kode.

## Repo ini apa

Aplikasi desktop Windows berbasis Python untuk mengisi form aktivitas harian E-Kinerja (SKP) secara otomatis dari data Excel, dipakai pegawai untuk pelaporan kinerja tanpa mengetik ulang satu per satu.

## Perintah

| Perintah | Arti |
|---|---|
| `python skp_otomatis.py` | menjalankan versi pengembangan; membuka GUI desktop |
| `python skp_otomatis.py --cek` | memeriksa isi Excel dan menampilkan ringkasan; browser tidak dibuka, tidak menyimpan |
| `python skp_otomatis.py --help` | daftar semua opsi CLI |
| `python skp_otomatis.py --daftar-sheet` | menampilkan daftar sheet di file Excel |
| `.\build.ps1` | build: PyInstaller one-file menjadi `dist\SKP-Otomatis.exe` |
| `.\build_installer.bat` | build exe + installer Inno Setup menjadi `dist\installer\SKP-Otomatis-Setup.exe` |
| belum ada | test otomatis — repo ini tidak punya test suite |
| belum ada | lint — repo ini tidak punya linter |

Catatan menjalankan:

- Dependency pengembangan: `pip install -r requirements-build.txt` (pandas, openpyxl, playwright, pyinstaller).
- Tanpa opsi `--simpan`, skrip berjalan dalam **mode uji** dan tidak menyimpan apa pun ke E-Kinerja. Jangan pernah menambahkan `--simpan` saat menguji.
- Entry point hanya `skp_otomatis.py`. `webview_ui.py` adalah modul pendukung, bukan program yang dijalankan sendiri.

## Aturan keras

1. Baca file sebelum mengubahnya. Jangan menebak isi file.
2. Jangan menambah dependency tanpa menyebut alasan dan ukurannya.
3. Jangan pernah menulis API key, token, atau path absolut ke dalam repo.
4. Jangan mengubah file di luar yang diminta.
5. Jangan menjalankan perintah destruktif (`git reset --hard`, hapus folder) tanpa izin.
6. Jangan meng-commit isi `build/`, `dist/`, `dist-fallback/`, atau file `.exe`/`.pkg` — sudah diabaikan `.gitignore`, biarkan begitu.
7. Jangan menyentuh blok `<!-- antislop:start -->` sampai `<!-- antislop:end -->` di file ini; blok itu dikelola perintah `npx antislop-ai`, bukan diedit tangan.

## Cara kerja

- Satu tugas, satu irisan yang hasilnya bisa dilihat. Jangan tiga fitur sekaligus.
- Kalau spesifikasi ambigu, tanya satu pertanyaan.
- Kalau perintah gagal, baca errornya, jangan ulangi perintah yang sama.

## Definisi selesai

- build atau test bersih
- kamu menyebutkan cara mengujinya
- kamu menyebutkan file yang berubah dan yang belum dikerjakan

## Bahasa

Indonesia, ringkas. Sebut file dengan path relatif.
