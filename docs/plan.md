# Rencana: README.md

1. Buat satu file baru `README.md` di root repo. Bahasa Indonesia, ringkas, tanpa emoji.
2. Isi bagian pertama: satu paragraf apa aplikasi ini — aplikasi desktop Windows (Python) untuk mengisi form aktivitas harian E-Kinerja/SKP otomatis dari data Excel.
3. Isi bagian "Menjalankan": `pip install -r requirements-build.txt` untuk dependency, lalu `python skp_otomatis.py` untuk membuka GUI, dan `python skp_otomatis.py --cek` untuk memeriksa file Excel tanpa membuka browser.
4. Isi bagian "Build": `.\build.ps1` menghasilkan `dist\SKP-Otomatis.exe`; `.\build_installer.bat` menghasilkan `dist\installer\SKP-Otomatis-Setup.exe`. Sebutkan bahwa build butuh Python 3.11+ dan Inno Setup 6.
5. Batasan: hanya buat `README.md`. Jangan ubah file lain, jangan `git commit`, jangan jalankan aplikasi dengan `--simpan`.
