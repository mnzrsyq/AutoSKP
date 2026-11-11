# SKP Otomatis

Aplikasi desktop Windows berbasis Python untuk mengisi form aktivitas harian E-Kinerja/SKP secara otomatis dari data Excel.

## Menjalankan

Pasang dependency:

```powershell
pip install -r requirements-build.txt
```

Jalankan perintah berikut untuk membuka GUI:

```powershell
python skp_otomatis.py
```

Periksa file Excel tanpa membuka browser:

```powershell
python skp_otomatis.py --cek
```

## Build

- `.\build.ps1` menghasilkan `dist\SKP-Otomatis.exe`.
- `.\build_installer.bat` menghasilkan `dist\installer\SKP-Otomatis-Setup.exe`.

Build membutuhkan Python 3.11+ dan Inno Setup 6.
