"""Auto desktop app for daily activity forms."""
import argparse
import datetime
import glob
import hashlib
import json
import os
import re
import sys
import urllib.parse
import urllib.request
import urllib.error
import subprocess
import threading

import pandas as pd

# ====== PENGATURAN ======
FILE_EXCEL = "data_skp.xlsx"
TOMBOL_SIMPAN = os.environ.get("AUTOSKP_SAVE_BUTTON", "Save & Review")
FORM = "#formIn_284"               # id form di popup
# ========================


VERSI = "2.0.1"
SUMBER = None
GUI_MODE = False


def buat_parser():
    p = argparse.ArgumentParser(
        prog="python skp_otomatis.py",
        allow_abbrev=False,
        add_help=False,
        formatter_class=argparse.RawDescriptionHelpFormatter,
        description=(
            "Auto - mengisi Kegiatan Harian dari Excel atau Google Sheets.\n"
            "Tanpa opsi apa pun = buka antarmuka desktop."
        ),
        epilog=(
            "contoh:\n"
            "  python skp_otomatis.py --daftar-sheet              lihat sheet apa saja di Excel\n"
            "  python skp_otomatis.py --cek                       cek isi Excel (tanpa buka browser)\n"
            "  python skp_otomatis.py                             uji isi form (tidak menyimpan)\n"
            "  python skp_otomatis.py --sheet=Desember            uji isi form untuk sheet Desember\n"
            "  python skp_otomatis.py --simpan --batas=1          simpan 1 baris (tes pertama)\n"
            "  python skp_otomatis.py --simpan --sheet=November   simpan semua baris siap di sheet November\n"
            "\n"
            "sebelum jalan:\n"
            "  1. Google Chrome atau Microsoft Edge terbuka, sudah login,\n"
            "     dan berada di halaman Kegiatan Harian.\n"
            "  2. File Excel sudah ditutup.\n"
            "\n"
            "catatan:\n"
            "  - Hanya baris yang LENGKAP dan tanggalnya tidak melewati hari ini yang diinput\n"
            "    (web menolak tanggal setelah hari ini). Baris lain dilewati.\n"
            "  - Baris yang sudah tersimpan dicatat di progres_<sheet>.json, jadi tidak diinput dobel.\n"
            "  - Nama sheet yang mengandung spasi: --sheet=\"Nama Sheet\""
        ),
    )
    p.add_argument("-h", "--help", action="help", help="tampilkan bantuan ini, lalu keluar")
    mode = p.add_mutually_exclusive_group()
    mode.add_argument(
        "--cek", action="store_true",
        help="hanya periksa isi Excel dan tampilkan ringkasan (browser tidak dibuka)",
    )
    mode.add_argument(
        "--simpan", action="store_true",
        help="benar-benar menyimpan ke Auto (tanpa opsi ini = mode uji)",
    )
    p.add_argument(
        "--sheet", metavar="NAMA",
        help="nama sheet yang dipakai (bawaan: sheet pertama di file Excel)",
    )
    p.add_argument(
        "--batas", metavar="N", type=int,
        help="berhenti setelah N baris tersimpan (dipakai bersama --simpan)",
    )
    p.add_argument(
        "--file", metavar="NAMAFILE",
        help="file Excel yang dipakai (bawaan: data_skp.xlsx, atau satu-satunya data_skp*.xlsx di folder)",
    )
    p.add_argument("--sumber", metavar="PATH_ATAU_URL", help="file Excel lokal atau URL Google Sheets yang dapat diakses sebagai CSV")
    p.add_argument("--gui", action="store_true", help="buka antarmuka desktop")
    p.add_argument(
        "--daftar-sheet", action="store_true",
        help="tampilkan daftar sheet di file Excel, lalu keluar",
    )
    p.add_argument("--run", action="store_true", help=argparse.SUPPRESS)
    p.add_argument("--preview-json", action="store_true", help=argparse.SUPPRESS)
    p.add_argument("--rows", metavar="NOMOR", help=argparse.SUPPRESS)
    p.add_argument("--hari-ini", metavar="YYYY-MM-DD", help=argparse.SUPPRESS)  # untuk pengujian
    p.add_argument(
        "--version", action="version", version=f"Auto {VERSI}",
        help="tampilkan versi script, lalu keluar",
    )
    p._optionals.title = "opsi"
    return p


_parser = buat_parser()
ARGS = _parser.parse_args()
if ARGS.batas is not None and ARGS.batas < 1:
    _parser.error("--batas harus berupa angka 1 atau lebih")
try:
    HARI_INI = (
        datetime.date.fromisoformat(ARGS.hari_ini) if ARGS.hari_ini else datetime.date.today()
    )
except ValueError:
    _parser.error("--hari-ini harus berformat YYYY-MM-DD")

SIMPAN = ARGS.simpan
CEK = ARGS.cek
BATAS = ARGS.batas
SHEET = ARGS.sheet
SUMBER = ARGS.sumber
GUI_MODE = ARGS.gui or (len(sys.argv) == 1)
if ARGS.file:
    FILE_EXCEL = ARGS.file

# Nama kolom Excel yang dibaca (baris pertama file Excel)
K_TANGGAL = "Tanggal"
K_JENIS = "Jenis"
K_URAIAN = "Uraian"
K_RENCANA = "Rencana Aksi"
K_OUTPUT = "Output"
K_JUMLAH = "Jumlah"
K_MULAI = "Jam Mulai"
K_SELESAI = "Jam Selesai"
K_BIAYA = "Biaya"                  # opsional

def kelompok_format(jenis):
    """Klasifikasikan jenis kegiatan meski sel memuat keterangan tambahan."""
    teks = re.sub(r"\s+", " ", str(jenis)).strip().casefold()
    if teks.startswith(("tugas pokok", "tugas tambahan")):
        return "lengkap"
    if teks.startswith(("dinas luar", "bebas piket")):
        return "ringkas"
    return "tidak dikenal"


# ---------------------------------------------------------------- Excel

def ambil(row, kolom):
    """Ambil isi sel; kosong -> ''."""
    if kolom not in row.index:
        return ""
    v = row[kolom]
    if pd.isna(v):
        return ""
    return v


def format_jam(v):
    if v == "":
        return ""
    if hasattr(v, "hour"):
        return f"{v.hour:02d}:{v.minute:02d}"
    s = str(v).strip().replace(".", ":")
    m = re.match(r"^(\d{1,2}):(\d{2})", s)
    if not m:
        raise ValueError(f"Format jam tidak dikenali: {v!r} (pakai contoh 08:00)")
    return f"{int(m.group(1)):02d}:{m.group(2)}"


def format_angka(v):
    try:
        return str(int(float(v)))
    except (TypeError, ValueError):
        return str(v).strip()


def cari_file():
    if os.path.exists(FILE_EXCEL):
        return FILE_EXCEL
    cocok = [
        f for f in sorted(glob.glob("data_skp*.xlsx"))
        if not os.path.basename(f).startswith("~$")
    ]
    if len(cocok) == 1:
        print(f"File '{FILE_EXCEL}' tidak ada, memakai '{cocok[0]}'.")
        return cocok[0]
    raise SystemExit(
        f"File Excel '{FILE_EXCEL}' tidak ditemukan di folder ini. "
        "Ganti nama file-nya jadi data_skp.xlsx, atau pakai --file=namafile.xlsx"
    )


def baca_excel():
    nama_file = SUMBER or cari_file()
    try:
        if nama_file.startswith(("https://docs.google.com/spreadsheets/", "http://docs.google.com/spreadsheets/")):
            parsed = urllib.parse.urlparse(nama_file)
            if "/d/" not in parsed.path:
                raise SystemExit("Tautan Google Sheets tidak dikenali. Salin URL dari Google Sheets.")
            sheet_id = parsed.path.split("/d/", 1)[1].split("/", 1)[0]
            query = urllib.parse.parse_qs(parsed.query)
            fragment = urllib.parse.parse_qs(parsed.fragment)
            gid = query.get("gid", fragment.get("gid", ["0"]))[0]
            csv_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"
            with urllib.request.urlopen(csv_url, timeout=30) as response:
                df = pd.read_csv(response)
            return nama_file, "Google Sheet", ["Google Sheet"], df
        xl = pd.ExcelFile(nama_file)
        sheet = SHEET or xl.sheet_names[0]
        if sheet not in xl.sheet_names:
            raise SystemExit(
                f"Sheet '{sheet}' tidak ada. Sheet yang tersedia: {', '.join(xl.sheet_names)}"
            )
        df = xl.parse(sheet)
    except urllib.error.HTTPError as exc:
        if SUMBER and "docs.google.com/spreadsheets" in SUMBER:
            raise SystemExit(
                f"Google menolak ekspor spreadsheet (HTTP {exc.code}). Pastikan link valid dan aksesnya "
                "di Bagikan > Akses umum diatur ke 'Siapa pun yang memiliki link' sebagai Pelihat. "
                "Sheet yang aksesnya dibatasi akun belum didukung."
            )
        raise SystemExit(f"Gagal mengambil sumber data (HTTP {exc.code}). Periksa kembali link dan koneksi internet.")
    except urllib.error.URLError as exc:
        raise SystemExit(f"Tidak bisa terhubung ke sumber data: {exc.reason}. Periksa koneksi internet.")
    except PermissionError:
        raise SystemExit("File Excel tidak bisa dibuka. Tutup dulu Excel-nya, lalu coba lagi.")
    df.columns = [re.sub(r"\s+", " ", str(c)).strip() for c in df.columns]
    return nama_file, sheet, xl.sheet_names, df


def file_progres(sheet):
    aman = re.sub(r"[^A-Za-z0-9_-]", "_", sheet)
    if SUMBER and SUMBER.startswith("http"):
        aman += "_" + hashlib.sha256(SUMBER.encode("utf-8")).hexdigest()[:10]
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    folder = os.path.join(base, "SKP Otomatis")
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, f"progres_{aman}.json")


def muat_progres(sheet):
    f = file_progres(sheet)
    if os.path.exists(f):
        with open(f) as fh:
            return set(json.load(fh))
    return set()


def simpan_progres(sheet, selesai):
    with open(file_progres(sheet), "w") as fh:
        json.dump(sorted(selesai), fh)


def periksa(df, selesai):
    """Pisahkan baris: siap diinput, belum lengkap, tanggal belum bisa, sudah tersimpan."""
    siap, belum_lengkap, nanti, sudah = [], [], [], []
    for i, row in df.iterrows():
        no = i + 2                      # nomor baris di Excel (baris 1 = judul)
        if no in selesai:
            sudah.append(no)
            continue

        kurang = []
        tgl = pd.to_datetime(ambil(row, K_TANGGAL), dayfirst=True, errors="coerce")
        if pd.isna(tgl):
            kurang.append(K_TANGGAL)
        elif tgl.date() > HARI_INI:
            nanti.append(no)
            continue

        jenis = str(ambil(row, K_JENIS) or "Tugas Pokok").strip()
        uraian = str(ambil(row, K_URAIAN)).strip()
        rencana = str(ambil(row, K_RENCANA)).strip()
        output = str(ambil(row, K_OUTPUT)).strip()
        jumlah = format_angka(ambil(row, K_JUMLAH))
        try:
            jam_mulai = format_jam(ambil(row, K_MULAI))
        except ValueError:
            jam_mulai = ""
        try:
            jam_selesai = format_jam(ambil(row, K_SELESAI))
        except ValueError:
            jam_selesai = ""
        biaya = ambil(row, K_BIAYA)

        if not uraian:
            kurang.append(K_URAIAN)
        kelompok = kelompok_format(jenis)
        if kelompok == "lengkap" and not rencana:
            kurang.append(K_RENCANA)
        elif kelompok == "tidak dikenal":
            kurang.append(K_JENIS)
        if not output:
            kurang.append(K_OUTPUT)
        if not jumlah:
            kurang.append(K_JUMLAH)
        if kelompok == "lengkap":
            if not jam_mulai:
                kurang.append(K_MULAI)
            if not jam_selesai:
                kurang.append(K_SELESAI)

        if kurang:
            tgl_teks = "?" if pd.isna(tgl) else tgl.strftime("%d/%m/%Y")
            belum_lengkap.append((no, tgl_teks, kurang))
            continue

        siap.append(
            dict(
                no=no, y=tgl.year, m=tgl.month, d=tgl.day, jenis=jenis,
                uraian=uraian, rencana=rencana, output=output, jumlah=jumlah,
                jam_mulai=jam_mulai, jam_selesai=jam_selesai, biaya=biaya,
            )
        )
    return siap, belum_lengkap, nanti, sudah


def ringkas(daftar, batas=12):
    teks = ", ".join(str(x) for x in daftar[:batas])
    if len(daftar) > batas:
        teks += f", ... (+{len(daftar) - batas} lagi)"
    return teks


def tampilkan_ringkasan(nama_file, sheet, semua_sheet, df, siap, belum_lengkap, nanti, sudah):
    print(f"File     : {nama_file}")
    print(f"Sheet    : {sheet}  (other sheets: {', '.join(s for s in semua_sheet if s != sheet)})")
    print(f"Today    : {HARI_INI.strftime('%m/%d/%Y')}")
    print(f"Total data rows         : {len(df)}")
    print(f"Already recorded        : {len(sudah)}")
    print(f"READY to process        : {len(siap)}  (Excel rows: {ringkas([b['no'] for b in siap])})")
    print(f"Incomplete               : {len(belum_lengkap)}")
    for no, tgl_teks, kurang in belum_lengkap[:10]:
        print(f"    row {no} ({tgl_teks}): missing {', '.join(kurang)}")
    if len(belum_lengkap) > 10:
        print(f"    ... (+{len(belum_lengkap) - 10} more rows)")
    print(f"Future dates             : {len(nanti)}  (the website rejects dates after today)")
    print()


def detail_status(row, no, status, kurang=None):
    tgl = pd.to_datetime(ambil(row, K_TANGGAL), dayfirst=True, errors="coerce")
    try:
        jam_mulai = format_jam(ambil(row, K_MULAI))
    except ValueError:
        jam_mulai = ""
    try:
        jam_selesai = format_jam(ambil(row, K_SELESAI))
    except ValueError:
        jam_selesai = ""
    return {
        "no": no,
        "tanggal": "" if pd.isna(tgl) else tgl.strftime("%d/%m/%Y"),
        "jenis": str(ambil(row, K_JENIS) or "Tugas Pokok").strip(),
        "uraian": str(ambil(row, K_URAIAN)).strip(),
        "output": str(ambil(row, K_OUTPUT)).strip(),
        "jumlah": format_angka(ambil(row, K_JUMLAH)),
        "jam_mulai": jam_mulai,
        "jam_selesai": jam_selesai,
        "kurang": kurang or [],
        "status": status,
    }


# ---------------------------------------------------------------- Desktop app

def jalankan_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Auto")
    root.geometry("800x740")
    root.minsize(680, 600)
    root.configure(bg="#f3f6fb")
    style = ttk.Style(root)
    try:
        style.theme_use("vista")
    except tk.TclError:
        style.theme_use("clam")
    style.configure("TFrame", background="#f3f6fb")
    style.configure("Card.TFrame", background="white")
    style.configure("TLabel", background="#f3f6fb", foreground="#18243a", font=("Segoe UI", 10))
    style.configure("Card.TLabel", background="white", foreground="#18243a", font=("Segoe UI", 10))
    style.configure("Title.TLabel", background="#142b4a", foreground="white", font=("Segoe UI", 20, "bold"))
    style.configure("Sub.TLabel", background="#142b4a", foreground="#d8e6f7", font=("Segoe UI", 10))
    style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), padding=(14, 9))

    appdata = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "SKP Otomatis")
    os.makedirs(appdata, exist_ok=True)
    config_path = os.path.join(appdata, "pengaturan.json")
    config = {}
    try:
        with open(config_path, encoding="utf-8") as f:
            config = json.load(f)
    except (OSError, ValueError):
        pass

    outer = ttk.Frame(root, padding=22)
    outer.pack(fill="both", expand=True)
    header = tk.Frame(outer, bg="#142b4a", padx=22, pady=18)
    header.pack(fill="x", pady=(0, 16))
    ttk.Label(header, text="Auto", style="Title.TLabel").pack(anchor="w")
    ttk.Label(header, text="Siapkan kegiatan harian dengan mudah", style="Sub.TLabel").pack(anchor="w", pady=(3, 0))

    card = ttk.Frame(outer, style="Card.TFrame", padding=18)
    card.pack(fill="x")
    ttk.Label(card, text="1. Pilih sumber data", style="Card.TLabel", font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(0, 10))
    source_var = tk.StringVar(value=config.get("jenis", "excel"))
    ttk.Radiobutton(card, text="Excel di komputer", variable=source_var, value="excel").pack(anchor="w")
    ttk.Radiobutton(card, text="Google Sheets", variable=source_var, value="google").pack(anchor="w", pady=(4, 7))

    source_row = ttk.Frame(card, style="Card.TFrame")
    source_row.pack(fill="x")
    source_var_path = tk.StringVar(value=config.get("sumber", ""))
    entry = ttk.Entry(source_row, textvariable=source_var_path)
    entry.pack(side="left", fill="x", expand=True)
    def browse():
        path = filedialog.askopenfilename(title="Pilih file Excel", filetypes=[("File Excel", "*.xlsx *.xls"), ("Semua file", "*.*")])
        if path:
            source_var_path.set(path)
    browse_btn = ttk.Button(source_row, text="Pilih file…", command=browse)
    browse_btn.pack(side="left", padx=(8, 0))
    sheet_row = ttk.Frame(card, style="Card.TFrame")
    sheet_row.pack(fill="x", pady=(10, 0))
    ttk.Label(sheet_row, text="Nama sheet Excel (opsional):", style="Card.TLabel").pack(side="left")
    sheet_var = tk.StringVar(value=config.get("sheet", ""))
    ttk.Entry(sheet_row, textvariable=sheet_var, width=28).pack(side="left", padx=(8, 0))
    ttk.Label(sheet_row, text="Kosong = sheet pertama; Google Sheets memakai tab pada tautan.", style="Card.TLabel").pack(side="left", padx=(8, 0))
    ttk.Label(card, text="Google Sheets: tempel tautan sheet yang sudah dapat diakses sebagai CSV (akses publik atau ‘Anyone with the link’).", style="Card.TLabel", wraplength=690).pack(anchor="w", pady=(8, 0))

    options = ttk.Frame(outer, style="Card.TFrame", padding=18)
    options.pack(fill="x", pady=14)
    ttk.Label(options, text="2. Pilih tindakan", style="Card.TLabel", font=("Segoe UI", 12, "bold")).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))
    mode_var = tk.StringVar(value=config.get("mode", "cek"))
    modes = [("Cek data", "cek"), ("Uji isi form, tidak menyimpan", "uji"), ("Simpan ke Auto", "simpan")]
    for i, (label, val) in enumerate(modes):
        ttk.Radiobutton(options, text=label, variable=mode_var, value=val).grid(row=1, column=i, sticky="w", padx=(0, 14))
    ttk.Label(options, text="Batas baris saat simpan (kosong = semua)", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=(14, 0))
    limit_var = tk.StringVar(value=str(config.get("batas", "")))
    limit_entry = ttk.Entry(options, textvariable=limit_var, width=12)
    limit_entry.grid(row=2, column=1, sticky="w", pady=(14, 0))
    ttk.Label(options, text="Untuk keamanan, mulai dari ‘Cek data’ lalu ‘Uji isi form’. Mode simpan meminta konfirmasi sebelum mengirim.", style="Card.TLabel", wraplength=690).grid(row=3, column=0, columnspan=3, sticky="w", pady=(12, 0))

    def kelola_progres():
        dialog = tk.Toplevel(root)
        dialog.title("Kelola progres bulanan")
        dialog.geometry("540x330")
        dialog.transient(root)
        dialog.grab_set()
        body = ttk.Frame(dialog, padding=18)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Kelola progres bulanan", font=("Segoe UI", 14, "bold")).pack(anchor="w")
        ttk.Label(body, text="Nomor baris di sini dianggap sudah pernah dikirim. Hapus nomor untuk mengizinkan isi ulang.", wraplength=490).pack(anchor="w", pady=(6, 12))

        files = sorted(glob.glob(os.path.join(appdata, "progres_*.json")))
        options_by_name = {}
        for path in files:
            name = os.path.basename(path)[len("progres_"):-len(".json")]
            options_by_name[name] = path
        month_var = tk.StringVar(value=next(iter(options_by_name), ""))
        ttk.Label(body, text="Bulan / sheet").pack(anchor="w")
        month_box = ttk.Combobox(body, textvariable=month_var, values=list(options_by_name), state="readonly")
        month_box.pack(fill="x", pady=(4, 10))
        ttk.Label(body, text="Baris yang sudah tersimpan (pisahkan dengan koma)").pack(anchor="w")
        rows_var = tk.StringVar()
        rows_entry = ttk.Entry(body, textvariable=rows_var)
        rows_entry.pack(fill="x", pady=(4, 12))
        state = ttk.Label(body, text="")
        state.pack(anchor="w")

        def load_month(*_):
            path = options_by_name.get(month_var.get())
            if not path:
                rows_var.set("")
                return
            try:
                with open(path, encoding="utf-8") as f:
                    rows = json.load(f)
                rows_var.set(", ".join(str(int(x)) for x in sorted(set(rows))))
                state.configure(text=f"{len(rows)} baris tercatat")
            except (OSError, ValueError, TypeError):
                rows_var.set("")
                state.configure(text="File progres tidak terbaca")

        def save_month(reset=False):
            name = month_var.get()
            if not name:
                messagebox.showinfo("Belum ada progres", "Belum ada progres bulanan untuk dikelola.", parent=dialog)
                return
            if reset:
                if not messagebox.askyesno("Reset progres bulan ini?", f"Progres {name} akan dikosongkan. Data yang sudah ada di Auto tidak dihapus. Barisnya bisa diproses ulang.", parent=dialog):
                    return
                rows = []
            else:
                try:
                    raw = rows_var.get().replace(";", ",").split(",")
                    rows = sorted({int(x.strip()) for x in raw if x.strip()})
                    if any(x < 2 for x in rows):
                        raise ValueError
                except ValueError:
                    messagebox.showerror("Nomor baris tidak valid", "Masukkan nomor baris Excel berupa angka 2 atau lebih, pisahkan dengan koma.", parent=dialog)
                    return
            path = options_by_name[name]
            with open(path, "w", encoding="utf-8") as f:
                json.dump(rows, f)
            rows_var.set(", ".join(map(str, rows)))
            state.configure(text=f"Tersimpan: {len(rows)} baris")

        month_box.bind("<<ComboboxSelected>>", load_month)
        controls = ttk.Frame(body)
        controls.pack(fill="x", side="bottom", pady=(12, 0))
        ttk.Button(controls, text="Reset bulan", command=lambda: save_month(True)).pack(side="left")
        ttk.Button(controls, text="Simpan perubahan", command=save_month).pack(side="right")
        load_month()

    actions = ttk.Frame(outer)
    actions.pack(fill="x", pady=(0, 10))
    ttk.Label(actions, text="Berikutnya: klik tombol Jalankan pilihan.").pack(side="left")
    run_btn = ttk.Button(actions, text="Jalankan pilihan", style="Accent.TButton", command=lambda: run())
    run_btn.pack(side="right")
    ttk.Button(actions, text="Kelola progres", command=kelola_progres).pack(side="right", padx=(0, 8))
    ttk.Button(actions, text="Buka halaman E-Kinerja", command=lambda: __import__("webbrowser").open("https://asn-kinerja.ciamiskab.go.id/pengukuran/harian")).pack(side="right", padx=(0, 8))

    log_frame = ttk.Frame(outer)
    log_frame.pack(fill="both", expand=True)
    ttk.Label(log_frame, text="Aktivitas", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(0, 6))
    log = tk.Text(log_frame, height=10, wrap="word", bg="#101a2a", fg="#dce8f7", insertbackground="white", font=("Consolas", 9), relief="flat", padx=12, pady=10)
    log.pack(fill="both", expand=True)
    log.insert("end", "Pilih sumber data untuk memulai. Pengaturan tersimpan untuk pembukaan berikutnya.\n")
    log.configure(state="disabled")
    status = tk.StringVar(value="Siap")
    ttk.Label(outer, textvariable=status).pack(anchor="w", pady=(8, 0))

    def append_log(text):
        def write():
            log.configure(state="normal")
            log.insert("end", text)
            log.see("end")
            log.configure(state="disabled")
        root.after(0, write)

    def set_enabled(value):
        def apply():
            run_btn.configure(state="normal" if value else "disabled")
            status.set("Siap" if value else "Sedang berjalan…")
        root.after(0, apply)

    def run():
        source = source_var_path.get().strip()
        if not source:
            messagebox.showerror("Sumber belum dipilih", "Pilih file Excel atau tempel tautan Google Sheets.")
            return
        if source_var.get() == "google" and "docs.google.com/spreadsheets" not in source:
            messagebox.showerror("Tautan tidak valid", "Tempel tautan Google Sheets dari docs.google.com/spreadsheets.")
            return
        if source_var.get() == "excel" and not os.path.isfile(source):
            messagebox.showerror("File tidak ditemukan", "Pilih file Excel yang ada di komputer ini.")
            return
        limit = limit_var.get().strip()
        if limit and (not limit.isdigit() or int(limit) < 1):
            messagebox.showerror("Batas tidak valid", "Batas harus berupa angka 1 atau lebih.")
            return
        mode = mode_var.get()
        if mode == "simpan" and not messagebox.askyesno("Konfirmasi simpan", "Data kegiatan yang siap akan disimpan ke Auto. Lanjutkan?"):
            return
        sheet = sheet_var.get().strip()
        config.update({"jenis": source_var.get(), "sumber": source, "sheet": sheet, "mode": mode, "batas": limit})
        with open(config_path, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
        cmd = [sys.executable, "--sumber", source, "--run"] if getattr(sys, "frozen", False) else [sys.executable, os.path.abspath(__file__), "--sumber", source, "--run"]
        if sheet and source_var.get() == "excel":
            cmd.extend(["--sheet", sheet])
        if mode == "cek":
            cmd.append("--cek")
        elif mode == "simpan":
            cmd.append("--simpan")
            if limit:
                cmd.append("--batas=" + limit)
        append_log("\n" + "─" * 48 + "\nMemproses sumber data…\n")
        set_enabled(False)
        def worker():
            try:
                process = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace", cwd=appdata, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                for line in process.stdout:
                    append_log(line)
                code = process.wait()
                append_log("\nProses selesai." if code == 0 else f"\nProses berhenti dengan kode {code}.")
            except Exception as exc:
                append_log(f"\nGagal menjalankan proses: {exc}\n")
            finally:
                set_enabled(True)
        threading.Thread(target=worker, daemon=True).start()

    def update_source_controls(*_):
        is_excel = source_var.get() == "excel"
        browse_btn.configure(state="normal" if is_excel else "disabled")
        entry.configure(state="normal")
    source_var.trace_add("write", update_source_controls)
    update_source_controls()
    root.mainloop()


def jalankan_gui():
    from webview_ui import start_webview
    start_webview()


# ---------------------------------------------------------------- Browser

def isi_tanggal(page, y, m, d):
    page.evaluate(
        """([y, m, d]) => {
            const el = document.querySelector('#tanggal');
            if (el && el._flatpickr) el._flatpickr.setDate(new Date(y, m - 1, d), true);
        }""",
        [y, m, d],
    )
    harapan = f"{d:02d}/{m:02d}/{y}"
    nilai = page.input_value("#tanggal")
    if nilai != harapan:
        raise RuntimeError(
            f"Tanggal gagal diubah: di layar '{nilai}', seharusnya '{harapan}'. "
            "Kemungkinan tanggal itu ditolak kalender (di luar rentang yang boleh dipilih)."
        )
    print("   tanggal terisi:", nilai)


def isi_jam(page, selector, jam):
    if not jam:
        return
    page.evaluate(
        """([sel, jam]) => {
            const el = document.querySelector(sel);
            if (el._flatpickr) el._flatpickr.setDate(jam, true);
            else el.value = jam;
            for (const ev of ['change', 'keyup', 'blur']) {
                el.dispatchEvent(new Event(ev, { bubbles: true }));
            }
        }""",
        [selector, jam],
    )
    if not page.input_value(selector):
        raise RuntimeError(f"Jam gagal terisi di {selector}")


def pilih_rencana(page, teks):
    if teks == "":
        return
    sel = "#id_skp_rencana_aksi_bulanan"
    page.wait_for_function(
        "document.querySelectorAll('#id_skp_rencana_aksi_bulanan option').length > 1",
        timeout=20000,
    )
    opsi = page.evaluate(
        """() => Array.from(document.querySelectorAll(
            '#id_skp_rencana_aksi_bulanan option')).map(o => [o.value, o.text.trim()])"""
    )
    target = str(teks).strip().lower()
    cocok = [o for o in opsi if o[0] and target in o[1].lower()]
    persis = [o for o in cocok if o[1].lower() == target]
    if persis:
        cocok = persis
    if len(cocok) == 0:
        daftar = "\n     ".join(o[1] for o in opsi if o[0])
        raise RuntimeError(
            f"Rencana Aksi '{teks}' tidak ketemu di dropdown. Pilihan yang ada:\n     {daftar}"
        )
    if len(cocok) > 1:
        daftar = "\n     ".join(o[1] for o in cocok)
        raise RuntimeError(
            f"Rencana Aksi '{teks}' cocok ke lebih dari satu pilihan, tulis lebih lengkap:\n     {daftar}"
        )
    page.select_option(sel, value=cocok[0][0], force=True)
    print("   rencana aksi:", cocok[0][1][:70])


def konfirmasi_simpan(page):
    """Setelah klik Save, klik 'Yes, do it!' di pop-up 'Apa Anda yakin !'."""
    popup = page.locator(".swal2-popup.swal2-show")
    try:
        popup.first.wait_for(state="visible", timeout=10000)
    except Exception:
        raise RuntimeError(
            "Pop-up konfirmasi 'Apa Anda yakin' tidak muncul. Kemungkinan ada "
            "kolom wajib yang belum terisi atau tidak valid di form."
        )
    judul = popup.first.locator(".swal2-title").inner_text().strip()
    if "yakin" not in judul.lower():
        isi = popup.first.locator(".swal2-html-container").inner_text().strip()
        raise RuntimeError(f"Muncul pop-up tak terduga: {judul} - {isi}")
    page.locator(".swal2-confirm").click()
    print("   konfirmasi 'Yes, do it!' diklik")


def tunggu_selesai(page, batas_detik=30):
    """Tunggu form menutup. Pop-up sukses ditutup otomatis, pop-up error menghentikan script."""
    waktu = 0
    while waktu < batas_detik * 1000:
        page.wait_for_timeout(500)
        waktu += 500
        popup = page.locator(".swal2-popup.swal2-show")
        if popup.count() > 0:
            kelas = popup.first.get_attribute("class") or ""
            judul = popup.first.locator(".swal2-title").inner_text().strip()
            isi = popup.first.locator(".swal2-html-container").inner_text().strip()
            if "swal2-icon-success" in kelas:
                print(f"   pop-up sukses: {judul} {isi}".strip())
                tombol = page.locator(".swal2-confirm")
                if tombol.count() > 0 and tombol.first.is_visible():
                    tombol.first.click()
                page.wait_for_timeout(800)
                continue
            raise RuntimeError(f"Pop-up dari aplikasi: {judul} - {isi}")
        if not page.locator(FORM).is_visible():
            return
    raise RuntimeError(
        f"Popup form tidak menutup setelah {batas_detik} detik. Cek layar Chrome."
    )


def isi_form(page, b):
    # 1. buka popup
    page.locator("span.btn-success", has_text="Tambah Data").click()
    page.wait_for_selector(FORM, state="visible", timeout=20000)
    page.wait_for_timeout(800)

    # 2. tanggal + jenis kegiatan
    isi_tanggal(page, b["y"], b["m"], b["d"])
    page.select_option("#jenis", label=b["jenis"], force=True)
    page.wait_for_load_state("networkidle")
    if b["rencana"]:
        page.wait_for_timeout(1500)   # beri waktu dropdown rencana aksi dimuat

    # 3. rencana aksi, uraian, output, jumlah
    pilih_rencana(page, b["rencana"])
    page.fill("#uraian", b["uraian"])
    page.fill("#output", b["output"])
    page.fill("#qty", b["jumlah"])

    # 4. waktu mulai & selesai
    isi_jam(page, "#jam_awal", b["jam_mulai"])
    isi_jam(page, "#jam_akhir", b["jam_selesai"])
    if b["jam_mulai"] or b["jam_selesai"]:
        page.evaluate("typeof getSelisih === 'function' && getSelisih()")

    # 5. biaya (kalau ada)
    if b["biaya"] != "":
        page.fill("#biaya", format_angka(b["biaya"]))


def simpan_form(page):
    page.get_by_text(TOMBOL_SIMPAN, exact=True).click()
    konfirmasi_simpan(page)
    tunggu_selesai(page)
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(1000)


# ---------------------------------------------------------------- Utama

def daftar_sheet():
    nama_file = cari_file()
    try:
        xl = pd.ExcelFile(nama_file)
    except PermissionError:
        raise SystemExit("File Excel tidak bisa dibuka. Tutup dulu Excel-nya, lalu coba lagi.")
    tersembunyi = set()
    try:
        import warnings
        import openpyxl

        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(nama_file, read_only=True)
            tersembunyi = {ws.title for ws in wb.worksheets if ws.sheet_state != "visible"}
    except Exception:
        pass
    print(f"File: {nama_file}")
    for n in xl.sheet_names:
        catatan = "  [tersembunyi]" if n in tersembunyi else ""
        print(f"  - {n}  ({len(xl.parse(n))} baris data){catatan}")
    print("\nPakai salah satunya dengan: python skp_otomatis.py --sheet=NAMA")


def main():
    if ARGS.daftar_sheet:
        daftar_sheet()
        return
    nama_file, sheet, semua_sheet, df = baca_excel()
    selesai = muat_progres(sheet)
    siap, belum_lengkap, nanti, sudah = periksa(df, selesai)
    if ARGS.rows:
        dipilih = {int(x) for x in ARGS.rows.split(",") if x.strip()}
        siap = [baris for baris in siap if baris["no"] in dipilih]
    if ARGS.preview_json:
        incomplete_detail = [
            detail_status(df.iloc[no - 2], no, "Incomplete", kurang)
            for no, _, kurang in belum_lengkap
        ]
        future_detail = [detail_status(df.iloc[no - 2], no, "Future date") for no in nanti]
        done_detail = [detail_status(df.iloc[no - 2], no, "Already recorded") for no in sorted(sudah)]
        ready_detail = [dict(row, status="Ready to process", tanggal=f"{row['d']:02d}/{row['m']:02d}/{row['y']}") for row in siap]
        print(json.dumps({"source": nama_file, "sheet": sheet, "total": len(df),
                          "ready": ready_detail, "incomplete": incomplete_detail,
                          "future": future_detail, "done": done_detail},
                         ensure_ascii=False, default=str))
        return
    tampilkan_ringkasan(nama_file, sheet, semua_sheet, df, siap, belum_lengkap, nanti, sudah)

    if CEK:
        print("Check mode: the workbook was reviewed; no browser was opened.")
        return

    print("MODE:", "SAVE (data will be submitted)" if SIMPAN else "TEST (no data will be submitted)")
    if not siap:
        print("No rows are ready. Complete the workbook, then try again.")
        return

    if SIMPAN and not ARGS.run:
        jumlah_rencana = min(len(siap), BATAS) if BATAS else len(siap)
        input(
            f"\nAbout to submit {jumlah_rencana} rows to Auto. "
            "Press Enter to continue (Ctrl+C to cancel)... "
        )

    # Buka Chrome khusus dengan remote debugging jika belum ada sesi yang bisa dikendalikan.
    try:
        urllib.request.urlopen("http://localhost:9222/json/version", timeout=1).read()
    except Exception:
        custom_browser = os.environ.get("AUTOSKP_BROWSER_PATH", "").strip()
        browser_choice = os.environ.get("AUTOSKP_BROWSER", "auto")
        chrome_candidates = [
            os.path.join(os.environ.get("PROGRAMFILES", r"C:\Program Files"), "Google", "Chrome", "Application", "chrome.exe"),
            os.path.join(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"), "Google", "Chrome", "Application", "chrome.exe"),
            os.path.join(os.environ.get("LOCALAPPDATA", ""), "Google", "Chrome", "Application", "chrome.exe"),
        ]
        edge_candidates = [
            os.path.join(os.environ.get("PROGRAMFILES", r"C:\Program Files"), "Microsoft", "Edge", "Application", "msedge.exe"),
            os.path.join(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"), "Microsoft", "Edge", "Application", "msedge.exe"),
        ]
        candidates = ([custom_browser] if custom_browser and os.path.isfile(custom_browser) else
                      chrome_candidates + edge_candidates if browser_choice == "chrome" else
                      edge_candidates + chrome_candidates if browser_choice == "edge" else
                      edge_candidates + chrome_candidates)
        chrome = next((x for x in candidates if os.path.isfile(x)), None)
        if not chrome:
            raise SystemExit("No supported browser was found. Install Google Chrome or Microsoft Edge and try again.")
        profile = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "SKP Otomatis", "Chrome")
        os.makedirs(profile, exist_ok=True)
        subprocess.Popen([chrome, "--remote-debugging-port=9222", "--user-data-dir=" + profile, "https://asn-kinerja.ciamiskab.go.id/pengukuran/harian"])
        for _ in range(30):
            try:
                urllib.request.urlopen("http://localhost:9222/json/version", timeout=1).read()
                break
            except Exception:
                import time
                time.sleep(1)
        else:
            raise SystemExit("The browser did not respond to remote debugging. Close the Auto browser and try again.")

    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.connect_over_cdp("http://localhost:9222")
        page = None
        for pg in browser.contexts[0].pages:
            if "asn-kinerja" in pg.url:
                page = pg
        if page is None:
            page = browser.contexts[0].pages[-1]
        print("Connected to page:", page.url)
        if "pengukuran/harian" not in page.url:
            print("STOPPED: open the Daily Activities page in the browser, then try again.")
            return

        tersimpan = 0
        for b in siap:
            tgl = f"{b['d']:02d}/{b['m']:02d}/{b['y']}"
            print(f"Excel row {b['no']} ({tgl})")
            try:
                isi_form(page, b)

                if not SIMPAN:
                    print("\nTEST MODE: the first ready row was filled but NOT submitted.")
                    print("Review the browser form, then close the dialog.")
                    break

                simpan_form(page)
                selesai.add(b["no"])
                simpan_progres(sheet, selesai)
                tersimpan += 1
                print(f"   -> Excel row {b['no']} saved")
                if BATAS and tersimpan >= BATAS:
                    print(f"Stopped at the requested limit (--limit={BATAS}).")
                    break

            except Exception as e:
                print(f"\nSTOPPED at Excel row {b['no']}: {e}")
                try:
                    page.screenshot(path=f"error_baris_{b['no']}.png")
                    print(f"Screenshot saved: error_baris_{b['no']}.png")
                except Exception:
                    pass
                print("Check the browser for an error or validation message, then close the dialog.")
                print("Run Auto again when ready. Previously saved rows will be skipped.")
                break
        else:
            print(f"\nComplete: {tersimpan} rows saved.")

    if SIMPAN:
        print("Incomplete rows and future-dated activities can be processed in a later run.")


if GUI_MODE:
    jalankan_gui()
else:
    main()
