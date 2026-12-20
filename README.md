# Amarta PPOB

Aplikasi kasir offline untuk Amarta Kado. Versi awal untuk Windows 10/11 x64.

## Menjalankan aplikasi

Ekstrak [paket Windows](AmartaPPOB-Windows-x64.zip) dan buka AmartaPPOB/AmartaPPOB.exe.
Panduan kasir, konfigurasi printer dan backup ada di [BACA_DULU.txt](BACA_DULU.txt).

## Pengembangan

Gunakan Python 3.11 x64 dengan Tkinter di Windows. Jalankan di lingkungan virtual.

```powershell
python -m pip install -r requirements.txt
python test_kasir.py
python kasir.py
python -m PyInstaller AmartaPPOB.spec
```

Build tersedia di dist/AmartaPPOB. Paket ZIP di repositori adalah snapshot versi awal.
Perbarui ZIP secara terpisah setelah menguji build baru.

## Data lokal

Database kasir berada di %LOCALAPPDATA%\AmartaPPOB\kasir.sqlite.
Jangan masukkan database, backup, ekspor transaksi atau kredensial ke Git.
