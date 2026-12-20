# Amarta PPOB

Aplikasi kasir offline untuk Amarta Kado. Untuk Windows 10/11 x64.

## Menjalankan aplikasi

Ekstrak [paket Windows](AmartaPPOB-Windows-x64.zip) dan buka AmartaPPOB/AmartaPPOB.exe.
Panduan kasir, konfigurasi printer dan backup ada di [BACA_DULU.txt](BACA_DULU.txt).

## Ekspor Excel

Di **Riwayat & laporan > Ekspor Excel**, pilih tanggal awal dan akhir, lalu klik **Simpan Excel**.
Kedua tanggal termasuk dalam rentang. Pilih tanggal yang sama untuk laporan satu hari.
Laporan berisi Ringkasan, Riwayat, dan Detail item. Nilai VOID dikecualikan dari total
Ringkasan. Data pelanggan dan laba tersedia di laporan, jadi batasi akses ke hasil ekspor.

## Pengembangan

Gunakan Python 3.11 x64 dengan Tkinter di Windows. Jalankan di lingkungan virtual.

```powershell
python -m pip install -r requirements.txt
python test_kasir.py
python test_export.py
python kasir.py
python -m PyInstaller AmartaPPOB.spec
```

Build tersedia di dist/AmartaPPOB.
Perbarui ZIP secara terpisah setelah menguji build baru.

## Data lokal

Database kasir berada di %LOCALAPPDATA%\AmartaPPOB\kasir.sqlite.
Jangan masukkan database, backup, ekspor transaksi atau kredensial ke Git.
