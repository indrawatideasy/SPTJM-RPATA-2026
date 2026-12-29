# Generator SPTJM Pembayaran RPATA

Aplikasi Streamlit untuk mengisi data SPTJM dan mengunduh hasilnya sebagai dokumen Word (.docx), dengan dua pilihan:
- Lampiran H.I: kontrak dengan masa pemeliharaan
- Lampiran H.II: kontrak tanpa masa pemeliharaan

## Menjalankan aplikasi

Disarankan menggunakan Python 3.10 atau lebih baru.

```bash
python -m venv .venv
# macOS/Linux:
source .venv/bin/activate
# Windows PowerShell:
# .venv\\Scripts\\Activate.ps1

pip install -r requirements.txt
streamlit run app.py
```

Aplikasi akan terbuka di browser pada alamat lokal yang ditampilkan Streamlit.

## Catatan
- File Word dibuat saat tombol **Buat dokumen Word** ditekan.
- Tanggal ditulis dalam bahasa Indonesia.
- Nominal dan terbilang diisi manual agar tidak terjadi salah konversi nilai.
- Kolom kop surat dapat diganti sesuai kop resmi satker.
- Periksa kembali kesesuaian dokumen hasil sebelum digunakan/ditandatangani.
