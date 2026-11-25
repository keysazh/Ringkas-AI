# Ringkas AI

Aplikasi web peringkas teks berbasis Python (Flask + SQLite).

## Fitur
- **Dasbor**: statistik ringkasan, waktu baca yang dihemat, grafik 7 hari, kuota harian
- **Ringkas AI**: peringkas ekstraktif (pendek / sedang / panjang) + kata kunci (paket berbayar)
- **Riwayat**: pencarian, detail, hapus
- **Langganan**: paket Gratis / Pro / Bisnis dengan kuota berbeda (pembayaran masih simulasi)
- **Pengaturan**: ubah profil dan kata sandi
- Login & daftar akun

## Menjalankan
```bash
cd ringkas-ai
python -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate
pip install -r requirements.txt
python app.py
```
Buka http://127.0.0.1:5000

## Struktur
```
app.py              # backend: rute, database, peringkas, langganan
templates/          # halaman HTML (Jinja2)
static/css|js/      # tampilan dan interaksi
ringkas.db          # dibuat otomatis
```

## Catatan produksi
- Set `SECRET_KEY` lewat environment variable.
- Tambahkan proteksi CSRF (mis. Flask-WTF) dan jalankan dengan gunicorn di belakang HTTPS.
- Ganti peringkas di `ringkas_teks()` dengan model AI (mis. Claude API) bila ingin hasil abstraktif.
- Hubungkan `/langganan/pilih` ke payment gateway (Midtrans/Xendit) untuk pembayaran nyata.
