# Catatan Uang

Dashboard keuangan pribadi dari ekspor Excel. Flask + SQLAlchemy, satu halaman HTML.

## Jalankan di laptop

    python3 -m venv .venv
    .venv/bin/pip install -r requirements.txt
    .venv/bin/python app.py

Buka http://localhost:5001. Data ada di `data/uang.db` (SQLite). Cadangkan dengan menyalin file itu.

## Hosting di Vercel

SQLite tidak bisa dipakai di Vercel karena file di sana tidak permanen. Aplikasi otomatis memakai Postgres.

1. Import repository ini sebagai project di Vercel. Deploy pertama akan gagal karena konfigurasi belum ada. Itu normal.
2. Buka tab **Storage**, buat database Postgres **Neon**, lalu pilih **Connect to Project**. Kosongkan **Custom Prefix**. Vercel mengisi `DATABASE_URL` sendiri.
   Sudah punya database Postgres di Vercel? Hubungkan yang itu saja. Tabel aplikasi ini berawalan `uang_`, jadi tidak bentrok dengan tabel lain.
3. Di **Settings, Environment Variables**, isi `APP_PASSWORD` (minimal 12 karakter) dan `SECRET_KEY`. Contoh ada di `.env.example`.
4. Klik **Redeploy**, masuk, lalu impor file Excel. Tabel dibuat otomatis. Data dari SQLite lokal tidak ikut pindah.

Tanpa ketiga variabel itu, versi online menolak jalan. Ini disengaja.

## Tes

    .venv/bin/pip install pytest
    .venv/bin/python -m pytest -q

Untuk ikut menguji Postgres, isi `TEST_DATABASE_URL` dengan database kosong. Tabel `uang_` di dalamnya dihapus oleh tes.
