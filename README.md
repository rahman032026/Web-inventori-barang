# Aplikasi Inventori (Node.js + PostgreSQL)

Fokus fitur Tahap 1:

- Login + role (admin, staff, purchasing, pimpinan)
- Master supplier & departemen
- Nomor transaksi otomatis (IN/OUT)
- Input barang masuk & keluar

Fokus fitur Tahap 2:

- Laporan harian / mingguan / bulanan
- Export Excel & PDF
- Kartu stok per barang

## Cara menjalankan

1. Buat database di PostgreSQL (via pgAdmin), contoh: `inventori`
2. Jalankan `schema.sql` ke database tersebut (Query Tool di pgAdmin)
3. Copy file `.env.example` menjadi `.env` dan isi `DATABASE_URL`
4. Install dependensi:

```bash
npm install
```

5. Jalankan aplikasi:

```bash
npm start
```

Akses di `http://localhost:4000`

## Akun default

- Username: `admin`
- Password: `admin123`

## Catatan

- Nomor transaksi mengikuti format `IN-YYYYMMDD-001` dan `OUT-YYYYMMDD-001`
- Purchasing hanya boleh input transaksi IN
- Pimpinan hanya bisa melihat data (tidak bisa input)
- Menu laporan tersedia untuk admin & pimpinan
