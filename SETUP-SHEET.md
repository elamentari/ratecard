# Menghubungkan price list ke Google Sheet

Formulir **Pesan sekarang** di price list akan otomatis menulis ke tab **Pesanan** di Google Sheet. Tombol **Admin** di bagian bawah halaman memakai kata sandi yang hanya kamu yang tahu. Di area admin kamu bisa melihat pesanan masuk, membuat invoice, dan menyimpannya ke tab **Invoice**.

Waktu yang dibutuhkan sekitar 10 menit, dan cukup dilakukan sekali.

## 1. Buat Google Sheet
1. Buka https://sheets.new (masuk dengan akun Google kamu).
2. Beri nama, misalnya `ELA MENTARI – Pesanan & Invoice`.

Tab `Pesanan` dan `Invoice` akan dibuat otomatis saat data pertama masuk.

## 2. Pasang script
1. Di Sheet itu, klik **Extensions → Apps Script**.
2. Hapus isi `Code.gs`, lalu tempel seluruh isi file [`apps-script/Code.gs`](apps-script/Code.gs) dari repo ini.
3. Klik ikon **Save**.

## 3. Buat kata sandi admin
1. Di Apps Script, klik **Project Settings** (ikon roda gigi).
2. Di bagian **Script properties**, klik **Add script property**:
   - Property: `ADMIN_KEY`
   - Value: kata sandi admin kamu, minimal 12 karakter.
3. Klik **Save script properties**.

Kata sandi ini hanya tersimpan di akun Google kamu, tidak ada di GitHub.

## 4. Deploy sebagai web app
1. Klik **Deploy → New deployment**.
2. Di ikon roda gigi **Select type**, pilih **Web app**.
3. Isi pengaturannya:
   - Execute as: **Me**
   - Who has access: **Anyone**
4. Klik **Deploy**, lalu **Authorize access** dan pilih akun kamu. Jika muncul peringatan "Google hasn't verified this app", klik **Advanced → Go to … (unsafe)**. Ini aman karena script-nya milik kamu sendiri.
5. Salin **Web app URL** (berakhiran `/exec`).

## 5. Pasang URL di halaman
Kirim URL itu ke Claude, atau ubah sendiri di `index.html`:

```js
const API="https://script.google.com/macros/s/XXXX/exec";
```

## Kalau script diubah nanti
Pilih **Deploy → Manage deployments → Edit (ikon pensil) → Version: New version → Deploy**. Dengan cara ini URL-nya tetap sama.

## Catatan keamanan
- Siapa pun bisa **mengirim** pesanan lewat formulir, tapi hanya pemegang kata sandi yang bisa **membaca** daftar pesanan.
- Nomor rekening yang kamu isi di invoice hanya tersimpan di browser perangkatmu, tidak masuk ke Sheet atau GitHub.
- Kolom **Status bayar** di tab Invoice dan **Status** di tab Pesanan bisa kamu ubah manual di Sheet.
