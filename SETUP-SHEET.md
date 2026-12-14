# Google Sheet untuk invoice, klien, dan uang masuk

Setiap invoice yang disimpan dari `invoice.html` dengan tombol **Simpan ke Sheet** otomatis masuk ke Google Sheet:

| Tab | Isi |
|---|---|
| **Ringkasan** | Uang diterima dan belum dibayar, dipisah IDR dan USD, total per tahun dan per bulan |
| **Invoice IDR** | Semua invoice dalam rupiah |
| **Invoice USD** | Semua invoice dalam dolar |
| **Klien** | Daftar klien beserta total uang diterima dan sisa tagihan per mata uang |

## Pasang atau perbarui script
1. Buka Apps Script kamu, hapus semua isi `Code.gs`, lalu tempel isi file [`apps-script/Code.gs`](apps-script/Code.gs) (klik **Raw**, lalu salin semua).
2. Di baris `const ADMIN_KEY = '';`, isi kata sandi di antara tanda kutip. Simpan.
3. Di dropdown fungsi, pilih **setup**, lalu klik **Run**. Izinkan akses jika diminta.
4. Pilih **Deploy → Manage deployments**, klik **ikon pensil**, lalu set **Version: New version** dan **Who has access: Anyone**. Klik **Deploy**. Dengan cara ini URL-nya tetap sama.

## Cara pakai
- Di `invoice.html`, isi **Kata sandi Sheet** sekali saja. Kata sandi tersimpan di browser perangkat kamu.
- Pilih **Status pembayaran**, lalu klik **Simpan ke Sheet**.
- Invoice DP dan pelunasan dengan nomor yang sama tercatat sebagai dua baris. Kalau invoice yang sama disimpan ulang, barisnya diperbarui, bukan ditambah.
- Klien yang sudah membayar bisa ditandai lewat dua cara:
  - Di halaman invoice: ubah status ke *Sudah dibayar*, lalu simpan ulang.
  - Di Sheet: pilih *Sudah dibayar* di kolom **Status bayar**.
- Uang per bulan dihitung dari **tanggal invoice**. Tahun di tab Ringkasan bisa diganti di sel **B1**.
