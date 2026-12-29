# Report Marketplace JB Barcode

Dashboard penjualan marketplace dengan Google Apps Script dan Google Sheets.

## Fitur
- Ringkasan omzet, pesanan, serta voucher penjual dan Shopee
- Perbandingan bulanan dan mingguan (Senin sampai Minggu)
- 10 SKU harga tinggi terlaris: harga per unit, unit, dan omzet
- Daftar pesanan, export CSV, upload export Shopee, input manual
- Menu samping, mode terang dan gelap, animasi loading
- Pesanan batal, retur, refund, dan belum bayar tidak dihitung

## Isi
- `Code.gs`: backend
- `Index.html`: tampilan
- `appsscript.json`: pengaturan proyek (opsional)

## Pemasangan
1. Buka spreadsheet data, lalu **Ekstensi → Apps Script**.
2. Salin `Code.gs`, lalu buat file HTML bernama `Index` dan salin `Index.html`.
3. Sesuaikan `SHEET_GID` di `Code.gs` (angka `gid=` pada URL sheet).
4. Hanya jika skrip dibuat terpisah dari spreadsheet: isi Script Property `SPREADSHEET_ID`.
5. **Deploy → New deployment → Web app**, Execute as: Me, Who has access: Only myself.

## Keamanan
- Akses spreadsheet harus **Dibatasi**, karena berisi data pembeli.
- Jangan menulis ID spreadsheet di kode, dan jangan mengunggah file export.
