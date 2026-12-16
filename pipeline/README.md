# Pipeline update dashboard SAA

`update_cash_report.py <saa.ods> <index.html>` memperbarui data yang bersumber dari Google Sheet **SAA Cash Management Report**
(id Drive `1Yt2TKaeZNr2YM1Be8pz8vYwTx9cy2NmREpTxrB1pB_Y`, diekspor sebagai ODS karena xlsx ditolak "File too large").

Yang diperbarui: omzet, budget omzet, saldo, cash projection, schedule, arus kas rinci, P&L, neraca (LPK).
Yang TIDAK disentuh (sumbernya file upload manual): AR/piutang, AP/hutang, Sales Order, Inventory.

Exit code 0 = bersih (index.html ditimpa). Exit code 2 = ada anomali: hasil ditulis ke `index.html.new`, `index.html` tidak berubah, JANGAN push; laporkan anomali ke user.

Aturan baku: Saldo Tersedia negatif ditampilkan 0 (18 Sep & 11 Nov sudah disetujui, selain itu = anomali); sel `#REF!`/`#ERROR!` di sheet yang dipakai = anomali;
Budget cash-in selalu dipertahankan dari dashboard (kolom Drive tidak andal); revisi saldo/omzet pada tanggal yang sudah dilaporkan = anomali.
Uji regresi: jalankan pada ODS yang sama dengan index.html saat ini -> hasil harus identik kecuali data yang memang lebih baru di Drive.
