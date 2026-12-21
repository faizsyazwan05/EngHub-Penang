# EngHub Penang

Hab maklumat dan pengurusan tugasan **Bahagian Perkhidmatan Kejuruteraan (BPKj), Jabatan Kesihatan Negeri Pulau Pinang**: pergerakan & planner pegawai, tugasan, program/mesyuarat (RSVP & minit curai), pengurusan atasan dan pautan dashboard cawangan.

## Struktur
| Laluan | Kegunaan |
|---|---|
| `apps-script/Code.gs`, `apps-script/Index.html` | Kod Google Apps Script (pelayan + antara muka). Projek terikat pada Sheet *EngHub Penang*. |
| `index.html`, `manifest.json`, `sw.js`, ikon, `logo.png` | Pelancar PWA di GitHub Pages (splash, butang pasang, panduan iPhone). |
| `.github/workflows/static.yml` | Terbit pelancar ke GitHub Pages. |

Data peribadi pegawai dan planner **tidak** disimpan dalam repo ini (repo awam). Data hanya berada dalam Google Sheet.

## Ciri V1.5
- **Susunan pegawai ikut struktur BPKj (1 Dis 2026)**: Pentadbiran, CKU, CKF, CIP, UPP. Dalam setiap cawangan, ketua dahulu kemudian ikut hierarki gred (J13 > J12 > J10 > J9 > U6/JA6 > JA5 > N1).
- **Warna cawangan**: Pentadbiran biru muda, CKU hijau, CKF oren, CIP merah jambu, UPP ungu (Status Hari Ini, Planner Bulanan, label cawangan).
- **Status Hari Ini automatik**: diringkaskan daripada catatan planner dan program hari ini, ikut waktu (pagi/petang). Contoh: "Mesyuarat di PKD SPU" menjadi *Mesyuarat Luar · Mesyuarat di luar kawasan*; "CUTI REHAT" menjadi *Cuti*; "OFFICE pm: Time Off" menjadi *Di Pejabat* pada waktu pagi dan *Off (PM)* selepas 1 petang. Pegawai masih boleh ubah manual (label *Manual*); pilih "Ikut planner" untuk kembali kepada status automatik. Status manual tamat sendiri esok.
- **Cuti umum Pulau Pinang 2027** dikemas kini (Nuzul Al-Quran 24/2, Deepavali 29/10, cuti ganti 8/6 dan 16/8).

## Kemas kini kod Apps Script
1. Buka Sheet *EngHub Penang* > *Sambungan* > *Apps Script*.
2. Tampal kandungan `apps-script/Code.gs` dan `apps-script/Index.html` ke fail yang sama nama, simpan.
3. *Deploy* > *Urus deployment* > pensel > *Versi baharu* > *Deploy* (URL kekal sama).

## Pelancar PWA
- Pelancar membuka sistem dalam bingkai supaya alamat kekal pendek (`faizsyazwan05.github.io/EngHub-Penang`). Sistem menghantar isyarat `sedia` apabila dimuatkan; jika pelayar menyekat bingkai, pelancar membuka sistem di halaman penuh selepas 15 saat.
- **Android / Chrome / Edge**: butang *Pasang* muncul di bahagian atas. **iPhone / iPad**: panduan *Kongsi > Tambah ke Skrin Utama* dipaparkan.
- Jika URL deployment Apps Script berubah, kemas kini `APP_URL` dalam `index.html`.
