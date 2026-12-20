# Kajian design EngHub berbanding PANTAU & SEMAK

## Apa yang PANTAU & SEMAK buat dengan baik
| Aspek | PANTAU / SEMAK | EngHub sebelum ini |
|---|---|---|
| Pelancar PWA | Splash berjenama, animasi ringan, isyarat `sedia` dari sistem, fallback buka halaman penuh | iframe kosong, skrin hitam semasa memuat |
| Pasang di telefon | Butang *Pasang* (Chrome/Android) + manifest lengkap (`id`, `scope`, ikon 192/512/maskable, apple-touch) | Satu ikon 1536x1024 (bukan segi empat, 1.3 MB), manifest tiada `id`/`scope` |
| Service worker | Rangkaian dahulu, cache bersih ikut versi | Cache dahulu tanpa kemas kini (pelancar lama kekal) |
| Favicon dalam sistem | `setFaviconUrl` ke ikon pelancar | Tiada |
| Identiti visual | Palet tetap (SEMAK: navy + teal + tembaga, fon IBM Plex) | Teal generik, fon Inter (tidak dimuat, jatuh ke fon sistem) |
| Kod dalam repo | `apps-script/` disimpan dalam repo | Kod hanya dalam editor Apps Script |

## Sudah dibuat dalam PR ini
1. Pelancar baharu: splash navy dengan logo EngHub, garis warna (biru, teal, oren), bar muat, teks organisasi.
2. Butang *Pasang* (Android/Chrome/Edge) dan panduan *Tambah ke Skrin Utama* untuk iPhone/iPad.
3. Ikon baharu (jambatan Pulau Pinang + "EngHub"): 192, 512, maskable, apple-touch, favicon, SVG. Saiz jumlah < 40 KB.
4. Manifest lengkap, service worker rangkaian-dahulu, isyarat `sedia` dan favicon dalam sistem.
5. Kod Apps Script disimpan dalam `apps-script/` (tanpa data peribadi).

## Cadangan seterusnya (belum dibuat)
1. **Log masuk akaun Google MOH** (seperti SEMAK): `Session.getActiveUser()` padan e-mel dalam Sheet Pegawai, tiada lagi kata laluan lalai 123456. Kata laluan disimpan sebagai hash jika dikekalkan.
2. **Palet & tipografi tetap**: muat fon (Inter/IBM Plex) dari Google Fonts, guna warna jenama logo (navy #0F2A47, biru #0EA5E9, oren #F59E0B) sebagai aksen menggantikan teal generik.
3. **Paparan telefon Status Hari Ini**: kad padat satu baris (nama ringkas + status + ikon edit) dan penapis cawangan sebagai cip berwarna.
4. **Planner bulanan di telefon**: paparan senarai ikut hari (agenda) sebagai alternatif kepada jadual lebar.
5. **Notifikasi push / ringkasan pagi WhatsApp/Telegram** menggunakan ringkasan sedia ada (`kirimRingkasanPagi`).
6. **Import planner Excel bulanan** terus dari Google Sheet *PLANNER KEJURUTERAAN 2027* (tab bulan) menggunakan fungsi import, supaya Excel dan EngHub tidak perlu diisi dua kali semasa peralihan.
