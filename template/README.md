# Template Slide Sultera (MPR)

Template untuk deck **Monthly Performance Review**. Semua jabatan guna template yang sama, jadi semua slide nampak seragam.

| Fail | Guna untuk |
|---|---|
| `Sultera-MPR-Template.potx` | **Fail utama.** Buka dalam PowerPoint untuk mulakan deck baru |
| `Sultera-MPR-Template.pptx` | Contoh setiap jenis slide (13 slide). Salin slide dari sini |
| `build_template.js` | Skrip yang bina kedua-dua fail di atas. Ubah design di sini sahaja |
| `assets/` | Gambar latar jenama (cover, divider, header kandungan) |

## Cara guna (untuk setiap jabatan)

1. Buka `Sultera-MPR-Template.potx`. PowerPoint akan buka satu deck baru.
2. Untuk tambah slide: **Home → New Slide** dan pilih layout:
   - `COVER`: muka depan deck
   - `SECTION`: divider jabatan (MARKETING UPDATE, FINANCE UPDATE, dan lain-lain) dan APPENDIX
   - `TITLE_ONLY`: slide jadual, kad KPI, pelan tindakan
   - `TITLE_BODY`: slide teks/poin
   - `CHART_SUMMARY`: carta di kiri, rumusan di kanan
3. Untuk slide yang lebih kompleks (kad KPI, keputusan, keutamaan), **salin slide contoh** dari `Sultera-MPR-Template.pptx`, kemudian tukar teks dan nombor sahaja.
4. Bila tampal slide dari deck lain, pilih **Use Destination Theme** supaya slide ikut warna dan font template.
5. Kalau slide dah lari format, klik kanan → **Reset Slide**.

## Peraturan design

### Warna
| Nama | Hex | Guna untuk |
|---|---|---|
| Emas | `#BB9560` | Tajuk divider, aksen, siri carta perbandingan |
| Coklat | `#5B4337` | Header jadual, siri carta utama, nombor besar |
| Espresso | `#302B24` | Teks gelap pada kad |
| Taupe | `#C0B8AB` | Siri carta ke-3, siri "Sasaran" |
| Pasir | `#E8DFD3` | Garisan jadual, latar bar kemajuan |
| Beige | `#F4EFEA` | Latar kad dan panel rumusan |
| Krim | `#F8F4ED` | Baris selang-seli jadual |

**Warna status: guna hanya untuk tanda baik atau buruk, bukan sebagai hiasan.**
| Status | Teks | Latar |
|---|---|---|
| Capai / naik | `#2E7D32` | `#E3F1E4` |
| Hampir / perhatian | `#9A6A12` | `#FBF0D9` |
| Tak capai / turun | `#C62828` | `#FBE4E2` |

❌ Jangan guna merah terang `#FF0000`, hijau terang `#00FF00`, kuning stabilo, sel hitam, atau oren/biru default PowerPoint.

### Font dan saiz
- Font: **Century Gothic** sahaja, untuk semua teks.
- Tajuk slide: 22pt, tebal, HURUF BESAR, putih (dalam jalur emas).
- Tajuk divider: 44pt, tebal, emas.
- Isi teks: 14pt. Jadual: 12pt. Kapsyen: 10–11pt.

### Tajuk
- Sentiasa HURUF BESAR, contohnya `SASARAN VS SEBENAR`, bukan `Target VS Actual`.
- Format: `TOPIK : BULAN` atau `TOPIK – BULAN`. Pilih satu dan guna untuk semua slide.
- Tajuk tidak berakhir dengan titik.

### Jadual
- Header: latar coklat, teks putih tebal.
- Baris: selang-seli putih dan krim. Garisan warna pasir.
- Baris JUMLAH: latar beige, teks tebal.
- Teks rata kiri, nombor rata kanan.
- Warna status hanya pada sel % atau status, bukan pada satu baris penuh.

### Carta
- Siri warna ikut turutan: coklat → emas → taupe → espresso.
- Tahun semasa / Sebenar = **coklat**. Tahun lepas / perbandingan = **emas**. Sasaran = **taupe**.
- Label paksi kelabu 10pt, tiada garisan grid menegak.
- Setiap carta disertakan rumusan: satu nombor besar dan 1–2 ayat insight.

### Susun atur
- Kandungan bermula di bawah jalur emas (y ≈ 1.25") dan berakhir sebelum tagline "PERFECT FOR YOUR LIVING".
- Margin kiri/kanan 0.6". Jarak antara kotak 0.2".
- Jangan alih atau padam logo, jalur emas atau tagline. Semua ni datang dari layout.
- Satu mesej utama bagi setiap slide.

## Tukar design (untuk admin)

Semua warna, font dan saiz ada di bahagian **SISTEM DESIGN** dalam `build_template.js`. Selepas ubah, jalankan arahan ini untuk jana semula kedua-dua fail:

```bash
cd template
npm install
node build_template.js
```
