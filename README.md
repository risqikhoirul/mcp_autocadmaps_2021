# MCP AutoCAD Map 3D untuk Validasi Bidang Tanah

Server MCP lokal yang menghubungkan AI client (Antigravity, Claude Desktop, Cursor, dan sejenisnya) dengan **AutoCAD Map 3D 2021** yang sedang terbuka di komputer Anda.

Server ini dirancang untuk membantu pekerjaan pemetaan, validasi pertanahan, dan **penyelesaian bidang KW4 (bidang terdaftar yang belum terpetakan di DWG)**:
- Mencari poligon bidang tanah berdasarkan luas, titik koordinat, atau teks NIB (termasuk teks di dalam atribut blok).
- Mencari bidang tanpa NIB ala **puzzle** (berdasarkan bentuk, panjang sisi, sudut dalam, tahan rotasi/cerminan) serta menelusuri **denah tetangga terdekat** di sekelilingnya.
- Menghitung koordinat dan **menggambar polyline bidang KW4 baru** yang menempel rapi ke sisi tetangga atau patok awal, lengkap dengan cek tumpang tindih (*overlap*).
- Membaca surat ukur atau sertifikat berbentuk PDF, **baik PDF berbasis teks maupun PDF hasil foto scan** (otomatis memakai OCR bawaan Windows dan melampirkan gambar halaman ke AI agar angka sisi dan sketsanya terbaca jelas).
- Mengonversi koordinat DWG (**TM-3 Indonesia** maupun **UTM WGS84**) ke Lintang/Bujur dan sebaliknya tanpa pustaka tambahan.
- Mengecek wilayah administratif (Desa/Kecamatan/Kabupaten), melakukan overlay terhadap layanan geospasial publik (ESDM dan endpoint ArcGIS REST lainnya), serta membuat tautan langsung ke **BHUMI ATR/BPN**.

Semua komunikasi ke AutoCAD berjalan lokal lewat COM Automation. Tidak ada file DWG yang diunggah ke luar komputer Anda.

---

## 1. Prasyarat

1. **Sistem Operasi:** Windows 10 / 11.
2. **AutoCAD:** AutoCAD Map 3D 2021 (atau AutoCAD 2021) sudah terpasang, sedang berjalan, dan membuka file DWG.
3. **Python:** Versi 3.10 atau lebih baru.
4. **Koneksi Internet (opsional):** Hanya diperlukan jika Anda memakai tool `cek_referensi_spasial` untuk query wilayah (OpenStreetMap Nominatim), layer ESDM, atau endpoint ArcGIS REST publik. Tool AutoCAD dan PDF bekerja sepenuhnya offline.

---

## 2. Tutorial Instalasi Lengkap

### Langkah 1: Pastikan Python sudah terpasang

Buka PowerShell atau Command Prompt, lalu jalankan:

```powershell
python --version
```

Jika muncul versi `Python 3.10.x` atau lebih tinggi, lanjut ke langkah berikutnya. Jika belum ada, pasang Python dari `python.org` dan centang opsi **Add Python to PATH** saat instalasi.

### Langkah 2: Pasang dependensi

Masuk ke folder proyek ini lalu pasang paket di `requirements.txt`:

```powershell
cd D:\mcp
pip install -r requirements.txt
```

Paket yang dipasang:
- `mcp>=2.0.0` untuk protokol Model Context Protocol.
- `pywin32>=306` untuk koneksi COM Automation ke AutoCAD.
- `pypdf>=4.0.0` dan `Pillow>=10.0.0` untuk membaca teks maupun mengekstrak gambar dari file PDF surat ukur hasil foto scan.

### Langkah 3: Verifikasi instalasi (tanpa perlu membuka AutoCAD)

Jalankan unit test untuk memastikan seluruh fungsi geometri, konversi koordinat, ekstraksi PDF, dan alur validasi berjalan normal:

```powershell
cd D:\mcp
python -m unittest -v
```

Jika semua test berstatus `OK`, server siap dihubungkan ke AI client.

---

## 3. Menghubungkan ke AI Client

### A. Antigravity / Claude Desktop / Cursor

Tambahkan konfigurasi berikut ke file konfigurasi MCP client Anda (`mcp_config.json`, `claude_desktop_config.json`, atau pengaturan MCP di editor):

```json
{
  "mcpServers": {
    "autocad-map3d": {
      "command": "python",
      "args": ["D:\\mcp\\server.py"]
    }
  }
}
```

### B. Jika komputer memiliki lebih dari satu Python (atau memakai virtual environment)

Cari lokasi `python.exe` yang sudah terpasang `mcp` dan `pywin32`:

```powershell
where.exe python
```

Lalu gunakan path lengkapnya pada bagian `"command"`, misalnya:

```json
{
  "mcpServers": {
    "autocad-map3d": {
      "command": "C:\\Users\\NAMA_ANDA\\AppData\\Local\\Programs\\Python\\Python310\\python.exe",
      "args": ["D:\\mcp\\server.py"]
    }
  }
}
```

Setelah menyimpan konfigurasi, **muat ulang (restart) MCP server atau AI client** Anda. Pastikan di daftar tool sudah muncul 17 tool dari `autocad-map3d-bidang-tanah`.

---

## 4. Panduan Sistem Koordinat DWG (TM-3 dan UTM)

Agar MCP bisa mencocokkan posisi bidang DWG ke peta publik (BHUMI, Nominatim, ESDM, atau ArcGIS REST), Anda perlu menyebutkan sistem koordinat yang dipakai oleh file DWG tersebut.

Format yang didukung pada parameter `sistem_koordinat`:
- **TM-3 Indonesia (standar ATR/BPN):** `"TM3-48.2"`, `"TM3-49.1"`, `"TM3-49.2"`, atau kode EPSG `"EPSG:23830"` sampai `"EPSG:23845"`.
- **UTM WGS84:** `"UTM-48S"`, `"UTM-49S"`, `"UTM-50S"`, atau kode EPSG `"EPSG:32746"` sampai `"EPSG:32754"`.

Tabel zona TM-3 yang paling sering dipakai:

| Kode Zona | Kode EPSG | Meridian Tengah | Contoh Wilayah |
|---|---|---|---|
| `TM3-47.2` | `EPSG:23832` | 100.5 BT | Sumatera Barat, Riau, Jambi |
| `TM3-48.1` | `EPSG:23833` | 103.5 BT | Sumatera Selatan, Lampung, Bangka |
| `TM3-48.2` | `EPSG:23834` | 106.5 BT | Banten, DKI Jakarta, Jawa Barat bagian barat |
| `TM3-49.1` | `EPSG:23835` | 109.5 BT | Jawa Barat bagian timur, Jawa Tengah, DIY |
| `TM3-49.2` | `EPSG:23836` | 112.5 BT | Jawa Timur (Surabaya, Bojonegoro, Malang, Madura), Bali |
| `TM3-50.1` | `EPSG:23837` | 115.5 BT | Kalimantan Selatan, Kalimantan Timur bagian barat, NTB |
| `TM3-50.2` | `EPSG:23838` | 118.5 BT | Kalimantan Timur bagian timur, Sulawesi Selatan/Barat |
| `TM3-51.1` | `EPSG:23839` | 121.5 BT | Sulawesi Tengah, Sulawesi Tenggara, NTT |

> **Tips:** Jika ragu apakah DWG Anda memakai TM-3 atau UTM, lihat nilai koordinat `X` (Easting) di AutoCAD. Pada TM-3, `X` bernilai sekitar `50.000` sampai `350.000` dan `Y` di Jawa sekitar `600.000` sampai `850.000`. Pada UTM Belahan Selatan (`S`), `X` sekitar `200.000` sampai `800.000` dan `Y` sekitar `9.000.000` sampai `9.999.000`.

---

## 5. Daftar Lengkap Tool (17 Tool)

### A. Membaca dan Mencari di DWG (Aman, tidak mengubah gambar)

| Tool | Kegunaan |
|---|---|
| `info_gambar` | Cek koneksi ke AutoCAD, nama file DWG aktif, dan jumlah layer. Daftar layer dikirim hanya bila `tampilkan_layer=True` atau `saring_layer` diisi. |
| `cari_bidang_luas` | Cari poligon tertutup yang luasnya mendekati `luas_target` (dalam toleransi persen), diurutkan dari selisih terkecil. |
| `cari_bidang_puzzle` | Cari bidang berdasarkan bentuk geometris seperti puzzle (tahan rotasi, titik awal berbeda, dan cerminan) meskipun tanpa NIB, sekaligus memetakan denah tetangga terdekat (arah, jarak tepi, luas, sisi, dan teks di dalamnya). |
| `cari_bidang_di_titik` | Cari poligon tertutup yang memuat titik `(x, y)`, diurutkan dari luas terkecil (bidang terdalam). |
| `cari_teks` | Cari `TEXT`, `MTEXT`, dan **atribut blok (`INSERT`)** berdasarkan kata kunci atau nomor (NIB/Nomor Hak). Pencocokan nomor mengabaikan pemisah `.` `/` `-`. |
| `teks_sekitar` | Tampilkan teks dan atribut blok dalam radius tertentu dari titik `(x, y)`, diurutkan dari yang terdekat. |
| `detail_objek` | Tampilkan properti lengkap sebuah objek (luas, panjang sisi, daftar koordinat titik sudut, isi atribut blok, atau teks). |
| `zoom_objek` | Zoom layar AutoCAD ke objek berdasarkan handle dan pilih objeknya agar grip terlihat. |

### B. PDF dan Validasi Bidang

| Tool | Kegunaan |
|---|---|
| `baca_pdf_surat_ukur` | Baca PDF surat ukur/sertifikat berbasis teks maupun **hasil foto scan** (otomatis OCR Windows + kirim gambar ke AI untuk baca sketsa, NIB, luas, dan panjang sisi). |
| `validasi_bidang` | Validasi satu bidang sekaligus dalam satu panggilan: cari penanda NIB, temukan poligonnya, cocokkan luas dan panjang sisi, lalu zoom ke bidang terbaik. |

### C. Koordinat dan Referensi Geospasial Publik

| Tool | Kegunaan |
|---|---|
| `konversi_koordinat` | Ubah koordinat antara DWG (`TM3-*`, `UTM-*`, `EPSG:*`) dan WGS84 (`lat`, `lon`), sekaligus menghasilkan tautan peta. |
| `cek_referensi_spasial` | Tiga mode aksi: `cek_titik` (reverse-geocode desa/kecamatan/kabupaten + overlay layer ESDM + endpoint ArcGIS REST kustom + tautan BHUMI), `cari_lokasi` (cari alamat ke koordinat WGS84 & DWG), dan `katalog` (daftar sumber data geospasial Indonesia). |

### D. Mengubah Gambar (Dibungkus Undo Mark)

| Tool | Kegunaan |
|---|---|
| `gambar` | Gambar `polyline`, `garis`, `lingkaran`, atau `teks` baru di ModelSpace. |
| `plot_bidang_kw4` | Hitung koordinat dan gambar poligon bidang KW4 baru dari ukuran sisi Surat Ukur, menempel ke sisi tetangga atau patok awal, lengkap dengan pratinjau, galat penutup, dan cek tumpang tindih. |
| `ubah_gaya_objek` | Ubah layer dan/atau warna ACI objek (misalnya `3` hijau untuk sesuai, `1` merah untuk bermasalah). |
| `geser_objek` | Geser objek sejauh `(dx, dy)`. Tanpa `konfirmasi=True`, hanya menampilkan pratinjau. |
| `hapus_objek` | Hapus objek. Tanpa `konfirmasi=True`, hanya menampilkan pratinjau. |

Setiap perubahan gambar dibungkus satu Undo Mark, sehingga satu kali `Ctrl+Z` di AutoCAD langsung membatalkan satu aksi dari AI.

---

## 6. Tutorial Penggunaan & Contoh Prompt

### Skenario 1: Cek koneksi dan struktur DWG

Pastikan AutoCAD Map 3D 2021 sudah terbuka dengan satu file DWG, lalu kirim prompt ke AI:

> Cek apakah AutoCAD sudah terhubung dan tampilkan layer yang mengandung kata "BIDANG".

AI akan memanggil `info_gambar(saring_layer="BIDANG")` tanpa membanjiri konteks dengan ratusan layer lain.

### Skenario 2: Validasi bidang dari PDF surat ukur

> Tolong validasi bidang dari file `D:\berkas\SU_00456.pdf` terhadap DWG aktif pada layer `BIDANG*`.

AI akan memanggil `validasi_bidang(file_pdf="D:\\berkas\\SU_00456.pdf", layer_bidang="BIDANG*")`:
1. Membaca NIB dan luas dari PDF.
2. Mencari teks NIB di DWG (baik sebagai teks biasa, MText, maupun atribut blok).
3. Mencari poligon tertutup yang membungkus titik teks tersebut.
4. Membandingkan luas poligon dengan luas dokumen, lalu zoom layar AutoCAD ke bidangnya.

### Skenario 3: Validasi manual (termasuk cek panjang sisi)

> Cek bidang NIB 10.05.04.07.00123 di DWG, luas menurut sertifikat 1.234 m2, panjang sisinya 25,40; 48,58; 25,38; 48,60 meter.

Panjang sisi boleh ditulis dalam urutan bebas. Server akan memasangkan setiap sisi dokumen dengan sisi DWG terdekat yang belum terpakai.

### Skenario 4: Menandai hasil validasi langsung di DWG

> Jika hasilnya sesuai, ubah warna bidangnya menjadi hijau. Jika tidak sesuai, ubah menjadi merah dan pindahkan ke layer `ANOMALI`.

AI akan memanggil `ubah_gaya_objek` dengan kode warna ACI (`3` = hijau, `1` = merah).

### Skenario 5: Cek lokasi bidang ke peta publik (BHUMI, Desa/Kecamatan, dan Overlay ESDM)

> Cek lokasi bidang dengan handle `A1` di peta publik, DWG ini memakai sistem koordinat `TM3-49.2`.

AI akan memanggil `cek_referensi_spasial(aksi="cek_titik", handle="A1", sistem_koordinat="TM3-49.2")` dan menghasilkan:
- Koordinat WGS84 (`lat`, `lon`).
- Nama Desa/Kelurahan, Kecamatan, Kabupaten/Kota, dan Provinsi dari OpenStreetMap Nominatim.
- Hasil overlay otomatis ke layanan ESDM (Zona Konservasi Air Tanah, Kawasan Karst, dan KRB Gunung Api).
- Tautan siap klik untuk membuka posisi tersebut langsung di **BHUMI ATR/BPN**, **Google Maps**, dan **OpenStreetMap**.

### Skenario 6: Overlay ke layanan ArcGIS REST instansi lain (mis. Simtaru Pemkab / Geoportal Daerah)

Jika Anda memiliki URL layer ArcGIS REST (berakhiran `/MapServer/0` atau `/FeatureServer/0`), Anda bisa langsung memakainya:

> Cek titik bidang `A1` (`TM3-49.2`) terhadap layer RDTR Pemkab di URL `https://contoh-pemkab.go.id/arcgis/rest/services/RDTR/MapServer/0`.

AI akan memanggil `cek_referensi_spasial` dengan parameter `url_arcgis` dan mengembalikan atribut zona pada titik tersebut.

### Skenario 7: Mencari lokasi alamat dan memplot titiknya ke koordinat DWG

> Cari koordinat Desa Sukamaju, Bojonegoro dalam sistem `TM3-49.2`, lalu gambarkan lingkaran radius 10 meter di titik itu pada layer `PENANDA`.

AI akan memanggil `cek_referensi_spasial(aksi="cari_lokasi", kata_kunci="Desa Sukamaju, Bojonegoro", sistem_koordinat="TM3-49.2")`, lalu memanggil `gambar(jenis="lingkaran", ...)`.

### Skenario 8: Mencari bidang tanpa NIB (mode puzzle bentuk + pencocokan tetangga)

Gunakan saat bidang tidak punya NIB dan Anda hanya punya ukuran sisi, sketsa bentuk, atau perkiraan luas tetangganya:

> Cari bidang tanpa NIB di layer `BIDANG*` dengan panjang sisi berurutan `[12.5, 20.0, 12.4, 20.1]`, luas sekitar 250 m2, dan ada tetangga di sebelah Utara seluas sekitar 300 m2. Tampilkan juga seluruh tetangga terdekatnya.

Atau jika bentuknya tidak beraturan (misalnya huruf **L**) dan Anda punya daftar koordinat sudutnya:

> Cari bidang di DWG yang bentuknya mirip koordinat `[[0,0],[10,0],[10,4],[4,4],[4,10],[0,10]]` meski posisinya terputar atau terbalik, lalu tampilkan denah semua tetangga terdekat dalam radius 5 meter.

AI akan memanggil `cari_bidang_puzzle`, membersihkan titik lurus berlebih di DWG, menghitung sudut dalam (cembung dan cekung), mencocokkan bentuk meski terputar/terbalik, lalu mengembalikan `skor_bentuk_persen`, `rotasi_derajat`, serta daftar tetangga terdekat lengkap dengan arah mata angin, `jarak_tepi_m`, status (`berimpit_sisi` / `berdekatan`), luas, panjang sisi, dan teks di dalamnya.

### Skenario 9: Menemukan bidang tanpa NIB lewat tetangganya

Jika bidang target sama sekali kosong, tetapi Anda tahu NIB atau nama **tetangganya**:

> Cari teks NIB `10.05.04.07.00120` di DWG, temukan bidangnya, lalu tampilkan semua bidang tetangga di sekelilingnya lengkap dengan luas, sisi, arah, dan jarak tepinya.

AI akan menjalankan:
1. `cari_teks` -> menemukan titik teks tetangga.
2. `cari_bidang_di_titik` -> mendapatkan `handle` bidang tetangga tersebut.
3. `cari_bidang_puzzle(handle="...")` -> memetakan seluruh bidang yang berbatasan langsung (`berimpit_sisi`) maupun di seberang jalan (`berdekatan`) di sekelilingnya, sehingga bidang tanpa NIB langsung ketemu.

### Skenario 10: Memetakan bidang KW4 baru (polyline belum ada di DWG)

Saat bidang belum terpetakan sama sekali (KW4), Anda bisa memetakannya lewat posisi tetangga yang sudah ada:

> Bidang tetangga NIB `10.05.04.07.00120` sudah ada di DWG. Di sisi Utara bidang itu ada lahan kosong untuk KW4 berukuran `[20, 15, 20, 15]` meter. Cek apakah tidak tumpang tindih, lalu gambarkan polyline-nya di layer `KW4_BARU`.

AI akan:
1. Menemukan handle bidang tetangga lewat `cari_teks` + `cari_bidang_di_titik`.
2. Memanggil `plot_bidang_kw4(..., simpan_ke_dwg=False)` untuk menampilkan **pratinjau** koordinat, luas, galat penutup, dan memastikan tidak menabrak bidang lain.
3. Jika aman, memanggil `plot_bidang_kw4(..., simpan_ke_dwg=True, layer="KW4_BARU")` untuk langsung menggambar `LWPOLYLINE` tertutup yang menempel presisi ke sisi tetangga.

---

## 7. Integrasi API dan Sumber Data Geospasial

Server MCP ini terintegrasi dengan API lokal maupun API geospasial publik melalui tool `cek_referensi_spasial` dan `konversi_koordinat`. Anda dapat memanggil `cek_referensi_spasial(aksi="katalog")` kapan saja untuk melihat daftar endpoint aktif.

### A. API yang Dipanggil Langsung (Live Query)

| Layanan | Jenis Integrasi | Endpoint / Mekanisme | Data yang Diambil |
|---|---|---|---|
| **OpenStreetMap Nominatim** | API Publik (otomatis) | `nominatim.openstreetmap.org/reverse` & `/search` | Desa/kelurahan, kecamatan, kabupaten/kota, provinsi, nama jalan, serta pencarian lokasi dari teks alamat. |
| **ESDM Geoportal (`gis4`)** | ArcGIS REST API (otomatis) | `Zona_Konservasi_Air_Tanah/MapServer/0`, `Kawasan_Bentang_Alam_Karst/MapServer/0`, `KRB_Gunung_Api_Area/MapServer/0` | Overlay titik bidang terhadap Cekungan/Zona Konservasi Air Tanah, kawasan karst, dan kawasan rawan bencana gunung api. |
| **Endpoint ArcGIS REST Kustom** | ArcGIS REST API (opsional via `url_arcgis`) | URL `MapServer/<id>` atau `FeatureServer/<id>` terbuka (mis. WebGIS/Simtaru Pemkab atau ESDM MOMI) | Atribut zona/poligon pada titik koordinat bidang melalui operasi `esriSpatialRelIntersects`. |

### B. Integrasi Lokal (Offline)

- **AutoCAD Map 3D 2021 COM Automation (`pywin32`):** Membaca poligon, teks, atribut blok, melakukan zoom/highlight, serta menggambar dan mengubah objek pada DWG aktif.
- **Pembaca PDF (`pypdf`):** Mengekstrak NIB, luas, nomor surat ukur, nomor hak, dan kandidat panjang sisi dari PDF berbasis teks tanpa mengunggah file ke server luar.
- **Proyeksi Koordinat TM-3 & UTM:** Konversi bolak-balik ke WGS84 dihitung secara lokal tanpa memanggil layanan eksternal.

### C. Portal Web dengan Tautan Langsung & Katalog Referensi

| Portal | Jenis Integrasi | Keterangan |
|---|---|---|
| **BHUMI ATR/BPN** (`bhumi.atrbpn.go.id/peta`) | Tautan koordinat langsung | `konversi_koordinat` dan `cek_referensi_spasial` otomatis membuat URL `?lat=...&lng=...&zoom=18` untuk cek NIB, hak, dan ZNT di browser. |
| **Google Maps & OpenStreetMap** | Tautan koordinat langsung | URL siap klik ke titik bidang untuk verifikasi citra satelit dan lingkungan sekitar. |
| **GISTARU RTR & RDTR Interaktif** (`gistaru.atrbpn.go.id`) | Katalog referensi | Rujukan pola ruang, struktur ruang, dan peraturan zonasi RDTR. |
| **Ina-Geoportal & Geoportal BIG** (`tanahair.indonesia.go.id`, `geoportal.big.go.id`) | Katalog referensi | Rujukan peta dasar RBI dan batas administrasi. |
| **ESDM MOMI** (`momi.minerba.esdm.go.id`) | Katalog referensi | Direktori layanan pertambangan/WIUP (URL layer spesifiknya dapat dipakai di `url_arcgis`). |
| **Ruang Kita / KLHK** (`ruangkita.net`), **InaRISK BNPB** (`inarisk.bnpb.go.id`), **Portal KSP** (`portalksp.ina-sdi.or.id`) | Katalog referensi | Rujukan kawasan hutan, gambut, tutupan lahan, risiko bencana, dan peta lintas K/L. Tidak di-query otomatis karena sebagian server membatasi akses atau hanya berupa portal web. |

---

## 8. Batasan dan Troubleshooting

1. **Error "AutoCAD sedang sibuk":** Terjadi jika ada dialog terbuka, Anda sedang mengetik di command line AutoCAD, atau teks sedang dalam mode edit. Tekan `ESC` dua kali di AutoCAD lalu ulangi perintah.
2. **PDF hasil foto scan:** `baca_pdf_surat_ukur` otomatis mengekstrak gambar scan dari PDF, menjalankan OCR bawaan Windows 10/11, dan melampirkan gambarnya ke AI client agar angka sisi di sketsa tetap terbaca. Jika gambar di dalam PDF tidak memakai format gambar standar (misalnya dibungkus vektor), pasang paket opsional `pymupdf` (`pip install pymupdf`).
3. **Server kementerian lambat atau timeout:** Sebagian server GIS kementerian/daerah sering mengalami gangguan jaringan atau membatasi akses otomatis. `cek_referensi_spasial` memberi batas waktu 10 detik per layanan dan tetap mengembalikan hasil dari layanan lain serta tautan BHUMI jika salah satu server gagal diakses.
4. **Object Data Map 3D & MPOLYGON:** Saat ini belum didukung. Jika NIB di DWG hanya tersimpan di tabel Object Data (bukan `TEXT`, `MTEXT`, atau atribut blok), pencarian teks belum dapat membacanya.
5. **Kepastian hukum:** Seluruh hasil overlay dari portal publik maupun perhitungan dari DWG bersifat referensi teknis awal. Penetapan batas, status hak, blokir, atau sita tetap mengacu pada dokumen resmi di Kantor Pertanahan setempat.
