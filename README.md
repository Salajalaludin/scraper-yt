# Scraper YouTube Tempat Wisata

Script Python untuk mengumpulkan video YouTube beserta komentarnya untuk daftar
tempat wisata. Data diambil lewat YouTube Data API v3, lalu disimpan ke Excel
(atau CSV) untuk diolah lebih lanjut, misalnya untuk analisis sentimen atau riset
pariwisata.

Untuk setiap tempat wisata, script mencari video yang relevan (default 5 video).
Kalau videonya sudah diketahui, script juga bisa langsung mengambil video dari
daftar URL atau video terbaru dari channel tertentu, yang jauh lebih hemat kuota.
Untuk setiap video, script mengambil:

- **Data video:** judul, channel, tanggal upload, views, like, jumlah komentar,
  durasi, kategori, deskripsi, tag, bahasa, kualitas, subtitle, topik, thumbnail,
  lisensi, lokasi rekam, dan data channel (subscriber, total views, jumlah video,
  negara, dll.).
- **Komentar dan balasannya:** penulis, isi, jumlah like, tanggal, dan tanggal
  diedit.
- **Transkrip/subtitle** (opsional): tidak memakai kuota API.

Kuota harian YouTube terbatas, jadi script ini dirancang untuk dijalankan
berkali-kali. Semua yang sudah diambil disimpan di cache, sehingga kalau kuota
habis di tengah jalan, Anda cukup menjalankan perintah yang sama besok dan script
melanjutkan dari titik terakhir.

## Persyaratan

- Python 3 (diuji dengan Python 3.12)
- API key YouTube Data API v3 dari [Google Cloud Console](https://console.cloud.google.com/apis/library/youtube.googleapis.com)
- Paket Python:

```bash
pip install requests openpyxl

# opsional, hanya untuk --ambil-transkrip
pip install youtube-transcript-api
```

## Persiapan

### 1. API key

Buat file `.env` di folder yang sama dengan `scrape.py`:

```env
YOUTUBE_API_KEY=ISI_API_KEY_ANDA
```

File `.env` dibaca otomatis dan sudah dikecualikan di `.gitignore`. Sebaiknya
jangan memakai `--api-key` di terminal, karena key akan tersimpan di riwayat
perintah.

Script juga bisa memakai beberapa key sekaligus dan otomatis berpindah ke key
berikutnya kalau kuota key yang sedang dipakai habis atau key-nya bermasalah:

```env
YOUTUBE_API_KEY_1=KEY_PERTAMA
YOUTUBE_API_KEY_2=KEY_KEDUA
# atau: YOUTUBE_API_KEYS=KEY_PERTAMA,KEY_KEDUA
```

> **Perhatian:** kuota dihitung **per proyek Google Cloud**, bukan per key.
> Beberapa key dari proyek yang sama berbagi jatah 10.000 unit yang sama. Kebijakan
> YouTube API juga membatasi penggunaan beberapa proyek untuk melewati batas kuota,
> jadi baca [YouTube API Services Developer Policies](https://developers.google.com/youtube/terms/developer-policies)
> sebelum memakai key dari proyek lain. Jalur resmi untuk menambah kuota adalah
> mengajukan *quota extension* ke Google.

### 2. Daftar tempat wisata / kata kunci

Ada tiga cara memberi daftar yang akan dicari, ditambah dua cara mengambil video
tanpa pencarian (lihat [Tanpa pencarian](#tanpa-pencarian---video-dan---channel)).

**a. Tabel Excel atau CSV** (`.xlsx`, `.csv`, `.tsv`). Default-nya file
`Data Nama Wisata.xlsx`; file lain bisa dipilih dengan `--input`. Baris pertama
adalah judul kolom. Kolom dikenali dari judulnya, jadi urutannya bebas dan kolom
yang tidak dipakai boleh tidak ada:

| Isi | Judul yang dikenali (huruf besar/kecil bebas) | Contoh isi |
|-----|-----------------------------------------------|------------|
| Nama tempat wisata (wajib) | memuat "nama", atau Wisata, Tempat Wisata, Objek Wisata, Destinasi | Pantai Anyer |
| Kabupaten/kota | memuat "kab", "kota", "lokasi", atau "daerah" | Serang |
| Kategori | memuat "kategori" atau "jenis" | Pantai |
| Nomor | No, No., Nomor | 1 |
| Kata kunci sendiri | Kata Kunci, Keyword, Query | lihat di bawah |

Kalau kolom nama tidak dikenali dari judulnya, kolom dibaca berdasarkan posisi:
A Nomor, B Nama, C Kab/Kota, D Kategori. Script menampilkan kolom mana yang
dipakai untuk setiap isi, jadi periksa baris itu di awal output. Kalau tidak ada
kolom nomor, baris diberi nomor urut.

Kata kunci pencarian dibentuk otomatis dari `nama + kab/kota`, misalnya
`Pantai Anyer Serang`. Dengan `--wilayah`, nama provinsi/daerah ikut ditambahkan
kalau belum ada di kata kunci: `--wilayah Banten` menghasilkan
`Pantai Anyer Serang Banten`. Ini berguna kalau kolom Kab/Kota kosong, atau nama
tempatnya umum dan ada di banyak daerah.

> Kata kunci dipakai sebagai kunci cache pencarian. Pakai `--wilayah` yang sama
> di setiap run untuk data yang sama. Kalau berubah, semua tempat dicari ulang
> (100 unit kuota per tempat). Versi lama script ini selalu menambahkan "Banten",
> jadi untuk melanjutkan cache dari versi itu, jalankan dengan `--wilayah Banten`.

Untuk menulis kata kunci sendiri, tambahkan kolom berjudul **Kata Kunci** (atau
**Keyword**) di posisi mana saja. Baris yang kolom itu terisi memakai isinya apa
adanya, tanpa tambahan wilayah. Baris yang kolom itu kosong tetap memakai kata
kunci otomatis.

File CSV boleh memakai pemisah `,` atau `;` (ekspor Excel berbahasa Indonesia),
dengan encoding UTF-8 atau ANSI. Tabel yang hanya punya satu kolom dianggap
daftar kata kunci.

**b. File teks** (`.txt`): satu kata kunci per baris. Baris kosong dan baris
yang diawali `#` dilewati.

```text
Pantai Anyer
Curug Lalay
# baris ini dilewati
Kawah Putih Bandung
```

**c. Ketik langsung**, cocok kalau kata kuncinya cuma sedikit:

```bash
python scrape.py --kata-kunci "Pantai Anyer" "Curug Lalay"
```

Kata kunci dari file `.txt` dan `--kata-kunci` dipakai apa adanya (`--wilayah`
tidak ditambahkan) dan sekaligus menjadi isi kolom "Kelompok" di hasil.
Kata kunci yang sama hanya dicari sekali.

### Tanpa pencarian: `--video` dan `--channel`

Pencarian memakan 100 unit kuota per kata kunci. Kalau video atau channel-nya
sudah diketahui, ambil langsung:

```bash
# Video tertentu: URL (watch, youtu.be, shorts, embed, live), ID, atau file berisi daftarnya
python scrape.py --video https://youtu.be/AAAAAAAAAAA "https://www.youtube.com/watch?v=BBBBBBBBBBB"
python scrape.py --video daftar_video.txt

# Video terbaru dari channel: handle (dengan/tanpa @), ID UC..., atau URL channel
python scrape.py --channel namachannel https://www.youtube.com/channel/UCxxxxxxxxxxxxxxxxxxxxxx --max-video 20
```

> **PowerShell:** `@nama` tanpa tanda kutip dibaca PowerShell sebagai *splatting*
> dan hilang sebelum sampai ke script (muncul error `argument --channel: expected
> at least one argument`). Tulis handle tanpa `@` (`--channel namachannel`), pakai
> tanda kutip (`--channel '@namachannel'`), atau pakai URL
> (`--channel https://www.youtube.com/@namachannel`). Ketiganya memakai cache yang
> sama.

| Mode | Biaya untuk mendapatkan daftar video | Kolom "Kelompok" | Kolom "Jenis Sumber" |
|------|--------------------------------------|------------------|----------------------|
| `--video` | 0 unit (semua video yang diminta diambil) | `Video langsung` | `Video` |
| `--channel` | 1 unit + 1 unit per 50 video | nama channel | `Channel` |
| kata kunci / file input | 100 unit per kata kunci | nama tempat / kata kunci | `Pencarian` |

- File untuk `--video` / `--channel` boleh berupa `.txt` atau `.csv`; setiap
  URL/ID dipisah baris baru, spasi, koma, atau titik koma. Entri yang tidak
  dikenali dilewati dengan pesan.
- `--channel` mengambil `--max-video` video terbaru dari playlist upload
  channel. Batas 50 hanya berlaku untuk pencarian kata kunci, jadi untuk channel
  boleh lebih, misalnya `--max-video 200`.
- Daftar video channel disimpan di cache seperti hasil pencarian, supaya run
  lanjutan memakai daftar yang sama walaupun channel mengunggah video baru.
  Hapus entri `[channel] ...` di `cache/cache_pencarian.json` untuk memperbaruinya.
  Handle tidak membedakan huruf besar/kecil, jadi `@Nama`, `nama`, dan URL
  `youtube.com/@nama` memakai entri cache yang sama.
- `--video`, `--channel`, dan `--kata-kunci` bisa digabung dalam satu perintah;
  `--input` diabaikan kalau salah satunya dipakai. Video yang muncul di lebih dari
  satu kelompok hanya dipakai di kelompok pertama (urutan: kata kunci, channel,
  video).

## Cara pakai

Cek dulu perkiraan kuota yang dibutuhkan. Langkah ini tidak memanggil API, jadi
tidak memakan kuota:

```bash
python scrape.py --dry-run
```

Lalu jalankan:

```bash
python scrape.py
```

Contoh lain:

```bash
# Tambahkan nama provinsi ke setiap kata kunci otomatis
python scrape.py --input "Wisata Bandung.xlsx" --wilayah "Jawa Barat"

# Kata kunci dari file teks, hasil dalam CSV
python scrape.py --input keyword.txt --format csv

# Beberapa kata kunci langsung, hasil dalam Excel dan JSON
python scrape.py --kata-kunci "Pantai Anyer" "Curug Lalay" --format xlsx,json

# Lewati Shorts, hanya video tahun 2023, urutkan berdasarkan jumlah views
python scrape.py --skip-shorts --setelah-tanggal 2023-01-01 --sebelum-tanggal 2024-01-01 --urutan-video viewCount

# Hemat kuota: maks. 200 komentar per video, maks. 20 balasan per komentar
python scrape.py --max-komentar 200 --max-balasan 20

# Pakai paling banyak 5.000 unit hari ini, ambil komentar 4 video sekaligus
python scrape.py --batas-kuota 5000 --workers 4

# Ambil transkrip juga, simpan ke semua format
python scrape.py --ambil-transkrip --format semua
```

Daftar lengkap opsi: `python scrape.py --help`.

### Rentang waktu

Tanggal ditulis `YYYY-MM-DD` dan dibaca dalam UTC. Batas bawah **termasuk**
tanggal itu, sedangkan batas atas **tidak termasuk** tanggal itu. Jadi Januari–Juni 2024
ditulis `--setelah-tanggal 2024-01-01 --sebelum-tanggal 2024-07-01`.

| Opsi | Menyaring | Cara kerja |
|------|-----------|------------|
| `--setelah-tanggal`, `--sebelum-tanggal` | Tanggal upload video | Pencarian: dikirim ke YouTube (tanpa tambahan kuota). `--channel`: playlist upload dibaca dari yang terbaru dan berhenti begitu video lebih tua dari batas bawah. `--video`: video di luar rentang dilewati dengan pesan. |
| `--komentar-setelah`, `--komentar-sebelum` | Tanggal komentar | Komentar utama disaring berdasarkan tanggalnya; balasan disaring berdasarkan tanggalnya sendiri, dan balasan dari komentar di luar rentang tidak diambil. `--max-komentar` hanya menghitung komentar di dalam rentang. |

```bash
# Video Januari–Juni 2024 dari sebuah channel
python scrape.py --channel namachannel --setelah-tanggal 2024-01-01 --sebelum-tanggal 2024-07-01 --max-video 50

# Hanya komentar bulan Juni 2024, berhenti membaca begitu komentarnya lebih tua dari 1 Juni
python scrape.py --komentar-setelah 2024-06-01 --komentar-sebelum 2024-07-01 --urutan-komentar time
```

- **Untuk komentar, pakai `--urutan-komentar time`.** Dengan urutan ini (terbaru
  dulu), pengambilan berhenti begitu satu halaman penuh berisi komentar yang lebih
  tua dari batas bawah. Dengan urutan default `relevance`, semua komentar tetap
  diambil (dan memakan kuota) lalu disaring; script memberi catatan untuk kasus ini.
- **Rentang lama pada `--channel`** mungkin perlu membaca banyak halaman playlist
  dulu (1 unit per 50 video), karena playlist dibaca dari video terbaru. Contohnya,
  rentang tahun 2020 pada channel yang rutin upload setiap hari.
- Rentang ikut menjadi bagian kunci cache: pencarian, daftar video channel, dan
  komentar dengan rentang berbeda disimpan terpisah dan tidak tercampur.

### Opsi

| Opsi | Default | Keterangan |
|------|---------|------------|
| `--input` | `Data Nama Wisata.xlsx` | Daftar wisata/kata kunci: `.xlsx`, `.csv`, `.tsv`, atau `.txt` |
| `--kata-kunci` | – | Ketik kata kunci langsung; `--input` diabaikan |
| `--video` | – | Ambil video tertentu tanpa pencarian (URL, ID, atau file daftar) |
| `--channel` | – | Ambil video terbaru dari channel (handle dengan/tanpa @, ID UC..., URL, atau file daftar) |
| `--output` | `hasil_youtube.xlsx` | Nama file hasil (ekstensinya menentukan format kalau `--format` tidak diisi) |
| `--format` | `xlsx` | `xlsx`, `csv`, `tsv`, `json`, `jsonl`, atau beberapa dipisah koma (`xlsx,csv`); juga `keduanya` (= `xlsx,csv`) dan `semua` |
| `--dry-run` | – | Hanya hitung perkiraan kuota, tanpa memanggil API |
| `--api-key` | dari `.env` | API key (bisa dipisah koma atau diulang) |
| `--batas-kuota` | tanpa batas | Berhenti rapi sebelum pemakaian kuota run ini melewati sekian unit |
| `--workers` | `1` | Jumlah request paralel untuk komentar dan cek Shorts (3–5 disarankan) |
| **Pencarian** | | |
| `--wilayah` | kosong | Ditambahkan ke kata kunci otomatis kalau belum ada, mis. `--wilayah Banten` |
| `--max-video` | `5` | Video per tempat wisata / channel (maks. 50 untuk pencarian kata kunci) |
| `--urutan-video` | `relevance` | `relevance`, `viewCount`, atau `date` |
| `--setelah-tanggal` | – | Batas bawah tanggal upload (`YYYY-MM-DD`, termasuk); semua mode |
| `--sebelum-tanggal` | – | Batas atas tanggal upload (`YYYY-MM-DD`, tidak termasuk); semua mode |
| `--skip-shorts` | – | Lewati YouTube Shorts |
| `--min-durasi` | `0` | Lewati video yang lebih pendek dari sekian detik |
| **Komentar** | | |
| `--max-komentar` | `-1` | Komentar utama per video (`-1` = semua, `0` = tanpa komentar) |
| `--urutan-komentar` | `relevance` | `relevance` (teratas) atau `time` (terbaru) |
| `--max-balasan` | `-1` | Balasan per komentar (`-1` = semua, `0` = tanpa balasan) |
| `--tanpa-balasan` | – | Sama dengan `--max-balasan 0` |
| `--komentar-setelah` | – | Batas bawah tanggal komentar (`YYYY-MM-DD`, termasuk) |
| `--komentar-sebelum` | – | Batas atas tanggal komentar (`YYYY-MM-DD`, tidak termasuk) |
| **Transkrip** | | |
| `--ambil-transkrip` | – | Ambil transkrip/subtitle ke sheet `Transkrip` |
| `--bahasa-transkrip` | `id,en` | Urutan bahasa transkrip yang dicari |
| **Cache** | | |
| `--cache` | `cache/cache_pencarian.json` | Cache hasil pencarian |
| `--cache-komentar` | `cache/cache_komentar_youtube.jsonl` | Cache komentar per video |
| `--cache-transkrip` | `cache/cache_transkrip.jsonl` | Cache transkrip per video |

## Hasil

Isi hasilnya sama di semua format: data `Video`, `Komentar`, dan `Transkrip`
(kalau diminta).

| Format | File | Cocok untuk |
|--------|------|-------------|
| `xlsx` | `hasil_youtube.xlsx` (satu sheet per data) | Dibuka di Excel |
| `csv` | `hasil_youtube_video.csv`, `_komentar.csv`, `_transkrip.csv` | pandas, spreadsheet lain |
| `tsv` | `hasil_youtube_video.tsv`, dst. | Sama seperti CSV, pemisahnya tab |
| `json` | `hasil_youtube.json`: `{"Video": [...], "Komentar": [...]}` | Aplikasi/web, satu file |
| `jsonl` | `hasil_youtube_video.jsonl`, dst. (satu objek per baris) | Data besar, diproses baris per baris |

Nama file mengikuti `--output` tanpa ekstensinya. Selama hasil belum lengkap,
nama file diberi akhiran `_belum_lengkap` (misalnya
`hasil_youtube_belum_lengkap.xlsx`), supaya hasil lengkap yang lama tidak
tertimpa.

Kalau file hasil sedang dibuka di Excel, hasil disimpan dengan nama bertanggal,
misalnya `hasil_youtube_20261123_101500.xlsx`.

Sheet `Video` berisi satu baris per video, ditambah satu baris untuk kelompok
yang tidak mendapat video. Sheet `Komentar` berisi satu baris per komentar
(`Jenis` = `Komentar`) atau balasan (`Jenis` = `Balasan`).

Setiap baris diawali kolom kelompok, yang sama untuk semua mode:

| Kolom | Isi |
|-------|-----|
| `Kelompok` | Nama tempat wisata / kata kunci, nama channel, atau `Video langsung` (juga ada di sheet `Komentar` dan `Transkrip`) |
| `Jenis Sumber` | `Pencarian` (kata kunci atau file input), `Channel`, atau `Video` |
| `Kab/Kota`, `Kategori` | Dari file input; kosong untuk `--kata-kunci`, `--channel`, dan `--video` |
| `Kata Kunci` | Teks yang dicari, atau channel yang ditulis di `--channel` |

> Versi sebelumnya menamai kolom `Kelompok` sebagai `Nama Wisata` dan belum punya
> kolom `Jenis Sumber`. Script analisis yang membaca kolom berdasarkan nama atau
> posisi perlu disesuaikan.

Kolom **Status** di sheet `Video`:

| Nilai | Arti |
|-------|------|
| `OK` | Data video lengkap |
| `Detail Belum Diambil` | Video terpilih, tapi detailnya belum diambil (biasanya kuota habis) |
| `Belum Dicari` | Tempat ini belum dicari |
| `Belum Diproses` | Sudah dicari, tapi program dihentikan sebelum videonya dipilih |
| `Tidak Ditemukan` | Pencarian tidak memberi hasil |
| `Tidak Ada Video Tersisa` | Semua hasil pencarian duplikat, tersaring, atau privat/terhapus |

Kolom **Status Komentar**: `Diambil`, `Kosong`, `Kosong di Rentang` (video punya
komentar, tapi tidak ada yang masuk `--komentar-setelah`/`--komentar-sebelum`),
`Dinonaktifkan`, `Video Tidak Ditemukan`, `Tidak Diizinkan`, `Belum Diambil`, atau
`Tidak Diminta` (kalau `--max-komentar 0`).

### Batasan file Excel

- Sel yang lebih dari 32.767 karakter (batas Excel) dipotong dan diberi tanda
  `...[terpotong]`. Format lain (CSV, TSV, JSON, JSONL) menyimpan teks utuh.
- Satu sheet maksimal 1.048.576 baris. Kalau komentar melebihi itu, sisanya
  dipindah ke sheet `Komentar (2)`, dan seterusnya.
- Transkrip panjang dipecah ke beberapa baris (kolom `Bagian`, misalnya `1/3`).
- CSV dan TSV ditulis apa adanya untuk diolah dengan Python/pandas. Untuk dibuka
  di Excel, pakai file `.xlsx`.

## Kuota API

Jatah default YouTube Data API adalah 10.000 unit per hari per proyek Google
Cloud. Kuota direset setiap tengah malam waktu Pasifik (sekitar pukul 14.00–15.00 WIB).

| Permintaan | Biaya |
|------------|-------|
| Pencarian video (per kata kunci) | 100 unit |
| Daftar video channel (`--channel`) | 1 unit + 1 unit per 50 video |
| Daftar video langsung (`--video`) | 0 unit |
| Detail video / data channel | 1 unit per 50 video/channel |
| Komentar | 1 unit per 100 komentar utama |
| Balasan komentar | 1 unit per komentar yang balasannya lebih dari 5 |
| Transkrip, cek Shorts | 0 unit |

Pencarian adalah bagian termahal: 100 tempat wisata saja sudah butuh 10.000 unit
untuk pencarian. Hasil pencarian disimpan di cache, jadi setiap tempat hanya
dicari sekali.

Komentar juga bisa mahal. Dengan default `--max-komentar -1` (semua komentar),
satu video viral bisa menghabiskan ribuan unit. Script memberi peringatan untuk
video dengan 5.000 komentar atau lebih. Batasi dengan `--max-komentar` dan
`--max-balasan` kalau kuota terbatas.

Supaya satu run tidak menghabiskan seluruh jatah harian proyek, pakai
`--batas-kuota`, misalnya `--batas-kuota 5000`. Script berhenti rapi sebelum
request berikutnya melewati batas itu, menyimpan hasil sebagai
`_belum_lengkap`, dan melanjutkan di run berikutnya. Angka ini perkiraan; dengan
`--workers` bisa lebih beberapa unit karena beberapa request sudah berjalan
bersamaan.

Di akhir setiap run, script menampilkan perkiraan kuota yang terpakai.

### Mempercepat dengan `--workers`

Secara default komentar diambil satu video demi satu video. Dengan
`--workers 4`, empat video diproses bersamaan, sehingga waktu tunggu jaringan
turun sekitar 3–4 kali lipat pada ratusan video. Cek Shorts juga ikut paralel.
Kuota yang dipakai sama saja. Jangan terlalu besar (maksimal 16); 3–5 biasanya
sudah cukup dan tidak memicu pembatasan dari YouTube. Transkrip tetap diambil satu
per satu supaya tidak diblokir.

## Melanjutkan run dan cache

Kalau kuota habis, `--batas-kuota` tercapai, atau ada error sementara, hasil
disimpan sebagai `hasil_youtube_belum_lengkap.xlsx`, disertai daftar apa saja
yang belum diambil. Jalankan lagi perintah yang sama (besok, kalau kuota habis).
Yang sudah ada di cache tidak diambil ulang. Setelah semuanya lengkap, hasil
disimpan sebagai `hasil_youtube.xlsx`.

**Berhenti di tengah dengan Ctrl+C** juga aman. Script berhenti setelah request
yang sedang berjalan, menyimpan semua yang sudah terambil ke file
`_belum_lengkap`, dan menampilkan ringkasan kuota. Tekan Ctrl+C sekali lagi
kalau ingin langsung keluar tanpa menyimpan file hasil; cache tetap aman.

**Checkpoint komentar:** kalau sebuah video berhenti di tengah pengambilan
komentar (kuota habis, Ctrl+C, atau error jaringan), komentar yang sudah
terambil sampai halaman terakhir yang utuh disimpan bersama posisi halamannya.
Run berikutnya melanjutkan dari situ, tidak mengulang dari halaman pertama. Untuk
video berisi 20.000 komentar, ini menghemat ratusan unit. Komentar yang sama
tidak diambil dua kali, walaupun urutan komentar sempat bergeser. Kalau posisi
halamannya sudah tidak berlaku, video itu diambil ulang dari awal.

| File cache | Isi | Hapus kalau ingin… |
|------------|-----|--------------------|
| `cache/cache_pencarian.json` | Hasil pencarian per kata kunci dan daftar video channel | Mencari ulang (memakai 100 unit per kata kunci) |
| `cache/cache_komentar_youtube.jsonl` | Komentar per video | Mengambil komentar terbaru |
| `cache/cache_komentar_progres.json` | Checkpoint komentar video yang belum selesai | Mengulang video itu dari halaman pertama |
| `cache/cache_transkrip.jsonl` | Transkrip per video | Mengambil ulang transkrip |
| `cache/cache_shorts.json` | Hasil cek Shorts | Mengecek ulang status Shorts |

Detail video dan data channel (views, like, subscriber) selalu diambil ulang di
setiap run, jadi angkanya selalu terbaru. Tanggal pengambilan dicatat di kolom
`Tanggal Scrape (UTC)` dan `Tanggal Scrape Komentar (UTC)`.

Mengganti `--urutan-video`, `--setelah-tanggal`, atau `--sebelum-tanggal` memicu
pencarian baru (dan pengambilan ulang daftar video channel). Begitu juga untuk
komentar: mengganti `--max-komentar`, `--urutan-komentar`, `--max-balasan`,
`--komentar-setelah`, atau `--komentar-sebelum` membuat komentar diambil ulang,
karena cache disimpan per kombinasi opsi.

## Cara script memilih video

- Satu video hanya dipakai untuk satu tempat wisata. Kalau sebuah video muncul di
  hasil pencarian beberapa tempat, video itu masuk ke tempat yang urutannya
  paling atas di file input. Tempat lain memakai hasil berikutnya.
- Setiap pencarian meminta 50 hasil. Biayanya sama (100 unit) berapa pun jumlah
  hasil yang diminta, dan sisanya dipakai sebagai cadangan untuk mengganti video
  yang duplikat, privat/terhapus, atau tersaring oleh `--skip-shorts` /
  `--min-durasi`.
- Pencarian memakai `regionCode=ID` dan `relevanceLanguage=id`.
- Komentar tidak diambil untuk video yang komentarnya dinonaktifkan atau
  berjumlah 0, supaya hemat kuota.

## Mengatasi masalah

| Pesan | Penyebab dan solusi |
|-------|---------------------|
| `API key belum diisi` | Isi `YOUTUBE_API_KEY` di file `.env` |
| `BERHENTI: API key tidak valid` | Key salah ketik atau sudah dihapus. Periksa isi `.env` |
| `YouTube Data API v3 belum diaktifkan` | Aktifkan YouTube Data API v3 di proyek Google Cloud pemilik key |
| `API key diblokir oleh pembatasan key` | Periksa *Application restrictions* dan *API restrictions* key di Google Cloud Console |
| `Kuota harian habis` | Tunggu reset kuota, lalu jalankan perintah yang sama |
| `Batas kuota run ini tercapai` | `--batas-kuota` tercapai. Jalankan lagi (dengan batas yang sama atau lebih besar) untuk melanjutkan |
| `--setelah-tanggal harus lebih awal dari --sebelum-tanggal` | Batas atas tidak termasuk tanggalnya, jadi untuk satu hari saja tulis mis. `--setelah-tanggal 2024-06-01 --sebelum-tanggal 2024-06-02` |
| `... di luar rentang tanggal` | Video dari `--video` diupload di luar `--setelah-tanggal`/`--sebelum-tanggal`, jadi dilewati |
| `Judul kolom nama tidak dikenali` | Beri kolom nama tempat judul yang memuat kata "Nama", atau susun kolom sesuai posisi A–D |
| `Channel '...' tidak ditemukan` | Periksa handle atau ID channel. URL lama `youtube.com/c/...` tidak didukung; pakai handle |
| `argument --channel: expected at least one argument` | PowerShell membuang `@nama` tanpa tanda kutip. Tulis tanpa `@` atau dengan tanda kutip: `--channel '@nama'` |
| `File cache ... rusak` | Perbaiki file itu, atau hapus/ganti namanya untuk mulai dari awal |
| `YouTube memblokir permintaan transkrip` | YouTube membatasi IP Anda. Coba lagi nanti; transkrip yang sudah diambil tetap tersimpan |

## Catatan

- **Cek Shorts** memakai cara tidak resmi: script membuka
  `youtube.com/shorts/<ID>` (Shorts membalas langsung, video biasa dialihkan ke
  `/watch`). Kalau cara ini gagal, video berdurasi 60 detik atau kurang dianggap
  Shorts. YouTube bisa mengubah perilaku ini sewaktu-waktu.
- **Transkrip** diambil lewat paket `youtube-transcript-api`, bukan lewat API
  resmi, jadi bisa berhenti bekerja kalau YouTube berubah.
- **Data pribadi:** hasil scraping memuat nama dan ID channel penulis komentar.
  File hasil (`*.xlsx`, `*.csv`) dan folder `cache/` sudah dikecualikan di
  `.gitignore`, jadi jangan dipaksa masuk ke repo publik.
- Penggunaan data tunduk pada
  [YouTube API Services Terms of Service](https://developers.google.com/youtube/terms/api-services-terms-of-service).
