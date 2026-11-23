# Scraper YouTube Tempat Wisata

Script Python untuk mengumpulkan video YouTube beserta komentarnya untuk daftar
tempat wisata. Data diambil lewat YouTube Data API v3, lalu disimpan ke Excel
(atau CSV) untuk diolah lebih lanjut, misalnya untuk analisis sentimen atau riset
pariwisata.

Untuk setiap tempat wisata, script mencari video yang relevan (default 5 video),
lalu mengambil:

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

Ada tiga cara memberi daftar yang akan dicari.

**a. Tabel Excel atau CSV** (`.xlsx`, `.csv`, `.tsv`). Default-nya file
`Data Nama Wisata.xlsx`; file lain bisa dipilih dengan `--input`. Baris pertama
adalah judul kolom dan dilewati. Kolom dibaca berdasarkan posisinya:

| Kolom | Isi                    | Contoh       |
|-------|------------------------|--------------|
| A     | Nomor                  | 1            |
| B     | Nama tempat wisata     | Pantai Anyer |
| C     | Kabupaten/kota         | Serang       |
| D     | Kategori (opsional)    | Pantai       |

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
tidak ditambahkan) dan sekaligus menjadi isi kolom "Nama Wisata" di hasil.
Kata kunci yang sama hanya dicari sekali.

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

# Lewati Shorts dan video lama, urutkan berdasarkan jumlah views
python scrape.py --skip-shorts --setelah-tanggal 2023-01-01 --urutan-video viewCount

# Hemat kuota: maks. 200 komentar per video, maks. 20 balasan per komentar
python scrape.py --max-komentar 200 --max-balasan 20

# Ambil transkrip juga, simpan ke semua format
python scrape.py --ambil-transkrip --format semua
```

Daftar lengkap opsi: `python scrape.py --help`.

### Opsi

| Opsi | Default | Keterangan |
|------|---------|------------|
| `--input` | `Data Nama Wisata.xlsx` | Daftar wisata/kata kunci: `.xlsx`, `.csv`, `.tsv`, atau `.txt` |
| `--kata-kunci` | – | Ketik kata kunci langsung; `--input` diabaikan |
| `--output` | `hasil_youtube.xlsx` | Nama file hasil (ekstensinya menentukan format kalau `--format` tidak diisi) |
| `--format` | `xlsx` | `xlsx`, `csv`, `tsv`, `json`, `jsonl`, atau beberapa dipisah koma (`xlsx,csv`); juga `keduanya` (= `xlsx,csv`) dan `semua` |
| `--dry-run` | – | Hanya hitung perkiraan kuota, tanpa memanggil API |
| `--api-key` | dari `.env` | API key (bisa dipisah koma atau diulang) |
| **Pencarian** | | |
| `--wilayah` | kosong | Ditambahkan ke kata kunci otomatis kalau belum ada, mis. `--wilayah Banten` |
| `--max-video` | `5` | Video per tempat wisata (1–50) |
| `--urutan-video` | `relevance` | `relevance`, `viewCount`, atau `date` |
| `--setelah-tanggal` | – | Hanya video yang diupload sejak tanggal ini (`YYYY-MM-DD`) |
| `--skip-shorts` | – | Lewati YouTube Shorts |
| `--min-durasi` | `0` | Lewati video yang lebih pendek dari sekian detik |
| **Komentar** | | |
| `--max-komentar` | `-1` | Komentar utama per video (`-1` = semua, `0` = tanpa komentar) |
| `--urutan-komentar` | `relevance` | `relevance` (teratas) atau `time` (terbaru) |
| `--max-balasan` | `-1` | Balasan per komentar (`-1` = semua, `0` = tanpa balasan) |
| `--tanpa-balasan` | – | Sama dengan `--max-balasan 0` |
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

Sheet `Video` berisi satu baris per video, ditambah satu baris untuk tempat
yang tidak mendapat video. Sheet `Komentar` berisi satu baris per komentar
(`Jenis` = `Komentar`) atau balasan (`Jenis` = `Balasan`).

Kolom **Status** di sheet `Video`:

| Nilai | Arti |
|-------|------|
| `OK` | Data video lengkap |
| `Detail Belum Diambil` | Video terpilih, tapi detailnya belum diambil (biasanya kuota habis) |
| `Belum Dicari` | Tempat ini belum dicari |
| `Tidak Ditemukan` | Pencarian tidak memberi hasil |
| `Tidak Ada Video Tersisa` | Semua hasil pencarian duplikat, tersaring, atau privat/terhapus |

Kolom **Status Komentar**: `Diambil`, `Kosong`, `Dinonaktifkan`,
`Video Tidak Ditemukan`, `Tidak Diizinkan`, `Belum Diambil`, atau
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
| Pencarian video (per tempat wisata) | 100 unit |
| Detail video / data channel | 1 unit per 50 video/channel |
| Komentar | 1 unit per 100 komentar utama |
| Balasan komentar | 1 unit per komentar yang balasannya lebih dari 5 |
| Transkrip, cek Shorts | 0 unit |

Pencarian adalah bagian termahal: 100 tempat wisata saja sudah butuh 10.000 unit
untuk pencarian. Hasil pencarian disimpan di cache, jadi setiap tempat hanya
dicari sekali.

Komentar juga bisa mahal. Dengan default `--max-komentar -1` (semua komentar),
satu video viral bisa menghabiskan ribuan unit. Kalau kuota habis di tengah
sebuah video, komentar video itu dibuang dan diambil ulang di run berikutnya.
Script memberi peringatan untuk video dengan 5.000 komentar atau lebih. Batasi
dengan `--max-komentar` dan `--max-balasan` kalau kuota terbatas.

Di akhir setiap run, script menampilkan perkiraan kuota yang terpakai.

## Melanjutkan run dan cache

Kalau kuota habis atau ada error sementara, hasil disimpan sebagai
`hasil_youtube_belum_lengkap.xlsx`, disertai daftar apa saja yang belum diambil.
Jalankan lagi perintah yang sama (besok, kalau kuota habis). Yang sudah ada di
cache tidak diambil ulang. Setelah semuanya lengkap, hasil disimpan sebagai
`hasil_youtube.xlsx`.

| File cache | Isi | Hapus kalau ingin… |
|------------|-----|--------------------|
| `cache/cache_pencarian.json` | Hasil pencarian per kata kunci | Mencari ulang (memakai 100 unit per tempat) |
| `cache/cache_komentar_youtube.jsonl` | Komentar per video | Mengambil komentar terbaru |
| `cache/cache_transkrip.jsonl` | Transkrip per video | Mengambil ulang transkrip |
| `cache/cache_shorts.json` | Hasil cek Shorts | Mengecek ulang status Shorts |

Detail video dan data channel (views, like, subscriber) selalu diambil ulang di
setiap run, jadi angkanya selalu terbaru. Tanggal pengambilan dicatat di kolom
`Tanggal Scrape (UTC)` dan `Tanggal Scrape Komentar (UTC)`.

Mengganti `--urutan-video` atau `--setelah-tanggal` memicu pencarian baru. Begitu
juga untuk komentar: mengganti `--max-komentar`, `--urutan-komentar`, atau
`--max-balasan` membuat komentar diambil ulang, karena cache disimpan per
kombinasi opsi.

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
