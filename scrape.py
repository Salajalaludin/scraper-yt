#!/usr/bin/env python3
"""
Scrape YouTube untuk daftar tempat wisata (maks. 5 video per tempat).

Per video   : judul, channel, tanggal upload, views, like, jumlah komentar, subscriber,
              durasi, kategori YouTube, deskripsi, tag, bahasa, kualitas, subtitle, topik,
              thumbnail, made for kids, lisensi, lokasi rekam, data channel (handle, total
              views, jumlah video, tanggal dibuat, negara, deskripsi), status video dan
              komentar, serta tanggal scrape
Per komentar: penulis, isi, like, tanggal, tanggal diedit, jumlah balasan,
              dan isi balasan-balasannya
Opsional    : transkrip/subtitle video (--ambil-transkrip, tidak memakai kuota API)

Cara pakai:
    pip install requests openpyxl
    Tulis 1 atau beberapa API key di file .env (satu folder dengan scrape.py):
        YOUTUBE_API_KEY=ISI_API_KEY_ANDA
      atau beberapa key sekaligus (otomatis pindah saat kuota habis):
        YOUTUBE_API_KEY_1=KEY_PERTAMA
        YOUTUBE_API_KEY_2=KEY_KEDUA
      (bisa juga dipisah koma: YOUTUBE_API_KEYS=KEY_1,KEY_2)
    python scrape.py --dry-run      # perkiraan kebutuhan kuota, tanpa memanggil API
    python scrape.py

    --api-key juga bisa dipakai (1 key, dipisah koma, atau diulang beberapa kali),
    tapi key-nya akan tersimpan di riwayat terminal.
    Lihat semua opsi dengan: python scrape.py --help

Input: --input file .xlsx/.csv/.tsv (kolom No, Nama Wisata, Kab/Kota, Kategori, dan
opsional kolom "Kata Kunci"), file .txt (satu kata kunci per baris), atau ketik langsung
dengan --kata-kunci "Pantai Anyer" "Curug Lalay".

Hasil: hasil_youtube.xlsx (sheet "Video", "Komentar", dan "Transkrip" kalau diminta).
Format lain lewat --format: csv, tsv, json, jsonl, atau beberapa sekaligus (xlsx,csv).

Satu video hanya dipakai untuk satu tempat wisata. Kalau sebuah video muncul di
pencarian beberapa tempat, video itu masuk ke tempat yang urutannya paling atas
di file input, dan tempat lain memakai hasil pencarian berikutnya sebagai gantinya.
Video yang ternyata privat/terhapus, atau tersaring (--skip-shorts, --min-durasi),
juga diganti hasil pencarian berikutnya.

Kalau kuota harian habis, jalankan lagi besok dengan perintah yang sama. Hasil
pencarian dan komentar yang sudah diambil disimpan di folder cache, jadi tidak
diambil ulang. Selama hasilnya belum lengkap, file disimpan sebagai
hasil_youtube_belum_lengkap.xlsx supaya hasil lengkap yang lama tidak tertimpa.
"""
import argparse
import csv
import io
import json
import math
import os
import re
import sys
import time
from collections import Counter
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from types import SimpleNamespace

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

API = "https://www.googleapis.com/youtube/v3/"
KARAKTER_ILEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
DURASI = re.compile(r"P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$")
POLA_KEY = re.compile(r"(?i)\b(key=)[^&\s'\"]+")

# search.list selalu 100 unit berapa pun maxResults-nya (maks. 50), jadi selalu minta 50.
# Hasil cadangan dipakai untuk mengganti video yang duplikat antar tempat, privat/terhapus,
# atau tersaring (Shorts/durasi), dan sudah cukup kalau nanti --max-video dinaikkan.
HASIL_PENCARIAN = 50
# Hasil pencarian di cache dianggap cukup kalau ada minimal --max-video + sekian kandidat
CADANGAN_PENCARIAN = 5
BIAYA_KUOTA = {"search": 100}  # endpoint lain 1 unit per request
KUOTA_HARIAN = 10_000
# Kuota dihitung per proyek Google Cloud, bukan per key: beberapa key dari proyek yang sama
# berbagi jatah yang sama, jadi jatahnya tidak dikalikan jumlah key.
KET_JATAH = (f"jatah harian default {KUOTA_HARIAN:,} unit per proyek Google Cloud"
             .replace(",", "."))

# Error yang kemungkinan hilang kalau dicoba lagi nanti (bukan error permanen)
ERROR_SEMENTARA = {"network", "retry"}
ERROR_KUOTA = {"quotaExceeded", "dailyLimitExceeded"}
ERROR_RETRY = {"rateLimitExceeded", "userRateLimitExceeded", "backendError"}
# Error konfigurasi/autentikasi: tidak akan hilang walau dicoba lagi, jadi program berhenti.
# Google menaruh alasannya di errors[].reason (format lama) atau details[].reason (baru).
ERROR_FATAL = {
    "keyInvalid", "keyExpired", "accessNotConfigured", "ipRefererBlocked",
    "API_KEY_INVALID", "API_KEY_EXPIRED", "SERVICE_DISABLED", "API_KEY_SERVICE_BLOCKED",
    "API_KEY_HTTP_REFERRER_BLOCKED", "API_KEY_IP_ADDRESS_BLOCKED",
    "API_KEY_ANDROID_APP_BLOCKED", "API_KEY_IOS_APP_BLOCKED",
}
PETUNJUK_FATAL = [
    ({"keyInvalid", "API_KEY_INVALID"},
     "API key tidak valid. Periksa YOUTUBE_API_KEY / YOUTUBE_API_KEYS / YOUTUBE_API_KEY_1..N "
     "di file .env (atau --api-key)."),
    ({"keyExpired", "API_KEY_EXPIRED"},
     "API key sudah kedaluwarsa. Buat key baru di Google Cloud Console."),
    ({"accessNotConfigured", "SERVICE_DISABLED"},
     "YouTube Data API v3 belum diaktifkan di proyek Google Cloud pemilik key ini."),
]
PETUNJUK_FATAL_LAIN = ("API key diblokir oleh pembatasan key (IP/referrer/aplikasi/API). "
                       "Periksa 'Application restrictions' dan 'API restrictions' key ini "
                       "di Google Cloud Console.")
# Error komentar yang permanen: dicatat sebagai status, tidak dicoba ulang di run berikutnya
STATUS_KOMENTAR_PERMANEN = {
    "commentsDisabled": "Dinonaktifkan",
    "videoNotFound": "Video Tidak Ditemukan",
    "forbidden": "Tidak Diizinkan",
}

MAKS_KARAKTER_SEL = 32_767       # batas keras isi satu sel Excel
MAKS_BARIS_SHEET = 1_048_576     # batas baris satu sheet Excel (termasuk header)
TANDA_TERPOTONG = " ...[terpotong]"
DURASI_MAKS_SHORTS = 180         # Shorts maks. 3 menit; video lebih panjang pasti bukan Shorts
AMBANG_KOMENTAR_BESAR = 5_000    # peringatan kalau --max-komentar -1 bertemu video seramai ini
PANJANG_BAGIAN_TRANSKRIP = 30_000

# Judul kolom (huruf kecil) yang dikenali di file input
JUDUL_KATA_KUNCI = {"kata kunci", "kata_kunci", "katakunci", "keyword", "keywords", "query"}
JUDUL_SATU_KOLOM = JUDUL_KATA_KUNCI | {"nama", "nama wisata", "nama tempat", "tempat wisata"}

# Format output. xlsx dan json: satu file berisi semua sheet; lainnya: satu file per sheet.
FORMAT_OUTPUT = ("xlsx", "csv", "tsv", "json", "jsonl")
FORMAT_SATU_FILE = {"xlsx", "json"}

KOLOM_WISATA = ["No", "Nama Wisata", "Kab/Kota", "Kategori", "Kata Kunci"]
KOLOM_VIDEO = KOLOM_WISATA + [
    "Status", "Urutan", "Video ID", "URL", "Judul", "Nama Channel", "Tanggal Upload (UTC)",
    "Jumlah Views", "Jumlah Like", "Jumlah Komentar", "Status Komentar",
    "Komentar Terambil", "Balasan Terambil", "Jumlah Subscriber",
    "Durasi (detik)", "Durasi", "Kategori YouTube", "Deskripsi", "Tag",
    "Bahasa Video", "Bahasa Audio", "Kualitas", "Ada Subtitle", "Topik",
    "Thumbnail", "Made for Kids", "Lisensi", "Lokasi Rekam (lat, long)",
    "Channel ID", "Handle Channel", "Total Views Channel", "Jumlah Video Channel",
    "Tanggal Channel Dibuat (UTC)", "Negara Channel", "Deskripsi Channel",
    "Tanggal Scrape (UTC)", "Tanggal Scrape Komentar (UTC)",
]
KOLOM_KOMENTAR = [
    "No", "Nama Wisata", "Video ID", "Judul Video", "Jenis", "ID Komentar",
    "ID Komentar Induk", "Penulis", "ID Channel Penulis", "Isi Komentar",
    "Jumlah Like Komentar", "Jumlah Balasan", "Tanggal Komentar (UTC)",
    "Tanggal Diedit (UTC)",
]
KOLOM_TRANSKRIP = ["No", "Nama Wisata", "Video ID", "Judul Video", "Bahasa",
                   "Otomatis", "Bagian", "Transkrip"]
LEBAR_KOLOM = {
    "Nama Wisata": 28, "Kab/Kota": 18, "Kategori": 16, "Kata Kunci": 34, "Status": 20,
    "Video ID": 14, "URL": 44, "Judul": 50, "Judul Video": 50, "Nama Channel": 24,
    "Tanggal Upload (UTC)": 20, "Status Komentar": 20, "Deskripsi": 60, "Tag": 40,
    "Topik": 30, "Thumbnail": 44, "Lokasi Rekam (lat, long)": 22, "Channel ID": 26,
    "Deskripsi Channel": 50, "Penulis": 24, "ID Channel Penulis": 26, "ID Komentar": 28,
    "ID Komentar Induk": 28, "Isi Komentar": 80, "Tanggal Komentar (UTC)": 20,
    "Tanggal Diedit (UTC)": 20, "Tanggal Scrape (UTC)": 20,
    "Tanggal Scrape Komentar (UTC)": 20, "Status Transkrip": 22, "Transkrip": 100,
}

# Satu koneksi dipakai ulang (HTTP keep-alive): jauh lebih cepat untuk ribuan request
SESI = requests.Session()


class QuotaHabis(Exception):
    pass


class ApiError(Exception):
    def __init__(self, reason, message):
        super().__init__(f"{reason}: {message}")
        self.reason = reason


class KonfigurasiSalah(Exception):
    """API key/proyek bermasalah (key salah, API belum aktif, key diblokir)."""

    def __init__(self, reasons, message):
        petunjuk = next((p for kode, p in PETUNJUK_FATAL if kode & reasons),
                        PETUNJUK_FATAL_LAIN)
        super().__init__(f"{petunjuk}\n  Pesan dari Google: {message} "
                         f"[{', '.join(sorted(reasons)) or '-'}]")


class KeyTidakTersedia(QuotaHabis):
    """Tidak ada key yang bisa dipakai lagi: sebagian habis kuota, sisanya bermasalah."""


def alasan_berhenti(e):
    """Teks penyebab berhenti mengambil data, untuk pesan di tiap langkah."""
    if isinstance(e, KeyTidakTersedia):
        return ("Tidak ada API key yang bisa dipakai lagi (sebagian habis kuota, sisanya "
                "bermasalah)")
    return "Kuota harian habis"


class PengelolaKey:
    """Kelola 1 atau lebih API key; otomatis beralih key saat kuota habis."""

    def __init__(self, keys):
        self.keys = list(dict.fromkeys(k.strip() for k in keys if k and k.strip()))
        self.indeks = 0
        self.status = ["aktif"] * len(self.keys)  # aktif | kuota_habis | bermasalah
        self.pesan_masalah = {}  # idx -> pesan error
        self.kuota = [Counter() for _ in self.keys]

    @property
    def banyak(self):
        return len(self.keys) > 1

    def label(self, idx=None):
        i = self.indeks if idx is None else idx
        return f"Key #{i + 1}/{len(self.keys)}" if self.banyak else "API key"

    def aktif(self):
        while self.indeks < len(self.keys) and self.status[self.indeks] != "aktif":
            self.indeks += 1
        if self.indeks >= len(self.keys):
            return None, None
        return self.indeks, self.keys[self.indeks]

    def catat_kuota(self, idx, endpoint):
        self.kuota[idx][endpoint] += BIAYA_KUOTA.get(endpoint, 1)

    def total_kuota(self):
        total = Counter()
        for c in self.kuota:
            total.update(c)
        return total

    def tandai_habis(self, idx):
        self.status[idx] = "kuota_habis"
        return self._pindah(idx, "kuota harian habis")

    def tandai_bermasalah(self, idx, err):
        self.status[idx] = "bermasalah"
        self.pesan_masalah[idx] = str(err)
        return self._pindah(idx, f"bermasalah ({err})")

    def _pindah(self, idx_lama, alasan):
        berikut, _ = self.aktif()
        if berikut is not None:
            print(f"! {self.label(idx_lama)} {alasan}; beralih ke {self.label(berikut)}...")
            return True
        return False

    def semua_bermasalah(self):
        return bool(self.keys) and all(s == "bermasalah" for s in self.status)


# ---------------------------------------------------------------------------
# Utilitas
# ---------------------------------------------------------------------------

def muat_env(*paths):
    """Baca KEY=VALUE dari file .env ke os.environ, tanpa menimpa env yang sudah ada."""
    for path in dict.fromkeys(os.path.abspath(p) for p in paths):
        if not os.path.isfile(path):
            continue
        with open(path, encoding="utf-8-sig") as f:
            for baris in f:
                baris = baris.strip()
                if not baris or baris.startswith("#") or "=" not in baris:
                    continue
                kunci, _, nilai = baris.partition("=")
                kunci = kunci.strip()
                if kunci.startswith("export "):
                    kunci = kunci[len("export "):].strip()
                nilai = nilai.strip()
                if len(nilai) >= 2 and nilai[0] == nilai[-1] and nilai[0] in "\"'":
                    nilai = nilai[1:-1]
                else:
                    nilai = nilai.split(" #", 1)[0].strip()  # komentar di akhir baris
                if kunci and kunci not in os.environ:
                    os.environ[kunci] = nilai


def pecah_keys(nilai):
    """Pecah daftar API key yang dipisah koma, titik koma, atau baris baru."""
    return [k.strip() for k in re.split(r"[,;\r\n]+", str(nilai or "")) if k.strip()]


def kumpulkan_api_keys(arg_keys):
    """Kumpulkan 1 atau lebih API key dari CLI (--api-key) atau env/.env.

    Mendukung:
      - CLI : --api-key KEY1 | --api-key KEY1,KEY2 | --api-key KEY1 --api-key KEY2
      - Env : YOUTUBE_API_KEY, YOUTUBE_API_KEYS (bisa 1 key atau dipisah koma),
              serta YOUTUBE_API_KEY_1, YOUTUBE_API_KEY_2, ... (urut berdasarkan angka)
    """
    if arg_keys:
        kandidat = [k for item in arg_keys for k in pecah_keys(item)]
    else:
        kandidat = pecah_keys(os.environ.get("YOUTUBE_API_KEYS"))
        kandidat += pecah_keys(os.environ.get("YOUTUBE_API_KEY"))
        bernomor = []
        for nama, nilai in os.environ.items():
            m = re.fullmatch(r"YOUTUBE_API_KEY_(\d+)", nama)
            if m and nilai.strip():
                bernomor.append((int(m.group(1)), nilai))
        for _, nilai in sorted(bernomor):
            kandidat += pecah_keys(nilai)
    return list(dict.fromkeys(kandidat))


def samarkan(teks, keys=None):
    """Sembunyikan API key dari teks (pesan error bisa memuat URL lengkap ?key=...)."""
    teks = POLA_KEY.sub(r"\1***", str(teks))
    if isinstance(keys, str):
        keys = [keys]
    for k in keys or ():
        if k:
            teks = teks.replace(k, "***")
    return teks


def baca_error(r):
    """Ambil (reason utama, semua reason, pesan) dari respons error Google API."""
    try:
        err = r.json()["error"]
        reasons = [e.get("reason", "") for e in err.get("errors") or [] if isinstance(e, dict)]
        reasons += [d.get("reason", "") for d in err.get("details") or []
                    if isinstance(d, dict)]
        message = str(err.get("message", ""))
    except (ValueError, KeyError, TypeError, AttributeError):
        return "", set(), r.text[:200]
    return next((x for x in reasons if x), ""), set(filter(None, reasons)), message


def lama_tunggu(r, percobaan):
    """Lama jeda sebelum retry: ikuti header Retry-After kalau ada (maks. 120 detik)."""
    nilai = (r.headers.get("Retry-After") or "").strip()
    detik = None
    if nilai:
        try:
            detik = float(nilai)
        except ValueError:
            try:
                detik = (parsedate_to_datetime(nilai)
                         - datetime.now(timezone.utc)).total_seconds()
            except (TypeError, ValueError, IndexError):
                pass
    if detik is None:
        detik = 2 ** percobaan
    return min(max(detik, 1), 120)


def api_get(endpoint, keys, **params):
    """Panggil YouTube Data API v3, dengan retry sementara dan rotasi API key."""
    pool = keys if isinstance(keys, PengelolaKey) else PengelolaKey([keys])
    maks_percobaan = 4
    while True:
        idx, key = pool.aktif()
        if key is None:
            raise QuotaHabis("Semua API key sudah habis kuotanya.")
        req_params = {**params, "key": key}
        gagal_terakhir = ""
        pindah_key = False
        for percobaan in range(maks_percobaan):
            masih_bisa = percobaan < maks_percobaan - 1
            try:
                r = SESI.get(API + endpoint, params=req_params, timeout=30)
            except requests.RequestException as e:
                gagal_terakhir = samarkan(e, pool.keys)
                if not masih_bisa:
                    # "from None": traceback exception asli (yang memuat URL + key) tidak ikut tampil
                    raise ApiError("network", gagal_terakhir) from None
                time.sleep(2 ** percobaan)
                continue
            if r.status_code == 200:
                pool.catat_kuota(idx, endpoint)
                return r.json()
            reason, semua, message = baca_error(r)
            message = samarkan(message, pool.keys)
            if semua & ERROR_KUOTA:
                if pool.tandai_habis(idx):
                    pindah_key = True
                    break
                raise QuotaHabis(message)
            if "API key not valid" in message:
                semua.add("API_KEY_INVALID")
            if semua & ERROR_FATAL:
                err = KonfigurasiSalah(semua, message)
                if pool.tandai_bermasalah(idx, err):
                    pindah_key = True
                    break
                if pool.semua_bermasalah():
                    raise err
                # Ada key sebelumnya yang sempat terpakai lalu habis kuota, sementara key terakhir
                # bermasalah: beri peringatan dan hentikan pengambilan seperti kuota habis supaya
                # data yang sudah didapat tetap tersimpan ke file _belum_lengkap.
                print(f"! {pool.label(idx)} bermasalah: {err}")
                raise KeyTidakTersedia(str(err))
            if r.status_code == 429 or r.status_code >= 500 or semua & ERROR_RETRY:
                # Request yang gagal pun memakan kuota (minimal 1 unit) menurut Google
                pool.catat_kuota(idx, endpoint)
                gagal_terakhir = f"HTTP {r.status_code} {reason} {message}".strip()
                if masih_bisa:
                    time.sleep(lama_tunggu(r, percobaan))
                continue
            # Error permintaan lain (mis. commentsDisabled, videoNotFound) tetap dihitung kuota
            pool.catat_kuota(idx, endpoint)
            raise ApiError(reason or str(r.status_code), message)
        if pindah_key:
            continue
        raise ApiError("retry", f"gagal setelah {maks_percobaan} percobaan ({endpoint}): "
                                f"{gagal_terakhir}")


def rapikan(teks):
    return re.sub(r"\s+", " ", str(teks or "")).strip()


def bersih(teks):
    """Buang karakter kontrol yang tidak bisa disimpan di Excel."""
    return KARAKTER_ILEGAL.sub("", teks) if isinstance(teks, str) else teks


def panjang_excel(teks):
    """Panjang teks menurut Excel (UTF-16, emoji dihitung 2)."""
    return len(teks.encode("utf-16-le")) // 2


def batasi_sel(teks):
    """Potong teks yang melebihi batas sel Excel. Mengembalikan (teks, dipotong?)."""
    if len(teks) * 2 <= MAKS_KARAKTER_SEL or panjang_excel(teks) <= MAKS_KARAKTER_SEL:
        return teks, False
    batas = MAKS_KARAKTER_SEL - len(TANDA_TERPOTONG)
    teks = teks[:batas]
    while panjang_excel(teks) > batas:
        teks = teks[:-(panjang_excel(teks) - batas)]
    return teks + TANDA_TERPOTONG, True


def angka(nilai):
    return int(nilai) if nilai is not None else None


def tanggal(iso):
    return iso.replace("T", " ").replace("Z", "") if iso else None


def sekarang_utc():
    return datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")


def ya_tidak(nilai):
    if nilai is None:
        return None
    return "Ya" if nilai in (True, "true") else "Tidak"


def ribuan(n):
    return f"{n:,}".replace(",", ".")


def durasi_detik(iso):
    m = DURASI.match(iso or "")
    if not m or not any(m.groups()):
        return None
    h, j, mnt, d = (int(x or 0) for x in m.groups())
    return h * 86400 + j * 3600 + mnt * 60 + d


def durasi_teks(detik):
    if detik is None:
        return None
    j, sisa = divmod(detik, 3600)
    return f"{j}:{sisa // 60:02d}:{sisa % 60:02d}"


def potong(daftar, n=50):
    for i in range(0, len(daftar), n):
        yield daftar[i:i + n]


def buat_folder_untuk(path):
    folder = os.path.dirname(path)
    if folder:
        os.makedirs(folder, exist_ok=True)


def tulis_json(path, data):
    """Tulis lewat file sementara, supaya file lama tidak rusak kalau program terhenti."""
    buat_folder_untuk(path)
    sementara = path + ".tmp"
    with open(sementara, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    os.replace(sementara, path)


def baca_json(path, nama):
    """Baca file cache JSON (dict). Berhenti dengan pesan jelas kalau file rusak."""
    if not os.path.exists(path):
        return {}
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            raise ValueError("isi file bukan objek JSON {...}")
    except (ValueError, UnicodeDecodeError) as e:
        sys.exit(f"File {nama} rusak dan tidak bisa dibaca: {path}\n  ({e})\n"
                 "Perbaiki file itu, atau ganti namanya/hapus untuk mulai dari awal "
                 "(isinya akan diambil ulang dan memakai kuota lagi).")
    return data


def baca_jsonl(path):
    """Baca file cache JSONL (satu objek JSON per baris)."""
    if not os.path.exists(path):
        return []
    with open(path, encoding="utf-8") as f:
        isi = f.read()
    hasil = []
    for baris in isi.splitlines():
        try:
            d = json.loads(baris)
        except ValueError:
            continue  # baris terpotong, misalnya karena program dihentikan paksa
        if isinstance(d, dict):
            hasil.append(d)
    if isi and not isi.endswith("\n"):
        with open(path, "a", encoding="utf-8") as f:
            f.write("\n")  # supaya baris berikutnya tidak tersambung ke baris yang terpotong
    return hasil


def tambah_jsonl(path, data):
    buat_folder_untuk(path)
    with open(path, "a", encoding="utf-8") as f:
        f.write(json.dumps(data, ensure_ascii=False) + "\n")


# ---------------------------------------------------------------------------
# Input & pencarian
# ---------------------------------------------------------------------------

def kosong(nilai):
    return nilai is None or str(nilai).strip() == ""


def dari_kata_kunci(daftar):
    """Daftar kata kunci (dari .txt / --kata-kunci) -> daftar tempat. Dipakai apa adanya."""
    hasil = []
    for k in dict.fromkeys(rapikan(x) for x in daftar):
        if k and not k.startswith("#"):
            hasil.append({"no": len(hasil) + 1, "nama": k, "lokasi": "", "kategori": "",
                          "kata_kunci": k})
    return hasil


def dari_tabel(baris_baris):
    """Baris tabel (Excel/CSV) -> daftar tempat.

    Baris pertama adalah judul kolom. Kolom dibaca berdasarkan posisi: A No, B Nama Wisata,
    C Kab/Kota, D Kategori. Kalau ada kolom berjudul "Kata Kunci" (atau "Keyword"), isinya
    dipakai apa adanya sebagai kata kunci pencarian. Tabel yang hanya punya satu kolom
    dianggap daftar kata kunci.
    """
    rapi = []
    for b in baris_baris:
        b = list(b or [])
        while b and kosong(b[-1]):
            b.pop()
        if b:
            rapi.append(b)
    if not rapi:
        return []
    judul = [rapikan(x).lower() for x in rapi[0]]
    if max(len(b) for b in rapi) == 1:
        isi = rapi[1:] if judul[0] in JUDUL_SATU_KOLOM else rapi
        return dari_kata_kunci(b[0] for b in isi)

    i_kk = next((i for i, j in enumerate(judul) if j in JUDUL_KATA_KUNCI), None)

    def sel(b, i):
        return "" if i == i_kk or len(b) <= i or kosong(b[i]) else rapikan(b[i])

    hasil = []
    for b in rapi[1:]:
        kk = rapikan(b[i_kk]) if i_kk is not None and len(b) > i_kk else ""
        nama = sel(b, 1) or kk
        if not nama:
            continue
        no = b[0] if i_kk != 0 and not kosong(b[0]) else len(hasil) + 1
        hasil.append({"no": no, "nama": nama, "lokasi": sel(b, 2), "kategori": sel(b, 3),
                      "kata_kunci": kk})
    return hasil


def baca_teks(path):
    """Baca file teks; dukung UTF-8 (dengan/tanpa BOM) dan ANSI Windows dari Excel."""
    with open(path, "rb") as f:
        data = f.read()
    for enc in ("utf-8-sig", "cp1252"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            pass
    return data.decode("latin-1")


def baca_wisata(path):
    """Baca daftar tempat/kata kunci dari .xlsx/.xlsm, .csv/.tsv, atau .txt."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            return dari_tabel(wb.active.iter_rows(values_only=True))
        finally:
            wb.close()  # mode read_only membiarkan file tetap terbuka sampai ditutup
    if ext in (".csv", ".tsv"):
        teks = baca_teks(path)
        if ext == ".tsv":
            pemisah = "\t"
        else:
            try:  # CSV dari Excel berbahasa Indonesia biasanya memakai ";"
                pemisah = csv.Sniffer().sniff(teks[:5000], delimiters=",;\t|").delimiter
            except csv.Error:
                pemisah = ","
        return dari_tabel(csv.reader(io.StringIO(teks), delimiter=pemisah))
    if ext == ".txt":
        return dari_kata_kunci(baca_teks(path).splitlines())
    sys.exit(f"Format input {ext or '(tanpa ekstensi)'} tidak didukung. Pakai .xlsx, .csv, "
             ".tsv, atau .txt (file .xls lama: simpan ulang sebagai .xlsx).")


def kata_kunci(w, wilayah):
    if w.get("kata_kunci"):
        return rapikan(w["kata_kunci"])  # ditulis sendiri oleh pengguna: pakai apa adanya
    q = f"{w['nama']} {w['lokasi']}".replace(",", " ")
    wilayah = rapikan(wilayah)
    if wilayah and wilayah.lower() not in q.lower():
        q += f" {wilayah}"
    return rapikan(q)


def kunci_pencarian(q, urutan, setelah):
    """Kunci cache pencarian. Untuk opsi default sama persis dengan versi lama."""
    if urutan != "relevance":
        q += f" [urutan={urutan}]"
    if setelah:
        q += f" [setelah={setelah}]"
    return q


def cari_di_cache(cache, kunci_q, perlu):
    """Ambil hasil pencarian tersimpan untuk kunci_q yang cukup untuk `perlu` kandidat.

    Kunci cache berbentuk "kata kunci|maxResults", nilainya {"ids": [...], "habis": bool}.
    habis=True berarti YouTube tidak memberi nextPageToken (memang tidak ada hasil lagi),
    jadi hasilnya tetap dipakai walau lebih sedikit dari `perlu`. Format lama (list ID)
    tetap dibaca; karena tidak ada info "habis", dipakai kalau maxResults-nya >= perlu.
    """
    terbaik = None
    for kunci, isi in cache.items():
        teks, _, n = kunci.rpartition("|")
        if teks != kunci_q or not n.isdigit():
            continue
        n = int(n)
        if isinstance(isi, dict):
            ids, habis = isi.get("ids") or [], bool(isi.get("habis"))
        else:
            ids, habis = isi, False
        if (n >= perlu or habis) and (terbaik is None or n > terbaik[0]):
            terbaik = (n, ids)
    return None if terbaik is None else terbaik[1]


def cari_video(a, st, wisata, cache):
    """Langkah 1: cari video per tempat wisata (100 unit kuota per pencarian)."""
    perlu = min(HASIL_PENCARIAN, a.max_video + CADANGAN_PENCARIAN)
    for i, w in enumerate(wisata, 1):
        q = kata_kunci(w, a.wilayah)
        w["q"] = q
        kunci = kunci_pencarian(q, a.urutan_video, a.setelah_tanggal)
        hasil = cari_di_cache(cache, kunci, perlu)
        if hasil is None and not st.quota_habis and not a.dry_run:
            params = dict(part="id", q=q, type="video", maxResults=HASIL_PENCARIAN,
                          regionCode="ID", relevanceLanguage="id", order=a.urutan_video)
            if a.setelah_tanggal:
                params["publishedAfter"] = f"{a.setelah_tanggal}T00:00:00Z"
            try:
                data = api_get("search", st.keys, **params)
            except QuotaHabis as e:
                st.quota_habis = True
                print(f"! {alasan_berhenti(e)} saat pencarian. Jalankan lagi besok (atau "
                      "setelah key diperbaiki); hasil pencarian yang sudah ada tersimpan "
                      "di cache.")
            except ApiError as e:
                print(f"! Pencarian gagal untuk '{q}': {e}")
            else:
                # Kadang API tetap mengembalikan channel/playlist walau type=video
                hasil = [it["id"]["videoId"] for it in data.get("items", [])
                         if it.get("id", {}).get("videoId")]
                cache[f"{kunci}|{HASIL_PENCARIAN}"] = {
                    "ids": hasil, "habis": not data.get("nextPageToken")}
                tulis_json(a.cache, cache)
        w["hasil_cari"] = hasil
        if hasil is not None:
            status = f"{len(hasil)} hasil"
        else:
            status = "perlu dicari (100 unit)" if a.dry_run else "belum dicari"
        print(f"[{i}/{len(wisata)}] {q} -> {status}")


# ---------------------------------------------------------------------------
# Pemilihan & detail video
# ---------------------------------------------------------------------------

def pilih_video(wisata, max_video, detail, dicek, alasan_ditolak, ekstra=0):
    """Pilih maks. max_video video per tempat, dan kembalikan ID yang detailnya perlu dicek.

    Satu video hanya untuk satu tempat: tempat yang lebih atas di file input didahulukan.
    Video yang detailnya belum dicek dianggap layak dulu. Setelah detailnya diambil, fungsi
    ini dipanggil lagi, sehingga video yang ternyata privat/terhapus atau tersaring
    diganti hasil pencarian berikutnya. `ekstra` = jumlah kandidat cadangan per tempat
    yang ikut dicek lebih awal (supaya putaran pengecekan tidak terlalu banyak).
    """
    pemilik, perlu_cek = {}, []
    for w in wisata:
        w["dilewati"] = []
        if w["hasil_cari"] is None:
            w["video_ids"] = None
            continue
        pilihan, tambahan, ada_belum_dicek = [], 0, False
        for vid in dict.fromkeys(w["hasil_cari"]):
            if len(pilihan) >= max_video:
                if not ada_belum_dicek or tambahan >= ekstra:
                    break
                if vid not in dicek and vid not in pemilik:
                    perlu_cek.append(vid)
                    tambahan += 1
                continue
            if vid in pemilik:
                w["dilewati"].append((vid, "duplikat", f"sudah dipakai '{pemilik[vid]}'"))
                continue
            if vid in dicek:
                if vid not in detail:
                    w["dilewati"].append((vid, "tidak tersedia", "privat/terhapus"))
                    continue
                alasan = alasan_ditolak(detail[vid])
                if alasan:
                    w["dilewati"].append((vid, "tersaring", alasan))
                    continue
            else:
                perlu_cek.append(vid)
                ada_belum_dicek = True
            pemilik[vid] = w["nama"]
            pilihan.append(vid)
        w["video_ids"] = pilihan
    return list(dict.fromkeys(perlu_cek))


def adalah_shorts(vid, detik, cache, sementara=None):
    """Cek apakah video adalah YouTube Shorts (tanpa kuota API).

    youtube.com/shorts/ID membalas 200 untuk Shorts dan redirect ke /watch untuk video
    biasa. Kalau tidak bisa dicek (jaringan/halaman consent), tebak dari durasi <= 60 detik.
    """
    if detik is None or detik > DURASI_MAKS_SHORTS:
        return False
    if vid in cache:
        return cache[vid]
    if sementara is not None and vid in sementara:
        return sementara[vid]
    hasil = None
    try:
        r = SESI.head(f"https://www.youtube.com/shorts/{vid}", allow_redirects=False,
                      timeout=15)
        if r.status_code == 200:
            hasil = True
        elif r.is_redirect and "/watch" in r.headers.get("Location", ""):
            hasil = False
    except requests.RequestException:
        pass
    if hasil is None:
        tebakan = detik <= 60
        if sementara is not None:
            sementara[vid] = tebakan
        return tebakan
    cache[vid] = hasil
    return hasil


def ambil_detail_video(a, st, wisata):
    """Langkah 2: pilih video dan ambil detailnya (1 unit per 50 video)."""
    detail, dicek = {}, set()
    cache_shorts = baca_json(a.cache_shorts, "cache Shorts") if a.skip_shorts else {}
    shorts_sementara = {}
    jumlah_shorts_awal = len(cache_shorts)

    def alasan_ditolak(v):
        detik = durasi_detik(v.get("contentDetails", {}).get("duration"))
        if a.min_durasi and (detik is None or detik < a.min_durasi):
            return f"durasi {durasi_teks(detik) or '?'} < {a.min_durasi} detik"
        if a.skip_shorts and adalah_shorts(v["id"], detik, cache_shorts, shorts_sementara):
            return "YouTube Shorts"
        return None

    ekstra = CADANGAN_PENCARIAN if (a.skip_shorts or a.min_durasi) else 0
    bisa_ambil = not st.quota_habis
    try:
        while True:
            perlu_cek = pilih_video(wisata, a.max_video, detail, dicek, alasan_ditolak, ekstra)
            if not perlu_cek or not bisa_ambil:
                break
            try:
                for grup in potong(perlu_cek):
                    data = api_get(
                        "videos", st.keys, id=",".join(grup), maxResults=50,
                        part="snippet,statistics,contentDetails,topicDetails,status,recordingDetails")
                    for it in data.get("items", []):
                        detail[it["id"]] = it
                    dicek.update(grup)
            except QuotaHabis as e:
                st.quota_habis = True
                bisa_ambil = False
                print(f"! {alasan_berhenti(e)} saat mengambil detail video.")
            except ApiError as e:
                bisa_ambil = False
                print(f"! Detail video gagal diambil: {e}")
            # kembali ke atas: pilihan dihitung ulang dengan detail terbaru
    finally:
        if a.skip_shorts and len(cache_shorts) != jumlah_shorts_awal:
            tulis_json(a.cache_shorts, cache_shorts)

    dilewati = Counter()
    for w in wisata:
        for vid, jenis, alasan in w["dilewati"]:
            dilewati[jenis] += 1
            print(f"  - {vid} dilewati untuk '{w['nama']}' ({alasan})")
        ids = w["video_ids"]
        if ids is not None and w["hasil_cari"] and len(ids) < a.max_video:
            print(f"  Catatan: '{w['nama']}' hanya mendapat {len(ids)} dari {a.max_video} "
                  "video (kandidat hasil pencarian sudah habis)")

    terpilih = [v for w in wisata for v in (w["video_ids"] or [])]
    belum = [v for v in terpilih if v not in dicek]
    if belum:
        st.belum_lengkap.append(f"detail {len(belum)} video belum diambil")

    nama_kategori = {}
    if detail and not st.quota_habis:
        try:
            data = api_get("videoCategories", st.keys, part="snippet", regionCode="ID")
            nama_kategori = {it["id"]: it["snippet"]["title"] for it in data.get("items", [])}
        except QuotaHabis as e:
            st.quota_habis = True
            print(f"! {alasan_berhenti(e)} saat mengambil nama kategori YouTube.")
        except ApiError as e:
            print(f"! Nama kategori YouTube gagal diambil: {e}")
    if detail and not nama_kategori:
        st.belum_lengkap.append("nama kategori YouTube belum diambil")

    video = {v: detail[v] for v in terpilih if v in detail}
    return video, nama_kategori, dilewati


def ambil_channel(a, st, video):
    """Langkah 3: data channel (1 unit per 50 channel)."""
    channel_ids = list(dict.fromkeys(v["snippet"]["channelId"] for v in video.values()))
    channel = {}
    if channel_ids and not st.quota_habis:
        try:
            for grup in potong(channel_ids):
                data = api_get("channels", st.keys, part="snippet,statistics",
                               id=",".join(grup), maxResults=50)
                for it in data.get("items", []):
                    channel[it["id"]] = it
        except QuotaHabis as e:
            st.quota_habis = True
            print(f"! {alasan_berhenti(e)} saat mengambil data channel.")
            st.belum_lengkap.append("data channel belum lengkap")
        except ApiError as e:
            print(f"! Data channel gagal diambil: {e}")
            st.belum_lengkap.append("data channel belum lengkap")
    elif channel_ids:
        st.belum_lengkap.append("data channel belum diambil")
    return channel


# ---------------------------------------------------------------------------
# Komentar
# ---------------------------------------------------------------------------

def baris_komentar_dari(item, jenis, jumlah_balasan=None):
    s = item["snippet"]
    return [
        jenis, item["id"], s.get("parentId"), s.get("authorDisplayName"),
        (s.get("authorChannelId") or {}).get("value"), s.get("textOriginal"),
        angka(s.get("likeCount")), jumlah_balasan, tanggal(s.get("publishedAt")),
        tanggal(s.get("updatedAt")) if s.get("updatedAt") != s.get("publishedAt") else None,
    ]


def ambil_balasan(key, id_induk, batas=None):
    """Ambil balasan sebuah komentar (1 unit per 100 balasan). batas=None berarti semua."""
    hasil, token, dilihat = [], None, set()
    while batas is None or len(hasil) < batas:
        params = dict(part="snippet", parentId=id_induk, textFormat="plainText",
                      maxResults=100 if batas is None else min(100, batas - len(hasil)))
        if token:
            params["pageToken"] = token
        data = api_get("comments", key, **params)
        items = data.get("items", [])
        hasil.extend(items)
        token = data.get("nextPageToken")
        # Jaga-jaga kalau API memberi halaman kosong/token berulang: jangan loop selamanya
        if not token or not items:
            break
        if token in dilihat:
            print(f"  ! Token halaman berulang untuk balasan {id_induk}; berhenti di sini")
            break
        dilihat.add(token)
    return hasil if batas is None else hasil[:batas]


def ambil_komentar(key, vid, batas, urutan, max_balasan):
    """Ambil komentar utama (dan balasannya) untuk satu video.

    batas/max_balasan = None berarti semua. Mengembalikan (baris, lengkap, status).
    lengkap=False berarti ada error sementara, jadi hasilnya tidak boleh disimpan ke cache
    dan video ini perlu diambil ulang nanti. Error permanen (komentar dinonaktifkan, video
    hilang, tidak diizinkan) dicatat sebagai status dan dianggap lengkap.
    QuotaHabis tidak ditangkap di sini, supaya komentar yang terpotong tidak terpakai.
    """
    tanpa_balasan = max_balasan == 0
    bagian = "snippet" if tanpa_balasan else "snippet,replies"
    daftar, utama, token, lengkap, dilihat = [], 0, None, True, set()
    try:
        while batas is None or utama < batas:
            params = dict(part=bagian, videoId=vid, textFormat="plainText", order=urutan,
                          maxResults=100 if batas is None else min(100, batas - utama))
            if token:
                params["pageToken"] = token
            data = api_get("commentThreads", key, **params)
            items = data.get("items", [])
            for it in items:
                total_balasan = angka(it["snippet"].get("totalReplyCount")) or 0
                induk = it["snippet"]["topLevelComment"]
                daftar.append(baris_komentar_dari(induk, "Komentar", total_balasan))
                utama += 1
                if tanpa_balasan or not total_balasan:
                    continue
                # commentThreads hanya menyertakan maks. 5 balasan; sisanya diambil terpisah.
                # totalReplyCount ikut menghitung balasan spam/terhapus, jadi kalau total <= 5
                # dan sebagian balasan sudah ada, memanggil comments.list hampir pasti sia-sia.
                balasan = it.get("replies", {}).get("comments", [])
                target = total_balasan if max_balasan is None else min(total_balasan,
                                                                       max_balasan)
                if len(balasan) < target and not (total_balasan <= 5 and balasan):
                    try:
                        balasan = ambil_balasan(key, induk["id"], max_balasan)
                    except ApiError as e:
                        print(f"  ! Balasan untuk komentar {induk['id']} gagal diambil ({e}); "
                              f"dipakai {len(balasan)} dari {total_balasan} balasan")
                        if e.reason in ERROR_SEMENTARA:
                            lengkap = False
                balasan = sorted(balasan, key=lambda b: b["snippet"].get("publishedAt", ""))
                if max_balasan is not None:
                    balasan = balasan[:max_balasan]
                daftar.extend(baris_komentar_dari(b, "Balasan") for b in balasan)
            token = data.get("nextPageToken")
            # Jaga-jaga kalau API memberi halaman kosong/token berulang: jangan loop selamanya
            if not token or not items:
                break
            if token in dilihat:
                print(f"  ! Token halaman berulang untuk komentar video {vid}; berhenti di sini")
                break
            dilihat.add(token)
    except ApiError as e:
        status = STATUS_KOMENTAR_PERMANEN.get(e.reason)
        if status:
            if e.reason != "commentsDisabled":
                print(f"  ! Komentar video {vid}: {status} ({e.reason}); dicatat dan tidak "
                      "dicoba ulang di run berikutnya")
            return daftar, True, status
        print(f"! Komentar gagal untuk video {vid}: {e}")
        return daftar, False, "Belum Diambil"
    return daftar, lengkap, "Diambil" if daftar else "Kosong"


def opsi_komentar(a):
    """Kunci opsi di cache komentar (formatnya sama dengan versi lama untuk opsi lama)."""
    opsi = (f"{a.max_komentar}|{a.urutan_komentar}|"
            f"{'tanpa' if a.max_balasan == 0 else 'dengan'}-balasan")
    if a.max_balasan > 0:
        opsi += f"|maks-balasan={a.max_balasan}"
    return opsi


def baca_cache_komentar(path):
    """Cache komentar: satu baris JSON per video yang komentarnya sudah lengkap diambil."""
    hasil = {}
    for d in baca_jsonl(path):
        try:
            komentar = d["komentar"]
            hasil[(d["video"], d["opsi"])] = {
                "komentar": komentar,
                "status": d.get("status") or ("Diambil" if komentar else "Kosong"),
                "diambil": d.get("diambil"),
            }
        except (KeyError, TypeError):
            continue
    return hasil


def ambil_semua_komentar(a, st, video):
    """Langkah 4: komentar (1 unit per 100 komentar) dan balasannya.

    Komentar yang sudah lengkap diambil disimpan per video di cache, jadi tidak diambil
    ulang di run berikutnya. Mengembalikan (komentar, status): vid -> baris, dan
    vid -> (status komentar, waktu scrape komentar).
    """
    komentar, status = {}, {}
    if a.max_komentar == 0:
        return komentar, {vid: ("Tidak Diminta", None) for vid in video}
    if not video:
        return komentar, status
    batas = None if a.max_komentar < 0 else a.max_komentar
    max_balasan = None if a.max_balasan < 0 else a.max_balasan
    opsi = opsi_komentar(a)
    cache_komentar = baca_cache_komentar(a.cache_komentar)

    # Perkiraan kuota untuk video yang belum di cache (komentarCount sudah termasuk balasan)
    perlu = [(vid, int(v["statistics"]["commentCount"])) for vid, v in video.items()
             if (vid, opsi) not in cache_komentar
             and v.get("statistics", {}).get("commentCount") not in (None, "0")]
    perkiraan = sum(math.ceil(min(n, batas or n) / 100) for _, n in perlu)
    if perlu:
        print(f"Komentar: {len(perlu)} video perlu diambil, perkiraan ~{ribuan(perkiraan)} "
              "unit kuota atau lebih (tiap komentar dengan > 5 balasan butuh +1 unit)")

    dari_cache, dilewati, gagal = 0, 0, []
    for n, (vid, v) in enumerate(video.items(), 1):
        tersimpan = cache_komentar.get((vid, opsi))
        if tersimpan is not None:
            komentar[vid] = tersimpan["komentar"]
            status[vid] = (tersimpan["status"], tersimpan["diambil"])
            dari_cache += 1
            continue
        # Dari statistik videos.list: tanpa commentCount = komentar dinonaktifkan,
        # "0" = belum ada komentar. Tidak perlu memanggil commentThreads (hemat kuota).
        jumlah = v.get("statistics", {}).get("commentCount")
        if jumlah in (None, "0"):
            status[vid] = ("Dinonaktifkan" if jumlah is None else "Kosong", st.waktu)
            dilewati += 1
            continue
        if st.quota_habis:
            gagal.append(vid)
            continue
        if batas is None and int(jumlah) >= AMBANG_KOMENTAR_BESAR:
            print(f"! Video {vid} punya {ribuan(int(jumlah))} komentar (>= ~"
                  f"{ribuan(math.ceil(int(jumlah) / 100))} unit kuota). Kalau kuota habis di "
                  "tengah video, komentar video ini dibuang; pertimbangkan --max-komentar "
                  "dan/atau --max-balasan.")
        try:
            baris, lengkap, st_komentar = ambil_komentar(
                st.keys, vid, batas, a.urutan_komentar, max_balasan)
        except QuotaHabis as e:
            st.quota_habis = True
            print(f"! {alasan_berhenti(e)} saat mengambil komentar. Komentar video "
                  f"{vid} yang baru terambil sebagian dibuang.")
            gagal.append(vid)
            continue
        if not lengkap:
            # Tidak dipakai supaya komentar yang terpotong tidak terlihat lengkap
            gagal.append(vid)
            continue
        waktu = sekarang_utc()
        komentar[vid] = baris
        status[vid] = (st_komentar, waktu)
        tambah_jsonl(a.cache_komentar, {"video": vid, "opsi": opsi, "komentar": baris,
                                        "status": st_komentar, "diambil": waktu})
        print(f"komentar {n}/{len(video)}: {vid} -> {len(baris)} baris ({st_komentar})")
    print(f"Komentar: {dari_cache} video dari cache, {len(komentar) - dari_cache} video baru "
          f"diambil, {dilewati} video dilewati (0 komentar/dinonaktifkan), "
          f"{len(gagal)} video belum")
    if gagal:
        st.belum_lengkap.append(f"komentar {len(gagal)} video belum diambil "
                                f"({', '.join(gagal[:5])}{', ...' if len(gagal) > 5 else ''})")
    return komentar, status


# ---------------------------------------------------------------------------
# Transkrip (opsional, lewat youtube-transcript-api: 0 kuota YouTube Data API)
# ---------------------------------------------------------------------------

def ambil_transkrip(vid, bahasa):
    """Ambil transkrip (manual atau otomatis) satu video. Mengembalikan (data, permanen)."""
    import youtube_transcript_api as yta

    def kelas(*nama):
        return tuple(getattr(yta, n) for n in nama if hasattr(yta, n))

    tidak_ada = kelas("TranscriptsDisabled", "NoTranscriptFound")
    tidak_tersedia = kelas("VideoUnavailable", "VideoUnplayable", "AgeRestricted",
                           "InvalidVideoId")
    try:
        api = yta.YouTubeTranscriptApi()
        daftar = (api.list(vid) if hasattr(api, "list")
                  else yta.YouTubeTranscriptApi.list_transcripts(vid))  # versi < 1.0
        try:
            tr = daftar.find_transcript(bahasa)
        except tidak_ada:
            tr = next(iter(daftar), None)  # bahasa lain pun dipakai daripada tidak ada
        if tr is None:
            return {"status": "Tidak Ada"}, True
        potongan = tr.fetch()
    except tidak_ada:
        return {"status": "Tidak Ada"}, True
    except tidak_tersedia as e:
        return {"status": f"Tidak Tersedia ({type(e).__name__})"}, True
    except Exception as e:  # noqa: BLE001 - jenis error library ini banyak dan berubah-ubah
        nama = type(e).__name__
        return {"status": f"Gagal ({nama})",
                "diblokir": nama in ("RequestBlocked", "IpBlocked")}, False
    teks = rapikan(" ".join(s["text"] if isinstance(s, dict) else s.text for s in potongan))
    return {"status": "Diambil", "bahasa": tr.language_code,
            "otomatis": bool(tr.is_generated), "teks": teks}, True


def ambil_semua_transkrip(a, st, video):
    """Langkah 4b: transkrip semua video terpilih (disimpan di cache per video)."""
    kunci_bahasa = ",".join(a.bahasa_transkrip)
    cache = {d["video"]: d for d in baca_jsonl(a.cache_transkrip)
             if "video" in d and d.get("bahasa_diminta") == kunci_bahasa}
    hasil, gagal, diblokir = {}, [], False
    for n, vid in enumerate(video, 1):
        if vid in cache:
            hasil[vid] = cache[vid]
            continue
        if diblokir:
            gagal.append(vid)
            continue
        data, permanen = ambil_transkrip(vid, a.bahasa_transkrip)
        if not permanen:
            gagal.append(vid)
            print(f"! Transkrip video {vid}: {data['status']}")
            if data.get("diblokir"):
                diblokir = True
                print("! YouTube memblokir permintaan transkrip dari IP ini; sisanya "
                      "dicoba lagi di run berikutnya.")
            continue
        data.update(video=vid, bahasa_diminta=kunci_bahasa, diambil=sekarang_utc())
        hasil[vid] = data
        tambah_jsonl(a.cache_transkrip, data)
        print(f"transkrip {n}/{len(video)}: {vid} -> {data['status']}")
        time.sleep(0.5)  # pelan-pelan supaya tidak diblokir YouTube
    if gagal:
        st.belum_lengkap.append(f"transkrip {len(gagal)} video belum diambil")
    return hasil


# ---------------------------------------------------------------------------
# Output
# ---------------------------------------------------------------------------

def susun_baris(a, st, wisata, video, nama_kategori, channel, komentar, status_komentar,
                transkrip):
    """Langkah 5: susun baris sheet Video (dict per kolom), Komentar, dan Transkrip."""
    baris_video, baris_komentar, baris_transkrip = [], [], []
    for w in wisata:
        awal = {"No": w["no"], "Nama Wisata": w["nama"], "Kab/Kota": w["lokasi"],
                "Kategori": w["kategori"], "Kata Kunci": w["q"]}
        ids = w["video_ids"]
        if not ids:
            if ids is None:
                status = "Belum Dicari"
            elif not w["hasil_cari"]:
                status = "Tidak Ditemukan"
            else:
                status = "Tidak Ada Video Tersisa"  # semua kandidat duplikat/tersaring/hilang
            baris_video.append({**awal, "Status": status})
            continue
        for urut, vid in enumerate(ids, 1):
            d = {**awal, "Urutan": urut, "Video ID": vid,
                 "URL": f"https://www.youtube.com/watch?v={vid}"}
            baris_video.append(d)
            v = video.get(vid)
            if not v:
                d["Status"] = "Detail Belum Diambil"
                continue
            sn, stat = v["snippet"], v.get("statistics", {})
            cd, sts = v.get("contentDetails", {}), v.get("status", {})
            ch = channel.get(sn.get("channelId"), {})
            ch_sn, ch_st = ch.get("snippet", {}), ch.get("statistics", {})
            detik = durasi_detik(cd.get("duration"))
            topik = [t.rsplit("/", 1)[-1].replace("_", " ")
                     for t in v.get("topicDetails", {}).get("topicCategories", [])]
            lokasi = v.get("recordingDetails", {}).get("location") or {}
            thumbs = sn.get("thumbnails", {})
            thumb = thumbs.get("maxres") or thumbs.get("high") or thumbs.get("default") or {}
            kom = komentar.get(vid)
            st_kom, waktu_kom = status_komentar.get(vid, ("Belum Diambil", None))
            d.update({
                "Status": "OK", "Judul": sn.get("title"), "Nama Channel": sn.get("channelTitle"),
                "Tanggal Upload (UTC)": tanggal(sn.get("publishedAt")),
                "Jumlah Views": angka(stat.get("viewCount")),
                "Jumlah Like": angka(stat.get("likeCount")),
                "Jumlah Komentar": angka(stat.get("commentCount")),
                "Status Komentar": st_kom,
                "Komentar Terambil": (sum(1 for k in kom if k[0] == "Komentar")
                                      if kom is not None else
                                      0 if st_kom in ("Kosong", "Dinonaktifkan") else None),
                "Balasan Terambil": (sum(1 for k in kom if k[0] == "Balasan")
                                     if kom is not None else
                                     0 if st_kom in ("Kosong", "Dinonaktifkan") else None),
                "Jumlah Subscriber": (None if ch_st.get("hiddenSubscriberCount")
                                      else angka(ch_st.get("subscriberCount"))),
                "Durasi (detik)": detik, "Durasi": durasi_teks(detik),
                "Kategori YouTube": nama_kategori.get(sn.get("categoryId"),
                                                      sn.get("categoryId")),
                "Deskripsi": sn.get("description"),
                "Tag": ", ".join(sn.get("tags", [])) or None,
                "Bahasa Video": sn.get("defaultLanguage"),
                "Bahasa Audio": sn.get("defaultAudioLanguage"),
                "Kualitas": (cd.get("definition") or "").upper() or None,
                "Ada Subtitle": ya_tidak(cd.get("caption")),
                "Topik": ", ".join(topik) or None, "Thumbnail": thumb.get("url"),
                "Made for Kids": ya_tidak(sts.get("madeForKids")),
                "Lisensi": sts.get("license"),
                "Lokasi Rekam (lat, long)": (f"{lokasi['latitude']}, {lokasi['longitude']}"
                                             if "latitude" in lokasi else None),
                "Channel ID": sn.get("channelId"), "Handle Channel": ch_sn.get("customUrl"),
                "Total Views Channel": angka(ch_st.get("viewCount")),
                "Jumlah Video Channel": angka(ch_st.get("videoCount")),
                "Tanggal Channel Dibuat (UTC)": tanggal(ch_sn.get("publishedAt")),
                "Negara Channel": ch_sn.get("country"),
                "Deskripsi Channel": ch_sn.get("description"),
                "Tanggal Scrape (UTC)": st.waktu,
                "Tanggal Scrape Komentar (UTC)": waktu_kom,
            })
            for k in kom or []:
                baris_komentar.append([w["no"], w["nama"], vid, sn.get("title"), *k])
            if a.ambil_transkrip:
                tr = transkrip.get(vid)
                d["Status Transkrip"] = tr["status"] if tr else "Belum Diambil"
                if tr and tr.get("status") == "Diambil":
                    teks = tr.get("teks") or ""
                    bagian = list(potong(teks, PANJANG_BAGIAN_TRANSKRIP)) or [""]
                    for i, isi in enumerate(bagian, 1):
                        baris_transkrip.append([
                            w["no"], w["nama"], vid, sn.get("title"), tr.get("bahasa"),
                            ya_tidak(tr.get("otomatis")), f"{i}/{len(bagian)}", isi])
    return baris_video, baris_komentar, baris_transkrip


def lebar_kolom(nama):
    return LEBAR_KOLOM.get(nama, min(max(len(nama) + 2, 10), 24))


def tulis_sheet(ws, kolom, daftar_baris):
    """Tulis satu sheet (mode write-only, hemat memori). Mengembalikan jumlah sel terpotong."""
    # Mode write-only: ukuran sheet, freeze panes, dan lebar kolom harus diatur sebelum
    # baris pertama. Ukuran sheet (<dimension>) tidak ditulis openpyxl di mode ini; tanpa itu
    # pembaca mode read-only (openpyxl/pandas) mendapat baris yang panjangnya tidak sama.
    ref = f"A1:{get_column_letter(len(kolom))}{len(daftar_baris) + 1}"
    ws.calculate_dimension = lambda: ref
    ws.freeze_panes = "A2"
    for i, nama in enumerate(kolom, 1):
        ws.column_dimensions[get_column_letter(i)].width = lebar_kolom(nama)
    tebal = Font(bold=True)
    header = []
    for nama in kolom:
        sel = WriteOnlyCell(ws, value=nama)
        sel.font = tebal
        header.append(sel)
    ws.append(header)
    terpotong = 0
    for baris in daftar_baris:
        isi = []
        for nilai in baris:
            if isinstance(nilai, str):
                nilai, dipotong = batasi_sel(bersih(nilai))
                terpotong += dipotong
                if nilai.startswith("="):
                    # Teks yang diawali "=" harus tetap teks, bukan dianggap rumus oleh Excel
                    sel = WriteOnlyCell(ws, value=nilai)
                    sel.data_type = "s"
                    nilai = sel
            isi.append(nilai)
        ws.append(isi)
    ws.auto_filter.ref = ref
    return terpotong


def ganti_file(sementara, path):
    """Pindahkan file sementara ke path. Kalau path sedang dibuka, simpan dengan nama lain."""
    try:
        os.replace(sementara, path)
        return path
    except PermissionError:
        # Biasanya karena file sedang dibuka di Excel
        akar, ext = os.path.splitext(path)
        lain = f"{akar}_{time.strftime('%Y%m%d_%H%M%S')}{ext}"
        os.replace(sementara, lain)
        print(f"! {path} tidak bisa ditimpa (sedang dibuka di Excel?), "
              f"hasil disimpan ke {lain}")
        return lain


def simpan_xlsx(path, lembar):
    """Simpan ke Excel dan kembalikan path file yang benar-benar ditulis."""
    wb = Workbook(write_only=True)
    terpotong = 0
    for nama, kolom, daftar in lembar:
        # Satu sheet maks. 1.048.576 baris; kelebihannya pindah ke sheet "Nama (2)", dst.
        bagian = list(potong(daftar, MAKS_BARIS_SHEET - 1)) or [[]]
        for i, isi in enumerate(bagian):
            ws = wb.create_sheet(nama if i == 0 else f"{nama} ({i + 1})")
            terpotong += tulis_sheet(ws, kolom, isi)
    if terpotong:
        print(f"Catatan: {terpotong} sel lebih dari {ribuan(MAKS_KARAKTER_SEL)} karakter "
              "(batas Excel) dipotong di file .xlsx; pakai --format csv untuk teks utuh.")
    buat_folder_untuk(path)
    sementara = path + ".tmp"
    wb.save(sementara)
    return ganti_file(sementara, path)


def tulis_lewat_sementara(path, tulis):
    """Tulis file lewat file sementara (tulis(f) mengisi isinya), lalu ganti file lama."""
    buat_folder_untuk(path)
    sementara = path + ".tmp"
    with open(sementara, "w", newline="", encoding="utf-8-sig" if path.endswith(
            (".csv", ".tsv")) else "utf-8") as f:
        tulis(f)
    return ganti_file(sementara, path)


def simpan_tabel_teks(path, kolom, daftar, pemisah):
    """CSV/TSV (UTF-8 BOM supaya aman dibuka Excel)."""
    def tulis(f):
        w = csv.writer(f, delimiter=pemisah)
        w.writerow(kolom)
        w.writerows([bersih(x) for x in baris] for baris in daftar)
    return tulis_lewat_sementara(path, tulis)


def simpan_jsonl(path, kolom, daftar):
    """JSON Lines: satu objek {kolom: nilai} per baris."""
    def tulis(f):
        for baris in daftar:
            f.write(json.dumps(dict(zip(kolom, baris)), ensure_ascii=False, default=str)
                    + "\n")
    return tulis_lewat_sementara(path, tulis)


def simpan_json(path, lembar):
    """Satu file JSON: {"Video": [{kolom: nilai}, ...], "Komentar": [...], ...}."""
    def tulis(f):
        json.dump({nama: [dict(zip(kolom, b)) for b in daftar] for nama, kolom, daftar in lembar},
                  f, ensure_ascii=False, indent=1, default=str)
    return tulis_lewat_sementara(path, tulis)


def akar_output(output, belum_lengkap):
    """Nama file output tanpa ekstensi (ekstensi di --output diabaikan)."""
    akar = os.path.splitext(output)[0]
    return akar + "_belum_lengkap" if belum_lengkap else akar


def path_output(akar, fmt, sheet=None):
    if fmt in FORMAT_SATU_FILE:
        return f"{akar}.{fmt}"
    return f"{akar}_{sheet.lower()}.{fmt}"


def simpan_semua(formats, akar, lembar):
    """Tulis hasil ke semua format yang diminta. Mengembalikan daftar file yang ditulis."""
    ditulis = []
    for fmt in formats:
        if fmt == "xlsx":
            ditulis.append(simpan_xlsx(path_output(akar, fmt), lembar))
        elif fmt == "json":
            ditulis.append(simpan_json(path_output(akar, fmt), lembar))
        else:
            for nama, kolom, daftar in lembar:
                path = path_output(akar, fmt, nama)
                if fmt == "jsonl":
                    ditulis.append(simpan_jsonl(path, kolom, daftar))
                else:
                    ditulis.append(simpan_tabel_teks(path, kolom, daftar,
                                                     "\t" if fmt == "tsv" else ","))
    return ditulis


def file_output(a, belum_lengkap):
    """Daftar file yang akan ditulis untuk format yang dipilih."""
    akar = akar_output(a.output, belum_lengkap)
    sheets = ["Video", "Komentar"] + (["Transkrip"] if a.ambil_transkrip else [])
    return [path_output(akar, fmt, s) for fmt in a.format
            for s in ([None] if fmt in FORMAT_SATU_FILE else sheets)]


# ---------------------------------------------------------------------------
# Kuota
# ---------------------------------------------------------------------------

def cetak_kuota(pool):
    total_counter = pool.total_kuota()
    total = sum(total_counter.values())
    if not total and not pool.pesan_masalah:
        return
    if total:
        rincian = ", ".join(f"{k} {ribuan(v)}" for k, v in total_counter.most_common())
        print(f"Perkiraan kuota terpakai run ini: {ribuan(total)} unit ({rincian}); "
              f"{KET_JATAH}")
    if pool.banyak:
        bagian = []
        label_status = {"aktif": "aktif", "kuota_habis": "kuota habis",
                        "bermasalah": "bermasalah"}
        for i, (st_k, c) in enumerate(zip(pool.status, pool.kuota)):
            u = sum(c.values())
            if u or st_k != "aktif":
                bagian.append(f"Key #{i + 1}: {ribuan(u)} unit ({label_status[st_k]})")
        if bagian:
            print("  Rincian per key: " + " | ".join(bagian))


def perkiraan_kuota(a, wisata):
    """--dry-run: perkiraan kebutuhan kuota dari cache yang ada, tanpa memanggil API."""
    belum_cari = sum(1 for w in wisata if w["hasil_cari"] is None)
    pilih_video(wisata, a.max_video, {}, set(), lambda v: None)
    ids = [v for w in wisata for v in (w["video_ids"] or [])]
    n_video = len(ids) + belum_cari * a.max_video
    unit_detail = math.ceil(n_video / 50) + (1 if n_video else 0)
    unit_channel = math.ceil(n_video / 50)
    unit_komentar = 0
    if a.max_komentar != 0:
        opsi = opsi_komentar(a)
        cache_komentar = baca_cache_komentar(a.cache_komentar)
        unit_komentar = (sum(1 for v in ids if (v, opsi) not in cache_komentar)
                         + belum_cari * a.max_video)
    total = belum_cari * 100 + unit_detail + unit_channel + unit_komentar
    print("\nPerkiraan kebutuhan kuota (dry run, tidak ada API yang dipanggil):")
    print(f"  Pencarian    : {belum_cari} tempat x 100 = {ribuan(belum_cari * 100)} unit "
          f"({len(wisata) - belum_cari} tempat sudah ada di cache)")
    print(f"  Detail video : ~{unit_detail} unit (1 unit per 50 video + kategori; bisa "
          "bertambah sedikit untuk mengganti video yang tersaring/terhapus)")
    print(f"  Data channel : maks. ~{unit_channel} unit")
    if a.max_komentar != 0:
        print(f"  Komentar     : ~{ribuan(unit_komentar)} unit (sekitar 1 unit per video yang "
              "belum di cache; video tanpa komentar 0 unit, video ramai 1 unit per 100 "
              "komentar + 1 unit per komentar dengan > 5 balasan)")
    if a.ambil_transkrip:
        print("  Transkrip    : 0 unit (tidak memakai YouTube Data API)")
    print(f"  Total        : ~{ribuan(total)} unit (minimal); {KET_JATAH}")
    if a.max_komentar < 0:
        print("  Catatan: --max-komentar -1 mengambil SEMUA komentar; satu video viral bisa "
              "menghabiskan ribuan unit. Batasi dengan --max-komentar / --max-balasan.")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def baca_format(nilai, output):
    """--format -> daftar format. Kosong: ikuti ekstensi --output, atau xlsx."""
    if not nilai:
        ext = os.path.splitext(output)[1].lower().lstrip(".")
        return [ext if ext in FORMAT_OUTPUT else "xlsx"]
    hasil = []
    for x in re.split(r"[,;\s]+", nilai.lower()):
        if x == "keduanya":
            hasil += ["xlsx", "csv"]
        elif x == "semua":
            hasil += FORMAT_OUTPUT
        elif x in FORMAT_OUTPUT:
            hasil.append(x)
        elif x:
            sys.exit(f"Format output '{x}' tidak dikenal. Pilihan: {', '.join(FORMAT_OUTPUT)}, "
                     "keduanya, semua.")
    return list(dict.fromkeys(hasil)) or ["xlsx"]


def baca_argumen():
    p = argparse.ArgumentParser(description="Scrape YouTube untuk daftar tempat wisata")
    p.add_argument("--api-key", action="append", metavar="KEY",
                   help="API key YouTube Data API v3 (bisa 1 key, dipisah koma, atau diulang "
                        "beberapa kali). Lebih aman ditulis di file .env sebagai "
                        "YOUTUBE_API_KEY=... atau YOUTUBE_API_KEY_1=..., YOUTUBE_API_KEY_2=... "
                        "(atau YOUTUBE_API_KEYS=k1,k2)")
    p.add_argument("--input", default="Data Nama Wisata.xlsx",
                   help="daftar wisata/kata kunci: .xlsx, .csv, .tsv, atau .txt "
                        "(satu kata kunci per baris)")
    p.add_argument("--kata-kunci", action="extend", nargs="+", metavar="TEKS",
                   help='ketik kata kunci langsung (dipakai apa adanya, --input diabaikan), '
                        'mis. --kata-kunci "Pantai Anyer" "Curug Lalay"')
    p.add_argument("--output", default="hasil_youtube.xlsx",
                   help="nama file hasil; ekstensinya menentukan format kalau --format "
                        "tidak diisi")
    p.add_argument("--format",
                   help="format hasil, bisa lebih dari satu dipisah koma: "
                        f"{', '.join(FORMAT_OUTPUT)}, keduanya (= xlsx,csv), atau semua. "
                        "Default: dari ekstensi --output, atau xlsx")
    p.add_argument("--dry-run", action="store_true",
                   help="hanya hitung perkiraan kebutuhan kuota, tanpa memanggil API")

    g = p.add_argument_group("pencarian video")
    g.add_argument("--wilayah", default="",
                   help="ditambahkan ke kata kunci otomatis dari tabel kalau belum ada, mis. "
                        "--wilayah Banten (default: kosong). Pakai nilai yang sama dengan run "
                        "sebelumnya supaya cache pencarian tetap terpakai")
    g.add_argument("--max-video", type=int, default=5, help="maks. video per tempat wisata")
    g.add_argument("--urutan-video", choices=["relevance", "viewCount", "date"],
                   default="relevance", help="urutan hasil pencarian YouTube")
    g.add_argument("--setelah-tanggal", metavar="YYYY-MM-DD",
                   help="hanya video yang diupload sejak tanggal ini")
    g.add_argument("--skip-shorts", action="store_true",
                   help="lewati YouTube Shorts (diganti hasil pencarian berikutnya)")
    g.add_argument("--min-durasi", type=int, default=0, metavar="DETIK",
                   help="lewati video yang lebih pendek dari sekian detik")

    k = p.add_argument_group("komentar")
    k.add_argument("--max-komentar", type=int, default=-1,
                   help="maks. komentar utama per video (-1 = semua, 0 = tanpa komentar)")
    k.add_argument("--urutan-komentar", choices=["relevance", "time"], default="relevance",
                   help="relevance = komentar teratas, time = komentar terbaru")
    k.add_argument("--max-balasan", type=int, default=-1,
                   help="maks. balasan per komentar (-1 = semua, 0 = tanpa balasan)")
    k.add_argument("--tanpa-balasan", action="store_true", help="sama dengan --max-balasan 0")

    t = p.add_argument_group("transkrip (opsional, 0 kuota API)")
    t.add_argument("--ambil-transkrip", action="store_true",
                   help="ambil transkrip/subtitle video ke sheet Transkrip "
                        "(butuh: pip install youtube-transcript-api)")
    t.add_argument("--bahasa-transkrip", default="id,en",
                   help="urutan bahasa transkrip yang dicari (default: id,en)")

    c = p.add_argument_group("cache")
    c.add_argument("--cache", default=os.path.join("cache", "cache_pencarian.json"),
                   help="file cache hasil pencarian, supaya kuota tidak terpakai dua kali")
    c.add_argument("--cache-komentar",
                   default=os.path.join("cache", "cache_komentar_youtube.jsonl"),
                   help="file cache komentar per video; hapus file ini untuk mengambil "
                        "ulang komentar terbaru")
    c.add_argument("--cache-transkrip",
                   default=os.path.join("cache", "cache_transkrip.jsonl"),
                   help="file cache transkrip per video")
    a = p.parse_args()

    a.api_keys = kumpulkan_api_keys(a.api_key)
    if not a.api_keys and not a.dry_run:
        sys.exit("API key belum diisi. Tulis YOUTUBE_API_KEY=... (atau YOUTUBE_API_KEY_1=..., "
                 "YOUTUBE_API_KEY_2=... / YOUTUBE_API_KEYS=k1,k2) di file .env, atau pakai "
                 "--api-key.")
    if not a.kata_kunci and not os.path.exists(a.input):
        sys.exit(f"File input tidak ditemukan: {a.input}")
    a.format = baca_format(a.format, a.output)
    if not 1 <= a.max_video <= HASIL_PENCARIAN:
        sys.exit(f"--max-video harus antara 1 dan {HASIL_PENCARIAN}.")
    if a.min_durasi < 0 or a.max_komentar < -1 or a.max_balasan < -1:
        sys.exit("--min-durasi minimal 0; --max-komentar dan --max-balasan minimal -1.")
    if a.setelah_tanggal:
        try:
            datetime.strptime(a.setelah_tanggal, "%Y-%m-%d")
        except ValueError:
            sys.exit("--setelah-tanggal harus berformat YYYY-MM-DD, misalnya 2023-01-31.")
    if a.tanpa_balasan:
        a.max_balasan = 0
    a.bahasa_transkrip = [x.strip() for x in a.bahasa_transkrip.split(",") if x.strip()]
    if a.ambil_transkrip:
        try:
            import youtube_transcript_api  # noqa: F401
        except ImportError:
            sys.exit("Opsi --ambil-transkrip butuh paket tambahan: "
                     "pip install youtube-transcript-api")
    a.cache_shorts = os.path.join(os.path.dirname(a.cache), "cache_shorts.json")
    return a


def main():
    for aliran in (sys.stdout, sys.stderr):
        try:
            aliran.reconfigure(errors="replace")  # judul/emoji tidak bikin crash di terminal
        except (AttributeError, ValueError):
            pass
    muat_env(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env"), ".env")
    a = baca_argumen()
    st = SimpleNamespace(
        keys=PengelolaKey(a.api_keys), quota_habis=False, belum_lengkap=[], waktu=sekarang_utc())
    if st.keys.banyak:
        print(f"Menggunakan {len(st.keys.keys)} API key. Catatan: kuota dihitung per proyek "
              "Google Cloud, jadi key dari proyek yang sama berbagi jatah yang sama.")

    if a.kata_kunci:
        wisata, sumber = dari_kata_kunci(a.kata_kunci), "--kata-kunci"
    else:
        wisata, sumber = baca_wisata(a.input), a.input
    if not wisata:
        sys.exit(f"Tidak ada tempat wisata/kata kunci yang bisa dibaca dari {sumber}.")
    print(f"{len(wisata)} tempat wisata/kata kunci dibaca dari {sumber}")
    cache = baca_json(a.cache, "cache pencarian")

    try:
        cari_video(a, st, wisata, cache)
        if a.dry_run:
            perkiraan_kuota(a, wisata)
            return
        belum_dicari = sum(1 for w in wisata if w["hasil_cari"] is None)
        if belum_dicari:
            st.belum_lengkap.append(f"{belum_dicari} tempat wisata belum dicari")

        video, nama_kategori, dilewati = ambil_detail_video(a, st, wisata)
        channel = ambil_channel(a, st, video)
        komentar, status_komentar = ambil_semua_komentar(a, st, video)
        transkrip = ambil_semua_transkrip(a, st, video) if a.ambil_transkrip and video else {}
    except KonfigurasiSalah as e:
        cetak_kuota(st.keys)
        sys.exit(f"\nBERHENTI: {e}\nHasil pencarian dan komentar yang sudah diambil tetap "
                 "tersimpan di cache; jalankan lagi setelah masalahnya diperbaiki.")

    baris_video, baris_komentar, baris_transkrip = susun_baris(
        a, st, wisata, video, nama_kategori, channel, komentar, status_komentar, transkrip)
    kolom_video = KOLOM_VIDEO + (["Status Transkrip"] if a.ambil_transkrip else [])
    lembar = [("Video", kolom_video, [[d.get(k) for k in kolom_video] for d in baris_video]),
              ("Komentar", KOLOM_KOMENTAR, baris_komentar)]
    if a.ambil_transkrip:
        lembar.append(("Transkrip", KOLOM_TRANSKRIP, baris_transkrip))

    # Hasil yang belum lengkap tidak boleh menimpa hasil lengkap dari run sebelumnya
    ditulis = simpan_semua(a.format, akar_output(a.output, bool(st.belum_lengkap)), lembar)

    print(f"\nSelesai: {len(video)} video dan {len(baris_komentar)} baris komentar disimpan ke "
          f"{', '.join(ditulis)}")
    if dilewati:
        print("Video dilewati dan diganti hasil berikutnya: "
              + ", ".join(f"{n} {jenis}" for jenis, n in dilewati.items()))
    cetak_kuota(st.keys)
    if st.keys.pesan_masalah:
        daftar_masalah = ", ".join(st.keys.label(i) for i in sorted(st.keys.pesan_masalah))
        print(f"Catatan: {len(st.keys.pesan_masalah)} API key bermasalah dan dilewati "
              f"({daftar_masalah}). Periksa pengaturannya di Google Cloud Console.")
    if st.belum_lengkap:
        print("Hasil BELUM LENGKAP:")
        for alasan in st.belum_lengkap:
            print(f"  - {alasan}")
        print(f"{', '.join(file_output(a, False))} tidak ditimpa. Jalankan lagi (besok, kalau "
              "kuota habis) dengan perintah yang sama untuk melanjutkan; yang sudah diambil "
              "tidak diambil ulang.")
    else:
        for sisa in file_output(a, True):
            if os.path.exists(sisa):
                print(f"Catatan: {sisa} dari run sebelumnya sudah tidak diperlukan.")


if __name__ == "__main__":
    main()
