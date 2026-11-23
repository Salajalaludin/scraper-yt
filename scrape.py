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

Input: --input file .xlsx/.csv/.tsv (kolom dikenali dari judulnya: Nama Wisata,
Kab/Kota, Kategori, No, dan opsional "Kata Kunci"), file .txt (satu kata kunci per
baris), atau ketik langsung dengan --kata-kunci "Pantai Anyer" "Curug Lalay".
Tanpa pencarian (jauh lebih hemat kuota): --video URL/ID... atau --channel @handle...

Kenyamanan: --batas-kuota 5000 (berhenti rapi di batas), --workers 4 (komentar paralel),
Ctrl+C menyimpan hasil yang sudah terambil, dan komentar video yang terpotong dilanjutkan
dari checkpoint di run berikutnya.

Rentang waktu (UTC, batas bawah termasuk, batas atas tidak): --setelah-tanggal /
--sebelum-tanggal untuk tanggal upload video (semua mode), dan --komentar-setelah /
--komentar-sebelum untuk tanggal komentar.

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
import threading
import time
from collections import Counter
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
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

# Judul kolom (huruf kecil) yang dikenali di file input. Selain daftar ini, judul yang
# memuat "nama" = nama wisata, "kab"/"kota"/"lokasi" = Kab/Kota, "kategori"/"jenis" = Kategori.
JUDUL_KATA_KUNCI = {"kata kunci", "katakunci", "keyword", "keywords", "query"}
JUDUL_NO = {"no", "nomor", "nomer", "#", "no urut"}
JUDUL_NAMA = {"wisata", "tempat wisata", "objek wisata", "destinasi", "tempat", "name"}

# Mode tanpa pencarian (--video / --channel)
POLA_URL_VIDEO = re.compile(r"(?:[?&]v=|youtu\.be/|/shorts/|/embed/|/live/|/v/)"
                            r"([A-Za-z0-9_-]{11})")
POLA_CHANNEL = [
    (re.compile(r"^(UC[\w-]{22})$"), "id"),
    (re.compile(r"youtube\.com/channel/(UC[\w-]{22})"), "id"),
    (re.compile(r"^(@[\w.\-]+)$"), "forHandle"),
    (re.compile(r"youtube\.com/(@[\w.\-]+)"), "forHandle"),
    (re.compile(r"youtube\.com/user/([\w.\-]+)"), "forUsername"),
    # Handle tanpa "@": di PowerShell, @nama tanpa tanda kutip dibaca sebagai splatting
    # dan hilang sebelum sampai ke Python, jadi nama polos juga diterima.
    (re.compile(r"^([A-Za-z0-9][\w.\-]{2,29})$"), "forHandle"),
]

# Format output. xlsx dan json: satu file berisi semua sheet; lainnya: satu file per sheet.
FORMAT_OUTPUT = ("xlsx", "csv", "tsv", "json", "jsonl")
FORMAT_SATU_FILE = {"xlsx", "json"}

# "Kelompok" = tempat wisata / kata kunci / nama channel / "Video langsung";
# "Jenis Sumber" = asal kelompok itu (lihat JENIS_SUMBER).
KOLOM_KELOMPOK = ["No", "Kelompok", "Jenis Sumber", "Kab/Kota", "Kategori", "Kata Kunci"]
JENIS_SUMBER = {"cari": "Pencarian", "channel": "Channel", "video": "Video"}
KOLOM_VIDEO = KOLOM_KELOMPOK + [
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
    "No", "Kelompok", "Video ID", "Judul Video", "Jenis", "ID Komentar",
    "ID Komentar Induk", "Penulis", "ID Channel Penulis", "Isi Komentar",
    "Jumlah Like Komentar", "Jumlah Balasan", "Tanggal Komentar (UTC)",
    "Tanggal Diedit (UTC)",
]
KOLOM_TRANSKRIP = ["No", "Kelompok", "Video ID", "Judul Video", "Bahasa",
                   "Otomatis", "Bagian", "Transkrip"]
LEBAR_KOLOM = {
    "Kelompok": 28, "Jenis Sumber": 14, "Kab/Kota": 18, "Kategori": 16, "Kata Kunci": 34,
    "Status": 20,
    "Video ID": 14, "URL": 44, "Judul": 50, "Judul Video": 50, "Nama Channel": 24,
    "Tanggal Upload (UTC)": 20, "Status Komentar": 20, "Deskripsi": 60, "Tag": 40,
    "Topik": 30, "Thumbnail": 44, "Lokasi Rekam (lat, long)": 22, "Channel ID": 26,
    "Deskripsi Channel": 50, "Penulis": 24, "ID Channel Penulis": 26, "ID Komentar": 28,
    "ID Komentar Induk": 28, "Isi Komentar": 80, "Tanggal Komentar (UTC)": 20,
    "Tanggal Diedit (UTC)": 20, "Tanggal Scrape (UTC)": 20,
    "Tanggal Scrape Komentar (UTC)": 20, "Status Transkrip": 22, "Transkrip": 100,
}

# Satu koneksi dipakai ulang (HTTP keep-alive): jauh lebih cepat untuk ribuan request.
# Pool koneksi diperbesar supaya cukup untuk beberapa worker (--workers).
SESI = requests.Session()
SESI.mount("https://", requests.adapters.HTTPAdapter(pool_connections=4, pool_maxsize=32))
# Diset saat Ctrl+C / error fatal: worker yang sedang berjalan berhenti di request berikutnya
HENTIKAN = threading.Event()
KUNCI_FILE = threading.Lock()  # tulis cache JSONL dari beberapa worker


class QuotaHabis(Exception):
    pass


class BatasKuotaTercapai(QuotaHabis):
    """Batas --batas-kuota run ini tercapai (kuota proyek sebenarnya masih ada)."""


class Dihentikan(Exception):
    """Request dibatalkan karena program sedang dihentikan (Ctrl+C)."""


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
    if isinstance(e, BatasKuotaTercapai):
        return str(e)
    return "Kuota harian habis"


class PengelolaKey:
    """Kelola 1 atau lebih API key; otomatis beralih key saat kuota habis.

    Aman dipakai beberapa thread sekaligus. `batas` = batas kuota run ini (--batas-kuota);
    0/None berarti tanpa batas.
    """

    def __init__(self, keys, batas=None):
        self.keys = list(dict.fromkeys(k.strip() for k in keys if k and k.strip()))
        self.indeks = 0
        self.status = ["aktif"] * len(self.keys)  # aktif | kuota_habis | bermasalah
        self.pesan_masalah = {}  # idx -> pesan error
        self.kuota = [Counter() for _ in self.keys]
        self.batas = batas or 0
        self.terpakai = 0
        self.lock = threading.RLock()

    @property
    def banyak(self):
        return len(self.keys) > 1

    def label(self, idx=None):
        i = self.indeks if idx is None else idx
        return f"Key #{i + 1}/{len(self.keys)}" if self.banyak else "API key"

    def aktif(self):
        with self.lock:
            while self.indeks < len(self.keys) and self.status[self.indeks] != "aktif":
                self.indeks += 1
            if self.indeks >= len(self.keys):
                return None, None
            return self.indeks, self.keys[self.indeks]

    def cek_batas(self, endpoint):
        """Tolak request kalau biayanya akan melewati --batas-kuota."""
        biaya = BIAYA_KUOTA.get(endpoint, 1)
        with self.lock:
            if self.batas and self.terpakai + biaya > self.batas:
                raise BatasKuotaTercapai(
                    f"Batas kuota run ini tercapai (--batas-kuota {ribuan(self.batas)}; "
                    f"terpakai {ribuan(self.terpakai)}, {endpoint} butuh {biaya} unit)")

    def catat_kuota(self, idx, endpoint):
        with self.lock:
            biaya = BIAYA_KUOTA.get(endpoint, 1)
            self.kuota[idx][endpoint] += biaya
            self.terpakai += biaya

    def total_kuota(self):
        total = Counter()
        with self.lock:
            for c in self.kuota:
                total.update(c)
        return total

    def tandai_habis(self, idx):
        with self.lock:
            if self.status[idx] != "aktif":  # sudah ditandai worker lain
                return self.aktif()[0] is not None
            self.status[idx] = "kuota_habis"
            return self._pindah(idx, "kuota harian habis")

    def tandai_bermasalah(self, idx, err):
        with self.lock:
            if self.status[idx] != "aktif":
                return self.aktif()[0] is not None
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
        with self.lock:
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
            if HENTIKAN.is_set():
                raise Dihentikan()
            pool.cek_batas(endpoint)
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


def dalam_rentang(iso, setelah=None, sebelum=None):
    """True kalau tanggal ISO (mis. 2024-03-05T10:20:30Z) ada di rentang setelah <= t < sebelum.

    Batas berupa YYYY-MM-DD (UTC, tingkat hari): `setelah` inklusif, `sebelum` eksklusif,
    jadi Jan-Jun 2024 = setelah 2024-01-01, sebelum 2024-07-01. Tanggal kosong = di luar
    rentang kalau ada batas.
    """
    if not (setelah or sebelum):
        return True
    if not iso:
        return False
    hari = iso[:10]
    return (not setelah or hari >= setelah) and (not sebelum or hari < sebelum)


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
    baris = json.dumps(data, ensure_ascii=False) + "\n"
    with KUNCI_FILE:
        buat_folder_untuk(path)
        with open(path, "a", encoding="utf-8") as f:
            f.write(baris)


def peta_paralel(fungsi, daftar, workers):
    """Jalankan fungsi(x) untuk tiap x; hasilkan (x, hasil) sesuai urutan selesai.

    workers <= 1: berurutan seperti biasa. Kalau terjadi Ctrl+C/error di thread utama,
    HENTIKAN diset supaya worker berhenti di request berikutnya, lalu ditunggu selesai.
    """
    if workers <= 1:
        for x in daftar:
            yield x, fungsi(x)
        return
    ex = ThreadPoolExecutor(max_workers=workers)
    futures = {ex.submit(fungsi, x): x for x in daftar}
    sisa = set(futures)
    try:
        while sisa:
            # Menunggu dengan timeout pendek: di Windows, menunggu tanpa batas waktu tidak bisa
            # disela Ctrl+C sampai semua worker selesai.
            selesai, sisa = wait(sisa, timeout=0.5, return_when=FIRST_COMPLETED)
            for f in selesai:
                yield futures[f], f.result()
    except BaseException:
        HENTIKAN.set()
        raise
    finally:
        ex.shutdown(wait=True, cancel_futures=True)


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


def jenis_kolom(judul):
    """Tebak isi kolom dari judulnya: no, nama, lokasi, kategori, kata_kunci, atau None."""
    j = re.sub(r"[\s_]+", " ", rapikan(judul).lower()).strip(" :.")
    if j in JUDUL_KATA_KUNCI:
        return "kata_kunci"
    if j in JUDUL_NO:
        return "no"
    # lokasi dicek sebelum nama, supaya "Nama Kab/Kota" tidak dianggap nama wisata
    if any(x in j for x in ("kab", "kota", "lokasi", "daerah", "kecamatan")):
        return "lokasi"
    if any(x in j for x in ("kategori", "jenis", "category", "tipe")):
        return "kategori"
    if "nama" in j or j in JUDUL_NAMA:
        return "nama"
    return None


def dari_tabel(baris_baris):
    """Baris tabel (Excel/CSV) -> daftar tempat.

    Baris pertama adalah judul kolom. Kolom dikenali dari judulnya (mis. "Nama Wisata",
    "Kab/Kota", "Kategori", "No", "Kata Kunci"), jadi urutan kolom bebas. Kalau kolom nama
    tidak dikenali, kolom dibaca berdasarkan posisi: A No, B Nama Wisata, C Kab/Kota,
    D Kategori. Isi kolom "Kata Kunci" dipakai apa adanya sebagai kata kunci pencarian.
    Tabel yang hanya punya satu kolom dianggap daftar kata kunci.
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
    judul = [rapikan(x) for x in rapi[0]]
    if max(len(b) for b in rapi) == 1:
        isi = rapi[1:] if jenis_kolom(judul[0]) in ("kata_kunci", "nama") else rapi
        return dari_kata_kunci(b[0] for b in isi)

    peta = {}
    for i, j in enumerate(judul):
        jenis = jenis_kolom(j)
        if jenis and jenis not in peta:
            peta[jenis] = i
    if "nama" in peta:
        kolom = peta
        nama_kolom = {"no": "No", "nama": "Kelompok (nama)", "lokasi": "Kab/Kota",
                      "kategori": "Kategori", "kata_kunci": "Kata Kunci"}
        print("Kolom input dikenali dari judul: " + ", ".join(
            f"{nama_kolom[k]} = kolom {get_column_letter(i + 1)} ('{judul[i]}')"
            for k, i in sorted(kolom.items(), key=lambda x: x[1])))
    else:
        kolom = {k: i for k, i in (("no", 0), ("nama", 1), ("lokasi", 2), ("kategori", 3))
                 if i != peta.get("kata_kunci")}
        if "kata_kunci" in peta:
            kolom["kata_kunci"] = peta["kata_kunci"]
        print("Judul kolom nama tidak dikenali; kolom dibaca berdasarkan posisi "
              "(A No, B Nama -> Kelompok, C Kab/Kota, D Kategori).")

    def sel(b, jenis):
        i = kolom.get(jenis)
        return "" if i is None or len(b) <= i or kosong(b[i]) else rapikan(b[i])

    hasil = []
    for b in rapi[1:]:
        kk = sel(b, "kata_kunci")
        nama = sel(b, "nama") or kk
        if not nama:
            continue
        i_no = kolom.get("no")
        no = b[i_no] if i_no is not None and len(b) > i_no and not kosong(b[i_no]) \
            else len(hasil) + 1
        hasil.append({"no": no, "nama": nama, "lokasi": sel(b, "lokasi"),
                      "kategori": sel(b, "kategori"), "kata_kunci": kk})
    return hasil


def token_dari(nilai_nilai):
    """Nilai CLI -> token. Nilai yang berupa file .txt/.csv/.tsv dibaca isinya."""
    for x in nilai_nilai:
        if os.path.isfile(x) and os.path.splitext(x)[1].lower() in (".txt", ".csv", ".tsv"):
            yield from (t for t in re.split(r"[\s,;]+", baca_teks(x)) if t)
        else:
            yield x.strip()


def ambil_video_id(teks):
    """ID video dari ID polos atau URL YouTube (watch?v=, youtu.be/, shorts/, embed/, live/)."""
    if re.fullmatch(r"[A-Za-z0-9_-]{11}", teks):
        return teks
    m = POLA_URL_VIDEO.search(teks)
    return m.group(1) if m else None


def jenis_channel(teks):
    """Channel -> (parameter channels.list, nilai): ID UC..., @handle/handle, atau URL."""
    for pola, param in POLA_CHANNEL:
        m = pola.search(teks)
        if m:
            nilai = m.group(1)
            if param == "forHandle" and not nilai.startswith("@"):
                nilai = "@" + nilai
            return param, nilai
    return None


def dari_video(nilai_nilai):
    """--video -> satu kelompok berisi video yang diminta (tanpa pencarian)."""
    ids = []
    for t in token_dari(nilai_nilai):
        vid = ambil_video_id(t)
        if vid:
            ids.append(vid)
        else:
            print(f"! '{t}' bukan URL/ID video YouTube; dilewati")
    ids = list(dict.fromkeys(ids))
    if not ids:
        return []
    return [{"no": 1, "nama": "Video langsung", "lokasi": "", "kategori": "", "kata_kunci": "",
             "jenis": "video", "ids": ids, "maks": len(ids)}]


def dari_channel(nilai_nilai):
    """--channel -> satu kelompok per channel (video terbaru dari playlist uploads)."""
    hasil = []
    for t in dict.fromkeys(token_dari(nilai_nilai)):
        if os.path.splitext(t)[1].lower() in (".txt", ".csv", ".tsv"):
            print(f"! File '{t}' tidak ditemukan; dilewati")
            continue
        if not jenis_channel(t):
            print(f"! '{t}' tidak dikenali sebagai channel (pakai handle, ID UC..., atau URL "
                  "youtube.com/@handle / youtube.com/channel/UC...); dilewati")
            continue
        hasil.append({"no": len(hasil) + 1, "nama": t, "lokasi": "", "kategori": "",
                      "kata_kunci": t, "jenis": "channel", "ref": t})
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


def kunci_pencarian(q, urutan, setelah, sebelum=None):
    """Kunci cache pencarian. Untuk opsi default sama persis dengan versi lama."""
    if urutan != "relevance":
        q += f" [urutan={urutan}]"
    if setelah:
        q += f" [setelah={setelah}]"
    if sebelum:
        q += f" [sebelum={sebelum}]"
    return q


def cari_di_cache(cache, kunci_q, perlu):
    """Ambil hasil pencarian tersimpan untuk kunci_q yang cukup untuk `perlu` kandidat.

    Kunci cache berbentuk "kata kunci|maxResults", nilainya {"ids": [...], "habis": bool}.
    habis=True berarti YouTube tidak memberi nextPageToken (memang tidak ada hasil lagi),
    jadi hasilnya tetap dipakai walau lebih sedikit dari `perlu`. Format lama (list ID)
    tetap dibaca; karena tidak ada info "habis", dipakai kalau maxResults-nya >= perlu.
    """
    isi = entri_cache(cache, kunci_q, perlu)
    return None if isi is None else isi["ids"]


def entri_cache(cache, kunci_q, perlu):
    """Seperti cari_di_cache, tapi mengembalikan seluruh isi entri ({"ids", "habis", ...})."""
    terbaik = None
    for kunci, isi in cache.items():
        teks, _, n = kunci.rpartition("|")
        if teks != kunci_q or not n.isdigit():
            continue
        n = int(n)
        if not isinstance(isi, dict):
            isi = {"ids": isi}
        isi = {**isi, "ids": isi.get("ids") or []}
        if (n >= perlu or isi.get("habis")) and (terbaik is None or n > terbaik[0]):
            terbaik = (n, isi)
    return None if terbaik is None else terbaik[1]


def kunci_channel(ref):
    """Kunci cache channel. Dinormalkan supaya @X, X, dan youtube.com/@X berbagi cache."""
    param, nilai = jenis_channel(ref)
    return f"[channel] {param}={nilai if param == 'id' else nilai.lower()}"


def ambil_upload_channel(st, ref, perlu, setelah=None, sebelum=None):
    """Video terbaru sebuah channel lewat playlist uploads (1 unit + 1 unit per 50 video).

    Dengan rentang tanggal (YYYY-MM-DD, UTC), hanya video dengan setelah <= tanggal upload
    < sebelum yang diambil. Playlist uploads urut dari yang terbaru, jadi pembacaan berhenti
    begitu bertemu video yang lebih tua dari `setelah`.
    """
    param, nilai = jenis_channel(ref)
    data = api_get("channels", st.keys, part="snippet,contentDetails", **{param: nilai})
    items = data.get("items") or []
    if not items:
        print(f"! Channel '{ref}' tidak ditemukan")
        return {"ids": [], "habis": True, "judul": None}
    ch = items[0]
    uploads = ch.get("contentDetails", {}).get("relatedPlaylists", {}).get("uploads")
    ids, token, diperiksa, lewat_batas = [], None, 0, False
    while uploads and len(ids) < perlu:
        params = dict(part="contentDetails", playlistId=uploads, maxResults=50)
        if token:
            params["pageToken"] = token
        try:
            d = api_get("playlistItems", st.keys, **params)
        except ApiError as e:
            if e.reason != "playlistNotFound":  # channel tanpa video
                raise
            token = None
            break
        items = d.get("items", [])
        for it in items:
            cd = it.get("contentDetails", {})
            if not cd.get("videoId"):
                continue
            diperiksa += 1
            if setelah or sebelum:
                tgl = cd.get("videoPublishedAt")
                if not tgl:
                    continue  # privat/terhapus: tanggal upload tidak diketahui
                if setelah and tgl[:10] < setelah:
                    lewat_batas = True  # sisa playlist lebih tua lagi
                    break
                if not dalam_rentang(tgl, setelah, sebelum):
                    continue
            ids.append(cd["videoId"])
        token = d.get("nextPageToken")
        if lewat_batas or not token or not items:
            break
    if (setelah or sebelum) and diperiksa:
        print(f"  channel {ref}: {diperiksa} video diperiksa, {len(ids)} dalam rentang tanggal")
    return {"ids": list(dict.fromkeys(ids)), "habis": lewat_batas or not token,
            "judul": ch.get("snippet", {}).get("title"), "channel_id": ch.get("id")}


def cari_video(a, st, wisata, cache):
    """Langkah 1: kandidat video per kelompok.

    Kata kunci: search.list (100 unit). Channel: playlist uploads (1 unit per 50 video).
    Video langsung: 0 unit. Hasil disimpan di cache supaya run berikutnya konsisten.
    """
    perlu = min(HASIL_PENCARIAN, a.max_video + CADANGAN_PENCARIAN)
    for i, w in enumerate(wisata, 1):
        q = w["q"]
        jenis = w.get("jenis", "cari")
        if jenis == "video":
            w["hasil_cari"] = w["ids"]
            print(f"[{i}/{len(wisata)}] {w['nama']} -> {len(w['ids'])} video")
            continue
        if jenis == "channel":
            perlu_ch = math.ceil((a.max_video + CADANGAN_PENCARIAN) / 50) * 50
            kunci = kunci_pencarian(kunci_channel(w["ref"]), "relevance", a.setelah_tanggal,
                                    a.sebelum_tanggal)
            isi = entri_cache(cache, kunci, perlu_ch)
            if isi is None and not st.quota_habis and not a.dry_run:
                try:
                    isi = ambil_upload_channel(st, w["ref"], perlu_ch, a.setelah_tanggal,
                                               a.sebelum_tanggal)
                except QuotaHabis as e:
                    st.quota_habis = True
                    print(f"! {alasan_berhenti(e)} saat mengambil daftar video channel.")
                except ApiError as e:
                    print(f"! Daftar video channel '{w['ref']}' gagal diambil: {e}")
                else:
                    cache[f"{kunci}|{perlu_ch}"] = isi
                    tulis_json(a.cache, cache)
            if isi is not None:
                w["nama"] = isi.get("judul") or w["nama"]
                w["hasil_cari"] = isi["ids"]
                status = f"{len(isi['ids'])} video"
            else:
                status = (f"perlu diambil (~{1 + perlu_ch // 50} unit)" if a.dry_run
                          else "belum diambil")
            print(f"[{i}/{len(wisata)}] channel {w['ref']} -> {status}")
            continue
        kunci = kunci_pencarian(q, a.urutan_video, a.setelah_tanggal, a.sebelum_tanggal)
        hasil = cari_di_cache(cache, kunci, perlu)
        if hasil is None and not st.quota_habis and not a.dry_run:
            params = dict(part="id", q=q, type="video", maxResults=HASIL_PENCARIAN,
                          regionCode="ID", relevanceLanguage="id", order=a.urutan_video)
            if a.setelah_tanggal:
                params["publishedAfter"] = f"{a.setelah_tanggal}T00:00:00Z"
            if a.sebelum_tanggal:
                params["publishedBefore"] = f"{a.sebelum_tanggal}T00:00:00Z"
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
        maks = w.get("maks", max_video)  # kelompok --video: semua video yang diminta
        for vid in dict.fromkeys(w["hasil_cari"]):
            if len(pilihan) >= maks:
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
    """Langkah 2: pilih video dan ambil detailnya (1 unit per 50 video).

    Hasilnya diisi langsung ke st.detail / st.dicek / st.nama_kategori / st.dilewati,
    supaya yang sudah terambil tetap bisa disimpan kalau program dihentikan (Ctrl+C).
    """
    detail, dicek = st.detail, st.dicek
    cache_shorts = baca_json(a.cache_shorts, "cache Shorts") if a.skip_shorts else {}
    shorts_sementara = {}
    jumlah_shorts_awal = len(cache_shorts)

    rentang = (a.setelah_tanggal, a.sebelum_tanggal)

    def alasan_ditolak(v):
        # Rentang tanggal upload: untuk --video (dan jaga-jaga untuk mode lain) dicek dari
        # tanggal upload di detail video; pencarian & channel sudah menyaring lebih awal.
        terbit = v.get("snippet", {}).get("publishedAt")
        if any(rentang) and not dalam_rentang(terbit, *rentang):
            return f"diupload {(terbit or '?')[:10]}, di luar rentang tanggal"
        detik = durasi_detik(v.get("contentDetails", {}).get("duration"))
        if a.min_durasi and (detik is None or detik < a.min_durasi):
            return f"durasi {durasi_teks(detik) or '?'} < {a.min_durasi} detik"
        if a.skip_shorts and adalah_shorts(v["id"], detik, cache_shorts, shorts_sementara):
            return "YouTube Shorts"
        return None

    ekstra = CADANGAN_PENCARIAN if (a.skip_shorts or a.min_durasi or any(rentang)) else 0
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
                if a.skip_shorts and a.workers > 1:
                    # Cek Shorts (HEAD ke youtube.com) dijalankan paralel lebih dulu; hasilnya
                    # tersimpan di cache, jadi pilih_video tinggal membacanya.
                    cek = [v for v in perlu_cek if v in detail and v not in cache_shorts
                           and v not in shorts_sementara]
                    for _ in peta_paralel(
                            lambda v: adalah_shorts(v, durasi_detik(detail[v].get(
                                "contentDetails", {}).get("duration")), cache_shorts,
                                shorts_sementara), cek, a.workers):
                        pass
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

    for w in wisata:
        for vid, jenis, alasan in w["dilewati"]:
            st.dilewati[jenis] += 1
            print(f"  - {vid} dilewati untuk '{w['nama']}' ({alasan})")
        ids, maks = w["video_ids"], w.get("maks", a.max_video)
        if ids is not None and w["hasil_cari"] and len(ids) < maks:
            print(f"  Catatan: '{w['nama']}' hanya mendapat {len(ids)} dari {maks} "
                  "video (kandidat sudah habis)")

    if detail and not st.quota_habis:
        try:
            data = api_get("videoCategories", st.keys, part="snippet", regionCode="ID")
            st.nama_kategori.update(
                {it["id"]: it["snippet"]["title"] for it in data.get("items", [])})
        except QuotaHabis as e:
            st.quota_habis = True
            print(f"! {alasan_berhenti(e)} saat mengambil nama kategori YouTube.")
        except ApiError as e:
            print(f"! Nama kategori YouTube gagal diambil: {e}")
    if detail and not st.nama_kategori:
        st.belum_lengkap.append("nama kategori YouTube belum diambil")


def video_terpilih(wisata, detail):
    """vid -> detail, untuk video terpilih yang detailnya sudah ada (urut sesuai input)."""
    terpilih = [v for w in wisata for v in (w["video_ids"] or [])]
    return {v: detail[v] for v in terpilih if v in detail}


def ambil_channel(a, st, video):
    """Langkah 3: data channel (1 unit per 50 channel), diisi ke st.channel."""
    channel_ids = list(dict.fromkeys(v["snippet"]["channelId"] for v in video.values()))
    channel = st.channel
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


class ProgresKomentar:
    """Checkpoint komentar video yang terhenti di tengah (kuota habis, Ctrl+C, error).

    Disimpan per video + opsi: baris yang sudah terambil dan token halaman berikutnya,
    supaya run berikutnya melanjutkan dari situ, bukan mengulang dari halaman pertama.
    """

    def __init__(self, path):
        self.path = path
        self.lock = threading.Lock()
        self.data = baca_json(path, "checkpoint komentar")

    def ambil(self, vid, opsi):
        with self.lock:
            return self.data.get(f"{vid}|{opsi}")

    def simpan(self, vid, opsi, isi):
        with self.lock:
            self.data[f"{vid}|{opsi}"] = isi
            tulis_json(self.path, self.data)

    def hapus(self, vid, opsi):
        with self.lock:
            if self.data.pop(f"{vid}|{opsi}", None) is not None:
                tulis_json(self.path, self.data)


def ambil_komentar(key, vid, batas, urutan, max_balasan, progres=None, opsi=None,
                   rentang=None):
    """Ambil komentar utama (dan balasannya) untuk satu video.

    batas/max_balasan = None berarti semua. Mengembalikan (baris, lengkap, status).
    lengkap=False berarti ada error sementara, jadi hasilnya tidak boleh disimpan ke cache
    dan video ini perlu diambil ulang nanti. Error permanen (komentar dinonaktifkan, video
    hilang, tidak diizinkan) dicatat sebagai status dan dianggap lengkap.

    Kalau terhenti di tengah (QuotaHabis, Ctrl+C, error sementara), baris sampai halaman
    utuh terakhir disimpan ke `progres` dan exception-nya diteruskan (kecuali error
    sementara). Pemanggilan berikutnya dengan `progres` yang sama melanjutkan dari situ.

    `rentang` = (setelah, sebelum) YYYY-MM-DD untuk tanggal komentar utama; balasan
    disaring dengan tanggalnya sendiri, dan `batas` hanya menghitung komentar dalam rentang.
    Dengan urutan "time" (terbaru dulu), pengambilan berhenti begitu satu halaman penuh
    berisi komentar yang lebih tua dari `setelah`.
    """
    rentang = rentang or (None, None)
    tanpa_balasan = max_balasan == 0
    bagian = "snippet" if tanpa_balasan else "snippet,replies"
    cp = progres.ambil(vid, opsi) if progres else None
    if cp:
        daftar, utama, token = list(cp["baris"]), cp["utama"], cp["token"]
        dilihat = set(cp.get("dilihat") or [])
        print(f"  komentar {vid}: lanjut dari checkpoint ({utama} komentar sudah terambil)")
    else:
        daftar, utama, token, dilihat = [], 0, None, set()
    lengkap, halaman_ke = True, 0
    # Urutan komentar bisa bergeser sejak checkpoint dibuat: jangan ambil komentar yang sama 2x
    id_ada = {b[1] for b in daftar if b[0] == "Komentar"}
    awal = (len(daftar), utama, token)  # keadaan di awal halaman yang sedang diambil

    def simpan_checkpoint():
        n, u, t = awal
        if progres and n and t:  # ada yang sudah terambil dan masih ada halaman berikutnya
            progres.simpan(vid, opsi, {"baris": daftar[:n], "utama": u, "token": t,
                                       "dilihat": sorted(dilihat), "disimpan": sekarang_utc()})

    try:
        while batas is None or utama < batas:
            awal = (len(daftar), utama, token)
            params = dict(part=bagian, videoId=vid, textFormat="plainText", order=urutan,
                          maxResults=100 if batas is None else min(100, batas - utama))
            if token:
                params["pageToken"] = token
            data = api_get("commentThreads", key, **params)
            halaman_ke += 1
            items = data.get("items", [])
            for it in items:
                total_balasan = angka(it["snippet"].get("totalReplyCount")) or 0
                induk = it["snippet"]["topLevelComment"]
                if not dalam_rentang(induk["snippet"].get("publishedAt"), *rentang):
                    continue
                if induk["id"] in id_ada:
                    continue
                id_ada.add(induk["id"])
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
                balasan = [b for b in balasan
                           if dalam_rentang(b["snippet"].get("publishedAt"), *rentang)]
                if max_balasan is not None:
                    balasan = balasan[:max_balasan]
                daftar.extend(baris_komentar_dari(b, "Balasan") for b in balasan)
            if (urutan == "time" and rentang[0] and items and all(
                    (it["snippet"]["topLevelComment"]["snippet"].get("publishedAt") or "")[:10]
                    < rentang[0] for it in items)):
                break  # terbaru dulu: halaman berikutnya pasti lebih tua lagi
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
        if cp and halaman_ke == 0 and e.reason not in ERROR_SEMENTARA:
            # Token halaman di checkpoint kemungkinan sudah tidak berlaku: mulai dari awal
            print(f"  ! Checkpoint komentar video {vid} tidak bisa dilanjutkan ({e}); "
                  "diambil dari awal")
            progres.hapus(vid, opsi)
            return ambil_komentar(key, vid, batas, urutan, max_balasan, progres, opsi,
                                  rentang)
        simpan_checkpoint()
        print(f"! Komentar gagal untuk video {vid}: {e}")
        return daftar, False, "Belum Diambil"
    except (QuotaHabis, Dihentikan, KeyboardInterrupt, KonfigurasiSalah):
        simpan_checkpoint()
        raise
    if daftar:
        return daftar, lengkap, "Diambil"
    # Bedakan "video tanpa komentar" dari "ada komentar, tapi tidak ada di rentang tanggal"
    return daftar, lengkap, "Kosong di Rentang" if any(rentang) else "Kosong"


def opsi_komentar(a):
    """Kunci opsi di cache komentar (formatnya sama dengan versi lama untuk opsi lama)."""
    opsi = (f"{a.max_komentar}|{a.urutan_komentar}|"
            f"{'tanpa' if a.max_balasan == 0 else 'dengan'}-balasan")
    if a.max_balasan > 0:
        opsi += f"|maks-balasan={a.max_balasan}"
    if a.komentar_setelah or a.komentar_sebelum:
        opsi += f"|rentang={a.komentar_setelah or ''}..{a.komentar_sebelum or ''}"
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
    ulang di run berikutnya; video yang terhenti di tengah dilanjutkan dari checkpoint.
    Hasil diisi langsung ke st.komentar (vid -> baris) dan st.status_komentar
    (vid -> (status, waktu scrape komentar)), juga oleh worker (--workers), supaya yang
    sudah terambil tetap tersimpan walau program dihentikan.
    """
    komentar, status = st.komentar, st.status_komentar
    if a.max_komentar == 0:
        status.update({vid: ("Tidak Diminta", None) for vid in video})
        return
    if not video:
        return
    batas = None if a.max_komentar < 0 else a.max_komentar
    max_balasan = None if a.max_balasan < 0 else a.max_balasan
    opsi = opsi_komentar(a)
    cache_komentar = baca_cache_komentar(a.cache_komentar)
    progres = ProgresKomentar(a.cache_progres)
    if a.komentar_setelah and a.urutan_komentar != "time":
        print("Catatan: --komentar-setelah dengan --urutan-komentar relevance mengambil semua "
              "komentar lalu menyaringnya. Pakai --urutan-komentar time supaya pengambilan "
              "berhenti begitu melewati batas tanggal (lebih hemat kuota).")

    dari_cache, dilewati, antre = 0, 0, []
    for vid, v in video.items():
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
        antre.append(vid)

    # Perkiraan kuota untuk video yang belum di cache (commentCount sudah termasuk balasan)
    if antre:
        perkiraan = 0
        for vid in antre:
            n = int(video[vid]["statistics"]["commentCount"])
            cp = progres.ambil(vid, opsi)
            sisa = max(min(n, batas or n) - (cp["utama"] if cp else 0), 1)
            perkiraan += math.ceil(sisa / 100)
        lanjut = sum(1 for vid in antre if progres.ambil(vid, opsi))
        print(f"Komentar: {len(antre)} video perlu diambil"
              f"{f' ({lanjut} lanjut dari checkpoint)' if lanjut else ''}, perkiraan "
              f"~{ribuan(perkiraan)} unit kuota atau lebih (tiap komentar dengan > 5 balasan "
              "butuh +1 unit)")

    def proses(vid):
        """Ambil komentar satu video. Mengembalikan teks hasil, atau None kalau belum."""
        if st.quota_habis or HENTIKAN.is_set():
            return None
        jumlah = int(video[vid]["statistics"]["commentCount"])
        if batas is None and jumlah >= AMBANG_KOMENTAR_BESAR:
            print(f"! Video {vid} punya {ribuan(jumlah)} komentar (>= ~"
                  f"{ribuan(math.ceil(jumlah / 100))} unit kuota). Kalau kuota habis di tengah "
                  "video, progresnya disimpan dan dilanjutkan di run berikutnya; batasi dengan "
                  "--max-komentar / --max-balasan kalau kuota terbatas.")
        try:
            baris, lengkap, st_komentar = ambil_komentar(
                st.keys, vid, batas, a.urutan_komentar, max_balasan, progres, opsi,
                (a.komentar_setelah, a.komentar_sebelum))
        except QuotaHabis as e:
            st.quota_habis = True
            cp = progres.ambil(vid, opsi)
            print(f"! {alasan_berhenti(e)} saat mengambil komentar video {vid}; "
                  + (f"progres {cp['utama']} komentar disimpan dan dilanjutkan di run "
                     "berikutnya." if cp else "dilanjutkan di run berikutnya."))
            return None
        except Dihentikan:
            return None
        if not lengkap:
            # Tidak dipakai supaya komentar yang terpotong tidak terlihat lengkap
            return None
        waktu = sekarang_utc()
        komentar[vid] = baris
        status[vid] = (st_komentar, waktu)
        tambah_jsonl(a.cache_komentar, {"video": vid, "opsi": opsi, "komentar": baris,
                                        "status": st_komentar, "diambil": waktu})
        progres.hapus(vid, opsi)
        return f"{len(baris)} baris ({st_komentar})"

    baru, gagal = 0, []
    for n, (vid, hasil) in enumerate(peta_paralel(proses, antre, a.workers), 1):
        if hasil is None:
            gagal.append(vid)
        else:
            baru += 1
            print(f"komentar {n}/{len(antre)}: {vid} -> {hasil}")
    print(f"Komentar: {dari_cache} video dari cache, {baru} video baru diambil, {dilewati} "
          f"video dilewati (0 komentar/dinonaktifkan), {len(gagal)} video belum")
    if gagal:
        st.belum_lengkap.append(f"komentar {len(gagal)} video belum diambil "
                                f"({', '.join(gagal[:5])}{', ...' if len(gagal) > 5 else ''})")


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
    """Langkah 4b: transkrip semua video terpilih (cache per video), diisi ke st.transkrip."""
    kunci_bahasa = ",".join(a.bahasa_transkrip)
    cache = {d["video"]: d for d in baca_jsonl(a.cache_transkrip)
             if "video" in d and d.get("bahasa_diminta") == kunci_bahasa}
    hasil, gagal, diblokir = st.transkrip, [], False
    for n, vid in enumerate(video, 1):
        if HENTIKAN.is_set():
            break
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


# ---------------------------------------------------------------------------
# Output
# ---------------------------------------------------------------------------

def susun_baris(a, st, wisata, video, nama_kategori, channel, komentar, status_komentar,
                transkrip):
    """Langkah 5: susun baris sheet Video (dict per kolom), Komentar, dan Transkrip."""
    baris_video, baris_komentar, baris_transkrip = [], [], []
    for w in wisata:
        awal = {"No": w["no"], "Kelompok": w["nama"],
                "Jenis Sumber": JENIS_SUMBER.get(w.get("jenis", "cari")),
                "Kab/Kota": w["lokasi"], "Kategori": w["kategori"], "Kata Kunci": w["q"]}
        ids = w["video_ids"]
        if not ids:
            if ids is None:
                # hasil_cari ada tapi belum dipilih: program dihentikan sebelum langkah 2
                status = "Belum Dicari" if w["hasil_cari"] is None else "Belum Diproses"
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
    cari = [w for w in wisata if w.get("jenis", "cari") == "cari"]
    belum_cari = sum(1 for w in cari if w["hasil_cari"] is None)
    ch_belum = sum(1 for w in wisata if w.get("jenis") == "channel" and w["hasil_cari"] is None)
    unit_daftar_ch = ch_belum * (1 + math.ceil((a.max_video + CADANGAN_PENCARIAN) / 50))
    pilih_video(wisata, a.max_video, {}, set(), lambda v: None)
    ids = [v for w in wisata for v in (w["video_ids"] or [])]
    n_video = len(ids) + (belum_cari + ch_belum) * a.max_video
    unit_detail = math.ceil(n_video / 50) + (1 if n_video else 0)
    unit_channel = math.ceil(n_video / 50)
    unit_komentar = 0
    if a.max_komentar != 0:
        opsi = opsi_komentar(a)
        cache_komentar = baca_cache_komentar(a.cache_komentar)
        unit_komentar = (sum(1 for v in ids if (v, opsi) not in cache_komentar)
                         + (belum_cari + ch_belum) * a.max_video)
    total = belum_cari * 100 + unit_daftar_ch + unit_detail + unit_channel + unit_komentar
    print("\nPerkiraan kebutuhan kuota (dry run, tidak ada API yang dipanggil):")
    if a.setelah_tanggal or a.sebelum_tanggal:
        print(f"  Rentang upload  : {a.setelah_tanggal or '...'} s.d. sebelum "
              f"{a.sebelum_tanggal or '...'} (channel dengan rentang lama bisa butuh lebih "
              "banyak halaman playlist, 1 unit per 50 video)")
    if a.komentar_setelah or a.komentar_sebelum:
        print(f"  Rentang komentar: {a.komentar_setelah or '...'} s.d. sebelum "
              f"{a.komentar_sebelum or '...'}")
    if cari:
        print(f"  Pencarian    : {belum_cari} kata kunci x 100 = {ribuan(belum_cari * 100)} "
              f"unit ({len(cari) - belum_cari} sudah ada di cache)")
    if ch_belum:
        print(f"  Daftar video channel: ~{unit_daftar_ch} unit ({ch_belum} channel belum di "
              "cache; 1 unit + 1 unit per 50 video)")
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
    if a.batas_kuota:
        print(f"  Batas run ini: {ribuan(a.batas_kuota)} unit (--batas-kuota)"
              + ("; run akan berhenti rapi di batas itu dan dilanjutkan di run berikutnya"
                 if total > a.batas_kuota else ""))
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
    p.add_argument("--video", action="extend", nargs="+", metavar="URL_ATAU_ID",
                   help="ambil video tertentu tanpa pencarian (0 unit untuk mencari; "
                        "--input diabaikan). Bisa URL, ID video, atau file .txt/.csv berisi "
                        "daftar URL/ID")
    p.add_argument("--channel", action="extend", nargs="+", metavar="CHANNEL",
                   help="ambil --max-video video terbaru dari channel: handle (dengan atau "
                        "tanpa @; di PowerShell tulis '@nama' dengan tanda kutip), ID UC..., "
                        "URL channel, atau file .txt. 1 unit + 1 unit per 50 video, jauh lebih "
                        "hemat daripada pencarian")
    p.add_argument("--output", default="hasil_youtube.xlsx",
                   help="nama file hasil; ekstensinya menentukan format kalau --format "
                        "tidak diisi")
    p.add_argument("--format",
                   help="format hasil, bisa lebih dari satu dipisah koma: "
                        f"{', '.join(FORMAT_OUTPUT)}, keduanya (= xlsx,csv), atau semua. "
                        "Default: dari ekstensi --output, atau xlsx")
    p.add_argument("--dry-run", action="store_true",
                   help="hanya hitung perkiraan kebutuhan kuota, tanpa memanggil API")
    p.add_argument("--batas-kuota", type=int, default=0, metavar="UNIT",
                   help="berhenti rapi sebelum pemakaian kuota run ini melewati sekian unit, "
                        "mis. --batas-kuota 5000 (default: tanpa batas)")
    p.add_argument("--workers", type=int, default=1,
                   help="jumlah request paralel untuk komentar dan cek Shorts (default 1; "
                        "3-5 biasanya 3-4x lebih cepat)")

    g = p.add_argument_group("pencarian video")
    g.add_argument("--wilayah", default="",
                   help="ditambahkan ke kata kunci otomatis dari tabel kalau belum ada, mis. "
                        "--wilayah Banten (default: kosong). Pakai nilai yang sama dengan run "
                        "sebelumnya supaya cache pencarian tetap terpakai")
    g.add_argument("--max-video", type=int, default=5, help="maks. video per tempat wisata")
    g.add_argument("--urutan-video", choices=["relevance", "viewCount", "date"],
                   default="relevance", help="urutan hasil pencarian YouTube")
    g.add_argument("--setelah-tanggal", metavar="YYYY-MM-DD",
                   help="batas bawah: hanya video yang diupload sejak tanggal ini (UTC, "
                        "termasuk tanggal itu). Berlaku untuk pencarian, --channel, dan --video")
    g.add_argument("--sebelum-tanggal", metavar="YYYY-MM-DD",
                   help="batas atas: hanya video yang diupload sebelum tanggal ini (UTC, tidak "
                        "termasuk tanggal itu). Jan-Jun 2024 = --setelah-tanggal 2024-01-01 "
                        "--sebelum-tanggal 2024-07-01")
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
    k.add_argument("--komentar-setelah", metavar="YYYY-MM-DD",
                   help="batas bawah tanggal komentar (UTC, termasuk tanggal itu). Dengan "
                        "--urutan-komentar time pengambilan berhenti begitu melewati batas ini")
    k.add_argument("--komentar-sebelum", metavar="YYYY-MM-DD",
                   help="batas atas tanggal komentar (UTC, tidak termasuk tanggal itu)")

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
    a.pakai_input = not (a.kata_kunci or a.video or a.channel)
    if a.pakai_input and not os.path.exists(a.input):
        sys.exit(f"File input tidak ditemukan: {a.input}")
    a.format = baca_format(a.format, a.output)
    if a.max_video < 1:
        sys.exit("--max-video minimal 1.")
    if (a.pakai_input or a.kata_kunci) and a.max_video > HASIL_PENCARIAN:
        sys.exit(f"--max-video maksimal {HASIL_PENCARIAN} untuk pencarian kata kunci "
                 "(batas search.list); untuk --channel boleh lebih.")
    if not 1 <= a.workers <= 16:
        sys.exit("--workers harus antara 1 dan 16.")
    if a.batas_kuota < 0:
        sys.exit("--batas-kuota minimal 0 (0 = tanpa batas).")
    if a.min_durasi < 0 or a.max_komentar < -1 or a.max_balasan < -1:
        sys.exit("--min-durasi minimal 0; --max-komentar dan --max-balasan minimal -1.")
    for bawah, atas in (("setelah_tanggal", "sebelum_tanggal"),
                        ("komentar_setelah", "komentar_sebelum")):
        for nama in (bawah, atas):
            nilai = getattr(a, nama)
            if nilai:
                try:
                    # Dibakukan (mis. 2024-1-5 -> 2024-01-05) karena dibandingkan sebagai teks
                    setattr(a, nama, datetime.strptime(nilai, "%Y-%m-%d").strftime("%Y-%m-%d"))
                except ValueError:
                    sys.exit(f"--{nama.replace('_', '-')} harus berformat YYYY-MM-DD, "
                             f"misalnya 2023-01-31 (diberikan: {nilai}).")
        if getattr(a, bawah) and getattr(a, atas) and getattr(a, bawah) >= getattr(a, atas):
            sys.exit(f"--{bawah.replace('_', '-')} harus lebih awal dari "
                     f"--{atas.replace('_', '-')} (batas atas tidak termasuk tanggal itu).")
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
    a.cache_progres = os.path.join(os.path.dirname(a.cache_komentar),
                                   "cache_komentar_progres.json")
    return a


def main():
    for aliran in (sys.stdout, sys.stderr):
        try:
            aliran.reconfigure(errors="replace")  # judul/emoji tidak bikin crash di terminal
        except (AttributeError, ValueError):
            pass
    muat_env(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env"), ".env")
    HENTIKAN.clear()
    a = baca_argumen()
    st = SimpleNamespace(
        keys=PengelolaKey(a.api_keys, a.batas_kuota), quota_habis=False, belum_lengkap=[],
        waktu=sekarang_utc(), detail={}, dicek=set(), nama_kategori={}, dilewati=Counter(),
        channel={}, komentar={}, status_komentar={}, transkrip={})
    if st.keys.banyak:
        print(f"Menggunakan {len(st.keys.keys)} API key. Catatan: kuota dihitung per proyek "
              "Google Cloud, jadi key dari proyek yang sama berbagi jatah yang sama.")

    # Kelompok yang diproses: kata kunci (dicari), channel (video terbaru), video langsung
    if a.pakai_input:
        wisata, sumber = baca_wisata(a.input), a.input
    else:
        wisata = (dari_kata_kunci(a.kata_kunci or []) + dari_channel(a.channel or [])
                  + dari_video(a.video or []))
        sumber = ", ".join(f"--{n}" for n, v in (("kata-kunci", a.kata_kunci),
                                                 ("channel", a.channel), ("video", a.video))
                           if v)
    if not wisata:
        sys.exit(f"Tidak ada tempat wisata/kata kunci/video yang bisa dibaca dari {sumber}.")
    for w in wisata:
        jenis = w.setdefault("jenis", "cari")
        w["q"] = kata_kunci(w, a.wilayah) if jenis == "cari" else w["kata_kunci"]
        w.update(hasil_cari=None, video_ids=None, dilewati=[])
    print(f"{len(wisata)} tempat wisata/kata kunci/kelompok dibaca dari {sumber}")
    cache = baca_json(a.cache, "cache pencarian")

    dihentikan = False
    try:
        cari_video(a, st, wisata, cache)
        if a.dry_run:
            perkiraan_kuota(a, wisata)
            return
        ambil_detail_video(a, st, wisata)
        video = video_terpilih(wisata, st.detail)
        ambil_channel(a, st, video)
        ambil_semua_komentar(a, st, video)
        if a.ambil_transkrip and video:
            ambil_semua_transkrip(a, st, video)
    except KonfigurasiSalah as e:
        HENTIKAN.set()
        cetak_kuota(st.keys)
        sys.exit(f"\nBERHENTI: {e}\nHasil pencarian dan komentar yang sudah diambil tetap "
                 "tersimpan di cache; jalankan lagi setelah masalahnya diperbaiki.")
    except KeyboardInterrupt:
        HENTIKAN.set()
        if a.dry_run:
            sys.exit("\nDihentikan.")
        dihentikan = True
        print("\n! Dihentikan (Ctrl+C). Menyimpan yang sudah terambil... "
              "(tekan Ctrl+C sekali lagi untuk keluar tanpa menyimpan)")
        st.belum_lengkap.append("dihentikan dengan Ctrl+C")

    belum_dicari = sum(1 for w in wisata if w["hasil_cari"] is None)
    if belum_dicari:
        st.belum_lengkap.insert(0, f"{belum_dicari} tempat wisata/kelompok belum dicari")
    video = video_terpilih(wisata, st.detail)
    tanpa_detail = sum(1 for w in wisata for v in (w["video_ids"] or []) if v not in st.detail
                       and v not in st.dicek)
    if tanpa_detail:
        st.belum_lengkap.append(f"detail {tanpa_detail} video belum diambil")
    if dihentikan and a.max_komentar != 0:
        sisa = sum(1 for v in video if v not in st.status_komentar)
        if sisa:
            st.belum_lengkap.append(f"komentar {sisa} video belum diambil")
    dilewati, nama_kategori, channel = st.dilewati, st.nama_kategori, st.channel
    komentar, status_komentar, transkrip = st.komentar, st.status_komentar, st.transkrip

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
    try:
        main()
    except KeyboardInterrupt:  # Ctrl+C kedua (saat menyimpan) atau sebelum scraping dimulai
        HENTIKAN.set()
        sys.exit("\nDihentikan. Cache tetap aman; jalankan lagi perintah yang sama untuk "
                 "melanjutkan.")
