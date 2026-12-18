"""
Penyimpanan 7 hari untuk Pemeriksaan Barang: foto/file dokumentasi dan baris sheet hasil.

Dua pilihan penyimpanan, memakai kode yang sama:
  - SQLite (bawaan): satu file database di folder data_semar/. Cocok untuk dijalankan di komputer sendiri.
  - Postgres: bila DATABASE_URL diisi (mis. dari Neon). Wajib untuk server seperti Streamlit Cloud,
    karena file lokal di sana hilang setiap aplikasi restart atau di-deploy ulang.

Semua yang lebih tua dari MASA_SIMPAN_HARI dihapus otomatis oleh bersihkan().
Berkas ini tidak memakai Streamlit.
"""

from __future__ import annotations

import base64
import io
import json
import os
import re
import time
from dataclasses import asdict, is_dataclass
from datetime import time as jam
from pathlib import Path

MASA_SIMPAN_HARI = 7
MAKS_BYTE_BERKAS = 20 * 1024 * 1024     # PDF/berkas lebih besar dari ini tidak disimpan
SISI_SIMPAN = 2400                       # foto disimpan dengan sisi terpanjang segini (kualitas cukup untuk dokumentasi)
SISI_MINI = 96                           # gambar kecil di dalam sel sheet
RASIO_KOMPRES = 0.10                     # file dokumentasi dikompres menjadi sekitar 10% dari ukuran aslinya (2 MB -> 200 KB)
BATAS_MIN_BYTE = 50 * 1024               # ... tetapi tidak dipaksa di bawah 50 KB
BATAS_MAKS_BYTE = 250 * 1024             # ... dan hasil akhir paling besar 250 KB


def target_ukuran(ukuran_asli: int) -> int:
    """Ukuran akhir yang dituju: 10% dari ukuran asli, dibatasi 50 KB sampai 250 KB."""
    return int(min(BATAS_MAKS_BYTE, max(BATAS_MIN_BYTE, ukuran_asli * RASIO_KOMPRES)))
KUALITAS_MAKS = 95                       # kualitas JPEG tertinggi yang dicoba
KUALITAS_MIN = 40                        # di bawah ini kualitas tidak diturunkan lagi; ukuran gambar yang dikecilkan
SISI_MIN = 320                           # gambar tidak dikecilkan sampai sisi terpanjangnya di bawah ini (jarang tercapai)
PREFIKS = "semar_"                       # awalan nama tabel, agar aman bila database dipakai bersama aplikasi lain

_SKEMA_SQLITE = [
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}baris (id INTEGER PRIMARY KEY AUTOINCREMENT, isi TEXT NOT NULL, "
    "dibuat REAL NOT NULL, diubah REAL NOT NULL)",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}berkas (id INTEGER PRIMARY KEY AUTOINCREMENT, baris_id INTEGER, slot TEXT, "
    "nama TEXT, mime TEXT, ukuran INTEGER, mini TEXT, data BLOB, dibuat REAL NOT NULL)",
    f"CREATE INDEX IF NOT EXISTS {PREFIKS}berkas_baris ON {PREFIKS}berkas (baris_id)",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}pengguna (id INTEGER PRIMARY KEY AUTOINCREMENT, nip TEXT NOT NULL UNIQUE, "
    "nama TEXT NOT NULL, jabatan TEXT, satker TEXT, seksi TEXT, sandi TEXT NOT NULL, peran TEXT NOT NULL DEFAULT 'pegawai', "
    "status TEXT NOT NULL DEFAULT 'menunggu', gagal INTEGER NOT NULL DEFAULT 0, terkunci_sampai REAL NOT NULL DEFAULT 0, "
    "dibuat REAL NOT NULL, masuk_terakhir REAL, whatsapp TEXT)",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}sesi (id INTEGER PRIMARY KEY AUTOINCREMENT, kunci TEXT NOT NULL UNIQUE, "
    "pengguna_id INTEGER NOT NULL, dibuat REAL NOT NULL, aktif_terakhir REAL NOT NULL)",
    # data induk lokasi perusahaan dan jarak rute antar perusahaan (Pembagian Tim); tidak ikut dihapus setelah 7 hari
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}lokasi (kunci TEXT PRIMARY KEY, nama TEXT NOT NULL, lat REAL NOT NULL, lng REAL NOT NULL, "
    "alamat TEXT, sumber TEXT, diubah REAL NOT NULL)",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}jarak (asal TEXT NOT NULL, tujuan TEXT NOT NULL, meter REAL NOT NULL, sumber TEXT, "
    "diubah REAL NOT NULL, PRIMARY KEY (asal, tujuan))",
    # riwayat klasifikasi SEMAR CODE (7 hari, per pemilik)
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}hs (id INTEGER PRIMARY KEY AUTOINCREMENT, pemilik TEXT, dibuat REAL NOT NULL, "
    "ringkas TEXT NOT NULL, isi TEXT NOT NULL)",
    # SHIFT KEK: daftar pegawai dan pengaturan (kunci-nilai) serta jadwal tersimpan (90 hari)
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}shift_kv (kunci TEXT PRIMARY KEY, isi TEXT NOT NULL, diubah REAL NOT NULL)",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}shift_jadwal (id INTEGER PRIMARY KEY AUTOINCREMENT, pemilik TEXT, dibuat REAL NOT NULL, "
    "periode TEXT NOT NULL, isi TEXT NOT NULL)",
]
_SKEMA_POSTGRES = [
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}baris (id BIGSERIAL PRIMARY KEY, isi TEXT NOT NULL, "
    "dibuat DOUBLE PRECISION NOT NULL, diubah DOUBLE PRECISION NOT NULL)",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}berkas (id BIGSERIAL PRIMARY KEY, baris_id BIGINT, slot TEXT, "
    "nama TEXT, mime TEXT, ukuran INTEGER, mini TEXT, data BYTEA, dibuat DOUBLE PRECISION NOT NULL)",
    f"CREATE INDEX IF NOT EXISTS {PREFIKS}berkas_baris ON {PREFIKS}berkas (baris_id)",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}pengguna (id BIGSERIAL PRIMARY KEY, nip TEXT NOT NULL UNIQUE, "
    "nama TEXT NOT NULL, jabatan TEXT, satker TEXT, seksi TEXT, sandi TEXT NOT NULL, peran TEXT NOT NULL DEFAULT 'pegawai', "
    "status TEXT NOT NULL DEFAULT 'menunggu', gagal INTEGER NOT NULL DEFAULT 0, terkunci_sampai DOUBLE PRECISION NOT NULL DEFAULT 0, "
    "dibuat DOUBLE PRECISION NOT NULL, masuk_terakhir DOUBLE PRECISION, whatsapp TEXT)",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}sesi (id BIGSERIAL PRIMARY KEY, kunci TEXT NOT NULL UNIQUE, "
    "pengguna_id BIGINT NOT NULL, dibuat DOUBLE PRECISION NOT NULL, aktif_terakhir DOUBLE PRECISION NOT NULL)",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}lokasi (kunci TEXT PRIMARY KEY, nama TEXT NOT NULL, lat DOUBLE PRECISION NOT NULL, "
    "lng DOUBLE PRECISION NOT NULL, alamat TEXT, sumber TEXT, diubah DOUBLE PRECISION NOT NULL)",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}jarak (asal TEXT NOT NULL, tujuan TEXT NOT NULL, meter DOUBLE PRECISION NOT NULL, "
    "sumber TEXT, diubah DOUBLE PRECISION NOT NULL, PRIMARY KEY (asal, tujuan))",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}hs (id BIGSERIAL PRIMARY KEY, pemilik TEXT, dibuat DOUBLE PRECISION NOT NULL, "
    "ringkas TEXT NOT NULL, isi TEXT NOT NULL)",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}shift_kv (kunci TEXT PRIMARY KEY, isi TEXT NOT NULL, diubah DOUBLE PRECISION NOT NULL)",
    f"CREATE TABLE IF NOT EXISTS {PREFIKS}shift_jadwal (id BIGSERIAL PRIMARY KEY, pemilik TEXT, dibuat DOUBLE PRECISION NOT NULL, "
    "periode TEXT NOT NULL, isi TEXT NOT NULL)",
]
_KOLOM_META = "id, baris_id, slot, nama, mime, ukuran, mini, dibuat"     # tanpa 'data' agar ringan


class GalatPenyimpanan(Exception):
    """Galat yang pesannya aman ditampilkan kepada pengguna."""


class Penyimpanan:
    def __init__(self, url: str | None = None):
        url = (url or "").strip()
        if url:
            if url.startswith("postgres://"):
                url = "postgresql://" + url[len("postgres://"):]
            if not url.startswith("postgresql://"):
                raise GalatPenyimpanan("DATABASE_URL harus diawali postgresql:// (salin dari halaman Connect di Neon).")
            self.jenis, self._dsn, self._ph = "postgresql", url, "%s"
        else:
            folder = Path(os.getenv("SEMAR_DATA") or Path(__file__).resolve().parent / "data_semar")
            try:
                folder.mkdir(parents=True, exist_ok=True)
            except OSError:                       # folder aplikasi tidak bisa ditulis (mis. di server): pakai folder sementara
                import tempfile
                folder = Path(tempfile.gettempdir()) / "data_semar"
                folder.mkdir(parents=True, exist_ok=True)
            self.jenis, self._dsn, self._ph = "sqlite", str(folder / "dokumentasi.db"), "?"
        self._siapkan()

    # ------------------------------------------------------------------ dasar
    def _buka(self):
        if self.jenis == "sqlite":
            import sqlite3
            c = sqlite3.connect(self._dsn, timeout=30, check_same_thread=False)
            c.row_factory = sqlite3.Row
            return c
        try:
            import psycopg
            from psycopg.rows import dict_row
        except ImportError as e:
            raise GalatPenyimpanan("Paket psycopg belum terpasang. Tambahkan 'psycopg[binary]' pada requirements.txt.") from e
        galat = None
        for percobaan in range(3):               # database serverless (Neon) kadang butuh beberapa detik untuk bangun
            try:
                return psycopg.connect(self._dsn, row_factory=dict_row, connect_timeout=20)
            except psycopg.OperationalError as e:
                galat = e
                time.sleep(0.8 * (percobaan + 1))
        raise galat

    def _q(self, sql: str, params: tuple = (), hasil: str | None = None):
        """Jalankan satu perintah SQL pada koneksi sekali pakai. hasil: 'semua' | 'satu' | None."""
        sql = sql.replace("?", self._ph)
        c = self._buka()
        try:
            cur = c.cursor()
            cur.execute(sql, params)
            out = cur.fetchall() if hasil == "semua" else cur.fetchone() if hasil == "satu" else None
            c.commit()
            return out
        finally:
            c.close()

    def _siapkan(self) -> None:
        for sql in (_SKEMA_SQLITE if self.jenis == "sqlite" else _SKEMA_POSTGRES):
            self._q(sql)
        self._migrasi()

    def _tambah_kolom(self, tabel: str, kolom: str, tipe: str) -> None:
        if self.jenis == "postgresql":
            self._q(f"ALTER TABLE {tabel} ADD COLUMN IF NOT EXISTS {kolom} {tipe}")
            return
        ada = [r["name"] for r in self._q(f"PRAGMA table_info({tabel})", (), "semua")]
        if kolom not in ada:
            self._q(f"ALTER TABLE {tabel} ADD COLUMN {kolom} {tipe}")

    def _migrasi(self) -> None:
        """Tambah kolom `pemilik` (NIP pembuat baris) pada database lama, lalu isi untuk baris lama dari data 'oleh' di dalamnya.
        Baris lama tanpa data pembuat tidak punya pemilik, jadi hanya terlihat oleh admin."""
        tabel = f"{PREFIKS}baris"
        self._tambah_kolom(tabel, "pemilik", "TEXT")
        # akun: kolom WhatsApp, dan peran lama 'pengguna' menjadi 'pegawai' (peran sekarang: admin | pegawai | jasa)
        self._tambah_kolom(f"{PREFIKS}pengguna", "whatsapp", "TEXT")
        self._q(f"UPDATE {PREFIKS}pengguna SET peran = 'pegawai' WHERE peran = 'pengguna'")
        self._q(f"CREATE INDEX IF NOT EXISTS {tabel}_pemilik ON {tabel} (pemilik)")
        for r in self._q(f"SELECT id, isi FROM {tabel} WHERE pemilik IS NULL", (), "semua"):
            try:
                m = re.search(r"\((\d{6,})\)\s*$", str(json.loads(r["isi"]).get("oleh") or ""))
            except (ValueError, AttributeError):
                m = None
            if m:
                self._q(f"UPDATE {tabel} SET pemilik = ? WHERE id = ?", (m.group(1), r["id"]))

    @staticmethod
    def _kamus(r) -> dict:
        return {k: r[k] for k in r.keys()}

    # ------------------------------------------------------------------ baris sheet
    def simpan_baris(self, isi: str, pemilik: str = "") -> int:
        """`pemilik` = NIP akun pembuat baris; hanya pemilik (dan admin) yang melihat baris ini di sheet."""
        t = time.time()
        r = self._q(f"INSERT INTO {PREFIKS}baris (isi, dibuat, diubah, pemilik) VALUES (?, ?, ?, ?) RETURNING id",
                    (isi, t, t, pemilik or None), "satu")
        return int(r["id"])

    def perbarui_baris(self, id_: int, isi: str) -> None:
        self._q(f"UPDATE {PREFIKS}baris SET isi = ?, diubah = ? WHERE id = ?", (isi, time.time(), id_))

    def hapus_baris(self, id_: int) -> None:
        self._q(f"DELETE FROM {PREFIKS}berkas WHERE baris_id = ?", (id_,))
        self._q(f"DELETE FROM {PREFIKS}baris WHERE id = ?", (id_,))

    def hapus_semua(self, pemilik: str | None = None) -> None:
        """pemilik=None: hapus semua baris (admin). Selain itu: hanya baris milik NIP tersebut."""
        if pemilik is None:
            self._q(f"DELETE FROM {PREFIKS}berkas")
            self._q(f"DELETE FROM {PREFIKS}baris")
            return
        self._q(f"DELETE FROM {PREFIKS}berkas WHERE baris_id IN (SELECT id FROM {PREFIKS}baris WHERE pemilik = ?)", (pemilik,))
        self._q(f"DELETE FROM {PREFIKS}baris WHERE pemilik = ?", (pemilik,))

    def muat_baris(self, pemilik: str | None = None) -> list[dict]:
        """pemilik=None: semua baris (admin). Selain itu: hanya baris milik NIP tersebut."""
        if pemilik is None:
            r = self._q(f"SELECT id, isi, dibuat FROM {PREFIKS}baris ORDER BY id", (), "semua")
        else:
            r = self._q(f"SELECT id, isi, dibuat FROM {PREFIKS}baris WHERE pemilik = ? ORDER BY id", (pemilik,), "semua")
        return [self._kamus(x) for x in r]

    # ------------------------------------------------------------------ berkas dokumentasi
    def simpan_berkas(self, baris_id: int, slot: str, nama: str, mime: str, data: bytes, mini: str = "") -> dict:
        t = time.time()
        r = self._q(f"INSERT INTO {PREFIKS}berkas (baris_id, slot, nama, mime, ukuran, mini, data, dibuat) "
                    "VALUES (?, ?, ?, ?, ?, ?, ?, ?) RETURNING id", (baris_id, slot, nama, mime, len(data), mini, data, t), "satu")
        return {"id": int(r["id"]), "baris_id": baris_id, "slot": slot, "nama": nama, "mime": mime,
                "ukuran": len(data), "mini": mini, "dibuat": t}

    # ------------------------------------------------------------------ lokasi dan jarak antar perusahaan (Pembagian Tim)
    def lokasi_semua(self) -> dict[str, dict]:
        """{kunci perusahaan: {nama, lat, lng, alamat, sumber}}"""
        r = self._q(f"SELECT kunci, nama, lat, lng, alamat, sumber FROM {PREFIKS}lokasi", (), "semua")
        return {x["kunci"]: {"nama": x["nama"], "lat": float(x["lat"]), "lng": float(x["lng"]),
                             "alamat": x["alamat"] or "", "sumber": x["sumber"] or ""} for x in (self._kamus(y) for y in r)}

    def lokasi_simpan(self, kunci: str, nama: str, lat: float, lng: float, alamat: str = "", sumber: str = "manual") -> None:
        """Simpan (atau perbarui) lokasi satu perusahaan. Jarak rute lama perusahaan itu dibuang karena sudah tidak berlaku."""
        self._q(f"INSERT INTO {PREFIKS}lokasi (kunci, nama, lat, lng, alamat, sumber, diubah) VALUES (?, ?, ?, ?, ?, ?, ?) "
                "ON CONFLICT (kunci) DO UPDATE SET nama = excluded.nama, lat = excluded.lat, lng = excluded.lng, "
                "alamat = excluded.alamat, sumber = excluded.sumber, diubah = excluded.diubah",
                (kunci, nama, float(lat), float(lng), alamat or "", sumber, time.time()))
        self._q(f"DELETE FROM {PREFIKS}jarak WHERE asal = ? OR tujuan = ?", (kunci, kunci))

    def lokasi_hapus(self, kunci: str) -> None:
        self._q(f"DELETE FROM {PREFIKS}lokasi WHERE kunci = ?", (kunci,))
        self._q(f"DELETE FROM {PREFIKS}jarak WHERE asal = ? OR tujuan = ?", (kunci, kunci))

    def jarak_semua(self) -> dict[tuple[str, str], float]:
        """{(kunci asal, kunci tujuan): meter} jarak rute (Google Maps) yang sudah tersimpan."""
        r = self._q(f"SELECT asal, tujuan, meter FROM {PREFIKS}jarak", (), "semua")
        return {(x["asal"], x["tujuan"]): float(x["meter"]) for x in (self._kamus(y) for y in r)}

    def jarak_simpan(self, baris: list[tuple[str, str, float]], sumber: str = "google") -> None:
        t = time.time()
        for asal, tujuan, meter in baris:
            self._q(f"INSERT INTO {PREFIKS}jarak (asal, tujuan, meter, sumber, diubah) VALUES (?, ?, ?, ?, ?) "
                    "ON CONFLICT (asal, tujuan) DO UPDATE SET meter = excluded.meter, sumber = excluded.sumber, diubah = excluded.diubah",
                    (asal, tujuan, float(meter), sumber, t))

    # ------------------------------------------------------------------ riwayat SEMAR CODE (7 hari)
    def hs_simpan(self, pemilik: str, ringkas: str, isi: str) -> int:
        r = self._q(f"INSERT INTO {PREFIKS}hs (pemilik, dibuat, ringkas, isi) VALUES (?, ?, ?, ?) RETURNING id",
                    (pemilik or None, time.time(), ringkas[:300], isi), "satu")
        return int(r["id"])

    def hs_riwayat(self, pemilik: str | None, batas: int = 40) -> list[dict]:
        """Riwayat terbaru (tanpa isi lengkap). pemilik None = semua (admin)."""
        batas_waktu = time.time() - 7 * 86400
        if pemilik is None:
            r = self._q(f"SELECT id, pemilik, dibuat, ringkas FROM {PREFIKS}hs WHERE dibuat >= ? ORDER BY id DESC LIMIT {int(batas)}",
                        (batas_waktu,), "semua")
        else:
            r = self._q(f"SELECT id, pemilik, dibuat, ringkas FROM {PREFIKS}hs WHERE dibuat >= ? AND pemilik = ? ORDER BY id DESC LIMIT {int(batas)}",
                        (batas_waktu, pemilik), "semua")
        return [self._kamus(x) for x in r]

    def hs_ambil(self, id_: int, pemilik: str | None) -> dict | None:
        r = self._q(f"SELECT id, pemilik, dibuat, ringkas, isi FROM {PREFIKS}hs WHERE id = ?", (int(id_),), "satu")
        if r is None:
            return None
        d = self._kamus(r)
        return d if pemilik is None or d.get("pemilik") == pemilik else None

    def hs_hapus(self, id_: int, pemilik: str | None) -> None:
        if pemilik is None:
            self._q(f"DELETE FROM {PREFIKS}hs WHERE id = ?", (int(id_),))
        else:
            self._q(f"DELETE FROM {PREFIKS}hs WHERE id = ? AND pemilik = ?", (int(id_), pemilik))

    # ------------------------------------------------------------------ SHIFT KEK
    def kv_ambil(self, kunci: str) -> str | None:
        r = self._q(f"SELECT isi FROM {PREFIKS}shift_kv WHERE kunci = ?", (kunci,), "satu")
        return None if r is None else self._kamus(r)["isi"]

    def kv_simpan(self, kunci: str, isi: str) -> None:
        self._q(f"INSERT INTO {PREFIKS}shift_kv (kunci, isi, diubah) VALUES (?, ?, ?) "
                "ON CONFLICT (kunci) DO UPDATE SET isi = excluded.isi, diubah = excluded.diubah", (kunci, isi, time.time()))

    def shift_simpan(self, pemilik: str, periode: str, isi: str, ganti_id: int | None = None) -> int:
        """Simpan jadwal; bila ganti_id diberikan dan ada, jadwal itu diperbarui (suntingan manual) alih-alih membuat baru."""
        if ganti_id:
            self._q(f"UPDATE {PREFIKS}shift_jadwal SET isi = ?, periode = ? WHERE id = ?", (isi, periode, int(ganti_id)))
            if self._q(f"SELECT id FROM {PREFIKS}shift_jadwal WHERE id = ?", (int(ganti_id),), "satu") is not None:
                return int(ganti_id)
        r = self._q(f"INSERT INTO {PREFIKS}shift_jadwal (pemilik, dibuat, periode, isi) VALUES (?, ?, ?, ?) RETURNING id",
                    (pemilik or None, time.time(), periode[:80], isi), "satu")
        return int(r["id"])

    def shift_riwayat(self, batas: int = 30) -> list[dict]:
        r = self._q(f"SELECT id, pemilik, dibuat, periode FROM {PREFIKS}shift_jadwal ORDER BY id DESC LIMIT {int(batas)}", (), "semua")
        return [self._kamus(x) for x in r]

    def shift_ambil(self, id_: int) -> dict | None:
        r = self._q(f"SELECT id, pemilik, dibuat, periode, isi FROM {PREFIKS}shift_jadwal WHERE id = ?", (int(id_),), "satu")
        return None if r is None else self._kamus(r)

    def shift_hapus(self, id_: int) -> None:
        self._q(f"DELETE FROM {PREFIKS}shift_jadwal WHERE id = ?", (int(id_),))

    def meta_berkas(self, baris_ids: list[int]) -> dict[int, list[dict]]:
        if not baris_ids:
            return {}
        ph = ", ".join("?" for _ in baris_ids)
        r = self._q(f"SELECT {_KOLOM_META} FROM {PREFIKS}berkas WHERE baris_id IN ({ph}) ORDER BY id", tuple(baris_ids), "semua")
        hasil: dict[int, list[dict]] = {}
        for x in r:
            m = self._kamus(x)
            hasil.setdefault(int(m["baris_id"]), []).append(m)
        return hasil

    def ubah_nama_berkas(self, id_: int, nama: str) -> None:
        self._q(f"UPDATE {PREFIKS}berkas SET nama = ? WHERE id = ?", (nama, id_))

    def ambil_berkas(self, id_: int) -> dict | None:
        r = self._q(f"SELECT {_KOLOM_META}, data FROM {PREFIKS}berkas WHERE id = ?", (id_,), "satu")
        if r is None:
            return None
        m = self._kamus(r)
        m["data"] = bytes(m["data"])
        return m

    # ------------------------------------------------------------------ pemeliharaan
    def bersihkan(self) -> None:
        """Hapus baris dan berkas yang lebih tua dari MASA_SIMPAN_HARI."""
        batas = time.time() - MASA_SIMPAN_HARI * 86400
        self._q(f"DELETE FROM {PREFIKS}berkas WHERE dibuat < ?", (batas,))
        self._q(f"DELETE FROM {PREFIKS}baris WHERE dibuat < ?", (batas,))
        self._q(f"DELETE FROM {PREFIKS}berkas WHERE baris_id NOT IN (SELECT id FROM {PREFIKS}baris)")
        self._q(f"DELETE FROM {PREFIKS}hs WHERE dibuat < ?", (batas,))
        self._q(f"DELETE FROM {PREFIKS}shift_jadwal WHERE dibuat < ?", (time.time() - 90 * 86400,))     # jadwal shift disimpan 90 hari

    def ringkas(self, pemilik: str | None = None) -> dict:
        """Jumlah baris dan file; pemilik=None menghitung semuanya (admin)."""
        if pemilik is None:
            n_baris = self._q(f"SELECT COUNT(*) AS n FROM {PREFIKS}baris", (), "satu")["n"]
            r = self._q(f"SELECT COUNT(*) AS n, COALESCE(SUM(ukuran), 0) AS total FROM {PREFIKS}berkas", (), "satu")
        else:
            n_baris = self._q(f"SELECT COUNT(*) AS n FROM {PREFIKS}baris WHERE pemilik = ?", (pemilik,), "satu")["n"]
            r = self._q(f"SELECT COUNT(*) AS n, COALESCE(SUM(ukuran), 0) AS total FROM {PREFIKS}berkas "
                        f"WHERE baris_id IN (SELECT id FROM {PREFIKS}baris WHERE pemilik = ?)", (pemilik,), "satu")
        return {"jenis": self.jenis, "baris": int(n_baris), "berkas": int(r["n"]), "byte": int(r["total"])}


# ===========================================================================
# Persiapan berkas sebelum disimpan: ganti nama, kompres menjadi sekitar 10% (50 sampai 250 KB)
# ===========================================================================
def nama_dokumentasi(nama: str, nomor: str = "") -> str:
    """'label plywood.jpg' + nomor '019285' -> '019285 - label plywood.jpg'. Tanpa nomor, nama tidak diubah
    (selain karakter terlarang di nama file). Nama yang sudah diawali nomor itu tidak diberi awalan dua kali."""
    nama = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", Path(str(nama or "")).name).strip() or "berkas"
    nomor = re.sub(r"\s+", " ", str(nomor or "")).strip()
    if not nomor or nama.startswith(f"{nomor} - "):
        return nama
    return f"{nomor} - {nama}"


def ganti_nomor_nama(nama: str, nomor_lama: str, nomor_baru: str) -> str:
    """Nama file setelah nomor pendaftaran dikoreksi: awalan lama dibuang, awalan baru dipasang (tanpa nomor baru: tanpa awalan)."""
    nomor_lama = re.sub(r"\s+", " ", str(nomor_lama or "")).strip()
    dasar = nama[len(nomor_lama) + 3:] if nomor_lama and nama.startswith(f"{nomor_lama} - ") else nama
    return nama_dokumentasi(dasar, nomor_baru)


def _jpeg(im, kualitas: int) -> bytes:
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=kualitas, optimize=True)
    return buf.getvalue()


def kompres_jpeg(im, target: int) -> bytes:
    """JPEG dengan kualitas tertinggi yang ukurannya <= target byte. Bila kualitas KUALITAS_MIN pun belum cukup,
    gambar dikecilkan bertahap (SISI_MIN batasnya). Bila target tetap tak tercapai, dipakai hasil terkecil."""
    from PIL import Image
    cur, terkecil = im, None
    while True:
        data = _jpeg(cur, KUALITAS_MIN)
        if terkecil is None or len(data) < len(terkecil):
            terkecil = data
        if len(data) <= target:
            terbaik, lo, hi = data, KUALITAS_MIN + 1, KUALITAS_MAKS      # cari kualitas tertinggi yang masih muat
            while lo <= hi:
                q = (lo + hi) // 2
                d = _jpeg(cur, q)
                if len(d) <= target:
                    terbaik, lo = d, q + 1
                else:
                    hi = q - 1
            return terbaik
        if max(cur.size) * 0.85 < SISI_MIN:
            return terkecil
        cur = cur.resize((max(1, round(cur.width * 0.85)), max(1, round(cur.height * 0.85))), Image.LANCZOS)


def kompres_pdf(data: bytes, target: int) -> bytes:
    """PDF dikecilkan sampai <= target byte bila bisa: pemampatan isi, lalu gambar di dalamnya diturunkan kualitasnya dan
    dikecilkan bertahap. PDF yang hanya berisi teks/vektor tidak bisa dikecilkan banyak. Mengembalikan hasil terkecil
    (PDF asli bila tidak ada yang lebih kecil); pemanggil memeriksa apakah targetnya tercapai."""
    try:
        from pypdf import PdfReader, PdfWriter
    except ImportError:
        return data
    from PIL import Image
    terbaik = data
    mulai = time.time()
    ada_gambar = True
    # (kualitas JPEG, skala ukuran piksel gambar); None = hanya pemampatan tanpa mengubah gambar
    for kualitas, skala in ((None, 1.0), (70, 1.0), (60, 0.8), (50, 0.65), (45, 0.5), (40, 0.4), (35, 0.3), (30, 0.22)):
        if kualitas is not None and (not ada_gambar or time.time() - mulai > 20):
            break                                   # tanpa gambar tak ada yang bisa dikecilkan lagi; waktu juga dibatasi
        try:
            w = PdfWriter(clone_from=PdfReader(io.BytesIO(data)))
            jumlah_gambar = 0
            for hal in w.pages:
                if kualitas is None:
                    hal.compress_content_streams()
                    try:
                        jumlah_gambar += len(list(hal.images))
                    except Exception:   # noqa: BLE001
                        pass
                else:
                    for gambar in list(hal.images):
                        try:
                            im = gambar.image.convert("RGB")
                            if skala < 1.0:
                                im = im.resize((max(1, round(im.width * skala)), max(1, round(im.height * skala))), Image.LANCZOS)
                            gambar.replace(im, quality=kualitas)
                        except Exception:       # noqa: BLE001  (gambar yang tak bisa diolah dibiarkan)
                            continue
            w.compress_identical_objects(remove_identicals=True, remove_orphans=True)
            buf = io.BytesIO()
            w.write(buf)
            hasil = buf.getvalue()
            if kualitas is None:
                ada_gambar = jumlah_gambar > 0
        except Exception:       # noqa: BLE001  (PDF terenkripsi/rusak: simpan apa adanya)
            break
        if len(hasil) < len(terbaik):
            terbaik = hasil
        if len(terbaik) <= target:
            break
    return terbaik


def _hampir_abu(im) -> bool:
    from PIL import ImageChops
    d = ImageChops.difference(im, im.convert("L").convert("RGB")).getextrema()
    return max(x[1] for x in d) < 24


def pdf_jadi_gambar(data: bytes, target: int) -> bytes | None:
    """Cadangan untuk PDF yang tak bisa dikecilkan dengan cara biasa (teks/vektor berat, gambar yang tak bisa diolah): tiap halaman
    dirender menjadi gambar JPEG lalu dirakit lagi menjadi PDF dengan ukuran halaman yang sama. Resolusi dan kualitas diturunkan
    bertahap sampai muat. Teks pada PDF hasilnya tidak bisa diseleksi. None bila pustaka render tidak ada atau PDF terlalu panjang."""
    try:
        import pypdfium2 as pdfium
        from pypdf import PdfReader, PdfWriter
        from PIL import Image
    except ImportError:
        return None
    try:
        pdf = pdfium.PdfDocument(data)
        n = len(pdf)
    except Exception:           # noqa: BLE001  (terenkripsi atau rusak)
        return None
    if n == 0 or n > 80:
        return None
    terbaik = None
    mulai = time.time()
    tingkat = ((130, 60), (110, 55), (90, 50), (75, 45), (62, 40), (52, 35))
    tingkat = tingkat if n <= 3 else (tingkat[1:] if n <= 10 else tingkat[2:])      # PDF panjang mulai dari resolusi lebih rendah
    for dpi, q in tingkat:
        if terbaik is not None and time.time() - mulai > 25:
            break
        w = PdfWriter()
        try:
            for i in range(n):
                im = pdf[i].render(scale=dpi / 72).to_pil().convert("RGB")
                if _hampir_abu(im):
                    im = im.convert("L")
                b = io.BytesIO()
                im.save(b, "PDF", resolution=dpi, quality=q)
                w.append(PdfReader(io.BytesIO(b.getvalue())))
            buf = io.BytesIO()
            w.write(buf)
        except Exception:       # noqa: BLE001
            return terbaik
        hasil = buf.getvalue()
        if terbaik is None or len(hasil) < len(terbaik):
            terbaik = hasil
        if len(hasil) <= target:
            break
    return terbaik


def _buka_heif() -> None:
    """Foto HEIC/HEIF (iPhone) bisa dibuka bila pillow-heif terpasang."""
    try:
        import pillow_heif
        pillow_heif.register_heif_opener()
    except Exception:           # noqa: BLE001
        pass


_FORMAT_ASLI = {"JPEG": ("image/jpeg", ".jpg"), "PNG": ("image/png", ".png"), "WEBP": ("image/webp", ".webp")}


def siapkan_untuk_simpan(nama: str, data: bytes, nomor: str = "") -> tuple[str, str, bytes, str]:
    """Seperti siapkan_dengan_catatan tetapi tanpa catatan (kompatibel dengan pemanggil lama)."""
    return siapkan_dengan_catatan(nama, data, nomor)[:4]


def siapkan_dengan_catatan(nama: str, data: bytes, nomor: str = "") -> tuple[str, str, bytes, str, str]:
    """Kembalikan (nama, mime, data, mini_base64, catatan).
    - Nama diganti menjadi '<nomor> - <nama>' (nomor = nomor pendaftaran dokumen) bila nomor ada.
    - Ukuran akhir dituju sekitar 10% dari ukuran asli, paling besar 250 KB dan tidak dipaksa di bawah 50 KB (target_ukuran).
    - Foto (JPEG, PNG, WebP, HEIC, GIF, BMP, TIFF) dikompres ke JPEG seperlunya (sisi terpanjang paling besar SISI_SIMPAN) dan diberi
      gambar kecil untuk sel sheet. Foto JPEG/PNG/WebP yang sudah di bawah targetnya disimpan apa adanya.
    - PDF dimampatkan; bila masih di atas target, halamannya dijadikan gambar (pdf_jadi_gambar). File jenis lain tidak bisa
      dikompres dan disimpan apa adanya. catatan berisi hal yang perlu diketahui pengguna (kosong bila tidak ada)."""
    target = target_ukuran(len(data))
    if data[:5] == b"%PDF-":
        isi, catatan = kompres_pdf(data, target), ""
        if len(isi) > target:
            gambar = pdf_jadi_gambar(data, target)
            if gambar is not None and len(gambar) < len(isi):
                isi, catatan = gambar, "PDF dikompres dengan mengubah halaman menjadi gambar (teks pada PDF tidak bisa diseleksi lagi)."
        return nama_dokumentasi(nama, nomor), "application/pdf", isi, "", catatan
    _buka_heif()
    try:
        from PIL import Image, ImageOps
        im = Image.open(io.BytesIO(data))
        orientasi = im.getexif().get(274, 1)
        format_asli = im.format
        asli = (format_asli in _FORMAT_ASLI and len(data) <= target and max(im.size) <= SISI_SIMPAN and orientasi in (0, 1)
                and not getattr(im, "is_animated", False) and (format_asli != "JPEG" or im.mode in ("RGB", "L")))
        im = ImageOps.exif_transpose(im)
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGBA")
            latar = Image.new("RGB", im.size, "white")
            latar.paste(im, mask=im.split()[3])
            im = latar
        else:
            im = im.convert("RGB")
        besar = im.copy()
        besar.thumbnail((SISI_SIMPAN, SISI_SIMPAN), Image.LANCZOS)
        kecil = im.copy()
        kecil.thumbnail((SISI_MINI, SISI_MINI), Image.LANCZOS)
        mini = base64.b64encode(_jpeg(kecil, 70)).decode()
        stem = Path(Path(str(nama or "berkas")).name).stem
        if asli:                                         # sudah kecil: simpan apa adanya, jenis dan ekstensi aslinya
            mime, ext = _FORMAT_ASLI[format_asli]
            return nama_dokumentasi(stem + ext, nomor), mime, data, mini, ""
        return nama_dokumentasi(stem + ".jpg", nomor), "image/jpeg", kompres_jpeg(besar, target), mini, ""
    except Exception:       # noqa: BLE001  (bukan gambar yang dikenal: simpan apa adanya)
        import mimetypes
        return nama_dokumentasi(nama, nomor), mimetypes.guess_type(str(nama))[0] or "application/octet-stream", data, "", ""


UKURAN_CETAK = 700                       # sisi terpanjang (piksel) gambar cetak: cukup untuk 9 foto per lembar A4, hemat tinta dan waktu cetak
KUALITAS_CETAK = 40


def gambar_cetak(data: bytes, nama: str = "", sisa: int = 90) -> list[bytes]:
    """Ubah satu file dokumentasi menjadi gambar siap cetak: hitam putih (skala abu-abu), resolusi dan kualitas rendah (JPEG).
    Foto menjadi satu gambar; PDF menjadi satu gambar per halaman (maksimal `sisa` halaman). File jenis lain (doc, xls, zip, ...)
    tidak bisa dicetak sebagai gambar dan menghasilkan daftar kosong."""
    from PIL import Image, ImageOps

    def jpeg_abu(im) -> bytes:
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGBA")
            latar = Image.new("RGB", im.size, "white")
            latar.paste(im, mask=im.split()[3])
            im = latar
        im = im.convert("L")
        im.thumbnail((UKURAN_CETAK, UKURAN_CETAK), Image.LANCZOS)
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=KUALITAS_CETAK, optimize=True)
        return buf.getvalue()

    if sisa <= 0:
        return []
    if data[:5] == b"%PDF-":
        try:
            import pypdfium2 as pdfium
            pdf = pdfium.PdfDocument(data)
            hasil = []
            for i in range(min(len(pdf), sisa)):
                lebar, tinggi = pdf[i].get_size()
                im = pdf[i].render(scale=UKURAN_CETAK / max(lebar, tinggi, 1.0)).to_pil()
                hasil.append(jpeg_abu(im))
            return hasil
        except Exception:       # noqa: BLE001  (pustaka render tidak ada, PDF terenkripsi atau rusak)
            return []
    _buka_heif()
    try:
        im = ImageOps.exif_transpose(Image.open(io.BytesIO(data)))
        return [jpeg_abu(im)]
    except Exception:           # noqa: BLE001  (bukan gambar)
        return []


def simpan_berkas_baris(db: Penyimpanan, baris_id: int, daftar: list[tuple[str, str, bytes]],
                        nomor: str = "") -> tuple[list[dict], list[str]]:
    """Simpan banyak berkas [(slot, nama, data)] untuk satu baris. `nomor` = nomor pendaftaran dokumen, dipakai sebagai
    awalan nama file. Mengembalikan (meta berkas, peringatan)."""
    meta, peringatan = [], []
    for slot, nama, data in daftar:
        if len(data) > MAKS_BYTE_BERKAS:
            peringatan.append(f"{nama} tidak disimpan di dokumentasi karena lebih dari {MAKS_BYTE_BERKAS // (1024 * 1024)} MB.")
            continue
        n, mime, isi, mini, catatan = siapkan_dengan_catatan(nama, data, nomor)
        if catatan:
            peringatan.append(f"{nama}: {catatan}")
        if len(isi) > BATAS_MAKS_BYTE or len(isi) > max(target_ukuran(len(data)), BATAS_MIN_BYTE) * 1.1:
            peringatan.append(f"{nama} disimpan {len(isi) // 1024} KB (asli {len(data) // 1024} KB) karena tidak bisa dikompres sampai "
                              f"{target_ukuran(len(data)) // 1024} KB (jenis file ini tidak bisa dikecilkan lagi).")
        for percobaan in range(2):          # sekali lagi bila gagal (sambungan database sesaat putus)
            try:
                meta.append(db.simpan_berkas(baris_id, slot, n, mime, isi, mini))
                break
            except Exception as e:      # noqa: BLE001
                if percobaan:
                    peringatan.append(f"{nama} gagal disimpan di dokumentasi ({type(e).__name__}: {str(e)[:140]}).")
                else:
                    time.sleep(0.8)
    return meta, peringatan


# ===========================================================================
# Baris sheet <-> JSON
# ===========================================================================
def _enkode(o):
    if isinstance(o, jam):
        return {"__jam__": o.strftime("%H:%M:%S")}
    if is_dataclass(o):
        return {"__pengaturan__": asdict(o)}
    return str(o)


def _dekode(d: dict):
    if "__jam__" in d:
        h, m, *s = (int(x) for x in d["__jam__"].split(":"))
        return jam(h, m, s[0] if s else 0)
    if "__pengaturan__" in d:
        import pemeriksaan as PM
        nilai = {k: v for k, v in d["__pengaturan__"].items() if k in PM.Pengaturan.__dataclass_fields__}
        return PM.Pengaturan(**nilai)
    return d


def baris_ke_json(b: dict) -> str:
    """Serialisasi baris untuk database. Foto (b64) dan id/berkas tidak ikut: foto ada di tabel berkas."""
    salin = {k: v for k, v in b.items() if k not in ("id", "berkas")}
    ctx = salin.get("_ctx")
    if isinstance(ctx, dict):
        salin["_ctx"] = {"ocr": ctx.get("ocr", []), "sumber": ctx.get("sumber", []), "gambar": [],
                         "pengaturan": ctx.get("pengaturan")}
    return json.dumps(salin, default=_enkode, ensure_ascii=False)


def baris_dari_json(isi: str, id_: int, meta: list[dict] | None = None) -> dict:
    b = json.loads(isi, object_hook=_dekode)
    b["id"] = int(id_)
    b["berkas"] = meta or []
    return b
