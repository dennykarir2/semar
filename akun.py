"""
Akun pengguna SEMAR: pendaftaran, masuk (login), persetujuan admin, dan pengelolaan akun.

  - Tiga jenis akun (peran):
      admin   : semua halaman, tanpa batas.
      pegawai : Pegawai BC. Halaman Dashboard, Semar (chat), dan Pemeriksaan Barang. Masuk dengan NIP (18 digit).
      jasa    : Pengguna Jasa. Hanya halaman Semar (chat). Masuk dengan NIK (16 digit) karena tidak punya NIP.
  - Pendaftaran Pegawai BC meminta: Nama, NIP, Jabatan, Satker, Seksi, nomor WhatsApp, dan kata sandi.
    Pendaftaran Pengguna Jasa meminta: Nama, NIK, nomor WhatsApp, dan kata sandi.
  - Akun baru berstatus "menunggu" sampai admin menyetujuinya. Admin pertama ditentukan oleh SEMAR_ADMIN_NIP (di server),
    atau pendaftar Pegawai BC pertama bila dijalankan di komputer sendiri.
  - Kata sandi disimpan sebagai hash PBKDF2-SHA256 dengan garam acak (tidak pernah sebagai teks).
  - 5 kali salah berturut-turut mengunci akun selama 15 menit.
  - Sesi masuk disimpan di database (tabel sesi): setelah halaman di-refresh atau sambungan terputus, pengguna tetap masuk
    selama tidak diam lebih dari IDLE_MENIT (2 jam). Peramban hanya menyimpan kunci acak; di database hanya hash-nya.

Berkas ini tidak memakai Streamlit. Tabel akun dibuat oleh penyimpanan.py.
"""

from __future__ import annotations

import base64
import hashlib
import hmac
import os
import re
import secrets
import time

from penyimpanan import PREFIKS, Penyimpanan

ITERASI = 600_000
MAKS_GAGAL = 5
KUNCI_MENIT = 15
MIN_SANDI = 8
IDLE_MENIT = 120                 # batas waktu diam: tanpa aktivitas selama ini, pengguna harus masuk lagi
SENTUH_DETIK = 60                # aktivitas dicatat ke database paling sering sekali per ini
PANJANG_NIP = 18
PANJANG_NIK = 16
PERAN_ADMIN, PERAN_PEGAWAI, PERAN_JASA = "admin", "pegawai", "jasa"
PERAN = (PERAN_ADMIN, PERAN_PEGAWAI, PERAN_JASA)
LABEL_PERAN = {PERAN_ADMIN: "Admin", PERAN_PEGAWAI: "Pegawai BC", PERAN_JASA: "Pengguna Jasa"}
# halaman yang boleh dibuka tiap peran (nama halaman sama dengan di app_web.py)
HALAMAN_PERAN = {
    PERAN_ADMIN: ("Dashboard", "Semar", "Pemeriksaan Barang", "SEMAR CODE", "SHIFT KEK", "Pengguna"),
    PERAN_PEGAWAI: ("Dashboard", "Semar", "Pemeriksaan Barang", "SEMAR CODE", "SHIFT KEK"),
    PERAN_JASA: ("Semar",),
}
TABEL = f"{PREFIKS}pengguna"
TABEL_SESI = f"{PREFIKS}sesi"
KOLOM_PUBLIK = "id, nip, nama, jabatan, satker, seksi, peran, status, dibuat, masuk_terakhir, whatsapp"


# ===========================================================================
# Kata sandi
# ===========================================================================
def hash_sandi(sandi: str, garam: bytes | None = None, iterasi: int = ITERASI) -> str:
    garam = garam or os.urandom(16)
    h = hashlib.pbkdf2_hmac("sha256", sandi.encode("utf-8"), garam, iterasi)
    return f"pbkdf2_sha256${iterasi}${base64.b64encode(garam).decode()}${base64.b64encode(h).decode()}"


def cek_sandi(sandi: str, tersimpan: str) -> bool:
    try:
        skema, iterasi, garam, h = tersimpan.split("$")
        if skema != "pbkdf2_sha256":
            return False
        baru = hashlib.pbkdf2_hmac("sha256", sandi.encode("utf-8"), base64.b64decode(garam), int(iterasi))
        return hmac.compare_digest(baru, base64.b64decode(h))
    except (ValueError, TypeError):
        return False


_HASH_PALSU = None


def _hash_palsu() -> str:
    """Hash untuk NIP yang tidak ada, agar waktu respons tidak membocorkan apakah NIP terdaftar."""
    global _HASH_PALSU
    if _HASH_PALSU is None:
        _HASH_PALSU = hash_sandi("tidak-dipakai")
    return _HASH_PALSU


def sandi_sementara() -> str:
    return secrets.token_urlsafe(9)


# ===========================================================================
# Validasi
# ===========================================================================
def bersihkan_nip(teks: str) -> str:
    """Ambil angkanya saja ('19900101 201501 1 001' -> '199001012015011001'). Dipakai juga untuk NIK."""
    return re.sub(r"\D", "", teks or "")


def label_id(jenis: str) -> str:
    return "NIK" if jenis == PERAN_JASA else "NIP"


def normalisasi_wa(teks: str) -> str:
    """Nomor WhatsApp dalam bentuk 62xxxxxxxxxx ('0812-3456-7890', '+62 812 3456 7890', '812...' -> '6281234567890')."""
    d = re.sub(r"\D", "", teks or "")
    if d.startswith("620"):
        d = "62" + d[3:]
    elif d.startswith("0"):
        d = "62" + d[1:]
    elif d.startswith("8"):
        d = "62" + d
    return d


def wa_valid(d: str) -> bool:
    """Nomor seluler Indonesia: 62 + 8 + 7 sampai 12 angka."""
    return re.fullmatch(r"628\d{7,12}", d or "") is not None


def tampil_wa(d: str) -> str:
    return f"+{d}" if d else "-"


def _spasi(teks: str) -> str:
    return re.sub(r"\s+", " ", teks or "").strip()


def validasi_daftar(nama: str, nip: str, jabatan: str, satker: str, seksi: str, sandi: str, ulang: str,
                    jenis: str = PERAN_PEGAWAI, whatsapp: str = "") -> list[str]:
    """jenis: 'pegawai' (NIP 18 digit; Jabatan, Satker, Seksi wajib) atau 'jasa' (NIK 16 digit). Nomor WhatsApp wajib untuk keduanya."""
    galat = []
    if jenis not in (PERAN_PEGAWAI, PERAN_JASA):
        return ["Jenis akun tidak dikenal."]
    if len(_spasi(nama)) < 3:
        galat.append("Nama wajib diisi.")
    n = bersihkan_nip(nip)
    panjang = PANJANG_NIK if jenis == PERAN_JASA else PANJANG_NIP
    if len(n) != panjang:
        galat.append(f"{label_id(jenis)} harus {panjang} digit (terisi {len(n)} digit).")
    if jenis == PERAN_PEGAWAI:
        for label, v in (("Jabatan", jabatan), ("Satker", satker), ("Seksi", seksi)):
            if not _spasi(v):
                galat.append(f"{label} wajib diisi.")
    if not (whatsapp or "").strip():
        galat.append("Nomor WhatsApp wajib diisi.")
    elif not wa_valid(normalisasi_wa(whatsapp)):
        galat.append("Nomor WhatsApp tidak valid. Tulis nomor seluler Indonesia, mis. 081234567890.")
    if len(sandi) < MIN_SANDI:
        galat.append(f"Kata sandi minimal {MIN_SANDI} karakter.")
    elif n and n in sandi:
        galat.append("Kata sandi tidak boleh mengandung NIP.")
    if sandi != ulang:
        galat.append("Ulangi kata sandi tidak sama.")
    return galat


# ===========================================================================
# Akun
# ===========================================================================
class Akun:
    def __init__(self, db: Penyimpanan):
        self.db = db

    # ------------------------------------------------------------------ baca
    def _satu(self, nip: str) -> dict | None:
        r = self.db._q(f"SELECT * FROM {TABEL} WHERE nip = ?", (nip,), "satu")
        return self.db._kamus(r) if r is not None else None

    def jumlah_pengguna(self) -> int:
        return int(self.db._q(f"SELECT COUNT(*) AS n FROM {TABEL}", (), "satu")["n"])

    def jumlah_admin_aktif(self) -> int:
        return int(self.db._q(f"SELECT COUNT(*) AS n FROM {TABEL} WHERE peran = 'admin' AND status = 'aktif'", (), "satu")["n"])

    def daftar_pengguna(self) -> list[dict]:
        r = self.db._q(f"SELECT {KOLOM_PUBLIK} FROM {TABEL} ORDER BY id", (), "semua")
        return [self.db._kamus(x) for x in r]

    # ------------------------------------------------------------------ daftar
    def daftar(self, nama: str, nip: str, jabatan: str, satker: str, seksi: str, sandi: str, ulang: str,
               admin_nip: str = "", online: bool = False, jenis: str = PERAN_PEGAWAI,
               whatsapp: str = "") -> tuple[bool, str, str]:
        """Daftarkan akun. `nip` berisi NIP (jenis 'pegawai') atau NIK (jenis 'jasa').
        Mengembalikan (berhasil, pesan, status). status: 'aktif' | 'menunggu' | ''."""
        galat = validasi_daftar(nama, nip, jabatan, satker, seksi, sandi, ulang, jenis, whatsapp)
        if galat:
            return False, " ".join(galat), ""
        n = bersihkan_nip(nip)
        wa = normalisasi_wa(whatsapp)
        label = label_id(jenis)
        admin_nip = bersihkan_nip(admin_nip)
        if online and not admin_nip:
            return False, "Pendaftaran belum dibuka: admin belum ditentukan (SEMAR_ADMIN_NIP di Secrets).", ""
        if self._satu(n) is not None:
            return False, f"{label} ini sudah terdaftar. Silakan masuk, atau hubungi admin bila lupa kata sandi.", ""
        pertama = self.jumlah_pengguna() == 0
        # admin hanya bisa berasal dari pendaftaran Pegawai BC (punya NIP)
        admin = jenis == PERAN_PEGAWAI and ((admin_nip != "" and n == admin_nip) or (not online and pertama))
        peran, status = (PERAN_ADMIN, "aktif") if admin else (jenis, "menunggu")
        if jenis == PERAN_JASA:
            jabatan = satker = seksi = ""
        try:
            self.db._q(f"INSERT INTO {TABEL} (nip, nama, jabatan, satker, seksi, sandi, peran, status, dibuat, whatsapp) "
                       "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                       (n, _spasi(nama), _spasi(jabatan), _spasi(satker), _spasi(seksi), hash_sandi(sandi), peran, status,
                        time.time(), wa))
        except Exception:        # noqa: BLE001  (NIP/NIK ganda pada pendaftaran serentak, dst.)
            if self._satu(n) is not None:
                return False, f"{label} ini sudah terdaftar.", ""
            raise
        if admin:
            return True, "Akun admin dibuat dan langsung aktif. Silakan masuk.", status
        return True, "Pendaftaran berhasil. Akun Anda menunggu persetujuan admin sebelum bisa dipakai.", status

    # ------------------------------------------------------------------ masuk
    def masuk(self, nip: str, sandi: str) -> tuple[dict | None, str]:
        """Periksa NIP dan kata sandi. Mengembalikan (pengguna atau None, pesan galat)."""
        n = bersihkan_nip(nip)
        umum = "NIP/NIK atau kata sandi salah."
        u = self._satu(n) if n else None
        if u is None:
            cek_sandi(sandi, _hash_palsu())
            return None, umum
        sekarang = time.time()
        if u["terkunci_sampai"] > sekarang:
            menit = int((u["terkunci_sampai"] - sekarang) // 60) + 1
            return None, f"Terlalu banyak percobaan salah. Akun dikunci sementara, coba lagi dalam {menit} menit."
        if not cek_sandi(sandi, u["sandi"]):
            gagal = u["gagal"] + 1
            if gagal >= MAKS_GAGAL:
                self.db._q(f"UPDATE {TABEL} SET gagal = 0, terkunci_sampai = ? WHERE id = ?", (sekarang + KUNCI_MENIT * 60, u["id"]))
                return None, f"Terlalu banyak percobaan salah. Akun dikunci {KUNCI_MENIT} menit."
            self.db._q(f"UPDATE {TABEL} SET gagal = ? WHERE id = ?", (gagal, u["id"]))
            return None, umum
        if u["status"] == "menunggu":
            return None, "Akun Anda masih menunggu persetujuan admin."
        if u["status"] != "aktif":
            return None, "Akun Anda dinonaktifkan. Hubungi admin."
        self.db._q(f"UPDATE {TABEL} SET gagal = 0, terkunci_sampai = 0, masuk_terakhir = ? WHERE id = ?", (sekarang, u["id"]))
        return self._data_masuk(u), ""

    @staticmethod
    def _data_masuk(u: dict) -> dict:
        return {**{k: u[k] for k in ("id", "nip", "nama", "jabatan", "satker", "seksi", "peran")}, "whatsapp": u.get("whatsapp") or ""}

    # ------------------------------------------------------------------ sesi (tetap masuk setelah refresh, batas diam 2 jam)
    @staticmethod
    def _hash_kunci(kunci: str) -> str:
        return hashlib.sha256((kunci or "").encode("utf-8")).hexdigest()

    def buat_sesi(self, id_: int) -> str:
        """Sesi baru untuk pengguna; mengembalikan kunci acak untuk disimpan di peramban (database hanya menyimpan hash-nya)."""
        kunci = secrets.token_urlsafe(32)
        t = time.time()
        self.db._q(f"DELETE FROM {TABEL_SESI} WHERE aktif_terakhir < ?", (t - IDLE_MENIT * 60,))      # sesi kedaluwarsa dibuang
        self.db._q(f"INSERT INTO {TABEL_SESI} (kunci, pengguna_id, dibuat, aktif_terakhir) VALUES (?, ?, ?, ?)",
                   (self._hash_kunci(kunci), id_, t, t))
        return kunci

    def pulihkan_sesi(self, kunci: str) -> dict | None:
        """Pengguna dari kunci sesi bila sesi belum lewat batas diam dan akunnya masih aktif; kalau tidak, None."""
        if not kunci or len(kunci) > 200:
            return None
        h = self._hash_kunci(kunci)
        r = self.db._q(f"SELECT id, pengguna_id, aktif_terakhir FROM {TABEL_SESI} WHERE kunci = ?", (h,), "satu")
        if r is None:
            return None
        sekarang = time.time()
        if sekarang - float(r["aktif_terakhir"]) > IDLE_MENIT * 60:
            self.db._q(f"DELETE FROM {TABEL_SESI} WHERE id = ?", (r["id"],))
            return None
        u = self.db._q(f"SELECT * FROM {TABEL} WHERE id = ?", (r["pengguna_id"],), "satu")
        if u is None or u["status"] != "aktif":
            self.db._q(f"DELETE FROM {TABEL_SESI} WHERE id = ?", (r["id"],))
            return None
        self.db._q(f"UPDATE {TABEL_SESI} SET aktif_terakhir = ? WHERE id = ?", (sekarang, r["id"]))
        return self._data_masuk(self.db._kamus(u))

    def sentuh_sesi(self, kunci: str) -> bool:
        """Catat aktivitas. False bila sesi sudah tidak ada atau sudah lewat batas diam (pengguna harus masuk lagi)."""
        if not kunci:
            return False
        h = self._hash_kunci(kunci)
        r = self.db._q(f"SELECT id, aktif_terakhir FROM {TABEL_SESI} WHERE kunci = ?", (h,), "satu")
        if r is None:
            return False
        sekarang = time.time()
        if sekarang - float(r["aktif_terakhir"]) > IDLE_MENIT * 60:
            self.db._q(f"DELETE FROM {TABEL_SESI} WHERE id = ?", (r["id"],))
            return False
        self.db._q(f"UPDATE {TABEL_SESI} SET aktif_terakhir = ? WHERE id = ?", (sekarang, r["id"]))
        return True

    def akhiri_sesi(self, kunci: str) -> None:
        if kunci:
            self.db._q(f"DELETE FROM {TABEL_SESI} WHERE kunci = ?", (self._hash_kunci(kunci),))

    def akhiri_semua_sesi(self, id_: int, kecuali: str = "") -> None:
        """Akhiri semua sesi akun; `kecuali` = kunci sesi yang tetap dipertahankan (sesi yang sedang dipakai mengganti sandi)."""
        if kecuali:
            self.db._q(f"DELETE FROM {TABEL_SESI} WHERE pengguna_id = ? AND kunci <> ?", (id_, self._hash_kunci(kecuali)))
        else:
            self.db._q(f"DELETE FROM {TABEL_SESI} WHERE pengguna_id = ?", (id_,))

    def masih_berlaku(self, id_: int) -> dict | None:
        """Data terbaru pengguna bila akunnya masih aktif (dipakai agar akun yang dinonaktifkan langsung tertutup)."""
        r = self.db._q(f"SELECT {KOLOM_PUBLIK} FROM {TABEL} WHERE id = ?", (id_,), "satu")
        if r is None:
            return None
        u = self.db._kamus(r)
        return u if u["status"] == "aktif" else None

    # ------------------------------------------------------------------ kelola
    def atur_status(self, id_: int, status: str) -> None:
        if status not in ("aktif", "menunggu", "nonaktif"):
            raise ValueError(status)
        self.db._q(f"UPDATE {TABEL} SET status = ? WHERE id = ?", (status, id_))
        if status != "aktif":
            self.akhiri_semua_sesi(id_)

    def atur_peran(self, id_: int, peran: str) -> None:
        if peran not in PERAN:
            raise ValueError(peran)
        self.db._q(f"UPDATE {TABEL} SET peran = ? WHERE id = ?", (peran, id_))

    def atur_whatsapp(self, id_: int, whatsapp: str) -> tuple[bool, str]:
        wa = normalisasi_wa(whatsapp)
        if not wa_valid(wa):
            return False, "Nomor WhatsApp tidak valid. Tulis nomor seluler Indonesia, mis. 081234567890."
        self.db._q(f"UPDATE {TABEL} SET whatsapp = ? WHERE id = ?", (wa, id_))
        return True, "Nomor WhatsApp disimpan."

    def atur_sandi(self, id_: int, sandi_baru: str, sesi_tetap: str = "") -> None:
        self.db._q(f"UPDATE {TABEL} SET sandi = ?, gagal = 0, terkunci_sampai = 0 WHERE id = ?", (hash_sandi(sandi_baru), id_))
        self.akhiri_semua_sesi(id_, sesi_tetap)

    def ganti_sandi(self, id_: int, lama: str, baru: str, ulang: str, nip: str, sesi_tetap: str = "") -> tuple[bool, str]:
        r = self.db._q(f"SELECT sandi FROM {TABEL} WHERE id = ?", (id_,), "satu")
        if r is None or not cek_sandi(lama, r["sandi"]):
            return False, "Kata sandi lama salah."
        if len(baru) < MIN_SANDI:
            return False, f"Kata sandi baru minimal {MIN_SANDI} karakter."
        if nip and nip in baru:
            return False, "Kata sandi tidak boleh mengandung NIP."
        if baru != ulang:
            return False, "Ulangi kata sandi tidak sama."
        self.atur_sandi(id_, baru, sesi_tetap)
        return True, "Kata sandi diganti."

    def hapus(self, id_: int) -> None:
        self.akhiri_semua_sesi(id_)
        self.db._q(f"DELETE FROM {TABEL} WHERE id = ?", (id_,))
