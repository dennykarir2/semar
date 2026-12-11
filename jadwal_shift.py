"""
SHIFT KEK: penyusunan jadwal shift bulanan (periode berapa pun, bawaan 4 minggu) dengan output sheet seperti contoh.

Kode sel jadwal:  P = pagi (08.00 s.d 17.00)    M1 = malam 1 (16.00 s.d 23.55)    M2 = malam 2 (00.05 s.d 08.45)
                  OFF = libur                    CT / CAP / CS / ST / LP = cuti, surat tugas, dst. (dihitung di baris Cuti / Surat Tugas)

Aturan yang dipelajari dari jadwal contoh:
  - Kebutuhan per hari (pegawai shift + perbantuan): hari kerja P 5 (boleh 6), hari libur / tanggal merah P 2, M1 4, M2 4.
  - M1 selalu disusul M2 pada hari berikutnya (satu "pasangan malam"). M1 pada hari terakhir periode berlanjut ke M2 di hari
    pertama periode berikutnya (diisikan sebagai "lanjutan malam").
  - Pegawai "Tetap Pagi" tidak ikut dihitung: P pada hari kerja, OFF pada Sabtu, Minggu, dan tanggal merah.
  - Pegawai perbantuan memakai shift yang sama dan bisa dibatasi masa aktifnya lewat request.
  - Beban kerja, jumlah pasangan malam, dan kerja di hari libur dibagi seadil mungkin (dinormalkan dengan jumlah hari tersedia).

Setiap pegawai punya kolom request berbahasa Indonesia, mis. "libur sabtu minggu; libur 9-11; cuti tahunan 21-23;
tidak malam; aktif sampai 19; usahakan libur 14". Pembaca request ada di parse_request; request yang tidak dipahami dilaporkan.
Request bersifat WAJIB kecuali diawali "usahakan" / "sebaiknya" / "kalau bisa" (bersifat keinginan).

Penyusunan memakai OR-Tools CP-SAT. Kebutuhan bersifat lunak (denda besar): bila request atau jumlah pegawai membuat kebutuhan
tidak terpenuhi, jadwal tetap dibuat dan kekurangannya dilaporkan per hari, bukan gagal total.
Berkas ini tidak memakai Streamlit. Tampilannya ada di halaman_shift.py.
"""

from __future__ import annotations

import html as H
import io
import re
import time
from dataclasses import dataclass, field
from datetime import date, timedelta

NAMA_HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
BULAN = {"januari": 1, "jan": 1, "februari": 2, "feb": 2, "pebruari": 2, "maret": 3, "mar": 3, "april": 4, "apr": 4, "mei": 5,
         "juni": 6, "jun": 6, "juli": 7, "jul": 7, "agustus": 8, "agu": 8, "agt": 8, "ags": 8, "september": 9, "sep": 9, "sept": 9,
         "oktober": 10, "okt": 10, "november": 11, "nov": 11, "nop": 11, "desember": 12, "des": 12}
BULAN_PANJANG = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
JENIS_SHIFT, JENIS_PERBANTUAN, JENIS_TETAP = "Shift", "Perbantuan", "Tetap Pagi"
JENIS = (JENIS_SHIFT, JENIS_PERBANTUAN, JENIS_TETAP)
KODE_CUTI = {"CT": "Cuti Tahunan", "CAP": "Cuti Alasan Penting", "CS": "Cuti Sakit", "ST": "Surat Tugas", "LP": "LP"}
KODE_KERJA = ("P", "M1", "M2")
KODE_PILIHAN = ["P", "M1", "M2", "OFF", *KODE_CUTI]
LABEL_SHIFT = {"P": "P 08.00 s.d 17.00", "M1": "M1 16.00 s.d 23.55", "M2": "M2 00.05 s.d 08.45"}
MAKS_HARI = 62
W_KURANG, W_LEBIH, W_LUNAK = 1000, 600, 25


class GalatJadwal(Exception):
    """Galat yang pesannya aman ditampilkan langsung kepada pengguna."""


# ===========================================================================
# Aturan dan data
# ===========================================================================
@dataclass
class Aturan:
    mulai: date
    hari: int = 28
    libur: tuple = ()                    # tanggal merah / cuti bersama (date) di luar Sabtu dan Minggu
    p_kerja: int = 5                     # petugas P minimum pada hari kerja
    p_kerja_maks: int = 6                # petugas P maksimum pada hari kerja
    p_libur: int = 2                     # petugas P pada hari libur (Sabtu, Minggu, tanggal merah)
    malam: int = 4                       # petugas M1 per hari (M2 mengikuti: sama banyaknya)
    maks_kerja_beruntun: int = 6
    maks_pasangan_malam: int = 2         # pasangan M1+M2 beruntun yang masih dianggap wajar
    detik: int = 15
    seed: int = 1

    def tanggal(self, i: int) -> date:
        return self.mulai + timedelta(days=i)

    def hari_libur(self, i: int) -> bool:
        t = self.tanggal(i)
        return t.weekday() >= 5 or t in set(self.libur)

    @property
    def akhir(self) -> date:
        return self.tanggal(self.hari - 1)


@dataclass
class Pegawai:
    nama: str
    jenis: str = JENIS_SHIFT
    lanjutan_malam: bool = False         # M1 pada hari terakhir periode lalu -> M2 pada hari pertama periode ini
    request: str = ""


@dataclass
class Permintaan:
    off: set = field(default_factory=set)               # indeks hari libur (wajib)
    off_lunak: set = field(default_factory=set)         # libur yang diusahakan
    kode: dict = field(default_factory=dict)            # indeks hari -> kode cuti / surat tugas (wajib)
    tanpa_malam: bool = False
    aktif_dari: int | None = None
    aktif_sampai: int | None = None
    wajib: dict = field(default_factory=dict)           # indeks hari -> "P" atau "M1" (wajib)
    wajib_lunak: dict = field(default_factory=dict)
    tafsiran: list = field(default_factory=list)
    peringatan: list = field(default_factory=list)


# ===========================================================================
# Pembaca request
# ===========================================================================
_HARI = {"senin": 0, "selasa": 1, "rabu": 2, "kamis": 3, "jumat": 4, "jum'at": 4, "jumat": 4, "sabtu": 5, "minggu": 6, "ahad": 6}
_RE_HARI = r"(senin|selasa|rabu|kamis|jum'?at|sabtu|minggu|ahad)"
_RE_BULAN = r"(januari|februari|pebruari|maret|april|mei|juni|juli|agustus|september|oktober|november|desember|jan|feb|mar|apr|jun|jul|agu|agt|ags|sept|sep|okt|nov|nop|des)"
_RE_SD = r"(?:-|s\.?\s*/?\s*d\.?|sampai\s+dengan|sampai|hingga)"
_KATA_LUNAK = r"\b(usahakan|diusahakan|sebaiknya|kalau bisa|jika bisa|sebisa mungkin|prefer|lebih baik)\b"


def _indeks(a: Aturan, n: int, bulan: int | None) -> int | None:
    """Indeks hari dalam periode untuk tanggal n (dan bulan bila disebut)."""
    for i in range(a.hari):
        t = a.tanggal(i)
        if t.day == n and (bulan is None or t.month == bulan):
            return i
    return None


def _tanggal_dalam(low: str, a: Aturan, p: Permintaan) -> tuple[set, list[str]]:
    """Himpunan indeks hari yang disebut pada teks (nama hari, rentang hari, tanggal, rentang tanggal)."""
    hasil: set = set()                      # indeks dari nama hari
    dari_tgl: set = set()                   # indeks dari angka tanggal
    ringkas: list[str] = []
    sisa = low
    # --- nama hari: rentang "senin-jumat" lalu daftar
    for m in re.finditer(_RE_HARI + r"\s*" + _RE_SD + r"\s*" + _RE_HARI, sisa):
        d1, d2 = _HARI[m.group(1)], _HARI[m.group(2)]
        hari = [(d1 + k) % 7 for k in range(((d2 - d1) % 7) + 1)]
        hasil |= {i for i in range(a.hari) if a.tanggal(i).weekday() in hari}
        ringkas.append("setiap " + "–".join((NAMA_HARI[d1], NAMA_HARI[d2])))
    sisa = re.sub(_RE_HARI + r"\s*" + _RE_SD + r"\s*" + _RE_HARI, " ", sisa)
    if re.search(r"minggu\s*(?:ke|ke-)\s*\d", sisa):
        p.peringatan.append("'minggu ke-N' belum didukung; tulis tanggalnya (mis. 14-20).")
        sisa = re.sub(r"minggu\s*(?:ke|ke-)\s*\d", " ", sisa)
    hari_sebut = sorted({_HARI[x] for x in re.findall(_RE_HARI, sisa)})
    if hari_sebut:
        hasil |= {i for i in range(a.hari) if a.tanggal(i).weekday() in hari_sebut}
        ringkas.append("setiap " + ", ".join(NAMA_HARI[d] for d in hari_sebut))
    sisa = re.sub(_RE_HARI, " ", sisa)
    # --- tanggal: token angka (+ nama bulan opsional) dan penghubung rentang
    sisa = re.sub(_RE_SD, " - ", sisa)
    sisa = re.sub(r"\b(tanggal|tgl|tanggal-tanggal)\b", " ", sisa)
    token = re.findall(r"(\d{1,2})(?:\s*" + _RE_BULAN + r"\b)?|(-)", sisa)
    seq = [("-", None) if t[2] else (int(t[0]), BULAN.get(t[1]) if t[1] else None) for t in token]
    ada_angka = False
    i = 0
    while i < len(seq):
        v = seq[i]
        if v[0] == "-":
            i += 1
            continue
        ada_angka = True
        n1, b1 = v
        if i + 2 < len(seq) and seq[i + 1][0] == "-" and seq[i + 2][0] != "-":
            n2, b2 = seq[i + 2]
            i1, i2 = _indeks(a, n1, b1 or b2), _indeks(a, n2, b2 or b1)
            if i1 is None or i2 is None or i1 > i2:
                p.peringatan.append(f"Rentang tanggal {n1}-{n2} tidak ada dalam periode {a.mulai:%d-%m-%Y} s.d {a.akhir:%d-%m-%Y}.")
            else:
                dari_tgl |= set(range(i1, i2 + 1))
                ringkas.append(f"{_fmt(a, i1)}" + (f"–{_fmt(a, i2)}" if i2 > i1 else ""))
            i += 3
            continue
        k = _indeks(a, n1, b1)
        if k is None:
            p.peringatan.append(f"Tanggal {n1} tidak ada dalam periode {a.mulai:%d-%m-%Y} s.d {a.akhir:%d-%m-%Y}.")
        else:
            dari_tgl.add(k)
            ringkas.append(_fmt(a, k))
        i += 1
    if not hari_sebut and not ada_angka and not ringkas:
        return set(), []
    if hasil and dari_tgl:                  # mis. "kamis tanggal 24": hari DAN tanggal harus cocok
        return hasil & dari_tgl, ringkas
    return hasil | dari_tgl, ringkas


def _fmt(a: Aturan, i: int) -> str:
    t = a.tanggal(i)
    return f"{t.day} {BULAN_PANJANG[t.month - 1][:3]}"


def parse_request(teks: str, a: Aturan) -> Permintaan:
    """Tafsirkan request satu pegawai. Klausa dipisah ';' atau baris baru. Hasilnya berisi tafsiran dan peringatan."""
    p = Permintaan()
    for asli in re.split(r"[;\n]+", teks or ""):
        asli = asli.strip()
        if not asli:
            continue
        low = asli.lower().replace("’", "'")
        lunak = bool(re.search(_KATA_LUNAK, low))
        low = re.sub(_KATA_LUNAK, " ", low)
        low = re.sub(r"\s+", " ", low).strip(" ,.")

        # --- masa aktif (perbantuan): "aktif sampai 19", "aktif mulai 10", "aktif 7-19"
        m = re.search(r"\b(?:aktif|bertugas|ada|masuk)\s+(?:hanya\s+)?(?:tanggal\s+|tgl\s+)?(\d{1,2})\s*(?:" + _RE_BULAN + r")?\s*" + _RE_SD
                      + r"\s*(?:tanggal\s+|tgl\s+)?(\d{1,2})\s*(?:" + _RE_BULAN + r")?\b", low)
        dari = re.search(r"\b(?:aktif|bertugas|masuk)\s+(?:hanya\s+)?(?:mulai|dari|sejak)\s+(?:tanggal\s+|tgl\s+)?(\d{1,2})\s*(?:" + _RE_BULAN + r")?\b", low)
        sampai = re.search(r"\b(?:aktif|bertugas|masuk)\s+(?:hanya\s+)?" + _RE_SD + r"\s*(?:tanggal\s+|tgl\s+)?(\d{1,2})\s*(?:" + _RE_BULAN + r")?\b", low) \
            or re.search(r"\b(?:tidak aktif|tidak bertugas|selesai|berakhir)\s+(?:setelah|sesudah|tanggal|tgl|pada)\s+(?:tanggal\s+|tgl\s+)?(\d{1,2})\s*(?:" + _RE_BULAN + r")?\b", low)
        if m or dari or sampai:
            if m:
                i1 = _indeks(a, int(m.group(1)), BULAN.get(m.group(2) or "") if m.group(2) else None)
                i2 = _indeks(a, int(m.group(3)), BULAN.get(m.group(4) or "") if m.group(4) else None)
            elif dari:
                i1, i2 = _indeks(a, int(dari.group(1)), BULAN.get(dari.group(2)) if dari.group(2) else None), None
            else:
                i1, i2 = None, _indeks(a, int(sampai.group(1)), BULAN.get(sampai.group(2)) if sampai.group(2) else None)
            if (m and (i1 is None or i2 is None)) or (dari and i1 is None) or (sampai and i2 is None):
                p.peringatan.append(f"Masa aktif pada '{asli}' di luar periode.")
            else:
                p.aktif_dari = i1 if i1 is not None else p.aktif_dari
                p.aktif_sampai = i2 if i2 is not None else p.aktif_sampai
                bagian = ([f"mulai {_fmt(a, p.aktif_dari)}"] if p.aktif_dari is not None else []) + \
                         ([f"sampai {_fmt(a, p.aktif_sampai)}"] if p.aktif_sampai is not None else [])
                p.tafsiran.append("Aktif " + " ".join(bagian) + " (di luar itu OFF)")
            continue

        # --- tanpa malam / hanya pagi
        if re.search(r"\b(tidak|tanpa|bebas|jangan|no)\s+(?:ada\s+)?(?:shift\s+)?(?:malam|m1|m2)\b", low) or \
                re.search(r"\b(hanya|cuma)\s+(?:shift\s+)?pagi\b|\bpagi\s+saja\b|\bnon\s*-?\s*malam\b", low):
            p.tanpa_malam = True
            p.tafsiran.append("Tanpa shift malam (hanya P atau OFF)")
            continue

        # --- cuti dan surat tugas
        kode = None
        if re.search(r"cuti alasan penting|\bcap\b", low):
            kode = "CAP"
        elif re.search(r"cuti sakit|\bsakit\b|\bcs\b", low):
            kode = "CS"
        elif re.search(r"surat tugas|dinas luar|\bst\b|\bdl\b", low):
            kode = "ST"
        elif re.search(r"\blp\b", low):
            kode = "LP"
        elif re.search(r"cuti tahunan|\bct\b|\bcuti\b", low):
            kode = "CT"
        if kode:
            hari, ring = _tanggal_dalam(re.sub(r"cuti alasan penting|cuti sakit|surat tugas|dinas luar|cuti tahunan|\b(cap|cs|st|dl|lp|ct|cuti|sakit)\b", " ", low), a, p)
            if hari:
                p.kode.update({i: kode for i in hari})
                p.tafsiran.append(f"{kode}: {', '.join(ring)} ({len(hari)} hari)")
            else:
                p.peringatan.append(f"Tanggal tidak terbaca pada '{asli}'.")
            continue

        # --- libur / off
        if re.search(r"\b(libur|off|izin|tidak masuk|tidak bisa masuk|tidak dinas|tidak bisa)\b", low):
            hari, ring = _tanggal_dalam(re.sub(r"\b(libur|off|izin|tidak masuk|tidak bisa masuk|tidak dinas|tidak bisa|hari)\b", " ", low), a, p)
            if hari:
                (p.off_lunak if lunak else p.off).update(hari)
                p.tafsiran.append(("Usahakan libur: " if lunak else "Libur: ") + f"{', '.join(ring)} ({len(hari)} hari)")
            else:
                p.peringatan.append(f"Tanggal atau hari tidak terbaca pada '{asli}'.")
            continue

        # --- shift diminta pada tanggal tertentu: "pagi tanggal 12", "malam 15-16", "m1 20"
        m = re.match(r"^(?:wajib\s+)?(pagi|malam|p|m1)\b\s*(.*)$", low)
        if m:
            kode_w = "P" if m.group(1) in ("pagi", "p") else "M1"
            hari, ring = _tanggal_dalam(m.group(2), a, p)
            if hari:
                (p.wajib_lunak if lunak else p.wajib).update({i: kode_w for i in hari})
                p.tafsiran.append(("Usahakan " if lunak else "") + f"{kode_w} pada {', '.join(ring)}" + (" (M2 menyusul hari berikutnya)" if kode_w == "M1" else ""))
                continue
        p.peringatan.append(f"Tidak dipahami: '{asli}'. Contoh: libur sabtu minggu; libur 9-11; cuti tahunan 21-23; tidak malam; aktif sampai 19.")
    return p


# ===========================================================================
# Penyusunan jadwal (CP-SAT)
# ===========================================================================
def _kode_tetap(a: Aturan, req: Permintaan, i: int) -> str | None:
    """Kode yang dipaksa oleh request pada hari i (cuti, libur, di luar masa aktif), atau None bila bebas."""
    if i in req.kode:
        return req.kode[i]
    if i in req.off:
        return "OFF"
    if (req.aktif_dari is not None and i < req.aktif_dari) or (req.aktif_sampai is not None and i > req.aktif_sampai):
        return "OFF"
    return None


def susun_jadwal(a: Aturan, pegawai: list[Pegawai]) -> dict:
    """Susun jadwal. Mengembalikan dict (siap disimpan sebagai JSON) berisi grid, ringkasan, tafsiran request, dan peringatan."""
    try:
        from ortools.sat.python import cp_model
    except ImportError as e:                        # pragma: no cover
        raise GalatJadwal("Paket ortools belum terpasang. Jalankan: pip install ortools (sudah ada di requirements.txt).") from e
    if not 1 <= a.hari <= MAKS_HARI:
        raise GalatJadwal(f"Jumlah hari periode harus 1 sampai {MAKS_HARI}.")
    nama = [re.sub(r"\s+", " ", p.nama).strip() for p in pegawai]
    if any(not n for n in nama):
        raise GalatJadwal("Ada baris pegawai tanpa nama. Isi atau hapus baris itu.")
    if len(set(nama)) != len(nama):
        raise GalatJadwal("Ada nama pegawai ganda. Beri nama yang berbeda (mis. Perbantuan 1, Perbantuan 2).")
    D, N = a.hari, len(pegawai)
    req = [parse_request(p.request, a) for p in pegawai]
    peringatan: list[str] = []
    grid = [["" for _ in range(D)] for _ in range(N)]

    # --- pegawai tetap pagi: P pada hari kerja, OFF pada hari libur; request tetap berlaku
    for i, p in enumerate(pegawai):
        if p.jenis != JENIS_TETAP:
            continue
        for d in range(D):
            tetap = _kode_tetap(a, req[i], d)
            grid[i][d] = tetap or ("OFF" if a.hari_libur(d) else "P")

    S = [i for i, p in enumerate(pegawai) if p.jenis in (JENIS_SHIFT, JENIS_PERBANTUAN)]
    if not S:
        return _kemas(a, pegawai, nama, grid, req, ["Tidak ada pegawai shift atau perbantuan; hanya pegawai tetap pagi."], 0.0, "TANPA_SHIFT")

    m = cp_model.CpModel()
    sel: dict = {}                                       # (i, d) -> {"P","M1","M2","OFF"} berisi BoolVar atau 0/1
    tetap_kode: dict = {}
    for i in S:
        r = req[i]
        lanjut_ok = False
        if pegawai[i].lanjutan_malam:
            if _kode_tetap(a, r, 0) is None and not r.tanpa_malam:
                lanjut_ok = True
            else:
                peringatan.append(f"{nama[i]}: lanjutan malam (M2 di hari pertama) tidak bisa dipakai karena request pada hari pertama bentrok.")
        wajib = dict(r.wajib)
        for d, k in list(wajib.items()):                 # wajib yang bentrok dibuang dengan peringatan
            masalah = ""
            if _kode_tetap(a, r, d) is not None:
                masalah = "bentrok dengan libur/cuti"
            elif k == "M1" and (r.tanpa_malam or d + 1 >= D or _kode_tetap(a, r, d + 1) is not None):
                masalah = "M2 hari berikutnya tidak mungkin"
            elif k == "P" and d == 0 and lanjut_ok:
                masalah = "hari pertama sudah M2 (lanjutan malam)"
            if masalah:
                peringatan.append(f"{nama[i]}: permintaan {k} pada {_fmt(a, d)} diabaikan ({masalah}).")
                del wajib[d]
        r.wajib = wajib
        for d in range(D):
            tetap = _kode_tetap(a, r, d)
            if tetap is not None:
                tetap_kode[(i, d)] = tetap
                sel[(i, d)] = {"P": 0, "M1": 0, "M2": 0, "OFF": 1 if tetap == "OFF" else 0}
                continue
            if d == 0 and lanjut_ok:
                sel[(i, d)] = {"P": 0, "M1": 0, "M2": 1, "OFF": 0}
                continue
            v = {k: m.NewBoolVar(f"x_{i}_{d}_{k}") for k in ("P", "M1", "M2", "OFF")}
            if r.tanpa_malam or d == 0:
                if r.tanpa_malam:
                    v["M1"], v["M2"] = 0, 0
                else:
                    v["M2"] = 0                           # M2 hari pertama hanya lewat lanjutan malam
            m.Add(sum(v.values()) == 1)
            sel[(i, d)] = v
    for i in S:                                          # M1 hari d <=> M2 hari d+1 (satu pasangan malam)
        for d in range(D - 1):
            m.Add(sel[(i, d)]["M1"] == sel[(i, d + 1)]["M2"])
        for d, k in req[i].wajib.items():
            m.Add(sel[(i, d)][k] == 1)

    kerja = {(i, d): sel[(i, d)]["P"] + sel[(i, d)]["M1"] + sel[(i, d)]["M2"] for i in S for d in range(D)}
    malam = {(i, d): sel[(i, d)]["M1"] + sel[(i, d)]["M2"] for i in S for d in range(D)}
    denda = []

    # --- kebutuhan per hari (lunak)
    for d in range(D):
        libur = a.hari_libur(d)
        pmin = a.p_libur if libur else a.p_kerja
        pmax = a.p_libur if libur else max(a.p_kerja, a.p_kerja_maks)
        p_tot = sum(sel[(i, d)]["P"] for i in S)
        m1_tot = sum(sel[(i, d)]["M1"] for i in S)
        for nama_v, tot, lo, hi in (("p", p_tot, pmin, pmax), ("m1", m1_tot, a.malam, a.malam)):
            kurang = m.NewIntVar(0, 100, f"kurang_{nama_v}_{d}")
            lebih = m.NewIntVar(0, 100, f"lebih_{nama_v}_{d}")
            m.Add(kurang >= lo - tot)
            m.Add(lebih >= tot - hi)
            denda += [W_KURANG * kurang, W_LEBIH * lebih]

    # --- request yang bersifat keinginan
    for i in S:
        for d in req[i].off_lunak:
            if _kode_tetap(a, req[i], d) is None:
                denda.append(W_LUNAK * kerja[(i, d)])
        for d, k in req[i].wajib_lunak.items():
            if _kode_tetap(a, req[i], d) is None and not (k == "M1" and (d + 1 >= D)):
                denda.append(W_LUNAK * (1 - sel[(i, d)][k]))

    # --- istirahat: maksimal hari kerja beruntun dan pasangan malam beruntun (lunak)
    K = max(1, a.maks_kerja_beruntun)
    for i in S:
        for d in range(0, D - K):
            lebih = m.NewIntVar(0, K + 1, f"rk_{i}_{d}")
            m.Add(lebih >= sum(kerja[(i, t)] for t in range(d, d + K + 1)) - K)
            denda.append(40 * lebih)
    L = 2 * (max(1, a.maks_pasangan_malam) + 1)
    for i in S:
        for d in range(0, D - L + 1):
            lebih = m.NewIntVar(0, L, f"rm_{i}_{d}")
            m.Add(lebih >= sum(malam[(i, t)] for t in range(d, d + L)) - (L - 2))
            denda.append(30 * lebih)

    # --- keadilan: beban kerja, pasangan malam, dan kerja di hari libur, dinormalkan dengan hari tersedia
    def sebar(nilai: dict, bobot: int, nama_v: str) -> None:
        if len(nilai) < 2:
            return
        hi = m.NewIntVar(0, 10_000_000, f"hi_{nama_v}")
        lo = m.NewIntVar(0, 10_000_000, f"lo_{nama_v}")
        for i, expr in nilai.items():
            m.Add(hi >= expr)
            m.Add(lo <= expr)
        denda.append(bobot * (hi - lo))

    tersedia = {i: sum(1 for d in range(D) if (i, d) not in tetap_kode) for i in S}
    libur_idx = [d for d in range(D) if a.hari_libur(d)]
    tersedia_libur = {i: sum(1 for d in libur_idx if (i, d) not in tetap_kode) for i in S}
    sebar({i: round(1000 / tersedia[i]) * sum(kerja[(i, d)] for d in range(D)) for i in S if tersedia[i] >= 5}, 3, "kerja")
    sebar({i: round(1000 / tersedia[i]) * sum(sel[(i, d)]["M1"] for d in range(D)) for i in S if tersedia[i] >= 5 and not req[i].tanpa_malam}, 4, "malam")
    sebar({i: round(1000 / tersedia_libur[i]) * sum(kerja[(i, d)] for d in libur_idx) for i in S if tersedia_libur[i] >= 2}, 2, "libur")

    m.Minimize(sum(denda))

    def jalankan(batas: float, petunjuk: bool = False):
        solver = cp_model.CpSolver()
        solver.parameters.max_time_in_seconds = float(max(3.0, batas))
        solver.parameters.num_workers = 8
        solver.parameters.random_seed = int(a.seed)
        return solver, solver.Solve(m)

    def baca(solver) -> None:
        for i in S:
            for d in range(D):
                if (i, d) in tetap_kode:
                    grid[i][d] = tetap_kode[(i, d)]
                    continue
                val = {k: (solver.Value(x) if not isinstance(x, int) else x) for k, x in sel[(i, d)].items()}
                grid[i][d] = next((k for k in ("P", "M1", "M2", "OFF") if val[k]), "OFF")

    def sisa_masalah() -> int:
        """Pelanggaran kebutuhan/aturan/request yang masih ada (kecuali M2 hari pertama yang memang tak bisa diperbaiki solver)."""
        data = _kemas(a, pegawai, nama, grid, req, [], 0.0, "")
        return sum(1 for x in data["masalah"] if x["jenis"] in ("kebutuhan", "aturan", "request") and "lanjutan malam" not in x["teks"])

    t0 = time.time()
    solver, status = jalankan(a.detik)
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        raise GalatJadwal("Jadwal tidak bisa disusun dengan data ini (request saling bertentangan). Kurangi request lalu coba lagi.")
    baca(solver)
    if status != cp_model.OPTIMAL and sisa_masalah():                  # masih ada pelanggaran: lanjutkan dari solusi tadi
        for (i, d), v in sel.items():
            for k, x in v.items():
                if not isinstance(x, int):
                    m.AddHint(x, solver.Value(x))
        solver, status2 = jalankan(a.detik * 0.7)
        if status2 in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            status = status2
            baca(solver)
    waktu = time.time() - t0
    return _kemas(a, pegawai, nama, grid, req, peringatan, waktu, "OPTIMAL" if status == cp_model.OPTIMAL else "LAYAK")


# ===========================================================================
# Hasil, ringkasan, dan pemeriksaan aturan
# ===========================================================================
def _kemas(a: Aturan, pegawai: list[Pegawai], nama: list[str], grid: list[list[str]], req: list[Permintaan],
           peringatan: list[str], waktu: float, status: str) -> dict:
    data = {
        "versi": 1, "dibuat": time.time(), "status": status, "waktu": round(waktu, 1),
        "mulai": a.mulai.isoformat(), "hari": a.hari, "libur": [t.isoformat() for t in a.libur],
        "kebutuhan": {"p_kerja": a.p_kerja, "p_kerja_maks": a.p_kerja_maks, "p_libur": a.p_libur, "malam": a.malam,
                      "maks_kerja_beruntun": a.maks_kerja_beruntun, "maks_pasangan_malam": a.maks_pasangan_malam},
        "pegawai": [{"nama": nama[i], "jenis": p.jenis, "lanjutan_malam": p.lanjutan_malam, "request": p.request} for i, p in enumerate(pegawai)],
        "grid": grid,
        "tafsiran": {nama[i]: {"tafsiran": req[i].tafsiran, "peringatan": req[i].peringatan} for i in range(len(pegawai)) if pegawai[i].request.strip()},
        "peringatan_susun": peringatan,
    }
    data["masalah"] = periksa(data, req)
    return data


def aturan_dari(data: dict) -> Aturan:
    k = data["kebutuhan"]
    return Aturan(mulai=date.fromisoformat(data["mulai"]), hari=data["hari"], libur=tuple(date.fromisoformat(x) for x in data["libur"]),
                  p_kerja=k["p_kerja"], p_kerja_maks=k["p_kerja_maks"], p_libur=k["p_libur"], malam=k["malam"],
                  maks_kerja_beruntun=k["maks_kerja_beruntun"], maks_pasangan_malam=k["maks_pasangan_malam"])


def ringkasan(data: dict) -> list[dict]:
    """Per hari: jumlah P, M1, M2, OFF, Cuti/Surat Tugas, dan total (hanya pegawai Shift dan Perbantuan)."""
    hasil = []
    for d in range(data["hari"]):
        c = {"P": 0, "M1": 0, "M2": 0, "OFF": 0, "CUTI": 0, "TOTAL": 0}
        for p, baris in zip(data["pegawai"], data["grid"]):
            if p["jenis"] == JENIS_TETAP:
                continue
            k = baris[d]
            c["TOTAL"] += 1
            c["CUTI" if k in KODE_CUTI else k] += 1
        hasil.append(c)
    return hasil


def rekap_pegawai(data: dict) -> list[dict]:
    hasil = []
    a = aturan_dari(data)
    for p, baris in zip(data["pegawai"], data["grid"]):
        libur = [d for d in range(data["hari"]) if a.hari_libur(d)]
        hasil.append({"Nama / NIP": p["nama"], "Jenis": p["jenis"], "P": baris.count("P"), "M1": baris.count("M1"), "M2": baris.count("M2"),
                      "OFF": baris.count("OFF"), "Cuti/ST": sum(1 for k in baris if k in KODE_CUTI),
                      "Hari kerja": sum(1 for k in baris if k in KODE_KERJA), "Kerja di hari libur": sum(1 for d in libur if baris[d] in KODE_KERJA)})
    return hasil


def periksa(data: dict, req: list[Permintaan] | None = None) -> list[dict]:
    """Periksa jadwal terhadap kebutuhan dan aturan. Mengembalikan daftar {"jenis", "teks"}; kosong = tidak ada masalah."""
    a = aturan_dari(data)
    D = data["hari"]
    masalah: list[dict] = []
    ring = ringkasan(data)
    carry = sum(1 for p in data["pegawai"] if p["lanjutan_malam"] and p["jenis"] != JENIS_TETAP)

    def tambah(jenis: str, teks: str) -> None:
        masalah.append({"jenis": jenis, "teks": teks})

    for d, c in enumerate(ring):
        t = a.tanggal(d)
        etiket = f"{NAMA_HARI[t.weekday()]} {t.day} {BULAN_PANJANG[t.month - 1][:3]}"
        libur = a.hari_libur(d)
        pmin = a.p_libur if libur else a.p_kerja
        pmax = a.p_libur if libur else max(a.p_kerja, a.p_kerja_maks)
        if c["P"] < pmin:
            tambah("kebutuhan", f"{etiket}: P kurang {pmin - c['P']} (ada {c['P']}, perlu {pmin}).")
        elif c["P"] > pmax:
            tambah("kebutuhan", f"{etiket}: P lebih {c['P'] - pmax} (ada {c['P']}, maksimum {pmax}).")
        if c["M1"] != a.malam:
            tambah("kebutuhan", f"{etiket}: M1 {'kurang' if c['M1'] < a.malam else 'lebih'} {abs(a.malam - c['M1'])} (ada {c['M1']}, perlu {a.malam}).")
        m2_perlu = a.malam if d > 0 else carry
        if c["M2"] != m2_perlu and d > 0:
            tambah("kebutuhan", f"{etiket}: M2 {'kurang' if c['M2'] < a.malam else 'lebih'} {abs(a.malam - c['M2'])} (ada {c['M2']}, perlu {a.malam}).")
        if d == 0 and c["M2"] < a.malam:
            tambah("kebutuhan", f"{etiket}: M2 hanya {c['M2']} dari {a.malam} karena hanya {carry} pegawai yang M1 pada hari terakhir periode sebelumnya (lanjutan malam).")
    K, L = max(1, a.maks_kerja_beruntun), 2 * (max(1, a.maks_pasangan_malam) + 1)
    for p, baris in zip(data["pegawai"], data["grid"]):
        nm = p["nama"]
        if p["jenis"] == JENIS_TETAP:
            continue
        for d in range(D):
            k = baris[d]
            if k == "M1" and d + 1 < D and baris[d + 1] != "M2":
                tambah("aturan", f"{nm}: M1 pada {_fmt(a, d)} harus disusul M2 pada {_fmt(a, d + 1)}.")
            if k == "M2" and d > 0 and baris[d - 1] != "M1":
                tambah("aturan", f"{nm}: M2 pada {_fmt(a, d)} harus didahului M1 pada {_fmt(a, d - 1)}.")
            if k == "M2" and d == 0 and not p["lanjutan_malam"]:
                tambah("aturan", f"{nm}: M2 pada hari pertama tanpa M1 di periode sebelumnya (centang lanjutan malam).")
        run = 0
        for d in range(D):
            run = run + 1 if baris[d] in KODE_KERJA else 0
            if run == K + 1:
                tambah("aturan", f"{nm}: bekerja lebih dari {K} hari berturut-turut (mulai {_fmt(a, d - K)}).")
        for d in range(0, D - L + 1):
            if sum(1 for k in baris[d:d + L] if k in ("M1", "M2")) > L - 2:
                tambah("aturan", f"{nm}: terlalu banyak pasangan malam beruntun sekitar {_fmt(a, d)} (maksimum {a.maks_pasangan_malam} pasangan).")
                break
    if req is not None:                                   # request yang dilanggar
        for i, (p, r) in enumerate(zip(data["pegawai"], req)):
            nm, baris = p["nama"], data["grid"][i]
            for d in sorted(r.off):
                if baris[d] != "OFF" and baris[d] not in KODE_CUTI:
                    tambah("request", f"{nm}: minta libur {_fmt(a, d)} tetapi terjadwal {baris[d]}.")
            for d, k in sorted(r.kode.items()):
                if baris[d] != k:
                    tambah("request", f"{nm}: {k} pada {_fmt(a, d)} berubah menjadi {baris[d]}.")
            for d in sorted(r.off_lunak):
                if baris[d] in KODE_KERJA:
                    tambah("request (keinginan)", f"{nm}: keinginan libur {_fmt(a, d)} tidak terpenuhi (terjadwal {baris[d]}).")
            if r.tanpa_malam and any(k in ("M1", "M2") for k in baris):
                tambah("request", f"{nm}: minta tanpa shift malam tetapi ada M1/M2.")
    return masalah


# ===========================================================================
# Tampilan sheet (HTML) dan ekspor Excel, meniru contoh
# ===========================================================================
WARNA = {"P": ("#A6FD62", "#000"), "M1": ("#02AFED", "#000"), "M2": ("#02AFED", "#000"), "OFF": ("#FB8C5F", "#000"),
         "LP": ("#F84B35", "#fff"), "CT": ("#A5A6A5", "#fff"), "CAP": ("#A5A6A5", "#fff"), "CS": ("#A5A6A5", "#fff"), "ST": ("#A5A6A5", "#fff")}
MERAH_HEADER, KUNING, ORANYE_LIBUR = "#F6787B", "#FFFF00", "#FFC000"


def _label_hari(a: Aturan, d: int) -> tuple[str, str, str, bool]:
    t = a.tanggal(d)
    return str(t.month), str(t.day), NAMA_HARI[t.weekday()], a.hari_libur(d)


def html_sheet(data: dict, judul: str = "") -> str:
    """Dokumen HTML sheet jadwal (di dalam iframe; tombol Cetak mencetak sheet saja, kertas A4 lanskap)."""
    a = aturan_dari(data)
    D = data["hari"]
    ring = ringkasan(data)
    kepala = "".join(f"<th class=bln>{_label_hari(a, d)[0]}</th>" for d in range(D))
    tgl = "".join(f"<th class=tgl>{_label_hari(a, d)[1]}</th>" for d in range(D))
    nm = "".join(f"<th class='hr{' libur' if _label_hari(a, d)[3] else ''}'>{_label_hari(a, d)[2][:6] if _label_hari(a, d)[2] != 'Selasa' else 'Selasa'}</th>" for d in range(D))

    def sel(k: str) -> str:
        bg, fg = WARNA.get(k, ("#fff", "#000"))
        return f"<td style='background:{bg};color:{fg}'>{H.escape(k)}</td>"

    tetap = [(p, b) for p, b in zip(data["pegawai"], data["grid"]) if p["jenis"] == JENIS_TETAP]
    shift = [(p, b) for p, b in zip(data["pegawai"], data["grid"]) if p["jenis"] != JENIS_TETAP]
    baris = ""
    for n, (p, b) in enumerate(tetap, 1):
        baris += f"<tr class=tetap><td class=no>{n}</td><td class='nama putih'>{H.escape(p['nama'])}</td>{''.join(sel(k) for k in b)}</tr>"
    if tetap:
        baris += f"<tr class=jeda><td colspan={D + 2}></td></tr>"
    for n, (p, b) in enumerate(shift, 1):
        no = n if p["jenis"] == JENIS_SHIFT else ""
        baris += f"<tr><td class=no>{no}</td><td class='nama kuning'>{H.escape(p['nama'])}</td>{''.join(sel(k) for k in b)}</tr>"

    def baris_ring(label: str, kls: str, kunci: str, lw: str = "") -> str:
        isi = ""
        for d, c in enumerate(ring):
            libur = a.hari_libur(d)
            if kunci in ("P", "M1", "M2"):
                bg, fg = (ORANYE_LIBUR, "#D00000") if libur else (("#E2EDDA", "#000") if kunci == "P" else (KUNING, "#000"))
                if libur or kunci != "P":
                    fg = "#D00000" if libur else "#000"
            elif kunci == "OFF":
                bg, fg = "#FF0000", "#fff"
            elif kunci == "CUTI":
                bg, fg = "#fff", "#000"
            else:
                bg, fg = "#fff", "#000"
            isi += f"<td style='background:{bg};color:{fg};font-weight:{'700' if libur and kunci in ('P', 'M1', 'M2') else '400'}'>{c[kunci]}</td>"
        return f"<tr class=ring><td class=no></td><td class='lab {kls}' style='{lw}'>{label}</td>{isi}</tr>"

    sheet = (baris_ring(LABEL_SHIFT["P"], "lp", "P") + baris_ring(LABEL_SHIFT["M1"], "lm", "M1") + baris_ring(LABEL_SHIFT["M2"], "lm", "M2")
             + baris_ring("OFF", "loff", "OFF") + baris_ring("Cuti / Surat Tugas", "loff", "CUTI") + baris_ring("Total Pegawai", "lkuning", "TOTAL"))
    periode = f"{a.mulai:%d-%m-%Y} s.d {a.akhir:%d-%m-%Y}"
    return f"""<!doctype html><html lang=id><head><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1">
<title>Jadwal Shift</title><style>
*{{box-sizing:border-box}}html,body{{margin:0;padding:0;font-family:Arial,Helvetica,sans-serif;color:#000;-webkit-print-color-adjust:exact;print-color-adjust:exact}}
.bar{{display:flex;gap:8px;align-items:center;margin:0 0 8px}}.bar button{{font:600 13px Arial;padding:7px 14px;border-radius:999px;border:1px solid #F58220;background:#fff;color:#B85A00;cursor:pointer}}
.bar button:hover{{background:#FFEFD2}}.ket{{font-size:12px;color:#5C6785}}
.pembungkus{{overflow:auto;border:1px solid #cfd6e6;border-radius:8px;background:#fff}}
table{{border-collapse:collapse;font-size:11.5px;white-space:nowrap}}th,td{{border:1px solid #000;padding:3px 0;text-align:center;min-width:34px}}
th.bln{{background:#fff;font-weight:400}}th.tgl{{background:{KUNING};font-weight:400}}th.hr{{background:#fff;font-weight:400;font-size:10.5px}}th.hr.libur{{background:{MERAH_HEADER};font-weight:700}}
td.no{{min-width:26px;background:#fff}}td.nama{{text-align:left;padding:3px 6px;min-width:300px}}td.nama.kuning{{background:{KUNING}}}td.nama.putih{{background:#fff}}
tr.tetap td{{border-style:dotted solid}}tr.jeda td{{border:0;height:8px;padding:0}}
tr.ring td.lab{{text-align:center;font-weight:400;padding:4px 6px}}td.lp{{background:#CCFF99}}td.lm{{background:#33CCFF}}td.loff{{background:#FF0000;color:#fff}}td.lkuning{{background:{KUNING}}}
@page{{size:A4 landscape;margin:8mm}}@media print{{.bar{{display:none}}.pembungkus{{border:0;overflow:visible}}table{{font-size:8.5px}}th,td{{min-width:0}}td.nama{{min-width:0}}}}
</style></head><body>
<div class=bar><button onclick="window.focus();window.print()">Cetak</button><span class=ket>{H.escape(judul or 'Jadwal shift')} · {periode}</span></div>
<div class=pembungkus><table>
<tr><th colspan=2 rowspan=3 style='background:#fff;text-align:left;padding-left:6px'>No. &nbsp; Nama / NIP</th>{kepala}</tr>
<tr>{tgl}</tr><tr>{nm}</tr>{baris}{sheet}</table></div></body></html>"""


def buat_xlsx(data: dict, judul: str = "Jadwal Shift") -> bytes:
    """Sheet Excel seperti contoh: judul hari berwarna, blok pegawai tetap, blok shift, dan baris ringkasan; plus sheet Rekap dan Masalah."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    a = aturan_dari(data)
    D = data["hari"]
    ring = ringkasan(data)
    wb = Workbook()
    ws = wb.active
    ws.title = "Jadwal"
    tipis = Side(style="thin", color="FF000000")
    garis = Border(left=tipis, right=tipis, top=tipis, bottom=tipis)
    isi = lambda hexa: PatternFill("solid", start_color="FF" + hexa.lstrip("#"), end_color="FF" + hexa.lstrip("#"))  # noqa: E731
    tengah = Alignment(horizontal="center", vertical="center")
    f = lambda **k: Font(name="Arial", size=k.pop("size", 10), **k)  # noqa: E731
    ws.cell(1, 1, "No.").font = f(bold=False)
    ws.cell(1, 2, "Nama / NIP").font = f()
    ws.merge_cells(start_row=1, start_column=1, end_row=3, end_column=1)
    ws.merge_cells(start_row=1, start_column=2, end_row=3, end_column=2)
    for c in (1, 2):
        ws.cell(1, c).alignment = Alignment(horizontal="left" if c == 2 else "center", vertical="center")
    for d in range(D):
        bln, tg, hr, libur = _label_hari(a, d)
        col = 3 + d
        for r, v, bg in ((1, int(bln), None), (2, int(tg), KUNING), (3, hr, MERAH_HEADER if libur else None)):
            c = ws.cell(r, col, v)
            c.alignment, c.border, c.font = tengah, garis, f(bold=(r == 3 and libur))
            if bg:
                c.fill = isi(bg)
        ws.column_dimensions[get_column_letter(col)].width = 6.4
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 46
    r = 4
    tetap = [(p, b) for p, b in zip(data["pegawai"], data["grid"]) if p["jenis"] == JENIS_TETAP]
    shift = [(p, b) for p, b in zip(data["pegawai"], data["grid"]) if p["jenis"] != JENIS_TETAP]

    def tulis(p: dict, b: list[str], no, kuning: bool) -> None:
        nonlocal r
        ws.cell(r, 1, no).alignment = tengah
        c = ws.cell(r, 2, p["nama"])
        c.font = f()
        if kuning:
            c.fill = isi(KUNING)
        for d, k in enumerate(b):
            c = ws.cell(r, 3 + d, k)
            bg, fg = WARNA.get(k, ("#FFFFFF", "#000000"))
            c.fill, c.font, c.alignment, c.border = isi(bg), f(color="FF" + fg.lstrip("#").upper().ljust(6, "0") if fg != "#fff" else "FFFFFFFF"), tengah, garis
        for cc in (1, 2):
            ws.cell(r, cc).border = garis
        r += 1

    for n, (p, b) in enumerate(tetap, 1):
        tulis(p, b, n, False)
    if tetap:
        r += 1
    for n, (p, b) in enumerate(shift, 1):
        tulis(p, b, n if p["jenis"] == JENIS_SHIFT else None, True)
    for label, kunci, lab_bg, lab_fg in ((LABEL_SHIFT["P"], "P", "#CCFF99", "#000"), (LABEL_SHIFT["M1"], "M1", "#33CCFF", "#000"),
                                         (LABEL_SHIFT["M2"], "M2", "#33CCFF", "#000"), ("OFF", "OFF", "#FF0000", "#fff"),
                                         ("Cuti / Surat Tugas", "CUTI", "#FF0000", "#fff"), ("Total Pegawai", "TOTAL", KUNING, "#000")):
        c = ws.cell(r, 2, label)
        c.fill, c.alignment, c.border = isi(lab_bg), tengah, garis
        c.font = f(color="FFFFFFFF" if lab_fg == "#fff" else "FF000000")
        for d, cnt in enumerate(ring):
            libur = a.hari_libur(d)
            if kunci in ("P", "M1", "M2"):
                bg, fg = (ORANYE_LIBUR, "FFD00000") if libur else (("#E2EDDA", "FF000000") if kunci == "P" else (KUNING, "FF000000"))
            elif kunci == "OFF":
                bg, fg = "#FF0000", "FFFFFFFF"
            else:
                bg, fg = "#FFFFFF", "FF000000"
            c = ws.cell(r, 3 + d, cnt[kunci])
            c.fill, c.font, c.alignment, c.border = isi(bg), f(color=fg, bold=bool(libur and kunci in ("P", "M1", "M2"))), tengah, garis
        r += 1
    ws.freeze_panes = "C4"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:3"
    # --- sheet rekap per pegawai
    rk = wb.create_sheet("Rekap")
    kolom = ["Nama / NIP", "Jenis", "P", "M1", "M2", "OFF", "Cuti/ST", "Hari kerja", "Kerja di hari libur"]
    rk.append(kolom)
    for c in rk[1]:
        c.font = Font(name="Arial", bold=True, color="FFFFFFFF")
        c.fill = isi("#0A1F44")
    for x in rekap_pegawai(data):
        rk.append([x[k] for k in kolom])
    rk.column_dimensions["A"].width = 46
    for col in "BCDEFGHI":
        rk.column_dimensions[col].width = 14
    # --- sheet catatan dan masalah
    ms = wb.create_sheet("Catatan")
    ms.append(["Jenis", "Keterangan"])
    for c in ms[1]:
        c.font = Font(name="Arial", bold=True, color="FFFFFFFF")
        c.fill = isi("#0A1F44")
    for x in data.get("masalah", []):
        ms.append([x["jenis"], x["teks"]])
    for w in data.get("peringatan_susun", []):
        ms.append(["catatan", w])
    if ms.max_row == 1:
        ms.append(["", "Tidak ada masalah: kebutuhan dan aturan terpenuhi."])
    ms.column_dimensions["A"].width = 20
    ms.column_dimensions["B"].width = 120
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
