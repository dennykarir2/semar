"""
Pembagian Tim pemeriksaan (sub halaman dari Pemeriksaan Barang).

Alur:
  1. Masukan: foto / screenshot / PDF daftar dokumen (dibaca OCR lalu AI), atau berkas Excel / CSV daftar dokumen.
  2. Hasilnya satu tabel: baris = perusahaan, kolom = BC25, BC27, BC41, BC261, BC262 (jumlah dokumen), Tim (Tim 1 sampai Tim 4; bawaan 2 tim).
  3. Dari tabel itu dihitung hasil pembagian per tim (ringkasan, daftar perusahaan, total), lalu dibuat
     tampilan cetak (HTML) dan foto PNG untuk dikirim ke WhatsApp.

Penghitungan jumlah dokumen dilakukan di Python (bukan oleh AI): AI hanya diminta menyalin baris tabel.
Berkas ini tidak memakai Streamlit. Tampilannya ada di halaman_tim.py.
"""

from __future__ import annotations

import base64
import html as H
import io
import re
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from functools import lru_cache
from pathlib import Path

import pandas as pd

import jarak_tim as JT
import pemeriksaan as PM

JENIS = ("BC25", "BC27", "BC41", "BC261", "BC262")
TIM = ("Tim 1", "Tim 2")                 # bawaan: dua tim
MAKS_TIM = 4
NAMA = "Nama Perusahaan"


def nama_tim(jumlah_tim: int = 2) -> tuple[str, ...]:
    """('Tim 1', ..., 'Tim k') dengan k dibatasi 1 sampai MAKS_TIM."""
    return tuple(f"Tim {i}" for i in range(1, max(1, min(MAKS_TIM, int(jumlah_tim))) + 1))


def judul_tim(jumlah_tim: int = 2) -> str:
    return f"PEMBAGIAN TUGAS PEMERIKSAAN – {jumlah_tim} TIM PETUGAS"


JUDUL = judul_tim(2)
SLOT = "daftar"                          # slot berkas untuk OCR (tanpa dipotong tiga seperti dokumen BC)
TIPE_TABEL = ("xlsx", "xlsm", "csv")      # dibaca langsung, tanpa OCR dan AI
TIPE_GAMBAR = ["png", "jpg", "jpeg", "webp", "bmp", "tif", "tiff"]
TIPE_MASUKAN = TIPE_GAMBAR + ["pdf"] + list(TIPE_TABEL)
MAKS_TEKS_POTONGAN = 8000                # karakter OCR per panggilan AI (agar keluaran JSON tidak terpotong)
MAKS_TOKEN = 6000

PROMPT = """Kamu membaca daftar dokumen pemberitahuan pabean Bea Cukai (hasil OCR dari screenshot, foto, atau PDF).
Tugasmu: salin SATU entri untuk SETIAP dokumen (satu baris tabel = satu dokumen).

Keluaran HANYA satu objek JSON, tanpa teks lain:
{"baris": [{"jenis": "BC 2.5", "nomor": "23371", "perusahaan": "INMAS SURYA MAKMUR"}], "catatan": ""}

Aturan:
- jenis: jenis dokumen persis seperti tertulis (mis. BC 2.5, BC 2.7, BC 4.1, BC 2.61, BC 2.62). Jenis lain (mis. BC 3.0) tetap disalin apa adanya.
- nomor: nomor pendaftaran atau Noper dokumen bila ada; bila tidak ada, isi "".
- perusahaan: nama perusahaan (kolom Nama PU, importir, atau pemilik barang) persis seperti tertulis. Jangan menerjemahkan,
  jangan menggabungkan perusahaan yang berbeda, dan jangan memakai NPWP sebagai nama.
- Abaikan judul, header kolom, baris total, dan nomor halaman.
- Jangan mengarang. Baris yang tidak terbaca jelas dilewati, lalu sebut di "catatan".
- Bila tabel ternyata sudah rekap jumlah per perusahaan (bukan satu baris per dokumen), isi "jumlah" (bilangan bulat) pada tiap entri,
  satu entri per perusahaan per jenis dokumen. Bila bukan rekap, jangan isi "jumlah".
- Pertahankan urutan baris seperti pada teks."""


class GalatTim(PM.GalatPemeriksaan):
    """Galat yang pesannya aman ditampilkan langsung kepada pemeriksa."""


# ===========================================================================
# Normalisasi
# ===========================================================================
def normal_jenis(teks) -> str | None:
    """'BC 2.5' -> 'BC25', 'BC 2.61' / 'BC 2.6.1' -> 'BC261'. Jenis di luar lima jenis yang dibagi -> None."""
    t = str(teks or "").upper()
    m = re.search(r"BC\s*[-.]?\s*(\d)\s*[.,\-/]?\s*(\d)\s*[.,\-/]?\s*(\d)?", t) or re.search(r"(\d)\s*[.,](\d)\s*[.,]?\s*(\d)?", t)
    if not m:
        return None
    kunci = "BC" + m.group(1) + m.group(2) + (m.group(3) or "")
    return kunci if kunci in JENIS else None


def bersih_nama(teks) -> str:
    t = re.sub(r"\s+", " ", str(teks or "")).strip(" -–|,;:")
    return t.upper()


def kunci_nama(teks: str) -> str:
    """Kunci pengelompokan: huruf besar, tanpa awalan PT dan tanda baca, agar 'PT X' dan 'X' tidak terpecah."""
    t = bersih_nama(teks)
    t = re.sub(r"^PT\.?\s+", "", t)
    return re.sub(r"[^A-Z0-9]", "", t)


def _angka(v, awal: int = 0) -> int:
    try:
        if v is None or (isinstance(v, float) and v != v):
            return awal
        return max(0, int(round(float(str(v).replace(",", ".")))))
    except (TypeError, ValueError):
        return awal


# ===========================================================================
# Membaca masukan
# ===========================================================================
def _ekstensi(nama: str) -> str:
    return Path(nama or "").suffix.lower().lstrip(".")


def _cari_kolom(sel: list[str], pola: str) -> int | None:
    for i, s in enumerate(sel):
        if re.search(pola, s, flags=re.I):
            return i
    return None


def baca_tabel(nama: str, data: bytes) -> list[dict]:
    """Excel / CSV daftar dokumen: cari baris judul yang memuat 'Jenis Dok' dan nama perusahaan (Nama PU, Perusahaan, ...)."""
    ext = _ekstensi(nama)
    try:
        if ext == "csv":
            teks = None
            for enc in ("utf-8-sig", "cp1252"):
                try:
                    teks = data.decode(enc)
                    break
                except UnicodeDecodeError:
                    continue
            lembar = {"csv": pd.read_csv(io.StringIO(teks or ""), header=None, sep=None, engine="python", dtype=str)}
        else:
            lembar = pd.read_excel(io.BytesIO(data), sheet_name=None, header=None, dtype=str)
    except Exception as e:  # noqa: BLE001
        raise GalatTim(f"Berkas {nama} tidak bisa dibuka ({type(e).__name__}).") from e
    hasil: list[dict] = []
    for df in lembar.values():
        for i in range(min(15, len(df))):
            sel = [str(x) if x == x and x is not None else "" for x in df.iloc[i].tolist()]
            k_jenis = _cari_kolom(sel, r"jenis\s*(dok|dokumen)?$|^jenis")
            k_nama = _cari_kolom(sel, r"nama\s*(pu|perusahaan|pengusaha|importir)|^perusahaan|^nama$|^pu$")
            if k_jenis is None or k_nama is None:
                continue
            k_nomor = _cari_kolom(sel, r"noper|nomor|no\.?\s*(dok|daftar|pendaftaran)")
            k_jumlah = _cari_kolom(sel, r"^jumlah|^jml")
            for _, r in df.iloc[i + 1:].iterrows():
                v = r.tolist()
                nilai = lambda k: ("" if k is None or v[k] != v[k] or v[k] is None else str(v[k]).strip())  # noqa: E731
                if not nilai(k_jenis) and not nilai(k_nama):
                    continue
                hasil.append({"jenis": nilai(k_jenis), "nomor": nilai(k_nomor), "perusahaan": nilai(k_nama),
                              "jumlah": _angka(nilai(k_jumlah), 1) if k_jumlah is not None else 1})
            break
    if not hasil:
        raise GalatTim(f"Di {nama} tidak ditemukan kolom 'Jenis Dok' dan 'Nama PU' (atau 'Nama Perusahaan').")
    return hasil


def _potong_teks(teks: str, maks: int = MAKS_TEKS_POTONGAN) -> list[str]:
    """Pecah teks OCR pada batas baris agar tiap panggilan AI menghasilkan JSON yang tidak terpotong."""
    bagian, kini = [], ""
    for baris in (teks or "").splitlines(keepends=True):
        if kini and len(kini) + len(baris) > maks:
            bagian.append(kini)
            kini = ""
        kini += baris
    if kini.strip():
        bagian.append(kini)
    return bagian


def _ekstrak_teks(agen, nama: str, teks: str) -> tuple[list[dict], list[str]]:
    baris, catatan = [], []
    for potongan in _potong_teks(teks):
        pesan = [{"role": "system", "content": PROMPT},
                 {"role": "user", "content": f"=== TEKS OCR: {nama} ===\n{potongan}"}]
        try:
            mentah = PM._chat(agen, pesan, MAKS_TOKEN, True)
            obj = PM._json_dari(mentah)
        except ValueError as e:
            raise GalatTim(f"Jawaban SEMAR untuk {nama} tidak bisa dibaca sebagai tabel. Coba foto yang lebih jelas "
                           "atau bagi daftar menjadi beberapa foto.") from e
        except Exception as e:  # noqa: BLE001
            raise GalatTim(f"SEMAR gagal membaca {nama}: {type(e).__name__}: {e}") from e
        daftar = obj.get("baris") if isinstance(obj, dict) else None
        for r in daftar or []:
            if isinstance(r, dict):
                baris.append({"jenis": str(r.get("jenis") or ""), "nomor": str(r.get("nomor") or "").strip(),
                              "perusahaan": str(r.get("perusahaan") or ""), "jumlah": _angka(r.get("jumlah"), 1) or 1})
        if isinstance(obj, dict) and str(obj.get("catatan") or "").strip():
            catatan.append(f"{nama}: {str(obj['catatan']).strip()}")
    return baris, catatan


def baca_masukan(agen, berkas: list[PM.Berkas], progres=lambda t: None) -> tuple[pd.DataFrame, list[str]]:
    """Semua berkas -> satu tabel pembagian (sudah dibagi otomatis) + daftar peringatan. Melempar GalatTim bila kosong."""
    baris: list[dict] = []
    peringatan: list[str] = []
    visual = []
    for b in berkas:
        if _ekstensi(b.nama) in TIPE_TABEL:
            progres(f"Membaca tabel {b.nama}...")
            baris += baca_tabel(b.nama, b.data)
        else:
            visual.append(b)
    if visual:
        progres(f"Membaca {len(visual)} foto/PDF dengan OCR...")
        ocr = PM.ocr_semua(agen.klien.api_key, [PM.Berkas(SLOT, b.nama, b.data, b.sumber) for b in visual], progres)
        for o in ocr:
            if not o["teks"].strip():
                peringatan.append(f"{o['nama']}: tidak ada teks yang terbaca" + (f" ({o['galat']})" if o["galat"] else "") + ".")
                continue
            peringatan += [f"{o['nama']}: OCR {h} terpotong, bagian itu mungkin tidak ikut terbaca." for h in o["terpotong"]]
            progres(f"SEMAR menyalin tabel dari {o['nama']}...")
            b_, c_ = _ekstrak_teks(agen, o["nama"], o["teks"])
            baris += b_
            peringatan += c_
    df, w = susun_tabel(baris)
    return df, peringatan + w


def susun_tabel(baris: list[dict]) -> tuple[pd.DataFrame, list[str]]:
    """Baris dokumen -> tabel perusahaan x jenis dokumen. Dokumen ganda (jenis + nomor + perusahaan sama) dihitung sekali."""
    peringatan: list[str] = []
    hitung: dict[str, dict[str, int]] = {}
    varian: dict[str, dict[str, int]] = {}
    ganda = tanpa_nama = 0
    lain: dict[str, int] = {}
    lihat: set[tuple] = set()
    for r in baris:
        nama = bersih_nama(r.get("perusahaan"))
        if not nama:
            tanpa_nama += 1
            continue
        jenis = normal_jenis(r.get("jenis"))
        jumlah = max(1, _angka(r.get("jumlah"), 1))
        if jenis is None:
            lain[str(r.get("jenis") or "?").strip() or "?"] = lain.get(str(r.get("jenis") or "?").strip() or "?", 0) + jumlah
            continue
        k = kunci_nama(nama)
        nomor = re.sub(r"\D", "", str(r.get("nomor") or ""))
        if nomor:
            kunci_dok = (jenis, nomor, k)
            if kunci_dok in lihat:
                ganda += 1
                continue
            lihat.add(kunci_dok)
        hitung.setdefault(k, {j: 0 for j in JENIS})[jenis] += jumlah
        varian.setdefault(k, {})[nama] = varian.get(k, {}).get(nama, 0) + 1
    if not hitung:
        raise GalatTim("Tidak ada dokumen BC 2.5, 2.7, 4.1, 2.61, atau 2.62 yang terbaca. "
                       "Pastikan daftar dokumen terlihat jelas dan memuat kolom jenis dokumen serta nama perusahaan.")
    if ganda:
        peringatan.append(f"{ganda} dokumen ganda (jenis, nomor, dan perusahaan sama) dihitung sekali.")
    if tanpa_nama:
        peringatan.append(f"{tanpa_nama} baris tanpa nama perusahaan diabaikan.")
    if lain:
        peringatan.append("Dokumen jenis lain tidak dihitung: " + ", ".join(f"{k} ({v})" for k, v in sorted(lain.items())) + ".")
    baru = []
    for k, c in hitung.items():
        nama = max(varian[k].items(), key=lambda kv: (kv[1], len(kv[0])))[0]
        baru.append({NAMA: nama, **c})
    df = pd.DataFrame(baru, columns=[NAMA, *JENIS])
    df["_t"] = df[list(JENIS)].sum(axis=1)
    df = df.sort_values(["_t", NAMA], ascending=[False, True], kind="stable").drop(columns="_t").reset_index(drop=True)
    df["Tim"] = ""
    return bagi_otomatis(df), peringatan


def bagi_otomatis(df: pd.DataFrame, anggota: tuple[int, ...] = (2, 2), toleransi: float = 0.05, peta=None) -> pd.DataFrame:
    """Pembagian awal. Jumlah tim = banyaknya isian `anggota` (1 sampai 4). Kriteria 1: jumlah dokumen sesuai proporsi anggota (selisih sampai `toleransi` x total masih
    dianggap seimbang). Kriteria 2: di antara pembagian yang seimbang, pilih yang perusahaannya paling berdekatan
    (`peta` = jarak_tim.PetaJarak; tanpa peta atau tanpa lokasi, hanya jumlah yang dipakai)."""
    df = df.copy()
    nama = [str(x) for x in df[NAMA]]
    jumlah = [int(v) for v in df[list(JENIS)].fillna(0).sum(axis=1)]
    D = peta.matriks(nama)[0] if peta is not None and len(nama) > 1 else None
    tim = nama_tim(len(anggota))
    df["Tim"] = [tim[i] for i in JT.bagi_banyak(jumlah, D, anggota[:len(tim)], toleransi)]
    return df


# ===========================================================================
# Hasil pembagian
# ===========================================================================
def bersihkan(df: pd.DataFrame, tim: tuple[str, ...] | None = None) -> pd.DataFrame:
    """Rapikan tabel hasil suntingan pengguna: angka bulat >= 0, nama tanpa spasi berlebih, baris tanpa nama dibuang."""
    d = pd.DataFrame(df).copy()
    for kolom in (NAMA, "Tim"):
        if kolom not in d:
            d[kolom] = ""
    for j in JENIS:
        d[j] = [_angka(v) for v in d[j]] if j in d else 0
    d[NAMA] = [re.sub(r"\s+", " ", str(v) if v == v and v is not None else "").strip() for v in d[NAMA]]
    sah = tim or nama_tim(MAKS_TIM)
    d["Tim"] = [v if v in sah else "" for v in d["Tim"]]
    d = d[d[NAMA] != ""].reset_index(drop=True)
    d["Total"] = d[list(JENIS)].sum(axis=1).astype(int)
    return d[[NAMA, *JENIS, "Total", "Tim"]]


@dataclass
class Hasil:
    tim: dict[str, pd.DataFrame]       # "Tim 1" .. "Tim k" -> perusahaan yang dipilih tim itu
    belum: pd.DataFrame                # perusahaan yang belum dipilih timnya
    ringkas: dict[str, dict]           # "Tim 1", "Tim 2", "Belum dipilih", "Total" -> {"perusahaan", "Total", BC25..., "anggota", "per_anggota"}
    selisih: int                       # jumlah dokumen: 2 tim = Tim 1 dikurangi Tim 2; 3-4 tim = terbanyak dikurangi tersedikit
    anggota: tuple[int, ...] = (2, 2)  # jumlah anggota tiap tim
    selisih_per_anggota: float = 0.0   # sama seperti selisih, tetapi dokumen per anggota
    rata_jarak: dict = field(default_factory=dict)      # "Tim 1"/"Tim 2" -> rata-rata jarak antar perusahaan (km) atau None


def _n1(x: float) -> str:
    """12.5 -> '12,5'; 14.0 -> '14'."""
    return f"{x:.1f}".replace(".", ",").removesuffix(",0")


def _selisih(nilai: list):
    if len(nilai) == 2:
        return nilai[0] - nilai[1]
    return max(nilai) - min(nilai)


def hitung(df: pd.DataFrame, anggota: tuple[int, ...] = (2, 2), peta=None) -> Hasil:
    tim = nama_tim(len(anggota))
    d = bersihkan(df, tim)
    bagian = {t: d[d["Tim"] == t].reset_index(drop=True) for t in tim}
    belum = d[d["Tim"] == ""].reset_index(drop=True)

    def jumlah(x: pd.DataFrame) -> dict:
        return {"perusahaan": int(len(x)), "Total": int(x["Total"].sum()), **{j: int(x[j].sum()) for j in JENIS}}

    ringkas = {**{t: jumlah(bagian[t]) for t in tim}, "Belum dipilih": jumlah(belum), "Total": jumlah(d)}
    a = tuple(max(1, int(v)) for v in anggota[:len(tim)])
    for t, n in zip(tim, a):
        ringkas[t]["anggota"] = n
        ringkas[t]["per_anggota"] = ringkas[t]["Total"] / n
    ringkas["Total"]["anggota"] = sum(a)
    ringkas["Total"]["per_anggota"] = ringkas["Total"]["Total"] / sum(a)
    rata = {t: (peta.rata_dalam_tim([str(x) for x in bagian[t][NAMA]]) if peta is not None else None) for t in tim}
    return Hasil(bagian, belum, ringkas, _selisih([ringkas[t]["Total"] for t in tim]), a,
                 _selisih([ringkas[t]["per_anggota"] for t in tim]), rata)


def tanggal_wib() -> str:
    bulan = ("Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember")
    n = datetime.now(timezone(timedelta(hours=7)))
    return f"{n.day} {bulan[n.month - 1]} {n.year}"


def teks_ringkas(h: Hasil, tanggal: str) -> str:
    """Ringkasan teks untuk pesan WhatsApp."""
    baris = [f"*{judul_tim(len(h.tim))}*", tanggal, ""]
    for t in h.tim:
        r = h.ringkas[t]
        baris.append(f"*{t}* ({r['anggota']} anggota) – {r['perusahaan']} perusahaan, {r['Total']} dokumen ({_n1(r['per_anggota'])} per anggota)")
        baris += [f"{i}. {x[NAMA]} ({x['Total']})" for i, (_, x) in enumerate(h.tim[t].iterrows(), 1)] or ["(belum ada)"]
        baris.append("")
    if h.ringkas["Belum dipilih"]["perusahaan"]:
        baris.append(f"Belum dipilih: {h.ringkas['Belum dipilih']['perusahaan']} perusahaan")
    return "\n".join(baris).strip()


# ===========================================================================
# Foto hasil (PNG) untuk WhatsApp
# ===========================================================================
_REG = ("arial.ttf", "Arial.ttf", "DejaVuSans.ttf", "LiberationSans-Regular.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/System/Library/Fonts/Supplemental/Arial.ttf")
_TBL = ("arialbd.ttf", "Arial Bold.ttf", "DejaVuSans-Bold.ttf", "LiberationSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf")
NAVY, ORANYE, KRIM, KRIM2, GARIS = "#0A1F44", "#F58220", "#FFF8EC", "#FFEFD2", "#D9CDB8"


@lru_cache(maxsize=16)
def _font(ukuran: int, tebal: bool = False):
    from PIL import ImageFont
    for n in (_TBL if tebal else _REG):
        try:
            return ImageFont.truetype(n, ukuran)
        except OSError:
            continue
    try:
        return ImageFont.load_default(size=ukuran)
    except TypeError:
        return ImageFont.load_default()


def gambar_png(h: Hasil, tanggal: str) -> bytes:
    """Foto sheet hasil pembagian: judul, ringkasan, lalu daftar perusahaan tiap tim."""
    from PIL import Image, ImageDraw
    f, fb, fj = _font(22), _font(22, True), _font(30, True)
    M, BR = 28, 42
    tim = tuple(h.tim)
    semua = [str(x) for t in (*tim, "belum") for x in (h.belum if t == "belum" else h.tim[t])[NAMA]]
    ukur = ImageDraw.Draw(Image.new("RGB", (8, 8)))
    lebar_nama = min(640, max(340, max([ukur.textlength(n, font=f) for n in semua] + [0]) + 40))
    kol = [58, int(lebar_nama), 134] + [106] * len(JENIS)
    W = 2 * M + sum(kol)
    n_baris = sum(max(1, len(h.tim[t])) + 3 for t in tim) + (len(h.belum) + 3 if len(h.belum) else 0) + 12
    im = Image.new("RGB", (W, 220 + BR * n_baris), "white")
    d = ImageDraw.Draw(im)

    def potong(teks: str, lebar: float, font) -> str:
        if d.textlength(teks, font=font) <= lebar:
            return teks
        while teks and d.textlength(teks + "…", font=font) > lebar:
            teks = teks[:-1]
        return teks.rstrip() + "…"

    def baris(y: int, isi: list, gaya: str, gabung: int = 0) -> int:
        """isi: teks per kolom. gabung = jumlah kolom pertama yang digabung menjadi satu sel berisi teks isi[0] (rata kiri)."""
        lebar = list(kol)
        if gabung:                                   # isi[0] mengisi sel gabungan; isi[gabung:] mengisi kolom sisanya
            isi = [isi[0]] + list(isi[gabung:])
            lebar = [sum(kol[:gabung])] + kol[gabung:]
        warna_isi = {"kepala": NAVY, "kepala2": ORANYE, "total": KRIM2, "genap": KRIM, "ganjil": "white", "bagian": ORANYE}[gaya]
        teks_putih = gaya in ("kepala", "kepala2", "bagian")
        x = M
        for i, (w, v) in enumerate(zip(lebar, isi)):
            d.rectangle([x, y, x + w, y + BR], fill=warna_isi, outline=GARIS if not teks_putih else warna_isi)
            kiri = (gabung and i == 0) or (not gabung and i == 1)
            font = fb if gaya != "ganjil" and gaya != "genap" else f
            if gaya in ("total",):
                font = fb
            teks = potong(str(v), w - 22, font)
            warna = "white" if teks_putih else NAVY
            if kiri:
                d.text((x + 12, y + BR / 2), teks, font=font, fill=warna, anchor="lm")
            else:
                d.text((x + w / 2, y + BR / 2), teks, font=font, fill=warna, anchor="mm")
            x += w
        return y + BR

    def angka(v: int, nol: str = "-") -> str:
        return str(v) if v else nol

    # judul
    d.rectangle([0, 0, W, 112], fill=NAVY)
    d.rectangle([0, 112, W, 120], fill=ORANYE)
    d.text((M, 38), judul_tim(len(tim)), font=fj, fill="white", anchor="lm")
    d.text((M, 84), f"{tanggal}  ·  SEMAR Bea Cukai", font=f, fill="#F7B733", anchor="lm")
    y = 120 + 22

    # ringkasan
    y = baris(y, ["Ringkasan", "", "Total", *JENIS], "kepala", 2)
    for label in (*tim, "Belum dipilih", "Total"):
        r = h.ringkas[label]
        if label == "Belum dipilih" and not r["perusahaan"]:
            continue
        sebut = f"{label}  ({r['perusahaan']} perusahaan" + (f", {r['anggota']} anggota)" if "anggota" in r and label != "Belum dipilih" else ")")
        y = baris(y, [sebut, "", str(r["Total"]), *[angka(r[j]) for j in JENIS]],
                  "total" if label == "Total" else ("genap" if label in tim[1::2] else "ganjil"), 2)
    per = "  ·  ".join(f"{t} = {_n1(h.ringkas[t]['per_anggota'])}" for t in tim)
    beda = ""
    if len(tim) == 2:
        beda = f"  (selisih {h.selisih_per_anggota:+.1f})"
    elif len(tim) > 2:
        beda = f"  (selisih terbesar {h.selisih_per_anggota:.1f})"
    keterangan = [f"Dokumen per anggota: {per}{beda}".replace(".", ",")]
    if any(v is not None for v in h.rata_jarak.values()):
        km = lambda v: "-" if v is None else f"{v:.1f} km".replace(".", ",")      # noqa: E731
        keterangan.append("Rata-rata jarak antar perusahaan dalam tim: " + "  ·  ".join(f"{t} = {km(h.rata_jarak.get(t))}" for t in tim))

    def lipat(teks: str) -> list[str]:
        """Baris keterangan yang lebih lebar dari gambar (3-4 tim) dipecah di antara tim."""
        hasil = [""]
        for bagian in teks.split("  ·  "):
            gabung = f"{hasil[-1]}  ·  {bagian}" if hasil[-1] else bagian
            if hasil[-1] and d.textlength(gabung, font=fb) > W - 2 * M:
                hasil.append(bagian)
            else:
                hasil[-1] = gabung
        return hasil

    for k in (x for teks in keterangan for x in lipat(teks)):
        d.text((M, y + 24), k, font=fb, fill=NAVY, anchor="lm")
        y += 34
    y += 12

    def daftar(y: int, judul: str, x: pd.DataFrame, gaya_kepala: str) -> int:
        y = baris(y, [judul, "", "", "", "", "", "", ""], "bagian", len(kol))
        y = baris(y, ["No", NAMA, "Total", *JENIS], gaya_kepala)
        if x.empty:
            y = baris(y, ["", "(belum ada perusahaan)", "", "", "", "", "", ""], "ganjil")
        for i, (_, r) in enumerate(x.iterrows(), 1):
            y = baris(y, [i, r[NAMA], r["Total"], *[angka(r[j]) for j in JENIS]], "genap" if i % 2 == 0 else "ganjil")
        t = {"Total": int(x["Total"].sum()), **{j: int(x[j].sum()) for j in JENIS}} if len(x) else None
        y = baris(y, ["", "TOTAL", t["Total"] if t else 0, *[angka(t[j]) if t else "-" for j in JENIS]], "total")
        return y + 24

    for t, n in zip(tim, h.anggota):
        y = daftar(y, f"{t} ({n} anggota) – Daftar Perusahaan yang Diperiksa", h.tim[t], "kepala")
    if len(h.belum):
        y = daftar(y, "Belum dipilih timnya", h.belum, "kepala2")
    im = im.crop((0, 0, W, y))
    buf = io.BytesIO()
    im.save(buf, "PNG", optimize=True)
    return buf.getvalue()


# ===========================================================================
# Tampilan cetak (HTML) + tombol Cetak / WhatsApp / Unduh
# ===========================================================================
def _n(v) -> str:
    return str(v) if v else "-"


def _tabel_tim(judul: str, x: pd.DataFrame, kelas: str) -> str:
    kepala = "".join(f"<th>{j}</th>" for j in JENIS)
    isi = "".join(
        f"<tr><td class=c>{i}</td><td class=l>{H.escape(str(r[NAMA]))}</td><td class=c><b>{r['Total']}</b></td>"
        + "".join(f"<td class=c>{_n(r[j])}</td>" for j in JENIS) + "</tr>"
        for i, (_, r) in enumerate(x.iterrows(), 1)) or f"<tr><td colspan={3 + len(JENIS)} class=kosong>(belum ada perusahaan)</td></tr>"
    tot = "".join(f"<td class=c>{_n(int(x[j].sum()))}</td>" for j in JENIS)
    return (f"<h3 class={kelas}>{H.escape(judul)}</h3><table><thead><tr><th>No</th><th>{NAMA}</th><th>Total Dok</th>{kepala}</tr></thead>"
            f"<tbody>{isi}<tr class=tot><td></td><td class=l>TOTAL</td><td class=c>{int(x['Total'].sum())}</td>{tot}</tr></tbody></table>")


def html_hasil(h: Hasil, tanggal: str, png: bytes | None = None, ringkas_wa: str = "") -> str:
    """Dokumen HTML lengkap sheet hasil. Dipakai di dalam iframe: tombol Cetak mencetak isi iframe saja."""
    kepala = "".join(f"<th>{j}</th>" for j in JENIS)
    baris = ""
    tim = tuple(h.tim)
    for label in (*tim, "Belum dipilih", "Total"):
        r = h.ringkas[label]
        if label == "Belum dipilih" and not r["perusahaan"]:
            continue
        kls = " class=tot" if label == "Total" else ""
        ang = f"{r['anggota']}" if "anggota" in r and label != "Belum dipilih" else "-"
        per = _n1(r["per_anggota"]) if "per_anggota" in r and label in tim else "-"
        baris += (f"<tr{kls}><td class=l>{label}</td><td class=c>{ang}</td><td class=c>{r['perusahaan']}</td><td class=c><b>{r['Total']}</b></td>"
                  f"<td class=c>{per}</td>" + "".join(f"<td class=c>{_n(r[j])}</td>" for j in JENIS) + "</tr>")
    sp = h.selisih_per_anggota
    per = " · ".join(f"{t} <b>{_n1(h.ringkas[t]['per_anggota'])}</b>" for t in tim)
    beda = f" (selisih <b>{sp:+.1f}</b>)" if len(tim) == 2 else f" (selisih terbesar <b>{sp:.1f}</b>)" if len(tim) > 2 else ""
    sel = f"Dokumen per anggota: {per}{beda}".replace(".", ",")
    if any(v is not None for v in h.rata_jarak.values()):
        km = lambda v: "-" if v is None else f"{v:.1f} km".replace(".", ",")      # noqa: E731
        sel += "<br>Rata-rata jarak antar perusahaan dalam tim: " + " · ".join(f"{t} <b>{km(h.rata_jarak.get(t))}</b>" for t in tim)
    peringatan = (f'<div class=awas>Ada {h.ringkas["Belum dipilih"]["perusahaan"]} perusahaan yang belum dipilih timnya.</div>'
                  if h.ringkas["Belum dipilih"]["perusahaan"] else "")
    bagian = "".join(_tabel_tim(f"{t} ({n} anggota) – Daftar Perusahaan yang Diperiksa", h.tim[t], kls)
                     for t, n, kls in zip(tim, h.anggota, ("t1", "t2", "tk3", "tk4")))
    warna_lain = "h3.tk3{background:#1B4F9C}h3.tk4{background:#B85A00}" if len(tim) > 2 else ""
    if len(h.belum):
        bagian += _tabel_tim("Belum dipilih timnya", h.belum, "t3")
    uri = "data:image/png;base64," + base64.b64encode(png).decode() if png else ""
    tombol_wa = ('<button id=wa class=wa>Kirim foto ke WhatsApp</button><button id=unduh>Unduh foto</button>' if png else "")
    js_data = (f"var FOTO={_js(uri)},TEKS={_js(ringkas_wa)},NAMA={_js('pembagian-tim-' + datetime.now().strftime('%Y%m%d') + '.png')};"
               if png else "var FOTO='',TEKS='',NAMA='';")
    return f"""<!doctype html><html lang=id><head><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1">
<title>Pembagian Tim</title><style>
*{{box-sizing:border-box}}
html,body{{margin:0;padding:0;background:transparent;font-family:Arial,Helvetica,sans-serif;color:#1B2440;-webkit-print-color-adjust:exact;print-color-adjust:exact}}
.bar{{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:0 0 10px}}
.bar button{{font:600 13.5px Arial,sans-serif;padding:8px 14px;border-radius:999px;border:1px solid #F58220;background:#fff;color:#B85A00;cursor:pointer}}
.bar button:hover{{background:#FFEFD2}}.bar button.wa{{background:#1FA855;border-color:#1FA855;color:#fff}}.bar button.wa:hover{{background:#178C46}}
#pesan{{font-size:12.5px;color:#0A1F44;background:#FFEFD2;border-radius:8px;padding:6px 10px;display:none}}
.kertas{{background:#fff;border:1px solid #E6D9C0;border-radius:12px;padding:16px 18px}}
.judul{{background:#0A1F44;color:#fff;border-radius:10px;padding:12px 16px;border-bottom:5px solid #F58220}}
.judul b{{display:block;font-size:17px;letter-spacing:.2px}}.judul span{{font-size:12.5px;color:#F7B733}}
table{{width:100%;border-collapse:collapse;font-size:13px;margin:0 0 6px}}
th{{background:#0A1F44;color:#fff;padding:6px 6px;border:1px solid #0A1F44;font-size:12.5px}}
td{{padding:5px 7px;border:1px solid #D9CDB8}}tbody tr:nth-child(even){{background:#FFF8EC}}
td.c{{text-align:center}}td.l{{text-align:left}}tr.tot td{{background:#FFEFD2;font-weight:700}}td.kosong{{text-align:center;color:#8A8F9E;font-style:italic}}
h3{{margin:16px 0 6px;padding:6px 10px;color:#fff;border-radius:6px;font-size:14px}}h3.t1{{background:#0A1F44}}h3.t2{{background:#F58220}}h3.t3{{background:#8A8F9E}}{warna_lain}
.sel{{margin:6px 0 0;font-size:13px}}.awas{{margin:8px 0 0;padding:6px 10px;background:#FFF1CC;border-left:4px solid #F58220;font-size:12.5px}}
.kecil{{font-size:11px;color:#8A8F9E;margin-top:10px}}
@page{{size:A4 portrait;margin:10mm}}
@media print{{.bar{{display:none}}.kertas{{border:0;padding:0}}body{{background:#fff}}h3{{break-after:avoid}}tr{{break-inside:avoid}}}}
</style></head><body>
<div class=bar><button id=cetak>Cetak</button>{tombol_wa}<span id=pesan></span></div>
<div class=kertas>
<div class=judul><b>{H.escape(judul_tim(len(tim)))}</b><span>{H.escape(tanggal)} · SEMAR Bea Cukai</span></div>
<h3 class=t1 style="margin-top:12px">Ringkasan</h3>
<table><thead><tr><th>Tim</th><th>Anggota</th><th>Perusahaan</th><th>Total Dok</th><th>Dok / anggota</th>{kepala}</tr></thead><tbody>{baris}</tbody></table>
<div class=sel>{sel}</div>{peringatan}
{bagian}
<div class=kecil>Dibuat dengan SEMAR · {H.escape(tanggal)}</div>
</div>
<script>
{js_data}
(function(){{
  var pesan=document.getElementById('pesan'),t;
  function info(s){{pesan.textContent=s;pesan.style.display='inline-block';clearTimeout(t);t=setTimeout(function(){{pesan.style.display='none';}},9000);}}
  function unduh(){{var a=document.createElement('a');a.href=FOTO;a.download=NAMA;document.body.appendChild(a);a.click();a.remove();}}
  async function berkas(){{var r=await fetch(FOTO);var b=await r.blob();return new File([b],NAMA,{{type:'image/png'}});}}
  document.getElementById('cetak').onclick=function(){{window.focus();window.print();}};
  var u=document.getElementById('unduh');if(u)u.onclick=function(){{unduh();info('Foto diunduh.');}};
  var w=document.getElementById('wa');
  if(w)w.onclick=async function(){{
    try{{
      var f=await berkas();
      if(navigator.canShare&&navigator.canShare({{files:[f]}})){{
        try{{await navigator.share({{files:[f],text:TEKS}});return;}}catch(e){{if(e&&e.name==='AbortError')return;}}
      }}
      try{{
        await navigator.clipboard.write([new ClipboardItem({{'image/png':f}})]);
        info('Foto disalin. Di WhatsApp, buka chat lalu tempel (Ctrl+V).');
        window.open('https://api.whatsapp.com/send?text='+encodeURIComponent(TEKS.split('\\n').slice(0,2).join(' ')),'_blank');
        return;
      }}catch(e){{}}
      unduh();info('Foto diunduh. Kirim lewat WhatsApp sebagai gambar dari galeri atau folder unduhan.');
    }}catch(e){{unduh();info('Foto diunduh. Kirim lewat WhatsApp sebagai gambar.');}}
  }};
}})();
</script></body></html>"""


def _js(teks: str) -> str:
    import json
    return json.dumps(teks).replace("</", "<\\/")


# ===========================================================================
# Komponen tempel (Ctrl+V) screenshot
# ===========================================================================
HTML_TEMPEL = r"""<!doctype html>
<html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<style>
html,body{margin:0;padding:0;background:transparent;font-family:Arial,Helvetica,sans-serif;overflow:hidden}
#z{box-sizing:border-box;border:2px dashed #F58220;border-radius:14px;background:#FFF8EC;color:#1B2440;text-align:center;
  padding:16px 12px;min-height:84px;outline:none;cursor:text;caret-color:transparent;transition:background .15s}
#z:hover,#z:focus{background:#FFEFD2;border-style:solid}
#z b{display:block;font-size:14.5px;margin-bottom:4px}#z small{font-size:12.3px;color:#5A6280;line-height:1.45;display:block}
#z.ok{border-color:#1FA855;background:#E8F7EE}#z.salah{border-color:#C0392B;background:#FDECEA}
</style></head><body>
<div id="z" contenteditable="true" spellcheck="false" role="textbox" aria-label="Tempel screenshot">
  <b id="j">Tempel screenshot di sini</b>
  <small id="s">Ambil screenshot (Win+Shift+S, atau tombol Print Screen), lalu tekan <b style="display:inline">Ctrl+V</b>.<br>Boleh juga klik kotak ini dulu, lalu Ctrl+V. Bisa berulang untuk beberapa screenshot.</small>
</div>
<script>
(function () {
  function kirim(type, data) { window.parent.postMessage(Object.assign({isStreamlitMessage: true, type: type}, data), "*"); }
  var z = document.getElementById("z"), j = document.getElementById("j"), s = document.getElementById("s"), jumlah = 0, reset;
  var BATAS = 15 * 1024 * 1024;
  function tampil(kelas, judul, ket) {
    z.className = kelas; j.textContent = judul; s.textContent = ket;
    clearTimeout(reset);
    reset = setTimeout(function () { z.className = ""; }, 4000);
  }
  function baca(file) {
    if (file.size > BATAS) { tampil("salah", "Gambar terlalu besar", "Batas 15 MB. Potong atau kecilkan screenshot."); return; }
    var r = new FileReader();
    r.onload = function () {
      jumlah += 1;
      kirim("streamlit:setComponentValue", {dataType: "json", value: {
        seq: Date.now() * 1000 + (jumlah % 1000), mime: file.type || "image/png", data: String(r.result).split(",")[1] || ""}});
      tampil("ok", "Screenshot diterima (" + jumlah + ")", "Tempel lagi bila ada screenshot lain. Hasilnya muncul di bawah.");
    };
    r.readAsDataURL(file);
  }
  function tempel(ev) {
    var items = (ev.clipboardData && ev.clipboardData.items) || [], ada = false;
    for (var i = 0; i < items.length; i++) {
      if (items[i].kind === "file" && /^image\//.test(items[i].type)) { var f = items[i].getAsFile(); if (f) { baca(f); ada = true; } }
    }
    if (ada) { ev.preventDefault(); ev.stopPropagation(); }
  }
  z.addEventListener("paste", tempel);
  z.addEventListener("keydown", function (e) { if (!(e.ctrlKey || e.metaKey) && e.key.length === 1) e.preventDefault(); });
  z.addEventListener("beforeinput", function (e) { if (e.inputType && e.inputType.indexOf("insert") === 0) e.preventDefault(); });
  // Ctrl+V juga ditangkap di halaman utama (tanpa klik kotak), selama bukan sedang mengetik di kolom isian.
  var induk = null;
  function diKolom(t) { return t && (t.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(t.tagName)); }
  function tempelInduk(ev) { if (!diKolom(ev.target)) tempel(ev); }
  try { induk = window.parent.document; induk.addEventListener("paste", tempelInduk, true); } catch (e) { induk = null; }
  window.addEventListener("pagehide", function () { if (induk) { try { induk.removeEventListener("paste", tempelInduk, true); } catch (e) {} } });
  window.addEventListener("message", function (ev) {
    var d = ev.data;
    if (d && d.type === "streamlit:render") kirim("streamlit:setFrameHeight", {height: 112});
  });
  kirim("streamlit:componentReady", {apiVersion: 1});
  kirim("streamlit:setFrameHeight", {height: 112});
})();
</script></body></html>
"""


def tulis_komponen_tempel() -> str:
    """Tulis berkas komponen tempel (index.html) di samping modul ini dan kembalikan foldernya."""
    import tempfile
    for dasar in (Path(__file__).resolve().parent, Path(tempfile.gettempdir())):
        try:
            folder = dasar / "_komponen_tempel"
            folder.mkdir(exist_ok=True)
            berkas = folder / "index.html"
            if not berkas.exists() or berkas.read_text(encoding="utf-8") != HTML_TEMPEL:
                berkas.write_text(HTML_TEMPEL, encoding="utf-8")
            return str(folder)
        except OSError:
            continue
    raise GalatTim("Folder komponen tempel tidak bisa dibuat. Pastikan folder SEMAR bisa ditulis.")
