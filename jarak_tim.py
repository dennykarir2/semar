"""
Jarak antar perusahaan di Kawasan Industri Kendal (KIK) dan pembagian tim (1 sampai 4 tim).

Kriteria pembagian (berurutan):
  1. Jumlah dokumen: dibagi sesuai proporsi jumlah anggota tiap tim (mis. 2 : 1 anggota -> Tim 1 memegang kira-kira dua kali
     lipat dokumen Tim 2). Selisih yang masih dianggap seimbang diatur oleh `toleransi` (pecahan dari total dokumen).
  2. Kedekatan lokasi: di antara semua pembagian yang jumlahnya seimbang, dipilih yang jumlah jarak antar perusahaan
     dalam satu tim paling kecil, sehingga perusahaan yang berdekatan jatuh ke tim yang sama.

Sumber jarak, dari yang terbaik:
  - rute jalan dari Google Maps (Routes API, dihitung sekali lalu disimpan);
  - perkiraan dari koordinat: jarak garis lurus x FAKTOR_RUTE (dipakai bila rute Google belum ada).
Perusahaan tanpa lokasi tidak mempengaruhi kedekatan: jaraknya dianggap rata-rata jarak yang diketahui.

Berkas ini tidak memakai Streamlit. Penyimpanan lokasi dan jarak ada di penyimpanan.py.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from typing import Callable
from urllib.parse import unquote

import numpy as np
import requests

FAKTOR_RUTE = 1.3            # garis lurus -> perkiraan jarak jalan di kawasan industri
BATAS_EKSAK = 20             # sampai sebanyak ini perusahaan, semua kemungkinan pembagian diperiksa (hasil pasti terbaik)
URL_RUTE = "https://routes.googleapis.com/distanceMatrix/v2:computeRouteMatrix"
URL_CARI = "https://places.googleapis.com/v1/places:searchText"
LOKASI_KATA = "Kawasan Industri Kendal"
MAKS_ELEMEN = 600            # batas Routes API: 625 elemen (asal x tujuan) per permintaan


class GalatJarak(Exception):
    """Galat yang pesannya aman ditampilkan langsung kepada pengguna."""


# ===========================================================================
# Koordinat
# ===========================================================================
def _valid(lat: float, lng: float) -> bool:
    return -90 <= lat <= 90 and -180 <= lng <= 180


def wajar_indonesia(lat: float, lng: float) -> bool:
    return -11.5 <= lat <= 6.5 and 94.0 <= lng <= 141.5


def parse_koordinat(teks) -> tuple[float, float] | None:
    """'-6.95, 110.21' atau tautan Google Maps (.../@-6.95,110.21,17z, ...!3d-6.95!4d110.21, ...?q=-6.95,110.21)."""
    t = unquote(str(teks or "")).strip()
    if not t:
        return None
    pola = (r"@(-?\d+\.\d+),\s*(-?\d+\.\d+)",
            r"!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)",
            r"[?&](?:q|ll|query|destination|center)=\s*(-?\d+\.\d+)\s*[,+ ]\s*(-?\d+\.\d+)",
            r"^\s*\(?\s*(-?\d{1,2}\.\d+)\s*[,;\s]\s*(-?\d{1,3}\.\d+)\s*\)?\s*$",
            r"(-?\d{1,2}\.\d{3,})\D{1,6}(-?\d{2,3}\.\d{3,})")
    for p in pola:
        m = re.search(p, t)
        if m:
            lat, lng = float(m.group(1)), float(m.group(2))
            if _valid(lat, lng):
                return lat, lng
    return None


def koordinat_dari_masukan(teks) -> tuple[float, float] | None:
    """Seperti parse_koordinat, tetapi tautan pendek Google Maps (maps.app.goo.gl) diikuti dulu ke alamat panjangnya."""
    hasil = parse_koordinat(teks)
    if hasil:
        return hasil
    t = str(teks or "").strip()
    if re.match(r"https?://(maps\.app\.goo\.gl|goo\.gl/maps|g\.co/kgs)", t):
        try:
            r = requests.get(t, allow_redirects=True, timeout=10, headers={"User-Agent": "Mozilla/5.0"})
            return parse_koordinat(r.url) or parse_koordinat(r.text[:200000])
        except requests.RequestException:
            return None
    return None


def haversine_m(a: tuple[float, float], b: tuple[float, float]) -> float:
    R = 6371000.0
    p1, p2 = math.radians(a[0]), math.radians(b[0])
    dp, dl = p2 - p1, math.radians(b[1] - a[1])
    h = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * R * math.asin(math.sqrt(h))


# ===========================================================================
# Google Maps (Places untuk mencari lokasi, Routes untuk jarak rute)
# ===========================================================================
def _post(url: str, kunci_api: str, field_mask: str, body: dict, timeout: int = 30):
    try:
        r = requests.post(url, json=body, timeout=timeout,
                          headers={"X-Goog-Api-Key": kunci_api, "X-Goog-FieldMask": field_mask, "Content-Type": "application/json"})
    except requests.RequestException as e:
        raise GalatJarak(f"Google Maps tidak bisa dihubungi ({type(e).__name__}).") from e
    if r.status_code != 200:
        try:
            pesan = r.json().get("error", {}).get("message", "")
        except ValueError:
            pesan = r.text[:200]
        raise GalatJarak(f"Google Maps menolak permintaan ({r.status_code}): {pesan}")
    return r


def cari_lokasi(kunci_api: str, nama: str) -> dict | None:
    """Cari perusahaan di Google Maps (Places API, Text Search) dengan kata kunci 'nama + Kawasan Industri Kendal'.
    Mengembalikan {'lat', 'lng', 'alamat', 'nama_google'} atau None bila tidak ketemu."""
    body = {"textQuery": f"{nama} {LOKASI_KATA}", "languageCode": "id", "regionCode": "ID", "maxResultCount": 1}
    r = _post(URL_CARI, kunci_api, "places.displayName,places.formattedAddress,places.location", body)
    tempat = r.json().get("places") or []
    if not tempat:
        return None
    t = tempat[0]
    loc = t.get("location") or {}
    if "latitude" not in loc or "longitude" not in loc:
        return None
    return {"lat": float(loc["latitude"]), "lng": float(loc["longitude"]), "alamat": t.get("formattedAddress", ""),
            "nama_google": (t.get("displayName") or {}).get("text", "")}


def _titik(t: tuple[float, float]) -> dict:
    return {"waypoint": {"location": {"latLng": {"latitude": t[0], "longitude": t[1]}}}}


def jarak_rute(kunci_api: str, titik: list[tuple[float, float]], asal: list[int] | None = None) -> dict[tuple[int, int], float]:
    """Jarak rute mobil (meter) dari tiap titik `asal` (indeks; bawaan semua) ke semua titik. {(i, j): meter}."""
    n = len(titik)
    asal = list(range(n)) if asal is None else list(asal)
    per = max(1, MAKS_ELEMEN // max(1, n))
    hasil: dict[tuple[int, int], float] = {}
    for awal in range(0, len(asal), per):
        blok = asal[awal:awal + per]
        body = {"origins": [_titik(titik[i]) for i in blok], "destinations": [_titik(t) for t in titik],
                "travelMode": "DRIVE", "routingPreference": "TRAFFIC_UNAWARE"}
        r = _post(URL_RUTE, kunci_api, "originIndex,destinationIndex,distanceMeters,status,condition", body, timeout=60)
        try:
            data = r.json()
        except ValueError:                                    # aliran JSON per baris
            import json
            data = [json.loads(x) for x in r.text.splitlines() if x.strip().startswith("{")]
        for e in data if isinstance(data, list) else [data]:
            if not isinstance(e, dict) or "distanceMeters" not in e:
                continue
            i, j = blok[int(e.get("originIndex", 0))], int(e.get("destinationIndex", 0))
            if i != j:
                hasil[(i, j)] = float(e["distanceMeters"])
    return hasil


# ===========================================================================
# Peta jarak
# ===========================================================================
@dataclass
class InfoJarak:
    rute: int = 0                                   # pasangan perusahaan yang jaraknya dari rute Google Maps
    perkiraan: int = 0                              # pasangan yang jaraknya perkiraan garis lurus x FAKTOR_RUTE
    tanpa_lokasi: list[str] = field(default_factory=list)


class PetaJarak:
    """Gabungan lokasi perusahaan (koordinat) dan jarak rute yang sudah tersimpan."""

    def __init__(self, lokasi: dict[str, dict], jarak: dict[tuple[str, str], float], kunci: Callable[[str], str]):
        self.lokasi, self.jarak, self.kunci = lokasi or {}, jarak or {}, kunci

    def titik(self, nama: str) -> tuple[float, float] | None:
        x = self.lokasi.get(self.kunci(nama))
        return (x["lat"], x["lng"]) if x else None

    def jarak_km(self, a: str, b: str) -> tuple[float | None, str]:
        """(km, 'rute' | 'perkiraan' | '')"""
        ka, kb = self.kunci(a), self.kunci(b)
        rute = [self.jarak[p] for p in ((ka, kb), (kb, ka)) if p in self.jarak]
        if rute:
            return sum(rute) / len(rute) / 1000.0, "rute"
        ta, tb = self.titik(a), self.titik(b)
        if ta and tb:
            return haversine_m(ta, tb) * FAKTOR_RUTE / 1000.0, "perkiraan"
        return None, ""

    def matriks(self, nama: list[str]) -> tuple[np.ndarray | None, InfoJarak]:
        """Matriks jarak km (n x n). Pasangan tanpa data diisi rata-rata jarak yang diketahui. None bila tidak ada data sama sekali."""
        n = len(nama)
        D = np.full((n, n), np.nan)
        info = InfoJarak(tanpa_lokasi=[x for x in nama if self.titik(x) is None])
        for i in range(n):
            D[i, i] = 0.0
            for j in range(i + 1, n):
                km, sumber = self.jarak_km(nama[i], nama[j])
                if km is None:
                    continue
                D[i, j] = D[j, i] = km
                if sumber == "rute":
                    info.rute += 1
                else:
                    info.perkiraan += 1
        diketahui = D[np.triu_indices(n, 1)] if n > 1 else np.array([])
        diketahui = diketahui[~np.isnan(diketahui)]
        if diketahui.size == 0:
            return None, info
        D[np.isnan(D)] = float(diketahui.mean())
        return D, info

    def rata_dalam_tim(self, nama: list[str]) -> float | None:
        """Rata-rata jarak antar perusahaan (km) di dalam satu tim; None bila kurang dari dua perusahaan atau tanpa data."""
        km = [self.jarak_km(a, b)[0] for i, a in enumerate(nama) for b in nama[i + 1:]]
        km = [x for x in km if x is not None]
        return sum(km) / len(km) if km else None


# ===========================================================================
# Pembagian dua tim
# ===========================================================================
def _terdekat_jumlah(jumlah: list[int], target: float) -> int:
    """Selisih terkecil antara jumlah dokumen sebuah himpunan perusahaan dan target (subset-sum dengan bitset)."""
    bit = 1
    for v in jumlah:
        bit |= bit << int(v)
    total = sum(jumlah)
    terbaik = total
    for s in range(1, total):
        if bit >> s & 1:
            terbaik = min(terbaik, abs(s - target))
    return terbaik


def _eksak(jumlah: list[int], D: np.ndarray | None, target1: float, band: float) -> list[int]:
    n = len(jumlah)
    j = np.array(jumlah, dtype=np.int64)
    S = np.zeros(1)                                   # S[m] = jumlah jarak antar pasangan perusahaan pada himpunan m
    Dj = np.zeros(1, dtype=np.int64)                  # Dj[m] = jumlah dokumen himpunan m
    for k in range(n):
        if D is not None:
            W = np.zeros(1)
            for m in range(k):
                W = np.concatenate([W, W + D[k, m]])
            S = np.concatenate([S, S + W])
        Dj = np.concatenate([Dj, Dj + j[k]])
    sel = np.abs(Dj - target1)
    layak = sel <= band + 1e-9
    layak[0] = layak[-1] = False                      # tiap tim minimal satu perusahaan
    idx = np.flatnonzero(layak)
    if idx.size == 0:                                 # tidak mungkin terjadi (band >= selisih terbaik), jaga-jaga
        idx = np.arange(1, len(Dj) - 1)
    biaya = np.round((S + S[::-1])[idx], 6) if D is not None else np.zeros(idx.size)
    urut = np.lexsort((idx, np.round(sel[idx], 6), biaya))      # biaya terkecil, lalu selisih jumlah terkecil, lalu urutan tetap
    m = int(idx[urut[0]])
    return [(m >> i) & 1 for i in range(n)]           # bit 1 = Tim 1 (tim yang jumlah anggotanya a1)


def _heuristik(jumlah: list[int], D: np.ndarray | None, target1: float, band: float, mulai: int = 14) -> list[int]:
    """Pencarian lokal (pindah satu perusahaan atau tukar dua) dari beberapa awal acak yang tetap (hasil selalu sama)."""
    n = len(jumlah)
    j = np.array(jumlah, dtype=float)
    Dm = D if D is not None else np.zeros((n, n))
    BESAR = (float(Dm.max()) + 1.0) * n * n

    def biaya(S: float, d1: float, n1: int) -> float:
        pelanggaran = max(0.0, abs(d1 - target1) - band)
        return S + BESAR * pelanggaran + (BESAR * 10 if n1 in (0, n) else 0.0)

    def jumlah_intra(x: np.ndarray) -> float:
        return float((Dm * (x[:, None] == x[None, :])).sum() / 2)

    rng = np.random.default_rng(7)
    terbaik, biaya_terbaik = None, math.inf
    for r in range(mulai):
        if r == 0:                                     # awal 1: tamak berdasarkan jumlah dokumen
            x = np.zeros(n, dtype=int)
            d1 = 0.0
            for i in np.argsort(-j, kind="stable"):
                if d1 + j[i] <= target1 + 1e-9:
                    x[i], d1 = 1, d1 + j[i]
        else:
            x = (rng.random(n) < target1 / max(1.0, j.sum())).astype(int)
        for _ in range(400):
            same = x[:, None] == x[None, :]
            s = (Dm * same).sum(axis=1)
            o = (Dm * ~same).sum(axis=1)
            g = o - s                                  # perubahan jarak bila perusahaan i pindah tim
            S = float((Dm * same).sum() / 2)
            d1, n1 = float(j[x == 1].sum()), int((x == 1).sum())
            sekarang = biaya(S, d1, n1)
            terbaik_langkah, langkah = sekarang - 1e-9, None
            for i in range(n):                         # pindah satu perusahaan
                d1b = d1 - j[i] if x[i] == 1 else d1 + j[i]
                n1b = n1 - 1 if x[i] == 1 else n1 + 1
                c = biaya(S + g[i], d1b, n1b)
                if c < terbaik_langkah:
                    terbaik_langkah, langkah = c, (i, -1)
            satu, dua = np.flatnonzero(x == 1), np.flatnonzero(x == 0)
            if satu.size and dua.size:                 # tukar satu perusahaan Tim 1 dengan satu perusahaan Tim 2
                dS = g[satu][:, None] + g[dua][None, :] - 2 * Dm[np.ix_(satu, dua)]
                d1b = d1 - j[satu][:, None] + j[dua][None, :]
                pel = np.maximum(0.0, np.abs(d1b - target1) - band)
                c = S + dS + BESAR * pel
                a, b = np.unravel_index(int(np.argmin(c)), c.shape)
                if c[a, b] < terbaik_langkah:
                    terbaik_langkah, langkah = float(c[a, b]), (int(satu[a]), int(dua[b]))
            if langkah is None:
                break
            i, k = langkah
            x[i] = 1 - x[i]
            if k >= 0:
                x[k] = 1 - x[k]
        c = biaya(jumlah_intra(x), float(j[x == 1].sum()), int((x == 1).sum()))
        if c < biaya_terbaik - 1e-9:
            terbaik, biaya_terbaik = x.copy(), c
    return [int(v) for v in terbaik]


def bagi_tim(jumlah: list[int], D: np.ndarray | None, anggota1: int = 2, anggota2: int = 2, toleransi: float = 0.05) -> list[int]:
    """Bagi perusahaan ke dua tim. jumlah[i] = jumlah dokumen perusahaan i; D = matriks jarak km (None = abaikan jarak).
    Mengembalikan daftar 0/1 per perusahaan: 1 = Tim 1, 0 = Tim 2.
    toleransi = selisih jumlah dokumen yang masih dianggap seimbang, sebagai pecahan dari total dokumen."""
    n = len(jumlah)
    a1, a2 = max(1, int(anggota1)), max(1, int(anggota2))
    if n == 0:
        return []
    if n == 1:
        return [1 if a1 >= a2 else 0]
    total = float(sum(jumlah))
    target1 = total * a1 / (a1 + a2)
    band = max(max(0.0, toleransi) * total, float(_terdekat_jumlah(list(jumlah), target1)))
    if n <= BATAS_EKSAK:
        return _eksak(list(jumlah), D, target1, band)
    return _heuristik(list(jumlah), D, target1, band)


# ===========================================================================
# Pembagian 1, 3, atau 4 tim (2 tim tetap memakai bagi_tim di atas)
# ===========================================================================
BATAS_KOMBINASI = 1_200_000  # sampai sebanyak ini kemungkinan (jumlah_tim ** perusahaan), semuanya diperiksa


def _eksak_banyak(j: np.ndarray, D: np.ndarray, target: np.ndarray, tol: float) -> np.ndarray:
    n, k = len(j), len(target)
    nomor = np.arange(k ** n, dtype=np.int64)
    A = np.stack([(nomor // k ** i) % k for i in range(n)], axis=1).astype(np.int8)
    d = np.stack([(A == t) @ j for t in range(k)], axis=1)
    terisi = sum((A == t).any(axis=1).astype(np.int8) for t in range(k))
    A, d = A[terisi == min(n, k)], d[terisi == min(n, k)]          # sebisa mungkin tidak ada tim kosong
    simpang = np.abs(d - target)
    band = max(tol, float(simpang.max(axis=1).min()))              # selisih terbaik yang mungkin, atau toleransi
    layak = simpang.max(axis=1) <= band + 1e-9
    A, sel = A[layak], simpang[layak].sum(axis=1)
    S = np.zeros(len(A))
    for i in range(n):
        for m in range(i + 1, n):
            S += D[i, m] * (A[:, i] == A[:, m])
    return A[np.lexsort((np.round(sel, 6), np.round(S, 6)))[0]].astype(int)    # jarak terkecil, lalu selisih terkecil


def _perbaiki(x: np.ndarray, j: np.ndarray, D: np.ndarray, target: np.ndarray, denda) -> np.ndarray:
    """Pencarian lokal: pindah satu perusahaan atau tukar dua perusahaan selama biaya (jarak + denda jumlah) masih turun."""
    x = x.copy()
    n, k = len(x), len(target)
    baris = np.arange(n)
    for _ in range(600):
        O = np.eye(k)[x]                                           # n x k
        M = D @ O                                                  # jumlah jarak perusahaan i ke anggota tiap tim
        d, isi = j @ O, O.sum(axis=0)
        kini = denda(d, target)
        # pindah satu perusahaan i ke tim b
        dasar = denda(d[x] - j, target[x]) - kini[x]
        pindah = M - M[baris, x][:, None] + dasar[:, None] + denda(d[None, :] + j[:, None], target[None, :]) - kini[None, :]
        pindah[baris, x] = np.inf
        if n >= k:
            pindah[isi[x] <= 1, :] = np.inf                        # jangan mengosongkan tim
        # tukar perusahaan i (tim a) dengan perusahaan m (tim b)
        ke = M[:, x]                                               # ke[i, m] = jarak i ke anggota tim m
        geser = ke - M[baris, x][:, None]
        va = (d[x] - j)[:, None] + j[None, :]
        pa = denda(va, target[x][:, None]) - kini[x][:, None]
        tukar = geser + geser.T - 2 * D + pa + pa.T
        tukar[x[:, None] == x[None, :]] = np.inf
        if min(pindah.min(), tukar.min()) >= -1e-9:
            break
        if pindah.min() <= tukar.min():
            i, b = np.unravel_index(int(np.argmin(pindah)), pindah.shape)
            x[i] = b
        else:
            i, m = np.unravel_index(int(np.argmin(tukar)), tukar.shape)
            x[i], x[m] = x[m], x[i]
    return x


def _heuristik_banyak(j: np.ndarray, D: np.ndarray, target: np.ndarray, tol: float, mulai: int = 14) -> np.ndarray:
    """Untuk perusahaan yang banyak: cari dulu selisih jumlah terbaik, lalu di dalam batas itu perkecil jarak.
    Titik awal acaknya tetap, sehingga hasilnya selalu sama."""
    n, k = len(j), len(target)
    rng = np.random.default_rng(7)
    tamak = np.zeros(n, dtype=int)
    d = np.zeros(k)
    urut_tim = np.argsort(-target, kind="stable")
    for urut, i in enumerate(np.argsort(-j, kind="stable")):
        t = int(urut_tim[urut]) if urut < k else int(np.argmax(target - d))
        tamak[i], d[t] = t, d[t] + j[i]
    awal = [tamak]
    for _ in range(mulai - 1):
        awal.append(rng.permutation(np.concatenate([np.arange(k), rng.integers(0, k, n - k)])))
    nol = np.zeros((n, n))
    seimbang = [_perbaiki(x, j, nol, target, lambda v, t: (v - t) ** 2) for x in awal]

    def simpang(x):
        return np.abs(np.bincount(x, weights=j, minlength=k) - target)
    band = max(tol, min(float(simpang(x).max()) for x in seimbang))
    besar = (float(D.max()) + 1.0) * n * n

    def denda(v, t):
        return besar * np.maximum(0.0, np.abs(v - t) - band)
    calon = [_perbaiki(x, j, D, target, denda) for x in seimbang + awal]

    def nilai(x):
        lewat = float(np.maximum(0.0, simpang(x) - band).sum())
        jarak = float((D * (x[:, None] == x[None, :])).sum() / 2)
        return round(lewat, 6), round(jarak, 6), round(float(simpang(x).sum()), 6)
    return min(calon, key=nilai)


def bagi_banyak(jumlah: list[int], D: np.ndarray | None, anggota, toleransi: float = 0.05) -> list[int]:
    """Bagi perusahaan ke len(anggota) tim. Mengembalikan indeks tim per perusahaan (0 = Tim 1, 1 = Tim 2, dst.).
    Kriterianya sama dengan bagi_tim: jumlah dokumen sesuai proporsi anggota, lalu jarak dalam tim sekecil mungkin."""
    n, a = len(jumlah), [max(1, int(v)) for v in anggota]
    k = len(a)
    if n == 0 or k == 1:
        return [0] * n
    if k == 2:
        return [0 if v == 1 else 1 for v in bagi_tim(jumlah, D, a[0], a[1], toleransi)]
    j = np.array(jumlah, dtype=float)
    Dm = D if D is not None else np.zeros((n, n))
    target = j.sum() * np.array(a, dtype=float) / sum(a)
    tol = max(0.0, toleransi) * float(j.sum()) * 2 / k         # toleransi 2 tim, diperkecil seukuran jatah tiap tim
    if k ** n <= BATAS_KOMBINASI:
        x = _eksak_banyak(j, Dm, target, tol)
    else:
        x = _heuristik_banyak(j, Dm, target, tol)
    # tim yang anggotanya sama banyak bisa saling bertukar nama: beri nomor lebih kecil pada yang dokumennya lebih banyak
    peta = {}
    for banyak in set(a):
        sama = [t for t in range(k) if a[t] == banyak]
        urut = sorted(sama, key=lambda t: (-float(j[x == t].sum()), int(np.argmax(x == t)) if (x == t).any() else n))
        peta.update(zip(urut, sama))
    return [peta[int(t)] for t in x]
