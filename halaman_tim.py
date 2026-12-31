"""
Tampilan sub halaman "Pembagian Tim" (di dalam Pemeriksaan Barang).

  Masukan : unggah foto/PDF/Excel/CSV, kamera, atau tempel screenshot (Ctrl+V)
  Sheet 1 : perusahaan x BC25, BC27, BC41, BC261, BC262 + kolom Tim (dropdown Tim 1 sampai Tim 4; bawaan 2 tim), bisa disunting
  Sheet 2 : hasil pembagian per tim, berubah langsung saat kolom Tim dipilih; ada Cetak dan kirim foto ke WhatsApp

Kriteria pembagian: (1) jumlah dokumen sesuai proporsi jumlah anggota tiap tim, (2) perusahaan yang berdekatan di Kawasan
Industri Kendal dalam satu tim (jarak rute Google Maps, atau perkiraan dari koordinat).

Logikanya ada di pembagian_tim.py dan jarak_tim.py. Dipanggil dari app_web.py: HT.tampil(agen, db, kunci_google).
"""

from __future__ import annotations

import base64
import inspect
import time

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import jarak_tim as JT
import pembagian_tim as PT
import pemeriksaan as PM

_KW_DIALOG = {"on_dismiss": "rerun"} if "on_dismiss" in inspect.signature(st.dialog).parameters else {}
MAKS_FOTO = 12
# Prioritas pembagian: selisih jumlah dokumen yang masih dianggap seimbang (pecahan dari total dokumen); sisanya dipakai untuk kedekatan
PRIORITAS = {"Jumlah paling seimbang": 0.0, "Seimbang (bawaan)": 0.05, "Longgar": 0.12, "Utamakan kedekatan": 0.25}
PRIORITAS_BAWAAN = "Seimbang (bawaan)"
KOL_LOKASI = "Lokasi (koordinat atau tautan Google Maps)"
EKSTENSI = {"image/png": "png", "image/jpeg": "jpg", "image/jpg": "jpg", "image/webp": "webp", "image/bmp": "bmp"}


def _init() -> None:
    ss = st.session_state
    ss.setdefault("pt_foto", [])          # foto kamera dan hasil tempel: [{"nama", "data", "sumber"}]
    ss.setdefault("pt_upver", 0)          # dinaikkan untuk mengosongkan kotak unggah
    ss.setdefault("pt_kamver", 0)
    ss.setdefault("pt_tempel_seq", 0)
    ss.setdefault("pt_df", None)          # tabel sumber sheet 1 (hasil baca masukan atau hasil sunting yang dipulihkan)
    ss.setdefault("pt_ver", 0)
    ss.setdefault("pt_tersimpan", None)   # suntingan terakhir pengguna (agar tidak hilang saat pindah sub halaman)
    ss.setdefault("pt_info", [])
    ss.setdefault("pt_pesan", "")
    ss.setdefault("pt_pref", {"jml": 2, "a1": 2, "a2": 2, "a3": 2, "a4": 2, "prio": PRIORITAS_BAWAAN})     # jumlah tim, anggota, dan prioritas (bertahan antar sub halaman)
    ss.setdefault("pt_lokver", 0)
    ss.setdefault("pt_peta", None)


def _iframe(html: str, tinggi: int) -> None:
    """Tampilkan HTML penuh di dalam iframe. st.components.v1.html akan dihapus Streamlit, jadi st.iframe dipakai bila ada."""
    if hasattr(st, "iframe"):
        st.iframe(html, height=tinggi)
    else:
        components.html(html, height=tinggi, scrolling=True)


def _komponen_tempel():
    try:
        return components.declare_component("tempel_screenshot", path=PT.tulis_komponen_tempel())
    except Exception:  # noqa: BLE001
        return None


# ===========================================================================
# Masukan
# ===========================================================================
def _simpan_kamera() -> None:
    ss = st.session_state
    foto = ss.get(f"pt_cam_{ss.pt_kamver}")
    if foto is None:
        return
    ss.pt_foto.append({"nama": f"kamera_{time.strftime('%H%M%S')}_{len(ss.pt_foto) + 1}.jpg", "data": foto.getvalue(), "sumber": "kamera"})
    ss.pt_kamver += 1                      # kamera dikosongkan agar siap mengambil foto berikutnya


@st.dialog("Ambil foto daftar dokumen", **_KW_DIALOG)
def _dialog_kamera() -> None:
    ss = st.session_state
    foto = st.camera_input("Kamera", key=f"pt_cam_{ss.pt_kamver}", label_visibility="collapsed")
    if foto is not None:
        st.button("Simpan foto ini", key=f"pt_kamsimpan_{ss.pt_kamver}", type="primary", icon=":material/add_a_photo:",
                  on_click=_simpan_kamera)
    st.caption(f"{sum(1 for f in ss.pt_foto if f['sumber'] == 'kamera')} foto kamera tersimpan. Ambil foto, tekan Simpan foto ini, "
               "ulangi bila perlu, lalu tekan Selesai. Kamera hanya jalan di localhost atau https.")
    if st.button("Selesai", key="pt_kamselesai", icon=":material/check:"):
        st.rerun()


def _terima_tempel(nilai) -> None:
    ss = st.session_state
    if not isinstance(nilai, dict) or int(nilai.get("seq", 0)) <= ss.pt_tempel_seq:
        return
    ss.pt_tempel_seq = int(nilai["seq"])               # tiap tempel hanya diterapkan sekali
    try:
        data = base64.b64decode(nilai.get("data") or "")
    except ValueError:
        return
    if data and len(ss.pt_foto) < MAKS_FOTO:
        ext = EKSTENSI.get(str(nilai.get("mime", "")).lower(), "png")
        ss.pt_foto.append({"nama": f"tempel_{time.strftime('%H%M%S')}_{len(ss.pt_foto) + 1}.{ext}", "data": data, "sumber": "tempel"})


def _hapus_foto(i: int) -> None:
    if 0 <= i < len(st.session_state.pt_foto):
        st.session_state.pt_foto.pop(i)


def _kosongkan_masukan() -> None:
    ss = st.session_state
    ss.pt_foto = []
    ss.pt_upver += 1


def _berkas() -> list[PM.Berkas]:
    ss = st.session_state
    unggahan = ss.get(f"pt_up_{ss.pt_upver}") or []
    hasil = [PM.Berkas(PT.SLOT, f.name, f.getvalue(), "unggah") for f in unggahan]
    return hasil + [PM.Berkas(PT.SLOT, f["nama"], f["data"], f["sumber"]) for f in ss.pt_foto]


def _masukan() -> list[PM.Berkas]:
    ss = st.session_state
    st.markdown('<div class="pb-tabel-judul">Masukan daftar dokumen</div>'
                '<div class="pb-tabel-sub">Unggah foto atau PDF daftar dokumen, buka kamera, tempel screenshot layar (Ctrl+V), '
                'atau unggah Excel/CSV yang memuat kolom Jenis Dok dan Nama PU. Boleh campur beberapa sekaligus.</div>',
                unsafe_allow_html=True)
    kiri, kanan = st.columns([3, 2], gap="medium")
    with kiri:
        st.file_uploader("Unggah foto, PDF, atau Excel/CSV", type=PT.TIPE_MASUKAN, accept_multiple_files=True,
                         key=f"pt_up_{ss.pt_upver}")
    with kanan:
        komponen = _komponen_tempel()
        if komponen is not None:
            _terima_tempel(komponen(key="pt_tempel", default=None))
        else:
            st.info("Kotak tempel tidak bisa dimuat di server ini. Pakai unggah atau kamera.")
        if st.button("Buka kamera", key="pt_kam", icon=":material/photo_camera:", width="stretch",
                     disabled=len(ss.pt_foto) >= MAKS_FOTO):
            _dialog_kamera()
    if ss.pt_foto:
        st.caption(f"Foto dari kamera dan tempel ({len(ss.pt_foto)}):")
        kolom = st.columns(4)
        for i, f in enumerate(ss.pt_foto):
            with kolom[i % 4]:
                st.image(f["data"], width="stretch")
                st.button("Hapus", key=f"pt_hapus_{i}_{len(ss.pt_foto)}", on_click=_hapus_foto, args=(i,), width="stretch")
    return _berkas()


class _Gudang:
    """Lokasi dan jarak rute perusahaan: disimpan di database bila tersambung (berlaku untuk semua pengguna dan tidak ikut
    dihapus setelah 7 hari); kalau tidak, hanya selama sesi ini."""

    def __init__(self, db):
        self.db = db

    def _sesi(self, kunci: str) -> dict:
        return st.session_state.setdefault(kunci, {})

    def lokasi(self) -> dict:
        return dict(self._sesi("pt_lokasi_sesi")) if self.db is None else self.db.lokasi_semua()

    def jarak(self) -> dict:
        return dict(self._sesi("pt_jarak_sesi")) if self.db is None else self.db.jarak_semua()

    def simpan_lokasi(self, kunci: str, nama: str, lat: float, lng: float, alamat: str = "", sumber: str = "manual") -> None:
        if self.db is None:
            self._sesi("pt_lokasi_sesi")[kunci] = {"nama": nama, "lat": lat, "lng": lng, "alamat": alamat, "sumber": sumber}
            jarak = self._sesi("pt_jarak_sesi")
            for p in [p for p in jarak if kunci in p]:
                del jarak[p]
        else:
            self.db.lokasi_simpan(kunci, nama, lat, lng, alamat, sumber)

    def hapus_lokasi(self, kunci: str) -> None:
        if self.db is None:
            self._sesi("pt_lokasi_sesi").pop(kunci, None)
            jarak = self._sesi("pt_jarak_sesi")
            for p in [p for p in jarak if kunci in p]:
                del jarak[p]
        else:
            self.db.lokasi_hapus(kunci)

    def simpan_jarak(self, baris: list[tuple[str, str, float]]) -> None:
        if self.db is None:
            self._sesi("pt_jarak_sesi").update({(a, b): m for a, b, m in baris})
        else:
            self.db.jarak_simpan(baris, "google")


def _peta(gudang: _Gudang):
    """Peta jarak (disimpan di sesi sampai lokasi atau jarak berubah). None bila database tidak terjangkau."""
    ss = st.session_state
    if ss.get("pt_peta") is None:
        try:
            ss.pt_peta = JT.PetaJarak(gudang.lokasi(), gudang.jarak(), PT.kunci_nama)
        except Exception as e:  # noqa: BLE001
            st.warning(f"Data lokasi perusahaan tidak bisa dimuat ({type(e).__name__}); pembagian hanya memakai jumlah dokumen.")
            return None
    return ss.pt_peta


def _jumlah_tim() -> int:
    return int(st.session_state.get("pt_jml", st.session_state["pt_pref"]["jml"]))


def _pengaturan() -> tuple[tuple[int, ...], float]:
    """(jumlah anggota tiap tim; banyaknya isian = jumlah tim, toleransi selisih)."""
    pref = st.session_state["pt_pref"]
    anggota = tuple(int(st.session_state.get(f"pt_a{i}", pref[f"a{i}"])) for i in range(1, _jumlah_tim() + 1))
    return anggota, PRIORITAS.get(st.session_state.get("pt_prio", pref["prio"]), PRIORITAS[PRIORITAS_BAWAAN])


def _proses(agen, berkas: list[PM.Berkas], db) -> None:
    ss = st.session_state
    with st.status(f"SEMAR membaca {len(berkas)} berkas...", expanded=True) as stt:
        st.caption("Tunggu sampai selesai. Mengklik tombol lain saat proses berjalan akan menghentikannya.")
        catatan = st.container(height=160, border=False)
        try:
            df, peringatan = PT.baca_masukan(agen, berkas, progres=catatan.write)
        except PM.GalatPemeriksaan as e:
            stt.update(label="Gagal membaca.", state="error", expanded=True)
            st.error(str(e))
            return
        except Exception as e:  # noqa: BLE001
            stt.update(label="Gagal membaca.", state="error", expanded=True)
            st.error(f"Terjadi kesalahan yang tidak terduga: {type(e).__name__}: {e}")
            return
        stt.update(label="Selesai.", state="complete", expanded=False)
    anggota, toleransi = _pengaturan()
    ss.pt_peta = None
    peta = _peta(_Gudang(db))
    df = PT.bagi_otomatis(df, anggota, toleransi, peta)           # kriteria 1 jumlah (sesuai anggota), kriteria 2 kedekatan
    h = PT.hitung(df, anggota, peta)
    ss.pt_df, ss.pt_tersimpan, ss.pt_info = df, None, peringatan
    ss.pt_ver += 1
    ss.pt_pesan = f"{h.ringkas['Total']['perusahaan']} perusahaan dan {h.ringkas['Total']['Total']} dokumen terbaca."
    st.rerun()


# ===========================================================================
# Lokasi dan jarak perusahaan
# ===========================================================================
def _ringkas_jarak(peta, nama: list[str]) -> str:
    if peta is None or len(nama) < 2:
        return ""
    _, info = peta.matriks(nama)
    bagian = []
    if info.rute:
        bagian.append(f"{info.rute} pasangan dari rute Google Maps")
    if info.perkiraan:
        bagian.append(f"{info.perkiraan} pasangan perkiraan garis lurus x {str(JT.FAKTOR_RUTE).replace('.', ',')}")
    if info.tanpa_lokasi:
        bagian.append(f"{len(info.tanpa_lokasi)} perusahaan belum punya lokasi")
    return "Data kedekatan: " + (", ".join(bagian) if bagian else "belum ada lokasi perusahaan, jadi pembagian hanya memakai jumlah dokumen") + "."


def _panel_lokasi(gudang: _Gudang, nama: list[str], kunci_google: str) -> None:
    ss = st.session_state
    for pesan in ss.pop("pt_lokpesan", []):
        (st.success if pesan[0] == "ok" else st.warning)(pesan[1])
    if gudang.db is None:
        st.warning("Database belum tersambung: lokasi hanya tersimpan selama sesi ini.")
    st.caption("Isi lokasi tiap perusahaan sebagai koordinat (mis. -6.9531, 110.2194) atau tempel tautan Google Maps. Di Google Maps: "
               "klik kanan titik perusahaan lalu salin koordinatnya, atau pilih Bagikan lalu salin tautannya. Lokasi tersimpan untuk "
               "semua pengguna, jadi cukup diisi sekali per perusahaan.")
    nama = list(dict.fromkeys(nama))
    try:
        lokasi = gudang.lokasi()
    except Exception as e:  # noqa: BLE001
        st.error(f"Lokasi tidak bisa dimuat ({type(e).__name__}: {str(e)[:150]}).")
        return
    sumber = {"manual": "Manual", "google-cari": "Pencarian Google"}
    tabel = pd.DataFrame([{
        "Perusahaan": n,
        KOL_LOKASI: (f"{lokasi[PT.kunci_nama(n)]['lat']:.6f}, {lokasi[PT.kunci_nama(n)]['lng']:.6f}" if PT.kunci_nama(n) in lokasi else ""),
        "Sumber": sumber.get(lokasi.get(PT.kunci_nama(n), {}).get("sumber", ""), "") if PT.kunci_nama(n) in lokasi else "belum ada",
        "Alamat Google": lokasi.get(PT.kunci_nama(n), {}).get("alamat", ""),
    } for n in nama])
    edit = st.data_editor(tabel, key=f"pt_lok_{ss.pt_lokver}", hide_index=True, width="stretch", num_rows="fixed",
                          disabled=["Perusahaan", "Sumber", "Alamat Google"],
                          column_config={KOL_LOKASI: st.column_config.TextColumn(KOL_LOKASI, width="large")})

    def selesai(pesan: list[tuple[str, str]]) -> None:
        ss.pt_peta, ss.pt_lokpesan = None, pesan
        ss.pt_lokver += 1
        st.rerun(scope="fragment")

    k1, k2, k3 = st.columns(3)
    if k1.button("Simpan lokasi", key="pt_lok_simpan", type="primary", icon=":material/save:", width="stretch"):
        pesan, tersimpan, gagal = [], 0, []
        for i in range(len(nama)):
            baru, lama = str(edit.iloc[i][KOL_LOKASI] or "").strip(), str(tabel.iloc[i][KOL_LOKASI] or "").strip()
            if baru == lama:
                continue
            kunci = PT.kunci_nama(nama[i])
            try:
                if not baru:
                    gudang.hapus_lokasi(kunci)
                    tersimpan += 1
                    continue
                xy = JT.koordinat_dari_masukan(baru)
                if xy is None:
                    gagal.append(f"{nama[i]}: koordinat tidak terbaca")
                elif not JT.wajar_indonesia(*xy):
                    gagal.append(f"{nama[i]}: koordinat di luar Indonesia (lintang dan bujur tertukar?)")
                else:
                    gudang.simpan_lokasi(kunci, nama[i], xy[0], xy[1], "", "manual")
                    tersimpan += 1
            except Exception as e:  # noqa: BLE001
                gagal.append(f"{nama[i]}: gagal disimpan ({type(e).__name__})")
        if tersimpan:
            pesan.append(("ok", f"{tersimpan} lokasi disimpan."))
        if gagal:
            pesan.append(("peringatan", "Tidak disimpan: " + "; ".join(gagal) + "."))
        selesai(pesan or [("peringatan", "Tidak ada perubahan untuk disimpan.")])

    belum = [n for n in nama if PT.kunci_nama(n) not in lokasi]
    if not kunci_google:
        st.caption("Tanpa kunci Google Maps, jarak dihitung dari koordinat sebagai perkiraan (garis lurus x "
                   f"{str(JT.FAKTOR_RUTE).replace('.', ',')}). Untuk mencari lokasi dan jarak rute langsung dari Google Maps, isi "
                   "GOOGLE_MAPS_API_KEY pada Secrets (aktifkan Places API (New) dan Routes API).")
        return
    if k2.button(f"Cari lokasi di Google Maps ({len(belum)})", key="pt_lok_cari", icon=":material/search:", width="stretch",
                 disabled=not belum, help="Mencari perusahaan yang belum punya lokasi dengan kata kunci nama + Kawasan Industri Kendal. "
                                          "Periksa kolom Alamat Google sesudahnya."):
        pesan, ketemu, tidak = [], [], []
        bar = st.progress(0.0, text="Mencari lokasi...")
        try:
            for i, n in enumerate(belum, 1):
                bar.progress(i / len(belum), text=f"Mencari {n}...")
                hasil = JT.cari_lokasi(kunci_google, n)
                if hasil is None or not JT.wajar_indonesia(hasil["lat"], hasil["lng"]):
                    tidak.append(n)
                    continue
                gudang.simpan_lokasi(PT.kunci_nama(n), n, hasil["lat"], hasil["lng"], hasil["alamat"], "google-cari")
                ketemu.append(n)
        except JT.GalatJarak as e:
            pesan.append(("peringatan", str(e)))
        except Exception as e:  # noqa: BLE001
            pesan.append(("peringatan", f"Pencarian berhenti ({type(e).__name__}: {str(e)[:150]})."))
        bar.empty()
        if ketemu:
            pesan.append(("ok", f"{len(ketemu)} lokasi ditemukan. Periksa kolom Alamat Google, lalu koreksi bila perlu."))
        if tidak:
            pesan.append(("peringatan", "Tidak ditemukan: " + ", ".join(tidak) + ". Isi manual."))
        selesai(pesan)

    ada = [n for n in nama if PT.kunci_nama(n) in lokasi]
    kunci_ada = list(dict.fromkeys(PT.kunci_nama(n) for n in ada))
    jarak = {}
    try:
        jarak = gudang.jarak()
    except Exception:  # noqa: BLE001
        pass
    kurang: set[int] = set()
    for i, a in enumerate(kunci_ada):
        for j in range(i + 1, len(kunci_ada)):
            if (a, kunci_ada[j]) not in jarak and (kunci_ada[j], a) not in jarak:
                kurang.update((i, j))
    elemen = len(kurang) * len(kunci_ada)
    if k3.button(f"Ambil jarak rute Google Maps ({elemen} elemen)", key="pt_lok_rute", icon=":material/route:", width="stretch",
                 disabled=not kurang, help="Menghitung jarak rute mobil antar perusahaan yang jaraknya belum tersimpan. Hasilnya disimpan "
                                           "sehingga tidak dihitung ulang (Google Maps menagih per elemen rute)."):
        titik = [(lokasi[k]["lat"], lokasi[k]["lng"]) for k in kunci_ada]
        try:
            with st.spinner("Mengambil jarak rute dari Google Maps..."):
                hasil = JT.jarak_rute(kunci_google, titik, sorted(kurang))
            gudang.simpan_jarak([(kunci_ada[i], kunci_ada[j], m) for (i, j), m in hasil.items()])
            selesai([("ok", f"{len(hasil)} jarak rute disimpan.")])
        except JT.GalatJarak as e:
            selesai([("peringatan", str(e))])
        except Exception as e:  # noqa: BLE001
            selesai([("peringatan", f"Gagal mengambil jarak ({type(e).__name__}: {str(e)[:150]}).")])


# ===========================================================================
# Sheet 1 (pilih tim) dan sheet 2 (hasil), saling terhubung
# ===========================================================================
def _untuk_editor(df: pd.DataFrame, tim: tuple[str, ...]) -> pd.DataFrame:
    d = df[[PT.NAMA, *PT.JENIS, "Tim"]].copy()
    d["Tim"] = d["Tim"].where(d["Tim"].isin(tim), None)          # sel kosong, bukan teks kosong
    return d


def _bagi_ulang() -> None:
    """Pembagian otomatis ulang dari data sheet 1 terakhir, dengan jumlah anggota dan prioritas yang sedang dipilih."""
    ss = st.session_state
    sumber = ss.pt_tersimpan if ss.pt_tersimpan is not None else ss.pt_df
    d = PT.bersihkan(sumber)[[PT.NAMA, *PT.JENIS, "Tim"]]
    anggota, toleransi = _pengaturan()
    ss.pt_df, ss.pt_tersimpan = PT.bagi_otomatis(d, anggota, toleransi, ss.get("pt_peta")), None
    ss.pt_ver += 1


def _ganti_jumlah_tim() -> None:
    """Jumlah tim diubah: sheet yang sudah ada langsung dibagi ulang."""
    if st.session_state.pt_df is not None:
        _bagi_ulang()


def _pilih_jumlah_tim() -> None:
    pref = st.session_state.pt_pref
    pref["jml"] = st.radio("Jumlah tim", list(range(1, PT.MAKS_TIM + 1)), index=pref["jml"] - 1, horizontal=True, key="pt_jml",
                           format_func=lambda x: f"{x} Tim", on_change=_ganti_jumlah_tim,
                           help="Bila sheet sudah ada, mengubah jumlah tim langsung membagi ulang otomatis "
                                "(pilihan tim yang sudah Anda ubah diganti).")


@st.fragment
def _lembar(db, kunci_google: str) -> None:
    """Hanya bagian ini yang dijalankan ulang saat tim dipilih, jadi hasilnya berubah seketika."""
    ss = st.session_state
    kunci = f"pt_edit_{ss.pt_ver}"
    if kunci not in ss and ss.pt_tersimpan is not None:               # kembali dari sub halaman lain: pulihkan suntingan
        ss.pt_df = ss.pt_tersimpan
    gudang = _Gudang(db)
    peta = _peta(gudang)

    # --- pengaturan pembagian
    pref = ss.pt_pref
    tim = PT.nama_tim(_jumlah_tim())
    *ca, c3, c4 = st.columns([1] * len(tim) + [3, 2], vertical_alignment="bottom")
    isian = [kol.number_input(f"Anggota {t}", min_value=1, max_value=20, value=int(pref[f"a{i}"]), step=1, key=f"pt_a{i}")
             for i, (kol, t) in enumerate(zip(ca, tim), 1)]
    prio = c3.select_slider("Prioritas pembagian", options=list(PRIORITAS), value=pref["prio"] if pref["prio"] in PRIORITAS else PRIORITAS_BAWAAN,
                            key="pt_prio", help="Jumlah dokumen dibagi sesuai proporsi anggota. Bila selisih kecil masih diterima, pembagian "
                                                "memilih perusahaan yang saling berdekatan. Makin ke kanan makin utamakan kedekatan.")
    c4.button("Bagi otomatis ulang", key="pt_ulang", icon=":material/balance:", width="stretch", on_click=_bagi_ulang,
              help="Mengganti semua pilihan tim dengan pembagian otomatis (jumlah sesuai anggota, lalu kedekatan lokasi).")
    anggota = tuple(int(v) for v in isian)
    pref.update({f"a{i}": v for i, v in enumerate(anggota, 1)}, prio=prio)

    nama_semua = [str(x) for x in ss.pt_df[PT.NAMA]]
    ket = _ringkas_jarak(peta, nama_semua)
    if ket:
        st.caption(ket)
    with st.expander("Lokasi dan jarak perusahaan (Kawasan Industri Kendal)", icon=":material/map:"):
        _panel_lokasi(gudang, nama_semua, kunci_google)

    kiri, kanan = st.columns([11, 9], gap="medium")
    with kiri:
        st.markdown("**Sheet 1 · Data dan pilihan tim**")
        pilihan = "Tim 1 atau Tim 2" if len(tim) == 2 else "Tim 1" if len(tim) == 1 else f"Tim 1 sampai {tim[-1]}"
        st.caption(f"Pilih {pilihan} pada kolom Tim. Angka dan nama bisa dikoreksi; baris bisa ditambah atau dihapus.")
        edit = st.data_editor(
            _untuk_editor(ss.pt_df, tim), key=kunci, num_rows="dynamic", hide_index=True, width="stretch",
            height=min(700, 80 + 35 * (len(ss.pt_df) + 1)),
            column_config={
                PT.NAMA: st.column_config.TextColumn(PT.NAMA, required=True, width=210),
                **{j: st.column_config.NumberColumn(j, min_value=0, step=1, format="%d", width=64) for j in PT.JENIS},
                "Tim": st.column_config.SelectboxColumn("Tim", options=list(tim), required=False, width=88),
            })
        ss.pt_tersimpan = PT.bersihkan(edit)[[PT.NAMA, *PT.JENIS, "Tim"]]
    h = PT.hitung(edit, anggota, peta)
    tanggal = PT.tanggal_wib()
    png = PT.gambar_png(h, tanggal) if h.ringkas["Total"]["perusahaan"] else None
    with kanan:
        st.markdown("**Sheet 2 · Hasil pembagian tim**")
        st.caption("Berubah otomatis saat kolom Tim atau jumlah anggota diubah. Cetak mencetak sheet ini saja.")
        n = h.ringkas["Total"]["perusahaan"]
        _iframe(PT.html_hasil(h, tanggal, png, PT.teks_ringkas(h, tanggal)), max(560, min(1150, 380 + 31 * (n + 4) + 110 * max(0, len(tim) - 2))))
        if png:
            st.download_button("Unduh foto hasil (PNG)", png, file_name="pembagian-tim.png", mime="image/png", key="pt_unduh",
                               icon=":material/download:", width="stretch",
                               help="Cadangan bila tombol WhatsApp atau Cetak tidak jalan di peramban ini.")


# ===========================================================================
# Halaman
# ===========================================================================
def tampil(agen, db=None, kunci_google: str = "") -> None:
    _init()
    ss = st.session_state
    _pilih_jumlah_tim()
    berkas = _masukan()
    ada = ss.pt_df is not None
    if st.button(f"Buat sheet pembagian tim ({len(berkas)} berkas)" if berkas else "Buat sheet pembagian tim",
                 key="pt_proses", type="primary", icon=":material/auto_awesome:", width="stretch", disabled=not berkas):
        _proses(agen, berkas, db)
    if berkas and ada:
        st.caption("Sheet yang sudah ada akan diganti, termasuk pilihan tim yang sudah Anda ubah.")
    if berkas:
        st.button("Kosongkan masukan", key="pt_kosong", icon=":material/delete_sweep:", on_click=_kosongkan_masukan)
    if not ada:
        st.caption("Isi masukan lalu tekan tombol di atas. SEMAR membaca daftar dokumen, menghitung dokumen per perusahaan, "
                   f"dan membaginya ke {_jumlah_tim()} tim: jumlah dokumen sesuai proporsi anggota, lalu perusahaan yang berdekatan dalam satu tim. "
                   "Pembagian itu bisa Anda ubah.")
        return
    if ss.pt_pesan:
        st.success(ss.pt_pesan)
    if ss.pt_info:
        with st.expander(f"Catatan pembacaan ({len(ss.pt_info)})", icon=":material/info:"):
            for c in ss.pt_info:
                st.write("- " + c)
    st.caption("Data sheet hanya ada selama sesi ini dan hilang bila halaman dimuat ulang. Unduh foto hasil bila perlu diarsipkan.")
    _lembar(db, kunci_google)
