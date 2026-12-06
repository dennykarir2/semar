"""
Tampilan sub halaman "Pembagian Tim" (di dalam Pemeriksaan Barang).

  Masukan : unggah foto/PDF/Excel/CSV, kamera, atau tempel screenshot (Ctrl+V)
  Sheet 1 : perusahaan x BC25, BC27, BC41, BC261, BC262 + kolom Tim (dropdown Tim 1 / Tim 2), bisa disunting
  Sheet 2 : hasil pembagian per tim, berubah langsung saat kolom Tim dipilih; ada Cetak dan kirim foto ke WhatsApp

Logikanya ada di pembagian_tim.py. Dipanggil dari app_web.py: HT.tampil(agen).
"""

from __future__ import annotations

import base64
import inspect
import time

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import pembagian_tim as PT
import pemeriksaan as PM

_KW_DIALOG = {"on_dismiss": "rerun"} if "on_dismiss" in inspect.signature(st.dialog).parameters else {}
MAKS_FOTO = 12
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


def _proses(agen, berkas: list[PM.Berkas]) -> None:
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
    h = PT.hitung(df)
    ss.pt_df, ss.pt_tersimpan, ss.pt_info = df, None, peringatan
    ss.pt_ver += 1
    ss.pt_pesan = f"{h.ringkas['Total']['perusahaan']} perusahaan dan {h.ringkas['Total']['Total']} dokumen terbaca."
    st.rerun()


# ===========================================================================
# Sheet 1 (pilih tim) dan sheet 2 (hasil), saling terhubung
# ===========================================================================
def _untuk_editor(df: pd.DataFrame) -> pd.DataFrame:
    d = df[[PT.NAMA, *PT.JENIS, "Tim"]].copy()
    d["Tim"] = d["Tim"].where(d["Tim"].isin(PT.TIM), None)          # sel kosong, bukan teks kosong
    return d


def _bagi_ulang(edit: pd.DataFrame) -> None:
    ss = st.session_state
    d = PT.bersihkan(edit)[[PT.NAMA, *PT.JENIS, "Tim"]]
    ss.pt_df, ss.pt_tersimpan = PT.bagi_otomatis(d), None
    ss.pt_ver += 1


@st.fragment
def _lembar() -> None:
    """Hanya bagian ini yang dijalankan ulang saat tim dipilih, jadi hasilnya berubah seketika."""
    ss = st.session_state
    kunci = f"pt_edit_{ss.pt_ver}"
    if kunci not in ss and ss.pt_tersimpan is not None:               # kembali dari sub halaman lain: pulihkan suntingan
        ss.pt_df = ss.pt_tersimpan
    kiri, kanan = st.columns([11, 9], gap="medium")
    with kiri:
        st.markdown("**Sheet 1 · Data dan pilihan tim**")
        st.caption("Pilih Tim 1 atau Tim 2 pada kolom Tim. Angka dan nama bisa dikoreksi; baris bisa ditambah atau dihapus.")
        edit = st.data_editor(
            _untuk_editor(ss.pt_df), key=kunci, num_rows="dynamic", hide_index=True, width="stretch",
            height=min(700, 80 + 35 * (len(ss.pt_df) + 1)),
            column_config={
                PT.NAMA: st.column_config.TextColumn(PT.NAMA, required=True, width=210),
                **{j: st.column_config.NumberColumn(j, min_value=0, step=1, format="%d", width=64) for j in PT.JENIS},
                "Tim": st.column_config.SelectboxColumn("Tim", options=list(PT.TIM), required=False, width=88),
            })
        ss.pt_tersimpan = PT.bersihkan(edit)[[PT.NAMA, *PT.JENIS, "Tim"]]
        st.button("Bagi otomatis ulang (seimbang)", key="pt_ulang", icon=":material/balance:",
                  on_click=_bagi_ulang, args=(edit,), help="Mengganti semua pilihan tim dengan pembagian yang jumlah dokumennya seimbang.")
    h = PT.hitung(edit)
    tanggal = PT.tanggal_wib()
    png = PT.gambar_png(h, tanggal) if h.ringkas["Total"]["perusahaan"] else None
    with kanan:
        st.markdown("**Sheet 2 · Hasil pembagian tim**")
        st.caption("Berubah otomatis saat kolom Tim dipilih. Cetak mencetak sheet ini saja.")
        n = h.ringkas["Total"]["perusahaan"]
        _iframe(PT.html_hasil(h, tanggal, png, PT.teks_ringkas(h, tanggal)), max(520, min(1150, 330 + 31 * (n + 4))))
        if png:
            st.download_button("Unduh foto hasil (PNG)", png, file_name="pembagian-tim.png", mime="image/png", key="pt_unduh",
                               icon=":material/download:", width="stretch",
                               help="Cadangan bila tombol WhatsApp atau Cetak tidak jalan di peramban ini.")


# ===========================================================================
# Halaman
# ===========================================================================
def tampil(agen) -> None:
    _init()
    ss = st.session_state
    berkas = _masukan()
    ada = ss.pt_df is not None
    if st.button(f"Buat sheet pembagian tim ({len(berkas)} berkas)" if berkas else "Buat sheet pembagian tim",
                 key="pt_proses", type="primary", icon=":material/auto_awesome:", width="stretch", disabled=not berkas):
        _proses(agen, berkas)
    if berkas and ada:
        st.caption("Sheet yang sudah ada akan diganti, termasuk pilihan tim yang sudah Anda ubah.")
    if berkas:
        st.button("Kosongkan masukan", key="pt_kosong", icon=":material/delete_sweep:", on_click=_kosongkan_masukan)
    if not ada:
        st.caption("Isi masukan lalu tekan tombol di atas. SEMAR membaca daftar dokumen, menghitung dokumen per perusahaan, "
                   "dan membagi dua tim secara seimbang; pembagian itu bisa Anda ubah.")
        return
    if ss.pt_pesan:
        st.success(ss.pt_pesan)
    if ss.pt_info:
        with st.expander(f"Catatan pembacaan ({len(ss.pt_info)})", icon=":material/info:"):
            for c in ss.pt_info:
                st.write("- " + c)
    st.caption("Data sheet hanya ada selama sesi ini dan hilang bila halaman dimuat ulang. Unduh foto hasil bila perlu diarsipkan.")
    _lembar()
