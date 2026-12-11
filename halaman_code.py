"""
Tampilan halaman SEMAR CODE (klasifikasi HS Code).

Masukan : foto barang, foto label/spesifikasi (unggah atau kamera), dan keterangan tambahan (bahan, material, kegunaan, dst.).
Hasil   : 1. Identifikasi barang  2. Analisis klasifikasi  3. Kesimpulan klasifikasi  4. Tarif dan regulasi
Dasar   : KUMHS, BTKI, Catatan dan Penjelasan (explanatory notes), yurisprudensi, preseden internal BC (referensi_hs.xlsx).

Logikanya ada di kode_hs.py. Dipanggil dari app_web.py: HC.tampil(agen, db, nip, admin).
"""

from __future__ import annotations

import html as H
import inspect
import json
import time

import pandas as pd
import streamlit as st

import kode_hs as K
import pemeriksaan as PM

_KW_DIALOG = {"on_dismiss": "rerun"} if "on_dismiss" in inspect.signature(st.dialog).parameters else {}
MAKS_FOTO = 8
SLOT_JUDUL = {K.SLOT_BARANG: "Foto barang", K.SLOT_LABEL: "Foto label / spesifikasi"}
WARNA_KEYAKINAN = {"tinggi": ("#0E7A43", "#E6F6EE"), "sedang": ("#B26A00", "#FFF3DC"), "rendah": ("#B3261E", "#FDECEA")}


@st.cache_resource
def _referensi() -> K.ReferensiHS:
    return K.ReferensiHS(K.EXCEL_HS)


def _init() -> None:
    ss = st.session_state
    ss.setdefault("hc_foto", [])            # foto kamera: [{"slot", "nama", "data"}]
    ss.setdefault("hc_upver", 0)
    ss.setdefault("hc_kamver", 0)
    ss.setdefault("hc_hasil", None)         # hasil klasifikasi yang sedang ditampilkan
    ss.setdefault("hc_id", None)            # id riwayat di database (bila tersimpan)


# ===========================================================================
# Masukan
# ===========================================================================
def _simpan_kamera(slot: str) -> None:
    ss = st.session_state
    foto = ss.get(f"hc_cam_{slot}_{ss.hc_kamver}")
    if foto is None:
        return
    ss.hc_foto.append({"slot": slot, "nama": f"{slot}_kamera_{time.strftime('%H%M%S')}_{len(ss.hc_foto) + 1}.jpg", "data": foto.getvalue()})
    ss.hc_kamver += 1


@st.dialog("Ambil foto", **_KW_DIALOG)
def _dialog_kamera(slot: str) -> None:
    ss = st.session_state
    st.caption(f"{SLOT_JUDUL[slot]}. Ambil foto, tekan Simpan foto ini, ulangi bila perlu, lalu tekan Selesai.")
    foto = st.camera_input("Kamera", key=f"hc_cam_{slot}_{ss.hc_kamver}", label_visibility="collapsed")
    if foto is not None:
        st.button("Simpan foto ini", key=f"hc_kamsimpan_{slot}_{ss.hc_kamver}", type="primary", icon=":material/add_a_photo:",
                  on_click=_simpan_kamera, args=(slot,))
    st.caption(f"{sum(1 for f in ss.hc_foto if f['slot'] == slot)} foto kamera tersimpan. Kamera hanya jalan di localhost atau https.")
    if st.button("Selesai", key=f"hc_kamselesai_{slot}", icon=":material/check:"):
        st.rerun()


def _hapus_foto(i: int) -> None:
    if 0 <= i < len(st.session_state.hc_foto):
        st.session_state.hc_foto.pop(i)


def _kosongkan() -> None:
    ss = st.session_state
    ss.hc_foto = []
    ss.hc_upver += 1
    ss.pop("hc_ket", None)


def _berkas() -> list[PM.Berkas]:
    ss = st.session_state
    hasil: list[PM.Berkas] = []
    for slot in (K.SLOT_BARANG, K.SLOT_LABEL):
        for f in ss.get(f"hc_up_{slot}_{ss.hc_upver}") or []:
            hasil.append(PM.Berkas(slot, f.name, f.getvalue(), "unggah"))
    hasil += [PM.Berkas(f["slot"], f["nama"], f["data"], "kamera") for f in ss.hc_foto]
    return hasil


def _masukan() -> tuple[list[PM.Berkas], str]:
    ss = st.session_state
    st.markdown('<div class="pb-tabel-judul">Masukan barang</div>'
                '<div class="pb-tabel-sub">Foto barang dan foto label atau lembar spesifikasi (unggah atau kamera), lalu tulis keterangan tambahan. '
                'Makin lengkap datanya, makin kuat dan makin pasti hasilnya.</div>', unsafe_allow_html=True)
    kiri, kanan = st.columns(2, gap="medium")
    for kol, slot in ((kiri, K.SLOT_BARANG), (kanan, K.SLOT_LABEL)):
        with kol:
            st.file_uploader(SLOT_JUDUL[slot], type=K.TIPE_MASUKAN, accept_multiple_files=True, key=f"hc_up_{slot}_{ss.hc_upver}")
            if st.button("Buka kamera", key=f"hc_kam_{slot}", icon=":material/photo_camera:", width="stretch",
                         disabled=len(ss.hc_foto) >= MAKS_FOTO):
                _dialog_kamera(slot)
    if ss.hc_foto:
        st.caption(f"Foto dari kamera ({len(ss.hc_foto)}):")
        kolom = st.columns(4)
        for i, f in enumerate(ss.hc_foto):
            with kolom[i % 4]:
                st.image(f["data"], caption=SLOT_JUDUL[f["slot"]], width="stretch")
                st.button("Hapus", key=f"hc_hapus_{i}_{len(ss.hc_foto)}", on_click=_hapus_foto, args=(i,), width="stretch")
    ket = st.text_area("Keterangan tambahan", key="hc_ket", height=130,
                       placeholder="Mis.: bahan/material (katun 100%, baja tahan karat 304), cara pembuatan (dirajut, dicor, dilaminasi), kegunaan "
                                   "(untuk pakaian sehari-hari, komponen mesin jahit), ukuran/dimensi, daya/tegangan, kondisi (baru/bekas), "
                                   "merek/model, dijual eceran atau curah, dst.",
                       help="Keterangan ini dianggap benar oleh SEMAR. Bila bertentangan dengan label atau foto, SEMAR akan menyebutkannya.")
    return _berkas(), ket


def _status_referensi(ref: K.ReferensiHS) -> None:
    ref.muat()
    r = ref.ringkasan()
    with st.expander("Basis referensi HS (KUMHS, BTKI, Catatan, Penjelasan, yurisprudensi, preseden)", icon=":material/menu_book:"):
        if not r["ada"]:
            st.warning(f"{r['galat']}. Tambahkan berkas referensi_hs.xlsx di folder SEMAR (templatnya ada di paket aplikasi).")
        if r["galat"] and r["ada"]:
            st.warning(r["galat"])
        st.dataframe(pd.DataFrame([
            {"Sumber": "KUMHS (ketentuan 1 sampai 6)", "Isi": "tertanam di program", "Status": "ada"},
            {"Sumber": "BTKI", "Isi": f"{r['btki']} baris ({r['btki_daun']} pos tarif akhir)", "Status": "ada" if r["btki"] else "BELUM DIISI"},
            {"Sumber": "Catatan Seksi dan Bab", "Isi": f"{r['catatan']} baris", "Status": "ada" if r["catatan"] else "belum diisi"},
            {"Sumber": "Penjelasan HS (explanatory notes)", "Isi": f"{r['penjelasan']} baris", "Status": "ada" if r["penjelasan"] else "belum diisi"},
            {"Sumber": "Yurisprudensi", "Isi": f"{r['yurisprudensi']} baris", "Status": "ada" if r["yurisprudensi"] else "belum diisi"},
            {"Sumber": "Preseden internal BC", "Isi": f"{r['preseden']} baris", "Status": "ada" if r["preseden"] else "belum diisi"},
            {"Sumber": "Larangan dan pembatasan (Lartas)", "Isi": f"{r['lartas']} baris", "Status": "ada" if r["lartas"] else "belum diisi"},
        ]), hide_index=True, width="stretch")
        st.caption("SEMAR CODE hanya menyimpulkan kode yang ada di BTKI dan hanya menampilkan tarif dan larangan/pembatasan dari data ini. "
                   "Semakin lengkap sumbernya, semakin kuat dan komprehensif analisisnya. "
                   + (f"Berkas diubah: {r['diubah']}." if r["diubah"] else ""))
        if st.button("Muat ulang referensi", key="hc_muat_ulang", icon=":material/refresh:"):
            ref.muat(paksa=True)
            st.rerun()
    if not ref.btki_ada:
        st.error("BTKI belum dimuat. Tanpa BTKI, SEMAR CODE hanya memberi INDIKASI yang TIDAK terverifikasi dan tidak menampilkan tarif. "
                 "Isi sheet BTKI pada referensi_hs.xlsx.")


# ===========================================================================
# Hasil
# ===========================================================================
def _t(x) -> str:
    return "" if x in (None, "", [], {}) else (", ".join(_t(i) for i in x) if isinstance(x, list) else str(x))


def _tabel(baris: list[tuple[str, str]]) -> None:
    baris = [(a, b) for a, b in baris if b]
    if baris:
        st.dataframe(pd.DataFrame(baris, columns=["Atribut", "Keterangan"]), hide_index=True, width="stretch")


def _bagian_identifikasi(ident: dict) -> None:
    komposisi = ", ".join(f"{b.get('bahan', '')}" + (f" {b['persen']}%" if b.get("persen") not in (None, "") else "")
                          for b in (ident.get("material_komposisi") or []) if isinstance(b, dict) and b.get("bahan"))
    sumber = ident.get("sumber_informasi") if isinstance(ident.get("sumber_informasi"), dict) else {}
    pakai = [n for k, n in (("foto_barang", "foto barang"), ("label_spesifikasi", "label/spesifikasi"), ("keterangan_pengguna", "keterangan pengguna"))
             if sumber.get(k)]
    _tabel([("Nama barang", _t(ident.get("nama_barang"))), ("Nama (Inggris)", _t(ident.get("nama_inggris"))),
            ("Jenis barang", _t(ident.get("jenis_barang"))), ("Material / komposisi", komposisi),
            ("Bentuk dan dimensi", _t(ident.get("bentuk_dimensi"))), ("Fungsi dan kegunaan", _t(ident.get("fungsi_kegunaan"))),
            ("Cara kerja / proses pembuatan", _t(ident.get("cara_kerja_proses"))), ("Kondisi", _t(ident.get("kondisi"))),
            ("Merek / model / tipe", _t(ident.get("merek_model_tipe"))), ("Kemasan / penyajian", _t(ident.get("kemasan_penyajian"))),
            ("Tulisan penting pada label", "; ".join(_t(x) for x in (ident.get("teks_label_penting") or []))),
            ("Sumber informasi", ", ".join(pakai))])
    for c in ident.get("catatan_identifikasi") or []:
        if _t(c):
            st.warning(_t(c), icon=":material/warning:")
    belum = [_t(x) for x in (ident.get("informasi_belum_diketahui") or []) if _t(x)]
    if belum:
        st.info("Informasi yang belum diketahui dan dapat mempengaruhi klasifikasi (lengkapi di Keterangan tambahan lalu proses ulang):\n\n"
                + "\n".join(f"- {b}" for b in belum), icon=":material/help:")


def _alternatif(daftar, kunci_kode: str, kunci_alasan: str) -> None:
    for a in daftar or []:
        if isinstance(a, dict) and (_t(a.get(kunci_kode)) or _t(a.get(kunci_alasan))):
            ruj = f" {' '.join('[' + str(r) + ']' for r in a.get('rujukan') or [])}" if a.get("rujukan") else ""
            st.markdown(f"- **{_t(a.get(kunci_kode))}** ditolak: {_t(a.get(kunci_alasan))}{ruj}")


def _bagian_analisis(an: dict) -> None:
    langkah = (("seksi_bab", "Langkah 1 · Seksi dan Bab (Catatan)", None),
               ("pos", "Langkah 2 · Pos (4 digit)", ("pos_terpilih", "pos_alternatif", "pos")),
               ("subpos", "Langkah 3 · Subpos (6 digit)", ("subpos_terpilih", "subpos_alternatif", "subpos")),
               ("pos_tarif", "Langkah 4 · Pos tarif BTKI (8 digit)", ("kode", "alternatif", "kode")))
    for kunci, judul, alt in langkah:
        d = an.get(kunci) if isinstance(an.get(kunci), dict) else None
        if not d:
            continue
        st.markdown(f"**{judul}**")
        if kunci == "seksi_bab":
            st.markdown(f"Seksi **{_t(d.get('seksi'))}**, Bab **{_t(d.get('bab'))}**. {_t(d.get('alasan'))}")
        else:
            terpilih = _t(d.get(alt[0]))
            st.markdown((f"Dipilih: **{terpilih}**. " if terpilih else "") + _t(d.get("alasan")))
            if d.get("gir"):
                st.caption("Ketentuan KUMHS dipakai: " + ", ".join(str(g) for g in d["gir"]))
            if d.get(alt[1]):
                _alternatif(d.get(alt[1]), alt[2], "ditolak_karena")
        if d.get("rujukan"):
            st.caption("Rujukan: " + " ".join(f"[{r}]" for r in d["rujukan"]))
    if an.get("penjelasan_hs"):
        st.markdown("**Penjelasan HS (explanatory notes)**")
        for p in an["penjelasan_hs"]:
            if isinstance(p, dict):
                st.markdown(f"- [{_t(p.get('rujukan'))}] {_t(p.get('poin'))}")
    if an.get("preseden_dan_putusan"):
        st.markdown("**Preseden dan putusan**")
        for p in an["preseden_dan_putusan"]:
            if isinstance(p, dict):
                st.markdown(f"- [{_t(p.get('rujukan'))}] kemiripan {_t(p.get('kemiripan'))}, **{_t(p.get('pengaruh'))}**. {_t(p.get('catatan'))}")


def _kartu_kesimpulan(h: dict) -> None:
    warna, latar = WARNA_KEYAKINAN[h["keyakinan"]]
    if h["dapat_disimpulkan"]:
        kode = H.escape(h["kode_hs"])
        lencana = ('<span style="background:#0E7A43;color:#fff;border-radius:999px;padding:2px 10px;font-size:.75rem;font-weight:700">Terverifikasi di BTKI</span>'
                   if h["terverifikasi_btki"] else
                   '<span style="background:#B3261E;color:#fff;border-radius:999px;padding:2px 10px;font-size:.75rem;font-weight:700">'
                   'TIDAK TERVERIFIKASI (indikasi saja)</span>')
        uraian = H.escape(h["uraian_btki"]) if h["uraian_btki"] else ""
        st.markdown(f"""<div style="border:2px solid {warna};background:{latar};border-radius:16px;padding:14px 18px;margin:.25rem 0 .6rem">
<div style="font-size:.78rem;color:#5C6785;font-weight:700;letter-spacing:.06em">HS CODE / POS TARIF BTKI</div>
<div style="font-family:'Playfair Display',Georgia,serif;font-size:2.1rem;font-weight:800;color:#0A1F44;line-height:1.15">{kode}</div>
<div style="font-size:.88rem;color:#1B2440;margin:4px 0 8px">{uraian}</div>
{lencana} <span style="background:{warna};color:#fff;border-radius:999px;padding:2px 10px;font-size:.75rem;font-weight:700">
Keyakinan {H.escape(h['keyakinan'])}</span></div>""", unsafe_allow_html=True)
    else:
        st.markdown(f"""<div style="border:2px solid #B3261E;background:#FDECEA;border-radius:16px;padding:14px 18px;margin:.25rem 0 .6rem">
<div style="font-size:1.25rem;font-weight:800;color:#B3261E">Belum dapat disimpulkan</div>
<div style="font-size:.9rem;color:#1B2440">SEMAR tidak memberi kode karena dasarnya belum cukup atau kode usulan tidak sah di BTKI.
Lengkapi informasi di bawah, lalu proses ulang.</div></div>""", unsafe_allow_html=True)
    if h["dasar_klasifikasi"]:
        st.markdown("**Dasar klasifikasi.** " + h["dasar_klasifikasi"])
    if h["alasan_keyakinan"]:
        st.caption("Alasan tingkat keyakinan: " + h["alasan_keyakinan"])
    if h["alasan_penurunan"]:
        st.warning("Tingkat keyakinan diturunkan oleh sistem karena: " + "; ".join(h["alasan_penurunan"]) + ".", icon=":material/trending_down:")
    for c in h["catatan"]:
        st.warning(c, icon=":material/warning:")
    if h["syarat_atau_info_tambahan"]:
        st.info("Syarat atau informasi tambahan yang diperlukan:\n\n" + "\n".join(f"- {s}" for s in h["syarat_atau_info_tambahan"]), icon=":material/help:")
    alt = h["alternatif_terdekat"]
    if alt:
        st.markdown("**Alternatif terdekat yang tidak dipilih**")
        for a in alt:
            st.markdown(f"- **{_t(a.get('kode'))}**: {_t(a.get('alasan_tidak_dipilih'))}")


def _bagian_tarif(r: dict) -> None:
    h = r["hasil"]
    if not h["dapat_disimpulkan"]:
        st.caption("Tarif dan regulasi ditampilkan setelah kode dapat disimpulkan.")
    elif h["tarif"]:
        st.markdown(f"**Tarif** (sumber: {h['sumber_tarif']})")
        st.dataframe(pd.DataFrame([{k.upper() if len(k) <= 6 else k.capitalize(): v for k, v in h["tarif"].items()}]), hide_index=True, width="stretch")
    elif h["terverifikasi_btki"]:
        st.caption("Tidak ada kolom tarif untuk kode ini pada sheet BTKI yang dimuat. Periksa tarif di BTKI atau INSW; SEMAR tidak mengarang tarif.")
    else:
        st.caption("Tarif tidak tersedia karena kode belum terverifikasi di BTKI.")
    if h["dapat_disimpulkan"]:
        st.markdown("**Larangan dan pembatasan (Lartas)**")
        if h["lartas"]:
            kolom = [k for k in h["lartas"][0] if k != "kode"]
            st.dataframe(pd.DataFrame([{"Kode HS": tampil_kode(x["kode"]), **{k.capitalize(): x.get(k, "") for k in kolom}} for x in h["lartas"]]),
                         hide_index=True, width="stretch")
        else:
            st.caption("Tidak ada baris Lartas untuk kode ini pada data yang dimuat" + ("." if r["referensi"].get("lartas") else
                       " (sheet Lartas belum diisi). Periksa ketentuan tata niaga terbaru di INSW."))
    if h["preseden_terkait"]:
        st.markdown("**Yurisprudensi dan preseden BC untuk kode ini**")
        for t in h["preseden_terkait"]:
            with st.expander(f"[{t['id']}] {t['jenis']} · {t['judul']}"):
                st.text(t["teks"])
    st.markdown("**Rujukan yang dikutip**")
    if h["rujukan_dikutip"]:
        st.dataframe(pd.DataFrame([{"ID": x["id"], "Sumber": x["jenis"], "Judul": x["judul"], "Kutipan": x["kutipan"][:220]} for x in h["rujukan_dikutip"]]),
                     hide_index=True, width="stretch")
    ref = r["referensi"]
    dikutip = set(h["jenis_rujukan_dikutip"])
    st.markdown("**Kelengkapan dasar (lima sumber)**")
    st.dataframe(pd.DataFrame([
        {"Sumber": "KUMHS", "Tersedia": "tertanam", "Dikutip": "ya" if "KUMHS" in dikutip else "tidak"},
        {"Sumber": "BTKI", "Tersedia": f"{ref.get('btki', 0)} baris", "Dikutip": "ya" if "BTKI" in dikutip else "tidak"},
        {"Sumber": "Catatan Seksi/Bab dan Penjelasan HS", "Tersedia": f"{ref.get('catatan', 0)} + {ref.get('penjelasan', 0)} baris",
         "Dikutip": "ya" if dikutip & {"Catatan", "Penjelasan HS (explanatory notes)"} else "tidak"},
        {"Sumber": "Yurisprudensi", "Tersedia": f"{ref.get('yurisprudensi', 0)} baris", "Dikutip": "ya" if "Yurisprudensi" in dikutip else "tidak"},
        {"Sumber": "Preseden internal BC", "Tersedia": f"{ref.get('preseden', 0)} baris", "Dikutip": "ya" if "Preseden internal BC" in dikutip else "tidak"},
    ]), hide_index=True, width="stretch")


def tampil_kode(d: str) -> str:
    return K.tampil_kode(d)


def _ke_markdown(r: dict) -> str:
    h, ident = r["hasil"], r["identifikasi"]
    b = [f"# SEMAR CODE: hasil klasifikasi", f"_{time.strftime('%d-%m-%Y %H:%M', time.localtime(r['dibuat']))}_", "",
         "## 1. Identifikasi barang"]
    b += [f"- **{k}**: {v}" for k, v in (("Nama barang", _t(ident.get("nama_barang"))), ("Jenis", _t(ident.get("jenis_barang"))),
                                          ("Fungsi", _t(ident.get("fungsi_kegunaan"))), ("Bentuk/dimensi", _t(ident.get("bentuk_dimensi"))),
                                          ("Kondisi", _t(ident.get("kondisi"))), ("Merek/model", _t(ident.get("merek_model_tipe")))) if v]
    for x in ident.get("material_komposisi") or []:
        if isinstance(x, dict) and x.get("bahan"):
            b.append(f"- **Material**: {x['bahan']}" + (f" {x['persen']}%" if x.get("persen") not in (None, "") else ""))
    b += ["", "## 2. Analisis klasifikasi"]
    an = h["analisis"]
    for kunci, judul in (("seksi_bab", "Seksi dan Bab"), ("pos", "Pos"), ("subpos", "Subpos"), ("pos_tarif", "Pos tarif")):
        if isinstance(an.get(kunci), dict):
            b.append(f"- **{judul}**: {_t(an[kunci].get('alasan'))}")
    b += ["", "## 3. Kesimpulan klasifikasi",
          (f"**HS Code: {h['kode_hs']}** ({h['uraian_btki']}). Keyakinan: {h['keyakinan']}. "
           + ("Terverifikasi di BTKI." if h["terverifikasi_btki"] else "TIDAK terverifikasi di BTKI.")) if h["dapat_disimpulkan"]
          else "**Belum dapat disimpulkan.**", h["dasar_klasifikasi"]]
    b += [f"- {c}" for c in h["catatan"]]
    b += ["", "## 4. Tarif dan regulasi"]
    b += [f"- {k}: {v}" for k, v in h["tarif"].items()] or ["- (tidak ada data tarif)"]
    b += [f"- Lartas: {x.get('jenis', '')} · {x.get('peraturan', '')} · {x.get('ketentuan', '')}" for x in h["lartas"]]
    b += ["", f"_{r['pengaman']}_"]
    return "\n".join(b)


def _tampil_hasil(r: dict) -> None:
    h = r["hasil"]
    st.markdown("---")
    if h["indikasi_belum_terverifikasi"]:
        st.error("INDIKASI SAJA. BTKI belum dimuat, jadi kode di bawah tidak diverifikasi dan tidak boleh dipakai untuk penetapan.", icon=":material/gpp_maybe:")
    st.markdown("### 1. Identifikasi Barang")
    _bagian_identifikasi(r["identifikasi"])
    st.markdown("### 2. Analisis Klasifikasi")
    _bagian_analisis(h["analisis"])
    st.markdown("### 3. Kesimpulan Klasifikasi")
    _kartu_kesimpulan(h)
    st.markdown("### 4. Tarif dan Regulasi")
    _bagian_tarif(r)
    for w in r["peringatan"]:
        st.caption("Catatan proses: " + w)
    st.caption(r["pengaman"])
    st.download_button("Unduh hasil (.md)", _ke_markdown(r), file_name="semar-code-hasil.md", mime="text/markdown", key="hc_unduh",
                       icon=":material/download:")


# ===========================================================================
# Riwayat dan proses
# ===========================================================================
def _simpan_riwayat(db, r: dict, nip: str) -> None:
    ss = st.session_state
    try:
        h = r["hasil"]
        ringkas = f"{h['kode_hs'] or 'belum disimpulkan'} · {_t(r['identifikasi'].get('nama_barang'))[:80]}"
        ss.hc_id = db.hs_simpan(nip, ringkas, json.dumps(r, ensure_ascii=False, default=str))
    except Exception as e:  # noqa: BLE001
        ss.hc_id = None
        st.warning(f"Hasil ini tidak tersimpan ke riwayat ({type(e).__name__}).")


def _buka_riwayat(db, id_: int, pemilik) -> None:
    try:
        d = db.hs_ambil(id_, pemilik)
        if d:
            st.session_state.hc_hasil, st.session_state.hc_id = json.loads(d["isi"]), id_
    except Exception:  # noqa: BLE001
        pass


def _hapus_riwayat(db, id_: int, pemilik) -> None:
    try:
        db.hs_hapus(id_, pemilik)
        if st.session_state.get("hc_id") == id_:
            st.session_state.hc_hasil, st.session_state.hc_id = None, None
    except Exception:  # noqa: BLE001
        pass


def _riwayat(db, pemilik) -> None:
    if db is None:
        return
    try:
        daftar = db.hs_riwayat(pemilik)
    except Exception:  # noqa: BLE001
        return
    if not daftar:
        return
    with st.expander(f"Riwayat klasifikasi 7 hari terakhir ({len(daftar)})", icon=":material/history:"):
        for d in daftar:
            c1, c2, c3 = st.columns([8, 1.3, 1.3], vertical_alignment="center")
            c1.markdown(f"{time.strftime('%d-%m %H:%M', time.localtime(d['dibuat']))} · {d['ringkas']}"
                        + (f" <span style='color:#7C86A3'>({d['pemilik']})</span>" if pemilik is None and d.get("pemilik") else ""), unsafe_allow_html=True)
            c2.button("Buka", key=f"hc_buka_{d['id']}", on_click=_buka_riwayat, args=(db, d["id"], pemilik), width="stretch")
            c3.button("Hapus", key=f"hc_del_{d['id']}", on_click=_hapus_riwayat, args=(db, d["id"], pemilik), width="stretch")


def _proses(agen, ref: K.ReferensiHS, berkas: list[PM.Berkas], ket: str, db, nip: str) -> None:
    ss = st.session_state
    with st.status("SEMAR CODE sedang menganalisis...", expanded=True) as stt:
        st.caption("Tunggu sampai selesai. Mengklik tombol lain saat proses berjalan akan menghentikannya.")
        catatan = st.container(height=140, border=False)
        try:
            r = K.klasifikasikan(agen, ref, berkas, ket, progres=catatan.write)
        except PM.GalatPemeriksaan as e:
            stt.update(label="Gagal.", state="error", expanded=True)
            st.error(str(e))
            return
        except Exception as e:  # noqa: BLE001
            stt.update(label="Gagal.", state="error", expanded=True)
            st.error(f"Terjadi kesalahan yang tidak terduga: {type(e).__name__}: {e}")
            return
        stt.update(label="Selesai.", state="complete", expanded=False)
    ss.hc_hasil = r
    ss.hc_id = None
    if db is not None:
        _simpan_riwayat(db, r, nip)


def tampil(agen, db=None, nip: str = "", admin: bool = False) -> None:
    _init()
    ss = st.session_state
    ref = _referensi()
    _status_referensi(ref)
    berkas, ket = _masukan()
    siap = bool(berkas) or bool(ket.strip())
    if st.button("Tentukan HS Code", key="hc_proses", type="primary", icon=":material/manage_search:", width="stretch", disabled=not siap):
        _proses(agen, ref, berkas, ket, db, nip)
    if berkas or ket.strip():
        st.button("Kosongkan masukan", key="hc_kosong", icon=":material/delete_sweep:", on_click=_kosongkan)
    if ss.hc_hasil:
        _tampil_hasil(ss.hc_hasil)
    else:
        st.caption("Unggah atau foto barang dan label, tulis keterangan, lalu tekan Tentukan HS Code. SEMAR menalar menurut KUMHS dengan rujukan "
                   "BTKI, Catatan, Penjelasan, yurisprudensi, dan preseden internal BC; hasil selalu disertai tingkat keyakinan dan rujukannya.")
    _riwayat(db, None if admin else nip)
