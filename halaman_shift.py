"""
Tampilan halaman SHIFT KEK: pembagian shift jadwal bulanan dengan output sheet seperti contoh.

  1. Periode dan kebutuhan : tanggal mulai, jumlah hari, tanggal merah, kebutuhan petugas P / M1 / M2 per hari.
  2. Daftar pegawai        : nama / NIP, jenis (Shift, Perbantuan, Tetap Pagi), lanjutan malam, dan REQUEST tiap pegawai
                             (mis. "libur sabtu minggu; libur 9-11; cuti tahunan 21-23; tidak malam; aktif sampai 19").
  3. Susun jadwal          : OR-Tools CP-SAT; kekurangan dan pelanggaran dilaporkan, bukan disembunyikan.
  4. Hasil                 : sheet berwarna seperti contoh (cetak, unduh .xlsx), penyesuaian manual dengan pemeriksaan aturan,
                             rekap per pegawai, dan "lanjut ke periode berikutnya" (M1 hari terakhir -> M2 hari pertama).

Logikanya ada di jadwal_shift.py. Dipanggil dari app_web.py: HS.tampil(db, nip).
"""

from __future__ import annotations

import json
import time
from datetime import date, datetime, timedelta, timezone

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import jadwal_shift as J

C_NAMA, C_JENIS, C_LANJUT, C_REQ = "Nama / NIP", "Jenis", "Lanjutan malam", "Request"
KUNCI_DB = "roster_v1"
PREF_BAWAAN = {"hari": 28, "libur": [], "p_kerja": 5, "p_kerja_maks": 6, "p_libur": 2, "malam": 4, "maks_kerja": 6, "maks_malam": 2, "detik": 15}
CONTOH_REQUEST = ("libur sabtu minggu; libur 9-11; cuti tahunan 21-23; CAP 14-18; tidak malam; aktif sampai 19; usahakan libur 14; "
                  "pagi tanggal 12; malam 15-16")


def _hari_ini() -> date:
    return datetime.now(timezone(timedelta(hours=7))).date()


def _senin_depan() -> date:
    h = _hari_ini()
    return h + timedelta(days=(7 - h.weekday()) % 7 or 7)


def _iframe(html: str, tinggi: int) -> None:
    if hasattr(st, "iframe"):
        st.iframe(html, height=tinggi)
    else:
        components.html(html, height=tinggi, scrolling=True)


# ===========================================================================
# Daftar pegawai (tabel) <-> objek
# ===========================================================================
def _df_kosong() -> pd.DataFrame:
    return pd.DataFrame({C_NAMA: pd.Series([], dtype="object"), C_JENIS: pd.Series([], dtype="object"),
                         C_LANJUT: pd.Series([], dtype="bool"), C_REQ: pd.Series([], dtype="object")})


def _df_dari(pegawai: list[dict]) -> pd.DataFrame:
    if not pegawai:
        return _df_kosong()
    return pd.DataFrame([{C_NAMA: p.get("nama", ""), C_JENIS: p.get("jenis") if p.get("jenis") in J.JENIS else J.JENIS_SHIFT,
                          C_LANJUT: bool(p.get("lanjutan_malam")), C_REQ: p.get("request", "")} for p in pegawai])


def _pegawai_dari(df: pd.DataFrame) -> list[J.Pegawai]:
    hasil = []
    for _, r in df.iterrows():
        nama = str(r.get(C_NAMA) or "").strip()
        req = str(r.get(C_REQ) or "").strip()
        if not nama and not req:
            continue
        jenis = r.get(C_JENIS) if r.get(C_JENIS) in J.JENIS else J.JENIS_SHIFT
        hasil.append(J.Pegawai(nama, jenis, bool(r.get(C_LANJUT)), req))
    return hasil


# ===========================================================================
# Pengaturan dan penyimpanan
# ===========================================================================
def _init(db) -> None:
    ss = st.session_state
    if ss.get("sh_siap"):
        return
    ss.sh_siap = True
    ss.setdefault("sh_pref", dict(PREF_BAWAAN))
    ss.setdefault("sh_mulai_pref", _senin_depan())
    ss.setdefault("sh_ver", 0)
    ss.setdefault("sh_tersimpan", None)
    ss.setdefault("sh_data", None)
    ss.setdefault("sh_id", None)
    ss.setdefault("sh_seed", 1)
    ss.setdefault("sh_gver", 0)
    ss.setdefault("sh_roster", _df_kosong())
    if db is not None:
        try:
            mentah = db.kv_ambil(KUNCI_DB)
            if mentah:
                d = json.loads(mentah)
                ss.sh_roster = _df_dari(d.get("pegawai") or [])
                ss.sh_pref.update({k: v for k, v in (d.get("pref") or {}).items() if k in PREF_BAWAAN})
                if d.get("mulai"):
                    ss.sh_mulai_pref = date.fromisoformat(d["mulai"])
        except Exception as e:  # noqa: BLE001
            st.warning(f"Daftar pegawai tersimpan tidak bisa dimuat ({type(e).__name__}).")


def _simpan_roster(db) -> None:
    ss = st.session_state
    df = ss.sh_tersimpan if ss.sh_tersimpan is not None else ss.sh_roster
    isi = json.dumps({"pegawai": [{"nama": p.nama, "jenis": p.jenis, "lanjutan_malam": p.lanjutan_malam, "request": p.request}
                                  for p in _pegawai_dari(df)], "pref": ss.sh_pref, "mulai": ss.sh_mulai_pref.isoformat()}, ensure_ascii=False)
    if db is None:
        st.warning("Database belum tersambung: daftar pegawai hanya bertahan selama sesi ini.")
        return
    try:
        db.kv_simpan(KUNCI_DB, isi)
        st.toast("Daftar pegawai dan pengaturan tersimpan.", icon=":material/check_circle:")
    except Exception as e:  # noqa: BLE001
        st.warning(f"Daftar pegawai tidak tersimpan ({type(e).__name__}).")


def _label_tgl(t: date) -> str:
    return f"{J.NAMA_HARI[t.weekday()][:3]} {t.day} {J.BULAN_PANJANG[t.month - 1][:3]}"


def _pengaturan() -> J.Aturan:
    """Bagian pengaturan periode dan kebutuhan. Mengembalikan Aturan sesuai isian."""
    ss = st.session_state
    pref = ss.sh_pref
    with st.expander("1 · Periode dan kebutuhan jadwal", expanded=ss.sh_data is None, icon=":material/tune:"):
        c1, c2, c3 = st.columns([1.2, 1, 2.6], vertical_alignment="bottom")
        mulai = c1.date_input("Tanggal mulai", value=ss.sh_mulai_pref, key="sh_mulai", format="DD/MM/YYYY")
        hari = c2.number_input("Jumlah hari", min_value=1, max_value=J.MAKS_HARI, value=int(pref["hari"]), step=1, key="sh_hari",
                               help="Contoh jadwal: 28 hari (4 minggu, Senin sampai Minggu).")
        opsi = [mulai + timedelta(days=i) for i in range(int(hari))]
        awal = [t for t in (date.fromisoformat(x) for x in pref["libur"]) if t in opsi]
        libur = c3.multiselect("Tanggal merah / cuti bersama (selain Sabtu dan Minggu)", opsi, default=awal, key=f"sh_libur_{mulai}_{int(hari)}",
                               format_func=_label_tgl, help="Hari ini dihitung seperti Sabtu dan Minggu: kebutuhan P lebih sedikit, pegawai Tetap Pagi libur.")
        k1, k2, k3, k4 = st.columns(4)
        p_kerja = k1.number_input("P hari kerja (minimum)", 0, 30, int(pref["p_kerja"]), key="sh_pk")
        p_maks = k2.number_input("P hari kerja (maksimum)", 0, 30, int(pref["p_kerja_maks"]), key="sh_pm")
        p_libur = k3.number_input("P hari libur", 0, 30, int(pref["p_libur"]), key="sh_pl")
        malam = k4.number_input("M1 = M2 per hari", 0, 30, int(pref["malam"]), key="sh_ml",
                                help="M2 mengikuti M1 hari sebelumnya, jadi jumlahnya sama.")
        s1, s2, s3 = st.columns(3)
        mk = s1.number_input("Maks. hari kerja beruntun", 2, 14, int(pref["maks_kerja"]), key="sh_mk")
        mm = s2.number_input("Maks. pasangan malam beruntun", 1, 4, int(pref["maks_malam"]), key="sh_mm")
        detik = s3.number_input("Waktu hitung (detik)", 5, 120, int(pref["detik"]), key="sh_dt",
                                help="Makin lama makin rapi. Bila masih ada pelanggaran, SEMAR melanjutkan hitungan sekali lagi.")
        st.caption("Kebutuhan bersifat target: bila request atau jumlah pegawai tidak cukup, jadwal tetap dibuat dan kekurangannya dilaporkan per hari.")
    pref.update(hari=int(hari), libur=[t.isoformat() for t in libur], p_kerja=int(p_kerja), p_kerja_maks=int(p_maks), p_libur=int(p_libur),
                malam=int(malam), maks_kerja=int(mk), maks_malam=int(mm), detik=int(detik))
    ss.sh_mulai_pref = mulai
    return J.Aturan(mulai=mulai, hari=int(hari), libur=tuple(libur), p_kerja=int(p_kerja), p_kerja_maks=int(p_maks), p_libur=int(p_libur),
                    malam=int(malam), maks_kerja_beruntun=int(mk), maks_pasangan_malam=int(mm), detik=int(detik), seed=int(ss.sh_seed))


# ===========================================================================
# Daftar pegawai dan request
# ===========================================================================
def _impor(berkas) -> None:
    ss = st.session_state
    try:
        df = pd.read_csv(berkas, dtype=str, sep=None, engine="python") if berkas.name.lower().endswith(".csv") else pd.read_excel(berkas, dtype=str)
    except Exception as e:  # noqa: BLE001
        st.error(f"Berkas tidak bisa dibaca ({type(e).__name__}).")
        return
    kol = {str(c).strip().lower(): c for c in df.columns}
    k_nama = next((kol[k] for k in kol if "nama" in k), None)
    if k_nama is None:
        st.error("Berkas harus punya kolom Nama (boleh juga NIP, Jenis, Request).")
        return
    k_nip = next((kol[k] for k in kol if "nip" in k), None)
    k_jenis = next((kol[k] for k in kol if "jenis" in k), None)
    k_req = next((kol[k] for k in kol if "request" in k or "permintaan" in k), None)
    baris = []
    for _, r in df.iterrows():
        nama = str(r[k_nama] or "").strip()
        if not nama or nama.lower() == "nan":
            continue
        nip = str(r[k_nip] or "").strip() if k_nip else ""
        jenis = str(r[k_jenis] or "").strip().lower() if k_jenis else ""
        jenis = next((j for j in J.JENIS if j.lower().split()[0] in jenis and jenis), J.JENIS_SHIFT)
        req = str(r[k_req] or "").strip() if k_req else ""
        baris.append({"nama": f"{nama} / {nip}" if nip and nip.lower() != "nan" else nama, "jenis": jenis, "request": "" if req.lower() == "nan" else req})
    ss.sh_roster, ss.sh_tersimpan = _df_dari(baris), None
    ss.sh_ver += 1
    st.toast(f"{len(baris)} pegawai diimpor.", icon=":material/upload:")


def _kosongkan_request() -> None:
    ss = st.session_state
    df = (ss.sh_tersimpan if ss.sh_tersimpan is not None else ss.sh_roster).copy()
    df[C_REQ] = ""
    ss.sh_roster, ss.sh_tersimpan = df, None
    ss.sh_ver += 1


def _daftar_pegawai(a: J.Aturan, db) -> list[J.Pegawai]:
    ss = st.session_state
    kunci = f"sh_ed_{ss.sh_ver}"
    if kunci not in ss and ss.sh_tersimpan is not None:               # kembali dari halaman lain: pulihkan suntingan
        ss.sh_roster = ss.sh_tersimpan
    with st.expander("2 · Daftar pegawai dan request", expanded=True, icon=":material/groups:"):
        st.caption("Isi satu baris per pegawai. Jenis: **Shift** (ikut rotasi P/M1/M2), **Perbantuan** (sama seperti Shift, biasanya dibatasi masa aktifnya), "
                   "**Tetap Pagi** (P hari kerja, libur Sabtu/Minggu/tanggal merah, tidak dihitung pada kebutuhan). Centang **Lanjutan malam** bila pegawai "
                   "M1 pada hari terakhir periode sebelumnya (hari pertama jadi M2).")
        edit = st.data_editor(
            ss.sh_roster, key=kunci, num_rows="dynamic", hide_index=True, width="stretch", height=min(620, 90 + 35 * (len(ss.sh_roster) + 1)),
            column_config={
                C_NAMA: st.column_config.TextColumn(C_NAMA, width="large", help="Mis. Bambang Kristiawan / 198201242002121001"),
                C_JENIS: st.column_config.SelectboxColumn(C_JENIS, options=list(J.JENIS), required=True, width="small", default=J.JENIS_SHIFT),
                C_LANJUT: st.column_config.CheckboxColumn(C_LANJUT, default=False, width="small"),
                C_REQ: st.column_config.TextColumn(C_REQ, width="large", help="Contoh: " + CONTOH_REQUEST),
            })
        ss.sh_tersimpan = edit
        pegawai = _pegawai_dari(edit)
        c1, c2, c3 = st.columns([2, 2, 3])
        c1.button("Simpan daftar pegawai", key="sh_simpan_roster", icon=":material/save:", width="stretch", on_click=_simpan_roster, args=(db,))
        c2.button("Kosongkan semua request", key="sh_kosong_req", icon=":material/backspace:", width="stretch", on_click=_kosongkan_request,
                  help="Untuk periode baru: nama dan jenis tetap, request dihapus.")
        with c3.popover("Impor dari Excel / CSV", icon=":material/upload:", width="stretch"):
            st.caption("Kolom: Nama (wajib), NIP, Jenis (Shift / Perbantuan / Tetap Pagi), Request. Daftar yang ada diganti.")
            f = st.file_uploader("Berkas", type=["xlsx", "csv"], key=f"sh_up_{ss.sh_ver}", label_visibility="collapsed")
            if f is not None:
                st.button("Impor sekarang", key="sh_impor", type="primary", on_click=_impor, args=(f,))
        st.markdown("**Contoh request** (dipisah titik koma): `" + CONTOH_REQUEST + "`")
        st.caption("Request bersifat WAJIB. Awali dengan *usahakan* atau *sebaiknya* bila hanya keinginan. Kode cuti: CT cuti tahunan, CAP cuti alasan penting, "
                   "CS cuti sakit, ST surat tugas, LP. Tanggal tanpa nama bulan dicari di dalam periode.")
        tafsir = []
        for p in pegawai:
            if p.request.strip():
                r = J.parse_request(p.request, a)
                tafsir.append({"Pegawai": p.nama, "Tafsiran SEMAR": "; ".join(r.tafsiran) or "-", "Perhatian": " | ".join(r.peringatan)})
        if tafsir:
            perhatian = sum(1 for t in tafsir if t["Perhatian"])
            with st.expander(f"Tafsiran request ({len(tafsir)} pegawai" + (f", {perhatian} perlu diperbaiki)" if perhatian else ")"), expanded=bool(perhatian),
                             icon=":material/fact_check:"):
                st.dataframe(pd.DataFrame(tafsir), hide_index=True, width="stretch")
    return pegawai


# ===========================================================================
# Menyusun dan hasil
# ===========================================================================
def _simpan_jadwal(db, data: dict, nip: str, baru: bool) -> None:
    ss = st.session_state
    if db is None:
        return
    a = J.aturan_dari(data)
    periode = f"{a.mulai:%d-%m-%Y} s.d {a.akhir:%d-%m-%Y}"
    try:
        ss.sh_id = db.shift_simpan(nip, periode, json.dumps(data, ensure_ascii=False), None if baru else ss.get("sh_id"))
    except Exception as e:  # noqa: BLE001
        st.warning(f"Jadwal tidak tersimpan ke riwayat ({type(e).__name__}).")


def _susun(a: J.Aturan, pegawai: list[J.Pegawai], db, nip: str, variasi: bool) -> None:
    ss = st.session_state
    if not pegawai:
        st.error("Daftar pegawai masih kosong.")
        return
    if variasi:
        ss.sh_seed += 1
    a.seed = int(ss.sh_seed)
    with st.spinner(f"Menyusun jadwal untuk {len(pegawai)} pegawai (sekitar {int(a.detik)}–{int(a.detik * 1.7)} detik)..."):
        try:
            data = J.susun_jadwal(a, pegawai)
        except J.GalatJadwal as e:
            st.error(str(e))
            return
        except Exception as e:  # noqa: BLE001
            st.error(f"Terjadi kesalahan yang tidak terduga: {type(e).__name__}: {e}")
            return
    ss.sh_data, ss.sh_edit = data, None
    ss.sh_gver += 1
    _simpan_jadwal(db, data, nip, baru=True)
    _simpan_roster_diam(db)


def _simpan_roster_diam(db) -> None:
    ss = st.session_state
    if db is None:
        return
    try:
        df = ss.sh_tersimpan if ss.sh_tersimpan is not None else ss.sh_roster
        db.kv_simpan(KUNCI_DB, json.dumps({"pegawai": [{"nama": p.nama, "jenis": p.jenis, "lanjutan_malam": p.lanjutan_malam, "request": p.request}
                                                       for p in _pegawai_dari(df)], "pref": ss.sh_pref, "mulai": ss.sh_mulai_pref.isoformat()}, ensure_ascii=False))
    except Exception:  # noqa: BLE001
        pass


def _lanjut_periode(db) -> None:
    """Periode berikutnya: mulai sehari setelah periode ini, M1 pada hari terakhir -> lanjutan malam, request dikosongkan."""
    ss = st.session_state
    data = ss.get("sh_edit") or ss.sh_data
    if not data:
        return
    akhir = date.fromisoformat(data["mulai"]) + timedelta(days=data["hari"])
    baris = [{"nama": p["nama"], "jenis": p["jenis"], "lanjutan_malam": g[-1] == "M1" and p["jenis"] != J.JENIS_TETAP, "request": ""}
             for p, g in zip(data["pegawai"], data["grid"])]
    ss.sh_roster, ss.sh_tersimpan = _df_dari(baris), None
    ss.sh_ver += 1
    ss.sh_mulai_pref = akhir
    ss.sh_mulai = akhir
    ss.sh_pref["libur"] = []
    ss.sh_data, ss.sh_edit, ss.sh_id = None, None, None
    _simpan_roster_diam(db)
    st.toast(f"Periode berikutnya disiapkan mulai {akhir:%d-%m-%Y}. Isi request lalu susun jadwal.", icon=":material/event_repeat:")


def _kolom_hari(data: dict) -> list[str]:
    a = J.aturan_dari(data)
    return [f"{a.tanggal(d).day:02d}/{a.tanggal(d).month:02d} {J.NAMA_HARI[a.tanggal(d).weekday()][:3]}" for d in range(data["hari"])]


@st.fragment
def _hasil(db, nip: str) -> None:
    ss = st.session_state
    data = ss.sh_data
    if not data:                       # mis. setelah "Lanjut ke periode berikutnya": segarkan seluruh halaman
        st.rerun()
        return
    a = J.aturan_dari(data)
    nama = [p["nama"] for p in data["pegawai"]]
    kolom = _kolom_hari(data)
    with st.expander("Penyesuaian manual (ubah sel, aturan diperiksa otomatis)", icon=":material/edit_calendar:"):
        st.caption("Pilih kode pada sel mana pun. Sheet di bawah, ringkasan, dan pemeriksaan aturan ikut berubah. Tekan Simpan perubahan agar tersimpan.")
        df = pd.DataFrame(data["grid"], index=nama, columns=kolom)
        edit = st.data_editor(df, key=f"sh_grid_{ss.sh_gver}", width="stretch", height=min(640, 80 + 35 * (len(nama) + 1)),
                              column_config={c: st.column_config.SelectboxColumn(c, options=J.KODE_PILIHAN, required=True, width=64) for c in kolom})
    lihat = {**data, "grid": [[str(x) for x in row] for row in edit.values.tolist()]}
    reqs = [J.parse_request(p["request"], a) for p in data["pegawai"]]
    lihat["masalah"] = J.periksa(lihat, reqs)
    ss.sh_edit = lihat
    berubah = lihat["grid"] != data["grid"]
    masalah = lihat["masalah"]

    # --- status
    s_shift = sum(1 for p in data["pegawai"] if p["jenis"] != J.JENIS_TETAP)
    if not masalah:
        st.success(f"Jadwal {a.mulai:%d-%m-%Y} s.d {a.akhir:%d-%m-%Y} untuk {s_shift} pegawai shift: semua kebutuhan, aturan, dan request terpenuhi.")
    else:
        st.warning(f"Jadwal {a.mulai:%d-%m-%Y} s.d {a.akhir:%d-%m-%Y} tersusun dengan {len(masalah)} catatan di bawah. Periksa dan sesuaikan bila perlu.")
        with st.expander(f"Catatan kebutuhan, aturan, dan request ({len(masalah)})", expanded=True, icon=":material/rule:"):
            for jenis in ("kebutuhan", "aturan", "request", "request (keinginan)"):
                bagian = [m["teks"] for m in masalah if m["jenis"] == jenis]
                if bagian:
                    st.markdown(f"**{jenis.capitalize()}** ({len(bagian)})")
                    st.markdown("\n".join(f"- {t}" for t in bagian[:60]) + (f"\n- ... dan {len(bagian) - 60} lainnya" if len(bagian) > 60 else ""))
    for w in data.get("peringatan_susun", []):
        st.caption("Catatan penyusunan: " + w)

    # --- sheet
    _iframe(J.html_sheet(lihat, "Jadwal Shift KEK"), max(300, min(900, 75 + 20 * (len(nama) + 11))))
    b1, b2, b3, b4 = st.columns(4)
    b1.download_button("Unduh Excel (.xlsx)", J.buat_xlsx(lihat), file_name=f"jadwal-shift-{a.mulai:%Y%m%d}.xlsx", key="sh_unduh",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", icon=":material/download:", width="stretch")
    if b2.button("Simpan perubahan manual", key="sh_simpan_edit", icon=":material/save:", width="stretch", disabled=not berubah):
        ss.sh_data = lihat
        ss.sh_gver += 1
        _simpan_jadwal(db, lihat, nip, baru=False)
        st.rerun(scope="fragment")
    if b3.button("Variasi lain", key="sh_variasi", icon=":material/shuffle:", width="stretch",
                 help="Menyusun ulang dengan data yang sama; hasilnya bisa berbeda (mis. pembagian malam)."):
        ss.sh_ulang = "variasi"
        st.rerun()
    b4.button("Lanjut ke periode berikutnya", key="sh_lanjut", icon=":material/event_repeat:", width="stretch", on_click=_lanjut_periode, args=(db,),
              help="Tanggal mulai maju, pegawai yang M1 di hari terakhir otomatis ditandai Lanjutan malam, dan request dikosongkan.")
    with st.expander("Rekap per pegawai", icon=":material/table_chart:"):
        st.dataframe(pd.DataFrame(J.rekap_pegawai(lihat)), hide_index=True, width="stretch")


def _riwayat(db) -> None:
    if db is None:
        return
    try:
        daftar = db.shift_riwayat()
    except Exception:  # noqa: BLE001
        return
    if not daftar:
        return

    def buka(i: int) -> None:
        d = db.shift_ambil(i)
        if d:
            st.session_state.sh_data, st.session_state.sh_edit, st.session_state.sh_id = json.loads(d["isi"]), None, i
            st.session_state.sh_gver += 1

    def hapus(i: int) -> None:
        db.shift_hapus(i)
        if st.session_state.get("sh_id") == i:
            st.session_state.sh_data, st.session_state.sh_id = None, None

    with st.expander(f"Riwayat jadwal tersimpan 90 hari ({len(daftar)})", icon=":material/history:"):
        for d in daftar:
            c1, c2, c3 = st.columns([8, 1.3, 1.3], vertical_alignment="center")
            c1.markdown(f"{d['periode']} <span style='color:#7C86A3'>· dibuat {time.strftime('%d-%m %H:%M', time.localtime(d['dibuat']))}"
                        f"{(' · ' + d['pemilik']) if d.get('pemilik') else ''}</span>", unsafe_allow_html=True)
            c2.button("Buka", key=f"sh_buka_{d['id']}", on_click=buka, args=(d["id"],), width="stretch")
            c3.button("Hapus", key=f"sh_hapus_{d['id']}", on_click=hapus, args=(d["id"],), width="stretch")


def tampil(db=None, nip: str = "") -> None:
    ss = st.session_state
    _init(db)
    a = _pengaturan()
    pegawai = _daftar_pegawai(a, db)
    jalan = ss.pop("sh_ulang", None)
    c1, c2 = st.columns([3, 1])
    if c1.button("Susun jadwal", key="sh_susun", type="primary", icon=":material/auto_awesome:", width="stretch", disabled=not pegawai):
        _susun(a, pegawai, db, nip, variasi=False)
    if jalan == "variasi":
        _susun(a, pegawai, db, nip, variasi=True)
    s_shift = sum(1 for p in pegawai if p.jenis != J.JENIS_TETAP)
    kebutuhan = a.p_kerja + 2 * a.malam
    if pegawai and s_shift:
        c2.caption(f"{s_shift} pegawai shift, kebutuhan hari kerja {kebutuhan} orang/hari")
    if ss.sh_data:
        _hasil(db, nip)
    else:
        st.caption("Isi periode, daftar pegawai, dan request, lalu tekan Susun jadwal. Hasilnya berupa sheet berwarna seperti contoh: P hijau, M1 dan M2 biru, "
                   "OFF oranye, cuti abu-abu, dengan baris ringkasan jumlah petugas per hari.")
    _riwayat(db)
