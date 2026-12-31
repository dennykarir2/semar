"""
SEMAR versi web (Streamlit) - tema tokoh Semar, Kota Semarang, dan Bea Cukai.

Jalankan:  jalankan_semar_web.bat   (Windows, klik dua kali)
atau      python -m streamlit run app_web.py --theme.base light

Mesinnya sama dengan semar.py: hanya menjawab dari tabel Excel dan website
yang tercantum di file basis_pengetahuan_semar.xlsx.

Tampilan Dashboard: awalnya dashboard penuh dengan gambar Cyborg Semar melayang di
kanan bawah (berkas semar_melayang.png, satu folder dengan app_web.py). Klik gambar
itu -> kolom chat/perintah SEMAR muncul dan dashboard bergeser berbagi ruang.
Tombol "Tutup" di kolom chat mengembalikan dashboard penuh.

Halaman (dipilih di sidebar): 1) Dashboard, 2) Semar (percakapan), 3) Pemeriksaan Barang
(sistem OCR + AI untuk pemeriksa barang; logikanya di pemeriksaan.py).

Suara: SEMAR berbicara dengan suara PRIA Indonesia "Ardi" (Microsoft, lewat pustaka edge-tts,
tanpa API key, perlu internet). Bila edge-tts tidak ada atau internet mati, dipakai suara bawaan
peramban (Web Speech API). Jawaban dibacakan otomatis; gambar Semar melayang menyapa saat
diklik ("Ada yang bisa SEMAR bantu?") dan berpamitan saat ditutup ("Senang bisa
membantu."). Saklar "Suara SEMAR" di sidebar menyalakan/mematikan semuanya.
Pengaturan suara (opsional, taruh di .env):
  SEMAR_MESIN=peramban      -> paksa suara bawaan peramban (tanpa edge-tts)
  SEMAR_SUARA_SERVER=id-ID-ArdiNeural   (satu-satunya suara pria Indonesia di edge-tts)
  SEMAR_EDGE_NADA=-6Hz  SEMAR_EDGE_LAJU=-4%   (nada/laju suara Ardi; makin negatif makin berat/pelan)
  SEMAR_SUARA, SEMAR_NADA, SEMAR_LAJU        -> pengaturan untuk suara cadangan peramban
"""

import asyncio
import base64
import hashlib
import hmac
import html as H
import importlib
import inspect
import io
import json
import os
import re
import time
import urllib.parse
from pathlib import Path

import pandas as pd
import streamlit as st

import semar as S

IKON_SEMAR = Path(os.getenv("SEMAR_IKON", S.BASE_DIR / "semar_ikon.webp"))   # wajah Semar bulat (banner, sidebar, avatar chat)


def _ikon_favicon():
    """Ikon tab peramban: wajah Semar bila berkasnya ada, kalau tidak emoji bawaan."""
    try:
        from PIL import Image
        return Image.open(IKON_SEMAR).convert("RGBA")
    except Exception:  # noqa: BLE001
        return "🏛️"


st.set_page_config(page_title="SEMAR", page_icon=_ikon_favicon(), layout="wide",
                   initial_sidebar_state="expanded")

# Pemeriksaan: semar.py di folder ini harus versi terbaru.
_PERLU = ("VERSI_MODEL", "EXTRA_BODY", "diagnosa_kunci", "NAMA_ENV")
_HILANG = [n for n in _PERLU if not hasattr(S, n)]
if _HILANG:
    st.error("File semar.py di folder ini masih VERSI LAMA, jadi aplikasi web belum bisa berjalan.")
    st.markdown(
        "**Cara memperbaiki:**\n"
        "1. Ambil file `semar.py` terbaru dari percakapan (yang paling akhir dikirim).\n"
        "2. Salin ke folder SEMAR dan **timpa** file `semar.py` yang lama (pilih *Replace*).\n"
        "3. Matikan SEMAR (tutup jendela hitam), lalu jalankan lagi."
    )
    st.code(f"File yang terbaca : {getattr(S, '__file__', '?')}\nBagian yang tidak ada: {', '.join(_HILANG)}", language="text")
    st.stop()

try:
    import dashboard as DB
    import akun as AK
    import halaman_code as HC
    import halaman_shift as HSH
    import halaman_tim as HT
    import jarak_tim as JTIM       # noqa: F401  (dipakai halaman_tim.py)
    import jadwal_shift as JSH     # noqa: F401  (dipakai halaman_shift.py)
    import kode_hs as KHS          # noqa: F401  (dipakai halaman_code.py)
    import latar as LATAR
    import pemeriksaan as PM
    import pembagian_tim as PT      # noqa: F401  (dipakai halaman_tim.py)
    import penyimpanan as PS
    import peta_wilayah as PW
except ImportError as e:  # berkas pendukung belum disalin ke folder ini
    st.error("Berkas pendukung belum lengkap, jadi aplikasi web belum bisa berjalan.")
    st.markdown(
        "Salin **tiga belas berkas** ini ke folder SEMAR (satu folder dengan `app_web.py`):\n"
        "- `dashboard.py`\n- `peta_wilayah.py`\n- `pemeriksaan.py`\n- `penyimpanan.py`\n- `akun.py`\n- `latar.py`\n"
        "- `halaman_tim.py`\n- `pembagian_tim.py`\n- `jarak_tim.py`\n- `halaman_code.py`\n- `kode_hs.py`\n- `halaman_shift.py`\n- `jadwal_shift.py`\n\nLalu jalankan ulang SEMAR.")
    st.code(f"Penyebab: {e}", language="text")
    st.stop()

# Pemeriksaan: akun.py harus versi yang cocok dengan app_web.py ini. Setelah berkas diperbarui di GitHub, server
# bisa masih memakai modul lama yang tersimpan di memori, jadi dimuat ulang dulu sebelum dinyatakan bermasalah.
_PERLU_AKUN = ("Akun", "HALAMAN_PERAN", "LABEL_PERAN", "PERAN", "PERAN_ADMIN", "PERAN_PEGAWAI", "PERAN_JASA",
               "PANJANG_NIP", "PANJANG_NIK", "label_id", "normalisasi_wa", "tampil_wa", "sandi_sementara")
if any(not hasattr(AK, n) for n in _PERLU_AKUN):
    try:
        importlib.reload(PS)          # akun.py memakai penyimpanan.py, jadi dimuat ulang lebih dulu
        importlib.reload(AK)
        st.cache_resource.clear()     # buang koneksi database yang dibuat oleh modul lama
    except Exception as e:  # noqa: BLE001
        print(f"  [modul] gagal memuat ulang akun.py: {type(e).__name__}: {e}")
    _HILANG_AKUN = [n for n in _PERLU_AKUN if not hasattr(AK, n)]
    if _HILANG_AKUN:
        st.error("File akun.py di server masih VERSI LAMA, jadi aplikasi belum bisa berjalan.")
        st.markdown("Unggah `akun.py` dan `penyimpanan.py` versi terbaru (timpa yang lama), "
                    "lalu **Reboot app** lewat menu Manage app.")
        st.code(f"File yang terbaca : {getattr(AK, '__file__', '?')}\nBagian yang tidak ada: {', '.join(_HILANG_AKUN)}",
                language="text")
        st.stop()

DATA_PATH = Path(os.getenv("SEMAR_DATA", S.BASE_DIR / "data_dashboard_semar.xlsx"))
GAMBAR_SEMAR = Path(os.getenv("SEMAR_GAMBAR", S.BASE_DIR / "semar_melayang.png"))

# --- Suara SEMAR (diucapkan oleh peramban) ---
SAPA_BUKA = "Ada yang bisa SEMAR bantu?"      # saat gambar Semar melayang diklik (chat terbuka)
SAPA_TUTUP = "Senang bisa membantu."          # saat chat ditutup
MAKS_HURUF_SUARA = 1800                              # jawaban yang lebih panjang hanya dibacakan sampai batas ini


def _angka_env(nama: str, awal: float, bawah: float, atas: float) -> float:
    try:
        return min(atas, max(bawah, float(os.getenv(nama, str(awal)).replace(",", "."))))
    except ValueError:
        return awal


SUARA_NADA = _angka_env("SEMAR_NADA", 0.8, 0.1, 2.0)    # nada rendah: lebih berat, cocok untuk Semar
SUARA_LAJU = _angka_env("SEMAR_LAJU", 0.95, 0.5, 2.0)
SUARA_NAMA = os.getenv("SEMAR_SUARA", "").strip()        # contoh: "Ardi" atau "Andika"
# Suara utama: pria Indonesia dari server Microsoft (edge-tts). Peramban hanya cadangan.
MESIN_EDGE = os.getenv("SEMAR_MESIN", "edge").strip().lower() != "peramban"
EDGE_SUARA = os.getenv("SEMAR_SUARA_SERVER", "id-ID-ArdiNeural").strip()
EDGE_NADA = os.getenv("SEMAR_EDGE_NADA", "-6Hz").strip()
EDGE_LAJU = os.getenv("SEMAR_EDGE_LAJU", "-4%").strip()


# ===========================================================================
# ILUSTRASI (SVG orisinal): tokoh Semar, siluet Kota Semarang, motif kawung
# ===========================================================================
SEMAR_SVG = """<svg viewBox="0 0 200 200" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="Semar">
<defs>
<radialGradient id="sm-bg" cx="50%" cy="35%" r="75%"><stop offset="0" stop-color="#FFE9A8"/><stop offset=".55" stop-color="#F7B733"/><stop offset="1" stop-color="#E8730C"/></radialGradient>
<linearGradient id="sm-kulit" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#F0C48A"/><stop offset="1" stop-color="#D99A52"/></linearGradient>
<pattern id="sm-poleng" width="16" height="16" patternUnits="userSpaceOnUse"><rect width="16" height="16" fill="#101827"/><rect width="8" height="8" fill="#F5EBD7"/><rect x="8" y="8" width="8" height="8" fill="#F5EBD7"/></pattern>
<clipPath id="sm-klip"><circle cx="100" cy="100" r="94"/></clipPath>
</defs>
<circle cx="100" cy="100" r="97" fill="#0A1F44"/>
<circle cx="100" cy="100" r="94" fill="url(#sm-bg)"/>
<g clip-path="url(#sm-klip)">
<g opacity=".16" fill="none" stroke="#7A3E00" stroke-width="2"><circle cx="100" cy="100" r="84"/><circle cx="100" cy="100" r="68" stroke-dasharray="3 5"/></g>
<path d="M18 206 Q26 148 100 142 Q174 148 182 206 Z" fill="url(#sm-poleng)" stroke="#101827" stroke-width="3"/>
<path d="M70 146 Q100 168 130 146 L128 138 Q100 152 72 138 Z" fill="#101827"/>
<rect x="84" y="118" width="32" height="30" rx="10" fill="#C98A47"/>
<ellipse cx="53" cy="96" rx="9" ry="13" fill="#D99A52" stroke="#5B3A1A" stroke-width="2.5"/>
<ellipse cx="147" cy="96" rx="9" ry="13" fill="#D99A52" stroke="#5B3A1A" stroke-width="2.5"/>
<ellipse cx="100" cy="92" rx="47" ry="52" fill="url(#sm-kulit)" stroke="#5B3A1A" stroke-width="3"/>
<path d="M52 82 Q56 38 100 36 Q144 38 148 82 Q134 56 100 56 Q66 56 52 82 Z" fill="#161B2E" stroke="#5B3A1A" stroke-width="2.5"/>
<path d="M100 40 C88 32 90 16 100 6 C110 16 112 32 100 40 Z" fill="#161B2E" stroke="#5B3A1A" stroke-width="2.5"/>
<path d="M97 30 Q100 20 103 30" fill="none" stroke="#F7B733" stroke-width="2" stroke-linecap="round"/>
<path d="M69 85 Q79 78 91 85" fill="none" stroke="#3B2410" stroke-width="3.4" stroke-linecap="round"/>
<path d="M109 85 Q121 78 131 85" fill="none" stroke="#3B2410" stroke-width="3.4" stroke-linecap="round"/>
<path d="M72 93 Q81 87 90 93 Q81 99 72 93 Z" fill="#FBF3E4" stroke="#3B2410" stroke-width="1.8"/>
<path d="M110 93 Q119 87 128 93 Q119 99 110 93 Z" fill="#FBF3E4" stroke="#3B2410" stroke-width="1.8"/>
<path d="M71 92 Q81 85 91 92 L91 93 Q81 90 71 93 Z" fill="#6B4423"/>
<path d="M109 92 Q119 85 129 92 L129 93 Q119 90 109 93 Z" fill="#6B4423"/>
<circle cx="81" cy="94" r="2.7" fill="#161B2E"/><circle cx="119" cy="94" r="2.7" fill="#161B2E"/>
<path d="M73 101 Q81 105 89 101" fill="none" stroke="#B9783A" stroke-width="1.6" stroke-linecap="round"/>
<path d="M111 101 Q119 105 127 101" fill="none" stroke="#B9783A" stroke-width="1.6" stroke-linecap="round"/>
<path d="M100 97 C86 99 85 119 100 120 C115 119 114 99 100 97 Z" fill="#D28A42" stroke="#5B3A1A" stroke-width="2.4"/>
<ellipse cx="95.5" cy="106" rx="3.4" ry="2.4" fill="#F3CF9E" opacity=".85"/>
<path d="M93 116 Q96 118.5 99 116 M101 116 Q104 118.5 107 116" fill="none" stroke="#7A4A21" stroke-width="1.6" stroke-linecap="round"/>
<circle cx="72" cy="112" r="9" fill="#E7A27A" opacity=".45"/><circle cx="128" cy="112" r="9" fill="#E7A27A" opacity=".45"/>
<path d="M80 127 Q100 140 120 127" fill="none" stroke="#3B2410" stroke-width="3" stroke-linecap="round"/>
<path d="M77 124 Q76 128 79 130 M123 124 Q124 128 121 130" fill="none" stroke="#B9783A" stroke-width="1.8" stroke-linecap="round"/>
</g>
<circle cx="100" cy="100" r="94" fill="none" stroke="#FFE9A8" stroke-width="2"/>
</svg>"""

SKYLINE_SVG = """<svg viewBox="0 0 1200 170" preserveAspectRatio="xMidYMax slice" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
<g fill="#071530">
<g transform="translate(125 0)"><ellipse cx="170" cy="146" rx="54" ry="8"/><rect x="140" y="128" width="60" height="18" rx="2"/><rect x="150" y="112" width="40" height="18"/>
<path d="M158 112 L162 50 L170 12 L178 50 L182 112 Z"/><path d="M170 0 C162 14 164 22 170 28 C176 22 178 14 170 0 Z"/>
<path d="M148 126 L120 112 L150 118 Z M192 126 L220 112 L190 118 Z"/></g>
<rect x="400" y="96" width="290" height="50"/><rect x="394" y="92" width="302" height="8"/>
<rect x="404" y="58" width="42" height="40"/><path d="M398 58 L425 26 L452 58 Z"/><rect x="421" y="16" width="8" height="14"/>
<rect x="644" y="58" width="42" height="40"/><path d="M638 58 L665 26 L692 58 Z"/><rect x="661" y="16" width="8" height="14"/>
<path d="M520 96 L545 66 L570 96 Z"/><rect x="522" y="96" width="46" height="50"/>
<rect x="870" y="104" width="110" height="42"/><path d="M880 104 A45 45 0 0 1 970 104 Z"/>
<rect x="922" y="48" width="6" height="14"/><rect x="918" y="54" width="14" height="4"/>
<rect x="858" y="82" width="22" height="64"/><path d="M854 82 L869 56 L884 82 Z"/>
<rect x="970" y="82" width="22" height="64"/><path d="M966 82 L981 56 L996 82 Z"/>
<path d="M1030 142 L1190 142 L1174 158 L1046 158 Z"/><rect x="1150" y="112" width="26" height="30"/><rect x="1154" y="100" width="18" height="14"/>
<rect x="1040" y="124" width="104" height="18"/>
<path d="M1000 146 L1000 90 L1016 90 L1016 146 Z M960 90 L1030 90 L1030 84 L960 84 Z"/>
</g>
<g>
<rect x="1044" y="128" width="22" height="14" fill="#F58220"/><rect x="1068" y="128" width="22" height="14" fill="#F7B733"/><rect x="1092" y="128" width="22" height="14" fill="#2F80ED"/><rect x="1116" y="128" width="22" height="14" fill="#F58220"/>
<rect x="1056" y="114" width="22" height="13" fill="#2F80ED"/><rect x="1080" y="114" width="22" height="13" fill="#F58220"/><rect x="1104" y="114" width="22" height="13" fill="#F7B733"/>
</g>
<path d="M0 150 Q60 140 120 150 T240 150 T360 150 T480 150 T600 150 T720 150 T840 150 T960 150 T1080 150 T1200 150 L1200 170 L0 170 Z" fill="#050F26" opacity=".92"/>
<path d="M0 152 Q60 144 120 152 T240 152 T360 152 T480 152 T600 152 T720 152 T840 152 T960 152 T1080 152 T1200 152" fill="none" stroke="#F7B733" stroke-opacity=".55" stroke-width="2"/>
</svg>"""


def kawung_uri(opacity: float) -> str:
    svg = (
        "<svg xmlns='http://www.w3.org/2000/svg' width='64' height='64' viewBox='0 0 64 64'>"
        f"<g fill='none' stroke='white' stroke-width='1.2' opacity='{opacity}'>"
        "<ellipse cx='32' cy='16' rx='9' ry='15'/><ellipse cx='32' cy='48' rx='9' ry='15'/>"
        "<ellipse cx='16' cy='32' rx='15' ry='9'/><ellipse cx='48' cy='32' rx='15' ry='9'/>"
        f"<circle cx='32' cy='32' r='2.4' fill='white'/></g></svg>"
    )
    return "data:image/svg+xml;utf8," + urllib.parse.quote(svg)


@st.cache_resource(show_spinner=False)
def _ikon_uri(tanda: float) -> str | None:
    """Data-URI ikon wajah Semar dari semar_ikon.webp. `tanda` = waktu ubah berkas agar cache ikut segar."""
    try:
        mime = "image/webp" if IKON_SEMAR.suffix.lower() == ".webp" else "image/png"
        return f"data:{mime};base64," + base64.b64encode(IKON_SEMAR.read_bytes()).decode()
    except Exception:  # noqa: BLE001
        return None


def _ikon_aktif() -> str | None:
    return _ikon_uri(IKON_SEMAR.stat().st_mtime if IKON_SEMAR.exists() else 0.0)


def avatar_semar() -> str:
    """Semar kecil untuk avatar jawaban: wajah dari gambar baru, cadangan: ilustrasi SVG bawaan."""
    return _ikon_aktif() or ("data:image/svg+xml;utf8," + urllib.parse.quote(SEMAR_SVG))


def ikon_semar_html() -> str:
    """Ikon Semar untuk banner dan sidebar (HTML)."""
    uri = _ikon_aktif()
    return f'<img src="{uri}" alt="Semar">' if uri else SEMAR_SVG


# ===========================================================================
# CSS: gradasi biru-laut Bea Cukai -> oranye senja Semarang, emas Semar
# ===========================================================================
CSS = """
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700&family=Playfair+Display:wght@700;800&display=swap');
:root{--navy:#0A1F44;--biru:#1B4F9C;--oranye:#F58220;--emas:#F7B733;--krem:#FFF8EC;--tinta:#1B2440;}
html,body,.stApp,p,li,label,button,input,textarea,h1,h2,h3,h4,h5,h6,[data-testid="stMarkdownContainer"],[data-testid="stChatInput"] *{font-family:'Plus Jakarta Sans','Segoe UI',system-ui,sans-serif;}
[data-testid="stIconMaterial"],.material-symbols-rounded,[class*="material-symbols"]{font-family:'Material Symbols Rounded'!important;}
.stApp{background:
  url("__LATAR_SEMAR__") right 4vw bottom 0/auto min(88vh,135vw) no-repeat,
  radial-gradient(1000px 480px at 100% -10%,rgba(245,130,32,.07),transparent 60%),
  radial-gradient(900px 500px at -10% 30%,rgba(27,79,156,.05),transparent 60%),
  linear-gradient(180deg,#FFFFFF 0%,#FFFFFF 45%,#F3F7FD 100%);color:var(--tinta);}
[data-testid="stHeader"]{background:transparent;}
/* Sembunyikan hanya isi toolbar (menu, Deploy, dsb). Wadah stToolbar JANGAN di-display:none:
   di Streamlit baru tombol "buka sidebar" berada di dalamnya, sehingga ikut hilang. */
[data-testid="stToolbarActions"],[data-testid="stMainMenu"],[data-testid="stAppDeployButton"],.stDeployButton,#MainMenu,footer{display:none!important;}
[data-testid="stToolbar"]{background:transparent!important;}
[data-testid="stExpandSidebarButton"],[data-testid="stSidebarCollapsedControl"]{display:flex!important;visibility:visible!important;}
[data-testid="stExpandSidebarButton"]{background:linear-gradient(135deg,#F58220,#F7B733)!important;border-radius:50%!important;
  box-shadow:0 8px 18px -8px rgba(245,130,32,.9);}
[data-testid="stExpandSidebarButton"],[data-testid="stExpandSidebarButton"] *{color:#1B1204!important;fill:#1B1204!important;}
.block-container{padding-top:1.1rem;padding-bottom:7rem;max-width:1080px;}

/* ---------- HERO ---------- */
.hero{position:relative;overflow:hidden;border-radius:28px;min-height:330px;color:#fff;
  background:linear-gradient(115deg,#0A1F44 0%,#12377A 30%,#1B4F9C 52%,#C9622A 80%,#F58220 100%);
  background-size:220% 220%;animation:geser 14s ease-in-out infinite;
  box-shadow:0 24px 60px -18px rgba(10,31,68,.55);margin-bottom:1.4rem;}
.hero-batik{position:absolute;inset:0;background-image:url("__KAWUNG_HERO__");background-size:64px;}
.hero-cahaya{position:absolute;right:-60px;top:-80px;width:340px;height:340px;border-radius:50%;
  background:radial-gradient(circle,rgba(247,183,51,.55),rgba(247,183,51,0) 65%);filter:blur(4px);animation:denyut 6s ease-in-out infinite;}
.hero-skyline{position:absolute;left:0;right:0;bottom:0;height:150px;opacity:.96;}
.hero-skyline svg{width:100%;height:100%;display:block;}
.hero-isi{position:relative;z-index:2;display:flex;gap:28px;align-items:flex-start;flex-wrap:wrap;padding:34px 38px 0 38px;}
.hero-semar{width:148px;height:148px;flex:0 0 auto;filter:drop-shadow(0 12px 22px rgba(0,0,0,.45));animation:melayang 5s ease-in-out infinite;}
.hero-semar svg,.hero-semar img{width:100%;height:100%;display:block;}
.hero-label{display:inline-block;font-size:.78rem;letter-spacing:.16em;text-transform:uppercase;font-weight:700;
  padding:5px 14px;border-radius:999px;background:rgba(255,255,255,.14);border:1px solid rgba(255,255,255,.28);backdrop-filter:blur(6px);}
.hero-judul{font-family:'Playfair Display',Georgia,serif!important;font-weight:800;font-size:4.2rem;line-height:1.02;margin:.35rem 0 .1rem 0;letter-spacing:.06em;padding:0;
  background:linear-gradient(90deg,#FFF3C4,#F7B733 45%,#FFE29A 70%,#fff);background-size:200% auto;-webkit-background-clip:text;background-clip:text;
  -webkit-text-fill-color:transparent;color:transparent;animation:kilau 6s linear infinite;}
.hero-sub{font-size:1.08rem;margin:.2rem 0 .8rem 0;max-width:560px;color:rgba(255,255,255,.94);}
.hero-pil{display:flex;gap:8px;flex-wrap:wrap;padding-bottom:128px;}
.hero-pil span{font-size:.8rem;font-weight:600;padding:5px 13px;border-radius:999px;background:rgba(7,21,48,.45);
  border:1px solid rgba(255,255,255,.22);backdrop-filter:blur(6px);}

/* ---------- SAMBUTAN & PERTANYAAN CEPAT ---------- */
.sambutan{background:rgba(255,255,255,.78);backdrop-filter:blur(6px);border:1px solid rgba(10,31,68,.08);border-radius:22px;
  padding:1.3rem 1.6rem;margin-bottom:1rem;box-shadow:0 10px 30px -14px rgba(10,31,68,.25);position:relative;overflow:hidden;animation:muncul .6s ease both;}
.sambutan:before{content:"";position:absolute;left:0;top:0;bottom:0;width:6px;background:linear-gradient(180deg,var(--oranye),var(--emas));}
.sambutan h3{font-family:'Playfair Display',Georgia,serif!important;font-size:1.5rem;margin:0 0 .3rem 0;color:var(--navy);}
.sambutan p{margin:0;color:#3A4668;}
.label-cepat{font-weight:700;color:var(--navy);margin:.6rem 0 .3rem 0;font-size:.95rem;}
[data-testid="stMain"] .stButton>button{border-radius:999px;border:1.5px solid rgba(245,130,32,.55);background:#fff;color:var(--navy);
  font-weight:600;padding:.55rem 1rem;width:100%;transition:all .22s ease;box-shadow:0 4px 14px -8px rgba(10,31,68,.35);}
[data-testid="stMain"] .stButton>button:hover{background:linear-gradient(90deg,var(--oranye),var(--emas));border-color:transparent;color:#1B1204;
  transform:translateY(-3px);box-shadow:0 14px 26px -12px rgba(245,130,32,.7);}
[data-testid="stMain"] .stButton>button:active{transform:translateY(0);}

/* ---------- PERCAKAPAN ---------- */
[data-testid="stChatMessage"]{border-radius:22px;padding:1rem 1.25rem;margin-bottom:.9rem;border:1px solid rgba(10,31,68,.07);
  box-shadow:0 10px 28px -16px rgba(10,31,68,.35);animation:muncul .45s ease both;background:#fff;}
[data-testid="stChatMessage"] p,[data-testid="stChatMessage"] li{line-height:1.65;}
[data-testid="stChatMessage"]:has([data-testid="stChatMessageAvatarUser"]){background:linear-gradient(135deg,#0A1F44 0%,#1B4F9C 100%);border:none;}
[data-testid="stChatMessage"]:has([data-testid="stChatMessageAvatarUser"]) p,
[data-testid="stChatMessage"]:has([data-testid="stChatMessageAvatarUser"]) li,
[data-testid="stChatMessage"]:has([data-testid="stChatMessageAvatarUser"]) span{color:#fff!important;}
[data-testid="stChatMessage"]:not(:has([data-testid="stChatMessageAvatarUser"])){border-left:6px solid var(--oranye);
  background:linear-gradient(135deg,#FFFFFF 0%,#FFF6E6 100%);}
[data-testid="stChatMessageAvatarUser"]{background:linear-gradient(135deg,#F58220,#F7B733)!important;}
[data-testid="stChatMessageAvatarAssistant"],[data-testid="stChatMessageAvatarCustom"]{background:transparent!important;}
[data-testid="stChatMessage"] img{border-radius:50%;box-shadow:0 0 0 2px #F7B733;}
.rujuk-baris{display:flex;flex-wrap:wrap;gap:6px;margin-top:.6rem;align-items:center;}
.rujuk-judul{font-size:.76rem;font-weight:700;letter-spacing:.08em;text-transform:uppercase;color:#7A4A21;}
.rujuk{display:inline-flex;gap:6px;align-items:center;font-size:.78rem;padding:4px 11px;border-radius:999px;
  background:linear-gradient(90deg,rgba(27,79,156,.10),rgba(245,130,32,.14));border:1px solid rgba(27,79,156,.22);color:var(--navy)!important;text-decoration:none!important;transition:all .2s;}
.rujuk b{background:linear-gradient(90deg,var(--biru),var(--navy));color:#fff;border-radius:999px;padding:1px 8px;font-size:.72rem;}
a.rujuk:hover{transform:translateY(-2px);box-shadow:0 8px 16px -8px rgba(27,79,156,.6);}

/* ---------- KOTAK TANYA ---------- */
[data-testid="stBottomBlockContainer"],[data-testid="stBottom"]>div{background:linear-gradient(180deg,rgba(255,248,236,0),#FFF8EC 38%)!important;}
[data-testid="stChatInput"]{border-radius:999px!important;border:4px solid transparent!important;
  background:linear-gradient(#fff,#fff) padding-box,linear-gradient(90deg,#1B4F9C,#F58220,#F7B733) border-box!important;
  box-shadow:0 16px 36px -16px rgba(10,31,68,.45);}
[data-testid="stChatInput"] div{background:transparent!important;border:none!important;box-shadow:none!important;}
[data-testid="stChatInput"] textarea{color:var(--tinta)!important;background:transparent!important;}
[data-testid="stChatInput"] textarea::placeholder{color:#7C86A3!important;}
[data-testid="stChatInput"]:focus-within{box-shadow:0 0 0 4px rgba(245,130,32,.25),0 16px 36px -16px rgba(10,31,68,.45);}
[data-testid="stChatInputSubmitButton"]{background:linear-gradient(135deg,var(--oranye),var(--emas))!important;border-radius:50%!important;color:#1B1204!important;}

/* ---------- SIDEBAR ---------- */
[data-testid="stSidebar"]{background:url("__KAWUNG_SIDE__"),linear-gradient(190deg,#0A1F44 0%,#12377A 52%,#8A430E 135%)!important;border-right:none;}
[data-testid="stSidebar"] *{color:#EAF0FF;}
.side-merek{display:flex;align-items:center;gap:12px;margin:.2rem 0 .8rem 0;}
.side-merek .logo{width:54px;height:54px;flex:0 0 auto;filter:drop-shadow(0 6px 12px rgba(0,0,0,.4));}
.side-merek .logo svg,.side-merek .logo img{width:100%;height:100%;display:block;}
.side-merek .nama{font-family:'Playfair Display',Georgia,serif!important;font-weight:800;font-size:1.6rem;letter-spacing:.08em;line-height:1;
  background:linear-gradient(90deg,#FFF3C4,#F7B733);-webkit-background-clip:text;background-clip:text;-webkit-text-fill-color:transparent;}
.side-merek .kecil{font-size:.72rem;opacity:.85;letter-spacing:.04em;}
.stat-grid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin:.4rem 0 .6rem 0;}
.stat{border-radius:16px;padding:12px 12px 10px 12px;background:linear-gradient(145deg,rgba(255,255,255,.16),rgba(255,255,255,.05));
  border:1px solid rgba(255,255,255,.2);backdrop-filter:blur(6px);transition:transform .2s;}
.stat:hover{transform:translateY(-3px);}
.stat .angka{font-size:1.9rem;font-weight:800;line-height:1;color:#FFE29A;}
.stat .ket{font-size:.72rem;opacity:.85;margin-top:3px;}
.kartu-model{border-radius:16px;padding:11px 13px;background:rgba(7,21,48,.42);border:1px solid rgba(255,255,255,.18);font-size:.8rem;margin-bottom:.7rem;}
.kartu-model b{color:#FFE29A;font-size:.92rem;}
.sub-judul{font-size:.72rem;font-weight:700;letter-spacing:.14em;text-transform:uppercase;opacity:.75;margin:.9rem 0 .35rem 0;}
[data-testid="stSidebar"] .stButton>button{border:none;border-radius:14px;font-weight:700;width:100%;
  background:linear-gradient(90deg,#F58220,#F7B733);box-shadow:0 10px 20px -10px rgba(245,130,32,.9);transition:all .2s;}
[data-testid="stSidebar"] .stButton>button *{color:#1B1204!important;}
[data-testid="stSidebar"] .stButton>button:hover{transform:translateY(-2px);filter:brightness(1.07);}
[data-testid="stSidebar"] .stButton>button[kind="secondary"]{background:rgba(255,255,255,.12);box-shadow:none;border:1px solid rgba(255,255,255,.28);}
[data-testid="stSidebar"] .stButton>button[kind="secondary"] *{color:#fff!important;}
.kaki{font-size:.74rem;opacity:.75;line-height:1.5;margin-top:.8rem;}

/* ---------- HERO KOMPAK & TATA LETAK DASHBOARD ---------- */
.hero.kompak{min-height:232px;margin-bottom:1rem;border-radius:24px;}
.hero.kompak .hero-semar{width:104px;height:104px;}
.hero.kompak .hero-isi{padding:24px 32px 0 32px;gap:22px;}
.hero.kompak .hero-judul{font-size:3rem;margin:.2rem 0 0 0;}
.hero.kompak .hero-sub{font-size:.98rem;margin:.1rem 0 .5rem 0;}
.hero.kompak .hero-skyline{height:110px;}
.hero.kompak .hero-pil{padding-bottom:84px;}
[data-testid="stColumn"]:has(.penanda-chat){position:sticky;top:3.4rem;align-self:flex-start;}
[data-testid="stVerticalBlockBorderWrapper"]:has(> div > [data-testid="stVerticalBlock"] .stChatMessage){scrollbar-width:thin;}
[data-testid="stColumn"]:has(.penanda-chat) [data-testid="stChatInput"]{margin-bottom:.6rem;}
.label-perintah{font-weight:700;color:var(--navy);font-size:.9rem;margin:.2rem 0 .4rem 0;}
.kepala-chat{display:flex;flex-direction:column;align-items:flex-start;gap:0;margin-bottom:.5rem;}
.kepala-chat b{font-family:'Playfair Display',Georgia,serif;font-size:1.15rem;color:var(--navy);}
.kepala-chat span{font-size:.76rem;color:#5C6785;}
[data-testid="stExpander"]{border-radius:18px!important;border:1px solid rgba(10,31,68,.09)!important;background:rgba(255,255,255,.7);}
/* ---------- SAKLAR TERSEGMEN ---------- */
[data-testid="stSidebar"] button[data-variant="segmented_control"]{background:rgba(255,255,255,.10)!important;border:1px solid rgba(255,255,255,.25)!important;}
[data-testid="stSidebar"] button[data-variant="segmented_control"] *{color:#EAF0FF!important;}
[data-testid="stSidebar"] button[data-variant="segmented_control"][aria-checked="true"]{background:linear-gradient(90deg,#F58220,#F7B733)!important;border-color:transparent!important;box-shadow:0 8px 16px -8px rgba(245,130,32,.9);}
[data-testid="stSidebar"] button[data-variant="segmented_control"][aria-checked="true"] *{color:#1B1204!important;font-weight:700;}
[data-testid="stMain"] button[data-variant="segmented_control"]{background:#fff!important;border:1px solid rgba(10,31,68,.14)!important;}
[data-testid="stMain"] button[data-variant="segmented_control"] *{color:var(--navy)!important;font-weight:600;}
[data-testid="stMain"] button[data-variant="segmented_control"][aria-checked="true"]{background:linear-gradient(90deg,#0A1F44,#1B4F9C)!important;border-color:transparent!important;}
[data-testid="stMain"] button[data-variant="segmented_control"][aria-checked="true"] *{color:#fff!important;}
/* ---------- KOLOM CHAT YANG DIBUKA LEWAT GAMBAR SEMAR ---------- */
[data-testid="stColumn"]:has(.penanda-chat){animation:geserMasuk .5s cubic-bezier(.2,.8,.2,1) both;}
.kepala-chat{padding-right:104px;}
.st-key-tutup_chat{position:absolute!important;top:0;right:0;width:auto!important;z-index:5;}
.st-key-tutup_chat .stButton>button{width:auto!important;padding:.3rem .95rem!important;font-size:.85rem;}
/* ---------- WADAH SUARA (tak terlihat, hanya membawa skrip) ---------- */
[class*="st-key-bunyi_"]{position:absolute!important;width:1px!important;height:1px!important;overflow:hidden!important;
  opacity:0;pointer-events:none;margin:0!important;padding:0!important;}
/* ---------- ANIMASI ---------- */
@keyframes geserMasuk{from{opacity:0;transform:translateX(34px)}to{opacity:1;transform:translateX(0)}}
@keyframes semarApung{0%,100%{transform:translateY(0)}50%{transform:translateY(-12px)}}
@keyframes semarGelembung{0%{opacity:0;transform:translateY(10px)}4%,86%{opacity:1;transform:none}100%{opacity:0;transform:none;visibility:hidden}}
@keyframes geser{0%{background-position:0% 50%}50%{background-position:100% 50%}100%{background-position:0% 50%}}
@keyframes kilau{to{background-position:200% center}}
@keyframes melayang{0%,100%{transform:translateY(0) rotate(-1.5deg)}50%{transform:translateY(-9px) rotate(1.5deg)}}
@keyframes denyut{0%,100%{opacity:.75;transform:scale(1)}50%{opacity:1;transform:scale(1.12)}}
@keyframes muncul{from{opacity:0;transform:translateY(10px)}to{opacity:1;transform:translateY(0)}}
@media (prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important;}}
@media (max-width:700px){.hero-judul{font-size:3rem}.hero-isi{padding:26px 20px 0 20px}.hero-semar{width:104px;height:104px}.hero-skyline{height:110px}.hero-pil{padding-bottom:110px}}
"""


CSS_NAV = """
.user-kartu{margin:.2rem 0 .6rem 0;padding:.65rem .8rem;border-radius:16px;background:rgba(255,255,255,.1);border:1px solid rgba(255,255,255,.16);}
.user-kartu .uk-nama{font-weight:800;font-size:.95rem;line-height:1.25;color:#fff;}
.user-kartu .uk-sub{font-size:.76rem;line-height:1.35;color:#CFD9F2;}
.user-kartu .uk-admin{margin-left:8px;font-size:.62rem;font-weight:800;letter-spacing:.08em;text-transform:uppercase;padding:2px 8px;border-radius:999px;color:#1B1204;background:linear-gradient(90deg,#F58220,#F7B733);vertical-align:middle;}
.st-key-nav_halaman{margin:.1rem 0 .5rem 0;}
.st-key-nav_halaman .stButton>button{justify-content:flex-start;text-align:left;padding:.62rem .9rem;font-size:.95rem;}
.st-key-nav_halaman .stButton>button[kind="secondary"]{background:rgba(255,255,255,.08);}
.st-key-nav_halaman .stButton>button[kind="secondary"]:hover{background:rgba(255,255,255,.2);}
"""


def padatkan(teks: str) -> str:
    """Hilangkan baris kosong/spasi berlebih supaya tidak dibaca sebagai markdown."""
    return re.sub(r">\s+<", "><", re.sub(r"[ \t]*\n[ \t]*", " ", teks)).strip()


@st.cache_resource(show_spinner=False)
def _uri_latar() -> str:
    """Gambar latar (Semar berseragam, transparan 20%). Ganti dengan latar_semar.png di folder aplikasi bila ingin gambar sendiri."""
    return LATAR.latar_uri(S.BASE_DIR)


def terapkan_tema():
    css = ((CSS + DB.CSS + CSS_NAV + PM.CSS).replace("__KAWUNG_HERO__", kawung_uri(0.11)).replace("__KAWUNG_SIDE__", kawung_uri(0.07))
           .replace("__LATAR_SEMAR__", _uri_latar()))
    st.markdown(f"<style>{re.sub(chr(10) + '+', ' ', css)}</style>", unsafe_allow_html=True)


# ===========================================================================
# SEMAR MELAYANG: gambar di kanan bawah yang berfungsi sebagai tombol pembuka chat
# ===========================================================================
TINGGI_SEMAR = 300   # tinggi gambar melayang di layar (piksel); sebelumnya 250, kini 20% lebih besar

# Tombol Streamlit biasa yang "dikenakan" gambar Semar lewat CSS, sehingga klik = rerun yang andal.
CSS_SEMAR_MELAYANG = """
.block-container{padding-bottom:20rem!important;}
.st-key-semar_fab{position:fixed!important;right:28px;bottom:12px;left:auto!important;top:auto!important;width:auto!important;
  z-index:1000;animation:semarApung 5s ease-in-out infinite;}
.st-key-semar_fab:before{content:"";position:absolute;left:-60%;right:-60%;top:14%;bottom:0;border-radius:50%;z-index:-1;pointer-events:none;
  background:radial-gradient(closest-side,rgba(247,183,51,.55),rgba(245,130,32,.2) 55%,transparent 75%);animation:denyut 4s ease-in-out infinite;}
.st-key-semar_fab button{position:relative;display:block;width:__FW__px!important;height:__FH__px!important;min-height:0!important;
  padding:0!important;margin:0!important;border:none!important;border-radius:0!important;background:transparent!important;box-shadow:none!important;
  transform:none!important;overflow:visible!important;cursor:pointer;line-height:0;}
.st-key-semar_fab button,.st-key-semar_fab button *{font-size:0!important;color:transparent!important;}
.st-key-semar_fab button:before{content:"";position:absolute;inset:0;background:url("__FOTO__") center bottom/contain no-repeat;
  filter:drop-shadow(0 16px 14px rgba(10,31,68,.45)) drop-shadow(0 0 10px rgba(247,183,51,.55));transform-origin:50% 100%;
  transition:transform .3s cubic-bezier(.2,.8,.2,1);}
.st-key-semar_fab button:hover:before{transform:scale(1.07) rotate(-1.5deg);}
.st-key-semar_fab button:active:before{transform:scale(.97);}
.st-key-semar_fab button:focus-visible{outline:3px solid #F7B733!important;outline-offset:6px;border-radius:26px!important;}
.st-key-semar_fab button:after{content:"Tanya SEMAR";position:absolute;right:calc(100% - 4px);top:12%;white-space:nowrap;
  font-size:.86rem!important;font-weight:700;line-height:1;color:#fff!important;padding:11px 17px;border-radius:18px 18px 4px 18px;
  background:linear-gradient(90deg,#0A1F44,#1B4F9C);border:1px solid rgba(247,183,51,.75);
  box-shadow:0 14px 26px -12px rgba(10,31,68,.7);animation:semarGelembung 14s ease .5s both;}
.st-key-semar_fab button:hover:after{animation:none;}
@media (max-width:700px){
  .st-key-semar_fab{right:12px;bottom:8px;}
  .st-key-semar_fab button{width:__FWK__px!important;height:__FHK__px!important;}
  .st-key-semar_fab button:after{display:none;}
}
@media (prefers-reduced-motion:reduce){.st-key-semar_fab:before,.st-key-semar_fab button:after{animation:none!important;}}
"""


# Saat chat terbuka, Semar tetap tampil tetapi transparan (tidak lagi menghilang).
# Diklik lagi -> chat tertutup dan Semar kembali normal.
CSS_SEMAR_TRANSPARAN = """
.st-key-semar_fab{opacity:.3;transition:opacity .35s ease;}
.st-key-semar_fab:hover{opacity:.65;}
.st-key-semar_fab:before{display:none!important;}
.st-key-semar_fab button:after{display:none!important;}
"""


@st.cache_resource(show_spinner=False)
def _muat_gambar_semar(tanda: float) -> tuple[str, float, bool]:
    """Kembalikan (data-URI, lebar/tinggi, berkas_asli). `tanda` = waktu ubah berkas, agar cache ikut segar.

    Gambar dipangkas ke bagian yang tidak transparan lalu dikecilkan supaya ringan dikirim ke peramban.
    Bila berkas tidak ada atau tidak terbaca, dipakai Semar SVG bawaan.
    """
    try:
        from PIL import Image
        im = Image.open(GAMBAR_SEMAR).convert("RGBA")
        kotak = im.getchannel("A").point(lambda v: 255 if v > 8 else 0).getbbox()
        if kotak:
            im = im.crop(kotak)
        im.thumbnail((380, 570), Image.LANCZOS)
        buf = io.BytesIO()
        try:
            im.save(buf, "WEBP", quality=86, method=6)
            mime = "image/webp"
        except Exception:  # noqa: BLE001  (Pillow tanpa WebP)
            buf = io.BytesIO()
            im.save(buf, "PNG", optimize=True)
            mime = "image/png"
        return f"data:{mime};base64,{base64.b64encode(buf.getvalue()).decode()}", im.width / im.height, True
    except Exception:  # noqa: BLE001
        return avatar_semar(), 1.0, False


def _buka_chat() -> None:
    st.session_state.chat_buka = True


def _tutup_chat() -> None:
    st.session_state.chat_buka = False


def tampil_semar_melayang(terbuka: bool = False) -> None:
    """Gambar Cyborg Semar melayang di kanan bawah. Diklik -> kolom chat/perintah terbuka.

    terbuka=True (chat sudah terbuka): gambar tetap ada tetapi transparan; diklik -> chat ditutup.
    """
    ada = GAMBAR_SEMAR.exists()
    uri, rasio, asli = _muat_gambar_semar(GAMBAR_SEMAR.stat().st_mtime if ada else 0.0)
    css = (CSS_SEMAR_MELAYANG.replace("__FOTO__", uri)
           .replace("__FH__", str(TINGGI_SEMAR)).replace("__FW__", str(round(TINGGI_SEMAR * rasio)))
           .replace("__FHK__", str(round(TINGGI_SEMAR * .7))).replace("__FWK__", str(round(TINGGI_SEMAR * .7 * rasio))))
    if terbuka:
        css += CSS_SEMAR_TRANSPARAN
    st.markdown(f"<style>{re.sub(chr(10) + '+', ' ', css)}</style>", unsafe_allow_html=True)
    with st.container(key="semar_fab"):
        st.button("Tutup SEMAR" if terbuka else "Buka SEMAR", key="semar_fab_btn",
                  on_click=_tutup_chat if terbuka else _buka_chat,
                  help="Klik untuk menutup chat" if terbuka else "Klik untuk bertanya atau mengatur dashboard lewat SEMAR")
    if not asli:
        st.sidebar.caption(f"Gambar {GAMBAR_SEMAR.name} tidak ditemukan di folder SEMAR, jadi dipakai gambar Semar bawaan.")


# ===========================================================================
# SUARA SEMAR: teks -> ucapan lewat Web Speech API di peramban
# ===========================================================================
def teks_untuk_suara(teks: str) -> str:
    """Ubah jawaban (markdown) menjadi teks yang enak diucapkan: tanpa tanda markdown, kode rujukan, tautan."""
    t = H.unescape(str(teks or ""))
    t = re.sub(r"```.*?```", " ", t, flags=re.S)
    t = re.sub(r"<[^>]+>", " ", t)
    t = re.sub(r"!\[[^\]]*\]\([^)]*\)", " ", t)                            # gambar markdown
    t = re.sub(r"\[([^\]]+)\]\(https?://[^)]*\)", r"\1", t)                # tautan markdown -> teksnya saja
    t = re.sub(r"https?://\S+", " ", t)                                    # alamat web telanjang
    t = re.sub(r"\[[^\[\]\s]{1,40}(?:\s*[,;]\s*[^\[\]\s]{1,40})*\]", " ", t)   # rujukan [K-001] [W1-2] [Data]
    t = re.sub(r"(?m)^\s{0,3}#{1,6}\s+", "", t)                            # judul markdown
    t = re.sub(r"#(\d+)", r"nomor \1", t)                                  # "#2 dari 6" -> "nomor 2 dari 6"
    t = re.sub(r"\*{1,3}([^*\n]+)\*{1,3}", r"\1", t)                       # tebal/miring
    t = re.sub(r"(?<!\w)_{1,2}([^_\n]+)_{1,2}(?!\w)", r"\1", t)
    t = t.replace("*", " ").replace("`", " ")
    t = re.sub(r"(?<!\w)([+\-−])(\d(?:[\d.,]*\d)?)\s*%",
               lambda m: ("plus " if m.group(1) == "+" else "minus ") + m.group(2) + " persen", t)
    t = re.sub(r"%", " persen", t)

    def _rupiah(m: re.Match) -> str:
        satuan = {"T": "triliun", "M": "miliar", "jt": "juta"}.get((m.group(2) or "").strip(), (m.group(2) or "").strip())
        return f"{m.group(1)} {satuan} rupiah".replace("  ", " ")
    t = re.sub(r"\bRp\.?\s*(-?\d(?:[\d.,]*\d)?)(?:\s*(triliun|miliar|juta|ribu|T|M|jt)\b)?", _rupiah, t)
    t = re.sub(r"\bvs\.?(?=\s)", "dibandingkan dengan", t, flags=re.I)
    t = re.sub(r"\bKab\.\s*", "Kabupaten ", t)
    t = re.sub(r"(?<=\w)\s*–\s*(?=\w)", " sampai ", t)                # Januari–Juni
    t = re.sub(r"\s*—\s*", ", ", t)
    t = re.sub(r"\bSEMAR\b", "Semar", t)                                   # agar tidak dieja huruf demi huruf
    t = re.sub(r"\b(?:ha){2,}h?\b", " ", t, flags=re.I)                   # tawa ("hahaha") tidak diucapkan
    t = t.replace("|", ", ")
    t = re.sub(r"\s*\(([^()]*)\)", r", \1,", t)                            # (keterangan) -> , keterangan,
    t = re.sub(r"[^\w\s.,;:!?'\"%+\-/]", " ", t)                           # emoji dan simbol lain

    baris = []
    for b in t.splitlines():
        b = re.sub(r"^\s*(?:[-+•]|\d{1,2}[.)])\s+", "", b).strip(" \t,;")
        if not b:
            continue
        baris.append(b if b[-1] in ".!?:" else b + ".")
    t = " ".join(baris)
    t = re.sub(r",\s*([.!?;:])", r"\1", t)
    t = re.sub(r"(?:,\s*){2,}", ", ", t)
    t = re.sub(r"\s+([,.!?;:])", r"\1", t)
    t = re.sub(r"\.{2,}", ".", t)
    return re.sub(r"\s+", " ", t).strip()


def pecah_kalimat(teks: str, maks: int = 170, batas: int = MAKS_HURUF_SUARA) -> list[str]:
    """Potong teks menjadi bagian pendek per kalimat. Peramban (terutama Chrome) bisa berhenti
    di tengah jika satu ucapan terlalu panjang, jadi tiap bagian dibuat singkat dan diantrekan."""
    kalimat: list[str] = []
    for k in re.split(r"(?<=[.!?;:])\s+", teks.strip()):
        while len(k) > maks:                                   # kalimat panjang: potong di koma, lalu di spasi
            pos = max(k.rfind(", ", 0, maks), k.rfind(" ", 0, maks))
            pos = pos if pos > 40 else maks
            kalimat.append(k[:pos + 1].strip())
            k = k[pos + 1:].strip()
        if k:
            kalimat.append(k)
    bagian: list[str] = []
    total = 0
    for k in kalimat:
        if total + len(k) > batas and bagian:
            break
        total += len(k) + 1
        if bagian and len(bagian[-1]) + len(k) + 1 <= maks:
            bagian[-1] += " " + k
        else:
            bagian.append(k)
    return bagian


@st.cache_resource
def _status_edge() -> dict:
    return {"gagal_sampai": 0.0, "pesan": "", "pernah_ok": False}


@st.cache_data(show_spinner=False, max_entries=64, ttl=6 * 3600)
def _mp3_edge(teks: str, suara: str, nada: str, laju: str, batas_detik: float) -> str:
    """Buat suara Ardi (edge-tts) -> data-URI mp3. Melempar galat bila gagal (galat tidak disimpan di cache)."""
    import edge_tts

    async def _ambil() -> bytes:
        keluar = bytearray()
        async for p in edge_tts.Communicate(teks, suara, rate=laju, pitch=nada).stream():
            if p["type"] == "audio":
                keluar += p["data"]
        return bytes(keluar)

    data = asyncio.run(asyncio.wait_for(_ambil(), batas_detik))
    if not data:
        raise RuntimeError("edge-tts mengembalikan audio kosong")
    return "data:audio/mpeg;base64," + base64.b64encode(data).decode()


def suara_server(teks: str, batas_detik: float = 20.0) -> str | None:
    """Suara pria Indonesia dari server, atau None bila tidak tersedia (lalu peramban yang bicara).
    Setelah gagal, server tidak dicoba lagi selama 2 menit agar aplikasi tidak lambat saat offline."""
    st_ = _status_edge()
    if not MESIN_EDGE or not teks.strip() or time.time() < st_["gagal_sampai"]:
        return None
    try:
        uri = _mp3_edge(teks, EDGE_SUARA, EDGE_NADA, EDGE_LAJU, batas_detik)
        st_["pernah_ok"], st_["pesan"] = True, ""
        return uri
    except ImportError:
        st_["gagal_sampai"], st_["pesan"] = time.time() + 120, "pustaka edge-tts belum terpasang"
        print("  [suara] pustaka edge-tts belum terpasang (jalankan: python -m pip install edge-tts)")
    except Exception as e:  # noqa: BLE001  (offline, diblokir, waktu habis, dll.)
        st_["gagal_sampai"], st_["pesan"] = time.time() + 120, "tidak bisa terhubung ke server suara (periksa internet)"
        print(f"  [suara] GAGAL membuat suara Ardi: {type(e).__name__}: {e}")
    return None


# Modul JavaScript yang dipasang SEKALI di halaman utama (bukan di iframe), sehingga tetap hidup
# walau Streamlit menggambar ulang halaman. __CFG__ diganti dengan pengaturan JSON.
JS_SUARA = r"""
(function () {
  var W = window, D = document, CFG = __CFG__;
  var lama = W.__semarSuara;
  if (lama && lama.bongkar) { try { lama.bongkar(); } catch (e) {} }
  var TS = W.speechSynthesis;
  var S = { versi: CFG.versi, aktif: true, nomor: 0, antrean: [], audio: null };

  function pilihSuara() {
    var v = [];
    try { v = TS.getVoices() || []; } catch (e) {}
    var kecil = function (x) { return String(x || '').toLowerCase(); };
    if (CFG.suaraNama) {
      var khusus = v.filter(function (x) { return kecil(x.name).indexOf(kecil(CFG.suaraNama)) >= 0; })[0];
      if (khusus) return khusus;
    }
    var id = v.filter(function (x) { return /^id([-_]|$)/i.test(x.lang || '') || /indonesia/i.test(x.name || ''); });
    if (!id.length) return null;
    var pria = id.filter(function (x) { return /\b(ardi|andika|male|pria)\b/i.test(x.name || ''); })[0];
    return pria || id[0];
  }

  S.pilihSuara = pilihSuara;
  S.berhenti = function () {
    S.nomor++; S.antrean = [];
    if (S.audio) { try { S.audio.pause(); } catch (e) {} S.audio = null; }
    if (TS) { try { TS.cancel(); } catch (e) {} }
  };

  // Suara cadangan: bacaan bawaan peramban (Web Speech API).
  function bicaraPeramban(bagian) {
    if (!TS || !S.aktif || !bagian || !bagian.length) return;
    S.berhenti();
    var no = S.nomor, v = pilihSuara();
    var daftar = bagian.map(function (t) {
      var u = new W.SpeechSynthesisUtterance(t);
      if (v) { try { u.voice = v; } catch (e) {} u.lang = v.lang || 'id-ID'; } else { u.lang = 'id-ID'; }
      u.pitch = CFG.nada; u.rate = CFG.laju; u.volume = 1;
      return u;
    });
    S.antrean = daftar;                     // simpan rujukan agar tidak dibersihkan sebelum selesai
    setTimeout(function () {                // jeda singkat setelah cancel(); Chrome kadang menelan ucapan baru
      if (no !== S.nomor) return;
      try { TS.resume(); } catch (e) {}
      daftar.forEach(function (u) { TS.speak(u); });
    }, 80);
  }

  // Suara utama: mp3 pria dari server (audio). Bila gagal diputar, pakai suara peramban.
  S.bicara = function (bagian, audio) {
    if (!S.aktif) return;
    if (!audio) { bicaraPeramban(bagian); return; }
    S.berhenti();
    var no = S.nomor, a = new W.Audio(audio);
    S.audio = a;
    var cadangan = function () { if (no === S.nomor) { S.audio = null; bicaraPeramban(bagian); } };
    a.onerror = cadangan;
    try { var pr = a.play(); if (pr && pr.catch) pr.catch(cadangan); } catch (e) { cadangan(); }
  };

  S.atur = function (aktif) { S.aktif = !!aktif; if (!S.aktif) S.berhenti(); };

  // Klik gambar Semar melayang (buka/tutup) dan tombol "Tutup": sapa langsung saat klik,
  // tanpa menunggu Streamlit menggambar ulang (suara hanya boleh keluar setelah ada klik pengguna).
  S.klik = function (e) {
    var el = e.target && e.target.closest ? e.target.closest('.st-key-semar_fab button, .st-key-tutup_chat button') : null;
    if (!el || !S.aktif) return;
    var buka = !!el.closest('.st-key-semar_fab') && /buka/i.test(el.textContent || '');
    S.bicara(buka ? CFG.sapaBuka : CFG.sapaTutup, buka ? CFG.sapaBukaAudio : CFG.sapaTutupAudio);
  };
  D.addEventListener('click', S.klik, true);

  S.bongkar = function () { D.removeEventListener('click', S.klik, true); S.berhenti(); };
  if (TS) { try { TS.getVoices(); } catch (e) {} }   // memancing peramban memuat daftar suara
  W.__semarSuara = S;
})();
"""

# st.html bisa menjalankan JavaScript langsung di halaman (Streamlit baru). Streamlit lama memakai iframe.
_ST_HTML_JS = "unsafe_allow_javascript" in inspect.signature(st.html).parameters


def _cfg_suara() -> dict:
    cfg = {
        "nada": SUARA_NADA, "laju": SUARA_LAJU, "suaraNama": SUARA_NAMA,
        "sapaBuka": pecah_kalimat(teks_untuk_suara(SAPA_BUKA)),
        "sapaTutup": pecah_kalimat(teks_untuk_suara(SAPA_TUTUP)),
    }
    cfg["sapaBukaAudio"] = suara_server(" ".join(cfg["sapaBuka"]), 10.0)
    cfg["sapaTutupAudio"] = suara_server(" ".join(cfg["sapaTutup"]), 10.0)
    cfg["versi"] = hashlib.md5((JS_SUARA + json.dumps(cfg, sort_keys=True)).encode("utf-8")).hexdigest()[:10]
    return cfg


def _js_aman(obj) -> str:
    """JSON untuk disisipkan di dalam <script>: mencegah penutupan tag lebih awal."""
    return json.dumps(obj).replace("</", "<\\/").replace("<!--", "<\\!--")


def _jalankan_js(kode: str) -> None:
    badan = f"<script>{kode}</script>"
    if _ST_HTML_JS:
        st.html(badan, unsafe_allow_javascript=True)
    else:
        import streamlit.components.v1 as components
        components.html(badan, height=0)


def _skrip_suara(aktif: bool, ucap: list[str] | None = None, audio: str | None = None, nomor: int = 0) -> str:
    cfg = _cfg_suara()
    modul = JS_SUARA.replace("__CFG__", _js_aman(cfg))
    panggil = f"P.__semarSuara.atur({_js_aman(bool(aktif))});"
    if ucap:
        panggil += f"P.__semarSuara.bicara({_js_aman(ucap)},{_js_aman(audio)});"
    return (
        f"/* suara-{nomor} */(function(){{var P=window.frameElement?window.parent:window;try{{"
        f"if(!P.__semarSuara||P.__semarSuara.versi!=={_js_aman(cfg['versi'])}){{"
        f"var s=P.document.createElement('script');s.textContent={_js_aman(modul)};"
        f"P.document.head.appendChild(s);s.remove();}}{panggil}"
        f"}}catch(e){{console.warn('SEMAR suara:',e);}}}})();"
    )


def ucapkan(teks: str) -> None:
    """Antrekan jawaban untuk diucapkan; dibacakan saat render_ucapan() dipanggil."""
    if not st.session_state.get("suara_aktif", True):
        return
    bagian = pecah_kalimat(teks_untuk_suara(teks))
    if bagian:
        with st.spinner("SEMAR menyiapkan suara..."):
            audio = suara_server(" ".join(bagian))
        st.session_state["_ucapan"] = (bagian, audio)


def render_ucapan() -> None:
    """Kirim ucapan yang tertunda ke peramban (sekali saja, lalu dikosongkan)."""
    ucapan = st.session_state.pop("_ucapan", None)
    if not ucapan:
        return
    bagian, audio = ucapan
    st.session_state["_nomor_ucapan"] = st.session_state.get("_nomor_ucapan", 0) + 1
    with st.container(key="bunyi_ucap"):
        _jalankan_js(_skrip_suara(st.session_state.get("suara_aktif", True), bagian, audio, st.session_state["_nomor_ucapan"]))


def pasang_suara(aktif: bool) -> None:
    """Pasang modul suara dan selaraskan status saklarnya (isi tidak berubah = tidak dijalankan ulang)."""
    with st.container(key="bunyi_atur"):
        _jalankan_js(_skrip_suara(aktif))


# Streamlit mengingat keadaan sidebar di peramban: begitu pernah ditutup, pengaturan
# initial_sidebar_state="expanded" tidak lagi dipakai. Skrip ini membuka sidebar sekali
# saja di awal sesi (layar lebar saja; di ponsel Streamlit sengaja menutupnya).
JS_SIDEBAR_AWAL = r"""
(function () {
  var P = window.frameElement ? window.parent : window;
  try {
    if (P.innerWidth <= 768) return;
    var D = P.document, coba = 0;
    var t = P.setInterval(function () {
      coba++;
      var tombol = D.querySelector('[data-testid="stExpandSidebarButton"], [data-testid="stSidebarCollapsedControl"] button');
      if (tombol) { tombol.click(); P.clearInterval(t); return; }   // tombol ini hanya ada bila sidebar tertutup
      if (coba >= 30) P.clearInterval(t);          // menyerah setelah +-4,5 detik
    }, 150);
  } catch (e) { console.warn('SEMAR sidebar:', e); }
})();
"""


# Tombol cadangan "Tampilkan sidebar". Muncul melayang di kiri atas HANYA bila sidebar tertutup
# dan tombol bawaan Streamlit tidak terlihat (versi Streamlit berbeda-beda tempat/penampakan tombolnya).
# Dipasang sekali di halaman induk, jadi tetap ada walau skrip Python berjalan ulang.
JS_TOMBOL_SIDEBAR = r"""
(function () {
  var P = window.frameElement ? window.parent : window;
  try {
    var VERSI = '2';
    if (P.__semarTombolSidebar && P.__semarTombolSidebar.versi === VERSI) return;
    if (P.__semarTombolSidebar) { try { P.__semarTombolSidebar.bersih(); } catch (e) {} }
    var D = P.document;
    var SEL_NATIF = '[data-testid="stExpandSidebarButton"], [data-testid="stSidebarCollapsedControl"] button';

    var gaya = D.createElement('style');
    gaya.id = 'semar-gaya-tombol-sidebar';
    gaya.textContent =
      '#semar-tombol-sidebar{position:fixed;top:14px;left:14px;z-index:999980;width:46px;height:46px;border-radius:50%;' +
      'border:2px solid rgba(255,255,255,.85);cursor:pointer;display:none;align-items:center;justify-content:center;padding:0;' +
      'background:linear-gradient(135deg,#F58220,#F7B733);color:#1B1204;' +
      'box-shadow:0 10px 22px -8px rgba(245,130,32,.95),0 0 0 3px rgba(10,31,68,.12);transition:transform .2s ease,filter .2s ease;}' +
      '#semar-tombol-sidebar.tampak{display:flex;animation:semarTombolMuncul .35s ease both;}' +
      '#semar-tombol-sidebar:hover{transform:translateY(-2px) scale(1.06);filter:brightness(1.07);}' +
      '#semar-tombol-sidebar:active{transform:scale(.95);}' +
      '#semar-tombol-sidebar:focus-visible{outline:3px solid #0A1F44;outline-offset:3px;}' +
      '#semar-tombol-sidebar svg{width:24px;height:24px;display:block;}' +
      '@keyframes semarTombolMuncul{from{opacity:0;transform:translateX(-12px)}to{opacity:1;transform:none}}' +
      '@media (max-width:768px){#semar-tombol-sidebar{top:8px;left:8px;width:42px;height:42px;}' +
      'html.semar-sidebar-tutup .block-container{padding-top:3.8rem!important;}}' +
      '@media (prefers-reduced-motion:reduce){#semar-tombol-sidebar{animation:none!important;transition:none!important;}}';
    D.head.appendChild(gaya);

    var tb = D.createElement('button');
    tb.id = 'semar-tombol-sidebar';
    tb.type = 'button';
    tb.title = 'Tampilkan sidebar';
    tb.setAttribute('aria-label', 'Tampilkan sidebar');
    tb.innerHTML =
      '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
      '<rect x="3" y="4" width="18" height="16" rx="3"></rect><path d="M9 4v16"></path><path d="M13.5 9.5L16 12l-2.5 2.5"></path></svg>';
    D.body.appendChild(tb);

    function natif() {
      var n = D.querySelector(SEL_NATIF);
      if (n) return n;
      // Streamlit baru: cari tombol "open/expand/show sidebar" lewat label aksesibilitasnya.
      var semua = D.querySelectorAll('button[aria-label], button[title]');
      for (var i = 0; i < semua.length; i++) {
        var t = (semua[i].getAttribute('aria-label') || semua[i].getAttribute('title') || '');
        if (semua[i] !== tb && /(open|expand|show|buka|tampilkan).{0,12}(sidebar|side bar|bilah)/i.test(t)) return semua[i];
      }
      return null;
    }

    function tampak(el) {
      if (!el) return false;
      var r = el.getBoundingClientRect(), cs = P.getComputedStyle(el);
      return r.width > 0 && r.height > 0 && cs.visibility !== 'hidden' && cs.display !== 'none' && parseFloat(cs.opacity || '1') > 0.05;
    }

    function sidebarTertutup() {
      var sb = D.querySelector('[data-testid="stSidebar"]');
      if (!sb) return !!natif();                              // sidebar tak ada di DOM: tertutup bila tombol buka bawaan ada
      var ae = sb.getAttribute('aria-expanded');
      if (ae === 'false') return true;
      if (ae === 'true') return false;
      if (natif()) return true;                               // tanpa aria-expanded: tombol buka bawaan hanya ada saat tertutup
      var r = sb.getBoundingClientRect();
      return r.width < 8 || r.right <= 4;
    }

    function perbarui() {
      var tutup = sidebarTertutup();
      D.documentElement.classList.toggle('semar-sidebar-tutup', tutup);
      // Tombol bawaan yang terlihat dipakai apa adanya; tombol cadangan hanya bila bawaannya tak terlihat.
      tb.classList.toggle('tampak', tutup && !tampak(natif()));
    }

    tb.addEventListener('click', function () {
      var n = natif();
      if (n) { n.click(); }
      else {
        // Cadangan terakhir: cari tombol apa pun yang menyebut sidebar.
        /* tidak ada tombol bawaan yang bisa diklik */
      }
      P.setTimeout(perbarui, 120);
      P.setTimeout(perbarui, 450);
    });

    var timer = P.setInterval(perbarui, 400);
    perbarui();

    P.__semarTombolSidebar = {
      versi: VERSI,
      bersih: function () {
        P.clearInterval(timer);
        D.documentElement.classList.remove('semar-sidebar-tutup');
        if (tb.parentNode) tb.parentNode.removeChild(tb);
        if (gaya.parentNode) gaya.parentNode.removeChild(gaya);
      }
    };
  } catch (e) { console.warn('SEMAR tombol sidebar:', e); }
})();
"""


def buka_sidebar_awal() -> None:
    """Buka sidebar sekali di awal sesi, dan pasang tombol cadangan "Tampilkan sidebar".

    Putaran berikutnya tidak menyentuhnya, jadi tombol tutup tetap bebas dipakai."""
    if st.session_state.get("_sidebar_dibuka"):
        return
    st.session_state["_sidebar_dibuka"] = True
    with st.container(key="bunyi_sidebar"):
        _jalankan_js(JS_TOMBOL_SIDEBAR + JS_SIDEBAR_AWAL)


# ===========================================================================
# KOMPONEN TAMPILAN
# ===========================================================================
def tampil_hero(kb: S.BasisPengetahuan, kompak: bool = False):
    st.markdown(padatkan(f"""
<div class="hero{' kompak' if kompak else ''}">
  <div class="hero-batik"></div><div class="hero-cahaya"></div>
  <div class="hero-skyline">{SKYLINE_SVG}</div>
  <div class="hero-isi">
    <div class="hero-semar">{ikon_semar_html()}</div>
    <div class="hero-teks">
      <span class="hero-label">Bea Cukai &middot; Kota Semarang</span>
      <h1 class="hero-judul">SEMAR</h1>
      <p class="hero-sub">Ngemong, nuntun, njawab &mdash; hanya dari sumber yang Anda percaya.</p>
      <div class="hero-pil">
        <span>{len(kb.entri)} baris pengetahuan</span>
        <span>{len(kb.situs)} website</span>
      </div>
    </div>
  </div>
</div>"""), unsafe_allow_html=True)


def lencana_rujukan(daftar: list[str]) -> str:
    if not daftar:
        return ""
    chip = []
    for r in daftar:
        m = re.match(r"^\[(.+?)\]\s+(.*)$", r)
        kode, ket = (m.group(1), m.group(2)) if m else ("", r)
        sumber = ket.split(" - ")[0].strip()
        if sumber.lower().startswith(("http://", "https://")):
            host = urllib.parse.urlparse(sumber).netloc or sumber
            chip.append(f'<a class="rujuk" href="{H.escape(sumber, quote=True)}" target="_blank" rel="noopener noreferrer">'
                        f'<b>{H.escape(kode)}</b>{H.escape(host)}</a>')
        else:
            chip.append(f'<span class="rujuk"><b>{H.escape(kode)}</b>{H.escape(ket)}</span>')
    return f'<div class="rujuk-baris"><span class="rujuk-judul">Rujukan</span>{"".join(chip)}</div>'


def ketik(teks: str):
    """Efek mengetik: jawaban muncul kata demi kata."""
    for bagian in re.split(r"(\s+)", teks):
        yield bagian
        if bagian.strip():
            time.sleep(0.018)


@st.dialog("Isi basis pengetahuan", width="large")
def dialog_basis(kb: S.BasisPengetahuan):
    st.markdown("**Database Pengetahuan**")
    if kb.entri:
        st.dataframe(
            pd.DataFrame([{"ID": d.kode, "Kategori": d.kategori, "Topik": d.judul,
                           "Isi Pengetahuan": d.teks, "Sumber": d.sumber} for d in kb.entri]),
            width="stretch", hide_index=True)
    else:
        st.info("Belum ada baris pengetahuan aktif. Isi sheet 'Pengetahuan' pada Database Pengetahuan.")
    st.markdown("**Website yang boleh dibaca**")
    if kb.situs:
        st.dataframe(
            pd.DataFrame([{"No": s["no"], "Nama": s["nama"], "URL": s["url"],
                           "Potongan teks terbaca": len(kb.cache_web.get(s["url"], (0, []))[1])} for s in kb.situs]),
            width="stretch", hide_index=True)
        st.caption("Angka 0 berarti halaman gagal dibaca. Lihat jendela hitam (Command Prompt) untuk alasannya.")
    else:
        st.info("Belum ada website aktif. Isi sheet 'Website' pada Database Pengetahuan dan set Aktif = Ya.")


# ===========================================================================
# PERSIAPAN AGEN
# ===========================================================================
@st.cache_resource
def kb_bersama() -> S.BasisPengetahuan:
    """Satu basis pengetahuan dipakai bersama agar website tidak dibaca berulang."""
    return S.BasisPengetahuan(S.EXCEL_PATH)


def siapkan_agen() -> S.Semar:
    try:
        agen = S.Semar()
    except SystemExit as e:  # API key belum terbaca
        st.error("API key DeepSeek belum terbaca, jadi SEMAR belum bisa dipakai.")
        st.code(str(e.code), language="text")
        if _online():
            st.info("Isi DEEPSEEK_API_KEY pada Secrets aplikasi (Settings, lalu Secrets), simpan, lalu muat ulang halaman ini.")
        else:
            st.info("Perbaiki file .env, simpan, lalu muat ulang halaman ini (tekan F5).")
        st.stop()
    agen.kb = kb_bersama()
    return agen


terapkan_tema()


# ===========================================================================
# LOGIN: akun per pengguna (NIP + kata sandi), disimpan di database
# ===========================================================================
def _rahasia(nama: str) -> str:
    """Pengaturan rahasia: variabel lingkungan dulu, lalu st.secrets (Streamlit Cloud)."""
    nilai = os.getenv(nama, "")
    if not nilai:
        try:
            nilai = str(st.secrets.get(nama, ""))
        except Exception:  # noqa: BLE001  (tidak ada berkas secrets)
            nilai = ""
    return nilai.strip()


def _online() -> bool:
    """True bila berjalan di server (Streamlit Cloud, atau SEMAR_ONLINE=1), bukan di komputer sendiri."""
    return _rahasia("SEMAR_ONLINE").lower() in ("1", "true", "ya", "yes") or S.BASE_DIR.as_posix().startswith("/mount/src")


@st.cache_resource(show_spinner=False)
def _buat_db():
    return PS.Penyimpanan(_rahasia("DATABASE_URL") or None)


def _database(paksa: bool = False):
    """Database penyimpanan 7 hari, atau None bila belum tersambung (dicoba lagi tiap 60 detik agar halaman tidak melambat).
    paksa=True (dipakai saat menyimpan hasil) mengabaikan jeda itu, supaya satu kegagalan sesaat tidak membuat hasil tak tersimpan."""
    ss = st.session_state
    if not paksa and time.time() < ss.get("pb_db_tunda", 0):
        return None
    try:
        return _buat_db()
    except Exception as e:  # noqa: BLE001
        ss["pb_db_galat"], ss["pb_db_tunda"] = f"{type(e).__name__}: {e}", time.time() + 60
        return None


def _akun():
    db = _database()
    return AK.Akun(db) if db is not None else None


COOKIE_SESI = "semar_sesi"
IDLE_JAM = AK.IDLE_MENIT // 60


def _tulis_cookie(nilai: str | None) -> None:
    """Simpan (atau hapus, bila nilai None) kunci sesi di peramban agar pengguna tetap masuk setelah halaman di-refresh.
    Kunci acak ini hanya bisa dipakai bila sesinya belum lewat batas diam di database. Cookie dibuat Secure di https."""
    umur = 0 if nilai is None else 7 * 86400
    js = ("(function(){var s=location.protocol==='https:'?'; Secure':'';"
          f"document.cookie='{COOKIE_SESI}='+{json.dumps(nilai or '')}+'; Path=/; Max-Age={umur}; SameSite=Lax'+s;}})();")
    try:
        st.html(f"<script>{js}</script>", unsafe_allow_javascript=True)
    except TypeError:                      # Streamlit lama tanpa unsafe_allow_javascript: pakai iframe tersembunyi
        import streamlit.components.v1 as components
        components.html(f"<script>{js.replace('document.cookie', 'window.parent.document.cookie')}</script>", height=0)


def _baca_cookie() -> str:
    try:
        return str(st.context.cookies.get(COOKIE_SESI, "") or "")
    except Exception:  # noqa: BLE001
        return ""


def _akhiri_sesi_login(info: str = "") -> None:
    """Keluar: sesi di database diakhiri, cookie dihapus, dan data sesi layar dikosongkan."""
    ss = st.session_state
    kunci = ss.get("_sesi") or ""
    try:
        akun = _akun()
        if akun is not None and kunci:
            akun.akhiri_sesi(kunci)
    except Exception:  # noqa: BLE001  (sesi di database tetap berakhir sendiri setelah batas diam)
        pass
    ss.clear()
    ss["_hapus_cookie"] = True
    if info:
        ss["_info_login"] = info


def _segarkan_akun() -> None:
    """Tiap 60 detik: pastikan akun masih aktif (akun yang dinonaktifkan atau dihapus admin langsung ditutup), dan catat
    aktivitas sesi. Sesi yang diam lebih dari IDLE_JAM jam berakhir dan pengguna harus masuk lagi."""
    ss = st.session_state
    if time.time() - ss.get("_cek_akun", 0) < AK.SENTUH_DETIK:
        return
    akun, u = _akun(), ss.get("_user")
    if akun is None or u is None:
        return
    try:
        terbaru = akun.masih_berlaku(u["id"])
        if terbaru is not None and not ss.get("_sesi"):
            ss["_sesi"] = akun.buat_sesi(u["id"])
        sesi_ok = terbaru is None or akun.sentuh_sesi(ss.get("_sesi", ""))
    except Exception:  # noqa: BLE001  (database sesaat tidak terjangkau: biarkan sesi berjalan)
        return
    ss["_cek_akun"] = time.time()
    if terbaru is None:
        _akhiri_sesi_login("Akun Anda tidak aktif lagi. Hubungi admin.")
        st.rerun()
    if not sesi_ok:
        _akhiri_sesi_login(f"Sesi berakhir karena tidak ada aktivitas lebih dari {IDLE_JAM} jam. Silakan masuk lagi.")
        st.rerun()
    ss["_user"] = {**u, "peran": terbaru["peran"], "nama": terbaru["nama"],       # peran terbaru (mis. dicabut admin)
                   "whatsapp": terbaru.get("whatsapp") or ""}


def gerbang_login() -> None:
    """Halaman login/daftar sebelum halaman utama. Memakai akun di database (NIP + kata sandi).
    SEMAR_TANPA_LOGIN=1 hanya berlaku di komputer sendiri (bukan di server)."""
    ss = st.session_state
    if _rahasia("SEMAR_TANPA_LOGIN").lower() in ("1", "true", "ya", "yes") and not _online():
        return
    if ss.get("_user"):
        _segarkan_akun()
        if ss.get("_user") and ss.get("_sesi"):
            _tulis_cookie(ss["_sesi"])                       # menjaga cookie tetap ada selama sesi berjalan
        return
    # Peramban di-refresh atau sambungan terputus: pulihkan sesi dari cookie bila belum lewat batas diam
    kunci_cookie = _baca_cookie()
    if kunci_cookie and not ss.get("_pulih_dicoba"):
        ss["_pulih_dicoba"] = True
        akun0 = _akun()
        if akun0 is not None:
            try:
                pulih = akun0.pulihkan_sesi(kunci_cookie)
            except Exception:  # noqa: BLE001  (database sesaat tidak terjangkau: tampilkan halaman masuk)
                pulih, ss["_pulih_dicoba"] = None, False
            if pulih:
                ss["_user"], ss["_sesi"], ss["_cek_akun"] = pulih, kunci_cookie, time.time()
                _tulis_cookie(kunci_cookie)
                return
    if ss.pop("_hapus_cookie", False) or (kunci_cookie and ss.get("_pulih_dicoba")):
        _tulis_cookie(None)                                  # cookie lama tidak berlaku lagi
    st.markdown(padatkan(f"""
<div style="max-width:440px;margin:5vh auto 1rem auto;text-align:center">
  <div style="width:96px;height:96px;margin:0 auto .6rem auto">{ikon_semar_html()}</div>
  <div style="font-family:'Playfair Display',Georgia,serif;font-size:2rem;font-weight:800;color:var(--navy)">SEMAR</div>
  <div style="color:#5C6785;font-size:.9rem">Masuk dengan NIP (Pegawai BC) atau NIK (Pengguna Jasa) dan kata sandi, atau daftar bila belum punya akun.</div>
</div>"""), unsafe_allow_html=True)
    _, tengah, _ = st.columns([1, 1.6, 1])
    with tengah:
        if ss.get("_info_login"):
            st.warning(ss.pop("_info_login"))
        akun = _akun()
        if akun is None:
            st.error("Database akun belum tersambung, jadi login belum bisa dipakai. " + (ss.get("pb_db_galat") or ""))
            if st.button("Coba sambungkan lagi", icon=":material/refresh:"):
                ss["pb_db_tunda"] = 0
                st.rerun()
            st.stop()
        if _online() and akun.db.jenis == "sqlite":
            st.warning("Akun masih disimpan di file lokal server dan akan hilang saat aplikasi restart. "
                       "Admin: isi DATABASE_URL (Postgres/Neon) pada Secrets.")
        tab_masuk, tab_daftar = st.tabs(["Masuk", "Daftar"])
        with tab_masuk:
            with st.form("form_masuk"):
                nip = st.text_input("NIP / NIK", placeholder="NIP 18 digit (Pegawai BC) atau NIK 16 digit (Pengguna Jasa)", max_chars=30)
                sandi = st.text_input("Kata sandi", type="password")
                kirim = st.form_submit_button("Masuk", type="primary", width="stretch")
            if kirim:
                try:
                    pengguna, pesan = akun.masuk(nip, sandi)
                except Exception as e:  # noqa: BLE001
                    pengguna, pesan = None, f"Gagal membaca database akun: {type(e).__name__}."
                if pengguna:
                    ss["_user"], ss["_cek_akun"] = pengguna, time.time()
                    try:
                        ss["_sesi"] = akun.buat_sesi(pengguna["id"])        # tetap masuk setelah refresh, sampai diam 2 jam
                    except Exception:  # noqa: BLE001  (tanpa sesi tersimpan, masuk tetap berhasil untuk tab ini)
                        ss.pop("_sesi", None)
                    st.rerun()
                st.error(pesan)
        with tab_daftar:
            jenis_lbl = st.radio("Daftar sebagai", ["Pegawai BC", "Pengguna Jasa"], horizontal=True, key="daftar_jenis",
                                 help="Pegawai BC: Dashboard, Semar, Pemeriksaan Barang, SEMAR CODE, dan SHIFT KEK (memakai NIP). "
                                      "Pengguna Jasa: hanya chat Semar (memakai NIK).")
            jenis = AK.PERAN_JASA if jenis_lbl == "Pengguna Jasa" else AK.PERAN_PEGAWAI
            label_id, panjang_id = AK.label_id(jenis), AK.PANJANG_NIK if jenis == AK.PERAN_JASA else AK.PANJANG_NIP
            with st.form(f"form_daftar_{jenis}"):
                nama = st.text_input("Nama", placeholder="Nama lengkap")
                nip_d = st.text_input(f"{label_id} ", placeholder=f"{panjang_id} digit (dipakai untuk masuk)", max_chars=30)
                if jenis == AK.PERAN_PEGAWAI:
                    jabatan = st.text_input("Jabatan")
                    satker = st.text_input("Satker", placeholder="Satuan kerja, mis. KPPBC ...")
                    seksi = st.text_input("Seksi")
                else:
                    jabatan = satker = seksi = ""
                wa_d = st.text_input("Nomor WhatsApp", placeholder="mis. 081234567890")
                sandi_d = st.text_input("Kata sandi (minimal 8 karakter)", type="password")
                ulang = st.text_input("Ulangi kata sandi", type="password")
                kirim_d = st.form_submit_button("Daftar", type="primary", width="stretch")
            st.caption("Akun baru aktif setelah disetujui admin.")
            if kirim_d:
                try:
                    ok, pesan, _status = akun.daftar(nama, nip_d, jabatan, satker, seksi, sandi_d, ulang,
                                                     admin_nip=_rahasia("SEMAR_ADMIN_NIP"), online=_online(),
                                                     jenis=jenis, whatsapp=wa_d)
                except Exception as e:  # noqa: BLE001
                    ok, pesan = False, f"Gagal menyimpan akun: {type(e).__name__}."
                (st.success if ok else st.error)(pesan)
    st.stop()


gerbang_login()

# Halaman yang bisa dipilih di sidebar: (nama, ikon)
HALAMAN = [
    ("Dashboard", ":material/space_dashboard:"),
    ("Semar", ":material/forum:"),
    ("Pemeriksaan Barang", ":material/inventory_2:"),
    ("SEMAR CODE", ":material/manage_search:"),
    ("SHIFT KEK", ":material/calendar_month:"),
]
HALAMAN_ADMIN = [("Pengguna", ":material/group:")]


def _peran() -> str | None:
    """Peran akun yang sedang masuk (admin | pegawai | jasa); None bila dipakai tanpa login di komputer sendiri."""
    return (st.session_state.get("_user") or {}).get("peran")


def daftar_halaman() -> list[tuple[str, str]]:
    """Halaman yang boleh dibuka akun ini (tampil di sidebar dan menjadi satu-satunya yang bisa dipilih).
    admin: semua; pegawai: Dashboard, Semar, Pemeriksaan Barang, SEMAR CODE, SHIFT KEK; jasa: Semar. Peran tak dikenal diperlakukan seperti jasa."""
    u = st.session_state.get("_user")
    if not u:                                                   # komputer sendiri tanpa login
        return list(HALAMAN)
    boleh = AK.HALAMAN_PERAN.get(u.get("peran"), AK.HALAMAN_PERAN[AK.PERAN_JASA])
    return [h for h in HALAMAN + HALAMAN_ADMIN if h[0] in boleh]


def _pindah_halaman(nama: str) -> None:
    st.session_state["mode"] = nama


TINGGI_CHAT = 600
CONTOH_PERINTAH = [
    "Tampilkan penindakan",
    "Fokus Kendal dan Demak",
    "Bandingkan 2026 dengan 2025",
    "Tampilkan peringkat wilayah",
    "Triwulan 2 tahun 2025",
    "Reset dashboard",
]
LABEL_METRIK = {"Penerimaan negara": "penerimaan", "Penindakan pengawasan": "penindakan"}
LABEL_GRAFIK = {"Tren bulanan": "tren", "Komposisi jenis": "komposisi", "Peringkat wilayah": "peringkat"}


@st.cache_resource
def data_bersama() -> DB.DataDashboard:
    return DB.DataDashboard(DATA_PATH)


# ---------------------------------------------------------------------------
# Kondisi dashboard <-> widget manual (kondisi = sumber kebenaran tunggal)
# ---------------------------------------------------------------------------
def sinkron_widget(k: DB.Kondisi) -> None:
    s = st.session_state
    s["w_metrik"] = "Penerimaan negara" if k.metrik == "penerimaan" else "Penindakan pengawasan"
    s["w_tahun"] = k.tahun
    s["w_banding"] = k.banding if k.banding else "Tanpa perbandingan"
    s["w_bulan_awal"] = k.bulan_awal
    s["w_bulan_akhir"] = k.bulan_akhir
    s["w_wilayah"] = list(k.wilayah)
    for m in ("penerimaan", "penindakan"):
        s[f"w_jenis_{m}"] = list(k.jenis) if k.metrik == m else []
    s["w_grafik"] = next(a for a, b in LABEL_GRAFIK.items() if b == k.grafik)


def dari_widget(data: DB.DataDashboard) -> None:
    s = st.session_state
    lama: DB.Kondisi = s.kondisi
    metrik = LABEL_METRIK.get(s.get("w_metrik"), lama.metrik)
    tahun_ok = data.tahun_ada(metrik) or data.tahun_ada()
    tahun = s.get("w_tahun", lama.tahun)
    if tahun not in tahun_ok and tahun_ok:
        tahun = max(tahun_ok)
    banding = s.get("w_banding")
    banding = banding if isinstance(banding, int) and banding in tahun_ok and banding != tahun else None
    awal = s.get("w_bulan_awal", lama.bulan_awal)
    akhir = s.get("w_bulan_akhir", lama.bulan_akhir)
    if awal > akhir:
        awal, akhir = akhir, awal
    bulan_diubah = (awal, akhir) != (lama.bulan_awal, lama.bulan_akhir)
    manual = True if bulan_diubah else lama.bulan_manual
    if tahun != lama.tahun and not manual:          # ganti tahun tanpa menyentuh bulan: ikuti data tahun itu
        awal, akhir = 1, data.bulan_terakhir(metrik, tahun)
    s.kondisi = DB.Kondisi(
        metrik=metrik, tahun=tahun, banding=banding, bulan_awal=awal, bulan_akhir=akhir,
        wilayah=list(s.get("w_wilayah", [])), jenis=list(s.get(f"w_jenis_{metrik}", [])),
        grafik=LABEL_GRAFIK.get(s.get("w_grafik"), lama.grafik),
        bulan_manual=manual)


# ---------------------------------------------------------------------------
# Persiapan
# ---------------------------------------------------------------------------
@st.cache_resource
def kb_bersama() -> S.BasisPengetahuan:
    """Satu basis pengetahuan dipakai bersama agar website tidak dibaca berulang."""
    return S.BasisPengetahuan(S.EXCEL_PATH)


def siapkan_agen() -> S.Semar:
    try:
        agen = S.Semar()
    except SystemExit as e:  # API key belum terbaca
        st.error("API key DeepSeek belum terbaca, jadi SEMAR belum bisa dipakai.")
        st.code(str(e.code), language="text")
        if _online():
            st.info("Isi DEEPSEEK_API_KEY pada Secrets aplikasi (Settings, lalu Secrets), simpan, lalu muat ulang halaman ini.")
        else:
            st.info("Perbaiki file .env, simpan, lalu muat ulang halaman ini (tekan F5).")
        st.stop()
    agen.kb = kb_bersama()
    return agen


if "agen" not in st.session_state:
    st.session_state.agen = siapkan_agen()
    st.session_state.pesan = []
    st.session_state.siap = False
    st.session_state.dash_lanjutan = False
    st.session_state.setdefault("mode", "Dashboard")
st.session_state.setdefault("chat_buka", False)    # kolom chat tertutup saat aplikasi dibuka

if "_mode_baru" in st.session_state:          # perpindahan mode diminta pada run sebelumnya
    st.session_state["mode"] = st.session_state.pop("_mode_baru")
st.session_state.setdefault("mode", "Dashboard")
_halaman_ok = [h[0] for h in daftar_halaman()]
if st.session_state["mode"] not in _halaman_ok:     # nama lama "Percakapan", atau halaman yang tidak boleh dibuka akun ini
    st.session_state["mode"] = "Semar" if (st.session_state["mode"] == "Percakapan" and "Semar" in _halaman_ok) else _halaman_ok[0]

agen: S.Semar = st.session_state.agen
kb = agen.kb
data = data_bersama()
data.muat()

if not st.session_state.siap:
    with st.spinner("Memuat Database Pengetahuan dan website..."):
        try:
            kb.segarkan(paksa=True)
            st.session_state.siap = True
        except Exception as e:  # noqa: BLE001
            st.error(f"Gagal memuat Database Pengetahuan: {e}")
            st.stop()

if "kondisi" not in st.session_state:
    st.session_state.kondisi = DB.kondisi_awal(data)
else:                                           # data Excel bisa berubah: pastikan filter masih sah
    k_ = st.session_state.kondisi
    th_ = data.tahun_ada(k_.metrik) or data.tahun_ada()
    if th_ and k_.tahun not in th_:
        st.session_state.kondisi = DB.kondisi_awal(data)


# ===========================================================================
# SIDEBAR
# ===========================================================================
with st.sidebar:
    st.markdown(padatkan(f"""
<div class="side-merek"><div class="logo">{ikon_semar_html()}</div>
<div><div class="nama">SEMAR</div><div class="kecil">Pamong informasi</div></div></div>
<div class="stat-grid">
  <div class="stat"><div class="angka">{len(kb.entri)}</div><div class="ket">baris pengetahuan</div></div>
  <div class="stat"><div class="angka">{len(kb.situs)}</div><div class="ket">website aktif</div></div>
</div>
"""), unsafe_allow_html=True)

    _u = st.session_state.get("_user")
    if _u:
        _lencana = {"admin": "admin", "jasa": "pengguna jasa"}.get(_u["peran"], "")
        _sub = [H.escape(_u["jabatan"])] if _u.get("jabatan") else []
        _unit = " &middot; ".join(H.escape(y) for y in (_u.get("seksi"), _u.get("satker")) if y)
        if _unit:
            _sub.append(_unit)
        st.markdown(
            f'<div class="user-kartu"><div class="uk-nama">{H.escape(_u["nama"])}'
            f'{f"<span class=uk-admin>{_lencana}</span>" if _lencana else ""}</div>'
            + "".join(f'<div class="uk-sub">{x}</div>' for x in _sub) + '</div>', unsafe_allow_html=True)
        if not _u.get("whatsapp"):
            st.warning("Nomor WhatsApp belum diisi.", icon=":material/call:")
    st.markdown('<div class="sub-judul">Halaman</div>', unsafe_allow_html=True)
    mode = st.session_state["mode"]
    with st.container(key="nav_halaman"):
        for _nama, _ikon in daftar_halaman():
            st.button(_nama, key=f"nav_{_nama}", icon=_ikon, width="stretch",
                      type="primary" if _nama == mode else "secondary",
                      on_click=_pindah_halaman, args=(_nama,))
    st.markdown('<div class="sub-judul">Pengaturan</div>', unsafe_allow_html=True)
    efek_ketik = st.toggle("Efek mengetik", value=True)
    suara_aktif = st.toggle("Suara SEMAR", value=True, key="suara_aktif",
                            help="SEMAR membacakan jawaban dan menyapa saat gambar Semar diklik. "
                                 "Matikan untuk menghentikan suara seketika.")
    if suara_aktif:
        _st = _status_edge()
        # Keterangan jenis suara disembunyikan; hanya masalah (bila ada) yang tetap ditampilkan.
        if MESIN_EDGE and _st["pesan"]:
            st.caption(f"Suara pria (Ardi) belum bisa dipakai: {_st['pesan']}. Sementara dipakai suara bawaan peramban.")

    st.markdown('<div class="sub-judul">Aksi</div>', unsafe_allow_html=True)
    if st.button("Muat ulang Database Pengetahuan dan website", width="stretch"):
        with st.spinner("Membaca ulang..."):
            kb.segarkan(paksa=True)
            data.muat(paksa=True)
        st.rerun()
    if st.button("Lihat isi basis pengetahuan", width="stretch", type="secondary"):
        dialog_basis(kb)
    if st.button("Hapus percakapan", width="stretch", type="secondary"):
        agen.riwayat.clear()
        st.session_state.pesan = []
        st.session_state.dash_lanjutan = False
        st.rerun()
    if st.session_state.get("_user"):
        st.button("Nomor WhatsApp", width="stretch", type="secondary", icon=":material/call:", key="pb_wa",
                  on_click=lambda: st.session_state.__setitem__("_dialog_wa", True))
        st.button("Ganti kata sandi", width="stretch", type="secondary", icon=":material/key:", key="pb_ganti_sandi",
                  on_click=lambda: st.session_state.__setitem__("_dialog_sandi", True))
        st.button("Keluar", width="stretch", type="secondary", icon=":material/logout:", key="pb_keluar",
                  on_click=_akhiri_sesi_login)


AVATAR_SEMAR = avatar_semar()


# ===========================================================================
# LOGIKA JAWABAN: perintah dashboard ATAU pertanyaan basis pengetahuan
# ===========================================================================
def jawab_gabungan(pertanyaan: str) -> tuple[str, list[str], bool]:
    s = st.session_state
    if _peran() == AK.PERAN_JASA:        # Pengguna Jasa: tanpa akses dashboard, jadi tidak ada perintah dashboard; hanya basis pengetahuan
        jawaban, rujukan = agen.jawab(pertanyaan)
        return jawaban, rujukan, False
    niat = DB.pahami(pertanyaan, data, s.kondisi, klien=agen.klien, model=S.MODEL,
                     extra_body=S.EXTRA_BODY, lanjutan=s.dash_lanjutan)
    if niat is None:                                   # bukan perintah dashboard -> basis pengetahuan
        s.dash_lanjutan = False
        jawaban, rujukan = agen.jawab(pertanyaan)
        return jawaban, rujukan, False
    s.dash_lanjutan = True
    if niat.bantuan:
        agen._simpan(pertanyaan, DB.TEKS_BANTUAN)
        return DB.TEKS_BANTUAN, [], False
    k, cat = DB.terapkan(s.kondisi, niat, data)
    s.kondisi = k
    jawaban = DB.jelaskan(k, DB.ringkas(k, data), data, cat, niat)
    agen._simpan(pertanyaan, jawaban)
    lembar = "Penerimaan" if k.metrik == "penerimaan" else "Penindakan"
    return jawaban, [f"[Data] {data.path.name} - sheet {lembar}"], True


def tampil_riwayat() -> None:
    for m in st.session_state.pesan:
        with st.chat_message(m["role"], avatar=AVATAR_SEMAR if m["role"] == "assistant" else None):
            st.markdown(m["content"])
            if m.get("rujukan"):
                st.markdown(lencana_rujukan(m["rujukan"]), unsafe_allow_html=True)


def proses(pertanyaan: str) -> bool:
    """Tampilkan pertanyaan + jawaban (dipanggil di dalam wadah yang sesuai). True bila dashboard berubah."""
    st.session_state.pesan.append({"role": "user", "content": pertanyaan})
    with st.chat_message("user"):
        st.markdown(pertanyaan)
    with st.chat_message("assistant", avatar=AVATAR_SEMAR):
        galat = False
        with st.spinner("SEMAR sedang menelusuri sumber..."):
            try:
                jawaban, rujukan, dash_baru = jawab_gabungan(pertanyaan)
            except Exception as e:  # noqa: BLE001
                jawaban, rujukan, dash_baru = f"Terjadi kesalahan saat menghubungi DeepSeek: {e}", [], False
                galat = True
        if not galat:                                   # pesan galat teknis tidak dibacakan
            ucapkan(jawaban)
            if not (dash_baru and mode == "Semar"):
                render_ucapan()                         # mulai bicara bersamaan dengan efek mengetik
            # (tampilan Percakapan + perintah dashboard: layar diulang dulu; ucapan menyusul di akhir skrip)
        if efek_ketik and not dash_baru:
            st.write_stream(ketik(jawaban))
        else:
            st.markdown(jawaban)
        if rujukan:
            st.markdown(lencana_rujukan(rujukan), unsafe_allow_html=True)
    st.session_state.pesan.append({"role": "assistant", "content": jawaban, "rujukan": rujukan})
    return dash_baru


def tombol_cepat(daftar: list[str], kolom: int, awalan: str, awali: str = "") -> None:
    for baris in range(0, len(daftar), kolom):
        for kol, t in zip(st.columns(kolom), daftar[baris:baris + kolom]):
            label = t if len(t) <= 34 else t[:31] + "..."
            if kol.button(label, key=f"{awalan}_{baris}_{t}", width="stretch"):
                st.session_state.tanya_cepat = f"{awali}{t}"
                st.rerun()


# ===========================================================================
# TAMPILAN DASHBOARD (kolom kiri)
# ===========================================================================
def tampil_dashboard(lebar: bool = False) -> None:
    k: DB.Kondisi = st.session_state.kondisi
    sinkron_widget(k)
    r = DB.ringkas(k, data)
    st.markdown(DB.html_judul(k, data), unsafe_allow_html=True)
    for g in data.galat:
        st.warning(g)
    if not data.ada_data:
        st.info("Data dashboard belum ada. Pastikan file **data_dashboard_semar.xlsx** berada satu folder "
                "dengan aplikasi, lalu tekan *Muat ulang Database Pengetahuan dan website*.")
        return
    st.markdown(DB.html_kpi(k, r), unsafe_allow_html=True)

    def grafik() -> None:
        st.segmented_control("Grafik", list(LABEL_GRAFIK), key="w_grafik", on_change=dari_widget, args=(data,),
                             label_visibility="collapsed")
        st.markdown(DB.html_grafik(k, r), unsafe_allow_html=True)

    if lebar:                                       # dashboard penuh: peta di kiri, grafik di kanan
        kol_peta, kol_grafik = st.columns([5, 6], gap="large")
        kol_peta.markdown(DB.html_peta(k, r), unsafe_allow_html=True)
        with kol_grafik:
            grafik()
    else:                                           # berbagi ruang dengan chat: ditumpuk ke bawah
        st.markdown(DB.html_peta(k, r), unsafe_allow_html=True)
        grafik()

    with st.expander("Atur manual (tanpa chat)"):
        th = data.tahun_ada(k.metrik) or data.tahun_ada()
        c1, c2, c3 = st.columns(3)
        c1.segmented_control("Data", list(LABEL_METRIK), key="w_metrik", on_change=dari_widget, args=(data,))
        c2.selectbox("Tahun", th, key="w_tahun", on_change=dari_widget, args=(data,))
        c3.selectbox("Bandingkan dengan", ["Tanpa perbandingan"] + [t for t in th if t != k.tahun],
                     key="w_banding", on_change=dari_widget, args=(data,))
        c6, c7 = st.columns(2)
        c6.selectbox("Dari bulan", list(range(1, 13)), key="w_bulan_awal", format_func=lambda i: DB.BULAN[i - 1],
                     on_change=dari_widget, args=(data,))
        c7.selectbox("Sampai bulan", list(range(1, 13)), key="w_bulan_akhir", format_func=lambda i: DB.BULAN[i - 1],
                     on_change=dari_widget, args=(data,))
        c4, c5 = st.columns(2)
        c4.multiselect("Wilayah (kosong = semua)", DB.WILAYAH, key="w_wilayah", on_change=dari_widget, args=(data,))
        c5.multiselect("Jenis (kosong = semua)", data.jenis_ada(k.metrik), key=f"w_jenis_{k.metrik}",
                       on_change=dari_widget, args=(data,))
        if st.button("Kembalikan ke pengaturan awal", key="w_reset"):
            st.session_state.kondisi = DB.kondisi_awal(data)
            st.rerun()


# ===========================================================================
# HALAMAN 3: PEMERIKSAAN BARANG (OCR + AI)
# ===========================================================================
TIPE_GAMBAR = ["png", "jpg", "jpeg", "webp", "bmp", "tif", "tiff"]
TIPE_LAINNYA = TIPE_GAMBAR + ["gif", "heic", "heif", "pdf", "doc", "docx", "xls", "xlsx", "csv", "txt", "zip"]
SLOT_INFO = {                # satu entri = satu kolom pada tabel batch
    "dokumen": dict(judul="File/Foto Dokumen BC", tipe=["pdf"] + TIPE_GAMBAR,
                    sub="BC, packing list, invoice, pelengkap, foto label, foto barang (dokumen BC wajib)"),
    "lainnya": dict(judul="File/Foto Lainnya", tipe=TIPE_LAINNYA, sub="Hanya disimpan, tidak dibaca SEMAR"),
}
LEBAR_GRID = [1.15, 4.4, 4.4]               # kolom "Batch" + dua kolom berkas
BATCH_AWAL = 2                              # jumlah baris kosong saat halaman dibuka
MAKS_BARIS_BATCH = 20
# Dialog yang memuat ulang halaman saat ditutup (Streamlit lama tidak mendukung argumen ini)
_KW_DIALOG = {"on_dismiss": "rerun"} if "on_dismiss" in inspect.signature(st.dialog).parameters else {}


def tampil_hero_periksa(sub: str = "Pemeriksaan") -> None:
    if sub == "SHIFT KEK":
        label, judul = "Bea Cukai &middot; Jadwal shift bulanan", "SHIFT KEK"
        uraian = ("Isi periode, daftar pegawai, dan request masing-masing (libur Sabtu-Minggu, libur tanggal tertentu, cuti, dan lainnya). "
                  "SEMAR membagi shift P, M1, dan M2 secara adil dalam sheet seperti contoh.")
        pil = "<span>Request tiap pegawai</span><span>Pembagian shift otomatis</span><span>Sheet siap cetak dan Excel</span>"
    elif sub == "SEMAR CODE":
        label, judul = "Bea Cukai &middot; Klasifikasi barang (HS Code)", "SEMAR CODE"
        uraian = ("Foto barang dan label, tulis keterangan. SEMAR menalar klasifikasi menurut KUMHS dengan rujukan BTKI, Catatan, "
                  "Penjelasan, yurisprudensi, dan preseden internal BC, lengkap dengan tarif dan regulasinya.")
        pil = "<span>Identifikasi barang</span><span>Analisis klasifikasi</span><span>Kesimpulan, tarif, dan regulasi</span>"
    elif sub == "Pembagian Tim":
        label, judul = "Bea Cukai &middot; Pembagian tugas pemeriksaan", "PEMBAGIAN TIM"
        uraian = ("Unggah, foto, atau tempel screenshot daftar dokumen. SEMAR menghitung dokumen per perusahaan "
                  "(BC25, BC27, BC41, BC261, BC262) lalu membaginya untuk dua tim.")
        pil = "<span>Unggah, kamera, atau tempel</span><span>Pilih 1 sampai 4 tim</span><span>Cetak dan kirim ke WhatsApp</span>"
    else:
        label, judul = "Bea Cukai &middot; OCR dan SEMAR untuk pemeriksa", "PEMERIKSAAN BARANG"
        uraian = ("Satu baris untuk satu pemeriksaan. Isi beberapa batch sekaligus; SEMAR membaca (OCR) dan menyusun "
                  "satu baris sheet untuk tiap batch.")
        pil = "<span>OCR dokumen</span><span>SEMAR membaca foto barang</span><span>Sheet layar penuh</span>"
    st.markdown(padatkan(f"""
<div class="hero kompak">
  <div class="hero-batik"></div><div class="hero-cahaya"></div>
  <div class="hero-skyline">{SKYLINE_SVG}</div>
  <div class="hero-isi">
    <div class="hero-semar">{ikon_semar_html()}</div>
    <div class="hero-teks">
      <span class="hero-label">{label}</span>
      <h1 class="hero-judul panjang">{judul}</h1>
      <p class="hero-sub">{uraian}</p>
      <div class="hero-pil">{pil}</div>
    </div>
  </div>
</div>"""), unsafe_allow_html=True)


def _selaraskan_nama_berkas(r: dict, nomor_lama: str) -> None:
    """Nomor pendaftaran pada baris berubah (dikoreksi): awalan nama file dokumentasinya ikut diganti, di database dan di sheet."""
    nomor_baru = PM.nilai_tampil(r, "no_dok")
    if nomor_baru == nomor_lama:
        return
    db = _database() if r.get("id", 0) > 0 else None
    for f in r.get("berkas") or []:
        nama = PS.ganti_nomor_nama(f.get("nama", ""), nomor_lama, nomor_baru)
        if nama == f.get("nama"):
            continue
        if db is not None:
            try:
                db.ubah_nama_berkas(f["id"], nama)
            except Exception as e:  # noqa: BLE001
                st.session_state["pb_db_galat"] = f"{type(e).__name__}: {e}"
                continue
        f["nama"] = nama


def _simpan_baris(r: dict) -> None:
    """Simpan perubahan satu baris ke database (baris yang tidak punya id database dilewati)."""
    if r.get("id", 0) <= 0:
        return
    db = _database()
    if db is None:
        return
    try:
        db.perbarui_baris(r["id"], PS.baris_ke_json(r))
    except Exception as e:  # noqa: BLE001
        st.session_state["pb_db_galat"] = f"{type(e).__name__}: {e}"
        st.toast("Perubahan belum tersimpan ke database.", icon=":material/warning:")


def _pemilik_sheet() -> str | None:
    """Siapa yang datanya boleh dilihat di sheet: None = semua (admin, atau dipakai tanpa login di komputer sendiri);
    selain itu NIP akun yang sedang masuk (hanya baris buatannya sendiri). Di server tanpa akun yang sah: tidak ada data."""
    u = st.session_state.get("_user")
    if not u:
        return "" if _online() else None
    return None if u.get("peran") == "admin" else str(u.get("nip") or "")


def _muat_riwayat() -> bool:
    """Muat baris dan file dokumentasi 7 hari terakhir dari database (sekali per sesi). Pegawai hanya memuat baris buatannya
    sendiri; admin memuat semuanya. Mengembalikan True bila berhasil. Gagal: alasannya ditampilkan di halaman, bukan sunyi."""
    ss = st.session_state
    db = _database(paksa=True)
    if db is None:
        ss["pb_muat_galat"] = ss.get("pb_db_galat") or "database belum tersambung"
        return False
    try:
        try:
            db.bersihkan()                                     # gagal membersihkan tidak boleh menggagalkan pemuatan
        except Exception:  # noqa: BLE001
            pass
        data = db.muat_baris(_pemilik_sheet())
        meta = db.meta_berkas([r["id"] for r in data])
    except Exception as e:  # noqa: BLE001
        ss["pb_muat_galat"] = f"{type(e).__name__}: {str(e)[:200]}"
        return False
    baris, rusak = [], 0
    for r in data:
        try:
            baris.append(PS.baris_dari_json(r["isi"], r["id"], meta.get(r["id"], [])))
        except Exception:  # noqa: BLE001
            rusak += 1
    sementara = [r for r in ss.get("pb_baris", []) if r.get("id", 0) < 0]       # baris yang belum sempat masuk database
    ss.pb_baris = baris + sementara
    ss.pop("pb_muat_galat", None)
    ss["pb_muat_rusak"] = rusak
    return True


_AWAL_PERINGATAN_TUNDA = "Baris dan foto dokumentasi ini TIDAK tersimpan di database"


def _kirim_tertunda() -> None:
    """Baris yang gagal masuk database saat dibuat (id negatif) dicoba disimpan lagi, lengkap dengan file dokumentasinya."""
    ss = st.session_state
    tunda = ss.get("pb_tunda_simpan") or {}
    if not tunda or time.time() < ss.get("pb_tunda_coba", 0):
        return
    ss["pb_tunda_coba"] = time.time() + 20
    db = _database(paksa=True)
    if db is None:
        return
    pemilik = str((ss.get("_user") or {}).get("nip") or "")
    for id_lama, (daftar, nomor) in list(tunda.items()):
        baris = next((r for r in ss.pb_baris if r.get("id") == id_lama), None)
        if baris is None:
            tunda.pop(id_lama, None)
            continue
        asli = list(baris.get("peringatan", []))
        baris["peringatan"] = [x for x in asli if not x.startswith(_AWAL_PERINGATAN_TUNDA)]
        try:
            baru_id = db.simpan_baris(PS.baris_ke_json(baris), pemilik=pemilik)
        except Exception as e:  # noqa: BLE001
            baris["peringatan"] = asli
            ss["pb_db_galat"] = f"{type(e).__name__}: {str(e)[:160]}"
            return
        berkas, w = PS.simpan_berkas_baris(db, baru_id, daftar, nomor=nomor)
        baris["peringatan"] = baris["peringatan"] + w
        baris["id"], baris["berkas"] = baru_id, berkas
        if w:
            db.perbarui_baris(baru_id, PS.baris_ke_json(baris))
        if ss.get("pb_pilih") == id_lama:
            ss.pb_pilih = baru_id
        tunda.pop(id_lama, None)
        st.toast("Baris yang tertunda sudah tersimpan ke database.", icon=":material/cloud_done:")


def _init_periksa() -> None:
    ss = st.session_state
    ss.setdefault("pb_baris", [])
    _u = ss.get("_user") or {}
    kunci_muat = f"{_u.get('nip', '')}|{_u.get('peran', '')}"
    if ss.get("pb_dimuat") != kunci_muat and time.time() >= ss.get("pb_muat_tunda", 0):
        if ss.get("pb_dimuat"):                         # ganti akun atau peran berubah (mis. admin dicabut)
            ss.pb_baris = []
        if _muat_riwayat():
            ss.pb_dimuat = kunci_muat
        else:                                           # gagal: dicoba lagi 15 detik kemudian, alasannya tampil di halaman
            ss.pb_dimuat, ss["pb_muat_tunda"] = "", time.time() + 15
    _kirim_tertunda()
    ss.setdefault("pb_seq", 0)
    ss.setdefault("pb_uid", 0)                        # nomor unik baris, dipakai sebagai kunci widget
    ss.setdefault("pb_antrean", [])                   # baris tabel batch: [{"uid", "no"}]
    ss.setdefault("pb_kamera", {})                    # foto kamera per sel: {(uid, kolom): [{"nama", "data"}]}
    ss.setdefault("pb_kamver", 0)
    ss.setdefault("pb_galat", {})                     # pesan gagal per baris tabel: {uid: pesan}
    if not ss.pb_antrean:
        for _ in range(BATCH_AWAL):
            _tambah_batch()


def _tambah_batch() -> None:
    ss = st.session_state
    ss.pop("pb_ringkasan", None)
    ss.pb_uid += 1
    ss.pb_antrean.append({"uid": ss.pb_uid, "no": max((b["no"] for b in ss.pb_antrean), default=0) + 1})


def _buang_batch(uid: int) -> None:
    """Hapus satu baris tabel beserta foto kameranya. Tabel tidak pernah dibiarkan tanpa baris."""
    ss = st.session_state
    ss.pb_antrean = [b for b in ss.pb_antrean if b["uid"] != uid]
    ss.pb_galat.pop(uid, None)
    for slot in SLOT_INFO:
        ss.pb_kamera.pop((uid, slot), None)
    if not ss.pb_antrean:
        _tambah_batch()


def _simpan_foto(uid: int, slot: str) -> None:
    ss = st.session_state
    foto = ss.get(f"pb_cam_{uid}_{slot}_{ss.pb_kamver}")
    if foto is None:
        return
    daftar = ss.pb_kamera.setdefault((uid, slot), [])
    daftar.append({"nama": f"kamera_{slot}_{time.strftime('%H%M%S')}_{len(daftar) + 1}.jpg", "data": foto.getvalue()})
    ss.pb_kamver += 1                 # kamera dikosongkan agar siap mengambil foto berikutnya


def _hapus_foto(uid: int, slot: str, i: int) -> None:
    st.session_state.pb_kamera[(uid, slot)].pop(i)


def _berkas_sel(uid: int, slot: str) -> list[PM.Berkas]:
    """Semua file dan foto kamera pada satu sel tabel."""
    ss = st.session_state
    unggahan = ss.get(f"pb_up_{uid}_{slot}") or []
    hasil = [PM.Berkas(slot, f.name, f.getvalue(), "unggah") for f in unggahan]
    hasil += [PM.Berkas(slot, f["nama"], f["data"], "kamera") for f in ss.pb_kamera.get((uid, slot), [])]
    return hasil


@st.dialog("Ambil foto", **_KW_DIALOG)
def dialog_kamera(uid: int, no: int, slot: str) -> None:
    ss = st.session_state
    st.markdown(f"**Batch {no} &middot; {SLOT_INFO[slot]['judul']}**")
    foto = st.camera_input("Kamera", key=f"pb_cam_{uid}_{slot}_{ss.pb_kamver}", label_visibility="collapsed")
    if foto is not None:
        st.button("Simpan foto ini", key=f"pb_simpan_{uid}_{slot}_{ss.pb_kamver}", type="primary",
                  icon=":material/add_a_photo:", on_click=_simpan_foto, args=(uid, slot))
    st.caption(f"{len(ss.pb_kamera.get((uid, slot), []))} foto kamera tersimpan di sel ini. Ambil foto, tekan Simpan foto ini, "
               "ulangi bila perlu, lalu tekan Selesai. Kamera hanya jalan di localhost atau https.")
    if st.button("Selesai", key=f"pb_kamselesai_{uid}_{slot}", icon=":material/check:"):
        st.rerun()


def _sel_masukan(uid: int, no: int, slot: str) -> int:
    """Satu sel tabel: unggah banyak file + kamera. Mengembalikan jumlah berkas di sel."""
    ss, info = st.session_state, SLOT_INFO[slot]
    with st.container(key=f"pb_sel_{slot}_{uid}"):
        kepala = st.empty()
        st.file_uploader(f"{info['judul']} batch {no}", type=info["tipe"], accept_multiple_files=True,
                         key=f"pb_up_{uid}_{slot}", label_visibility="collapsed")
        if st.button("Kamera", key=f"pb_kam_{uid}_{slot}", icon=":material/photo_camera:", width="stretch"):
            dialog_kamera(uid, no, slot)
        foto = ss.pb_kamera.get((uid, slot), [])
        if foto:
            kolom = st.columns(2)
            for i, f in enumerate(foto):
                with kolom[i % 2]:
                    st.image(f["data"], width="stretch")
                    st.button("Hapus", key=f"pb_hapusfoto_{uid}_{slot}_{i}_{len(foto)}", on_click=_hapus_foto,
                              args=(uid, slot, i), width="stretch")
        n = len(_berkas_sel(uid, slot))
        kepala.markdown(f'<div class="pb-sel-kepala"><span class="pb-sel-judul">{info["judul"]}</span>'
                        f'<span class="pb-hitung{" ada" if n else ""}">{f"{n} berkas" if n else "kosong"}</span></div>',
                        unsafe_allow_html=True)
    return n


def _baca_kemasan(teks: str) -> int | None:
    angka = PM.baca_angka(teks) if teks.strip() else None
    return int(angka) if angka and angka >= 1 else None


def _baris_batch(uid: int, no: int) -> dict:
    """Satu baris tabel = satu batch pemeriksaan. Mengembalikan jumlah berkas per kolom."""
    with st.container(key=f"pb_batch_{uid}"):
        kolom = st.columns(LEBAR_GRID, gap="small")
        with kolom[0]:
            st.markdown(f'<div class="pb-batch-no">Batch {no}</div>', unsafe_allow_html=True)
            status = st.empty()
            st.button("Hapus", key=f"pb_buang_{uid}", icon=":material/delete:", on_click=_buang_batch, args=(uid,),
                      help=f"Hapus baris batch {no} dari tabel ini (sheet hasil tidak berubah)")
        jumlah = {}
        for kol, slot in zip(kolom[1:], SLOT_INFO):
            with kol:
                jumlah[slot] = _sel_masukan(uid, no, slot)
        if jumlah["dokumen"]:
            teks = '<div class="pb-batch-status siap">Siap diproses</div>'
        elif any(jumlah.values()):
            teks = '<div class="pb-batch-status">Belum ada dokumen BC</div>'
        else:
            teks = '<div class="pb-batch-status">Kosong</div>'
        status.markdown(teks, unsafe_allow_html=True)
        if uid in st.session_state.pb_galat:
            st.error(f"Gagal diproses. {st.session_state.pb_galat[uid]} Berkas masih ada di baris ini; perbaiki lalu proses lagi.")
        with st.expander(f"Catatan dan pengaturan khusus batch {no} (opsional)"):
            a, b, c = st.columns(3)
            a.selectbox("Tingkat pemeriksaan", ["Ikuti umum", 10, 30], key=f"pb_b_tingkat_{uid}",
                        format_func=lambda x: x if isinstance(x, str) else f"{x}%")
            b.selectbox("Kondisi barang", ["Ikuti umum", "Sesuai foto (SEMAR)", "Baik", "Rusak"], key=f"pb_b_kondisi_{uid}")
            kem = c.text_input("Jumlah kemasan diperiksa (kosong = otomatis)", key=f"pb_b_kem_{uid}")
            if kem.strip() and _baca_kemasan(kem) is None:
                c.warning("Tidak terbaca; dihitung otomatis.")
            st.text_area("Catatan pemeriksa", key=f"pb_b_catatan_{uid}", height=80,
                         placeholder="Mis. kegunaan barang, kondisi kemasan, atau hal yang tidak terlihat di foto")
    return jumlah


def _tabel_batch() -> list[tuple[dict, dict]]:
    """Tabel masukan: baris = batch, kolom = jenis berkas. Mengembalikan [(baris, jumlah berkas per kolom)]."""
    ss = st.session_state
    st.markdown('<div class="pb-tabel-judul">Batch pemeriksaan</div>'
                '<div class="pb-tabel-sub">Satu baris untuk satu pemeriksaan, dan menjadi satu baris di sheet hasil. '
                'Setiap sel bisa diisi lebih dari satu file atau foto.</div>', unsafe_allow_html=True)
    with st.container(key="pb_kepala_grid"):
        kolom = st.columns(LEBAR_GRID, gap="small")
        kolom[0].markdown('<div class="pb-th"><b>Batch</b></div>', unsafe_allow_html=True)
        for kol, info in zip(kolom[1:], SLOT_INFO.values()):
            kol.markdown(f'<div class="pb-th"><b>{info["judul"]}</b><span>{info["sub"]}</span></div>', unsafe_allow_html=True)
    isi = [(b, _baris_batch(b["uid"], b["no"])) for b in list(ss.pb_antrean)]
    st.button("Tambah baris batch", key="pb_tambah", icon=":material/add:", on_click=_tambah_batch,
              disabled=len(ss.pb_antrean) >= MAKS_BARIS_BATCH)
    return isi


def _pengaturan_periksa() -> PM.Pengaturan:
    """Pengaturan umum: berlaku untuk semua batch, kecuali yang diganti pada barisnya."""
    with st.expander("Pengaturan umum (berlaku untuk semua batch)", icon=":material/tune:"):
        tingkat = st.radio("Tingkat pemeriksaan (sesuai Instruksi Pemeriksaan)", [10, 30], horizontal=True,
                           format_func=lambda x: f"{x}%", key="pb_tingkat")
        kondisi = st.radio("Kondisi barang", ["Sesuai foto (SEMAR)", "Baik", "Rusak"], horizontal=True, key="pb_kondisi")
        st.caption("Waktu bawaan mengikuti template pemeriksa (bongkar muat 09:00 sampai 10:00, pemeriksaan 10:01 sampai 11:01). "
                   "Waktu tiap batch bisa diubah setelah jadi, di tab Koreksi.")
        a, b = st.columns(2)
        bm1 = a.time_input("Bongkar muat: mulai", value=PM.JAM_BAWAAN["bm_mulai"], step=60, key="pb_bm1")
        bm2 = b.time_input("Bongkar muat: selesai", value=PM.JAM_BAWAAN["bm_selesai"], step=60, key="pb_bm2")
        pr1 = a.time_input("Pemeriksaan: mulai", value=PM.JAM_BAWAAN["per_mulai"], step=60, key="pb_pr1")
        pr2 = b.time_input("Pemeriksaan: selesai", value=PM.JAM_BAWAAN["per_selesai"], step=60, key="pb_pr2")
    return PM.Pengaturan(tingkat=tingkat, kondisi="" if kondisi.startswith("Sesuai") else kondisi.lower(),
                         bm_mulai=bm1, bm_selesai=bm2, per_mulai=pr1, per_selesai=pr2)


def _pengaturan_batch(umum: PM.Pengaturan, uid: int) -> PM.Pengaturan:
    from dataclasses import replace
    ss = st.session_state
    tingkat = ss.get(f"pb_b_tingkat_{uid}", "Ikuti umum")
    kondisi = ss.get(f"pb_b_kondisi_{uid}", "Ikuti umum")
    if kondisi == "Ikuti umum":
        kondisi = umum.kondisi
    else:
        kondisi = "" if kondisi.startswith("Sesuai") else kondisi.lower()
    return replace(umum, tingkat=umum.tingkat if tingkat == "Ikuti umum" else tingkat, kondisi=kondisi,
                   catatan=ss.get(f"pb_b_catatan_{uid}", ""), kemasan_override=_baca_kemasan(ss.get(f"pb_b_kem_{uid}", "")))


def _simpan_hasil(hasil: dict, berkas: list[PM.Berkas]) -> None:
    """Simpan satu baris hasil beserta file dokumentasinya, lalu masukkan ke sheet. Penyimpanan dicoba tiga kali; bila tetap
    gagal, baris tetap tampil di sheet, alasan gagalnya dicatat, dan penyimpanan diulang otomatis di putaran berikutnya."""
    ss = st.session_state
    hasil["rev"], hasil["berkas"] = 0, []
    _u = ss.get("_user")
    if _u:
        hasil["oleh"] = f"{_u['nama']} ({_u['nip']})"
    nomor = PM.nilai_tampil(hasil, "no_dok")
    db = _database(paksa=True)
    galat = "" if db is not None else (ss.get("pb_db_galat") or "database belum tersambung")
    if db is not None:
        try:
            for percobaan in range(3):
                try:
                    hasil["id"] = db.simpan_baris(PS.baris_ke_json(hasil), pemilik=str((_u or {}).get("nip") or ""))
                    break
                except Exception:  # noqa: BLE001
                    if percobaan == 2:
                        raise
                    time.sleep(0.8 * (percobaan + 1))
            # nama file dokumentasi diawali nomor pendaftaran dokumen ("019285 - label plywood.jpg"), ukurannya dikompres menjadi sekitar 10% (paling besar 250 KB, dituju tidak di bawah 50 KB)
            hasil["berkas"], w = PS.simpan_berkas_baris(db, hasil["id"], [(b.slot, b.nama, b.data) for b in berkas], nomor=nomor)
            if w:
                hasil["peringatan"] = list(hasil.get("peringatan", [])) + w
                db.perbarui_baris(hasil["id"], PS.baris_ke_json(hasil))
            ss.pop("pb_db_galat", None)
        except Exception as e:  # noqa: BLE001
            galat = f"{type(e).__name__}: {str(e)[:160]}"
            ss["pb_db_galat"] = galat
            if not hasil.get("id"):
                db = None
    if db is None:
        ss.pb_seq += 1
        hasil["id"] = -ss.pb_seq                          # id negatif = belum ada di database
        hasil["peringatan"] = list(hasil.get("peringatan", [])) + [
            f"{_AWAL_PERINGATAN_TUNDA} ({galat}). Baris ini dicoba disimpan lagi otomatis; jangan tutup atau muat ulang halaman dulu."]
        ss.setdefault("pb_tunda_simpan", {})[hasil["id"]] = ([(b.slot, b.nama, b.data) for b in berkas], nomor)
    ss.pb_baris.append(hasil)
    ss.pb_pilih = hasil["id"]


def _proses_periksa(siap: list[dict], umum: PM.Pengaturan) -> None:
    """Proses semua baris yang sudah punya dokumen, beberapa sekaligus. Baris yang berhasil keluar dari tabel;
    baris yang gagal tetap di tabel bersama berkasnya."""
    ss = st.session_state
    daftar = [(f"Batch {b['no']}", [f for s in SLOT_INFO for f in _berkas_sel(b["uid"], s)],
               _pengaturan_batch(umum, b["uid"])) for b in siap]
    berhasil, gagal = [], 0
    ss.pop("pb_ringkasan", None)
    for b in siap:
        ss.pb_galat.pop(b["uid"], None)
    with st.status(f"SEMAR sedang memproses {len(daftar)} batch...", expanded=True) as stt:
        st.caption("Tunggu sampai selesai. Mengklik tombol lain saat proses berjalan akan menghentikannya.")
        maju = st.progress(0.0, text=f"0 dari {len(daftar)} batch selesai")
        catatan = st.container(height=220, border=False)
        for i, hasil, galat in PM.jalankan_banyak(agen, daftar, progres=catatan.write):
            nama, berkas, _p = daftar[i]
            if hasil is None:
                ss.pb_galat[siap[i]["uid"]] = galat
                gagal += 1
            else:
                _simpan_hasil(hasil, berkas)
                _buang_batch(siap[i]["uid"])              # langsung dibuang agar tidak terproses dua kali
                berhasil.append(nama)
            maju.progress((i + 1) / len(daftar), text=f"{i + 1} dari {len(daftar)} batch selesai")
        stt.update(label="Selesai.", state="complete" if berhasil else "error", expanded=False)
    ss["pb_ringkasan"] = (berhasil, gagal)             # bertahan sampai baris ditambah atau proses berikutnya
    if berhasil and ss.get("pb_auto_buka", True):
        ss.pb_buka_sheet = True
    st.rerun()


@st.cache_resource
def _komponen_sheet():
    """Komponen sheet interaktif (klik sel = salin, klik kolom V/X = centang). Gagal -> None (tampilan statis)."""
    try:
        import streamlit.components.v1 as components
        return components.declare_component("sheet_pemeriksaan", path=PM.tulis_komponen())
    except Exception:  # noqa: BLE001
        return None


def _paket_berkas(daftar: list[dict]) -> dict:
    """Semua file satu baris -> ZIP, dan PDF siap cetak (A4 portrait, 9 foto per lembar, hitam putih)."""
    import io, zipfile
    from PIL import Image, ImageOps
    db = _database()
    arsip, gambar, nama_ada, n = io.BytesIO(), [], set(), 0
    with zipfile.ZipFile(arsip, "w", zipfile.ZIP_DEFLATED) as z:
        for meta in daftar:
            f = db.ambil_berkas(meta["id"]) if db is not None else None
            if f is None:
                continue
            nama = f["nama"] if f["nama"] not in nama_ada else f"{meta['id']}_{f['nama']}"
            nama_ada.add(nama)
            z.writestr(nama, f["data"])
            n += 1
            if len(gambar) < MAKS_GAMBAR_CETAK:
                gambar += PS.gambar_cetak(f["data"], f["nama"], MAKS_GAMBAR_CETAK - len(gambar))
    lembar = []
    for i in range(0, len(gambar), 9):
        hal = Image.new("L", (1240, 1754), 255)                       # A4 pada 150 dpi
        for j, data in enumerate(gambar[i:i + 9]):
            im = ImageOps.contain(Image.open(io.BytesIO(data)).convert("L"), (380, 544))
            x, y = 40 + (j % 3) * 390, 46 + (j // 3) * 558
            hal.paste(im, (x + (380 - im.width) // 2, y + (544 - im.height) // 2))
        lembar.append(hal)
    pdf = io.BytesIO()
    if lembar:
        lembar[0].save(pdf, "PDF", resolution=150, save_all=True, append_images=lembar[1:])
    return {"zip": arsip.getvalue() if n else b"", "pdf": pdf.getvalue(), "n": n, "lembar": len(lembar)}


def _panel_berkas(kunci: str) -> None:
    """Unduh Semua dan Print memakai tombol unduh bawaan Streamlit (tidak bergantung pada skrip di dalam sheet)."""
    ss = st.session_state
    baris = {b["id"]: b for b in ss.pb_baris if b.get("berkas")}
    if not baris:
        return
    minta = ss.pop(f"pb_panel_{kunci}", None)             # datang dari tombol pada sel sheet
    if minta in baris:
        ss[f"pb_pilih_{kunci}"] = minta
    if ss.get(f"pb_pilih_{kunci}") not in baris:
        ss[f"pb_pilih_{kunci}"] = list(baris)[-1]
    a, b, c = st.columns([1.4, 1.2, 1.2], vertical_alignment="bottom")
    pilih = a.selectbox("File dokumentasi baris", list(baris), key=f"pb_pilih_{kunci}",
                        format_func=lambda i: " · ".join(x for x in (PM.nilai_tampil(baris[i], "no_dok"),
                                                                     PM.nilai_tampil(baris[i], "perusahaan")) if x) or f"Baris {i}")
    tanda = (pilih, tuple(m["id"] for m in baris[pilih]["berkas"]))
    paket = ss.get(f"pb_paket_{kunci}")
    if paket and paket["tanda"] != tanda:
        paket = None
    if minta in baris or (paket is None and b.button("Siapkan ZIP dan PDF", key=f"pb_siapkan_{kunci}", width="stretch")):
        try:
            with st.spinner("Menyiapkan file..."):
                paket = ss[f"pb_paket_{kunci}"] = {"tanda": tanda, **_paket_berkas(baris[pilih]["berkas"])}
        except Exception as e:  # noqa: BLE001
            st.error(f"Gagal menyiapkan file: {type(e).__name__}: {e}")
            return
    if not paket:
        return
    if not paket["n"]:
        st.warning("File sudah kedaluwarsa atau tidak ditemukan di database.")
        return
    b.download_button(f"Unduh ZIP ({paket['n']})", paket["zip"], file_name=f"dokumentasi_{pilih}.zip",
                      mime="application/zip", key=f"pb_zip_{kunci}", icon=":material/folder_zip:", width="stretch")
    c.download_button(f"PDF Print ({paket['lembar']})", paket["pdf"], file_name=f"cetak_{pilih}.pdf",
                      mime="application/pdf", key=f"pb_pdf_{kunci}", icon=":material/print:", width="stretch",
                      disabled=not paket["lembar"])


def _sheet_interaktif(kunci: str, mode: str, in_dialog: bool = False) -> None:
    """Tampilkan sheet. mode 'penuh' = 90% tinggi layar aplikasi; 'inline' = 460 px. Klik centang diteruskan ke Python."""
    ss = st.session_state
    komponen = _komponen_sheet()
    with st.container():
        _panel_berkas(kunci)
    if komponen is None:
        st.markdown(PM.html_sheet(ss.pb_baris, "460px"), unsafe_allow_html=True)
        return
    muat = ss.pop(f"pb_muat_{kunci}", None)               # isi file untuk Lihat/Unduh: dikirim sekali saja
    aksi = komponen(html=PM.html_sheet(ss.pb_baris), mode=mode, tinggi=460, chrome=DIALOG_CHROME, muat=muat,
                    key=kunci, default=None)
    kunci_seq = f"pb_seq_{kunci}"
    if isinstance(aksi, dict) and aksi.get("seq", 0) > ss.get(kunci_seq, 0):
        ss[kunci_seq] = aksi["seq"]                       # tiap klik hanya diterapkan sekali
        if aksi.get("aksi") == "berkas_panel":
            ss[f"pb_panel_{kunci}"] = aksi.get("id")
            st.rerun(scope="fragment" if in_dialog else "app")
        elif aksi.get("aksi") == "berkas":
            ditemukan = PM.aksi_berkas(ss.pb_baris, aksi)
            if ditemukan:
                ss[f"pb_muat_{kunci}"] = _muat_berkas(ditemukan[0], ditemukan[1], aksi["seq"])
                st.rerun(scope="fragment" if in_dialog else "app")
        elif aksi.get("aksi") in ("berkas_semua", "berkas_cetak"):    # sel dokumentasi: siapkan unduh semua, atau cetak semua foto
            daftar = PM.aksi_berkas_semua(ss.pb_baris, aksi)
            if daftar is not None:
                if aksi.get("aksi") == "berkas_cetak":
                    ss[f"pb_muat_{kunci}"] = _muat_cetak(daftar, aksi["seq"], aksi.get("id"))
                else:
                    ss[f"pb_muat_{kunci}"] = _muat_semua_berkas(daftar, aksi["seq"], siap=bool(aksi.get("awal")), id_baris=aksi.get("id"))
                st.rerun(scope="fragment" if in_dialog else "app")
        elif PM.terapkan_aksi_sheet(ss.pb_baris, aksi):
            _simpan_baris(next(b for b in ss.pb_baris if b.get("id") == aksi["id"]))
            st.rerun(scope="fragment" if in_dialog else "app")


def _muat_berkas(mode: str, meta: dict, token: int) -> dict:
    """Ambil isi file dari database untuk Lihat/Unduh di sheet."""
    db = _database()
    f = None
    if db is not None:
        try:
            f = db.ambil_berkas(meta["id"])
        except Exception as e:  # noqa: BLE001
            st.session_state["pb_db_galat"] = f"{type(e).__name__}: {e}"
    if f is None:
        return {"token": token, "mode": "galat", "pesan": "File sudah kedaluwarsa atau tidak ditemukan"}
    return {"token": token, "mode": mode, "nama": f["nama"], "mime": f["mime"], "ukuran": f["ukuran"],
            "b64": base64.b64encode(f["data"]).decode()}


def _muat_semua_berkas(daftar: list[dict], token: int, siap: bool = False, id_baris=None) -> dict:
    """Ambil isi semua file satu sel dokumentasi dari database, berurutan seperti di sel. siap=True: hanya disiapkan di peramban
    (dipakai saat kursor berhenti di sel) agar klik berikutnya bisa mengunduh seketika; tanpa itu, langsung diunduh setelah tiba."""
    db = _database()
    hasil, hilang = [], 0
    for meta in daftar:
        f = None
        if db is not None:
            try:
                f = db.ambil_berkas(meta["id"])
            except Exception as e:  # noqa: BLE001
                st.session_state["pb_db_galat"] = f"{type(e).__name__}: {e}"
        if f is None:
            hilang += 1
            continue
        hasil.append({"fid": meta["id"], "nama": f["nama"], "mime": f["mime"], "b64": base64.b64encode(f["data"]).decode()})
    if not hasil:
        return {"token": token, "mode": "galat", "pesan": "File sudah kedaluwarsa atau tidak ditemukan", "id": id_baris, "diam": siap}
    pesan = f"{hilang} file tidak ditemukan dan dilewati" if hilang else ""
    return {"token": token, "mode": "siap" if siap else "unduh_semua", "berkas": hasil, "pesan": pesan, "id": id_baris,
            "sig": "-".join(str(m["id"]) for m in daftar)}


MAKS_GAMBAR_CETAK = 90      # 10 lembar A4 (9 foto per lembar) per sekali cetak


def _muat_cetak(daftar: list[dict], token: int, id_baris) -> dict:
    """Gambar siap cetak untuk semua file satu sel dokumentasi: hitam putih, resolusi dan kualitas rendah; PDF per halaman."""
    ss = st.session_state
    db = _database()
    gambar, lewat, terpotong = [], 0, False
    for meta in daftar:
        f = None
        if db is not None:
            try:
                f = db.ambil_berkas(meta["id"])
            except Exception as e:  # noqa: BLE001
                ss["pb_db_galat"] = f"{type(e).__name__}: {e}"
        halaman = PS.gambar_cetak(f["data"], f["nama"], MAKS_GAMBAR_CETAK - len(gambar)) if f is not None else []
        if not halaman:
            lewat += 1
            continue
        gambar += [{"nama": f["nama"], "b64": base64.b64encode(h).decode()} for h in halaman]
        if len(gambar) >= MAKS_GAMBAR_CETAK:
            terpotong = True
            break
    baris = next((b for b in ss.get("pb_baris", []) if b.get("id") == id_baris), {})
    judul = " · ".join(x for x in (PM.nilai_tampil(baris, "no_dok"), PM.nilai_tampil(baris, "perusahaan")) if x) or "Dokumentasi pemeriksaan"
    catatan = []
    if lewat:
        catatan.append(f"{lewat} file dilewati (bukan foto atau PDF)")
    if terpotong:
        catatan.append(f"dibatasi {MAKS_GAMBAR_CETAK} gambar")
    return {"token": token, "mode": "cetak", "gambar": gambar, "judul": judul[:90], "pesan": "; ".join(catatan), "id": id_baris}


DIALOG_CHROME = 170   # px di atas/bawah sheet pada dialog (judul + tombol); ubah bila ada celah atau sheet terpotong
@st.dialog("Sheet hasil pemeriksaan", width="large", **_KW_DIALOG)
def dialog_sheet() -> None:
    baris = st.session_state.get("pb_baris", [])
    st.markdown('<div class="xs-penuh"></div>', unsafe_allow_html=True)
    a, b = st.columns([4, 1])
    a.caption("Klik sel untuk menyalin isinya. Klik sel file dokumentasi untuk mengunduh semua file di dalamnya. "
              "Klik kolom Rekam LHP sampai CAP TTD untuk V, klik lagi X, klik lagi kosong.")
    b.download_button("Unduh .xlsx", data=PM.buat_xlsx(baris), key="pb_unduh_dialog", disabled=not baris,
                      file_name=f"hasil_pemeriksaan_{time.strftime('%Y%m%d_%H%M')}.xlsx", icon=":material/download:",
                      mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")
    _sheet_interaktif("pb_sheet_penuh", "penuh", in_dialog=True)


def _kosongkan_sheet() -> None:
    db = _database()
    if db is not None:
        try:
            db.hapus_semua(_pemilik_sheet())          # pegawai: hanya barisnya sendiri; admin: semua
        except Exception as e:  # noqa: BLE001
            st.session_state["pb_db_galat"] = f"{type(e).__name__}: {e}"
    st.session_state.pb_baris = []


def _hapus_baris(id_: int) -> None:
    db = _database()
    if db is not None and id_ > 0:
        try:
            db.hapus_baris(id_)
        except Exception as e:  # noqa: BLE001
            st.session_state["pb_db_galat"] = f"{type(e).__name__}: {e}"
    st.session_state.pb_baris = [r for r in st.session_state.pb_baris if r["id"] != id_]


def _tab_sheet() -> None:
    ss = st.session_state
    baris = ss.pb_baris
    st.markdown('<div class="pb-sheet-judul">Sheet hasil pemeriksaan</div>'
                '<div class="pb-sheet-sub">Format kolomnya sama dengan sheet &quot;contoh Output&quot;. '
                'Setiap dokumen yang diproses menjadi satu baris. Klik sel untuk menyalin isinya; klik sel file dokumentasi untuk mengunduh semua filenya; klik kolom Rekam LHP sampai CAP TTD '
                'untuk V, klik lagi X, klik lagi kosong.</div>', unsafe_allow_html=True)
    a, b, c = st.columns([1.35, 1.1, 1])
    if a.button("Buka layar penuh", key="pb_layar_penuh", type="primary", icon=":material/fullscreen:", width="stretch"):
        dialog_sheet()
    b.download_button("Unduh .xlsx", data=PM.buat_xlsx(baris), key="pb_unduh", disabled=not baris,
                      file_name=f"hasil_pemeriksaan_{time.strftime('%Y%m%d_%H%M')}.xlsx", icon=":material/download:",
                      mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")
    with c.popover("Kosongkan", icon=":material/delete:", disabled=not baris, width="stretch"):
        admin = _pemilik_sheet() is None
        st.write("Hapus semua baris di sheet beserta foto dokumentasinya, juga dari database"
                 + (" (milik semua pegawai)" if admin and ss.get("_user") else "") + "? Unduh dulu bila masih diperlukan.")
        st.button("Ya, hapus semua baris", key="pb_kosongkan", on_click=_kosongkan_sheet)
    st.toggle("Buka layar penuh otomatis setelah hasil jadi", value=True, key="pb_auto_buka")
    _sheet_interaktif("pb_sheet_inline", "inline")


def _pilih_baris(kunci: str):
    """Selectbox pemilih baris; mengembalikan baris terpilih (atau None)."""
    ss = st.session_state
    baris = ss.pb_baris
    if not baris:
        st.info("Belum ada baris. Proses dokumen terlebih dahulu.")
        return None
    ids = [r["id"] for r in baris]
    if ss.get(kunci) not in ids:
        ss[kunci] = ids[-1]

    def nama(i: int) -> str:
        r = next(x for x in baris if x["id"] == i)
        return f"#{i}  {PM.nilai_tampil(r, 'no_dok') or '(tanpa nomor)'}  {r.get('perusahaan', '')}"
    id_ = st.selectbox("Baris", ids, format_func=nama, key=kunci)
    return next(x for x in baris if x["id"] == id_)


def _tab_koreksi() -> None:
    r = _pilih_baris("pb_pilih")
    if r is None:
        return
    if r.get("oleh"):
        st.caption(f"Diproses oleh {r['oleh']}")
    for w in r.get("peringatan", []):
        st.markdown(f'<div class="pb-peringatan">{H.escape(w)}</div>', unsafe_allow_html=True)
    pfx = f"pb_f_{r['id']}_{r.get('rev', 0)}_"
    with st.form(f"pb_form_{r['id']}_{r.get('rev', 0)}"):
        a, b = st.columns(2)
        no_dok = a.text_input("No Dokumen", value=PM.nilai_tampil(r, "no_dok"), key=pfx + "no")
        tgl = b.text_input("tgl dok (DD-MM-YYYY)", value=r.get("tgl_dok", ""), key=pfx + "tgl")
        perusahaan = st.text_input("Nama Perusahaan", value=r.get("perusahaan", ""), key=pfx + "per")
        st.caption("Status pekerjaan (V = selesai, X = tidak/belum)")
        judul_cek = {k: j for k, j, t, *_ in PM.KOLOM if t == "cek"}
        kc = st.columns(3)
        cek = {k: kc[i % 3].selectbox(judul_cek[k], ["", "V", "X"], index=["", "V", "X"].index(PM.norm_cek(r.get(k))),
                                      format_func=lambda x: x or "(kosong)", key=pfx + k)
               for i, k in enumerate(PM.KUNCI_CEK)}
        uraian = st.text_area("TEMPLATE URAIAN BARANG", value=r.get("uraian", ""), height=230, key=pfx + "ur")
        a, b, c = st.columns(3)
        nomor_pl = a.text_input("Nomor packing list", value=r.get("nomor_pl", ""), key=pfx + "pl")
        tgl_pl = b.text_input("Tanggal packing list (DD-MM-YYYY)", value=r.get("tgl_pl", ""), key=pfx + "tglpl")
        tingkat = c.radio("Tingkat pemeriksaan", [10, 30], index=0 if r.get("tingkat", 10) == 10 else 1,
                          horizontal=True, format_func=lambda x: f"{x}%", key=pfx + "ti")
        kesimpulan = st.text_area("URAIAN KESIMPULAN (otomatis dari nomor dan tanggal packing list serta tingkat)",
                                  value=r.get("kesimpulan", ""), height=200, key=pfx + "ke")
        a, b = st.columns(2)
        kem_p = a.text_input("Jumlah Kemasan yg Diperiksa", value="" if r.get("kemasan_periksa") is None else str(r["kemasan_periksa"]), key=pfx + "kp")
        bar_p = b.text_input("Jumlah Barang yang Diperiksa", value=PM.nilai_tampil(r, "barang_periksa"), key=pfx + "bp")
        a, b = st.columns(2)
        kem_t = a.text_input("Jumlah Kemasan Total se-Dokumen", value=r.get("kemasan_total", ""), key=pfx + "kt")
        bar_t = b.text_input("Jumlah Barang Total se-Dokumen", value=r.get("barang_total", ""), key=pfx + "bt")
        kesesuaian = st.text_area(PM.JUDUL_KESESUAIAN, value=r.get("kesesuaian", ""), height=150, key=pfx + "ks",
                                  help="Tulis Sesuai, atau Tidak Sesuai diikuti uraian selisihnya. Sel di sheet berwarna merah bila isinya "
                                       "diawali Tidak Sesuai. Dikosongkan = kuning (belum disimpulkan).")
        hitung = st.checkbox("Hitung ulang jumlah barang diperiksa dari jumlah kemasan diperiksa di atas",
                             value=False, key=pfx + "hit", disabled=not r.get("_hit"))
        st.caption("Waktu")
        wk = st.columns(4)
        judul_wk = ["Bongkar muat mulai", "Bongkar muat selesai", "Pemeriksaan mulai", "Pemeriksaan selesai"]
        waktu = {k: wk[i].time_input(judul_wk[i], value=r.get(k), step=60, key=pfx + k)
                 for i, k in enumerate(PM.KUNCI_WAKTU)}
        simpan = st.form_submit_button("Simpan perubahan", type="primary")
    if simpan:
        digit = re.sub(r"\D", "", no_dok)
        nomor_lama = PM.nilai_tampil(r, "no_dok")
        r["no_dok"] = int(digit) if digit else None
        _selaraskan_nama_berkas(r, nomor_lama)
        r["tgl_dok"], r["perusahaan"], r["uraian"] = PM._tgl_valid(tgl), perusahaan.strip(), uraian.strip()
        r.update(cek)
        r.update(waktu)
        k_diedit = kesimpulan.strip() != (r.get("kesimpulan") or "").strip()
        tgl_pl = PM._tgl_valid(tgl_pl)
        berubah = (nomor_pl.strip() != r.get("nomor_pl", "") or tgl_pl != r.get("tgl_pl", "")
                   or tingkat != r.get("tingkat", 10))
        r["nomor_pl"], r["tgl_pl"], r["tingkat"] = nomor_pl.strip(), tgl_pl, tingkat
        if k_diedit:
            r["kesimpulan"], r["k_auto"] = kesimpulan.strip(), False
        elif (r.get("k_auto") or not r.get("kesimpulan")) and (berubah or not r.get("kesimpulan")):
            r["kesimpulan"], r["k_auto"] = PM.susun_kesimpulan(r["nomor_pl"], tgl_pl, tingkat), True
        L = PM.baca_angka(kem_p)
        r["kemasan_periksa"] = int(L) if L and L >= 1 else None
        if hitung and r.get("_hit") and r["kemasan_periksa"]:
            r.update(PM.rumus_barang(r["_hit"], min(r["kemasan_periksa"], r["_hit"]["N"])))
        else:
            if bar_p.strip() != PM.nilai_tampil(r, "barang_periksa"):
                r["barang_periksa"], r["bp_tampil"], r["bp_fmt"] = bar_p.strip(), bar_p.strip(), None
        r["kemasan_total"], r["barang_total"] = kem_t.strip(), bar_t.strip()
        r["kesesuaian"] = kesesuaian.strip()
        r["rev"] = r.get("rev", 0) + 1
        _simpan_baris(r)
        st.rerun()
    st.button("Hapus baris ini", key=f"pb_hapus_{r['id']}", icon=":material/delete:", on_click=_hapus_baris, args=(r["id"],))
    st.markdown('<div class="pb-rumus"><b>Cara hitung.</b> Kemasan diperiksa = tingkat % dari kemasan total, dibulatkan ke atas, '
                'minimal 2 (tidak melebihi total). Barang diperiksa = kemasan diperiksa / kemasan total x total barang, dibulatkan ke atas '
                'bila berkoma (total semua seri; uraian fokus pada seri terbanyak). Kesesuaian: SEMAR membaca jumlah dan harga pada BC, '
                'Packing List, dan Invoice per seri barang; sistem yang membandingkan angkanya (toleransi pembulatan 0,05% untuk jumlah dan '
                '0,1% untuk harga). Kolom kosong bila ada dokumen yang belum diunggah atau angkanya tidak terbaca.</div>', unsafe_allow_html=True)


def _tab_ocr() -> None:
    from dataclasses import replace
    ss = st.session_state
    r = _pilih_baris("pb_pilih_ocr")
    if r is None:
        return
    ctx = r.get("_ctx") or {}
    pfx = f"pb_o_{r['id']}_{r.get('rev', 0)}_"
    st.caption("Teks hasil OCR yang dibaca SEMAR. Bila ada salah baca, perbaiki di sini lalu susun ulang baris. "
               "Susun ulang menimpa kolom hasil SEMAR; centang dan waktu tetap dipertahankan.")
    for i, o in enumerate(ctx.get("ocr", [])):
        status = f" (gagal: {o['galat']})" if o["galat"] else (f" ({o['halaman']} halaman)" if o["halaman"] else "")
        with st.expander(f"{PM.SLOT_JUDUL[o['slot']]}: {o['nama']}{status}"):
            st.text_area("Teks OCR", value=o["teks"], height=240, key=f"{pfx}{i}", label_visibility="collapsed")
    gambar = ctx.get("gambar", [])
    if gambar:
        with st.expander(f"Foto yang dibaca SEMAR ({len(gambar)})"):
            kol = st.columns(4)
            for i, g in enumerate(gambar):
                kol[i % 4].image(base64.b64decode(g["b64"]), caption=g["nama"], width="stretch")
    p0 = ctx.get("pengaturan") or PM.Pengaturan()
    catatan = st.text_area("Catatan pemeriksa", value=p0.catatan, height=70, key=pfx + "cat")
    kond = st.radio("Kondisi barang", ["Sesuai foto (SEMAR)", "Baik", "Rusak"], horizontal=True, key=pfx + "kon",
                    index={"": 0, "baik": 1, "rusak": 2}.get(p0.kondisi, 0))
    if st.button("Susun ulang baris dari teks ini", key=pfx + "ulang", icon=":material/refresh:"):
        ocr_baru = [dict(o, teks=ss.get(f"{pfx}{i}", o["teks"])) for i, o in enumerate(ctx.get("ocr", []))]
        p_baru = replace(p0, catatan=catatan, kondisi="" if kond.startswith("Sesuai") else kond.lower())
        try:
            with st.spinner("SEMAR menyusun ulang baris..."):
                baru = PM.analisis(agen, ocr_baru, gambar, p_baru)
        except PM.GalatPemeriksaan as e:
            st.error(str(e))
            return
        except Exception as e:  # noqa: BLE001
            st.error(f"Terjadi kesalahan yang tidak terduga: {e}")
            return
        baru = PM.gabung_ulang(r, baru)
        _selaraskan_nama_berkas(baru, PM.nilai_tampil(r, "no_dok"))
        ss.pb_baris[ss.pb_baris.index(r)] = baru
        _simpan_baris(baru)
        st.rerun()


def _status_penyimpanan() -> None:
    ss = st.session_state
    with st.expander("Penyimpanan 7 hari", icon=":material/database:"):
        st.caption(f"Foto dokumentasi dan baris sheet disimpan di database selama {PM.MASA_SIMPAN_HARI} hari, lalu dihapus otomatis. "
                   "Nama file diawali nomor pendaftaran dokumen, dan foto serta PDF dikompres menjadi sekitar 10% dari ukuran aslinya (paling besar 250 KB). "
                   "Setiap pegawai hanya melihat data hasil generate akunnya sendiri; hanya admin yang melihat semua data.")
        db = _database()
        if db is None:
            st.error("Database belum tersambung, jadi hasil hanya ada selama sesi ini. "
                     + (ss.get("pb_db_galat") or ""))
            if st.button("Coba sambungkan lagi", key="pb_db_ulang", icon=":material/refresh:"):
                ss["pb_db_tunda"] = 0
                ss["pb_dimuat"] = False
                st.rerun()
            return
        if db.jenis == "sqlite" and _online():
            st.warning("Penyimpanan masih berupa file lokal. Di server file ini hilang saat aplikasi restart atau di-deploy ulang. "
                       "Isi DATABASE_URL (Postgres, mis. Neon) pada Secrets agar foto benar-benar tersimpan 7 hari.")
        else:
            st.caption("Penyimpanan: " + ("file lokal (data_semar/)" if db.jenis == "sqlite" else "Postgres"))
        if st.button("Periksa penyimpanan", key="pb_db_cek", icon=":material/fact_check:"):
            try:
                r = db.ringkas(_pemilik_sheet())
                st.success(f"Tersambung. {r['baris']} baris, {r['berkas']} file, {r['byte'] / 1048576:.1f} MB.")
            except Exception as e:  # noqa: BLE001
                st.error(f"Gagal membaca database: {type(e).__name__}: {e}")


SUB_PERIKSA = ("Pemeriksaan", "Pembagian Tim")


def tampil_pemeriksaan() -> None:
    _init_periksa()
    st.markdown("<style>.block-container{max-width:1380px!important;}</style>", unsafe_allow_html=True)
    sub = st.session_state.get("pb_sub") or SUB_PERIKSA[0]         # nilai pilihan dari putaran sebelumnya (hero ikut berganti)
    tampil_hero_periksa(sub)
    sub = st.segmented_control("Sub halaman", SUB_PERIKSA, default=SUB_PERIKSA[0], key="pb_sub",
                               label_visibility="collapsed", width="stretch") or SUB_PERIKSA[0]
    if sub == "Pembagian Tim":
        HT.tampil(agen, _database(), _rahasia("GOOGLE_MAPS_API_KEY"))
        return
    if st.session_state.get("pb_muat_galat"):
        st.error("Hasil generate 7 hari terakhir belum bisa dimuat dari database, jadi sheet tampak kosong. "
                 f"Alasan: {st.session_state['pb_muat_galat']}. Sistem mencoba lagi otomatis.")
        st.button("Coba muat lagi sekarang", key="pb_muat_ulang", icon=":material/refresh:",
                  on_click=lambda: st.session_state.update(pb_muat_tunda=0, pb_dimuat=False))
    if st.session_state.get("pb_muat_rusak"):
        st.warning(f"{st.session_state['pb_muat_rusak']} baris riwayat tidak bisa dibaca dan dilewati.")
    isi = _tabel_batch()
    berhasil, gagal = st.session_state.get("pb_ringkasan", ([], 0))
    if berhasil:
        st.success(f"{len(berhasil)} baris baru masuk ke sheet: {', '.join(berhasil)}.")
    if gagal:
        st.error(f"{gagal} batch gagal diproses. Penyebabnya tertulis pada barisnya di tabel.")
    umum = _pengaturan_periksa()
    siap = [b for b, jumlah in isi if jumlah["dokumen"]]
    tanpa_dok = [str(b["no"]) for b, jumlah in isi if not jumlah["dokumen"] and any(jumlah.values())]
    if tanpa_dok:
        st.warning(f"Batch {', '.join(tanpa_dok)} belum punya dokumen BC, jadi tidak ikut diproses.")
    if st.button(f"Proses {len(siap)} batch (OCR dan SEMAR)" if siap else "Proses OCR dan SEMAR", key="pb_proses",
                 type="primary", icon=":material/auto_awesome:", width="stretch", disabled=not siap):
        _proses_periksa(siap, umum)
    if not siap:
        st.caption("Isi minimal satu dokumen BC pada salah satu baris untuk memulai.")
    _status_penyimpanan()
    t1, t2, t3 = st.tabs(["Sheet hasil", "Koreksi dan SEMAR", "Teks OCR"])
    with t1:
        _tab_sheet()
    with t2:
        _tab_koreksi()
    with t3:
        _tab_ocr()
    if st.session_state.pop("pb_buka_sheet", False):
        dialog_sheet()


# ===========================================================================
# AKUN: ganti kata sandi dan halaman admin Pengguna
# ===========================================================================
@st.dialog("Ganti kata sandi")
def dialog_ganti_sandi() -> None:
    u = st.session_state.get("_user")
    akun = _akun()
    if not u or akun is None:
        st.error("Tidak bisa membaca akun saat ini.")
        return
    with st.form("form_ganti_sandi"):
        lama = st.text_input("Kata sandi lama", type="password")
        baru = st.text_input("Kata sandi baru (minimal 8 karakter)", type="password")
        ulang = st.text_input("Ulangi kata sandi baru", type="password")
        kirim = st.form_submit_button("Simpan", type="primary", width="stretch")
    if kirim:
        ok, pesan = akun.ganti_sandi(u["id"], lama, baru, ulang, u["nip"], st.session_state.get("_sesi", ""))
        (st.success if ok else st.error)(pesan)


@st.dialog("Nomor WhatsApp")
def dialog_whatsapp() -> None:
    ss = st.session_state
    u = ss.get("_user")
    akun = _akun()
    if not u or akun is None:
        st.error("Tidak bisa membaca akun saat ini.")
        return
    st.caption(f"Nomor saat ini: {AK.tampil_wa(u.get('whatsapp', ''))}")
    with st.form("form_wa"):
        wa = st.text_input("Nomor WhatsApp", placeholder="mis. 081234567890")
        kirim = st.form_submit_button("Simpan", type="primary", width="stretch")
    if kirim:
        ok, pesan = akun.atur_whatsapp(u["id"], wa)
        if ok:
            ss["_user"] = {**u, "whatsapp": AK.normalisasi_wa(wa)}
        (st.success if ok else st.error)(pesan)


def _waktu_wib(t) -> str:
    if not t:
        return "-"
    from datetime import datetime, timedelta, timezone
    return datetime.fromtimestamp(t, tz=timezone(timedelta(hours=7))).strftime("%d-%m-%Y %H:%M")


def _aksi_admin(aksi: str, id_: int, nilai: str | None = None) -> None:
    ss = st.session_state
    akun, saya = _akun(), ss.get("_user") or {}
    if akun is None or saya.get("peran") != "admin":
        return
    target = next((u for u in akun.daftar_pengguna() if u["id"] == id_), None)
    if target is None:
        return
    if aksi == "ubah_peran" and nilai not in AK.PERAN:
        return
    merusak = aksi in ("nonaktifkan", "hapus", "tolak") or (aksi == "ubah_peran" and nilai != AK.PERAN_ADMIN)
    if merusak and id_ == saya.get("id"):
        st.toast("Akun Anda sendiri tidak bisa diubah dari sini.", icon=":material/block:")
        return
    if merusak and target["peran"] == "admin" and target["status"] == "aktif" and akun.jumlah_admin_aktif() <= 1:
        st.toast("Ini satu-satunya admin aktif; tidak boleh dinonaktifkan atau diturunkan.", icon=":material/block:")
        return
    if aksi in ("setujui", "aktifkan"):
        akun.atur_status(id_, "aktif")
    elif aksi == "nonaktifkan":
        akun.atur_status(id_, "nonaktif")
    elif aksi == "ubah_peran":
        akun.atur_peran(id_, nilai)
    elif aksi == "reset":
        sementara = AK.sandi_sementara()
        akun.atur_sandi(id_, sementara)
        ss["adm_sandi"] = (target["nama"], target["nip"], sementara)
    elif aksi in ("hapus", "tolak"):
        akun.hapus(id_)


def tampil_semar_code() -> None:
    st.markdown("<style>.block-container{max-width:1180px!important;}</style>", unsafe_allow_html=True)
    tampil_hero_periksa("SEMAR CODE")
    u = st.session_state.get("_user") or {}
    HC.tampil(agen, _database(), str(u.get("nip") or ""), admin=(not u) or u.get("peran") == AK.PERAN_ADMIN)


def tampil_shift_kek() -> None:
    st.markdown("<style>.block-container{max-width:1500px!important;}</style>", unsafe_allow_html=True)
    tampil_hero_periksa("SHIFT KEK")
    u = st.session_state.get("_user") or {}
    HSH.tampil(_database(), str(u.get("nip") or ""))


def tampil_pengguna() -> None:
    """Halaman admin: setujui pendaftar baru dan kelola akun."""
    ss = st.session_state
    if (ss.get("_user") or {}).get("peran") != "admin":
        st.error("Halaman ini hanya untuk admin.")
        return
    akun = _akun()
    if akun is None:
        st.error("Database akun belum tersambung. " + (ss.get("pb_db_galat") or ""))
        return
    st.markdown('<div class="pb-sheet-judul">Pengguna</div>'
                '<div class="pb-sheet-sub">Setujui pendaftar baru dan kelola akun. Pendaftar tidak bisa masuk sebelum disetujui.</div>',
                unsafe_allow_html=True)
    pengguna = akun.daftar_pengguna()
    n = {k: sum(1 for u in pengguna if u["status"] == k) for k in ("aktif", "menunggu", "nonaktif")}
    a, b, c = st.columns(3)
    a.metric("Aktif", n["aktif"])
    b.metric("Menunggu persetujuan", n["menunggu"])
    c.metric("Nonaktif", n["nonaktif"])
    if ss.get("adm_sandi"):
        nama, nip, sementara = ss["adm_sandi"]
        st.success(f"Kata sandi sementara untuk {nama} (NIP/NIK {nip}). Sampaikan langsung; minta diganti lewat Ganti kata sandi.")
        st.code(sementara, language=None)
        st.button("Sembunyikan", key="adm_sembunyi", on_click=lambda: ss.pop("adm_sandi", None))
    menunggu = [u for u in pengguna if u["status"] == "menunggu"]
    if menunggu:
        st.markdown("##### Menunggu persetujuan")
        for u in menunggu:
            with st.container(border=True):
                x, y, z = st.columns([5, 1.2, 1.2])
                _rinci = " &middot; ".join(H.escape(v) for v in (u["jabatan"], u["seksi"], u["satker"]) if v)
                x.markdown(f"**{H.escape(u['nama'])}** &middot; {AK.LABEL_PERAN.get(u['peran'], u['peran'])} &middot; "
                           f"{'NIK' if u['peran'] == AK.PERAN_JASA else 'NIP'} {u['nip']}<br>"
                           f"<small>{_rinci + ' &middot; ' if _rinci else ''}WhatsApp {AK.tampil_wa(u.get('whatsapp') or '')}"
                           f" &middot; daftar {_waktu_wib(u['dibuat'])} WIB</small>", unsafe_allow_html=True)
                y.button("Setujui", key=f"adm_ok_{u['id']}", type="primary", on_click=_aksi_admin, args=("setujui", u["id"]), width="stretch")
                z.button("Tolak", key=f"adm_tolak_{u['id']}", on_click=_aksi_admin, args=("tolak", u["id"]), width="stretch")
    st.markdown("##### Semua pengguna")
    df = pd.DataFrame([{"Nama": u["nama"], "Jenis akun": AK.LABEL_PERAN.get(u["peran"], u["peran"]), "NIP/NIK": u["nip"],
                        "WhatsApp": AK.tampil_wa(u.get("whatsapp") or ""), "Jabatan": u["jabatan"], "Satker": u["satker"],
                        "Seksi": u["seksi"], "Status": u["status"], "Masuk terakhir (WIB)": _waktu_wib(u["masuk_terakhir"])}
                       for u in pengguna])
    st.dataframe(df, hide_index=True, width="stretch")
    st.markdown("##### Kelola akun")
    if not pengguna:
        return
    pilih = st.selectbox("Pilih pengguna", [u["id"] for u in pengguna], key="adm_pilih",
                         format_func=lambda i: next(f"{u['nama']} ({u['nip']}) - {u['status']}" for u in pengguna if u["id"] == i))
    t = next((u for u in pengguna if u["id"] == pilih), pengguna[0])      # akun terpilih bisa baru dihapus
    pilih = t["id"]
    p1, p3, p4 = st.columns(3)
    if t["status"] == "aktif":
        p1.button("Nonaktifkan", key="adm_non", on_click=_aksi_admin, args=("nonaktifkan", pilih), width="stretch")
    else:
        p1.button("Aktifkan", key="adm_akt", type="primary", on_click=_aksi_admin, args=("aktifkan", pilih), width="stretch")
    p3.button("Reset sandi", key="adm_reset", on_click=_aksi_admin, args=("reset", pilih), width="stretch")
    with p4.popover("Hapus akun", width="stretch"):
        st.write(f"Hapus akun {t['nama']} secara permanen?")
        st.button("Ya, hapus", key="adm_hapus", on_click=_aksi_admin, args=("hapus", pilih))
    r1, r2 = st.columns([3, 1])
    peran_baru = r1.selectbox("Jenis akun", list(AK.PERAN), index=list(AK.PERAN).index(t["peran"]) if t["peran"] in AK.PERAN else 1,
                              format_func=lambda p: AK.LABEL_PERAN[p], key=f"adm_peran_{pilih}",
                              help="Admin: semua halaman. Pegawai BC: Dashboard, Semar, Pemeriksaan Barang, SEMAR CODE, SHIFT KEK. Pengguna Jasa: hanya Semar.")
    r2.button("Terapkan", key="adm_peran_btn", on_click=_aksi_admin, args=("ubah_peran", pilih, peran_baru),
              disabled=peran_baru == t["peran"], width="stretch")


if st.session_state.pop("_dialog_sandi", False):
    dialog_ganti_sandi()
if st.session_state.pop("_dialog_wa", False):
    dialog_whatsapp()


# ===========================================================================
# PENGATUR HALAMAN (sesuai pilihan di sidebar)
# ===========================================================================
if mode == "Dashboard":
    st.markdown("<style>.block-container{max-width:1380px!important;}</style>", unsafe_allow_html=True)
    tampil_hero(kb, kompak=True)

    if not st.session_state.chat_buka:
        # Tampilan awal: dashboard penuh + Semar melayang. Klik Semar -> chat terbuka.
        tampil_dashboard(lebar=True)
        tampil_semar_melayang()
    else:
        # Chat terbuka: dashboard (kiri) berbagi ruang dengan kolom chat/perintah/jawaban (kanan).
        kiri, kanan = st.columns([3, 2], gap="large")

        # Kolom kanan diproses LEBIH DULU supaya perintah chat sudah mengubah dashboard sebelum digambar.
        with kanan:
            st.markdown('<div class="penanda-chat"></div><div class="kepala-chat"><b>Tanya atau atur lewat SEMAR</b>'
                        '<span>ketik perintah, dashboard ikut berubah</span></div>', unsafe_allow_html=True)
            with st.container(key="tutup_chat"):
                st.button("Tutup", key="tutup_chat_btn", icon=":material/close:", on_click=_tutup_chat)
            # Kolom ketik di ATAS, lalu riwayat/sambutan/"Coba perintah" di bawahnya.
            # (wadah baru diisi setelah ini, jadi perintah tetap diproses sebelum dashboard digambar)
            pertanyaan = st.chat_input("Contoh: tampilkan penindakan di Kendal tahun 2025", key="ci_dashboard")
            if not pertanyaan:
                pertanyaan = st.session_state.pop("tanya_cepat", None)
            wadah = st.container(height=TINGGI_CHAT, border=False)
            with wadah:
                tampil_riwayat()
                if not st.session_state.pesan and not pertanyaan:
                    st.markdown(padatkan("""
<div class="sambutan"><h3>Sugeng rawuh</h3><p>Atur dashboard dengan perintah singkat, atau tanyakan hal lain.
SEMAR menjawab hanya dari Database Pengetahuan dan website yang ditentukan.</p></div>"""), unsafe_allow_html=True)
                    st.markdown('<div class="label-perintah">Coba perintah:</div>', unsafe_allow_html=True)
                    tombol_cepat(CONTOH_PERINTAH, 1, "perintah")
                if pertanyaan:
                    proses(pertanyaan)

        with kiri:
            tampil_dashboard()

        tampil_semar_melayang(terbuka=True)             # Semar tetap ada, tetapi transparan

elif mode == "Pemeriksaan Barang":
    tampil_pemeriksaan()

elif mode == "SEMAR CODE":
    tampil_semar_code()

elif mode == "SHIFT KEK":
    tampil_shift_kek()

elif mode == "Pengguna":
    tampil_pengguna()

else:  # ---------------------------- halaman Semar / percakapan (seperti sebelumnya) ----------------------------
    tampil_hero(kb)
    pertanyaan = st.chat_input("Tanyakan sesuatu pada SEMAR...", key="ci_percakapan")
    if not pertanyaan:
        pertanyaan = st.session_state.pop("tanya_cepat", None)
    tampil_riwayat()
    if not st.session_state.pesan and not pertanyaan:
        _tambahan = "" if _peran() == AK.PERAN_JASA else (
            " Dashboard bisa diatur lewat chat: coba &ldquo;tampilkan penindakan di Kendal&rdquo;.")
        st.markdown(padatkan(f"""
<div class="sambutan"><h3>Sugeng rawuh, silakan bertanya</h3>
<p>SEMAR menjawab hanya dari Database Pengetahuan dan website yang ditentukan. Kalau informasinya tidak ada di sana,
SEMAR akan mengatakannya terus terang, tanpa mengarang.{_tambahan}</p></div>"""), unsafe_allow_html=True)
        topik = list(dict.fromkeys(d.judul for d in kb.entri if d.judul))[:6]
        if topik:
            st.markdown('<div class="label-cepat">Coba tanyakan:</div>', unsafe_allow_html=True)
            tombol_cepat(topik, 3, "cepat", "Jelaskan: ")
    if pertanyaan:
        dash_baru = proses(pertanyaan)
        if dash_baru:                                   # perintah dashboard: pindah ke tampilan Dashboard
            st.session_state["_mode_baru"] = "Dashboard"
            st.session_state.chat_buka = True           # percakapan tetap terlihat di samping dashboard
            st.rerun()


# ===========================================================================
# SUARA: dijalankan paling akhir pada setiap putaran skrip
# ===========================================================================
render_ucapan()                  # ucapan yang tertunda (mis. setelah st.rerun)
pasang_suara(suara_aktif)        # pasang modul suara + selaraskan saklar "Suara SEMAR"
buka_sidebar_awal()              # sidebar terbuka di awal sesi (sekali saja)
