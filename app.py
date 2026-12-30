"""
Aplikasi Web Audit Sistem Informasi dengan COBIT 5 - Gabungan 4 Studi Kasus
Mata kuliah : Audit Sistem Informasi (AUSI) - Tugas 2
Teknologi   : Python + Streamlit + pandas

Satu aplikasi, empat menu (dipilih di sidebar kiri):
  1. PT PLN (Persero)              - sumber: app.py Guntur Eka Wicaksono
  2. PT Indofood Sukses Makmur Tbk - sumber: app.py Satriyo Akbar Firmansyah
  3. PT Sido Muncul Tbk (domain BAI) - sumber: notebook Mokhammad Luthfi Khakim
  4. CV Sumber Cahaya Elektrik     - sumber: notebook Ardiyan Wahyu Saputro
     (aslinya aplikasi Flask + HTML/JavaScript, ditulis ulang ke Streamlit)

Cara menjalankan (di terminal / CMD, di dalam folder file ini):
    pip install -r requirements.txt
    streamlit run app.py

Susunan file:
    BAGIAN 0   Pengaturan umum
    BAGIAN 1-4 Satu bagian per menu: data, perhitungan, lalu fungsi halaman_xxx()
    BAGIAN 5   Menu utama di sidebar dan penyimpan isian antar-menu

Tampilan: tema (CSS) dan komponen bersama ada di BAGIAN 0 (hero, chips, judul_bagian,
kartu, warnai). Logika perhitungan tiap menu tidak bergantung pada tampilan.

Aturan penamaan supaya empat aplikasi tidak saling bentrok:
    pln_ / PLN_   -> menu 1 (PLN)
    inf_ / INF_   -> menu 2 (Indofood)
    sm_  / SM_    -> menu 3 (Sido Muncul)
    sce_ / SCE_   -> menu 4 (Sumber Cahaya)
Semua key widget juga diberi awalan yang sama (pln_, inf_, sm_, sce_).
"""

# =====================================================================
# BAGIAN 0 - PENGATURAN UMUM
# =====================================================================
import html
import io
import json
import random
from datetime import date, datetime

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import streamlit as st

# Harus menjadi perintah Streamlit pertama dan hanya boleh dipanggil sekali.
st.set_page_config(page_title="Audit COBIT 5 - 4 Studi Kasus", page_icon="📊", layout="wide")

MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

# ---------------------------------------------------------------------
# Tema tampilan (CSS). Memakai warna transparan agar tetap nyaman dibaca
# pada mode terang maupun gelap. Ubah --aksen untuk mengganti warna utama.
# ---------------------------------------------------------------------
TEMA_CSS = """
<style>
:root { --aksen: #2563eb; --garis: rgba(127,127,127,.26); --kartu: rgba(127,127,127,.07); }
.block-container { padding-top: 4rem; padding-bottom: 3rem; max-width: 1180px; }
footer, [data-testid="stAppDeployButton"] { display: none !important; }

/* ---- Header tiap menu ---- */
.hero { display: flex; gap: 18px; align-items: center; border-radius: 20px; padding: 26px 30px;
        color: #fff; background: linear-gradient(120deg, var(--g1), var(--g2));
        box-shadow: 0 10px 28px rgba(0,0,0,.14); margin-bottom: 14px; }
.hero-ikon { font-size: 2.4rem; width: 64px; height: 64px; display: flex; align-items: center;
             justify-content: center; border-radius: 16px; background: rgba(255,255,255,.18); flex: none; }
.hero-judul { font-size: 1.75rem; font-weight: 700; line-height: 1.25; letter-spacing: -.01em; }
.hero-sub { margin-top: 4px; font-size: 1rem; opacity: .93; }
.hero-by { margin-top: 10px; font-size: .82rem; opacity: .85; }
.chips { display: flex; flex-wrap: wrap; gap: 8px; margin: 0 0 18px; }
.chip { padding: 5px 13px; border-radius: 999px; font-size: .8rem; font-weight: 500;
        border: 1px solid var(--garis); background: var(--kartu); }

/* ---- Judul bagian ---- */
.bagian { margin: 22px 0 10px; padding-left: 12px; border-left: 4px solid var(--aksen); }
.bagian h3 { margin: 0; padding: 0; font-size: 1.2rem; font-weight: 650; }
.bagian p { margin: 2px 0 0; font-size: .88rem; opacity: .72; }

/* ---- Kartu angka (st.metric) ---- */
[data-testid="stMetric"] { background: var(--kartu); border: 1px solid var(--garis);
        border-radius: 14px; padding: 14px 18px; }
[data-testid="stMetricLabel"] { opacity: .72; font-size: .85rem; }
[data-testid="stMetricValue"] { font-weight: 700; }

/* ---- Tab, tombol, expander ---- */
.stTabs [data-baseweb="tab-list"] { gap: 4px; }
.stTabs [data-baseweb="tab"] { padding: 9px 16px; border-radius: 10px 10px 0 0; font-weight: 550; }
.stButton button, .stDownloadButton button { border-radius: 10px; font-weight: 600; }
[data-testid="stExpander"] details { border-radius: 12px; }
[data-testid="stDataFrame"] { border-radius: 12px; }

/* ---- Kode proses dan lencana status ---- */
.kode { display: inline-block; padding: 2px 9px; margin-right: 6px; border-radius: 7px; font-size: .82rem;
        font-weight: 700; color: var(--aksen); background: rgba(37,99,235,.12); }
.lencana { display: inline-block; padding: 2px 11px; border-radius: 999px; font-size: .78rem; font-weight: 650; }

/* ---- Kartu domain (menu 4) ---- */
.kartu-domain { background: var(--kartu); border: 1px solid var(--garis); border-radius: 14px; padding: 14px 16px; }
.kartu-domain .dom { font-weight: 700; font-size: 1.05rem; }
.kartu-domain .persen { font-size: 1.7rem; font-weight: 750; margin: 2px 0 6px; }
.kartu-domain .info { font-size: .78rem; opacity: .7; margin-top: 8px; }
.bar { height: 8px; border-radius: 999px; background: rgba(127,127,127,.2); overflow: hidden; }
.bar > span { display: block; height: 100%; border-radius: 999px; }

/* ---- Sidebar ---- */
[data-testid="stSidebar"] .block-container { padding-top: 1rem; }
.brand { display: flex; gap: 11px; align-items: center; margin: 4px 0 14px; }
.brand-logo { width: 42px; height: 42px; border-radius: 12px; display: flex; align-items: center;
              justify-content: center; font-size: 1.3rem; color: #fff;
              background: linear-gradient(135deg, #2563eb, #7c3aed); flex: none; }
.brand-nama { font-weight: 700; line-height: 1.15; }
.brand-sub { font-size: .76rem; opacity: .65; }
.sisi-judul { margin: 14px 0 6px; font-size: .72rem; font-weight: 700; letter-spacing: .09em;
              text-transform: uppercase; opacity: .6; }
[data-testid="stSidebar"] [role="radiogroup"] { gap: 6px; }
[data-testid="stSidebar"] [role="radiogroup"] label { width: 100%; padding: 9px 12px; border-radius: 11px;
        border: 1px solid var(--garis); background: var(--kartu); cursor: pointer; }
[data-testid="stSidebar"] [role="radiogroup"] label:hover { border-color: var(--aksen); }
[data-testid="stSidebar"] [role="radiogroup"] label > div:first-child { display: none; }
[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) { background: var(--aksen); border-color: var(--aksen); }
[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) * { color: #fff !important; font-weight: 600; }
</style>
"""

# Warna status yang dipakai di banyak tabel
WARNA_BAIK, WARNA_SEDANG, WARNA_BURUK, WARNA_NETRAL = "#15803d", "#b45309", "#b91c1c", "#6b7280"


def terapkan_tema():
    st.markdown(TEMA_CSS, unsafe_allow_html=True)


def hero(judul, subjudul, penyusun, warna1, warna2, ikon):
    """Header besar di bagian atas setiap menu."""
    st.markdown(
        f'<div class="hero" style="--g1:{warna1};--g2:{warna2}">'
        f'<div class="hero-ikon">{ikon}</div>'
        f'<div><div class="hero-judul">{html.escape(judul)}</div>'
        f'<div class="hero-sub">{html.escape(subjudul)}</div>'
        f'<div class="hero-by">Disusun oleh <b>{html.escape(penyusun)}</b></div></div></div>',
        unsafe_allow_html=True,
    )


def chips(daftar):
    """Deretan label kecil berisi ringkasan isi menu."""
    isi = "".join(f'<span class="chip">{html.escape(c)}</span>' for c in daftar)
    st.markdown(f'<div class="chips">{isi}</div>', unsafe_allow_html=True)


def judul_bagian(teks, keterangan=""):
    """Judul bagian dengan garis aksen di kiri."""
    ket = f"<p>{html.escape(keterangan)}</p>" if keterangan else ""
    st.markdown(f'<div class="bagian"><h3>{html.escape(teks)}</h3>{ket}</div>', unsafe_allow_html=True)


def sisi_judul(teks):
    """Judul kecil bergaya kapital untuk sidebar."""
    st.markdown(f'<div class="sisi-judul">{html.escape(teks)}</div>', unsafe_allow_html=True)


def kode_proses(kode, nama):
    """Baris 'KODE nama proses' dengan kode berlatar warna."""
    st.markdown(f'<span class="kode">{html.escape(kode)}</span> <b>{html.escape(nama)}</b>', unsafe_allow_html=True)


def lencana(teks, warna):
    return (f'<span class="lencana" style="color:{warna};background:{warna}1f">'
            f'{html.escape(str(teks))}</span>')


def warnai(df, kolom, peta):
    """Mewarnai isi kolom tabel berdasarkan peta {nilai: warna}. Mengembalikan Styler."""
    def gaya(nilai):
        warna = peta.get(nilai)
        return f"color: {warna}; background-color: {warna}1f; font-weight: 600" if warna else ""
    return df.style.map(gaya, subset=[kolom])


def tampilkan_figur(fig):
    """Tampilkan grafik matplotlib lalu tutup supaya memori tidak menumpuk."""
    st.pyplot(fig)
    plt.close(fig)


def stempel_waktu():
    return datetime.now().strftime("%Y%m%d_%H%M")


# =====================================================================
# BAGIAN 1 - MENU 1: PT PLN (PERSERO)
# Sumber : app.py Guntur Eka Wicaksono
# Objek  : sistem layanan pelanggan dan tagihan digital
# Metode : 17 proses x 2 pertanyaan (Ya/Sebagian/Tidak), level kapabilitas
#          0-5, target level, gap, status, grafik radar dan grafik gap.
# =====================================================================
# --- Data COBIT 5: 5 domain, 17 proses, 34 pertanyaan audit ---
PLN_DOMAINS = [
    {"code": "EDM", "name": "Evaluate, Direct and Monitor", "procs": [
        {"id": "EDM01", "name": "Ensure Governance Framework Setting and Maintenance", "q": [
            {"t": "Apakah terdapat kerangka tata kelola TI yang ditetapkan manajemen dan selaras dengan tujuan bisnis layanan pelanggan?",
             "e": "Dokumen kebijakan/kerangka tata kelola TI, SK pembentukan komite TI"},
            {"t": "Apakah peran dan tanggung jawab pengambilan keputusan terkait TI (termasuk aplikasi layanan pelanggan dan tagihan digital) telah ditetapkan secara jelas?",
             "e": "Struktur organisasi TI, matriks RACI, uraian jabatan"},
        ]},
        {"id": "EDM03", "name": "Ensure Risk Optimisation", "q": [
            {"t": "Apakah manajemen telah menetapkan batas toleransi risiko TI yang berkaitan dengan layanan pelanggan dan tagihan digital?",
             "e": "Dokumen risk appetite, kebijakan manajemen risiko"},
            {"t": "Apakah risiko TI dievaluasi secara berkala dan hasilnya dilaporkan kepada pimpinan?",
             "e": "Laporan profil risiko TI, notulen rapat manajemen risiko"},
        ]},
        {"id": "EDM05", "name": "Ensure Stakeholder Transparency", "q": [
            {"t": "Apakah terdapat mekanisme pelaporan kinerja layanan TI kepada pemangku kepentingan (pimpinan dan pelanggan)?",
             "e": "Laporan kinerja TI, dasbor layanan, laporan tahunan"},
            {"t": "Apakah kebutuhan dan umpan balik pemangku kepentingan terkait layanan digital diidentifikasi dan ditindaklanjuti?",
             "e": "Hasil survei kepuasan pelanggan, log tindak lanjut masukan"},
        ]},
    ]},
    {"code": "APO", "name": "Align, Plan and Organise", "procs": [
        {"id": "APO02", "name": "Manage Strategy", "q": [
            {"t": "Apakah terdapat rencana strategis TI yang selaras dengan strategi bisnis perusahaan?",
             "e": "Dokumen rencana strategis/roadmap TI, rencana jangka panjang perusahaan"},
            {"t": "Apakah rencana strategis TI ditinjau dan diperbarui secara berkala?",
             "e": "Riwayat revisi dokumen strategi, notulen reviu strategi"},
        ]},
        {"id": "APO07", "name": "Manage Human Resources", "q": [
            {"t": "Apakah kebutuhan kompetensi dan jumlah SDM TI dipetakan serta dipenuhi?",
             "e": "Analisis kebutuhan SDM, peta kompetensi, data kepegawaian TI"},
            {"t": "Apakah terdapat program pelatihan dan pengembangan kompetensi bagi personel TI?",
             "e": "Rencana dan realisasi pelatihan, sertifikat pelatihan"},
        ]},
        {"id": "APO12", "name": "Manage Risk", "q": [
            {"t": "Apakah risiko yang berkaitan dengan sistem layanan pelanggan dan tagihan digital diidentifikasi, dinilai, dan didokumentasikan?",
             "e": "Risk register, hasil penilaian risiko"},
            {"t": "Apakah terdapat rencana mitigasi risiko dengan penanggung jawab dan tenggat yang jelas?",
             "e": "Rencana tindak mitigasi, laporan pemantauan risiko"},
        ]},
        {"id": "APO13", "name": "Manage Security", "q": [
            {"t": "Apakah terdapat kebijakan keamanan informasi yang disahkan dan disosialisasikan kepada seluruh pegawai?",
             "e": "Kebijakan keamanan informasi, bukti sosialisasi"},
            {"t": "Apakah sistem manajemen keamanan informasi dijalankan dan dievaluasi secara berkala (misalnya mengacu pada ISO/IEC 27001)?",
             "e": "Dokumen SMKI, laporan audit keamanan internal, sertifikat jika ada"},
        ]},
    ]},
    {"code": "BAI", "name": "Build, Acquire and Implement", "procs": [
        {"id": "BAI03", "name": "Manage Solutions Identification and Build", "q": [
            {"t": "Apakah pengembangan atau pengadaan aplikasi mengikuti metodologi yang baku (analisis kebutuhan, desain, pengujian)?",
             "e": "Dokumen SDLC, spesifikasi kebutuhan, dokumen desain sistem"},
            {"t": "Apakah sistem diuji dan disetujui pengguna sebelum diluncurkan ke lingkungan produksi?",
             "e": "Skenario dan hasil uji (UAT), berita acara serah terima"},
        ]},
        {"id": "BAI06", "name": "Manage Changes", "q": [
            {"t": "Apakah setiap perubahan pada sistem atau infrastruktur diajukan, dinilai dampaknya, dan disetujui secara formal?",
             "e": "Formulir permintaan perubahan, catatan persetujuan change advisory board"},
            {"t": "Apakah terdapat prosedur perubahan darurat dan rencana pemulihan (rollback) jika perubahan gagal?",
             "e": "Prosedur perubahan darurat, rencana rollback, log perubahan"},
        ]},
        {"id": "BAI09", "name": "Manage Assets", "q": [
            {"t": "Apakah aset TI (perangkat keras, perangkat lunak, lisensi) tercatat lengkap dan diperbarui?",
             "e": "Inventaris aset TI, daftar lisensi"},
            {"t": "Apakah terdapat prosedur pemeliharaan dan penghapusan aset TI yang aman?",
             "e": "Jadwal pemeliharaan, berita acara penghapusan aset"},
        ]},
    ]},
    {"code": "DSS", "name": "Deliver, Service and Support", "procs": [
        {"id": "DSS01", "name": "Manage Operations", "q": [
            {"t": "Apakah prosedur operasional harian sistem (pemantauan, backup, penjadwalan) didokumentasikan dan dijalankan?",
             "e": "SOP operasional, jadwal dan log backup, log pemantauan sistem"},
            {"t": "Apakah kondisi infrastruktur (server, jaringan, pusat data) dipantau untuk mencegah gangguan?",
             "e": "Laporan pemantauan, bukti sistem monitoring"},
        ]},
        {"id": "DSS02", "name": "Manage Service Requests and Incidents", "q": [
            {"t": "Apakah terdapat kanal dan prosedur penanganan keluhan atau insiden layanan (misalnya kegagalan pembayaran atau gangguan aplikasi)?",
             "e": "SOP penanganan insiden, data tiket helpdesk/kontak layanan"},
            {"t": "Apakah waktu penyelesaian insiden diukur terhadap target tingkat layanan (SLA) dan dievaluasi?",
             "e": "Dokumen SLA, laporan insiden dan waktu penyelesaian"},
        ]},
        {"id": "DSS04", "name": "Manage Continuity", "q": [
            {"t": "Apakah terdapat rencana keberlangsungan layanan dan pemulihan bencana (BCP/DRP) untuk sistem kritis?",
             "e": "Dokumen BCP/DRP, analisis dampak bisnis"},
            {"t": "Apakah rencana pemulihan diuji secara berkala dan hasilnya didokumentasikan?",
             "e": "Laporan uji simulasi DRP, bukti perbaikan hasil uji"},
        ]},
        {"id": "DSS05", "name": "Manage Security Services", "q": [
            {"t": "Apakah akses pengguna ke sistem dan data pelanggan dikendalikan berdasarkan hak akses dan dikaji ulang secara berkala?",
             "e": "Matriks hak akses, log akses, hasil reviu hak akses"},
            {"t": "Apakah terdapat perlindungan terhadap ancaman keamanan dan perlindungan data pribadi pelanggan (misalnya enkripsi dan pemantauan keamanan)?",
             "e": "Konfigurasi keamanan, laporan uji penetrasi, kebijakan perlindungan data pribadi"},
        ]},
    ]},
    {"code": "MEA", "name": "Monitor, Evaluate and Assess", "procs": [
        {"id": "MEA01", "name": "Monitor, Evaluate and Assess Performance and Conformance", "q": [
            {"t": "Apakah indikator kinerja TI ditetapkan, diukur, dan dilaporkan secara berkala?",
             "e": "Daftar KPI TI, laporan pengukuran kinerja"},
            {"t": "Apakah hasil pengukuran kinerja digunakan sebagai dasar perbaikan layanan?",
             "e": "Notulen reviu kinerja, rencana tindak perbaikan"},
        ]},
        {"id": "MEA02", "name": "Monitor, Evaluate and Assess the System of Internal Control", "q": [
            {"t": "Apakah pengendalian internal TI dipantau dan dievaluasi, termasuk melalui audit internal?",
             "e": "Program dan laporan audit internal TI"},
            {"t": "Apakah temuan audit atau kelemahan pengendalian ditindaklanjuti sampai selesai?",
             "e": "Matriks tindak lanjut temuan audit, status penyelesaian"},
        ]},
        {"id": "MEA03", "name": "Monitor, Evaluate and Assess Compliance with External Requirements", "q": [
            {"t": "Apakah peraturan dan standar eksternal yang berlaku bagi TI perusahaan (termasuk UU Pelindungan Data Pribadi) diidentifikasi?",
             "e": "Daftar peraturan dan persyaratan kepatuhan"},
            {"t": "Apakah kepatuhan terhadap peraturan tersebut dinilai secara berkala dan hasilnya dilaporkan?",
             "e": "Laporan kepatuhan, hasil asesmen kepatuhan"},
        ]},
    ]},
]


PLN_SKALA = {
    0: "Incomplete Process",
    1: "Performed Process",
    2: "Managed Process",
    3: "Established Process",
    4: "Predictable Process",
    5: "Optimising Process",
}
PLN_JAWABAN = {"Ya": 1.0, "Sebagian": 0.5, "Tidak": 0.0}
PLN_TARGET = 3
PLN_WARNA = {
    "Tercapai": "#2e7d32",
    "Perlu perbaikan": "#ef8f00",
    "Prioritas perbaikan": "#c62828",
}
PLN_PETA_STATUS = {"Tercapai": WARNA_BAIK, "Perlu perbaikan": WARNA_SEDANG, "Prioritas perbaikan": WARNA_BURUK}


# ---------------- Logika perhitungan (tanpa Streamlit) ----------------
def pln_semua_proses():
    """Daftar datar seluruh proses: (kode domain, proses)."""
    return [(d["code"], p) for d in PLN_DOMAINS for p in d["procs"]]


def pln_status_gap(gap):
    """Kategori berdasarkan gap (target dikurangi level saat ini)."""
    if gap <= 0:
        return "Tercapai"
    if gap <= 1:
        return "Perlu perbaikan"
    return "Prioritas perbaikan"


def pln_contoh_data():
    """Data CONTOH (simulasi) untuk mencoba program. Bukan hasil audit nyata."""
    level = {
        "EDM01": 2, "EDM03": 2, "EDM05": 3,
        "APO02": 3, "APO07": 2, "APO12": 2, "APO13": 3,
        "BAI03": 3, "BAI06": 2, "BAI09": 3,
        "DSS01": 3, "DSS02": 3, "DSS04": 2, "DSS05": 3,
        "MEA01": 2, "MEA02": 1, "MEA03": 3,
    }
    data = {}
    for _, p in pln_semua_proses():
        lv = level[p["id"]]
        if lv >= 3:
            jawab = ["Ya", "Ya"]
        elif lv == 2:
            jawab = ["Ya", "Sebagian"]
        else:
            jawab = ["Sebagian", "Tidak"]
        data[p["id"]] = {"level": lv, "target": PLN_TARGET, "jawaban": jawab}
    return data


def pln_data_kosong(target=PLN_TARGET):
    """Data awal: semua level 0 dan semua jawaban 'Tidak'."""
    return {
        p["id"]: {"level": 0, "target": target, "jawaban": ["Tidak"] * len(p["q"])}
        for _, p in pln_semua_proses()
    }


def pln_hitung_proses(data):
    """Tabel detail per proses.

    data: {id_proses: {"level": 0-5, "target": 0-5, "jawaban": ["Ya"/"Sebagian"/"Tidak", ...]}}
    """
    baris = []
    for kode, p in pln_semua_proses():
        if p["id"] not in data:
            raise ValueError(f"Data untuk proses {p['id']} belum diisi")
        isi = data[p["id"]]
        level, target = int(isi["level"]), int(isi["target"])
        if not (0 <= level <= 5 and 0 <= target <= 5):
            raise ValueError(f"Level/target {p['id']} harus 0 sampai 5")
        jawaban = isi["jawaban"]
        if len(jawaban) != len(p["q"]) or any(j not in PLN_JAWABAN for j in jawaban):
            raise ValueError(f"Jawaban {p['id']} tidak valid")
        kepatuhan = 100 * sum(PLN_JAWABAN[j] for j in jawaban) / len(jawaban)
        gap = target - level
        baris.append({
            "Domain": kode,
            "ID": p["id"],
            "Proses": p["name"],
            "Level": level,
            "Target": target,
            "Gap": gap,
            "Kepatuhan (%)": round(kepatuhan, 1),
            "Status": pln_status_gap(gap),
        })
    return pd.DataFrame(baris)


def _pln_baris_rekap(kode, nama, sub):
    level = sub["Level"].mean()
    target = sub["Target"].mean()
    gap = target - level
    return {
        "Domain": kode,
        "Nama Domain": nama,
        "Jumlah Proses": len(sub),
        "Rata-rata Level": round(level, 2),
        "Rata-rata Target": round(target, 2),
        "Gap": round(gap, 2),
        "Kepatuhan (%)": round(sub["Kepatuhan (%)"].mean(), 1),
        "Status": pln_status_gap(gap),
    }


def pln_rekap_domain(detail):
    """Rekapitulasi per domain, ditambah baris rata-rata keseluruhan proses."""
    nama = {d["code"]: d["name"] for d in PLN_DOMAINS}
    baris = []
    for kode in [d["code"] for d in PLN_DOMAINS]:
        sub = detail[detail["Domain"] == kode]
        baris.append(_pln_baris_rekap(kode, nama[kode], sub))
    baris.append(_pln_baris_rekap("Rata-rata", "Seluruh proses", detail))
    return pd.DataFrame(baris)


def pln_grafik_radar(rekap):
    """Radar: level saat ini vs target untuk tiap domain."""
    d = rekap[rekap["Domain"] != "Rata-rata"]
    label = list(d["Domain"])
    sudut = np.linspace(0, 2 * np.pi, len(label), endpoint=False).tolist()
    sudut += sudut[:1]
    fig, ax = plt.subplots(figsize=(5.5, 5.5), subplot_kw={"polar": True})
    fig.patch.set_facecolor("white")
    ax.set_facecolor("#f8fafc")
    ax.grid(color="#cbd5e1", linewidth=0.8)
    ax.spines["polar"].set_color("#cbd5e1")
    ax.tick_params(colors="#334155")
    nilai = d["Rata-rata Level"].tolist() + d["Rata-rata Level"].tolist()[:1]
    target = d["Rata-rata Target"].tolist() + d["Rata-rata Target"].tolist()[:1]
    ax.plot(sudut, nilai, "-o", linewidth=2, color="#2563eb", label="Level saat ini")
    ax.fill(sudut, nilai, alpha=0.18, color="#2563eb")
    ax.plot(sudut, target, "--", linewidth=2, color="#c62828", label="Target")
    ax.set_xticks(sudut[:-1])
    ax.set_xticklabels(label, fontsize=11)
    ax.set_ylim(0, 5)
    ax.set_yticks(range(0, 6))
    ax.set_title("Level kapabilitas per domain COBIT 5", pad=18, color="#0f172a", fontweight="bold")
    ax.legend(loc="upper right", bbox_to_anchor=(1.3, 1.1))
    fig.tight_layout()
    return fig


def pln_grafik_gap(detail):
    """Batang horizontal: gap tiap proses, diurutkan dari yang terbesar."""
    d = detail.sort_values(["Gap", "ID"], ascending=[True, False])
    fig, ax = plt.subplots(figsize=(7, 0.38 * len(d) + 1.4))
    fig.patch.set_facecolor("white")
    ax.set_facecolor("white")
    for sisi in ("top", "right", "left"):
        ax.spines[sisi].set_visible(False)
    ax.grid(axis="x", color="#e2e8f0")
    ax.set_axisbelow(True)
    warna = [PLN_WARNA[s] for s in d["Status"]]
    ax.barh(d["ID"], d["Gap"], color=warna)
    for y, (g, lv) in enumerate(zip(d["Gap"], d["Level"])):
        ax.text(g + (0.05 if g >= 0 else -0.05), y, f"{g}  (level {lv})",
                va="center", ha="left" if g >= 0 else "right", fontsize=8)
    ax.axvline(0, color="#555", linewidth=0.8)
    ax.set_xlabel("Gap = target - level saat ini")
    ax.set_title("Gap kapabilitas per proses", color="#0f172a", fontweight="bold")
    ax.set_xlim(min(-1, d["Gap"].min() - 1), max(d["Gap"].max() + 1.5, 1.5))
    handles = [plt.Rectangle((0, 0), 1, 1, color=c) for c in PLN_WARNA.values()]
    ax.legend(handles, list(PLN_WARNA), loc="lower right", fontsize=8)
    fig.tight_layout()
    return fig


def pln_kesimpulan(detail, rekap):
    """Kesimpulan otomatis dalam bentuk daftar kalimat."""
    total = rekap[rekap["Domain"] == "Rata-rata"].iloc[0]
    domain = rekap[rekap["Domain"] != "Rata-rata"]
    terendah = domain.sort_values("Rata-rata Level").iloc[0]
    tertinggi = domain.sort_values("Rata-rata Level").iloc[-1]
    prioritas = detail[detail["Status"] == "Prioritas perbaikan"].sort_values("Gap", ascending=False)
    tercapai = detail[detail["Status"] == "Tercapai"]
    baris = [
        f"Rata-rata level kapabilitas seluruh proses adalah {total['Rata-rata Level']:.2f} "
        f"dari target {total['Rata-rata Target']:.2f} (gap {total['Gap']:.2f}), "
        f"atau setara '{PLN_SKALA[int(round(total['Rata-rata Level']))]}'.",
        f"Domain dengan level tertinggi adalah {tertinggi['Domain']} ({tertinggi['Rata-rata Level']:.2f}); "
        f"yang terendah adalah {terendah['Domain']} ({terendah['Rata-rata Level']:.2f}).",
        f"{len(tercapai)} dari {len(detail)} proses sudah mencapai target.",
    ]
    if len(prioritas):
        daftar = ", ".join(f"{r.ID} (gap {r.Gap})" for r in prioritas.itertuples())
        baris.append(f"Proses yang menjadi prioritas perbaikan (gap lebih dari 1): {daftar}.")
    else:
        baris.append("Tidak ada proses dengan gap lebih dari 1.")
    return baris


# ---------------- Tampilan Streamlit ----------------
def pln_kunci(jenis, id_proses, i=None):
    dasar = f"pln_{jenis}_{id_proses}"
    return dasar if i is None else f"{dasar}_{i}"


def pln_isi_state(data):
    """Tulis data penilaian ke session_state (dipakai tombol contoh/reset)."""
    for _, p in pln_semua_proses():
        isi = data[p["id"]]
        st.session_state[pln_kunci("lvl", p["id"])] = isi["level"]
        st.session_state[pln_kunci("tgt", p["id"])] = isi["target"]
        for i, j in enumerate(isi["jawaban"]):
            st.session_state[pln_kunci("ans", p["id"], i)] = j


def pln_muat_contoh():
    pln_isi_state(pln_contoh_data())
    st.session_state["pln_mode_contoh"] = True


def pln_reset():
    pln_isi_state(pln_data_kosong())
    st.session_state["pln_mode_contoh"] = False


def pln_ambil_data():
    data = {}
    for _, p in pln_semua_proses():
        data[p["id"]] = {
            "level": st.session_state[pln_kunci("lvl", p["id"])],
            "target": st.session_state[pln_kunci("tgt", p["id"])],
            "jawaban": [st.session_state[pln_kunci("ans", p["id"], i)] for i in range(len(p["q"]))],
        }
    return data


def halaman_pln():
    if "pln_siap" not in st.session_state:
        pln_isi_state(pln_data_kosong())
        st.session_state["pln_mode_contoh"] = False
        st.session_state["pln_siap"] = True

    # ---- Sidebar ----
    with st.sidebar:
        sisi_judul("Identitas")
        nama = st.text_input("Nama", placeholder="[Nama Lengkap]", key="pln_nama")
        nim = st.text_input("NIM", placeholder="[NIM]", key="pln_nim")
        kelas = st.text_input("Kelas", placeholder="[Kelas]", key="pln_kelas")
        sisi_judul("Data")
        st.button("Muat data contoh", on_click=pln_muat_contoh, width="stretch")
        st.button("Reset semua isian", on_click=pln_reset, width="stretch")
        st.caption("Data contoh hanya simulasi untuk mencoba aplikasi, bukan hasil audit nyata PLN.")
        sisi_judul("Skala kapabilitas")
        for k, v in PLN_SKALA.items():
            st.caption(f"**{k}** - {v}")

    hero("PT PLN (Persero)", "Audit sistem layanan pelanggan dan tagihan digital dengan COBIT 5",
         "Guntur Eka Wicaksono", "#1d4ed8", "#0891b2", "⚡")
    chips(["COBIT 5", f"{len(PLN_DOMAINS)} domain", f"{len(pln_semua_proses())} proses",
           f"{sum(len(p['q']) for _, p in pln_semua_proses())} pertanyaan", "Level kapabilitas 0-5"])

    if st.session_state.get("pln_mode_contoh"):
        st.warning(
            "Isian awal berasal dari data contoh (simulasi). Ubah nilai sesuai hasil audit "
            "sebenarnya atau tekan Reset sebelum dipakai sebagai laporan."
        )

    tab_input, tab_hasil, tab_info = st.tabs(["Input penilaian", "Hasil dan rekap", "Tentang menu ini"])

    # ---- Tab input ----
    with tab_input:
        st.write(
            "Jawab setiap pertanyaan audit (Ya, Sebagian, atau Tidak), lalu tentukan "
            "level kapabilitas dan target level untuk setiap proses."
        )
        tab_domain = st.tabs([f"{d['code']}" for d in PLN_DOMAINS])
        for tab, d in zip(tab_domain, PLN_DOMAINS):
            with tab:
                judul_bagian(f"{d['code']} - {d['name']}")
                for p in d["procs"]:
                    with st.container(border=True):
                        kode_proses(p["id"], p["name"])
                        kiri, kanan = st.columns([3, 1])
                        with kiri:
                            for i, q in enumerate(p["q"]):
                                st.radio(
                                    q["t"], list(PLN_JAWABAN), key=pln_kunci("ans", p["id"], i),
                                    horizontal=True, help=f"Bukti yang diperiksa: {q['e']}",
                                )
                        with kanan:
                            st.slider("Level saat ini (0-5)", 0, 5, key=pln_kunci("lvl", p["id"]))
                            st.slider("Target level (0-5)", 0, 5, key=pln_kunci("tgt", p["id"]))

    # ---- Tab hasil ----
    with tab_hasil:
        detail = pln_hitung_proses(pln_ambil_data())
        rekap = pln_rekap_domain(detail)
        total = rekap[rekap["Domain"] == "Rata-rata"].iloc[0]

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Rata-rata level", f"{total['Rata-rata Level']:.2f}")
        m2.metric("Rata-rata target", f"{total['Rata-rata Target']:.2f}")
        m3.metric("Gap", f"{total['Gap']:.2f}")
        m4.metric("Kepatuhan", f"{total['Kepatuhan (%)']:.1f}%")

        judul_bagian("Rekapitulasi per domain")
        st.dataframe(warnai(rekap, "Status", PLN_PETA_STATUS), hide_index=True, width="stretch")

        judul_bagian("Grafik")
        g1, g2 = st.columns(2)
        with g1:
            tampilkan_figur(pln_grafik_radar(rekap))
        with g2:
            tampilkan_figur(pln_grafik_gap(detail))

        judul_bagian("Detail per proses")
        st.dataframe(warnai(detail, "Status", PLN_PETA_STATUS), hide_index=True, width="stretch")

        judul_bagian("Kesimpulan otomatis")
        with st.container(border=True):
            for kalimat in pln_kesimpulan(detail, rekap):
                st.markdown(f"- {kalimat}")

        judul_bagian("Unduh hasil")
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as xl:
            pd.DataFrame({
                "Keterangan": ["Nama", "NIM", "Kelas", "Objek audit"],
                "Isi": [nama or "[Nama]", nim or "[NIM]", kelas or "[Kelas]",
                        "PT PLN (Persero) - layanan pelanggan dan tagihan digital"],
            }).to_excel(xl, sheet_name="Identitas", index=False)
            rekap.to_excel(xl, sheet_name="Rekap Domain", index=False)
            detail.to_excel(xl, sheet_name="Detail Proses", index=False)
        d1, d2 = st.columns(2)
        d1.download_button(
            "Unduh Excel (.xlsx)", buf.getvalue(), "hasil_audit_cobit_pln.xlsx",
            MIME_XLSX, width="stretch",
        )
        d2.download_button(
            "Unduh detail (.csv)", detail.to_csv(index=False).encode("utf-8"),
            "detail_audit_cobit_pln.csv", "text/csv", width="stretch",
        )

    # ---- Tab info ----
    with tab_info:
        st.markdown(
            """
**Cara kerja**
1. Setiap proses COBIT memiliki dua pertanyaan audit. Jawaban Ya bernilai 1, Sebagian 0,5, dan Tidak 0, lalu dirata-ratakan menjadi persentase kepatuhan.
2. Auditor menentukan level kapabilitas (0-5) dan target level tiap proses. Gap = target dikurangi level saat ini.
3. Status: **Tercapai** (gap 0 atau kurang), **Perlu perbaikan** (gap 1), **Prioritas perbaikan** (gap lebih dari 1).
4. Rekap domain dihitung dari rata-rata proses di dalam domain. Baris rata-rata keseluruhan dihitung dari seluruh proses.

**Domain COBIT 5 yang dinilai:** EDM, APO, BAI, DSS, dan MEA (17 proses, 34 pertanyaan).
"""
        )


# =====================================================================
# BAGIAN 2 - MENU 2: PT INDOFOOD SUKSES MAKMUR TBK
# Sumber : app.py Akbar
# Metode : 37 proses COBIT 5, hasil Ya/Sebagian/Tidak, level aktual dan
#          target, rekap domain, dashboard, draft temuan otomatis, ekspor
#          Excel/CSV, serta simpan dan muat progres (JSON).
# =====================================================================
# --- Data kerangka kerja COBIT 5 (5 domain, 37 proses) ---
INF_DOMAIN = [
    {"kode": "EDM", "nama": "Evaluate, Direct and Monitor",
     "deskripsi": "Tata kelola TI: dewan direksi mengevaluasi, mengarahkan, dan memantau pemanfaatan TI.",
     "proses": [
        ("EDM01", "Ensure Governance Framework Setting and Maintenance", "Apakah kerangka tata kelola TI telah ditetapkan, disetujui Direksi, dan ditinjau secara berkala?", "Piagam/kebijakan tata kelola TI, notulen rapat Direksi atau Komite TI, struktur organisasi"),
        ("EDM02", "Ensure Benefits Delivery", "Apakah investasi TI (mis. ERP, sistem distribusi, sistem pabrik) dievaluasi manfaatnya terhadap tujuan bisnis?", "Business case, laporan realisasi manfaat, KPI TI"),
        ("EDM03", "Ensure Risk Optimisation", "Apakah selera risiko (risk appetite) TI ditetapkan dan terintegrasi dengan manajemen risiko perusahaan?", "Kebijakan manajemen risiko, risk register, laporan profil risiko"),
        ("EDM04", "Ensure Resource Optimisation", "Apakah SDM, anggaran, dan infrastruktur TI dialokasikan secara optimal sesuai prioritas bisnis?", "Anggaran TI, rencana kapasitas, rencana SDM TI"),
        ("EDM05", "Ensure Stakeholder Transparency", "Apakah kinerja dan kepatuhan TI dilaporkan secara transparan kepada pemangku kepentingan?", "Laporan kinerja TI, laporan tahunan, laporan kepatuhan"),
     ]},
    {"kode": "APO", "nama": "Align, Plan and Organise",
     "deskripsi": "Perencanaan dan pengorganisasian TI agar selaras dengan strategi bisnis.",
     "proses": [
        ("APO01", "Manage the IT Management Framework", "Apakah kebijakan, standar, dan SOP TI telah terdokumentasi, disahkan, dan dikomunikasikan?", "Dokumen kebijakan & SOP TI, bukti sosialisasi, daftar distribusi dokumen"),
        ("APO02", "Manage Strategy", "Apakah rencana strategis TI selaras dengan strategi bisnis grup dan ditinjau berkala?", "Renstra/roadmap TI, strategi bisnis, notulen reviu"),
        ("APO03", "Manage Enterprise Architecture", "Apakah arsitektur enterprise (bisnis, data, aplikasi, infrastruktur) terdokumentasi dan dipelihara?", "Diagram arsitektur, inventaris aplikasi, kamus data"),
        ("APO04", "Manage Innovation", "Apakah terdapat proses evaluasi teknologi baru untuk meningkatkan nilai bisnis?", "Kajian teknologi, proposal inovasi, hasil uji coba (pilot)"),
        ("APO05", "Manage Portfolio", "Apakah program dan proyek TI diprioritaskan melalui mekanisme portofolio yang jelas?", "Daftar portofolio proyek, kriteria prioritas, persetujuan investasi"),
        ("APO06", "Manage Budget and Costs", "Apakah anggaran TI disusun, dipantau realisasinya, dan deviasi dianalisis?", "RKAP TI, laporan realisasi anggaran, analisis varians"),
        ("APO07", "Manage Human Resources", "Apakah kompetensi, pelatihan, dan rencana suksesi/backup personel kunci TI dikelola?", "Matriks kompetensi, rencana pelatihan, data turnover"),
        ("APO08", "Manage Relationships", "Apakah hubungan TI dengan unit bisnis dikelola secara terstruktur?", "Notulen pertemuan, survei kepuasan, daftar PIC bisnis"),
        ("APO09", "Manage Service Agreements", "Apakah layanan TI memiliki SLA/OLA yang terdefinisi dan dipantau pencapaiannya?", "Katalog layanan, dokumen SLA/OLA, laporan pencapaian SLA"),
        ("APO10", "Manage Suppliers", "Apakah vendor/penyedia TI (termasuk cloud dan outsourcing) diseleksi, dikontrol, dan dievaluasi kinerjanya?", "Kontrak vendor, evaluasi vendor, perjanjian kerahasiaan"),
        ("APO11", "Manage Quality", "Apakah standar dan sistem manajemen mutu TI diterapkan dan diukur?", "Standar mutu, hasil reviu kualitas, laporan perbaikan"),
        ("APO12", "Manage Risk", "Apakah risiko TI diidentifikasi, dianalisis, dan ditindaklanjuti dengan rencana mitigasi?", "Risk register TI, hasil asesmen risiko, rencana mitigasi"),
        ("APO13", "Manage Security", "Apakah sistem manajemen keamanan informasi (ISMS) ditetapkan, diterapkan, dan dievaluasi?", "Kebijakan keamanan informasi, sertifikasi/asesmen ISMS, laporan audit keamanan"),
     ]},
    {"kode": "BAI", "nama": "Build, Acquire and Implement",
     "deskripsi": "Pengadaan, pengembangan, dan implementasi solusi TI serta pengelolaan perubahan.",
     "proses": [
        ("BAI01", "Manage Programmes and Projects", "Apakah proyek TI dikelola dengan metodologi baku (rencana, jadwal, risiko, pelaporan)?", "Project charter, rencana proyek, laporan progres, lessons learned"),
        ("BAI02", "Manage Requirements Definition", "Apakah kebutuhan bisnis dan sistem didefinisikan, divalidasi, dan disetujui pengguna?", "Dokumen kebutuhan (BRD/SRS), matriks keterlacakan, persetujuan pengguna"),
        ("BAI03", "Manage Solutions Identification and Build", "Apakah pengembangan/pengadaan solusi mengikuti standar dan melalui pengujian yang memadai?", "Desain solusi, skenario & hasil uji (UAT), standar pengembangan aman"),
        ("BAI04", "Manage Availability and Capacity", "Apakah ketersediaan dan kapasitas sistem kritis dipantau dan diproyeksikan?", "Laporan kapasitas, monitoring uptime, rencana peningkatan kapasitas"),
        ("BAI05", "Manage Organisational Change Enablement", "Apakah dampak perubahan sistem terhadap organisasi dikelola (komunikasi, pelatihan pengguna)?", "Rencana komunikasi perubahan, materi pelatihan, daftar hadir"),
        ("BAI06", "Manage Changes", "Apakah perubahan sistem diajukan, dinilai, disetujui, diuji, dan didokumentasikan (change management)?", "Formulir permintaan perubahan, log perubahan, persetujuan CAB"),
        ("BAI07", "Manage Change Acceptance and Transitioning", "Apakah serah terima ke produksi didahului UAT, rencana rollback, dan persetujuan formal?", "Berita acara UAT, rencana migrasi/rollback, sign-off go-live"),
        ("BAI08", "Manage Knowledge", "Apakah pengetahuan sistem (manual, dokumentasi teknis) tersedia dan dimutakhirkan?", "Repositori pengetahuan, manual pengguna, dokumentasi teknis"),
        ("BAI09", "Manage Assets", "Apakah aset TI (perangkat keras, perangkat lunak, lisensi) diinventarisasi dan dikelola siklus hidupnya?", "Daftar aset TI, register lisensi, laporan stock opname aset"),
        ("BAI10", "Manage Configuration", "Apakah konfigurasi sistem dan item konfigurasi (CMDB) dicatat dan dikendalikan?", "CMDB, baseline konfigurasi, laporan audit konfigurasi"),
     ]},
    {"kode": "DSS", "nama": "Deliver, Service and Support",
     "deskripsi": "Penyampaian layanan operasional TI, dukungan pengguna, kontinuitas, dan keamanan.",
     "proses": [
        ("DSS01", "Manage Operations", "Apakah operasional TI (job scheduling, backup, pemantauan, pusat data) berjalan sesuai prosedur?", "SOP operasional, log job & backup, laporan monitoring, kontrol akses fisik data center"),
        ("DSS02", "Manage Service Requests and Incidents", "Apakah permintaan layanan dan insiden dicatat, diprioritaskan, diselesaikan, dan dilaporkan?", "Log service desk, laporan insiden, metrik waktu penyelesaian"),
        ("DSS03", "Manage Problems", "Apakah akar penyebab insiden berulang dianalisis dan ditindaklanjuti?", "Register masalah, laporan root cause analysis, tindakan korektif"),
        ("DSS04", "Manage Continuity", "Apakah BCP/DRP tersedia, diuji, dan dimutakhirkan untuk sistem kritis?", "Dokumen BCP/DRP, hasil uji DR, RTO/RPO, bukti pemulihan backup"),
        ("DSS05", "Manage Security Services", "Apakah kontrol keamanan (akses logis, antivirus, patching, firewall, hak akses) efektif?", "Daftar user & hak akses, log akses, hasil vulnerability scan/pentest, laporan patching"),
        ("DSS06", "Manage Business Process Controls", "Apakah kontrol aplikasi (input, proses, output, segregation of duties) pada proses bisnis kritis memadai?", "Matriks SoD, laporan exception, hasil pengujian kontrol aplikasi"),
     ]},
    {"kode": "MEA", "nama": "Monitor, Evaluate and Assess",
     "deskripsi": "Pemantauan kinerja, evaluasi pengendalian internal, dan kepatuhan terhadap regulasi.",
     "proses": [
        ("MEA01", "Monitor, Evaluate and Assess Performance and Conformance", "Apakah kinerja TI diukur dengan indikator yang jelas dan hasilnya ditindaklanjuti?", "Dashboard KPI/KRI TI, laporan kinerja bulanan, tindak lanjut hasil"),
        ("MEA02", "Monitor, Evaluate and Assess the System of Internal Control", "Apakah efektivitas pengendalian internal TI dievaluasi dan kelemahan diperbaiki?", "Laporan audit internal/eksternal, self-assessment kontrol, status tindak lanjut temuan"),
        ("MEA03", "Monitor, Evaluate and Assess Compliance with External Requirements", "Apakah kepatuhan terhadap regulasi (UU PDP, UU ITE, ketentuan OJK/BEI) dipantau?", "Daftar regulasi, matriks kepatuhan, laporan kepatuhan, bukti perlindungan data pribadi"),
     ]},
]


# Pilihan penilaian
INF_OPSI = ["Belum dinilai", "Ya", "Sebagian", "Tidak"]
INF_SKOR = {"Ya": 1.0, "Sebagian": 0.5, "Tidak": 0.0}   # untuk persentase kepatuhan
INF_LEVEL = {
    0: "0 - Incomplete", 1: "1 - Performed", 2: "2 - Managed",
    3: "3 - Established", 4: "4 - Predictable", 5: "5 - Optimising",
}
INF_IKON = {"Belum dinilai": "⚪", "Ya": "🟢", "Sebagian": "🟡", "Tidak": "🔴"}
INF_PETA_HASIL = {"Ya": WARNA_BAIK, "Sebagian": WARNA_SEDANG, "Tidak": WARNA_BURUK, "Belum dinilai": WARNA_NETRAL}
INF_PETA_RISIKO = {"Tinggi": WARNA_BURUK, "Sedang": WARNA_SEDANG, "Rendah": WARNA_BAIK}
INF_TARGET = 3   # target umum: proses 'Established' (terdefinisi baku)

# Teks otomatis untuk temuan (silakan diubah sesuai kebutuhan tugas)
INF_DAMPAK = {
    "EDM": "Arah dan pengawasan TI oleh pimpinan lemah sehingga investasi dan risiko TI kurang terkendali.",
    "APO": "Perencanaan dan pengorganisasian TI tidak selaras dengan bisnis sehingga sumber daya terpakai tidak efektif.",
    "BAI": "Solusi atau perubahan sistem berisiko gagal, tidak sesuai kebutuhan, atau menimbulkan gangguan operasional.",
    "DSS": "Layanan operasional terganggu dan keamanan/kontinuitas sistem kritis berisiko tidak terjaga.",
    "MEA": "Kinerja, pengendalian, dan kepatuhan TI tidak terpantau sehingga penyimpangan terlambat terdeteksi.",
}
INF_REKOM = {
    "EDM": "Tetapkan/perbarui kebijakan dan mekanisme evaluasi serta pelaporan tata kelola TI kepada Direksi.",
    "APO": "Dokumentasikan dan sosialisasikan kebijakan, rencana, dan prosedur pengelolaan TI yang selaras strategi bisnis.",
    "BAI": "Terapkan prosedur baku pengelolaan proyek, perubahan, dan serah terima sistem lengkap dengan bukti persetujuan.",
    "DSS": "Perkuat prosedur operasional, penanganan insiden, kontinuitas, dan kontrol keamanan serta lakukan pengujian berkala.",
    "MEA": "Tetapkan indikator kinerja dan jadwal evaluasi kontrol serta matriks kepatuhan regulasi yang ditinjau berkala.",
}


# ---------------- Logika perhitungan (tanpa Streamlit) ----------------
def inf_daftar_proses():
    """Mengubah struktur INF_DOMAIN menjadi daftar datar (flat list)."""
    hasil = []
    for d in INF_DOMAIN:
        for kode, nama, tanya, bukti in d["proses"]:
            hasil.append({"domain": d["kode"], "kode": kode, "proses": nama,
                          "pertanyaan": tanya, "bukti": bukti})
    return hasil


def inf_jawaban_kosong():
    """Membuat jawaban awal: semua proses 'Belum dinilai'."""
    return {p["kode"]: {"hasil": "Belum dinilai", "level": 0,
                        "target": INF_TARGET, "catatan": ""}
            for p in inf_daftar_proses()}


def inf_buat_df_penilaian(jawaban):
    """Menggabungkan data proses dengan jawaban auditor menjadi satu tabel."""
    baris = []
    for p in inf_daftar_proses():
        j = jawaban.get(p["kode"], {"hasil": "Belum dinilai", "level": 0,
                                    "target": INF_TARGET, "catatan": ""})
        gap = max(int(j["target"]) - int(j["level"]), 0)
        baris.append({
            "Domain": p["domain"], "Kode": p["kode"], "Proses": p["proses"],
            "Pertanyaan Audit": p["pertanyaan"], "Hasil": j["hasil"],
            "Level Aktual": int(j["level"]), "Level Target": int(j["target"]),
            "Gap": gap, "Catatan": j["catatan"],
        })
    return pd.DataFrame(baris)


def inf_buat_rekap_domain(df):
    """Rekap per domain. Hanya proses yang SUDAH dinilai yang dihitung."""
    baris = []
    for d in INF_DOMAIN:
        sub = df[df["Domain"] == d["kode"]]
        dinilai = sub[sub["Hasil"] != "Belum dinilai"]
        n = len(dinilai)
        if n:
            skor = dinilai["Hasil"].map(INF_SKOR).mean() * 100
            aktual, target = dinilai["Level Aktual"].mean(), dinilai["Level Target"].mean()
        else:
            skor = aktual = target = 0.0
        baris.append({
            "Domain": d["kode"], "Nama Domain": d["nama"],
            "Jumlah Proses": len(sub), "Sudah Dinilai": n,
            "Level Aktual": round(aktual, 2), "Level Target": round(target, 2),
            "Gap": round(max(target - aktual, 0), 2),
            "Kepatuhan (%)": round(skor, 1),
        })
    return pd.DataFrame(baris)


def inf_ringkasan_total(df):
    """Angka ringkasan untuk seluruh audit."""
    dinilai = df[df["Hasil"] != "Belum dinilai"]
    n = len(dinilai)
    return {
        "total_proses": len(df), "dinilai": n,
        "progres_pct": round(n / len(df) * 100, 1) if len(df) else 0,
        "rata_level": round(dinilai["Level Aktual"].mean(), 2) if n else 0.0,
        "kepatuhan_pct": round(dinilai["Hasil"].map(INF_SKOR).mean() * 100, 1) if n else 0.0,
    }


def inf_tingkat_risiko(hasil, gap):
    """Aturan sederhana penentuan tingkat risiko temuan (boleh Anda ubah)."""
    if hasil == "Tidak" or gap >= 2:
        return "Tinggi"
    if hasil == "Sebagian" or gap == 1:
        return "Sedang"
    return "Rendah"


def inf_buat_temuan(df):
    """Membuat draft temuan otomatis untuk proses yang bermasalah."""
    baris = []
    dinilai = df[df["Hasil"] != "Belum dinilai"]
    for _, r in dinilai.iterrows():
        if r["Hasil"] == "Ya" and r["Gap"] == 0:
            continue   # tidak ada masalah -> tidak jadi temuan
        deskripsi = (f"Aktivitas '{r['Pertanyaan Audit']}' dinilai {r['Hasil']}. "
                     f"Level kapabilitas aktual {r['Level Aktual']} dari target {r['Level Target']}.")
        if str(r["Catatan"]).strip():
            deskripsi += f" Catatan auditor: {r['Catatan']}"
        baris.append({
            "No": len(baris) + 1, "Ref. Proses": r["Kode"],
            "Deskripsi Temuan": deskripsi,
            "Kriteria": f"COBIT 5 - {r['Kode']} {r['Proses']}",
            "Dampak / Risiko": INF_DAMPAK[r["Domain"]],
            "Rekomendasi": INF_REKOM[r["Domain"]],
            "Tingkat Risiko": inf_tingkat_risiko(r["Hasil"], r["Gap"]),
        })
    kolom = ["No", "Ref. Proses", "Deskripsi Temuan", "Kriteria",
             "Dampak / Risiko", "Rekomendasi", "Tingkat Risiko"]
    return pd.DataFrame(baris, columns=kolom)


def inf_cek_konsistensi(df):
    """Mencari penilaian yang janggal supaya auditor memeriksa ulang."""
    pesan = []
    for _, r in df[df["Hasil"] != "Belum dinilai"].iterrows():
        if r["Hasil"] == "Ya" and r["Level Aktual"] <= 1:
            pesan.append(f"{r['Kode']}: hasil 'Ya' tetapi level hanya {r['Level Aktual']}. Periksa lagi.")
        if r["Hasil"] == "Tidak" and r["Level Aktual"] >= 3:
            pesan.append(f"{r['Kode']}: hasil 'Tidak' tetapi level {r['Level Aktual']}. Periksa lagi.")
    return pesan


def inf_ekspor_excel(info, df, rekap, temuan):
    """Membuat file Excel (dalam memori) berisi 4 sheet. Mengembalikan bytes."""
    buf = io.BytesIO()
    info_df = pd.DataFrame(list(info.items()), columns=["Keterangan", "Isi"])
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        info_df.to_excel(xw, sheet_name="Info Audit", index=False)
        df.to_excel(xw, sheet_name="Penilaian", index=False)
        rekap.to_excel(xw, sheet_name="Rekap Domain", index=False)
        temuan.to_excel(xw, sheet_name="Temuan", index=False)
        for ws in xw.book.worksheets:          # lebar kolom otomatis
            for kolom in ws.columns:
                panjang = max(len(str(c.value)) if c.value is not None else 0 for c in kolom)
                ws.column_dimensions[kolom[0].column_letter].width = min(panjang + 2, 60)
            ws.freeze_panes = "A2"
    return buf.getvalue()


def inf_ekspor_json(info, jawaban):
    """Menyimpan progres audit ke teks JSON agar bisa dilanjutkan nanti."""
    return json.dumps({"info": info, "jawaban": jawaban}, ensure_ascii=False, indent=2)


def inf_impor_json(teks):
    """Membaca progres yang tersimpan. Mengembalikan (info, jawaban)."""
    data = json.loads(teks)
    jawaban = inf_jawaban_kosong()
    for kode, nilai in data.get("jawaban", {}).items():
        if kode in jawaban:
            jawaban[kode].update(nilai)
    return data.get("info", {}), jawaban


def inf_contoh_jawaban(seed=42):
    """DATA CONTOH (dummy) untuk mencoba aplikasi. Bukan hasil audit sungguhan!"""
    acak = random.Random(seed)
    jawaban = inf_jawaban_kosong()
    for kode in jawaban:
        hasil = acak.choices(["Ya", "Sebagian", "Tidak"], weights=[45, 40, 15])[0]
        level = {"Ya": acak.choice([3, 4]), "Sebagian": acak.choice([2, 2, 3]),
                 "Tidak": acak.choice([0, 1])}[hasil]
        jawaban[kode] = {"hasil": hasil, "level": level, "target": INF_TARGET,
                         "catatan": "Data contoh (dummy) - ganti dengan temuan sebenarnya."}
    return jawaban


# ---------------- Tampilan Streamlit ----------------
INF_KUNCI_INFO = {"Auditor": "inf_info_auditor", "Auditee": "inf_info_auditee",
                  "Unit/Divisi": "inf_info_unit", "Periode Audit": "inf_info_periode",
                  "Lokasi": "inf_info_lokasi"}


def inf_terapkan_ke_state(jawaban, info=None):
    for kode, nilai in jawaban.items():
        for nama, isi in nilai.items():
            st.session_state[f"inf_{nama}_{kode}"] = isi
    for label, kunci in INF_KUNCI_INFO.items():
        if info and label in info:
            st.session_state[kunci] = info[label]


def inf_ambil_jawaban():
    return {p["kode"]: {n: st.session_state[f"inf_{n}_{p['kode']}"]
                        for n in ("hasil", "level", "target", "catatan")}
            for p in inf_daftar_proses()}


def inf_ambil_info():
    info = {"Nama Perusahaan": "PT Indofood Sukses Makmur Tbk", "Kerangka Kerja": "COBIT 5"}
    info.update({label: st.session_state[kunci] for label, kunci in INF_KUNCI_INFO.items()})
    return info


def inf_cb_contoh():
    inf_terapkan_ke_state(inf_contoh_jawaban())


def inf_cb_reset():
    inf_terapkan_ke_state(inf_jawaban_kosong())


def halaman_indofood():
    # Inisialisasi 'ingatan' aplikasi (session_state), hanya sekali
    if "inf_siap" not in st.session_state:
        inf_terapkan_ke_state(inf_jawaban_kosong())
        for kunci in INF_KUNCI_INFO.values():
            st.session_state[kunci] = ""
        st.session_state["inf_siap"] = True

    # ---- Sidebar ----
    with st.sidebar:
        sisi_judul("Informasi Audit")
        st.caption("PT Indofood Sukses Makmur Tbk | Kerangka kerja: COBIT 5")

        # Muat progres dari file JSON (harus sebelum widget lain dibuat)
        berkas = st.file_uploader("Muat progres (.json)", type="json")
        if berkas is not None:
            penanda = f"{berkas.name}-{berkas.size}"
            if st.session_state.get("inf_berkas_dimuat") != penanda:
                info_muat, jawaban_muat = inf_impor_json(berkas.getvalue().decode("utf-8"))
                inf_terapkan_ke_state(jawaban_muat, info_muat)
                st.session_state["inf_berkas_dimuat"] = penanda
                st.rerun()

        for label, kunci in INF_KUNCI_INFO.items():
            st.text_input(label, key=kunci)

        df_side = inf_buat_df_penilaian(inf_ambil_jawaban())
        rg = inf_ringkasan_total(df_side)
        st.progress(rg["progres_pct"] / 100, text=f"Progres: {rg['dinilai']}/{rg['total_proses']} proses")
        st.button("Isi data contoh (dummy)", on_click=inf_cb_contoh)
        st.button("Reset semua penilaian", on_click=inf_cb_reset)

    # ---- Halaman utama ----
    hero("PT Indofood Sukses Makmur Tbk", "Audit sistem informasi dengan COBIT 5",
         "Satriyo Akbar Firmansyah", "#c2410c", "#f59e0b", "🍜")
    chips(["COBIT 5", f"{len(INF_DOMAIN)} domain", f"{len(inf_daftar_proses())} proses",
           "Dashboard dan draft temuan", "Simpan dan muat progres"])
    st.caption("Isi tab Penilaian, lalu lihat Dashboard, Temuan, dan Export.")

    tab_nilai, tab_dash, tab_temuan, tab_export = st.tabs(["Penilaian", "Dashboard", "Temuan", "Export"])

    # ---- TAB 1: PENILAIAN ----
    with tab_nilai:
        with st.expander("Panduan skala level kapabilitas (klik untuk membuka)"):
            st.markdown("""
| Level | Nama | Arti singkat |
|---|---|---|
| 0 | Incomplete | Proses tidak ada / gagal mencapai tujuan |
| 1 | Performed | Proses berjalan tetapi belum terkelola formal |
| 2 | Managed | Proses terencana, dipantau, dan terdokumentasi |
| 3 | Established | Proses mengikuti standar baku di seluruh organisasi |
| 4 | Predictable | Proses terukur dan dikendalikan secara kuantitatif |
| 5 | Optimising | Proses terus diperbaiki secara berkelanjutan |
""")
        sub_tab = st.tabs([f"{d['kode']}" for d in INF_DOMAIN])
        for tab_d, d in zip(sub_tab, INF_DOMAIN):
            with tab_d:
                judul_bagian(f"{d['kode']} - {d['nama']}", d["deskripsi"])
                for kode, nama, tanya, bukti in d["proses"]:
                    status = st.session_state[f"inf_hasil_{kode}"]
                    with st.expander(f"{INF_IKON[status]} {kode} - {nama}"):
                        st.write(f"**Pertanyaan audit:** {tanya}")
                        st.write(f"**Bukti yang diperiksa:** {bukti}")
                        st.radio("Hasil penilaian", INF_OPSI, horizontal=True, key=f"inf_hasil_{kode}")
                        k1, k2 = st.columns(2)
                        k1.slider("Level aktual (0-5)", 0, 5, key=f"inf_level_{kode}")
                        k2.slider("Level target (0-5)", 0, 5, key=f"inf_target_{kode}")
                        st.text_area("Catatan / temuan auditor", key=f"inf_catatan_{kode}")

    # ---- Hitung semua hasil (dipakai tab berikutnya) ----
    df = inf_buat_df_penilaian(inf_ambil_jawaban())
    rekap = inf_buat_rekap_domain(df)
    temuan = inf_buat_temuan(df)
    rg = inf_ringkasan_total(df)

    # ---- TAB 2: DASHBOARD ----
    with tab_dash:
        if rg["dinilai"] == 0:
            st.info("Belum ada proses yang dinilai. Isi dulu di tab Penilaian, atau klik 'Isi data contoh' di sidebar.")
        else:
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Proses dinilai", f"{rg['dinilai']}/{rg['total_proses']}")
            m2.metric("Rata-rata level", rg["rata_level"], INF_LEVEL[round(rg["rata_level"])], delta_color="off")
            m3.metric("Kepatuhan", f"{rg['kepatuhan_pct']}%")
            m4.metric("Jumlah temuan", len(temuan))

            judul_bagian("Level kapabilitas aktual vs target per domain")
            st.bar_chart(rekap.set_index("Domain")[["Level Aktual", "Level Target"]], stack=False)
            judul_bagian("Rekap per domain")
            st.dataframe(rekap, hide_index=True, width="stretch")

            pesan = inf_cek_konsistensi(df)
            if pesan:
                st.warning("Ada penilaian yang perlu dicek ulang:\n\n" + "\n".join(f"- {x}" for x in pesan))
            judul_bagian("Seluruh hasil penilaian")
            st.dataframe(warnai(df, "Hasil", INF_PETA_HASIL), hide_index=True, width="stretch")

    # ---- TAB 3: TEMUAN ----
    with tab_temuan:
        if len(temuan) == 0:
            st.info("Belum ada temuan. Temuan dibuat otomatis dari proses yang dinilai 'Sebagian'/'Tidak' atau yang levelnya di bawah target.")
        else:
            st.caption("Ini DRAFT otomatis. Sebagai auditor, Anda wajib memeriksa dan menyempurnakan isinya.")
            hitung = temuan["Tingkat Risiko"].value_counts()
            c1, c2, c3 = st.columns(3)
            c1.metric("Risiko Tinggi", int(hitung.get("Tinggi", 0)))
            c2.metric("Risiko Sedang", int(hitung.get("Sedang", 0)))
            c3.metric("Risiko Rendah", int(hitung.get("Rendah", 0)))
            st.dataframe(warnai(temuan, "Tingkat Risiko", INF_PETA_RISIKO), hide_index=True, width="stretch")

    # ---- TAB 4: EXPORT ----
    with tab_export:
        st.write("Unduh hasil audit untuk dilampirkan pada laporan tugas Anda.")
        stempel = stempel_waktu()
        st.download_button("Unduh Excel (Info, Penilaian, Rekap, Temuan)",
                           data=inf_ekspor_excel(inf_ambil_info(), df, rekap, temuan),
                           file_name=f"Hasil_Audit_COBIT5_{stempel}.xlsx", mime=MIME_XLSX)
        st.download_button("Unduh CSV Penilaian", data=df.to_csv(index=False).encode("utf-8"),
                           file_name=f"Penilaian_{stempel}.csv", mime="text/csv")
        st.download_button("Simpan progres (JSON)", data=inf_ekspor_json(inf_ambil_info(), inf_ambil_jawaban()),
                           file_name=f"Progres_Audit_{stempel}.json", mime="application/json")


# =====================================================================
# BAGIAN 3 - MENU 3: PT INDUSTRI JAMU DAN FARMASI SIDO MUNCUL TBK (DOMAIN BAI)
# Sumber : notebook Lutfi (Form Audit COBIT 5 - Domain BAI)
# Metode : 10 pertanyaan BAI01-BAI10, skala Likert 1-5 + N/A, bukti/catatan,
#          temuan dan rekomendasi, rekap skor, ekspor Excel.
# =====================================================================
# --- Data pertanyaan dan skala ---
SM_QUESTIONS = [
    ("BAI01", "Apakah proyek pengembangan atau penerapan sistem informasi memiliki tujuan, jadwal, anggaran, dan penanggung jawab?"),
    ("BAI02", "Apakah kebutuhan pengguna dikumpulkan dan disetujui sebelum sistem dikembangkan atau dibeli?"),
    ("BAI03", "Apakah rancangan aplikasi dan integrasi data ditinjau sebelum implementasi?"),
    ("BAI04", "Apakah kapasitas server, jaringan, dan aplikasi direncanakan sesuai kebutuhan operasional?"),
    ("BAI05", "Apakah perubahan sistem disosialisasikan dan disertai pelatihan bagi pengguna?"),
    ("BAI06", "Apakah setiap perubahan aplikasi, konfigurasi, atau infrastruktur melalui persetujuan dan pencatatan?"),
    ("BAI07", "Apakah pengujian dilakukan sebelum sistem baru atau perubahan sistem diterapkan ke lingkungan produksi?"),
    ("BAI08", "Apakah dokumentasi teknis, panduan pengguna, dan pengetahuan operasional dipelihara?"),
    ("BAI09", "Apakah aset TI dicatat, diberi identitas, dan dipantau kondisi serta masa pakainya?"),
    ("BAI10", "Apakah konfigurasi perangkat, aplikasi, dan infrastruktur didokumentasikan serta dikendalikan?")
]
SM_SCALE = {
    "Sangat Tidak Setuju (1)": 1,
    "Tidak Setuju (2)": 2,
    "Netral (3)": 3,
    "Setuju (4)": 4,
    "Sangat Setuju (5)": 5,
    "N/A (Tidak dapat dinilai)": None
}
SM_SCALE_OPTIONS = ["-- Pilih jawaban --"] + list(SM_SCALE.keys())



def sm_export_excel(identitas, df, summary, finding_df):
    """Membuat file Excel (dalam memori) berisi 4 sheet. Mengembalikan bytes."""
    output = io.BytesIO()
    identity = pd.DataFrame(identitas, columns=["Field", "Nilai"])
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        identity.to_excel(writer, sheet_name="Identitas", index=False)
        df.to_excel(writer, sheet_name="Kuesioner BAI", index=False)
        summary.to_excel(writer, sheet_name="Rekapitulasi", index=False)
        finding_df.to_excel(writer, sheet_name="Temuan Rekomendasi", index=False)
        for sheet_name, widths in {
            "Identitas": [25, 65],
            "Kuesioner BAI": [8, 12, 75, 35, 10, 60],
            "Rekapitulasi": [35, 15],
            "Temuan Rekomendasi": [8, 12, 45, 45, 45, 15, 25],
        }.items():
            worksheet = writer.sheets[sheet_name]
            for col, width in enumerate(widths):
                worksheet.set_column(col, col, width)
    output.seek(0)
    return output.getvalue()


def halaman_sm():
    # Nilai awal untuk kolom yang punya isian bawaan
    st.session_state.setdefault("sm_company", "PT Industri Jamu dan Farmasi Sido Muncul Tbk")
    st.session_state.setdefault("sm_date", date.today())

    with st.sidebar:
        sisi_judul("Tentang menu ini")
        st.caption("Form audit COBIT 5 domain BAI (Build, Acquire and Implement), 10 pertanyaan BAI01-BAI10.")
        st.markdown(
            "**Skala:** 1 = Sangat Tidak Setuju, 2 = Tidak Setuju, 3 = Netral, "
            "4 = Setuju, 5 = Sangat Setuju. N/A tidak dihitung."
        )
        st.caption("Persentase adalah ringkasan skor kuesioner, bukan penetapan resmi capability level COBIT 5.")

    hero("PT Industri Jamu dan Farmasi Sido Muncul Tbk",
         "Form audit COBIT 5 domain BAI (Build, Acquire and Implement)",
         "Mokhammad Luthfi Khakim", "#047857", "#65a30d", "🌿")
    chips(["COBIT 5", "Domain BAI", f"{len(SM_QUESTIONS)} pertanyaan", "Skala Likert 1-5 dan N/A"])

    with st.expander("Petunjuk pengisian", expanded=True):
        st.markdown("""
        1. Isi identitas audit.
        2. Pilih satu jawaban untuk setiap pertanyaan berdasarkan wawancara, observasi, atau dokumen.
        3. Tuliskan bukti/catatan yang mendukung jawaban.
        4. Jika memilih N/A, jelaskan alasannya pada kolom bukti/catatan.
        5. Persentase = total skor / (jumlah jawaban valid × 5) × 100%. N/A dan pertanyaan kosong tidak dihitung.
        """)

    judul_bagian("1. Identitas Audit")
    left, right = st.columns(2)
    with left:
        company = st.text_input("Nama perusahaan", key="sm_company")
        auditor = st.text_input("Nama auditor", key="sm_auditor")
        unit = st.text_input("Unit/Bagian yang diaudit", key="sm_unit")
        respondent = st.text_input("Narasumber", key="sm_respondent")
    with right:
        audit_date = st.date_input("Tanggal audit", key="sm_date")
        period = st.text_input("Periode audit", key="sm_period")
        location = st.text_input("Lokasi audit", key="sm_location")
        system_name = st.text_input("Nama sistem/aplikasi yang diaudit", key="sm_system")

    judul_bagian("2. Kuesioner Audit BAI", "Pilih satu jawaban untuk setiap pertanyaan dan tulis buktinya.")
    answers = []
    for number, (code, question) in enumerate(SM_QUESTIONS, start=1):
        with st.container(border=True):
            kode_proses(code, f"Pertanyaan {number}")
            st.write(question)
            selected = st.radio(
                "Pilih skala penilaian",
                SM_SCALE_OPTIONS,
                index=0,
                horizontal=True,
                key=f"sm_answer_{code}",
            )
            evidence = st.text_area(
                "Bukti / catatan auditor",
                key=f"sm_evidence_{code}",
                placeholder="Tuliskan dokumen, hasil wawancara, observasi, atau alasan N/A.",
                height=75,
            )
            score = SM_SCALE.get(selected) if selected != "-- Pilih jawaban --" else None
            answers.append({
                "No": number,
                "Kode": code,
                "Pertanyaan": question,
                "Jawaban": "" if selected == "-- Pilih jawaban --" else selected,
                "Skor": score,
                "Bukti/Catatan": evidence,
            })

    judul_bagian("3. Temuan dan Rekomendasi", "Isi hanya temuan yang ada. Temuan yang kosong tidak ikut dilaporkan.")
    findings = []
    for number in range(1, 7):
        with st.expander(f"Temuan {number}", expanded=(number == 1)):
            c1, c2 = st.columns(2)
            with c1:
                f_code = st.selectbox("Kode proses", [x[0] for x in SM_QUESTIONS], key=f"sm_fcode_{number}")
                finding = st.text_area("Temuan / kondisi", key=f"sm_finding_{number}", height=85)
                impact = st.text_area("Risiko atau dampak", key=f"sm_impact_{number}", height=75)
            with c2:
                recommendation = st.text_area("Rekomendasi perbaikan", key=f"sm_recommend_{number}", height=85)
                priority = st.selectbox("Prioritas", ["", "Tinggi", "Sedang", "Rendah"], key=f"sm_priority_{number}")
                owner = st.text_input("Penanggung jawab", key=f"sm_owner_{number}")
            if any([finding.strip(), impact.strip(), recommendation.strip(), priority, owner.strip()]):
                findings.append({
                    "No": number, "Kode": f_code, "Temuan/Kondisi": finding,
                    "Risiko/Dampak": impact, "Rekomendasi": recommendation,
                    "Prioritas": priority, "Penanggung Jawab": owner,
                })

    judul_bagian("4. Catatan dan Kesimpulan")
    auditor_notes = st.text_area("Catatan auditor", height=90, key="sm_notes")
    conclusion = st.text_area("Kesimpulan hasil audit", height=110, key="sm_conclusion")

    df = pd.DataFrame(answers)
    answered = df[df["Jawaban"] != ""]
    valid = df[df["Skor"].notna()]
    total_score = int(valid["Skor"].sum()) if len(valid) else 0
    maximum_score = int(len(valid) * 5)
    percentage = (total_score / maximum_score * 100) if maximum_score else 0.0
    unanswered = len(df) - len(answered)

    judul_bagian("5. Rekapitulasi Hasil")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Terjawab", f"{len(answered)}/10")
    m2.metric("Belum dijawab", str(unanswered))
    m3.metric("Total skor", f"{total_score}/{maximum_score}")
    m4.metric("Persentase", f"{percentage:.2f}%")

    st.progress(len(answered) / len(SM_QUESTIONS), text=f"Progres pengisian: {len(answered)} dari {len(SM_QUESTIONS)} pertanyaan")
    if unanswered:
        st.warning(f"{unanswered} pertanyaan belum dijawab. Lengkapi sebelum laporan final diunduh.")

    answer_counts = answered["Jawaban"].value_counts().to_dict()
    summary = pd.DataFrame([
        {"Kategori": label, "Jumlah": answer_counts.get(label, 0)}
        for label in SM_SCALE.keys()
    ])
    st.dataframe(summary, width="stretch", hide_index=True)
    st.dataframe(df[["No", "Kode", "Jawaban", "Skor"]], width="stretch", hide_index=True)

    identitas = [
        ["Nama Perusahaan", company],
        ["Nama Auditor", auditor],
        ["Unit/Bagian", unit],
        ["Narasumber", respondent],
        ["Tanggal Audit", str(audit_date)],
        ["Periode Audit", period],
        ["Lokasi", location],
        ["Sistem/Aplikasi", system_name],
        ["Catatan Auditor", auditor_notes],
        ["Kesimpulan", conclusion],
        ["Total Skor", total_score],
        ["Skor Maksimum", maximum_score],
        ["Persentase", f"{percentage:.2f}%"],
    ]
    finding_columns = ["No", "Kode", "Temuan/Kondisi", "Risiko/Dampak",
                       "Rekomendasi", "Prioritas", "Penanggung Jawab"]
    finding_df = pd.DataFrame(findings, columns=finding_columns)

    st.divider()
    st.download_button(
        "⬇️ Unduh Laporan Audit BAI (Excel)",
        data=sm_export_excel(identitas, df, summary, finding_df),
        file_name=f"Laporan_Audit_BAI_{stempel_waktu()}.xlsx",
        mime=MIME_XLSX,
        width="stretch",
    )
    st.caption("Gunakan bukti audit yang memadai. Aplikasi ini adalah alat bantu pengumpulan dan rekapitulasi, bukan penilaian capability resmi COBIT 5.")


# =====================================================================
# BAGIAN 4 - MENU 4: CV SUMBER CAHAYA ELEKTRIK
# Sumber : notebook Ardiyan (aslinya aplikasi Flask + HTML/JavaScript)
# Metode : 40 pertanyaan di 5 domain COBIT 5, jawaban Ya/Sebagian/Tidak/N/A
#          (skor 2/1/0), rekap per domain + kategori, daftar temuan otomatis,
#          kolom pengesahan, ekspor hasil.
# Catatan: karena Flask tidak bisa dipakai di Streamlit, tampilan HTML dan
#          perhitungan JavaScript ditulis ulang dengan widget Streamlit dan
#          pandas. Isi pertanyaan, bobot skor, ambang kategori, dan teks
#          rekomendasi dipertahankan sama seperti aslinya.
# =====================================================================
# --- Data pertanyaan: [kode, proses COBIT, pertanyaan, bukti] ---
SCE_PERTANYAAN = {
"EDM": [
["EDM.01","EDM01","Apakah pemilik/pimpinan telah menetapkan kebijakan tertulis mengenai penggunaan sistem informasi penjualan dan persediaan?","Dokumen kebijakan / SOP"],
["EDM.02","EDM01","Apakah penanggung jawab pengelolaan sistem informasi telah ditetapkan secara jelas?","Struktur organisasi, surat penugasan"],
["EDM.03","EDM02","Apakah sistem menyediakan informasi produk, penjualan, dan persediaan yang dibutuhkan pemilik, pegawai, dan pelanggan?","Wawancara, contoh laporan dan nota"],
["EDM.04","EDM03","Apakah pimpinan telah menetapkan batas toleransi risiko dan menindaklanjuti penyimpangan?","Catatan kebijakan, notulen"],
["EDM.05","EDM04","Apakah perangkat, jaringan, dan tenaga pengelola sistem memadai?","Daftar perangkat, observasi"],
["EDM.06","EDM05","Apakah laporan penjualan dan persediaan disampaikan kepada pimpinan secara berkala?","Laporan periodik"]
],
"APO": [
["APO.01","APO01","Apakah tugas bagian penjualan, gudang, administrasi, dan pengelola sistem telah dibagi secara jelas?","Uraian tugas, struktur organisasi"],
["APO.02","APO01","Apakah tersedia prosedur tertulis untuk penjualan, penerimaan barang, dan pembaruan stok?","SOP, observasi"],
["APO.03","APO01","Apakah setiap produk memiliki kode barang unik beserta data merek, jenis lampu, daya, warna cahaya, jenis fitting, dan harga?","Daftar produk"],
["APO.04","APO07","Apakah pegawai telah mendapat pengarahan atau pelatihan penggunaan sistem?","Catatan pelatihan"],
["APO.05","APO10","Apakah data pemasok tercatat lengkap dan dikelola dalam sistem?","Daftar pemasok"],
["APO.06","APO10","Apakah barang yang diterima dicocokkan dengan dokumen pembelian?","Dokumen pembelian"],
["APO.07","APO12","Apakah risiko sistem informasi telah diidentifikasi dan didokumentasikan?","Daftar risiko"],
["APO.08","APO13","Apakah terdapat kebijakan keamanan informasi?","Dokumen kebijakan"]
],
"BAI": [
["BAI.01","BAI03","Apakah pembaruan aplikasi diuji sebelum digunakan pada operasional?","Catatan pengujian"],
["BAI.02","BAI06","Apakah perubahan data penting memerlukan persetujuan pihak berwenang?","Bukti persetujuan"],
["BAI.03","BAI06","Apakah setiap perubahan tercatat dan dapat ditelusuri?","Log perubahan"],
["BAI.04","BAI07","Apakah pengguna diberi tahu sebelum perubahan sistem?","Pemberitahuan internal"],
["BAI.05","BAI09","Apakah daftar aset TI tersedia dan terkini?","Daftar aset"],
["BAI.06","BAI10","Apakah dokumentasi sistem tersedia dan dapat diakses?","Dokumen panduan"]
],
"DSS": [
["DSS.01","DSS01","Apakah transaksi penjualan dicatat lengkap saat terjadi?","Sampel transaksi"],
["DSS.02","DSS06","Apakah perhitungan harga dan potongan akurat?","Sampel nota"],
["DSS.03","DSS06","Apakah bukti transaksi memiliki nomor urut dan tersimpan?","Arsip nota"],
["DSS.04","DSS06","Apakah pencatatan pembayaran sesuai dengan transaksi?","Rekonsiliasi"],
["DSS.05","DSS06","Apakah stok berkurang otomatis saat penjualan?","Kartu stok"],
["DSS.06","DSS06","Apakah stok opname dilakukan berkala?","Berita acara"],
["DSS.07","DSS05","Apakah setiap pengguna memiliki akun sendiri?","Daftar akun"],
["DSS.08","DSS05","Apakah hak akses sesuai tugas pengguna?","Daftar hak akses"],
["DSS.09","DSS05","Apakah perubahan data penting hanya oleh pengguna berwenang?","Log aktivitas"],
["DSS.10","DSS04","Apakah pencadangan data dilakukan terjadwal?","Jadwal backup"],
["DSS.11","DSS04","Apakah salinan cadangan disimpan terpisah?","Observasi lokasi"],
["DSS.12","DSS04","Apakah pemulihan data pernah diuji?","Catatan pengujian"],
["DSS.13","DSS02","Apakah gangguan operasional dicatat dan ditangani?","Catatan insiden"],
["DSS.14","DSS01","Apakah tersedia prosedur pencatatan alternatif saat gangguan?","Prosedur"]
],
"MEA": [
["MEA.01","MEA01","Apakah kinerja sistem dipantau dan dicatat?","Catatan pemantauan"],
["MEA.02","MEA01","Apakah laporan penjualan dan persediaan tersedia serta akurat?","Contoh laporan"],
["MEA.03","MEA01","Apakah manajemen memanfaatkan laporan untuk evaluasi?","Bukti tindak lanjut"],
["MEA.04","MEA02","Apakah log aktivitas dan hak akses ditinjau berkala?","Catatan peninjauan"],
["MEA.05","MEA02","Apakah kelemahan pengendalian ditindaklanjuti?","Catatan tindak lanjut"],
["MEA.06","MEA03","Apakah pencatatan transaksi memenuhi ketentuan?","Arsip dokumen"]
]
}


SCE_SKOR = {"Ya": 2, "Sebagian": 1, "Tidak": 0}   # N/A dan "—" tidak dihitung
SCE_OPSI = ["—", "Ya", "Sebagian", "Tidak", "N/A"]
SCE_REKOM = {
    "EDM": "Tetapkan SOP tertulis, tunjuk PIC, laporkan berkala.",
    "APO": "Lengkapi SOP & pelatihan, susun daftar risiko.",
    "BAI": "Dokumentasikan pengujian & log approval.",
    "DSS": "Jadwalkan backup, uji restore, review akses.",
    "MEA": "Jadwalkan review log & tindak lanjut temuan.",
}
SCE_PETA_KATEGORI = {"Baik": WARNA_BAIK, "Cukup": "#2563eb", "Kurang": WARNA_SEDANG,
                     "Lemah": WARNA_BURUK, "Belum dinilai": WARNA_NETRAL}
SCE_PETA_RISIKO = {"T (Tinggi)": WARNA_BURUK, "S (Sedang)": WARNA_SEDANG}
SCE_PENGESAHAN = ["Auditor", "Auditee / Penanggung Jawab Sistem", "Mengetahui, Pemilik / Pimpinan"]


def sce_kategori(persen, maks):
    """Ambang kategori sama seperti aslinya: >=85 Baik, >=70 Cukup, >=50 Kurang, selain itu Lemah."""
    if maks == 0:
        return "Belum dinilai"
    if persen >= 85:
        return "Baik"
    if persen >= 70:
        return "Cukup"
    if persen >= 50:
        return "Kurang"
    return "Lemah"


def sce_kartu_domain(baris):
    """HTML kartu ringkas satu domain: persentase, batang progres, kategori."""
    warna = SCE_PETA_KATEGORI.get(baris["Kategori"], WARNA_NETRAL)
    persen = float(baris["Persentase (%)"])
    return (
        f'<div class="kartu-domain"><div class="dom">{baris["Domain"]}</div>'
        f'<div class="persen" style="color:{warna}">{persen:.1f}%</div>'
        f'<div class="bar"><span style="width:{min(persen, 100)}%;background:{warna}"></span></div>'
        f'<div class="info">{lencana(baris["Kategori"], warna)}<br>'
        f'Skor {baris["Diperoleh"]}/{baris["Maks"]} | {baris["Belum Dijawab"]} belum dijawab</div></div>'
    )


def sce_hitung():
    """Membaca semua jawaban lalu menghitung tabel jawaban, rekap domain, dan temuan.

    Mengembalikan (df_jawaban, df_rekap, df_temuan, jumlah_belum_dijawab).
    Pertanyaan yang belum dijawab ("—") dan N/A tidak ikut dihitung pada nilai maksimum.
    """
    jawaban_baris, rekap_baris, temuan_baris = [], [], []
    tot = {"jml": 0, "belum": 0, "na": 0, "maks": 0, "dip": 0}

    for dom, items in SCE_PERTANYAAN.items():
        belum = na = dip = 0
        for kode, proses, tanya, bukti in items:
            j = st.session_state.get(f"sce_jwb_{kode}", "—")
            cat = st.session_state.get(f"sce_cat_{kode}", "")
            jawaban_baris.append({
                "Domain": dom, "Kode": kode, "Proses": proses, "Pertanyaan": tanya,
                "Bukti": bukti, "Jawaban": j, "Catatan": cat,
            })
            if j == "—":
                belum += 1
            elif j == "N/A":
                na += 1
            else:
                dip += SCE_SKOR[j]
                if j in ("Tidak", "Sebagian"):
                    temuan_baris.append({
                        "No": len(temuan_baris) + 1,
                        "Kode": kode,
                        "Temuan": tanya + (f"  -> {cat}" if cat.strip() else ""),
                        "Risiko": "T (Tinggi)" if j == "Tidak" else "S (Sedang)",
                        "Rekomendasi": SCE_REKOM[dom],
                        "PIC": "Manajer TI",
                        "Target": "30 hari",
                    })
        jml = len(items)
        maks = 2 * (jml - belum - na)
        persen = dip / maks * 100 if maks else 0.0
        rekap_baris.append({
            "Domain": dom, "Jumlah": jml, "Belum Dijawab": belum, "N/A": na,
            "Maks": maks, "Diperoleh": dip, "Persentase (%)": round(persen, 2),
            "Kategori": sce_kategori(persen, maks),
        })
        for k, v in (("jml", jml), ("belum", belum), ("na", na), ("maks", maks), ("dip", dip)):
            tot[k] += v

    persen_total = tot["dip"] / tot["maks"] * 100 if tot["maks"] else 0.0
    rekap_baris.append({
        "Domain": "TOTAL", "Jumlah": tot["jml"], "Belum Dijawab": tot["belum"], "N/A": tot["na"],
        "Maks": tot["maks"], "Diperoleh": tot["dip"], "Persentase (%)": round(persen_total, 2),
        "Kategori": sce_kategori(persen_total, tot["maks"]),
    })
    kolom_temuan = ["No", "Kode", "Temuan", "Risiko", "Rekomendasi", "PIC", "Target"]
    return (pd.DataFrame(jawaban_baris), pd.DataFrame(rekap_baris),
            pd.DataFrame(temuan_baris, columns=kolom_temuan), tot["belum"])


def sce_ekspor_excel(info_df, jawaban, rekap, temuan, pengesahan):
    """File Excel (dalam memori) berisi 5 sheet. Mengembalikan bytes."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        info_df.to_excel(xw, sheet_name="Informasi Audit", index=False)
        jawaban.to_excel(xw, sheet_name="Jawaban", index=False)
        rekap.to_excel(xw, sheet_name="Rekap", index=False)
        temuan.to_excel(xw, sheet_name="Temuan", index=False)
        pengesahan.to_excel(xw, sheet_name="Pengesahan", index=False)
        for ws in xw.book.worksheets:          # lebar kolom otomatis
            for kolom in ws.columns:
                panjang = max(len(str(c.value)) if c.value is not None else 0 for c in kolom)
                ws.column_dimensions[kolom[0].column_letter].width = min(panjang + 2, 60)
            ws.freeze_panes = "A2"
    return buf.getvalue()


def halaman_sce():
    st.session_state.setdefault("sce_no", "FRM-SI-001")

    with st.sidebar:
        sisi_judul("Skor dan kategori")
        st.markdown("**Skor jawaban:** Ya = 2, Sebagian = 1, Tidak = 0. N/A dan jawaban kosong tidak dihitung.")
        st.markdown("**Kategori:** Baik (85% atau lebih), Cukup (70-84%), Kurang (50-69%), Lemah (kurang dari 50%).")
        st.caption("Temuan dibuat otomatis dari jawaban Sebagian (risiko Sedang) dan Tidak (risiko Tinggi).")

    hero("CV Sumber Cahaya Elektrik",
         "Formulir audit sistem informasi penjualan dan persediaan produk penerangan (COBIT 5)",
         "Ardiyan Wahyu Saputro", "#6d28d9", "#2563eb", "💡")
    chips(["COBIT 5", f"{len(SCE_PERTANYAAN)} domain",
           f"{sum(len(v) for v in SCE_PERTANYAAN.values())} pertanyaan", "Skor Ya 2 | Sebagian 1 | Tidak 0"])

    tab_a, tab_b, tab_cd, tab_e = st.tabs([
        "A. Informasi Audit", "B. Pertanyaan Audit", "C & D. Hasil dan Temuan", "E. Pengesahan",
    ])

    # ---- A. Informasi audit ----
    with tab_a:
        judul_bagian("A. Informasi Audit")
        k1, k2 = st.columns(2)
        with k1:
            no_form = st.text_input("Nomor Formulir", key="sce_no")
            tgl = st.text_input("Tanggal Audit", placeholder="dd/mm/yyyy", key="sce_tgl")
            periode = st.text_input("Periode Diaudit", key="sce_periode")
            lokasi = st.text_input("Lokasi Audit", key="sce_lokasi")
        with k2:
            auditor = st.text_input("Nama Auditor", key="sce_auditor")
            jab_auditor = st.text_input("Jabatan Auditor", key="sce_jab_auditor")
            auditee = st.text_input("Nama Auditee", key="sce_auditee")
            jab_auditee = st.text_input("Jabatan Auditee", key="sce_jab_auditee")

    # ---- B. Pertanyaan audit ----
    with tab_b:
        judul_bagian("B. Pertanyaan Audit per Domain",
                     "Pilih jawaban untuk setiap pertanyaan (— berarti belum dijawab) dan tulis catatan bila perlu.")
        sub = st.tabs(list(SCE_PERTANYAAN))
        for tab_d, (dom, items) in zip(sub, SCE_PERTANYAAN.items()):
            with tab_d:
                st.caption(f"Domain {dom}: {len(items)} pertanyaan")
                for no, (kode, proses, tanya, bukti) in enumerate(items, start=1):
                    with st.container(border=True):
                        kode_proses(kode, f"Pertanyaan {no} | proses {proses}")
                        st.write(tanya)
                        st.caption(f"Bukti: {bukti}")
                        c1, c2 = st.columns([1, 2])
                        c1.selectbox("Jawaban", SCE_OPSI, key=f"sce_jwb_{kode}")
                        c2.text_input("Catatan", key=f"sce_cat_{kode}", placeholder="Catatan…")

    # ---- Hitung (dipakai tab C & D dan ekspor) ----
    df_jawab, df_rekap, df_temuan, belum = sce_hitung()

    # ---- C & D. Hasil dan temuan ----
    with tab_cd:
        total = df_rekap[df_rekap["Domain"] == "TOTAL"].iloc[0]
        judul_bagian("C. Rekapitulasi")
        if belum:
            st.warning(f"{belum} pertanyaan belum dijawab dan belum ikut dihitung. Lengkapi di tab B.")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Skor diperoleh", f"{total['Diperoleh']}/{total['Maks']}")
        m2.metric("Persentase", f"{total['Persentase (%)']:.2f}%")
        m3.metric("Kategori", total["Kategori"])
        m4.metric("Jumlah temuan", len(df_temuan))
        st.write("")
        kartu = st.columns(len(SCE_PERTANYAAN))
        for kol, (_, baris) in zip(kartu, df_rekap[df_rekap["Domain"] != "TOTAL"].iterrows()):
            kol.markdown(sce_kartu_domain(baris), unsafe_allow_html=True)
        st.write("")
        st.dataframe(warnai(df_rekap, "Kategori", SCE_PETA_KATEGORI), hide_index=True, width="stretch")

        judul_bagian("D. Daftar Temuan dan Rekomendasi")
        if df_temuan.empty:
            st.info("Tidak ada temuan.")
        else:
            st.dataframe(warnai(df_temuan, "Risiko", SCE_PETA_RISIKO), hide_index=True, width="stretch")

    # ---- E. Pengesahan ----
    with tab_e:
        judul_bagian("E. Kesimpulan dan Pengesahan")
        kolom = st.columns(3)
        pengesahan_baris = []
        for i, (kol, peran) in enumerate(zip(kolom, SCE_PENGESAHAN)):
            with kol:
                st.markdown(f"**{peran}**")
                nama_ttd = st.text_input("Nama", key=f"sce_ttd{i}_nama")
                tgl_ttd = st.text_input("Tanggal", key=f"sce_ttd{i}_tgl")
                pengesahan_baris.append({"Peran": peran, "Nama": nama_ttd, "Tanggal": tgl_ttd})
        st.caption("Formulir Audit SI - CV Sumber Cahaya Elektrik | COBIT 5")

        st.divider()
        judul_bagian("Unduh hasil")
        info_df = pd.DataFrame([
            ["Nomor Formulir", no_form], ["Tanggal Audit", tgl], ["Periode Diaudit", periode],
            ["Lokasi Audit", lokasi], ["Nama Auditor", auditor], ["Jabatan Auditor", jab_auditor],
            ["Nama Auditee", auditee], ["Jabatan Auditee", jab_auditee],
            ["Objek", "Sistem Informasi Penjualan dan Persediaan Produk Penerangan"],
        ], columns=["Keterangan", "Isi"])
        stempel = stempel_waktu()
        d1, d2 = st.columns(2)
        d1.download_button(
            "Unduh Excel (.xlsx)",
            data=sce_ekspor_excel(info_df, df_jawab, df_rekap, df_temuan, pd.DataFrame(pengesahan_baris)),
            file_name=f"hasil_audit_sce_{stempel}.xlsx", mime=MIME_XLSX, width="stretch",
        )
        d2.download_button(
            "Unduh rekap (.csv)", data=df_rekap.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"hasil_audit_sce_{stempel}.csv", mime="text/csv", width="stretch",
        )


# =====================================================================
# BAGIAN 5 - MENU UTAMA
# =====================================================================
# Urutan menu bisa diubah dengan menukar baris di bawah ini.
MENU = {
    "⚡  PT PLN (Persero)": halaman_pln,
    "🍜  PT Indofood": halaman_indofood,
    "🌿  Sido Muncul (BAI)": halaman_sm,
    "💡  CV Sumber Cahaya Elektrik": halaman_sce,
}

# Penyimpan isian antar-menu.
# Streamlit menghapus isian widget yang tidak tampil pada satu proses jalan
# (misalnya saat kita pindah menu). Menulis ulang nilainya di awal setiap proses
# jalan mencegah isian menu lain hilang. Semua key milik menu diawali pln_, inf_, sm_, sce_.
for _kunci in list(st.session_state.keys()):
    if _kunci.startswith(("pln_", "inf_", "sm_", "sce_")):
        st.session_state[_kunci] = st.session_state[_kunci]

terapkan_tema()

with st.sidebar:
    st.markdown(
        '<div class="brand"><div class="brand-logo">📊</div><div>'
        '<div class="brand-nama">Audit SI dengan COBIT 5</div>'
        '<div class="brand-sub">Tugas 2 AUSI | 4 studi kasus</div></div></div>',
        unsafe_allow_html=True,
    )
    sisi_judul("Studi kasus")
    pilihan = st.radio("Pilih studi kasus", list(MENU), key="menu_utama", label_visibility="collapsed")

MENU[pilihan]()

with st.sidebar:
    st.divider()
    st.caption("Universitas Muria Kudus | Sistem Informasi")
