"""
Dashboard web FIS Mamdani - Kerawanan Banjir Kabupaten Bandung (Streamlit).

Jalankan lokal :  streamlit run app.py
Online         :  deploy repo ini di Streamlit Community Cloud (lihat README.md)
"""

import io
import zipfile
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.figure import Figure
from matplotlib.patches import Patch

import fis_core as fc
from fis_core import (MF, OUT, VARS, Z, LABEL, SHORT, SATUAN, RENTANG, WARNA_KAT, WARNA_MF, WARNA_OUT,
                      WHITE, MUTED, trapmf, kategori, fmt, kat_text, rules)

BASE = Path(__file__).parent
DATA_DEFAULT = BASE / "data" / "Data_Kerawanan_Banjir_Kabupaten_Bandung_1.xlsx"
PETA = BASE / "assets" / "peta_kecamatan.png"

st.set_page_config(page_title="FIS Mamdani | Kerawanan Banjir", page_icon="🌊", layout="wide")


# ---------------------------------------------------------------- data

@st.cache_resource(show_spinner="Memproses FIS Mamdani...")
def hitung(data_bytes: bytes):
    """Seluruh proses FIS dari isi file Excel (di-cache, tidak dihitung ulang tiap klik)."""
    return fc.Hasil(io.BytesIO(data_bytes))


def excel_bytes(h):
    buf = io.BytesIO()
    fc.simpan_excel(h, buf)
    return buf.getvalue()


@st.cache_data(show_spinner="Menyiapkan grafik...")
def zip_grafik(_h, kunci: str):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for nama, fn in [("1_Fungsi_Keanggotaan.png", fc.fig_fungsi_keanggotaan),
                         ("2_Heatmap_Fuzzifikasi.png", fc.fig_heatmap),
                         ("3_Hasil_Semua_Kecamatan.png", fc.fig_hasil_semua),
                         ("4_Defuzzifikasi_Semua_Kecamatan.png", fc.fig_defuzz_semua)]:
            b = io.BytesIO()
            fn(_h).savefig(b, format="png", dpi=150)
            zf.writestr(nama, b.getvalue())
        b = io.BytesIO()
        with PdfPages(b) as pdf:
            for kec in _h.urut:
                pdf.savefig(fc.fig_kecamatan(_h, kec))
        zf.writestr("5_Grafik_Per_Kecamatan.pdf", b.getvalue())
    return buf.getvalue()


# ---------------------------------------------------------------- sidebar

PAGES = ["Overview", "Fuzzyfikasi", "Hasil Analisis", "Defuzzifikasi", "Grafik FIS"]

with st.sidebar:
    st.markdown("## FIS MAMDANI")
    st.caption("FLOOD ANALYSIS · KABUPATEN BANDUNG")
    page = st.radio("Menu utama", PAGES, label_visibility="collapsed")
    st.divider()
    up = st.file_uploader("Ganti data (Excel .xlsx)", type=["xlsx", "xlsm"],
                          help="Kosongkan untuk memakai data bawaan repositori.")
    st.divider()
    st.caption("**KELOMPOK 4**  \nNazwa Nurul Azizah Putri Haryani (2408643)  \nPika (2402549)  \n"
               "Siti Hafshoh Nurul Millah (2400640)  \nYudhistira Aulia Chandra (2405265)  \n**FISIKA A | 2024**")

try:
    if up is not None:
        data_bytes, nama_data = up.getvalue(), up.name
    else:
        data_bytes, nama_data = DATA_DEFAULT.read_bytes(), DATA_DEFAULT.name
    h = hitung(data_bytes)
except Exception as e:                       # pesan yang bisa dibaca, aplikasi tidak crash
    st.error(f"Gagal membaca atau memproses data: {e}")
    st.stop()

st.title("Analisis Kerawanan Banjir di Kabupaten Bandung")
info = f"{nama_data} • {len(h.kecamatan)} kecamatan diproses"
if h.tidak_lengkap:
    info += f" • tanpa data: {', '.join(h.tidak_lengkap)}"
st.caption(info)

with st.sidebar:
    st.download_button("⬇ Simpan Excel", excel_bytes(h), "Hasil_FIS_Mamdani_Output.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       use_container_width=True)
    st.download_button("⬇ Simpan Grafik (ZIP)", zip_grafik(h, f"{nama_data}-{len(data_bytes)}"),
                       "Grafik_FIS.zip", mime="application/zip", use_container_width=True)


# ---------------------------------------------------------------- halaman

def warna_kategori(col):
    peta = {"Aman": "#2e8b57", "Rawan": "#e0a100", "Banjir": "#c0392b"}
    return [f"color: {peta.get(v, '#888')}; font-weight: 600" for v in col]


def page_overview():
    st.subheader("Overview")
    st.caption("Ringkasan data dan hasil kerawanan banjir per kecamatan di Kabupaten Bandung.")
    sebaran = f"{h.n_kat.get('Banjir', 0)} · {h.n_kat.get('Rawan', 0)} · {h.n_kat.get('Aman', 0)}"
    kesesuaian = f"{h.akurasi:.0f}%" if h.n_banding else "-"
    note_sesuai = (f"{h.n_sesuai} dari {h.n_banding} kecamatan sesuai indeks"
                   + (f" (Spearman {h.spearman:.2f})" if h.spearman == h.spearman else ""))
    note_wilayah = f"Kecamatan dari {len(h.kecamatan) + len(h.tidak_lengkap)}"
    if h.tidak_lengkap:
        note_wilayah += f" (tanpa {', '.join(h.tidak_lengkap)}: data kosong)"
    cards = [("Wilayah dianalisis", str(len(h.kecamatan)), note_wilayah),
             ("Metode", "FIS", f"Mamdani · {len(rules)} aturan · centroid"),
             ("Banjir · Rawan · Aman", sebaran, "Jumlah kecamatan per kategori (menurut Z* FIS, sesuai tabel)"),
             ("Kesesuaian dengan indeks", kesesuaian, note_sesuai)]
    for col, (t, v, n) in zip(st.columns(4), cards):
        with col.container(border=True):
            st.caption(t.upper())
            st.markdown(f"### {v}")
            st.caption(n)

    kiri, kanan = st.columns([1, 1.15])
    with kiri.container(border=True):
        st.markdown("**Peta Kecamatan Kabupaten Bandung**")
        st.caption("Peta acuan. Data awal, nilai Z* dan kategori FIS tiap kecamatan ada pada tabel di samping.")
        if PETA.exists():
            st.image(str(PETA), use_container_width=True)
        else:
            st.warning("Gambar peta tidak ditemukan (assets/peta_kecamatan.png).")
    with kanan.container(border=True):
        st.markdown("**Tabel Data dan Hasil Kecamatan**")
        st.caption(" · ".join(f"{SHORT[v]} = {LABEL[v]} ({SATUAN[v]})" for v in VARS))
        rows = [[kec, *[fmt(v, h.data.loc[kec, v]) for v in VARS], f"{h.z_by[kec]:.2f}", h.kat_by[kec]]
                for kec in h.kecamatan]
        rows += [[kec, *["-"] * len(VARS), "-", "tanpa data"] for kec in h.tidak_lengkap]
        df = pd.DataFrame(rows, columns=["Kecamatan", *[SHORT[v] for v in VARS], "Z*", "Kategori"])
        st.dataframe(df.style.apply(warna_kategori, subset=["Kategori"]),
                     hide_index=True, use_container_width=True, height=620)


def page_fuzzyfikasi():
    st.subheader("Fuzzyfikasi")
    st.caption("Definisi variabel input, himpunan fuzzy, parameter trapesium, dan derajat keanggotaan tiap kecamatan.")
    params = [(LABEL[v], SATUAN[v], s, "(" + ", ".join(f"{x:g}" for x in p) + ")")
              for v in VARS for s, p in MF[v].items()]
    st.dataframe(pd.DataFrame(params, columns=["Variabel", "Satuan", "Himpunan", "Parameter trapesium (a, b, c, d)"]),
                 hide_index=True, use_container_width=True)
    pilih = st.selectbox("Tampilkan variabel:", VARS, format_func=lambda v: LABEL[v])
    kiri, kanan = st.columns(2)

    fig = Figure(figsize=(5.5, 3.4), facecolor=WHITE)
    ax = fig.add_subplot(111)
    lo, hi = RENTANG[pilih]
    xx = np.linspace(lo, hi, 500)
    for (s, p), c in zip(MF[pilih].items(), WARNA_MF):
        ax.plot(xx, trapmf(xx, *p), color=c, lw=2, label=s)
    ax.set(title=f"Fungsi keanggotaan: {LABEL[pilih]}", xlabel=f"{LABEL[pilih]} ({SATUAN[pilih]})",
           ylabel="Derajat keanggotaan", xlim=(lo, hi), ylim=(-0.05, 1.1))
    ax.legend(fontsize=8)
    fig.tight_layout()
    kiri.markdown("**Grafik Fungsi Keanggotaan**")
    kiri.pyplot(fig)

    sets = list(MF[pilih])
    heat = np.array([[h.inf[k][0][pilih][s] for s in sets] for k in h.urut])
    fig2 = Figure(figsize=(5.5, max(3.2, 0.26 * len(h.urut) + 1.2)), facecolor=WHITE)
    ax2 = fig2.add_subplot(111)
    im = ax2.imshow(heat, aspect="auto", cmap="YlOrRd", vmin=0, vmax=1)
    ax2.set_yticks(range(len(h.urut)))
    ax2.set_yticklabels(h.urut, fontsize=7)
    ax2.set_xticks(range(len(sets)))
    ax2.set_xticklabels(sets, fontsize=8)
    for i in range(heat.shape[0]):
        for j in range(heat.shape[1]):
            if heat[i, j] > 0:
                ax2.text(j, i, f"{heat[i, j]:.2f}", ha="center", va="center", fontsize=6.5,
                         color="white" if heat[i, j] > 0.6 else "#222")
    ax2.set_title(f"Derajat keanggotaan: {LABEL[pilih]} (urut Z* tertinggi)", fontsize=10)
    fig2.colorbar(im, ax=ax2, fraction=0.046, pad=0.04, label="μ(x)")
    fig2.tight_layout()
    kanan.markdown("**Heatmap Hasil Fuzzyfikasi**")
    kanan.pyplot(fig2)


def page_hasil():
    st.subheader("Hasil Analisis")
    st.caption("Hasil inferensi fuzzy per kecamatan dan perbandingan Z* dengan indeks kerawanan banjir.")
    kec = st.selectbox("Pilih kecamatan:", h.kecamatan)
    st.info(kat_text(h, kec))
    _, alpha, agr, z = h.inf[kec]
    kiri, kanan = st.columns(2)

    fig = Figure(figsize=(5.5, 4.0), facecolor=WHITE)
    ax = fig.add_subplot(111)
    for k, c in zip(OUT, WARNA_OUT):
        ax.plot(Z, OUT[k], color=c, lw=2, label=f"{k} (α = {alpha[k]:.2f})")
    ax.fill_between(Z, agr, color="#555", alpha=0.30, label="Hasil agregasi")
    ax.axvline(z, color="#D97706", linestyle="--", lw=1.6, label=f"Z* = {z:.2f}")
    ax.set(title=f"Output fuzzy: {kec}", xlabel="Semesta output (Z)", ylabel="Derajat keanggotaan",
           xlim=(150, 600), ylim=(-0.05, 1.1))
    ax.legend(fontsize=8)
    fig.tight_layout()
    kiri.markdown("**Derajat Keanggotaan Output dan Hasil Agregasi**")
    kiri.pyplot(fig)

    fig2 = Figure(figsize=(5.5, 4.0), facecolor=WHITE)
    ax2 = fig2.add_subplot(111)
    x = np.arange(len(h.urut))
    zs = [h.z_by[k] for k in h.urut]
    ax2.bar(x, zs, color=[WARNA_KAT[h.kat_by[k]] for k in h.urut], alpha=0.85, width=0.7)
    i_sel = h.urut.index(kec)
    ax2.bar([i_sel], [zs[i_sel]], color="none", edgecolor="black", linewidth=2, width=0.7)
    for t in (300, 450):
        ax2.axhline(t, color="#777", linestyle=":", linewidth=1)
    ax2.set_ylim(150, 600)
    ax2.set_ylabel("Z* (centroid)")
    ax2.set_xticks(x)
    ax2.set_xticklabels(h.urut, rotation=60, ha="right", fontsize=6)
    ax3 = ax2.twinx()
    ax3.plot(x, [h.idx_by[k] for k in h.urut], "o-", color="#2F4B7C", markersize=3.5, linewidth=1.2,
             label="Indeks kerawanan (acuan)")
    ax3.set_ylim(0, 1)
    ax3.set_ylabel("Indeks (0–1)")
    ax3.spines["top"].set_visible(False)
    ax3.tick_params(colors=MUTED, labelsize=8)
    handles = [Patch(color=c, label=k) for k, c in WARNA_KAT.items()] + ax3.get_legend_handles_labels()[0]
    ax2.legend(handles=handles, fontsize=7, ncol=2, loc="upper right")
    fig2.tight_layout()
    kanan.markdown("**Perbandingan Z\\* (centroid) dan Indeks Kerawanan Banjir**")
    kanan.pyplot(fig2)


def page_defuzz():
    st.subheader("Defuzzifikasi")
    st.caption("Agregasi output (implikasi min, komposisi max) dan metode centroid untuk setiap kecamatan.")
    kec = st.selectbox("Pilih kecamatan:", h.kecamatan, key="kec_defuzz")
    _, alpha, agr, z = h.inf[kec]
    st.info(f"Z* = {z:.2f}   →   {kategori(z)}")
    fig = Figure(figsize=(9.0, 5.0), facecolor=WHITE)
    ax = fig.add_subplot(111)
    for k, c in zip(OUT, WARNA_OUT):
        ax.plot(Z, OUT[k], color=c, linestyle=":", lw=1.3)
        ax.fill_between(Z, np.minimum(OUT[k], alpha[k]), color=c, alpha=0.25,
                        label=f"{k}: dipotong pada α = {alpha[k]:.3f}")
    ax.plot(Z, agr, color="#2F4B7C", lw=2, label="Agregasi (max)")
    ax.axvline(z, color="#DC6B32", linewidth=2, linestyle="--", label=f"Centroid Z* = {z:.2f}")
    for t in (300, 450):
        ax.axvline(t, color="#999", linewidth=0.8, linestyle=":")
    ax.set(title=f"Defuzzifikasi Kecamatan {kec}", xlabel="Semesta pembicaraan output (Z)",
           ylabel="Derajat keanggotaan", xlim=(150, 600), ylim=(0, 1.05))
    ax.legend(fontsize=8, ncol=2)
    fig.tight_layout()
    st.pyplot(fig)


def page_grafik():
    st.subheader("Grafik FIS")
    st.caption("Grafik lengkap dari proses FIS. Gunakan tombol 'Simpan Grafik (ZIP)' di sidebar untuk menyimpan semuanya.")
    t1, t2, t3, t4, t5 = st.tabs(["Fungsi Keanggotaan", "Heatmap Fuzzifikasi", "Hasil Semua Kecamatan",
                                  "Defuzzifikasi Semua", "Per Kecamatan"])
    with t1:
        st.pyplot(fc.fig_fungsi_keanggotaan(h))
    with t2:
        st.pyplot(fc.fig_heatmap(h))
    with t3:
        st.pyplot(fc.fig_hasil_semua(h))
    with t4:
        st.pyplot(fc.fig_defuzz_semua(h))
    with t5:
        kec = st.selectbox("Pilih kecamatan:", h.kecamatan, key="kec_grafik")
        st.pyplot(fc.fig_kecamatan(h, kec))


{"Overview": page_overview, "Fuzzyfikasi": page_fuzzyfikasi, "Hasil Analisis": page_hasil,
 "Defuzzifikasi": page_defuzz, "Grafik FIS": page_grafik}[page]()
