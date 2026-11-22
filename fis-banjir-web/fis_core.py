"""
fis_core.py - Inti perhitungan FIS Mamdani dan fungsi grafik (tanpa tkinter, siap dipakai di web).

Berisi: fungsi keanggotaan, basis aturan, inferensi (min/max/centroid), pembacaan Excel,
kelas Hasil, fungsi grafik (matplotlib Figure), dan ekspor Excel/grafik.
"""

import itertools
import os
import re

import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.figure import Figure
from matplotlib.patches import Patch, Rectangle

matplotlib.rcParams.update({"font.size": 9, "axes.spines.top": False, "axes.spines.right": False})


class DataError(Exception):
    """Kesalahan pada file data (tabel tidak ditemukan, tidak ada baris valid, dst.)."""


def trapmf(x, a, b, c, d):
    """Fungsi keanggotaan trapesium."""
    x = np.asarray(x, dtype=float)
    y = np.zeros_like(x)
    if b > a:
        y = np.where((x > a) & (x < b), (x - a) / (b - a), y)
    else:
        y = np.where(x <= b, 1.0, y)
    y = np.where((x >= b) & (x <= c), 1.0, y)
    if d > c:
        y = np.where((x > c) & (x < d), (d - x) / (d - c), y)
    else:
        y = np.where(x >= c, 1.0, y)
    return y


# parameter (a, b, c, d) tiap himpunan fuzzy
MF = {
    "Kepadatan": {  # jiwa/km2
        "rendah": (0, 0, 500, 1500),
        "sedang": (500, 1500, 3000, 4500),
        "tinggi": (3000, 4500, 6000, 8000),
        "sangat tinggi": (6000, 8000, 20000, 20000),
    },
    "DAS": {  # luas Daerah Aliran Sungai (Ha)
        "sempit": (0, 0, 1850, 2150),
        "sedang": (1850, 2150, 2450, 2750),
        "luas": (2450, 2750, 5000, 5000),
    },
    "Kemiringan": {  # %
        "datar": (0, 0, 5, 10),
        "landai": (5, 10, 14, 18),
        "curam": (14, 18, 100, 100),
    },
    "Ketinggian": {  # mdpl
        "rendah": (0, 0, 680, 750),
        "sedang": (680, 750, 900, 1050),
        "tinggi": (900, 1050, 3000, 3000),
    },
    "CurahHujan": {  # mm/hari (hujan tahunan / 366)
        "rendah": (0, 0, 4.9, 5.6),
        "sedang": (4.9, 5.6, 6.3, 7.1),
        "tinggi": (6.3, 7.1, 15, 15),
    },
}
# Arah skor DAS (ubah di sini jika ingin sebaliknya, mis. {"sempit": 0, "sedang": 1, "luas": 2}):
# pada data Kabupaten Bandung, kecamatan dengan nilai DAS kecil (cekungan/dataran rendah: Dayeuhkolot,
# Katapang, Margahayu) memiliki indeks kerawanan tinggi, sehingga DAS sempit diberi skor tertinggi.
DAS_SKOR = {"sempit": 2, "sedang": 1, "luas": 0}
# skor kontribusi tiap himpunan terhadap kerawanan banjir (untuk membentuk basis aturan)
SKOR = {
    "Kepadatan": {"rendah": 0, "sedang": 1, "tinggi": 2, "sangat tinggi": 3},
    "DAS": DAS_SKOR,
    "Kemiringan": {"datar": 2, "landai": 1, "curam": 0},
    "Ketinggian": {"rendah": 2, "sedang": 1, "tinggi": 0},
    "CurahHujan": {"rendah": 0, "sedang": 1, "tinggi": 2},
}
VARS = list(MF)

# Basis aturan: 4 x 3 x 3 x 3 x 3 = 324 aturan. Skor maksimum = 3+2+2+2+2 = 11.
BATAS_AMAN, BATAS_RAWAN = 4, 7


def konsekuen(total):
    return "aman" if total <= BATAS_AMAN else ("rawan" if total <= BATAS_RAWAN else "banjir")


rules = []
for _i, _combo in enumerate(itertools.product(*[list(MF[v]) for v in VARS]), 1):
    _total = sum(SKOR[v][s] for v, s in zip(VARS, _combo))
    rules.append({"No": f"R{_i}", **dict(zip(VARS, _combo)), "Skor": _total, "Kerawanan": konsekuen(_total)})
rules_df = pd.DataFrame(rules)

# Himpunan output (semesta 150-600)
Z = np.arange(150, 601, 1.0)
OUT = {
    "aman": trapmf(Z, 150, 150, 250, 350),
    "rawan": trapmf(Z, 250, 375, 375, 500),
    "banjir": trapmf(Z, 400, 500, 600, 600),
}


def kategori(z):
    return "Aman" if z <= 300 else ("Rawan" if z < 450 else "Banjir")


def kategori_indeks(i):
    return "Aman" if i <= 0.33 else ("Rawan" if i <= 0.66 else "Banjir")


def proses(row):
    """Fuzzifikasi, implikasi (min), komposisi (max), defuzzifikasi (centroid) untuk satu kecamatan."""
    mu = {v: {s: float(trapmf(row[v], *p)) for s, p in MF[v].items()} for v in VARS}
    alphas = [min(mu[v][r[v]] for v in VARS) for r in rules]                   # implikasi (min)
    alpha_out = {k: 0.0 for k in OUT}
    for r, a in zip(rules, alphas):                                            # komposisi (max)
        alpha_out[r["Kerawanan"]] = max(alpha_out[r["Kerawanan"]], a)
    agregat = np.max([np.minimum(OUT[k], alpha_out[k]) for k in OUT], axis=0)
    z = float((Z * agregat).sum() / agregat.sum())                             # defuzzifikasi (centroid)
    n_aktif = sum(a > 0 for a in alphas)
    return mu, alpha_out, agregat, z, n_aktif


# ---------------------------------------------------------------------
# Membaca data Excel (posisi kolom bebas, dicari lewat header)
# ---------------------------------------------------------------------

KUNCI = {  # kata kunci header (huruf kecil) -> nama kolom internal
    "kecamatan": "Kecamatan", "kepadatan": "Kepadatan", "aliran": "DAS",
    "kemiringan": "Kemiringan", "ketinggian": "Ketinggian",
    "curah": "CurahHujan", "indeks": "Indeks",
}
WAJIB = ["Kecamatan", "Kepadatan", "DAS", "Kemiringan", "Ketinggian", "CurahHujan"]


def nilai(v):
    """Ubah sel menjadi angka: rumus '=a/b' dihitung, '-' atau kosong menjadi NaN."""
    if isinstance(v, str):
        m = re.fullmatch(r"=\s*([\d.]+)\s*/\s*([\d.]+)", v.strip())
        if m:
            return float(m.group(1)) / float(m.group(2))
        try:
            return float(v)
        except ValueError:
            return np.nan
    return np.nan if v is None else float(v)


def cari_tabel(wb):
    """Cari sheet dan baris header yang memuat kolom Kecamatan, Kepadatan, dst."""
    for ws in wb.worksheets:
        for r in range(1, 16):
            peta = {}
            for c in range(1, ws.max_column + 1):
                teks = str(ws.cell(r, c).value or "").lower()
                for kunci, nama in KUNCI.items():
                    if kunci in teks and nama not in peta:
                        peta[nama] = c
            if all(k in peta for k in WAJIB):
                return ws, r, peta
    return None, None, None


def baca_data(path):
    wb = openpyxl.load_workbook(path)
    ws, baris_header, peta = cari_tabel(wb)
    if ws is None:
        raise DataError("Tabel tidak ditemukan. Sheet yang ada: %s.\nFile harus punya header: Kecamatan, Kepadatan, "
                        "Daerah Aliran Sungai, Kemiringan, Ketinggian, Curah Hujan." % wb.sheetnames)
    baris = []
    for r in range(baris_header + 1, ws.max_row + 1):
        nama = ws.cell(r, peta["Kecamatan"]).value
        if isinstance(nama, str) and nama.strip():
            baris.append([nama.strip()] + [nilai(ws.cell(r, peta[k]).value) if k in peta else np.nan
                                           for k in ["Kepadatan", "DAS", "Kemiringan", "Ketinggian", "CurahHujan", "Indeks"]])
    raw = pd.DataFrame(baris, columns=["Kecamatan", "Kepadatan", "DAS", "Kemiringan",
                                       "Ketinggian", "CurahHujan", "Indeks"])
    # Jika curah hujan terbaca sebagai angka tahunan (> 100), ubah ke mm/hari
    if len(raw) and raw["CurahHujan"].median() > 100:
        raw["CurahHujan"] = raw["CurahHujan"] / 366
    return raw, {"sheet": ws.title, "header": baris_header, "kolom": peta}


class Hasil:
    """Seluruh hasil proses FIS untuk satu file data."""

    def __init__(self, path):
        self.path = path
        self.raw, self.info = baca_data(path)

        df = self.raw.copy()
        # Kepadatan: angka berformat titik ribuan terbaca sebagai desimal (1.849 -> 1849)
        df["Kepadatan"] = df["Kepadatan"].apply(lambda v: v * 1000 if v < 100 else v)
        # Curah hujan 0 (Kutawaringin) berarti data kosong, bukan hujan nol
        df.loc[df["CurahHujan"] == 0, "CurahHujan"] = np.nan
        # Baris yang datanya tidak lengkap tidak diproses
        lengkap = df[["Kepadatan", "DAS", "Kemiringan", "Ketinggian", "CurahHujan"]].notna().all(axis=1)
        self.tidak_lengkap = df.loc[~lengkap, "Kecamatan"].tolist()
        df = df[lengkap].reset_index(drop=True)
        if df.empty:
            raise DataError("Tidak ada baris data yang lengkap. Periksa isi file (sheet %s, header baris %d)."
                            % (self.info["sheet"], self.info["header"]))
        self.df = df

        hasil, fuzz, inf = [], [], {}
        for _, row in df.iterrows():
            mu, ao, agr, z, n = proses(row)
            inf[row["Kecamatan"]] = (mu, ao, agr, z)
            fuzz.append({"Kecamatan": row["Kecamatan"],
                         **{f"{v} - {s}": round(m, 4) for v in VARS for s, m in mu[v].items()}})
            hasil.append({"Kecamatan": row["Kecamatan"], "Kepadatan": row["Kepadatan"], "DAS": row["DAS"],
                          "Kemiringan": row["Kemiringan"], "Ketinggian": row["Ketinggian"],
                          "CurahHujan": round(row["CurahHujan"], 2), "Indeks": row["Indeks"],
                          "Aturan aktif": n,
                          "alpha aman": round(ao["aman"], 4), "alpha rawan": round(ao["rawan"], 4),
                          "alpha banjir": round(ao["banjir"], 4),
                          "Z*": round(z, 2), "Kategori": kategori(z)})
        hdf = pd.DataFrame(hasil).sort_values("Z*", ascending=False).reset_index(drop=True)
        hdf["Kategori indeks"] = hdf["Indeks"].apply(lambda i: kategori_indeks(i) if pd.notna(i) else "-")
        hdf["Sesuai"] = np.where(hdf["Indeks"].isna(), "-",
                                 np.where(hdf["Kategori"] == hdf["Kategori indeks"], "Ya", "Tidak"))
        self.hasil_df = hdf
        self.fuzz_df = pd.DataFrame(fuzz)
        self.inf = inf
        self.data = df.set_index("Kecamatan")

        # perbandingan dengan indeks kerawanan banjir (acuan)
        banding = hdf[hdf["Indeks"].notna()]
        self.n_banding = len(banding)
        self.n_sesuai = int((banding["Sesuai"] == "Ya").sum())
        self.akurasi = self.n_sesuai / self.n_banding * 100 if self.n_banding else float("nan")
        self.spearman = banding["Z*"].rank().corr(banding["Indeks"].rank()) if self.n_banding > 2 else float("nan")
        self.pearson = banding["Z*"].corr(banding["Indeks"]) if self.n_banding > 2 else float("nan")
        self.n_kat = hdf["Kategori"].value_counts().to_dict()

        # Kategori menurut Indeks Kerawanan Banjir pada Excel (acuan untuk halaman Overview)
        self.kat_idx_by = {k: (kategori_indeks(i) if pd.notna(i) else "-")
                           for k, i in zip(hdf["Kecamatan"], hdf["Indeks"])}
        self.n_kat_idx = {k: sum(1 for v in self.kat_idx_by.values() if v == k) for k in ("Banjir", "Rawan", "Aman")}
        self.tanpa_indeks = sorted(k for k, v in self.kat_idx_by.items() if v == "-")

        self.urut = list(hdf["Kecamatan"])                    # urut Z* tertinggi
        self.kecamatan = sorted(hdf["Kecamatan"])             # urut abjad (untuk combobox)
        self.z_by = dict(zip(hdf["Kecamatan"], hdf["Z*"]))
        self.kat_by = dict(zip(hdf["Kecamatan"], hdf["Kategori"]))
        self.idx_by = dict(zip(hdf["Kecamatan"], hdf["Indeks"]))


# =====================================================================
# 2. KONFIGURASI TAMPILAN
# =====================================================================

APP_TITLE = "Fuzzy Inference System Mamdani | Analisis Kerawanan Banjir"
BG = "#F4F6FA"
SIDEBAR = "#17243A"
SIDEBAR_ACTIVE = "#263D5D"
ACCENT = "#3B82F6"
TEXT = "#243247"
MUTED = "#718096"
WHITE = "#FFFFFF"

WARNA_KAT = {"Aman": "#2e8b57", "Rawan": "#e0a100", "Banjir": "#c0392b"}
WARNA_MF = ["#3b6fb6", "#e08a1e", "#3a9d5d", "#9b59b6"]
WARNA_OUT = ["#2e8b57", "#e0a100", "#c0392b"]

LABEL = {"Kepadatan": "Kepadatan penduduk", "DAS": "Daerah aliran sungai", "Kemiringan": "Kemiringan wilayah",
         "Ketinggian": "Ketinggian wilayah", "CurahHujan": "Curah hujan"}
SHORT = {"Kepadatan": "Padat", "DAS": "DAS", "Kemiringan": "Slope", "Ketinggian": "Elev", "CurahHujan": "Hujan"}
SATUAN = {"Kepadatan": "jiwa/km²", "DAS": "Ha", "Kemiringan": "%", "Ketinggian": "mdpl", "CurahHujan": "mm/hari"}
RENTANG = {"Kepadatan": (0, 12500), "DAS": (1500, 3700), "Kemiringan": (0, 25),
           "Ketinggian": (550, 1800), "CurahHujan": (4, 10)}


def fmt(var, v):
    if v != v:
        return "-"
    if var in ("Kepadatan", "Ketinggian"):
        return f"{v:,.0f}".replace(",", ".")
    return f"{v:.2f}"          # DAS, Kemiringan, Curah hujan: 2 desimal seperti di Excel


def kat_text(h, kec):
    teks = f"Z* = {h.z_by[kec]:.2f}  ({h.kat_by[kec]})"
    idx = h.idx_by[kec]
    if idx == idx:
        teks += f"   |   Indeks acuan = {idx:.2f} ({kategori_indeks(idx)})"
    return teks


# =====================================================================
# 3. GRAFIK  (dari fis_grafik.py) - dipakai untuk tampilan di dashboard DAN untuk disimpan
# =====================================================================

def _plot_mf(ax, var, x_val=None, mu=None):
    lo, hi = RENTANG[var]
    x = np.linspace(lo, hi, 600)
    for (s, p), c in zip(MF[var].items(), WARNA_MF):
        y = trapmf(x, *p)
        ax.plot(x, y, color=c, lw=2, label=s)
        ax.fill_between(x, y, color=c, alpha=0.08)
        if x_val is not None:
            ax.plot(x_val, mu[var][s], "o", color=c, ms=6, zorder=5)
    if x_val is not None:
        ax.axvline(x_val, color="#333", ls="--", lw=1)
    ax.set_title(f"{var} ({SATUAN[var]})", fontsize=10, weight="bold", pad=26)
    ax.set_ylim(-0.03, 1.08)
    ax.set_xlim(lo, hi)
    ax.set_ylabel("derajat keanggotaan (μ)")
    # legenda di atas grafik (di bawah judul), tidak menempel pada kurva
    ax.legend(fontsize=7.5, frameon=False, loc="lower center", bbox_to_anchor=(0.5, 1.0),
              ncol=len(MF[var]), handlelength=1.6, columnspacing=1.3, borderaxespad=0.5)


def _plot_output(ax, agr=None, z=None):
    for k, c in zip(OUT, WARNA_OUT):
        ax.plot(Z, OUT[k], color=c, lw=2, label=k)
    if agr is not None:
        ax.fill_between(Z, agr, color="#555", alpha=0.35, label="hasil agregasi")
        ax.axvline(z, color="k", ls="--", lw=1.2)
        ax.text(z, 1.04, f" Z* = {z:.1f}", fontsize=9, weight="bold", va="bottom")
    ax.set_title("Output kerawanan banjir (semesta 150–600)", fontsize=10, weight="bold", pad=26)
    ax.set_ylim(-0.03, 1.15)
    ax.set_xlim(150, 600)
    ax.set_ylabel("derajat keanggotaan (μ)")
    ax.legend(fontsize=7.5, frameon=False, loc="lower center", bbox_to_anchor=(0.5, 1.0),
              ncol=4, handlelength=1.6, columnspacing=1.3, borderaxespad=0.5)


def fig_fungsi_keanggotaan(h=None):
    """Grafik 1: fungsi keanggotaan semua variabel input dan output."""
    fig = Figure(figsize=(13, 11), facecolor=WHITE)
    axes = fig.subplots(3, 2)
    for ax, v in zip(axes.flat, VARS):
        _plot_mf(ax, v)
        ax.set_xlabel(SATUAN[v])
    _plot_output(axes.flat[-1])
    fig.suptitle("Fungsi Keanggotaan FIS Mamdani (5 input, 1 output)", fontsize=14, weight="bold")
    fig.tight_layout(rect=(0, 0, 1, 0.97))
    return fig


def fig_heatmap(h):
    """Grafik 2: heatmap derajat keanggotaan hasil fuzzifikasi seluruh kecamatan."""
    fz = h.fuzz_df.set_index("Kecamatan").loc[h.urut]
    fig = Figure(figsize=(14, 0.36 * len(fz) + 2.2), facecolor=WHITE)
    ax = fig.add_subplot(111)
    im = ax.imshow(fz.values, aspect="auto", cmap="Blues", vmin=0, vmax=1)
    ax.set_xticks(range(fz.shape[1]))
    ax.set_xticklabels(fz.columns, rotation=60, ha="right")
    ax.set_yticks(range(len(fz)))
    ax.set_yticklabels(fz.index)
    for i in range(fz.shape[0]):
        for j in range(fz.shape[1]):
            val = fz.values[i, j]
            if val > 0:
                ax.text(j, i, f"{val:.2f}".rstrip("0").rstrip("."), ha="center", va="center", fontsize=6.5,
                        color="white" if val > 0.55 else "#222")
    ax.set_title("Hasil Fuzzifikasi: derajat keanggotaan tiap kecamatan (urut Z* tertinggi)", weight="bold")
    for s in ax.spines.values():
        s.set_visible(False)
    fig.colorbar(im, ax=ax, fraction=0.025, pad=0.01, label="μ")
    fig.tight_layout()
    return fig


def fig_hasil_semua(h):
    """Grafik 3: Z* seluruh kecamatan dan perbandingan dengan indeks kerawanan."""
    d = h.hasil_df
    fig = Figure(figsize=(13, 0.34 * len(d) + 2), facecolor=WHITE)
    a1, a2 = fig.subplots(1, 2, sharey=True, gridspec_kw={"width_ratios": [1.6, 1]})
    y = np.arange(len(d))[::-1]
    a1.barh(y, d["Z*"], color=[WARNA_KAT[k] for k in d["Kategori"]])
    for yi, z in zip(y, d["Z*"]):
        a1.text(z + 4, yi, f"{z:.1f}", va="center", fontsize=7.5)
    for t in (300, 450):
        a1.axvline(t, color="#555", ls=":", lw=1)
    a1.set_yticks(y)
    a1.set_yticklabels(d["Kecamatan"])
    a1.set_xlim(150, 600)
    a1.set_xlabel("Z* (centroid)")
    a1.set_title("Hasil FIS Mamdani", weight="bold")
    a1.legend(handles=[Rectangle((0, 0), 1, 1, color=c) for c in WARNA_KAT.values()],
              labels=list(WARNA_KAT), frameon=False, loc="lower right")
    a2.barh(y, d["Indeks"].fillna(0), color=["#9aa5b1" if na else "#2f4b7c" for na in d["Indeks"].isna()])
    for yi, v in zip(y, d["Indeks"]):
        a2.text((0 if v != v else v) + 0.015, yi, "tidak ada data" if v != v else f"{v:.2f}",
                va="center", fontsize=7.5)
    for t in (0.33, 0.66):
        a2.axvline(t, color="#555", ls=":", lw=1)
    a2.set_xlim(0, 1.2)
    a2.set_xlabel("Indeks (0–1)")
    a2.set_title("Indeks kerawanan banjir (acuan)", weight="bold")
    fig.tight_layout()
    return fig


def fig_defuzz_semua(h):
    """Grafik 4: agregasi dan defuzzifikasi seluruh kecamatan (small multiples)."""
    n = len(h.urut)
    cols = 5
    rows = int(np.ceil(n / cols))
    fig = Figure(figsize=(15, 2.2 * rows), facecolor=WHITE)
    axes = fig.subplots(rows, cols, sharex=True, sharey=True, squeeze=False)
    for ax, kec in zip(axes.flat, h.urut):
        _, _, agr, z = h.inf[kec]
        ax.fill_between(Z, agr, color=WARNA_KAT[kategori(z)], alpha=0.55)
        ax.axvline(z, color="k", lw=1)
        ax.set_title(f"{kec}  Z*={z:.0f}", fontsize=8.5)
        ax.set_ylim(0, 1.05)
        ax.set_xlim(150, 600)
    for ax in list(axes.flat)[n:]:
        ax.axis("off")
    fig.suptitle("Agregasi & defuzzifikasi (centroid) seluruh kecamatan", fontsize=13, weight="bold")
    fig.tight_layout(rect=(0, 0, 1, 0.97))
    return fig


def fig_kecamatan(h, kec):
    """Grafik 5: satu halaman per kecamatan (fuzzifikasi tiap variabel + output)."""
    row = h.data.loc[kec]
    mu, alpha, agr, z = h.inf[kec]
    fig = Figure(figsize=(11, 11), facecolor=WHITE)
    axes = fig.subplots(3, 2)
    for ax, v in zip(axes.flat, VARS):
        _plot_mf(ax, v, row[v], mu)
        ax.set_xlabel(f"nilai = {row[v]:.2f} {SATUAN[v]}")
    _plot_output(axes.flat[-1], agr, z)
    axes.flat[-1].set_xlabel("α aman=%.2f  rawan=%.2f  banjir=%.2f" % (alpha["aman"], alpha["rawan"], alpha["banjir"]))
    fig.suptitle(f"{kec}: Z* = {z:.2f} ({kategori(z)})", fontsize=14, weight="bold", color=WARNA_KAT[kategori(z)])
    fig.tight_layout(rect=(0, 0, 1, 0.97))
    return fig


# =====================================================================
# 4. EKSPOR  (Excel dan grafik)
# =====================================================================

def simpan_excel(h, path):
    with pd.ExcelWriter(path) as w:
        h.df.rename(columns={"Kepadatan": "Kepadatan (jiwa/km2)", "DAS": "Daerah Aliran Sungai (Ha)",
                             "Kemiringan": "Kemiringan (%)", "Ketinggian": "Ketinggian (mdpl)",
                             "CurahHujan": "Curah Hujan (mm/hari)", "Indeks": "Indeks Kerawanan Banjir (0-1)"}
                    ).to_excel(w, sheet_name="Data_Bersih", index=False)
        h.fuzz_df.to_excel(w, sheet_name="Fuzzifikasi", index=False)
        rules_df.to_excel(w, sheet_name="Basis_Aturan", index=False)
        h.hasil_df.to_excel(w, sheet_name="Hasil", index=False)


def simpan_grafik(h, folder):
    os.makedirs(folder, exist_ok=True)
    for nama, fn in [("1_Fungsi_Keanggotaan.png", fig_fungsi_keanggotaan),
                     ("2_Heatmap_Fuzzifikasi.png", fig_heatmap),
                     ("3_Hasil_Semua_Kecamatan.png", fig_hasil_semua),
                     ("4_Defuzzifikasi_Semua_Kecamatan.png", fig_defuzz_semua)]:
        fn(h).savefig(os.path.join(folder, nama), dpi=150)
    with PdfPages(os.path.join(folder, "5_Grafik_Per_Kecamatan.pdf")) as pdf:
        for kec in h.urut:
            pdf.savefig(fig_kecamatan(h, kec))


