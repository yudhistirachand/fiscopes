# FIS Mamdani – Kerawanan Banjir Kabupaten Bandung (versi web)

Dashboard Streamlit untuk analisis kerawanan banjir dengan Fuzzy Inference System Mamdani.

## Struktur
```
app.py                 tampilan web (Streamlit)
fis_core.py            perhitungan FIS + grafik (tanpa tkinter)
data/*.xlsx            data bawaan (bisa diganti lewat upload di sidebar)
assets/peta_kecamatan.png
requirements.txt
```

## Jalankan di komputer
```
pip install -r requirements.txt
streamlit run app.py
```

## Online via GitHub + Streamlit Community Cloud (gratis)
1. Buat repository baru di GitHub (public), lalu unggah semua isi folder ini.
2. Buka https://share.streamlit.io, login dengan akun GitHub.
3. Klik **Create app** → pilih repository, branch `main`, Main file path `app.py` → **Deploy**.
4. Setelah beberapa menit aplikasi online di `https://<nama-app>.streamlit.app`.
Setiap `git push` ke GitHub akan memperbarui aplikasi otomatis.

> `requirements.txt` mengunci Streamlit ke versi 1.40.2 agar parameter `use_container_width` tetap berlaku.
