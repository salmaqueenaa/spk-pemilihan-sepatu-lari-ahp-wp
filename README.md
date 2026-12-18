# Dashboard SPK Pemilihan Sepatu Lari – AHP dan WP

## Fitur
- Dashboard utama dan rekomendasi tiga alternatif terbaik
- Data 30 alternatif dari sheet `DATA ALTERNATIF`
- Matriks AHP, bobot prioritas, dan Consistency Ratio
- Perhitungan WP baseline (Vektor S, Vektor V, ranking)
- Analisis sensitivitas 10 skenario ±20% dengan normalisasi bobot
- Evaluasi kesesuaian keputusan berbasis skor dan spesifikasi dataset
- Ekspor hasil ke Excel

## Instalasi (Windows / Python 3.11)
Buka terminal di folder aplikasi, lalu jalankan:

```bash
python -m venv .venv
.venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
python -m streamlit run app.py
```

Buka alamat lokal yang ditampilkan Streamlit (umumnya http://localhost:8501).

## Workbook
File `dataset_SPK.xlsx` disertakan sebagai data awal. Untuk menggunakan workbook yang sudah kamu revisi di Excel, unggah file `.xlsx` melalui sidebar aplikasi. Pastikan sheet `DATA ALTERNATIF` memiliki kolom Kode, Merek, Harga, Kenyamanan, Bantalan, Berat, dan Daya Tahan.

Aplikasi menghitung ulang WP dan skenario sensitivitas dari data serta bobot AHP workbook. Hasil ranking dapat berbeda bila workbook yang diunggah berbeda dari dataset awal.

## Catatan
Aplikasi tidak memerlukan scikit-learn. Evaluasi kesesuaian keputusan adalah evaluasi berbasis skor dataset, bukan pengganti uji pemakaian atau survei pengguna.
