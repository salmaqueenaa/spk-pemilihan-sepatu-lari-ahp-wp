import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
from pathlib import Path

st.set_page_config(page_title="SPK Sepatu Lari | AHP-WP", page_icon="👟", layout="wide")

CRITERIA = ["C1 Harga", "C2 Kenyamanan", "C3 Bantalan", "C4 Berat", "C5 Daya Tahan"]
CRITERIA_META = {
    "C1 Harga": {"kind": "Cost", "unit": "Rp"},
    "C2 Kenyamanan": {"kind": "Benefit", "unit": "Skor"},
    "C3 Bantalan": {"kind": "Benefit", "unit": "Skor"},
    "C4 Berat": {"kind": "Cost", "unit": "gram"},
    "C5 Daya Tahan": {"kind": "Benefit", "unit": "Skor"},
}
DEFAULT_WEIGHTS = np.array([1, 9, 3, 1, 3], dtype=float) / 17
# Pairwise matrix follows the AHP judgments used in the project.
AHP_MATRIX = np.array([
    [1, 1/9, 1/3, 1, 1/3],
    [9, 1, 3, 9, 3],
    [3, 1/3, 1, 3, 1],
    [1, 1/9, 1/3, 1, 1/3],
    [3, 1/3, 1, 3, 1],
], dtype=float)
RI_5 = 1.12
SCENARIOS = [
    ("S1", "Harga naik 20%", 0, 1.2),
    ("S2", "Harga turun 20%", 0, 0.8),
    ("S3", "Kenyamanan naik 20%", 1, 1.2),
    ("S4", "Kenyamanan turun 20%", 1, 0.8),
    ("S5", "Bantalan naik 20%", 2, 1.2),
    ("S6", "Bantalan turun 20%", 2, 0.8),
    ("S7", "Berat naik 20%", 3, 1.2),
    ("S8", "Berat turun 20%", 3, 0.8),
    ("S9", "Daya Tahan naik 20%", 4, 1.2),
    ("S10", "Daya Tahan turun 20%", 4, 0.8),
]

st.markdown("""
<style>
.block-container{padding-top:1.4rem;padding-bottom:2.2rem}
.hero{padding:1.4rem 1.6rem;border-radius:15px;background:linear-gradient(115deg,#12345a,#23649a);color:#fff;margin-bottom:1rem}
.hero h1{color:#fff;margin:0;font-size:1.8rem}.hero p{color:#e6eef8;margin:.35rem 0 0}
div[data-testid="stMetric"]{background:#fff;border:1px solid #e6ebf2;padding:12px 15px;border-radius:12px}
.small-note{font-size:.9rem;color:#64748b}
</style>
<div class="hero"><h1>👟 Sistem Pendukung Keputusan Pemilihan Sepatu Lari</h1><p>Analisis pembobotan AHP dan perangkingan Weighted Product (WP)</p></div>
""", unsafe_allow_html=True)


def parse_number(value):
    if pd.isna(value):
        return np.nan
    if isinstance(value, (int, float, np.integer, np.floating)):
        return float(value)
    s = str(value).strip().replace("Rp", "").replace("rp", "").replace("gr", "").replace("GR", "").replace(" ", "")
    if not s:
        return np.nan
    if "." in s and "," not in s:
        parts = s.split(".")
        if len(parts) > 1 and all(p.isdigit() for p in parts) and len(parts[-1]) == 3:
            s = "".join(parts)
    elif "," in s and "." not in s:
        s = s.replace(",", ".")
    elif "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except (TypeError, ValueError):
        return np.nan


def load_data(file_obj):
    xls = pd.ExcelFile(file_obj)
    sheet = next((s for s in xls.sheet_names if s.strip().upper() == "DATA ALTERNATIF"), None)
    if sheet is None:
        raise ValueError("Sheet 'DATA ALTERNATIF' tidak ditemukan.")
    raw = pd.read_excel(xls, sheet_name=sheet, header=None)
    header_idx = None
    for i in range(min(len(raw), 60)):
        vals = ["" if pd.isna(v) else str(v).strip().lower() for v in raw.iloc[i].tolist()]
        if "kode" in vals and any("merek" in v for v in vals):
            header_idx = i
            break
    if header_idx is None:
        raise ValueError("Baris header dengan kolom Kode dan Merek tidak ditemukan.")
    df = pd.read_excel(xls, sheet_name=sheet, header=header_idx)
    rename = {}
    for col in df.columns:
        label = "" if pd.isna(col) else str(col).strip().lower()
        if label == "kode": rename[col] = "Kode"
        elif "merek" in label or "nama sepatu" in label: rename[col] = "Merek"
        elif "harga" in label: rename[col] = "C1 Harga"
        elif "kenyamanan" in label: rename[col] = "C2 Kenyamanan"
        elif "bantalan" in label or "cushion" in label: rename[col] = "C3 Bantalan"
        elif "berat" in label: rename[col] = "C4 Berat"
        elif "daya tahan" in label or "durability" in label: rename[col] = "C5 Daya Tahan"
    df = df.rename(columns=rename)
    required = ["Kode", "Merek", *CRITERIA]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError("Kolom tidak lengkap pada DATA ALTERNATIF: " + ", ".join(missing))
    df = df[required].dropna(subset=["Kode", "Merek"]).copy()
    df["Kode"] = df["Kode"].astype(str).str.strip()
    df["Merek"] = df["Merek"].astype(str).str.strip()
    for c in CRITERIA:
        df[c] = df[c].map(parse_number)
    df = df[df["Kode"].str.match(r"^A\d+$", na=False)].copy()
    df = df.drop_duplicates(subset=["Kode"], keep="first").sort_values("Kode", key=lambda s: s.str.extract(r"(\d+)")[0].astype(int))
    if df.empty:
        raise ValueError("Tidak ada alternatif A1, A2, dan seterusnya yang terbaca.")
    return df.reset_index(drop=True)


def get_excel_weights(file_obj):
    try:
        if hasattr(file_obj, "seek"):
            file_obj.seek(0)
        xls = pd.ExcelFile(file_obj)
        if "WP_HASIL PERENGKINGAN" in xls.sheet_names:
            raw = pd.read_excel(xls, sheet_name="WP_HASIL PERENGKINGAN", header=None)
            # Excel row 6, columns B:F (zero-based row 5, columns 1:6)
            vals = [parse_number(raw.iloc[5, c]) for c in range(1, 6)]
            vals = np.array(vals, dtype=float)
            if np.isfinite(vals).all() and (vals > 0).all():
                return vals / vals.sum()
    except Exception:
        pass
    return DEFAULT_WEIGHTS.copy()


def ahp_diagnostics(matrix=AHP_MATRIX):
    col_sums = matrix.sum(axis=0)
    normalized = matrix / col_sums
    weights = normalized.mean(axis=1)
    weighted_sum = matrix @ weights
    consistency_vector = weighted_sum / weights
    lam_max = consistency_vector.mean()
    n = matrix.shape[0]
    ci = (lam_max - n) / (n - 1)
    cr = ci / RI_5
    return weights, normalized, weighted_sum, consistency_vector, lam_max, ci, cr


def wp_calculate(data, weights):
    df = data.copy()
    w = np.asarray(weights, dtype=float)
    w = w / w.sum()
    valid = df[CRITERIA].notna().all(axis=1) & (df[CRITERIA] > 0).all(axis=1)
    df["Status Data"] = np.where(valid, "Lengkap", "Belum lengkap")
    signed = w.copy()
    for i, c in enumerate(CRITERIA):
        if CRITERIA_META[c]["kind"] == "Cost":
            signed[i] *= -1
        df[f"{c} pangkat"] = np.where(valid, np.power(df[c], signed[i]), np.nan)
    pcols = [f"{c} pangkat" for c in CRITERIA]
    df["Vektor S"] = df[pcols].prod(axis=1, min_count=len(pcols))
    total_s = df["Vektor S"].sum(skipna=True)
    df["Vektor V"] = df["Vektor S"] / total_s if total_s > 0 else np.nan
    df["Peringkat"] = df["Vektor V"].rank(method="min", ascending=False)
    return df, w, signed


def make_sensitivity(data, base_weights):
    baseline, _, _ = wp_calculate(data, base_weights)
    complete_base = baseline[baseline["Status Data"] == "Lengkap"].copy()
    ranks = pd.DataFrame({"Kode": data["Kode"], "Merek": data["Merek"], "Ranking Awal": baseline["Peringkat"]})
    summaries = []
    scenario_results = {}
    base_rank_map = complete_base.set_index("Kode")["Peringkat"]
    for sid, label, idx, factor in SCENARIOS:
        changed = np.asarray(base_weights, dtype=float).copy()
        changed[idx] *= factor
        changed = changed / changed.sum()
        result, _, _ = wp_calculate(data, changed)
        scenario_results[sid] = (result, changed)
        ranks[sid] = result["Peringkat"].values
        valid_result = result[result["Status Data"] == "Lengkap"].sort_values("Vektor V", ascending=False)
        top = valid_result.iloc[0] if not valid_result.empty else None
        compare = result.set_index("Kode")["Peringkat"].reindex(base_rank_map.index)
        base_aligned = base_rank_map.reindex(compare.index)
        changed_count = int((compare != base_aligned).sum())
        rho = base_aligned.rank(method="average").corr(compare.rank(method="average")) if len(compare) > 1 else np.nan
        summaries.append({
            "Skenario": sid, "Perubahan bobot": label,
            "Kriteria diuji": CRITERIA[idx], "Bobot baru": changed[idx],
            "Total bobot": changed.sum(),
            "Peringkat 1": f"{top['Kode']} – {top['Merek']}" if top is not None else "—",
            "Vektor V terbaik": float(top["Vektor V"]) if top is not None else np.nan,
            "Alternatif berubah peringkat": changed_count,
            "Korelasi Spearman": rho,
        })
    return baseline, ranks, pd.DataFrame(summaries), scenario_results


def fmt_price(v):
    return "—" if pd.isna(v) else f"Rp {v:,.0f}".replace(",", ".")

# Sidebar upload and input
with st.sidebar:
    st.header("⚙️ Pengaturan")
    uploaded = st.file_uploader("Unggah workbook Excel (.xlsx)", type=["xlsx"])
    st.caption("Unggah workbook terbaru jika ingin menggunakan perubahan data dari Excel. Tanpa unggahan, aplikasi memakai workbook bawaan.")
    st.divider()
    st.caption("Bobot awal AHP mengikuti matriks perbandingan berpasangan proyek.")

base_dir = Path(__file__).resolve().parent
source = uploaded if uploaded is not None else base_dir / "dataset_SPK.xlsx"
if not source or (not uploaded and not source.exists()):
    st.warning("Workbook belum tersedia. Unggah file Excel untuk memulai.")
    st.stop()

try:
    data = load_data(source)
    base_weights = get_excel_weights(source)
except Exception as exc:
    st.error(f"Gagal membaca workbook: {exc}")
    st.stop()

baseline, rank_table, sensitivity_summary, scenario_results = make_sensitivity(data, base_weights)
ranked = baseline[baseline["Status Data"] == "Lengkap"].sort_values("Vektor V", ascending=False).reset_index(drop=True)
complete_n = len(ranked)

# Sidebar navigation
with st.sidebar:
    st.divider()
    page = st.radio("Navigasi", [
        "Dashboard Utama", "Data Alternatif", "Perhitungan AHP", "Perhitungan WP",
        "Analisis Sensitivitas", "Evaluasi Kesesuaian Keputusan", "Laporan & Ekspor"
    ])

if page == "Dashboard Utama":
    st.title("Dashboard Utama")
    a, b, c, d = st.columns(4)
    a.metric("Jumlah alternatif", len(data))
    b.metric("Data lengkap", complete_n)
    c.metric("Kriteria", len(CRITERIA))
    d.metric("Konsistensi AHP (CR)", f"{ahp_diagnostics()[6]:.4f}")
    if not ranked.empty:
        best = ranked.iloc[0]
        st.subheader("Rekomendasi utama")
        x, y, z = st.columns([1.3, 1, 1])
        x.metric("Sepatu terbaik", f"{best['Kode']} – {best['Merek']}")
        y.metric("Nilai preferensi", f"{best['Vektor V']:.6f}")
        z.metric("Peringkat", int(best["Peringkat"]))
        st.subheader("Tiga alternatif terbaik")
        top3 = ranked.head(3)[["Peringkat", "Kode", "Merek", *CRITERIA, "Vektor V"]].copy()
        st.dataframe(top3, use_container_width=True, hide_index=True)
        chart = px.bar(ranked.head(10).sort_values("Vektor V"), x="Vektor V", y="Merek", orientation="h", color="Vektor V", title="10 alternatif dengan nilai preferensi tertinggi", color_continuous_scale="Blues")
        chart.update_layout(height=480, xaxis_title="Nilai preferensi (V)", yaxis_title="", coloraxis_showscale=False)
        st.plotly_chart(chart, use_container_width=True)
    st.info("Dashboard menghitung ulang nilai WP dan seluruh skenario sensitivitas dari data alternatif serta bobot AHP dalam workbook.")

elif page == "Data Alternatif":
    st.title("Data Alternatif")
    st.caption("Data dibaca dari sheet DATA ALTERNATIF. Harga dan berat ditampilkan dalam satuan numerik.")
    st.dataframe(data, use_container_width=True, hide_index=True, column_config={
        "C1 Harga": st.column_config.NumberColumn("Harga", format="Rp %,.0f"),
        "C4 Berat": st.column_config.NumberColumn("Berat", format="%.0f gr"),
    })
    st.write(f"Total alternatif terbaca: **{len(data)}**")

elif page == "Perhitungan AHP":
    st.title("Perhitungan AHP")
    weights, norm_matrix, weighted_sum, cv, lam, ci, cr = ahp_diagnostics()
    st.subheader("Matriks perbandingan berpasangan")
    matrix_df = pd.DataFrame(AHP_MATRIX, index=CRITERIA, columns=CRITERIA)
    st.dataframe(matrix_df.style.format("{:.3f}"), use_container_width=True)
    st.subheader("Normalisasi dan bobot prioritas")
    ahp_df = pd.DataFrame({"Kriteria": CRITERIA, "Bobot prioritas": weights, "Bobot (%)": weights*100, "Sifat": [CRITERIA_META[c]["kind"] for c in CRITERIA]})
    st.dataframe(ahp_df, use_container_width=True, hide_index=True, column_config={"Bobot prioritas": st.column_config.NumberColumn(format="%.4f"), "Bobot (%)": st.column_config.NumberColumn(format="%.2f%%")})
    st.subheader("Uji konsistensi")
    p, q, r = st.columns(3)
    p.metric("Lambda maksimum", f"{lam:.4f}")
    q.metric("Consistency Index (CI)", f"{ci:.4f}")
    r.metric("Consistency Ratio (CR)", f"{cr:.4f}")
    if cr <= 0.10:
        st.success("Matriks konsisten karena CR ≤ 0,10.")
    else:
        st.error("Matriks belum konsisten karena CR > 0,10.")
    st.caption("Bobot dihitung dengan rata-rata normalisasi kolom (eigenvector aproksimasi).")

elif page == "Perhitungan WP":
    st.title("Perhitungan Weighted Product (WP)")
    st.write("Kriteria Cost menggunakan pangkat negatif, sedangkan Benefit menggunakan pangkat positif.")
    wdf = pd.DataFrame({"Kriteria": CRITERIA, "Sifat": [CRITERIA_META[c]["kind"] for c in CRITERIA], "Bobot": base_weights, "Pangkat WP": [(-base_weights[i] if CRITERIA_META[c]["kind"] == "Cost" else base_weights[i]) for i,c in enumerate(CRITERIA)]})
    st.dataframe(wdf, use_container_width=True, hide_index=True, column_config={"Bobot": st.column_config.NumberColumn(format="%.4f"), "Pangkat WP": st.column_config.NumberColumn(format="%.4f")})
    show = st.checkbox("Tampilkan nilai berpangkat setiap kriteria", value=False)
    cols = ["Peringkat", "Kode", "Merek", *CRITERIA]
    if show: cols += [f"{c} pangkat" for c in CRITERIA]
    cols += ["Vektor S", "Vektor V"]
    st.dataframe(ranked[cols], use_container_width=True, hide_index=True)

elif page == "Analisis Sensitivitas":
    st.title("Analisis Sensitivitas")
    st.write("Bobot satu kriteria dinaikkan atau diturunkan 20% relatif terhadap bobot awal. Bobot kriteria lain disesuaikan secara proporsional sehingga total bobot tetap 100%.")
    st.subheader("Ringkasan 10 skenario")
    summary_view = sensitivity_summary.copy()
    summary_view["Bobot baru"] = summary_view["Bobot baru"] * 100
    summary_view["Total bobot"] = summary_view["Total bobot"] * 100
    st.dataframe(summary_view, use_container_width=True, hide_index=True, column_config={"Bobot baru": st.column_config.NumberColumn(format="%.2f%%"), "Total bobot": st.column_config.NumberColumn(format="%.2f%%"), "Vektor V terbaik": st.column_config.NumberColumn(format="%.6f"), "Korelasi Spearman": st.column_config.NumberColumn(format="%.4f")})
    st.subheader("Perbandingan peringkat seluruh alternatif")
    st.dataframe(rank_table, use_container_width=True, hide_index=True)
    top_scenario = sensitivity_summary.loc[sensitivity_summary["Alternatif berubah peringkat"].idxmax()]
    st.info(f"Skenario dengan alternatif berubah peringkat terbanyak: {top_scenario['Skenario']} ({top_scenario['Perubahan bobot']}), sebanyak {int(top_scenario['Alternatif berubah peringkat'])} alternatif.")
    chart_data = sensitivity_summary[["Skenario", "Alternatif berubah peringkat"]]
    fig = px.bar(chart_data, x="Skenario", y="Alternatif berubah peringkat", title="Jumlah alternatif yang berubah peringkat dibandingkan bobot awal", text="Alternatif berubah peringkat")
    fig.update_layout(yaxis_title="Jumlah alternatif", xaxis_title="Skenario")
    st.plotly_chart(fig, use_container_width=True)

elif page == "Evaluasi Kesesuaian Keputusan":
    st.title("Evaluasi Kesesuaian Keputusan")
    st.write("Evaluasi ini membandingkan karakteristik alternatif dengan prioritas kriteria yang digunakan sistem. Ini merupakan evaluasi berbasis data spesifikasi dan skor pada dataset, bukan hasil uji pemakaian langsung oleh responden.")
    top3 = ranked.head(3).copy()
    if top3.empty:
        st.warning("Belum ada alternatif yang memenuhi seluruh kriteria.")
    else:
        st.subheader("Tiga alternatif rekomendasi")
        st.dataframe(top3[["Peringkat", "Kode", "Merek", *CRITERIA, "Vektor V"]], use_container_width=True, hide_index=True)
        selected = st.selectbox("Pilih alternatif untuk melihat kesesuaian", top3["Kode"].tolist())
        row = top3[top3["Kode"] == selected].iloc[0]
        st.markdown(f"### {row['Kode']} – {row['Merek']}")
        suitability = pd.DataFrame({
            "Kriteria": CRITERIA,
            "Sifat": [CRITERIA_META[c]["kind"] for c in CRITERIA],
            "Bobot AHP (%)": base_weights*100,
            "Nilai alternatif": [row[c] for c in CRITERIA],
        })
        st.dataframe(suitability, use_container_width=True, hide_index=True, column_config={"Bobot AHP (%)": st.column_config.NumberColumn(format="%.2f%%")})
        st.markdown("**Interpretasi:** rekomendasi dinilai sesuai dengan prioritas model apabila memperoleh kombinasi nilai yang baik pada kriteria berbobot besar, terutama kenyamanan. Harga dan berat merupakan kriteria Cost sehingga nilai yang lebih rendah lebih diutamakan oleh model.")
        st.caption("Untuk mengklaim kesesuaian dengan kebutuhan pengguna secara langsung, diperlukan validasi tambahan melalui calon pengguna/responden atau uji pemakaian.")

elif page == "Laporan & Ekspor":
    st.title("Laporan & Ekspor")
    st.write("Unduh ringkasan hasil perhitungan AHP, WP, analisis sensitivitas, dan evaluasi dalam satu workbook.")
    ahp_w, norm_matrix, weighted_sum, cv, lam, ci, cr = ahp_diagnostics()
    ahp_export = pd.DataFrame({"Kriteria": CRITERIA, "Sifat": [CRITERIA_META[c]["kind"] for c in CRITERIA], "Bobot": base_weights, "Pangkat WP": [(-base_weights[i] if CRITERIA_META[c]["kind"] == "Cost" else base_weights[i]) for i,c in enumerate(CRITERIA)]})
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        data.to_excel(writer, index=False, sheet_name="Data Alternatif")
        ahp_export.to_excel(writer, index=False, sheet_name="Bobot AHP")
        ranked.to_excel(writer, index=False, sheet_name="WP Baseline")
        sensitivity_summary.to_excel(writer, index=False, sheet_name="Ringkasan Sensitivitas")
        rank_table.to_excel(writer, index=False, sheet_name="Perbandingan Ranking")
        top3 = ranked.head(3)
        top3[["Peringkat", "Kode", "Merek", *CRITERIA, "Vektor V"]].to_excel(writer, index=False, sheet_name="Evaluasi Top 3")
    st.download_button("⬇️ Unduh laporan hasil AHP-WP (Excel)", data=out.getvalue(), file_name="Laporan_SPK_AHP_WP_Sensitivitas.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption(f"Workbook ekspor mencakup {len(data)} alternatif dan 10 skenario sensitivitas. CR AHP = {cr:.4f}.")
