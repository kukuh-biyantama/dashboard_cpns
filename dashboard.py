from __future__ import annotations

from html import escape
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st


DEFAULT_WORKBOOK = (
    Path(__file__).resolve().parent
    / "data"
    / "formasi_20261202_165717_116674.xlsx"
)
REQUIRED_FORMATION_COLUMNS = {
    "id",
    "nama_event",
    "instansi",
    "jenis_pengadaan",
    "jenis_formasi",
    "nama_jabatan",
    "group_pendidikan",
    "lokasi_formasi",
    "jumlah",
    "penghasilan_min",
    "penghasilan_max",
}


@st.cache_data(show_spinner=False)
def load_workbook_data(
    workbook_path: str, modified_time_ns: int
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, str | None]:
    del modified_time_ns
    workbook = Path(workbook_path)
    if not workbook.is_file():
        raise FileNotFoundError(f"File Excel tidak ditemukan: {workbook}")

    formations = pd.read_excel(workbook, sheet_name="Formasi", engine="openpyxl")
    missing_columns = REQUIRED_FORMATION_COLUMNS.difference(formations.columns)
    if missing_columns:
        raise ValueError(
            "Kolom wajib tidak ditemukan pada sheet Formasi: "
            + ", ".join(sorted(missing_columns))
        )

    education = pd.read_excel(
        workbook, sheet_name="Pendidikan", engine="openpyxl"
    )
    requirements = pd.read_excel(
        workbook, sheet_name="Persyaratan", engine="openpyxl"
    )
    summary = pd.read_excel(
        workbook, sheet_name="Ringkasan", header=None, nrows=2, engine="openpyxl"
    )

    for column in ("jumlah", "penghasilan_min", "penghasilan_max"):
        formations[column] = pd.to_numeric(formations[column], errors="coerce")
    formations["jumlah"] = formations["jumlah"].fillna(0)
    education["formasi_id"] = education["formasi_id"].astype(str)
    formations["id"] = formations["id"].astype(str)
    education_by_formation = (
        education.dropna(subset=["nama_pendidikan"])
        .groupby("formasi_id")["nama_pendidikan"]
        .agg(lambda values: " | ".join(dict.fromkeys(values.astype(str))))
        .rename("pendidikan_detail")
    )
    formations = formations.join(
        education_by_formation, on="id"
    )
    captured_at = (
        str(summary.iloc[1, 1])
        if summary.shape[0] > 1 and summary.shape[1] > 1 and pd.notna(summary.iloc[1, 1])
        else None
    )
    return formations, education, requirements, captured_at


def format_rupiah(value: object) -> str:
    if pd.isna(value):
        return "Tidak tersedia"
    return f"Rp {float(value):,.0f}".replace(",", ".")


def format_capture_time(value: str | None) -> str:
    if not value:
        return "Tidak tersedia di workbook"
    try:
        timestamp = datetime.fromisoformat(value.replace("Z", "+00:00"))
        if timestamp.tzinfo is None:
            timestamp = timestamp.replace(tzinfo=ZoneInfo("UTC"))
        local_time = timestamp.astimezone(ZoneInfo("Asia/Jakarta"))
        months = (
            "Januari",
            "Februari",
            "Maret",
            "April",
            "Mei",
            "Juni",
            "Juli",
            "Agustus",
            "September",
            "Oktober",
            "November",
            "Desember",
        )
        return (
            f"{local_time.day} {months[local_time.month - 1]} "
            f"{local_time.year}, {local_time:%H:%M} WIB"
        )
    except ValueError:
        return value


def main() -> None:
    st.set_page_config(
        page_title="Analisis Formasi CPNS",
        page_icon="📊",
        layout="wide",
    )
    st.markdown(
        """
        <style>
        [data-testid="stAppViewContainer"] { background: #f4f7fb; }
        [data-testid="stHeader"] { background: transparent; }
        .block-container { max-width: 1560px; padding-top: 2rem; padding-bottom: 3rem; }
        [data-testid="stSidebar"] { background: #ffffff; border-right: 1px solid #e5eaf1; }
        [data-testid="stSidebar"] > div:first-child { padding-top: 1.5rem; }
        [data-testid="stMetric"] {
            background: #ffffff; border: 1px solid #e3e9f2; border-radius: 14px;
            padding: 1rem 1.15rem; box-shadow: 0 3px 12px rgba(20, 40, 75, 0.04);
        }
        [data-testid="stMetricLabel"] { color: #64748b; font-size: 0.86rem; }
        [data-testid="stMetricValue"] { color: #132743; font-weight: 700; }
        .hero {
            padding: 1.65rem 1.9rem; margin-bottom: 1.1rem; color: #ffffff;
            background: linear-gradient(115deg, #10243e 0%, #174a78 100%);
            border-radius: 18px; box-shadow: 0 8px 24px rgba(16, 36, 62, 0.14);
        }
        .hero-kicker {
            color: #a9d6ff; font-size: 0.74rem; font-weight: 700;
            letter-spacing: 0.12em; text-transform: uppercase; margin-bottom: 0.45rem;
        }
        .hero-title { font-size: 2rem; font-weight: 750; line-height: 1.2; }
        .hero-copy { color: #e2edf8; margin-top: 0.5rem; font-size: 0.96rem; }
        .source-meta {
            color: #52637a; font-size: 0.82rem; padding: 0.65rem 0.1rem 1rem;
        }
        .stTabs [data-baseweb="tab-list"] { gap: 0.45rem; border-bottom: 1px solid #e2e8f0; }
        .stTabs [data-baseweb="tab"] {
            height: 3rem; color: #5b6b80; font-weight: 600;
            border-radius: 8px 8px 0 0;
        }
        .stTabs [aria-selected="true"] { color: #155e9a; }
        div[data-testid="stDataFrame"] {
            border: 1px solid #e3e9f2; border-radius: 12px; overflow: hidden;
        }
        div[data-testid="stAlert"] { border-radius: 12px; }
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.markdown(
        """
        <header class="hero">
            <div class="hero-kicker">Analisis data SSCASN</div>
            <div class="hero-title">Dashboard Formasi CPNS</div>
            <div class="hero-copy">
                Bandingkan kebutuhan instansi, kuota, penghasilan, lokasi, dan
                kualifikasi sebelum menentukan pilihan.
            </div>
        </header>
        """,
        unsafe_allow_html=True,
    )

    with st.sidebar:
        st.markdown("### Sumber data")
        workbook_path = st.text_input(
            "Path workbook Excel",
            value=str(DEFAULT_WORKBOOK),
            help="Pilih workbook hasil pipeline. Data dibaca dari sheet Formasi, "
            "Pendidikan, Persyaratan, dan Ringkasan.",
        )

    selected_path = Path(workbook_path).expanduser()
    try:
        modified_time_ns = selected_path.stat().st_mtime_ns
        formations, _, requirements, captured_at = load_workbook_data(
            str(selected_path), modified_time_ns
        )
    except (OSError, ValueError, KeyError) as error:
        st.error(f"Tidak dapat membaca workbook: {error}")
        st.stop()

    st.markdown(
        f'<div class="source-meta">DATA DIPERBARUI &nbsp; '
        f'<strong>{escape(format_capture_time(captured_at))}</strong> &nbsp; · &nbsp; '
        f'Sumber: <strong>{escape(selected_path.name)}</strong></div>',
        unsafe_allow_html=True,
    )

    formations = formations.copy()
    for column in (
        "nama_event",
        "instansi",
        "jenis_pengadaan",
        "jenis_formasi",
        "nama_jabatan",
        "group_pendidikan",
        "pendidikan_detail",
        "lokasi_formasi",
    ):
        formations[column] = formations[column].fillna("").astype(str)

    with st.sidebar:
        st.markdown("### Filter formasi")
        st.caption("Filter dapat digabung untuk mempersempit pilihan.")
        events = sorted(value for value in formations["nama_event"].unique() if value)
        event = st.selectbox("Periode seleksi", ["Semua"] + events)
        procurement_types = sorted(
            value for value in formations["jenis_pengadaan"].unique() if value
        )
        selected_types = st.multiselect(
            "Jenis pengadaan",
            procurement_types,
            default=procurement_types,
        )
        agencies = sorted(value for value in formations["instansi"].unique() if value)
        agency = st.selectbox("Instansi", ["Semua"] + agencies)
        formation_types = sorted(
            value for value in formations["jenis_formasi"].unique() if value
        )
        selected_formation_types = st.multiselect(
            "Jenis formasi",
            formation_types,
            default=formation_types,
        )
        location_query = st.text_input(
            "Cari daerah/lokasi", placeholder="Contoh: Bandung atau Papua"
        )
        education_query = st.text_input(
            "Cari kualifikasi pendidikan", placeholder="Contoh: S-1 Akuntansi"
        )
        job_query = st.text_input(
            "Cari jabatan atau kata kunci", placeholder="Contoh: Analis"
        )
        salary_floor = st.number_input(
            "Penghasilan maksimum minimal (Rp)",
            min_value=0,
            value=0,
            step=500_000,
        )
        quota_floor = st.number_input(
            "Kuota minimal per baris formasi",
            min_value=0,
            value=0,
            step=1,
        )

    filtered = formations
    if event != "Semua":
        filtered = filtered[filtered["nama_event"] == event]
    if selected_types:
        filtered = filtered[filtered["jenis_pengadaan"].isin(selected_types)]
    if agency != "Semua":
        filtered = filtered[filtered["instansi"] == agency]
    if selected_formation_types:
        filtered = filtered[
            filtered["jenis_formasi"].isin(selected_formation_types)
        ]
    if location_query.strip():
        filtered = filtered[
            filtered["lokasi_formasi"].str.contains(
                location_query.strip(), case=False, na=False, regex=False
            )
        ]
    if education_query.strip():
        filtered = filtered[
            filtered["group_pendidikan"].str.contains(
                education_query.strip(), case=False, na=False, regex=False
            )
            | filtered["pendidikan_detail"].str.contains(
                education_query.strip(), case=False, na=False, regex=False
            )
        ]
    if job_query.strip():
        searchable = (
            filtered["nama_jabatan"]
            + " "
            + filtered["instansi"]
            + " "
            + filtered["lokasi_formasi"]
        )
        filtered = filtered[
            searchable.str.contains(
                job_query.strip(), case=False, na=False, regex=False
            )
        ]
    if salary_floor:
        filtered = filtered[filtered["penghasilan_max"] >= salary_floor]
    if quota_floor:
        filtered = filtered[filtered["jumlah"] >= quota_floor]

    if filtered.empty:
        st.info("Tidak ada formasi yang cocok dengan filter saat ini.")
        st.stop()

    total_quota = int(filtered["jumlah"].sum())
    highest_salary = filtered["penghasilan_max"].max()
    agency_count = filtered["instansi"].nunique()
    first, second, third, fourth = st.columns(4)
    first.metric("Baris formasi", f"{len(filtered):,}".replace(",", "."))
    second.metric("Total kuota", f"{total_quota:,}".replace(",", "."))
    third.metric("Instansi", f"{agency_count:,}".replace(",", "."))
    fourth.metric("Penghasilan maksimum tertinggi", format_rupiah(highest_salary))

    st.info(
        "**Catatan analisis:** Kuota dan penghasilan adalah indikator untuk membandingkan pilihan, "
        "bukan probabilitas kelulusan. Workbook tidak memuat jumlah pelamar, "
        "nilai ambang, atau persaingan aktual. Verifikasi detail dan status "
        "formasi pada portal resmi SSCASN sebelum memilih."
    )

    overview_tab, opportunity_tab, location_tab, details_tab = st.tabs(
        ["Ringkasan", "Gaji & kuota", "Daerah dibutuhkan", "Detail formasi"]
    )

    with overview_tab:
        st.subheader("Ringkasan kebutuhan per instansi")
        agency_summary = (
            filtered.groupby("instansi", as_index=False)
            .agg(
                jumlah_formasi=("id", "count"),
                total_kuota=("jumlah", "sum"),
                penghasilan_maks=("penghasilan_max", "max"),
            )
            .sort_values(["total_kuota", "jumlah_formasi"], ascending=False)
            .head(15)
        )
        agency_summary["penghasilan_maks"] = agency_summary[
            "penghasilan_maks"
        ].map(format_rupiah)
        table_column, chart_column = st.columns([1.2, 1])
        with table_column:
            st.dataframe(
                agency_summary.rename(
                    columns={
                        "instansi": "Instansi",
                        "jumlah_formasi": "Baris formasi",
                        "total_kuota": "Total kuota",
                        "penghasilan_maks": "Penghasilan maks.",
                    }
                ),
                hide_index=True,
                width="stretch",
            )
        with chart_column:
            st.bar_chart(
                agency_summary.set_index("instansi")["total_kuota"],
                width="stretch",
            )

    with opportunity_tab:
        salary_rank = (
            filtered.dropna(subset=["penghasilan_max"])
            .sort_values(
                ["penghasilan_max", "jumlah"], ascending=[False, False]
            )
            .head(20)
        )
        quota_rank = filtered.sort_values(
            ["jumlah", "penghasilan_max"], ascending=[False, False]
        ).head(20)
        left, right = st.columns(2)
        with left:
            st.subheader("Penghasilan maksimum tertinggi")
            salary_view = salary_rank[
                [
                    "instansi",
                    "nama_jabatan",
                    "lokasi_formasi",
                    "jumlah",
                    "penghasilan_min",
                    "penghasilan_max",
                ]
            ].copy()
            salary_view["penghasilan_min"] = salary_view[
                "penghasilan_min"
            ].map(format_rupiah)
            salary_view["penghasilan_max"] = salary_view[
                "penghasilan_max"
            ].map(format_rupiah)
            st.dataframe(
                salary_view.rename(
                    columns={
                        "instansi": "Instansi",
                        "nama_jabatan": "Jabatan",
                        "lokasi_formasi": "Lokasi",
                        "jumlah": "Kuota",
                        "penghasilan_min": "Penghasilan min.",
                        "penghasilan_max": "Penghasilan maks.",
                    }
                ),
                hide_index=True,
                width="stretch",
            )
        with right:
            st.subheader("Kuota per baris formasi terbanyak")
            quota_view = quota_rank[
                [
                    "instansi",
                    "nama_jabatan",
                    "lokasi_formasi",
                    "jumlah",
                    "penghasilan_max",
                ]
            ].copy()
            quota_view["penghasilan_max"] = quota_view[
                "penghasilan_max"
            ].map(format_rupiah)
            st.dataframe(
                quota_view.rename(
                    columns={
                        "instansi": "Instansi",
                        "nama_jabatan": "Jabatan",
                        "lokasi_formasi": "Lokasi",
                        "jumlah": "Kuota",
                        "penghasilan_max": "Penghasilan maks.",
                    }
                ),
                hide_index=True,
                width="stretch",
            )

    with location_tab:
        st.subheader("Lokasi dengan kebutuhan kuota terbanyak")
        location_summary = (
            filtered.groupby("lokasi_formasi", as_index=False)
            .agg(
                jumlah_formasi=("id", "count"),
                total_kuota=("jumlah", "sum"),
                jumlah_instansi=("instansi", "nunique"),
                penghasilan_maks=("penghasilan_max", "max"),
            )
            .sort_values(["total_kuota", "jumlah_formasi"], ascending=False)
            .head(30)
        )
        location_summary["penghasilan_maks"] = location_summary[
            "penghasilan_maks"
        ].map(format_rupiah)
        st.dataframe(
            location_summary.rename(
                columns={
                    "lokasi_formasi": "Lokasi sesuai data SSCASN",
                    "jumlah_formasi": "Baris formasi",
                    "total_kuota": "Total kuota",
                    "jumlah_instansi": "Jumlah instansi",
                    "penghasilan_maks": "Penghasilan maks.",
                }
            ),
            hide_index=True,
            width="stretch",
        )
        st.caption(
            "Lokasi ditampilkan sesuai teks pada workbook; struktur wilayah "
            "tidak ditebak atau diubah."
        )

    with details_tab:
        st.subheader("Daftar formasi")
        detail_columns = [
            "instansi",
            "nama_jabatan",
            "jenis_formasi",
            "lokasi_formasi",
            "jumlah",
            "penghasilan_max",
        ]
        detail_view = filtered[detail_columns].copy()
        detail_view["penghasilan_max"] = detail_view["penghasilan_max"].map(
            format_rupiah
        )
        st.caption(
            "Pilih satu baris untuk melihat kualifikasi pendidikan dan "
            "persyaratan dokumen."
        )
        selection = st.dataframe(
            detail_view.rename(
                columns={
                    "instansi": "Instansi",
                    "nama_jabatan": "Jabatan",
                    "jenis_formasi": "Jenis formasi",
                    "lokasi_formasi": "Lokasi",
                    "jumlah": "Kuota",
                    "penghasilan_max": "Penghasilan maks.",
                }
            ),
            hide_index=True,
            width="stretch",
            height=500,
            on_select="rerun",
            selection_mode="single-row",
            key="formation_table",
        )
        selected_rows = selection.selection.rows
        if selected_rows:
            selected = filtered.iloc[selected_rows[0]]
            st.markdown(
                f"#### {selected['nama_jabatan']} — {selected['instansi']}"
            )
            detail_left, detail_right = st.columns(2)
            with detail_left:
                st.markdown("**Lokasi formasi**")
                st.write(selected["lokasi_formasi"] or "Tidak tersedia")
                st.markdown("**Kelompok pendidikan**")
                st.write(selected["group_pendidikan"] or "Tidak tersedia")
                st.markdown("**Jurusan pendidikan**")
                st.write(selected["pendidikan_detail"] or "Tidak tersedia")
            with detail_right:
                st.markdown("**Kebutuhan & penghasilan**")
                st.write(f"Kuota: {int(selected['jumlah']):,}".replace(",", "."))
                st.write(
                    f"Rentang penghasilan: {format_rupiah(selected['penghasilan_min'])} "
                    f"— {format_rupiah(selected['penghasilan_max'])}"
                )
            record_requirements = requirements[
                requirements["formasi_id"].astype(str) == str(selected["id"])
            ]
            if record_requirements.empty:
                st.write("Tidak ada persyaratan rinci pada workbook untuk formasi ini.")
            else:
                requirement_view = record_requirements[
                    ["nama", "mandatory"]
                ].copy()
                requirement_view["Sifat"] = requirement_view["mandatory"].map(
                    lambda value: "Wajib" if value == 1 else "Sesuai data"
                )
                st.markdown("**Persyaratan pada workbook**")
                st.dataframe(
                    requirement_view[["Sifat", "nama"]].rename(
                        columns={"nama": "Persyaratan"}
                    ),
                    hide_index=True,
                    width="stretch",
                )


if __name__ == "__main__":
    main()
