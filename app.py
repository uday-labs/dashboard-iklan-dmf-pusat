"""Dashboard Iklan DMF Pusat.

Sumber data: Google Sheet DMF Pusat. Aplikasi hanya menampilkan ringkasan
operasional; data identitas donatur tidak ditampilkan di dashboard.
"""

from __future__ import annotations

import base64
import json
import re
from datetime import date, timedelta
from io import BytesIO
from pathlib import Path

import gspread
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials
from PIL import Image
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


def config_value(key, default):
    try:
        return str(st.secrets.get(key, default))
    except Exception:
        return default


DMF_NAME = config_value("DMF_NAME", "DMF Pusat")
DMF_CODE = re.sub(r"[^A-Za-z0-9]", "", DMF_NAME).upper()
BOT_WHATSAPP = config_value("BOT_WHATSAPP", "6288230575675")

BRAND_ICON_PATH = Path(__file__).with_name("foundationos-favicon.png")
BRAND_ICON = Image.open(BRAND_ICON_PATH)
BRAND_ICON_DATA = base64.b64encode(BRAND_ICON_PATH.read_bytes()).decode("ascii")

st.set_page_config(
    page_title=f"Dashboard Iklan {DMF_NAME}",
    page_icon=BRAND_ICON,
    layout="wide",
    initial_sidebar_state="collapsed",
)


ACTIVE_NAME_ALIASES = {}


def clean_name(value: object) -> str:
    name = re.sub(r"\s+", " ", str(value or "")).strip()
    return ACTIVE_NAME_ALIASES.get(name.casefold(), name)


def clean_source(value: object) -> str:
    source = re.sub(r"\s+", " ", str(value or "")).strip().casefold()
    if source in {"perdana", "iklan", "meta ads", "iklan meta ads"}:
        return "Iklan Meta Ads"
    if source in {"gulungan", "broadcast", "gulungan/broadcast", "broadcast/gulungan"}:
        return "Broadcast"
    return str(value or "").strip()


def pick_column(df: pd.DataFrame, *names: str) -> str | None:
    lookup = {str(column).strip().lower(): column for column in df.columns}
    for name in names:
        column = lookup.get(name.strip().lower())
        if column is not None:
            return column
    return None


def number(value: object) -> float:
    """Read numeric cells consistently across Indonesian/US spreadsheet formats."""
    if value is None or value == "":
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).replace("Rp", "").replace(" ", "").strip()
    text = re.sub(r"[^0-9,.-]", "", text)
    if not text:
        return 0.0
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        left, right = text.rsplit(",", 1)
        text = left.replace(",", "") + ("." + right if len(right) != 3 else right)
    elif "." in text:
        parts = text.split(".")
        # Google Sheets mengikuti locale Indonesia dan dapat mengirim
        # 398.778 sebagai teks. Titik dengan kelompok tiga digit adalah
        # pemisah ribuan, bukan angka desimal.
        if len(parts) > 2 or all(len(part) == 3 for part in parts[1:]):
            text = "".join(parts)
    return float(text)


def as_date(values: pd.Series) -> pd.Series:
    return pd.to_datetime(
        values,
        errors="coerce",
        dayfirst=True,
        format="mixed",
    ).dt.date


def rupiah(value: float) -> str:
    return f"Rp {value:,.0f}".replace(",", ".")


def ratio(value: float) -> str:
    return "—" if value == 0 else f"{value:.2f}x"


def percent(value: float) -> str:
    return "—" if value == 0 else f"{value * 100:.1f}%".replace(".", ",")


def id_integer(value: float) -> str:
    if pd.isna(value):
        return "—"
    return f"{value:,.0f}".replace(",", ".")


def id_decimal(value: float) -> str:
    if pd.isna(value):
        return "—"
    return f"{value:.1f}".replace(".", ",")


def id_percent(value: float) -> str:
    if pd.isna(value):
        return "—"
    return f"{value:.1f}%".replace(".", ",")


def google_client() -> gspread.Client:
    if "GCP_SERVICE_ACCOUNT_JSON" in st.secrets:
        info = json.loads(st.secrets["GCP_SERVICE_ACCOUNT_JSON"])
    else:
        info = dict(st.secrets["gcp_service_account"])
    credentials = Credentials.from_service_account_info(
        info,
        scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"],
    )
    return gspread.authorize(credentials)


def records(sheet: gspread.Spreadsheet, tab_name: str) -> pd.DataFrame:
    worksheet = sheet.worksheet(tab_name)
    values = worksheet.get_all_values()
    if not values:
        return pd.DataFrame()

    # Beberapa tab memakai judul/petunjuk pada baris 1–3 dan header pada baris 4.
    # Cari baris header secara otomatis agar tampilan sheet boleh tetap rapi.
    header_index = 0
    for index, row in enumerate(values):
        cells = [str(cell).strip().lower() for cell in row if str(cell).strip()]
        if "nama cs" in cells and ("tanggal" in cells or len(cells) >= 2):
            header_index = index
            break

    raw_header = values[header_index]
    width = max(len(raw_header), max((len(row) for row in values[header_index + 1 :]), default=0))
    seen: dict[str, int] = {}
    header: list[str] = []
    for index in range(width):
        name = str(raw_header[index]).strip() if index < len(raw_header) else ""
        name = name or f"Kolom {index + 1}"
        seen[name] = seen.get(name, 0) + 1
        header.append(name if seen[name] == 1 else f"{name} {seen[name]}")

    rows = [row + [""] * (width - len(row)) for row in values[header_index + 1 :] if any(str(cell).strip() for cell in row)]
    return pd.DataFrame(rows, columns=header)


def optional_records(sheet, tab_name):
    try:
        return records(sheet, tab_name)
    except gspread.WorksheetNotFound:
        return pd.DataFrame()


@st.cache_data(ttl=60, show_spinner=False)
def load_data(spreadsheet_id: str) -> tuple[
    pd.DataFrame,
    pd.DataFrame,
    pd.DataFrame,
    pd.DataFrame,
    pd.DataFrame,
    pd.DataFrame,
]:
    client = google_client()
    sheet = client.open_by_key(spreadsheet_id)
    return (
        records(sheet, "Meta Ads Harian"),
        records(sheet, "CS Harian"),
        records(sheet, "Donasi"),
        records(sheet, "Master CS"),
        optional_records(sheet, "Impor WA"),
        optional_records(sheet, "Impor Resi"),
    )


def prepare_donation_frame(frame: pd.DataFrame) -> pd.DataFrame:
    """Normalise Donasi / Impor Resi into the fields used by the dashboard."""
    result = frame.copy()

    donation_date = pick_column(result, "Tanggal", "Tanggal Sistem")
    donation_name = pick_column(result, "Nama CS", "CS")
    donation_nominal = pick_column(result, "Nominal", "Nominal Donasi", "Jumlah Donasi")
    donation_source = pick_column(result, "Sumber", "Sumber Donasi")
    donation_type = pick_column(result, "Jenis", "P/G", "Tipe")
    donor_name = pick_column(result, "Nama Donatur", "Donatur")
    donor_phone = pick_column(
        result,
        "No. WA Donatur",
        "No WA Donatur",
        "No Whatsapp Donatur",
        "Nomor WA Donatur",
    )
    program = pick_column(result, "Program", "Program Donasi")
    message_id = pick_column(result, "Message ID", "ID Pesan")

    result["_date"] = as_date(result[donation_date]) if donation_date else pd.NaT
    result["_name"] = result[donation_name].map(clean_name) if donation_name else ""
    result["_nominal"] = result[donation_nominal].map(number) if donation_nominal else 0

    raw_source = (
        result[donation_source].astype(str).str.strip()
        if donation_source
        else pd.Series("", index=result.index)
    )
    raw_type = (
        result[donation_type].astype(str).str.strip()
        if donation_type
        else pd.Series("", index=result.index)
    )
    result["_source"] = raw_source.where(raw_source != "", raw_type).map(clean_source)

    result["_donor"] = (
        result[donor_name].astype(str).str.strip() if donor_name else ""
    )
    result["_donor_phone"] = (
        result[donor_phone].astype(str).str.replace(r"\D", "", regex=True)
        if donor_phone
        else ""
    )
    result["_program"] = (
        result[program].astype(str).str.strip() if program else ""
    )
    result["_message_id"] = (
        result[message_id].astype(str).str.strip() if message_id else ""
    )

    result = result[
        result["_date"].notna()
        & result["_name"].astype(str).str.strip().ne("")
        & (result["_nominal"] > 0)
    ].copy()

    return result


def donation_dedupe_key(frame: pd.DataFrame) -> pd.Series:
    """Build a stable transaction key across bot data and manual imported receipts."""
    donor_phone = frame["_donor_phone"].fillna("").astype(str)
    donor_name = frame["_donor"].fillna("").astype(str).str.casefold()
    identity = donor_phone.where(donor_phone.ne(""), donor_name)

    return (
        frame["_date"].astype(str)
        + "|"
        + frame["_name"].astype(str).str.casefold()
        + "|"
        + identity
        + "|"
        + frame["_program"].fillna("").astype(str).str.casefold()
        + "|"
        + frame["_source"].fillna("").astype(str).str.casefold()
        + "|"
        + frame["_nominal"].round(0).astype("Int64").astype(str)
    )


def prepare_sources():
    meta, cs_daily, donations, master, import_wa, import_resi = load_data(
        st.secrets["SPREADSHEET_ID"]
    )

    for frame in (meta, cs_daily, donations, master, import_wa, import_resi):
        frame.columns = [str(column).strip() for column in frame.columns]

    # ---------------------------
    # Meta Ads Harian
    # ---------------------------
    meta_date = pick_column(meta, "Tanggal")
    meta_name = pick_column(meta, "Nama CS")
    meta_spend = pick_column(meta, "Belanja")
    meta_chat = pick_column(meta, "Percakapan Dimulai", "Percakapan dimulai")
    meta_adset = pick_column(meta, "Nama Adset", "Nama Ad Set", "Nama set iklan", "Ad set name")
    meta_frequency = pick_column(meta, "Frekuensi", "Frequency")
    meta_impressions = pick_column(meta, "Tayangan", "Impressions")
    meta_reach = pick_column(meta, "Jangkauan", "Reach")

    meta["_date"] = as_date(meta[meta_date]) if meta_date else pd.NaT
    meta["_name"] = meta[meta_name].map(clean_name) if meta_name else ""
    meta["_spend"] = meta[meta_spend].map(number) if meta_spend else 0
    meta["_meta_chat"] = meta[meta_chat].map(number) if meta_chat else 0
    meta["_adset"] = meta[meta_adset].astype(str).str.strip() if meta_adset else ""
    meta["_frequency"] = meta[meta_frequency].map(number) if meta_frequency else 0
    meta["_impressions"] = meta[meta_impressions].map(number) if meta_impressions else 0
    meta["_reach"] = meta[meta_reach].map(number) if meta_reach else 0

    # ---------------------------
    # CS Harian + Impor WA
    # Impor WA menjadi override per Tanggal + Nama CS.
    # ---------------------------
    cs_date = pick_column(cs_daily, "Tanggal", "Tanggal Sistem")
    cs_name = pick_column(cs_daily, "Nama CS")
    cs_chat = pick_column(cs_daily, "Chat Iklan")
    cs_response = pick_column(cs_daily, "Respons")
    cs_silent = pick_column(cs_daily, "Diam")
    cs_spam = pick_column(cs_daily, "Spam/blokir", "Spam/Blokir")
    cs_promise = pick_column(cs_daily, "Janji")
    cs_paid = pick_column(cs_daily, "Paid laporan CS")

    cs_daily["_date"] = as_date(cs_daily[cs_date]) if cs_date else pd.NaT
    cs_daily["_name"] = cs_daily[cs_name].map(clean_name) if cs_name else ""

    for output, column in {
        "_wa_chat": cs_chat,
        "_response": cs_response,
        "_silent": cs_silent,
        "_spam": cs_spam,
        "_promise": cs_promise,
        "_paid_report": cs_paid,
    }.items():
        cs_daily[output] = cs_daily[column].map(number) if column else 0

    cs_daily = cs_daily[
        cs_daily["_date"].notna()
        & cs_daily["_name"].ne("")
    ].drop_duplicates(
        subset=["_date", "_name"],
        keep="last"
    )

    imp_date = pick_column(import_wa, "Tanggal")
    imp_name = pick_column(import_wa, "Nama CS")
    imp_chat = pick_column(import_wa, "Chat Iklan")
    imp_response = pick_column(import_wa, "Respons")
    imp_silent = pick_column(import_wa, "Diam")
    imp_spam = pick_column(import_wa, "Spam/blokir", "Spam/Blokir")
    imp_promise = pick_column(import_wa, "Janji")
    imp_paid = pick_column(import_wa, "Paid laporan CS")

    import_wa["_date"] = as_date(import_wa[imp_date]) if imp_date else pd.NaT
    import_wa["_name"] = import_wa[imp_name].map(clean_name) if imp_name else ""

    for output, column in {
        "_wa_chat": imp_chat,
        "_response": imp_response,
        "_silent": imp_silent,
        "_spam": imp_spam,
        "_promise": imp_promise,
        "_paid_report": imp_paid,
    }.items():
        import_wa[output] = import_wa[column].map(number) if column else 0

    if not import_wa.empty:
        import_wa = import_wa[
            import_wa["_date"].notna()
            & import_wa["_name"].astype(str).str.strip().ne("")
        ].copy()

        imp_keys = set(
            zip(
                import_wa["_date"].astype(str),
                import_wa["_name"].astype(str).str.casefold(),
            )
        )

        cs_keep_mask = [
            (str(d), str(n).casefold()) not in imp_keys
            for d, n in zip(cs_daily["_date"], cs_daily["_name"])
        ]

        cs_daily = pd.concat(
            [
                cs_daily.loc[cs_keep_mask],
                import_wa[
                    [
                        "_date",
                        "_name",
                        "_wa_chat",
                        "_response",
                        "_silent",
                        "_spam",
                        "_promise",
                        "_paid_report",
                    ]
                ].copy(),
            ],
            ignore_index=True,
            sort=False,
        )

    # ---------------------------
    # Donasi API + Impor Resi
    # Donasi API menjadi sumber utama.
    # Impor Resi hanya menambah transaksi historis yang belum ada.
    # ---------------------------
    # Donasi adalah satu-satunya source of truth untuk transaksi.
    # Histori Impor Resi sudah dimigrasikan ke tab Donasi,
    # jadi jangan digabung lagi agar tidak double-count.
    donations = prepare_donation_frame(donations)

    if not donations.empty:
        has_id = donations["_message_id"].ne("")
        duplicate = donations["_message_id"].duplicated(keep="first")
        donations = donations.loc[~(has_id & duplicate)].copy()

    # ---------------------------
    # Master CS
    # ---------------------------
    master_name = pick_column(master, "Nama CS")
    master_active = pick_column(master, "Status CS", "Beriklan", "Aktif")

    if master_name:
        master["_name"] = master[master_name].map(clean_name)

        # Jika ada kolom Beriklan/Aktif, hanya ambil CS yang ditandai Ya.
        if master_active:
            active_mask = (
                master[master_active]
                .astype(str)
                .str.strip()
                .str.casefold()
                .isin({"ya", "yes", "y", "aktif"})
            )
            master = master[active_mask].copy()

        # Buang baris header/petunjuk yang bukan nama CS.
        invalid_names = {
            "",
            "nama cs",
            "isi semua cs yang memenuhi syarat. tulis ya pada kolom beriklan untuk cs yang aktif.",
        }

        master = master[
            ~master["_name"].astype(str).str.strip().str.casefold().isin(invalid_names)
        ].copy()

        master = pd.DataFrame({
            "_name": master["_name"].drop_duplicates()
        })
    else:
        master = pd.DataFrame({"_name": []})

    return meta, cs_daily, donations, master

def filtered(frame: pd.DataFrame, start: date, end: date) -> pd.DataFrame:
    if frame.empty:
        return frame.copy()
    return frame[(frame["_date"] >= start) & (frame["_date"] <= end)].copy()


def render_card_grid(cards: list[tuple[str, str, str]]) -> None:
    content = "".join(
        f"<div class='metric {color}'><span>{label}</span><strong>{value}</strong></div>"
        for label, value, color in cards
    )
    st.markdown(f"<div class='metric-grid'>{content}</div>", unsafe_allow_html=True)


def make_report(meta: pd.DataFrame, cs: pd.DataFrame, donations: pd.DataFrame, master: pd.DataFrame) -> pd.DataFrame:
    names = pd.concat([master["_name"], meta["_name"], cs["_name"], donations["_name"]])
    names = [name for name in names.dropna().drop_duplicates() if name]
    rows = []
    for name in names:
        m = meta[meta["_name"] == name]
        c = cs[cs["_name"] == name]
        d = donations[donations["_name"] == name]
        spend = m["_spend"].sum()
        meta_chat = m["_meta_chat"].sum()
        adsets = [value for value in m["_adset"].drop_duplicates() if value]
        impressions = m["_impressions"].sum()
        reach = m["_reach"].sum()
        recorded_frequency = m.loc[m["_frequency"] > 0, "_frequency"]
        frequency = impressions / reach if reach else (recorded_frequency.mean() if not recorded_frequency.empty else 0)
        wa_chat = c["_wa_chat"].sum()
        ads = d.loc[d["_source"] == "Iklan Meta Ads", "_nominal"].sum()
        broadcast = d.loc[d["_source"] == "Broadcast", "_nominal"].sum()
        paid = len(d[d["_source"] == "Iklan Meta Ads"])
        broadcast_paid = len(d[d["_source"] == "Broadcast"])
        rows.append({
            "Nama CS": name,
            "Ada Laporan": not c.empty,
            "Nama Adset": ", ".join(adsets) if adsets else "—",
            "Belanja Meta": spend,
            "Chat Meta": meta_chat,
            "Frekuensi": frequency,
            "Chat Real WA": wa_chat,
            "Tidak masuk WA": max(meta_chat - wa_chat, 0),
            "Respons": c["_response"].sum(),
            "Diam": c["_silent"].sum(),
            "Spam/blokir": c["_spam"].sum(),
            "Janji": c["_promise"].sum(),
            "Paid": paid,
            "Resi Perdana": paid,
            "Resi Gulungan": broadcast_paid,
            "All Resi": paid + broadcast_paid,
            "Donasi Meta": ads,
            "Donasi Broadcast": broadcast,
            "Total Donasi": ads + broadcast,
            "ROAS": ads / spend if spend else 0,
            "Closing WA": paid / wa_chat if wa_chat else 0,
        })
    return pd.DataFrame(rows).sort_values("Belanja Meta", ascending=False) if rows else pd.DataFrame()


def summary_table(report: pd.DataFrame) -> pd.DataFrame:
    if report.empty:
        return report

    result = pd.DataFrame({
        "Nama": report["Nama CS"],
        "Nomor": report["Chat Real WA"],
        "Biaya Iklan": report["Belanja Meta"],
        "CPR": report.apply(
            lambda row: (
                row["Belanja Meta"] / row["Chat Real WA"]
                if row["Chat Real WA"]
                else float("nan")
            ),
            axis=1,
        ),
        "All Resi": report["All Resi"],
        "Resi Perdana": report["Resi Perdana"],
        "Resi Gulungan": report["Resi Gulungan"],
        "ROAS": report.apply(
            lambda row: (
                row["Donasi Meta"] / row["Belanja Meta"]
                if row["Belanja Meta"]
                else float("nan")
            ),
            axis=1,
        ),
        "Closing Rate (%)": report.apply(
            lambda row: (
                row["Resi Perdana"] / row["Chat Real WA"] * 100
                if row["Chat Real WA"]
                else float("nan")
            ),
            axis=1,
        ),
        "Total Donasi (Rp)": report["Total Donasi"],
        "Donasi Perdana (Rp)": report["Donasi Meta"],
        "Donasi Gulungan (Rp)": report["Donasi Broadcast"],
        "Profit / Loss": report["Total Donasi"] - report["Belanja Meta"],
    })

    result["_status_order"] = result["Profit / Loss"].apply(
        lambda x: 0 if x > 0 else (1 if x < 0 else 2)
    )

    result = result.sort_values(
        by=["_status_order", "Profit / Loss"],
        ascending=[True, False],
    )

    result = result.drop(columns=["_status_order"])

    return result.reset_index(drop=True)

def styled_summary(summary: pd.DataFrame):
    return (
        summary.style
        .format({
            "Nomor": id_integer,
            "Biaya Iklan": id_integer,
            "CPR": id_integer,
            "All Resi": id_integer,
            "Resi Perdana": id_integer,
            "Resi Gulungan": id_integer,
            "ROAS": id_decimal,
            "Closing Rate (%)": id_percent,
            "Total Donasi (Rp)": id_integer,
            "Donasi Perdana (Rp)": id_integer,
            "Donasi Gulungan (Rp)": id_integer,
            "Profit / Loss": id_integer,
        })
        .map(
            lambda value: "font-weight:800;",
            subset=["Total Donasi (Rp)"],
        )
        .map(
            lambda value: (
                "color:#2E8B57;font-weight:700"
                if value >= 0
                else "color:#D64545;font-weight:700"
            ),
            subset=["Profit / Loss"],
        )
    )

def build_excel_report(
    report: pd.DataFrame,
    start: date,
    end: date,
) -> bytes:
    """Build an Excel report for the currently selected dashboard period."""
    output = BytesIO()

    total_spend = report["Belanja Meta"].sum() if not report.empty else 0
    total_chat = report["Chat Real WA"].sum() if not report.empty else 0
    total_resi = report["All Resi"].sum() if not report.empty else 0
    total_perdana = report["Donasi Meta"].sum() if not report.empty else 0
    total_gulungan = report["Donasi Broadcast"].sum() if not report.empty else 0
    total_donasi = total_perdana + total_gulungan
    profit_loss = total_donasi - total_spend
    roas = total_perdana / total_spend if total_spend else 0
    closing_rate = (
        report["Resi Perdana"].sum() / total_chat
        if total_chat
        else 0
    )

    kpi = pd.DataFrame({
        "Keterangan": [
            "Periode Mulai",
            "Periode Selesai",
            "Biaya Iklan",
            "Nomor Masuk",
            "Total Resi",
            "Donasi Perdana",
            "Donasi Gulungan",
            "Total Donasi",
            "Profit / Loss",
            "ROAS Meta",
            "Closing Rate",
        ],
        "Nilai": [
            start.strftime("%d/%m/%Y"),
            end.strftime("%d/%m/%Y"),
            total_spend,
            total_chat,
            total_resi,
            total_perdana,
            total_gulungan,
            total_donasi,
            profit_loss,
            roas,
            closing_rate,
        ],
    })

    evaluasi = summary_table(report).copy()

    sumber = report[
        [
            "Nama CS",
            "Resi Perdana",
            "Resi Gulungan",
            "Donasi Meta",
            "Donasi Broadcast",
            "Total Donasi",
        ]
    ].copy()

    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        kpi.to_excel(writer, sheet_name="Ringkasan KPI", index=False)
        evaluasi.to_excel(writer, sheet_name="Evaluasi CS", index=False)
        sumber.to_excel(writer, sheet_name="Sumber Donasi", index=False)

        workbook = writer.book

        header_format = workbook.add_format({
            "bold": True,
            "bg_color": "#DCEAD9",
            "font_color": "#2E4D3D",
            "border": 1,
        })
        money_format = workbook.add_format({"num_format": 'Rp #,##0'})
        percent_format = workbook.add_format({"num_format": '0.0%'})
        roas_format = workbook.add_format({"num_format": '0.00"x"'})

        for sheet_name, df in {
            "Ringkasan KPI": kpi,
            "Evaluasi CS": evaluasi,
            "Sumber Donasi": sumber,
        }.items():
            worksheet = writer.sheets[sheet_name]
            worksheet.freeze_panes(1, 0)
            worksheet.autofilter(0, 0, len(df), max(len(df.columns) - 1, 0))

            for col_num, column_name in enumerate(df.columns):
                worksheet.write(0, col_num, column_name, header_format)
                max_len = max(
                    len(str(column_name)),
                    max((len(str(v)) for v in df[column_name].head(500)), default=0),
                )
                worksheet.set_column(col_num, col_num, min(max(max_len + 2, 12), 28))

        # KPI formatting
        kpi_ws = writer.sheets["Ringkasan KPI"]
        for row_idx, label in enumerate(kpi["Keterangan"], start=1):
            if label in {
                "Biaya Iklan",
                "Donasi Perdana",
                "Donasi Gulungan",
                "Total Donasi",
                "Profit / Loss",
            }:
                kpi_ws.set_row(row_idx, None)
                kpi_ws.write_number(row_idx, 1, float(kpi.iloc[row_idx - 1, 1]), money_format)
            elif label == "ROAS Meta":
                kpi_ws.write_number(row_idx, 1, float(kpi.iloc[row_idx - 1, 1]), roas_format)
            elif label == "Closing Rate":
                kpi_ws.write_number(row_idx, 1, float(kpi.iloc[row_idx - 1, 1]), percent_format)

        # Evaluation formatting
        eval_ws = writer.sheets["Evaluasi CS"]
        eval_cols = {name: i for i, name in enumerate(evaluasi.columns)}
        for name in ["Biaya Iklan", "CPR", "Donasi Perdana (Rp)", "Donasi Gulungan (Rp)", "Profit / Loss"]:
            if name in eval_cols:
                eval_ws.set_column(eval_cols[name], eval_cols[name], 18, money_format)

        # Source formatting
        source_ws = writer.sheets["Sumber Donasi"]
        source_cols = {name: i for i, name in enumerate(sumber.columns)}
        for name in ["Donasi Meta", "Donasi Broadcast", "Total Donasi"]:
            if name in source_cols:
                source_ws.set_column(source_cols[name], source_cols[name], 18, money_format)

    output.seek(0)
    return output.getvalue()


def _figure_png(fig) -> BytesIO:
    buffer = BytesIO()
    fig.savefig(buffer, format="png", dpi=160, bbox_inches="tight")
    plt.close(fig)
    buffer.seek(0)
    return buffer


def _source_donation_chart(report: pd.DataFrame) -> BytesIO:
    perdana = report["Donasi Meta"].sum() if not report.empty else 0
    gulungan = report["Donasi Broadcast"].sum() if not report.empty else 0
    fig, ax = plt.subplots(figsize=(7, 4.2))
    values = [perdana, gulungan]
    if sum(values) > 0:
        ax.pie(values, labels=["Perdana", "Gulungan"], autopct="%1.1f%%", startangle=90)
        ax.axis("equal")
    else:
        ax.text(0.5, 0.5, "Belum ada donasi", ha="center", va="center")
        ax.axis("off")
    ax.set_title("Komposisi Sumber Donasi")
    return _figure_png(fig)


def _daily_trend_chart(cs: pd.DataFrame, donations: pd.DataFrame) -> BytesIO:
    dates = []
    if not cs.empty:
        dates.extend(cs["_date"].dropna().tolist())
    if not donations.empty:
        dates.extend(donations["_date"].dropna().tolist())
    unique_dates = sorted(set(dates))

    fig, ax = plt.subplots(figsize=(9, 4.5))
    if unique_dates:
        chat_values = []
        receipt_values = []
        for current_date in unique_dates:
            chat_values.append(cs.loc[cs["_date"] == current_date, "_wa_chat"].sum() if not cs.empty else 0)
            receipt_values.append(int(donations.loc[donations["_date"] == current_date, "_nominal"].gt(0).sum()) if not donations.empty else 0)
        labels = [d.strftime("%d/%m") for d in unique_dates]
        ax.plot(labels, chat_values, marker="o", label="Chat WA")
        ax.plot(labels, receipt_values, marker="o", label="Resi")
        ax.legend()
        ax.tick_params(axis="x", rotation=45)
        ax.grid(axis="y", alpha=0.25)
    else:
        ax.text(0.5, 0.5, "Belum ada data harian", ha="center", va="center")
        ax.axis("off")
    ax.set_title("Tren Harian Chat dan Resi")
    ax.set_ylabel("Jumlah")
    return _figure_png(fig)


def _daily_donation_chart(donations: pd.DataFrame) -> BytesIO:
    fig, ax = plt.subplots(figsize=(9, 4.5))
    if not donations.empty and donations["_date"].notna().any():
        daily = donations.dropna(subset=["_date"]).groupby("_date", as_index=False)["_nominal"].sum().sort_values("_date")
        labels = [d.strftime("%d/%m") for d in daily["_date"]]
        ax.bar(labels, daily["_nominal"])
        ax.tick_params(axis="x", rotation=45)
        ax.grid(axis="y", alpha=0.25)
        ax.set_ylabel("Nominal (Rp)")
    else:
        ax.text(0.5, 0.5, "Belum ada data donasi harian", ha="center", va="center")
        ax.axis("off")
    ax.set_title("Tren Donasi Harian")
    return _figure_png(fig)


def _cs_performance_chart(report: pd.DataFrame) -> BytesIO:
    fig, ax = plt.subplots(figsize=(10, 5))
    if not report.empty:
        data = report.copy().sort_values("Total Donasi", ascending=False).head(12)
        x = range(len(data))
        width = 0.38
        ax.bar([i - width / 2 for i in x], data["Belanja Meta"], width=width, label="Biaya Iklan")
        ax.bar([i + width / 2 for i in x], data["Total Donasi"], width=width, label="Total Donasi")
        ax.set_xticks(list(x))
        ax.set_xticklabels(data["Nama CS"], rotation=45, ha="right")
        ax.legend()
        ax.grid(axis="y", alpha=0.25)
        ax.set_ylabel("Rp")
    else:
        ax.text(0.5, 0.5, "Belum ada data CS", ha="center", va="center")
        ax.axis("off")
    ax.set_title("Biaya Iklan vs Total Donasi per CS")
    return _figure_png(fig)


def _profit_chart(report: pd.DataFrame) -> BytesIO:
    fig, ax = plt.subplots(figsize=(10, 5))
    if not report.empty:
        data = report.copy()
        data["Profit / Loss"] = data["Total Donasi"] - data["Belanja Meta"]
        data = data.sort_values("Profit / Loss", ascending=False).head(15)
        ax.bar(data["Nama CS"], data["Profit / Loss"])
        ax.axhline(0, linewidth=1)
        ax.tick_params(axis="x", rotation=45)
        ax.grid(axis="y", alpha=0.25)
        ax.set_ylabel("Rp")
    else:
        ax.text(0.5, 0.5, "Belum ada data", ha="center", va="center")
        ax.axis("off")
    ax.set_title("Profit / Loss per CS")
    return _figure_png(fig)


def _ppt_add_title(slide, title: str, subtitle: str | None = None) -> None:
    title_box = slide.shapes.add_textbox(Inches(0.65), Inches(0.35), Inches(12), Inches(0.7))
    paragraph = title_box.text_frame.paragraphs[0]
    paragraph.text = title
    paragraph.font.size = Pt(26)
    paragraph.font.bold = True
    if subtitle:
        sub_box = slide.shapes.add_textbox(Inches(0.67), Inches(1.0), Inches(11.8), Inches(0.45))
        sub = sub_box.text_frame.paragraphs[0]
        sub.text = subtitle
        sub.font.size = Pt(11)


def build_powerpoint_report(
    report: pd.DataFrame,
    cs: pd.DataFrame,
    donations: pd.DataFrame,
    start: date,
    end: date,
) -> bytes:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    total_spend = report["Belanja Meta"].sum() if not report.empty else 0
    total_wa = report["Chat Real WA"].sum() if not report.empty else 0
    total_perdana = report["Donasi Meta"].sum() if not report.empty else 0
    total_gulungan = report["Donasi Broadcast"].sum() if not report.empty else 0
    total_donation = total_perdana + total_gulungan
    total_resi = report["All Resi"].sum() if not report.empty else 0
    total_paid = report["Resi Perdana"].sum() if not report.empty else 0
    profit_loss = total_donation - total_spend
    cpr = total_spend / total_wa if total_wa else 0
    roas = total_perdana / total_spend if total_spend else 0
    closing = total_paid / total_wa if total_wa else 0

    # Slide 1 - cover
    slide = prs.slides.add_slide(blank)
    box = slide.shapes.add_textbox(Inches(0.9), Inches(2.25), Inches(11.5), Inches(1.2))
    p = box.text_frame.paragraphs[0]
    p.text = f"Laporan & Evaluasi Digital Fundraising {DMF_NAME}"
    p.font.size = Pt(30)
    p.font.bold = True
    p.alignment = PP_ALIGN.CENTER
    box2 = slide.shapes.add_textbox(Inches(1.2), Inches(3.55), Inches(10.9), Inches(0.7))
    p2 = box2.text_frame.paragraphs[0]
    p2.text = f"Periode {start.strftime('%d %B %Y')} – {end.strftime('%d %B %Y')}"
    p2.font.size = Pt(18)
    p2.alignment = PP_ALIGN.CENTER

    # Slide 2 - KPI
    slide = prs.slides.add_slide(blank)
    _ppt_add_title(slide, "Ringkasan KPI", f"Periode {start.strftime('%d/%m/%Y')} – {end.strftime('%d/%m/%Y')}")
    metrics = [
        ("Biaya Iklan", rupiah(total_spend)),
        ("Nomor Masuk", f"{total_wa:,.0f}"),
        ("CPR", rupiah(cpr)),
        ("Total Resi", f"{total_resi:,.0f}"),
        ("Total Donasi", rupiah(total_donation)),
        ("Profit / Loss", rupiah(profit_loss)),
        ("ROAS Meta", ratio(roas)),
        ("Closing Rate", percent(closing)),
    ]
    for idx, (label, value) in enumerate(metrics):
        col = idx % 4
        row = idx // 4
        x = 0.65 + col * 3.1
        y = 1.75 + row * 2.25
        shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(2.75), Inches(1.55))
        tf = shape.text_frame
        tf.word_wrap = True
        pp = tf.paragraphs[0]
        pp.text = label
        pp.font.size = Pt(13)
        pp.font.bold = True
        pv = tf.add_paragraph()
        pv.text = value
        pv.font.size = Pt(23)
        pv.font.bold = True

    # Slide 3 - source donation
    slide = prs.slides.add_slide(blank)
    _ppt_add_title(slide, "Sumber Donasi")
    chart = _source_donation_chart(report)
    slide.shapes.add_picture(chart, Inches(0.8), Inches(1.35), width=Inches(7.0))
    text_box = slide.shapes.add_textbox(Inches(8.3), Inches(1.7), Inches(4.2), Inches(3.5))
    tf = text_box.text_frame
    lines = [
        f"Perdana: {rupiah(total_perdana)}",
        f"Gulungan: {rupiah(total_gulungan)}",
        f"Total Donasi: {rupiah(total_donation)}",
        f"Porsi Perdana: {percent(total_perdana / total_donation if total_donation else 0)}",
    ]
    for i, line in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.text = line
        para.font.size = Pt(18 if i < 3 else 15)
        para.space_after = Pt(12)

    # Slide 4 - daily trend
    slide = prs.slides.add_slide(blank)
    _ppt_add_title(slide, "Tren Harian")
    trend = _daily_trend_chart(cs, donations)
    donation_trend = _daily_donation_chart(donations)
    slide.shapes.add_picture(trend, Inches(0.55), Inches(1.35), width=Inches(6.1))
    slide.shapes.add_picture(donation_trend, Inches(6.75), Inches(1.35), width=Inches(6.0))

    # Slide 5 - performance
    slide = prs.slides.add_slide(blank)
    _ppt_add_title(slide, "Performa per CS")
    perf = _cs_performance_chart(report)
    slide.shapes.add_picture(perf, Inches(0.65), Inches(1.3), width=Inches(12.0))

    # Slide 6 - profit/loss
    slide = prs.slides.add_slide(blank)
    _ppt_add_title(slide, "Profit / Loss per CS")
    profit_chart = _profit_chart(report)
    slide.shapes.add_picture(profit_chart, Inches(0.65), Inches(1.3), width=Inches(12.0))

    # Slide 7 - table evaluation
    slide = prs.slides.add_slide(blank)
    _ppt_add_title(slide, "Evaluasi Ringkas per CS")
    summary = summary_table(report).copy().head(14)
    cols = ["Nama", "Nomor", "Biaya Iklan", "All Resi", "ROAS", "Closing Rate (%)", "Profit / Loss"]
    summary = summary[[c for c in cols if c in summary.columns]]
    rows_count = len(summary) + 1
    table = slide.shapes.add_table(rows_count, len(summary.columns), Inches(0.45), Inches(1.35), Inches(12.45), Inches(5.5)).table
    widths = [1.8, 0.9, 1.8, 1.0, 0.8, 1.35, 1.8]
    for i, width in enumerate(widths[:len(summary.columns)]):
        table.columns[i].width = Inches(width)
    for col_idx, column in enumerate(summary.columns):
        cell = table.cell(0, col_idx)
        cell.text = column
        cell.text_frame.paragraphs[0].font.bold = True
        cell.text_frame.paragraphs[0].font.size = Pt(10)
    for row_idx, (_, row) in enumerate(summary.iterrows(), start=1):
        for col_idx, column in enumerate(summary.columns):
            value = row[column]
            if column in {"Biaya Iklan", "Profit / Loss"}:
                text_value = rupiah(float(value))
            elif column == "ROAS":
                text_value = f"{float(value):.2f}x"
            elif column == "Closing Rate (%)":
                text_value = f"{float(value):.1f}%"
            else:
                text_value = str(value)
            table.cell(row_idx, col_idx).text = text_value
            table.cell(row_idx, col_idx).text_frame.paragraphs[0].font.size = Pt(9)

    # Slide 8 - findings/action
    slide = prs.slides.add_slide(blank)
    _ppt_add_title(slide, "Temuan & Tindak Lanjut")
    if not report.empty:
        analysis = report.copy()
        analysis["Profit / Loss"] = analysis["Total Donasi"] - analysis["Belanja Meta"]
        negative = analysis[analysis["Profit / Loss"] < 0].sort_values("Profit / Loss").head(5)["Nama CS"].tolist()
        no_resi = analysis[(analysis["Belanja Meta"] > 0) & (analysis["All Resi"] == 0)]["Nama CS"].tolist()
        strong = analysis.sort_values("Total Donasi", ascending=False).head(3)["Nama CS"].tolist()
    else:
        negative, no_resi, strong = [], [], []
    items = [
        f"Total donasi {rupiah(total_donation)} dari biaya iklan {rupiah(total_spend)}.",
        f"ROAS Meta {ratio(roas)} dan closing rate {percent(closing)}.",
        f"CS dengan donasi tertinggi: {', '.join(strong) if strong else '—'}.",
        f"Prioritas evaluasi profit minus: {', '.join(negative) if negative else 'Tidak ada'}.",
        f"Belum menghasilkan resi: {', '.join(no_resi) if no_resi else 'Tidak ada'}.",
        "Tindak lanjut: fokus follow-up database diam/janji, evaluasi adset berbiaya tinggi, dan disiplinkan laporan Paid vs resi aktual.",
    ]
    box = slide.shapes.add_textbox(Inches(0.9), Inches(1.55), Inches(11.6), Inches(4.8))
    tf = box.text_frame
    for idx, item in enumerate(items):
        para = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        para.text = item
        para.level = 0
        para.font.size = Pt(17)
        para.space_after = Pt(13)

    output = BytesIO()
    prs.save(output)
    output.seek(0)
    return output.getvalue()


def build_pdf_report(
    report: pd.DataFrame,
    cs: pd.DataFrame,
    donations: pd.DataFrame,
    start: date,
    end: date,
) -> bytes:
    output = BytesIO()
    total_spend = report["Belanja Meta"].sum() if not report.empty else 0
    total_wa = report["Chat Real WA"].sum() if not report.empty else 0
    total_perdana = report["Donasi Meta"].sum() if not report.empty else 0
    total_gulungan = report["Donasi Broadcast"].sum() if not report.empty else 0
    total_donation = total_perdana + total_gulungan
    total_resi = report["All Resi"].sum() if not report.empty else 0
    total_paid = report["Resi Perdana"].sum() if not report.empty else 0
    profit_loss = total_donation - total_spend
    cpr = total_spend / total_wa if total_wa else 0
    roas = total_perdana / total_spend if total_spend else 0
    closing = total_paid / total_wa if total_wa else 0

    with PdfPages(output) as pdf:
        # Cover
        fig = plt.figure(figsize=(11.69, 8.27))
        fig.text(0.5, 0.58, f"Laporan & Evaluasi Digital Fundraising {DMF_NAME}", ha="center", fontsize=24, weight="bold")
        fig.text(0.5, 0.49, f"Periode {start.strftime('%d/%m/%Y')} – {end.strftime('%d/%m/%Y')}", ha="center", fontsize=15)
        plt.axis("off")
        pdf.savefig(fig, bbox_inches="tight")
        plt.close(fig)

        # KPI
        fig, ax = plt.subplots(figsize=(11.69, 8.27))
        ax.axis("off")
        ax.set_title("Ringkasan KPI", fontsize=20, pad=25)
        data = [
            ["Biaya Iklan", rupiah(total_spend), "Nomor Masuk", f"{total_wa:,.0f}"],
            ["CPR", rupiah(cpr), "Total Resi", f"{total_resi:,.0f}"],
            ["Total Donasi", rupiah(total_donation), "Profit / Loss", rupiah(profit_loss)],
            ["ROAS Meta", ratio(roas), "Closing Rate", percent(closing)],
        ]
        table = ax.table(cellText=data, cellLoc="left", loc="center", colWidths=[0.2, 0.28, 0.2, 0.28])
        table.auto_set_font_size(False)
        table.set_fontsize(14)
        table.scale(1, 2.4)
        pdf.savefig(fig, bbox_inches="tight")
        plt.close(fig)

        # Source donation
        chart = _source_donation_chart(report)
        img = plt.imread(chart)
        fig, ax = plt.subplots(figsize=(11.69, 8.27))
        ax.imshow(img)
        ax.axis("off")
        pdf.savefig(fig, bbox_inches="tight")
        plt.close(fig)

        # Trends
        for builder in (_daily_trend_chart, _daily_donation_chart):
            chart = builder(cs, donations) if builder is _daily_trend_chart else builder(donations)
            img = plt.imread(chart)
            fig, ax = plt.subplots(figsize=(11.69, 8.27))
            ax.imshow(img)
            ax.axis("off")
            pdf.savefig(fig, bbox_inches="tight")
            plt.close(fig)

        # Performance
        for builder in (_cs_performance_chart, _profit_chart):
            chart = builder(report)
            img = plt.imread(chart)
            fig, ax = plt.subplots(figsize=(11.69, 8.27))
            ax.imshow(img)
            ax.axis("off")
            pdf.savefig(fig, bbox_inches="tight")
            plt.close(fig)

        # Evaluation table
        summary = summary_table(report).copy().head(16)
        cols = ["Nama", "Nomor", "Biaya Iklan", "All Resi", "ROAS", "Closing Rate (%)", "Profit / Loss"]
        summary = summary[[c for c in cols if c in summary.columns]].copy()
        for column in ["Biaya Iklan", "Profit / Loss"]:
            if column in summary.columns:
                summary[column] = summary[column].map(lambda v: rupiah(float(v)))
        if "ROAS" in summary.columns:
            summary["ROAS"] = summary["ROAS"].map(lambda v: f"{float(v):.2f}x")
        if "Closing Rate (%)" in summary.columns:
            summary["Closing Rate (%)"] = summary["Closing Rate (%)"].map(lambda v: f"{float(v):.1f}%")
        fig, ax = plt.subplots(figsize=(11.69, 8.27))
        ax.axis("off")
        ax.set_title("Evaluasi Ringkas per CS", fontsize=18, pad=20)
        table = ax.table(cellText=summary.values, colLabels=summary.columns, cellLoc="center", loc="center")
        table.auto_set_font_size(False)
        table.set_fontsize(8.5)
        table.scale(1, 1.45)
        pdf.savefig(fig, bbox_inches="tight")
        plt.close(fig)

    output.seek(0)
    return output.getvalue()

def render_user_portal(report: pd.DataFrame, cs_name: str) -> None:
    user_report = report[report["Nama CS"].str.casefold() == cs_name.casefold()].copy()
    st.markdown(f"### 👋 Laporan {cs_name}")
    if user_report.empty:
        st.info("Belum ada data untuk akun ini pada periode yang dipilih.")
        return

    total_spend = user_report["Belanja Meta"].sum()
    total_wa = user_report["Chat Real WA"].sum()
    total_paid = user_report["Resi Perdana"].sum()
    total_resi = user_report["All Resi"].sum()
    total_ads = user_report["Donasi Meta"].sum()
    total_broadcast = user_report["Donasi Broadcast"].sum()
    total_donation = total_ads + total_broadcast
    portal_roas = total_ads / total_spend if total_spend else 0
    if total_spend == 0:
        portal_recommendation = "⚫ Iklan tidak aktif pada periode ini."
    elif portal_roas >= 1:
        portal_recommendation = "🟢 Layak dipertahankan atau dinaikkan bertahap sambil memantau frekuensi."
    elif total_paid > 0:
        portal_recommendation = "🟡 Pertahankan sementara dan tingkatkan kualitas follow-up."
    else:
        portal_recommendation = "🔴 Perlu evaluasi iklan dan respons WhatsApp."
    st.markdown(f"<div class='note'><b>Rekomendasi:</b> {portal_recommendation}</div>", unsafe_allow_html=True)
    cards = [
        ("Biaya Iklan", rupiah(total_spend), "pink"),
        ("Nomor Masuk", f"{total_wa:,.0f}", "mint"),
        ("CPR", rupiah(total_spend / total_wa if total_wa else 0), "blue"),
        ("Total Resi", f"{total_resi:,.0f}", "lav"),
        ("Total Donasi", rupiah(total_donation), "pink"),
        ("Profit / Loss", rupiah(total_donation - total_spend), "mint"),
        ("ROAS Meta", ratio(total_ads / total_spend if total_spend else 0), "blue"),
        ("Closing Rate", percent(total_paid / total_wa if total_wa else 0), "lav"),
    ]
    render_card_grid(cards)

    portal_summary, portal_detail = st.tabs(["📋 Ringkasan Saya", "📈 Detail Kinerja"])
    with portal_summary:
        st.dataframe(styled_summary(summary_table(user_report)), use_container_width=True, hide_index=True)
    with portal_detail:
        detail = user_report[[
            "Nama Adset", "Frekuensi", "Chat Meta", "Chat Real WA", "Tidak masuk WA",
            "Respons", "Diam", "Spam/blokir", "Janji",
        ]]
        st.dataframe(format_table(detail), use_container_width=True, hide_index=True)
        roas = portal_roas
        if roas >= 1:
            st.success("Performa Meta Ads positif. Pertahankan materi dan pantau frekuensi iklan.")
        elif total_paid > 0:
            st.warning("Sudah menghasilkan resi perdana, tetapi ROAS masih di bawah 1. Evaluasi biaya dan follow-up.")
        else:
            st.error("Belum ada resi perdana pada periode ini. Evaluasi iklan dan respons WhatsApp.")


def format_table(report: pd.DataFrame) -> pd.DataFrame:
    if report.empty:
        return report
    result = report.copy()
    for column in ["Belanja Meta", "Donasi Meta", "Donasi Broadcast", "Total Donasi"]:
        if column in result.columns:
            result[column] = result[column].map(rupiah)
    if "ROAS" in result.columns:
        result["ROAS"] = result["ROAS"].map(ratio)
    if "Closing WA" in result.columns:
        result["Closing WA"] = result["Closing WA"].map(percent)
    if "Frekuensi" in result.columns:
        result["Frekuensi"] = result["Frekuensi"].map(lambda value: "—" if value == 0 else f"{value:.2f}x")
    return result


def render_reporting_guide():
    st.markdown("### Panduan Laporan Otomatis")
    st.markdown(f"WhatsApp BOT: [+{BOT_WHATSAPP}](https://wa.me/{BOT_WHATSAPP})")

    daily, receipt, flexible = st.tabs([
        "CS Harian",
        "Resi Donasi",
        "Format Bebas"
    ])

    with daily:
        st.caption("Nama CS dikenali otomatis dari nomor WhatsApp.")
        st.code("""Tanggal: 18/12/2026
No Masuk: 0
Transfer: 0
Janji Transfer: 0
Respon: 0
Spam: 0
Belum Respon: 0
Nominal Transfer: 0
Catatan:""", language=None)

    with receipt:
        st.caption("Gunakan tujuh kolom. Ganti seluruh data contoh.")
        st.code(
            "18/12/2026,Nama Donatur,08xxxxxxxxxx,Wakaf Quran,P,BCA,100000",
            language=None
        )
        st.info("P = Perdana | G = Gulungan")

    with flexible:
        st.code("""Tanggal: 18/12/26
Nama Donatur: Nama Donatur
No WA: 08xxxxxxxxxx
Program: Sedekah Subuh
Jenis: Perdana
Payment: BSI
Nominal: 100000""", language=None)
        st.caption("Pastikan seluruh data wajib telah diisi dengan benar.")


def render_automation_status():
    st.markdown("### Sistem Otomatisasi Laporan")
    st.info("WhatsApp BOT → Google Sheets → Dashboard")
    st.markdown(f"[Buka WhatsApp BOT {DMF_NAME}](https://wa.me/{BOT_WHATSAPP})")
    st.caption("Halaman ini menjelaskan alur sistem, bukan pemeriksaan status server secara langsung.")


def render_metric_definitions() -> None:
    with st.expander("ℹ️ Arti angka pada dashboard"):
        st.markdown(
            """
- **CPR:** biaya iklan dibagi jumlah nomor/chat nyata yang masuk ke WhatsApp.
- **ROAS Meta:** nominal donasi Perdana dari Meta Ads dibagi biaya iklan.
- **Closing rate:** jumlah resi Perdana dibagi chat nyata yang masuk ke WhatsApp.
- **Perdana:** donasi pertama yang berasal dari iklan Meta.
- **Gulungan:** donasi lanjutan yang berasal dari follow-up atau broadcast.
"""
        )


def render_attention_summary(report: pd.DataFrame) -> None:
    if report.empty:
        return
    active = report[
        (report["Belanja Meta"] > 0) | (report["Chat Real WA"] > 0) | (report["All Resi"] > 0)
    ]
    missing_report = active[(active["Belanja Meta"] > 0) & (~active["Ada Laporan"])]["Nama CS"].tolist()
    missing_receipt = active[(active["Belanja Meta"] > 0) & (active["Paid"] == 0)]["Nama CS"].tolist()
    lost_whatsapp = active[active["Tidak masuk WA"] > 0]["Nama CS"].tolist()
    high_frequency = active[active["Frekuensi"] >= 4]["Nama CS"].tolist()
    negative = active[(active["Total Donasi"] - active["Belanja Meta"]) < 0]["Nama CS"].tolist()

    def names(values: list[str]) -> str:
        return ", ".join(values) if values else "Tidak ada"

    with st.expander("⚠️ Perlu Perhatian", expanded=bool(missing_report or missing_receipt or lost_whatsapp)):
        left, right = st.columns(2)
        with left:
            st.markdown(f"**🔴 Belum mengirim laporan:** {names(missing_report)}")
            st.markdown(f"**🟡 Belum menghasilkan resi:** {names(missing_receipt)}")
            st.markdown(f"**📵 Chat Meta tidak masuk WA:** {names(lost_whatsapp)}")
        with right:
            st.markdown(f"**🔁 Frekuensi ≥ 4x:** {names(high_frequency)}")
            st.markdown(f"**📉 Profit masih minus:** {names(negative)}")


st.markdown(
    """<style>
      :root{--sage-900:#2E4D3D;--sage-700:#527F5B;--sage-300:#A3C9A8;--sage-100:#DCEAD9;--ivory:#F7F7F2}
      .stApp { background: radial-gradient(circle at 90% 0%, #DCEAD9 0, transparent 30%), #F7F7F2; color:#2E4D3D; }
      #MainMenu, footer, header {visibility:hidden}.block-container{max-width:1450px;padding-top:3rem;padding-bottom:4rem}
      .login-title{text-align:center;white-space:nowrap;font-size:clamp(1.8rem,2.55vw,2.35rem);font-weight:800;color:#2E4D3D;margin-top:10vh;line-height:1.15}.portal-title{margin-top:1rem}.login-subtitle{text-align:center;color:#527F5B;margin:.6rem 0 1.35rem}.metric-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:1rem;margin:.35rem 0 1rem}.metric{min-width:0;min-height:126px;padding:20px;border:2px solid;border-radius:22px;box-shadow:0 10px 24px #2E4D3D12}.metric span{font-size:.94rem;font-weight:700;color:#716982;display:block}.metric strong{display:block;font-size:clamp(1.45rem,2.3vw,1.85rem);color:#261D36;margin-top:10px;overflow-wrap:anywhere}.pink{background:#FFE8F1;border-color:#F6A6C5}.mint{background:#DDF7ED;border-color:#7DDFBC}.blue{background:#E4EDFF;border-color:#91BAFF}.lav{background:#F0E9FF;border-color:#C5AEFF}.hero h1{color:#2E4D3D;margin-bottom:.1rem;display:flex;align-items:center;gap:.65rem}.brand-logo{width:46px;height:46px;object-fit:contain;flex:0 0 auto}.hero p{color:#527F5B;font-size:1.08rem}.note{background:#DCEAD9;color:#2E4D3D;border-radius:14px;padding:16px 20px;margin-bottom:16px}.guide-card{background:#ffffffcc;border:1.5px solid #A3C9A8;border-radius:20px;padding:1.25rem 1.35rem;color:#2E4D3D}.guide-card h4{margin:0 0 .6rem}.guide-card ol{margin-bottom:0}.format-example{background:#2E4D3D;color:#F7F7F2;border-radius:12px;padding:14px 16px;margin:.8rem 0;overflow-wrap:anywhere;font-family:monospace}.code-list{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:.65rem;margin-top:1rem}.code-list span{background:#DCEAD9;border-radius:12px;padding:10px 12px;font-weight:700}.flow-grid{display:grid;grid-template-columns:1fr auto 1fr auto 1fr auto 1fr auto 1fr;gap:.55rem;align-items:center;margin:1rem 0 1.25rem}.flow-step{background:#DCEAD9;border:1.5px solid #A3C9A8;border-radius:18px;padding:16px 10px;text-align:center;min-height:92px;display:flex;flex-direction:column;justify-content:center;gap:.35rem}.flow-step b{font-size:1.25rem}.flow-step span{font-weight:700}.flow-arrow{font-size:1.5rem;color:#527F5B;font-weight:800}
      [data-testid='stForm']{background:#ffffffdd;border:1.5px solid #A3C9A8;border-radius:24px;padding:1.35rem 1.35rem .7rem;box-shadow:0 18px 45px #2E4D3D18}
      [data-testid='stTextInput'] label p{color:#2E4D3D!important;font-weight:700!important}
      [data-testid='stTextInput'] [data-baseweb='input'],[data-testid='stTextInput'] div[data-baseweb='base-input']{background:#DCEAD9!important;border-color:#A3C9A8!important;border-radius:12px!important}
      [data-testid='stTextInput'] input{background:#DCEAD9!important;color:#2E4D3D!important;-webkit-text-fill-color:#2E4D3D!important;caret-color:#2E4D3D!important}
      [data-testid='stTextInput'] svg{fill:#527F5B!important}
      [data-testid='stFormSubmitButton'] button{background:#527F5B!important;color:#F7F7F2!important;border:0!important;border-radius:999px!important;font-weight:800!important;min-height:3rem}
      .stButton button{border-radius:999px;border-color:#527F5B;color:#2E4D3D;font-weight:700}.stTabs [data-baseweb='tab']{font-weight:700}.stTabs [aria-selected='true']{color:#527F5B}
      @media(max-width:900px){.metric-grid{grid-template-columns:repeat(2,minmax(0,1fr))}.block-container{padding-left:1.25rem;padding-right:1.25rem}}
      @media(max-width:640px){.block-container{padding-top:1.25rem;padding-left:.85rem;padding-right:.85rem}.login-title{white-space:normal;font-size:1.75rem;margin-top:5vh}.hero h1{font-size:1.7rem;line-height:1.2}.hero p{font-size:.95rem}.metric-grid{grid-template-columns:1fr;gap:.75rem}.metric{min-height:104px;padding:16px;border-radius:18px}.metric strong{font-size:1.55rem;margin-top:6px}.stTabs [data-baseweb='tab-list']{overflow-x:auto}.stButton button{min-height:2.8rem}.code-list{grid-template-columns:1fr}.flow-grid{grid-template-columns:1fr}.flow-arrow{transform:rotate(90deg);text-align:center}.guide-card{padding:1rem}}
    </style>""",
    unsafe_allow_html=True,
)

st.markdown(
    f"<div class='hero'><h1><img class='brand-logo' src='data:image/png;base64,{BRAND_ICON_DATA}' alt='Logo'>Dashboard Iklan {DMF_NAME}</h1><p>Meta Ads · WhatsApp · Donasi · laporan tim yang jelas</p></div>",
    unsafe_allow_html=True,
)
section = st.radio(
    "Menu utama",
    ["📊 Dashboard Umum", "👤 Portal User", "📘 Panduan Laporan", "⚙️ Status Otomatisasi"],
    horizontal=True,
    label_visibility="collapsed",
    key="main_section",
)

if section == "📘 Panduan Laporan":
    render_reporting_guide()
    st.stop()

if section == "⚙️ Status Otomatisasi":
    render_automation_status()
    st.stop()

reload_space, reload_column = st.columns([3, 1])
with reload_column:
    if st.button("↻ Muat ulang data", use_container_width=True):
        load_data.clear()
        st.rerun()

today = pd.Timestamp.now(tz="Asia/Jakarta").date()
period_column, date_column = st.columns([1, 2])
with period_column:
    period = st.selectbox(
        "Periode",
        ["Bulan ini", "Bulan lalu", "7 hari terakhir", "Hari ini", "Kemarin", "Pilih tanggal", "Semua periode"],
        index=4,
    )

if today.month == 1:
    previous_month_start = date(today.year - 1, 12, 1)
else:
    previous_month_start = date(today.year, today.month - 1, 1)
previous_month_end = today.replace(day=1) - timedelta(days=1)

period_ranges = {
    "Bulan ini": (today.replace(day=1), today),
    "Bulan lalu": (previous_month_start, previous_month_end),
    "7 hari terakhir": (today - timedelta(days=6), today),
    "Hari ini": (today, today),
    "Kemarin": (today - timedelta(days=1), today - timedelta(days=1)),
}

with date_column:
    if period == "Pilih tanggal":
        date_range = st.date_input(
            "Tanggal",
            value=(today - timedelta(days=6), today),
            max_value=today,
            key="custom_date_range",
        )
    else:
        if period == "Semua periode":
            all_period_sources = prepare_sources()

            all_dates = [
                d
                for frame in all_period_sources[:3]
                for d in frame["_date"].dropna()
            ]

            if all_dates:
                start, end = min(all_dates), max(all_dates)
            else:
                start = end = today

            date_range = st.date_input(
                "Tanggal",
                value=(start, end),
                disabled=True,
                key=f"all_period_{start}_{end}"
            )
        else:
            date_range = st.date_input(
                "Tanggal",
                value=period_ranges[period],
                max_value=today,
                disabled=True,
                key=f"preset_date_range_{period}",
            )
if not isinstance(date_range, tuple) or len(date_range) != 2:
    st.info("Pilih tanggal mulai dan selesai.")
    st.stop()
start, end = date_range

try:
    meta_raw, cs_raw, donation_raw, master = prepare_sources()
except KeyError as error:
    st.error(f"Secrets belum lengkap: {error}. Lihat README untuk konfigurasi Streamlit Cloud.")
    st.stop()
except Exception as error:
    st.error("Dashboard belum dapat membaca Google Sheet.")
    st.caption(str(error))
    st.stop()

meta, cs, donations = filtered(meta_raw, start, end), filtered(cs_raw, start, end), filtered(donation_raw, start, end)
report = make_report(meta, cs, donations, master)
last_updated = pd.Timestamp.now(tz="Asia/Jakarta").strftime("%d %b %Y, %H:%M WIB")
st.caption(f"🟢 Diperbarui {last_updated} · {start.strftime('%d/%m/%Y')}—{end.strftime('%d/%m/%Y')}")

if section == "👤 Portal User":
    portal_activity = report[
        (report["Belanja Meta"] > 0) | (report["Chat Real WA"] > 0) | (report["All Resi"] > 0)
    ] if not report.empty else report
    available_names = sorted(portal_activity["Nama CS"].dropna().unique(), key=str.casefold) if not portal_activity.empty else []
    if not available_names:
        st.info("Belum ada CS yang dapat ditampilkan pada periode ini.")
        st.stop()
    st.markdown("<div class='note'>👤 Pilih nama CS untuk melihat laporan kinerjanya. Portal ini hanya-baca dan tidak dapat mengubah data.</div>", unsafe_allow_html=True)
    portal_cs_name = st.selectbox("Pilih nama CS", available_names)
    render_user_portal(report, portal_cs_name)
    st.stop()


def _dmf_monthly_metrics():
    return {
        "Advertising": [("Biaya Iklan", "money"), ("Chat Meta", "int"),
            ("Nomor Masuk WA", "int"), ("Chat Tidak Masuk WA", "int"),
            ("CPR", "money"), ("Frekuensi", "ratio"),
            ("Tayangan", "int"), ("Jangkauan Harian (akumulasi)", "int")],
        "Customer Service": [("Respons", "int"), ("Diam", "int"),
            ("Spam / Blokir", "int"), ("Janji Transfer", "int"),
            ("Closing Rate", "percent"), ("Hari Ada Laporan", "int")],
        "Fundraising": [("Total Resi", "int"), ("Resi Perdana", "int"),
            ("Resi Gulungan", "int"), ("Donasi Perdana", "money"),
            ("Donasi Gulungan", "money"), ("Total Donasi", "money")],
        "Profitabilitas": [("Profit / Loss", "money"), ("ROAS Meta", "ratio"),
            ("Margin Profit", "percent")]
    }


def _dmf_monthly_stats(rows, meta, cs):
    if not rows:
        return None
    def total(key):
        return float(sum(float(r.get(key, 0) or 0) for r in rows))
    def raw_sum(frame, key):
        return float(frame[key].fillna(0).sum()) if key in frame else 0.0
    def divide(a, b):
        return a / b if b else None
    spend, wa = total("Belanja Meta"), total("Chat Real WA")
    ads, broadcast = total("Donasi Meta"), total("Donasi Broadcast")
    donation = ads + broadcast
    paid, gulungan = total("Resi Perdana"), total("Resi Gulungan")
    meta_chat = total("Chat Meta")
    imp, reach = raw_sum(meta, "_impressions"), raw_sum(meta, "_reach")
    frequency = divide(imp, reach)
    if frequency is None and "_frequency" in meta:
        valid = meta.loc[meta["_frequency"] > 0, "_frequency"]
        frequency = float(valid.mean()) if not valid.empty else None
    days = cs["_date"].nunique() if "_date" in cs else 0
    return {
        "Biaya Iklan": spend, "Chat Meta": meta_chat, "Nomor Masuk WA": wa,
        "Chat Tidak Masuk WA": max(meta_chat - wa, 0),
        "CPR": divide(spend, wa), "Frekuensi": frequency,
        "Tayangan": imp, "Jangkauan Harian (akumulasi)": reach,
        "Respons": total("Respons"), "Diam": total("Diam"),
        "Spam / Blokir": total("Spam/blokir"), "Janji Transfer": total("Janji"),
        "Closing Rate": divide(paid, wa), "Hari Ada Laporan": int(days),
        "Total Resi": paid + gulungan, "Resi Perdana": paid,
        "Resi Gulungan": gulungan, "Donasi Perdana": ads,
        "Donasi Gulungan": broadcast, "Total Donasi": donation,
        "Profit / Loss": donation - spend, "ROAS Meta": divide(ads, spend),
        "Margin Profit": divide(donation - spend, donation),
    }


def _dmf_monthly_collect(frames, master, year, months, today):
    from calendar import monthrange
    from datetime import date
    import pandas as pd
    data = {}
    names = set()
    for m in sorted(months):
        start = date(year, m, 1)
        end = min(date(year, m, monthrange(year, m)[1]), today)
        mf, cf, df = [filtered(f, start, end) for f in frames]
        observed = {n for f in (mf, cf, df) for n in f["_name"].dropna() if str(n).strip()}
        observed = {n for n in observed if str(n).strip().casefold() != "nama cs"
                    and not str(n).strip().casefold().startswith("isi semua cs")}
        report = make_report(mf, cf, df, master)
        rows = {r["Nama CS"]: r.to_dict() for _, r in report.iterrows()
                if r["Nama CS"] in observed}
        names.update(rows)
        data[m] = (rows, mf, cf)
    names = sorted(names, key=str.casefold)
    from functools import lru_cache
    def get_stats(person, chosen):
        return cached_stats(person, tuple(chosen))
    @lru_cache(maxsize=None)
    def cached_stats(person, chosen):
        selected_rows, meta_parts, cs_parts = [], [], []
        for m in chosen:
            rows, mf, cf = data[m]
            if person is None:
                selected_rows.extend(rows.values())
                meta_parts.append(mf[mf["_name"].isin(rows)])
                cs_parts.append(cf[cf["_name"].isin(rows)])
            elif person in rows:
                selected_rows.append(rows[person])
                meta_parts.append(mf[mf["_name"] == person])
                cs_parts.append(cf[cf["_name"] == person])
        if not selected_rows:
            return None
        result = _dmf_monthly_stats(selected_rows, pd.concat(meta_parts), pd.concat(cs_parts))
        # For team, gap is sum of per-CS gaps (consistent with make_report), not netted across CS.
        if person is None:
            result["Chat Tidak Masuk WA"] = sum(
                max(sum(float(data[m][0][n].get("Chat Meta", 0)) - float(data[m][0][n].get("Chat Real WA", 0))
                        for m in chosen if n in data[m][0]), 0) for n in names)
        return result
    return names, get_stats


def _dmf_monthly_format(value, kind):
    import pandas as pd
    if value is None or pd.isna(value):
        return "—"
    if kind == "percent":
        return f"{value * 100:.1f}%".replace(".", ",")
    if kind == "ratio":
        return f"{value:.2f}x".replace(".", ",")
    text = f"{value:,.0f}".replace(",", ".")
    return ("Rp " + text) if kind == "money" else text


def _dmf_monthly_export_excel(names, periods, get_stats, metric_types, title):
    from io import BytesIO
    import pandas as pd
    out = BytesIO()
    columns = list(metric_types)
    rows = []
    for n in names:
        for label, months in periods:
            v = get_stats(n, months)
            rows.append({"Nama CS": n, "Periode": label, **{k: (v or {}).get(k) for k in columns}})
    team = [{"Periode": label, **{k: (get_stats(None, months) or {}).get(k) for k in columns}}
            for label, months in periods]
    with pd.ExcelWriter(out, engine="xlsxwriter", engine_kwargs={"options": {"strings_to_formulas": False, "strings_to_urls": False}}) as writer:
        wb = writer.book
        fmts = {"money": wb.add_format({"num_format": '"Rp "#,##0;[Red]("Rp "#,##0)'}),
                "int": wb.add_format({"num_format": '#,##0'}),
                "percent": wb.add_format({"num_format": '0.0%'}),
                "ratio": wb.add_format({"num_format": '0.00"x"'})}
        hdr = wb.add_format({"bold": True, "bg_color": "#DCEAD9", "font_color": "#2E4D3D", "text_wrap": True, "valign": "vcenter"})
        for sheet_name, frame in [("Semua CS", pd.DataFrame(rows)), ("Total Tim", pd.DataFrame(team))]:
            frame.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]
            ws.freeze_panes(1, 2 if sheet_name == "Semua CS" else 1)
            ws.autofilter(0, 0, len(frame), len(frame.columns)-1)
            ws.set_row(0, 32)
            for i, col in enumerate(frame.columns):
                ws.write(0, i, col, hdr)
                ws.set_column(i, i, 20 if col in metric_types else 24, fmts.get(metric_types.get(col)))
        # A readable matrix per CS, preserving numeric cells and ratios.
        for idx, n in enumerate(names, 1):
            import re
            name = f"{idx:02d} " + re.sub(r"[\[\]:*?/\\]", " ", str(n)).strip()
            ws = wb.add_worksheet(name[:31])
            ws.freeze_panes(2, 1)
            ws.set_column(0, 0, 34)
            ws.set_column(1, len(periods), 19)
            ws.write(0, 0, n, hdr)
            ws.write_row(1, 0, ["Metrik"] + [p[0] for p in periods], hdr)
            ri = 2
            stats = [get_stats(n, p[1]) for p in periods]
            for group, metrics in _dmf_monthly_metrics().items():
                ws.merge_range(ri, 0, ri, len(periods), group, hdr)
                ri += 1
                for k, kind in metrics:
                    ws.write_string(ri, 0, k)
                    for j, stat in enumerate(stats, 1):
                        v = (stat or {}).get(k)
                        if v is not None and not pd.isna(v):
                            ws.write_number(ri, j, float(v), fmts[kind])
                    ri += 1
        ws = wb.add_worksheet("Catatan")
        ws.set_column(0, 0, 105)
        for i, line in enumerate([title, "Kosong = tidak ada data atau penyebut nol; angka 0 = nilai tercatat dalam laporan.",
                "Rasio dihitung ulang dari total pembilang dan penyebut.",
                "Frekuensi = tayangan / akumulasi jangkauan harian (bukan unique reach periode).",
                "Profit / Loss = total donasi - biaya iklan; belum termasuk biaya operasional.",
                "Hari Ada Laporan untuk tim adalah jumlah tanggal unik dengan laporan."]):
            ws.write_string(i, 0, line)
    return out.getvalue()


def _dmf_monthly_export_pdf(names, periods, get_stats, metric_types, title, team=False):
    from io import BytesIO
    from html import escape
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
    out = BytesIO()
    doc = SimpleDocTemplate(out, pagesize=landscape(A4), leftMargin=30, rightMargin=30,
                            topMargin=30, bottomMargin=30, title=title)
    styles = getSampleStyleSheet()
    story = []
    def heading(txt):
        story.extend([Paragraph(escape(str(txt)), styles["Heading2"]), Spacer(1, 6)])
    def table(rows, widths, size=9, group_rows=()):
        style = [("BACKGROUND", (0,0), (-1,0), colors.HexColor("#DCEAD9")),
                 ("TEXTCOLOR", (0,0), (-1,0), colors.HexColor("#2E4D3D")),
                 ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                 ("FONTSIZE", (0,0), (-1,-1), size), ("ALIGN", (1,1), (-1,-1), "RIGHT"),
                 ("VALIGN", (0,0), (-1,-1), "TOP"), ("BOTTOMPADDING", (0,0), (-1,-1), 4),
                 ("TOPPADDING", (0,0), (-1,-1), 4), ("LINEBELOW", (0,0), (-1,0), .6, colors.HexColor("#839C88")),
                 ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#F4F7F3")])]
        for r in group_rows:
            style += [("BACKGROUND", (0,r), (-1,r), colors.HexColor("#E2EBE0")), ("FONTNAME", (0,r), (-1,r), "Helvetica-Bold")]
        for i, row in enumerate(rows[1:], 1):
            if row[0] == "Profit / Loss" or (team and len(row) == 7 and row[0] != "Metrik"):
                cols = range(1,len(row)) if row[0] == "Profit / Loss" else [4]
                for j in cols:
                    v = str(row[j])
                    if v != "—" and ("Rp" in v):
                        style.append(("TEXTCOLOR", (j,i), (j,i), colors.HexColor("#B42318" if "-" in v else "#18794E")))
        t = Table(rows, colWidths=widths, repeatRows=1, hAlign="LEFT")
        t.setStyle(TableStyle(style))
        story.extend([t, Spacer(1, 10)])
    heading(title)
    story.append(Paragraph("DMF | Rekap berdasarkan data tersedia. Bulan berjalan belum final.", styles["Normal"]))
    story.append(Spacer(1,8))
    width = doc.width
    if team:
        summary_keys = ["Biaya Iklan", "Nomor Masuk WA", "Total Donasi", "Profit / Loss", "ROAS Meta", "Closing Rate"]
        rows = [["Nama CS", "Biaya Iklan", "Masuk WA", "Donasi", "Profit / Loss", "ROAS", "CR"]]
        for n in names + [None]:
            s = get_stats(n, periods[-1][1]) or {}
            rows.append([n if n is not None else "TOTAL TIM"] + [_dmf_monthly_format(s.get(k),metric_types[k]) for k in summary_keys])
        table(rows, [width*.18]+[width*.82/6]*6, 9, [len(rows)-1])
        story.append(PageBreak())
    def detail(n, label):
        # Split wide year ranges into chunks to keep PDF readable.
        for idx in range(0, len(periods), 4):
            chunk = periods[idx:idx+4]
            heading(label + (" (lanjutan)" if idx else ""))
            rows = [["Metrik"]+[p[0] for p in chunk]]
            group_rows = []
            stats = [get_stats(n,p[1]) or {} for p in chunk]
            for group, metrics in _dmf_monthly_metrics().items():
                group_rows.append(len(rows))
                rows.append([group]+[""]*len(chunk))
                for k, kind in metrics:
                    rows.append([k]+[_dmf_monthly_format(v.get(k),kind) for v in stats])
            table(rows, [width*.34]+[width*.66/len(chunk)]*len(chunk), 8, group_rows)
    if team:
        detail(None, "Total Tim per Bulan")
    else:
        detail(names[0], names[0])
    story.append(Paragraph("— = tidak ada data atau penyebut nol. Rasio dihitung ulang. Profit belum termasuk biaya operasional. Frekuensi adalah rasio tayangan terhadap akumulasi jangkauan harian, bukan unique reach periode.", styles["Normal"]))
    doc.build(story)
    return out.getvalue()


def _dmf_evaluation_rules(stat, targets, active_days, covered_days, report_days):
    import math
    def val(k):
        try:
            v = float(stat.get(k))
            return v if math.isfinite(v) else None
        except (TypeError, ValueError):
            return None
    spend, wa = val('Biaya Iklan'), val('Nomor Masuk WA')
    resp = val('Respons')
    paid, donation = val('Resi Perdana'), val('Total Donasi')
    coverage_ok = report_days > 0 and (not active_days or covered_days == active_days)
    response = resp / wa if resp is not None and wa and 0 <= resp <= wa else None
    checks = []
    def add(group, label, value, target, op, advice, eligible=True):
        status = 'Belum cukup data' if value is None or not eligible else ('Tercapai' if (value <= target if op == '<=' else value >= target) else 'Perlu perhatian')
        checks.append(dict(group=group, label=label, value=value, target=target, op=op, status=status, advice=advice))
    add('Advertising', 'CPR', val('CPR'), targets['cpr'], '<=', 'Advertiser: evaluasi ad set, konten dan biaya per chat WA sebelum menaikkan budget.', coverage_ok and bool(spend and wa))
    add('Customer Service', 'Rasio Respons', response, targets['response'], '>=', 'CS: prioritaskan respons chat masuk, evaluasi chat diam, dan perbaiki follow-up.', coverage_ok and bool(wa))
    add('Customer Service', 'Closing Rate', val('Closing Rate'), targets['closing'], '>=', 'CS: evaluasi percakapan yang belum closing, janji transfer, dan lakukan follow-up terjadwal.', coverage_ok and bool(wa) and paid is not None)
    add('Fundraising', 'ROAS Meta', val('ROAS Meta'), targets['roas'], '>=', 'Advertiser dan CS: telusuri kualitas lead, closing dan nominal donasi perdana; jangan scale hanya karena donasi gulungan tinggi.', bool(spend))
    add('Profitabilitas', 'Profit / Loss', val('Profit / Loss'), 0, '>=', 'PM: evaluasi pengeluaran versus donasi, buat rencana pemulihan minus sebelum menambah budget.', bool((spend or 0) > 0 or (donation or 0) > 0))
    add('Customer Service', 'Kelengkapan Laporan Hari Iklan', covered_days / active_days if active_days else None, 1.0, '>=', 'Admin CS: lengkapi laporan pada hari iklan yang belum tercatat.', bool(active_days))
    scored = [c for c in checks if c['status'] != 'Belum cukup data']
    failed = [c for c in scored if c['status'] == 'Perlu perhatian']
    critical = any(c['label'] in ('Profit / Loss','Kelengkapan Laporan Hari Iklan') for c in failed)
    if not scored:
        verdict = 'Belum cukup data'
    elif critical or len(failed) >= 2:
        verdict = 'Perlu perhatian'
    elif failed or len(scored) < len(checks):
        verdict = 'Cukup'
    else:
        verdict = 'Baik'
    return checks, verdict


def _dmf_render_evaluation(person, year, months, today, bulan, frames, get_stats):
    from calendar import monthrange
    from datetime import date
    import pandas as pd
    st.subheader('Evaluasi & Rekomendasi CS')
    available = [m for m in sorted(months) if get_stats(person, [m]) is not None]
    if not available:
        st.info('Belum ada data untuk evaluasi CS ini.')
        return
    closed = [m for m in available if (year, m) < (today.year, today.month)]
    default = closed[-1] if closed else available[-1]
    month = st.selectbox('Bulan evaluasi', available, index=available.index(default), format_func=lambda m: bulan[m], key='dmfpusat_eval_month')
    current = get_stats(person, [month]) or {}
    partial = (year, month) == (today.year, today.month)
    start = date(year, month, 1)
    end = min(date(year, month, monthrange(year, month)[1]), today)
    meta, cs, _ = [filtered(f, start, end) for f in frames]
    meta = meta[meta['_name'] == person]
    cs = cs[cs['_name'] == person]
    ad_days = set(meta.loc[meta['_spend'] > 0, '_date'].dropna())
    reports = set(cs['_date'].dropna())
    covered = ad_days & reports
    st.caption(f'{person} | {start:%d/%m/%Y} – {end:%d/%m/%Y} | Penilaian berbasis data tercatat, bukan penilaian personal.')
    if partial:
        st.info('Bulan berjalan: evaluasi sementara. Tidak dibandingkan dengan total bulan penuh.')
    with st.expander('Pengaturan target KPI (opsional)', expanded=False):
        st.caption('Target awal usulan, bukan KPI resmi DMF. Perubahan berlaku pada sesi dashboard ini, tidak mengubah spreadsheet.')
        a,b = st.columns(2)
        cpr = a.number_input('CPR maksimal (Rp)', min_value=1, value=30000, step=1000, key='dmfpusat_eval_cpr')
        closing = b.number_input('Closing Rate minimal (%)', min_value=0.0, max_value=100.0, value=15.0, step=1.0, key='dmfpusat_eval_cr')
        response = a.number_input('Rasio Respons minimal (%)', min_value=0.0, max_value=100.0, value=60.0, step=1.0, key='dmfpusat_eval_resp')
        roas = b.number_input('ROAS Meta minimal (x)', min_value=0.0, value=1.0, step=0.1, key='dmfpusat_eval_roas')
    targets = dict(cpr=cpr, closing=closing/100, response=response/100, roas=roas)
    checks, verdict = _dmf_evaluation_rules(current, targets, len(ad_days), len(covered), len(reports))
    n_pass = sum(c['status']=='Tercapai' for c in checks)
    n_fail = sum(c['status']=='Perlu perhatian' for c in checks)
    n_unknown = len(checks)-n_pass-n_fail
    if partial: verdict += ' (sementara)'
    c1,c2,c3 = st.columns(3)
    c1.metric('Kesimpulan', verdict)
    c2.metric('KPI tercapai', f'{n_pass}/{len(checks)}')
    c3.metric('KPI perlu perhatian', n_fail)
    st.caption(f'Hari iklan berbiaya: {len(ad_days)} | Hari iklan dengan laporan: {len(covered)} | Hari ada laporan: {len(reports)} | KPI belum dapat dinilai: {n_unknown}.')
    if ad_days - reports:
        st.warning('Laporan CS belum lengkap pada hari iklan. CPR, rasio respons dan closing rate tidak diberi status KPI sampai laporan tersebut tersedia.')
    elif not reports:
        st.warning('Belum ada laporan harian CS. KPI yang bergantung pada laporan tidak dinilai.')
    if current.get('Respons',0) > current.get('Nomor Masuk WA',0):
        st.warning('Jumlah respons lebih besar daripada chat WA masuk; rasio respons tidak dinilai. Periksa cakupan laporan.')
    types = {k:kind for metrics in _dmf_monthly_metrics().values() for k,kind in metrics}
    types.update({'Rasio Respons':'percent','Kelengkapan Laporan Hari Iklan':'percent'})
    def fmt(v,k): return _dmf_monthly_format(v,types[k])
    rows = [{'Bagian':c['group'], 'KPI':c['label'], 'Aktual':fmt(c['value'],c['label']), 'Target': ('≤ ' if c['op']=='<=' else '≥ ')+fmt(c['target'],c['label']), 'Status':c['status']} for c in checks]
    def status_color(v):
        return {'Tercapai':'color: #16803d; font-weight:600','Perlu perhatian':'color: #dc2626; font-weight:600'}.get(v,'')
    table = pd.DataFrame(rows)
    st.dataframe(table.style.apply(lambda col: col.map(status_color),subset=['Status']), hide_index=True,use_container_width=True,height=36+35*len(table)+3)
    st.markdown('**Perkembangan Fundraising & Kinerja**')
    prev = get_stats(person,[month-1]) if month > 1 and month-1 in months else None
    if prev is not None and not partial:
        st.caption(f'{bulan[month-1]} → {bulan[month]} (bulan kalender selesai, sesuai cakupan data; bukan perbandingan jumlah hari aktif yang setara).')
        compare = []
        for k in ('Biaya Iklan','Donasi Perdana','Donasi Gulungan','Total Donasi','Profit / Loss','CPR','Closing Rate','ROAS Meta'):
            x,y = prev.get(k),current.get(k)
            change = None if x is None or y is None else y-x
            compare.append({'Metrik':k,bulan[month-1]:fmt(x,k),bulan[month]:fmt(y,k),'Perubahan':(f'{change*100:+.1f} poin %'.replace('.', ',') if k=='Closing Rate' else fmt(change,k)) if change is not None else '—'})
        st.dataframe(pd.DataFrame(compare),hide_index=True,use_container_width=True)
    else:
        st.caption('Perbandingan bulan-ke-bulan belum tersedia: pilih dua bulan berurutan yang sudah selesai dan memiliki data.')
    st.write('Donasi Perdana: '+fmt(current.get('Donasi Perdana'),'Donasi Perdana')+' | Donasi Gulungan: '+fmt(current.get('Donasi Gulungan'),'Donasi Gulungan'))
    st.markdown('**Rekomendasi tindak lanjut**')
    failed = [c for c in checks if c['status']=='Perlu perhatian']
    order = ['Kelengkapan Laporan Hari Iklan','Profit / Loss','CPR','Closing Rate','Rasio Respons','ROAS Meta']
    failed.sort(key=lambda c:order.index(c['label']))
    for i,c in enumerate(failed,1):
        st.write(f"{i}. {c['advice']}")
    if not failed:
        st.write('Pertahankan proses yang sudah mencapai target; validasi KPI yang belum dapat dinilai sebelum membuat keputusan budget.' if n_unknown else 'Pertahankan proses yang berjalan, pantau kualitas lead dan follow-up, lalu evaluasi kembali pada periode berikutnya.')
    if (current.get('Donasi Gulungan') or 0) == 0 and (current.get('Donasi Perdana') or 0) > 0:
        st.write('Tambahan: belum tercatat donasi gulungan. Cek jadwal follow-up donatur dan pencatatan resi gulungan.')
    st.caption('Aturan kesimpulan: Baik = semua KPI tercapai; Cukup = satu KPI non-kritis belum tercapai atau ada KPI belum terukur; Perlu perhatian = minimal dua KPI gagal, profit minus, atau laporan hari iklan belum lengkap. Bila tidak ada KPI terukur: belum cukup data. Profit hanya donasi dikurangi biaya iklan, bukan laba bersih setelah biaya operasional.')


def render_rekap_bulanan_dmf(meta_raw, cs_raw, donation_raw, master):
    from datetime import datetime
    from zoneinfo import ZoneInfo
    import pandas as pd
    st.subheader("Rekap Bulanan CS")
    st.caption("Semua metrik | periode mandiri dari filter Dashboard Umum")
    today = datetime.now(ZoneInfo("Asia/Jakarta")).date()
    frames = (meta_raw, cs_raw, donation_raw)
    bulan = ["", "Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
    dates = [d for f in frames for d in f["_date"].dropna() if d <= today]
    years = sorted({d.year for d in dates} | {today.year}, reverse=True)
    c1, c2 = st.columns([1,3])
    with c1:
        year = st.selectbox("Tahun", years, key="rekap_v2_year")
    max_m = today.month if year == today.year else 12
    defaults = sorted({d.month for d in dates if d.year == year}) or [max_m]
    with c2:
        months = sorted(st.multiselect("Pilih Bulan", list(range(1,max_m+1)), default=defaults,
                                       format_func=lambda m: bulan[m], key=f"rekap_v2_month_{year}"))
    if not months:
        st.info("Pilih minimal satu bulan.")
        return
    periods = [(bulan[m], [m]) for m in months] + [("Total Periode", months)]
    names, get_stats = _dmf_monthly_collect(frames, master, year, months, today)
    if not names:
        st.info("Tidak ada aktivitas CS pada bulan terpilih.")
        return
    groups = _dmf_monthly_metrics()
    types = {k:kind for metrics in groups.values() for k,kind in metrics}
    if year == today.year and today.month in months:
        st.info(f"{bulan[today.month]} masih berjalan (sampai {today:%d/%m/%Y} sesuai data tersedia).")
    detail_tab, team_tab, compare_tab, download_tab = st.tabs(["👤 Detail Individu", "👥 Ringkasan Tim", "📊 Perbandingan Bulanan", "⬇ Download Laporan"])
    def fmt(value, key):
        return _dmf_monthly_format(value, types[key])
    def stats_row(person, chosen):
        return get_stats(person, chosen) or {}
    def cards(stat):
        if not stat:
            return
        cols = st.columns(3)
        for i,k in enumerate(["Biaya Iklan", "Total Donasi", "Profit / Loss", "Nomor Masuk WA", "ROAS Meta", "Closing Rate"]):
            cols[i%3].metric(k, fmt(stat.get(k),k))
    def color_profit(v):
        if v == "—": return ""
        return "color: #dc2626; font-weight: 600" if "-" in str(v) else "color: #16803d; font-weight: 600" if str(v) != "Rp 0" else "font-weight: 600"
    def display_matrix(person):
        vals = [(label, stats_row(person, ms)) for label,ms in periods]
        for group, metrics in groups.items():
            st.markdown(f"**{group}**")
            rows = [{"Metrik": k, **{label:fmt(v.get(k),k) for label,v in vals}} for k,kind in metrics]
            df = pd.DataFrame(rows)
            def style_row(r):
                return ["font-weight: 600" if col=="Total Periode" else "" for col in r.index] if r["Metrik"] != "Profit / Loss" else [color_profit(v) if col!="Metrik" else "font-weight: 600" for col,v in r.items()]
            st.dataframe(df.style.apply(style_row, axis=1), hide_index=True, use_container_width=True,
                         height=36+35*len(df)+3)
    with detail_tab:
        person = st.selectbox("Pilih CS", names, key="rekap_v2_person")
        st.markdown(f"**{person} — total periode terpilih**")
        cards(stats_row(person, months))
        display_matrix(person)
        st.markdown("**Perkembangan Biaya Iklan dan Donasi**")
        plot = pd.DataFrame([{"Bulan":bulan[m], "Biaya Iklan":stats_row(person,[m]).get("Biaya Iklan"),
                               "Total Donasi":stats_row(person,[m]).get("Total Donasi")} for m in months]).set_index("Bulan")
        if plot.notna().any().any():
            st.bar_chart(plot)
        _dmf_render_evaluation(person, year, months, today, bulan, frames, get_stats)
        st.caption("Frekuensi adalah pendekatan dari tayangan dan jangkauan harian.")
    with team_tab:
        period_label = st.selectbox("Periode Ringkasan Tim", [p[0] for p in periods], index=len(periods)-1, key="rekap_v2_team_period")
        chosen = dict(periods)[period_label]
        cards(stats_row(None, chosen))
        summary_keys = ["Biaya Iklan","Nomor Masuk WA","Total Resi","Total Donasi","Profit / Loss","CPR","ROAS Meta","Closing Rate"]
        sort = st.selectbox("Urutkan berdasarkan", ["Profit / Loss","Total Donasi","ROAS Meta","Closing Rate","Nama CS","Biaya Iklan","CPR"], key="rekap_v2_team_sort")
        teamrows = [{"Nama CS":n,**{k:v.get(k) for k in summary_keys}} for n in names if (v:=get_stats(n,chosen)) is not None]
        if teamrows:
            df = pd.DataFrame(teamrows).sort_values(sort, ascending=sort in ("Nama CS","CPR"), na_position="last")
            df = pd.concat([df,pd.DataFrame([{"Nama CS":"TOTAL TIM",**{k:stats_row(None,chosen).get(k) for k in summary_keys}}])],ignore_index=True)
            for k in summary_keys: df[k] = df[k].map(lambda v:fmt(v,k))
            def team_style(r):
                return [color_profit(v) if k=="Profit / Loss" else "font-weight: 600" if r["Nama CS"]=="TOTAL TIM" else "" for k,v in r.items()]
            st.dataframe(df.style.apply(team_style,axis=1), hide_index=True,use_container_width=True,height=min(850,36+35*len(df)+3))
        else: st.info("Tidak ada data pada periode ini.")
    with compare_tab:
        metric = st.selectbox("Pilih Metrik",list(types),index=list(types).index("Total Donasi"),key="rekap_v2_compare")
        person_filter = st.selectbox("Nama CS",["Semua CS"]+names,key="rekap_v2_compare_person")
        filtered_names = names if person_filter=="Semua CS" else [person_filter]
        rows = [{"Nama CS":n,**{label:fmt(stats_row(n,ms).get(metric),metric) for label,ms in periods}} for n in filtered_names]
        if person_filter=="Semua CS": rows.append({"Nama CS":"TOTAL TIM",**{label:fmt(stats_row(None,ms).get(metric),metric) for label,ms in periods}})
        df = pd.DataFrame(rows)
        def compare_style(r):
            return [color_profit(v) if metric=="Profit / Loss" and k!="Nama CS" else "font-weight: 600" if k=="Total Periode" or r["Nama CS"]=="TOTAL TIM" else "" for k,v in r.items()]
        st.dataframe(df.style.apply(compare_style,axis=1),hide_index=True,use_container_width=True,height=min(850,36+35*len(df)+3))
        plotted = pd.DataFrame({"Bulan":[bulan[m] for m in months],metric:[stats_row(None if person_filter=="Semua CS" else person_filter,[m]).get(metric) for m in months]}).set_index("Bulan")
        if metric in ("Closing Rate","Margin Profit"): plotted[metric] *= 100
        if plotted.notna().any().any():
            st.caption("Grafik dalam persen" if metric in ("Closing Rate","Margin Profit") else metric)
            st.bar_chart(plotted)
    with download_tab:
        st.markdown("**Unduh laporan periode terpilih**")
        title = f"Rekap {DMF_CODE} {year} | " + ", ".join(bulan[m] for m in months)
        st.caption("Excel berisi semua CS dan seluruh metrik, termasuk matriks per CS. PDF tim berisi ringkasan seluruh CS dan total tim per bulan.")
        try:
            excel = _dmf_monthly_export_excel(names, periods, get_stats, types, title)
            st.download_button("Download Excel — Semua CS", excel, f"{DMF_CODE}-Rekap-{year}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="rekap_v2_xlsx")
            individual = _dmf_monthly_export_pdf([person], periods, get_stats, types, title)
            st.download_button(f"Download PDF — {person}", individual, f"{DMF_CODE}-CS-{year}.pdf", "application/pdf", key="rekap_v2_pdf_one")
            team_pdf = _dmf_monthly_export_pdf(names, periods, get_stats, types, title, team=True)
            st.download_button("Download PDF — Ringkasan Tim", team_pdf, f"{DMF_CODE}-Tim-{year}.pdf", "application/pdf", key="rekap_v2_pdf_team")
        except Exception as exc:
            st.warning(f"Ekspor belum berhasil ({type(exc).__name__}). Tampilan laporan tetap tersedia.")
    st.caption("— = tidak ada data atau rasio tidak terdefinisi. 0 = nilai dalam laporan. Rasio total dihitung ulang, bukan dijumlahkan. Donasi dan laporan mengikuti sumber serta mapping nama yang sama dengan dashboard utama.")



tab_report, tab_topup, tab_cs, tab_monthly, tab_download = st.tabs(['📊 Laporan', '💳 Topup Iklan', '⚙️ Kelola CS', '📅 Rekap Bulanan', '⬇️ Download'])


with tab_monthly:
    render_rekap_bulanan_dmf(
        meta_raw, cs_raw, donation_raw, master
    )

with tab_report:
    sub_report, sub_source, sub_recommend = st.tabs(["📋 Ringkasan", "💰 Sumber Donasi", "🚀 Rekomendasi"])
    with sub_report:
        total_spend = report["Belanja Meta"].sum() if not report.empty else 0
        total_wa = report["Chat Real WA"].sum() if not report.empty else 0
        total_paid = report["Paid"].sum() if not report.empty else 0
        total_ads = report["Donasi Meta"].sum() if not report.empty else 0
        total_broadcast = report["Donasi Broadcast"].sum() if not report.empty else 0
        total_donation = total_ads + total_broadcast
        total_resi = int(donations["_nominal"].gt(0).sum()) if not donations.empty else 0
        cpr = total_spend / total_wa if total_wa else 0
        profit_loss = total_donation - total_spend
        cards = [
            ("Biaya Iklan", rupiah(total_spend), "pink"),
            ("Nomor Masuk", f"{total_wa:,.0f}", "mint"),
            ("CPR", rupiah(cpr), "blue"),
            ("Total Resi", f"{total_resi:,.0f}", "lav"),
            ("Total Donasi", rupiah(total_donation), "pink"),
            ("Profit / Loss", rupiah(profit_loss), "mint"),
            ("ROAS Meta", ratio(total_ads / total_spend if total_spend else 0), "blue"),
            ("Closing Rate", percent(total_paid / total_wa if total_wa else 0), "lav"),
        ]
        render_card_grid(cards)
        render_attention_summary(report)
        render_metric_definitions()
        summary = summary_table(report)
        if summary.empty:
            st.info("Belum ada data pada rentang tanggal ini.")
        else:
            st.dataframe(styled_summary(summary), use_container_width=True, hide_index=True, height=520)
    with sub_source:
        render_card_grid([
            ("Donasi Meta Ads", rupiah(total_ads), "pink"),
            ("Donasi Broadcast", rupiah(total_broadcast), "mint"),
            ("Total Donasi", rupiah(total_donation), "blue"),
            ("Porsi Meta Ads", percent(total_ads / total_donation if total_donation else 0), "lav"),
        ])
        st.info("Perdana/Meta Ads dan Gulungan/Broadcast dipisah supaya performa iklan tidak tercampur dengan follow-up broadcast.")
    with sub_recommend:
        recommendation = report.copy()
        if not recommendation.empty:
            recommendation["Rekomendasi"] = recommendation.apply(
                lambda row: "⚫ Iklan tidak aktif" if row["Belanja Meta"] == 0 and row["Chat Real WA"] == 0
                else "🟢 Layak scale up" if row["ROAS"] >= 1
                else "🟡 Pertahankan" if row["Paid"] > 0
                else "🔴 Evaluasi",
                axis=1,
            )
            st.dataframe(format_table(recommendation[["Nama CS", "Nama Adset", "Rekomendasi", "Frekuensi", "Chat Real WA", "Paid", "ROAS", "Closing WA", "Belanja Meta"]]), use_container_width=True, hide_index=True)
        else:
            st.info("Belum ada data pada rentang tanggal ini.")

with tab_topup:
    st.markdown("<div class='note'>🔒 Menu khusus admin. Integrasi Saldo Iklan belum diaktifkan, sehingga angka tidak ditampilkan agar tidak menyesatkan.</div>", unsafe_allow_html=True)
    st.info("Setelah tab Saldo Iklan diintegrasikan, halaman ini dapat menampilkan modal, akumulasi profit, dan sisa saldo per CS.")

with tab_cs:
    st.markdown("<div class='note'>🔒 Menu hanya-baca. Perubahan status CS dilakukan di tab Master CS agar seluruh laporan tetap konsisten.</div>", unsafe_allow_html=True)
    if report.empty:
        st.info("Belum ada aktivitas CS pada periode ini.")
    else:
        view = report[["Nama CS", "Belanja Meta", "Chat Real WA", "Paid", "Donasi Meta", "Total Donasi"]].copy()
        view.insert(1, "Status", view["Belanja Meta"].map(lambda value: "Aktif" if value else "Tidak aktif"))
        st.dataframe(format_table(view), use_container_width=True, hide_index=True)

with tab_download:
    st.markdown("### ⬇️ Download Laporan")
    st.caption(
        f"Periode {start.strftime('%d/%m/%Y')} - {end.strftime('%d/%m/%Y')}"
    )

    if report.empty:
        st.info("Belum ada data pada periode yang dipilih.")
    else:
        excel_file = build_excel_report(report, start, end)
        ppt_file = build_powerpoint_report(report, cs, donations, start, end)
        pdf_file = build_pdf_report(report, cs, donations, start, end)

        base_name = (
            f"Laporan_{DMF_CODE}_"
            f"{start.strftime('%d-%m-%Y')}_"
            f"sampai_"
            f"{end.strftime('%d-%m-%Y')}"
        )

        col_excel, col_ppt, col_pdf = st.columns(3)

        with col_excel:
            st.download_button(
                label="📊 Download Excel",
                data=excel_file,
                file_name=f"{base_name}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

        with col_ppt:
            st.download_button(
                label="📽️ Download PowerPoint",
                data=ppt_file,
                file_name=f"{base_name}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True,
            )

        with col_pdf:
            st.download_button(
                label="📄 Download PDF",
                data=pdf_file,
                file_name=f"{base_name}.pdf",
                mime="application/pdf",
                use_container_width=True,
            )

        st.info(
            "PowerPoint dan PDF berisi visual KPI, sumber donasi, tren harian, "
            "performa per CS, profit/loss, evaluasi ringkas, serta tindak lanjut."
        )
