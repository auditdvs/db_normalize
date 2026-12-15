"""
CSV / Database -> Excel Normalizer (KSP Mitra Dhuafa / KOMIDA - Internal Audit Report)

Dua sumber data (dipilih lewat sidebar):
  1. MDIS Ijo  : CSV mentah hasil export report (kolom "Textbox6", "LoanAmount",
                 nominal "1,500,000", tanggal "dd-mm-yyyy", dst.)
  2. Database  : file hasil tarik langsung dari database (xlsx / csv) yang punya
                 kolom metadata (NamaBulanFrom, DateFrom, BranchName, dst.) dan
                 tipe data asli (angka, tanggal, jam). Kolom metadata dibuang,
                 kolom "No." ditambahkan di depan.

Keduanya menghasilkan Excel dengan format final yang sama:
  - judul laporan di baris 1 (merged), header kolom di baris 2, data mulai baris 3
  - nama kolom dibuat rapi ("Loan Amount", "Disb. Date", ...)
  - nominal jadi angka (bukan teks) dengan format #,##0
  - tanggal dd-mm-yyyy jadi tanggal asli Excel
  - ID (Center/Group "001") tetap teks supaya nol di depan tidak hilang

Jalankan:  streamlit run app.py

Logo (urutan pencarian): LOGO_B64 di kode -> file "logo_b64.txt" (isi string base64
logo, boleh langsung hasil copy baris-baris ber-kutip) -> "logo.jpg"/"logo.png".
Semuanya ditaruh di folder yang sama dengan app.py. Kalau tidak ada, Excel dibuat
tanpa logo.
"""

from __future__ import annotations

import base64
import datetime as dt
import io
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd
import streamlit as st
import xlsxwriter

# ---------------------------------------------------------------------------
# Spesifikasi kolom per jenis data
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class Col:
    aliases: tuple[str, ...]  # nama kolom di sumber (boleh lebih dari satu kemungkinan)
    header: str  # nama kolom di Excel
    kind: str  # "text" | "amount" | "date"
    width: float  # lebar kolom di Excel
    align: str | None = None  # None = default Excel, atau "center" / "right"


@dataclass(frozen=True)
class Dataset:
    key: str
    label: str
    sheet: str
    detect_col: str  # kolom unik untuk mendeteksi jenis data
    default_title: str
    cols: tuple[Col, ...] = field(default_factory=tuple)


PINJAMAN = Dataset(
    key="pinjaman",
    label="Pinjaman",
    sheet="IA_PinjamanDB",
    detect_col="LoanNo",
    default_title="KSP MITRA DHUAFA (KOMIDA)\nINTERNAL AUDIT REPORT \nDB. PINJAMAN",
    cols=(
        Col(("ClientID",), "Client ID", "text", 23.9),
        Col(("LoanNo",), "Loan No.", "text", 21.2),
        Col(("LoanAmount",), "Loan Amount", "amount", 11.6, "right"),
        Col(("ClientName",), "Client Name", "text", 24.5),
        Col(("CenterID",), "Center ID", "text", 6.9, "center"),
        Col(("GroupID",), "Group ID", "text", 6.8, "center"),
        Col(("MeetingDay",), "Meeting Day", "text", 10.1),
        Col(("MeetingTime",), "Meeting Time", "text", 8.8),
        Col(("OfficerName", "Textbox27"), "Officer Name", "text", 30.8),
        Col(("ProductName",), "Product Name", "text", 26.2),
        Col(("PurposeName",), "Purpose Name", "text", 24.4),
        Col(("Outstanding",), "Outstanding", "amount", 13.5, "right"),
        Col(("Margin",), "Margin", "amount", 13.5, "right"),
        Col(("DisbDate",), "Disb. Date", "date", 13.5, "right"),
        Col(("Status_Pinjaman",), "Status Pinjaman", "text", 13.5),
        Col(("Tgl_Lunas",), "Tgl. Lunas", "text", 13.5, "right"),
        Col(("Tgl_Keluar",), "Tgl. Keluar", "text", 13.5, "right"),
    ),
)

SIMPANAN = Dataset(
    key="simpanan",
    label="Simpanan",
    sheet="IA_SimpananDB",
    detect_col="AccountNo",
    default_title="KSP MITRA DHUAFA (KOMIDA)\nINTERNAL AUDIT REPORT \nDB. SIMPANAN",
    cols=(
        Col(("ClientID",), "Client ID", "text", 23.4),
        Col(("AccountNo",), "Account No", "text", 22.8),
        Col(("ClientName",), "Client Name", "text", 23.8),
        Col(("CenterID",), "Center ID", "text", 7.1, "center"),
        Col(("GroupID",), "Group ID", "text", 6.4, "center"),
        Col(("MeetingDay",), "Meeting Day", "text", 9.8),
        Col(("MeetingTime",), "Meeting Time", "text", 9.2),
        Col(("OfficerName", "Textbox27"), "Officer Name", "text", 30.1),
        Col(("ProductName",), "Product Name", "text", 23.1),
        Col(("SavingBalance",), "Saldo", "amount", 12.9, "right"),
        Col(("ApplyDate",), "Apply Date", "date", 13.5, "right"),
        Col(("Sts_Anggota",), "Sts. Anggota", "text", 13.5, "right"),
        Col(("Sts_Simpanan",), "Sts. Simpanan", "text", 13.5, "right"),
        Col(("Tgl_TutupSimpanan",), "Tgl. Tutup Simpanan", "text", 13.5, "right"),
        Col(("TglKeluar",), "Tgl. Keluar", "text", 13.5, "right"),
    ),
)

DATASETS = {d.key: d for d in (PINJAMAN, SIMPANAN)}

# ---------------------------------------------------------------------------
# Logo (A1:B1). Tempel string base64 logo lama di sini, atau pakai logo.jpg.
# ---------------------------------------------------------------------------

LOGO_B64 = ""  # opsional; lebih gampang taruh string logonya di file logo_b64.txt


def _decode_logo_text(text: str) -> bytes | None:
    """Terima string base64 mentah, atau baris-baris ber-kutip hasil copy dari kode
    (boleh ada 'LOGO_B64 = (' dan ')' di sekelilingnya). Kembalikan bytes gambar."""
    quoted = re.findall(r'"([A-Za-z0-9+/=]+)"', text)
    b64 = "".join(quoted) if quoted else re.sub(r"\s+", "", text)
    b64 = b64.rstrip("=")
    try:
        data = base64.b64decode(b64 + "=" * (-len(b64) % 4))
    except Exception:
        return None
    if data[:2] == b"\xff\xd8" or data[:4] == b"\x89PNG":
        return data
    return None


def load_logo() -> bytes | None:
    """Urutan: LOGO_B64 di kode -> file logo_b64.txt -> file logo.jpg / logo.png."""
    here = Path(__file__).resolve().parent
    if LOGO_B64.strip():
        data = _decode_logo_text(LOGO_B64)
        if data:
            return data
    txt = here / "logo_b64.txt"
    if txt.exists():
        data = _decode_logo_text(txt.read_text(encoding="utf-8", errors="ignore"))
        if data:
            return data
    for name in ("logo.jpg", "logo.jpeg", "logo.png"):
        p = here / name
        if p.exists():
            return p.read_bytes()
    return None


AMOUNT_FMT = "[$-010409]#,##0;-#,##0"
DATE_FMT = "[$-010409]dd-mm-yyyy"
EXCEL_EPOCH = pd.Timestamp("1899-12-30")

SRC_MDIS = "MDIS Ijo"
SRC_DB = "Database"

# ---------------------------------------------------------------------------
# Baca & normalisasi
# ---------------------------------------------------------------------------


def read_csv_bytes(raw: bytes) -> pd.DataFrame:
    """Baca CSV sebagai teks murni (tanpa tebak-tebak tipe), tahan BOM & encoding."""
    last_err = None
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return pd.read_csv(
                io.BytesIO(raw),
                dtype=str,
                keep_default_na=False,
                encoding=enc,
            )
        except UnicodeDecodeError as e:  # coba encoding berikutnya
            last_err = e
    raise last_err  # pragma: no cover


def detect_dataset(df: pd.DataFrame) -> Dataset | None:
    for ds in DATASETS.values():
        if ds.detect_col in df.columns:
            return ds
    return None


# ---------------------------------------------------------------------------
# Mode Database (hasil tarik langsung dari DB: xlsx / csv)
# ---------------------------------------------------------------------------

# kolom metadata dari database yang dibuang
DB_DROP_COLS = (
    "NamaBulanFrom", "NamaBulanTo", "DateFrom", "DateTo", "CreatedAt", "TanggalSaldo",
    "ID", "Comp_ID", "BranchCode", "ServerLocation", "LinkedServerName",
    "SqlDatabaseName", "BranchName",
)
ID_PAD_COLS = {"CenterID", "GroupID"}  # di DB berupa angka (31), di report "031"


def read_db_bytes(name: str, raw: bytes) -> pd.DataFrame:
    """Baca file hasil tarik DB. xlsx dibaca dengan tipe asli, csv sebagai teks."""
    if name.lower().endswith((".xlsx", ".xlsm")):
        df = pd.read_excel(io.BytesIO(raw), engine="openpyxl")
    else:
        df = read_csv_bytes(raw)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def _blank(v) -> bool:
    if v is None or v is pd.NaT:
        return True
    if isinstance(v, float) and v != v:
        return True
    return isinstance(v, str) and v.strip() == ""


def _text_cell(v) -> str:
    if _blank(v):
        return ""
    if isinstance(v, (pd.Timestamp, dt.datetime, dt.date)):
        return v.strftime("%d-%m-%Y")  # Tgl. Tutup / Tgl. Keluar dll tetap teks dd-mm-yyyy
    if isinstance(v, dt.time):
        return v.strftime("%H:%M")  # Meeting Time
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _date_series(s: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(s):
        return s
    st_ = s.map(lambda v: "" if _blank(v) else str(v).strip())
    out = pd.to_datetime(st_, format="%d-%m-%Y", errors="coerce")
    retry = out.isna() & st_.ne("")
    if retry.any():
        out[retry] = pd.to_datetime(st_[retry], errors="coerce")
    return out


def db_to_raw(df: pd.DataFrame, ds: Dataset) -> pd.DataFrame:
    """Ubah data DB jadi bentuk 'mentah' ala CSV (semua teks, 2 kolom awal = judul & No.)
    supaya bisa langsung diproses normalize() yang sama dengan mode MDIS Ijo."""
    df = df.drop(columns=[c for c in DB_DROP_COLS if c in df.columns])
    kind_of = {a: c.kind for c in ds.cols for a in c.aliases}

    raw = pd.DataFrame(index=range(len(df)))
    raw["Textbox_title"] = ""
    raw["Textbox_no"] = [str(i) for i in range(1, len(df) + 1)]  # kolom "No."

    for c in df.columns:
        s = df[c].reset_index(drop=True)
        kind = kind_of.get(c, "text")
        if kind == "amount":
            num = pd.to_numeric(
                s.map(lambda v: "" if _blank(v) else str(v).replace(",", "").strip()),
                errors="coerce",
            )
            bad = num.isna() & ~s.map(_blank)  # non-angka dibiarkan -> nanti kena warning
            raw[c] = [
                str(o).strip() if b else (
                    "" if n != n else (str(int(n)) if float(n).is_integer() else repr(float(n)))
                )
                for n, b, o in zip(num, bad, s)
            ]
        elif kind == "date":
            d = _date_series(s)
            bad = d.isna() & ~s.map(_blank)
            raw[c] = [
                str(o).strip() if b else ("" if pd.isna(x) else x.strftime("%d-%m-%Y"))
                for x, b, o in zip(d, bad, s)
            ]
        else:
            t = s.map(_text_cell)
            if c in ID_PAD_COLS:
                t = t.map(lambda x: x.zfill(3) if x.isdigit() else x)
            raw[c] = t
    return raw


# ---------------------------------------------------------------------------
# Judul laporan
# ---------------------------------------------------------------------------

DEFAULT_PERIODE = "......"


def detect_label(df_raw: pd.DataFrame, ds: Dataset) -> str:
    """SIMPANAN / PINJAMAN, ditentukan dari isi kolom Product Name."""
    if "ProductName" in df_raw.columns and len(df_raw):
        prod = df_raw["ProductName"].str.strip().str.casefold()
        if prod.str.startswith("simpanan").mean() >= 0.5:
            return "SIMPANAN"
        if prod.str.startswith("pinjaman").mean() >= 0.5:
            return "PINJAMAN"
    return ds.label.upper()


def detect_cabang(csv_title: str, filename: str = "") -> str:
    """Ambil nama cabang dari judul bawaan CSV, atau dari nama file."""
    m = re.search(r"CABANG\s+([^\r\n]+)", csv_title or "", flags=re.I)
    if m:
        return m.group(1).strip().upper()
    m = re.search(r"CABANG[_\s-]+(.+?)(?:[_\s-]*CSV)?\.[A-Za-z0-9]+$", filename or "", flags=re.I)
    if m:
        return m.group(1).replace("_", " ").strip().upper()
    return "......"


def build_title(label: str, cabang: str, periode: str) -> str:
    return (
        "KSP MITRA DHUAFA (KOMIDA)\n"
        "INTERNAL AUDIT REPORT \n"
        f"DB. {label} - CABANG {cabang}\n"
        f"Periode : {periode}"
    )


@dataclass
class Normalized:
    dataset: Dataset
    title: str
    df: pd.DataFrame  # kolom: "No." + header Excel; tipe sudah benar
    warnings: list[str]
    bad_dates: dict[str, pd.Series]  # header -> mask nilai tanggal gagal parse


def normalize(
    df_raw: pd.DataFrame,
    ds: Dataset,
    filename: str = "",
    cabang: str = "",
    periode: str = DEFAULT_PERIODE,
) -> Normalized:
    """Ubah DataFrame mentah (semua string) menjadi DataFrame bertipe benar."""
    warnings: list[str] = []

    # Dua kolom pertama adalah kolom bawaan report: teks judul & nomor urut.
    # Namanya "TextboxNN" yang bisa berubah antar-export, jadi dikenali dari posisi.
    title_col, no_col = df_raw.columns[0], df_raw.columns[1]
    csv_title = str(df_raw[title_col].iloc[0]) if len(df_raw) else ""
    cabang = cabang.strip().upper() or detect_cabang(csv_title, filename)
    title = build_title(detect_label(df_raw, ds), cabang, periode.strip() or DEFAULT_PERIODE)

    out = pd.DataFrame(index=df_raw.index)

    no = pd.to_numeric(df_raw[no_col].str.replace(",", "", regex=False), errors="coerce")
    if no.isna().any():
        warnings.append("Kolom nomor urut ada yang tidak valid, diganti urutan 1..n.")
        no = pd.Series(range(1, len(df_raw) + 1), index=df_raw.index)
    out["No."] = no.astype("int64")

    missing = []
    bad_dates: dict[str, pd.Series] = {}
    for col in ds.cols:
        src = next((a for a in col.aliases if a in df_raw.columns), None)
        if src is None:
            missing.append(" / ".join(col.aliases))
            continue
        s = df_raw[src]

        if col.kind == "amount":
            num = pd.to_numeric(s.str.replace(",", "", regex=False).str.strip(), errors="coerce")
            bad = num.isna() & s.str.strip().ne("")
            if bad.any():
                warnings.append(
                    f"Kolom {col.header}: {int(bad.sum()):,} nilai bukan angka "
                    f"(contoh: {s[bad].iloc[0]!r}), dikosongkan."
                )
            out[col.header] = num
        elif col.kind == "date":
            dtv = pd.to_datetime(s.str.strip(), format="%d-%m-%Y", errors="coerce")
            bad = dtv.isna() & s.str.strip().ne("")
            if bad.any():
                warnings.append(
                    f"Kolom {col.header}: {int(bad.sum()):,} tanggal tidak sesuai "
                    f"format dd-mm-yyyy (contoh: {s[bad].iloc[0]!r}), dibiarkan sebagai teks."
                )
                bad_dates[col.header] = bad
            out[col.header] = dtv
            if bad.any():
                out[col.header] = dtv.astype(object).where(~bad, s)
        else:
            out[col.header] = s

    if missing:
        raise ValueError(
            "Kolom wajib tidak ditemukan di sumber data: " + ", ".join(missing)
            + ". Pastikan jenis data (Pinjaman/Simpanan) dan sumber data (MDIS Ijo/Database) sudah benar."
        )

    return Normalized(ds, title, out, warnings, bad_dates)


# ---------------------------------------------------------------------------
# Tulis Excel
# ---------------------------------------------------------------------------


def _col_width(xml_width: float) -> float:
    # lebar yang kita simpan = lebar di file Excel; xlsxwriter menambah ~0.71 padding
    return max(xml_width - 5 / 7, 1)


def to_excel_bytes(n: Normalized, progress_cb=None) -> bytes:
    ds, df = n.dataset, n.df
    headers = list(df.columns)  # "No." + semua header
    ncols = len(headers)

    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(
        buf,
        {"constant_memory": True, "nan_inf_to_errors": False, "default_date_format": "dd-mm-yyyy"},
    )
    ws = wb.add_worksheet(ds.sheet)
    ws.hide_gridlines(2)
    ws.set_default_row(17)

    base = {"font_name": "Arial", "font_size": 9, "border": 1, "text_wrap": True, "valign": "bottom"}
    title_fmt = wb.add_format(
        {"font_name": "Arial", "font_size": 12, "bold": True, "border": 1,
         "text_wrap": True, "align": "left", "valign": "vcenter"}
    )
    head_fmt = wb.add_format(
        {"font_name": "Arial", "font_size": 9, "bold": True, "border": 1,
         "text_wrap": True, "align": "center", "valign": "vcenter"}
    )

    # --- format per kolom data
    fmts = [wb.add_format(dict(base))]  # kolom "No."
    kinds = ["int"]
    for col in ds.cols:
        f = dict(base)
        if col.align:
            f["align"] = col.align
        if col.kind == "amount":
            f["num_format"] = AMOUNT_FMT
        elif col.kind == "date":
            f["num_format"] = DATE_FMT
            f["align"] = "right"
        fmts.append(wb.add_format(f))
        kinds.append(col.kind)

    # --- lebar kolom
    ws.set_column(0, 0, _col_width(6.2))
    for i, col in enumerate(ds.cols, start=1):
        ws.set_column(i, i, _col_width(col.width))

    # --- baris 1: judul (A1:B1 kosong/logo, C1:... berisi judul), baris 2: header
    ws.set_row(0, 63)
    ws.set_row(1, 26)
    ws.merge_range(0, 0, 0, 1, "", title_fmt)
    ws.merge_range(0, 2, 0, ncols - 1, n.title, title_fmt)
    for c, h in enumerate(headers):
        ws.write_string(1, c, h, head_fmt)

    # logo di A1:B1 (ukuran/posisi sama seperti Excel referensi: ~88 x 84 px)
    logo = load_logo()
    if logo:
        ws.insert_image(
            0, 0, "logo.jpg",
            {"image_data": io.BytesIO(logo),
             "x_scale": 88 / 80, "y_scale": 84 / 80, "object_position": 2},
        )

    # --- data: siapkan list per kolom (lebih cepat daripada iterrows)
    total = len(df)
    columns: list[list] = []
    for c, h in enumerate(headers):
        s = df[h]
        k = kinds[c]
        if k == "int":
            columns.append(s.tolist())
        elif k == "amount":
            columns.append([None if v != v else float(v) for v in s.tolist()])
        elif k == "date":
            vals = []
            for v in s.tolist():
                if isinstance(v, pd.Timestamp):
                    vals.append((v - EXCEL_EPOCH).days)  # serial tanggal Excel
                elif v is pd.NaT or v is None or (isinstance(v, float) and v != v):
                    vals.append(None)
                else:
                    vals.append(str(v))  # tanggal gagal parse -> teks asli
            columns.append(vals)
        else:
            columns.append(s.tolist())

    for r in range(total):
        row_idx = r + 2
        for c in range(ncols):
            v = columns[c][r]
            f = fmts[c]
            if v is None or v == "":
                ws.write_blank(row_idx, c, None, f)
            elif isinstance(v, str):
                ws.write_string(row_idx, c, v, f)
            else:
                ws.write_number(row_idx, c, v, f)
        if progress_cb and r % 5000 == 0:
            progress_cb(r / max(total, 1))

    wb.close()
    if progress_cb:
        progress_cb(1.0)
    return buf.getvalue()


def output_filename(csv_name: str) -> str:
    stem = csv_name.rsplit(".", 1)[0]
    for suffix in ("_CSV", "-CSV", " CSV", "_csv"):
        if stem.endswith(suffix):
            stem = stem[: -len(suffix)]
            break
    return stem + ".xlsx"


# ---------------------------------------------------------------------------
# UI Streamlit
# ---------------------------------------------------------------------------


def process_file(
    name: str, raw: bytes, source: str, choice: str, cabang: str, periode: str, status
) -> dict:
    if source == SRC_DB:
        df_in = read_db_bytes(name, raw)
        # nama cabang otomatis dari kolom BranchName (kolomnya sendiri dibuang)
        if not cabang.strip() and "BranchName" in df_in.columns:
            names = df_in["BranchName"].dropna().astype(str).str.strip()
            names = names[names != ""]
            if len(names):
                cabang = names.iloc[0]
    else:
        df_in = read_csv_bytes(raw)

    if choice == "Otomatis":
        ds = detect_dataset(df_in)
        if ds is None:
            raise ValueError(
                "Jenis data tidak dikenali (tidak ada kolom 'LoanNo' atau 'AccountNo'). "
                "Pilih jenis data secara manual di sidebar."
            )
    else:
        ds = PINJAMAN if choice == "Pinjaman" else SIMPANAN

    df_raw = db_to_raw(df_in, ds) if source == SRC_DB else df_in

    status.update(label=f"{name}: merapikan {len(df_raw):,} baris...")
    n = normalize(df_raw, ds, filename=name, cabang=cabang, periode=periode)

    bar = st.progress(0.0, text=f"{name}: menulis Excel...")
    xlsx = to_excel_bytes(
        n,
        progress_cb=lambda p: bar.progress(min(p, 1.0), text=f"{name}: menulis Excel... {p:.0%}"),
    )
    bar.empty()

    return {
        "name": name,
        "out_name": output_filename(name),
        "dataset": ds,
        "normalized": n,
        "rows": len(n.df),
        "xlsx": xlsx,
    }


def main():
    st.set_page_config(page_title="CSV → Excel Normalizer", page_icon="📊", layout="wide")
    st.title("📊 CSV → Excel Normalizer")
    st.caption(
        "Upload data mentah (MDIS Ijo / Database, Pinjaman / Simpanan), lalu download Excel "
        "yang sudah dirapikan: header, format angka, dan tanggal."
    )

    with st.sidebar:
        st.header("Pengaturan")
        source = st.radio(
            "Sumber data",
            [SRC_MDIS, SRC_DB],
            help="MDIS Ijo = CSV mentah dari report. Database = hasil tarik langsung dari DB (xlsx/csv).",
        )
        choice = st.radio(
            "Jenis data",
            ["Otomatis", "Pinjaman", "Simpanan"],
            help="'Otomatis' mendeteksi dari nama kolom (LoanNo = Pinjaman, AccountNo = Simpanan).",
        )
        cabang = st.text_input(
            "Nama cabang",
            placeholder="kosong = otomatis",
            help=(
                "Muncul di judul: DB. SIMPANAN - CABANG <nama>. Kosongkan untuk diambil otomatis "
                "(MDIS Ijo: dari CSV / nama file, Database: dari kolom BranchName)."
            ),
        )
        periode = st.text_input(
            "Periode", value=DEFAULT_PERIODE, help="Muncul di baris terakhir judul: Periode : ......"
        )
        st.divider()
        if source == SRC_DB:
            st.markdown(
                "**Mode Database**\n"
                "- Kolom metadata dibuang (`NamaBulanFrom/To`, `DateFrom/To`, `CreatedAt`, "
                "`TanggalSaldo`, `ID`, `Comp_ID`, `BranchCode`, `ServerLocation`, "
                "`LinkedServerName`, `SqlDatabaseName`, `BranchName`)\n"
                "- Kolom `No.` ditambahkan di depan\n"
                "- Nama cabang otomatis dari `BranchName`\n"
                "- Center/Group ID jadi teks 3 digit (`31` → `031`)\n"
                "- Meeting Time `HH:MM`, kolom `Tgl. ...` teks `dd-mm-yyyy`\n"
                "- Format Excel akhir sama dengan mode MDIS Ijo"
            )
        else:
            st.markdown(
                "**Yang dilakukan app ini**\n"
                "- Nama kolom dirapikan (`LoanAmount` → `Loan Amount`)\n"
                "- `1,500,000` (teks) → angka, format `#,##0`\n"
                "- `02-06-2015` (teks) → tanggal Excel `dd-mm-yyyy`\n"
                "- Center/Group ID tetap teks (`001`)\n"
                "- Logo + judul laporan di baris 1, header baris 2\n"
                "- Judul: `DB. SIMPANAN`/`DB. PINJAMAN` otomatis dari Product Name\n"
                "- Border, font Arial 9, tanpa gridlines"
            )

    if source == SRC_DB:
        files = st.file_uploader(
            "Upload file hasil tarik Database (xlsx / csv, boleh lebih dari satu)",
            type=["xlsx", "csv"],
            accept_multiple_files=True,
            key="up_db",
        )
    else:
        files = st.file_uploader(
            "Upload file CSV (boleh lebih dari satu)",
            type=["csv"],
            accept_multiple_files=True,
            key="up_mdis",
        )

    if not files:
        st.info("Belum ada file. Upload file Pinjaman dan/atau Simpanan di atas.")
        return

    cache = st.session_state.setdefault("results", {})
    results = []
    for f in files:
        raw = f.getvalue()
        key = (f.name, len(raw), source, choice, cabang, periode)
        if key not in cache:
            with st.status(f"Memproses {f.name}...", expanded=True) as status:
                try:
                    cache[key] = process_file(f.name, raw, source, choice, cabang, periode, status)
                    status.update(label=f"{f.name}: selesai", state="complete", expanded=False)
                except Exception as e:  # tampilkan error ramah, jangan crash
                    cache[key] = {"name": f.name, "error": str(e)}
                    status.update(label=f"{f.name}: gagal", state="error", expanded=False)
        results.append(cache[key])

    # buang cache file lama yang sudah tidak diupload
    active = {(f.name, len(f.getvalue()), source, choice, cabang, periode) for f in files}
    for k in list(cache):
        if k not in active:
            del cache[k]

    ok = [r for r in results if "error" not in r]

    for i, r in enumerate(results):
        st.divider()
        if "error" in r:
            st.error(f"**{r['name']}** — {r['error']}")
            continue

        n: Normalized = r["normalized"]
        st.markdown(f"### 📄 `{r['name']}` → `{r['out_name']}`")
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Jenis data", r["dataset"].label)
        c2.metric("Jumlah baris", f"{r['rows']:,}")
        c3.metric("Jumlah kolom", len(n.df.columns))
        c4.metric("Ukuran Excel", f"{len(r['xlsx']) / 1_048_576:.1f} MB")

        for w in n.warnings:
            st.warning(w)
        if not n.warnings:
            st.success("Semua angka dan tanggal berhasil dikonversi tanpa masalah.")

        st.download_button(
            "⬇️ Download Excel",
            data=r["xlsx"],
            file_name=r["out_name"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"dl_{i}",
            type="primary",
        )

        with st.expander("Preview hasil (200 baris pertama)"):
            prev = n.df.head(200).copy()
            for col in prev.columns:
                if pd.api.types.is_datetime64_any_dtype(prev[col]):
                    prev[col] = prev[col].dt.strftime("%d-%m-%Y")
            st.caption(n.title.replace("\n", " · "))
            st.dataframe(prev, width="stretch", hide_index=True)

    if len(ok) > 1:
        st.divider()
        zbuf = io.BytesIO()
        with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_STORED) as z:
            for r in ok:
                z.writestr(r["out_name"], r["xlsx"])
        st.download_button(
            f"📦 Download semua ({len(ok)} file) sebagai ZIP",
            data=zbuf.getvalue(),
            file_name="hasil_normalisasi.zip",
            mime="application/zip",
        )


if __name__ == "__main__":
    main()
