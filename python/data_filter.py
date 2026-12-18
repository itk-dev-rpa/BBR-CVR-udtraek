
import argparse
import json
from pathlib import Path

import duckdb
from duckdb import DuckDBPyConnection

# Project root (the "BBR CVR" folder), derived from this script's location.
BASE = Path(__file__).resolve().parent.parent
DATA = BASE / "data"
FILTERED = BASE / "Filtered"
DB = BASE / "bbr_cvr.duckdb"

# Source data files (raw Datafordeler dumps, read directly — no pre-filter pass).
CVR_ADRESSERING = DATA / "CVR_V2_Adressering_TotalDownload_csv_Current_407.csv"
CVR_ENHED = DATA / "CVR_V2_CVREnhed_TotalDownload_csv_Bitemporal_407.csv"
CVR_VIRKSOMHED = DATA / "CVR_V2_Virksomhed_TotalDownload_csv_Current_414.csv"
CVR_VIRKSOMHEDSFORM = DATA / "CVR_V2_Virksomhedsform_TotalDownload_csv_Current_414.csv"
CVR_BRANCHE = DATA / "CVR_V2_Branche_TotalDownload_csv_Current_414.csv"
DAR = DATA / "DAR_V4_Adresse_TotalDownload_csv_Current_663.csv"
BBR = DATA / "BBR_V3_Enhed_0751_TotalDownload_csv_Current_660.csv"
BBR_KODER = DATA / "bbr_koder.json"  # anvendelse + livscyklus code -> text

# Tables -> output CSVs (kept identical to the previous pipeline's filenames).
CSV_EXPORTS = {
    "cvr_adressering": FILTERED / "01_CVR_Adressering_AARHUS.csv",
    "cvr_enhed": FILTERED / "02_CVR_Enhed_Aarhus_aktiv.csv",
    "dar": FILTERED / "03_DAR_CVR_Aarhus.csv",
    "bbr": FILTERED / "04_BBR_CVR_Aarhus.csv",
    "noegledata": FILTERED / "05_Noegledata_Aarhus.csv",
}

# Final Excel workbook: a "Vejledning" sheet (sourced from the column-description
# .txt) + the noegledata as an Excel table. Mirrors the hand-built BBR CVR.xlsx.
XLSX_OUT = BASE / "BBR CVR.xlsx"
KOLONNER_TXT = FILTERED / "05_Noegledata_kolonner.txt"
XLSX_TABLE = "_05_Noegledata_Aarhus"
XLSX_TABLE_STYLE = "TableStyleMedium7"
# Every column is written as text (preserves codes/leading zeros; no numbers).
XLSX_DATA_WIDTHS = [15.0, 20.6, 24.9, 49.0, 52.4, 21.7, 81.1, 20.3, 33.3, 81.1]

HOVEDBRANCHE_SEKVENS = "0"  # sekvens 0 = hovedbranche, 1-3 = bibranche
AARHUS_KOMMUNEKODE = "751"

# BBR livscyklus (see data/bbr_koder.json): keep units that actually exist —
# 6 = Opført, 9 = Afsluttet. Excludes Projekteret/Under Opførelse/Historisk/
# Fejlregistreret/Henlagt, which would otherwise inflate bbr_antal_enheder.
BBR_GAELDENDE_STATUS = ("6", "9")


def src(path: Path) -> str:
    """A DuckDB CSV scan reading every column as text.

    all_varchar=true preserves leading zeros (kommunekode '751', branchekoder,
    postnumre) and mirrors the original csv.DictReader string comparisons, so no
    type-inference surprises. The COLUMNS(...) wrapper drops the four bookkeeping
    `datafordeler*` columns, exactly as the old filter_csv did.
    """
    return (
        "SELECT COLUMNS(c -> NOT regexp_matches(c, 'datafordeler')) "
        f"FROM read_csv_auto('{path.as_posix()}', all_varchar=true)"
    )


def table_exists(con: DuckDBPyConnection, name: str) -> bool:
    return con.execute(
        "SELECT 1 FROM information_schema.tables WHERE table_name = ?", [name]
    ).fetchone() is not None


def build(con: DuckDBPyConnection, name: str, select_sql: str, rebuild: bool) -> int:
    """Materialize `name` from `select_sql`, skipping if it already exists.

    Mirrors the old `is_file()` short-circuit: the expensive raw-CSV scans only
    run on first build (or with --rebuild). Returns the row count.
    """
    if not rebuild and table_exists(con, name):
        n = con.execute(f"SELECT count(*) FROM {name}").fetchone()[0]
        print(f"{name:<16} exists, skipping ({n})")
        return n
    con.execute(f"CREATE OR REPLACE TABLE {name} AS {select_sql}")
    n = con.execute(f"SELECT count(*) FROM {name}").fetchone()[0]
    print(f"{name:<16} {n}")
    return n


def load_anvendelse_koder(con: DuckDBPyConnection) -> None:
    """Load the BBR anvendelse code -> text map from bbr_koder.json into a table."""
    koder = json.loads(BBR_KODER.read_text(encoding="utf8"))["anvendelse"]
    con.execute("CREATE OR REPLACE TABLE anvendelse_koder (kode VARCHAR, tekst VARCHAR)")
    con.executemany("INSERT INTO anvendelse_koder VALUES (?, ?)", list(koder.items()))


def _vejledning_rows() -> list:
    """Parse the column-description .txt into (col A, col B) cell pairs.

    Tab-separated lines become two cells; blank lines a spacer; the rest go in
    column A (the 'Bemærkninger' heading and the notes below it).
    """
    rows = []
    for line in KOLONNER_TXT.read_text(encoding="utf8").splitlines():
        if "\t" in line:
            rows.append(tuple(line.split("\t", 1)))
        elif line.strip():
            rows.append((line, None))
        else:
            rows.append((None, None))
    return rows


def export_xlsx(con: DuckDBPyConnection, path: Path = XLSX_OUT) -> None:
    """Write the final workbook: Vejledning sheet + noegledata as an Excel table."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font
        from openpyxl.utils import get_column_letter
        from openpyxl.worksheet.table import Table, TableStyleInfo
    except ImportError:
        print("openpyxl not installed; skipping xlsx (uv pip install openpyxl)")
        return

    cols = [d[0] for d in con.execute("SELECT * FROM noegledata LIMIT 0").description]
    rows = con.execute("SELECT * FROM noegledata").fetchall()

    wb = Workbook()

    # Sheet 1: Vejledning — column descriptions (single source of truth = the .txt).
    ws_v = wb.active
    ws_v.title = "Vejledning"
    if KOLONNER_TXT.is_file():
        for a, b in _vejledning_rows():
            ws_v.append([a, b])
        ws_v["A1"].font = ws_v["B1"].font = Font(bold=True)
    else:
        print(f"note: {KOLONNER_TXT.name} missing — Vejledning sheet left empty")
    ws_v.column_dimensions["A"].width = 22.3
    ws_v.column_dimensions["B"].width = 126.4

    # Sheet 2: Noegledata_Aarhus — the data, formatted as an Excel table.
    ws = wb.create_sheet("Noegledata_Aarhus")
    ws.append(cols)
    for r in rows:
        ws.append([None if v is None else str(v) for v in r])
    table = Table(displayName=XLSX_TABLE, ref=f"A1:{get_column_letter(len(cols))}{len(rows) + 1}")
    table.tableStyleInfo = TableStyleInfo(name=XLSX_TABLE_STYLE, showRowStripes=True)
    ws.add_table(table)
    for i, width in enumerate(XLSX_DATA_WIDTHS):
        ws.column_dimensions[get_column_letter(i + 1)].width = width

    try:
        wb.save(path)
        print(f"exported workbook  -> {path.name} ({len(rows)} rows)")
    except PermissionError:
        print(f"could not write {path.name} — close it in Excel and rerun")


def main(rebuild: bool = False, export_csv: bool = False) -> None:
    con = duckdb.connect(str(DB))
    load_anvendelse_koder(con)

    # 1. CVR addresses in Aarhus (kommunekode 751) — the seed for every later step.
    build(con, "cvr_adressering", f"""
        {src(CVR_ADRESSERING)}
        WHERE CVRAdresse_kommunekode = '{AARHUS_KOMMUNEKODE}'
    """, rebuild)

    # The two sets the rest of the pipeline narrows against.
    print("Unique CVR enheder:     ",
          con.execute("SELECT count(DISTINCT CVREnhedsId) FROM cvr_adressering").fetchone()[0])
    print("Unique CVR adresse UUID:",
          con.execute("SELECT count(DISTINCT Adresse) FROM cvr_adressering").fetchone()[0])

    # 1b. Virksomhedsform per company (Aarhus-scoped) — supplies the
    #     virksomhedsform columns in noegledata.
    build(con, "virksomhedsform", f"""
        {src(CVR_VIRKSOMHEDSFORM)}
        WHERE CVREnhedsId IN (SELECT DISTINCT CVREnhedsId FROM cvr_adressering)
    """, rebuild)

    # 2. Active companies at those addresses. (Virksomhedsform is exposed as a
    #    column in noegledata, so consumers can filter forms themselves.)
    build(con, "cvr_enhed", f"""
        {src(CVR_ENHED)}
        WHERE id IN (SELECT DISTINCT CVREnhedsId FROM cvr_adressering)
          AND status = 'aktiv'
          AND enhedsType = 'Virksomhed'
    """, rebuild)

    # 3. DAR addresses for those CVR addresses.
    build(con, "dar", f"""
        {src(DAR)}
        WHERE id_lokalId IN (SELECT DISTINCT Adresse FROM cvr_adressering)
    """, rebuild)

    # 4. Existing BBR units (livscyklus 6/9) at those addresses.
    build(con, "bbr", f"""
        {src(BBR)}
        WHERE adresseIdentificerer IN (SELECT DISTINCT Adresse FROM cvr_adressering)
          AND status IN {BBR_GAELDENDE_STATUS}
    """, rebuild)

    # 5. Supporting CVR master data, narrowed to the Aarhus companies.
    build(con, "virksomhed", f"""
        {src(CVR_VIRKSOMHED)}
        WHERE id IN (SELECT DISTINCT CVREnhedsId FROM cvr_adressering)
    """, rebuild)

    # All branchekoder (hoved- and bibrancher) for the Aarhus companies, so the
    # DB stays explorable; the Nøgledata join below keeps only hovedbranche.
    build(con, "branche", f"""
        {src(CVR_BRANCHE)}
        WHERE CVREnhedsId IN (SELECT DISTINCT CVREnhedsId FROM cvr_adressering)
    """, rebuild)

    # 6. Nøgledata: one row per CVR company-at-address, joined to its hovedbranche,
    #    readable address, and aggregated BBR usage. An address holds many BBR
    #    units and CVR only knows the address (not the unit), so BBR is aggregated
    #    per address rather than cross-joined.
    build(con, "noegledata", f"""
        WITH links AS (  -- active company (cvr_enhed) x each of its addresses
            SELECT DISTINCT e.id AS CVREnhedsId, a.Adresse
            FROM cvr_enhed e
            JOIN cvr_adressering a ON a.CVREnhedsId = e.id
        ),
        virk AS (  -- one row per CVREnhedsId
            SELECT id, CVRNummer, status FROM virksomhed
            QUALIFY row_number() OVER (PARTITION BY id) = 1
        ),
        hovedbranche AS (  -- main industry only, one row per CVREnhedsId
            SELECT CVREnhedsId, vaerdi, vaerdiTekst FROM branche
            WHERE sekvens = '{HOVEDBRANCHE_SEKVENS}'
            QUALIFY row_number() OVER (PARTITION BY CVREnhedsId) = 1
        ),
        vform AS (  -- current virksomhedsform (latest virkningFra), one row per CVREnhedsId
            SELECT CVREnhedsId, vaerdi, vaerdiTekst FROM virksomhedsform
            QUALIFY row_number() OVER (PARTITION BY CVREnhedsId ORDER BY virkningFra DESC) = 1
        ),
        adr AS (  -- readable address text, one row per UUID
            SELECT id_lokalId, adressebetegnelse FROM dar
            QUALIFY row_number() OVER (PARTITION BY id_lokalId) = 1
        ),
        bbr_count AS (  -- total units per address
            SELECT adresseIdentificerer AS uuid, count(*) AS bbr_antal_enheder
            FROM bbr
            GROUP BY adresseIdentificerer
        ),
        bbr_kode AS (  -- distinct (address, anvendelseskode) with readable text
            SELECT DISTINCT b.adresseIdentificerer AS uuid,
                   b.enh020EnhedensAnvendelse AS kode,
                   coalesce(k.tekst, b.enh020EnhedensAnvendelse) AS tekst
            FROM bbr b
            LEFT JOIN anvendelse_koder k ON k.kode = b.enh020EnhedensAnvendelse
        ),
        bbr_agg AS (  -- codes + readable texts per address (both ordered by code so they align)
            SELECT d.uuid,
                   c.bbr_antal_enheder,
                   string_agg(d.kode,  ';'  ORDER BY d.kode) AS bbr_anvendelser,
                   string_agg(d.tekst, '; ' ORDER BY d.kode) AS bbr_anvendelser_tekst
            FROM bbr_kode d
            JOIN bbr_count c ON c.uuid = d.uuid
            GROUP BY d.uuid, c.bbr_antal_enheder
        )
        SELECT
            v.CVRNummer,
            v.status                       AS virksomhed_status,
            f.vaerdi                       AS virksomhedsform_kode,
            f.vaerdiTekst                  AS virksomhedsform_tekst,
            a.adressebetegnelse,
            h.vaerdi                       AS hovedbranche_kode,
            h.vaerdiTekst                  AS hovedbranche_tekst,
            coalesce(b.bbr_antal_enheder, 0)     AS bbr_antal_enheder,
            coalesce(b.bbr_anvendelser, '')       AS bbr_anvendelser,
            coalesce(b.bbr_anvendelser_tekst, '') AS bbr_anvendelser_tekst
        FROM links l
        LEFT JOIN virk         v ON v.id = l.CVREnhedsId
        LEFT JOIN vform        f ON f.CVREnhedsId = l.CVREnhedsId
        LEFT JOIN hovedbranche h ON h.CVREnhedsId = l.CVREnhedsId
        LEFT JOIN adr          a ON a.id_lokalId = l.Adresse
        LEFT JOIN bbr_agg      b ON b.uuid = l.Adresse
    """, rebuild=True)  # cheap (joins over the small filtered tables); always refresh

    if export_csv:
        FILTERED.mkdir(exist_ok=True)
        for table, path in CSV_EXPORTS.items():
            con.execute(f"COPY (SELECT * FROM {table}) TO '{path.as_posix()}' (FORMAT CSV, HEADER, DELIMITER ',')")
            print(f"exported {table} -> {path.name}")
        export_xlsx(con)

    con.close()


if __name__ == "__main__":
    main(rebuild=True, export_csv=True)
