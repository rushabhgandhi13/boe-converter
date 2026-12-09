"""Streamlit front-end for the Bill of Entry converter.

A single-view, three-step workflow (no tabs):

  Step 1  Bill of Entry PDF  ->  CTN Excel (download).
  Step 2  Map each line's "AS PER TALLY NAME" using a dropdown of names stored
          in Neon, then download the updated Excel.
  Step 3  Excel (from Step 1/2 or an uploaded file)  ->  Tally Purchase-voucher
          JSON. Buyer/seller identity is filled FROM THE BOE with an optional
          override from stored data.

Reference data (stock-item names, buyer records, seller records) lives in a
**Neon Postgres** database so it survives Streamlit Cloud restarts. If the
database is not reachable the app flags it and the mapping / JSON steps are
disabled - there is no local-file fallback.

Run locally:    streamlit run streamlit_app.py
Deploy:         push to GitHub and point Streamlit Community Cloud at this file.

NOTE: the Excel conversion itself is unchanged; only the Tally-name mapping and
JSON generation use the stored data.
"""

from __future__ import annotations

import datetime as _dt
import hmac
import inspect
import io
import json
import os

import streamlit as st
from openpyxl import load_workbook

from boe_converter.excel_writer import (
    COL_AS_PER_TALLY_NAME,
    COL_DESCRIPTION,
    COL_HSN_CODE,
    COL_QTY,
    COL_SR_NO,
    COL_UNIT,
    ITEM_TABLE_FIRST_DATA_ROW,
)
from boe_converter.orchestrator import ConversionOrchestrator

st.set_page_config(page_title="Bill of Entry Converter", page_icon="📄", layout="wide")
st.caption("App version: 2026.12.09")


# ---------------------------------------------------------------------------
# Auth
# ---------------------------------------------------------------------------
def _check_password() -> bool:
    """Gate the app behind a shared password stored in Streamlit secrets."""
    if st.session_state.get("auth_ok"):
        return True

    expected = st.secrets.get("app_password")
    if not expected:
        st.error(
            "This app is not configured. Set `app_password` in the app's "
            "Streamlit secrets (Manage app → Settings → Secrets)."
        )
        st.stop()

    st.title("🔒 Bill of Entry Converter")
    with st.form("login", clear_on_submit=True):
        entered = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Sign in")

    if submitted:
        if hmac.compare_digest(str(entered), str(expected)):
            st.session_state["auth_ok"] = True
            st.rerun()
        else:
            st.error("Incorrect password.")
    return False


if not _check_password():
    st.stop()


# ---------------------------------------------------------------------------
# Shared resources
# ---------------------------------------------------------------------------
@st.cache_resource
def _orchestrator() -> ConversionOrchestrator:
    """A single shared orchestrator (holds the in-memory download store)."""
    budget = float(os.environ.get("BOE_TIME_BUDGET_SECONDS", "600"))
    return ConversionOrchestrator(time_budget_seconds=budget)


def _database_url() -> str | None:
    """Resolve the Neon connection string from secrets/env (secret wins)."""
    try:
        val = st.secrets.get("DATABASE_URL")
    except Exception:
        val = None
    return val or os.environ.get("DATABASE_URL") or os.environ.get("NEON_DATABASE_URL")


# Whether the schema has been ensured this process (idempotent, run once).
_SCHEMA_READY = False


def _store():
    """Connect to Neon and ensure the schema exists.

    The store is NOT cached as a resource: it only holds a connection string and
    opens short-lived connections, and caching a stale instance across a code
    update caused ``AttributeError`` when new methods were added. Constructing it
    fresh each run always uses the current class; the (idempotent) schema init
    runs only once per process.
    """
    global _SCHEMA_READY
    from boe_converter.tally_store import TallyStore

    store = TallyStore(dsn=_database_url())
    if not _SCHEMA_READY:
        store.init_schema()
        _SCHEMA_READY = True
    return store


def _get_store():
    """Return the connected store or ``None`` (after showing an error)."""
    from boe_converter.tally_store import StoreError

    try:
        return _store()
    except StoreError as exc:
        st.error(f"Stored-data database unavailable: {exc}")
        st.caption(
            "The mapping and JSON steps need the Neon database. Set `DATABASE_URL` "
            "in the app secrets to your Neon Postgres URL "
            "(postgresql://…?sslmode=require), then reboot the app."
        )
        return None


# ---------------------------------------------------------------------------
# Stored-data manager (Neon): view / add / edit / delete + bulk upload
# ---------------------------------------------------------------------------
# The companies whose Tally stock-name mappings are kept separately. Step 2 and
# the stored-data manager are scoped to the selected company so each company's
# mapping dropdown shows only its own stock names.
COMPANIES = ["Gemini Impex", "Gemini Unicom LLP", "Gemini International", "Pratik HUF"]


def _company_options(store, StoreError) -> list[str]:
    """The known companies plus any extra ones already present in the store."""
    options = list(COMPANIES)
    try:
        if store is not None and hasattr(store, "list_companies"):
            for c in store.list_companies():
                if c and c not in options:
                    options.append(c)
    except Exception:
        pass
    return options


_ADDR_SEP = " | "


def _addr_to_cell(lines) -> str:
    """Join address lines into one grid cell (``line 1 | line 2 | ...``)."""
    return _ADDR_SEP.join(lines or [])


def _cell_to_addr(cell) -> list[str]:
    """Split an address cell back into lines (on ``|`` or newlines)."""
    if not cell:
        return []
    import re

    return [p.strip() for p in re.split(r"\s*\|\s*|\r?\n", str(cell)) if p.strip()]


def _read_uploaded_table(file):
    """Read an uploaded CSV/XLSX into a list[dict] with lower-cased columns."""
    import pandas as pd

    if file.name.lower().endswith(".csv"):
        df = pd.read_csv(file, dtype=str)
    else:
        df = pd.read_excel(file, dtype=str)
    df.columns = [str(c).strip().lower() for c in df.columns]
    return df.fillna("").to_dict("records")


def _csv_bytes(rows: list[dict], columns: list[str]) -> bytes:
    """Serialise rows to CSV bytes with a fixed column order."""
    import csv
    import io as _io

    buf = _io.StringIO()
    writer = csv.DictWriter(buf, fieldnames=columns)
    writer.writeheader()
    for r in rows:
        writer.writerow({c: r.get(c, "") for c in columns})
    return buf.getvalue().encode("utf-8")


def _first(row: dict, *keys: str) -> str:
    """First non-empty value among ``keys`` in a (lower-cased) upload row."""
    for k in keys:
        v = row.get(k)
        if v is not None and str(v).strip():
            return str(v).strip()
    return ""


def _render_data_manager() -> None:
    """Main-area manager: view/add/edit/delete + bulk upload for stored data."""
    from boe_converter.tally_store import (
        BuyerRecord,
        LedgerRecord,
        SellerRecord,
        StoreError,
    )

    store = _get_store()
    with st.expander("📇 Manage stored data (Neon)", expanded=False):
        if store is None:
            st.warning("Database not connected — stored-data features are disabled.")
            return
        st.success("Database connected.")
        tab_stock, tab_ledgers, tab_buyers, tab_sellers = st.tabs(
            ["Stock names", "Ledgers", "Buyers", "Sellers"]
        )
        with tab_stock:
            _manage_stock(store, StoreError)
        with tab_ledgers:
            _manage_ledgers(store, LedgerRecord, StoreError)
        with tab_buyers:
            _manage_buyers(store, BuyerRecord, StoreError)
        with tab_sellers:
            _manage_sellers(store, SellerRecord, StoreError)


def _manage_stock(store, StoreError) -> None:
    st.caption(
        "Canonical Tally stock-item names, kept separately per company. Pick a "
        "company to view/edit its list; Step 2's dropdown filters by the same "
        "company."
    )
    company = st.selectbox(
        "Company", _company_options(store, StoreError), key="stock_mgr_company"
    )
    try:
        current = store.list_stock_items_full(company)  # [(name, hs_code)]
    except StoreError as exc:
        st.error(str(exc))
        return

    edited = st.data_editor(
        [{"name": n, "hs_code": hs} for n, hs in current],
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        key=f"stock_grid_{company}",
        column_config={
            "name": st.column_config.TextColumn("Stock name", required=True),
            "hs_code": st.column_config.TextColumn("HS code (reference only)"),
        },
    )
    c1, c2 = st.columns([1, 2])
    if c1.button("💾 Save changes", key="save_stock"):
        entries = [
            (str(r.get("name", "")).strip(), str(r.get("hs_code", "") or "").strip())
            for r in edited
            if str(r.get("name", "")).strip()
        ]
        written = store.replace_company_stock(company, entries)
        st.success(f"Saved {written} stock name(s) for {company}.")
        st.rerun()
    c2.download_button(
        "⬇ Export CSV",
        data=_csv_bytes(
            [{"name": n, "hs_code": hs, "company": company} for n, hs in current],
            ["name", "hs_code", "company"],
        ),
        file_name=f"stock_names_{company.replace(' ', '_')}.csv",
        mime="text/csv",
        key="dl_stock",
    )

    st.markdown(
        "**Bulk upload** — CSV/Excel with `name` (and optional `hs_code`) columns. "
        f"Add a `company` column to target specific companies, otherwise rows are "
        f"added to **{company}**."
    )
    up = st.file_uploader("Upload stock names", type=["csv", "xlsx"], key="bulk_stock")
    if up is not None and st.button("Import stock names", key="imp_stock"):
        triples = []
        for r in _read_uploaded_table(up):
            name = _first(r, "name", "stock name", "stockitemname")
            if not name:
                continue
            comp = _first(r, "company", "company name") or company
            hs = _first(r, "hs_code", "hs code", "hscode", "hsn", "hsn code")
            triples.append((name, comp, hs))
        added = store.add_stock_items(triples, company)
        st.success(f"Imported {added} new name(s) ({len(triples) - added} already present).")
        st.rerun()


def _manage_buyers(store, BuyerRecord, StoreError) -> None:
    st.caption("Buyer (importer) records used to override the BOE in Step 3.")
    try:
        buyers = store.list_buyers()
    except StoreError as exc:
        st.error(str(exc))
        return

    rows = [
        {
            "name": b.name,
            "gstin": b.gstin,
            "state": b.state,
            "pincode": b.pincode,
            "address": _addr_to_cell(b.address_lines),
            "tax_unit": b.tax_unit,
            "tally_name": b.tally_name,
        }
        for b in buyers
    ]
    edited = st.data_editor(
        rows,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        key="buyers_grid",
        column_config={
            "name": st.column_config.TextColumn("Name", required=True),
            "address": st.column_config.TextColumn("Address (lines split by |)"),
            "tax_unit": st.column_config.TextColumn(
                "GST registration (tax unit)",
                help="The registration's name in Tally, e.g. 'Maharashtra "
                "Registration'. Blank uses '<state> Registration'. Without it "
                "Tally cannot bind the voucher's numbering series to a "
                "registration.",
            ),
            "tally_name": st.column_config.TextColumn(
                "Tally company name",
                help="As it appears on the voucher's buyer line, including any "
                "financial-year suffix, e.g. 'Acme LLP (F.Y. 2026-27)'. Blank "
                "uses the buyer name.",
            ),
        },
    )
    c1, c2 = st.columns([1, 2])
    if c1.button("💾 Save changes", key="save_buyers"):
        kept = set()
        for r in edited:
            name = str(r.get("name", "")).strip()
            if not name:
                continue
            kept.add(name.lower())
            store.add_buyer(
                BuyerRecord(
                    name=name,
                    gstin=str(r.get("gstin", "")).strip(),
                    state=str(r.get("state", "")).strip(),
                    pincode=str(r.get("pincode", "")).strip(),
                    address_lines=_cell_to_addr(r.get("address", "")),
                    tax_unit=str(r.get("tax_unit", "") or "").strip(),
                    tally_name=str(r.get("tally_name", "") or "").strip(),
                )
            )
        for b in buyers:  # deletions (rows removed in the grid)
            if b.name.lower() not in kept:
                store.delete_buyer(b.name)
        st.success("Buyers saved.")
        st.rerun()
    c2.download_button(
        "⬇ Export CSV",
        data=_csv_bytes(
            rows,
            ["name", "gstin", "state", "pincode", "address", "tax_unit", "tally_name"],
        ),
        file_name="buyers.csv",
        mime="text/csv",
        key="dl_buyers",
    )

    st.markdown(
        "**Bulk upload** — CSV/Excel columns: `name, gstin, state, pincode, address, "
        "tax_unit, tally_name` (address lines separated by `|`; the last two are "
        "optional)."
    )
    up = st.file_uploader("Upload buyers", type=["csv", "xlsx"], key="bulk_buyers")
    if up is not None and st.button("Import buyers", key="imp_buyers"):
        recs = []
        for r in _read_uploaded_table(up):
            name = _first(r, "name", "buyer", "buyer name")
            if not name:
                continue
            recs.append(
                BuyerRecord(
                    name=name,
                    gstin=_first(r, "gstin"),
                    state=_first(r, "state"),
                    pincode=_first(r, "pincode", "pin"),
                    address_lines=_cell_to_addr(_first(r, "address", "address_lines")),
                    tax_unit=_first(r, "tax_unit", "tax unit", "registration"),
                    tally_name=_first(r, "tally_name", "tally name", "company"),
                )
            )
        saved = store.add_buyers(recs)
        st.success(f"Imported/updated {saved} buyer(s).")
        st.rerun()


# The ledger kinds a purchase voucher needs, with the label shown in the grid.
_LEDGER_KIND_LABELS = {
    "purchase": "Purchase (per IGST rate)",
    "igst_purchase": "IGST Purchase (per rate)",
    "igst_payable": "IGST Payable (per rate)",
    "custom_duty": "Custom Duty Payable",
    "tax_free": "Tax Free (Purchases)",
}
_RATELESS_KINDS = ("custom_duty", "tax_free")


def _manage_ledgers(store, LedgerRecord, StoreError) -> None:
    st.caption(
        "The **exact** ledger names in this company's Tally, kept separately per "
        "company. These cannot be derived — one company's Tally holds "
        "`Igst Purchase @18.00%` where the usual pattern would give "
        "`IGST Purchase @ 18.00 %`, and importing the wrong spelling creates a "
        "duplicate ledger instead of posting to the real one. Rate is the IGST "
        "percentage (leave 0 for Custom Duty and Tax Free)."
    )
    company = st.selectbox(
        "Company (Tally)", _company_options(store, StoreError), key="ledger_company"
    )
    try:
        ledgers = store.list_ledgers(company)
    except StoreError as exc:
        st.error(str(exc))
        return

    rows = [
        {
            "kind": l.kind,
            "rate %": l.rate_bp / 100.0,
            "ledger name in Tally": l.name,
        }
        for l in ledgers
    ]
    edited = st.data_editor(
        rows,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        key="ledgers_grid",
        column_config={
            "kind": st.column_config.SelectboxColumn(
                "Kind", options=list(_LEDGER_KIND_LABELS), required=True
            ),
            "rate %": st.column_config.NumberColumn("IGST rate %", min_value=0.0, step=0.5),
            "ledger name in Tally": st.column_config.TextColumn(
                "Ledger name in Tally", required=True
            ),
        },
    )
    c1, c2 = st.columns([1, 2])
    if c1.button("💾 Save changes", key="save_ledgers"):
        kept: set[tuple[str, int]] = set()
        recs = []
        for r in edited:
            kind = str(r.get("kind", "")).strip()
            name = str(r.get("ledger name in Tally", "")).strip()
            if not kind or not name:
                continue
            rate_bp = 0 if kind in _RATELESS_KINDS else round(float(r.get("rate %") or 0) * 100)
            kept.add((kind, rate_bp))
            recs.append(
                LedgerRecord(company=company, kind=kind, rate_bp=rate_bp, name=name)
            )
        try:
            store.add_ledgers(recs)
            for l in ledgers:
                if (l.kind, l.rate_bp) not in kept:
                    store.delete_ledger(company, l.kind, l.rate_bp)
        except StoreError as exc:
            st.error(str(exc))
            return
        st.success(f"Ledgers saved for {company}.")
        st.rerun()
    c2.download_button(
        "⬇ Export CSV",
        data=_csv_bytes(
            [
                {"kind": r["kind"], "rate": r["rate %"], "name": r["ledger name in Tally"]}
                for r in rows
            ],
            ["kind", "rate", "name"],
        ),
        file_name=f"ledgers_{company}.csv".replace(" ", "_"),
        mime="text/csv",
        key="dl_ledgers",
    )

    st.markdown(
        "**Bulk upload** — CSV/Excel columns: `kind, rate, name`. `kind` is one of "
        + ", ".join(f"`{k}`" for k in _LEDGER_KIND_LABELS)
        + "; `rate` is the IGST percentage (0 for Custom Duty / Tax Free)."
    )
    up = st.file_uploader("Upload ledgers", type=["csv", "xlsx"], key="bulk_ledgers")
    if up is not None and st.button("Import ledgers", key="imp_ledgers"):
        recs = []
        for r in _read_uploaded_table(up):
            kind = _first(r, "kind", "type").strip().lower()
            name = _first(r, "name", "ledger", "ledger name")
            if kind not in _LEDGER_KIND_LABELS or not name:
                continue
            try:
                rate = float(_first(r, "rate", "rate %", "igst", "igst rate") or 0)
            except ValueError:
                rate = 0.0
            rate_bp = 0 if kind in _RATELESS_KINDS else round(rate * 100)
            recs.append(
                LedgerRecord(company=company, kind=kind, rate_bp=rate_bp, name=name)
            )
        try:
            n = store.add_ledgers(recs)
        except StoreError as exc:
            st.error(str(exc))
            return
        st.success(f"Imported {n} ledger name(s) for {company}.")
        st.rerun()


def _manage_sellers(store, SellerRecord, StoreError) -> None:
    st.caption("Seller (supplier) records used to override the BOE in Step 3.")
    try:
        sellers = store.list_sellers()
    except StoreError as exc:
        st.error(str(exc))
        return

    rows = [
        {"name": s.name, "country": s.country, "address": _addr_to_cell(s.address_lines)}
        for s in sellers
    ]
    edited = st.data_editor(
        rows,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        key="sellers_grid",
        column_config={
            "name": st.column_config.TextColumn("Name", required=True),
            "address": st.column_config.TextColumn("Address (lines split by |)"),
        },
    )
    c1, c2 = st.columns([1, 2])
    if c1.button("💾 Save changes", key="save_sellers"):
        kept = set()
        for r in edited:
            name = str(r.get("name", "")).strip()
            if not name:
                continue
            kept.add(name.lower())
            store.add_seller(
                SellerRecord(
                    name=name,
                    country=str(r.get("country", "")).strip(),
                    address_lines=_cell_to_addr(r.get("address", "")),
                )
            )
        for s in sellers:
            if s.name.lower() not in kept:
                store.delete_seller(s.name)
        st.success("Sellers saved.")
        st.rerun()
    c2.download_button(
        "⬇ Export CSV",
        data=_csv_bytes(rows, ["name", "country", "address"]),
        file_name="sellers.csv",
        mime="text/csv",
        key="dl_sellers",
    )

    st.markdown(
        "**Bulk upload** — CSV/Excel columns: `name, country, address` "
        "(address lines separated by `|`)."
    )
    up = st.file_uploader("Upload sellers", type=["csv", "xlsx"], key="bulk_sellers")
    if up is not None and st.button("Import sellers", key="imp_sellers"):
        recs = []
        for r in _read_uploaded_table(up):
            name = _first(r, "name", "seller", "supplier", "seller name")
            if not name:
                continue
            recs.append(
                SellerRecord(
                    name=name,
                    country=_first(r, "country"),
                    address_lines=_cell_to_addr(_first(r, "address", "address_lines")),
                )
            )
        saved = store.add_sellers(recs)
        st.success(f"Imported/updated {saved} seller(s).")
        st.rerun()


# ---------------------------------------------------------------------------
# Helpers shared by the steps
# ---------------------------------------------------------------------------
def _num(rv) -> str:
    if rv is None or getattr(rv, "is_missing", False):
        return ""
    parsed = getattr(rv, "parsed", None)
    if isinstance(parsed, (int, float)):
        return f"{parsed:g}"
    return str(getattr(rv, "raw_text", "") or "")


def _line_rows(computed, tally_map: dict, name_to_display: dict | None = None):
    """Rows for the Step-2 editor from a ComputedDocument.

    ``tally_map`` maps serial -> chosen stock NAME. When ``name_to_display`` is
    given the dropdown shows display labels (``name  ·  HS code``); the mapped
    name is converted to its display label for pre-selection (or left blank when
    that name isn't in the current company's list).
    """
    rows = []
    for line in computed.lines:
        src = line.source
        mapped = tally_map.get(src.item_serial)
        if mapped and name_to_display is not None:
            value = name_to_display.get(mapped)  # None if not in this company
        else:
            value = mapped
        # Show the quantity the Excel/Tally outputs carry: a line booked under a
        # different quantity than the BOE prints (MTS -> KGS, a weighed tape
        # line -> its piece count) shows that, e.g. ``White Tape`` 6500 PCS.
        if line.stock_qty is not None:
            qty, unit = f"{line.stock_qty:g}", line.stock_unit
        else:
            qty, unit = _num(src.quantity), _num(src.unit) or (src.unit.raw_text or "")
        rows.append(
            {
                "Sr": src.item_serial,
                "Description": _num(src.description) or (src.description.raw_text or ""),
                "HSN": _num(src.cth_hsn) or (src.cth_hsn.raw_text or ""),
                "Qty": qty,
                "Unit": unit,
                "As per Tally name": value,
            }
        )
    return rows


def _apply_name_overrides(computed, mapping: dict):
    """Return a ComputedDocument whose line descriptions use the mapped names."""
    from dataclasses import replace

    from boe_converter.models import RawValue

    new_lines = []
    for line in computed.lines:
        name = mapping.get(line.source.item_serial)
        if name and name.strip():
            new_src = replace(
                line.source, description=RawValue(raw_text=name.strip(), parsed=name.strip())
            )
            new_lines.append(replace(line, source=new_src))
        else:
            new_lines.append(line)
    return replace(computed, lines=new_lines)


def _write_tally_names(workbook_bytes: bytes, mapping: dict) -> bytes:
    """Write the chosen Tally names into column D of the CTN workbook."""
    wb = load_workbook(io.BytesIO(workbook_bytes))
    ws = wb.active
    row = ITEM_TABLE_FIRST_DATA_ROW
    blank = 0
    while row < 2000:
        sr = ws.cell(row=row, column=COL_SR_NO).value
        desc = ws.cell(row=row, column=COL_DESCRIPTION).value
        is_data = isinstance(sr, (int, float)) and not isinstance(sr, bool)
        if not is_data and not (isinstance(desc, str) and desc.strip()):
            blank += 1
            if blank >= 3:
                break
            row += 1
            continue
        blank = 0
        if is_data and int(sr) in mapping and mapping[int(sr)]:
            ws.cell(row=row, column=COL_AS_PER_TALLY_NAME).value = mapping[int(sr)]
        row += 1
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ---------------------------------------------------------------------------
# Page
# ---------------------------------------------------------------------------
st.title("Bill of Entry → CTN Excel → Tally JSON")
_render_data_manager()

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

# ===========================================================================
# STEP 1 — Bill of Entry PDF -> CTN Excel
# ===========================================================================
st.header("Step 1 · Bill of Entry → Excel")
st.caption("Upload an ICEGATE Bill of Entry PDF and download the CTN workbook.")

col_a, col_b = st.columns(2)
with col_a:
    uploaded = st.file_uploader("Bill of Entry PDF", type=["pdf"], key="boe_pdf")
    invoice_uploaded = st.file_uploader(
        "Invoice / Packing List PDF (optional)",
        type=["pdf"],
        key="inv_pdf",
        help=(
            "Optional. If provided, per-line carton counts (CTN, column G) are read "
            "from the invoice's TOTAL CTNS column and matched by serial number."
        ),
    )
with col_b:
    usd_rate = st.number_input(
        "USD rate", min_value=0.0, value=95.30, step=0.01, format="%.2f",
        help="The USD→INR conversion rate applied to every line item.",
    )

if st.button("Convert to Excel", type="primary", disabled=uploaded is None):
    raw = uploaded.getvalue()
    invoice_raw = invoice_uploaded.getvalue() if invoice_uploaded is not None else None
    orchestrator = _orchestrator()

    supports_invoice = (
        "invoice_raw" in inspect.signature(orchestrator.convert).parameters
    )
    with st.spinner("Converting…"):
        if supports_invoice:
            result = orchestrator.convert(
                raw, uploaded.name, float(usd_rate), invoice_raw=invoice_raw
            )
        else:
            result = orchestrator.convert(raw, uploaded.name, float(usd_rate))

    if not result.ok:
        st.error(f"{result.error_code}: {result.message}")
    else:
        st.session_state["last_token"] = result.download_token
        st.session_state["last_usd_rate"] = float(usd_rate)
        st.session_state.pop("tally_map", None)  # reset mapping for a new BOE
        summary = result.summary
        if result.output_complete:
            st.success(f"Converted {summary.line_items_extracted} line items.")
        else:
            st.warning(
                f"Converted with an item-count mismatch: extracted "
                f"{summary.line_items_extracted}, BOE declared "
                f"{summary.declared_item_count}. Review before use."
            )

# Persisted download for Step 1 (survives reruns within the session).
_token = st.session_state.get("last_token")
if _token:
    wb_bytes = _orchestrator().get_download(_token)
    if wb_bytes:
        st.download_button(
            "⬇ Download CTN workbook (.xlsx)",
            data=wb_bytes,
            file_name="bill_of_entry.xlsx",
            mime=XLSX_MIME,
        )

st.divider()

# ===========================================================================
# STEP 2 — Map "AS PER TALLY NAME" via stored dropdown
# ===========================================================================
st.header("Step 2 · Map Tally stock names")
st.caption(
    "For each line, pick the exact Tally stock name (from your stored list) in "
    "the “As per Tally name” column, then download the updated Excel. Add new "
    "names in the sidebar first if they’re missing."
)

_computed = _orchestrator().get_computed(_token) if _token else None
if _computed is None:
    st.info("Convert a Bill of Entry in Step 1 to map its line items here.")
else:
    store = _get_store()
    from boe_converter.tally_store import StoreError

    # Company scope: the mapping dropdown lists only the selected company's names.
    company = st.selectbox(
        "Company (Tally)",
        _company_options(store, StoreError) if store is not None else COMPANIES,
        key="step2_company",
        help="The Tally company whose stock-name list drives the dropdown below.",
    )
    st.session_state["tally_company"] = company

    full = []
    if store is not None:
        try:
            full = store.list_stock_items_full(company)  # [(name, hs_code)]
        except StoreError as exc:
            st.error(str(exc))
    if not full:
        st.info(
            f"No stored stock names for **{company}** yet. Add them in "
            "“📇 Manage stored data → Stock names” (pick this company)."
        )

    # Dropdown labels show the HS code for reference, but only the NAME is used.
    def _label(name: str, hs: str) -> str:
        return f"{name}   ·   HS {hs}" if hs else name

    name_to_display = {name: _label(name, hs) for name, hs in full}
    display_to_name = {disp: name for name, disp in name_to_display.items()}
    stock_options = list(display_to_name.keys())

    # Pre-select from the current mapping (name -> display label) so choices survive edits.
    rows = _line_rows(_computed, st.session_state.get("tally_map", {}), name_to_display)

    edited = st.data_editor(
        rows,
        key=f"tally_editor_{company}",
        use_container_width=True,
        hide_index=True,
        disabled=["Sr", "Description", "HSN", "Qty", "Unit"],
        column_config={
            "As per Tally name": st.column_config.SelectboxColumn(
                "As per Tally name",
                help=(
                    f"Exact Tally stock name for {company} (HS code shown for "
                    "reference only; the name is what gets used)."
                ),
                options=stock_options,
                required=False,
            )
        },
    )

    # Rebuild the serial -> chosen-NAME mapping (strip the HS-code display label).
    mapping = {}
    for r in edited:
        display = r.get("As per Tally name")
        if display:
            name = display_to_name.get(display, display)
            try:
                mapping[int(r["Sr"])] = str(name)
            except (TypeError, ValueError):
                pass
    st.session_state["tally_map"] = mapping

    unmapped = sum(1 for r in edited if not r.get("As per Tally name"))
    if unmapped:
        st.caption(f"{unmapped} line(s) still without a Tally name.")

    if _token:
        wb_bytes = _orchestrator().get_download(_token)
        if wb_bytes:
            st.download_button(
                "⬇ Download Excel with Tally names",
                data=_write_tally_names(wb_bytes, mapping),
                file_name="bill_of_entry_tally.xlsx",
                mime=XLSX_MIME,
            )

st.divider()

# ===========================================================================
# STEP 3 — Excel -> Tally Purchase-voucher JSON
# ===========================================================================
st.header("Step 3 · Generate Tally JSON")
st.caption(
    "Builds a Purchase voucher (line items grouped by IGST rate). Buyer and "
    "seller details are taken from the Bill of Entry; override them from stored "
    "records if needed."
)

from boe_converter.excel_reader import ExcelReadError, read_workbook
from boe_converter.tally_exporter import (
    CompanyProfile,
    LedgerBook,
    SellerProfile,
    TallyExporter,
    company_profile_for,
    seller_profile_for,
    tally_date,
)


def _parse_tally_date(text) -> _dt.date | None:
    """A BOE date string as a ``date``, or ``None`` when unparseable."""
    stamp = tally_date(str(text) if text else None)
    if not stamp:
        return None
    try:
        return _dt.datetime.strptime(stamp, "%Y%m%d").date()
    except ValueError:
        return None

source = st.radio(
    "Excel source",
    ["Use the last conversion (with my Step 2 mapping)", "Upload an edited Excel"],
    index=0,
)

manual_doc = None
if source == "Upload an edited Excel":
    up = st.file_uploader("Edited CTN workbook (.xlsx)", type=["xlsx"], key="json_xlsx")
    if up is not None:
        try:
            manual_doc = read_workbook(up.getvalue())
        except ExcelReadError as exc:
            st.error(str(exc))


def _resolve_computed_for_json():
    """(ComputedDocument, usd_rate) from the chosen source, or (None, 0)."""
    if source == "Upload an edited Excel":
        if manual_doc is None:
            st.info("Upload an edited CTN workbook to continue.")
            return None, 0.0
        return manual_doc, manual_doc.header.usd_rate or st.session_state.get(
            "last_usd_rate", 0.0
        )
    if _computed is None:
        st.info("Convert a Bill of Entry in Step 1 (or upload an Excel above).")
        return None, 0.0
    mapping = st.session_state.get("tally_map", {})
    doc = _apply_name_overrides(_computed, mapping) if mapping else _computed
    return doc, st.session_state.get("last_usd_rate", _computed.header.usd_rate)


computed_for_json, rate = _resolve_computed_for_json()

# --- Buyer / seller override (defaults come FROM the BOE) ---
store = _get_store()
buyer_override = CompanyProfile()
seller_override = SellerProfile()
if computed_for_json is not None:
    hdr = computed_for_json.header

    def _rv_text(rv):
        if rv is None or getattr(rv, "is_missing", False):
            return ""
        p = getattr(rv, "parsed", None)
        return str(p) if isinstance(p, str) else (getattr(rv, "raw_text", "") or "")

    def _lookup(kind: str, *names):
        """First stored buyer/seller matching any of ``names`` (case-insensitive)."""
        if store is None:
            return None
        finder = store.find_buyer if kind == "buyer" else store.find_seller
        for name in names:
            name = (name or "").strip()
            if not name:
                continue
            try:
                rec = finder(name)
            except Exception:  # noqa: BLE001 - a lookup failure must not block export
                return None
            if rec:
                return rec
        return None

    def _auto_buyer() -> CompanyProfile:
        """Fill buyer identity the document itself cannot carry (gaps only)."""
        raw = hdr.company_name or ""
        stripped = raw[4:].strip() if raw[:4].upper() == "M/S " else raw
        return company_profile_for(hdr, _lookup("buyer", raw, stripped))

    def _auto_seller() -> SellerProfile:
        """Fill the supplier's country/address when the document omits them."""
        return seller_profile_for(hdr, _lookup("seller", _rv_text(hdr.party_name)))

    with st.expander("Buyer (importer) — from BOE, override if needed", expanded=False):
        buyer_names = []
        if store is not None:
            from boe_converter.tally_store import StoreError

            try:
                buyer_names = [b.name for b in store.list_buyers()]
            except StoreError as exc:
                st.error(str(exc))
        pick = st.selectbox("Use a stored buyer", ["(from BOE)", *buyer_names], key="pick_buyer")
        if pick != "(from BOE)" and store is not None:
            rec = store.find_buyer(pick)
            if rec:
                buyer_override = CompanyProfile(
                    name=rec.name or None,
                    gstin=rec.gstin or None,
                    state=rec.state or None,
                    pincode=rec.pincode or None,
                    address_lines=tuple(rec.address_lines) or None,
                    tax_unit=rec.tax_unit or None,
                    tally_name=rec.tally_name or None,
                )
        elif store is not None:
            buyer_override = _auto_buyer()
            if buyer_override != CompanyProfile():
                st.caption(
                    f"Matched the stored buyer “{hdr.company_name}” for the fields "
                    "this sheet does not carry."
                )
        st.write(
            {
                "Name": buyer_override.name or hdr.company_name,
                "GSTIN": buyer_override.gstin or _rv_text(hdr.buyer_gstin),
                "State": buyer_override.state or _rv_text(hdr.buyer_state),
                "Pincode": buyer_override.pincode or _rv_text(hdr.buyer_pincode),
                "Address": list(buyer_override.address_lines or [])
                or _rv_text(hdr.buyer_address),
            }
        )

    with st.expander("Seller (supplier) — from BOE, override if needed", expanded=False):
        seller_names = []
        if store is not None:
            from boe_converter.tally_store import StoreError

            try:
                seller_names = [s.name for s in store.list_sellers()]
            except StoreError as exc:
                st.error(str(exc))
        pick_s = st.selectbox("Use a stored seller", ["(from BOE)", *seller_names], key="pick_seller")
        if pick_s != "(from BOE)" and store is not None:
            rec = store.find_seller(pick_s)
            if rec:
                seller_override = SellerProfile(
                    name=rec.name or None,
                    country=rec.country or None,
                    address_lines=tuple(rec.address_lines) or None,
                )
        elif store is not None:
            seller_override = _auto_seller()
            if seller_override != SellerProfile():
                st.caption(
                    f"Matched the stored supplier “{_rv_text(hdr.party_name)}” for the "
                    "fields this sheet does not carry."
                )
        st.write(
            {
                "Name": seller_override.name or _rv_text(hdr.party_name),
                "Country": seller_override.country or _rv_text(hdr.seller_country),
                "Address": list(seller_override.address_lines or [])
                or _rv_text(hdr.seller_address),
            }
        )

# --- Ledger names: this company's real Tally ledgers ---
# Ledger names are hand-made inside each company's Tally and cannot be derived,
# so they are looked up per company. A name that is merely *derived* would create
# a duplicate ledger on import, so any that were derived are called out below.
ledger_book = LedgerBook()
if computed_for_json is not None and store is not None:
    from boe_converter.tally_store import StoreError

    try:
        ledger_book = LedgerBook.from_records(
            store.list_ledgers(st.session_state.get("tally_company", ""))
        )
    except StoreError as exc:
        st.error(str(exc))

# --- Cost centre: the consignment code that ties this purchase to its sales ---
# It appears nowhere on the Bill of Entry, so the parser cannot supply it. On the
# Excel path it comes from the sheet's "Details" cell; on the direct PDF path only
# the operator can. Without it the voucher used to go out allocating to a cost
# centre with no name.
cost_centre_input = ""
if computed_for_json is not None:
    cost_centre_input = st.text_input(
        "Consignment / cost centre",
        value=_rv_text(computed_for_json.header.details),
        placeholder="e.g. CO-04 CTN 1255",
        help="Tally cost centre for this consignment. The sales vouchers raised "
        "against the same consignment carry it too, which is what ties them "
        "together. Leave blank to import the voucher with no cost centre.",
        key="cost_centre",
    )

# --- Voucher date: a booking decision, not a fact on the document ---
voucher_date_str = None
if computed_for_json is not None:
    _be = _parse_tally_date(_rv_text(computed_for_json.header.be_date))
    picked = st.date_input(
        "Voucher date",
        value=_be or _dt.date.today(),
        help="The date the entry is booked under in Tally. Defaults to the Bill of "
        "Entry date; the supplier invoice keeps its own date on the reference line.",
        key="voucher_date",
    )
    if isinstance(picked, _dt.date):
        voucher_date_str = picked.strftime("%Y%m%d")

if st.button("Generate Tally JSON", type="primary", disabled=computed_for_json is None):
    exporter = TallyExporter(
        company=buyer_override, seller=seller_override, ledgers=ledger_book
    )
    document = exporter.build(
        computed_for_json, float(rate), voucher_date_str, cost_centre_input
    )
    payload = json.dumps(document, ensure_ascii=True, indent=1).encode("utf-8")

    # A blank identity field is not neutral: Tally fills it with the company's
    # own defaults on import, so a missing supplier country silently shows as
    # India and a missing state shows as no place of supply. Say so here rather
    # than letting a wrong bill be discovered in Tally.
    _voucher = document["tallymessage"][0]
    _blank = {
        "Country (supplier)": "countryofresidence",
        "Place of supply": "placeofsupply",
        "Ship-to state": "consigneestatename",
        "Company GSTIN": "cmpgstin",
    }
    _missing = [label for label, key in _blank.items() if not _voucher.get(key)]
    if _missing:
        st.warning(
            "**Tally will substitute its own defaults for: "
            + ", ".join(_missing)
            + ".** This Excel carries no buyer/seller identity — it was most "
            "likely downloaded before that was added. Re-convert the Bill of "
            "Entry in Step 1 and use the fresh workbook, or pick a stored "
            "buyer/seller above."
        )
    st.success("Tally Purchase-voucher JSON generated.")
    st.download_button(
        "⬇ Download Tally voucher JSON",
        data=payload,
        file_name="tally_purchase_voucher.json",
        mime="application/json",
    )
    if not cost_centre_input.strip():
        st.info(
            "No cost centre was given, so this voucher is imported without one. "
            "Sales vouchers for this consignment will not be tied to it."
        )
    derived = exporter.derived_ledger_names(computed_for_json)
    if derived:
        st.warning(
            "These ledger names were **derived** from the usual naming pattern "
            "because this company has none stored. If they do not match the "
            "ledgers in your Tally exactly, importing will create duplicates - "
            "save the real names under “📇 Manage stored data → Ledgers”.\n\n"
            + "\n".join(f"- `{name}`" for _kind, name in derived)
        )
    with st.expander("Ledgers used in this voucher"):
        st.table([{"Ledger": n} for n in exporter.required_ledger_names(computed_for_json)])
