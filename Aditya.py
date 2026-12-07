"""CA Office Automation Suite — EVERYTHING IN ONE FILE.

Run it with:

    pip install streamlit pandas openpyxl pdfplumber
    streamlit run ca-office-automation-suite-single.py

Office Wi-Fi (LAN) run:

    streamlit run ca-office-automation-suite-single.py --server.address 0.0.0.0 --server.port 8501

Then staff open http://<YOUR-IP>:8501 in a browser on the same Wi-Fi.
100% local — no external API calls, no data leaves this machine.
"""

import io
import re

import pandas as pd
import pdfplumber
import streamlit as st

NONE = "— None —"


# ---------------------------------------------------------------------------
# Shared helpers
# ---------------------------------------------------------------------------
def _to_excel_bytes(sheets: dict) -> bytes:
    """Write multiple DataFrames to one in-memory .xlsx file."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name, index=False)
    buffer.seek(0)
    return buffer.getvalue()


# ---------------------------------------------------------------------------
# 1. Home / Dashboard Overview
# ---------------------------------------------------------------------------
def render_home() -> None:
    st.title("🧾 CA Office Automation Suite")
    st.subheader("Daily office work, automated — right on your own computer.")
    st.markdown(
        "This suite brings together the four jobs a CA office does every day "
        "into one simple app. Upload a file, click a button, download the "
        "result. No internet, no uploads to any website, no data leaving "
        "this machine."
    )
    st.divider()

    col1, col2 = st.columns(2)

    with col1:
        st.markdown("### 📑 GST Reconciliation")
        st.markdown(
            "Compare **GSTR-2B** with your **Purchase Register** and find out "
            "in seconds what matches, what has a value difference, and what "
            "is missing on either side.\n\n"
            "**Needs:** two Excel files (GSTR-2B + Purchase Register)."
        )
        st.markdown("### 📄 Bulk PDF Invoice Extractor")
        st.markdown(
            "Upload many invoice PDFs at once. The tool reads Invoice No, "
            "Date, GSTIN and Total Amount from every file and combines them "
            "into one clean Excel sheet.\n\n"
            "**Needs:** one or more PDF invoice files."
        )

    with col2:
        st.markdown("### 🏦 Bank Statement Cleaner")
        st.markdown(
            "Turn a messy bank statement (PDF or Excel) into a clean, "
            "Tally-ready sheet — dates standardised, Debit and Credit "
            "separated, junk rows removed.\n\n"
            "**Needs:** a bank statement PDF or Excel file."
        )
        st.markdown("### 🔍 Audit & Anomaly Checker")
        st.markdown(
            "Scan a ledger for red flags: duplicate vouchers, cash payments "
            "above ₹10,000 (Section 40A(3)), and round-figure entries — "
            "and download an exception report.\n\n"
            "**Needs:** a ledger Excel file."
        )

    st.divider()
    st.markdown("### ▶️ How to use")
    st.markdown(
        "1. Pick a tool from the **sidebar menu** on the left.\n"
        "2. **Upload** the file(s) it asks for.\n"
        "3. **Map the columns** if asked (the app guesses the right ones for you).\n"
        "4. Click the **run / reconcile / extract** button.\n"
        "5. Check the summary on screen, then click **Download Excel** to save the result."
    )

    st.success(
        "🔒 **Privacy:** Everything runs 100% locally on this computer. "
        "No external API calls, no cloud uploads, no data leaves the office."
    )


# ---------------------------------------------------------------------------
# 2. GST Reconciliation — GSTR-2B vs Purchase Register
# ---------------------------------------------------------------------------
VALUE_TOLERANCE = 1.00


def _norm_invoice(value) -> str:
    """Normalise an invoice number for comparison."""
    if pd.isna(value):
        return ""
    text = str(value).strip().upper()
    return text.replace(" ", "").replace("-", "").replace("/", "")


def _norm_gstin(value) -> str:
    """Normalise a GSTIN for comparison."""
    if pd.isna(value):
        return ""
    return str(value).strip().upper()


def _read_excel(uploaded_file) -> pd.DataFrame | None:
    try:
        return pd.read_excel(uploaded_file)
    except Exception as exc:  # noqa: BLE001 - show any read failure to the user
        st.error(f"Could not read **{uploaded_file.name}**: {exc}")
        return None


def _gst_mapping_ui(label: str, df: pd.DataFrame, key: str) -> str | None:
    choice = st.selectbox(
        label,
        options=[NONE] + [str(c) for c in df.columns],
        key=key,
    )
    return None if choice == NONE else choice


def render_gst_reconciliation() -> None:
    st.title("📑 GST Reconciliation")
    st.markdown(
        "Compare **GSTR-2B** with your **Purchase Register**. Records are "
        "categorised as **Matched**, **Value Mismatch**, **Missing in GSTR-2B** "
        "or **Missing in Books**."
    )

    col_a, col_b = st.columns(2)
    with col_a:
        file_2b = st.file_uploader(
            "Upload GSTR-2B (Excel)", type=["xlsx", "xls"], key="gst_2b"
        )
    with col_b:
        file_books = st.file_uploader(
            "Upload Purchase Register (Excel)", type=["xlsx", "xls"], key="gst_books"
        )

    if not file_2b or not file_books:
        st.info("👆 Upload both files to continue.")
        return

    df_2b = _read_excel(file_2b)
    df_books = _read_excel(file_books)
    if df_2b is None or df_books is None:
        return
    if df_2b.empty or df_books.empty:
        st.error("One of the uploaded files is empty.")
        return

    st.subheader("Preview")
    p1, p2 = st.columns(2)
    with p1:
        st.caption(f"GSTR-2B — {len(df_2b)} rows")
        st.dataframe(df_2b.head(5), use_container_width=True)
    with p2:
        st.caption(f"Purchase Register — {len(df_books)} rows")
        st.dataframe(df_books.head(5), use_container_width=True)

    st.subheader("Column mapping")
    st.markdown("Select which column holds each field in each file.")

    m1, m2 = st.columns(2)
    with m1:
        st.markdown("**GSTR-2B**")
        gstin_2b = _gst_mapping_ui("GSTIN", df_2b, "map_2b_gstin")
        inv_2b = _gst_mapping_ui("Invoice Number", df_2b, "map_2b_inv")
        date_2b = _gst_mapping_ui("Invoice Date", df_2b, "map_2b_date")
        tax_2b = _gst_mapping_ui("Taxable Value", df_2b, "map_2b_tax")
        amt_2b = _gst_mapping_ui("Tax Amount (optional)", df_2b, "map_2b_amt")
    with m2:
        st.markdown("**Purchase Register**")
        gstin_bk = _gst_mapping_ui("GSTIN", df_books, "map_bk_gstin")
        inv_bk = _gst_mapping_ui("Invoice Number", df_books, "map_bk_inv")
        date_bk = _gst_mapping_ui("Invoice Date", df_books, "map_bk_date")
        tax_bk = _gst_mapping_ui("Taxable Value", df_books, "map_bk_tax")
        amt_bk = _gst_mapping_ui("Tax Amount (optional)", df_books, "map_bk_amt")

    if st.button("🔄 Reconcile", type="primary"):
        if not gstin_2b or not inv_2b or not gstin_bk or not inv_bk:
            st.error(
                "GSTIN and Invoice Number must be mapped in **both** files "
                "before reconciling."
            )
            return

        work_2b = df_2b.copy()
        work_bk = df_books.copy()
        work_2b["_gstin"] = work_2b[gstin_2b].map(_norm_gstin)
        work_2b["_inv"] = work_2b[inv_2b].map(_norm_invoice)
        work_bk["_gstin"] = work_bk[gstin_bk].map(_norm_gstin)
        work_bk["_inv"] = work_bk[inv_bk].map(_norm_invoice)

        # Drop rows with no usable key — they cannot be matched.
        work_2b = work_2b[(work_2b["_gstin"] != "") & (work_2b["_inv"] != "")]
        work_bk = work_bk[(work_bk["_gstin"] != "") & (work_bk["_inv"] != "")]

        merged = work_2b.merge(
            work_bk,
            on=["_gstin", "_inv"],
            how="outer",
            suffixes=("_2b", "_books"),
            indicator=True,
        )

        both = merged[merged["_merge"] == "both"].copy()
        only_2b = merged[merged["_merge"] == "left_only"].copy()
        only_books = merged[merged["_merge"] == "right_only"].copy()

        # Value comparison (only when Taxable Value is mapped in both files).
        if tax_2b and tax_bk:
            val_2b = pd.to_numeric(both[f"{tax_2b}_2b"], errors="coerce").fillna(0)
            val_bk = pd.to_numeric(both[f"{tax_bk}_books"], errors="coerce").fillna(0)
            both["Value Difference"] = (val_bk - val_2b).round(2)
            matched = both[both["Value Difference"].abs() <= VALUE_TOLERANCE].copy()
            mismatch = both[both["Value Difference"].abs() > VALUE_TOLERANCE].copy()
        else:
            both["Value Difference"] = 0.0
            matched = both.copy()
            mismatch = both.iloc[0:0].copy()

        st.session_state["gst_results"] = {
            "matched": matched,
            "mismatch": mismatch,
            "missing_2b": only_books,
            "missing_books": only_2b,
            "total_2b": len(work_2b),
            "total_books": len(work_bk),
            "tax_col_books": tax_bk,
        }
        st.success("Reconciliation complete.")

    results = st.session_state.get("gst_results")
    if not results:
        return

    matched = results["matched"]
    mismatch = results["mismatch"]
    missing_2b = results["missing_2b"]
    missing_books = results["missing_books"]

    st.subheader("Summary")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("✅ Matched", len(matched))
    c2.metric("⚠️ Value Mismatch", len(mismatch))
    c3.metric("❌ Missing in GSTR-2B", len(missing_2b))
    c4.metric("❌ Missing in Books", len(missing_books))

    tax_col = results["tax_col_books"]
    if tax_col and f"{tax_col}_books" in matched.columns:
        total_matched_value = pd.to_numeric(
            matched[f"{tax_col}_books"], errors="coerce"
        ).fillna(0).sum()
        st.metric("Matched Taxable Value (Books)", f"₹{total_matched_value:,.2f}")

    tab1, tab2, tab3, tab4 = st.tabs(
        ["Matched", "Value Mismatch", "Missing in GSTR-2B", "Missing in Books"]
    )
    with tab1:
        st.dataframe(matched, use_container_width=True)
    with tab2:
        st.dataframe(mismatch, use_container_width=True)
    with tab3:
        st.dataframe(missing_2b, use_container_width=True)
    with tab4:
        st.dataframe(missing_books, use_container_width=True)

    summary = pd.DataFrame(
        {
            "Category": [
                "Matched",
                "Value Mismatch",
                "Missing in GSTR-2B",
                "Missing in Books",
                "Total in GSTR-2B",
                "Total in Purchase Register",
            ],
            "Count": [
                len(matched),
                len(mismatch),
                len(missing_2b),
                len(missing_books),
                results["total_2b"],
                results["total_books"],
            ],
        }
    )

    excel_bytes = _to_excel_bytes(
        {
            "Summary": summary,
            "Matched": matched,
            "Value Mismatch": mismatch,
            "Missing in GSTR-2B": missing_2b,
            "Missing in Books": missing_books,
        }
    )
    st.download_button(
        "⬇️ Download Reconciliation Report (Excel)",
        data=excel_bytes,
        file_name="GST_Reconciliation_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )


# ---------------------------------------------------------------------------
# 3. Bulk PDF Invoice Extractor
# ---------------------------------------------------------------------------
INV_NO_RE = re.compile(
    r"(?:Invoice\s*No\.?|Inv\.?\s*No\.?|Bill\s*No\.?|Invoice\s*#)"
    r"\s*[:\-]?\s*([A-Za-z0-9][A-Za-z0-9\-/]{1,30})",
    re.IGNORECASE,
)
DATE_RE = re.compile(
    r"(\d{1,2}[-/]\d{1,2}[-/]\d{2,4}"
    r"|\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{2,4})",
    re.IGNORECASE,
)
GSTIN_RE = re.compile(r"\b\d{2}[A-Z]{5}\d{4}[A-Z]\dZ\d\b")
TOTAL_RE = re.compile(
    r"(?:Grand\s*Total|Total\s*Amount|Amount\s*Payable|Net\s*Amount|\bTotal\b)"
    r"\s*[:\-]?\s*(?:Rs\.?|INR)?\s*([\d,]+\.\d{2}|[\d,]+)",
    re.IGNORECASE,
)


def _parse_amount(raw: str | None) -> float | None:
    if not raw:
        return None
    try:
        return float(raw.replace(",", "").strip())
    except ValueError:
        return None


def _extract_fields(text: str) -> dict:
    """Parse invoice fields from raw text; missing fields stay blank."""
    inv_match = INV_NO_RE.search(text)
    date_match = DATE_RE.search(text)
    gstin_match = GSTIN_RE.search(text)
    total_match = TOTAL_RE.search(text)
    return {
        "Invoice No": inv_match.group(1) if inv_match else "",
        "Date": date_match.group(1) if date_match else "",
        "GSTIN": gstin_match.group(0) if gstin_match else "",
        "Total Amount": _parse_amount(total_match.group(1)) if total_match else None,
    }


def render_pdf_extractor() -> None:
    st.title("📄 Bulk PDF Invoice Extractor")
    st.markdown(
        "Upload multiple invoice PDFs at once. Invoice No, Date, GSTIN and "
        "Total Amount are extracted from each file and combined into one "
        "clean Excel sheet."
    )

    files = st.file_uploader(
        "Upload invoice PDFs",
        type=["pdf"],
        accept_multiple_files=True,
        key="pdf_extractor",
    )

    if not files:
        st.info("👆 Upload one or more PDF invoices to begin.")
        return

    if st.button("🔍 Extract All Invoices", type="primary"):
        rows = []
        progress = st.progress(0, text="Reading PDFs…")
        for i, uploaded in enumerate(files):
            try:
                with pdfplumber.open(uploaded) as pdf:
                    pages = len(pdf.pages)
                    text = "\n".join(
                        (page.extract_text() or "") for page in pdf.pages
                    )
            except Exception as exc:  # noqa: BLE001 - per-file failure must not stop the batch
                st.warning(f"Could not read **{uploaded.name}**: {exc}")
                continue

            fields = _extract_fields(text)
            rows.append(
                {
                    "File Name": uploaded.name,
                    "Invoice No": fields["Invoice No"],
                    "Date": fields["Date"],
                    "GSTIN": fields["GSTIN"],
                    "Total Amount": fields["Total Amount"],
                    "Pages": pages,
                }
            )
            progress.progress((i + 1) / len(files), text=f"Processed {i + 1}/{len(files)} files…")
        progress.empty()

        st.session_state["pdf_results"] = pd.DataFrame(
            rows,
            columns=[
                "File Name",
                "Invoice No",
                "Date",
                "GSTIN",
                "Total Amount",
                "Pages",
            ],
        )
        st.success(f"Done — {len(rows)} file(s) processed.")

    df = st.session_state.get("pdf_results")
    if df is None or df.empty:
        return

    st.subheader("Extracted data")
    st.dataframe(df, use_container_width=True)

    st.subheader("Field coverage")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Invoice No found", int((df["Invoice No"] != "").sum()))
    c2.metric("Date found", int((df["Date"] != "").sum()))
    c3.metric("GSTIN found", int((df["GSTIN"] != "").sum()))
    c4.metric("Total found", int(df["Total Amount"].notna().sum()))
    st.caption(
        f"Out of {len(df)} file(s). Blank cells mean that field could not be "
        "found in that PDF — check the file and re-upload if needed."
    )

    st.download_button(
        "⬇️ Download Extracted Invoices (Excel)",
        data=_to_excel_bytes({"Invoices": df}),
        file_name="Extracted_Invoices.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )


# ---------------------------------------------------------------------------
# 4. Bank Statement Cleaner
# ---------------------------------------------------------------------------
def _find_column(columns, *keywords: str) -> str | None:
    """Return the first column whose name contains any keyword."""
    lowered = {str(c).lower(): c for c in columns}
    for keyword in keywords:
        for name_lower, original in lowered.items():
            if keyword in name_lower:
                return original
    return None


def _read_pdf_tables(uploaded_file) -> pd.DataFrame | None:
    frames = []
    try:
        with pdfplumber.open(uploaded_file) as pdf:
            for page in pdf.pages:
                for table in page.extract_tables() or []:
                    if len(table) < 2:
                        continue
                    header = [str(c).strip() if c else "" for c in table[0]]
                    # Use the first row as header only if it looks like one.
                    if any(h and not h.replace(".", "").replace(",", "").isdigit() for h in header):
                        frames.append(pd.DataFrame(table[1:], columns=header))
                    else:
                        frames.append(pd.DataFrame(table))
    except Exception as exc:  # noqa: BLE001 - show read failure to the user
        st.error(f"Could not read **{uploaded_file.name}**: {exc}")
        return None
    if not frames:
        st.error("No tables found in this PDF. Try the Excel version of the statement.")
        return None
    return pd.concat(frames, ignore_index=True)


def _clean_statement(raw: pd.DataFrame) -> pd.DataFrame:
    df = raw.copy()
    # 1. Drop fully-empty rows and junk rows (repeated headers / all blank).
    df = df.dropna(how="all")
    df = df[~df.astype(str).apply(lambda r: r.str.strip().str.lower()).eq("nan").all(axis=1)]

    # 2. Detect columns by name.
    date_col = _find_column(df.columns, "date", "txn date", "transaction date")
    narr_col = _find_column(
        df.columns, "particular", "narration", "description", "details", "remark"
    )
    debit_col = _find_column(df.columns, "debit", "withdrawal", "dr")
    credit_col = _find_column(df.columns, "credit", "deposit", "cr")
    balance_col = _find_column(df.columns, "balance")
    amount_col = _find_column(df.columns, "amount")

    if date_col is None:
        # Fall back: first column is usually the date.
        date_col = df.columns[0]

    # 3. Standardise dates (dd-mm-yyyy).
    dates = pd.to_datetime(df[date_col], dayfirst=True, errors="coerce")
    df["_date"] = dates

    # 4. Build Debit / Credit.
    debit = pd.Series(0.0, index=df.index)
    credit = pd.Series(0.0, index=df.index)
    if debit_col is not None:
        debit = pd.to_numeric(df[debit_col], errors="coerce").fillna(0)
    if credit_col is not None:
        credit = pd.to_numeric(df[credit_col], errors="coerce").fillna(0)
    if debit_col is None and credit_col is None and amount_col is not None:
        amounts = pd.to_numeric(df[amount_col], errors="coerce").fillna(0)
        debit = amounts.where(amounts < 0, 0).abs()
        credit = amounts.where(amounts > 0, 0)

    balance = (
        pd.to_numeric(df[balance_col], errors="coerce")
        if balance_col is not None
        else pd.Series(pd.NA, index=df.index)
    )

    particulars = df[narr_col] if narr_col is not None else pd.Series("", index=df.index)

    clean = pd.DataFrame(
        {
            "Date": dates,
            "Particulars": particulars.astype(str).str.strip(),
            "Debit": debit.round(2),
            "Credit": credit.round(2),
            "Balance": balance,
        }
    )

    # 5. Drop rows with neither a date nor an amount, then sort by date.
    has_amount = (clean["Debit"].fillna(0) != 0) | (clean["Credit"].fillna(0) != 0)
    clean = clean[clean["Date"].notna() | has_amount]
    clean = clean.sort_values("Date", kind="stable").reset_index(drop=True)
    clean["Date"] = clean["Date"].dt.strftime("%d-%m-%Y")
    clean["Balance"] = pd.to_numeric(clean["Balance"], errors="coerce")
    return clean


def render_bank_cleaner() -> None:
    st.title("🏦 Bank Statement Cleaner")
    st.markdown(
        "Upload a bank statement as **PDF or Excel**. Empty rows and junk "
        "are removed, dates are standardised, Debit and Credit are separated, "
        "and the result is ready to import into Tally."
    )

    uploaded = st.file_uploader(
        "Upload bank statement", type=["pdf", "xlsx", "xls"], key="bank_stmt"
    )
    if not uploaded:
        st.info("👆 Upload a bank statement to begin.")
        return

    if uploaded.name.lower().endswith(".pdf"):
        raw = _read_pdf_tables(uploaded)
    else:
        try:
            raw = pd.read_excel(uploaded)
        except Exception as exc:  # noqa: BLE001
            st.error(f"Could not read **{uploaded.name}**: {exc}")
            return

    if raw is None or raw.empty:
        st.error("No usable data found in this file.")
        return

    if st.button("🧹 Clean Statement", type="primary"):
        clean = _clean_statement(raw)
        st.session_state["bank_results"] = {
            "rows_before": len(raw),
            "rows_after": len(clean),
            "clean": clean,
        }
        st.success("Statement cleaned.")

    results = st.session_state.get("bank_results")
    if not results:
        st.caption(f"Uploaded file has {len(raw)} rows (before cleaning).")
        return

    clean = results["clean"]
    st.subheader("Summary")
    c1, c2, c3 = st.columns(3)
    c1.metric("Rows before cleaning", results["rows_before"])
    c2.metric("Rows after cleaning", results["rows_after"])
    c3.metric(
        "Rows removed",
        results["rows_before"] - results["rows_after"],
    )

    st.subheader("Cleaned statement (Tally-ready)")
    st.dataframe(clean, use_container_width=True)

    st.download_button(
        "⬇️ Download Tally-Ready Excel",
        data=_to_excel_bytes({"Cleaned Statement": clean}),
        file_name="Cleaned_Bank_Statement.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )


# ---------------------------------------------------------------------------
# 5. Audit & Anomaly Checker
# ---------------------------------------------------------------------------
CASH_LIMIT = 10_000  # Section 40A(3): cash payments above ₹10,000


def _guess_column(columns, *keywords: str) -> str | None:
    """Pick the first column whose name contains any keyword."""
    for keyword in keywords:
        for col in columns:
            if keyword in str(col).lower():
                return col
    return None


def _audit_mapping_ui(label: str, df: pd.DataFrame, key: str, *guesses: str) -> str | None:
    options = [NONE] + [str(c) for c in df.columns]
    guessed = _guess_column(df.columns, *guesses)
    index = options.index(str(guessed)) if guessed is not None else 0
    choice = st.selectbox(label, options=options, index=index, key=key)
    return None if choice == NONE else choice


def render_audit_checker() -> None:
    st.title("🔍 Audit & Anomaly Checker")
    st.markdown(
        "Upload a ledger and the tool flags three red flags automatically:\n"
        "- **(a)** Duplicate invoice / voucher entries\n"
        "- **(b)** Cash transactions above **₹10,000** (Section 40A(3))\n"
        "- **(c)** Round-figure entries (amounts ending in 000)"
    )

    uploaded = st.file_uploader(
        "Upload ledger (Excel)", type=["xlsx", "xls"], key="audit_ledger"
    )
    if not uploaded:
        st.info("👆 Upload a ledger file to begin.")
        return

    try:
        df = pd.read_excel(uploaded)
    except Exception as exc:  # noqa: BLE001
        st.error(f"Could not read **{uploaded.name}**: {exc}")
        return
    if df.empty:
        st.error("The uploaded file is empty.")
        return

    st.caption(f"Ledger loaded — {len(df)} rows, {len(df.columns)} columns.")
    st.dataframe(df.head(5), use_container_width=True)

    st.subheader("Column mapping")
    inv_col = _audit_mapping_ui(
        "Voucher / Invoice No", df, "audit_inv", "voucher", "invoice", "bill", "vch"
    )
    date_col = _audit_mapping_ui("Date", df, "audit_date", "date")
    narr_col = _audit_mapping_ui(
        "Particulars / Narration", df, "audit_narr", "particular", "narration", "description"
    )
    amt_col = _audit_mapping_ui("Amount", df, "audit_amt", "amount", "debit", "total")
    mode_col = _audit_mapping_ui(
        "Payment Mode (cash / bank)", df, "audit_mode", "mode", "payment", "cash", "type"
    )

    if st.button("🔍 Run Audit", type="primary"):
        if not inv_col or not amt_col:
            st.error(
                "Voucher / Invoice No and Amount must be mapped before running the audit."
            )
            return

        work = df.copy()
        work["_amount"] = pd.to_numeric(work[amt_col], errors="coerce").fillna(0)

        # (a) Duplicates — keep every row that shares an invoice/voucher no.
        duplicates = work[work.duplicated(subset=[inv_col], keep=False)].copy()
        duplicates = duplicates.sort_values(inv_col)

        # (b) Cash above ₹10,000 — Section 40A(3).
        if mode_col:
            is_cash = (
                work[mode_col].astype(str).str.contains("cash", case=False, na=False)
            )
        else:
            is_cash = pd.Series(False, index=work.index)
        cash_over = work[is_cash & (work["_amount"] > CASH_LIMIT)].copy()

        # (c) Round figures — amount is a non-zero multiple of 1000.
        round_fig = work[
            (work["_amount"] != 0) & ((work["_amount"] % 1000) == 0)
        ].copy()

        st.session_state["audit_results"] = {
            "duplicates": duplicates.drop(columns=["_amount"]),
            "cash_over": cash_over.drop(columns=["_amount"]),
            "round_fig": round_fig.drop(columns=["_amount"]),
        }
        st.success("Audit complete.")

    results = st.session_state.get("audit_results")
    if not results:
        return

    duplicates = results["duplicates"]
    cash_over = results["cash_over"]
    round_fig = results["round_fig"]

    st.subheader("Summary")
    c1, c2, c3 = st.columns(3)
    c1.metric("🔁 Duplicate entries", len(duplicates))
    c2.metric("💵 Cash over ₹10,000", len(cash_over))
    c3.metric("⭕ Round-figure entries", len(round_fig))

    tab1, tab2, tab3 = st.tabs(
        ["Duplicates", "Cash Over ₹10,000", "Round Figures"]
    )
    with tab1:
        st.markdown("Rows sharing the same Voucher / Invoice No.")
        st.dataframe(duplicates, use_container_width=True)
    with tab2:
        st.markdown("Cash payments above ₹10,000 — Section 40A(3) check.")
        st.dataframe(cash_over, use_container_width=True)
    with tab3:
        st.markdown("Amounts that are exact multiples of ₹1,000.")
        st.dataframe(round_fig, use_container_width=True)

    summary = pd.DataFrame(
        {
            "Check": [
                "Duplicate invoice/voucher entries",
                "Cash transactions over Rs 10,000 (Section 40A(3))",
                "Round-figure entries (multiples of Rs 1,000)",
            ],
            "Exceptions Found": [len(duplicates), len(cash_over), len(round_fig)],
        }
    )

    st.download_button(
        "⬇️ Download Audit Exception Report (Excel)",
        data=_to_excel_bytes(
            {
                "Summary": summary,
                "Duplicates": duplicates,
                "Cash Over 10000": cash_over,
                "Round Figures": round_fig,
            }
        ),
        file_name="Audit_Exception_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )


# ---------------------------------------------------------------------------
# Main app — sidebar navigation
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="CA Office Automation Suite",
    page_icon="🧾",
    layout="wide",
    initial_sidebar_state="expanded",
)

MENU = {
    "🏠 Home": render_home,
    "📑 GST Reconciliation": render_gst_reconciliation,
    "📄 Bulk PDF Invoice Extractor": render_pdf_extractor,
    "🏦 Bank Statement Cleaner": render_bank_cleaner,
    "🔍 Audit & Anomaly Checker": render_audit_checker,
}


def main() -> None:
    st.sidebar.title("🧾 CA Office Automation Suite")
    st.sidebar.caption("100% local • No data leaves this machine")
    st.sidebar.divider()

    choice = st.sidebar.radio(
        "Navigate",
        list(MENU.keys()),
        label_visibility="collapsed",
    )

    st.sidebar.divider()
    st.sidebar.info(
        "All processing happens on this office computer. "
        "Uploaded files are never sent to any server or cloud service."
    )
    st.sidebar.caption("Version 1.0 • Built with Streamlit + pandas")

    MENU[choice]()


if __name__ == "__main__":
    main()
