    """
    KKC & Associates LLP — Expenses Ledger Scrutiny Tool
    Parses Tally-exported expense ledger Excel files and performs comprehensive audit scrutiny.
    """

    import streamlit as st
    import pandas as pd
    import numpy as np
    import re
    import io
    import math
    from datetime import datetime, date, timedelta
    from collections import Counter
    from typing import Optional, Dict, List, Tuple
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
    from openpyxl.utils import get_column_letter
    import plotly.express as px
    import plotly.graph_objects as go

    # ═══════════════════════════════════════════════════════════════════════════════
    # SECTION 1: PAGE CONFIG & KKC BRANDING
    # ═══════════════════════════════════════════════════════════════════════════════

    st.set_page_config(
        page_title="KKC — Expenses Ledger Scrutiny",
        page_icon="📊",
        layout="wide",
        initial_sidebar_state="expanded",
    )

    KKC_GREEN = "#7CB542"
    KKC_GREEN_DARK = "#5A8F2F"
    KKC_GREY = "#808285"
    KKC_LIGHT_BG = "#F8FAF5"
    KKC_WHITE = "#FFFFFF"
    KKC_RED = "#E74C3C"
    KKC_AMBER = "#F39C12"
    KKC_BLUE = "#3498DB"

    KKC_CSS = f"""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Source+Sans+Pro:wght@300;400;600;700&display=swap');
    html, body, [class*="css"] {{
        font-family: 'Source Sans Pro', sans-serif;
    }}
    .kkc-header {{
        background: linear-gradient(135deg, {KKC_GREEN} 0%, {KKC_GREEN_DARK} 100%);
        color: white; padding: 1.5rem 2rem; border-radius: 10px;
        margin-bottom: 1.5rem; text-align: center;
    }}
    .kkc-header h1 {{ color: white; margin: 0; font-size: 1.8rem; font-weight: 700; }}
    .kkc-header p {{ color: rgba(255,255,255,0.9); margin: 0.3rem 0 0 0; font-size: 1rem; }}
    .kkc-card {{
        background: white; border-radius: 10px; padding: 1.2rem;
        box-shadow: 0 2px 8px rgba(0,0,0,0.08); border-left: 4px solid {KKC_GREEN};
        margin-bottom: 1rem;
    }}
    .kkc-metric {{
        text-align: center; padding: 1rem;
        background: white; border-radius: 8px;
        box-shadow: 0 1px 4px rgba(0,0,0,0.06);
    }}
    .kkc-metric .value {{
        font-size: 1.6rem; font-weight: 700; color: {KKC_GREEN_DARK};
    }}
    .kkc-metric .label {{
        font-size: 0.8rem; color: {KKC_GREY}; text-transform: uppercase;
        letter-spacing: 0.5px; margin-top: 0.2rem;
    }}
    .flag-high {{ background: #FDEDEC; border-left: 4px solid {KKC_RED}; padding: 0.8rem; border-radius: 6px; margin-bottom: 0.5rem; }}
    .flag-medium {{ background: #FEF9E7; border-left: 4px solid {KKC_AMBER}; padding: 0.8rem; border-radius: 6px; margin-bottom: 0.5rem; }}
    .flag-low {{ background: #EBF5FB; border-left: 4px solid {KKC_BLUE}; padding: 0.8rem; border-radius: 6px; margin-bottom: 0.5rem; }}
    .badge {{
        display: inline-block; padding: 0.15rem 0.6rem; border-radius: 12px;
        font-size: 0.75rem; font-weight: 600; color: white;
    }}
    .badge-red {{ background: {KKC_RED}; }}
    .badge-amber {{ background: {KKC_AMBER}; }}
    .badge-blue {{ background: {KKC_BLUE}; }}
    .badge-green {{ background: {KKC_GREEN}; }}
    div[data-testid="stSidebar"] {{
        background: linear-gradient(180deg, #f0f5eb 0%, #ffffff 100%);
    }}
    </style>
    """
    st.markdown(KKC_CSS, unsafe_allow_html=True)


    # ═══════════════════════════════════════════════════════════════════════════════
    # SECTION 2: CONSTANTS
    # ═══════════════════════════════════════════════════════════════════════════════

    TDS_RATE_MAP = {
        "TDS ON RENT":                  {"section": "194-I",  "rate": 0.10},
        "TDS ON PROF. & TECH. FEES":    {"section": "194-J",  "rate": 0.10},
        "TDS ON PROF & TECH FEES":      {"section": "194-J",  "rate": 0.10},
        "TDS ON PROFESSIONAL FEES":     {"section": "194-J",  "rate": 0.10},
        "TDS ON CONTRACTORS":           {"section": "194-C",  "rate": 0.02, "rate_individual": 0.01},
        "TDS CONT":                     {"section": "194-C",  "rate": 0.02, "rate_individual": 0.01},
        "TDS ON CONTRACT":              {"section": "194-C",  "rate": 0.02, "rate_individual": 0.01},
        "TDS ON PURCHASE OF GOODS":     {"section": "194-Q",  "rate": 0.001},
        "TDS ON COMMISSION":            {"section": "194-H",  "rate": 0.05},
        "TDS ON INSURANCE COMMISSION":  {"section": "194-D",  "rate": 0.05},
    }

    PROVISION_KEYWORDS = ["PROVISION", "PROV FOR", "ACCRUAL", "ACCRUED", "PAYABLE"]

    FY_MONTH_ORDER = [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3]
    FY_MONTH_LABELS = ["Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec", "Jan", "Feb", "Mar"]

    BENFORD_EXPECTED = {1: 0.301, 2: 0.176, 3: 0.125, 4: 0.097, 5: 0.079,
                        6: 0.067, 7: 0.058, 8: 0.051, 9: 0.046}


    # ═══════════════════════════════════════════════════════════════════════════════
    # SECTION 3: TALLY PARSER ENGINE
    # ═══════════════════════════════════════════════════════════════════════════════

    def parse_amount(s):
        """Parse a numeric string like '1,00,000.50' into float."""
        if s is None:
            return 0.0
        if isinstance(s, (int, float)):
            return float(s)
        s = str(s).replace(",", "").strip()
        try:
            return float(s)
        except (ValueError, TypeError):
            return 0.0


    def parse_narration(narration: str) -> dict:
        """Extract structured fields from a Tally narration string."""
        result = {
            "gstin": None,
            "pan": None,
            "expense_heads": [],
            "sgst": 0.0,
            "cgst": 0.0,
            "igst": 0.0,
            "tds_section": None,
            "tds_amount": 0.0,
            "tds_base_amount": 0.0,
            "invoice_no": None,
            "cost_centre_code": None,
            "cost_centre_name": None,
            "cost_centre_parent": None,
            "description": None,
        }
        if not narration or not isinstance(narration, str):
            return result

        narration = narration.strip()

        # GSTIN (15 chars)
        gstin_match = re.match(r'^(\d{2}[A-Z]{5}\d{4}[A-Z]\d[A-Z\d]{2})-', narration)
        if gstin_match:
            result["gstin"] = gstin_match.group(1)

        # PAN (10 chars) — when no GSTIN
        if not result["gstin"]:
            pan_match = re.match(r'^([A-Z]{5}\d{4}[A-Z])-', narration)
            if pan_match:
                result["pan"] = pan_match.group(1)

        # Expense heads: [HEAD_NAME amount]
        head_pattern = re.findall(
            r'\[([A-Za-z][A-Za-z &.\-/\'()]+?)\s+([\d,.]+)\]', narration
        )
        gst_tds_keys = {"SGST", "CGST", "IGST", "TDS"}
        for head_name, head_amt in head_pattern:
            name_upper = head_name.strip().upper()
            if any(name_upper.startswith(k) for k in gst_tds_keys):
                continue
            result["expense_heads"].append((head_name.strip(), parse_amount(head_amt)))

        # SGST, CGST, IGST
        sgst_match = re.search(r'\[SGST\s+([\d,.]+)\]', narration, re.IGNORECASE)
        if sgst_match:
            result["sgst"] = parse_amount(sgst_match.group(1))

        cgst_match = re.search(r'\[CGST\s+([\d,.]+)\]', narration, re.IGNORECASE)
        if cgst_match:
            result["cgst"] = parse_amount(cgst_match.group(1))

        igst_match = re.search(r'\[IGST\s+([\d,.]+)\]', narration, re.IGNORECASE)
        if igst_match:
            result["igst"] = parse_amount(igst_match.group(1))

        # TDS: [TDS ON RENT 10000] or [TDS ON PROF. & TECH. FEES 1000] etc.
        tds_pattern = re.findall(r'\[(TDS[A-Z &.\-]+?)\s+([\d,.]+)\]', narration, re.IGNORECASE)
        for tds_name, tds_amt in tds_pattern:
            name_clean = tds_name.strip().upper()
            amt = parse_amount(tds_amt)
            # Distinguish TDS section entry from TDS base amount
            # [TDS ON 20000] at the end = base amount; [TDS ON RENT 10000] = TDS deducted
            if re.match(r'^TDS\s+ON\s*$', name_clean):
                result["tds_base_amount"] = amt
            else:
                result["tds_section"] = name_clean
                result["tds_amount"] = amt

        # Also check trailing [TDS ON base_amt] pattern
        trailing_tds = re.search(r'\[TDS ON\s+([\d,.]+)\]\s*$', narration, re.IGNORECASE)
        if trailing_tds:
            result["tds_base_amount"] = parse_amount(trailing_tds.group(1))

        # Invoice number
        inv_match = re.search(r'\[NO\.(.*?)\]', narration)
        if inv_match:
            result["invoice_no"] = inv_match.group(1).strip()
        else:
            inv_match2 = re.search(r'INVOICE\s+NO\.\s*(\S+)', narration, re.IGNORECASE)
            if inv_match2:
                result["invoice_no"] = inv_match2.group(1).strip()

        # Cost centre: |CODE||NAME||PARENT|
        cc_match = re.search(r'\|([A-Z0-9]+)\|\|([^|]+)\|\|([^|]+)\|', narration)
        if cc_match:
            result["cost_centre_code"] = cc_match.group(1).strip()
            result["cost_centre_name"] = cc_match.group(2).strip()
            result["cost_centre_parent"] = cc_match.group(3).strip()

        # Description — text between TWDS and first [ or |
        desc_match = re.search(r'TWDS\s*(?:\[.*?\]\s*)*\[?(.*?)(?:\[|$)', narration)
        if desc_match:
            desc = desc_match.group(1).strip()
            if len(desc) > 5:
                result["description"] = desc

        return result


    def parse_tally_sheet(ws) -> Tuple[dict, pd.DataFrame]:
        """Parse a single Tally-exported worksheet into metadata dict and transaction DataFrame."""
        metadata = {
            "company_name": None,
            "ledger_name": None,
            "period": None,
        }

        # Extract metadata from header rows
        for row_idx in range(1, min(10, ws.max_row + 1)):
            cell_a = ws.cell(row=row_idx, column=1).value
            if cell_a and isinstance(cell_a, str):
                cell_a_clean = cell_a.strip()
                if row_idx <= 2 and not metadata["company_name"]:
                    metadata["company_name"] = cell_a_clean
                if "to" in cell_a_clean.lower() and "-" in cell_a_clean:
                    metadata["period"] = cell_a_clean

        # Ledger name from sheet name or row 5
        cell_r5 = ws.cell(row=5, column=1).value
        if cell_r5 and isinstance(cell_r5, str) and cell_r5.strip():
            metadata["ledger_name"] = cell_r5.strip()
        else:
            metadata["ledger_name"] = ws.title

        # Detect footer — scan from bottom
        max_row = ws.max_row
        footer_start = max_row + 1  # default: no footer
        for r in range(max_row, max(max_row - 5, 0), -1):
            cell_c = ws.cell(row=r, column=3).value
            if cell_c and isinstance(cell_c, str) and "closing balance" in cell_c.lower():
                footer_start = r - 1  # totals row is one above closing balance
                break

        # Parse transactions
        records = []
        row_idx = 11  # start after header
        all_rows = list(ws.iter_rows(min_row=11, max_row=footer_start - 1, max_col=7, values_only=False))

        i = 0
        while i < len(all_rows):
            row = all_rows[i]
            cell_a = row[0].value  # Date
            cell_b = row[1].value  # To/By

            # Transaction row: has datetime in col A and "To"/"By" in col B
            if isinstance(cell_a, datetime) and cell_b and str(cell_b).strip() in ("To", "By"):
                party = str(row[2].value).strip() if row[2].value else ""
                vch_type = str(row[3].value).strip() if row[3].value else ""
                vch_no = str(row[4].value).strip() if row[4].value else ""
                debit = parse_amount(row[5].value)
                credit = parse_amount(row[6].value)
                direction = str(cell_b).strip()

                # Collect narration from subsequent rows
                narration = ""
                j = i + 1
                narration_count = 0
                while j < len(all_rows) and narration_count < 2:
                    next_row = all_rows[j]
                    next_a = next_row[0].value
                    next_b = next_row[1].value
                    # Narration row: no date, text in col C (or col B)
                    if next_a is None and (next_b is None or str(next_b).strip() == ""):
                        narr_text = next_row[2].value
                        if narr_text and isinstance(narr_text, str) and narr_text.strip():
                            if narration_count == 0:
                                narration = narr_text.strip()
                            narration_count += 1
                        j += 1
                    else:
                        break

                # Parse narration
                parsed_narr = parse_narration(narration)

                record = {
                    "date": cell_a.date() if isinstance(cell_a, datetime) else cell_a,
                    "direction": direction,
                    "party": party,
                    "vch_type": vch_type,
                    "vch_no": vch_no,
                    "debit": debit,
                    "credit": credit,
                    "amount": debit if debit > 0 else credit,
                    "narration": narration,
                    "ledger": metadata["ledger_name"],
                    "gstin": parsed_narr["gstin"],
                    "pan": parsed_narr["pan"],
                    "sgst": parsed_narr["sgst"],
                    "cgst": parsed_narr["cgst"],
                    "igst": parsed_narr["igst"],
                    "tds_section": parsed_narr["tds_section"],
                    "tds_amount": parsed_narr["tds_amount"],
                    "tds_base_amount": parsed_narr["tds_base_amount"],
                    "invoice_no": parsed_narr["invoice_no"],
                    "cost_centre_code": parsed_narr["cost_centre_code"],
                    "cost_centre_name": parsed_narr["cost_centre_name"],
                    "cost_centre_parent": parsed_narr["cost_centre_parent"],
                }

                # Add expense head columns
                if parsed_narr["expense_heads"]:
                    record["expense_head"] = parsed_narr["expense_heads"][0][0]
                    record["expense_head_amount"] = parsed_narr["expense_heads"][0][1]
                else:
                    record["expense_head"] = ""
                    record["expense_head_amount"] = 0.0

                records.append(record)
                i = j  # skip past narration rows
            else:
                i += 1

        df = pd.DataFrame(records)
        if not df.empty:
            df["date"] = pd.to_datetime(df["date"])
            df["month"] = df["date"].dt.month
            df["month_label"] = df["date"].dt.strftime("%b-%y")
            df["fy_month_order"] = df["month"].map(
                {m: idx for idx, m in enumerate(FY_MONTH_ORDER)}
            )
            df["day_of_week"] = df["date"].dt.dayofweek  # 0=Mon, 6=Sun
            df["day_name"] = df["date"].dt.day_name()
            # GST total
            df["total_gst"] = df["sgst"] + df["cgst"] + df["igst"]
            # State from vch_type
            df["state"] = df["vch_type"].apply(
                lambda x: re.sub(r'^(Purchase|DEBIT NOTE)\s*', '', str(x), flags=re.IGNORECASE).strip()
                if "Purchase" in str(x) or "DEBIT NOTE" in str(x) else ""
            )

        return metadata, df


    def parse_tally_workbook(uploaded_file) -> Tuple[dict, Dict[str, pd.DataFrame]]:
        """Parse all sheets in a Tally-exported workbook."""
        wb = openpyxl.load_workbook(uploaded_file, data_only=True)
        all_dfs = {}
        global_meta = {}
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            if ws.max_row < 11:
                continue
            metadata, df = parse_tally_sheet(ws)
            if not df.empty:
                all_dfs[sheet_name] = df
                if not global_meta:
                    global_meta = metadata
        return global_meta, all_dfs


    # ═══════════════════════════════════════════════════════════════════════════════
    # SECTION 4: ANOMALY DETECTION FUNCTIONS
    # ═══════════════════════════════════════════════════════════════════════════════

    def detect_high_value(df: pd.DataFrame, threshold: float) -> pd.DataFrame:
        """Transactions above materiality threshold."""
        return df[df["amount"] >= threshold].copy()


    def detect_round_amounts(df: pd.DataFrame) -> pd.DataFrame:
        """Transactions with suspiciously round amounts."""
        result = df[df["amount"] > 0].copy()
        result = result[result["amount"] % 1000 == 0]
        if result.empty:
            return result

        def round_level(amt):
            if amt % 1000000 == 0:
                return "10L+"
            elif amt % 100000 == 0:
                return "1L"
            elif amt % 10000 == 0:
                return "10K"
            else:
                return "1K"

        result["round_level"] = result["amount"].apply(round_level)
        return result


    def detect_weekend_transactions(df: pd.DataFrame) -> pd.DataFrame:
        """Saturday/Sunday transactions."""
        return df[df["day_of_week"].isin([5, 6])].copy()


    def detect_yearend_bunching(df: pd.DataFrame) -> pd.DataFrame:
        """Check if March spending is disproportionately high."""
        monthly = df.groupby("month")["debit"].sum().reset_index()
        monthly.columns = ["month", "total_debit"]

        non_march = monthly[monthly["month"] != 3]["total_debit"]
        march_total = monthly[monthly["month"] == 3]["total_debit"].sum()

        avg_non_march = non_march.mean() if len(non_march) > 0 else 0
        ratio = march_total / avg_non_march if avg_non_march > 0 else 0

        monthly["month_label"] = monthly["month"].map(
            dict(zip(FY_MONTH_ORDER, FY_MONTH_LABELS))
        )
        monthly["fy_order"] = monthly["month"].map(
            {m: idx for idx, m in enumerate(FY_MONTH_ORDER)}
        )
        monthly = monthly.sort_values("fy_order")

        return monthly, march_total, avg_non_march, ratio


    def detect_duplicates(df: pd.DataFrame, date_window: int = 3) -> pd.DataFrame:
        """Potential duplicate transactions: same party + same amount within date window."""
        if df.empty:
            return pd.DataFrame()

        dupes = []
        grouped = df.groupby(["party", "amount"])
        for (party, amount), group in grouped:
            if len(group) < 2 or amount == 0:
                continue
            group_sorted = group.sort_values("date")
            dates = group_sorted["date"].tolist()
            indices = group_sorted.index.tolist()
            for idx_i in range(len(dates)):
                for idx_j in range(idx_i + 1, len(dates)):
                    diff = abs((dates[idx_j] - dates[idx_i]).days)
                    if diff <= date_window:
                        dupes.append(indices[idx_i])
                        dupes.append(indices[idx_j])

        if not dupes:
            return pd.DataFrame()
        return df.loc[list(set(dupes))].sort_values(["party", "date"]).copy()


    def detect_credit_entries(df: pd.DataFrame) -> pd.DataFrame:
        """Credit entries in an expense ledger (reversals/adjustments)."""
        return df[df["credit"] > 0].copy()


    def detect_journal_entries(df: pd.DataFrame) -> pd.DataFrame:
        """Journal voucher entries — often manual, higher risk."""
        return df[df["vch_type"].str.upper() == "JOURNAL"].copy()


    def detect_provisions(df: pd.DataFrame) -> pd.DataFrame:
        """Year-end provision entries."""
        mask = df["party"].str.upper().apply(
            lambda x: any(kw in x for kw in PROVISION_KEYWORDS)
        ) | df["narration"].str.upper().apply(
            lambda x: any(kw in str(x) for kw in PROVISION_KEYWORDS) if pd.notna(x) else False
        )
        return df[mask].copy()


    def detect_benfords_law(df: pd.DataFrame) -> pd.DataFrame:
        """Benford's Law analysis on leading digits of debit amounts."""
        amounts = df[df["debit"] > 0]["debit"]
        if amounts.empty:
            return pd.DataFrame()

        leading_digits = amounts.apply(lambda x: int(str(int(x))[0]) if x > 0 else 0)
        leading_digits = leading_digits[leading_digits > 0]
        total = len(leading_digits)

        if total == 0:
            return pd.DataFrame()

        observed = leading_digits.value_counts().sort_index()
        rows = []
        for digit in range(1, 10):
            obs_count = observed.get(digit, 0)
            obs_pct = obs_count / total
            exp_pct = BENFORD_EXPECTED[digit]
            deviation = obs_pct - exp_pct
            rows.append({
                "Digit": digit,
                "Observed Count": obs_count,
                "Observed %": round(obs_pct * 100, 2),
                "Expected %": round(exp_pct * 100, 2),
                "Deviation %": round(deviation * 100, 2),
            })

        return pd.DataFrame(rows)


    # ═══════════════════════════════════════════════════════════════════════════════
    # SECTION 5: PARTY ANALYSIS FUNCTIONS
    # ═══════════════════════════════════════════════════════════════════════════════

    def party_summary(df: pd.DataFrame) -> pd.DataFrame:
        """Party-wise summary statistics."""
        if df.empty:
            return pd.DataFrame()
        summary = df.groupby("party").agg(
            txn_count=("amount", "count"),
            total_debit=("debit", "sum"),
            total_credit=("credit", "sum"),
            avg_amount=("amount", "mean"),
            max_amount=("amount", "max"),
            first_date=("date", "min"),
            last_date=("date", "max"),
        ).reset_index()
        summary["net_amount"] = summary["total_debit"] - summary["total_credit"]
        summary = summary.sort_values("total_debit", ascending=False)
        return summary


    def single_transaction_parties(df: pd.DataFrame) -> pd.DataFrame:
        """Parties with only one transaction (one-off vendors)."""
        ps = party_summary(df)
        return ps[ps["txn_count"] == 1].copy()


    def detect_related_parties(df: pd.DataFrame, keywords: list) -> pd.DataFrame:
        """Flag transactions where party name matches related party keywords."""
        if not keywords or df.empty:
            return pd.DataFrame()
        pattern = "|".join([re.escape(kw.strip()) for kw in keywords if kw.strip()])
        if not pattern:
            return pd.DataFrame()
        mask = df["party"].str.upper().str.contains(pattern.upper(), na=False)
        return df[mask].copy()


    def party_frequency_analysis(df: pd.DataFrame) -> pd.DataFrame:
        """Distribution of parties by transaction frequency."""
        ps = party_summary(df)
        if ps.empty:
            return pd.DataFrame()
        bins = [0, 1, 5, 10, 25, float("inf")]
        labels = ["1 txn", "2-5 txns", "6-10 txns", "11-25 txns", "25+ txns"]
        ps["freq_band"] = pd.cut(ps["txn_count"], bins=bins, labels=labels, right=True)
        freq = ps.groupby("freq_band", observed=True).agg(
            party_count=("party", "count"),
            total_amount=("total_debit", "sum"),
        ).reset_index()
        return freq


    # ═══════════════════════════════════════════════════════════════════════════════
    # SECTION 6: TDS COMPLIANCE FUNCTIONS
    # ═══════════════════════════════════════════════════════════════════════════════

    def tds_analysis(df: pd.DataFrame, tds_threshold: float = 30000) -> pd.DataFrame:
        """Analyse TDS compliance — rate verification and missing TDS detection."""
        if df.empty:
            return pd.DataFrame()

        tds_rows = df[df["tds_section"].notna() & (df["tds_section"] != "")].copy()
        if tds_rows.empty:
            return pd.DataFrame()

        results = []
        for _, row in tds_rows.iterrows():
            section = row["tds_section"]
            tds_amt = row["tds_amount"]
            base_amt = row["tds_base_amount"] if row["tds_base_amount"] > 0 else row["debit"]

            # Lookup expected rate
            expected_info = TDS_RATE_MAP.get(section, None)
            expected_rate = expected_info["rate"] if expected_info else None
            expected_section = expected_info["section"] if expected_info else "Unknown"

            # If no explicit TDS base, use expense head amount, then fall back to debit
            if base_amt == 0:
                base_amt = row["expense_head_amount"] if row["expense_head_amount"] > 0 else row["debit"]

            actual_rate = tds_amt / base_amt if base_amt > 0 else 0

            flag = ""
            rate_individual = expected_info.get("rate_individual") if expected_info else None
            if tds_amt == 0 and base_amt >= tds_threshold:
                flag = "MISSING TDS"
            elif expected_rate is not None:
                # For 194-C, accept both company rate and individual rate
                rate_ok = abs(actual_rate - expected_rate) <= 0.005
                if rate_individual is not None:
                    rate_ok = rate_ok or abs(actual_rate - rate_individual) <= 0.005
                if not rate_ok:
                    expected_str = f"{expected_rate*100:.1f}%"
                    if rate_individual is not None:
                        expected_str += f" / {rate_individual*100:.1f}%"
                    flag = f"RATE MISMATCH (Expected {expected_str}, Actual {actual_rate*100:.1f}%)"

            results.append({
                "date": row["date"],
                "party": row["party"],
                "vch_no": row["vch_no"],
                "debit": row["debit"],
                "tds_section_narration": section,
                "section_code": expected_section,
                "base_amount": base_amt,
                "tds_deducted": tds_amt,
                "expected_rate": f"{expected_rate*100:.1f}%" if expected_rate else "N/A",
                "actual_rate": f"{actual_rate*100:.2f}%",
                "flag": flag,
                "ledger": row["ledger"],
            })

        return pd.DataFrame(results)


    def tds_section_summary(df: pd.DataFrame) -> pd.DataFrame:
        """Summary by TDS section."""
        tds_df = tds_analysis(df)
        if tds_df.empty:
            return pd.DataFrame()
        summary = tds_df.groupby("section_code").agg(
            count=("party", "count"),
            total_base=("base_amount", "sum"),
            total_tds=("tds_deducted", "sum"),
            flagged=("flag", lambda x: (x != "").sum()),
        ).reset_index()
        summary["effective_rate"] = (summary["total_tds"] / summary["total_base"] * 100).round(2)
        return summary


    # ═══════════════════════════════════════════════════════════════════════════════
    # SECTION 7: GST ANALYSIS FUNCTIONS
    # ═══════════════════════════════════════════════════════════════════════════════

    def gst_analysis(df: pd.DataFrame) -> pd.DataFrame:
        """Analyse GST extracted from narrations."""
        if df.empty:
            return pd.DataFrame()

        gst_rows = df[df["total_gst"] > 0].copy()
        if gst_rows.empty:
            return pd.DataFrame()

        # Compute base amount from expense_head_amount if available, else debit
        gst_rows["base_for_gst"] = gst_rows.apply(
            lambda r: r["expense_head_amount"] if r["expense_head_amount"] > 0 else r["debit"],
            axis=1
        )
        gst_rows["gst_rate_pct"] = (gst_rows["total_gst"] / gst_rows["base_for_gst"] * 100).round(2)
        gst_rows["gst_rate_pct"] = gst_rows["gst_rate_pct"].replace([float("inf"), float("-inf")], 0)

        # Classify rate
        def classify_rate(r):
            if 4 <= r <= 6:
                return "5%"
            elif 11 <= r <= 13:
                return "12%"
            elif 17 <= r <= 19:
                return "18%"
            elif 27 <= r <= 29:
                return "28%"
            elif r == 0:
                return "0%"
            else:
                return f"Other ({r:.1f}%)"
        gst_rows["gst_rate_class"] = gst_rows["gst_rate_pct"].apply(classify_rate)

        return gst_rows


    def gst_state_summary(df: pd.DataFrame) -> pd.DataFrame:
        """State-wise GST summary."""
        gst_df = df[df["total_gst"] > 0].copy()
        if gst_df.empty:
            return pd.DataFrame()
        summary = gst_df.groupby("state").agg(
            txn_count=("amount", "count"),
            total_sgst=("sgst", "sum"),
            total_cgst=("cgst", "sum"),
            total_igst=("igst", "sum"),
            total_gst=("total_gst", "sum"),
            total_base=("debit", "sum"),
        ).reset_index()
        summary = summary.sort_values("total_gst", ascending=False)
        return summary


    # ═══════════════════════════════════════════════════════════════════════════════
    # SECTION 8: SAMPLING FUNCTIONS
    # ═══════════════════════════════════════════════════════════════════════════════

    def random_sample(df: pd.DataFrame, n: int, seed: int = 42) -> pd.DataFrame:
        """Simple random sampling."""
        n = min(n, len(df))
        return df.sample(n=n, random_state=seed).sort_values("date")


    def monetary_unit_sample(df: pd.DataFrame, n: int, seed: int = 42) -> pd.DataFrame:
        """Monetary Unit Sampling (probability proportional to size)."""
        if df.empty or n == 0:
            return pd.DataFrame()

        work = df[df["debit"] > 0].copy().sort_values("date").reset_index(drop=True)
        if work.empty:
            return pd.DataFrame()

        total = work["debit"].sum()
        interval = total / n if n > 0 else total
        np.random.seed(seed)
        start = np.random.uniform(0, interval)

        cumulative = work["debit"].cumsum()
        selected_indices = []
        for i in range(n):
            target = start + i * interval
            idx = cumulative.searchsorted(target, side="left")
            if idx < len(work):
                selected_indices.append(idx)

        selected_indices = list(set(selected_indices))
        return work.iloc[selected_indices].sort_values("date")


    def stratified_sample(df: pd.DataFrame, n: int, seed: int = 42) -> pd.DataFrame:
        """Stratified sampling by amount bands."""
        if df.empty or n == 0:
            return pd.DataFrame()

        work = df[df["debit"] > 0].copy()
        bins = [0, 10000, 50000, 100000, 500000, 1000000, float("inf")]
        labels = ["0-10K", "10K-50K", "50K-1L", "1L-5L", "5L-10L", "10L+"]
        work["amount_band"] = pd.cut(work["debit"], bins=bins, labels=labels, right=True)

        band_counts = work["amount_band"].value_counts()
        total_pop = len(work)
        samples = []

        for band in labels:
            band_df = work[work["amount_band"] == band]
            if band_df.empty:
                continue
            band_n = max(1, round(n * len(band_df) / total_pop))
            band_n = min(band_n, len(band_df))
            samples.append(band_df.sample(n=band_n, random_state=seed))

        if samples:
            return pd.concat(samples).sort_values("date")
        return pd.DataFrame()


    # ═══════════════════════════════════════════════════════════════════════════════
    # SECTION 9: EXPORT ENGINE
    # ═══════════════════════════════════════════════════════════════════════════════

    # ── Audit Procedures for Excel Export ──
    AUDIT_PROCEDURES = {
        "High Value": [
            "Audit Procedures — High-Value Transactions",
            "1. Obtain supporting documents — For each transaction above the materiality threshold, collect original invoice, purchase order, GRN, and payment proof from management.",
            "2. Check approval — Verify the expense was approved by a person with the right authority. Check the Delegation of Authority (DOA) matrix and whether the approver's limit covers this amount.",
            "3. Verify the business purpose — Read the invoice description and narration. Ask: Does this expense make sense for the company's business? Flag anything personal or unrelated to operations.",
            "4. Match the amount — Ensure the invoice amount matches the ledger entry. Check that GST and TDS have been correctly calculated on the base amount.",
            "5. Check the vendor — Confirm the vendor is a genuine party. For new or unfamiliar vendors with large amounts, check if the vendor's GSTIN is active on the GST portal.",
            "6. Look at timing — If a large expense is booked close to year-end (March), check whether the goods or services were actually received before 31 March. Ask for delivery proof or service completion certificate.",
            "7. Document your findings — For each item tested, record: what you checked, what you found, and whether it is satisfactory or needs follow-up.",
        ],
        "Year-End Bunching": [
            "Audit Procedures — Year-End Bunching Analysis",
            "1. Compare March spending to other months — If March spending is more than 2x the monthly average, it signals possible year-end expense loading.",
            "2. Pick the largest March transactions — Sort March entries by amount. Select the top 10–15 items for detailed testing.",
            "3. Check if the expense is genuine — For each selected March item, obtain the invoice and verify that goods were delivered or services completed before 31 March.",
            "4. Check the invoice date — If the invoice is dated before March but booked only in March, ask management why there was a delay. This could indicate expenses being pushed to use up budget.",
            "5. Look for provisions without invoices — If March entries include provisions (booked without an actual invoice), verify the underlying expense is real and the amount is reasonable. Check if settled in April–May.",
            "6. Check cut-off — Verify that expenses booked in March actually belong to the period ending 31 March, not to April or later. Read the invoice description carefully for the service period.",
            "7. Compare with prior year — If this year's March spending is significantly higher than last year's March, ask management for an explanation.",
        ],
        "Duplicates": [
            "Audit Procedures — Potential Duplicate Transactions",
            "1. Understand what is shown — These are transactions where the same party was paid the same amount within the configured window. They may be genuine repeat payments (e.g., monthly rent) or actual duplicates.",
            "2. Check invoice numbers — For each pair of matching transactions, compare the invoice numbers in the narration. If both refer to the same invoice number, it is likely a duplicate payment.",
            "3. Check the service period — If two entries have different invoice numbers but the same amount, check whether they cover different months or periods (e.g., two rent payments for April and May are not duplicates).",
            "4. Verify with the vendor ledger — Ask management for the party's sub-ledger. Check if the vendor's outstanding balance reflects one payment or two. A credit balance (advance) may confirm a duplicate.",
            "5. Check for reversal — Look at the Credit Entries sheet. If a duplicate was identified and reversed, there should be a corresponding credit entry for the same amount.",
            "6. Confirm with management — For items that appear to be genuine duplicates, ask the accounts team to confirm and provide an explanation. Document the response.",
            "7. Quantify the impact — Add up the total value of confirmed duplicate payments. Report this as a potential overstatement of expenses.",
        ],
        "Journal Entries": [
            "Audit Procedures — Journal Entries",
            "1. Understand why this matters — Journal entries are manual entries passed by the accounts team. Unlike purchase vouchers which go through normal approval workflow, journal entries can be passed by anyone with system access, making them higher risk.",
            "2. Read the narration carefully — If the narration is vague (e.g., 'as per management' or 'adjustment entry'), ask the accounts team for a detailed explanation.",
            "3. Check for proper approval — Verify that each journal entry was approved by a senior person (manager or above). Ask for approval email, signed voucher, or system approval trail.",
            "4. Verify supporting documents — Every journal entry should have a basis: calculation sheet for provisions, reconciliation for reclassifications, contract for accruals.",
            "5. Check the other side of the entry — What account was credited? If the credit is to a suspicious account (another expense head, personal account), investigate further.",
            "6. Focus on large and unusual journals — Sort by amount. Test the largest items first. Also look for round amounts, last-day-of-year entries, or entries by unusual users.",
            "7. Check for recurring patterns — If the same journal entry is passed every month for the same amount, ask management why it is not automated through the normal purchase/payment process.",
        ],
        "Provisions": [
            "Audit Procedures — Provisions",
            "1. Understand what a provision is — A provision is an expense booked in March even though the actual invoice has not been received yet. The company estimates the amount it owes so the expense falls in the correct financial year.",
            "2. Check if the provision is necessary — Ask management: Was this service actually received or were the goods delivered before 31 March? If the service relates to April or later, the provision should not have been booked in this year.",
            "3. Verify the amount is reasonable — Ask for the basis of the provision amount. Compare with actual invoices from previous months for the same vendor.",
            "4. Check subsequent settlement — After year-end, the provision should be reversed and replaced by the actual invoice. Ask for the actual invoice received in April–May. Compare actual vs provision amount — a large difference suggests a poor estimate.",
            "5. Look for unusual provisions — Flag where: (a) vendor is new or unfamiliar, (b) amount is very large compared to normal monthly expenses, (c) narration is vague, or (d) provision was not settled even 2–3 months after year-end.",
            "6. Check completeness — Ask management if any expenses should have been provided for but were missed. Compare the list of regular monthly vendors with March provisions to see if any are missing.",
        ],
        "Credit Entries": [
            "Audit Procedures — Credit/Reversal Entries",
            "1. Understand credit entries in expenses — An expense ledger normally has only debit entries (money going out). A credit entry means something was reversed or adjusted — could be genuine or an attempt to reduce expenses artificially.",
            "2. Find the original debit — For each credit entry, look for the matching debit entry with the same party, same amount, and a nearby date.",
            "3. Read the narration — Valid reasons include: duplicate payment correction, vendor credit note received, wrong ledger head corrected, or advance adjusted against invoice.",
            "4. Check for debit notes — If the voucher type says 'Debit Note', verify it was actually sent to the vendor and that the vendor accepted it.",
            "5. Check for Ind AS 116 adjustments — In the Rent ledger, large credit entries may relate to Ind AS 116 (Lease accounting) adjustments. Verify with the lease schedule prepared by the company.",
            "6. Be alert for manipulation — If a credit entry has no clear explanation, or if there are many small credit entries near year-end reducing total expenses, it could indicate window dressing. Ask management for a complete explanation.",
        ],
        "Weekend Txns": [
            "Audit Procedures — Weekend Transactions",
            "1. Check if the company works on weekends — Some businesses (e.g., trading, retail, hospitality) operate 7 days a week. If so, weekend transactions are normal. Ask management about the company's working days.",
            "2. Distinguish invoice date from booking date — In Tally, the voucher date may be the invoice date (which could fall on a weekend) while the actual entry was made on a weekday. If the company follows invoice-date booking, weekend dates are expected.",
            "3. Look for patterns — If a large number of weekend entries are from one particular user or one particular period, it may indicate bulk backdated entries. Ask for the system log showing when the entry was actually created.",
            "4. Focus on high-value weekend entries — Small cash expenses on weekends may be normal (e.g., Saturday office supplies). Focus attention on large weekend entries that seem unusual for a non-working day.",
            "5. Document your conclusion — Record whether weekend transactions are normal for this company or whether any items need further investigation.",
        ],
        "Round Amounts": [
            "Audit Procedures — Round Amount Transactions",
            "1. Understand why round amounts are flagged — In normal business, invoice amounts are rarely exact round numbers. Round amounts may indicate: (a) estimated or provisional bookings, (b) advances paid without a final invoice, or (c) in rare cases, fictitious entries.",
            "2. Check for genuine reasons — Some expenses are naturally round: rent (fixed monthly amount), retainers, salary advances, or fixed-price contracts. These are not a concern.",
            "3. Focus on large round amounts — Small round amounts (1K level) are low risk. Pay more attention to large round amounts (1 lakh and above) where the risk of estimation or fabrication is higher.",
            "4. Verify with invoices — For selected round-amount transactions, ask for the supporting invoice. If no invoice and the entry is based on an estimate, check if later adjusted to actual amount.",
            "5. Check narration for clues — Words like 'approximate', 'estimated', 'advance', 'provisional' explain the round amount but the entry should be followed up to see if it was later corrected to the actual figure.",
            "6. Cross-check with other flags — If a round-amount transaction also appears in the Journal Entries or Provisions list, give it extra attention as the combination of flags increases risk.",
        ],
        "Benfords Law": [
            "Audit Procedures — Benford's Law Analysis",
            "1. What is Benford's Law? — In any naturally occurring set of numbers (like expense amounts), digit 1 appears as the first digit about 30% of the time, digit 2 about 17%, and digit 9 only about 5%. This mathematical law applies to most real-world financial data.",
            "2. Read the data below — Check the Deviation % column. A deviation of more than +/- 3% for any digit is worth investigating.",
            "3. What to do if deviations are found — Filter transactions for amounts starting with the over-represented digit. Check if there is a natural business reason (e.g., a standard contract amount). If no natural explanation, select a sample for detailed vouching.",
            "4. Limitations — Benford's Law works best with large datasets (500+ transactions). It does not apply well to data with a narrow range or to assigned numbers (invoice numbers, phone numbers). Use it as one indicator among many, not as proof of fraud.",
            "5. Document your conclusion — Record whether the digit distribution is broadly consistent with Benford's Law or whether specific digits show unusual concentration, and what follow-up was done.",
        ],
    }


    # ── Tool Methodology Explanations for Excel Export ──
    # Keys with {placeholders} are formatted at export time with actual parameters.
    TOOL_METHODOLOGY = {
        "High Value": [
            "What This Tool Did",
            "The tool scanned every transaction in the uploaded ledger and selected all entries where the absolute amount is equal to or greater than the materiality threshold of Rs. {materiality}.",
            "These are the individually significant transactions that require detailed vouching because a single error in any of them could be material to the financial statements.",
            "Reference: SA 500 — Audit Evidence; SA 530.14 — Items for which testing of the entire item is appropriate.",
        ],
        "Year-End Bunching": [
            "What This Tool Did",
            "The tool grouped all debit transactions by calendar month and computed the total spending for each month.",
            "It then calculated the average monthly spending excluding March, and compared March spending against this average to derive a ratio.",
            "A ratio greater than 2.0x indicates that March spending is disproportionately high compared to other months — a classic indicator of year-end expense loading, budget utilisation pressure, or cut-off issues.",
            "Reference: SA 240.A43 — Unusual transactions close to period end; SA 550.A24 — Cut-off testing.",
        ],
        "Duplicates": [
            "What This Tool Did",
            "The tool grouped all transactions by party name and amount. For each group with two or more entries, it compared the dates of every pair of transactions.",
            "If two transactions with the same party and same amount fall within {dup_days} days of each other, both are flagged as potential duplicates.",
            "Genuine repeat payments (e.g., monthly rent of the same amount) will also appear here — manual review is needed to distinguish true duplicates from legitimate recurring payments.",
            "Reference: SA 240.A28 — Risk of duplicate payments; SA 500.A3 — Sufficiency and appropriateness of evidence.",
        ],
        "Journal Entries": [
            "What This Tool Did",
            "The tool filtered all transactions where the voucher type is 'Journal'.",
            "Journal entries are manual entries passed directly into the accounting system, bypassing the normal purchase/receipt/payment workflow. They carry inherently higher risk because they can be posted by anyone with system access and may lack the multi-level approval that purchase vouchers receive.",
            "SA 240 and SA 330 specifically require the auditor to test journal entries as part of fraud risk response procedures.",
            "Reference: SA 240.32 — Testing appropriateness of journal entries; SA 330.20 — Response to assessed risks.",
        ],
        "Provisions": [
            "What This Tool Did",
            "The tool searched every transaction's party name and narration field for the following keywords (case-insensitive): PROVISION, PROV FOR, ACCRUAL, ACCRUED, PAYABLE.",
            "Any transaction where the party name or narration contains one of these keywords is flagged as a potential provision or accrual entry.",
            "Provisions are estimates recorded without an actual invoice. They are higher risk because the amount is based on management judgement and may not be supported by an external document at the time of booking.",
            "Reference: Ind AS 37 — Provisions, Contingent Liabilities and Contingent Assets; SA 540 — Auditing Accounting Estimates.",
        ],
        "Credit Entries": [
            "What This Tool Did",
            "The tool identified all transactions in the expense ledger where the credit amount is greater than zero.",
            "In a normal expense ledger, entries are debits (money going out). A credit entry means a reversal, adjustment, or reduction of expense. While many credit entries are legitimate (e.g., duplicate payment corrections, vendor credit notes), they can also be used to artificially reduce reported expenses.",
            "Reference: SA 240.A38 — Unusual journal entries; SA 500.A5 — Reliability of audit evidence.",
        ],
        "Weekend Txns": [
            "What This Tool Did",
            "The tool checked the day of the week for every transaction date and flagged all entries falling on Saturday (day 6) or Sunday (day 7).",
            "Most businesses do not process accounting entries on weekends. Weekend entries may indicate: (a) the voucher date reflects the invoice date rather than the booking date, (b) the company genuinely operates on weekends, or (c) entries are being backdated.",
            "Reference: SA 240.A43 — Entries made at unusual times; SA 500 — Audit Evidence.",
        ],
        "Round Amounts": [
            "What This Tool Did",
            "The tool selected all positive-amount transactions where the amount is an exact multiple of Rs. 1,000.",
            "Each flagged entry is further classified by round level: 10L+ (divisible by 10,00,000), 1L (divisible by 1,00,000), 10K (divisible by 10,000), or 1K (divisible by 1,000).",
            "Genuine business invoices rarely land on exact round numbers because they include GST, discounts, or varied quantities. Round amounts may indicate estimates, advances without invoices, or provisionally booked entries.",
            "Reference: SA 240.A28 — Fraud indicators; SA 500.A3 — Nature and reliability of information.",
        ],
        "Benfords Law": [
            "What This Tool Did",
            "The tool extracted the first (leading) digit of every debit transaction amount and counted how often each digit (1–9) appears.",
            "It then compared the observed frequency against the expected frequency predicted by Benford's Law: digit 1 should appear ~30.1% of the time, digit 2 ~17.6%, declining to digit 9 at ~4.6%.",
            "A deviation of more than +/- 3 percentage points for any digit suggests the data may contain artificial or manipulated entries — although small datasets (below 500 transactions) may deviate naturally.",
            "Reference: SA 520 — Analytical Procedures; AICPA Audit Data Analytics Guide — Benford's Law application.",
        ],
    }


    def write_methodology_block(ws, methodology: list, start_row: int = 1) -> int:
        """Write tool methodology text block to a worksheet. Returns the next available row."""
        if not methodology:
            return start_row

        title_font = Font(name="Source Sans Pro", bold=True, size=11, color="FFFFFF")
        step_font = Font(name="Source Sans Pro", size=10, color="333333")
        title_fill = PatternFill(start_color="808285", end_color="808285", fill_type="solid")  # KKC Grey
        meth_fill = PatternFill(start_color="F4F4F4", end_color="F4F4F4", fill_type="solid")   # Light grey
        wrap_align = Alignment(horizontal="left", vertical="top", wrap_text=True)

        row = start_row

        # Title row
        cell = ws.cell(row=row, column=1, value=methodology[0])
        cell.font = title_font
        cell.fill = title_fill
        cell.alignment = wrap_align
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
        for col in range(1, 9):
            ws.cell(row=row, column=col).fill = title_fill
        row += 1

        # Methodology lines
        for line_text in methodology[1:]:
            cell = ws.cell(row=row, column=1, value=line_text)
            cell.font = step_font
            cell.fill = meth_fill
            cell.alignment = wrap_align
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
            for col in range(1, 9):
                ws.cell(row=row, column=col).fill = meth_fill
            ws.row_dimensions[row].height = 35
            row += 1

        # Blank separator row
        row += 1
        return row


    def write_procedures_block(ws, procedures: list, start_row: int = 1) -> int:
        """Write audit procedure text block at the top of a worksheet. Returns the next available row."""
        if not procedures:
            return start_row

        title_font = Font(name="Source Sans Pro", bold=True, size=12, color="FFFFFF")
        step_font = Font(name="Source Sans Pro", size=10, color="333333")
        title_fill = PatternFill(start_color="7CB542", end_color="7CB542", fill_type="solid")
        proc_fill = PatternFill(start_color="F7FBF0", end_color="F7FBF0", fill_type="solid")
        wrap_align = Alignment(horizontal="left", vertical="top", wrap_text=True)

        row = start_row

        # Title row (first element is the heading)
        cell = ws.cell(row=row, column=1, value=procedures[0])
        cell.font = title_font
        cell.fill = title_fill
        cell.alignment = wrap_align
        # Merge across columns for readability
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
        for col in range(1, 9):
            ws.cell(row=row, column=col).fill = title_fill
        row += 1

        # Procedure steps
        for step_text in procedures[1:]:
            cell = ws.cell(row=row, column=1, value=step_text)
            cell.font = step_font
            cell.fill = proc_fill
            cell.alignment = wrap_align
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
            for col in range(1, 9):
                ws.cell(row=row, column=col).fill = proc_fill
            ws.row_dimensions[row].height = 40
            row += 1

        # Blank separator row
        row += 1
        return row


    def style_header_row(ws, row_num, max_col):
        """Apply KKC green header styling to a row."""
        green_fill = PatternFill(start_color="7CB542", end_color="7CB542", fill_type="solid")
        white_font = Font(name="Source Sans Pro", bold=True, color="FFFFFF", size=11)
        thin_border = Border(
            bottom=Side(style="thin", color="7CB542"),
        )
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row_num, column=col)
            cell.fill = green_fill
            cell.font = white_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border


    def write_df_to_sheet(wb, sheet_name: str, df: pd.DataFrame, number_cols: list = None,
                        audit_procedures: list = None, tool_methodology: list = None):
        """Write a DataFrame to a styled Excel sheet, optionally with methodology and audit procedures above."""
        if df is None or df.empty:
            ws = wb.create_sheet(title=sheet_name[:31])
            data_start = 1
            if tool_methodology:
                data_start = write_methodology_block(ws, tool_methodology, data_start)
            if audit_procedures:
                data_start = write_procedures_block(ws, audit_procedures, data_start)
            ws.cell(row=data_start, column=1, value="No data available")
            return

        ws = wb.create_sheet(title=sheet_name[:31])

        # Write methodology block first (grey), then audit procedures (green)
        data_start = 1
        if tool_methodology:
            data_start = write_methodology_block(ws, tool_methodology, data_start)
        if audit_procedures:
            data_start = write_procedures_block(ws, audit_procedures, data_start)

        # Headers
        for col_idx, col_name in enumerate(df.columns, 1):
            ws.cell(row=data_start, column=col_idx, value=str(col_name))

        style_header_row(ws, data_start, len(df.columns))

        # Data rows
        alt_fill = PatternFill(start_color="F8FAF5", end_color="F8FAF5", fill_type="solid")
        data_font = Font(name="Source Sans Pro", size=10)
        num_format = '#,##0.00'

        for row_idx, (_, row_data) in enumerate(df.iterrows(), data_start + 1):
            for col_idx, val in enumerate(row_data, 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                # Convert pandas types
                if isinstance(val, (pd.Timestamp, datetime)):
                    cell.value = val
                    cell.number_format = 'DD-MMM-YYYY'
                elif isinstance(val, (np.integer,)):
                    cell.value = int(val)
                elif isinstance(val, (np.floating, float)):
                    cell.value = float(val)
                    cell.number_format = num_format
                else:
                    cell.value = str(val) if pd.notna(val) else ""
                cell.font = data_font
                if row_idx % 2 == 0:
                    cell.fill = alt_fill

        # Auto-fit column widths (approximate)
        for col_idx in range(1, len(df.columns) + 1):
            max_len = len(str(df.columns[col_idx - 1]))
            for row_idx in range(data_start + 1, min(len(df) + data_start + 1, data_start + 51)):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val:
                    max_len = max(max_len, min(len(str(val)), 40))
            ws.column_dimensions[get_column_letter(col_idx)].width = max_len + 3


    def build_export_workbook(
        combined_df: pd.DataFrame,
        metadata: dict,
        materiality: float,
        dup_days: int,
        rp_keywords: list,
        tds_threshold: float,
        sample_df: pd.DataFrame = None,
    ) -> io.BytesIO:
        """Build the full scrutiny Excel workbook."""
        wb = openpyxl.Workbook()
        # Remove default sheet
        wb.remove(wb.active)

        # --- Cover Sheet ---
        ws_cover = wb.create_sheet("Cover")
        cover_data = [
            ("KKC & Associates LLP", ""),
            ("Chartered Accountants", ""),
            ("", ""),
            ("EXPENSES LEDGER SCRUTINY REPORT", ""),
            ("", ""),
            ("Entity:", metadata.get("company_name", "N/A")),
            ("Ledger(s):", ", ".join(combined_df["ledger"].unique()) if not combined_df.empty else "N/A"),
            ("Period:", metadata.get("period", "N/A")),
            ("Materiality Threshold:", f"INR {materiality:,.0f}"),
            ("Report Generated:", datetime.now().strftime("%d %B %Y")),
            ("Prepared Using:", "KKC Expenses Ledger Scrutiny Tool"),
        ]
        green_fill = PatternFill(start_color="7CB542", end_color="7CB542", fill_type="solid")
        for r, (label, value) in enumerate(cover_data, 1):
            ws_cover.cell(row=r, column=1, value=label).font = Font(
                name="Source Sans Pro", bold=True, size=12 if r <= 4 else 11,
                color="FFFFFF" if r == 4 else "333333"
            )
            if r == 4:
                ws_cover.cell(row=r, column=1).fill = green_fill
                ws_cover.cell(row=r, column=2).fill = green_fill
            ws_cover.cell(row=r, column=2, value=value).font = Font(name="Source Sans Pro", size=11)
        ws_cover.column_dimensions["A"].width = 25
        ws_cover.column_dimensions["B"].width = 50

        # --- Summary ---
        if not combined_df.empty:
            summary_data = []
            for ledger in combined_df["ledger"].unique():
                ldf = combined_df[combined_df["ledger"] == ledger]
                summary_data.append({
                    "Ledger": ledger,
                    "Transactions": len(ldf),
                    "Total Debit": ldf["debit"].sum(),
                    "Total Credit": ldf["credit"].sum(),
                    "Net Amount": ldf["debit"].sum() - ldf["credit"].sum(),
                    "Unique Parties": ldf["party"].nunique(),
                    "Avg Transaction": ldf["amount"].mean(),
                    "Max Transaction": ldf["amount"].max(),
                })
            write_df_to_sheet(wb, "Summary", pd.DataFrame(summary_data))

        # --- Anomaly sheets ---
        display_cols = ["date", "party", "vch_type", "vch_no", "debit", "credit", "ledger", "narration"]
        avail_cols = [c for c in display_cols if c in combined_df.columns]

        # Helper to format methodology lines with dynamic parameters
        def fmt_methodology(key):
            raw = TOOL_METHODOLOGY.get(key)
            if not raw:
                return None
            return [line.format(materiality=f"{materiality:,.0f}", dup_days=dup_days) for line in raw]

        hv = detect_high_value(combined_df, materiality)
        write_df_to_sheet(wb, "High Value", hv[avail_cols] if not hv.empty else pd.DataFrame(),
                        audit_procedures=AUDIT_PROCEDURES.get("High Value"),
                        tool_methodology=fmt_methodology("High Value"))

        ra = detect_round_amounts(combined_df)
        if not ra.empty:
            ra_cols = avail_cols + ["round_level"]
            ra_cols = [c for c in ra_cols if c in ra.columns]
            write_df_to_sheet(wb, "Round Amounts", ra[ra_cols],
                            audit_procedures=AUDIT_PROCEDURES.get("Round Amounts"),
                            tool_methodology=fmt_methodology("Round Amounts"))
        else:
            write_df_to_sheet(wb, "Round Amounts", pd.DataFrame(),
                            audit_procedures=AUDIT_PROCEDURES.get("Round Amounts"),
                            tool_methodology=fmt_methodology("Round Amounts"))

        we = detect_weekend_transactions(combined_df)
        if not we.empty:
            we_cols = avail_cols + ["day_name"]
            we_cols = [c for c in we_cols if c in we.columns]
            write_df_to_sheet(wb, "Weekend Txns", we[we_cols],
                            audit_procedures=AUDIT_PROCEDURES.get("Weekend Txns"),
                            tool_methodology=fmt_methodology("Weekend Txns"))
        else:
            write_df_to_sheet(wb, "Weekend Txns", pd.DataFrame(),
                            audit_procedures=AUDIT_PROCEDURES.get("Weekend Txns"),
                            tool_methodology=fmt_methodology("Weekend Txns"))

        monthly, march_total, avg_non_march, ratio = detect_yearend_bunching(combined_df)
        write_df_to_sheet(wb, "Year-End Bunching", monthly[["month_label", "total_debit"]],
                        audit_procedures=AUDIT_PROCEDURES.get("Year-End Bunching"),
                        tool_methodology=fmt_methodology("Year-End Bunching"))

        dupes = detect_duplicates(combined_df, dup_days)
        write_df_to_sheet(wb, "Duplicates", dupes[avail_cols] if not dupes.empty else pd.DataFrame(),
                        audit_procedures=AUDIT_PROCEDURES.get("Duplicates"),
                        tool_methodology=fmt_methodology("Duplicates"))

        credits = detect_credit_entries(combined_df)
        write_df_to_sheet(wb, "Credit Entries", credits[avail_cols] if not credits.empty else pd.DataFrame(),
                        audit_procedures=AUDIT_PROCEDURES.get("Credit Entries"),
                        tool_methodology=fmt_methodology("Credit Entries"))

        journals = detect_journal_entries(combined_df)
        write_df_to_sheet(wb, "Journal Entries", journals[avail_cols] if not journals.empty else pd.DataFrame(),
                        audit_procedures=AUDIT_PROCEDURES.get("Journal Entries"),
                        tool_methodology=fmt_methodology("Journal Entries"))

        provs = detect_provisions(combined_df)
        write_df_to_sheet(wb, "Provisions", provs[avail_cols] if not provs.empty else pd.DataFrame(),
                        audit_procedures=AUDIT_PROCEDURES.get("Provisions"),
                        tool_methodology=fmt_methodology("Provisions"))

        benford = detect_benfords_law(combined_df)
        write_df_to_sheet(wb, "Benfords Law", benford,
                        audit_procedures=AUDIT_PROCEDURES.get("Benfords Law"),
                        tool_methodology=fmt_methodology("Benfords Law"))

        # --- Party sheets ---
        ps = party_summary(combined_df)
        write_df_to_sheet(wb, "Party Summary", ps)

        stp = single_transaction_parties(combined_df)
        write_df_to_sheet(wb, "Single Txn Parties", stp)

        rp = detect_related_parties(combined_df, rp_keywords)
        write_df_to_sheet(wb, "Related Parties", rp[avail_cols] if not rp.empty else pd.DataFrame())

        # --- TDS ---
        tds_df = tds_analysis(combined_df, tds_threshold)
        write_df_to_sheet(wb, "TDS Compliance", tds_df)

        tds_sum = tds_section_summary(combined_df)
        write_df_to_sheet(wb, "TDS Summary", tds_sum)

        # --- GST ---
        gst_df = gst_analysis(combined_df)
        if not gst_df.empty:
            gst_cols = ["date", "party", "vch_type", "debit", "sgst", "cgst", "igst",
                        "total_gst", "gst_rate_pct", "gst_rate_class", "state", "ledger"]
            gst_cols = [c for c in gst_cols if c in gst_df.columns]
            write_df_to_sheet(wb, "GST Analysis", gst_df[gst_cols])
        else:
            write_df_to_sheet(wb, "GST Analysis", pd.DataFrame())

        gst_state = gst_state_summary(combined_df)
        write_df_to_sheet(wb, "GST State Summary", gst_state)

        # --- Sample ---
        if sample_df is not None and not sample_df.empty:
            write_df_to_sheet(wb, "Sampled Items", sample_df[avail_cols])

        # Save to buffer
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf


    # ═══════════════════════════════════════════════════════════════════════════════
    # SECTION 10: STREAMLIT UI
    # ═══════════════════════════════════════════════════════════════════════════════

    def format_inr(value):
        """Format number as INR with commas."""
        if pd.isna(value) or value == 0:
            return "0"
        if abs(value) >= 10000000:
            return f"{value/10000000:,.2f} Cr"
        elif abs(value) >= 100000:
            return f"{value/100000:,.2f} L"
        else:
            return f"{value:,.0f}"


    def render_metric(label, value, prefix=""):
        """Render a KKC-styled metric card."""
        st.markdown(f"""
        <div class="kkc-metric">
            <div class="value">{prefix}{value}</div>
            <div class="label">{label}</div>
        </div>
        """, unsafe_allow_html=True)


    def main():
        # Header
        st.markdown("""
        <div class="kkc-header">
            <h1>Expenses Ledger Scrutiny Tool</h1>
            <p>KKC & Associates LLP — Chartered Accountants</p>
        </div>
        """, unsafe_allow_html=True)

        # --- Sidebar ---
        with st.sidebar:
            st.markdown(f"### ⚙ Configuration")
            uploaded_file = st.file_uploader("Upload Tally Ledger Export", type=["xlsx"])

            materiality = st.number_input(
                "Materiality Threshold (INR)", value=100000, step=10000, min_value=0
            )
            tds_threshold = st.number_input(
                "TDS Applicability Threshold (INR)", value=30000, step=5000, min_value=0
            )
            dup_days = st.slider("Duplicate Detection Window (days)", 0, 30, 3)
            rp_text = st.text_input(
                "Related Party Keywords (comma-separated)", ""
            )
            rp_keywords = [kw.strip() for kw in rp_text.split(",") if kw.strip()]

        if not uploaded_file:
            st.info("Upload a Tally-exported expense ledger (.xlsx) to begin scrutiny.")
            return

        # --- Parse ---
        with st.spinner("Parsing Tally export..."):
            global_meta, all_dfs = parse_tally_workbook(uploaded_file)

        if not all_dfs:
            st.error("No valid ledger data found in the uploaded file.")
            return

        # Sheet selection
        with st.sidebar:
            st.markdown("---")
            selected_sheets = st.multiselect(
                "Select Ledger(s)", list(all_dfs.keys()), default=list(all_dfs.keys())
            )

        if not selected_sheets:
            st.warning("Select at least one ledger to analyse.")
            return

        combined_df = pd.concat([all_dfs[s] for s in selected_sheets], ignore_index=True)

        # Store in session state for export
        st.session_state["combined_df"] = combined_df
        st.session_state["metadata"] = global_meta

        # --- Tabs ---
        tabs = st.tabs([
            "📊 Dashboard",
            "🚩 Red Flags",
            "👥 Party Analysis",
            "📋 TDS Compliance",
            "📋 GST Analysis",
            "🎯 Sampling",
            "🔍 Transaction Browser",
            "📥 Export",
        ])

        # ── TAB 1: DASHBOARD ──
        with tabs[0]:
            total_debit = combined_df["debit"].sum()
            total_credit = combined_df["credit"].sum()
            net_amount = total_debit - total_credit
            txn_count = len(combined_df)
            unique_parties = combined_df["party"].nunique()

            cols = st.columns(5)
            with cols[0]:
                render_metric("Total Debits", format_inr(total_debit), "₹ ")
            with cols[1]:
                render_metric("Total Credits", format_inr(total_credit), "₹ ")
            with cols[2]:
                render_metric("Net Amount", format_inr(net_amount), "₹ ")
            with cols[3]:
                render_metric("Transactions", f"{txn_count:,}")
            with cols[4]:
                render_metric("Unique Parties", f"{unique_parties:,}")

            st.markdown("---")

            # Per-ledger summary
            if len(selected_sheets) > 1:
                st.subheader("Ledger-wise Summary")
                ledger_summary = combined_df.groupby("ledger").agg(
                    Transactions=("amount", "count"),
                    Total_Debit=("debit", "sum"),
                    Total_Credit=("credit", "sum"),
                    Unique_Parties=("party", "nunique"),
                ).reset_index()
                ledger_summary["Net_Amount"] = ledger_summary["Total_Debit"] - ledger_summary["Total_Credit"]
                st.dataframe(
                    ledger_summary.style.format({
                        "Total_Debit": "₹{:,.0f}",
                        "Total_Credit": "₹{:,.0f}",
                        "Net_Amount": "₹{:,.0f}",
                    }),
                    use_container_width=True, hide_index=True
                )

            # Monthly trend
            col1, col2 = st.columns(2)
            with col1:
                st.subheader("Monthly Spend Trend")
                monthly = combined_df.groupby(["fy_month_order", "month_label", "ledger"])["debit"].sum().reset_index()
                monthly = monthly.sort_values("fy_month_order")
                fig = px.bar(
                    monthly, x="month_label", y="debit", color="ledger",
                    labels={"debit": "Amount (INR)", "month_label": "Month"},
                    color_discrete_sequence=[KKC_GREEN, KKC_BLUE, KKC_AMBER, KKC_RED],
                )
                fig.update_layout(
                    xaxis_tickangle=-45, height=400,
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                    margin=dict(l=20, r=20, t=40, b=20),
                )
                st.plotly_chart(fig, use_container_width=True)

            # Top 10 parties
            with col2:
                st.subheader("Top 10 Parties by Spend")
                ps = party_summary(combined_df).head(10)
                if not ps.empty:
                    fig2 = px.bar(
                        ps, x="total_debit", y="party", orientation="h",
                        labels={"total_debit": "Amount (INR)", "party": ""},
                        color_discrete_sequence=[KKC_GREEN],
                    )
                    fig2.update_layout(
                        yaxis=dict(autorange="reversed"), height=400,
                        margin=dict(l=20, r=20, t=40, b=20),
                    )
                    st.plotly_chart(fig2, use_container_width=True)

            # Voucher type & Cost centre
            col3, col4 = st.columns(2)
            with col3:
                st.subheader("Voucher Type Distribution")
                vch_dist = combined_df.groupby("vch_type")["debit"].sum().reset_index()
                vch_dist = vch_dist.sort_values("debit", ascending=False)
                fig3 = px.pie(
                    vch_dist, names="vch_type", values="debit",
                    color_discrete_sequence=px.colors.qualitative.Set3,
                )
                fig3.update_layout(height=350, margin=dict(l=20, r=20, t=20, b=20))
                st.plotly_chart(fig3, use_container_width=True)

            with col4:
                st.subheader("Cost Centre Breakup")
                cc_df = combined_df[combined_df["cost_centre_name"].notna() & (combined_df["cost_centre_name"] != "")]
                if not cc_df.empty:
                    cc_summary = cc_df.groupby("cost_centre_name")["debit"].sum().reset_index()
                    cc_summary = cc_summary.sort_values("debit", ascending=False).head(15)
                    fig4 = px.bar(
                        cc_summary, x="debit", y="cost_centre_name", orientation="h",
                        labels={"debit": "Amount (INR)", "cost_centre_name": ""},
                        color_discrete_sequence=[KKC_BLUE],
                    )
                    fig4.update_layout(
                        yaxis=dict(autorange="reversed"), height=350,
                        margin=dict(l=20, r=20, t=20, b=20),
                    )
                    st.plotly_chart(fig4, use_container_width=True)
                else:
                    st.info("No cost centre data available in narrations.")

        # ── TAB 2: RED FLAGS ──
        with tabs[1]:
            st.subheader("Anomaly Detection & Red Flags")

            # Summary counts
            hv = detect_high_value(combined_df, materiality)
            ra = detect_round_amounts(combined_df)
            we = detect_weekend_transactions(combined_df)
            dupes = detect_duplicates(combined_df, dup_days)
            credits = detect_credit_entries(combined_df)
            journals = detect_journal_entries(combined_df)
            provs = detect_provisions(combined_df)

            monthly_data, march_total, avg_non_march, ratio = detect_yearend_bunching(combined_df)

            flag_summary = [
                ("High-Value Transactions", len(hv), "high", f"≥ ₹{materiality:,.0f}"),
                ("Year-End Bunching", "Yes" if ratio > 2 else "No", "high" if ratio > 2 else "low",
                f"March/Avg ratio: {ratio:.1f}x"),
                ("Potential Duplicates", len(dupes), "high" if len(dupes) > 0 else "low", f"Within {dup_days}-day window"),
                ("Journal Entries", len(journals), "medium", "Manual entries — higher risk"),
                ("Provisions", len(provs), "medium", "Year-end provisions/accruals"),
                ("Credit/Reversal Entries", len(credits), "medium", "Reversals in expense ledger"),
                ("Weekend Transactions", len(we), "low", "Saturday/Sunday entries"),
                ("Round Amount Transactions", len(ra), "low", "Exact multiples of ₹1,000"),
            ]

            cols = st.columns(4)
            for i, (name, count, severity, desc) in enumerate(flag_summary):
                with cols[i % 4]:
                    badge_class = f"badge-{'red' if severity == 'high' else 'amber' if severity == 'medium' else 'blue'}"
                    st.markdown(f"""
                    <div class="flag-{severity}">
                        <strong>{name}</strong><br>
                        <span class="badge {badge_class}">{count}</span>
                        <small style="color:{KKC_GREY};"> — {desc}</small>
                    </div>
                    """, unsafe_allow_html=True)

            st.markdown("---")

            # Detailed sections
            display_cols = ["date", "party", "vch_type", "vch_no", "debit", "credit", "ledger"]
            avail_cols = [c for c in display_cols if c in combined_df.columns]

            with st.expander(f"🔴 High-Value Transactions ({len(hv)})", expanded=False):
                st.markdown(f"""
                <div class="kkc-card">
                <strong>Audit Process to be Undertaken</strong><br><br>
                1. <strong>Obtain supporting documents</strong> — For each transaction above the materiality threshold of ₹{materiality:,.0f},
                ask management to provide the original invoice, purchase order, goods receipt note (GRN), and payment proof.<br>
                2. <strong>Check approval</strong> — Verify that the expense was approved by a person with the right authority.
                Check if the company has a delegation of authority (DOA) matrix and whether the approver's limit covers this amount.<br>
                3. <strong>Verify the business purpose</strong> — Read the invoice description and narration. Ask yourself:
                "Does this expense make sense for the company's business?" Flag anything that looks personal or unrelated to operations.<br>
                4. <strong>Match the amount</strong> — Ensure the invoice amount matches the ledger entry.
                Check that GST and TDS have been correctly calculated on the base amount.<br>
                5. <strong>Check the vendor</strong> — Confirm the vendor is a genuine party.
                For new or unfamiliar vendors with large amounts, check if the vendor's GSTIN is active on the GST portal.<br>
                6. <strong>Look at timing</strong> — If a large expense is booked close to year-end (March), check whether the goods or services
                were actually received before 31 March. Ask for delivery proof or service completion certificate.<br>
                7. <strong>Document your findings</strong> — For each item tested, record: what you checked, what you found, and whether it is satisfactory or needs follow-up.
                </div>
                """, unsafe_allow_html=True)
                if not hv.empty:
                    st.dataframe(
                        hv[avail_cols].sort_values("debit", ascending=False).style.format(
                            {"debit": "₹{:,.0f}", "credit": "₹{:,.0f}"}
                        ),
                        use_container_width=True, hide_index=True
                    )
                else:
                    st.success("No transactions above materiality threshold.")

            with st.expander(f"🔴 Year-End Bunching Analysis", expanded=False):
                st.markdown("""
                <div class="kkc-card">
                <strong>Audit Process to be Undertaken</strong><br><br>
                1. <strong>Compare March spending to other months</strong> — Look at the monthly trend chart below.
                If March spending is more than 2 times the monthly average, it is a sign of possible year-end expense loading.<br>
                2. <strong>Pick the largest March transactions</strong> — Sort March entries by amount. Select the top 10-15 items
                for detailed testing.<br>
                3. <strong>Check if the expense is genuine</strong> — For each selected March item, obtain the invoice and
                verify that the goods were delivered or the service was completed before 31 March.
                Ask for delivery challans, service completion reports, or email confirmations.<br>
                4. <strong>Check the invoice date</strong> — If the invoice is dated before March but booked only in March,
                ask management why there was a delay. This could indicate expenses being pushed to use up budget.<br>
                5. <strong>Look for provisions without invoices</strong> — If the March entries include provisions
                (booked without an actual invoice), verify that the underlying expense is real and the amount is reasonable.
                Check if the provision was reversed or settled in April-May of the next year.<br>
                6. <strong>Check cut-off</strong> — Verify that expenses booked in March actually belong to the period ending 31 March,
                not to April or later. Read the invoice description carefully for the service period.<br>
                7. <strong>Compare with prior year</strong> — Ask management for prior year March expenses.
                If this year's March spending is significantly higher than last year's March, ask for an explanation.
                </div>
                """, unsafe_allow_html=True)
                st.markdown(f"**March spend:** ₹{march_total:,.0f} | **Monthly avg (excl. March):** ₹{avg_non_march:,.0f} | **Ratio:** {ratio:.1f}x")
                if ratio > 2:
                    st.warning(f"March spending is {ratio:.1f}x the average — indicates potential year-end bunching.")
                fig_ye = px.bar(
                    monthly_data, x="month_label", y="total_debit",
                    labels={"total_debit": "Amount (INR)", "month_label": "Month"},
                    color_discrete_sequence=[KKC_GREEN],
                )
                fig_ye.update_layout(height=300, margin=dict(l=20, r=20, t=20, b=20))
                st.plotly_chart(fig_ye, use_container_width=True)

            with st.expander(f"🔴 Potential Duplicates ({len(dupes)})", expanded=False):
                st.markdown(f"""
                <div class="kkc-card">
                <strong>Audit Process to be Undertaken</strong><br><br>
                1. <strong>Understand what is shown</strong> — These are transactions where the same party was paid the same amount
                within {dup_days} days. They may be genuine repeat payments (e.g., monthly rent) or actual duplicate payments made by mistake.<br>
                2. <strong>Check invoice numbers</strong> — For each pair of matching transactions, compare the invoice numbers in the narration.
                If both entries refer to the same invoice number, it is likely a duplicate payment.<br>
                3. <strong>Check the service period</strong> — If two entries have different invoice numbers but the same amount,
                read the narration to see if they cover different months or periods. For example, two rent payments of the same amount
                for April and May are not duplicates.<br>
                4. <strong>Verify with the vendor ledger</strong> — Ask management for the party's sub-ledger.
                Check if the vendor's outstanding balance reflects one payment or two. If the vendor shows a credit balance
                (advance), it may confirm a duplicate.<br>
                5. <strong>Check for reversal</strong> — Look at the Credit Entries section below.
                If a duplicate was identified and reversed, there should be a corresponding credit entry for the same amount.<br>
                6. <strong>Confirm with management</strong> — For items that appear to be genuine duplicates,
                ask the accounts team to confirm and provide an explanation. Document the response.<br>
                7. <strong>Quantify the impact</strong> — Add up the total value of confirmed duplicate payments.
                Report this as a potential overstatement of expenses.
                </div>
                """, unsafe_allow_html=True)
                if not dupes.empty:
                    st.dataframe(
                        dupes[avail_cols].style.format({"debit": "₹{:,.0f}", "credit": "₹{:,.0f}"}),
                        use_container_width=True, hide_index=True
                    )
                else:
                    st.success("No potential duplicates detected.")

            with st.expander(f"🟡 Journal Entries ({len(journals)})", expanded=False):
                st.markdown("""
                <div class="kkc-card">
                <strong>Audit Process to be Undertaken</strong><br><br>
                1. <strong>Understand why this matters</strong> — Journal entries are manual entries passed by the accounts team.
                Unlike purchase vouchers which go through the normal approval workflow, journal entries can be passed by anyone
                with access to the accounting system. This makes them higher risk for errors or manipulation.<br>
                2. <strong>Read the narration carefully</strong> — The narration should clearly explain why the journal entry was passed.
                If the narration is vague (e.g., "as per management" or "adjustment entry"), ask the accounts team for a detailed explanation.<br>
                3. <strong>Check for proper approval</strong> — Verify that each journal entry was approved by a senior person
                (manager or above). Ask for the approval email, signed voucher, or system approval trail.<br>
                4. <strong>Verify the supporting documents</strong> — Every journal entry should have a basis.
                For example, a provision should have a calculation sheet; a reclassification should have a reconciliation;
                an accrual should have a contract or agreement showing the amount due.<br>
                5. <strong>Check the other side of the entry</strong> — A journal entry debiting expenses must credit some other account.
                Ask: "What account was credited?" If the credit is to a suspicious account (e.g., another expense head, a personal account),
                investigate further.<br>
                6. <strong>Focus on large and unusual journals</strong> — Sort by amount. Test the largest items first.
                Also look for entries with round amounts, entries passed on the last day of the year, or entries passed by
                unusual users.<br>
                7. <strong>Check for recurring patterns</strong> — If the same journal entry is passed every month for the same amount,
                ask management why this is not automated through the normal purchase/payment process.
                </div>
                """, unsafe_allow_html=True)
                if not journals.empty:
                    st.dataframe(
                        journals[avail_cols].style.format({"debit": "₹{:,.0f}", "credit": "₹{:,.0f}"}),
                        use_container_width=True, hide_index=True
                    )
                else:
                    st.success("No journal entries found.")

            with st.expander(f"🟡 Provisions ({len(provs)})", expanded=False):
                st.markdown("""
                <div class="kkc-card">
                <strong>Audit Process to be Undertaken</strong><br><br>
                1. <strong>Understand what a provision is</strong> — A provision is an expense booked in March even though
                the actual invoice has not been received yet. The company estimates the amount it owes and records it
                so that the expense falls in the correct financial year.<br>
                2. <strong>Check if the provision is necessary</strong> — Ask management: "Was this service actually received
                or were the goods actually delivered before 31 March?" If the service relates to April or later,
                the provision should not have been booked in this year.<br>
                3. <strong>Verify the amount is reasonable</strong> — Ask for the basis of the provision amount.
                For example, if provision is for security services, check the monthly contract rate.
                If it is for office expenses, compare with actual invoices from previous months for the same vendor.<br>
                4. <strong>Check subsequent settlement</strong> — After year-end, the provision should be reversed and replaced
                by the actual invoice. Ask management for the actual invoice received in April or May.
                Compare the actual amount with the provision amount. If the difference is large, it suggests the estimate was poor.<br>
                5. <strong>Look for unusual provisions</strong> — Flag provisions where:
                (a) the vendor is new or unfamiliar, (b) the amount is very large compared to normal monthly expenses,
                (c) the narration is vague and does not explain what the expense is for, or
                (d) the provision was not settled even 2-3 months after year-end.<br>
                6. <strong>Check completeness</strong> — Also ask management if there are any expenses that should have been
                provided for but were missed. Compare the list of regular monthly vendors with March provisions to see
                if any are missing.
                </div>
                """, unsafe_allow_html=True)
                if not provs.empty:
                    st.dataframe(
                        provs[avail_cols].style.format({"debit": "₹{:,.0f}", "credit": "₹{:,.0f}"}),
                        use_container_width=True, hide_index=True
                    )
                else:
                    st.success("No provision entries found.")

            with st.expander(f"🟡 Credit/Reversal Entries ({len(credits)})", expanded=False):
                st.markdown("""
                <div class="kkc-card">
                <strong>Audit Process to be Undertaken</strong><br><br>
                1. <strong>Understand what a credit entry in expenses means</strong> — An expense ledger normally has only debit entries
                (money going out). A credit entry means something was reversed or adjusted. This could be a genuine correction
                (e.g., a duplicate payment was reversed) or it could be an attempt to reduce expenses artificially.<br>
                2. <strong>Find the original debit</strong> — For each credit entry, look for the matching debit entry
                with the same party, same amount, and a nearby date. The narration should explain which original entry
                is being reversed.<br>
                3. <strong>Read the narration</strong> — The narration should clearly state why the reversal was done.
                Common valid reasons: duplicate payment correction, vendor credit note received, wrong ledger head
                corrected, or advance adjusted against invoice.<br>
                4. <strong>Check for debit notes</strong> — If the voucher type says "Debit Note", it means the company
                raised a claim against the vendor (e.g., for defective goods or short delivery).
                Verify that the debit note was actually sent to the vendor and check if the vendor accepted it.<br>
                5. <strong>Check for Ind AS 116 adjustments</strong> — In the Rent ledger, large credit entries may relate to
                Ind AS 116 (Lease accounting) adjustments where rent paid is set off against the lease liability.
                Verify this with the lease schedule prepared by the company.<br>
                6. <strong>Be alert for manipulation</strong> — If a credit entry has no clear explanation, or if there are
                many small credit entries near year-end that reduce total expenses, it could indicate window dressing.
                Ask management for a complete explanation and verify independently.
                </div>
                """, unsafe_allow_html=True)
                if not credits.empty:
                    st.dataframe(
                        credits[avail_cols].style.format({"debit": "₹{:,.0f}", "credit": "₹{:,.0f}"}),
                        use_container_width=True, hide_index=True
                    )
                else:
                    st.success("No credit entries found.")

            with st.expander(f"🔵 Weekend Transactions ({len(we)})", expanded=False):
                st.markdown("""
                <div class="kkc-card">
                <strong>Audit Process to be Undertaken</strong><br><br>
                1. <strong>Understand why weekend entries are flagged</strong> — Most companies do not process expenses on
                Saturday or Sunday. If the ledger shows transactions on weekends, it could mean:
                (a) the date is the invoice date, not the booking date, (b) the company operates on weekends,
                or (c) someone is backdating entries.<br>
                2. <strong>Check if the company works on weekends</strong> — Some businesses (e.g., trading, retail, hospitality)
                operate 7 days a week. If so, weekend transactions may be perfectly normal.
                Ask management about the company's working days.<br>
                3. <strong>Distinguish invoice date from booking date</strong> — In Tally, the voucher date may be the invoice date
                (which could fall on a weekend) while the actual entry was made on a weekday.
                If the company follows invoice-date booking, weekend dates are expected and not a concern.<br>
                4. <strong>Look for patterns</strong> — If a large number of weekend entries are from one particular user
                or one particular period, it may indicate bulk backdated entries. Ask for the system log showing
                when the entry was actually created.<br>
                5. <strong>Focus on high-value weekend entries</strong> — Small cash expenses on weekends may be normal
                (e.g., Saturday office supplies). Focus your attention on large weekend entries
                that seem unusual for a non-working day.<br>
                6. <strong>Document your conclusion</strong> — Record whether weekend transactions are normal for this company
                or whether any items need further investigation.
                </div>
                """, unsafe_allow_html=True)
                if not we.empty:
                    we_show = avail_cols + ["day_name"]
                    we_show = [c for c in we_show if c in we.columns]
                    st.dataframe(
                        we[we_show].style.format({"debit": "₹{:,.0f}", "credit": "₹{:,.0f}"}),
                        use_container_width=True, hide_index=True
                    )
                else:
                    st.success("No weekend transactions found.")

            with st.expander(f"🔵 Round Amount Transactions ({len(ra)})", expanded=False):
                st.markdown("""
                <div class="kkc-card">
                <strong>Audit Process to be Undertaken</strong><br><br>
                1. <strong>Understand why round amounts are flagged</strong> — In normal business, invoice amounts are rarely
                exact round numbers (e.g., exactly 50,000 or 1,00,000). Round amounts may indicate:
                (a) estimated or provisional bookings, (b) advances paid without a final invoice,
                or (c) in rare cases, fictitious entries.<br>
                2. <strong>Check for genuine reasons</strong> — Some expenses are naturally round numbers.
                For example: rent (fixed monthly amount), retainers, salary advances, or fixed-price contracts.
                These are not a concern.<br>
                3. <strong>Focus on the "10L+" and "1L" level</strong> — Small round amounts (1K level) are common and low risk.
                Pay more attention to large round amounts (1 lakh and above) where the risk of estimation or fabrication is higher.<br>
                4. <strong>Verify with invoices</strong> — For selected round-amount transactions, ask for the supporting invoice.
                If the invoice shows the exact same round amount, it is likely genuine.
                If there is no invoice and the entry is based on an estimate, check whether the estimate was later adjusted
                to the actual amount.<br>
                5. <strong>Check narration for clues</strong> — If the narration says "approximate", "estimated", "advance",
                or "provisional", the round amount is expected but the entry should be followed up to see if it was
                later corrected to the actual figure.<br>
                6. <strong>Cross-check with other flags</strong> — If a round-amount transaction also appears in the
                Journal Entries or Provisions list, give it extra attention as the combination of flags increases risk.
                </div>
                """, unsafe_allow_html=True)
                if not ra.empty:
                    ra_show = avail_cols + ["round_level"]
                    ra_show = [c for c in ra_show if c in ra.columns]
                    st.dataframe(
                        ra[ra_show].style.format({"debit": "₹{:,.0f}", "credit": "₹{:,.0f}"}),
                        use_container_width=True, hide_index=True
                    )
                else:
                    st.success("No round amount transactions found.")

            # Benford's Law
            with st.expander("📈 Benford's Law Analysis", expanded=False):
                st.markdown("""
                <div class="kkc-card">
                <strong>Audit Process to be Undertaken</strong><br><br>
                1. <strong>What is Benford's Law?</strong> — In any naturally occurring set of numbers (like expense amounts),
                the first digit is not equally likely to be 1 through 9. The digit 1 appears as the first digit about 30% of the time,
                digit 2 about 17%, and digit 9 only about 5%. This is a mathematical law that applies to most real-world financial data.<br>
                2. <strong>Read the chart below</strong> — The green bars show the actual distribution of first digits in this ledger.
                The red dotted line shows what Benford's Law expects. If the bars closely follow the line, the data looks natural.<br>
                3. <strong>Look for large deviations</strong> — Check the "Deviation %" column in the table.
                A deviation of more than +/- 3% for any digit is worth investigating.
                For example, if digit 5 appears much more often than expected, it could mean many expenses are being
                rounded to amounts starting with 5 (like 5,000 or 50,000).<br>
                4. <strong>What to do if deviations are found</strong> —
                (a) Filter the Transaction Browser for amounts starting with the over-represented digit.
                (b) Check if there is a natural business reason (e.g., a standard contract amount that starts with that digit).
                (c) If no natural explanation exists, select a sample of those transactions for detailed vouching.<br>
                5. <strong>Limitations</strong> — Benford's Law works best with large datasets (500+ transactions).
                It does not apply well to data with a narrow range (e.g., all amounts between 1,000 and 2,000) or
                to assigned numbers (e.g., invoice numbers, phone numbers). Use it as one indicator among many,
                not as proof of fraud by itself.<br>
                6. <strong>Document your conclusion</strong> — Record whether the digit distribution is broadly consistent
                with Benford's Law or whether specific digits show unusual concentration, and what follow-up was done.
                </div>
                """, unsafe_allow_html=True)
                benford_df = detect_benfords_law(combined_df)
                if not benford_df.empty:
                    fig_b = go.Figure()
                    fig_b.add_trace(go.Bar(
                        x=benford_df["Digit"], y=benford_df["Observed %"],
                        name="Observed", marker_color=KKC_GREEN,
                    ))
                    fig_b.add_trace(go.Scatter(
                        x=benford_df["Digit"], y=benford_df["Expected %"],
                        name="Benford's Expected", mode="lines+markers",
                        line=dict(color=KKC_RED, dash="dash"),
                    ))
                    fig_b.update_layout(
                        xaxis_title="Leading Digit", yaxis_title="Frequency (%)",
                        height=350, margin=dict(l=20, r=20, t=20, b=20),
                        legend=dict(orientation="h", yanchor="bottom", y=1.02),
                    )
                    st.plotly_chart(fig_b, use_container_width=True)
                    st.dataframe(benford_df, use_container_width=True, hide_index=True)
                else:
                    st.info("Not enough data for Benford's analysis.")

        # ── TAB 3: PARTY ANALYSIS ──
        with tabs[2]:
            st.subheader("Party Analysis")

            ps = party_summary(combined_df)

            # Search
            search = st.text_input("Search party name", "", key="party_search")
            if search:
                ps = ps[ps["party"].str.contains(search, case=False, na=False)]

            if not ps.empty:
                st.dataframe(
                    ps.style.format({
                        "total_debit": "₹{:,.0f}",
                        "total_credit": "₹{:,.0f}",
                        "net_amount": "₹{:,.0f}",
                        "avg_amount": "₹{:,.0f}",
                        "max_amount": "₹{:,.0f}",
                    }),
                    use_container_width=True, hide_index=True
                )

            col1, col2 = st.columns(2)
            with col1:
                st.subheader("Single-Transaction Parties")
                stp = single_transaction_parties(combined_df)
                st.metric("Count", len(stp))
                if not stp.empty:
                    st.dataframe(
                        stp[["party", "total_debit", "first_date"]].style.format({"total_debit": "₹{:,.0f}"}),
                        use_container_width=True, hide_index=True, height=300,
                    )

            with col2:
                st.subheader("Party Frequency Distribution")
                freq = party_frequency_analysis(combined_df)
                if not freq.empty:
                    fig_freq = px.bar(
                        freq, x="freq_band", y="party_count",
                        labels={"party_count": "No. of Parties", "freq_band": "Frequency Band"},
                        color_discrete_sequence=[KKC_GREEN],
                    )
                    fig_freq.update_layout(height=300, margin=dict(l=20, r=20, t=20, b=20))
                    st.plotly_chart(fig_freq, use_container_width=True)

            # Related parties
            if rp_keywords:
                st.subheader("Related Party Transactions")
                rp_df = detect_related_parties(combined_df, rp_keywords)
                if not rp_df.empty:
                    st.warning(f"Found {len(rp_df)} transactions with related party keywords: {', '.join(rp_keywords)}")
                    st.dataframe(
                        rp_df[avail_cols].style.format({"debit": "₹{:,.0f}", "credit": "₹{:,.0f}"}),
                        use_container_width=True, hide_index=True
                    )
                else:
                    st.success("No related party transactions found for the given keywords.")

        # ── TAB 4: TDS COMPLIANCE ──
        with tabs[3]:
            st.subheader("TDS Compliance Analysis")

            tds_df = tds_analysis(combined_df, tds_threshold)
            if not tds_df.empty:
                # Summary
                tds_sum = tds_section_summary(combined_df)
                if not tds_sum.empty:
                    st.markdown("#### Section-wise Summary")
                    st.dataframe(
                        tds_sum.style.format({
                            "total_base": "₹{:,.0f}",
                            "total_tds": "₹{:,.0f}",
                            "effective_rate": "{:.2f}%",
                        }),
                        use_container_width=True, hide_index=True
                    )

                # Flagged items
                flagged = tds_df[tds_df["flag"] != ""]
                st.markdown(f"#### Flagged Transactions ({len(flagged)})")
                if not flagged.empty:
                    st.dataframe(
                        flagged.style.format({
                            "debit": "₹{:,.0f}",
                            "base_amount": "₹{:,.0f}",
                            "tds_deducted": "₹{:,.0f}",
                        }),
                        use_container_width=True, hide_index=True
                    )
                else:
                    st.success("No TDS compliance issues detected.")

                # Full detail
                with st.expander("View All TDS Transactions"):
                    st.dataframe(
                        tds_df.style.format({
                            "debit": "₹{:,.0f}",
                            "base_amount": "₹{:,.0f}",
                            "tds_deducted": "₹{:,.0f}",
                        }),
                        use_container_width=True, hide_index=True
                    )
            else:
                st.info("No TDS data found in narrations.")

        # ── TAB 5: GST ANALYSIS ──
        with tabs[4]:
            st.subheader("GST Analysis")

            gst_df = gst_analysis(combined_df)
            if not gst_df.empty:
                # State summary
                gst_state = gst_state_summary(combined_df)
                if not gst_state.empty:
                    st.markdown("#### State-wise GST Summary")
                    st.dataframe(
                        gst_state.style.format({
                            "total_sgst": "₹{:,.0f}",
                            "total_cgst": "₹{:,.0f}",
                            "total_igst": "₹{:,.0f}",
                            "total_gst": "₹{:,.0f}",
                            "total_base": "₹{:,.0f}",
                        }),
                        use_container_width=True, hide_index=True
                    )

                # Rate distribution
                col1, col2 = st.columns(2)
                with col1:
                    st.markdown("#### GST Rate Distribution")
                    rate_dist = gst_df["gst_rate_class"].value_counts().reset_index()
                    rate_dist.columns = ["Rate", "Count"]
                    fig_gst = px.pie(
                        rate_dist, names="Rate", values="Count",
                        color_discrete_sequence=px.colors.qualitative.Set2,
                    )
                    fig_gst.update_layout(height=300, margin=dict(l=20, r=20, t=20, b=20))
                    st.plotly_chart(fig_gst, use_container_width=True)

                with col2:
                    st.markdown("#### Transactions with Unusual GST Rates")
                    unusual = gst_df[gst_df["gst_rate_class"].str.startswith("Other")]
                    st.metric("Count", len(unusual))
                    if not unusual.empty:
                        unusual_cols = ["date", "party", "debit", "total_gst", "gst_rate_pct", "gst_rate_class", "ledger"]
                        unusual_cols = [c for c in unusual_cols if c in unusual.columns]
                        st.dataframe(
                            unusual[unusual_cols].style.format({
                                "debit": "₹{:,.0f}", "total_gst": "₹{:,.0f}",
                            }),
                            use_container_width=True, hide_index=True, height=250,
                        )

                # Full GST detail
                with st.expander("View All GST Transactions"):
                    gst_show = ["date", "party", "vch_type", "debit", "sgst", "cgst", "igst",
                                "total_gst", "gst_rate_pct", "gst_rate_class", "state", "ledger"]
                    gst_show = [c for c in gst_show if c in gst_df.columns]
                    st.dataframe(
                        gst_df[gst_show].style.format({
                            "debit": "₹{:,.0f}", "sgst": "₹{:,.0f}", "cgst": "₹{:,.0f}",
                            "igst": "₹{:,.0f}", "total_gst": "₹{:,.0f}",
                        }),
                        use_container_width=True, hide_index=True
                    )
            else:
                st.info("No GST data found in narrations.")

        # ── TAB 6: SAMPLING ──
        with tabs[5]:
            st.subheader("Audit Sampling")

            col1, col2 = st.columns(2)
            with col1:
                sample_method = st.radio(
                    "Sampling Method",
                    ["Random", "Monetary Unit Sampling (MUS)", "Stratified"],
                    horizontal=True,
                )
            with col2:
                sample_size = st.number_input("Sample Size", value=25, min_value=1, max_value=len(combined_df), step=5)
                sample_seed = st.number_input("Random Seed", value=42, min_value=1, step=1)

            # Show amount band distribution for stratified
            if sample_method == "Stratified":
                work = combined_df[combined_df["debit"] > 0].copy()
                bins = [0, 10000, 50000, 100000, 500000, 1000000, float("inf")]
                labels_band = ["0-10K", "10K-50K", "50K-1L", "1L-5L", "5L-10L", "10L+"]
                work["amount_band"] = pd.cut(work["debit"], bins=bins, labels=labels_band, right=True)
                band_dist = work["amount_band"].value_counts().sort_index().reset_index()
                band_dist.columns = ["Amount Band", "Count"]
                st.markdown("**Population Distribution by Amount Band:**")
                st.dataframe(band_dist, use_container_width=True, hide_index=True)

            if st.button("Generate Sample", type="primary"):
                with st.spinner("Generating sample..."):
                    if sample_method == "Random":
                        sample_result = random_sample(combined_df, sample_size, sample_seed)
                    elif sample_method == "Monetary Unit Sampling (MUS)":
                        sample_result = monetary_unit_sample(combined_df, sample_size, sample_seed)
                    else:
                        sample_result = stratified_sample(combined_df, sample_size, sample_seed)

                st.session_state["sample_result"] = sample_result
                st.success(f"Sample of {len(sample_result)} transactions generated using {sample_method}.")

            if "sample_result" in st.session_state and st.session_state["sample_result"] is not None:
                sample_result = st.session_state["sample_result"]
                if not sample_result.empty:
                    st.dataframe(
                        sample_result[avail_cols].style.format({"debit": "₹{:,.0f}", "credit": "₹{:,.0f}"}),
                        use_container_width=True, hide_index=True,
                    )

                    # Quick stats
                    st.markdown(f"""
                    **Sample Coverage:** {len(sample_result)} items |
                    **Total Value:** ₹{sample_result['debit'].sum():,.0f} |
                    **Coverage %:** {sample_result['debit'].sum() / combined_df['debit'].sum() * 100:.1f}%
                    """)

        # ── TAB 7: TRANSACTION BROWSER ──
        with tabs[6]:
            st.subheader("Transaction Browser")

            # Filters
            filter_cols = st.columns(4)
            with filter_cols[0]:
                ledger_filter = st.multiselect("Ledger", combined_df["ledger"].unique(), key="browse_ledger")
            with filter_cols[1]:
                party_filter = st.text_input("Party contains", "", key="browse_party")
            with filter_cols[2]:
                vch_filter = st.multiselect("Voucher Type", combined_df["vch_type"].unique(), key="browse_vch")
            with filter_cols[3]:
                amt_min = st.number_input("Min Amount", value=0, key="browse_min")
                amt_max = st.number_input("Max Amount", value=int(combined_df["amount"].max()) + 1, key="browse_max")

            filtered = combined_df.copy()
            if ledger_filter:
                filtered = filtered[filtered["ledger"].isin(ledger_filter)]
            if party_filter:
                filtered = filtered[filtered["party"].str.contains(party_filter, case=False, na=False)]
            if vch_filter:
                filtered = filtered[filtered["vch_type"].isin(vch_filter)]
            filtered = filtered[(filtered["amount"] >= amt_min) & (filtered["amount"] <= amt_max)]

            st.markdown(f"**Showing {len(filtered):,} of {len(combined_df):,} transactions**")

            browse_cols = ["date", "party", "vch_type", "vch_no", "debit", "credit",
                        "tds_section", "tds_amount", "total_gst", "cost_centre_name", "ledger", "narration"]
            browse_cols = [c for c in browse_cols if c in filtered.columns]

            fmt_cols = {}
            for c in ["debit", "credit", "tds_amount", "total_gst"]:
                if c in browse_cols:
                    fmt_cols[c] = st.column_config.NumberColumn(format="₹%.0f")
            st.dataframe(
                filtered[browse_cols],
                column_config=fmt_cols,
                use_container_width=True, hide_index=True, height=500,
            )

        # ── TAB 8: EXPORT ──
        with tabs[7]:
            st.subheader("Export Scrutiny Report")

            st.markdown("""
            Generate a comprehensive Excel workbook containing all scrutiny findings:
            - Cover sheet with entity details
            - Summary statistics
            - All anomaly detection results
            - Party analysis
            - TDS & GST compliance findings
            - Sampled items (if sampling was performed)
            """)

            if st.button("Generate Full Report", type="primary"):
                with st.spinner("Building Excel report..."):
                    sample_df = st.session_state.get("sample_result", None)
                    buf = build_export_workbook(
                        combined_df=combined_df,
                        metadata=global_meta,
                        materiality=materiality,
                        dup_days=dup_days,
                        rp_keywords=rp_keywords,
                        tds_threshold=tds_threshold,
                        sample_df=sample_df,
                    )

                company = global_meta.get("company_name", "Entity")
                company_clean = re.sub(r'[^\w\s]', '', str(company))[:30]
                filename = f"Ledger_Scrutiny_{company_clean}_{datetime.now().strftime('%d%m%Y')}.xlsx"

                st.download_button(
                    label="📥 Download Scrutiny Report",
                    data=buf,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
                st.success("Report generated successfully.")


    if __name__ == "__main__":
        main()
