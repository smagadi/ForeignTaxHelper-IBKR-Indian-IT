import csv
from collections import deque
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

INPUT_DIR = Path("inputs")
OUTPUT_FILE = Path("output/FICO_IBKR_Tax_Breakdown.xlsx")
SBI_USD_CSV_URL = (
    "https://raw.githubusercontent.com/sahilgupta/sbi-fx-ratekeeper/main/"
    "csv_files/SBI_REFERENCE_RATES_USD.csv"
)
CACHE_SBI_FILE = Path("inputs/sbi_usd_cache.csv")


# ---------------------------------------------------------------------------
# 1. SBI TT Buying Rate Loader (GitHub archive + local overrides + backward fill)
# ---------------------------------------------------------------------------
def load_sbi_tt_rates() -> pd.DataFrame:
    frames = []

    try:
        sbi_df = pd.read_csv(SBI_USD_CSV_URL)
        CACHE_SBI_FILE.parent.mkdir(parents=True, exist_ok=True)
        sbi_df.to_csv(CACHE_SBI_FILE, index=False)
    except Exception:
        if CACHE_SBI_FILE.exists():
            sbi_df = pd.read_csv(CACHE_SBI_FILE)
        else:
            sbi_df = pd.DataFrame(columns=["DATE", "TT BUY"])

    if not sbi_df.empty:
        sbi_df.columns = [c.strip().upper() for c in sbi_df.columns]
        date_col = next(c for c in sbi_df.columns if "DATE" in c)
        rate_col = next(c for c in sbi_df.columns if "TT BUY" in c or "TT_BUY" in c)
        clean = pd.DataFrame({
            "Date": pd.to_datetime(sbi_df[date_col], errors="coerce"),
            "TT_Buy_Rate": pd.to_numeric(sbi_df[rate_col], errors="coerce"),
        }).dropna()
        frames.append(clean)

    override_path = INPUT_DIR / "sbi_tt_overrides.csv"
    if override_path.exists():
        ov = pd.read_csv(override_path)
        ov.columns = [c.strip().lower().replace("-", "_").replace(" ", "_") for c in ov.columns]
        date_col = next((c for c in ov.columns if c in ("date", "transaction_date")), None)
        rate_col = next(
            (c for c in ov.columns if c in ("tt_buy_rate", "tt_buy", "usd_inr_tt_buy")),
            None,
        )
        if date_col is None or rate_col is None:
            raise RuntimeError(
                "Invalid SBI overrides CSV. Expected date and USD INR TT-buy rate columns."
            )
        clean_override = pd.DataFrame({
            "Date": pd.to_datetime(ov[date_col], errors="coerce"),
            "TT_Buy_Rate": pd.to_numeric(ov[rate_col], errors="coerce"),
        }).dropna()
        frames.append(clean_override)

    if not frames:
        raise RuntimeError(
            "No SBI TT rate data available. Check network or inputs/sbi_tt_overrides.csv."
        )

    rates = (
        pd.concat(frames, ignore_index=True)
        .drop_duplicates(subset=["Date"], keep="last")
        .sort_values("Date")
        .reset_index(drop=True)
    )
    return rates


def attach_sbi_tt_rate(df: pd.DataFrame, date_col: str, rates_df: pd.DataFrame) -> pd.Series:
    if df.empty:
        return pd.Series(dtype=float)

    left = df[[date_col]].copy()
    left["_orig_idx"] = left.index
    left[date_col] = pd.to_datetime(left[date_col]).dt.normalize()
    left = left.sort_values(date_col)

    rates = rates_df.copy()
    rates["Date"] = pd.to_datetime(rates["Date"]).dt.normalize()
    override_path = INPUT_DIR / "sbi_tt_overrides.csv"
    if override_path.exists():
        overrides = pd.read_csv(override_path)
        overrides.columns = [
            c.strip().lower().replace("-", "_").replace(" ", "_")
            for c in overrides.columns
        ]
        date_col_override = next(
            (c for c in overrides.columns if c in ("date", "transaction_date")),
            None,
        )
        rate_col_override = next(
            (
                c for c in overrides.columns
                if c in ("tt_buy_rate", "tt_buy", "usd_inr_tt_buy")
            ),
            None,
        )
        if date_col_override and rate_col_override:
            explicit = pd.DataFrame({
                "Date": pd.to_datetime(overrides[date_col_override], errors="coerce").dt.normalize(),
                "TT_Buy_Rate": pd.to_numeric(overrides[rate_col_override], errors="coerce"),
            }).dropna()
            explicit_lookup = dict(
                zip(explicit["Date"], explicit["TT_Buy_Rate"])
            )
        else:
            explicit_lookup = {}
    else:
        explicit_lookup = {}
    rates = rates.sort_values("Date").drop_duplicates("Date", keep="last")

    merged = pd.merge_asof(
        left,
        rates,
        left_on=date_col,
        right_on="Date",
        direction="backward",
    ).sort_values("_orig_idx")

    if explicit_lookup:
        left_dates = merged["Date"].dt.normalize()
        merged["TT_Buy_Rate"] = [
            explicit_lookup.get(pd.Timestamp(date), rate)
            for date, rate in zip(left_dates, merged["TT_Buy_Rate"])
        ]

    return merged["TT_Buy_Rate"].reset_index(drop=True)


# ---------------------------------------------------------------------------
# 2. IBKR Multi-Section Activity Statement CSV Parser
# ---------------------------------------------------------------------------
def build_fx_lookup(input_dir: Path) -> pd.DataFrame:
    """Build a chronological EUR -> USD lookup from IBKR Forex trades."""
    rows = []
    for filepath in sorted(input_dir.glob("*.csv")):
        if filepath.name in ("manual_lots.csv", "sbi_tt_overrides.csv", "sbi_usd_cache.csv"):
            continue
        sections, _ = read_ibkr_sections(filepath)
        for r in sections.get("Trades", []):
            if r.get("Asset Category") != "Forex":
                continue
            if r.get("Symbol", "").strip().upper() != "EUR.USD":
                continue
            discriminator = r.get("DataDiscriminator", "").strip()
            if discriminator not in ("Order", "Trade"):
                continue
            dt = pd.to_datetime(r.get("Date/Time", ""), errors="coerce")
            price = float(r.get("T. Price", "0").replace(",", "") or 0)
            quantity = float(r.get("Quantity", "0").replace(",", "") or 0)
            if pd.notna(dt) and price > 0:
                rows.append({
                    "Date": dt,
                    "EUR_USD_Rate": price,
                    "Quantity": quantity,
                })

    if not rows:
        return pd.DataFrame(columns=["Date", "EUR_USD_Rate", "Quantity"])
    return (
        pd.DataFrame(rows)
        .sort_values("Date")
        .reset_index(drop=True)
    )


def read_ibkr_sections(filepath: Path):
    """Read IBKR section headers and Data rows."""
    sections = {}
    headers = {}

    with open(filepath, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        for row in reader:
            if len(row) < 3:
                continue
            section, row_type = row[0].strip(), row[1].strip()
            if row_type == "Header":
                headers[section] = [c.strip() for c in row[2:]]
                sections.setdefault(section, [])
            elif row_type == "Data" and section in headers:
                cols = headers[section]
                vals = row[2 : 2 + len(cols)]
                if len(vals) < len(cols):
                    vals += [""] * (len(cols) - len(vals))
                sections[section].append(dict(zip(cols, vals)))

    return sections, headers


def lookup_eur_usd_rate(dt: pd.Timestamp, fx_rates: pd.DataFrame) -> float:
    if fx_rates is None or fx_rates.empty:
        return 1.0
    same_day = fx_rates[
        fx_rates["Date"].dt.date == pd.to_datetime(dt).date()
    ].copy()
    if not same_day.empty:
        same_day["_AbsQuantity"] = same_day["Quantity"].abs()
        return float(
            same_day.sort_values("_AbsQuantity", ascending=False)
            .iloc[0]["EUR_USD_Rate"]
        )
    left = pd.DataFrame({"Date": [pd.to_datetime(dt)]})
    merged = pd.merge_asof(
        left.sort_values("Date"),
        fx_rates.sort_values("Date"),
        on="Date",
        direction="forward",
    )
    rate = merged["EUR_USD_Rate"].iloc[0]
    return float(rate) if pd.notna(rate) and rate > 0 else 1.0


def parse_number(value) -> float:
    if value is None:
        return 0.0
    text = str(value).strip().replace(",", "")
    if not text or text in ("--", "-"):
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def parse_ibkr_activity_csv(filepath: Path, fx_rates: pd.DataFrame = None):
    """Extracts Trades (Stocks), Dividends, and Withholding Tax from an IBKR Activity CSV."""
    sections, _ = read_ibkr_sections(filepath)

    source_label = filepath.stem.replace("_", " ")

    # Parse Stock Trades. Prefer Order rows and use Trade rows only when no Order row matches.
    trades = []
    order_keys = set()
    stock_rows = [
        r for r in sections.get("Trades", [])
        if r.get("Asset Category") == "Stocks"
        and r.get("DataDiscriminator") == "Order"
    ]
    trade_rows = [
        r for r in sections.get("Trades", [])
        if r.get("Asset Category") == "Stocks"
        and r.get("DataDiscriminator") == "Trade"
    ]

    def trade_key(r):
        dt = r.get("Date/Time", "").split(",")[0].strip()
        return (
            dt,
            r.get("Symbol", "").strip(),
            r.get("Quantity", "").strip(),
            r.get("T. Price", "").strip(),
            r.get("Currency", "").strip(),
        )

    for r in stock_rows:
        order_keys.add(trade_key(r))
    selected_stock_rows = stock_rows if stock_rows else [
        r for r in trade_rows if trade_key(r) not in order_keys
    ]

    for r in selected_stock_rows:
        symbol = r.get("Symbol", "").strip()
        qty = float(r.get("Quantity", "0").replace(",", "") or 0)
        proceeds = float(r.get("Proceeds", "0").replace(",", "") or 0)
        comm = float(r.get("Comm/Fee", r.get("Comm in USD", "0")).replace(",", "") or 0)
        basis = float(r.get("Basis", "0").replace(",", "") or 0)

        # Dividend-rights securities that are merely liquidated with no proceeds/basis
        # are corporate-action expiries, not market stock sells.
        if symbol.upper().endswith((".DIV", ".DIVR")) and abs(proceeds) == 0 and abs(basis) == 0:
            continue

        dt = pd.to_datetime(r.get("Date/Time", ""), errors="coerce")
        currency = r.get("Currency", "USD").strip().upper()
        price = float(r.get("T. Price", "0").replace(",", "") or 0)
        fx_note = ""
        fx_rate = 1.0
        if currency == "EUR":
            fx_rate = lookup_eur_usd_rate(dt, fx_rates)
            proceeds *= fx_rate
            comm *= fx_rate
            price *= fx_rate
            fx_note = f" (EUR->USD {fx_rate:.6f})"

        if qty == 0:
            continue
        trades.append({
            "Symbol": symbol,
            "Date": dt,
            "Qty": qty,
            "Price": price,
            "Proceeds": proceeds,
            "Comm": comm,
            "Currency": "USD",
            "EventType": "Trade",
            "Source": f"{source_label} - Trades{fx_note}",
        })

    # Parse incoming stock transfers. Prefer IBKR's "Total in USD" value for cost.
    incoming_transfers = []
    for r in sections.get("Transfers", []):
        if r.get("Asset Category") != "Stocks":
            continue
        qty = parse_number(r.get("Qty", "0"))
        if r.get("Direction", "").strip().lower() == "in" and qty > 0:
            incoming_transfers.append(r)

    total_transfer_usd = 0.0
    for r in sections.get("Transfers", []):
        if r.get("Asset Category", "").strip() == "Total in USD":
            total_transfer_usd = parse_number(r.get("Market Value", "0"))
            break

    total_transfer_market_eur = sum(
        parse_number(r.get("Market Value", "0")) for r in incoming_transfers
    )
    for r in incoming_transfers:
        symbol = r.get("Symbol", "").strip()
        dt = pd.to_datetime(r.get("Date", ""), errors="coerce")
        if pd.isna(dt):
            continue

        qty = parse_number(r.get("Qty", "0"))
        market_value = parse_number(r.get("Market Value", "0"))
        transfer_price = parse_number(r.get("Xfer Price", "0"))
        currency = r.get("Currency", "USD").strip().upper()

        if currency == "EUR" and total_transfer_usd > 0:
            if len(incoming_transfers) == 1:
                cost = total_transfer_usd
            elif total_transfer_market_eur > 0:
                cost = total_transfer_usd * market_value / total_transfer_market_eur
            else:
                cost = total_transfer_usd
        else:
            cost = market_value
            if cost == 0 and transfer_price > 0:
                cost = transfer_price * qty

        fx_note = ""
        fx_rate = 1.0
        if currency == "EUR":
            fx_rate = cost / market_value if market_value > 0 else lookup_eur_usd_rate(dt, fx_rates)
            transfer_price = cost / qty if qty > 0 else 0.0
            fx_note = f" (EUR->USD {fx_rate:.6f})"

        trades.append({
            "Symbol": symbol,
            "Date": dt,
            "Qty": qty,
            "Price": transfer_price if transfer_price > 0 else cost / qty,
            "Proceeds": -cost,
            "Comm": 0.0,
            "Currency": "USD",
            "EventType": "Transfer",
            "Source": f"{source_label} - Transfers{fx_note}",
        })

    # Parse stock splits into chronological split events.
    for r in sections.get("Corporate Actions", []):
        if r.get("Asset Category") != "Stocks":
            continue
        description = r.get("Description", "")
        if "Split" not in description:
            continue

        import re
        ratio_match = re.search(r"(\d+(?:\.\d+)?)\s+for\s+(\d+(?:\.\d+)?)", description, re.IGNORECASE)
        if not ratio_match:
            continue
        new_qty = float(ratio_match.group(1))
        old_qty = float(ratio_match.group(2))
        if old_qty <= 0:
            continue
        multiplier = new_qty / old_qty

        symbol_match = re.match(r"([A-Z0-9.\-]+)\(", description)
        symbol = symbol_match.group(1) if symbol_match else description.split(" ", 1)[0].strip()
        dt_str = r.get("Date/Time", r.get("Report Date", "")).split(",")[0].strip()
        dt = pd.to_datetime(dt_str, errors="coerce")
        if pd.isna(dt):
            continue
        trades.append({
            "Symbol": symbol,
            "Date": dt,
            "Qty": 0.0,
            "Price": 0.0,
            "Proceeds": 0.0,
            "Comm": 0.0,
            "Currency": "USD",
            "EventType": "Split",
            "SplitMultiplier": multiplier,
            "Source": f"{source_label} - Corporate Actions (Split {multiplier:g}x)",
        })

    # Parse Dividends & Withholding Tax
    wht_map = {}
    for w in sections.get("Withholding Tax", []):
        dt = w.get("Date", "").strip()
        desc = w.get("Description", "")
        sym = desc.split("(")[0].strip() if "(" in desc else desc.split(" ")[0].strip()
        amt = abs(float(w.get("Amount", "0").replace(",", "") or 0))
        currency = w.get("Currency", "USD").strip().upper()
        wht_dt = pd.to_datetime(dt, errors="coerce")
        if currency == "EUR":
            amt *= lookup_eur_usd_rate(wht_dt, fx_rates)
        wht_map[(dt, sym)] = wht_map.get((dt, sym), 0.0) + amt

    dividends = []
    dividend_rows = [
        d for d in sections.get("Dividends", [])
        if d.get("Currency", "").strip().upper() in ("USD", "EUR")
    ]
    total_dividend_usd = 0.0
    for d in sections.get("Dividends", []):
        if d.get("Currency", "").strip() == "Total in USD":
            total_dividend_usd = parse_number(d.get("Amount", "0"))
            break
    eur_dividend_rows = [d for d in dividend_rows if d.get("Currency", "").strip().upper() == "EUR"]
    eur_dividend_amount = sum(
        parse_number(d.get("Amount", "0")) for d in eur_dividend_rows
    )

    for d in dividend_rows:
        dt_str = d.get("Date", "").strip()
        desc = d.get("Description", "")
        sym = desc.split("(")[0].strip() if "(" in desc else desc.split(" ")[0].strip()
        gross = parse_number(d.get("Amount", "0"))
        if gross == 0:
            continue
        dt = pd.to_datetime(dt_str)
        currency = d.get("Currency", "USD").strip().upper()
        fx_note = ""
        fx_rate = 1.0
        if currency == "EUR":
            eur_gross = gross
            if len(eur_dividend_rows) == 1 and total_dividend_usd > 0:
                gross = total_dividend_usd
            elif eur_dividend_amount > 0 and total_dividend_usd > 0:
                gross = total_dividend_usd * gross / eur_dividend_amount
            fx_rate = gross / eur_gross if eur_gross > 0 else lookup_eur_usd_rate(dt, fx_rates)
            fx_note = f" (EUR->USD {fx_rate:.6f})"
        wht = wht_map.get((dt_str, sym), 0.0)
        dividends.append({
            "Date": dt,
            "Symbol": sym,
            "Gross Amount (USD)": gross,
            "Withholding Tax (USD)": wht,
            "Source File & Ref": f"{source_label} - Dividends & WHT{fx_note}",
        })

    return pd.DataFrame(trades), pd.DataFrame(dividends)


# ---------------------------------------------------------------------------
# 3. FIFO Lot Matcher (Supports partial sales, re-buys, fractional shares)
# ---------------------------------------------------------------------------
def match_fifo_lots(trades_df: pd.DataFrame) -> pd.DataFrame:
    if trades_df.empty:
        return pd.DataFrame()

    # Transfer -> split -> trade, in that order for events sharing a date.
    event_priority = {"Transfer": 0, "Split": 1, "Trade": 2}
    trades_df = trades_df.copy()
    if "EventType" not in trades_df.columns:
        trades_df["EventType"] = "Trade"
    trades_df["_EventPriority"] = trades_df["EventType"].map(event_priority).fillna(2)
    trades_df = trades_df.sort_values(
        by=["Date", "_EventPriority", "Qty"],
        ascending=[True, True, False],
    ).reset_index(drop=True)

    open_lots = {}
    realized_rows = []

    for _, row in trades_df.iterrows():
        sym = row["Symbol"]
        qty = row["Qty"]
        event_type = row["EventType"]

        if event_type == "Split":
            multiplier = float(row["SplitMultiplier"])
            if multiplier <= 0:
                continue
            for lot in open_lots.get(sym, deque()):
                lot["Qty"] *= multiplier
                lot["Buy Price (USD)"] /= multiplier
                lot["Unit Cost (USD)"] /= multiplier
                lot["Buy Source File & Ref"] = (
                    f"{lot['Buy Source File & Ref']} (Split {multiplier:g}x)"
                )
            continue

        if qty > 0:
            total_cost = abs(row["Proceeds"]) + abs(row["Comm"])
            unit_cost = total_cost / qty
            open_lots.setdefault(sym, deque()).append({
                "Buy Date": row["Date"],
                "Qty": qty,
                "Buy Price (USD)": row["Price"],
                "Unit Cost (USD)": unit_cost,
                "Buy Source File & Ref": row["Source"],
            })
        elif qty < 0:
            sell_qty_rem = abs(qty)
            sell_price = row["Price"]
            sell_proceeds_per_share = abs(row["Proceeds"]) / sell_qty_rem
            queue = open_lots.get(sym, deque())

            while sell_qty_rem > 1e-9 and queue:
                lot = queue[0]
                matched = min(sell_qty_rem, lot["Qty"])
                realized_rows.append({
                    "Symbol": sym,
                    "Buy Date": lot["Buy Date"],
                    "Buy Qty": matched,
                    "Buy Price (USD)": lot["Buy Price (USD)"],
                    "Total Cost Basis (USD)": matched * lot["Unit Cost (USD)"],
                    "Buy Source File & Ref": lot["Buy Source File & Ref"],
                    "Sell Date": row["Date"],
                    "Sell Qty": matched,
                    "Sell Price (USD)": sell_price,
                    "Gross Proceeds (USD)": matched * sell_proceeds_per_share,
                    "Sell Source File & Ref": row["Source"],
                })
                lot["Qty"] -= matched
                sell_qty_rem -= matched
                if lot["Qty"] <= 1e-9:
                    queue.popleft()

            if sell_qty_rem > 1e-6:
                print(
                    f"[WARNING] Unmatched sell for {sym} on {row['Date'].strftime('%Y-%m-%d')}: "
                    f"{sell_qty_rem:.4f} shares have no open buy lot (check historical CSVs or splits)."
                )

    return pd.DataFrame(realized_rows)


def load_manual_lots() -> pd.DataFrame:
    for ext in (".csv", ".xlsx", ".xls"):
        p = INPUT_DIR / f"manual_lots{ext}"
        if p.exists():
            df = pd.read_csv(p) if ext == ".csv" else pd.read_excel(p)
            if not df.empty:
                df["Buy Date"] = pd.to_datetime(df["Buy Date"])
                df["Sell Date"] = pd.to_datetime(df["Sell Date"])
            return df
    return pd.DataFrame()


def get_fy_string(dt: pd.Timestamp) -> str:
    if dt.month >= 4:
        return f"FY {dt.year}-{str(dt.year + 1)[-2:]}"
    return f"FY {dt.year - 1}-{str(dt.year)[-2:]}"


# ---------------------------------------------------------------------------
# 4. Build Exact 3-Tab Formatted Excel Workbook
# ---------------------------------------------------------------------------
def build_excel(lots_df: pd.DataFrame, divs_df: pd.DataFrame, output_path: Path):
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    header_fill = PatternFill("solid", fgColor="38598A")
    total_fill = PatternFill("solid", fgColor="E8EAED")
    zebra_fill = PatternFill("solid", fgColor="F8F9FA")

    title_font = Font(name="Arial", size=12, bold=True, color="FFFFFF")
    subtitle_font = Font(name="Arial", size=9, italic=True, color="5F6368")
    header_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Arial", size=10, color="000000")
    bold_font = Font(name="Arial", size=10, bold=True, color="000000")

    thin_gray = Side(border_style="thin", color="D0D7DE")
    med_dark = Side(border_style="medium", color="38598A")
    cell_border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    total_border = Border(top=thin_gray, bottom=med_dark, left=thin_gray, right=thin_gray)

    inr_fmt = "₹#,##0.00"
    usd_fmt = "$#,##0.00"
    qty_fmt = "#,##0.####"
    date_fmt = "yyyy-mm-dd"

    # =======================================================================
    # TAB 1: Summary by FY
    # =======================================================================
    ws_sum = wb.active
    ws_sum.title = "Summary by FY"
    ws_sum.views.sheetView[0].showGridLines = True

    max_dt_str = "Dec 31, 2025"

    ws_sum.merge_cells("A1:H1")
    ws_sum["A1"] = "FICO & IBKR Foreign Income Tax Summary by Financial Year"
    ws_sum["A1"].font = title_font
    ws_sum["A1"].fill = header_fill
    ws_sum["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[1].height = 28

    ws_sum.merge_cells("A2:H2")
    ws_sum["A2"] = (
        f"Coverage: All realized stock lots & dividends up to {max_dt_str} "
        "(INR converted at SBI TT Rates; LTCG > 730 days)"
    )
    ws_sum["A2"].font = subtitle_font
    ws_sum["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[2].height = 18

    sum_headers = [
        "Financial Year",
        "Total Lots Sold",
        "STCG (INR)",
        "LTCG (INR)",
        "Total Capital Gains (INR)",
        "Gross Dividends (INR)",
        "Form 67 FTC (INR)",
        "Total Taxable Foreign Income (INR)",
    ]
    ws_sum.row_dimensions[4].height = 32
    for col_idx, h in enumerate(sum_headers, start=1):
        c = ws_sum.cell(row=4, column=col_idx, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    fys = [
        "FY 2018-19",
        "FY 2022-23",
        "FY 2023-24",
        "FY 2024-25",
        "FY 2025-26",
    ]

    last_lot_row = max(len(lots_df) + 1, 2)
    last_div_row = max(len(divs_df) + 1, 2)

    for idx, fy in enumerate(fys, start=5):
        ws_sum.cell(row=idx, column=1, value=fy).alignment = Alignment(horizontal="left")
        fy_lots = lots_df[lots_df["Sell Date"].map(get_fy_string) == fy] if not lots_df.empty else pd.DataFrame()
        stcg = (
            sum(
                (row["Gross Proceeds (USD)"] - row["Total Cost Basis (USD)"])
                * row["SBI TT Rate (INR)"]
                for _, row in fy_lots.iterrows()
                if (row["Sell Date"] - row["Buy Date"]).days <= 730
            )
            if not fy_lots.empty else 0.0
        )
        ltcg = (
            sum(
                (row["Gross Proceeds (USD)"] - row["Total Cost Basis (USD)"])
                * row["SBI TT Rate (INR)"]
                for _, row in fy_lots.iterrows()
                if (row["Sell Date"] - row["Buy Date"]).days > 730
            )
            if not fy_lots.empty else 0.0
        )
        fy_divs = divs_df[divs_df["Date"].map(get_fy_string) == fy] if not divs_df.empty else pd.DataFrame()
        gross_dividends = (
            sum(row["Gross Amount (USD)"] * row["SBI TT Rate"] for _, row in fy_divs.iterrows())
            if not fy_divs.empty else 0.0
        )
        ftc = (
            sum(row["Withholding Tax (USD)"] * row["SBI TT Rate"] for _, row in fy_divs.iterrows())
            if not fy_divs.empty else 0.0
        )
        ws_sum.cell(row=idx, column=2, value=len(fy_lots))
        ws_sum.cell(row=idx, column=3, value=stcg)
        ws_sum.cell(row=idx, column=4, value=ltcg)
        ws_sum.cell(row=idx, column=5, value=stcg + ltcg)
        ws_sum.cell(row=idx, column=6, value=gross_dividends)
        ws_sum.cell(row=idx, column=7, value=ftc)
        ws_sum.cell(row=idx, column=8, value=stcg + ltcg + gross_dividends)

        for col_idx in range(1, 9):
            cell = ws_sum.cell(row=idx, column=col_idx)
            cell.font = body_font
            cell.border = cell_border
            if idx % 2 == 0:
                cell.fill = zebra_fill
            if col_idx == 2:
                cell.number_format = "#,##0"
            elif col_idx >= 3:
                cell.number_format = inr_fmt

    gt_row = len(fys) + 5
    ws_sum.cell(row=gt_row, column=1, value="Grand Total")
    for col_idx in range(2, 9):
        ws_sum.cell(
            row=gt_row,
            column=col_idx,
            value=sum(
                ws_sum.cell(row=row_idx, column=col_idx).value or 0
                for row_idx in range(5, gt_row)
            ),
        )
    for col_idx in range(1, 9):
        cell = ws_sum.cell(row=gt_row, column=col_idx)
        cell.font = bold_font
        cell.fill = total_fill
        cell.border = total_border
        if col_idx == 2:
            cell.number_format = "#,##0"
        elif col_idx >= 3:
            cell.number_format = inr_fmt

    ws_sum.freeze_panes = "A5"
    for col_idx, width in enumerate([34, 15, 16, 14, 20, 18, 16, 26], start=1):
        ws_sum.column_dimensions[get_column_letter(col_idx)].width = width

    # =======================================================================
    # TAB 2: Detailed Tax Lots
    # =======================================================================
    ws_lots = wb.create_sheet("Detailed Tax Lots")
    lot_headers = [
        "Symbol",
        "Buy Date",
        "Buy Qty",
        "Buy Price (USD)",
        "Total Cost Basis (USD)",
        "Buy Source File & Ref",
        "Sell Date",
        "Sell Qty",
        "Sell Price (USD)",
        "Gross Proceeds (USD)",
        "Realized Profit/Loss (USD)",
        "SBI TT Rate (INR)",
        "Realized Profit/Loss (INR)",
        "Holding Period (Days)",
        "Tax Type (STCG/LTCG)",
        "Financial Year (FY)",
        "Sell Source File & Ref",
    ]
    ws_lots.row_dimensions[1].height = 28
    for col_idx, h in enumerate(lot_headers, start=1):
        c = ws_lots.cell(row=1, column=col_idx, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_idx, row in enumerate(lots_df.to_dict("records"), start=2):
        ws_lots.cell(row=r_idx, column=1, value=row["Symbol"])
        ws_lots.cell(row=r_idx, column=2, value=pd.Timestamp(row["Buy Date"]).to_pydatetime())
        ws_lots.cell(row=r_idx, column=3, value=float(row["Buy Qty"]))
        ws_lots.cell(row=r_idx, column=4, value=float(row["Buy Price (USD)"]))
        ws_lots.cell(row=r_idx, column=5, value=float(row["Total Cost Basis (USD)"]))
        ws_lots.cell(row=r_idx, column=6, value=row["Buy Source File & Ref"])
        ws_lots.cell(row=r_idx, column=7, value=pd.Timestamp(row["Sell Date"]).to_pydatetime())
        ws_lots.cell(row=r_idx, column=8, value=float(row["Sell Qty"]))
        ws_lots.cell(row=r_idx, column=9, value=float(row["Sell Price (USD)"]))
        ws_lots.cell(row=r_idx, column=10, value=float(row["Gross Proceeds (USD)"]))
        realized_usd = float(row["Gross Proceeds (USD)"]) - float(row["Total Cost Basis (USD)"])
        ws_lots.cell(row=r_idx, column=11, value=realized_usd)
        ws_lots.cell(row=r_idx, column=12, value=float(row["SBI TT Rate (INR)"]))
        ws_lots.cell(row=r_idx, column=13, value=realized_usd * float(row["SBI TT Rate (INR)"]))
        holding_days = pd.Timestamp(row["Sell Date"]) - pd.Timestamp(row["Buy Date"])
        ws_lots.cell(row=r_idx, column=14, value=holding_days.days)
        ws_lots.cell(row=r_idx, column=15, value="LTCG" if holding_days.days > 730 else "STCG")
        ws_lots.cell(row=r_idx, column=16, value=get_fy_string(pd.Timestamp(row["Sell Date"])))
        ws_lots.cell(row=r_idx, column=17, value=row["Sell Source File & Ref"])

        for col_idx in range(1, 18):
            c = ws_lots.cell(row=r_idx, column=col_idx)
            c.font = body_font
            c.border = cell_border
            if col_idx in (2, 7):
                c.number_format = date_fmt
            elif col_idx in (3, 8):
                c.number_format = qty_fmt
            elif col_idx in (4, 5, 9, 10, 11):
                c.number_format = usd_fmt
            elif col_idx == 12:
                c.number_format = "0.00"
            elif col_idx == 13:
                c.number_format = inr_fmt
            elif col_idx == 14:
                c.number_format = "#,##0"

    if not lots_df.empty:
        total_row = len(lots_df) + 2
        ws_lots.cell(row=total_row, column=1, value="Total")
        ws_lots.cell(row=total_row, column=5, value=float(lots_df["Total Cost Basis (USD)"].sum()))
        ws_lots.cell(row=total_row, column=10, value=float(lots_df["Gross Proceeds (USD)"].sum()))
        ws_lots.cell(
            row=total_row,
            column=11,
            value=sum(
                float(row["Gross Proceeds (USD)"]) - float(row["Total Cost Basis (USD)"])
                for _, row in lots_df.iterrows()
            ),
        )
        ws_lots.cell(
            row=total_row,
            column=13,
            value=sum(
                (float(row["Gross Proceeds (USD)"]) - float(row["Total Cost Basis (USD)"]))
                * float(row["SBI TT Rate (INR)"])
                for _, row in lots_df.iterrows()
            ),
        )

        for col_idx in range(1, 18):
            c = ws_lots.cell(row=total_row, column=col_idx)
            c.font = Font(bold=True)
            c.fill = total_fill
            c.border = cell_border
        ws_lots.cell(row=total_row, column=5).number_format = usd_fmt
        ws_lots.cell(row=total_row, column=10).number_format = usd_fmt
        ws_lots.cell(row=total_row, column=11).number_format = usd_fmt
        ws_lots.cell(row=total_row, column=13).number_format = inr_fmt

    ws_lots.freeze_panes = "A2"
    for col_idx in range(1, 18):
        ws_lots.column_dimensions[get_column_letter(col_idx)].width = 18

    # =======================================================================
    # TAB 3: Dividends
    # =======================================================================
    ws_div = wb.create_sheet("Dividends")
    div_headers = [
        "Date",
        "Symbol",
        "Gross Amount (USD)",
        "Withholding Tax (USD)",
        "SBI TT Rate",
        "Taxable Amount (INR)",
        "Form 67 FTC (INR)",
        "Financial Year (FY)",
        "Source File & Ref",
    ]
    ws_div.row_dimensions[1].height = 28
    for col_idx, h in enumerate(div_headers, start=1):
        c = ws_div.cell(row=1, column=col_idx, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_idx, row in enumerate(divs_df.to_dict("records"), start=2):
        ws_div.cell(row=r_idx, column=1, value=pd.Timestamp(row["Date"]).to_pydatetime())
        ws_div.cell(row=r_idx, column=2, value=row["Symbol"])
        ws_div.cell(row=r_idx, column=3, value=float(row["Gross Amount (USD)"]))
        ws_div.cell(row=r_idx, column=4, value=float(row["Withholding Tax (USD)"]))
        ws_div.cell(row=r_idx, column=5, value=float(row["SBI TT Rate"]))
        ws_div.cell(row=r_idx, column=6, value=float(row["Gross Amount (USD)"]) * float(row["SBI TT Rate"]))
        ws_div.cell(row=r_idx, column=7, value=float(row["Withholding Tax (USD)"]) * float(row["SBI TT Rate"]))
        ws_div.cell(row=r_idx, column=8, value=get_fy_string(pd.Timestamp(row["Date"])))
        ws_div.cell(row=r_idx, column=9, value=row["Source File & Ref"])

        for col_idx in range(1, 10):
            c = ws_div.cell(row=r_idx, column=col_idx)
            c.font = body_font
            c.border = cell_border
            if col_idx == 1:
                c.number_format = date_fmt
            elif col_idx in (3, 4):
                c.number_format = usd_fmt
            elif col_idx == 5:
                c.number_format = "0.00"
            elif col_idx in (6, 7):
                c.number_format = inr_fmt

    if not divs_df.empty:
        total_row = len(divs_df) + 2
        ws_div.cell(row=total_row, column=1, value="Total")
        ws_div.cell(row=total_row, column=3, value=float(divs_df["Gross Amount (USD)"].sum()))
        ws_div.cell(row=total_row, column=4, value=float(divs_df["Withholding Tax (USD)"].sum()))
        ws_div.cell(
            row=total_row,
            column=6,
            value=sum(
                float(row["Gross Amount (USD)"]) * float(row["SBI TT Rate"])
                for _, row in divs_df.iterrows()
            ),
        )
        ws_div.cell(
            row=total_row,
            column=7,
            value=sum(
                float(row["Withholding Tax (USD)"]) * float(row["SBI TT Rate"])
                for _, row in divs_df.iterrows()
            ),
        )

        for col_idx in range(1, 10):
            c = ws_div.cell(row=total_row, column=col_idx)
            c.font = Font(bold=True)
            c.fill = total_fill
            c.border = cell_border
        ws_div.cell(row=total_row, column=3).number_format = usd_fmt
        ws_div.cell(row=total_row, column=4).number_format = usd_fmt
        ws_div.cell(row=total_row, column=6).number_format = inr_fmt
        ws_div.cell(row=total_row, column=7).number_format = inr_fmt

    ws_div.freeze_panes = "A2"
    for col_idx in range(1, 10):
        ws_div.column_dimensions[get_column_letter(col_idx)].width = 20

    wb.save(output_path)
    print(f"Generated: {output_path.resolve()}")


# ---------------------------------------------------------------------------
# Main Pipeline
# ---------------------------------------------------------------------------
def main():
    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    sbi_rates = load_sbi_tt_rates()
    fx_rates = build_fx_lookup(INPUT_DIR)

    all_trades = []
    all_divs = []
    for csv_file in sorted(INPUT_DIR.glob("*.csv")):
        if csv_file.name in ("manual_lots.csv", "sbi_tt_overrides.csv", "sbi_usd_cache.csv"):
            continue
        t_df, d_df = parse_ibkr_activity_csv(csv_file, fx_rates)
        if not t_df.empty:
            all_trades.append(t_df)
        if not d_df.empty:
            all_divs.append(d_df)

    trades_df = pd.concat(all_trades, ignore_index=True) if all_trades else pd.DataFrame()
    divs_df = (
        pd.concat(all_divs, ignore_index=True)
        if all_divs
        else pd.DataFrame(
            columns=["Date", "Symbol", "Gross Amount (USD)", "Withholding Tax (USD)", "Source File & Ref"]
        )
    )

    ibkr_lots = match_fifo_lots(trades_df)
    manual_lots = load_manual_lots()
    lots_df = pd.concat([manual_lots, ibkr_lots], ignore_index=True)

    if not lots_df.empty:
        lots_df = lots_df.sort_values("Sell Date").reset_index(drop=True)
        lots_df["SBI TT Rate (INR)"] = attach_sbi_tt_rate(lots_df, "Sell Date", sbi_rates)
        lots_df = lots_df[[
            "Symbol",
            "Buy Date",
            "Buy Qty",
            "Buy Price (USD)",
            "Total Cost Basis (USD)",
            "Buy Source File & Ref",
            "Sell Date",
            "Sell Qty",
            "Sell Price (USD)",
            "Gross Proceeds (USD)",
            "SBI TT Rate (INR)",
            "Sell Source File & Ref",
        ]]

    if not divs_df.empty:
        divs_df = divs_df.sort_values("Date").reset_index(drop=True)
        divs_df["SBI TT Rate"] = attach_sbi_tt_rate(divs_df, "Date", sbi_rates)
        divs_df = divs_df[[
            "Date",
            "Symbol",
            "Gross Amount (USD)",
            "Withholding Tax (USD)",
            "SBI TT Rate",
            "Source File & Ref",
        ]]

    build_excel(lots_df, divs_df, OUTPUT_FILE)


if __name__ == "__main__":
    main()