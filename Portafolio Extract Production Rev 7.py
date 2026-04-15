"""
Portfolio Pipeline — Production Rev 4.3
========================================
Changes over Rev 4.2:
  L. NAV chart data source changed from portfolio_daily_summary to
     portfolio_positions (SUM grouped by snapshot_date) — ground truth.
  M. NAV chart displays all available history, not trailing 252 days.
  N. Chart redesigned: institutional styling, annotated endpoints,
     period return callout, clean spines, bottom legend, subtitle
     with date range and trading day count.

Changes from Rev 4.1 → 4.2:
  I. NAV chart (dual-axis USD + MXN) generated with matplotlib,
     embedded inline via CID in the HTML email.
  J. USDMXN FX rate added to both plain-text and HTML email.
  K. matplotlib added to dependency checklist.

Prior audit fixes (Rev 4.0 → 4.1):
  A. keyring.set_password() removed from module level
  B. keyring import moved inside load_credentials()
  C. MX_HOLIDAYS_2026 replaced with NYSE_HOLIDAYS_2026
  D. Holiday guard updated to reference NYSE_HOLIDAYS_2026
  E. LOGO_URL replaced with inline base64 (removed in 4.1)
  F. FX rate cell (AA52) documented explicitly in CONFIG section
  G. engine.dispose() de-duplicated — single call in finally block only
  H. Annual maintenance reminder added for NYSE holidays
"""

# =========================
# IMPORTS
# =========================

import io
import os
import re
import sys
import ssl
import time
import base64
import logging
import datetime
import smtplib
import platform
import urllib.request
from decimal import Decimal, getcontext
from datetime import date, timedelta
from email import encoders
from email.mime.base import MIMEBase
from email.mime.image import MIMEImage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

import gspread
import numpy as np
import pandas as pd
import requests
import matplotlib
matplotlib.use("Agg")                    # headless — no display needed
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker as mticker
from google.oauth2.service_account import Credentials
from sqlalchemy import create_engine, text

# =========================
# OS-AWARE PATHS
# =========================

IS_WINDOWS = platform.system() == "Windows"

if IS_WINDOWS:
    LOG_PATH         = os.path.join(os.path.dirname(os.path.abspath(__file__)), "portfolio_pipeline.log")
    CREDENTIALS_PATH = r"D:\Desktop\Economia\Python\Portafolio\credentials.json"
    ENV_PATH         = None
else:
    LOG_PATH         = "/var/log/portfolio_pipeline.log"
    CREDENTIALS_PATH = "/home/alvaro/portfolio/credentials.json"
    ENV_PATH         = "/home/alvaro/portfolio/.env"

# =========================
# LOGGING — file + stdout
# =========================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(LOG_PATH),
        logging.StreamHandler(sys.stdout),
    ],
)

log = logging.getLogger(__name__)

# =========================
# CONFIG
# =========================

getcontext().prec = 50

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]

SPREADSHEET_NAME = "Porta. de inv."
WORKSHEET_NAME   = "Portafolio Stock Exchange"
SHEET_RANGE      = "B55:Y74"

# FX rate (USDMXN) is read from cell AA52 in the same worksheet.
# If that cell moves in the sheet, update this constant.
FX_RATE_CELL     = "AA52"

EMAIL_RECIPIENT  = os.getenv("EMAIL_RECIPIENT", "recipient@example.com")
SMTP_HOST        = os.getenv("SMTP_HOST", "smtp.example.com")
SMTP_PORT        = int(os.getenv("SMTP_PORT", 587))

# Ensure API keys are retrieved securely
FRED_API_KEY = os.getenv("FRED_API_KEY", "your_fred_api_key")

ROLLING_WINDOW   = 252   # trading days for trailing Sharpe/Sortino window

# =========================
# NYSE / NASDAQ HOLIDAYS 2026
# =========================
# Source: NYSE Group official press release (ICE), confirmed 2026 schedule.
# July 4 falls on Saturday → market observes closure on Friday July 3.
# ANNUAL MAINTENANCE: update this set every January.
# Reference: https://www.nyse.com/markets/hours-calendars

NYSE_HOLIDAYS_2026 = {
    datetime.date(2026, 1,  1),   # New Year's Day
    datetime.date(2026, 1, 19),   # Martin Luther King Jr. Day
    datetime.date(2026, 2, 16),   # Washington's Birthday (Presidents' Day)
    datetime.date(2026, 4,  3),   # Good Friday
    datetime.date(2026, 5, 25),   # Memorial Day
    datetime.date(2026, 6, 19),   # Juneteenth National Independence Day
    datetime.date(2026, 7,  3),   # Independence Day observed (Jul 4 = Saturday)
    datetime.date(2026, 9,  7),   # Labor Day
    datetime.date(2026, 11, 26),  # Thanksgiving Day
    datetime.date(2026, 12, 25),  # Christmas Day
}

# =========================
# HELPERS
# =========================

def parse_number(x) -> Decimal:
    if x is None:
        return Decimal(0)
    s = str(x).strip()
    if s == "":
        return Decimal(0)
    s = re.sub(r"[^0-9\.\-,eE+]", "", s)
    s = s.replace(",", "").replace("\u2212", "-")
    try:
        return Decimal(s)
    except Exception:
        try:
            v = pd.to_numeric(s, errors="coerce")
            return Decimal(str(v)) if not pd.isna(v) else Decimal(0)
        except Exception:
            return Decimal(0)


def decimal_to_float(d):
    return float(d) if isinstance(d, Decimal) else float(d)


def _fmt_ratio(v) -> str:
    return f"{v:.4f}" if v is not None else "N/A"


# =========================
# FRED RATE FETCHER
# =========================

FRED_SERIES = {
    "3m": "DGS3MO",
    "1y": "DGS1",
}


def _fetch_fred_rate(series_id: str) -> float:
    end   = datetime.date.today().strftime("%Y-%m-%d")
    start = (datetime.date.today() - timedelta(days=30)).strftime("%Y-%m-%d")

    url = "https://api.stlouisfed.org/fred/series/observations"
    params = {
        "series_id":         series_id,
        "api_key":           FRED_API_KEY,
        "file_type":         "json",
        "observation_start": start,
        "observation_end":   end,
        "sort_order":        "desc",
    }

    resp = requests.get(url, params=params, timeout=10)
    resp.raise_for_status()
    observations = resp.json().get("observations", [])

    for obs in observations:
        val = obs.get("value", ".")
        if val not in (".", ""):
            return float(val) / 100.0

    raise ValueError(f"No valid FRED data for series {series_id}")


def fetch_risk_free_rates(api_key: str) -> dict:
    rates = {}
    for label, series_id in FRED_SERIES.items():
        try:
            rate = _fetch_fred_rate(series_id, api_key)
            rates[label] = rate
            log.info(f"FRED {series_id} ({label}): {rate:.4f} ({rate*100:.3f}%)")
        except Exception as e:
            log.warning(f"FRED fetch failed for {series_id}: {e} — ratio will be NULL")
            rates[label] = None
    return rates


# =========================
# RISK METRICS
# =========================

def compute_ratios(daily_returns: pd.Series, rf_annual: float) -> dict:
    if daily_returns.empty or len(daily_returns) < 2:
        return {"sharpe": None, "sortino": None}

    rf_daily    = rf_annual / 252
    excess      = daily_returns - rf_daily
    mean_excess = excess.mean()
    std_excess  = excess.std()

    sharpe = float((mean_excess / std_excess) * np.sqrt(252)) if std_excess > 0 else None

    downside     = excess[excess < 0]
    downside_std = downside.std() if len(downside) > 1 else None
    sortino      = float((mean_excess / downside_std) * np.sqrt(252)) \
                   if downside_std and downside_std > 0 else None

    return {"sharpe": sharpe, "sortino": sortino}


def compute_all_risk_metrics(history_df: pd.DataFrame,
                              rf_rates: dict,
                              snapshot_date: datetime.date) -> dict:
    history_df = history_df.sort_values("snapshot_date").copy()
    history_df["daily_return"] = history_df["total_market_value_usd"].pct_change()
    returns_all = history_df["daily_return"].dropna()

    trailing         = history_df.tail(ROLLING_WINDOW)
    trailing_returns = trailing["daily_return"].dropna()

    n_all      = len(returns_all)
    n_trailing = len(trailing_returns)

    log.info(
        f"Risk metrics — full sample days: {n_all}, "
        f"trailing-{ROLLING_WINDOW} days: {n_trailing}"
    )

    result = {
        "trading_days": n_all,
        "sharpe_3m":    None,
        "sortino_3m":   None,
        "sharpe_1y":    None,
        "sortino_1y":   None,
        "rf_rate_3m":   rf_rates.get("3m"),
        "rf_rate_1y":   rf_rates.get("1y"),
    }

    if n_trailing >= ROLLING_WINDOW:
        log.info(f"Using trailing-{ROLLING_WINDOW}-day window for ratios.")
        returns_for_ratio = trailing_returns
    else:
        log.info(
            f"Fewer than {ROLLING_WINDOW} trading days available ({n_all} total). "
            f"Using full sample. Ratios are preliminary."
        )
        returns_for_ratio = returns_all

    if rf_rates.get("3m") is not None:
        r = compute_ratios(returns_for_ratio, rf_rates["3m"])
        result["sharpe_3m"]  = r["sharpe"]
        result["sortino_3m"] = r["sortino"]

    if rf_rates.get("1y") is not None:
        r = compute_ratios(returns_for_ratio, rf_rates["1y"])
        result["sharpe_1y"]  = r["sharpe"]
        result["sortino_1y"] = r["sortino"]

    return result


# =========================
# NAV CHART GENERATOR
# =========================

def generate_nav_chart(nav_df: pd.DataFrame, snapshot_date: datetime.date) -> bytes | None:
    """
    Generate a dual-axis NAV chart (USD left, MXN right) covering all
    available history from portfolio_positions aggregation.

    Parameters
    ----------
    nav_df : pd.DataFrame
        Must contain columns: snapshot_date, total_value_mxn, total_value_usd.
        Sourced from SUM("Market Value (MXN|USD)") grouped by snapshot_date
        on public.portfolio_positions.
    snapshot_date : datetime.date
        Current pipeline run date (used in subtitle).

    Returns PNG bytes on success, None if insufficient data (<2 rows).
    """
    df = nav_df.sort_values("snapshot_date").copy()

    if len(df) < 2:
        log.warning(
            f"NAV chart skipped: only {len(df)} data point(s) available "
            f"(minimum 2 required)."
        )
        return None

    df["snapshot_date"] = pd.to_datetime(df["snapshot_date"])

    # ---- Colour palette ----
    NAVY       = "#0f2044"
    BLUE       = "#1a56db"
    BLUE_LIGHT = "#dbeafe"
    AMBER      = "#b45309"
    AMBER_LIGHT = "#fef3c7"
    GREY_TEXT  = "#6b7280"
    GREY_GRID  = "#e5e7eb"
    WHITE      = "#ffffff"

    # ---- Figure & axes ----
    fig, ax_usd = plt.subplots(figsize=(7.2, 3.6), dpi=170)
    fig.patch.set_facecolor(WHITE)
    ax_usd.set_facecolor(WHITE)
    ax_mxn = ax_usd.twinx()

    # ---- Plot USD (left axis) — solid line with gradient fill ----
    ax_usd.plot(
        df["snapshot_date"], df["total_value_usd"],
        color=BLUE, linewidth=1.6, label="NAV (USD)", zorder=3,
    )
    ax_usd.fill_between(
        df["snapshot_date"], df["total_value_usd"],
        alpha=0.12, color=BLUE, zorder=2,
    )

    # ---- Plot MXN (right axis) — dashed line ----
    ax_mxn.plot(
        df["snapshot_date"], df["total_value_mxn"],
        color=AMBER, linewidth=1.4, linestyle="--", label="NAV (MXN)",
        zorder=3,
    )

    # ---- Endpoint dots ----
    last = df.iloc[-1]
    first = df.iloc[0]
    ax_usd.scatter(
        last["snapshot_date"], last["total_value_usd"],
        color=BLUE, s=28, zorder=5, edgecolors=WHITE, linewidths=0.8,
    )
    ax_mxn.scatter(
        last["snapshot_date"], last["total_value_mxn"],
        color=AMBER, s=28, zorder=5, edgecolors=WHITE, linewidths=0.8,
    )

    # ---- Endpoint value annotations ----
    ax_usd.annotate(
        f"${last['total_value_usd']:,.0f}",
        xy=(last["snapshot_date"], last["total_value_usd"]),
        xytext=(6, 8), textcoords="offset points",
        fontsize=7.5, fontweight="bold", color=BLUE,
        ha="left", va="bottom",
    )
    ax_mxn.annotate(
        f"${last['total_value_mxn']:,.0f}",
        xy=(last["snapshot_date"], last["total_value_mxn"]),
        xytext=(6, -12), textcoords="offset points",
        fontsize=7.5, fontweight="bold", color=AMBER,
        ha="left", va="top",
    )

    # ---- Period return callout (USD) ----
    usd_first = first["total_value_usd"]
    usd_last  = last["total_value_usd"]
    if usd_first and usd_first > 0:
        pct_return = ((usd_last / usd_first) - 1) * 100
        sign       = "+" if pct_return >= 0 else ""
        ret_color  = "#16a34a" if pct_return >= 0 else "#dc2626"
        ax_usd.text(
            0.01, 0.96,
            f"Period Return (USD): {sign}{pct_return:.2f}%",
            transform=ax_usd.transAxes,
            fontsize=7.5, fontweight="bold", color=ret_color,
            ha="left", va="top",
            bbox=dict(
                boxstyle="round,pad=0.3",
                facecolor=WHITE, edgecolor=GREY_GRID, alpha=0.95,
            ),
        )

    # ---- Axis formatting — USD (left) ----
    ax_usd.set_ylabel(
        "USD", fontsize=9, fontweight="bold", color=BLUE,
        labelpad=8,
    )
    ax_usd.tick_params(
        axis="y", labelcolor=BLUE, labelsize=7.5, length=0, pad=4,
    )
    ax_usd.yaxis.set_major_formatter(
        mticker.FuncFormatter(lambda x, _: f"${x:,.0f}")
    )

    # ---- Axis formatting — MXN (right) ----
    ax_mxn.set_ylabel(
        "MXN", fontsize=9, fontweight="bold", color=AMBER,
        labelpad=8,
    )
    ax_mxn.tick_params(
        axis="y", labelcolor=AMBER, labelsize=7.5, length=0, pad=4,
    )
    ax_mxn.yaxis.set_major_formatter(
        mticker.FuncFormatter(lambda x, _: f"${x:,.0f}")
    )

    # ---- X-axis ----
    ax_usd.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax_usd.xaxis.set_major_locator(mdates.MonthLocator(interval=1))
    ax_usd.tick_params(axis="x", labelsize=7, length=0, pad=6)
    plt.setp(ax_usd.xaxis.get_majorticklabels(), rotation=45, ha="right")

    # ---- Grid — horizontal only, subtle ----
    ax_usd.grid(
        axis="y", color=GREY_GRID, linewidth=0.5,
        linestyle="-", alpha=0.7,
    )
    ax_usd.set_axisbelow(True)

    # ---- Clean spines ----
    for spine in ax_usd.spines.values():
        spine.set_visible(False)
    for spine in ax_mxn.spines.values():
        spine.set_visible(False)

    # ---- Title + subtitle ----
    n_days    = len(df)
    first_str = first["snapshot_date"].strftime("%b %d, %Y")
    last_str  = last["snapshot_date"].strftime("%b %d, %Y")

    fig.text(
        0.06, 0.97,
        "Net Asset Value",
        fontsize=12, fontweight="bold", color=NAVY,
        ha="left", va="top",
    )
    fig.text(
        0.06, 0.925,
        f"{first_str}  —  {last_str}   ({n_days} trading days)",
        fontsize=7.5, color=GREY_TEXT,
        ha="left", va="top",
    )

    # ---- Legend — bottom center, compact ----
    lines_usd, labels_usd = ax_usd.get_legend_handles_labels()
    lines_mxn, labels_mxn = ax_mxn.get_legend_handles_labels()
    legend = ax_usd.legend(
        lines_usd + lines_mxn, labels_usd + labels_mxn,
        loc="lower center", bbox_to_anchor=(0.5, -0.32),
        ncol=2, fontsize=7.5, frameon=False,
        handlelength=2.2, columnspacing=3.0,
    )

    # ---- Layout ----
    fig.subplots_adjust(top=0.86, bottom=0.22, left=0.12, right=0.88)

    buf = io.BytesIO()
    fig.savefig(buf, format="png", bbox_inches="tight", facecolor=WHITE)
    plt.close(fig)
    buf.seek(0)

    png_bytes = buf.getvalue()
    log.info(f"NAV chart generated: {len(png_bytes):,} bytes, {n_days} trading days plotted.")
    return png_bytes


# =========================
# EMAIL BUILDERS
# =========================

def _build_plain_body(agg, asset_type_summary, risk_metrics, snap_date, fx_rate) -> str:
    lines = []
    lines.append(f"Portfolio Snapshot — {snap_date}")
    lines.append("=" * 56)
    lines.append("")
    lines.append("PORTFOLIO SUMMARY")
    lines.append(f"  Total Market Value : MXN {float(agg['total_market_value_mxn']):>15,.2f}")
    lines.append(f"  Total Market Value : USD {float(agg['total_market_value_usd']):>15,.2f}")
    lines.append(f"  Total Cost Basis   : MXN {float(agg['total_cost_mxn']):>15,.2f}")
    lines.append(f"  P&L Today          : MXN {float(agg['total_pnl_today_mxn']):>15,.2f}")
    lines.append(f"  P&L All-Time       : MXN {float(agg['total_pnl_alltime_mxn']):>15,.2f}")
    lines.append(f"  USDMXN Rate        :     {float(fx_rate):>15,.4f}")
    lines.append("")
    lines.append("RISK METRICS (USD returns vs FRED Treasuries)")
    rf3 = risk_metrics["rf_rate_3m"]
    rf1 = risk_metrics["rf_rate_1y"]
    lines.append(f"  Trading Days in Sample : {risk_metrics['trading_days']}")
    lines.append(f"  Risk-Free Rate  3M     : {(rf3 or 0)*100:.3f}%")
    lines.append(f"  Risk-Free Rate  1Y     : {(rf1 or 0)*100:.3f}%")
    lines.append("")
    lines.append(
        f"  {'Metric':<18} {'vs 3M T-Bill':>14} {'vs 1Y Treasury':>16}"
    )
    lines.append("  " + "-" * 52)
    lines.append(
        f"  {'Sharpe Ratio':<18} "
        f"{_fmt_ratio(risk_metrics['sharpe_3m']):>14} "
        f"{_fmt_ratio(risk_metrics['sharpe_1y']):>16}"
    )
    lines.append(
        f"  {'Sortino Ratio':<18} "
        f"{_fmt_ratio(risk_metrics['sortino_3m']):>14} "
        f"{_fmt_ratio(risk_metrics['sortino_1y']):>16}"
    )
    if risk_metrics["trading_days"] < ROLLING_WINDOW:
        lines.append("")
        lines.append(
            f"  NOTE: Sample has {risk_metrics['trading_days']} days "
            f"(< {ROLLING_WINDOW} threshold). Ratios are preliminary."
        )
    lines.append("")
    lines.append("(NAV chart is available in the HTML version of this email.)")
    lines.append("")
    lines.append("BREAKDOWN BY ASSET TYPE")
    lines.append(
        f"  {'Asset Type':<20} {'Mkt Value (MXN)':>16} "
        f"{'Cost (MXN)':>14} {'P&L Today':>12} {'P&L All-Time':>14}"
    )
    lines.append("  " + "-" * 80)
    for at, vals in sorted(asset_type_summary.items()):
        lines.append(
            f"  {at:<20} {float(vals['market_value']):>16,.2f} "
            f"{float(vals['cost']):>14,.2f} {float(vals['pnl_today']):>12,.2f} "
            f"{float(vals['pnl_alltime']):>14,.2f}"
        )
    lines.append("")
    lines.append("Full position detail is attached as portfolio_snapshot.csv")
    lines.append("")
    lines.append("\u00c1lvaro Andr\u00e9s Jasso Cant\u00fa")
    lines.append("Chief Executive Officer")
    lines.append("Phone: +52 811 499 2426")
    lines.append("Email: alvarojasso@hotmail.com")
    lines.append("Monterrey, Mexico")
    return "\n".join(lines)


def _build_html_body(agg, asset_type_summary, risk_metrics, snap_date,
                     fx_rate, has_chart: bool) -> str:

    asset_rows = ""
    for at, vals in sorted(asset_type_summary.items()):
        asset_rows += f"""
        <tr>
          <td style="padding:6px 5px;">{at}</td>
          <td style="text-align:right;padding:6px 5px;">{float(vals['market_value']):,.2f}</td>
          <td style="text-align:right;padding:6px 5px;">{float(vals['cost']):,.2f}</td>
          <td style="text-align:right;padding:6px 5px;">{float(vals['pnl_today']):,.2f}</td>
          <td style="text-align:right;padding:6px 5px;">{float(vals['pnl_alltime']):,.2f}</td>
        </tr>"""

    preliminary_note = ""
    if risk_metrics["trading_days"] < ROLLING_WINDOW:
        preliminary_note = f"""
        <tr>
          <td colspan="3" style="color:#b45309;font-size:12px;padding-top:6px;">
            &#9888; Sample has {risk_metrics['trading_days']} days
            (&lt; {ROLLING_WINDOW} threshold). Ratios are preliminary.
          </td>
        </tr>"""

    rf3 = risk_metrics["rf_rate_3m"]
    rf1 = risk_metrics["rf_rate_1y"]

    # --- NAV chart block (CID-referenced image or empty) ---
    if has_chart:
        chart_html = """
              <!-- NAV Chart -->
              <p style="margin:0 0 8px 0;font-size:13px;font-weight:bold;
                         color:#0f2044;text-transform:uppercase;
                         letter-spacing:0.8px;border-bottom:2px solid #0f2044;
                         padding-bottom:4px;">
                Net Asset Value
              </p>
              <p style="margin:0 0 20px 0;text-align:center;">
                <img src="cid:nav_chart" alt="NAV Chart"
                     style="max-width:100%;height:auto;border-radius:4px;" />
              </p>
"""
    else:
        chart_html = ""

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width,initial-scale=1.0">
</head>
<body style="margin:0;padding:0;background:#f4f4f4;font-family:Arial,sans-serif;">
  <table width="100%" cellpadding="0" cellspacing="0"
         style="background:#f4f4f4;padding:24px 0;">
    <tr>
      <td align="center">
        <table width="620" cellpadding="0" cellspacing="0"
               style="background:#ffffff;border-radius:8px;
                      box-shadow:0 2px 8px rgba(0,0,0,0.08);">

          <!-- HEADER -->
          <tr>
            <td style="background:#0f2044;border-radius:8px 8px 0 0;
                       padding:24px 32px;text-align:center;">
              <p style="margin:0;color:#ffffff;font-size:18px;
                         font-weight:bold;letter-spacing:0.5px;">
                Portfolio Snapshot &mdash; {snap_date}
              </p>
            </td>
          </tr>

          <!-- BODY -->
          <tr>
            <td style="padding:28px 32px;">

              <!-- Portfolio Summary -->
              <p style="margin:0 0 8px 0;font-size:13px;font-weight:bold;
                         color:#0f2044;text-transform:uppercase;
                         letter-spacing:0.8px;border-bottom:2px solid #0f2044;
                         padding-bottom:4px;">
                Portfolio Summary
              </p>
              <table width="100%" cellpadding="5" cellspacing="0"
                     style="font-size:14px;color:#333333;margin-bottom:24px;">
                <tr>
                  <td>Total Market Value</td>
                  <td style="text-align:right;font-weight:bold;">
                    MXN {float(agg['total_market_value_mxn']):,.2f}
                  </td>
                </tr>
                <tr style="background:#f8f9fb;">
                  <td>Total Market Value</td>
                  <td style="text-align:right;font-weight:bold;">
                    USD {float(agg['total_market_value_usd']):,.2f}
                  </td>
                </tr>
                <tr>
                  <td>Total Cost Basis</td>
                  <td style="text-align:right;">
                    MXN {float(agg['total_cost_mxn']):,.2f}
                  </td>
                </tr>
                <tr style="background:#f8f9fb;">
                  <td>P&amp;L Today</td>
                  <td style="text-align:right;">
                    MXN {float(agg['total_pnl_today_mxn']):,.2f}
                  </td>
                </tr>
                <tr>
                  <td>P&amp;L All-Time</td>
                  <td style="text-align:right;">
                    MXN {float(agg['total_pnl_alltime_mxn']):,.2f}
                  </td>
                </tr>
                <tr style="background:#f8f9fb;">
                  <td>USDMXN Rate</td>
                  <td style="text-align:right;font-weight:bold;">
                    {float(fx_rate):,.4f}
                  </td>
                </tr>
              </table>

{chart_html}

              <!-- Risk Metrics -->
              <p style="margin:0 0 8px 0;font-size:13px;font-weight:bold;
                         color:#0f2044;text-transform:uppercase;
                         letter-spacing:0.8px;border-bottom:2px solid #0f2044;
                         padding-bottom:4px;">
                Risk Metrics &mdash; USD Returns vs FRED Treasuries
              </p>
              <table width="100%" cellpadding="5" cellspacing="0"
                     style="font-size:14px;color:#333333;margin-bottom:24px;">
                <tr style="background:#f8f9fb;">
                  <td>Trading Days in Sample</td>
                  <td style="text-align:right;font-weight:bold;">
                    {risk_metrics['trading_days']}
                  </td>
                  <td></td>
                </tr>
                <tr>
                  <td>Risk-Free Rate</td>
                  <td style="text-align:right;">3M: {(rf3 or 0)*100:.3f}%</td>
                  <td style="text-align:right;">1Y: {(rf1 or 0)*100:.3f}%</td>
                </tr>
                <tr style="background:#f8f9fb;font-weight:bold;">
                  <td>Sharpe Ratio</td>
                  <td style="text-align:right;">{_fmt_ratio(risk_metrics['sharpe_3m'])}</td>
                  <td style="text-align:right;">{_fmt_ratio(risk_metrics['sharpe_1y'])}</td>
                </tr>
                <tr style="font-weight:bold;">
                  <td>Sortino Ratio</td>
                  <td style="text-align:right;">{_fmt_ratio(risk_metrics['sortino_3m'])}</td>
                  <td style="text-align:right;">{_fmt_ratio(risk_metrics['sortino_1y'])}</td>
                </tr>
                {preliminary_note}
              </table>

              <!-- Breakdown by Asset Type -->
              <p style="margin:0 0 8px 0;font-size:13px;font-weight:bold;
                         color:#0f2044;text-transform:uppercase;
                         letter-spacing:0.8px;border-bottom:2px solid #0f2044;
                         padding-bottom:4px;">
                Breakdown by Asset Type
              </p>
              <table width="100%" cellpadding="0" cellspacing="0"
                     style="font-size:13px;color:#333333;margin-bottom:24px;
                            border-collapse:collapse;">
                <thead>
                  <tr style="background:#0f2044;color:#ffffff;font-size:12px;">
                    <th style="text-align:left;padding:6px 5px;">Asset Type</th>
                    <th style="text-align:right;padding:6px 5px;">Mkt Value (MXN)</th>
                    <th style="text-align:right;padding:6px 5px;">Cost (MXN)</th>
                    <th style="text-align:right;padding:6px 5px;">P&L Today</th>
                    <th style="text-align:right;padding:6px 5px;">P&L All-Time</th>
                  </tr>
                </thead>
                <tbody>{asset_rows}</tbody>
              </table>

              <p style="font-size:13px;color:#555555;margin:0 0 24px 0;">
                Full position detail is attached as
                <strong>portfolio_snapshot.csv</strong>.
              </p>

            </td>
          </tr>

          <!-- SIGNATURE -->
          <tr>
            <td style="background:#f8f9fb;border-top:1px solid #e0e0e0;
                       border-radius:0 0 8px 8px;padding:20px 32px;">
              <p style="margin:0;font-size:14px;font-weight:bold;color:#0f2044;">
                &#193;lvaro Andr&#233;s Jasso Cant&#250;
              </p>
              <p style="margin:2px 0 0 0;font-size:13px;color:#555555;">
                Chief Executive Officer
              </p>
              <p style="margin:6px 0 0 0;font-size:12px;color:#777777;
                         line-height:1.8;">
                +52 811 499 2426<br>
                alvarojasso@hotmail.com<br>
                Monterrey, Mexico
              </p>
            </td>
          </tr>

        </table>
      </td>
    </tr>
  </table>
</body>
</html>"""

    return html


def build_email_body(agg, asset_type_summary, risk_metrics, snap_date,
                     fx_rate, has_chart: bool):
    plain = _build_plain_body(agg, asset_type_summary, risk_metrics, snap_date, fx_rate)
    html  = _build_html_body(agg, asset_type_summary, risk_metrics, snap_date,
                             fx_rate, has_chart)
    return plain, html


# =========================
# EMAIL SENDER
# =========================

def send_email(to_email, subject, body, attachment_bytes,
               attachment_name, from_email, from_password,
               chart_png: bytes | None = None) -> bool:
    """
    Send the portfolio email.

    If chart_png is provided (non-None bytes), it is attached as an
    inline image with Content-ID <nav_chart>, referenced in the HTML
    body via  src="cid:nav_chart".
    """

    plain_body, html_body = body

    outer = MIMEMultipart("mixed")
    outer["From"]    = from_email
    outer["To"]      = to_email
    outer["Subject"] = subject

    # --- related wrapper (needed for CID inline images) ---
    related = MIMEMultipart("related")

    alternative = MIMEMultipart("alternative")
    alternative.attach(MIMEText(plain_body, "plain", "utf-8"))
    alternative.attach(MIMEText(html_body,  "html",  "utf-8"))
    related.attach(alternative)

    # --- Inline chart image ---
    if chart_png:
        img_part = MIMEImage(chart_png, _subtype="png")
        img_part.add_header("Content-ID", "<nav_chart>")
        img_part.add_header("Content-Disposition", "inline", filename="nav_chart.png")
        related.attach(img_part)

    outer.attach(related)

    # --- CSV attachment ---
    part = MIMEBase("application", "octet-stream")
    part.set_payload(attachment_bytes)
    encoders.encode_base64(part)
    part.add_header(
        "Content-Disposition",
        f'attachment; filename="{attachment_name}"'
    )
    outer.attach(part)

    ssl_context = ssl.create_default_context()

    for attempt in range(1, SMTP_RETRIES + 1):
        try:
            with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
                server.ehlo()
                server.starttls(context=ssl_context)
                server.ehlo()
                server.login(from_email, from_password)
                server.send_message(outer)
            log.info(f"Email sent successfully to {to_email}")
            return True
        except Exception as e:
            log.warning(f"SMTP attempt {attempt}/{SMTP_RETRIES} failed: {e}")
            if attempt < SMTP_RETRIES:
                log.info(f"Retrying in {SMTP_RETRY_DELAY}s...")
                time.sleep(SMTP_RETRY_DELAY)

    log.error(f"Email delivery permanently failed after {SMTP_RETRIES} attempts.")
    return False


# =========================
# CREDENTIAL LOADER
# =========================
# Windows  → keyring (Windows Credential Manager)
# Linux    → .env file at ENV_PATH with chmod 600
#
# Windows keyring — run once per credential:
#   import keyring
#   keyring.set_password("email_gmail",   "address",  "your_gmail@gmail.com")
#   keyring.set_password("email_gmail",   "password", "your_app_password")
#   keyring.set_password("portafolio_db", "user",     "your_pg_user")
#   keyring.set_password("portafolio_db", "password", "your_pg_password")
#   keyring.set_password("portafolio_db", "host",     "localhost")
#   keyring.set_password("portafolio_db", "port",     "5432")
#   keyring.set_password("portafolio_db", "database", "Portafolio")
#   keyring.set_password("portafolio_db", "healthcheck_url", "https://hc-ping.com/...")
#   keyring.set_password("fred_api",      "key",      "your_fred_api_key")
#
# Linux .env format (no quotes, no spaces around =):
#   GMAIL_ADDRESS=your_gmail@gmail.com
#   GMAIL_PASSWORD=your_app_password
#   PG_USER=your_pg_user
#   PG_PASSWORD=your_pg_password
#   PG_HOST=localhost
#   PG_PORT=5432
#   PG_DATABASE=Portafolio
#   HEALTHCHECK_URL=https://hc-ping.com/your-real-uuid
#   FRED_API_KEY=your_fred_api_key

def load_credentials() -> dict:
    required_keys = [
        "GMAIL_ADDRESS", "GMAIL_PASSWORD",
        "PG_USER", "PG_PASSWORD", "PG_HOST", "PG_PORT", "PG_DATABASE",
        "HEALTHCHECK_URL", "FRED_API_KEY",
    ]
    creds = {}

    if IS_WINDOWS:
        import keyring   # FIX B: import only on the branch that needs it
        mapping = {
            "GMAIL_ADDRESS":   ("email_gmail",   "address"),
            "GMAIL_PASSWORD":  ("email_gmail",   "password"),
            "PG_USER":         ("portafolio_db", "user"),
            "PG_PASSWORD":     ("portafolio_db", "password"),
            "PG_HOST":         ("portafolio_db", "host"),
            "PG_PORT":         ("portafolio_db", "port"),
            "PG_DATABASE":     ("portafolio_db", "database"),
            "HEALTHCHECK_URL": ("portafolio_db", "healthcheck_url"),
            "FRED_API_KEY":    ("fred_api",       "key"),
        }
        for key, (service, username) in mapping.items():
            val = keyring.get_password(service, username)
            if val:
                creds[key] = val
    else:
        from dotenv import dotenv_values
        if not os.path.exists(ENV_PATH):
            raise RuntimeError(
                f".env file not found at {ENV_PATH}.\n"
                f"Create it and run: chmod 600 {ENV_PATH}"
            )
        creds.update(dotenv_values(ENV_PATH))

    missing = [k for k in required_keys if not creds.get(k)]
    if missing:
        source = "Windows Credential Manager" if IS_WINDOWS else ENV_PATH
        raise RuntimeError(f"Missing credentials {missing}. Check: {source}")

    return creds


# =========================
# MAIN PIPELINE
# =========================

def main():

    # --- Load credentials ---
    log.info("Loading credentials...")
    try:
        creds_dict = load_credentials()
    except RuntimeError as e:
        log.critical(f"Credential loading failed: {e}")
        sys.exit(1)

    # --- Market day guard ---
    snapshot_date = datetime.date.today()

    if snapshot_date.weekday() >= 5:
        log.info(f"{snapshot_date} is a weekend — pipeline skipped.")
        sys.exit(0)

    if snapshot_date in NYSE_HOLIDAYS_2026:   # FIX C/D
        log.info(f"{snapshot_date} is a NYSE market holiday — pipeline skipped.")
        sys.exit(0)

    log.info(f"Pipeline starting for {snapshot_date}...")

    # --- Validate credentials.json ---
    if not os.path.exists(CREDENTIALS_PATH):
        log.critical(f"credentials.json not found at: {CREDENTIALS_PATH}")
        sys.exit(1)

    # --- Auth + read Google Sheet ---
    log.info("Authenticating with Google Sheets...")
    gc = Credentials.from_service_account_file(CREDENTIALS_PATH, scopes=SCOPES)
    client = gspread.authorize(gc)
    spreadsheet = client.open(SPREADSHEET_NAME)
    sheet = spreadsheet.worksheet(WORKSHEET_NAME)

    # --- Fetch FX rate ---
    fx_raw  = sheet.acell(FX_RATE_CELL).value
    fx_rate = Decimal(str(fx_raw).replace(",", "").strip()) \
              if fx_raw else Decimal("1")
    log.info(f"USDMXN FX rate from cell {FX_RATE_CELL}: {fx_rate}")

    log.info(f"Reading sheet range {SHEET_RANGE}...")
    raw = sheet.get(SHEET_RANGE)
    if not raw:
        log.error(f"No data returned for range {SHEET_RANGE}")
        sys.exit(1)

    headers  = raw[0]
    num_cols = len(headers)
    rows = []
    for r in raw[1:]:
        if len(r) < num_cols:
            r = r + [""] * (num_cols - len(r))
        elif len(r) > num_cols:
            r = r[:num_cols]
        rows.append(r)

    df = pd.DataFrame(rows, columns=headers)
    log.info(f"Raw dataframe shape: {df.shape}")

    # --- Schema validation ---
    AMOUNT_COLS = {
        "GBM":      "Amount GBM",
        "IBKR":     "Amount IBKR",
        "Finamex":  "Amount Finamex",
        "Actinver": "Amount Actinver",
        "Crypto":   "Amount Crypto",
    }
    COST_COLS = {
        "GBM":      "Cost GBM",
        "IBKR":     "Cost IBKR",
        "Finamex":  "Cost PPR Finamex",
        "Actinver": "Cost Actinver",
        "Crypto":   "Cost Crypto",
    }

    for c in ["Security", "Asset Type"]:
        if c not in df.columns:
            log.error(f"Required column missing in sheet: {c}")
            sys.exit(1)

    # --- Unpivot ---
    log.info("Unpivoting sheet to long format...")
    long_rows = []

    for _, r in df.iterrows():
        security   = str(r.get("Security",   "")).strip()
        asset_type = str(r.get("Asset Type", "")).strip()

        for broker, amount_col in AMOUNT_COLS.items():
            cost_col = COST_COLS.get(broker)
            units    = parse_number(r.get(amount_col))
            cost     = parse_number(r.get(cost_col)) if cost_col else Decimal(0)

            if units == Decimal(0) and cost == Decimal(0):
                continue

            final_asset_type = "Retirement" if broker == "Finamex" else asset_type
            stock_price_usd  = parse_number(r.get("Stock Price (USD)"))
            stock_price_mxn  = parse_number(r.get("Stock Price (MXN)"))
            pnl_today_pct    = parse_number(r.get("P&L Today (%)"))

            if stock_price_mxn == Decimal(0) and stock_price_usd > Decimal(0):
                stock_price_mxn = round(stock_price_usd * fx_rate, 4)

            market_value_mxn = round(units * stock_price_mxn, 4)
            market_value_usd = round(units * stock_price_usd, 4)
            pnl_today_mxn    = round(
                units * stock_price_mxn * pnl_today_pct / Decimal(100), 4
            )
            total_pnl_mxn = round(market_value_mxn - cost, 4)

            long_rows.append({
                "snapshot_date":      snapshot_date,
                "security":           security,
                "asset_type":         final_asset_type,
                "broker":             broker,
                "units":              units,
                "cost":               cost,
                "Stock Price (USD)":  stock_price_usd,
                "Stock Price (MXN)":  stock_price_mxn,
                "Market Value (MXN)": market_value_mxn,
                "Market Value (USD)": market_value_usd,
                "P&L Today (MXN)":   pnl_today_mxn,
                "P&L Today (%)":     pnl_today_pct,
                "Total P&L (MXN)":   total_pnl_mxn,
            })

    positions_df = pd.DataFrame(long_rows)

    total_market_value_mxn = positions_df["Market Value (MXN)"].apply(
        lambda x: x if isinstance(x, Decimal) else Decimal(str(x))
    ).sum()

    positions_df["Percentage"] = positions_df["Market Value (MXN)"].apply(
        lambda x: round((x / total_market_value_mxn) * Decimal(100), 4)
        if total_market_value_mxn != Decimal(0) else Decimal(0)
    )

    log.info(f"Unpivoted dataframe shape: {positions_df.shape}")

    # --- Aggregations ---
    log.info("Computing aggregations...")

    def to_dec(x):
        return x if isinstance(x, Decimal) else Decimal(str(x))

    agg = {
        "total_market_value_mxn": sum(to_dec(v) for v in positions_df["Market Value (MXN)"]),
        "total_market_value_usd": sum(to_dec(v) for v in positions_df["Market Value (USD)"]),
        "total_cost_mxn":         sum(to_dec(v) for v in positions_df["cost"]),
        "total_pnl_today_mxn":    sum(to_dec(v) for v in positions_df["P&L Today (MXN)"]),
        "total_pnl_alltime_mxn":  sum(to_dec(v) for v in positions_df["Total P&L (MXN)"]),
    }

    asset_type_summary = {}
    for at, group in positions_df.groupby("asset_type"):
        asset_type_summary[at] = {
            "market_value": sum(to_dec(v) for v in group["Market Value (MXN)"]),
            "cost":         sum(to_dec(v) for v in group["cost"]),
            "pnl_today":    sum(to_dec(v) for v in group["P&L Today (MXN)"]),
            "pnl_alltime":  sum(to_dec(v) for v in group["Total P&L (MXN)"]),
        }

    log.info(f"Total portfolio value (MXN): {agg['total_market_value_mxn']:,.2f}")
    log.info(f"Total portfolio value (USD): {agg['total_market_value_usd']:,.2f}")

    # --- FRED risk-free rates ---
    log.info("Fetching FRED risk-free rates...")
    rf_rates = fetch_risk_free_rates(creds_dict["FRED_API_KEY"])

    # --- PostgreSQL: connect ---
    log.info("Connecting to PostgreSQL...")
    PG_URI = (
        f"postgresql://{creds_dict['PG_USER']}:{creds_dict['PG_PASSWORD']}"
        f"@{creds_dict['PG_HOST']}:{creds_dict['PG_PORT']}/{creds_dict['PG_DATABASE']}"
    )

    engine = None
    chart_png = None   # will hold PNG bytes if chart generation succeeds

    try:
        engine = create_engine(PG_URI)
        with engine.connect() as conn:
            log.info("PostgreSQL connection established.")
    except Exception as e:
        log.error(f"Failed to connect to PostgreSQL: {e}")
        sys.exit(1)

    try:
        # --- Insert positions ---
        log.info(f"Inserting positions for {snapshot_date}...")
        with engine.begin() as conn:
            conn.execute(
                text("DELETE FROM public.portfolio_positions WHERE snapshot_date = :today"),
                {"today": snapshot_date}
            )
            pg_df = positions_df.copy()
            PG_DECIMAL_COLS = [
                "units", "cost",
                "Market Value (MXN)", "Market Value (USD)",
                "P&L Today (MXN)", "P&L Today (%)",
                "Total P&L (MXN)", "Percentage",
            ]
            for col in PG_DECIMAL_COLS:
                if col in pg_df.columns:
                    pg_df[col] = pg_df[col].apply(decimal_to_float)

            for price_col in ["Stock Price (USD)", "Stock Price (MXN)"]:
                if price_col in pg_df.columns:
                    pg_df[price_col] = pg_df[price_col].apply(
                        lambda x: float(parse_number(
                            str(x).replace("$", "").replace(",", "").strip()
                        ))
                    )

            pg_df.to_sql(
                "portfolio_positions",
                conn,
                schema="public",
                if_exists="append",
                index=False,
                method="multi",
            )
        log.info(f"Positions inserted: {len(pg_df)} rows.")

        # --- Insert daily summary ---
        log.info("Inserting daily summary aggregations...")
        with engine.begin() as conn:
            conn.execute(
                text("DELETE FROM public.portfolio_daily_summary WHERE snapshot_date = :today"),
                {"today": snapshot_date}
            )
            conn.execute(
                text("""
                    INSERT INTO public.portfolio_daily_summary
                        (snapshot_date,
                         total_market_value_mxn, total_market_value_usd,
                         total_cost_mxn, total_pnl_today_mxn, total_pnl_alltime_mxn)
                    VALUES
                        (:snap, :mv_mxn, :mv_usd, :cost, :pnl_today, :pnl_alltime)
                """),
                {
                    "snap":        snapshot_date,
                    "mv_mxn":      float(agg["total_market_value_mxn"]),
                    "mv_usd":      float(agg["total_market_value_usd"]),
                    "cost":        float(agg["total_cost_mxn"]),
                    "pnl_today":   float(agg["total_pnl_today_mxn"]),
                    "pnl_alltime": float(agg["total_pnl_alltime_mxn"]),
                }
            )
        log.info("Daily summary (aggregates) inserted.")

        # --- Load history for risk metrics (from daily_summary) ---
        log.info("Loading value history for risk metrics...")
        with engine.connect() as conn:
            history_df = pd.read_sql(
                text("""
                    SELECT snapshot_date,
                           total_market_value_usd,
                           total_market_value_mxn
                    FROM public.portfolio_daily_summary
                    WHERE total_market_value_usd IS NOT NULL
                    ORDER BY snapshot_date ASC
                """),
                conn,
            )
        history_df["total_market_value_usd"] = pd.to_numeric(
            history_df["total_market_value_usd"], errors="coerce"
        )
        history_df["total_market_value_mxn"] = pd.to_numeric(
            history_df["total_market_value_mxn"], errors="coerce"
        )
        history_df = history_df.dropna(subset=["total_market_value_usd"])
        log.info(f"History rows loaded (daily_summary): {len(history_df)}")

        # --- Load NAV history from portfolio_positions (ground truth) ---
        log.info("Loading NAV history from portfolio_positions for chart...")
        with engine.connect() as conn:
            nav_df = pd.read_sql(
                text("""
                    SELECT
                        snapshot_date,
                        SUM("Market Value (MXN)") AS total_value_mxn,
                        SUM("Market Value (USD)") AS total_value_usd
                    FROM public.portfolio_positions
                    GROUP BY snapshot_date
                    ORDER BY snapshot_date ASC
                """),
                conn,
            )
        nav_df["total_value_mxn"] = pd.to_numeric(
            nav_df["total_value_mxn"], errors="coerce"
        )
        nav_df["total_value_usd"] = pd.to_numeric(
            nav_df["total_value_usd"], errors="coerce"
        )
        nav_df = nav_df.dropna(subset=["total_value_usd", "total_value_mxn"])
        log.info(f"NAV rows loaded (portfolio_positions): {len(nav_df)}")

        # --- Compute risk metrics ---
        risk_metrics = compute_all_risk_metrics(history_df, rf_rates, snapshot_date)
        log.info(
            f"Sharpe  3M={_fmt_ratio(risk_metrics['sharpe_3m'])}  "
            f"1Y={_fmt_ratio(risk_metrics['sharpe_1y'])}  |  "
            f"Sortino 3M={_fmt_ratio(risk_metrics['sortino_3m'])}  "
            f"1Y={_fmt_ratio(risk_metrics['sortino_1y'])}"
        )

        # --- Generate NAV chart ---
        log.info("Generating NAV chart...")
        chart_png = generate_nav_chart(nav_df, snapshot_date)

        # --- Update summary with risk metrics ---
        log.info("Updating daily summary with risk metrics...")
        with engine.begin() as conn:
            conn.execute(
                text("""
                    UPDATE public.portfolio_daily_summary
                    SET
                        sharpe_3m    = :sharpe_3m,
                        sharpe_1y    = :sharpe_1y,
                        sortino_3m   = :sortino_3m,
                        sortino_1y   = :sortino_1y,
                        rf_rate_3m   = :rf_rate_3m,
                        rf_rate_1y   = :rf_rate_1y,
                        trading_days = :trading_days
                    WHERE snapshot_date = :today
                """),
                {
                    "sharpe_3m":    risk_metrics["sharpe_3m"],
                    "sharpe_1y":    risk_metrics["sharpe_1y"],
                    "sortino_3m":   risk_metrics["sortino_3m"],
                    "sortino_1y":   risk_metrics["sortino_1y"],
                    "rf_rate_3m":   risk_metrics["rf_rate_3m"],
                    "rf_rate_1y":   risk_metrics["rf_rate_1y"],
                    "trading_days": risk_metrics["trading_days"],
                    "today":        snapshot_date,
                }
            )
        log.info("Risk metrics updated.")

        # --- Insert asset type summary ---
        log.info("Inserting asset type summary...")
        with engine.begin() as conn:
            conn.execute(
                text("DELETE FROM public.portfolio_summary_by_asset_type WHERE snapshot_date = :today"),
                {"today": snapshot_date}
            )
            for at, vals in asset_type_summary.items():
                conn.execute(
                    text("""
                        INSERT INTO public.portfolio_summary_by_asset_type
                            (snapshot_date, asset_type, market_value, cost,
                             pnl_today, pnl_alltime)
                        VALUES (:snap, :at, :mv, :cost, :pnl_today, :pnl_alltime)
                    """),
                    {
                        "snap":        snapshot_date,
                        "at":          at,
                        "mv":          float(vals["market_value"]),
                        "cost":        float(vals["cost"]),
                        "pnl_today":   float(vals["pnl_today"]),
                        "pnl_alltime": float(vals["pnl_alltime"]),
                    }
                )
        log.info("Asset type summary inserted.")

    except Exception as e:
        log.error(f"Database operation failed: {e}")
        sys.exit(1)

    finally:
        if engine:
            engine.dispose()   # FIX G: single disposal point

    # --- Build email + CSV ---
    has_chart  = chart_png is not None
    email_body = build_email_body(
        agg, asset_type_summary, risk_metrics, snapshot_date,
        fx_rate, has_chart,
    )

    log.info("Building CSV in memory...")
    DECIMAL_COLS = [
        "units", "cost",
        "Market Value (MXN)", "Market Value (USD)",
        "P&L Today (MXN)", "P&L Today (%)",
        "Total P&L (MXN)", "Percentage",
    ]
    out_df = positions_df.copy()
    for col in DECIMAL_COLS:
        if col in out_df.columns:
            out_df[col] = out_df[col].apply(
                lambda d: format(d, 'f') if isinstance(d, Decimal) else str(d)
            )
    csv_buffer = io.StringIO()
    out_df.to_csv(csv_buffer, index=False)
    csv_bytes = csv_buffer.getvalue().encode("utf-8")

    # --- Send email ---
    email_ok = send_email(
        to_email         = EMAIL_RECIPIENT,
        subject          = EMAIL_SUBJECT.format(date=snapshot_date.isoformat()),
        body             = email_body,
        attachment_bytes = csv_bytes,
        attachment_name  = "portfolio_snapshot.csv",
        from_email       = creds_dict["GMAIL_ADDRESS"],
        from_password    = creds_dict["GMAIL_PASSWORD"],
        chart_png        = chart_png,
    )
    if not email_ok:
        log.error("Pipeline completed but email was NOT delivered.")

    # --- Healthcheck ping ---
    try:
        urllib.request.urlopen(creds_dict["HEALTHCHECK_URL"], timeout=10)
        log.info("Healthcheck ping sent.")
    except Exception as e:
        log.warning(f"Healthcheck ping failed (non-fatal): {e}")

    log.info("=" * 48)
    log.info("PIPELINE COMPLETED SUCCESSFULLY")
    log.info("=" * 48)


# =========================
# ENTRY POINT
# =========================

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        log.critical(f"Unhandled exception — pipeline aborted: {e}", exc_info=True)
        sys.exit(1)


# =============================================================================
# PRE-DEPLOYMENT CHECKLIST — run in order before first execution
# =============================================================================
#
# STEP 1 — pgAdmin: run DDL migrations
#
#   ALTER TABLE public.portfolio_daily_summary
#       RENAME COLUMN total_market_value TO total_market_value_mxn;
#   ALTER TABLE public.portfolio_daily_summary
#       RENAME COLUMN total_cost TO total_cost_mxn;
#   ALTER TABLE public.portfolio_daily_summary
#       RENAME COLUMN total_pnl_today TO total_pnl_today_mxn;
#   ALTER TABLE public.portfolio_daily_summary
#       RENAME COLUMN total_pnl_alltime TO total_pnl_alltime_mxn;
#
#   ALTER TABLE public.portfolio_daily_summary
#       ADD COLUMN IF NOT EXISTS total_market_value_usd NUMERIC(18,4),
#       ADD COLUMN IF NOT EXISTS sharpe_3m              NUMERIC(10,6),
#       ADD COLUMN IF NOT EXISTS sharpe_1y              NUMERIC(10,6),
#       ADD COLUMN IF NOT EXISTS sortino_3m             NUMERIC(10,6),
#       ADD COLUMN IF NOT EXISTS sortino_1y             NUMERIC(10,6),
#       ADD COLUMN IF NOT EXISTS rf_rate_3m             NUMERIC(10,6),
#       ADD COLUMN IF NOT EXISTS rf_rate_1y             NUMERIC(10,6),
#       ADD COLUMN IF NOT EXISTS trading_days           INTEGER;
#
#   ALTER TABLE public.portfolio_positions
#       ADD COLUMN IF NOT EXISTS "Market Value (USD)" NUMERIC(18,4);
#
# STEP 2 — Windows keyring: register FRED API key (run once)
#   import keyring
#   keyring.set_password("fred_api", "key", "your_fred_api_key_here")
#
# STEP 3 — Install new dependencies
#   pip install requests numpy matplotlib
#
# STEP 4 — Verify schema in pgAdmin
#   SELECT column_name, data_type
#   FROM information_schema.columns
#   WHERE table_schema = 'public'
#     AND table_name   = 'portfolio_daily_summary'
#   ORDER BY ordinal_position;
#
# STEP 5 — Run locally and confirm:
#   - Email arrives with HTML layout, risk metrics, and NAV chart
#   - USDMXN rate visible in Portfolio Summary section
#   - portfolio_daily_summary has all new columns populated
#   - portfolio_positions has Market Value (USD) populated
#   - Healthcheck ping confirmed in healthchecks.io dashboard
#
# STEP 6 — Hetzner: add FRED_API_KEY to .env
#   nano /home/alvaro/portfolio/.env
#   Add line: FRED_API_KEY=your_fred_api_key
#   chmod 600 /home/alvaro/portfolio/.env
#
# STEP 7 — Hetzner: install matplotlib
#   pip install matplotlib
#   If headless issues on Linux, ensure: apt install -y libgl1-mesa-glx
#   (The Agg backend should not need it, but some numpy builds do.)
#
# ANNUAL MAINTENANCE (every January):
#   Update NYSE_HOLIDAYS_XXXX with the new year's official schedule.
#   Source: https://www.nyse.com/markets/hours-calendars
#
# =============================================================================