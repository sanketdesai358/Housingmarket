from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from typing import Iterable
import re
from urllib.parse import urljoin
from urllib.request import Request, urlopen

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


OUTPUT_FILE = "Housing Market Dashboard.xlsx"
TOP_N = 150
LOOKBACKS = (3, 6, 12, 36, 60, 120)
LOOKBACK_LABELS = {
    3: "3mo",
    6: "6mo",
    12: "12mo",
    36: "3yrs",
    60: "5yrs",
    120: "10yrs",
    240: "20 yrs",
}
NA = "N/A"


@dataclass(frozen=True)
class MetricConfig:
    sheet_name: str
    metric: str
    section: str
    data_type: str
    geography: str
    url: str
    include_drawdown: bool = False
    value_format: str = '$#,##0'


@dataclass(frozen=True)
class AffordabilityConfig:
    sheet_name: str
    metric: str
    section: str
    data_type: str
    geography: str
    url: str


@dataclass(frozen=True)
class RedfinConfig:
    sheet_name: str
    metric: str
    section: str
    data_type: str
    geography: str
    url: str
    value_column: str
    date_column: str = "PERIOD END"
    msa_column: str = "REGION NAME"


@dataclass(frozen=True)
class RedfinInvestorConfig:
    sheet_name: str
    metric: str
    section: str
    data_type: str
    geography: str
    url: str
    value_column: str
    value_is_percent_points: bool = False
    date_column: str = "PERIOD END"
    msa_column: str = "REGION NAME"


@dataclass(frozen=True)
class RedfinMetroOnlyConfig:
    sheet_name: str
    metric: str
    section: str
    data_type: str
    geography: str
    url: str
    value_column: str
    date_column: str = "PERIOD END"
    msa_column: str = "REGION NAME"
    value_fallback_position: int = 12
    value_is_percent_points: bool = True


@dataclass(frozen=True)
class MoodyConfig:
    sheet_name: str
    metric: str
    section: str
    data_type: str
    geography: str
    url: str
    value_column: str
    output_label: str
    value_format: str = "#,##0"


@dataclass(frozen=True)
class CensusConfig:
    sheet_name: str
    metric: str
    section: str
    data_type: str
    geography: str
    url: str


@dataclass(frozen=True)
class ZillowSalesConfig:
    sheet_name: str
    metric: str
    section: str
    data_type: str
    geography: str
    url: str


METRICS: tuple[MetricConfig, ...] = (
    MetricConfig(
        sheet_name="SFR Home Prices",
        metric="SFR Home Prices",
        section="Home Values",
        data_type="ZHVI Single-Family Homes Time Series ($)",
        geography="Metro & U.S.",
        url="https://files.zillowstatic.com/research/public_csvs/zhvi/Metro_zhvi_uc_sfr_tier_0.33_0.67_sm_sa_month.csv",
        include_drawdown=True,
    ),
    MetricConfig(
        sheet_name="SFR Rents",
        metric="SFR Rents",
        section="Rentals",
        data_type="Zillow Observed Rent Index (ZORI), Single Family Residence Time Series",
        geography="Metro & U.S.",
        url="https://files.zillowstatic.com/research/public_csvs/zori/Metro_zori_uc_sfr_sm_month.csv",
        include_drawdown=True,
    ),
    MetricConfig(
        sheet_name="MFR Rents",
        metric="MFR Rents",
        section="Rentals",
        data_type="Zillow Observed Rent Index (ZORI), Multifamily Residence Time Series",
        geography="Metro & U.S.",
        url="https://files.zillowstatic.com/research/public_csvs/zori/Metro_zori_uc_mfr_sm_month.csv",
        include_drawdown=True,
    ),
    MetricConfig(
        sheet_name="Monthly Housing Pmt (20% Down)",
        metric="Monthly Housing Payment (20% Down)",
        section="Monthly Payment / Home Values area",
        data_type="Total Monthly Payment: 20% down, All Homes, Smoothed & Seasonally Adjusted",
        geography="Metro & U.S.",
        url="https://files.zillowstatic.com/research/public_csvs/total_monthly_payment/Metro_total_monthly_payment_downpayment_0.20_uc_sfrcondo_tier_0.33_0.67_sm_sa_month.csv",
    ),
    MetricConfig(
        sheet_name="For-Sale Inventory",
        metric="For-Sale Inventory",
        section="For-Sale Listings",
        data_type="For-Sale Inventory (Smooth, All Homes, Monthly)",
        geography="Metro & U.S.",
        url="https://files.zillowstatic.com/research/public_csvs/invt_fs/Metro_invt_fs_uc_sfrcondo_sm_month.csv",
        value_format="#,##0",
    ),
    MetricConfig(
        sheet_name="New Homeowner Income Needed",
        metric="New Homeowner Income Needed",
        section="Affordability",
        data_type="New Homeowner Income Needed: 20% down, All Homes, Smoothed & Seasonally Adjusted",
        geography="Metro & U.S.",
        url="https://files.zillowstatic.com/research/public_csvs/new_homeowner_income_needed/Metro_new_homeowner_income_needed_downpayment_0.20_uc_sfrcondo_tier_0.33_0.67_sm_sa_month.csv",
    ),
    MetricConfig(
        sheet_name="New Renter Income Needed",
        metric="New Renter Income Needed",
        section="Affordability",
        data_type="New Renter Income Needed: All Homes, Smoothed & Seasonally Adjusted",
        geography="Metro & U.S.",
        url="https://files.zillowstatic.com/research/public_csvs/new_renter_income_needed/Metro_new_renter_income_needed_uc_sfrcondomfr_sm_sa_month.csv",
    ),
)

AFFORDABILITY_METRICS: tuple[AffordabilityConfig, ...] = (
    AffordabilityConfig(
        sheet_name="New Renter Affordability",
        metric="New Renter Affordability",
        section="Affordability",
        data_type="New Renter Affordability: All Homes, Smoothed & Seasonally Adjusted",
        geography="Metro & U.S.",
        url="https://files.zillowstatic.com/research/public_csvs/new_renter_affordability/Metro_new_renter_affordability_uc_sfrcondomfr_sm_sa_month.csv",
    ),
    AffordabilityConfig(
        sheet_name="New Homeowner Affordability",
        metric="New Homeowner Affordability",
        section="Affordability",
        data_type="New Homeowner Affordability: 20% down, All Homes, Smoothed & Seasonally Adjusted",
        geography="Metro & U.S.",
        url="https://files.zillowstatic.com/research/public_csvs/new_homeowner_affordability/Metro_new_homeowner_affordability_downpayment_0.20_uc_sfrcondo_tier_0.33_0.67_sm_sa_month.csv",
    ),
)

REDFIN_METRICS: tuple[RedfinConfig, ...] = (
    RedfinConfig(
        sheet_name="Redfin Homes Sold",
        metric="Redfin Homes Sold",
        section="Housing Market Tracker",
        data_type="Monthly, Metro Areas, All Metro Areas, Trends=None, Metric=Homes Sold",
        geography="Metro Areas",
        url="https://redfin-public-data.s3.us-west-2.amazonaws.com/redfin_data_center/housing_market/monthly/all_metros.csv",
        value_column="HOMES SOLD",
    ),
    RedfinConfig(
        sheet_name="Redfin Buyer Seller Ratio",
        metric="Redfin Buyer Seller Ratio",
        section="Balance of Power: Buyers and Sellers",
        data_type="Monthly, Metro Areas, Top 50 most populous metro areas, Trends=None, Metric=Buyer-Seller Ratio",
        geography="Metro Areas",
        url="https://redfin-public-data.s3.us-west-2.amazonaws.com/redfin_data_center/buyers_and_sellers/monthly/top_50_metros.csv",
        value_column="BUYER-SELLER RATIO",
    ),
)

REDFIN_INVESTOR_METRICS: tuple[RedfinInvestorConfig, ...] = (
    RedfinInvestorConfig(
        sheet_name="Redfin Investor Purchases",
        metric="Redfin Investor Purchases",
        section="Investor Home Purchases",
        data_type="Quarterly, By Metro, Metro Areas, Available Metros, Trends=None, Metric=Investor Home Purchases",
        geography="Metro Areas",
        url="https://redfin-public-data.s3.us-west-2.amazonaws.com/redfin_data_center/investors/by_metro/all_metros.csv",
        value_column="INVESTOR HOME PURCHASES",
    ),
    RedfinInvestorConfig(
        sheet_name="Redfin Investor Share Purchases",
        metric="Redfin Investor Market Share of Purchases",
        section="Investor Home Purchases",
        data_type="Quarterly, By Metro, Metro Areas, Available Metros, Trends=None, Metric=Investor Market Share of Purchases",
        geography="Metro Areas",
        url="https://redfin-public-data.s3.us-west-2.amazonaws.com/redfin_data_center/investors/by_metro/all_metros.csv",
        value_column="INVESTOR MARKET SHARE (%)",
        value_is_percent_points=True,
    ),
)

REDFIN_METRO_ONLY_METRICS: tuple[RedfinMetroOnlyConfig, ...] = (
    RedfinMetroOnlyConfig(
        sheet_name="Redfin Conv Conforming",
        metric="Redfin Percent Conventional Conforming",
        section="Financing Trends: Cash Purchases, Loan Types & Down Payments",
        data_type="Monthly, Metro Areas, Available Metros, Trends=None, Metric=Percent Conventional Conforming",
        geography="Metro Areas",
        url="https://redfin-public-data.s3.us-west-2.amazonaws.com/redfin_data_center/all_cash_loan_types/all_metros.csv",
        value_column="PERCENT CONVENTIONAL CONFORMING LOAN (%)",
        value_fallback_position=12,
        value_is_percent_points=True,
    ),
)

MOODY_CRE_FILE = "Moody CRE.xlsx"
MOODY_CRE_SHEET = "Market Performance Trends"

MOODY_METRICS: tuple[MoodyConfig, ...] = (
    MoodyConfig(
        sheet_name="Moody Employment",
        metric="Moody Employment",
        section="Moody CRE Local File",
        data_type="Market Performance Trends: Total Employment",
        geography="Moody CRE Markets",
        url=MOODY_CRE_FILE,
        value_column="Total Employment",
        output_label="Total Employment",
    ),
    MoodyConfig(
        sheet_name="Moody Households",
        metric="Moody Households",
        section="Moody CRE Local File",
        data_type="Market Performance Trends: Households",
        geography="Moody CRE Markets",
        url=MOODY_CRE_FILE,
        value_column="Households",
        output_label="Households",
    ),
    MoodyConfig(
        sheet_name="Moody Population",
        metric="Moody Population",
        section="Moody CRE Local File",
        data_type="Market Performance Trends: Population",
        geography="Moody CRE Markets",
        url=MOODY_CRE_FILE,
        value_column="Population",
        output_label="Population",
    ),
    MoodyConfig(
        sheet_name="Moody Avg Household Income",
        metric="Moody Avg Household Income",
        section="Moody CRE Local File",
        data_type="Market Performance Trends: Household Avg Income",
        geography="Moody CRE Markets",
        url=MOODY_CRE_FILE,
        value_column="Household Avg Income",
        output_label="Avg Household Income",
        value_format="$#,##0",
    ),
)

CENSUS_PERMITS_PAGE = "https://www.census.gov/construction/bps/msamonthly.html"
CENSUS_POPULATION_URL = "https://www2.census.gov/programs-surveys/popest/tables/2020-2025/metro/totals/cbsa-met-est2025-pop.xlsx"

CENSUS_METRICS: tuple[CensusConfig, ...] = (
    CensusConfig(
        sheet_name="Census Permits",
        metric="Census Permits",
        section="Census Building Permits Survey and Population Estimates",
        data_type="Most recent 12 monthly Permits by CBSA files; 2025 MSA resident population estimate",
        geography="CBSA / Metropolitan Statistical Areas",
        url=CENSUS_PERMITS_PAGE,
    ),
)

ZILLOW_SALES_METRICS: tuple[ZillowSalesConfig, ...] = (
    ZillowSalesConfig(
        sheet_name="Zillow Sales",
        metric="Zillow Sales",
        section="Sales",
        data_type="Sales Count Nowcast, All Homes, Monthly",
        geography="Metro & U.S.",
        url="https://files.zillowstatic.com/research/public_csvs/sales_count_now/Metro_sales_count_now_uc_sfrcondo_month.csv",
    ),
)


BASE_COLUMNS = [
    "RegionName",
    "StateName",
    "Latest Date",
    "Value Now",
    "Value 3mo Ago",
    "% Change vs 3mo Ago",
    "Value 6mo Ago",
    "% Change vs 6mo Ago",
    "Value 12mo Ago",
    "% Change vs 12mo Ago",
    "Value 3yrs Ago",
    "% Change vs 3yrs Ago",
    "Value 5yrs Ago",
    "% Change vs 5yrs Ago",
    "Value 10yrs Ago",
    "% Change vs 10yrs Ago",
]

FOR_SALE_INVENTORY_COLUMNS = [
    "RegionName",
    "StateName",
    "Latest Date",
    "Value Now",
    "Value 3mo Ago",
    "% Change vs 3mo Ago",
    "Value 6mo Ago",
    "% Change vs 6mo Ago",
    "Value 12mo Ago",
    "% Change vs 12mo Ago",
    "Value 3yrs Ago",
    "% Change vs 3yrs Ago",
    "Value 5yrs Ago",
    "% Change vs 5yrs Ago",
    "2019",
    "Change versus 2019",
]

DRAWNDOWN_COLUMNS = [
    "Max Drawdown",
    "Drawdown Start Date",
    "Drawdown Trough Date",
    "Peak Value",
    "Trough Value",
]

AFFORDABILITY_COLUMNS = [
    "MSA",
    "Percentage of Median Income",
    "Affordability 1Y Ago",
    "Affordability 3yrs Ago",
    "Affordability 5yrs Ago",
    "Affordability 10yrs Ago",
]

AFFORDABILITY_LOOKBACKS = {
    "Affordability 1Y Ago": 12,
    "Affordability 3yrs Ago": 36,
    "Affordability 5yrs Ago": 60,
    "Affordability 10yrs Ago": 120,
}

REDFIN_HOMES_SOLD_COLUMNS = [
    "MSA",
    "Current Homes Sold",
    "Homes Sold 3M Ago",
    "% Change vs 3M Ago",
    "Homes Sold 6M Ago",
    "% Change vs 6M Ago",
    "Homes Sold 12M Ago",
    "% Change vs 12M Ago",
    "Homes Sold 3yrs Ago",
    "% Change vs 3yrs Ago",
    "Homes Sold 5yrs Ago",
    "% Change vs 5yrs Ago",
    "Homes Sold 10yrs Ago",
    "% Change vs 10yrs Ago",
]

REDFIN_HOMES_SOLD_LOOKBACKS = {
    "Homes Sold 3M Ago": 3,
    "Homes Sold 6M Ago": 6,
    "Homes Sold 12M Ago": 12,
    "Homes Sold 3yrs Ago": 36,
    "Homes Sold 5yrs Ago": 60,
    "Homes Sold 10yrs Ago": 120,
}

REDFIN_BUYER_SELLER_COLUMNS = [
    "MSA",
    "Current Buyer/Seller Ratio",
    "Buyer/Seller Ratio 1Y Ago",
    "Buyer/Seller Ratio 3yrs Ago",
    "Buyer/Seller Ratio 5yrs Ago",
    "Buyer/Seller Ratio 10yrs Ago",
]

REDFIN_BUYER_SELLER_LOOKBACKS = {
    "Buyer/Seller Ratio 1Y Ago": 12,
    "Buyer/Seller Ratio 3yrs Ago": 36,
    "Buyer/Seller Ratio 5yrs Ago": 60,
    "Buyer/Seller Ratio 10yrs Ago": 120,
}

REDFIN_INVESTOR_PURCHASES_COLUMNS = [
    "MSA",
    "Current Investor Home Purchases",
    "Investor Home Purchases 3M Ago",
    "% Change vs 3M Ago",
    "Investor Home Purchases 6M Ago",
    "% Change vs 6M Ago",
    "Investor Home Purchases 12M Ago",
    "% Change vs 12M Ago",
    "Investor Home Purchases 3yrs Ago",
    "% Change vs 3yrs Ago",
    "Investor Home Purchases 5yrs Ago",
    "% Change vs 5yrs Ago",
    "Investor Home Purchases 10yrs Ago",
    "% Change vs 10yrs Ago",
    "Investor Home Purchases 20 yrs Ago",
    "% Change vs 20 yrs Ago",
]

REDFIN_INVESTOR_PURCHASES_LOOKBACKS = {
    "Investor Home Purchases 3M Ago": 3,
    "Investor Home Purchases 6M Ago": 6,
    "Investor Home Purchases 12M Ago": 12,
    "Investor Home Purchases 3yrs Ago": 36,
    "Investor Home Purchases 5yrs Ago": 60,
    "Investor Home Purchases 10yrs Ago": 120,
    "Investor Home Purchases 20 yrs Ago": 240,
}

REDFIN_INVESTOR_MARKET_SHARE_COLUMNS = [
    "MSA",
    "Current Investor Market Share of Purchases",
    "Investor Market Share of Purchases 3M Ago",
    "Investor Market Share of Purchases 6M Ago",
    "Investor Market Share of Purchases 12M Ago",
    "Investor Market Share of Purchases 3yrs Ago",
    "Investor Market Share of Purchases 5yrs Ago",
    "Investor Market Share of Purchases 10yrs Ago",
    "Investor Market Share of Purchases 20 yrs Ago",
]

REDFIN_INVESTOR_MARKET_SHARE_LOOKBACKS = {
    "Investor Market Share of Purchases 3M Ago": 3,
    "Investor Market Share of Purchases 6M Ago": 6,
    "Investor Market Share of Purchases 12M Ago": 12,
    "Investor Market Share of Purchases 3yrs Ago": 36,
    "Investor Market Share of Purchases 5yrs Ago": 60,
    "Investor Market Share of Purchases 10yrs Ago": 120,
    "Investor Market Share of Purchases 20 yrs Ago": 240,
}

REDFIN_CONV_CONFORMING_COLUMNS = [
    "MSA",
    "Current Percent Conventional Conforming",
    "Percent Conventional Conforming 3M Ago",
    "Percent Conventional Conforming 6M Ago",
    "Percent Conventional Conforming 12M Ago",
    "Percent Conventional Conforming 3yrs Ago",
    "Percent Conventional Conforming 5yrs Ago",
    "Percent Conventional Conforming 10yrs Ago",
]

REDFIN_CONV_CONFORMING_LOOKBACKS = {
    "Percent Conventional Conforming 3M Ago": 3,
    "Percent Conventional Conforming 6M Ago": 6,
    "Percent Conventional Conforming 12M Ago": 12,
    "Percent Conventional Conforming 3yrs Ago": 36,
    "Percent Conventional Conforming 5yrs Ago": 60,
    "Percent Conventional Conforming 10yrs Ago": 120,
}

MOODY_LOOKBACKS = {
    "3M Ago": 3,
    "6M Ago": 6,
    "12M Ago": 12,
    "3yrs Ago": 36,
    "5yrs Ago": 60,
    "10yrs Ago": 120,
}

CENSUS_PERMITS_COLUMNS = [
    "CBSA",
    "MSA",
    "2025 Population",
    "T12 SFR Permits",
    "T12 Multifamily Permits",
    "T12 Total Permits",
    "T12 SFR Permits / Population",
    "T12 Multifamily Permits / Population",
    "T12 Total Permits / Population",
]

ZILLOW_SALES_COLUMNS = [
    "MSA",
    "Current T12 Sales",
    "Existing Sales 3yrs Ago",
    "% Change vs 3yrs Ago",
    "Existing Sales 5yrs Ago",
    "% Change vs 5yrs Ago",
    "Existing Sales 10yrs Ago",
    "% Change vs 10yrs Ago",
]

ZILLOW_SALES_LOOKBACKS = {
    "Existing Sales 3yrs Ago": 36,
    "Existing Sales 5yrs Ago": 60,
    "Existing Sales 10yrs Ago": 120,
}

MOODY_ZILLOW_ALIAS_MAP = {
    "New York Metro, NY": ["New York, NY"],
    "San Bernardino/Riverside, CA": ["Riverside, CA"],
    "Tampa-St. Petersburg, FL": ["Tampa, FL"],
    "Raleigh-Durham, NC": ["Raleigh, NC", "Durham, NC"],
    "Greensboro/Winston-Salem, NC": ["Greensboro, NC", "Winston, NC"],
}


def detect_date_columns(columns: Iterable[object]) -> list[str]:
    """Return Zillow monthly date columns sorted chronologically."""
    detected: list[tuple[pd.Timestamp, str]] = []
    for column in columns:
        label = str(column)
        parsed = pd.to_datetime(label, format="%Y-%m-%d", errors="coerce")
        if not pd.isna(parsed):
            detected.append((parsed, label))
    detected.sort(key=lambda item: item[0])
    return [label for _, label in detected]


def clean_msa_rows(raw: pd.DataFrame) -> pd.DataFrame:
    df = raw.copy()
    df["SizeRank"] = pd.to_numeric(df["SizeRank"], errors="coerce")
    if "RegionType" in df.columns:
        df = df[df["RegionType"].astype(str).str.lower().eq("msa")]
    df = df[df["RegionName"].astype(str).str.lower().ne("united states")]
    return df.sort_values("SizeRank", na_position="last").head(TOP_N).copy()


def value_at_observation(values: pd.Series, latest_position: int, months_back: int) -> object:
    target_position = latest_position - months_back
    if target_position < 0:
        return NA
    value = values.iloc[target_position]
    return NA if pd.isna(value) else float(value)


def closest_prior_value(values: pd.Series, latest_date: pd.Timestamp, months_back: int) -> object:
    target_date = latest_date - pd.DateOffset(months=months_back)
    eligible = values[values.notna() & (values.index <= target_date)]
    if eligible.empty:
        return NA
    return float(eligible.iloc[-1])


def value_for_matching_2019_month(values: pd.Series, latest_date: pd.Timestamp) -> object:
    target_date = pd.Timestamp(year=2019, month=latest_date.month, day=1) + pd.offsets.MonthEnd(0)
    eligible = values[values.notna() & (values.index.year == 2019) & (values.index <= target_date)]
    if eligible.empty:
        return NA
    return float(eligible.iloc[-1])


def normalize_msa_name(name: object) -> str:
    text = "" if pd.isna(name) else str(name)
    text = text.lower().strip()
    text = re.sub(r"\s+metro\s+area$", "", text)
    text = re.sub(r"\s+metropolitan\s+area$", "", text)
    text = re.sub(r"^urban\s+", "", text)
    text = re.sub(r"\s+", " ", text)
    return text


def redfin_display_msa_name(name: object) -> str:
    text = "" if pd.isna(name) else str(name).strip()
    text = re.sub(r"\s+metro\s+area$", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+metropolitan\s+area$", "", text, flags=re.IGNORECASE)
    return text


def pct_change(current: object, prior: object) -> object:
    if current == NA or prior == NA or pd.isna(current) or pd.isna(prior) or prior == 0:
        return NA
    return (float(current) / float(prior)) - 1


def calculate_max_drawdown(values: pd.Series) -> dict[str, object]:
    clean = values.dropna()
    if clean.empty:
        return {
            "Max Drawdown": NA,
            "Drawdown Start Date": NA,
            "Drawdown Trough Date": NA,
            "Peak Value": NA,
            "Trough Value": NA,
        }

    running_peak_value = float(clean.iloc[0])
    running_peak_date = clean.index[0]
    worst_drawdown = 0.0
    worst_peak_value = running_peak_value
    worst_trough_value = running_peak_value
    worst_peak_date = running_peak_date
    worst_trough_date = running_peak_date

    for date, value in clean.items():
        current_value = float(value)
        if current_value > running_peak_value:
            running_peak_value = current_value
            running_peak_date = date
        drawdown = (current_value / running_peak_value) - 1
        if drawdown < worst_drawdown:
            worst_drawdown = drawdown
            worst_peak_value = running_peak_value
            worst_trough_value = current_value
            worst_peak_date = running_peak_date
            worst_trough_date = date

    return {
        "Max Drawdown": worst_drawdown,
        "Drawdown Start Date": worst_peak_date,
        "Drawdown Trough Date": worst_trough_date,
        "Peak Value": worst_peak_value,
        "Trough Value": worst_trough_value,
    }


def build_metric_sheet(raw: pd.DataFrame, config: MetricConfig) -> tuple[pd.DataFrame, dict[str, object]]:
    date_columns = detect_date_columns(raw.columns)
    if not date_columns:
        raise ValueError(f"No monthly date columns found for {config.metric}.")

    top = clean_msa_rows(raw)
    date_index = pd.to_datetime(date_columns, format="%Y-%m-%d")
    rows: list[dict[str, object]] = []

    for _, row in top.iterrows():
        values = pd.to_numeric(row[date_columns], errors="coerce")
        values.index = date_index
        valid_positions = values[values.notna()].index

        if valid_positions.empty:
            latest_date: object = NA
            latest_position = -1
            latest_value: object = NA
        else:
            latest_date = valid_positions[-1]
            latest_position = int(values.index.get_loc(latest_date))
            latest_value = float(values.iloc[latest_position])

        out = {
            "SizeRank": int(row["SizeRank"]) if not pd.isna(row.get("SizeRank")) else NA,
            "RegionID": row.get("RegionID", NA),
            "RegionName": row.get("RegionName", NA),
            "StateName": row.get("StateName", NA),
            "Metro": row.get("Metro", NA) if "Metro" in top.columns else NA,
            "CountyName": row.get("CountyName", NA) if "CountyName" in top.columns else NA,
            "Latest Date": latest_date,
            "Value Now": latest_value,
        }

        lookbacks = LOOKBACKS[:-1] if config.sheet_name == "For-Sale Inventory" else LOOKBACKS
        for months_back in lookbacks:
            prior = value_at_observation(values, latest_position, months_back) if latest_position >= 0 else NA
            label = LOOKBACK_LABELS[months_back]
            out[f"Value {label} Ago"] = prior
            out[f"% Change vs {label} Ago"] = pct_change(latest_value, prior)

        if config.sheet_name == "For-Sale Inventory":
            value_2019 = value_for_matching_2019_month(values, latest_date) if latest_position >= 0 else NA
            out["2019"] = value_2019
            out["Change versus 2019"] = pct_change(latest_value, value_2019)

        if config.include_drawdown:
            out.update(calculate_max_drawdown(values))

        rows.append(out)

    ordered_columns = (
        FOR_SALE_INVENTORY_COLUMNS
        if config.sheet_name == "For-Sale Inventory"
        else BASE_COLUMNS + (DRAWNDOWN_COLUMNS if config.include_drawdown else [])
    )
    summary = pd.DataFrame(rows).sort_values("SizeRank").reset_index(drop=True)
    summary = summary[ordered_columns]
    stats = {
        "date_columns": len(date_columns),
        "earliest_date": date_columns[0],
        "latest_dataset_date": date_columns[-1],
        "raw_rows": len(raw),
        "output_rows": len(summary),
        "missing_values": int((summary == NA).sum().sum()),
        "us_rows_in_output": int(summary["RegionName"].astype(str).str.lower().eq("united states").sum()),
    }
    return summary, stats


def build_top_msa_reference(raw: pd.DataFrame) -> pd.DataFrame:
    top = clean_msa_rows(raw)
    reference = top[["RegionID", "RegionName", "SizeRank"]].sort_values("SizeRank").reset_index(drop=True)
    reference["MatchName"] = reference["RegionName"].map(normalize_msa_name)
    return reference


def trailing_12_sum_ending(values: pd.Series, end_date: pd.Timestamp) -> object:
    window = values[values.notna() & (values.index <= end_date)].tail(12)
    if len(window) != 12:
        return NA
    return float(window.sum())


def historical_t12_sum(values: pd.Series, latest_date: pd.Timestamp, months_back: int) -> object:
    target_date = latest_date - pd.DateOffset(months=months_back)
    eligible = values[values.notna() & (values.index <= target_date)]
    if eligible.empty:
        return NA
    return trailing_12_sum_ending(values, eligible.index[-1])


def build_zillow_sales_sheet(
    raw: pd.DataFrame,
    config: ZillowSalesConfig,
    top_msa_reference: pd.DataFrame,
) -> tuple[pd.DataFrame, dict[str, object]]:
    date_columns = detect_date_columns(raw.columns)
    if not date_columns:
        raise ValueError(f"No monthly date columns found for {config.metric}.")

    df = raw.copy()
    df["RegionID"] = pd.to_numeric(df["RegionID"], errors="coerce")
    lookup = df.set_index("RegionID", drop=False)
    date_index = pd.to_datetime(date_columns, format="%Y-%m-%d")
    rows: list[dict[str, object]] = []

    for _, msa in top_msa_reference.iterrows():
        region_id = msa["RegionID"]
        region_name = msa["RegionName"]
        if pd.isna(region_id) or region_id not in lookup.index:
            rows.append({column: NA for column in ZILLOW_SALES_COLUMNS} | {"MSA": region_name})
            continue

        source_row = lookup.loc[region_id]
        if isinstance(source_row, pd.DataFrame):
            source_row = source_row.iloc[0]
        values = pd.to_numeric(source_row[date_columns], errors="coerce")
        values.index = date_index
        valid = values.dropna()
        if valid.empty:
            rows.append({column: NA for column in ZILLOW_SALES_COLUMNS} | {"MSA": region_name})
            continue

        latest_date = valid.index[-1]
        current = trailing_12_sum_ending(values, latest_date)
        out = {"MSA": region_name, "Current T12 Sales": current}
        for column_name, months_back in ZILLOW_SALES_LOOKBACKS.items():
            prior = historical_t12_sum(values, latest_date, months_back)
            out[column_name] = prior
            out[column_name.replace("Existing Sales", "% Change vs")] = pct_change(current, prior)
        rows.append(out)

    summary = pd.DataFrame(rows, columns=ZILLOW_SALES_COLUMNS)
    stats = {
        "date_columns": len(date_columns),
        "earliest_date": date_columns[0],
        "latest_dataset_date": date_columns[-1],
        "raw_rows": len(raw),
        "output_rows": len(summary),
        "missing_values": int((summary == NA).sum().sum()),
        "us_rows_in_output": int(summary["MSA"].astype(str).str.lower().eq("united states").sum()),
    }
    return summary, stats


def build_affordability_sheet(
    raw: pd.DataFrame,
    config: AffordabilityConfig,
    top_msa_reference: pd.DataFrame,
) -> tuple[pd.DataFrame, dict[str, object]]:
    date_columns = detect_date_columns(raw.columns)
    if not date_columns:
        raise ValueError(f"No monthly date columns found for {config.metric}.")

    df = raw.copy()
    df["RegionID"] = pd.to_numeric(df["RegionID"], errors="coerce")
    lookup = df.set_index("RegionID", drop=False)
    date_index = pd.to_datetime(date_columns, format="%Y-%m-%d")
    rows: list[dict[str, object]] = []

    for _, msa in top_msa_reference.iterrows():
        region_id = msa["RegionID"]
        region_name = msa["RegionName"]
        if pd.isna(region_id) or region_id not in lookup.index:
            rows.append({column: NA for column in AFFORDABILITY_COLUMNS} | {"MSA": region_name})
            continue

        source_row = lookup.loc[region_id]
        if isinstance(source_row, pd.DataFrame):
            source_row = source_row.iloc[0]
        values = pd.to_numeric(source_row[date_columns], errors="coerce")
        values.index = date_index
        valid = values[values.notna()]
        if valid.empty:
            rows.append({column: NA for column in AFFORDABILITY_COLUMNS} | {"MSA": region_name})
            continue

        latest_date = valid.index[-1]
        out = {
            "MSA": region_name,
            "Percentage of Median Income": float(valid.iloc[-1]),
        }
        for column_name, months_back in AFFORDABILITY_LOOKBACKS.items():
            out[column_name] = closest_prior_value(values, latest_date, months_back)
        rows.append(out)

    summary = pd.DataFrame(rows, columns=AFFORDABILITY_COLUMNS)
    stats = {
        "date_columns": len(date_columns),
        "earliest_date": date_columns[0],
        "latest_dataset_date": date_columns[-1],
        "raw_rows": len(raw),
        "output_rows": len(summary),
        "missing_values": int((summary == NA).sum().sum()),
        "us_rows_in_output": int(summary["MSA"].astype(str).str.lower().eq("united states").sum()),
    }
    return summary, stats


def get_column_by_name_or_position(df: pd.DataFrame, preferred_name: str, fallback_position: int) -> str:
    normalized = {str(column).strip().lower(): column for column in df.columns}
    preferred_key = preferred_name.strip().lower()
    if preferred_key in normalized:
        return str(normalized[preferred_key])
    if len(df.columns) <= fallback_position:
        raise ValueError(f"Missing required column {preferred_name}; fallback position {fallback_position + 1} unavailable.")
    return str(df.columns[fallback_position])


def prepare_redfin_series(raw: pd.DataFrame, config: RedfinConfig) -> tuple[dict[str, pd.Series], dict[str, str], dict[str, object]]:
    date_column = get_column_by_name_or_position(raw, config.date_column, 3)
    msa_column = get_column_by_name_or_position(raw, config.msa_column, 5)
    value_fallback = 10 if config.value_column == "BUYER-SELLER RATIO" else 6
    value_column = get_column_by_name_or_position(raw, config.value_column, value_fallback)

    df = raw[[date_column, msa_column, value_column]].copy()
    df[date_column] = pd.to_datetime(df[date_column], errors="coerce")
    df[value_column] = pd.to_numeric(df[value_column], errors="coerce")
    df["MatchName"] = df[msa_column].map(normalize_msa_name)
    df = df.dropna(subset=[date_column])
    df = df[df["MatchName"].ne("")]
    df = df.sort_values(["MatchName", date_column])

    series_by_msa: dict[str, pd.Series] = {}
    display_name_by_msa: dict[str, str] = {}
    for match_name, group in df.groupby("MatchName"):
        grouped = group.groupby(date_column)[value_column].last().sort_index()
        series_by_msa[match_name] = grouped
        display_name_by_msa[match_name] = redfin_display_msa_name(group[msa_column].iloc[0])

    stats = {
        "date_columns": 1,
        "earliest_date": df[date_column].min().strftime("%Y-%m-%d") if not df.empty else NA,
        "latest_dataset_date": df[date_column].max().strftime("%Y-%m-%d") if not df.empty else NA,
        "raw_rows": len(raw),
        "matched_msa_count": 0,
    }
    return series_by_msa, display_name_by_msa, stats


def ordered_redfin_msa_rows(
    series_by_msa: dict[str, pd.Series],
    display_name_by_msa: dict[str, str],
    top_msa_reference: pd.DataFrame,
) -> list[tuple[str, str, pd.Series]]:
    rows: list[tuple[str, str, pd.Series]] = []
    included: set[str] = set()

    for _, msa in top_msa_reference.iterrows():
        match_name = msa["MatchName"]
        values = series_by_msa.get(match_name)
        if values is None or values.dropna().empty:
            continue
        rows.append((match_name, str(msa["RegionName"]), values))
        included.add(match_name)

    redfin_only = sorted(
        (match_name for match_name in series_by_msa if match_name not in included),
        key=lambda match_name: display_name_by_msa.get(match_name, match_name),
    )
    for match_name in redfin_only:
        values = series_by_msa[match_name]
        if values.dropna().empty:
            continue
        rows.append((match_name, display_name_by_msa.get(match_name, match_name), values))
        included.add(match_name)

    return rows


def build_redfin_homes_sold_sheet(
    raw: pd.DataFrame,
    config: RedfinConfig,
    top_msa_reference: pd.DataFrame,
) -> tuple[pd.DataFrame, dict[str, object]]:
    series_by_msa, display_name_by_msa, stats = prepare_redfin_series(raw, config)
    rows: list[dict[str, object]] = []
    matched_to_zillow_top_150 = 0
    ordered_rows = ordered_redfin_msa_rows(series_by_msa, display_name_by_msa, top_msa_reference)
    top_matches = set(top_msa_reference["MatchName"]) & set(series_by_msa)

    for match_name, region_name, values in ordered_rows:
        if match_name in top_matches:
            matched_to_zillow_top_150 += 1
        valid = values.dropna()
        latest_date = valid.index[-1]
        current = float(valid.iloc[-1])
        out = {"MSA": region_name, "Current Homes Sold": current}
        for value_column, months_back in REDFIN_HOMES_SOLD_LOOKBACKS.items():
            prior = closest_prior_value(values, latest_date, months_back)
            out[value_column] = prior
            out[value_column.replace("Homes Sold", "% Change vs")] = pct_change(current, prior)
        rows.append(out)

    summary = pd.DataFrame(rows, columns=REDFIN_HOMES_SOLD_COLUMNS)
    stats.update(
        {
            "output_rows": len(summary),
            "missing_values": int((summary == NA).sum().sum()),
            "us_rows_in_output": int(summary["MSA"].astype(str).str.lower().eq("united states").sum()),
            "matched_msa_count": matched_to_zillow_top_150,
            "redfin_only_msa_count": len(summary) - matched_to_zillow_top_150,
        }
    )
    return summary, stats


def build_redfin_buyer_seller_sheet(
    raw: pd.DataFrame,
    config: RedfinConfig,
    top_msa_reference: pd.DataFrame,
) -> tuple[pd.DataFrame, dict[str, object]]:
    series_by_msa, display_name_by_msa, stats = prepare_redfin_series(raw, config)
    rows: list[dict[str, object]] = []
    matched_to_zillow_top_150 = 0
    ordered_rows = ordered_redfin_msa_rows(series_by_msa, display_name_by_msa, top_msa_reference)
    top_matches = set(top_msa_reference["MatchName"]) & set(series_by_msa)

    for match_name, region_name, values in ordered_rows:
        if match_name in top_matches:
            matched_to_zillow_top_150 += 1
        valid = values.dropna()
        latest_date = valid.index[-1]
        out = {"MSA": region_name, "Current Buyer/Seller Ratio": float(valid.iloc[-1])}
        for column_name, months_back in REDFIN_BUYER_SELLER_LOOKBACKS.items():
            out[column_name] = closest_prior_value(values, latest_date, months_back)
        rows.append(out)

    summary = pd.DataFrame(rows, columns=REDFIN_BUYER_SELLER_COLUMNS)
    stats.update(
        {
            "output_rows": len(summary),
            "missing_values": int((summary == NA).sum().sum()),
            "us_rows_in_output": int(summary["MSA"].astype(str).str.lower().eq("united states").sum()),
            "matched_msa_count": matched_to_zillow_top_150,
            "redfin_only_msa_count": len(summary) - matched_to_zillow_top_150,
        }
    )
    return summary, stats


def prepare_redfin_investor_series(
    raw: pd.DataFrame,
    config: RedfinInvestorConfig,
) -> tuple[dict[str, pd.Series], dict[str, str], dict[str, object]]:
    date_column = get_column_by_name_or_position(raw, config.date_column, 3)
    msa_column = get_column_by_name_or_position(raw, config.msa_column, 5)
    value_column = get_column_by_name_or_position(raw, config.value_column, 6)

    df = raw[[date_column, msa_column, value_column]].copy()
    df[date_column] = pd.to_datetime(df[date_column], errors="coerce")
    df[value_column] = pd.to_numeric(df[value_column], errors="coerce")
    if config.value_is_percent_points:
        df[value_column] = df[value_column] / 100
    df["MatchName"] = df[msa_column].map(normalize_msa_name)
    df = df.dropna(subset=[date_column])
    df = df[df["MatchName"].ne("")]
    df = df.sort_values(["MatchName", date_column])

    series_by_msa: dict[str, pd.Series] = {}
    display_name_by_msa: dict[str, str] = {}
    for match_name, group in df.groupby("MatchName"):
        series_by_msa[match_name] = group.groupby(date_column)[value_column].last().sort_index()
        display_name_by_msa[match_name] = redfin_display_msa_name(group[msa_column].iloc[0])

    stats = {
        "date_columns": 1,
        "earliest_date": df[date_column].min().strftime("%Y-%m-%d") if not df.empty else NA,
        "latest_dataset_date": df[date_column].max().strftime("%Y-%m-%d") if not df.empty else NA,
        "raw_rows": len(raw),
        "matched_msa_count": 0,
    }
    return series_by_msa, display_name_by_msa, stats


def build_redfin_investor_purchases_sheet(
    raw: pd.DataFrame,
    config: RedfinInvestorConfig,
    top_msa_reference: pd.DataFrame,
) -> tuple[pd.DataFrame, dict[str, object]]:
    series_by_msa, display_name_by_msa, stats = prepare_redfin_investor_series(raw, config)
    rows: list[dict[str, object]] = []
    matched_to_zillow_top_150 = 0
    ordered_rows = ordered_redfin_msa_rows(series_by_msa, display_name_by_msa, top_msa_reference)
    top_matches = set(top_msa_reference["MatchName"]) & set(series_by_msa)

    for match_name, region_name, values in ordered_rows:
        if match_name in top_matches:
            matched_to_zillow_top_150 += 1
        valid = values.dropna()
        latest_date = valid.index[-1]
        current = float(valid.iloc[-1])
        out = {"MSA": region_name, "Current Investor Home Purchases": current}
        for value_column, months_back in REDFIN_INVESTOR_PURCHASES_LOOKBACKS.items():
            prior = closest_prior_value(values, latest_date, months_back)
            out[value_column] = prior
            out[value_column.replace("Investor Home Purchases", "% Change vs")] = pct_change(current, prior)
        rows.append(out)

    summary = pd.DataFrame(rows, columns=REDFIN_INVESTOR_PURCHASES_COLUMNS)
    stats.update(
        {
            "output_rows": len(summary),
            "missing_values": int((summary == NA).sum().sum()),
            "us_rows_in_output": int(summary["MSA"].astype(str).str.lower().eq("united states").sum()),
            "matched_msa_count": matched_to_zillow_top_150,
            "redfin_only_msa_count": len(summary) - matched_to_zillow_top_150,
        }
    )
    return summary, stats


def build_redfin_investor_market_share_sheet(
    raw: pd.DataFrame,
    config: RedfinInvestorConfig,
    top_msa_reference: pd.DataFrame,
) -> tuple[pd.DataFrame, dict[str, object]]:
    series_by_msa, display_name_by_msa, stats = prepare_redfin_investor_series(raw, config)
    rows: list[dict[str, object]] = []
    matched_to_zillow_top_150 = 0
    ordered_rows = ordered_redfin_msa_rows(series_by_msa, display_name_by_msa, top_msa_reference)
    top_matches = set(top_msa_reference["MatchName"]) & set(series_by_msa)

    for match_name, region_name, values in ordered_rows:
        if match_name in top_matches:
            matched_to_zillow_top_150 += 1
        valid = values.dropna()
        latest_date = valid.index[-1]
        out = {"MSA": region_name, "Current Investor Market Share of Purchases": float(valid.iloc[-1])}
        for column_name, months_back in REDFIN_INVESTOR_MARKET_SHARE_LOOKBACKS.items():
            out[column_name] = closest_prior_value(values, latest_date, months_back)
        rows.append(out)

    summary = pd.DataFrame(rows, columns=REDFIN_INVESTOR_MARKET_SHARE_COLUMNS)
    stats.update(
        {
            "output_rows": len(summary),
            "missing_values": int((summary == NA).sum().sum()),
            "us_rows_in_output": int(summary["MSA"].astype(str).str.lower().eq("united states").sum()),
            "matched_msa_count": matched_to_zillow_top_150,
            "redfin_only_msa_count": len(summary) - matched_to_zillow_top_150,
        }
    )
    return summary, stats


def build_redfin_metro_only_share_sheet(
    raw: pd.DataFrame,
    config: RedfinMetroOnlyConfig,
) -> tuple[pd.DataFrame, dict[str, object]]:
    date_column = get_column_by_name_or_position(raw, config.date_column, 3)
    msa_column = get_column_by_name_or_position(raw, config.msa_column, 5)
    value_column = get_column_by_name_or_position(raw, config.value_column, config.value_fallback_position)

    df = raw[[date_column, msa_column, value_column]].copy()
    df[date_column] = pd.to_datetime(df[date_column], errors="coerce")
    df[value_column] = pd.to_numeric(df[value_column], errors="coerce")
    if config.value_is_percent_points:
        df[value_column] = df[value_column] / 100
    df["DisplayName"] = df[msa_column].map(redfin_display_msa_name)
    df["MatchName"] = df["DisplayName"].map(normalize_msa_name)
    df = df.dropna(subset=[date_column])
    df = df[df["MatchName"].ne("")]
    df = df.sort_values(["DisplayName", date_column])

    display_name_by_msa: dict[str, str] = {}
    series_by_msa: dict[str, pd.Series] = {}
    for match_name, group in df.groupby("MatchName"):
        display_name_by_msa[match_name] = group["DisplayName"].iloc[0]
        series_by_msa[match_name] = group.groupby(date_column)[value_column].last().sort_index()

    rows: list[dict[str, object]] = []
    for match_name in sorted(series_by_msa, key=lambda key: display_name_by_msa.get(key, key)):
        values = series_by_msa[match_name]
        valid = values.dropna()
        if valid.empty:
            continue
        latest_date = valid.index[-1]
        out = {
            "MSA": display_name_by_msa.get(match_name, match_name),
            "Current Percent Conventional Conforming": float(valid.iloc[-1]),
        }
        for column_name, months_back in REDFIN_CONV_CONFORMING_LOOKBACKS.items():
            out[column_name] = closest_prior_value(values, latest_date, months_back)
        rows.append(out)

    summary = pd.DataFrame(rows, columns=REDFIN_CONV_CONFORMING_COLUMNS)
    stats = {
        "date_columns": 1,
        "earliest_date": df[date_column].min().strftime("%Y-%m-%d") if not df.empty else NA,
        "latest_dataset_date": df[date_column].max().strftime("%Y-%m-%d") if not df.empty else NA,
        "raw_rows": len(raw),
        "output_rows": len(summary),
        "missing_values": int((summary == NA).sum().sum()),
        "us_rows_in_output": int(summary["MSA"].astype(str).str.lower().eq("united states").sum()),
    }
    return summary, stats


def find_moody_cre_file(base_dir: Path) -> Path:
    preferred = base_dir / MOODY_CRE_FILE
    if preferred.exists():
        return preferred
    matches = sorted(base_dir.glob("Moody CRE.*"))
    if not matches:
        raise FileNotFoundError(f"No Moody CRE file found in {base_dir}.")
    return matches[0]


def quarter_end_date(year: object, quarter: object) -> pd.Timestamp | pd.NaT:
    parsed_year = pd.to_numeric(year, errors="coerce")
    if pd.isna(parsed_year):
        return pd.NaT
    q = str(quarter).strip().upper()
    month_day = {
        "Q1": (3, 31),
        "Q2": (6, 30),
        "Q3": (9, 30),
        "Q4": (12, 31),
    }.get(q)
    if month_day is None:
        return pd.NaT
    month, day = month_day
    return pd.Timestamp(year=int(parsed_year), month=month, day=day)


def build_moody_display_name(row: pd.Series) -> str:
    market = "" if pd.isna(row.get("Market Name")) else str(row.get("Market Name")).strip()
    state = "" if pd.isna(row.get("State")) else str(row.get("State")).strip()
    return f"{market}, {state}" if state and not market.endswith(f", {state}") else market


def load_moody_base_frame(path: Path) -> pd.DataFrame:
    raw = pd.read_excel(path, sheet_name=MOODY_CRE_SHEET)
    required = ["Market Name", "State", "Building Class", "Year", "Period"]
    missing = [column for column in required if column not in raw.columns]
    if missing:
        raise ValueError(f"Moody CRE sheet is missing required columns: {missing}")

    df = raw.copy()
    df = df[df["Building Class"].astype(str).str.lower().eq("all")]
    df = df[df["Period"].astype(str).str.upper().str.match(r"Q[1-4]$", na=False)]
    df["MSA"] = df.apply(build_moody_display_name, axis=1)
    df["Period End"] = [quarter_end_date(year, quarter) for year, quarter in zip(df["Year"], df["Period"])]
    df = df.dropna(subset=["Period End"])
    alias_frames: list[pd.DataFrame] = []
    for moody_name, zillow_names in MOODY_ZILLOW_ALIAS_MAP.items():
        source_rows = df[df["MSA"].eq(moody_name)]
        if source_rows.empty:
            continue
        for zillow_name in zillow_names:
            aliased = source_rows.copy()
            aliased["MSA"] = zillow_name
            alias_frames.append(aliased)
        df = df[~df["MSA"].eq(moody_name)]
    if alias_frames:
        df = pd.concat([df, *alias_frames], ignore_index=True)
    return df


def build_moody_sheet(moody_base: pd.DataFrame, config: MoodyConfig) -> tuple[pd.DataFrame, dict[str, object]]:
    if config.value_column not in moody_base.columns:
        raise ValueError(f"Moody CRE sheet is missing {config.value_column}.")

    columns = ["MSA", f"Current {config.output_label}"]
    for lookback_label in MOODY_LOOKBACKS:
        columns.extend([f"{config.output_label} {lookback_label}", f"% Change vs {lookback_label}"])

    df = moody_base[["MSA", "Period End", config.value_column]].copy()
    df[config.value_column] = pd.to_numeric(df[config.value_column], errors="coerce")
    df = df.sort_values(["MSA", "Period End"])

    rows: list[dict[str, object]] = []
    for msa, group in df.groupby("MSA", sort=True):
        series = group.groupby("Period End")[config.value_column].last().sort_index()
        valid = series.dropna()
        if valid.empty:
            continue
        latest_date = valid.index[-1]
        current = float(valid.iloc[-1])
        out = {"MSA": msa, f"Current {config.output_label}": current}
        for lookback_label, months_back in MOODY_LOOKBACKS.items():
            prior = closest_prior_value(series, latest_date, months_back)
            out[f"{config.output_label} {lookback_label}"] = prior
            out[f"% Change vs {lookback_label}"] = pct_change(current, prior)
        rows.append(out)

    summary = pd.DataFrame(rows, columns=columns)
    stats = {
        "date_columns": 1,
        "earliest_date": df["Period End"].min().strftime("%Y-%m-%d") if not df.empty else NA,
        "latest_dataset_date": df["Period End"].max().strftime("%Y-%m-%d") if not df.empty else NA,
        "raw_rows": len(moody_base),
        "output_rows": len(summary),
        "missing_values": int((summary == NA).sum().sum()),
        "us_rows_in_output": int(summary["MSA"].astype(str).str.lower().eq("united states").sum()),
    }
    return summary, stats


def download_url_bytes(url: str) -> bytes:
    request = Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urlopen(request, timeout=60) as response:
        return response.read()


def get_recent_census_permit_urls() -> list[tuple[str, str]]:
    html = download_url_bytes(CENSUS_PERMITS_PAGE).decode("utf-8", errors="ignore")
    matches = re.findall(r'href=["\']([^"\']*(?:cbsa|msa)monthly_(\d{6})\.xls)["\']', html, flags=re.IGNORECASE)
    urls_by_period: dict[str, str] = {}
    for href, period in matches:
        urls_by_period[period] = urljoin(CENSUS_PERMITS_PAGE, href)
    if len(urls_by_period) < 12:
        raise ValueError(f"Only found {len(urls_by_period)} Census monthly permit files; expected at least 12.")
    return sorted(urls_by_period.items(), reverse=True)[:12]


def read_census_permit_file(period: str, url: str) -> pd.DataFrame:
    raw = pd.read_excel(BytesIO(download_url_bytes(url)), sheet_name="MSA Units", header=None, engine="xlrd")
    if raw.shape[1] < 9:
        raise ValueError(f"Census permit file {url} has fewer columns than expected.")

    data = raw.iloc[8:, [1, 2, 5, 6, 7, 8]].copy()
    data.columns = ["CBSA", "MSA", "1 Unit", "2 Units", "3 and 4 Units", "5 Units or More"]
    data["CBSA"] = pd.to_numeric(data["CBSA"], errors="coerce")
    data = data.dropna(subset=["CBSA"])
    data["CBSA"] = data["CBSA"].astype(int).astype(str)
    data["MSA"] = data["MSA"].astype(str).str.strip()
    data = data[data["MSA"].ne("")]
    for column in ["1 Unit", "2 Units", "3 and 4 Units", "5 Units or More"]:
        data[column] = pd.to_numeric(data[column], errors="coerce").fillna(0)
    data["Period"] = period
    data["Monthly SFR Permits"] = data["1 Unit"] + data["2 Units"] + data["3 and 4 Units"]
    data["Monthly Multifamily Permits"] = data["5 Units or More"]
    return data[["Period", "CBSA", "MSA", "Monthly SFR Permits", "Monthly Multifamily Permits"]]


def normalize_census_metro_name(name: object) -> str:
    text = "" if pd.isna(name) else str(name)
    text = re.sub(r"^\.+", "", text).strip()
    text = re.sub(r"\s+metro\s+area$", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+metropolitan\s+statistical\s+area$", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+", " ", text)
    return text.lower()


def load_census_population_estimates() -> pd.DataFrame:
    raw = pd.read_excel(BytesIO(download_url_bytes(CENSUS_POPULATION_URL)), sheet_name=0, header=None, engine="openpyxl")
    if raw.shape[1] < 8:
        raise ValueError("Census population file has fewer columns than expected.")

    population = raw.iloc[4:, [0, 7]].copy()
    population.columns = ["Geographic Area", "2025 Population"]
    population["Geographic Area"] = population["Geographic Area"].astype(str).str.replace(r"^\.+", "", regex=True).str.strip()
    population["2025 Population"] = pd.to_numeric(population["2025 Population"], errors="coerce")
    population = population.dropna(subset=["2025 Population"])
    population = population[population["Geographic Area"].str.contains("Metro Area", case=False, na=False)]
    population["MatchName"] = population["Geographic Area"].map(normalize_census_metro_name)
    population = population[population["MatchName"].ne("")]
    return population[["MatchName", "2025 Population"]].drop_duplicates("MatchName", keep="first")


def build_census_permits_sheet(config: CensusConfig) -> tuple[pd.DataFrame, dict[str, object]]:
    recent_urls = get_recent_census_permit_urls()
    permit_frames = [read_census_permit_file(period, url) for period, url in recent_urls]
    permits = pd.concat(permit_frames, ignore_index=True)

    grouped = (
        permits.groupby(["CBSA", "MSA"], as_index=False)[["Monthly SFR Permits", "Monthly Multifamily Permits"]]
        .sum()
        .rename(
            columns={
                "Monthly SFR Permits": "T12 SFR Permits",
                "Monthly Multifamily Permits": "T12 Multifamily Permits",
            }
        )
    )
    grouped["T12 Total Permits"] = grouped["T12 SFR Permits"] + grouped["T12 Multifamily Permits"]
    grouped["MatchName"] = grouped["MSA"].map(normalize_census_metro_name)

    population = load_census_population_estimates()
    summary = grouped.merge(population, on="MatchName", how="inner")

    for column in ["T12 SFR Permits", "T12 Multifamily Permits", "T12 Total Permits"]:
        summary[column] = pd.to_numeric(summary[column], errors="coerce").fillna(0)

    for permit_column, ratio_column in [
        ("T12 SFR Permits", "T12 SFR Permits / Population"),
        ("T12 Multifamily Permits", "T12 Multifamily Permits / Population"),
        ("T12 Total Permits", "T12 Total Permits / Population"),
    ]:
        population_numeric = pd.to_numeric(summary["2025 Population"], errors="coerce")
        summary[ratio_column] = [
            (float(permits_value) / float(population_value))
            if not pd.isna(population_value) and population_value > 0
            else NA
            for permits_value, population_value in zip(summary[permit_column], population_numeric)
        ]

    summary = summary.sort_values(["MSA", "CBSA"]).reset_index(drop=True)
    summary = summary[CENSUS_PERMITS_COLUMNS]
    stats = {
        "date_columns": 12,
        "earliest_date": min(period for period, _ in recent_urls),
        "latest_dataset_date": max(period for period, _ in recent_urls),
        "raw_rows": len(permits),
        "output_rows": len(summary),
        "missing_values": int((summary == NA).sum().sum()),
        "us_rows_in_output": int(summary["MSA"].astype(str).str.lower().eq("united states").sum()),
        "permit_file_urls": "; ".join(url for _, url in sorted(recent_urls)),
        "population_url": CENSUS_POPULATION_URL,
    }
    return summary, stats


def build_raw_data_index(
    configs: tuple[MetricConfig | AffordabilityConfig | RedfinConfig | RedfinInvestorConfig | RedfinMetroOnlyConfig | MoodyConfig | CensusConfig | ZillowSalesConfig, ...],
    stats_by_metric: dict[str, dict[str, object]],
    download_timestamp: str,
) -> pd.DataFrame:
    return pd.DataFrame(
        [
            {
                "Metric": config.metric,
                "Zillow Section": config.section,
                "Selected Data Type": config.data_type,
                "Geography": config.geography,
                "Direct CSV URL": config.url,
                "Download Timestamp": download_timestamp,
                "Row Count": stats_by_metric[config.metric]["raw_rows"],
                "Output MSA Rows": stats_by_metric[config.metric]["output_rows"],
                "Earliest Date Column": stats_by_metric[config.metric]["earliest_date"],
                "Latest Date Column": stats_by_metric[config.metric]["latest_dataset_date"],
            }
            for config in configs
        ]
    )


def build_data_dictionary() -> pd.DataFrame:
    definitions = [
        ("SizeRank", "Zillow metro SizeRank. Lower values are larger markets."),
        ("RegionID", "Zillow region identifier."),
        ("RegionName", "MSA name exactly as provided by Zillow."),
        ("StateName", "State name or state abbreviation field supplied by Zillow, when available."),
        ("Metro", "Metro field supplied by Zillow, when available. MSA-level datasets often leave this unavailable."),
        ("CountyName", "County field supplied by Zillow, when available. MSA-level datasets often leave this unavailable."),
        ("Latest Date", "Latest monthly observation date with a non-null value for that MSA and metric."),
        ("Value Now", "Value at the latest non-null monthly observation for that MSA and metric."),
        ("Value Nmo Ago", "Value N monthly observations before the latest non-null value for that MSA and metric."),
        ("% Change vs Nmo Ago", "Value Now divided by Value Nmo Ago minus 1."),
        ("2019", "For-Sale Inventory value from the 2019 month matching the latest observation month, or the closest prior available 2019 month."),
        ("Change versus 2019", "Current For-Sale Inventory divided by the 2019 comparison value minus 1."),
        ("Max Drawdown", "Minimum Current Value divided by Running Prior Peak Value minus 1 across the full available series."),
        ("Drawdown Start Date", "Date of the prior peak associated with the maximum drawdown."),
        ("Drawdown Trough Date", "Date when the maximum drawdown bottomed."),
        ("Peak Value", "Metric value on the drawdown start date."),
        ("Trough Value", "Metric value on the drawdown trough date."),
        ("MSA", "MSA name from the existing top 150 MSA reference list."),
        ("Percentage of Median Income", "Most recent available affordability observation, formatted as a percentage of median income."),
        ("Affordability N Ago", "Closest available affordability value on or before the target lookback date."),
        ("Current Homes Sold", "Most recent available Redfin monthly homes-sold observation for the MSA."),
        ("Homes Sold NM Ago", "Closest available Redfin homes-sold observation on or before the target lookback date."),
        ("% Change vs NM Ago", "Current Homes Sold divided by prior Homes Sold minus 1."),
        ("Current Buyer/Seller Ratio", "Most recent available Redfin buyer-seller ratio observation for the MSA."),
        ("Buyer/Seller Ratio N Ago", "Closest available Redfin buyer-seller ratio observation on or before the target lookback date."),
        ("Current Investor Home Purchases", "Most recent available Redfin quarterly investor home purchases observation for the MSA."),
        ("Investor Home Purchases NM Ago", "Closest available Redfin investor home purchases observation on or before the target quarterly lookback date."),
        ("Current Investor Market Share of Purchases", "Most recent available Redfin quarterly investor market share of purchases observation for the MSA, formatted as a percentage."),
        ("Investor Market Share of Purchases NM Ago", "Closest available Redfin investor market share of purchases observation on or before the target quarterly lookback date."),
        ("Current Percent Conventional Conforming", "Most recent available Redfin monthly percent conventional conforming loan observation for the Redfin metro, formatted as a percentage."),
        ("Percent Conventional Conforming NM Ago", "Closest available Redfin percent conventional conforming loan observation on or before the target monthly lookback date."),
        ("Current Total Employment", "Most recent available Moody CRE quarterly total employment observation for the Moody market."),
        ("Current Households", "Most recent available Moody CRE quarterly households observation for the Moody market."),
        ("Current Population", "Most recent available Moody CRE quarterly population observation for the Moody market."),
        ("Current Avg Household Income", "Most recent available Moody CRE quarterly average household income observation for the Moody market."),
        ("Moody Metric NM Ago", "Closest available Moody CRE value on or before the target quarterly lookback date."),
        ("CBSA", "Census core-based statistical area code from the Building Permits Survey monthly CBSA files."),
        ("2025 Population", "Matched Census 2025 resident population estimate for the metropolitan statistical area."),
        ("T12 SFR Permits", "Trailing 12-month sum of Census current-month 1 Unit, 2 Units, and 3 and 4 Units permit counts."),
        ("T12 Multifamily Permits", "Trailing 12-month sum of Census current-month 5 Units or More permit counts."),
        ("T12 Total Permits", "T12 SFR Permits plus T12 Multifamily Permits."),
        ("T12 Permits / Population", "Trailing 12-month permit count divided by the matched 2025 Census population estimate."),
        ("Current T12 Sales", "Zillow Sales Count Nowcast trailing 12-month sum ending at the latest available monthly observation for the MSA."),
        ("Existing Sales N Ago", "Zillow Sales Count Nowcast trailing 12-month sum ending approximately N years before the latest available monthly observation."),
    ]
    metric_definitions = [
        (config.metric, f"{config.section}: {config.data_type}; Geography: {config.geography}.")
        for config in METRICS + AFFORDABILITY_METRICS + REDFIN_METRICS + REDFIN_INVESTOR_METRICS + REDFIN_METRO_ONLY_METRICS + MOODY_METRICS + CENSUS_METRICS + ZILLOW_SALES_METRICS
    ]
    return pd.DataFrame(definitions + metric_definitions, columns=["Term", "Definition"])


def build_assumptions(download_timestamp: str, unresolved_urls: list[str]) -> pd.DataFrame:
    return pd.DataFrame(
        [
            ("Data source", "Zillow Research Data, https://www.zillow.com/research/data/."),
            ("Redfin data source", "Redfin Data Center Download Hub, https://www.redfin.com/news/data-center/downloads/."),
            ("Download date and time", download_timestamp),
            ("Geography", "Metro & U.S. CSVs were downloaded, then filtered to MSA rows only."),
            ("Redfin geography", "Redfin metro-area CSVs were downloaded and matched to the existing Zillow top 150 MSA reference list by normalized MSA name."),
            ("Top 150 selection", "Each metric tab uses the top 150 MSA rows in that Zillow dataset by ascending SizeRank. The national U.S. row is excluded."),
            ("Date detection", "Monthly columns are automatically detected by parsing column names as YYYY-MM-DD, so newly added Zillow months are included without code changes."),
            ("Return / percent change methodology", "For each MSA and metric, percent change equals Value Now divided by the value N monthly observations before that MSA's latest non-null value, minus 1."),
            ("Affordability lookback methodology", "For new affordability tabs, lookback values use the closest available value on or before the target date approximately 12, 36, 60, or 120 months before the latest observation."),
            ("Redfin lookback methodology", "For Redfin tabs, lookback values use the closest available value on or before the target date approximately N months before the latest Redfin observation for that MSA."),
            ("Redfin investor lookback methodology", "Investor Home Purchases data is quarterly. The 3mo, 6mo, 12mo, 3yrs, 5yrs, 10yrs, and 20 yrs lookbacks use the closest available quarter-end value on or before the target date."),
            ("Redfin column selection", "The pipeline uses Redfin CSV headers when available: PERIOD END, REGION NAME, HOMES SOLD, and BUYER-SELLER RATIO. Positional fallbacks are used only if headers change."),
            ("Redfin investor column selection", "The pipeline uses Redfin CSV headers when available: PERIOD END, REGION NAME, INVESTOR HOME PURCHASES, and INVESTOR MARKET SHARE (%). Positional fallbacks are used only if headers change."),
            ("Redfin conventional conforming selection", "The Redfin Conv Conforming tab uses Redfin metro names directly from the Financing Trends all-metros CSV and does not create unmatched Zillow MSA rows."),
            ("Moody CRE source", "Moody CRE tabs use the local Moody CRE file in the project folder. No Moody CRE web login or download is attempted."),
            ("Moody CRE geography", "Moody tabs use Moody market names with state appended where available to avoid duplicate market labels, rather than forcing Zillow MSA terminology."),
            ("Moody CRE naming aliases", "Selected Moody market names are mapped to Zillow-style names where the match is a clear naming-convention difference, including split rows for combined Moody markets such as Raleigh-Durham and Greensboro/Winston-Salem."),
            ("Moody CRE lookback methodology", "Moody CRE data is quarterly. The 3mo, 6mo, 12mo, 3yrs, 5yrs, and 10yrs lookbacks use the closest available quarter-end value on or before the target date."),
            ("Census permits source", "The Census Permits tab uses the most recent 12 monthly Permits by CBSA Excel files from the Census Building Permits Survey page."),
            ("Census population source", "The Census Permits tab uses the 2025 Census Population Estimates metro-area Excel file from Vintage 2025."),
            ("Census geography", "Census permit rows are kept as the output row set. They are matched only to Census population names, not to Zillow MSAs."),
            ("Census matching methodology", "Census population names are normalized by removing leading dots, the Metro Area suffix, and extra whitespace before matching to permit metro names. Permit rows without an explicit 2025 Census metro population match are excluded."),
            ("Census T12 methodology", "T12 permit values sum current-month permit counts across the 12 latest monthly files. SFR equals 1 Unit plus 2 Units plus 3 and 4 Units; multifamily equals 5 Units or More."),
            ("Zillow sales methodology", "Zillow Sales uses Sales Count Nowcast monthly metro data. Current and historical sales values are trailing 12-month sums, not single-month values."),
            ("Max drawdown methodology", "Calculated only for SFR Home Prices, SFR Rents, and MFR Rents as the minimum Current Value / Running Prior Peak Value - 1 over the full available time series."),
            ("Why N/A appears", "N/A appears when a source does not provide a metadata field, a metric value is missing, the requested lookback observation is unavailable, or a percent change cannot be calculated."),
            ("ZORI vs ZORDI", "SFR Rents and MFR Rents use ZORI CSV paths. ZORDI files are not used."),
            ("Zillow CSV URLs not located automatically", "; ".join(unresolved_urls) if unresolved_urls else "None. All requested direct CSV URLs were located and downloaded."),
        ],
        columns=["Item", "Assumption / Methodology"],
    )


def autofit_worksheet_columns(ws, max_width: int = 72) -> None:
    for column_cells in ws.columns:
        column_letter = get_column_letter(column_cells[0].column)
        max_length = 0
        for cell in column_cells:
            if cell.value is None:
                continue
            max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[column_letter].width = min(max(max_length + 2, 10), max_width)


def add_percent_change_color_scale(ws, range_ref: str) -> None:
    ws.conditional_formatting.add(
        range_ref,
        ColorScaleRule(
            start_type="min",
            start_color="F4CCCC",
            mid_type="num",
            mid_value=0,
            mid_color="FFFFFF",
            end_type="max",
            end_color="D9EAD3",
        ),
    )


def format_workbook(path: Path, metric_formats: dict[str, str]) -> None:
    wb = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    negative_fill = PatternFill("solid", fgColor="FFC7CE")
    drawdown_fill = PatternFill("solid", fgColor="F4B183")

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
        autofit_worksheet_columns(ws)

        if ws.title in metric_formats:
            header_lookup = {cell.value: cell.column for cell in ws[1]}
            max_row = ws.max_row
            value_format = metric_formats[ws.title]

            for column_name, column in header_lookup.items():
                column_letter = get_column_letter(column)
                range_ref = f"{column_letter}2:{column_letter}{max_row}"
                if column_name == "Latest Date" or str(column_name).endswith("Date"):
                    for row in range(2, max_row + 1):
                        ws.cell(row, column).number_format = "yyyy-mm-dd"
                elif column_name == "Value Now" or str(column_name).startswith("Value ") or column_name in {"Peak Value", "Trough Value"}:
                    for row in range(2, max_row + 1):
                        ws.cell(row, column).number_format = value_format
                elif column_name == "2019":
                    for row in range(2, max_row + 1):
                        ws.cell(row, column).number_format = value_format
                elif str(column_name).startswith("% Change") or column_name in {"Max Drawdown", "Change versus 2019"}:
                    for row in range(2, max_row + 1):
                        ws.cell(row, column).number_format = "0.0%"
                    if str(column_name).startswith("% Change") or column_name == "Change versus 2019":
                        add_percent_change_color_scale(ws, range_ref)
                    else:
                        ws.conditional_formatting.add(
                            range_ref,
                            CellIsRule(operator="lessThan", formula=["0"], fill=negative_fill),
                        )

            if "Max Drawdown" in header_lookup:
                column_letter = get_column_letter(header_lookup["Max Drawdown"])
                range_ref = f"{column_letter}2:{column_letter}{max_row}"
                ws.conditional_formatting.add(
                    range_ref,
                    CellIsRule(operator="lessThanOrEqual", formula=["-0.10"], fill=drawdown_fill),
                )
                ws.conditional_formatting.add(
                    range_ref,
                    ColorScaleRule(
                        start_type="min",
                        start_color="F8696B",
                        mid_type="percentile",
                        mid_value=50,
                        mid_color="FFEB84",
                        end_type="max",
                        end_color="63BE7B",
                    ),
                )
        elif ws.title in {config.sheet_name for config in AFFORDABILITY_METRICS}:
            for row in ws.iter_rows(min_row=2):
                for cell in row[1:]:
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = "0.0%"
        elif ws.title == "Redfin Homes Sold":
            header_lookup = {cell.value: cell.column for cell in ws[1]}
            max_row = ws.max_row
            for column_name, column in header_lookup.items():
                if column_name == "MSA":
                    continue
                column_letter = get_column_letter(column)
                range_ref = f"{column_letter}2:{column_letter}{max_row}"
                if str(column_name).startswith("% Change"):
                    for row in range(2, max_row + 1):
                        ws.cell(row, column).number_format = "0.0%"
                    add_percent_change_color_scale(ws, range_ref)
                else:
                    for row in range(2, max_row + 1):
                        ws.cell(row, column).number_format = "#,##0"
        elif ws.title == "Redfin Buyer Seller Ratio":
            for row in ws.iter_rows(min_row=2):
                for cell in row[1:]:
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = "0.00"
        elif ws.title == "Redfin Investor Purchases":
            header_lookup = {cell.value: cell.column for cell in ws[1]}
            data_max_row = ws.max_row
            for column_name, column in header_lookup.items():
                if column_name == "MSA":
                    continue
                column_letter = get_column_letter(column)
                range_ref = f"{column_letter}2:{column_letter}{data_max_row}"
                if str(column_name).startswith("% Change"):
                    for row in range(2, data_max_row + 1):
                        ws.cell(row, column).number_format = "0.0%"
                    add_percent_change_color_scale(ws, range_ref)
                else:
                    for row in range(2, data_max_row + 1):
                        ws.cell(row, column).number_format = "#,##0"
            footnote_row = data_max_row + 2
            ws.cell(footnote_row, 1).value = "*Non-disclosure states not included"
            ws.cell(footnote_row, 1).font = Font(italic=True, color="666666")
        elif ws.title == "Redfin Investor Share Purchases":
            data_max_row = ws.max_row
            for row in ws.iter_rows(min_row=2):
                for cell in row[1:]:
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = "0.0%"
            footnote_row = data_max_row + 2
            ws.cell(footnote_row, 1).value = "*Non-disclosure states not included"
            ws.cell(footnote_row, 1).font = Font(italic=True, color="666666")
        elif ws.title == "Redfin Conv Conforming":
            for row in ws.iter_rows(min_row=2):
                for cell in row[1:]:
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = "0.0%"
        elif ws.title in {config.sheet_name for config in MOODY_METRICS}:
            value_format = next(config.value_format for config in MOODY_METRICS if config.sheet_name == ws.title)
            header_lookup = {cell.value: cell.column for cell in ws[1]}
            max_row = ws.max_row
            for column_name, column in header_lookup.items():
                if column_name == "MSA":
                    continue
                column_letter = get_column_letter(column)
                range_ref = f"{column_letter}2:{column_letter}{max_row}"
                if str(column_name).startswith("% Change"):
                    for row in range(2, max_row + 1):
                        ws.cell(row, column).number_format = "0.0%"
                    add_percent_change_color_scale(ws, range_ref)
                else:
                    for row in range(2, max_row + 1):
                        ws.cell(row, column).number_format = value_format
        elif ws.title == "Census Permits":
            header_lookup = {cell.value: cell.column for cell in ws[1]}
            max_row = ws.max_row
            count_columns = {"2025 Population", "T12 SFR Permits", "T12 Multifamily Permits", "T12 Total Permits"}
            ratio_columns = {
                "T12 SFR Permits / Population",
                "T12 Multifamily Permits / Population",
                "T12 Total Permits / Population",
            }
            for column_name, column in header_lookup.items():
                if column_name in count_columns:
                    for row in range(2, max_row + 1):
                        ws.cell(row, column).number_format = "#,##0"
                elif column_name in ratio_columns:
                    for row in range(2, max_row + 1):
                        ws.cell(row, column).number_format = "0.00%"
        elif ws.title == "Zillow Sales":
            header_lookup = {cell.value: cell.column for cell in ws[1]}
            max_row = ws.max_row
            for column_name, column in header_lookup.items():
                if column_name == "MSA":
                    continue
                column_letter = get_column_letter(column)
                range_ref = f"{column_letter}2:{column_letter}{max_row}"
                if str(column_name).startswith("% Change"):
                    for row in range(2, max_row + 1):
                        ws.cell(row, column).number_format = "0.0%"
                    add_percent_change_color_scale(ws, range_ref)
                else:
                    for row in range(2, max_row + 1):
                        ws.cell(row, column).number_format = "#,##0"

    for sheet_name in ["Raw_Data_Index", "Data_Dictionary", "Assumptions"]:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row in ws.iter_rows():
                for cell in row:
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
            autofit_worksheet_columns(ws, max_width=110)

    wb.save(path)


def validate_workbook(path: Path) -> list[str]:
    wb = load_workbook(path, data_only=False)
    issues: list[str] = []
    metric_sheet_names = {config.sheet_name for config in METRICS}
    for sheet_name in metric_sheet_names:
        ws = wb[sheet_name]
        row_count = ws.max_row - 1
        if row_count > TOP_N:
            issues.append(f"{sheet_name} has {row_count} rows.")
        region_name_col = next(cell.column for cell in ws[1] if cell.value == "RegionName")
        us_rows = [
            row
            for row in range(2, ws.max_row + 1)
            if str(ws.cell(row, region_name_col).value).lower() == "united states"
        ]
        if us_rows:
            issues.append(f"{sheet_name} includes United States rows: {us_rows}.")
        has_drawdown = any(cell.value == "Max Drawdown" for cell in ws[1])
        should_have_drawdown = sheet_name in {"SFR Home Prices", "SFR Rents", "MFR Rents"}
        if has_drawdown != should_have_drawdown:
            issues.append(f"{sheet_name} drawdown columns do not match requirements.")
    for config in AFFORDABILITY_METRICS:
        ws = wb[config.sheet_name]
        headers = [cell.value for cell in ws[1]]
        if headers != AFFORDABILITY_COLUMNS:
            issues.append(f"{config.sheet_name} columns are {headers}.")
        row_count = ws.max_row - 1
        if row_count > TOP_N:
            issues.append(f"{config.sheet_name} has {row_count} rows.")
        msa_col = headers.index("MSA") + 1 if "MSA" in headers else 1
        us_rows = [
            row
            for row in range(2, ws.max_row + 1)
            if str(ws.cell(row, msa_col).value).lower() == "united states"
        ]
        if us_rows:
            issues.append(f"{config.sheet_name} includes United States rows: {us_rows}.")
    expected_redfin_columns = {
        "Redfin Homes Sold": REDFIN_HOMES_SOLD_COLUMNS,
        "Redfin Buyer Seller Ratio": REDFIN_BUYER_SELLER_COLUMNS,
    }
    for sheet_name, expected_headers in expected_redfin_columns.items():
        ws = wb[sheet_name]
        headers = [cell.value for cell in ws[1]]
        if headers != expected_headers:
            issues.append(f"{sheet_name} columns are {headers}.")
        row_count = ws.max_row - 1
        if row_count <= 0:
            issues.append(f"{sheet_name} has no data rows.")
        msa_col = headers.index("MSA") + 1 if "MSA" in headers else 1
        us_rows = [
            row
            for row in range(2, ws.max_row + 1)
            if str(ws.cell(row, msa_col).value).lower() == "united states"
        ]
        if us_rows:
            issues.append(f"{sheet_name} includes United States rows: {us_rows}.")
    expected_investor_columns = {
        "Redfin Investor Purchases": REDFIN_INVESTOR_PURCHASES_COLUMNS,
        "Redfin Investor Share Purchases": REDFIN_INVESTOR_MARKET_SHARE_COLUMNS,
    }
    for sheet_name, expected_headers in expected_investor_columns.items():
        ws = wb[sheet_name]
        headers = [cell.value for cell in ws[1]]
        if headers != expected_headers:
            issues.append(f"{sheet_name} columns are {headers}.")
        row_count = ws.max_row - 1
        data_row_count = sum(
            1
            for row in range(2, ws.max_row + 1)
            if ws.cell(row, 1).value not in (None, "*Non-disclosure states not included")
        )
        if data_row_count <= 0:
            issues.append(f"{sheet_name} has no data rows.")
        msa_col = headers.index("MSA") + 1 if "MSA" in headers else 1
        us_rows = [
            row
            for row in range(2, ws.max_row + 1)
            if str(ws.cell(row, msa_col).value).lower() == "united states"
        ]
        if us_rows:
            issues.append(f"{sheet_name} includes United States rows: {us_rows}.")
        footnotes = [
            row
            for row in range(2, ws.max_row + 1)
            if ws.cell(row, 1).value == "*Non-disclosure states not included"
        ]
        if not footnotes:
            issues.append(f"{sheet_name} is missing the non-disclosure states footnote.")
    if "Redfin Conv Conforming" in wb.sheetnames:
        ws = wb["Redfin Conv Conforming"]
        headers = [cell.value for cell in ws[1]]
        if headers != REDFIN_CONV_CONFORMING_COLUMNS:
            issues.append(f"Redfin Conv Conforming columns are {headers}.")
        row_count = ws.max_row - 1
        if row_count <= 0:
            issues.append("Redfin Conv Conforming has no data rows.")
        msa_col = headers.index("MSA") + 1 if "MSA" in headers else 1
        all_na_rows = [
            row
            for row in range(2, ws.max_row + 1)
            if ws.cell(row, msa_col).value not in (None, NA)
            and all(ws.cell(row, col).value == NA for col in range(2, ws.max_column + 1))
        ]
        if all_na_rows:
            issues.append(f"Redfin Conv Conforming has all-N/A rows: {all_na_rows[:5]}.")
    else:
        issues.append("Redfin Conv Conforming sheet is missing.")
    for config in MOODY_METRICS:
        if config.sheet_name not in wb.sheetnames:
            issues.append(f"{config.sheet_name} sheet is missing.")
            continue
        ws = wb[config.sheet_name]
        expected_headers = ["MSA", f"Current {config.output_label}"]
        for lookback_label in MOODY_LOOKBACKS:
            expected_headers.extend([f"{config.output_label} {lookback_label}", f"% Change vs {lookback_label}"])
        headers = [cell.value for cell in ws[1]]
        if headers != expected_headers:
            issues.append(f"{config.sheet_name} columns are {headers}.")
        row_count = ws.max_row - 1
        if row_count <= 0:
            issues.append(f"{config.sheet_name} has no data rows.")
        all_na_rows = [
            row
            for row in range(2, ws.max_row + 1)
            if ws.cell(row, 1).value not in (None, NA)
            and all(ws.cell(row, col).value == NA for col in range(2, ws.max_column + 1))
        ]
        if all_na_rows:
            issues.append(f"{config.sheet_name} has all-N/A rows: {all_na_rows[:5]}.")
    if "Census Permits" in wb.sheetnames:
        ws = wb["Census Permits"]
        headers = [cell.value for cell in ws[1]]
        if headers != CENSUS_PERMITS_COLUMNS:
            issues.append(f"Census Permits columns are {headers}.")
        row_count = ws.max_row - 1
        if row_count <= 0:
            issues.append("Census Permits has no data rows.")
        header_lookup = {cell.value: cell.column for cell in ws[1]}
        population_na_rows = [
            row
            for row in range(2, ws.max_row + 1)
            if ws.cell(row, header_lookup["2025 Population"]).value in (None, NA)
        ]
        if population_na_rows:
            issues.append(f"Census Permits includes rows without 2025 population: {population_na_rows[:5]}.")
        total_mismatches = []
        ratio_mismatches = []
        for row in range(2, ws.max_row + 1):
            sfr = ws.cell(row, header_lookup["T12 SFR Permits"]).value
            multifamily = ws.cell(row, header_lookup["T12 Multifamily Permits"]).value
            total = ws.cell(row, header_lookup["T12 Total Permits"]).value
            if isinstance(sfr, (int, float)) and isinstance(multifamily, (int, float)) and isinstance(total, (int, float)):
                if abs((sfr + multifamily) - total) > 0.0001:
                    total_mismatches.append(row)
            population = ws.cell(row, header_lookup["2025 Population"]).value
            if isinstance(population, (int, float)) and population > 0:
                for permit_column, ratio_column in [
                    ("T12 SFR Permits", "T12 SFR Permits / Population"),
                    ("T12 Multifamily Permits", "T12 Multifamily Permits / Population"),
                    ("T12 Total Permits", "T12 Total Permits / Population"),
                ]:
                    permits_value = ws.cell(row, header_lookup[permit_column]).value
                    ratio_value = ws.cell(row, header_lookup[ratio_column]).value
                    if isinstance(permits_value, (int, float)) and isinstance(ratio_value, (int, float)):
                        if abs((permits_value / population) - ratio_value) > 0.0000001:
                            ratio_mismatches.append(row)
        if total_mismatches:
            issues.append(f"Census Permits total permit mismatches: {total_mismatches[:5]}.")
        if ratio_mismatches:
            issues.append(f"Census Permits ratio mismatches: {ratio_mismatches[:5]}.")
    else:
        issues.append("Census Permits sheet is missing.")
    if "Zillow Sales" in wb.sheetnames:
        ws = wb["Zillow Sales"]
        headers = [cell.value for cell in ws[1]]
        if headers != ZILLOW_SALES_COLUMNS:
            issues.append(f"Zillow Sales columns are {headers}.")
        row_count = ws.max_row - 1
        if row_count > TOP_N:
            issues.append(f"Zillow Sales has {row_count} rows.")
        if row_count <= 0:
            issues.append("Zillow Sales has no data rows.")
        msa_col = headers.index("MSA") + 1 if "MSA" in headers else 1
        us_rows = [
            row
            for row in range(2, ws.max_row + 1)
            if str(ws.cell(row, msa_col).value).lower() == "united states"
        ]
        if us_rows:
            issues.append(f"Zillow Sales includes United States rows: {us_rows}.")
    return issues


def main() -> None:
    output_path = Path(__file__).resolve().parent / OUTPUT_FILE
    download_timestamp = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    metric_frames: dict[str, pd.DataFrame] = {}
    affordability_frames: dict[str, pd.DataFrame] = {}
    redfin_frames: dict[str, pd.DataFrame] = {}
    redfin_investor_frames: dict[str, pd.DataFrame] = {}
    redfin_metro_only_frames: dict[str, pd.DataFrame] = {}
    moody_frames: dict[str, pd.DataFrame] = {}
    census_frames: dict[str, pd.DataFrame] = {}
    zillow_sales_frames: dict[str, pd.DataFrame] = {}
    stats_by_metric: dict[str, dict[str, object]] = {}
    failures: list[str] = []
    top_msa_reference: pd.DataFrame | None = None

    for config in METRICS:
        try:
            raw = pd.read_csv(config.url)
            if top_msa_reference is None:
                top_msa_reference = build_top_msa_reference(raw)
            frame, stats = build_metric_sheet(raw, config)
            metric_frames[config.sheet_name] = frame
            stats_by_metric[config.metric] = stats
            print(
                f"Downloaded {config.metric}: raw rows={stats['raw_rows']}, "
                f"output rows={stats['output_rows']}, latest CSV month={stats['latest_dataset_date']}, "
                f"N/A cells={stats['missing_values']}"
            )
        except Exception as exc:
            failures.append(f"{config.metric}: {exc}")
            print(f"FAILED {config.metric}: {exc}")

    if failures:
        raise RuntimeError("One or more Zillow datasets failed: " + " | ".join(failures))
    if top_msa_reference is None:
        raise RuntimeError("Unable to build the top 150 MSA reference list.")

    for config in AFFORDABILITY_METRICS:
        try:
            raw = pd.read_csv(config.url)
            frame, stats = build_affordability_sheet(raw, config, top_msa_reference)
            affordability_frames[config.sheet_name] = frame
            stats_by_metric[config.metric] = stats
            print(
                f"Downloaded {config.metric}: raw rows={stats['raw_rows']}, "
                f"output rows={stats['output_rows']}, latest CSV month={stats['latest_dataset_date']}, "
                f"N/A cells={stats['missing_values']}"
            )
        except Exception as exc:
            failures.append(f"{config.metric}: {exc}")
            print(f"FAILED {config.metric}: {exc}")

    if failures:
        raise RuntimeError("One or more Zillow datasets failed: " + " | ".join(failures))

    for config in REDFIN_METRICS:
        try:
            raw = pd.read_csv(config.url)
            if config.sheet_name == "Redfin Homes Sold":
                frame, stats = build_redfin_homes_sold_sheet(raw, config, top_msa_reference)
            else:
                frame, stats = build_redfin_buyer_seller_sheet(raw, config, top_msa_reference)
            redfin_frames[config.sheet_name] = frame
            stats_by_metric[config.metric] = stats
            print(
                f"Downloaded {config.metric}: raw rows={stats['raw_rows']}, "
                f"output rows={stats['output_rows']}, latest CSV month={stats['latest_dataset_date']}, "
                f"matched top-150 MSAs={stats['matched_msa_count']}, "
                f"Redfin-only MSAs={stats['redfin_only_msa_count']}, N/A cells={stats['missing_values']}"
            )
        except Exception as exc:
            failures.append(f"{config.metric}: {exc}")
            print(f"FAILED {config.metric}: {exc}")

    if failures:
        raise RuntimeError("One or more Redfin datasets failed: " + " | ".join(failures))

    investor_raw_cache: dict[str, pd.DataFrame] = {}
    for config in REDFIN_INVESTOR_METRICS:
        try:
            if config.url not in investor_raw_cache:
                investor_raw_cache[config.url] = pd.read_csv(config.url)
            raw = investor_raw_cache[config.url]
            if config.sheet_name == "Redfin Investor Purchases":
                frame, stats = build_redfin_investor_purchases_sheet(raw, config, top_msa_reference)
            else:
                frame, stats = build_redfin_investor_market_share_sheet(raw, config, top_msa_reference)
            redfin_investor_frames[config.sheet_name] = frame
            stats_by_metric[config.metric] = stats
            print(
                f"Downloaded {config.metric}: raw rows={stats['raw_rows']}, "
                f"output rows={stats['output_rows']}, latest CSV quarter={stats['latest_dataset_date']}, "
                f"matched top-150 MSAs={stats['matched_msa_count']}, "
                f"Redfin-only MSAs={stats['redfin_only_msa_count']}, N/A cells={stats['missing_values']}"
            )
        except Exception as exc:
            failures.append(f"{config.metric}: {exc}")
            print(f"FAILED {config.metric}: {exc}")

    if failures:
        raise RuntimeError("One or more Redfin investor datasets failed: " + " | ".join(failures))

    for config in REDFIN_METRO_ONLY_METRICS:
        try:
            raw = pd.read_csv(config.url)
            frame, stats = build_redfin_metro_only_share_sheet(raw, config)
            redfin_metro_only_frames[config.sheet_name] = frame
            stats_by_metric[config.metric] = stats
            print(
                f"Downloaded {config.metric}: raw rows={stats['raw_rows']}, "
                f"output rows={stats['output_rows']}, latest CSV month={stats['latest_dataset_date']}, "
                f"N/A cells={stats['missing_values']}"
            )
        except Exception as exc:
            failures.append(f"{config.metric}: {exc}")
            print(f"FAILED {config.metric}: {exc}")

    if failures:
        raise RuntimeError("One or more Redfin metro-only datasets failed: " + " | ".join(failures))

    try:
        moody_path = find_moody_cre_file(output_path.parent)
        moody_base = load_moody_base_frame(moody_path)
        for config in MOODY_METRICS:
            frame, stats = build_moody_sheet(moody_base, config)
            moody_frames[config.sheet_name] = frame
            stats_by_metric[config.metric] = stats
            print(
                f"Loaded {config.metric}: source rows={stats['raw_rows']}, "
                f"output rows={stats['output_rows']}, latest quarter={stats['latest_dataset_date']}, "
                f"N/A cells={stats['missing_values']}"
            )
    except Exception as exc:
        failures.append(f"Moody CRE: {exc}")
        print(f"FAILED Moody CRE: {exc}")

    if failures:
        raise RuntimeError("One or more Moody CRE datasets failed: " + " | ".join(failures))

    for config in CENSUS_METRICS:
        try:
            frame, stats = build_census_permits_sheet(config)
            census_frames[config.sheet_name] = frame
            stats_by_metric[config.metric] = stats
            print(
                f"Downloaded {config.metric}: monthly source rows={stats['raw_rows']}, "
                f"output rows={stats['output_rows']}, T12 months={stats['earliest_date']} to {stats['latest_dataset_date']}, "
                f"N/A cells={stats['missing_values']}"
            )
        except Exception as exc:
            failures.append(f"{config.metric}: {exc}")
            print(f"FAILED {config.metric}: {exc}")

    if failures:
        raise RuntimeError("One or more Census datasets failed: " + " | ".join(failures))

    for config in ZILLOW_SALES_METRICS:
        try:
            raw = pd.read_csv(config.url)
            frame, stats = build_zillow_sales_sheet(raw, config, top_msa_reference)
            zillow_sales_frames[config.sheet_name] = frame
            stats_by_metric[config.metric] = stats
            print(
                f"Downloaded {config.metric}: raw rows={stats['raw_rows']}, "
                f"output rows={stats['output_rows']}, latest CSV month={stats['latest_dataset_date']}, "
                f"N/A cells={stats['missing_values']}"
            )
        except Exception as exc:
            failures.append(f"{config.metric}: {exc}")
            print(f"FAILED {config.metric}: {exc}")

    if failures:
        raise RuntimeError("One or more Zillow Sales datasets failed: " + " | ".join(failures))

    raw_index = build_raw_data_index(
        METRICS + AFFORDABILITY_METRICS + REDFIN_METRICS + REDFIN_INVESTOR_METRICS + REDFIN_METRO_ONLY_METRICS + MOODY_METRICS + CENSUS_METRICS + ZILLOW_SALES_METRICS,
        stats_by_metric,
        download_timestamp,
    )
    dictionary = build_data_dictionary()
    assumptions = build_assumptions(download_timestamp, unresolved_urls=[])

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for config in METRICS:
            metric_frames[config.sheet_name].to_excel(writer, sheet_name=config.sheet_name, index=False)
        for config in AFFORDABILITY_METRICS:
            affordability_frames[config.sheet_name].to_excel(writer, sheet_name=config.sheet_name, index=False)
        for config in REDFIN_METRICS:
            redfin_frames[config.sheet_name].to_excel(writer, sheet_name=config.sheet_name, index=False)
        for config in REDFIN_INVESTOR_METRICS:
            redfin_investor_frames[config.sheet_name].to_excel(writer, sheet_name=config.sheet_name, index=False)
        for config in REDFIN_METRO_ONLY_METRICS:
            redfin_metro_only_frames[config.sheet_name].to_excel(writer, sheet_name=config.sheet_name, index=False)
        for config in MOODY_METRICS:
            moody_frames[config.sheet_name].to_excel(writer, sheet_name=config.sheet_name, index=False)
        for config in CENSUS_METRICS:
            census_frames[config.sheet_name].to_excel(writer, sheet_name=config.sheet_name, index=False)
        for config in ZILLOW_SALES_METRICS:
            zillow_sales_frames[config.sheet_name].to_excel(writer, sheet_name=config.sheet_name, index=False)
        raw_index.to_excel(writer, sheet_name="Raw_Data_Index", index=False)
        dictionary.to_excel(writer, sheet_name="Data_Dictionary", index=False)
        assumptions.to_excel(writer, sheet_name="Assumptions", index=False)

    format_workbook(output_path, {config.sheet_name: config.value_format for config in METRICS})
    issues = validate_workbook(output_path)
    if issues:
        raise RuntimeError("Workbook validation failed: " + " | ".join(issues))

    print(f"Saved {output_path}")
    print("Quality checks passed: metric tabs have <=150 MSA rows, U.S. row excluded, drawdowns limited to requested tabs, affordability and Redfin tabs validated.")


if __name__ == "__main__":
    main()
