# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 05:48:03 2026

@author: maxin
"""

# ============================================================
# FIA CONSULTING TECH
# FP&A FINANCIAL MODEL
# MODULE 09A - ECONOMIC REALISM AUDIT
# SYNTHETIC DATA QUALITY AND BUSINESS VALIDATION
# ============================================================

from pathlib import Path
import time
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
from scipy.stats import linregress
from scipy.stats import spearmanr

start_time = time.perf_counter()

# ============================================================
# 1. ENVIRONMENT CONFIGURATION
# ============================================================

pd.set_option("display.max_columns", None)
pd.set_option("display.width", 250)
pd.options.display.float_format = "{:,.4f}".format

BASE_DIR = Path(__file__).resolve().parent.parent

INPUT_DIR = BASE_DIR / "INPUT"
OUTPUT_DIR = BASE_DIR / "OUTPUT"

AUDIT_DIR = OUTPUT_DIR / "ECONOMIC_AUDIT"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"
CHARTS_DIR = OUTPUT_DIR / "CHARTS"
CONSOLIDATION_DIR = OUTPUT_DIR / "CONSOLIDATION"

for directory in [
    AUDIT_DIR,
    VALIDATION_DIR,
    CHARTS_DIR
]:
    directory.mkdir(parents=True, exist_ok=True)

print("=" * 85)
print("FIA CONSULTING TECH")
print("FP&A FINANCIAL MODEL")
print("MODULE 09A - ECONOMIC REALISM AUDIT")
print("READ-ONLY HISTORICAL DATA DIAGNOSTICS")
print("=" * 85)

# ============================================================
# 2. AUDIT THRESHOLDS
# ============================================================

THRESHOLDS = {

    "minimum_observations": 24,

    "low_unique_ratio": 0.15,

    "low_coefficient_variation": 0.03,

    "high_repetition_rate": 0.80,

    "high_periodic_match": 0.90,

    "high_autocorrelation": 0.95,

    "high_zero_frequency": 0.75,

    "outlier_iqr_multiplier": 1.5,

    "relative_tolerance": 0.000001,

    "absolute_tolerance": 0.01

}

# ============================================================
# 3. LOAD HISTORICAL MASTER DATASET
# ============================================================

master_path = (
    CONSOLIDATION_DIR
    / "07_Financial_Master_Dataset.xlsx"
)

if not master_path.exists():
    raise FileNotFoundError(master_path)

master = pd.read_excel(
    master_path,
    sheet_name="Monthly_Master"
)

master["mes"] = (
    pd.to_datetime(master["mes"])
    .dt.to_period("M")
    .dt.to_timestamp("M")
)

master = (
    master
    .sort_values("mes")
    .reset_index(drop=True)
)

if master["mes"].duplicated().any():
    raise ValueError(
        "Duplicate periods in historical master."
    )

expected_dates = pd.date_range(
    "2023-10-31",
    periods=36,
    freq="ME"
)

if not pd.DatetimeIndex(
    master["mes"]
).equals(expected_dates):

    raise ValueError(
        "Unexpected historical calendar."
    )

print(f"[OK] Historical master: {len(master)} months")

# ============================================================
# 4. LOAD ALL ORIGINAL INPUT FILES
# ============================================================

datasets = {}

inventory_records = []

for file in sorted(INPUT_DIR.glob("*.xlsx")):

    if file.name.startswith("~$"):
        continue

    df = pd.read_excel(
        file,
        sheet_name="Dados"
    )

    if "mes" in df.columns:

        df["mes"] = (
            pd.to_datetime(df["mes"])
            .dt.to_period("M")
            .dt.to_timestamp("M")
        )

        df = (
            df.sort_values("mes")
            .reset_index(drop=True)
        )

    datasets[file.name] = df

    inventory_records.append({

        "File": file.name,

        "Rows": len(df),

        "Columns": len(df.columns),

        "Missing_Values": int(
            df.isna().sum().sum()
        ),

        "Duplicate_Rows": int(
            df.duplicated().sum()
        )

    })

    print(
        f"[OK] {file.name}: "
        f"{len(df)} rows"
    )

data_inventory = pd.DataFrame(
    inventory_records
)

# ============================================================
# 5. LOAD SPECIFIC OPERATIONAL DATASETS
# ============================================================

fixed_assets = datasets[
    "11_Ativo_Imobilizado.xlsx"
].copy()

opex = datasets[
    "09_Despesas_Operacionais.xlsx"
].copy()

debt = datasets[
    "16_Endividamento.xlsx"
].copy()

customers = datasets[
    "06_Clientes.xlsx"
].copy()

marketing = datasets[
    "07_Marketing.xlsx"
].copy()

taxes = datasets[
    "17_Tributos.xlsx"
].copy()

sales = datasets[
    "05_Vendas.xlsx"
].copy()

# ============================================================
# 6. AUXILIARY FUNCTIONS
# ============================================================

def safe_divide(numerator, denominator):

    if not np.isfinite(denominator):
        return np.nan

    if abs(denominator) < 1e-12:
        return np.nan

    return numerator / denominator


def safe_autocorrelation(series, lag):

    series = pd.Series(
        series,
        dtype=float
    ).reset_index(drop=True)

    if len(series) <= lag + 2:
        return np.nan

    current = series.iloc[lag:].to_numpy()

    previous = series.iloc[:-lag].to_numpy()

    valid = (
        np.isfinite(current)
        & np.isfinite(previous)
    )

    current = current[valid]
    previous = previous[valid]

    if len(current) < 3:
        return np.nan

    if (
        np.std(current) < 1e-12
        or np.std(previous) < 1e-12
    ):
        return np.nan

    return np.corrcoef(
        current,
        previous
    )[0, 1]


def periodic_match(series, lag):

    values = np.asarray(
        series,
        dtype=float
    )

    if len(values) <= lag:
        return np.nan

    current = values[lag:]

    previous = values[:-lag]

    valid = (
        np.isfinite(current)
        & np.isfinite(previous)
    )

    if not valid.any():
        return np.nan

    matches = np.isclose(

        current[valid],

        previous[valid],

        rtol=THRESHOLDS[
            "relative_tolerance"
        ],

        atol=THRESHOLDS[
            "absolute_tolerance"
        ]

    )

    return matches.mean()


def consecutive_match(series):

    return periodic_match(
        series,
        1
    )


def detect_outliers(series):

    series = pd.Series(
        series,
        dtype=float
    )

    q1 = series.quantile(0.25)

    q3 = series.quantile(0.75)

    iqr = q3 - q1

    if not np.isfinite(iqr) or iqr <= 0:

        return (
            pd.Series(
                False,
                index=series.index
            ),
            np.nan,
            np.nan
        )

    multiplier = THRESHOLDS[
        "outlier_iqr_multiplier"
    ]

    lower = q1 - multiplier * iqr

    upper = q3 + multiplier * iqr

    mask = (

        (series < lower)

        | (series > upper)

    )

    return mask, lower, upper


def calculate_trend(series):

    values = np.asarray(
        series,
        dtype=float
    )

    x = np.arange(len(values))

    valid = np.isfinite(values)

    if valid.sum() < 3:

        return np.nan, np.nan, np.nan

    if np.std(values[valid]) < 1e-12:

        return 0.0, np.nan, np.nan

    regression = linregress(

        x[valid],

        values[valid]

    )

    return (

        regression.slope,

        regression.rvalue ** 2,

        regression.pvalue

    )

# ============================================================
# 7. DEFINE VARIABLES FOR ECONOMIC AUDIT
# ============================================================

audit_variables = {

    "Revenue": [

        "receita_bruta_brl",
        "receita_liquida_brl",
        "deducoes_brl",
        "vendas",
        "ticket_medio_brl"

    ],

    "Costs": [

        "cmv_brl",
        "lucro_bruto_brl",
        "gross_margin"

    ],

    "Operating Expenses": [

        "opex_brl",
        "pessoal_brl",
        "administrativo_brl",
        "marketing_brl"

    ],

    "Profitability": [

        "ebitda_brl",
        "ebit_brl",
        "lucro_liquido_brl",
        "ebitda_margin",
        "margem_liquida",
        "roe",
        "roa"

    ],

    "Capital Expenditure": [

        "capex_brl",
        "depreciacao_brl",
        "imobilizado_liquido_brl",
        "capex_to_revenue"

    ],

    "Working Capital": [

        "recebiveis_brl",
        "estoque_brl",
        "fornecedores_brl",
        "compras_brl",
        "working_capital_brl",
        "dso",
        "dio",
        "dpo",
        "cash_conversion_cycle"

    ],

    "Treasury": [

        "caixa_brl",
        "divida_brl",
        "juros_brl",
        "net_debt_brl",
        "captacao_brl",
        "amortizacao_brl"

    ],

    "Cash Flow": [

        "fco_brl",
        "fci_brl",
        "financing_cash_flow_brl",
        "free_cash_flow_brl"

    ],

    "Customers": [

        "clientes_iniciais",
        "clientes_finais",
        "novos",
        "perdidos",
        "churn",
        "frequencia_mensal",
        "customer_base_growth"

    ],

    "Marketing": [

        "midia_brl",
        "receita_atribuida_brl",
        "custo_aquisicao_brl",
        "investimento_campanha_brl",
        "ganho_liquido_brl",
        "roi",
        "roas",
        "cac_brl",
        "ltv_receita_brl"

    ],

    "Taxes": [

        "ir_cs_brl",
        "effective_tax_rate"

    ]

}

# ============================================================
# 8. ENRICH MASTER WITH OPERATIONAL DETAILS
# ============================================================

additional_sources = [

    (
        opex,
        [
            "pessoal_brl",
            "administrativo_brl",
            "marketing_brl"
        ]
    ),

    (
        debt,
        [
            "captacao_brl",
            "amortizacao_brl"
        ]
    )

]

for source, columns in additional_sources:

    if source["mes"].duplicated().any():

        raise ValueError(
            "Duplicate operational source dates."
        )

    for column in columns:

        if column not in master.columns:

            mapping = source.set_index(
                "mes"
            )[column]

            master[column] = (
                master["mes"].map(mapping)
            )

master["ebt_brl"] = (

    master["ebit_brl"]

    - master["juros_brl"]

)

master["effective_tax_rate"] = np.where(

    master["ebt_brl"] > 0,

    master["ir_cs_brl"]
    / master["ebt_brl"].replace(0, np.nan),

    np.nan

)

# ============================================================
# 9. AUDIT RECORDS
# ============================================================

statistics_records = []

risk_records = []

outlier_records = []

periodicity_records = []

missing_variable_records = []


def add_risk(
    category,
    variable,
    severity,
    control,
    observed,
    description
):

    risk_records.append({

        "Category": category,

        "Variable": variable,

        "Severity": severity,

        "Control": control,

        "Observed_Value": observed,

        "Description": description

    })

# ============================================================
# 10. STATISTICAL AND ECONOMIC AUDIT
# ============================================================

for category, variables in audit_variables.items():

    for variable in variables:

        if variable not in master.columns:

            missing_variable_records.append({

                "Category": category,

                "Variable": variable,

                "Status": "NOT AVAILABLE"

            })

            continue

        raw_series = pd.to_numeric(

            master[variable],

            errors="coerce"

        )

        valid_series = raw_series.dropna()

        observations = len(valid_series)

        if observations == 0:

            add_risk(

                category,

                variable,

                "HIGH",

                "Missing Data",

                0,

                "No valid numeric observations."

            )

            continue

        mean = valid_series.mean()

        median = valid_series.median()

        std = valid_series.std(ddof=1)

        minimum = valid_series.min()

        maximum = valid_series.max()

        unique_values = valid_series.round(
            8
        ).nunique()

        unique_ratio = safe_divide(

            unique_values,

            observations

        )

        cv = safe_divide(

            std,

            abs(mean)

        )

        zero_frequency = np.isclose(

            valid_series,

            0,

            atol=1e-10

        ).mean()

        value_counts = (
            valid_series.round(8)
            .value_counts()
        )

        dominant_frequency = (

            value_counts.iloc[0]

            / observations

        )

        repeat_1 = consecutive_match(
            raw_series
        )

        match_3 = periodic_match(
            raw_series,
            3
        )

        match_6 = periodic_match(
            raw_series,
            6
        )

        match_12 = periodic_match(
            raw_series,
            12
        )

        autocorr_1 = safe_autocorrelation(
            raw_series,
            1
        )

        autocorr_3 = safe_autocorrelation(
            raw_series,
            3
        )

        autocorr_6 = safe_autocorrelation(
            raw_series,
            6
        )

        autocorr_12 = safe_autocorrelation(
            raw_series,
            12
        )

        slope, trend_r2, trend_pvalue = (
            calculate_trend(raw_series)
        )

        outlier_mask, lower, upper = (
            detect_outliers(raw_series)
        )

        outlier_count = int(
            outlier_mask.sum()
        )

        statistics_records.append({

            "Category": category,

            "Variable": variable,

            "Observations": observations,

            "Missing_Values": int(
                raw_series.isna().sum()
            ),

            "Mean": mean,

            "Median": median,

            "Standard_Deviation": std,

            "Minimum": minimum,

            "Maximum": maximum,

            "Range": maximum - minimum,

            "Unique_Values": unique_values,

            "Unique_Ratio": unique_ratio,

            "Coefficient_of_Variation": cv,

            "Zero_Frequency": zero_frequency,

            "Dominant_Value_Frequency":
                dominant_frequency,

            "Consecutive_Match": repeat_1,

            "Quarterly_Match": match_3,

            "Semiannual_Match": match_6,

            "Annual_Match": match_12,

            "Autocorrelation_Lag_1":
                autocorr_1,

            "Autocorrelation_Lag_3":
                autocorr_3,

            "Autocorrelation_Lag_6":
                autocorr_6,

            "Autocorrelation_Lag_12":
                autocorr_12,

            "Monthly_Trend_Slope": slope,

            "Trend_R2": trend_r2,

            "Trend_P_Value": trend_pvalue,

            "Outlier_Count": outlier_count,

            "IQR_Lower_Bound": lower,

            "IQR_Upper_Bound": upper

        })

        for lag in [1, 2, 3, 4, 6, 12]:

            periodicity_records.append({

                "Category": category,

                "Variable": variable,

                "Lag_Months": lag,

                "Exact_Match_Rate":
                    periodic_match(
                        raw_series,
                        lag
                    ),

                "Autocorrelation":
                    safe_autocorrelation(
                        raw_series,
                        lag
                    )

            })

        # ----------------------------------------------------
        # CONTROL A - CONSTANT SERIES
        # ----------------------------------------------------

        if unique_values == 1:

            add_risk(

                category,

                variable,

                "HIGH",

                "Constant Series",

                unique_values,

                "All historical observations are identical. "
                "Verify whether a contractual or structural "
                "assumption justifies the pattern."

            )

        # ----------------------------------------------------
        # CONTROL B - LOW NUMBER OF DISTINCT VALUES
        # ----------------------------------------------------

        elif unique_ratio <= THRESHOLDS[
            "low_unique_ratio"
        ]:

            add_risk(

                category,

                variable,

                "HIGH",

                "Low Value Diversity",

                unique_ratio,

                "Very few distinct values relative "
                "to historical observations."

            )

        # ----------------------------------------------------
        # CONTROL C - LOW VARIABILITY
        # ----------------------------------------------------

        if (

            np.isfinite(cv)

            and cv < THRESHOLDS[
                "low_coefficient_variation"
            ]

            and unique_values > 1

        ):

            add_risk(

                category,

                variable,

                "MEDIUM",

                "Low Variability",

                cv,

                "Coefficient of variation is unusually "
                "low under the configured threshold."

            )

        # ----------------------------------------------------
        # CONTROL D - DOMINANT VALUE
        # ----------------------------------------------------

        if (

            dominant_frequency >= THRESHOLDS[
                "high_repetition_rate"
            ]

            and unique_values > 1

        ):

            add_risk(

                category,

                variable,

                "MEDIUM",

                "Dominant Value",

                dominant_frequency,

                "A single value dominates "
                "the historical series."

            )

        # ----------------------------------------------------
        # CONTROL E - QUARTERLY REPETITION
        # ----------------------------------------------------

        if (

            np.isfinite(match_3)

            and match_3 >= THRESHOLDS[
                "high_periodic_match"
            ]

            and unique_values > 1

        ):

            add_risk(

                category,

                variable,

                "HIGH",

                "Deterministic Quarterly Pattern",

                match_3,

                "Values repeat almost exactly every "
                "three months. Review synthetic "
                "generation assumptions."

            )

        # ----------------------------------------------------
        # CONTROL F - ANNUAL REPETITION
        # ----------------------------------------------------

        if (

            np.isfinite(match_12)

            and match_12 >= THRESHOLDS[
                "high_periodic_match"
            ]

            and unique_values > 1

        ):

            add_risk(

                category,

                variable,

                "HIGH",

                "Deterministic Annual Pattern",

                match_12,

                "Values repeat almost exactly "
                "every twelve months."

            )

        # ----------------------------------------------------
        # CONTROL G - HIGH AUTOCORRELATION
        # ----------------------------------------------------

        if (

            np.isfinite(autocorr_1)

            and abs(autocorr_1) >= THRESHOLDS[
                "high_autocorrelation"
            ]

        ):

            add_risk(

                category,

                variable,

                "INFO",

                "High Temporal Dependence",

                autocorr_1,

                "Strong serial dependence. This may be "
                "expected for balance sheet stocks "
                "or trending variables."

            )

        # ----------------------------------------------------
        # CONTROL H - ZERO FREQUENCY
        # ----------------------------------------------------

        if zero_frequency >= THRESHOLDS[
            "high_zero_frequency"
        ]:

            add_risk(

                category,

                variable,

                "INFO",

                "High Zero Frequency",

                zero_frequency,

                "Frequent zero observations. Review "
                "whether the variable represents "
                "intermittent economic activity."

            )

        # ----------------------------------------------------
        # CONTROL I - OUTLIER DETECTION
        # ----------------------------------------------------

        for index in raw_series.index[
            outlier_mask
        ]:

            outlier_records.append({

                "Date": master.loc[index, "mes"],

                "Category": category,

                "Variable": variable,

                "Observed_Value":
                    raw_series.loc[index],

                "Lower_Bound": lower,

                "Upper_Bound": upper,

                "Status": "REVIEW"

            })

# ============================================================
# 11. STATISTICAL REPORTS
# ============================================================

statistics = pd.DataFrame(
    statistics_records
)

periodicity = pd.DataFrame(
    periodicity_records
)

outliers = pd.DataFrame(

    outlier_records,

    columns=[

        "Date",

        "Category",

        "Variable",

        "Observed_Value",

        "Lower_Bound",

        "Upper_Bound",

        "Status"

    ]

)

missing_variables = pd.DataFrame(

    missing_variable_records,

    columns=[

        "Category",

        "Variable",

        "Status"

    ]

)

# ============================================================
# 12. CAPEX DEEP DIVE
# ============================================================

capex = fixed_assets.copy()

capex["Year"] = capex["mes"].dt.year

capex["Month"] = capex["mes"].dt.month

capex["Quarter"] = (

    capex["mes"]
    .dt.to_period("Q")
    .astype(str)

)

capex["Quarter_Month"] = (

    (capex["Month"] - 1) % 3 + 1

)

capex["CAPEX_Change"] = (

    capex["capex_brl"].diff()

)

capex["CAPEX_Change_Pct"] = (

    capex["capex_brl"]

    .div(

        capex["capex_brl"]
        .shift(1)
        .replace(0, np.nan)

    )

    - 1

)

capex["CAPEX_3M_Lag"] = (

    capex["capex_brl"].shift(3)

)

capex["CAPEX_12M_Lag"] = (

    capex["capex_brl"].shift(12)

)

capex["CAPEX_to_Opening_Assets"] = (

    capex["capex_brl"]

    .div(

        capex["imobilizado_inicial_brl"]
        .replace(0, np.nan)

    )

)

capex["Depreciation_Rate"] = (

    capex["depreciacao_brl"]

    .div(

        capex["imobilizado_inicial_brl"]
        .replace(0, np.nan)

    )

)

capex["Calculated_Closing_Assets"] = (

    capex["imobilizado_inicial_brl"]

    + capex["capex_brl"]

    - capex["depreciacao_brl"]

)

capex["Accounting_Difference"] = (

    capex["imobilizado_final_brl"]

    - capex["Calculated_Closing_Assets"]

)

revenue_mapping = master.set_index(
    "mes"
)["receita_liquida_brl"]

capex["Net_Revenue"] = (

    capex["mes"].map(
        revenue_mapping
    )

)

capex["CAPEX_to_Revenue"] = (

    capex["capex_brl"]

    .div(

        capex["Net_Revenue"]
        .replace(0, np.nan)

    )

)

# ============================================================
# 13. CAPEX VALUE DISTRIBUTION
# ============================================================

capex_distribution = (

    capex["capex_brl"]

    .round(2)

    .value_counts()

    .rename_axis("CAPEX_Value_BRL")

    .reset_index(name="Frequency")

    .sort_values("CAPEX_Value_BRL")

)

capex_distribution["Frequency_Pct"] = (

    capex_distribution["Frequency"]

    / len(capex)

)

# ============================================================
# 14. CAPEX QUARTERLY ANALYSIS
# ============================================================

capex_quarterly = (

    capex

    .groupby("Quarter")

    .agg(

        CAPEX_BRL=(
            "capex_brl",
            "sum"
        ),

        Average_CAPEX=(
            "capex_brl",
            "mean"
        ),

        CAPEX_Std=(
            "capex_brl",
            "std"
        ),

        Distinct_Values=(
            "capex_brl",
            "nunique"
        ),

        Net_Revenue=(
            "Net_Revenue",
            "sum"
        ),

        Months=(
            "mes",
            "count"
        )

    )

    .reset_index()

)

capex_quarterly["CAPEX_to_Revenue"] = (

    capex_quarterly["CAPEX_BRL"]

    .div(

        capex_quarterly["Net_Revenue"]
        .replace(0, np.nan)

    )

)

# ============================================================
# 15. CAPEX ANNUAL ANALYSIS
# ============================================================

capex_annual = (

    capex

    .groupby("Year")

    .agg(

        CAPEX_BRL=(
            "capex_brl",
            "sum"
        ),

        Depreciation_BRL=(
            "depreciacao_brl",
            "sum"
        ),

        Average_CAPEX=(
            "capex_brl",
            "mean"
        ),

        CAPEX_Std=(
            "capex_brl",
            "std"
        ),

        Net_Revenue=(
            "Net_Revenue",
            "sum"
        ),

        Months=(
            "mes",
            "count"
        )

    )

    .reset_index()

)

capex_annual["Period_Status"] = np.where(

    capex_annual["Months"].eq(12),

    "FULL YEAR",

    "PARTIAL YEAR"

)

capex_annual["CAPEX_to_Revenue"] = (

    capex_annual["CAPEX_BRL"]

    .div(

        capex_annual["Net_Revenue"]
        .replace(0, np.nan)

    )

)

capex_annual["CAPEX_to_Depreciation"] = (

    capex_annual["CAPEX_BRL"]

    .div(

        capex_annual["Depreciation_BRL"]
        .replace(0, np.nan)

    )

)

# ============================================================
# 16. CAPEX MONTHLY SEASONALITY
# ============================================================

capex_seasonality = (

    capex

    .groupby("Month")

    .agg(

        Average_CAPEX=(
            "capex_brl",
            "mean"
        ),

        Minimum_CAPEX=(
            "capex_brl",
            "min"
        ),

        Maximum_CAPEX=(
            "capex_brl",
            "max"
        ),

        CAPEX_Std=(
            "capex_brl",
            "std"
        ),

        Observations=(
            "capex_brl",
            "count"
        )

    )

    .reset_index()

)

capex_quarter_pattern = (

    capex

    .groupby("Quarter_Month")

    .agg(

        Average_CAPEX=(
            "capex_brl",
            "mean"
        ),

        Minimum_CAPEX=(
            "capex_brl",
            "min"
        ),

        Maximum_CAPEX=(
            "capex_brl",
            "max"
        ),

        CAPEX_Std=(
            "capex_brl",
            "std"
        ),

        Observations=(
            "capex_brl",
            "count"
        )

    )

    .reset_index()

)

# ============================================================
# 17. CAPEX SOURCE RECONCILIATION
# ============================================================

capex_source_check = capex[[

    "mes",

    "capex_brl"

]].merge(

    master[[

        "mes",

        "capex_brl",

        "fci_brl"

    ]],

    on="mes",

    how="outer",

    suffixes=("_Input", "_Master"),

    validate="one_to_one"

)

capex_source_check["Source_Difference"] = (

    capex_source_check["capex_brl_Input"]

    - capex_source_check["capex_brl_Master"]

)

capex_source_check["Investing_CF_Difference"] = (

    capex_source_check["fci_brl"]

    + capex_source_check["capex_brl_Input"]

)

capex_source_check["Source_Status"] = np.where(

    capex_source_check["Source_Difference"]
    .abs()
    .le(0.01),

    "PASS",

    "FAIL"

)

capex_source_check["Investing_CF_Status"] = np.where(

    capex_source_check["Investing_CF_Difference"]
    .abs()
    .le(0.01),

    "PASS",

    "REVIEW"

)

# ============================================================
# 18. SPECIFIC CAPEX ECONOMIC CONTROLS
# ============================================================

capex_values = capex["capex_brl"]

capex_unique = capex_values.nunique()

capex_match_3 = periodic_match(
    capex_values,
    3
)

capex_match_12 = periodic_match(
    capex_values,
    12
)

quarterly_unique = (

    capex_quarterly["CAPEX_BRL"]

    .round(2)

    .nunique()

)

if quarterly_unique == 1:

    add_risk(

        "Capital Expenditure",

        "Quarterly CAPEX",

        "HIGH",

        "Identical Quarterly Investment",

        quarterly_unique,

        "Every historical quarter has the same "
        "total investment. Review the original "
        "synthetic CAPEX generation rule."

    )

if capex_unique <= 3:

    add_risk(

        "Capital Expenditure",

        "capex_brl",

        "HIGH",

        "CAPEX Discrete Pattern",

        capex_unique,

        "CAPEX contains three or fewer distinct "
        "monthly values across the historical period."

    )

if (

    capex["Accounting_Difference"]
    .abs()
    .gt(0.01)
    .any()

):

    add_risk(

        "Capital Expenditure",

        "Fixed Assets",

        "HIGH",

        "Accounting Rollforward",

        capex["Accounting_Difference"]
        .abs()
        .max(),

        "Fixed asset opening balance plus CAPEX "
        "less depreciation does not reconcile."

    )

if capex_source_check[
    "Source_Status"
].eq("FAIL").any():

    add_risk(

        "Capital Expenditure",

        "capex_brl",

        "HIGH",

        "Source Reconciliation",

        capex_source_check[
            "Source_Status"
        ].eq("FAIL").sum(),

        "CAPEX differs between the original "
        "input and consolidated financial master."

    )

# ============================================================
# 19. ECONOMIC CONSISTENCY RATIOS
# ============================================================

economic_ratios = master[[
    "mes"
]].copy()

economic_ratios["Revenue_Growth_MoM"] = (

    master["receita_liquida_brl"]

    .div(

        master["receita_liquida_brl"]
        .shift(1)
        .replace(0, np.nan)

    )

    - 1

)

economic_ratios["Revenue_Growth_YoY"] = (

    master["receita_liquida_brl"]

    .div(

        master["receita_liquida_brl"]
        .shift(12)
        .replace(0, np.nan)

    )

    - 1

)

ratio_definitions = {

    "COGS_to_Revenue": (
        "cmv_brl",
        "receita_liquida_brl"
    ),

    "OPEX_to_Revenue": (
        "opex_brl",
        "receita_liquida_brl"
    ),

    "CAPEX_to_Revenue": (
        "capex_brl",
        "receita_liquida_brl"
    ),

    "Marketing_to_Revenue": (
        "marketing_brl",
        "receita_liquida_brl"
    ),

    "Personnel_to_Revenue": (
        "pessoal_brl",
        "receita_liquida_brl"
    ),

    "CAPEX_to_Depreciation": (
        "capex_brl",
        "depreciacao_brl"
    ),

    "Inventory_to_Revenue": (
        "estoque_brl",
        "receita_liquida_brl"
    ),

    "Receivables_to_Revenue": (
        "recebiveis_brl",
        "receita_liquida_brl"
    ),

    "Media_to_Revenue": (
        "midia_brl",
        "receita_liquida_brl"
    )

}

for ratio, columns in ratio_definitions.items():

    numerator, denominator = columns

    economic_ratios[ratio] = (

        master[numerator]

        .div(

            master[denominator]
            .replace(0, np.nan)

        )

    )

economic_ratios["Effective_Tax_Rate"] = (

    master["effective_tax_rate"]

)

economic_ratios["Gross_Margin"] = (

    master["gross_margin"]

)

economic_ratios["EBITDA_Margin"] = (

    master["ebitda_margin"]

)

economic_ratios["Net_Margin"] = (

    master["margem_liquida"]

)

# ============================================================
# 20. BUSINESS RULE CHECKS
# ============================================================

business_checks = []

business_rules = [

    (

        "Negative Revenue",

        master["receita_liquida_brl"] < 0,

        "HIGH"

    ),

    (

        "Negative CAPEX",

        master["capex_brl"] < 0,

        "HIGH"

    ),

    (

        "Negative Inventory",

        master["estoque_brl"] < 0,

        "HIGH"

    ),

    (

        "Negative Receivables",

        master["recebiveis_brl"] < 0,

        "HIGH"

    ),

    (

        "Negative Financial Debt",

        master["divida_brl"] < 0,

        "HIGH"

    ),

    (

        "Invalid Churn",

        (

            (master["churn"] < 0)

            | (master["churn"] > 1)

        ),

        "HIGH"

    ),

    (

        "Tax Rate Outside 0%-100%",

        (

            (master["effective_tax_rate"] < 0)

            | (master["effective_tax_rate"] > 1)

        ),

        "MEDIUM"

    ),

    (

        "Negative Operating Cash Flow",

        master["fco_brl"] < 0,

        "INFO"

    ),

    (

        "Negative Free Cash Flow",

        master["free_cash_flow_brl"] < 0,

        "INFO"

    ),

    (

        "Negative Cash Position",

        master["caixa_brl"] < 0,

        "HIGH"

    )

]

for control, mask, severity in business_rules:

    count = int(mask.fillna(False).sum())

    business_checks.append({

        "Control": control,

        "Severity": severity,

        "Occurrences": count,

        "Status": (

            "PASS"

            if count == 0

            else "REVIEW"

        )

    })

    if count > 0:

        add_risk(

            "Business Rules",

            control,

            severity,

            control,

            count,

            "Review affected historical periods."

        )

business_validation = pd.DataFrame(
    business_checks
)

# ============================================================
# 21. CROSS-VARIABLE CORRELATION
# ============================================================

correlation_variables = [

    "receita_liquida_brl",

    "cmv_brl",

    "opex_brl",

    "ebitda_brl",

    "lucro_liquido_brl",

    "capex_brl",

    "depreciacao_brl",

    "imobilizado_liquido_brl",

    "estoque_brl",

    "recebiveis_brl",

    "caixa_brl",

    "clientes_finais",

    "novos",

    "midia_brl",

    "fco_brl",

    "free_cash_flow_brl"

]

correlation_data = master[
    correlation_variables
].copy()

pearson_correlation = (

    correlation_data.corr(
        method="pearson"
    )

)

spearman_correlation = (

    correlation_data.corr(
        method="spearman"
    )

)

change_correlation = (

    correlation_data

    .diff()

    .corr(method="pearson")

)

correlation_pairs = []

for i, variable_a in enumerate(
    correlation_variables
):

    for variable_b in correlation_variables[i + 1:]:

        value = pearson_correlation.loc[

            variable_a,

            variable_b

        ]

        if np.isfinite(value):

            correlation_pairs.append({

                "Variable_A": variable_a,

                "Variable_B": variable_b,

                "Pearson": value,

                "Spearman":
                    spearman_correlation.loc[
                        variable_a,
                        variable_b
                    ],

                "First_Difference_Pearson":
                    change_correlation.loc[
                        variable_a,
                        variable_b
                    ],

                "Absolute_Correlation":
                    abs(value)

            })

correlation_pairs = (

    pd.DataFrame(correlation_pairs)

    .sort_values(

        "Absolute_Correlation",

        ascending=False

    )

)

# ============================================================
# 22. RISK CLASSIFICATION
# ============================================================

risks = pd.DataFrame(

    risk_records,

    columns=[

        "Category",

        "Variable",

        "Severity",

        "Control",

        "Observed_Value",

        "Description"

    ]

)

severity_order = {

    "HIGH": 1,

    "MEDIUM": 2,

    "INFO": 3

}

risks["Severity_Order"] = (

    risks["Severity"].map(
        severity_order
    )

)

risks = (

    risks

    .sort_values([

        "Severity_Order",

        "Category",

        "Variable"

    ])

    .drop(columns="Severity_Order")

    .reset_index(drop=True)

)

risk_summary = (

    risks

    .groupby([

        "Category",

        "Severity"

    ])

    .size()

    .unstack(fill_value=0)

    .reset_index()

)

high_risks = risks.loc[
    risks["Severity"].eq("HIGH")
].copy()

medium_risks = risks.loc[
    risks["Severity"].eq("MEDIUM")
].copy()

info_risks = risks.loc[
    risks["Severity"].eq("INFO")
].copy()

# ============================================================
# 23. CAPEX DIAGNOSTIC CONCLUSION
# ============================================================

source_failures = int(

    capex_source_check[
        "Source_Status"
    ].eq("FAIL").sum()

)

if source_failures > 0:

    capex_conclusion = (

        "CAPEX source mismatch detected. "

        "Investigate consolidation before "

        "changing historical assumptions."

    )

elif (

    capex_match_3 >= 0.90

    and capex_unique <= 3

):

    capex_conclusion = (

        "Strong deterministic quarterly pattern "

        "confirmed in the original input. "

        "The historical synthetic CAPEX generation "

        "rule requires business review."

    )

else:

    capex_conclusion = (

        "CAPEX does not meet the configured "

        "deterministic quarterly pattern criteria. "

        "Review statistical results and visualization."

    )

# ============================================================
# 24. EXECUTIVE SUMMARY
# ============================================================

executive_summary = pd.DataFrame([

    [
        "Historical Months",
        len(master)
    ],

    [
        "Input Files Audited",
        len(datasets)
    ],

    [
        "Variables Audited",
        len(statistics)
    ],

    [
        "Missing Audit Variables",
        len(missing_variables)
    ],

    [
        "Total Diagnostic Alerts",
        len(risks)
    ],

    [
        "High Priority Alerts",
        len(high_risks)
    ],

    [
        "Medium Priority Alerts",
        len(medium_risks)
    ],

    [
        "Informational Alerts",
        len(info_risks)
    ],

    [
        "IQR Outlier Candidates",
        len(outliers)
    ],

    [
        "Historical CAPEX Total",
        capex_values.sum()
    ],

    [
        "CAPEX Distinct Values",
        capex_unique
    ],

    [
        "CAPEX Mean",
        capex_values.mean()
    ],

    [
        "CAPEX Standard Deviation",
        capex_values.std()
    ],

    [
        "CAPEX Quarterly Match (%)",
        capex_match_3 * 100
    ],

    [
        "CAPEX Annual Match (%)",
        capex_match_12 * 100
    ],

    [
        "Distinct Quarterly CAPEX Totals",
        quarterly_unique
    ],

    [
        "CAPEX Source Failures",
        source_failures
    ],

    [
        "CAPEX Diagnostic Conclusion",
        capex_conclusion
    ],

    [
        "Original Input Files Modified",
        0
    ]

], columns=["Metric", "Value"])

# ============================================================
# 25. AUDIT METHODOLOGY
# ============================================================

methodology = pd.DataFrame([

    [
        "Scope",
        "36 historical months from October 2023 "
        "to September 2026."
    ],

    [
        "Data Source",
        "Original INPUT files and Module 07 "
        "Monthly_Master."
    ],

    [
        "Audit Type",
        "Read-only economic realism diagnostics."
    ],

    [
        "Coefficient of Variation",
        "Standard deviation divided by "
        "absolute mean."
    ],

    [
        "Unique Ratio",
        "Distinct observations divided by "
        "valid observations."
    ],

    [
        "Periodic Match",
        "Proportion of observations matching "
        "their lagged values."
    ],

    [
        "Autocorrelation",
        "Pearson correlation between "
        "a series and its lagged values."
    ],

    [
        "Trend Analysis",
        "Linear regression against monthly "
        "time index."
    ],

    [
        "Outliers",
        "IQR screening with a 1.5 multiplier. "
        "Outliers are candidates, not confirmed errors."
    ],

    [
        "Pearson Correlation",
        "Linear association between variables."
    ],

    [
        "Spearman Correlation",
        "Rank-based monotonic association."
    ],

    [
        "First Differences",
        "Correlation of monthly changes to "
        "reduce common-trend effects."
    ],

    [
        "HIGH Severity",
        "Priority review, not automatic proof "
        "of invalid data."
    ],

    [
        "MEDIUM Severity",
        "Potentially simplified economic behavior."
    ],

    [
        "INFO Severity",
        "Contextual diagnostic observation."
    ],

    [
        "CAPEX Accounting",
        "Opening fixed assets plus CAPEX "
        "less depreciation."
    ],

    [
        "Investing Cash Flow",
        "Comparison assumes CAPEX is the only "
        "historical investing cash flow."
    ],

    [
        "Partial Years",
        "2023 and 2026 are incomplete historical years."
    ],

    [
        "Limitations",
        "Synthetic dataset with limited sample size. "
        "No external industry benchmark."
    ],

    [
        "Data Preservation",
        "No original input or previous module "
        "output is overwritten."
    ]

], columns=["Methodology", "Description"])

threshold_report = pd.DataFrame(

    list(THRESHOLDS.items()),

    columns=[

        "Threshold",

        "Value"

    ]

)

# ============================================================
# 26. EXCEL EXPORT ENGINE
# ============================================================

percentage_columns = {

    "Unique_Ratio",

    "Coefficient_of_Variation",

    "Zero_Frequency",

    "Dominant_Value_Frequency",

    "Consecutive_Match",

    "Quarterly_Match",

    "Semiannual_Match",

    "Annual_Match",

    "Exact_Match_Rate",

    "Frequency_Pct",

    "CAPEX_Change_Pct",

    "CAPEX_to_Revenue",

    "CAPEX_to_Opening_Assets",

    "Depreciation_Rate",

    "Revenue_Growth_MoM",

    "Revenue_Growth_YoY",

    "COGS_to_Revenue",

    "OPEX_to_Revenue",

    "Marketing_to_Revenue",

    "Personnel_to_Revenue",

    "Inventory_to_Revenue",

    "Receivables_to_Revenue",

    "Media_to_Revenue",

    "Effective_Tax_Rate",

    "Gross_Margin",

    "EBITDA_Margin",

    "Net_Margin"

}


def export_excel(path, reports):

    with pd.ExcelWriter(

        path,

        engine="xlsxwriter",

        datetime_format="yyyy-mm-dd"

    ) as writer:

        workbook = writer.book

        header_format = workbook.add_format({

            "bold": True,

            "font_color": "#FFFFFF",

            "bg_color": "#17365D",

            "text_wrap": True,

            "border": 1

        })

        number_format = workbook.add_format({

            "num_format": "#,##0.00"

        })

        percentage_format = workbook.add_format({

            "num_format": "0.00%"

        })

        red_format = workbook.add_format({

            "bg_color": "#FFC7CE",

            "font_color": "#9C0006"

        })

        yellow_format = workbook.add_format({

            "bg_color": "#FFEB9C",

            "font_color": "#9C6500"

        })

        blue_format = workbook.add_format({

            "bg_color": "#DDEBF7",

            "font_color": "#17365D"

        })

        green_format = workbook.add_format({

            "bg_color": "#C6EFCE",

            "font_color": "#006100"

        })

        for sheet_name, df in reports.items():

            df.to_excel(

                writer,

                sheet_name=sheet_name,

                index=False

            )

            worksheet = writer.sheets[sheet_name]

            worksheet.freeze_panes(1, 1)

            worksheet.set_row(0, 32)

            if len(df.columns) > 0:

                worksheet.autofilter(

                    0,

                    0,

                    len(df),

                    len(df.columns) - 1

                )

            for index, column in enumerate(df.columns):

                worksheet.write(

                    0,

                    index,

                    column,

                    header_format

                )

                width = min(

                    max(

                        [len(str(column))]

                        + df[column]
                        .astype(str)
                        .map(len)
                        .tolist()

                    ) + 3,

                    85

                )

                if column in percentage_columns:

                    fmt = percentage_format

                elif pd.api.types.is_numeric_dtype(
                    df[column]
                ):

                    fmt = number_format

                else:

                    fmt = None

                worksheet.set_column(

                    index,

                    index,

                    width,

                    fmt

                )

            for status_column in [

                "Severity",

                "Status",

                "Source_Status",

                "Investing_CF_Status"

            ]:

                if (

                    status_column not in df.columns

                    or df.empty

                ):

                    continue

                col = df.columns.get_loc(
                    status_column
                )

                for status, fmt in [

                    ("HIGH", red_format),

                    ("FAIL", red_format),

                    ("MEDIUM", yellow_format),

                    ("REVIEW", yellow_format),

                    ("INFO", blue_format),

                    ("PASS", green_format)

                ]:

                    worksheet.conditional_format(

                        1,

                        col,

                        len(df),

                        col,

                        {

                            "type": "cell",

                            "criteria": "equal to",

                            "value": f'"{status}"',

                            "format": fmt

                        }

                    )

# ============================================================
# 27. EXPORT MAIN ECONOMIC AUDIT
# ============================================================

audit_path = (

    AUDIT_DIR

    / "09A_Economic_Realism_Audit.xlsx"

)

export_excel(

    audit_path,

    {

        "Executive_Summary":
            executive_summary,

        "Data_Inventory":
            data_inventory,

        "Descriptive_Statistics":
            statistics,

        "Risk_Register":
            risks,

        "Risk_Summary":
            risk_summary,

        "High_Priority":
            high_risks,

        "Medium_Priority":
            medium_risks,

        "Periodicity":
            periodicity,

        "Outlier_Candidates":
            outliers,

        "Economic_Ratios":
            economic_ratios,

        "Business_Rules":
            business_validation,

        "Missing_Variables":
            missing_variables,

        "Audit_Thresholds":
            threshold_report,

        "Methodology":
            methodology

    }

)

# ============================================================
# 28. EXPORT CAPEX DEEP DIVE
# ============================================================

capex_path = (

    AUDIT_DIR

    / "09A_CAPEX_Deep_Dive.xlsx"

)

export_excel(

    capex_path,

    {

        "Executive_Summary":
            executive_summary,

        "Monthly_CAPEX":
            capex,

        "Value_Distribution":
            capex_distribution,

        "Quarterly_CAPEX":
            capex_quarterly,

        "Annual_CAPEX":
            capex_annual,

        "Monthly_Seasonality":
            capex_seasonality,

        "Quarterly_Pattern":
            capex_quarter_pattern,

        "Source_Reconciliation":
            capex_source_check

    }

)

# ============================================================
# 29. EXPORT CORRELATION ANALYSIS
# ============================================================

correlation_path = (

    AUDIT_DIR

    / "09A_Correlation_Analysis.xlsx"

)

export_excel(

    correlation_path,

    {

        "Pearson":
            pearson_correlation
            .rename_axis("Variable")
            .reset_index(),

        "Spearman":
            spearman_correlation
            .rename_axis("Variable")
            .reset_index(),

        "First_Differences":
            change_correlation
            .rename_axis("Variable")
            .reset_index(),

        "Correlation_Pairs":
            correlation_pairs

    }

)

# ============================================================
# 30. EXPORT VALIDATION REPORT
# ============================================================

validation_path = (

    VALIDATION_DIR

    / "09A_Economic_Realism_Validation.xlsx"

)

export_excel(

    validation_path,

    {

        "Executive_Summary":
            executive_summary,

        "Risk_Register":
            risks,

        "High_Priority":
            high_risks,

        "Business_Rules":
            business_validation,

        "CAPEX_Reconciliation":
            capex_source_check,

        "Methodology":
            methodology

    }

)

# ============================================================
# 31. EXPORT CSV FILES
# ============================================================

statistics.to_csv(

    AUDIT_DIR
    / "09A_Descriptive_Statistics.csv",

    index=False,

    encoding="utf-8-sig"

)

risks.to_csv(

    AUDIT_DIR
    / "09A_Risk_Register.csv",

    index=False,

    encoding="utf-8-sig"

)

# ============================================================
# 32. CHART CONFIGURATION
# ============================================================

plt.close("all")

generated_charts = []


def thousands_formatter(value, position):

    return f"R$ {value / 1000:,.1f}K"


def millions_formatter(value, position):

    return f"R$ {value / 1000000:,.2f}M"


def finish_chart(fig, ax, filename):

    ax.grid(

        True,

        alpha=0.20

    )

    fig.tight_layout()

    path = CHARTS_DIR / filename

    fig.savefig(

        path,

        dpi=200,

        bbox_inches="tight"

    )

    generated_charts.append(path)

    plt.show()

# ============================================================
# 33. CHART 01 - CAPEX EVOLUTION
# ============================================================

fig, ax = plt.subplots(
    figsize=(15, 6)
)

ax.bar(

    capex["mes"],

    capex["capex_brl"],

    width=20

)

ax.set_title(

    "Historical CAPEX Evolution | Economic Audit",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        thousands_formatter
    )

)

ax.set_ylabel("Capital Expenditure")

fig.autofmt_xdate()

finish_chart(

    fig,

    ax,

    "09A_01_CAPEX_Evolution.png"

)

# ============================================================
# 34. CHART 02 - CAPEX VALUE FREQUENCY
# ============================================================

fig, ax = plt.subplots(
    figsize=(10, 6)
)

labels = [

    f"R$ {value:,.2f}"

    for value in capex_distribution[
        "CAPEX_Value_BRL"
    ]

]

ax.bar(

    labels,

    capex_distribution["Frequency"]

)

ax.set_title(

    "CAPEX Value Frequency Distribution",

    fontsize=15,

    fontweight="bold"

)

ax.set_ylabel("Number of Months")

ax.tick_params(
    axis="x",
    rotation=45
)

finish_chart(

    fig,

    ax,

    "09A_02_CAPEX_Value_Frequency.png"

)

# ============================================================
# 35. CHART 03 - QUARTERLY CAPEX
# ============================================================

fig, ax = plt.subplots(
    figsize=(14, 6)
)

ax.bar(

    capex_quarterly["Quarter"],

    capex_quarterly["CAPEX_BRL"]

)

ax.set_title(

    "Quarterly CAPEX | Repetition Diagnostic",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        thousands_formatter
    )

)

ax.tick_params(

    axis="x",

    rotation=45

)

finish_chart(

    fig,

    ax,

    "09A_03_Quarterly_CAPEX.png"

)

# ============================================================
# 36. CHART 04 - QUARTERLY CAPEX PATTERN
# ============================================================

fig, ax = plt.subplots(
    figsize=(9, 6)
)

ax.bar(

    capex_quarter_pattern["Quarter_Month"],

    capex_quarter_pattern["Average_CAPEX"]

)

ax.set_xticks([1, 2, 3])

ax.set_xticklabels([

    "First Month",

    "Second Month",

    "Third Month"

])

ax.set_title(

    "Average CAPEX by Position Within Quarter",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        thousands_formatter
    )

)

finish_chart(

    fig,

    ax,

    "09A_04_CAPEX_Quarterly_Pattern.png"

)

# ============================================================
# 37. CHART 05 - CAPEX MONTHLY SEASONALITY
# ============================================================

fig, ax = plt.subplots(
    figsize=(12, 6)
)

ax.bar(

    capex_seasonality["Month"],

    capex_seasonality["Average_CAPEX"]

)

ax.set_xticks(range(1, 13))

ax.set_xticklabels([

    "Jan", "Feb", "Mar", "Apr",

    "May", "Jun", "Jul", "Aug",

    "Sep", "Oct", "Nov", "Dec"

])

ax.set_title(

    "Average CAPEX by Calendar Month",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        thousands_formatter
    )

)

finish_chart(

    fig,

    ax,

    "09A_05_CAPEX_Seasonality.png"

)

# ============================================================
# 38. CHART 06 - CAPEX AUTOCORRELATION
# ============================================================

lags = list(range(1, 19))

autocorrelation_values = [

    safe_autocorrelation(

        capex_values,

        lag

    )

    for lag in lags

]

fig, ax = plt.subplots(
    figsize=(12, 6)
)

ax.bar(

    lags,

    autocorrelation_values

)

ax.axhline(0)

ax.set_xticks(lags)

ax.set_ylim(-1.1, 1.1)

ax.set_xlabel("Lag in Months")

ax.set_ylabel("Autocorrelation")

ax.set_title(

    "CAPEX Autocorrelation | Periodicity Detection",

    fontsize=15,

    fontweight="bold"

)

finish_chart(

    fig,

    ax,

    "09A_06_CAPEX_Autocorrelation.png"

)

# ============================================================
# 39. CHART 07 - CAPEX EXACT REPETITION
# ============================================================

match_values = [

    periodic_match(

        capex_values,

        lag

    )

    for lag in lags

]

fig, ax = plt.subplots(
    figsize=(12, 6)
)

ax.bar(

    lags,

    match_values

)

ax.set_xticks(lags)

ax.set_ylim(0, 1.10)

ax.yaxis.set_major_formatter(

    mtick.PercentFormatter(1)

)

ax.set_title(

    "CAPEX Exact Repetition by Monthly Lag",

    fontsize=15,

    fontweight="bold"

)

ax.set_xlabel("Lag in Months")

finish_chart(

    fig,

    ax,

    "09A_07_CAPEX_Exact_Repetition.png"

)

# ============================================================
# 40. CHART 08 - CAPEX VS DEPRECIATION
# ============================================================

fig, ax = plt.subplots(
    figsize=(15, 6)
)

ax.plot(

    capex["mes"],

    capex["capex_brl"],

    marker="o",

    label="CAPEX"

)

ax.plot(

    capex["mes"],

    capex["depreciacao_brl"],

    marker="o",

    label="Depreciation"

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        thousands_formatter
    )

)

ax.set_title(

    "CAPEX vs Depreciation",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

fig.autofmt_xdate()

finish_chart(

    fig,

    ax,

    "09A_08_CAPEX_vs_Depreciation.png"

)

# ============================================================
# 41. CHART 09 - FIXED ASSETS EVOLUTION
# ============================================================

fig, ax = plt.subplots(
    figsize=(14, 6)
)

ax.plot(

    capex["mes"],

    capex["imobilizado_final_brl"],

    marker="o",

    linewidth=2

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        thousands_formatter
    )

)

ax.set_title(

    "Net Fixed Assets Evolution",

    fontsize=15,

    fontweight="bold"

)

fig.autofmt_xdate()

finish_chart(

    fig,

    ax,

    "09A_09_Fixed_Assets_Evolution.png"

)

# ============================================================
# 42. CHART 10 - CAPEX INTENSITY
# ============================================================

fig, ax = plt.subplots(
    figsize=(14, 6)
)

ax.plot(

    capex["mes"],

    capex["CAPEX_to_Revenue"],

    marker="o"

)

ax.yaxis.set_major_formatter(

    mtick.PercentFormatter(1)

)

ax.set_title(

    "Capital Intensity | CAPEX as Percentage of Revenue",

    fontsize=15,

    fontweight="bold"

)

fig.autofmt_xdate()

finish_chart(

    fig,

    ax,

    "09A_10_CAPEX_Intensity.png"

)

# ============================================================
# 43. CHART 11 - CAPEX VS REVENUE
# ============================================================

fig, ax = plt.subplots(
    figsize=(10, 7)
)

ax.scatter(

    capex["Net_Revenue"],

    capex["capex_brl"],

    s=55,

    alpha=0.75

)

ax.xaxis.set_major_formatter(

    mtick.FuncFormatter(
        thousands_formatter
    )

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        thousands_formatter
    )

)

ax.set_xlabel("Net Revenue")

ax.set_ylabel("CAPEX")

ax.set_title(

    "CAPEX vs Revenue | Economic Relationship",

    fontsize=15,

    fontweight="bold"

)

finish_chart(

    fig,

    ax,

    "09A_11_CAPEX_vs_Revenue.png"

)

# ============================================================
# 44. CHART 12 - VARIABLE DIVERSITY
# ============================================================

diversity_plot = (

    statistics

    .sort_values("Unique_Ratio")

    .head(20)

    .sort_values(
        "Unique_Ratio",
        ascending=False
    )

)

fig, ax = plt.subplots(
    figsize=(13, 9)
)

ax.barh(

    diversity_plot["Variable"],

    diversity_plot["Unique_Ratio"]

)

ax.xaxis.set_major_formatter(

    mtick.PercentFormatter(1)

)

ax.set_title(

    "Variables with Lowest Historical Value Diversity",

    fontsize=15,

    fontweight="bold"

)

finish_chart(

    fig,

    ax,

    "09A_12_Low_Value_Diversity.png"

)

# ============================================================
# 45. CHART 13 - COEFFICIENT OF VARIATION
# ============================================================

cv_plot = (

    statistics

    .replace([np.inf, -np.inf], np.nan)

    .dropna(
        subset=["Coefficient_of_Variation"]
    )

    .sort_values("Coefficient_of_Variation")

    .head(20)

    .sort_values(

        "Coefficient_of_Variation",

        ascending=False

    )

)

fig, ax = plt.subplots(
    figsize=(13, 9)
)

ax.barh(

    cv_plot["Variable"],

    cv_plot["Coefficient_of_Variation"]

)

ax.xaxis.set_major_formatter(

    mtick.PercentFormatter(1)

)

ax.set_title(

    "Variables with Lowest Relative Variability",

    fontsize=15,

    fontweight="bold"

)

finish_chart(

    fig,

    ax,

    "09A_13_Low_Variability.png"

)

# ============================================================
# 46. CHART 14 - QUARTERLY REPETITION
# ============================================================

quarterly_plot = (

    statistics

    .dropna(subset=["Quarterly_Match"])

    .sort_values(

        "Quarterly_Match",

        ascending=False

    )

    .head(20)

    .sort_values("Quarterly_Match")

)

fig, ax = plt.subplots(
    figsize=(13, 9)
)

ax.barh(

    quarterly_plot["Variable"],

    quarterly_plot["Quarterly_Match"]

)

ax.xaxis.set_major_formatter(

    mtick.PercentFormatter(1)

)

ax.set_title(

    "Quarterly Repetition Across Financial Variables",

    fontsize=15,

    fontweight="bold"

)

finish_chart(

    fig,

    ax,

    "09A_14_Quarterly_Repetition.png"

)

# ============================================================
# 47. CHART 15 - ANNUAL REPETITION
# ============================================================

annual_plot = (

    statistics

    .dropna(subset=["Annual_Match"])

    .sort_values(

        "Annual_Match",

        ascending=False

    )

    .head(20)

    .sort_values("Annual_Match")

)

fig, ax = plt.subplots(
    figsize=(13, 9)
)

ax.barh(

    annual_plot["Variable"],

    annual_plot["Annual_Match"]

)

ax.xaxis.set_major_formatter(

    mtick.PercentFormatter(1)

)

ax.set_title(

    "Annual Repetition Across Financial Variables",

    fontsize=15,

    fontweight="bold"

)

finish_chart(

    fig,

    ax,

    "09A_15_Annual_Repetition.png"

)

# ============================================================
# 48. CHART 16 - RISK CLASSIFICATION
# ============================================================

severity_counts = (

    risks["Severity"]

    .value_counts()

    .reindex(

        ["HIGH", "MEDIUM", "INFO"],

        fill_value=0

    )

)

fig, ax = plt.subplots(
    figsize=(9, 6)
)

ax.bar(

    severity_counts.index,

    severity_counts.values

)

ax.set_title(

    "Economic Realism Audit | Diagnostic Alerts",

    fontsize=15,

    fontweight="bold"

)

ax.set_ylabel("Number of Alerts")

finish_chart(

    fig,

    ax,

    "09A_16_Risk_Classification.png"

)

# ============================================================
# 49. CHART 17 - HIGH PRIORITY BY CATEGORY
# ============================================================

category_counts = (

    high_risks["Category"]

    .value_counts()

    .sort_values()

)

fig, ax = plt.subplots(
    figsize=(12, 7)
)

ax.barh(

    category_counts.index,

    category_counts.values

)

ax.set_title(

    "High Priority Alerts by Business Category",

    fontsize=15,

    fontweight="bold"

)

finish_chart(

    fig,

    ax,

    "09A_17_High_Priority_Categories.png"

)

# ============================================================
# 50. CHART 18 - ECONOMIC RATIOS
# ============================================================

fig, ax = plt.subplots(
    figsize=(15, 6)
)

for column in [

    "COGS_to_Revenue",

    "OPEX_to_Revenue",

    "CAPEX_to_Revenue"

]:

    ax.plot(

        economic_ratios["mes"],

        economic_ratios[column],

        label=column

    )

ax.yaxis.set_major_formatter(

    mtick.PercentFormatter(1)

)

ax.set_title(

    "Cost and Investment Intensity",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

fig.autofmt_xdate()

finish_chart(

    fig,

    ax,

    "09A_18_Economic_Ratios.png"

)

# ============================================================
# 51. CHART 19 - PEARSON CORRELATION MATRIX
# ============================================================

def correlation_chart(
    matrix,
    title,
    filename
):

    fig, ax = plt.subplots(
        figsize=(15, 13)
    )

    image = ax.imshow(

        matrix.values,

        cmap="coolwarm",

        vmin=-1,

        vmax=1

    )

    ax.set_xticks(
        range(len(matrix.columns))
    )

    ax.set_yticks(
        range(len(matrix.index))
    )

    ax.set_xticklabels(

        matrix.columns,

        rotation=90,

        fontsize=8

    )

    ax.set_yticklabels(

        matrix.index,

        fontsize=8

    )

    for i in range(len(matrix.index)):

        for j in range(len(matrix.columns)):

            value = matrix.iloc[i, j]

            if np.isfinite(value):

                ax.text(

                    j,

                    i,

                    f"{value:.2f}",

                    ha="center",

                    va="center",

                    fontsize=7

                )

    fig.colorbar(

        image,

        ax=ax,

        fraction=0.046,

        pad=0.04

    )

    ax.set_title(

        title,

        fontsize=15,

        fontweight="bold"

    )

    fig.tight_layout()

    path = CHARTS_DIR / filename

    fig.savefig(

        path,

        dpi=200,

        bbox_inches="tight"

    )

    generated_charts.append(path)

    plt.show()


correlation_chart(

    pearson_correlation,

    "Pearson Correlation | Financial Variables",

    "09A_19_Pearson_Correlation.png"

)

# ============================================================
# 52. CHART 20 - SPEARMAN CORRELATION MATRIX
# ============================================================

correlation_chart(

    spearman_correlation,

    "Spearman Correlation | Financial Variables",

    "09A_20_Spearman_Correlation.png"

)

# ============================================================
# 53. CHART 21 - FIRST DIFFERENCE CORRELATION
# ============================================================

correlation_chart(

    change_correlation,

    "First Difference Correlation | Monthly Changes",

    "09A_21_First_Difference_Correlation.png"

)

# ============================================================
# 54. CHART 22 - CAPEX YEAR COMPARISON
# ============================================================

fig, ax = plt.subplots(
    figsize=(12, 6)
)

for year, group in capex.groupby("Year"):

    ax.plot(

        group["Month"],

        group["capex_brl"],

        marker="o",

        label=str(year)

    )

ax.set_xticks(range(1, 13))

ax.set_xticklabels([

    "Jan", "Feb", "Mar", "Apr",

    "May", "Jun", "Jul", "Aug",

    "Sep", "Oct", "Nov", "Dec"

])

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        thousands_formatter
    )

)

ax.set_title(

    "CAPEX Historical Year Comparison",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

finish_chart(

    fig,

    ax,

    "09A_22_CAPEX_Year_Comparison.png"

)

# ============================================================
# 55. CONSOLE - EXECUTIVE SUMMARY
# ============================================================

print("\n" + "=" * 85)

print("ECONOMIC REALISM AUDIT - EXECUTIVE SUMMARY")

print("=" * 85)

print(

    executive_summary.to_string(

        index=False

    )

)

# ============================================================
# 56. CONSOLE - CAPEX DISTRIBUTION
# ============================================================

print("\n" + "=" * 85)

print("CAPEX DISTINCT VALUES AND FREQUENCY")

print("=" * 85)

print(

    capex_distribution.to_string(

        index=False

    )

)

# ============================================================
# 57. CONSOLE - CAPEX QUARTERLY PATTERN
# ============================================================

print("\n" + "=" * 85)

print("CAPEX QUARTERLY PATTERN")

print("=" * 85)

print(

    capex_quarter_pattern.to_string(

        index=False

    )

)

# ============================================================
# 58. CONSOLE - CAPEX QUARTERLY TOTALS
# ============================================================

print("\n" + "=" * 85)

print("CAPEX QUARTERLY TOTALS")

print("=" * 85)

print(

    capex_quarterly.to_string(

        index=False

    )

)

# ============================================================
# 59. CONSOLE - HIGH PRIORITY ALERTS
# ============================================================

print("\n" + "=" * 85)

print("HIGH PRIORITY ECONOMIC REALISM ALERTS")

print("=" * 85)

if high_risks.empty:

    print("No high priority alerts.")

else:

    print(

        high_risks.to_string(

            index=False

        )

    )

# ============================================================
# 60. CONSOLE - SOURCE RECONCILIATION
# ============================================================

print("\n" + "=" * 85)

print("CAPEX SOURCE RECONCILIATION")

print("=" * 85)

print(

    capex_source_check.to_string(

        index=False

    )

)

# ============================================================
# 61. CONSOLE - GENERATED OUTPUTS
# ============================================================

print("\n" + "=" * 85)

print("GENERATED OUTPUTS")

print("=" * 85)

for path in [

    audit_path,

    capex_path,

    correlation_path,

    validation_path

]:

    print(f"\nFile: {path.name}")

    print(f"Path: {path}")

    print(f"Exists: {path.exists()}")

print(

    f"\nCharts generated: "

    f"{sum(path.exists() for path in generated_charts)}"

)

print(

    f"Processing time: "

    f"{time.perf_counter() - start_time:.2f} seconds"

)

# ============================================================
# 62. FINAL STATUS
# ============================================================

print("\n" + "=" * 85)

print("ECONOMIC REALISM AUDIT COMPLETED.")

print("ORIGINAL INPUT FILES MODIFIED: 0")

print(f"HIGH PRIORITY ALERTS: {len(high_risks)}")

print(f"MEDIUM PRIORITY ALERTS: {len(medium_risks)}")

print(f"INFORMATIONAL ALERTS: {len(info_risks)}")

print("\nCAPEX CONCLUSION:")

print(capex_conclusion)

if len(high_risks) > 0:

    print(

        "\nREVIEW RECOMMENDED BEFORE "

        "MODULE 10 - ANNUAL BUDGET 2027."

    )

else:

    print(

        "\nNO HIGH PRIORITY ALERTS UNDER "

        "CURRENT AUDIT THRESHOLDS."

    )

print("=" * 85)

# ============================================================
# END OF MODULE 09A
# FIA CONSULTING TECH
# ============================================================