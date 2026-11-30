# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 05:13:48 2026

@author: maxin
"""

# ============================================================
# FIA CONSULTING TECH
# FP&A FINANCIAL MODEL
# MODULE 09 - LATEST ESTIMATE 2026 (9+3)
# ============================================================

from pathlib import Path
import time
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick

start_time = time.perf_counter()

# ============================================================
# 1. ENVIRONMENT CONFIGURATION
# ============================================================

pd.set_option("display.max_columns", None)
pd.set_option("display.width", 250)
pd.options.display.float_format = "{:,.2f}".format

BASE_DIR = Path(__file__).resolve().parent.parent

OUTPUT_DIR = BASE_DIR / "OUTPUT"
FORECAST_DIR = OUTPUT_DIR / "FORECAST"
CONSOLIDATION_DIR = OUTPUT_DIR / "CONSOLIDATION"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"
CHARTS_DIR = OUTPUT_DIR / "CHARTS"
LE_DIR = OUTPUT_DIR / "LATEST_ESTIMATE"

for directory in [LE_DIR, VALIDATION_DIR, CHARTS_DIR]:
    directory.mkdir(parents=True, exist_ok=True)

TOLERANCE = 0.01

print("=" * 85)
print("FIA CONSULTING TECH")
print("FP&A FINANCIAL MODEL")
print("MODULE 09 - LATEST ESTIMATE 2026 (9+3)")
print("=" * 85)

# ============================================================
# 2. LOAD PREVIOUS MODULES
# ============================================================

master_path = (
    CONSOLIDATION_DIR
    / "07_Financial_Master_Dataset.xlsx"
)

forecast_path = (
    FORECAST_DIR
    / "08_Forecast_2026.xlsx"
)

previous_validation_path = (
    VALIDATION_DIR
    / "08_Forecast_Validation_Report.xlsx"
)

for path in [
    master_path,
    forecast_path,
    previous_validation_path
]:
    if not path.exists():
        raise FileNotFoundError(path)

historical = pd.read_excel(
    master_path,
    sheet_name="Monthly_Master"
)

forecast = pd.read_excel(
    forecast_path,
    sheet_name="Monthly_Forecast"
)

previous_validation = pd.read_excel(
    previous_validation_path,
    sheet_name="Detailed_Validation"
)

if previous_validation.empty:
    raise ValueError("Empty Module 08 validation report.")

if not previous_validation["Status"].eq("PASS").all():
    raise ValueError(
        "Module 08 contains unresolved exceptions."
    )

print("[OK] Module 08 validation passed.")

# ============================================================
# 3. STANDARDIZE CALENDAR
# ============================================================

for df in [historical, forecast]:

    df["mes"] = (
        pd.to_datetime(df["mes"])
        .dt.to_period("M")
        .dt.to_timestamp("M")
    )

    df.sort_values("mes", inplace=True)
    df.reset_index(drop=True, inplace=True)

    if df["mes"].duplicated().any():
        raise ValueError("Duplicate monthly periods.")

actual_2026 = historical.loc[
    historical["mes"].dt.year.eq(2026)
].copy()

actual_2025 = historical.loc[
    historical["mes"].dt.year.eq(2025)
].copy()

expected_actual = pd.date_range(
    "2026-01-31",
    periods=9,
    freq="ME"
)

expected_forecast = pd.date_range(
    "2026-10-31",
    periods=3,
    freq="ME"
)

expected_2025 = pd.date_range(
    "2025-01-31",
    periods=12,
    freq="ME"
)

if not pd.DatetimeIndex(
    actual_2026["mes"]
).equals(expected_actual):
    raise ValueError("Invalid 2026 Actual calendar.")

if not pd.DatetimeIndex(
    forecast["mes"]
).equals(expected_forecast):
    raise ValueError("Invalid 2026 Forecast calendar.")

if not pd.DatetimeIndex(
    actual_2025["mes"]
).equals(expected_2025):
    raise ValueError("Invalid 2025 Actual calendar.")

print("[OK] Actual 2026: 9 months")
print("[OK] Forecast 2026: 3 months")
print("[OK] Actual 2025: 12 months")

# ============================================================
# 4. AUXILIARY FUNCTIONS
# ============================================================

def safe_divide(numerator, denominator):

    if not np.isfinite(denominator):
        return np.nan

    if denominator == 0:
        return np.nan

    return numerator / denominator


def total(df, column):

    return df[column].sum(min_count=len(df))


def variance_pct(current, previous):

    return safe_divide(
        current - previous,
        abs(previous)
    )

# ============================================================
# 5. BUILD LATEST ESTIMATE 9+3
# ============================================================

actual_2026["source_scenario"] = "ACT"
forecast["source_scenario"] = "FCST"

latest_estimate = pd.concat(
    [actual_2026, forecast],
    ignore_index=True,
    sort=False
)

latest_estimate = (
    latest_estimate
    .sort_values("mes")
    .reset_index(drop=True)
)

latest_estimate["cenario"] = "LE"

latest_estimate["ano"] = 2026

latest_estimate["month_number"] = (
    latest_estimate["mes"].dt.month
)

latest_estimate["quarter"] = (
    latest_estimate["mes"]
    .dt.to_period("Q")
    .astype(str)
)

latest_estimate["days_in_period"] = (
    latest_estimate["mes"].dt.days_in_month
)

latest_estimate["months_included"] = 1

latest_estimate["period_status"] = np.where(
    latest_estimate["source_scenario"].eq("ACT"),
    "ACTUAL",
    "FORECAST"
)

latest_estimate["data_status"] = np.where(
    latest_estimate["source_scenario"].eq("ACT"),
    "ACTUAL AVAILABLE",
    "FORECAST GENERATED"
)

expected_le = pd.date_range(
    "2026-01-31",
    periods=12,
    freq="ME"
)

if not pd.DatetimeIndex(
    latest_estimate["mes"]
).equals(expected_le):
    raise ValueError("Invalid Latest Estimate calendar.")

# ============================================================
# 6. RECOVER HISTORICAL OPERATIONAL DETAILS
# ============================================================

INPUT_DIR = BASE_DIR / "INPUT"

opex_source = pd.read_excel(
    INPUT_DIR / "09_Despesas_Operacionais.xlsx",
    sheet_name="Dados"
)

debt_source = pd.read_excel(
    INPUT_DIR / "16_Endividamento.xlsx",
    sheet_name="Dados"
)

fixed_assets_source = pd.read_excel(
    INPUT_DIR / "11_Ativo_Imobilizado.xlsx",
    sheet_name="Dados"
)

receivables_source = pd.read_excel(
    INPUT_DIR / "12_Contas_a_Receber.xlsx",
    sheet_name="Dados"
)

payables_source = pd.read_excel(
    INPUT_DIR / "13_Contas_a_Pagar.xlsx",
    sheet_name="Dados"
)

source_mappings = [

    (
        opex_source,
        {
            "pessoal_brl": "pessoal_brl",
            "administrativo_brl": "administrativo_brl",
            "marketing_brl": "marketing_brl"
        }
    ),

    (
        debt_source,
        {
            "saldo_inicial_brl": "debt_opening_brl",
            "captacao_brl": "captacao_brl",
            "amortizacao_brl": "amortizacao_brl"
        }
    ),

    (
        fixed_assets_source,
        {
            "imobilizado_inicial_brl":
                "fixed_assets_opening_brl"
        }
    ),

    (
        receivables_source,
        {
            "recebimentos_brl": "recebimentos_brl"
        }
    ),

    (
        payables_source,
        {
            "pagamentos_brl":
                "pagamentos_fornecedores_brl"
        }
    )

]

for source, mapping in source_mappings:

    source["mes"] = (
        pd.to_datetime(source["mes"])
        .dt.to_period("M")
        .dt.to_timestamp("M")
    )

    if source["mes"].duplicated().any():
        raise ValueError("Duplicate source periods.")

    source = source.set_index("mes")

    for original, target in mapping.items():

        mapped = latest_estimate["mes"].map(
            source[original]
        )

        if target not in latest_estimate.columns:
            latest_estimate[target] = np.nan

        actual_mask = (
            latest_estimate["source_scenario"].eq("ACT")
        )

        latest_estimate.loc[
            actual_mask, target
        ] = mapped.loc[actual_mask]

        if latest_estimate[target].isna().any():
            raise ValueError(
                f"Missing operational detail: {target}"
            )

latest_estimate["ebt_brl"] = (
    latest_estimate["ebit_brl"]
    - latest_estimate["juros_brl"]
)

# Historical model assumes no dividends or equity contributions.

for column in [
    "dividends_brl",
    "equity_contribution_brl"
]:

    if column not in latest_estimate.columns:
        latest_estimate[column] = 0.0

    latest_estimate[column] = (
        latest_estimate[column].fillna(0)
    )

# ============================================================
# 7. LTM EBITDA
# ============================================================

extended_history = pd.concat(

    [
        historical.loc[
            historical["mes"] < "2026-01-01"
        ],
        latest_estimate
    ],

    ignore_index=True,
    sort=False

).sort_values("mes")

extended_history["ltm_ebitda_brl"] = (
    extended_history["ebitda_brl"]
    .rolling(12, min_periods=12)
    .sum()
)

ltm_mapping = extended_history.set_index(
    "mes"
)["ltm_ebitda_brl"]

latest_estimate["ltm_ebitda_brl"] = (
    latest_estimate["mes"].map(ltm_mapping)
)

latest_estimate["net_debt_to_ltm_ebitda"] = (
    latest_estimate["net_debt_brl"]
    .div(
        latest_estimate["ltm_ebitda_brl"]
        .replace(0, np.nan)
    )
)

# ============================================================
# 8. FINANCIAL STATEMENT DEFINITIONS
# ============================================================

dre_columns = [

    "receita_bruta_brl",
    "deducoes_brl",
    "receita_liquida_brl",
    "cmv_brl",
    "lucro_bruto_brl",
    "opex_brl",
    "ebitda_brl",
    "depreciacao_brl",
    "ebit_brl",
    "juros_brl",
    "ir_cs_brl",
    "lucro_liquido_brl"

]

bp_columns = [

    "caixa_brl",
    "recebiveis_brl",
    "estoque_brl",
    "imobilizado_liquido_brl",
    "ativo_brl",
    "fornecedores_brl",
    "divida_brl",
    "patrimonio_liquido_brl",
    "passivo_pl_brl"

]

dfc_flow_columns = [

    "dfc_net_income_brl",
    "dfc_depreciation_brl",
    "variacao_cr_brl",
    "variacao_estoque_brl",
    "variacao_cp_brl",
    "fco_brl",
    "fci_brl",
    "financing_cash_flow_brl",
    "free_cash_flow_brl",
    "net_cash_movement_brl"

]

operational_flow_columns = [

    "vendas",
    "novos",
    "perdidos",
    "customer_exposure",
    "frequency_weighted",
    "midia_brl",
    "receita_atribuida_brl",
    "custo_aquisicao_brl",
    "investimento_campanha_brl",
    "ganho_liquido_brl",
    "capex_brl",
    "compras_brl"

]

additional_flow_columns = [

    "pessoal_brl",
    "administrativo_brl",
    "marketing_brl",
    "ebt_brl",
    "recebimentos_brl",
    "pagamentos_fornecedores_brl",
    "captacao_brl",
    "amortizacao_brl",
    "dividends_brl",
    "equity_contribution_brl"

]

opening_columns = [

    "caixa_inicial_brl",
    "equity_opening_brl",
    "assets_opening_brl",
    "inventory_opening_brl",
    "receivables_opening_brl",
    "payables_opening_brl",
    "fixed_assets_opening_brl",
    "debt_opening_brl",
    "clientes_iniciais"

]

closing_columns = [

    "caixa_final_brl",
    "equity_closing_brl",
    "clientes_finais",
    "ltm_ebitda_brl"

]

# ============================================================
# 9. AGGREGATION ENGINE
# ============================================================

def aggregate_period(df, period, scenario):

    df = df.sort_values("mes")

    first = df.iloc[0]
    last = df.iloc[-1]

    result = {

        "Period": period,
        "mes": last["mes"],
        "ano": last["mes"].year,
        "cenario": scenario,
        "months_included": len(df),
        "days_in_period": int(
            df["mes"].dt.days_in_month.sum()
        )

    }

    if "source_scenario" in df.columns:

        result["actual_months"] = int(
            df["source_scenario"].eq("ACT").sum()
        )

        result["forecast_months"] = int(
            df["source_scenario"].eq("FCST").sum()
        )

    else:

        result["actual_months"] = len(df)
        result["forecast_months"] = 0

    # Financial flows: sum.

    for column in (
        dre_columns
        + dfc_flow_columns
        + operational_flow_columns
        + additional_flow_columns
    ):

        if column in df.columns:
            result[column] = total(df, column)

    # Balance Sheet: closing balance.

    for column in bp_columns:
        result[column] = last[column]

    # Opening balances: first month.

    for column in opening_columns:

        if column in df.columns:
            result[column] = first[column]

    # Closing balances: last month.

    for column in closing_columns:

        if column in df.columns:
            result[column] = last[column]

    revenue = result["receita_liquida_brl"]
    ebitda = result["ebitda_brl"]
    ebit = result["ebit_brl"]
    net_income = result["lucro_liquido_brl"]

    average_equity = (
        result["equity_opening_brl"]
        + result["patrimonio_liquido_brl"]
    ) / 2

    average_assets = (
        result["assets_opening_brl"]
        + result["ativo_brl"]
    ) / 2

    average_receivables = (
        result["receivables_opening_brl"]
        + result["recebiveis_brl"]
    ) / 2

    average_inventory = (
        result["inventory_opening_brl"]
        + result["estoque_brl"]
    ) / 2

    average_payables = (
        result["payables_opening_brl"]
        + result["fornecedores_brl"]
    ) / 2

    average_customers = (
        result["clientes_iniciais"]
        + result["clientes_finais"]
    ) / 2

    result["average_equity_brl"] = average_equity

    result["average_assets_brl"] = average_assets

    result["total_liabilities_brl"] = (
        result["fornecedores_brl"]
        + result["divida_brl"]
    )

    result["net_debt_brl"] = (
        result["divida_brl"]
        - result["caixa_brl"]
    )

    result["working_capital_brl"] = (
        result["recebiveis_brl"]
        + result["estoque_brl"]
        - result["fornecedores_brl"]
    )

    # Profitability.

    result["gross_margin"] = safe_divide(
        result["lucro_bruto_brl"],
        revenue
    )

    result["ebitda_margin"] = safe_divide(
        ebitda,
        revenue
    )

    result["ebit_margin"] = safe_divide(
        ebit,
        revenue
    )

    result["margem_liquida"] = safe_divide(
        net_income,
        revenue
    )

    result["roe"] = safe_divide(
        net_income,
        average_equity
    )

    result["roa"] = safe_divide(
        net_income,
        average_assets
    )

    result["asset_turnover"] = safe_divide(
        revenue,
        average_assets
    )

    # Marketing and customer KPIs.

    result["roi"] = safe_divide(
        result["ganho_liquido_brl"],
        result["investimento_campanha_brl"]
    )

    result["roas"] = safe_divide(
        result["receita_atribuida_brl"],
        result["midia_brl"]
    )

    result["cac_brl"] = safe_divide(
        result["custo_aquisicao_brl"],
        result["novos"]
    )

    result["churn"] = safe_divide(
        result["perdidos"],
        result["customer_exposure"]
    )

    result["customer_retention_rate"] = (
        1 - result["churn"]
    )

    result["customer_base_growth"] = safe_divide(

        result["clientes_finais"]
        - result["clientes_iniciais"],

        result["clientes_iniciais"]

    )

    result["ticket_medio_brl"] = safe_divide(
        revenue,
        result["vendas"]
    )

    result["frequencia_mensal"] = safe_divide(
        result["frequency_weighted"],
        result["customer_exposure"]
    )

    result["customer_lifetime_months"] = (
        safe_divide(1, result["churn"])
    )

    result["ltv_receita_brl"] = (

        result["ticket_medio_brl"]

        * result["frequencia_mensal"]

        * result["customer_lifetime_months"]

    )

    result["ltv_to_cac"] = safe_divide(
        result["ltv_receita_brl"],
        result["cac_brl"]
    )

    result["revenue_per_customer_brl"] = (
        safe_divide(revenue, average_customers)
    )

    result["kpi_ebitda_brl"] = ebitda

    # Capital structure.

    result["debt_to_equity"] = safe_divide(
        result["divida_brl"],
        result["patrimonio_liquido_brl"]
    )

    result["debt_to_assets"] = safe_divide(
        result["divida_brl"],
        result["ativo_brl"]
    )

    result["equity_ratio"] = safe_divide(
        result["patrimonio_liquido_brl"],
        result["ativo_brl"]
    )

    result["cash_to_debt"] = safe_divide(
        result["caixa_brl"],
        result["divida_brl"]
    )

    result["interest_coverage"] = safe_divide(
        ebit,
        abs(result["juros_brl"])
    )

    result["net_debt_to_ltm_ebitda"] = safe_divide(
        result["net_debt_brl"],
        result.get("ltm_ebitda_brl", np.nan)
    )

    # Cash flow.

    result["cash_conversion_ratio"] = safe_divide(
        result["fco_brl"],
        ebitda
    )

    result["free_cash_flow_margin"] = safe_divide(
        result["free_cash_flow_brl"],
        revenue
    )

    result["capex_to_revenue"] = safe_divide(
        abs(result["capex_brl"]),
        revenue
    )

    # Working capital days.

    days = result["days_in_period"]

    result["dso"] = safe_divide(
        average_receivables,
        revenue
    ) * days

    result["dio"] = safe_divide(
        average_inventory,
        abs(result["cmv_brl"])
    ) * days

    result["dpo"] = safe_divide(
        average_payables,
        abs(result["compras_brl"])
    ) * days

    result["cash_conversion_cycle"] = (

        result["dso"]

        + result["dio"]

        - result["dpo"]

    )

    return result

# ============================================================
# 10. QUARTERLY LATEST ESTIMATE
# ============================================================

quarterly_records = []

for quarter, group in latest_estimate.groupby("quarter"):

    record = aggregate_period(
        group,
        quarter,
        "LE"
    )

    record["quarter"] = quarter

    quarterly_records.append(record)

quarterly_le = pd.DataFrame(
    quarterly_records
)

# ============================================================
# 11. ANNUAL LATEST ESTIMATE
# ============================================================

annual_le = pd.DataFrame([

    aggregate_period(
        latest_estimate,
        "FY2026",
        "LE"
    )

])

annual_actual_2025 = pd.DataFrame([

    aggregate_period(
        actual_2025,
        "FY2025",
        "ACT"
    )

])

# ============================================================
# 12. ACTUAL AND FORECAST CONTRIBUTION
# ============================================================

contribution_metrics = [

    "receita_liquida_brl",
    "lucro_bruto_brl",
    "opex_brl",
    "ebitda_brl",
    "lucro_liquido_brl",
    "fco_brl",
    "fci_brl",
    "financing_cash_flow_brl",
    "free_cash_flow_brl",
    "capex_brl",
    "vendas",
    "novos"

]

contribution_records = []

for metric in contribution_metrics:

    actual_value = total(
        actual_2026,
        metric
    )

    forecast_value = total(
        forecast,
        metric
    )

    le_value = actual_value + forecast_value

    contribution_records.append({

        "Metric": metric,

        "Actual_9M": actual_value,

        "Forecast_3M": forecast_value,

        "Latest_Estimate_12M": le_value,

        "Actual_Contribution": safe_divide(
            actual_value,
            le_value
        ),

        "Forecast_Contribution": safe_divide(
            forecast_value,
            le_value
        )

    })

contribution = pd.DataFrame(
    contribution_records
)

# ============================================================
# 13. ANNUAL YEAR-OVER-YEAR COMPARISON
# ============================================================

comparison_metrics = [

    "receita_bruta_brl",
    "receita_liquida_brl",
    "cmv_brl",
    "lucro_bruto_brl",
    "opex_brl",
    "ebitda_brl",
    "ebit_brl",
    "lucro_liquido_brl",
    "caixa_brl",
    "ativo_brl",
    "patrimonio_liquido_brl",
    "divida_brl",
    "net_debt_brl",
    "working_capital_brl",
    "fco_brl",
    "free_cash_flow_brl",
    "capex_brl",
    "vendas",
    "novos",
    "clientes_finais",
    "ticket_medio_brl",
    "cac_brl",
    "ltv_receita_brl",
    "roi",
    "roas",
    "roe",
    "roa",
    "churn",
    "gross_margin",
    "ebitda_margin",
    "margem_liquida",
    "dso",
    "dio",
    "dpo",
    "cash_conversion_cycle"

]

rate_metrics = {

    "roi",
    "roe",
    "roa",
    "churn",
    "gross_margin",
    "ebitda_margin",
    "margem_liquida"

}

comparison_records = []

for metric in comparison_metrics:

    previous = annual_actual_2025.iloc[0][metric]

    current = annual_le.iloc[0][metric]

    comparison_records.append({

        "Metric": metric,

        "Actual_2025": previous,

        "Latest_Estimate_2026": current,

        "Variance": current - previous,

        "Variance_Pct": variance_pct(
            current,
            previous
        ),

        "Variance_PP": (

            (current - previous) * 100

            if metric in rate_metrics

            else np.nan

        )

    })

annual_comparison = pd.DataFrame(
    comparison_records
)

# ============================================================
# 14. MONTHLY YEAR-OVER-YEAR COMPARISON
# ============================================================

monthly_comparison_records = []

for _, row in latest_estimate.iterrows():

    month_number = row["mes"].month

    previous = actual_2025.loc[
        actual_2025["mes"].dt.month.eq(month_number)
    ].iloc[0]

    for metric in comparison_metrics:

        current_value = row[metric]

        previous_value = previous[metric]

        monthly_comparison_records.append({

            "mes": row["mes"],

            "source_scenario": row["source_scenario"],

            "Metric": metric,

            "Actual_2025": previous_value,

            "Latest_Estimate_2026": current_value,

            "Variance": (
                current_value - previous_value
            ),

            "Variance_Pct": variance_pct(
                current_value,
                previous_value
            ),

            "Variance_PP": (

                (current_value - previous_value) * 100

                if metric in rate_metrics

                else np.nan

            )

        })

monthly_comparison = pd.DataFrame(
    monthly_comparison_records
)

# ============================================================
# 15. FINANCIAL STATEMENTS
# ============================================================

identification_columns = [

    "mes",
    "cenario",
    "source_scenario"

]

le_dre = latest_estimate[
    identification_columns + dre_columns
].copy()

le_bp = latest_estimate[
    identification_columns + bp_columns
].copy()

le_dfc = latest_estimate[

    identification_columns

    + ["caixa_inicial_brl"]

    + dfc_flow_columns

    + ["caixa_final_brl"]

].copy()

kpi_columns = [

    "roi",
    "roas",
    "cac_brl",
    "ebitda_brl",
    "margem_liquida",
    "churn",
    "ticket_medio_brl",
    "ltv_receita_brl",
    "roe",
    "ebitda_margin",
    "ltv_to_cac",
    "customer_retention_rate",
    "customer_base_growth",
    "customer_lifetime_months",
    "revenue_per_customer_brl",
    "gross_margin",
    "ebit_margin",
    "roa",
    "asset_turnover",
    "debt_to_equity",
    "debt_to_assets",
    "equity_ratio",
    "cash_to_debt",
    "interest_coverage",
    "cash_conversion_ratio",
    "free_cash_flow_margin",
    "capex_to_revenue",
    "dso",
    "dio",
    "dpo",
    "cash_conversion_cycle",
    "net_debt_to_ltm_ebitda"

]

le_kpis = latest_estimate[
    identification_columns + kpi_columns
].copy()

annual_dre = annual_le[
    ["Period", "cenario"] + dre_columns
].copy()

annual_bp = annual_le[
    ["Period", "cenario"] + bp_columns
].copy()

annual_dfc = annual_le[

    ["Period", "cenario"]

    + ["caixa_inicial_brl"]

    + dfc_flow_columns

    + ["caixa_final_brl"]

].copy()

annual_kpis = annual_le[
    ["Period", "cenario"] + kpi_columns
].copy()

# ============================================================
# 16. BUDGET OPENING BALANCES
# ============================================================

december = latest_estimate.iloc[-1]

budget_opening = pd.DataFrame([{

    "mes": pd.Timestamp("2026-12-31"),

    "next_period": pd.Timestamp("2027-01-31"),

    "source_scenario": "FCST",

    "cash_opening_brl": december["caixa_brl"],

    "receivables_opening_brl":
        december["recebiveis_brl"],

    "inventory_opening_brl":
        december["estoque_brl"],

    "fixed_assets_opening_brl":
        december["imobilizado_liquido_brl"],

    "assets_opening_brl":
        december["ativo_brl"],

    "payables_opening_brl":
        december["fornecedores_brl"],

    "debt_opening_brl":
        december["divida_brl"],

    "equity_opening_brl":
        december["patrimonio_liquido_brl"],

    "liabilities_equity_opening_brl":
        december["passivo_pl_brl"],

    "customers_opening":
        december["clientes_finais"]

}])

# ============================================================
# 17. VALIDATION ENGINE
# ============================================================

validation_records = []


def validate(
    control,
    period,
    calculated,
    expected,
    tolerance=TOLERANCE
):

    calculated = float(calculated)

    expected = float(expected)

    difference = calculated - expected

    if not (
        np.isfinite(calculated)
        and np.isfinite(expected)
    ):

        status = "REVIEW"

    elif abs(difference) <= tolerance + 1e-9:

        status = "PASS"

    else:

        status = "FAIL"

    validation_records.append({

        "Control": control,

        "Period": str(period),

        "Calculated": calculated,

        "Expected": expected,

        "Difference": difference,

        "Tolerance": tolerance,

        "Status": status

    })

# ============================================================
# 18. CALENDAR VALIDATION
# ============================================================

validate(
    "Actual Months",
    "FY2026",
    latest_estimate["source_scenario"].eq("ACT").sum(),
    9,
    0
)

validate(
    "Forecast Months",
    "FY2026",
    latest_estimate["source_scenario"].eq("FCST").sum(),
    3,
    0
)

validate(
    "Total Months",
    "FY2026",
    len(latest_estimate),
    12,
    0
)

validate(
    "Unique Months",
    "FY2026",
    latest_estimate["mes"].nunique(),
    12,
    0
)

validate(
    "Quarter Count",
    "FY2026",
    len(quarterly_le),
    4,
    0
)

validate(
    "Calendar Days",
    "FY2026",
    annual_le.iloc[0]["days_in_period"],
    365,
    0
)

# ============================================================
# 19. INDEPENDENT ACCOUNTING VALIDATION
# ============================================================

def validate_financial_statements(row, period):

    controls = [

        (
            "Net Revenue",

            row["receita_liquida_brl"],

            row["receita_bruta_brl"]
            - row["deducoes_brl"]
        ),

        (
            "Gross Profit",

            row["lucro_bruto_brl"],

            row["receita_liquida_brl"]
            - row["cmv_brl"]
        ),

        (
            "EBITDA",

            row["ebitda_brl"],

            row["lucro_bruto_brl"]
            - row["opex_brl"]
        ),

        (
            "EBIT",

            row["ebit_brl"],

            row["ebitda_brl"]
            - row["depreciacao_brl"]
        ),

        (
            "Net Income",

            row["lucro_liquido_brl"],

            row["ebit_brl"]
            - row["juros_brl"]
            - row["ir_cs_brl"]
        ),

        (
            "Balance Sheet Equation",

            row["ativo_brl"],

            row["passivo_pl_brl"]
        ),

        (
            "Assets Composition",

            row["ativo_brl"],

            row["caixa_brl"]
            + row["recebiveis_brl"]
            + row["estoque_brl"]
            + row["imobilizado_liquido_brl"]
        ),

        (
            "Liabilities and Equity",

            row["passivo_pl_brl"],

            row["fornecedores_brl"]
            + row["divida_brl"]
            + row["patrimonio_liquido_brl"]
        ),

        (
            "Operating Cash Flow",

            row["fco_brl"],

            row["lucro_liquido_brl"]
            + row["depreciacao_brl"]
            + row["variacao_cr_brl"]
            + row["variacao_estoque_brl"]
            + row["variacao_cp_brl"]
        ),

        (
            "Cash Flow Equation",

            row["caixa_final_brl"],

            row["caixa_inicial_brl"]
            + row["fco_brl"]
            + row["fci_brl"]
            + row["financing_cash_flow_brl"]
        ),

        (
            "Cash Flow vs Balance Sheet",

            row["caixa_final_brl"],

            row["caixa_brl"]
        ),

        (
            "Net Income DRE vs DFC",

            row["lucro_liquido_brl"],

            row["dfc_net_income_brl"]
        ),

        (
            "Depreciation DRE vs DFC",

            row["depreciacao_brl"],

            row["dfc_depreciation_brl"]
        ),

        (
            "Free Cash Flow",

            row["free_cash_flow_brl"],

            row["fco_brl"]
            - abs(row["capex_brl"])
        ),

        (
            "Working Capital",

            row["working_capital_brl"],

            row["recebiveis_brl"]
            + row["estoque_brl"]
            - row["fornecedores_brl"]
        ),

        (
            "Net Debt",

            row["net_debt_brl"],

            row["divida_brl"]
            - row["caixa_brl"]
        ),

        (
            "Equity Rollforward",

            row["patrimonio_liquido_brl"],

            row["equity_opening_brl"]
            + row["lucro_liquido_brl"]
            - row["dividends_brl"]
            + row["equity_contribution_brl"]
        ),

        (
            "Customer Rollforward",

            row["clientes_finais"],

            row["clientes_iniciais"]
            + row["novos"]
            - row["perdidos"]
        ),

        (
            "OPEX Composition",

            row["opex_brl"],

            row["pessoal_brl"]
            + row["administrativo_brl"]
            + row["marketing_brl"]
        ),

        (
            "Fixed Assets Rollforward",

            row["imobilizado_liquido_brl"],

            row["fixed_assets_opening_brl"]
            + row["capex_brl"]
            - row["depreciacao_brl"]
        ),

        (
            "Debt Rollforward",

            row["divida_brl"],

            row["debt_opening_brl"]
            + row["captacao_brl"]
            - row["amortizacao_brl"]
        ),

        (
            "Receivables Rollforward",

            row["recebiveis_brl"],

            row["receivables_opening_brl"]
            + row["receita_liquida_brl"]
            - row["recebimentos_brl"]
        ),

        (
            "Inventory Rollforward",

            row["estoque_brl"],

            row["inventory_opening_brl"]
            + row["compras_brl"]
            - row["cmv_brl"]
        ),

        (
            "Payables Rollforward",

            row["fornecedores_brl"],

            row["payables_opening_brl"]
            + row["compras_brl"]
            - row["pagamentos_fornecedores_brl"]
        )

    ]

    for control, calculated, expected in controls:

        validate(
            control,
            period,
            calculated,
            expected
        )

for _, row in latest_estimate.iterrows():

    validate_financial_statements(
        row,
        row["mes"].strftime("%Y-%m")
    )

for _, row in quarterly_le.iterrows():

    validate_financial_statements(
        row,
        row["Period"]
    )

validate_financial_statements(
    annual_le.iloc[0],
    "FY2026"
)

# ============================================================
# 20. MONTHLY CONTINUITY VALIDATION
# ============================================================

continuity_mapping = {

    "caixa_inicial_brl": "caixa_brl",

    "equity_opening_brl": "patrimonio_liquido_brl",

    "assets_opening_brl": "ativo_brl",

    "receivables_opening_brl": "recebiveis_brl",

    "inventory_opening_brl": "estoque_brl",

    "payables_opening_brl": "fornecedores_brl",

    "fixed_assets_opening_brl":
        "imobilizado_liquido_brl",

    "debt_opening_brl": "divida_brl",

    "clientes_iniciais": "clientes_finais"

}

december_2025 = actual_2025.iloc[-1]

for index, row in latest_estimate.iterrows():

    previous = (

        december_2025

        if index == 0

        else latest_estimate.iloc[index - 1]

    )

    for opening_column, closing_column in (
        continuity_mapping.items()
    ):

        validate(

            f"Continuity - {opening_column}",

            row["mes"].strftime("%Y-%m"),

            row[opening_column],

            previous[closing_column]

        )

# ============================================================
# 21. AGGREGATION VALIDATION
# ============================================================

annual = annual_le.iloc[0]

for column in (
    dre_columns
    + dfc_flow_columns
    + operational_flow_columns
    + additional_flow_columns
):

    validate(

        f"Monthly to Annual - {column}",

        "FY2026",

        total(latest_estimate, column),

        annual[column]

    )

    validate(

        f"Quarterly to Annual - {column}",

        "FY2026",

        total(quarterly_le, column),

        annual[column]

    )

for column in bp_columns:

    validate(

        f"December Closing - {column}",

        "FY2026",

        december[column],

        annual[column]

    )

for _, row in contribution.iterrows():

    validate(

        f"9+3 Contribution - {row['Metric']}",

        "FY2026",

        row["Actual_9M"] + row["Forecast_3M"],

        annual[row["Metric"]]

    )

# ============================================================
# 22. SOURCE INTEGRITY VALIDATION
# ============================================================

source_checks = (

    dre_columns

    + bp_columns

    + dfc_flow_columns

    + operational_flow_columns

)

for source_df, source_name in [

    (actual_2026, "ACT"),

    (forecast, "FCST")

]:

    le_subset = latest_estimate.loc[

        latest_estimate["source_scenario"].eq(
            source_name
        )

    ].set_index("mes")

    original = source_df.set_index("mes")

    for date in original.index:

        for column in source_checks:

            validate(

                f"Source Integrity - {source_name} - {column}",

                date.strftime("%Y-%m"),

                le_subset.loc[date, column],

                original.loc[date, column]

            )

# ============================================================
# 23. BUDGET OPENING VALIDATION
# ============================================================

budget_row = budget_opening.iloc[0]

budget_mapping = {

    "cash_opening_brl": "caixa_brl",

    "receivables_opening_brl": "recebiveis_brl",

    "inventory_opening_brl": "estoque_brl",

    "fixed_assets_opening_brl":
        "imobilizado_liquido_brl",

    "assets_opening_brl": "ativo_brl",

    "payables_opening_brl": "fornecedores_brl",

    "debt_opening_brl": "divida_brl",

    "equity_opening_brl": "patrimonio_liquido_brl",

    "liabilities_equity_opening_brl":
        "passivo_pl_brl",

    "customers_opening": "clientes_finais"

}

for opening_column, closing_column in (
    budget_mapping.items()
):

    validate(

        f"Budget Opening - {opening_column}",

        "2027-01",

        budget_row[opening_column],

        december[closing_column]

    )

validate(

    "Budget Opening Balance Sheet",

    "2027-01",

    budget_row["assets_opening_brl"],

    budget_row["liabilities_equity_opening_brl"]

)

# ============================================================
# 24. VALIDATION RESULTS
# ============================================================

validation = pd.DataFrame(
    validation_records
)

exceptions = validation.loc[
    validation["Status"].ne("PASS")
].copy()

control_summary = (

    validation

    .groupby(["Control", "Status"])

    .size()

    .unstack(fill_value=0)

    .reset_index()

)

total_tests = len(validation)

passed_tests = int(
    validation["Status"].eq("PASS").sum()
)

failed_tests = int(
    validation["Status"].eq("FAIL").sum()
)

review_tests = int(
    validation["Status"].eq("REVIEW").sum()
)

pass_rate = passed_tests / total_tests

# ============================================================
# 25. EXECUTIVE SUMMARY
# ============================================================

annual_previous = annual_actual_2025.iloc[0]

executive_summary = pd.DataFrame([

    ["Actual Months", 9],

    ["Forecast Months", 3],

    ["Latest Estimate Months", 12],

    ["Net Revenue (BRL)",
     annual["receita_liquida_brl"]],

    ["Revenue Growth YoY (%)",
     variance_pct(
         annual["receita_liquida_brl"],
         annual_previous["receita_liquida_brl"]
     ) * 100],

    ["Gross Profit (BRL)",
     annual["lucro_bruto_brl"]],

    ["Gross Margin (%)",
     annual["gross_margin"] * 100],

    ["EBITDA (BRL)",
     annual["ebitda_brl"]],

    ["EBITDA Growth YoY (%)",
     variance_pct(
         annual["ebitda_brl"],
         annual_previous["ebitda_brl"]
     ) * 100],

    ["EBITDA Margin (%)",
     annual["ebitda_margin"] * 100],

    ["Net Income (BRL)",
     annual["lucro_liquido_brl"]],

    ["Net Margin (%)",
     annual["margem_liquida"] * 100],

    ["Operating Cash Flow (BRL)",
     annual["fco_brl"]],

    ["Free Cash Flow (BRL)",
     annual["free_cash_flow_brl"]],

    ["CAPEX (BRL)",
     annual["capex_brl"]],

    ["Closing Cash (BRL)",
     annual["caixa_brl"]],

    ["Total Assets (BRL)",
     annual["ativo_brl"]],

    ["Closing Equity (BRL)",
     annual["patrimonio_liquido_brl"]],

    ["Financial Debt (BRL)",
     annual["divida_brl"]],

    ["Net Debt (BRL)",
     annual["net_debt_brl"]],

    ["Working Capital (BRL)",
     annual["working_capital_brl"]],

    ["ROE (%)",
     annual["roe"] * 100],

    ["ROA (%)",
     annual["roa"] * 100],

    ["Closing Customer Base",
     annual["clientes_finais"]],

    ["Average Ticket (BRL)",
     annual["ticket_medio_brl"]],

    ["Cash Conversion Cycle (Days)",
     annual["cash_conversion_cycle"]],

    ["Validation Tests", total_tests],

    ["Passed Tests", passed_tests],

    ["Failed Tests", failed_tests],

    ["Review Tests", review_tests],

    ["Pass Rate (%)", pass_rate * 100]

], columns=["Metric", "Value"])

# ============================================================
# 26. MANAGEMENT SCORECARD
# ============================================================

scorecard_metrics = [

    "receita_liquida_brl",
    "lucro_bruto_brl",
    "ebitda_brl",
    "ebitda_margin",
    "lucro_liquido_brl",
    "margem_liquida",
    "fco_brl",
    "free_cash_flow_brl",
    "caixa_brl",
    "divida_brl",
    "net_debt_brl",
    "working_capital_brl",
    "clientes_finais",
    "roi",
    "roas",
    "cac_brl",
    "churn",
    "roe",
    "roa",
    "cash_conversion_cycle"

]

management_scorecard = annual_comparison.loc[

    annual_comparison["Metric"].isin(
        scorecard_metrics
    )

].copy()

lower_is_better = {

    "divida_brl",
    "net_debt_brl",
    "cac_brl",
    "churn",
    "cash_conversion_cycle"

}

neutral_metrics = {

    "working_capital_brl"

}

def classify_variance(row):

    metric = row["Metric"]

    delta = row["Variance"]

    if not np.isfinite(delta):
        return "NOT AVAILABLE"

    if abs(delta) < 1e-9:
        return "STABLE"

    if metric in neutral_metrics:
        return "REVIEW"

    if metric in lower_is_better:

        return (
            "FAVORABLE"
            if delta < 0
            else "UNFAVORABLE"
        )

    return (
        "FAVORABLE"
        if delta > 0
        else "UNFAVORABLE"
    )

management_scorecard["Direction"] = (

    management_scorecard["Metric"].apply(

        lambda metric:

        "LOWER IS BETTER"

        if metric in lower_is_better

        else (

            "CONTEXT DEPENDENT"

            if metric in neutral_metrics

            else "HIGHER IS BETTER"

        )

    )

)

management_scorecard["Status"] = (

    management_scorecard.apply(

        classify_variance,

        axis=1

    )

)

# ============================================================
# 27. METHODOLOGY
# ============================================================

methodology = pd.DataFrame([

    ["Latest Estimate",
     "Nine Actual months plus three Forecast months"],

    ["Actual Source",
     "Module 07 - Financial Master Dataset"],

    ["Forecast Source",
     "Module 08 - Forecast 2026"],

    ["Cutoff",
     "September 30, 2026"],

    ["Forecast Period",
     "October to December 2026"],

    ["Income Statement",
     "Sum monthly financial flows"],

    ["Balance Sheet",
     "Use period-end closing balances"],

    ["Cash Flow Statement",
     "Sum flows; retain opening and closing cash"],

    ["KPIs",
     "Recalculate from aggregated financial drivers"],

    ["ROE and ROA",
     "Period net income divided by average balances"],

    ["Churn",
     "Lost customers divided by customer exposure"],

    ["Retention",
     "One minus exposure-weighted monthly churn"],

    ["LTV",
     "Revenue-based customer lifetime value"],

    ["Working Capital Days",
     "Opening and closing average balances"],

    ["Percentage Point Variance",
     "Difference between rates multiplied by 100"],

    ["Budget Opening",
     "December 2026 projected closing balances"],

    ["Data Preservation",
     "Original Actual and Forecast values retained"],

    ["Management Scorecard",
     "Indicative favorable/unfavorable classification"],

    ["Limitations",
     "Synthetic data and deterministic point forecast"],

    ["Undefined Ratios",
     "Zero denominators produce missing values"]

], columns=["Methodology", "Description"])

# ============================================================
# 28. EXCEL EXPORT ENGINE
# ============================================================

percentage_columns = {

    "roi",
    "roe",
    "roa",
    "churn",
    "gross_margin",
    "ebit_margin",
    "ebitda_margin",
    "margem_liquida",
    "customer_retention_rate",
    "customer_base_growth",
    "debt_to_assets",
    "equity_ratio",
    "free_cash_flow_margin",
    "capex_to_revenue",
    "Variance_Pct",
    "Actual_Contribution",
    "Forecast_Contribution"

}

multiple_columns = {

    "roas",
    "ltv_to_cac",
    "asset_turnover",
    "debt_to_equity",
    "cash_to_debt",
    "interest_coverage",
    "cash_conversion_ratio",
    "net_debt_to_ltm_ebitda"

}

integer_columns = {

    "ano",
    "month_number",
    "months_included",
    "actual_months",
    "forecast_months",
    "days_in_period",
    "vendas",
    "novos",
    "perdidos",
    "clientes_iniciais",
    "clientes_finais",
    "customers_opening",
    "PASS",
    "FAIL",
    "REVIEW"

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

            "border": 1,

            "text_wrap": True

        })

        number_format = workbook.add_format({

            "num_format":
                "#,##0.00;[Red](#,##0.00)"

        })

        percentage_format = workbook.add_format({

            "num_format": "0.00%"

        })

        multiple_format = workbook.add_format({

            "num_format": '0.00"x"'

        })

        integer_format = workbook.add_format({

            "num_format": "#,##0"

        })

        green_format = workbook.add_format({

            "bg_color": "#C6EFCE",

            "font_color": "#006100"

        })

        red_format = workbook.add_format({

            "bg_color": "#FFC7CE",

            "font_color": "#9C0006"

        })

        yellow_format = workbook.add_format({

            "bg_color": "#FFEB9C",

            "font_color": "#9C6500"

        })

        forecast_format = workbook.add_format({

            "bg_color": "#DDEBF7"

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

                    75

                )

                if column in percentage_columns:

                    fmt = percentage_format

                elif column in multiple_columns:

                    fmt = multiple_format

                elif column in integer_columns:

                    fmt = integer_format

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

            if "Status" in df.columns and len(df) > 0:

                status_col = df.columns.get_loc(
                    "Status"
                )

                for status, fmt in [

                    ("PASS", green_format),

                    ("FAVORABLE", green_format),

                    ("FAIL", red_format),

                    ("UNFAVORABLE", red_format),

                    ("REVIEW", yellow_format)

                ]:

                    worksheet.conditional_format(

                        1,

                        status_col,

                        len(df),

                        status_col,

                        {

                            "type": "cell",

                            "criteria": "equal to",

                            "value": f'"{status}"',

                            "format": fmt

                        }

                    )

            if (
                "source_scenario" in df.columns
                and len(df) > 0
            ):

                scenario_col = df.columns.get_loc(
                    "source_scenario"
                )

                worksheet.conditional_format(

                    1,

                    scenario_col,

                    len(df),

                    scenario_col,

                    {

                        "type": "cell",

                        "criteria": "equal to",

                        "value": '"FCST"',

                        "format": forecast_format

                    }

                )

# ============================================================
# 29. EXPORT LATEST ESTIMATE MASTER
# ============================================================

le_path = (

    LE_DIR

    / "09_Latest_Estimate_2026.xlsx"

)

export_excel(

    le_path,

    {

        "Executive_Summary": executive_summary,

        "Monthly_LE": latest_estimate,

        "Quarterly_LE": quarterly_le,

        "Annual_LE": annual_le,

        "Monthly_DRE": le_dre,

        "Monthly_Balance_Sheet": le_bp,

        "Monthly_Cash_Flow": le_dfc,

        "Monthly_KPIs": le_kpis,

        "Annual_DRE": annual_dre,

        "Annual_Balance_Sheet": annual_bp,

        "Annual_Cash_Flow": annual_dfc,

        "Annual_KPIs": annual_kpis,

        "Actual_FCST_Contribution": contribution,

        "Management_Scorecard": management_scorecard,

        "Annual_YoY": annual_comparison,

        "Monthly_YoY": monthly_comparison,

        "Budget_Opening_2027": budget_opening,

        "Methodology": methodology

    }

)

# ============================================================
# 30. EXPORT MANAGEMENT ANALYSIS
# ============================================================

analysis_path = (

    LE_DIR

    / "09_Management_Analysis.xlsx"

)

export_excel(

    analysis_path,

    {

        "Executive_Summary": executive_summary,

        "Management_Scorecard": management_scorecard,

        "Annual_Comparison": annual_comparison,

        "Monthly_Comparison": monthly_comparison,

        "Actual_FCST_Contribution": contribution,

        "Quarterly_LE": quarterly_le,

        "Actual_2025": annual_actual_2025,

        "Latest_Estimate_2026": annual_le

    }

)

# ============================================================
# 31. EXPORT BUDGET OPENING BALANCES
# ============================================================

budget_opening_path = (

    LE_DIR

    / "09_Budget_Opening_Balances_2027.xlsx"

)

export_excel(

    budget_opening_path,

    {

        "Opening_Balances": budget_opening,

        "Annual_LE_2026": annual_le,

        "Monthly_LE_2026": latest_estimate,

        "Methodology": methodology

    }

)

# ============================================================
# 32. EXPORT VALIDATION
# ============================================================

validation_path = (

    VALIDATION_DIR

    / "09_Latest_Estimate_Validation_Report.xlsx"

)

export_excel(

    validation_path,

    {

        "Executive_Summary": executive_summary,

        "Control_Summary": control_summary,

        "Detailed_Validation": validation,

        "Exceptions": exceptions

    }

)

# ============================================================
# 33. EXPORT CSV
# ============================================================

csv_path = (

    LE_DIR

    / "09_Latest_Estimate_2026.csv"

)

latest_estimate.to_csv(

    csv_path,

    index=False,

    encoding="utf-8-sig",

    date_format="%Y-%m-%d"

)

# ============================================================
# 34. LONG FORMAT FOR DASH APPLICATION
# ============================================================

long_metrics = list(dict.fromkeys(

    dre_columns

    + bp_columns

    + dfc_flow_columns

    + kpi_columns

    + operational_flow_columns

))

financial_long = latest_estimate.melt(

    id_vars=[

        "mes",

        "ano",

        "quarter",

        "cenario",

        "source_scenario"

    ],

    value_vars=long_metrics,

    var_name="metric",

    value_name="value"

)

long_csv_path = (

    LE_DIR

    / "09_Latest_Estimate_Long.csv"

)

financial_long.to_csv(

    long_csv_path,

    index=False,

    encoding="utf-8-sig",

    date_format="%Y-%m-%d"

)

# ============================================================
# 35. CHART CONFIGURATION
# ============================================================

plt.close("all")

generated_charts = []


def money_formatter(value, position):

    return f"R$ {value / 1_000_000:,.2f}M"


def finish_chart(fig, ax, filename):

    ax.grid(True, alpha=0.25)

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
# 36. MONTHLY ACTUAL + FORECAST CHARTS
# ============================================================

def monthly_chart(column, title, filename, unit="BRL"):

    fig, ax = plt.subplots(figsize=(14, 6))

    actual = latest_estimate.loc[

        latest_estimate["source_scenario"].eq("ACT")

    ]

    projected = latest_estimate.loc[

        latest_estimate["source_scenario"].eq("FCST")

    ]

    bridge = pd.concat(

        [actual.tail(1), projected],

        ignore_index=True

    )

    ax.plot(

        actual["mes"],

        actual[column],

        marker="o",

        linewidth=2,

        label="Actual 9M"

    )

    ax.plot(

        bridge["mes"],

        bridge[column],

        marker="o",

        linestyle="--",

        linewidth=2.5,

        label="Forecast 3M"

    )

    ax.axvline(

        pd.Timestamp("2026-09-30"),

        linestyle=":",

        label="Forecast Cutoff"

    )

    ax.axvspan(

        pd.Timestamp("2026-09-30"),

        pd.Timestamp("2026-12-31"),

        alpha=0.08

    )

    if unit == "BRL":

        ax.yaxis.set_major_formatter(

            mtick.FuncFormatter(
                money_formatter
            )

        )

    elif unit == "%":

        ax.yaxis.set_major_formatter(

            mtick.PercentFormatter(1)

        )

    else:

        ax.set_ylabel(unit)

    ax.set_title(

        title,

        fontsize=15,

        fontweight="bold"

    )

    ax.legend()

    fig.autofmt_xdate()

    finish_chart(fig, ax, filename)

chart_specs = [

    (
        "receita_liquida_brl",
        "Latest Estimate 2026 | Net Revenue",
        "09_01_LE_Revenue.png",
        "BRL"
    ),

    (
        "ebitda_brl",
        "Latest Estimate 2026 | EBITDA",
        "09_02_LE_EBITDA.png",
        "BRL"
    ),

    (
        "lucro_liquido_brl",
        "Latest Estimate 2026 | Net Income",
        "09_03_LE_Net_Income.png",
        "BRL"
    ),

    (
        "ebitda_margin",
        "Latest Estimate 2026 | EBITDA Margin",
        "09_04_LE_EBITDA_Margin.png",
        "%"
    ),

    (
        "margem_liquida",
        "Latest Estimate 2026 | Net Margin",
        "09_05_LE_Net_Margin.png",
        "%"
    ),

    (
        "caixa_brl",
        "Latest Estimate 2026 | Cash Position",
        "09_06_LE_Cash_Position.png",
        "BRL"
    ),

    (
        "fco_brl",
        "Latest Estimate 2026 | Operating Cash Flow",
        "09_07_LE_Operating_Cash_Flow.png",
        "BRL"
    ),

    (
        "free_cash_flow_brl",
        "Latest Estimate 2026 | Free Cash Flow",
        "09_08_LE_Free_Cash_Flow.png",
        "BRL"
    ),

    (
        "patrimonio_liquido_brl",
        "Latest Estimate 2026 | Equity",
        "09_09_LE_Equity.png",
        "BRL"
    ),

    (
        "divida_brl",
        "Latest Estimate 2026 | Financial Debt",
        "09_10_LE_Debt.png",
        "BRL"
    ),

    (
        "working_capital_brl",
        "Latest Estimate 2026 | Working Capital",
        "09_11_LE_Working_Capital.png",
        "BRL"
    ),

    (
        "clientes_finais",
        "Latest Estimate 2026 | Customer Base",
        "09_12_LE_Customers.png",
        "Customers"
    ),

    (
        "churn",
        "Latest Estimate 2026 | Customer Churn",
        "09_13_LE_Churn.png",
        "%"
    ),

    (
        "cash_conversion_cycle",
        "Latest Estimate 2026 | Cash Conversion Cycle",
        "09_14_LE_Cash_Conversion_Cycle.png",
        "Days"
    )

]

for column, title, filename, unit in chart_specs:

    monthly_chart(

        column,

        title,

        filename,

        unit

    )

# ============================================================
# 37. QUARTERLY PERFORMANCE CHART
# ============================================================

fig, ax = plt.subplots(figsize=(12, 6))

x = np.arange(len(quarterly_le))

width = 0.25

ax.bar(

    x - width,

    quarterly_le["receita_liquida_brl"],

    width,

    label="Net Revenue"

)

ax.bar(

    x,

    quarterly_le["ebitda_brl"],

    width,

    label="EBITDA"

)

ax.bar(

    x + width,

    quarterly_le["lucro_liquido_brl"],

    width,

    label="Net Income"

)

ax.set_xticks(x)

ax.set_xticklabels(
    quarterly_le["Period"]
)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        money_formatter
    )

)

ax.set_title(

    "Quarterly Financial Performance | LE 2026",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

finish_chart(

    fig,

    ax,

    "09_15_Quarterly_Performance.png"

)

# ============================================================
# 38. ACTUAL AND FORECAST CONTRIBUTION
# ============================================================

plot_contribution = contribution.loc[

    contribution["Metric"].isin([

        "receita_liquida_brl",

        "ebitda_brl",

        "lucro_liquido_brl",

        "fco_brl",

        "free_cash_flow_brl"

    ])

].copy()

fig, ax = plt.subplots(figsize=(13, 6))

x = np.arange(len(plot_contribution))

ax.bar(

    x - 0.18,

    plot_contribution["Actual_9M"],

    0.36,

    label="Actual 9M"

)

ax.bar(

    x + 0.18,

    plot_contribution["Forecast_3M"],

    0.36,

    label="Forecast 3M"

)

ax.set_xticks(x)

ax.set_xticklabels(

    [

        "Revenue",

        "EBITDA",

        "Net Income",

        "Operating CF",

        "Free CF"

    ]

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        money_formatter
    )

)

ax.set_title(

    "Latest Estimate 2026 | Actual vs Forecast Contribution",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

finish_chart(

    fig,

    ax,

    "09_16_Actual_Forecast_Contribution.png"

)

# ============================================================
# 39. ANNUAL YEAR-OVER-YEAR CHART
# ============================================================

annual_plot = annual_comparison.loc[

    annual_comparison["Metric"].isin([

        "receita_liquida_brl",

        "ebitda_brl",

        "lucro_liquido_brl",

        "fco_brl",

        "free_cash_flow_brl"

    ])

].copy()

fig, ax = plt.subplots(figsize=(13, 6))

x = np.arange(len(annual_plot))

ax.bar(

    x - 0.18,

    annual_plot["Actual_2025"],

    0.36,

    label="FY2025 Actual"

)

ax.bar(

    x + 0.18,

    annual_plot["Latest_Estimate_2026"],

    0.36,

    label="FY2026 Latest Estimate"

)

ax.set_xticks(x)

ax.set_xticklabels(

    [

        "Revenue",

        "EBITDA",

        "Net Income",

        "Operating CF",

        "Free CF"

    ]

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        money_formatter
    )

)

ax.set_title(

    "Annual Performance | FY2025 ACT vs FY2026 LE",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

finish_chart(

    fig,

    ax,

    "09_17_Annual_YoY.png"

)

# ============================================================
# 40. ANNUAL MARGIN COMPARISON
# ============================================================

margin_metrics = [

    "gross_margin",

    "ebitda_margin",

    "margem_liquida"

]

fig, ax = plt.subplots(figsize=(11, 6))

x = np.arange(len(margin_metrics))

ax.bar(

    x - 0.18,

    [annual_previous[m] for m in margin_metrics],

    0.36,

    label="FY2025 ACT"

)

ax.bar(

    x + 0.18,

    [annual[m] for m in margin_metrics],

    0.36,

    label="FY2026 LE"

)

ax.set_xticks(x)

ax.set_xticklabels([

    "Gross Margin",

    "EBITDA Margin",

    "Net Margin"

])

ax.yaxis.set_major_formatter(

    mtick.PercentFormatter(1)

)

ax.set_title(

    "Profitability Margin Comparison",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

finish_chart(

    fig,

    ax,

    "09_18_Annual_Margins.png"

)

# ============================================================
# 41. ANNUAL CASH FLOW BRIDGE
# ============================================================

opening_cash = annual["caixa_inicial_brl"]

operating_cf = annual["fco_brl"]

investing_cf = annual["fci_brl"]

financing_cf = annual["financing_cash_flow_brl"]

closing_cash = annual["caixa_final_brl"]

values = [

    opening_cash,

    operating_cf,

    investing_cf,

    financing_cf,

    closing_cash

]

starts = [

    0,

    opening_cash,

    opening_cash + operating_cf,

    opening_cash + operating_cf + investing_cf,

    0

]

bottoms = [

    min(start, start + value)

    for start, value in zip(starts, values)

]

heights = [

    abs(value)

    for value in values

]

fig, ax = plt.subplots(figsize=(12, 6))

ax.bar(

    [

        "Opening Cash",

        "Operating CF",

        "Investing CF",

        "Financing CF",

        "Closing Cash"

    ],

    heights,

    bottom=bottoms

)

for index, value in enumerate(values):

    ax.text(

        index,

        bottoms[index] + heights[index],

        f"{value / 1_000_000:,.2f}M",

        ha="center",

        va="bottom"

    )

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        money_formatter
    )

)

ax.set_title(

    "FY2026 Latest Estimate | Cash Flow Bridge",

    fontsize=15,

    fontweight="bold"

)

finish_chart(

    fig,

    ax,

    "09_19_Cash_Flow_Bridge.png"

)

# ============================================================
# 42. MONTHLY REVENUE YEAR-OVER-YEAR
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

months = np.arange(1, 13)

ax.plot(

    months,

    actual_2025["receita_liquida_brl"],

    marker="o",

    label="2025 Actual"

)

ax.plot(

    months[:9],

    latest_estimate.iloc[:9]["receita_liquida_brl"],

    marker="o",

    label="2026 Actual"

)

ax.plot(

    months[8:],

    latest_estimate.iloc[8:]["receita_liquida_brl"],

    marker="o",

    linestyle="--",

    label="2026 Forecast"

)

ax.set_xticks(months)

ax.set_xticklabels([

    "Jan", "Feb", "Mar", "Apr",

    "May", "Jun", "Jul", "Aug",

    "Sep", "Oct", "Nov", "Dec"

])

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        money_formatter
    )

)

ax.set_title(

    "Monthly Revenue | 2025 ACT vs 2026 LE",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

finish_chart(

    fig,

    ax,

    "09_20_Monthly_Revenue_YoY.png"

)

# ============================================================
# 43. CONSOLE EXECUTIVE SUMMARY
# ============================================================

print("\n" + "=" * 85)

print("LATEST ESTIMATE 2026 - EXECUTIVE SUMMARY")

print("=" * 85)

print(

    executive_summary.to_string(

        index=False

    )

)

# ============================================================
# 44. QUARTERLY PERFORMANCE
# ============================================================

print("\n" + "=" * 85)

print("QUARTERLY LATEST ESTIMATE 2026")

print("=" * 85)

print(

    quarterly_le[[

        "Period",

        "actual_months",

        "forecast_months",

        "receita_liquida_brl",

        "ebitda_brl",

        "lucro_liquido_brl",

        "caixa_brl"

    ]].to_string(index=False)

)

# ============================================================
# 45. ANNUAL COMPARISON
# ============================================================

print("\n" + "=" * 85)

print("FY2025 ACTUAL VS FY2026 LATEST ESTIMATE")

print("=" * 85)

print(

    annual_comparison.to_string(

        index=False

    )

)

# ============================================================
# 46. BUDGET OPENING BALANCES
# ============================================================

print("\n" + "=" * 85)

print("BUDGET 2027 - OPENING BALANCES")

print("=" * 85)

print(

    budget_opening.T.to_string(

        header=False

    )

)

# ============================================================
# 47. INDEPENDENT VALIDATION
# ============================================================

print("\n" + "=" * 85)

print("INDEPENDENT LATEST ESTIMATE VALIDATION")

print("=" * 85)

print(f"Validation tests: {total_tests:,}")

print(f"Passed tests: {passed_tests:,}")

print(f"Failed tests: {failed_tests:,}")

print(f"Review tests: {review_tests:,}")

print(f"Pass rate: {pass_rate:.2%}")

if exceptions.empty:

    print("No exceptions identified.")

else:

    print("\nValidation exceptions:")

    print(

        exceptions.to_string(

            index=False

        )

    )

# ============================================================
# 48. GENERATED OUTPUTS
# ============================================================

print("\n" + "=" * 85)

print("GENERATED OUTPUTS")

print("=" * 85)

generated_reports = [

    le_path,

    analysis_path,

    budget_opening_path,

    validation_path,

    csv_path,

    long_csv_path

]

for path in generated_reports:

    print(f"\n{path.name}")

    print(f"Path: {path}")

    print(f"File exists: {path.exists()}")

print(

    f"\nCharts generated: "

    f"{sum(path.exists() for path in generated_charts)}"

)

print(

    f"Processing time: "

    f"{time.perf_counter() - start_time:.2f} seconds"

)

# ============================================================
# 49. FINAL STATUS
# ============================================================

print("\n" + "=" * 85)

if failed_tests == 0 and review_tests == 0:

    print(

        "SUCCESS: Latest Estimate 2026 "

        "generated and validated."

    )

    print(

        "9 ACTUAL MONTHS + 3 FORECAST MONTHS "

        "= 12 MONTHS."

    )

    print(

        "INTEGRATED THREE-STATEMENT "

        "LATEST ESTIMATE COMPLETED."

    )

    print(

        "BUDGET 2027 OPENING BALANCES GENERATED."

    )

    print(

        "READY FOR MODULE 10 - ANNUAL BUDGET 2027."

    )

else:

    print(

        "WARNING: Review Latest Estimate "

        "exceptions before proceeding."

    )

print("=" * 85)

# ============================================================
# END OF MODULE 09
# FIA CONSULTING TECH
# ============================================================