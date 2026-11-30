# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 13:49:25 2026

@author: maxin
"""


# ============================================================
# FIA CONSULTING TECH
# INTEGRATED FP&A FINANCIAL MODEL
# MODULE 10 - ANNUAL BUDGET 2027
# DRIVER-BASED FINANCIAL PLANNING
# ============================================================

from pathlib import Path
import time
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick

start_time = time.perf_counter()

# ============================================================
# 01. ENVIRONMENT CONFIGURATION
# ============================================================

pd.set_option("display.max_columns", None)
pd.set_option("display.width", 250)
pd.options.display.float_format = "{:,.2f}".format

BASE_DIR = Path(__file__).resolve().parent.parent

INPUT_DIR = BASE_DIR / "INPUT"
OUTPUT_DIR = BASE_DIR / "OUTPUT"

FORECAST_DIR = OUTPUT_DIR / "FORECAST"
CONSOLIDATION_DIR = OUTPUT_DIR / "CONSOLIDATION"
BUDGET_DIR = OUTPUT_DIR / "BUDGET"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"
CHARTS_DIR = OUTPUT_DIR / "CHARTS"

for directory in [BUDGET_DIR, VALIDATION_DIR, CHARTS_DIR]:
    directory.mkdir(parents=True, exist_ok=True)

print("=" * 85)
print("FIA CONSULTING TECH")
print("MODULE 10 - ANNUAL BUDGET 2027")
print("DRIVER-BASED INTEGRATED FINANCIAL PLANNING")
print("=" * 85)

# ============================================================
# 02. MANAGEMENT ASSUMPTIONS
# EDITABLE BUDGET PARAMETERS
# ============================================================

ASSUMPTIONS = {
    "sales_volume_growth": 0.15,
    "average_ticket_growth": 0.05,
    "personnel_cost_growth": 0.06,
    "administrative_inflation": 0.045,
    "new_customer_growth": 0.15,
    "relative_churn_reduction": 0.05,
    "relative_roas_improvement": 0.05,
    "relative_cac_reduction": 0.03,
    "gross_margin_improvement": 0.005,
    "dso_reduction_days": 2,
    "dio_reduction_days": 3,
    "dpo_increase_days": 2,
    "marketing_opex_growth": 0.10,
    "campaign_investment_growth": 0.10,
    "campaign_roi_improvement": 0.05,
    "annual_new_debt_brl": 0.00,
    "annual_dividends_brl": 0.00,
    "annual_equity_contribution_brl": 0.00,
    "maintenance_useful_life_months": 36,
    "technology_useful_life_months": 36,
    "growth_useful_life_months": 60
}

assumptions_report = pd.DataFrame(
    ASSUMPTIONS.items(),
    columns=["Assumption", "Value"]
)

# ============================================================
# 03. CAPITAL EXPENDITURE INVESTMENT PLAN
# PROJECT-BASED CAPEX
# ============================================================

budget_dates = pd.date_range(
    "2027-01-31",
    periods=12,
    freq="ME"
)

capex_plan = pd.DataFrame({
    "mes": budget_dates,
    "maintenance_capex_brl": [
        3500, 0, 5000, 2500, 0, 4000,
        0, 3000, 5000, 2500, 4000, 0
    ],
    "technology_capex_brl": [
        0, 15000, 0, 0, 8000, 0,
        0, 12000, 0, 10000, 0, 0
    ],
    "growth_capex_brl": [
        0, 0, 20000, 0, 0, 30000,
        0, 0, 25000, 0, 0, 0
    ]
})

capex_plan["capex_brl"] = (
    capex_plan["maintenance_capex_brl"]
    + capex_plan["technology_capex_brl"]
    + capex_plan["growth_capex_brl"]
)

capex_plan["quarter"] = (
    capex_plan["mes"].dt.to_period("Q").astype(str)
)

capex_plan["cenario"] = "BUD"

# ============================================================
# 04. LOAD HISTORICAL AND FORECAST DATA
# ============================================================

historical_path = (
    CONSOLIDATION_DIR
    / "07_Financial_Master_Dataset.xlsx"
)

forecast_path = (
    FORECAST_DIR
    / "08_Forecast_2026.xlsx"
)

forecast_validation_path = (
    VALIDATION_DIR
    / "08_Forecast_Validation_Report.xlsx"
)

for path in [
    historical_path,
    forecast_path,
    forecast_validation_path
]:
    if not path.exists():
        raise FileNotFoundError(path)

historical = pd.read_excel(
    historical_path,
    sheet_name="Monthly_Master"
)

forecast = pd.read_excel(
    forecast_path,
    sheet_name="Monthly_Forecast"
)

forecast_validation = pd.read_excel(
    forecast_validation_path,
    sheet_name="Detailed_Validation"
)

status_column = next(
    (
        column for column in forecast_validation.columns
        if str(column).strip().lower() == "status"
    ),
    None
)

if status_column is None:
    raise ValueError(
        "Forecast validation status column not found."
    )

forecast_status = (
    forecast_validation[status_column]
    .astype(str)
    .str.strip()
    .str.upper()
)

if forecast_validation.empty or not forecast_status.eq("PASS").all():
    raise ValueError(
        "Module 08 contains unresolved validation controls."
    )

print("[OK] Module 08 validation confirmed.")

# ============================================================
# 05. DATE STANDARDIZATION
# ============================================================

def normalize_dates(df):
    df = df.copy()

    df["mes"] = (
        pd.to_datetime(df["mes"])
        .dt.to_period("M")
        .dt.to_timestamp("M")
    )

    return df.sort_values("mes").reset_index(drop=True)


historical = normalize_dates(historical)
forecast = normalize_dates(forecast)

actual_2026 = historical.loc[
    historical["mes"].dt.year.eq(2026)
].copy()

if len(actual_2026) != 9:
    raise ValueError("Expected nine actual months in 2026.")

if len(forecast) != 3:
    raise ValueError("Expected three forecast months in 2026.")

actual_2026["source_scenario"] = "ACT"
forecast["source_scenario"] = "FCST"

latest_estimate = pd.concat(
    [actual_2026, forecast],
    ignore_index=True,
    sort=False
)

latest_estimate = normalize_dates(latest_estimate)

expected_le_dates = pd.date_range(
    "2026-01-31",
    periods=12,
    freq="ME"
)

if not pd.DatetimeIndex(
    latest_estimate["mes"]
).equals(expected_le_dates):
    raise ValueError("Invalid Latest Estimate calendar.")

latest_estimate["cenario"] = "LE"
latest_estimate["month_number"] = latest_estimate["mes"].dt.month

print("[OK] Latest Estimate 2026: 9 ACT + 3 FCST.")

# ============================================================
# 06. LOAD ADDITIONAL OPERATIONAL DRIVERS
# ============================================================

opex_actual = normalize_dates(
    pd.read_excel(
        INPUT_DIR / "09_Despesas_Operacionais.xlsx",
        sheet_name="Dados"
    )
)

debt_actual = normalize_dates(
    pd.read_excel(
        INPUT_DIR / "16_Endividamento.xlsx",
        sheet_name="Dados"
    )
)

fixed_assets_actual = normalize_dates(
    pd.read_excel(
        INPUT_DIR / "11_Ativo_Imobilizado.xlsx",
        sheet_name="Dados"
    )
)

additional_sources = [
    (
        opex_actual,
        [
            "pessoal_brl",
            "administrativo_brl",
            "marketing_brl"
        ]
    ),
    (
        debt_actual,
        [
            "amortizacao_brl",
            "captacao_brl"
        ]
    )
]

for source, columns in additional_sources:

    if source["mes"].duplicated().any():
        raise ValueError("Duplicate operational source dates.")

    for column in columns:

        mapping = source.set_index("mes")[column]

        mapped_values = latest_estimate["mes"].map(mapping)

        if column not in latest_estimate.columns:
            latest_estimate[column] = mapped_values
        else:
            latest_estimate[column] = (
                latest_estimate[column].fillna(mapped_values)
            )

# ============================================================
# 07. AUXILIARY FINANCIAL FUNCTIONS
# ============================================================

def divide(numerator, denominator, default=0.0):

    if not np.isfinite(numerator):
        return default

    if not np.isfinite(denominator):
        return default

    if abs(denominator) < 1e-12:
        return default

    return numerator / denominator


def money(value):
    return round(float(value), 2)


def nonnegative(value):
    return max(float(value), 0.0)


def percentage(value):
    return min(max(float(value), 0.0), 1.0)


def currency_k(value, position):
    return f"R$ {value / 1000:,.0f}K"


def currency_m(value, position):
    return f"R$ {value / 1000000:,.2f}M"


# ============================================================
# 08. REQUIRED DATA QUALITY CHECK
# ============================================================

required_columns = [
    "receita_bruta_brl",
    "deducoes_brl",
    "receita_liquida_brl",
    "cmv_brl",
    "opex_brl",
    "ebitda_brl",
    "depreciacao_brl",
    "ebit_brl",
    "juros_brl",
    "ir_cs_brl",
    "lucro_liquido_brl",
    "caixa_brl",
    "recebiveis_brl",
    "estoque_brl",
    "imobilizado_liquido_brl",
    "ativo_brl",
    "fornecedores_brl",
    "divida_brl",
    "patrimonio_liquido_brl",
    "vendas",
    "novos",
    "perdidos",
    "clientes_iniciais",
    "clientes_finais",
    "churn",
    "roas",
    "cac_brl",
    "roi",
    "midia_brl",
    "receita_atribuida_brl",
    "custo_aquisicao_brl",
    "investimento_campanha_brl",
    "ganho_liquido_brl",
    "frequencia_mensal",
    "dso",
    "dio",
    "dpo",
    "pessoal_brl",
    "administrativo_brl",
    "marketing_brl",
    "amortizacao_brl",
    "capex_brl",
    "compras_brl",
    "fco_brl",
    "fci_brl",
    "financing_cash_flow_brl",
    "free_cash_flow_brl",
    "caixa_inicial_brl",
    "caixa_final_brl",
    "equity_opening_brl",
    "assets_opening_brl",
    "receivables_opening_brl",
    "inventory_opening_brl",
    "payables_opening_brl",
    "customer_exposure",
    "frequency_weighted"
]

missing_columns = [
    column for column in required_columns
    if column not in latest_estimate.columns
]

if missing_columns:
    raise ValueError(
        f"Missing Latest Estimate columns: {missing_columns}"
    )

for column in required_columns:
    latest_estimate[column] = pd.to_numeric(
        latest_estimate[column],
        errors="coerce"
    )

invalid_columns = [
    column for column in required_columns
    if not np.isfinite(
        latest_estimate[column].to_numpy(dtype=float)
    ).all()
]

if invalid_columns:
    raise ValueError(
        f"Invalid or missing driver values: {invalid_columns}"
    )

print("[OK] Latest Estimate financial drivers validated.")

# ============================================================
# 09. OPENING BALANCE - DECEMBER 2026
# ============================================================

opening = latest_estimate.iloc[-1]

opening_cash = money(opening["caixa_brl"])
opening_receivables = money(opening["recebiveis_brl"])
opening_inventory = money(opening["estoque_brl"])
opening_fixed_assets = money(opening["imobilizado_liquido_brl"])
opening_payables = money(opening["fornecedores_brl"])
opening_debt = money(opening["divida_brl"])
opening_equity = money(opening["patrimonio_liquido_brl"])
opening_customers = int(round(opening["clientes_finais"]))

opening_assets = money(
    opening_cash
    + opening_receivables
    + opening_inventory
    + opening_fixed_assets
)

opening_liabilities_equity = money(
    opening_payables
    + opening_debt
    + opening_equity
)

if abs(
    opening_assets - opening_liabilities_equity
) > 0.05:
    raise ValueError("Opening balance sheet does not reconcile.")

opening_balance_report = pd.DataFrame({
    "Account": [
        "Cash",
        "Accounts Receivable",
        "Inventory",
        "Net Fixed Assets",
        "Total Assets",
        "Accounts Payable",
        "Financial Debt",
        "Equity",
        "Total Liabilities and Equity",
        "Customers"
    ],
    "Opening_2027": [
        opening_cash,
        opening_receivables,
        opening_inventory,
        opening_fixed_assets,
        opening_assets,
        opening_payables,
        opening_debt,
        opening_equity,
        opening_liabilities_equity,
        opening_customers
    ]
})

# ============================================================
# 10. HISTORICAL BASE RATES
# ============================================================

le_revenue = latest_estimate["receita_liquida_brl"].sum()

le_gross_revenue = latest_estimate["receita_bruta_brl"].sum()

le_ebt = (
    latest_estimate["ebit_brl"]
    - latest_estimate["juros_brl"].abs()
)

positive_ebt = le_ebt.gt(0)

tax_rate = percentage(
    divide(
        latest_estimate.loc[
            positive_ebt, "ir_cs_brl"
        ].abs().sum(),
        le_ebt.loc[positive_ebt].sum()
    )
)

historical_debt_opening = (
    debt_actual["saldo_inicial_brl"]
    .tail(12)
    .sum()
)

historical_interest = (
    debt_actual["juros_brl"]
    .tail(12)
    .abs()
    .sum()
)

monthly_interest_rate = nonnegative(
    divide(
        historical_interest,
        historical_debt_opening
    )
)

legacy_monthly_depreciation = nonnegative(
    latest_estimate["depreciacao_brl"]
    .tail(3)
    .abs()
    .mean()
)

derived_assumptions = pd.DataFrame({
    "Assumption": [
        "Effective Income Tax Rate",
        "Monthly Interest Rate",
        "Legacy Monthly Depreciation",
        "Annual Planned CAPEX",
        "Opening Net Fixed Assets",
        "Opening Financial Debt"
    ],
    "Value": [
        tax_rate,
        monthly_interest_rate,
        legacy_monthly_depreciation,
        capex_plan["capex_brl"].sum(),
        opening_fixed_assets,
        opening_debt
    ]
})

# ============================================================
# 11. BUDGET DRIVER GENERATION
# ============================================================

driver_records = []

for date in budget_dates:

    month = date.month

    reference = latest_estimate.loc[
        latest_estimate["month_number"].eq(month)
    ].iloc[0]

    reference_revenue = reference["receita_liquida_brl"]

    reference_ticket = divide(
        reference_revenue,
        reference["vendas"]
    )

    reference_deduction_rate = divide(
        abs(reference["deducoes_brl"]),
        reference["receita_bruta_brl"]
    )

    reference_cogs_rate = divide(
        abs(reference["cmv_brl"]),
        reference_revenue
    )

    reference_media_rate = divide(
        reference["midia_brl"],
        reference_revenue
    )

    reference_frequency = reference["frequencia_mensal"]

    budget_sales = int(
        round(
            reference["vendas"]
            * (1 + ASSUMPTIONS["sales_volume_growth"])
        )
    )

    budget_ticket = (
        reference_ticket
        * (1 + ASSUMPTIONS["average_ticket_growth"])
    )

    budget_new_customers = int(
        round(
            reference["novos"]
            * (1 + ASSUMPTIONS["new_customer_growth"])
        )
    )

    budget_churn = percentage(
        reference["churn"]
        * (1 - ASSUMPTIONS["relative_churn_reduction"])
    )

    budget_roas = nonnegative(
        reference["roas"]
        * (1 + ASSUMPTIONS["relative_roas_improvement"])
    )

    budget_cac = nonnegative(
        reference["cac_brl"]
        * (1 - ASSUMPTIONS["relative_cac_reduction"])
    )

    driver_records.append({
        "mes": date,
        "sales_volume": max(budget_sales, 0),
        "average_ticket": nonnegative(budget_ticket),
        "revenue_deduction_rate": min(
            percentage(reference_deduction_rate),
            0.95
        ),
        "cogs_rate": percentage(
            reference_cogs_rate
            - ASSUMPTIONS["gross_margin_improvement"]
        ),
        "personnel_cost": money(
            abs(reference["pessoal_brl"])
            * (1 + ASSUMPTIONS["personnel_cost_growth"])
        ),
        "administrative_cost": money(
            abs(reference["administrativo_brl"])
            * (1 + ASSUMPTIONS["administrative_inflation"])
        ),
        "marketing_opex": money(
            abs(reference["marketing_brl"])
            * (1 + ASSUMPTIONS["marketing_opex_growth"])
        ),
        "new_customers": max(budget_new_customers, 0),
        "churn_rate": budget_churn,
        "purchase_frequency_reference": reference_frequency,
        "media_rate": nonnegative(reference_media_rate),
        "roas": budget_roas,
        "acquisition_cost_per_customer": budget_cac,
        "campaign_investment": money(
            reference["investimento_campanha_brl"]
            * (1 + ASSUMPTIONS["campaign_investment_growth"])
        ),
        "campaign_roi": max(
            reference["roi"]
            * (1 + ASSUMPTIONS["campaign_roi_improvement"]),
            -1
        ),
        "dso_target": np.clip(
            reference["dso"]
            - ASSUMPTIONS["dso_reduction_days"],
            0, 365
        ),
        "dio_target": np.clip(
            reference["dio"]
            - ASSUMPTIONS["dio_reduction_days"],
            0, 365
        ),
        "dpo_target": np.clip(
            reference["dpo"]
            + ASSUMPTIONS["dpo_increase_days"],
            0, 365
        ),
        "scheduled_amortization": nonnegative(
            reference["amortizacao_brl"]
        ),
        "effective_tax_rate": tax_rate,
        "monthly_interest_rate": monthly_interest_rate
    })

budget_drivers = pd.DataFrame(driver_records)

budget_drivers = budget_drivers.merge(
    capex_plan,
    on="mes",
    how="left",
    validate="one_to_one"
)

print("[OK] Twelve months of budget drivers generated.")

# ============================================================
# 12. FIXED ASSET AND DEPRECIATION SCHEDULE
# ============================================================

depreciation_records = []

asset_cohorts = []

legacy_remaining = opening_fixed_assets

for _, row in capex_plan.iterrows():

    date = row["mes"]

    legacy_depreciation = money(
        min(
            legacy_monthly_depreciation,
            legacy_remaining
        )
    )

    legacy_remaining = money(
        legacy_remaining - legacy_depreciation
    )

    new_asset_depreciation = 0.0

    for cohort in asset_cohorts:

        depreciation = money(
            min(
                cohort["monthly_depreciation"],
                cohort["remaining_value"]
            )
        )

        cohort["remaining_value"] = money(
            cohort["remaining_value"] - depreciation
        )

        new_asset_depreciation += depreciation

    categories = [
        (
            "maintenance_capex_brl",
            ASSUMPTIONS["maintenance_useful_life_months"]
        ),
        (
            "technology_capex_brl",
            ASSUMPTIONS["technology_useful_life_months"]
        ),
        (
            "growth_capex_brl",
            ASSUMPTIONS["growth_useful_life_months"]
        )
    ]

    for column, useful_life in categories:

        acquisition = money(row[column])

        if acquisition > 0:

            asset_cohorts.append({
                "acquisition_date": date,
                "category": column,
                "original_cost": acquisition,
                "remaining_value": acquisition,
                "monthly_depreciation": divide(
                    acquisition,
                    useful_life
                )
            })

    total_depreciation = money(
        legacy_depreciation
        + new_asset_depreciation
    )

    depreciation_records.append({
        "mes": date,
        "legacy_depreciation_brl": legacy_depreciation,
        "new_asset_depreciation_brl": money(
            new_asset_depreciation
        ),
        "depreciacao_brl": total_depreciation,
        "legacy_assets_remaining_brl": legacy_remaining,
        "new_assets_remaining_brl": money(
            sum(
                cohort["remaining_value"]
                for cohort in asset_cohorts
            )
        )
    })

depreciation_schedule = pd.DataFrame(
    depreciation_records
)

asset_cohort_report = pd.DataFrame(asset_cohorts)

budget_drivers = budget_drivers.merge(
    depreciation_schedule,
    on="mes",
    how="left",
    validate="one_to_one"
)

# ============================================================
# 13. INTEGRATED THREE-STATEMENT BUDGET
# ============================================================

budget_records = []

cash = opening_cash
receivables = opening_receivables
inventory = opening_inventory
fixed_assets = opening_fixed_assets
payables = opening_payables
debt = opening_debt
equity = opening_equity
customers = opening_customers

for _, driver in budget_drivers.iterrows():

    date = driver["mes"]

    days = date.days_in_month

    # --------------------------------------------------------
    # OPENING BALANCES
    # --------------------------------------------------------

    cash_open = cash
    ar_open = receivables
    inventory_open = inventory
    fixed_assets_open = fixed_assets
    ap_open = payables
    debt_open = debt
    equity_open = equity
    customers_open = customers

    assets_open = money(
        cash_open
        + ar_open
        + inventory_open
        + fixed_assets_open
    )

    # --------------------------------------------------------
    # REVENUE BUDGET
    # --------------------------------------------------------

    sales_volume = int(driver["sales_volume"])

    ticket = driver["average_ticket"]

    net_revenue = money(
        sales_volume * ticket
    )

    gross_revenue = money(
        divide(
            net_revenue,
            1 - driver["revenue_deduction_rate"]
        )
    )

    deductions = money(
        gross_revenue - net_revenue
    )

    # --------------------------------------------------------
    # COST OF GOODS SOLD
    # --------------------------------------------------------

    cogs = money(
        net_revenue * driver["cogs_rate"]
    )

    gross_profit = money(
        net_revenue - cogs
    )

    # --------------------------------------------------------
    # OPERATING EXPENSES
    # --------------------------------------------------------

    personnel = money(driver["personnel_cost"])

    administrative = money(
        driver["administrative_cost"]
    )

    marketing = money(
        driver["marketing_opex"]
    )

    opex = money(
        personnel
        + administrative
        + marketing
    )

    ebitda = money(
        gross_profit - opex
    )

    # --------------------------------------------------------
    # CAPITAL EXPENDITURE AND DEPRECIATION
    # --------------------------------------------------------

    capex = money(driver["capex_brl"])

    depreciation = money(
        min(
            driver["depreciacao_brl"],
            fixed_assets_open + capex
        )
    )

    fixed_assets = money(
        fixed_assets_open
        + capex
        - depreciation
    )

    ebit = money(
        ebitda - depreciation
    )

    # --------------------------------------------------------
    # FINANCIAL DEBT AND INTEREST
    # --------------------------------------------------------

    new_debt = money(
        ASSUMPTIONS["annual_new_debt_brl"] / 12
    )

    amortization = money(
        min(
            driver["scheduled_amortization"],
            debt_open + new_debt
        )
    )

    debt = money(
        debt_open
        + new_debt
        - amortization
    )

    interest = money(
        debt_open
        * driver["monthly_interest_rate"]
    )

    # --------------------------------------------------------
    # INCOME TAX AND NET INCOME
    # --------------------------------------------------------

    ebt = money(
        ebit - interest
    )

    income_tax = money(
        max(ebt, 0)
        * driver["effective_tax_rate"]
    )

    net_income = money(
        ebt - income_tax
    )

    # --------------------------------------------------------
    # ACCOUNTS RECEIVABLE
    # TARGET AVERAGE DSO
    # --------------------------------------------------------

    target_average_ar = divide(
        net_revenue * driver["dso_target"],
        days
    )

    receivables = money(
        np.clip(
            2 * target_average_ar - ar_open,
            0,
            ar_open + net_revenue
        )
    )

    collections = money(
        ar_open
        + net_revenue
        - receivables
    )

    # --------------------------------------------------------
    # INVENTORY
    # TARGET AVERAGE DIO
    # --------------------------------------------------------

    target_average_inventory = divide(
        cogs * driver["dio_target"],
        days
    )

    inventory = money(
        max(
            2 * target_average_inventory - inventory_open,
            inventory_open - cogs,
            0
        )
    )

    purchases = money(
        cogs
        + inventory
        - inventory_open
    )

    # --------------------------------------------------------
    # ACCOUNTS PAYABLE
    # TARGET AVERAGE DPO
    # --------------------------------------------------------

    target_average_ap = divide(
        purchases * driver["dpo_target"],
        days
    )

    payables = money(
        np.clip(
            2 * target_average_ap - ap_open,
            0,
            ap_open + purchases
        )
    )

    supplier_payments = money(
        ap_open
        + purchases
        - payables
    )

    # --------------------------------------------------------
    # CASH FLOW FROM OPERATING ACTIVITIES
    # INDIRECT METHOD
    # --------------------------------------------------------

    ar_variation = money(
        ar_open - receivables
    )

    inventory_variation = money(
        inventory_open - inventory
    )

    ap_variation = money(
        payables - ap_open
    )

    operating_cash_flow = money(
        net_income
        + depreciation
        + ar_variation
        + inventory_variation
        + ap_variation
    )

    # --------------------------------------------------------
    # CASH FLOW FROM INVESTING ACTIVITIES
    # --------------------------------------------------------

    investing_cash_flow = money(-capex)

    # --------------------------------------------------------
    # CASH FLOW FROM FINANCING ACTIVITIES
    # --------------------------------------------------------

    dividends = money(
        ASSUMPTIONS["annual_dividends_brl"] / 12
    )

    equity_contribution = money(
        ASSUMPTIONS["annual_equity_contribution_brl"] / 12
    )

    financing_cash_flow = money(
        new_debt
        - amortization
        - dividends
        + equity_contribution
    )

    net_cash_movement = money(
        operating_cash_flow
        + investing_cash_flow
        + financing_cash_flow
    )

    cash = money(
        cash_open
        + net_cash_movement
    )

    free_cash_flow = money(
        operating_cash_flow - capex
    )

    # --------------------------------------------------------
    # EQUITY AND BALANCE SHEET
    # --------------------------------------------------------

    equity = money(
        equity_open
        + net_income
        - dividends
        + equity_contribution
    )

    total_assets = money(
        cash
        + receivables
        + inventory
        + fixed_assets
    )

    total_liabilities = money(
        payables + debt
    )

    liabilities_equity = money(
        total_liabilities + equity
    )

    # --------------------------------------------------------
    # CUSTOMER BUDGET
    # --------------------------------------------------------

    new_customers = int(driver["new_customers"])

    lost_customers = min(
        int(round(
            customers_open * driver["churn_rate"]
        )),
        customers_open
    )

    customers = (
        customers_open
        + new_customers
        - lost_customers
    )

    customer_exposure = customers_open

    average_customers = (
        customers_open + customers
    ) / 2

    purchase_frequency = divide(
        sales_volume,
        customer_exposure
    )

    actual_churn = divide(
        lost_customers,
        customer_exposure
    )

    customer_lifetime = (
        divide(1, actual_churn, np.nan)
    )

    # --------------------------------------------------------
    # MARKETING BUDGET
    # --------------------------------------------------------

    media = money(
        net_revenue * driver["media_rate"]
    )

    attributed_revenue = money(
        media * driver["roas"]
    )

    acquisition_cost = money(
        new_customers
        * driver["acquisition_cost_per_customer"]
    )

    campaign_investment = money(
        driver["campaign_investment"]
    )

    campaign_gain = money(
        campaign_investment
        * driver["campaign_roi"]
    )

    cac = divide(
        acquisition_cost,
        new_customers,
        np.nan
    )

    roas = divide(
        attributed_revenue,
        media,
        np.nan
    )

    roi = divide(
        campaign_gain,
        campaign_investment,
        np.nan
    )

    ltv = (
        ticket
        * purchase_frequency
        * customer_lifetime
    )

    # --------------------------------------------------------
    # FINANCIAL KPI CALCULATIONS
    # --------------------------------------------------------

    average_equity = (
        equity_open + equity
    ) / 2

    average_assets = (
        assets_open + total_assets
    ) / 2

    average_ar = (
        ar_open + receivables
    ) / 2

    average_inventory = (
        inventory_open + inventory
    ) / 2

    average_ap = (
        ap_open + payables
    ) / 2

    dso = divide(
        average_ar * days,
        net_revenue,
        np.nan
    )

    dio = divide(
        average_inventory * days,
        cogs,
        np.nan
    )

    dpo = divide(
        average_ap * days,
        purchases,
        np.nan
    )

    cash_conversion_cycle = (
        dso + dio - dpo
    )

    working_capital = money(
        receivables
        + inventory
        - payables
    )

    net_debt = money(
        debt - cash
    )

    direct_operating_cash_flow = money(
        collections
        - supplier_payments
        - opex
        - interest
        - income_tax
    )

    # --------------------------------------------------------
    # MONTHLY BUDGET RECORD
    # --------------------------------------------------------

    budget_records.append({

        "mes": date,
        "ano": date.year,
        "month_number": date.month,
        "quarter": str(date.to_period("Q")),
        "cenario": "BUD",
        "source_scenario": "BUD",
        "period_status": "BUDGET",
        "data_status": "BUDGET GENERATED",
        "days_in_period": days,
        "months_included": 1,

        # INCOME STATEMENT

        "receita_bruta_brl": gross_revenue,
        "deducoes_brl": deductions,
        "receita_liquida_brl": net_revenue,
        "cmv_brl": cogs,
        "lucro_bruto_brl": gross_profit,
        "pessoal_brl": personnel,
        "administrativo_brl": administrative,
        "marketing_brl": marketing,
        "opex_brl": opex,
        "ebitda_brl": ebitda,
        "kpi_ebitda_brl": ebitda,
        "depreciacao_brl": depreciation,
        "ebit_brl": ebit,
        "juros_brl": interest,
        "ebt_brl": ebt,
        "ir_cs_brl": income_tax,
        "lucro_liquido_brl": net_income,

        # BALANCE SHEET

        "caixa_brl": cash,
        "recebiveis_brl": receivables,
        "estoque_brl": inventory,
        "imobilizado_liquido_brl": fixed_assets,
        "ativo_brl": total_assets,
        "fornecedores_brl": payables,
        "divida_brl": debt,
        "patrimonio_liquido_brl": equity,
        "passivo_pl_brl": liabilities_equity,
        "total_liabilities_brl": total_liabilities,
        "net_debt_brl": net_debt,
        "working_capital_brl": working_capital,

        # OPENING BALANCES

        "equity_opening_brl": equity_open,
        "equity_closing_brl": equity,
        "assets_opening_brl": assets_open,
        "inventory_opening_brl": inventory_open,
        "receivables_opening_brl": ar_open,
        "payables_opening_brl": ap_open,
        "fixed_assets_opening_brl": fixed_assets_open,
        "debt_opening_brl": debt_open,

        # CASH FLOW STATEMENT

        "caixa_inicial_brl": cash_open,
        "dfc_net_income_brl": net_income,
        "dfc_depreciation_brl": depreciation,
        "variacao_cr_brl": ar_variation,
        "variacao_estoque_brl": inventory_variation,
        "variacao_cp_brl": ap_variation,
        "fco_brl": operating_cash_flow,
        "fci_brl": investing_cash_flow,
        "financing_cash_flow_brl": financing_cash_flow,
        "free_cash_flow_brl": free_cash_flow,
        "net_cash_movement_brl": net_cash_movement,
        "caixa_final_brl": cash,
        "direct_operating_cash_flow_brl":
            direct_operating_cash_flow,

        # WORKING CAPITAL

        "compras_brl": purchases,
        "recebimentos_brl": collections,
        "pagamentos_fornecedores_brl": supplier_payments,
        "dso": dso,
        "dio": dio,
        "dpo": dpo,
        "cash_conversion_cycle": cash_conversion_cycle,

        # DEBT AND EQUITY

        "captacao_brl": new_debt,
        "amortizacao_brl": amortization,
        "dividends_brl": dividends,
        "equity_contribution_brl": equity_contribution,

        # CAPITAL EXPENDITURE

        "capex_brl": capex,
        "maintenance_capex_brl":
            driver["maintenance_capex_brl"],
        "technology_capex_brl":
            driver["technology_capex_brl"],
        "growth_capex_brl":
            driver["growth_capex_brl"],
        "legacy_depreciation_brl":
            driver["legacy_depreciation_brl"],
        "new_asset_depreciation_brl":
            driver["new_asset_depreciation_brl"],

        # CUSTOMERS AND SALES

        "vendas": sales_volume,
        "novos": new_customers,
        "perdidos": lost_customers,
        "clientes_iniciais": customers_open,
        "clientes_finais": customers,
        "customer_exposure": customer_exposure,
        "frequency_weighted":
            purchase_frequency * customer_exposure,
        "frequencia_mensal": purchase_frequency,
        "ticket_medio_brl": divide(
            net_revenue,
            sales_volume,
            np.nan
        ),
        "churn": actual_churn,
        "customer_retention_rate": 1 - actual_churn,
        "customer_base_growth": divide(
            customers - customers_open,
            customers_open,
            np.nan
        ),
        "customer_lifetime_months": customer_lifetime,
        "revenue_per_customer_brl": divide(
            net_revenue,
            average_customers,
            np.nan
        ),

        # MARKETING

        "midia_brl": media,
        "receita_atribuida_brl": attributed_revenue,
        "custo_aquisicao_brl": acquisition_cost,
        "investimento_campanha_brl": campaign_investment,
        "ganho_liquido_brl": campaign_gain,
        "roi": roi,
        "roas": roas,
        "cac_brl": cac,
        "ltv_receita_brl": ltv,
        "ltv_to_cac": divide(ltv, cac, np.nan),

        # PROFITABILITY

        "average_equity_brl": average_equity,
        "average_assets_brl": average_assets,
        "gross_margin": divide(
            gross_profit,
            net_revenue,
            np.nan
        ),
        "ebitda_margin": divide(
            ebitda,
            net_revenue,
            np.nan
        ),
        "ebit_margin": divide(
            ebit,
            net_revenue,
            np.nan
        ),
        "margem_liquida": divide(
            net_income,
            net_revenue,
            np.nan
        ),
        "roe": divide(
            net_income,
            average_equity,
            np.nan
        ),
        "roa": divide(
            net_income,
            average_assets,
            np.nan
        ),
        "asset_turnover": divide(
            net_revenue,
            average_assets,
            np.nan
        ),

        # LEVERAGE AND LIQUIDITY

        "debt_to_equity": divide(
            debt,
            equity,
            np.nan
        ),
        "debt_to_assets": divide(
            debt,
            total_assets,
            np.nan
        ),
        "equity_ratio": divide(
            equity,
            total_assets,
            np.nan
        ),
        "cash_to_debt": divide(
            cash,
            debt,
            np.nan
        ),
        "interest_coverage": divide(
            ebit,
            interest,
            np.nan
        ),
        "cash_conversion_ratio": divide(
            operating_cash_flow,
            ebitda,
            np.nan
        ),
        "free_cash_flow_margin": divide(
            free_cash_flow,
            net_revenue,
            np.nan
        ),
        "capex_to_revenue": divide(
            capex,
            net_revenue,
            np.nan
        )
    })

monthly_budget = pd.DataFrame(budget_records)

print("[OK] Integrated monthly budget generated.")

# ============================================================
# 14. HISTORICAL + FORECAST + BUDGET MASTER
# ============================================================

historical_master = historical.copy()

historical_master["source_scenario"] = "ACT"
historical_master["cenario"] = "ACT"

forecast_master = forecast.copy()

forecast_master["source_scenario"] = "FCST"
forecast_master["cenario"] = "FCST"

combined_master = pd.concat(
    [
        historical_master,
        forecast_master,
        monthly_budget
    ],
    ignore_index=True,
    sort=False
)

combined_master = normalize_dates(combined_master)

expected_master_dates = pd.date_range(
    "2023-10-31",
    periods=51,
    freq="ME"
)

if not pd.DatetimeIndex(
    combined_master["mes"]
).equals(expected_master_dates):
    raise ValueError("Combined master calendar is invalid.")

combined_master["ltm_ebitda_brl"] = (
    combined_master["ebitda_brl"]
    .rolling(12, min_periods=12)
    .sum()
)

combined_master["net_debt_to_ltm_ebitda"] = (
    combined_master["net_debt_brl"]
    .div(
        combined_master["ltm_ebitda_brl"]
        .replace(0, np.nan)
    )
)

ltm_mapping = combined_master.set_index("mes")

monthly_budget["ltm_ebitda_brl"] = (
    monthly_budget["mes"]
    .map(ltm_mapping["ltm_ebitda_brl"])
)

monthly_budget["net_debt_to_ltm_ebitda"] = (
    monthly_budget["mes"]
    .map(ltm_mapping["net_debt_to_ltm_ebitda"])
)

latest_estimate["ltm_ebitda_brl"] = (
    latest_estimate["mes"]
    .map(ltm_mapping["ltm_ebitda_brl"])
)

latest_estimate["net_debt_to_ltm_ebitda"] = (
    latest_estimate["mes"]
    .map(ltm_mapping["net_debt_to_ltm_ebitda"])
)

# ============================================================
# 15. PERIOD AGGREGATION ENGINE
# FLOWS SUMMED
# STOCKS USE CLOSING BALANCES
# RATIOS RECALCULATED
# ============================================================

FLOW_COLUMNS = [
    "receita_bruta_brl",
    "deducoes_brl",
    "receita_liquida_brl",
    "cmv_brl",
    "lucro_bruto_brl",
    "pessoal_brl",
    "administrativo_brl",
    "marketing_brl",
    "opex_brl",
    "ebitda_brl",
    "depreciacao_brl",
    "ebit_brl",
    "juros_brl",
    "ir_cs_brl",
    "lucro_liquido_brl",
    "fco_brl",
    "fci_brl",
    "financing_cash_flow_brl",
    "free_cash_flow_brl",
    "net_cash_movement_brl",
    "variacao_cr_brl",
    "variacao_estoque_brl",
    "variacao_cp_brl",
    "capex_brl",
    "compras_brl",
    "vendas",
    "novos",
    "perdidos",
    "midia_brl",
    "receita_atribuida_brl",
    "custo_aquisicao_brl",
    "investimento_campanha_brl",
    "ganho_liquido_brl",
    "customer_exposure",
    "frequency_weighted",
    "captacao_brl",
    "amortizacao_brl"
]

STOCK_COLUMNS = [
    "caixa_brl",
    "recebiveis_brl",
    "estoque_brl",
    "imobilizado_liquido_brl",
    "ativo_brl",
    "fornecedores_brl",
    "divida_brl",
    "patrimonio_liquido_brl",
    "passivo_pl_brl",
    "total_liabilities_brl",
    "net_debt_brl",
    "working_capital_brl",
    "caixa_final_brl",
    "clientes_finais",
    "ltm_ebitda_brl",
    "net_debt_to_ltm_ebitda"
]

OPENING_COLUMNS = [
    "caixa_inicial_brl",
    "equity_opening_brl",
    "assets_opening_brl",
    "receivables_opening_brl",
    "inventory_opening_brl",
    "payables_opening_brl",
    "clientes_iniciais"
]


def aggregate_period(df, period, scenario):

    df = df.sort_values("mes")

    result = {
        "Period": period,
        "cenario": scenario,
        "mes": df["mes"].iloc[-1],
        "months_included": len(df),
        "days_in_period": int(
            df["mes"].dt.days_in_month.sum()
        )
    }

    for column in FLOW_COLUMNS:

        if column in df.columns:
            result[column] = df[column].sum(
                min_count=len(df)
            )

    for column in STOCK_COLUMNS:

        if column in df.columns:
            result[column] = df[column].iloc[-1]

    for column in OPENING_COLUMNS:

        if column in df.columns:
            result[column] = df[column].iloc[0]

    revenue = result["receita_liquida_brl"]

    ebitda = result["ebitda_brl"]

    net_income = result["lucro_liquido_brl"]

    average_equity = (
        result["equity_opening_brl"]
        + result["patrimonio_liquido_brl"]
    ) / 2

    average_assets = (
        result["assets_opening_brl"]
        + result["ativo_brl"]
    ) / 2

    average_ar = (
        result["receivables_opening_brl"]
        + result["recebiveis_brl"]
    ) / 2

    average_inventory = (
        result["inventory_opening_brl"]
        + result["estoque_brl"]
    ) / 2

    average_ap = (
        result["payables_opening_brl"]
        + result["fornecedores_brl"]
    ) / 2

    days = result["days_in_period"]

    result["gross_margin"] = divide(
        result["lucro_bruto_brl"], revenue, np.nan
    )

    result["ebitda_margin"] = divide(
        ebitda, revenue, np.nan
    )

    result["ebit_margin"] = divide(
        result["ebit_brl"], revenue, np.nan
    )

    result["margem_liquida"] = divide(
        net_income, revenue, np.nan
    )

    result["roe"] = divide(
        net_income, average_equity, np.nan
    )

    result["roa"] = divide(
        net_income, average_assets, np.nan
    )

    result["asset_turnover"] = divide(
        revenue, average_assets, np.nan
    )

    result["roi"] = divide(
        result["ganho_liquido_brl"],
        result["investimento_campanha_brl"],
        np.nan
    )

    result["roas"] = divide(
        result["receita_atribuida_brl"],
        result["midia_brl"],
        np.nan
    )

    result["cac_brl"] = divide(
        result["custo_aquisicao_brl"],
        result["novos"],
        np.nan
    )

    result["churn"] = divide(
        result["perdidos"],
        result["customer_exposure"],
        np.nan
    )

    result["ticket_medio_brl"] = divide(
        revenue,
        result["vendas"],
        np.nan
    )

    result["frequencia_mensal"] = divide(
        result["frequency_weighted"],
        result["customer_exposure"],
        np.nan
    )

    result["customer_lifetime_months"] = divide(
        1,
        result["churn"],
        np.nan
    )

    result["ltv_receita_brl"] = (
        result["ticket_medio_brl"]
        * result["frequencia_mensal"]
        * result["customer_lifetime_months"]
    )

    result["ltv_to_cac"] = divide(
        result["ltv_receita_brl"],
        result["cac_brl"],
        np.nan
    )

    result["customer_retention_rate"] = (
        1 - result["churn"]
    )

    result["customer_base_growth"] = divide(
        result["clientes_finais"]
        - result["clientes_iniciais"],
        result["clientes_iniciais"],
        np.nan
    )

    result["revenue_per_customer_brl"] = divide(
        revenue,
        (
            result["clientes_iniciais"]
            + result["clientes_finais"]
        ) / 2,
        np.nan
    )

    result["dso"] = divide(
        average_ar * days,
        revenue,
        np.nan
    )

    result["dio"] = divide(
        average_inventory * days,
        abs(result["cmv_brl"]),
        np.nan
    )

    result["dpo"] = divide(
        average_ap * days,
        abs(result["compras_brl"]),
        np.nan
    )

    result["cash_conversion_cycle"] = (
        result["dso"]
        + result["dio"]
        - result["dpo"]
    )

    result["capex_to_revenue"] = divide(
        result["capex_brl"],
        revenue,
        np.nan
    )

    result["free_cash_flow_margin"] = divide(
        result["free_cash_flow_brl"],
        revenue,
        np.nan
    )

    result["cash_conversion_ratio"] = divide(
        result["fco_brl"],
        ebitda,
        np.nan
    )

    result["debt_to_equity"] = divide(
        result["divida_brl"],
        result["patrimonio_liquido_brl"],
        np.nan
    )

    result["debt_to_assets"] = divide(
        result["divida_brl"],
        result["ativo_brl"],
        np.nan
    )

    result["equity_ratio"] = divide(
        result["patrimonio_liquido_brl"],
        result["ativo_brl"],
        np.nan
    )

    result["cash_to_debt"] = divide(
        result["caixa_brl"],
        result["divida_brl"],
        np.nan
    )

    result["interest_coverage"] = divide(
        result["ebit_brl"],
        result["juros_brl"],
        np.nan
    )

    return result


# ============================================================
# 16. QUARTERLY AND ANNUAL BUDGET
# ============================================================

quarterly_budget = pd.DataFrame([
    aggregate_period(group, quarter, "BUD")
    for quarter, group in monthly_budget.groupby("quarter")
])

annual_budget = pd.DataFrame([
    aggregate_period(
        monthly_budget,
        "FY2027",
        "BUD"
    )
])

annual_le = pd.DataFrame([
    aggregate_period(
        latest_estimate,
        "FY2026",
        "LE"
    )
])

latest_estimate["quarter"] = (
    latest_estimate["mes"]
    .dt.to_period("Q")
    .astype(str)
)

quarterly_le = pd.DataFrame([
    aggregate_period(group, quarter, "LE")
    for quarter, group in latest_estimate.groupby("quarter")
])

# ============================================================
# 17. BUDGET VS LATEST ESTIMATE
# ============================================================

comparison_metrics = [
    "receita_bruta_brl",
    "receita_liquida_brl",
    "cmv_brl",
    "lucro_bruto_brl",
    "pessoal_brl",
    "administrativo_brl",
    "marketing_brl",
    "opex_brl",
    "ebitda_brl",
    "depreciacao_brl",
    "ebit_brl",
    "juros_brl",
    "ir_cs_brl",
    "lucro_liquido_brl",
    "caixa_brl",
    "ativo_brl",
    "patrimonio_liquido_brl",
    "divida_brl",
    "net_debt_brl",
    "working_capital_brl",
    "fco_brl",
    "fci_brl",
    "financing_cash_flow_brl",
    "free_cash_flow_brl",
    "capex_brl",
    "vendas",
    "novos",
    "perdidos",
    "clientes_finais",
    "ticket_medio_brl",
    "roi",
    "roas",
    "cac_brl",
    "churn",
    "ltv_receita_brl",
    "gross_margin",
    "ebitda_margin",
    "margem_liquida",
    "roe",
    "roa",
    "dso",
    "dio",
    "dpo",
    "cash_conversion_cycle"
]

RATE_METRICS = {
    "gross_margin",
    "ebitda_margin",
    "margem_liquida",
    "roe",
    "roa",
    "churn",
    "roi"
}

LOWER_PREFERRED = {
    "cmv_brl",
    "pessoal_brl",
    "administrativo_brl",
    "marketing_brl",
    "opex_brl",
    "juros_brl",
    "divida_brl",
    "net_debt_brl",
    "perdidos",
    "cac_brl",
    "churn",
    "dso",
    "dio",
    "cash_conversion_cycle"
}

HIGHER_PREFERRED = {
    "receita_bruta_brl",
    "receita_liquida_brl",
    "lucro_bruto_brl",
    "ebitda_brl",
    "ebit_brl",
    "lucro_liquido_brl",
    "caixa_brl",
    "fco_brl",
    "free_cash_flow_brl",
    "vendas",
    "novos",
    "clientes_finais",
    "gross_margin",
    "ebitda_margin",
    "margem_liquida",
    "roe",
    "roa",
    "roi",
    "roas",
    "ltv_receita_brl"
}


def compare_values(metric, le_value, budget_value):

    variance = budget_value - le_value

    variance_pct = divide(
        variance,
        abs(le_value),
        np.nan
    )

    if not np.isfinite(variance):

        direction = "NOT AVAILABLE"

    elif abs(variance) < 1e-9:

        direction = "NEUTRAL"

    elif metric in LOWER_PREFERRED:

        direction = (
            "FAVORABLE DIRECTION"
            if variance < 0
            else "UNFAVORABLE DIRECTION"
        )

    elif metric in HIGHER_PREFERRED:

        direction = (
            "FAVORABLE DIRECTION"
            if variance > 0
            else "UNFAVORABLE DIRECTION"
        )

    else:

        direction = "CONTEXT REQUIRED"

    return {
        "Metric": metric,
        "LE_2026": le_value,
        "BUD_2027": budget_value,
        "Variance": variance,
        "Variance_Pct": variance_pct,
        "Variance_PP": (
            variance * 100
            if metric in RATE_METRICS
            else np.nan
        ),
        "Direction": direction
    }


annual_comparison = pd.DataFrame([
    compare_values(
        metric,
        annual_le.iloc[0][metric],
        annual_budget.iloc[0][metric]
    )
    for metric in comparison_metrics
])

monthly_comparison_records = []

for month in range(1, 13):

    le_row = latest_estimate.loc[
        latest_estimate["month_number"].eq(month)
    ].iloc[0]

    bud_row = monthly_budget.loc[
        monthly_budget["month_number"].eq(month)
    ].iloc[0]

    for metric in comparison_metrics:

        record = compare_values(
            metric,
            le_row[metric],
            bud_row[metric]
        )

        record["Month"] = month

        monthly_comparison_records.append(record)

monthly_comparison = pd.DataFrame(
    monthly_comparison_records
)

quarterly_comparison_records = []

for quarter in range(1, 5):

    le_row = quarterly_le.loc[
        quarterly_le["Period"].eq(f"2026Q{quarter}")
    ].iloc[0]

    bud_row = quarterly_budget.loc[
        quarterly_budget["Period"].eq(f"2027Q{quarter}")
    ].iloc[0]

    for metric in comparison_metrics:

        record = compare_values(
            metric,
            le_row[metric],
            bud_row[metric]
        )

        record["Quarter"] = quarter

        quarterly_comparison_records.append(record)

quarterly_comparison = pd.DataFrame(
    quarterly_comparison_records
)

# ============================================================
# 18. REVENUE GROWTH BRIDGE
# ============================================================

le_volume = annual_le.iloc[0]["vendas"]

bud_volume = annual_budget.iloc[0]["vendas"]

le_ticket = annual_le.iloc[0]["ticket_medio_brl"]

bud_ticket = annual_budget.iloc[0]["ticket_medio_brl"]

volume_effect = (
    bud_volume - le_volume
) * le_ticket

ticket_effect = (
    bud_ticket - le_ticket
) * le_volume

interaction_effect = (
    bud_volume - le_volume
) * (
    bud_ticket - le_ticket
)

revenue_bridge = pd.DataFrame({
    "Component": [
        "Latest Estimate 2026",
        "Volume Effect",
        "Ticket Effect",
        "Volume and Ticket Interaction",
        "Budget 2027"
    ],
    "Value_BRL": [
        annual_le.iloc[0]["receita_liquida_brl"],
        volume_effect,
        ticket_effect,
        interaction_effect,
        annual_budget.iloc[0]["receita_liquida_brl"]
    ]
})

# ============================================================
# 19. EBITDA BRIDGE
# ============================================================

le = annual_le.iloc[0]

bud = annual_budget.iloc[0]

ebitda_bridge = pd.DataFrame({
    "Component": [
        "Latest Estimate EBITDA",
        "Revenue Effect",
        "COGS Effect",
        "Personnel Effect",
        "Administrative Effect",
        "Marketing Effect",
        "Budget EBITDA"
    ],
    "Value_BRL": [
        le["ebitda_brl"],
        bud["receita_liquida_brl"]
        - le["receita_liquida_brl"],
        le["cmv_brl"] - bud["cmv_brl"],
        le["pessoal_brl"] - bud["pessoal_brl"],
        le["administrativo_brl"]
        - bud["administrativo_brl"],
        le["marketing_brl"] - bud["marketing_brl"],
        bud["ebitda_brl"]
    ]
})

# ============================================================
# 20. INDEPENDENT ACCOUNTING VALIDATION
# ============================================================

validation_records = []

TOLERANCE = 0.05


def check(
    period,
    control,
    observed,
    expected,
    tolerance=TOLERANCE
):

    difference = observed - expected

    passed = (
        np.isfinite(observed)
        and np.isfinite(expected)
        and abs(difference) <= tolerance
    )

    validation_records.append({
        "Period": period,
        "Control": control,
        "Observed": observed,
        "Expected": expected,
        "Difference": difference,
        "Tolerance": tolerance,
        "Status": "PASS" if passed else "FAIL"
    })


for index, row in monthly_budget.iterrows():

    period = row["mes"].strftime("%Y-%m")

    check(
        period,
        "Gross to Net Revenue",
        row["receita_liquida_brl"],
        row["receita_bruta_brl"]
        - row["deducoes_brl"]
    )

    check(
        period,
        "Gross Profit",
        row["lucro_bruto_brl"],
        row["receita_liquida_brl"]
        - row["cmv_brl"]
    )

    check(
        period,
        "Operating Expenses",
        row["opex_brl"],
        row["pessoal_brl"]
        + row["administrativo_brl"]
        + row["marketing_brl"]
    )

    check(
        period,
        "EBITDA",
        row["ebitda_brl"],
        row["lucro_bruto_brl"]
        - row["opex_brl"]
    )

    check(
        period,
        "EBIT",
        row["ebit_brl"],
        row["ebitda_brl"]
        - row["depreciacao_brl"]
    )

    check(
        period,
        "Earnings Before Tax",
        row["ebt_brl"],
        row["ebit_brl"]
        - row["juros_brl"]
    )

    check(
        period,
        "Net Income",
        row["lucro_liquido_brl"],
        row["ebt_brl"]
        - row["ir_cs_brl"]
    )

    check(
        period,
        "Total Assets",
        row["ativo_brl"],
        row["caixa_brl"]
        + row["recebiveis_brl"]
        + row["estoque_brl"]
        + row["imobilizado_liquido_brl"]
    )

    check(
        period,
        "Balance Sheet Equation",
        row["ativo_brl"],
        row["passivo_pl_brl"]
    )

    check(
        period,
        "Liabilities and Equity",
        row["passivo_pl_brl"],
        row["fornecedores_brl"]
        + row["divida_brl"]
        + row["patrimonio_liquido_brl"]
    )

    check(
        period,
        "Accounts Receivable Rollforward",
        row["recebiveis_brl"],
        row["receivables_opening_brl"]
        + row["receita_liquida_brl"]
        - row["recebimentos_brl"]
    )

    check(
        period,
        "Inventory Rollforward",
        row["estoque_brl"],
        row["inventory_opening_brl"]
        + row["compras_brl"]
        - row["cmv_brl"]
    )

    check(
        period,
        "Accounts Payable Rollforward",
        row["fornecedores_brl"],
        row["payables_opening_brl"]
        + row["compras_brl"]
        - row["pagamentos_fornecedores_brl"]
    )

    check(
        period,
        "Fixed Assets Rollforward",
        row["imobilizado_liquido_brl"],
        row["fixed_assets_opening_brl"]
        + row["capex_brl"]
        - row["depreciacao_brl"]
    )

    check(
        period,
        "Debt Rollforward",
        row["divida_brl"],
        row["debt_opening_brl"]
        + row["captacao_brl"]
        - row["amortizacao_brl"]
    )

    check(
        period,
        "Equity Rollforward",
        row["patrimonio_liquido_brl"],
        row["equity_opening_brl"]
        + row["lucro_liquido_brl"]
        - row["dividends_brl"]
        + row["equity_contribution_brl"]
    )

    check(
        period,
        "Operating Cash Flow",
        row["fco_brl"],
        row["lucro_liquido_brl"]
        + row["depreciacao_brl"]
        + row["variacao_cr_brl"]
        + row["variacao_estoque_brl"]
        + row["variacao_cp_brl"]
    )

    check(
        period,
        "Direct vs Indirect Operating Cash Flow",
        row["fco_brl"],
        row["direct_operating_cash_flow_brl"]
    )

    check(
        period,
        "Investing Cash Flow",
        row["fci_brl"],
        -row["capex_brl"]
    )

    check(
        period,
        "Financing Cash Flow",
        row["financing_cash_flow_brl"],
        row["captacao_brl"]
        - row["amortizacao_brl"]
        - row["dividends_brl"]
        + row["equity_contribution_brl"]
    )

    check(
        period,
        "Cash Flow Closing Balance",
        row["caixa_final_brl"],
        row["caixa_inicial_brl"]
        + row["fco_brl"]
        + row["fci_brl"]
        + row["financing_cash_flow_brl"]
    )

    check(
        period,
        "Cash Flow vs Balance Sheet",
        row["caixa_final_brl"],
        row["caixa_brl"]
    )

    check(
        period,
        "Free Cash Flow",
        row["free_cash_flow_brl"],
        row["fco_brl"] - row["capex_brl"]
    )

    check(
        period,
        "Customer Rollforward",
        row["clientes_finais"],
        row["clientes_iniciais"]
        + row["novos"]
        - row["perdidos"],
        0
    )

    check(
        period,
        "CAPEX Categories",
        row["capex_brl"],
        row["maintenance_capex_brl"]
        + row["technology_capex_brl"]
        + row["growth_capex_brl"]
    )

    check(
        period,
        "Depreciation Schedule",
        row["depreciacao_brl"],
        row["legacy_depreciation_brl"]
        + row["new_asset_depreciation_brl"]
    )

    check(
        period,
        "Working Capital",
        row["working_capital_brl"],
        row["recebiveis_brl"]
        + row["estoque_brl"]
        - row["fornecedores_brl"]
    )

    check(
        period,
        "Net Debt",
        row["net_debt_brl"],
        row["divida_brl"]
        - row["caixa_brl"]
    )

    check(
        period,
        "EBITDA Margin",
        row["ebitda_margin"],
        divide(
            row["ebitda_brl"],
            row["receita_liquida_brl"]
        ),
        1e-8
    )

    check(
        period,
        "Net Margin",
        row["margem_liquida"],
        divide(
            row["lucro_liquido_brl"],
            row["receita_liquida_brl"]
        ),
        1e-8
    )

    # MONTHLY CONTINUITY

    previous = (
        monthly_budget.iloc[index - 1]
        if index > 0
        else opening
    )

    continuity_columns = [
        ("caixa_inicial_brl", "caixa_brl"),
        ("receivables_opening_brl", "recebiveis_brl"),
        ("inventory_opening_brl", "estoque_brl"),
        (
            "fixed_assets_opening_brl",
            "imobilizado_liquido_brl"
        ),
        ("payables_opening_brl", "fornecedores_brl"),
        ("debt_opening_brl", "divida_brl"),
        ("equity_opening_brl", "patrimonio_liquido_brl"),
        ("clientes_iniciais", "clientes_finais")
    ]

    for current_column, previous_column in continuity_columns:

        check(
            period,
            f"Continuity - {current_column}",
            row[current_column],
            previous[previous_column]
        )

    # NONNEGATIVE OPERATIONAL BALANCES

    nonnegative_columns = [
        "recebiveis_brl",
        "estoque_brl",
        "imobilizado_liquido_brl",
        "fornecedores_brl",
        "divida_brl",
        "capex_brl",
        "compras_brl",
        "recebimentos_brl",
        "pagamentos_fornecedores_brl",
        "clientes_finais"
    ]

    for column in nonnegative_columns:

        check(
            period,
            f"Nonnegative - {column}",
            float(row[column] >= -0.01),
            1,
            0
        )

# ============================================================
# 21. QUARTERLY AND ANNUAL VALIDATION
# ============================================================

for _, row in pd.concat(
    [quarterly_budget, annual_budget],
    ignore_index=True
).iterrows():

    period = row["Period"]

    check(
        period,
        "Aggregated Balance Sheet",
        row["ativo_brl"],
        row["passivo_pl_brl"]
    )

    check(
        period,
        "Aggregated EBITDA",
        row["ebitda_brl"],
        row["lucro_bruto_brl"]
        - row["opex_brl"]
    )

    check(
        period,
        "Aggregated Net Income",
        row["lucro_liquido_brl"],
        row["ebit_brl"]
        - row["juros_brl"]
        - row["ir_cs_brl"]
    )

    check(
        period,
        "Aggregated Cash Flow",
        row["caixa_final_brl"],
        row["caixa_inicial_brl"]
        + row["fco_brl"]
        + row["fci_brl"]
        + row["financing_cash_flow_brl"]
    )

    check(
        period,
        "Aggregated Free Cash Flow",
        row["free_cash_flow_brl"],
        row["fco_brl"]
        - row["capex_brl"]
    )

for column in FLOW_COLUMNS:

    if column in quarterly_budget.columns:

        check(
            "FY2027",
            f"Quarterly to Annual - {column}",
            quarterly_budget[column].sum(),
            annual_budget.iloc[0][column]
        )

check(
    "FY2027",
    "Budget Calendar",
    len(monthly_budget),
    12,
    0
)

check(
    "MASTER",
    "Integrated Master Calendar",
    len(combined_master),
    51,
    0
)

check(
    "FY2027",
    "Annual CAPEX Plan",
    monthly_budget["capex_brl"].sum(),
    capex_plan["capex_brl"].sum()
)

check(
    "FY2027",
    "Revenue Growth Bridge",
    le["receita_liquida_brl"]
    + volume_effect
    + ticket_effect
    + interaction_effect,
    bud["receita_liquida_brl"]
)

check(
    "FY2027",
    "EBITDA Growth Bridge",
    ebitda_bridge["Value_BRL"].iloc[:-1].sum(),
    bud["ebitda_brl"]
)

validation = pd.DataFrame(validation_records)

exceptions = validation.loc[
    validation["Status"].eq("FAIL")
].copy()

validation_summary = (
    validation.groupby("Status")
    .size()
    .reset_index(name="Controls")
)

control_summary = (
    validation.groupby(
        ["Control", "Status"]
    )
    .size()
    .unstack(fill_value=0)
    .reset_index()
)

total_controls = len(validation)

passed_controls = int(
    validation["Status"].eq("PASS").sum()
)

failed_controls = len(exceptions)

# ============================================================
# 22. MANAGEMENT RISK FLAGS
# ============================================================

risk_records = []

for _, row in monthly_budget.iterrows():

    period = row["mes"].strftime("%Y-%m")

    checks = [
        (
            "Negative Cash",
            row["caixa_brl"] < 0
        ),
        (
            "Negative EBITDA",
            row["ebitda_brl"] < 0
        ),
        (
            "Negative Net Income",
            row["lucro_liquido_brl"] < 0
        ),
        (
            "Negative Equity",
            row["patrimonio_liquido_brl"] < 0
        ),
        (
            "Negative Free Cash Flow",
            row["free_cash_flow_brl"] < 0
        ),
        (
            "Marketing Attributed Revenue Above Total Revenue",
            row["receita_atribuida_brl"]
            > row["receita_liquida_brl"]
        ),
        (
            "Media Spend Above Marketing OPEX",
            row["midia_brl"]
            > row["marketing_brl"]
        ),
        (
            "Acquisition Cost Above Marketing OPEX",
            row["custo_aquisicao_brl"]
            > row["marketing_brl"]
        )
    ]

    for metric, condition in checks:

        risk_records.append({
            "Period": period,
            "Metric": metric,
            "Status": "REVIEW" if condition else "OK"
        })

risk_flags = pd.DataFrame(risk_records)

active_risks = risk_flags.loc[
    risk_flags["Status"].eq("REVIEW")
].copy()

# ============================================================
# 23. WORKING CAPITAL TARGET ACHIEVEMENT
# ============================================================

working_capital_plan = monthly_budget[[
    "mes",
    "receivables_opening_brl",
    "recebiveis_brl",
    "recebimentos_brl",
    "inventory_opening_brl",
    "estoque_brl",
    "compras_brl",
    "payables_opening_brl",
    "fornecedores_brl",
    "pagamentos_fornecedores_brl",
    "working_capital_brl",
    "dso",
    "dio",
    "dpo",
    "cash_conversion_cycle"
]].merge(
    budget_drivers[[
        "mes",
        "dso_target",
        "dio_target",
        "dpo_target"
    ]],
    on="mes",
    validate="one_to_one"
)

for metric in ["dso", "dio", "dpo"]:

    working_capital_plan[
        f"{metric}_target_variance"
    ] = (
        working_capital_plan[metric]
        - working_capital_plan[f"{metric}_target"]
    )

# ============================================================
# 24. FINANCIAL REPORT VIEWS
# ============================================================

dre_columns = [
    "mes",
    "receita_bruta_brl",
    "deducoes_brl",
    "receita_liquida_brl",
    "cmv_brl",
    "lucro_bruto_brl",
    "pessoal_brl",
    "administrativo_brl",
    "marketing_brl",
    "opex_brl",
    "ebitda_brl",
    "depreciacao_brl",
    "ebit_brl",
    "juros_brl",
    "ebt_brl",
    "ir_cs_brl",
    "lucro_liquido_brl"
]

bp_columns = [
    "mes",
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

dfc_columns = [
    "mes",
    "caixa_inicial_brl",
    "dfc_net_income_brl",
    "dfc_depreciation_brl",
    "variacao_cr_brl",
    "variacao_estoque_brl",
    "variacao_cp_brl",
    "fco_brl",
    "fci_brl",
    "financing_cash_flow_brl",
    "free_cash_flow_brl",
    "caixa_final_brl"
]

kpi_columns = [
    "mes",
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
    "gross_margin",
    "roa",
    "ltv_to_cac",
    "customer_retention_rate",
    "customer_base_growth",
    "customer_lifetime_months",
    "revenue_per_customer_brl",
    "dso",
    "dio",
    "dpo",
    "cash_conversion_cycle",
    "net_debt_to_ltm_ebitda",
    "free_cash_flow_margin",
    "capex_to_revenue"
]

budget_dre = monthly_budget[dre_columns].copy()

budget_bp = monthly_budget[bp_columns].copy()

budget_dfc = monthly_budget[dfc_columns].copy()

budget_kpis = monthly_budget[kpi_columns].copy()

debt_schedule = monthly_budget[[
    "mes",
    "debt_opening_brl",
    "captacao_brl",
    "amortizacao_brl",
    "juros_brl",
    "divida_brl"
]].copy()

customer_plan = monthly_budget[[
    "mes",
    "clientes_iniciais",
    "novos",
    "perdidos",
    "clientes_finais",
    "vendas",
    "frequencia_mensal",
    "churn",
    "ticket_medio_brl",
    "customer_lifetime_months",
    "ltv_receita_brl"
]].copy()

marketing_budget = monthly_budget[[
    "mes",
    "marketing_brl",
    "midia_brl",
    "receita_atribuida_brl",
    "custo_aquisicao_brl",
    "investimento_campanha_brl",
    "ganho_liquido_brl",
    "roi",
    "roas",
    "cac_brl"
]].copy()

opex_budget = monthly_budget[[
    "mes",
    "pessoal_brl",
    "administrativo_brl",
    "marketing_brl",
    "opex_brl"
]].copy()

fixed_asset_schedule = monthly_budget[[
    "mes",
    "fixed_assets_opening_brl",
    "maintenance_capex_brl",
    "technology_capex_brl",
    "growth_capex_brl",
    "capex_brl",
    "legacy_depreciation_brl",
    "new_asset_depreciation_brl",
    "depreciacao_brl",
    "imobilizado_liquido_brl"
]].copy()

# ============================================================
# 25. LONG FORMAT DATASET FOR DASH APPLICATION
# ============================================================

long_metrics = [
    column for column in comparison_metrics
    if column in combined_master.columns
]

financial_long = combined_master.melt(
    id_vars=["mes", "cenario"],
    value_vars=long_metrics,
    var_name="metric",
    value_name="value"
)

financial_long["ano"] = (
    financial_long["mes"].dt.year
)

financial_long["quarter"] = (
    financial_long["mes"]
    .dt.to_period("Q")
    .astype(str)
)

financial_long["unit"] = np.where(
    financial_long["metric"].str.endswith("_brl"),
    "BRL",
    "RATIO_OR_COUNT"
)

financial_long.loc[
    financial_long["metric"].isin(RATE_METRICS),
    "unit"
] = "PERCENT_DECIMAL"

financial_long.loc[
    financial_long["metric"].isin([
        "dso", "dio", "dpo", "cash_conversion_cycle"
    ]),
    "unit"
] = "DAYS"

financial_long.loc[
    financial_long["metric"].isin([
        "vendas", "novos", "perdidos", "clientes_finais"
    ]),
    "unit"
] = "COUNT"

# ============================================================
# 26. EXECUTIVE SUMMARY
# ============================================================

executive_summary = pd.DataFrame([
    ["Scenario", "BUDGET 2027"],
    ["Budget Months", len(monthly_budget)],
    ["Budget Quarters", len(quarterly_budget)],
    ["Latest Estimate Revenue 2026",
     le["receita_liquida_brl"]],
    ["Budget Revenue 2027",
     bud["receita_liquida_brl"]],
    ["Revenue Growth (%)",
     divide(
         bud["receita_liquida_brl"],
         le["receita_liquida_brl"]
     ) * 100 - 100],
    ["Latest Estimate EBITDA 2026",
     le["ebitda_brl"]],
    ["Budget EBITDA 2027",
     bud["ebitda_brl"]],
    ["Budget EBITDA Margin (%)",
     bud["ebitda_margin"] * 100],
    ["Budget Net Income",
     bud["lucro_liquido_brl"]],
    ["Budget Net Margin (%)",
     bud["margem_liquida"] * 100],
    ["Budget Operating Cash Flow",
     bud["fco_brl"]],
    ["Budget Free Cash Flow",
     bud["free_cash_flow_brl"]],
    ["Budget CAPEX",
     bud["capex_brl"]],
    ["Budget Closing Cash",
     bud["caixa_brl"]],
    ["Budget Closing Financial Debt",
     bud["divida_brl"]],
    ["Budget Closing Equity",
     bud["patrimonio_liquido_brl"]],
    ["Budget Closing Customers",
     bud["clientes_finais"]],
    ["Budget DSO", bud["dso"]],
    ["Budget DIO", bud["dio"]],
    ["Budget DPO", bud["dpo"]],
    ["Budget Cash Conversion Cycle",
     bud["cash_conversion_cycle"]],
    ["Total Validation Controls", total_controls],
    ["Passed Controls", passed_controls],
    ["Failed Controls", failed_controls],
    ["Management Risk Flags", len(active_risks)],
    ["Integrated Master Months", len(combined_master)],
    ["Original Input Files Modified", 0]
], columns=["Metric", "Value"])

# ============================================================
# 27. METHODOLOGY
# ============================================================

methodology = pd.DataFrame([
    [
        "Budget Method",
        "Driver-based financial planning."
    ],
    [
        "Reference Period",
        "Latest Estimate 2026: nine actual and three forecast months."
    ],
    [
        "Latest Estimate Source",
        "Reconstructed from validated Module 07 and Module 08 outputs."
    ],
    [
        "Seasonality",
        "Same-month Latest Estimate drivers used as budget references."
    ],
    [
        "Revenue",
        "Sales volume multiplied by average net ticket."
    ],
    [
        "Gross Margin",
        "Reference gross margin improved by management assumption."
    ],
    [
        "Operating Expenses",
        "Separate personnel, administrative and marketing assumptions."
    ],
    [
        "CAPEX",
        "Independent project-based investment plan."
    ],
    [
        "CAPEX Recognition",
        "All acquisitions assumed paid and available for use in acquisition month."
    ],
    [
        "New Asset Depreciation",
        "Straight-line depreciation beginning in the month after acquisition."
    ],
    [
        "Legacy Depreciation",
        "Average of the final three LE months, capped at remaining legacy assets."
    ],
    [
        "Debt",
        "Opening debt plus new funding less principal amortization."
    ],
    [
        "Interest",
        "Opening debt multiplied by historical monthly interest rate."
    ],
    [
        "Income Tax",
        "Historical effective tax rate applied to positive earnings before tax."
    ],
    [
        "Working Capital",
        "Average-balance DSO, DIO and DPO targets."
    ],
    [
        "Working Capital Constraints",
        "Balances constrained to avoid negative collections, purchases and payments."
    ],
    [
        "Cash Flow",
        "Indirect operating cash flow independently reconciled to direct cash flow."
    ],
    [
        "Marketing",
        "Marketing analytics drivers are not additional expenses beyond marketing OPEX."
    ],
    [
        "Customer Frequency",
        "Implied from budget sales and opening customer exposure."
    ],
    [
        "LTV",
        "Revenue-based LTV, not contribution-margin-based LTV."
    ],
    [
        "Churn Aggregation",
        "Exposure-weighted monthly churn."
    ],
    [
        "ROE and ROA",
        "Period net income divided by average opening and closing balances."
    ],
    [
        "Free Cash Flow",
        "Operating cash flow less CAPEX."
    ],
    [
        "Period Aggregation",
        "Flows summed, stocks closed, ratios recalculated."
    ],
    [
        "Variance Direction",
        "Directional heuristic, not a complete performance assessment."
    ],
    [
        "Negative Cash",
        "Flagged as a funding requirement; no automatic debt plug."
    ],
    [
        "Economic Realism Audit",
        "Historical synthetic limitations preserved and documented."
    ],
    [
        "Limitations",
        "No external macroeconomic forecast or industry benchmarking."
    ],
    [
        "Data Preservation",
        "Original input files and previous module outputs are not modified."
    ]
], columns=["Methodology", "Description"])

# ============================================================
# 28. EXCEL EXPORT ENGINE
# ============================================================

percentage_columns = {
    "Variance_Pct",
    "gross_margin",
    "ebitda_margin",
    "ebit_margin",
    "margem_liquida",
    "roe",
    "roa",
    "roi",
    "churn",
    "customer_retention_rate",
    "customer_base_growth",
    "debt_to_equity",
    "debt_to_assets",
    "equity_ratio",
    "free_cash_flow_margin",
    "capex_to_revenue",
    "effective_tax_rate",
    "monthly_interest_rate",
    "revenue_deduction_rate",
    "cogs_rate",
    "churn_rate",
    "media_rate",
    "campaign_roi"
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
            "num_format": "#,##0.00;[Red](#,##0.00);-"
        })

        integer_format = workbook.add_format({
            "num_format": "#,##0"
        })

        percent_format = workbook.add_format({
            "num_format": "0.00%;[Red](0.00%);-"
        })

        date_format = workbook.add_format({
            "num_format": "yyyy-mm-dd"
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

        for sheet_name, df in reports.items():

            clean_df = df.replace(
                [np.inf, -np.inf],
                np.nan
            )

            clean_df.to_excel(
                writer,
                sheet_name=sheet_name,
                index=False
            )

            worksheet = writer.sheets[sheet_name]

            worksheet.freeze_panes(1, 1)

            worksheet.set_row(0, 34)

            if len(df.columns):

                worksheet.autofilter(
                    0, 0,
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
                        + df[column].astype(str)
                        .map(len).tolist()
                    ) + 3,
                    85
                )

                if column in percentage_columns:

                    fmt = percent_format

                elif pd.api.types.is_datetime64_any_dtype(
                    df[column]
                ):

                    fmt = date_format
                    width = max(width, 14)

                elif pd.api.types.is_integer_dtype(
                    df[column]
                ):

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

            for column in ["Status", "Direction"]:

                if column not in df.columns or df.empty:
                    continue

                index = df.columns.get_loc(column)

                for value, fmt in [
                    ("PASS", green_format),
                    ("OK", green_format),
                    ("FAIL", red_format),
                    ("REVIEW", yellow_format),
                    ("FAVORABLE DIRECTION", green_format),
                    ("UNFAVORABLE DIRECTION", red_format)
                ]:

                    worksheet.conditional_format(
                        1,
                        index,
                        len(df),
                        index,
                        {
                            "type": "cell",
                            "criteria": "equal to",
                            "value": f'"{value}"',
                            "format": fmt
                        }
                    )

# ============================================================
# 29. EXPORT ANNUAL BUDGET
# ============================================================

budget_path = (
    BUDGET_DIR / "10_Annual_Budget_2027.xlsx"
)

export_excel(
    budget_path,
    {
        "Executive_Summary": executive_summary,
        "Monthly_Budget": monthly_budget,
        "Quarterly_Budget": quarterly_budget,
        "Annual_Budget": annual_budget,
        "Budget_DRE": budget_dre,
        "Budget_Balance_Sheet": budget_bp,
        "Budget_Cash_Flow": budget_dfc,
        "Budget_KPIs": budget_kpis,
        "Working_Capital_Plan": working_capital_plan,
        "Debt_Schedule": debt_schedule,
        "Customer_Plan": customer_plan,
        "Marketing_Budget": marketing_budget,
        "OPEX_Budget": opex_budget,
        "Fixed_Asset_Schedule": fixed_asset_schedule,
        "Risk_Flags": risk_flags,
        "Methodology": methodology
    }
)

# ============================================================
# 30. EXPORT BUDGET ASSUMPTIONS
# ============================================================

assumptions_path = (
    BUDGET_DIR / "10_Budget_Assumptions.xlsx"
)

export_excel(
    assumptions_path,
    {
        "Management_Assumptions": assumptions_report,
        "Derived_Assumptions": derived_assumptions,
        "Monthly_Budget_Drivers": budget_drivers,
        "Opening_Balance_2027": opening_balance_report,
        "Latest_Estimate_2026": latest_estimate,
        "Methodology": methodology
    }
)

# ============================================================
# 31. EXPORT CAPITAL EXPENDITURE PLAN
# ============================================================

capex_path = (
    BUDGET_DIR / "10_CAPEX_Investment_Plan.xlsx"
)

capex_category_columns = [
    "maintenance_capex_brl",
    "technology_capex_brl",
    "growth_capex_brl",
    "capex_brl"
]

capex_quarterly = (
    capex_plan.groupby("quarter")[
        capex_category_columns
    ]
    .sum()
    .reset_index()
)

capex_annual = pd.DataFrame(
    [capex_plan[capex_category_columns].sum()]
)

export_excel(
    capex_path,
    {
        "Monthly_CAPEX": capex_plan,
        "Quarterly_CAPEX": capex_quarterly,
        "Annual_CAPEX": capex_annual,
        "Depreciation_Schedule": depreciation_schedule,
        "Fixed_Asset_Rollforward": fixed_asset_schedule,
        "Asset_Cohorts": asset_cohort_report,
        "Methodology": methodology
    }
)

# ============================================================
# 32. EXPORT BUDGET VARIANCE ANALYSIS
# ============================================================

comparison_path = (
    BUDGET_DIR
    / "10_Budget_vs_Latest_Estimate.xlsx"
)

export_excel(
    comparison_path,
    {
        "Annual_Comparison": annual_comparison,
        "Quarterly_Comparison": quarterly_comparison,
        "Monthly_Comparison": monthly_comparison,
        "Revenue_Bridge": revenue_bridge,
        "EBITDA_Bridge": ebitda_bridge,
        "Annual_LE_2026": annual_le,
        "Annual_BUD_2027": annual_budget,
        "Methodology": methodology
    }
)

# ============================================================
# 33. EXPORT INTEGRATED MASTER DATASET
# ============================================================

master_path = (
    BUDGET_DIR / "10_Budget_Master_Dataset.xlsx"
)

export_excel(
    master_path,
    {
        "Executive_Summary": executive_summary,
        "Monthly_Master": combined_master,
        "Monthly_Budget": monthly_budget,
        "Quarterly_Budget": quarterly_budget,
        "Annual_Budget": annual_budget,
        "Latest_Estimate_2026": latest_estimate,
        "Financial_Long": financial_long,
        "Methodology": methodology
    }
)

master_csv_path = (
    BUDGET_DIR / "10_Budget_Master_Dataset.csv"
)

combined_master.to_csv(
    master_csv_path,
    index=False,
    encoding="utf-8-sig"
)

financial_long.to_csv(
    BUDGET_DIR / "10_Financial_Master_Long.csv",
    index=False,
    encoding="utf-8-sig"
)

# ============================================================
# 34. EXPORT VALIDATION REPORT
# ============================================================

validation_path = (
    VALIDATION_DIR
    / "10_Budget_Validation_Report.xlsx"
)

export_excel(
    validation_path,
    {
        "Executive_Summary": executive_summary,
        "Validation_Summary": validation_summary,
        "Control_Summary": control_summary,
        "Detailed_Validation": validation,
        "Exceptions": exceptions,
        "Risk_Flags": risk_flags,
        "Methodology": methodology
    }
)

# ============================================================
# 35. VALIDATION GATE
# ============================================================

if failed_controls > 0:

    print("\nACCOUNTING VALIDATION FAILED.")

    print(
        exceptions.to_string(index=False)
    )

    raise RuntimeError(
        "Review validation exceptions before using budget outputs."
    )

print("[OK] Independent accounting validation completed.")

# ============================================================
# 36. CHART CONFIGURATION
# ============================================================

plt.close("all")

generated_charts = []

months = [
    "Jan", "Feb", "Mar", "Apr",
    "May", "Jun", "Jul", "Aug",
    "Sep", "Oct", "Nov", "Dec"
]

x = np.arange(12)


def finish_chart(fig, ax, filename):

    ax.grid(
        True,
        alpha=0.20,
        axis="y"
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


def comparison_chart(
    metric,
    title,
    filename,
    formatter=None
):

    fig, ax = plt.subplots(
        figsize=(14, 6)
    )

    ax.bar(
        x - 0.20,
        latest_estimate[metric],
        width=0.40,
        label="LE 2026"
    )

    ax.bar(
        x + 0.20,
        monthly_budget[metric],
        width=0.40,
        label="BUD 2027"
    )

    ax.set_xticks(x)
    ax.set_xticklabels(months)

    ax.set_title(
        title,
        fontsize=15,
        fontweight="bold"
    )

    if formatter is not None:
        ax.yaxis.set_major_formatter(formatter)

    ax.legend()

    finish_chart(
        fig,
        ax,
        filename
    )

# ============================================================
# 37. FINANCIAL COMPARISON CHARTS
# ============================================================

chart_specs = [
    (
        "receita_liquida_brl",
        "Net Revenue | LE 2026 vs Budget 2027",
        "10_01_Revenue_Budget.png",
        mtick.FuncFormatter(currency_k)
    ),
    (
        "lucro_bruto_brl",
        "Gross Profit | LE vs Budget",
        "10_02_Gross_Profit.png",
        mtick.FuncFormatter(currency_k)
    ),
    (
        "ebitda_brl",
        "EBITDA | LE vs Budget",
        "10_03_EBITDA.png",
        mtick.FuncFormatter(currency_k)
    ),
    (
        "ebitda_margin",
        "EBITDA Margin | LE vs Budget",
        "10_04_EBITDA_Margin.png",
        mtick.PercentFormatter(1)
    ),
    (
        "lucro_liquido_brl",
        "Net Income | LE vs Budget",
        "10_05_Net_Income.png",
        mtick.FuncFormatter(currency_k)
    ),
    (
        "margem_liquida",
        "Net Margin | LE vs Budget",
        "10_06_Net_Margin.png",
        mtick.PercentFormatter(1)
    ),
    (
        "opex_brl",
        "Operating Expenses | LE vs Budget",
        "10_07_OPEX.png",
        mtick.FuncFormatter(currency_k)
    ),
    (
        "caixa_brl",
        "Cash Position | LE vs Budget",
        "10_08_Cash_Position.png",
        mtick.FuncFormatter(currency_m)
    ),
    (
        "fco_brl",
        "Operating Cash Flow | LE vs Budget",
        "10_09_Operating_Cash_Flow.png",
        mtick.FuncFormatter(currency_k)
    ),
    (
        "free_cash_flow_brl",
        "Free Cash Flow | LE vs Budget",
        "10_10_Free_Cash_Flow.png",
        mtick.FuncFormatter(currency_k)
    ),
    (
        "capex_brl",
        "Capital Expenditure | LE vs Budget",
        "10_11_CAPEX_Comparison.png",
        mtick.FuncFormatter(currency_k)
    ),
    (
        "divida_brl",
        "Financial Debt | LE vs Budget",
        "10_12_Financial_Debt.png",
        mtick.FuncFormatter(currency_k)
    ),
    (
        "working_capital_brl",
        "Working Capital | LE vs Budget",
        "10_13_Working_Capital.png",
        mtick.FuncFormatter(currency_k)
    ),
    (
        "clientes_finais",
        "Customer Base | LE vs Budget",
        "10_14_Customer_Base.png",
        None
    ),
    (
        "cac_brl",
        "Customer Acquisition Cost | LE vs Budget",
        "10_15_CAC.png",
        mtick.StrMethodFormatter("R$ {x:,.0f}")
    ),
    (
        "roas",
        "Return on Advertising Spend | LE vs Budget",
        "10_16_ROAS.png",
        mtick.StrMethodFormatter("{x:.1f}x")
    ),
    (
        "churn",
        "Customer Churn | LE vs Budget",
        "10_17_Churn.png",
        mtick.PercentFormatter(1)
    ),
    (
        "cash_conversion_cycle",
        "Cash Conversion Cycle | LE vs Budget",
        "10_18_Cash_Conversion_Cycle.png",
        None
    ),
    (
        "depreciacao_brl",
        "Depreciation | LE vs Budget",
        "10_19_Depreciation.png",
        mtick.FuncFormatter(currency_k)
    ),
    (
        "imobilizado_liquido_brl",
        "Net Fixed Assets | LE vs Budget",
        "10_20_Fixed_Assets.png",
        mtick.FuncFormatter(currency_k)
    )
]

for metric, title, filename, formatter in chart_specs:

    comparison_chart(
        metric,
        title,
        filename,
        formatter
    )

# ============================================================
# 38. PROJECT-BASED CAPEX CHART
# ============================================================

fig, ax = plt.subplots(
    figsize=(15, 7)
)

bottom = np.zeros(12)

for column, label in [
    (
        "maintenance_capex_brl",
        "Maintenance CAPEX"
    ),
    (
        "technology_capex_brl",
        "Technology CAPEX"
    ),
    (
        "growth_capex_brl",
        "Growth CAPEX"
    )
]:

    values = capex_plan[column].to_numpy()

    ax.bar(
        x,
        values,
        bottom=bottom,
        label=label
    )

    bottom += values

ax.set_xticks(x)
ax.set_xticklabels(months)

ax.yaxis.set_major_formatter(
    mtick.FuncFormatter(currency_k)
)

ax.set_title(
    "2027 Project-Based Capital Expenditure Plan",
    fontsize=15,
    fontweight="bold"
)

ax.legend()

finish_chart(
    fig,
    ax,
    "10_21_Project_Based_CAPEX.png"
)

# ============================================================
# 39. CAPEX CATEGORY DISTRIBUTION
# ============================================================

fig, ax = plt.subplots(
    figsize=(9, 7)
)

category_totals = [
    capex_plan["maintenance_capex_brl"].sum(),
    capex_plan["technology_capex_brl"].sum(),
    capex_plan["growth_capex_brl"].sum()
]

if sum(category_totals) > 0:

    ax.pie(
        category_totals,
        labels=[
            "Maintenance",
            "Technology",
            "Growth"
        ],
        autopct="%1.1f%%",
        startangle=90
    )

else:

    ax.text(
        0.5,
        0.5,
        "No CAPEX planned",
        ha="center"
    )

ax.set_title(
    "Annual CAPEX Allocation 2027",
    fontsize=15,
    fontweight="bold"
)

finish_chart(
    fig,
    ax,
    "10_22_CAPEX_Allocation.png"
)

# ============================================================
# 40. DEPRECIATION COMPOSITION
# ============================================================

fig, ax = plt.subplots(
    figsize=(14, 6)
)

ax.bar(
    x,
    monthly_budget["legacy_depreciation_brl"],
    label="Legacy Assets"
)

ax.bar(
    x,
    monthly_budget["new_asset_depreciation_brl"],
    bottom=monthly_budget["legacy_depreciation_brl"],
    label="New Investments"
)

ax.set_xticks(x)
ax.set_xticklabels(months)

ax.yaxis.set_major_formatter(
    mtick.FuncFormatter(currency_k)
)

ax.set_title(
    "Depreciation Schedule | Legacy and New Assets",
    fontsize=15,
    fontweight="bold"
)

ax.legend()

finish_chart(
    fig,
    ax,
    "10_23_Depreciation_Composition.png"
)

# ============================================================
# 41. WORKING CAPITAL TARGETS
# ============================================================

for metric, number in [
    ("dso", 24),
    ("dio", 25),
    ("dpo", 26)
]:

    fig, ax = plt.subplots(
        figsize=(14, 6)
    )

    ax.plot(
        x,
        working_capital_plan[metric],
        marker="o",
        label="Budget Achieved"
    )

    ax.plot(
        x,
        working_capital_plan[f"{metric}_target"],
        linestyle="--",
        label="Management Target"
    )

    ax.set_xticks(x)
    ax.set_xticklabels(months)

    ax.set_ylabel("Days")

    ax.set_title(
        f"{metric.upper()} | Target vs Budget Achieved",
        fontsize=15,
        fontweight="bold"
    )

    ax.legend()

    finish_chart(
        fig,
        ax,
        f"10_{number}_{metric.upper()}_Target.png"
    )

# ============================================================
# 42. WATERFALL CHART ENGINE
# ============================================================

def waterfall_chart(
    df,
    title,
    filename
):

    labels = df["Component"].tolist()

    values = df["Value_BRL"].to_numpy()

    bottoms = []

    heights = []

    running_total = values[0]

    bottoms.append(min(0, values[0]))
    heights.append(abs(values[0]))

    for value in values[1:-1]:

        next_total = running_total + value

        bottoms.append(
            min(running_total, next_total)
        )

        heights.append(abs(value))

        running_total = next_total

    bottoms.append(min(0, values[-1]))
    heights.append(abs(values[-1]))

    fig, ax = plt.subplots(
        figsize=(15, 7)
    )

    bars = ax.bar(
        range(len(values)),
        heights,
        bottom=bottoms
    )

    for index, bar in enumerate(bars):

        ax.text(
            bar.get_x() + bar.get_width() / 2,
            bottoms[index] + heights[index],
            f"{values[index] / 1000:,.0f}K",
            ha="center",
            va="bottom",
            fontsize=9
        )

    ax.set_xticks(range(len(labels)))

    ax.set_xticklabels(
        labels,
        rotation=25,
        ha="right"
    )

    ax.yaxis.set_major_formatter(
        mtick.FuncFormatter(currency_m)
    )

    ax.set_title(
        title,
        fontsize=15,
        fontweight="bold"
    )

    finish_chart(
        fig,
        ax,
        filename
    )


waterfall_chart(
    revenue_bridge,
    "Revenue Growth Bridge | LE 2026 to Budget 2027",
    "10_27_Revenue_Bridge.png"
)

waterfall_chart(
    ebitda_bridge,
    "EBITDA Bridge | LE 2026 to Budget 2027",
    "10_28_EBITDA_Bridge.png"
)

# ============================================================
# 43. CASH FLOW BRIDGE
# ============================================================

cash_bridge = pd.DataFrame({
    "Component": [
        "Opening Cash",
        "Operating Cash Flow",
        "Investing Cash Flow",
        "Financing Cash Flow",
        "Closing Cash"
    ],
    "Value_BRL": [
        bud["caixa_inicial_brl"],
        bud["fco_brl"],
        bud["fci_brl"],
        bud["financing_cash_flow_brl"],
        bud["caixa_final_brl"]
    ]
})

waterfall_chart(
    cash_bridge,
    "Budget 2027 Cash Flow Bridge",
    "10_29_Cash_Flow_Bridge.png"
)

# ============================================================
# 44. INTEGRATED HISTORICAL AND PLANNING CHARTS
# ============================================================

integrated_specs = [
    (
        "receita_liquida_brl",
        "Integrated Net Revenue | ACT - FCST - BUD",
        "10_30_Integrated_Revenue.png",
        currency_k
    ),
    (
        "ebitda_brl",
        "Integrated EBITDA | ACT - FCST - BUD",
        "10_31_Integrated_EBITDA.png",
        currency_k
    ),
    (
        "caixa_brl",
        "Integrated Cash Position | ACT - FCST - BUD",
        "10_32_Integrated_Cash.png",
        currency_m
    ),
    (
        "capex_brl",
        "Integrated CAPEX | ACT - FCST - BUD",
        "10_33_Integrated_CAPEX.png",
        currency_k
    ),
    (
        "lucro_liquido_brl",
        "Integrated Net Income | ACT - FCST - BUD",
        "10_34_Integrated_Net_Income.png",
        currency_k
    )
]

for metric, title, filename, formatter in integrated_specs:

    fig, ax = plt.subplots(
        figsize=(16, 7)
    )

    for scenario in ["ACT", "FCST", "BUD"]:

        subset = combined_master.loc[
            combined_master["cenario"].eq(scenario)
        ]

        if metric == "capex_brl":

            ax.bar(
                subset["mes"],
                subset[metric],
                width=20,
                label=scenario
            )

        else:

            ax.plot(
                subset["mes"],
                subset[metric],
                marker="o",
                markersize=3,
                label=scenario
            )

    ax.axvline(
        pd.Timestamp("2026-09-30"),
        linestyle="--",
        alpha=0.60
    )

    ax.axvline(
        pd.Timestamp("2026-12-31"),
        linestyle="--",
        alpha=0.60
    )

    ax.yaxis.set_major_formatter(
        mtick.FuncFormatter(formatter)
    )

    ax.set_title(
        title,
        fontsize=15,
        fontweight="bold"
    )

    ax.legend()

    fig.autofmt_xdate()

    finish_chart(
        fig,
        ax,
        filename
    )

# ============================================================
# 45. CONSOLE - EXECUTIVE SUMMARY
# ============================================================

print("\n" + "=" * 85)
print("ANNUAL BUDGET 2027 - EXECUTIVE SUMMARY")
print("=" * 85)

print(
    executive_summary.to_string(index=False)
)

# ============================================================
# 46. CONSOLE - MONTHLY BUDGET
# ============================================================

print("\n" + "=" * 85)
print("MONTHLY BUDGET 2027")
print("=" * 85)

print(
    monthly_budget[[
        "mes",
        "receita_liquida_brl",
        "ebitda_brl",
        "lucro_liquido_brl",
        "capex_brl",
        "free_cash_flow_brl",
        "caixa_brl",
        "divida_brl"
    ]].to_string(index=False)
)

# ============================================================
# 47. CONSOLE - ANNUAL COMPARISON
# ============================================================

print("\n" + "=" * 85)
print("BUDGET 2027 VS LATEST ESTIMATE 2026")
print("=" * 85)

print(
    annual_comparison.to_string(index=False)
)

# ============================================================
# 48. CONSOLE - CAPITAL EXPENDITURE PLAN
# ============================================================

print("\n" + "=" * 85)
print("PROJECT-BASED CAPEX PLAN 2027")
print("=" * 85)

print(
    capex_plan[[
        "mes",
        "maintenance_capex_brl",
        "technology_capex_brl",
        "growth_capex_brl",
        "capex_brl"
    ]].to_string(index=False)
)

print("\nAnnual CAPEX:")

print(
    capex_annual.to_string(index=False)
)

# ============================================================
# 49. CONSOLE - ACCOUNTING VALIDATION
# ============================================================

print("\n" + "=" * 85)
print("INDEPENDENT BUDGET VALIDATION")
print("=" * 85)

print(f"Total Controls: {total_controls}")
print(f"Passed Controls: {passed_controls}")
print(f"Failed Controls: {failed_controls}")

print(
    f"Validation Success Rate: "
    f"{divide(passed_controls, total_controls) * 100:.2f}%"
)

# ============================================================
# 50. CONSOLE - MANAGEMENT RISK FLAGS
# ============================================================

print("\n" + "=" * 85)
print("BUDGET MANAGEMENT RISK FLAGS")
print("=" * 85)

if active_risks.empty:

    print("No active management risk flags.")

else:

    print(
        active_risks.to_string(index=False)
    )

# ============================================================
# 51. CONSOLE - GENERATED OUTPUTS
# ============================================================

print("\n" + "=" * 85)
print("GENERATED OUTPUTS")
print("=" * 85)

for path in [
    budget_path,
    assumptions_path,
    capex_path,
    comparison_path,
    master_path,
    master_csv_path,
    validation_path
]:

    print(f"\nFile: {path.name}")
    print(f"Path: {path}")
    print(f"Exists: {path.exists()}")

print(
    f"\nCharts Generated: "
    f"{sum(path.exists() for path in generated_charts)}"
)

print(
    f"Processing Time: "
    f"{time.perf_counter() - start_time:.2f} seconds"
)

# ============================================================
# 52. FINAL STATUS
# ============================================================

print("\n" + "=" * 85)

if failed_controls == 0:

    print("SUCCESS: Annual Budget 2027 generated and validated.")
    print("INTEGRATED THREE-STATEMENT BUDGET COMPLETED.")
    print("PROJECT-BASED CAPEX PLAN IMPLEMENTED.")
    print("51-MONTH FINANCIAL MASTER DATASET GENERATED.")

    if len(active_risks) > 0:

        print(
            "MANAGEMENT RISK FLAGS REQUIRE REVIEW "
            "BEFORE FINAL BUDGET APPROVAL."
        )

    print("READY FOR MODULE 11 - SCENARIO & SENSITIVITY.")

else:

    print("WARNING: Budget validation exceptions detected.")

print("ORIGINAL INPUT FILES MODIFIED: 0")
print("=" * 85)

# ============================================================
# END OF MODULE 10
# FIA CONSULTING TECH
# ============================================================