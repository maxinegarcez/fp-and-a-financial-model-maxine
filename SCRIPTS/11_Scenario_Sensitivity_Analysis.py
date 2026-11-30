# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 14:07:12 2026

@author: maxin
"""

# ============================================================
# FIA CONSULTING TECH
# INTEGRATED FP&A FINANCIAL MODEL
# MODULE 11 - SCENARIO & SENSITIVITY ANALYSIS
# FINANCIAL DECISION MODELING
# ============================================================

from pathlib import Path
import time
import warnings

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

OUTPUT_DIR = BASE_DIR / "OUTPUT"
BUDGET_DIR = OUTPUT_DIR / "BUDGET"
SCENARIO_DIR = OUTPUT_DIR / "SCENARIOS"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"
CHARTS_DIR = OUTPUT_DIR / "CHARTS"

for directory in [
    SCENARIO_DIR,
    VALIDATION_DIR,
    CHARTS_DIR
]:
    directory.mkdir(parents=True, exist_ok=True)

plt.close("all")

plt.rcParams.update({
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "axes.spines.top": False,
    "axes.spines.right": False,
    "font.size": 10,
    "axes.titleweight": "bold",
    "axes.titlesize": 14,
    "legend.frameon": False,
    "figure.max_open_warning": 60
})

print("=" * 90)
print("FIA CONSULTING TECH")
print("MODULE 11 - SCENARIO & SENSITIVITY ANALYSIS")
print("FINANCIAL DECISION MODELING")
print("=" * 90)

# ============================================================
# 02. LOAD VALIDATED MODULE 10
# ============================================================

budget_path = BUDGET_DIR / "10_Annual_Budget_2027.xlsx"

assumptions_path = (
    BUDGET_DIR / "10_Budget_Assumptions.xlsx"
)

validation_path = (
    VALIDATION_DIR / "10_Budget_Validation_Report.xlsx"
)

master_path = (
    BUDGET_DIR / "10_Budget_Master_Dataset.xlsx"
)

for path in [
    budget_path,
    assumptions_path,
    validation_path,
    master_path
]:
    if not path.exists():
        raise FileNotFoundError(path)

budget = pd.read_excel(
    budget_path,
    sheet_name="Monthly_Budget"
)

budget_drivers = pd.read_excel(
    assumptions_path,
    sheet_name="Monthly_Budget_Drivers"
)

latest_estimate = pd.read_excel(
    assumptions_path,
    sheet_name="Latest_Estimate_2026"
)

management_assumptions = pd.read_excel(
    assumptions_path,
    sheet_name="Management_Assumptions"
)

derived_assumptions = pd.read_excel(
    assumptions_path,
    sheet_name="Derived_Assumptions"
)

historical_master = pd.read_excel(
    master_path,
    sheet_name="Monthly_Master"
)

previous_validation = pd.read_excel(
    validation_path,
    sheet_name="Detailed_Validation"
)

if (
    previous_validation.empty
    or not previous_validation["Status"]
    .astype(str)
    .str.upper()
    .str.strip()
    .eq("PASS")
    .all()
):
    raise RuntimeError(
        "Module 10 validation must be completed first."
    )

print("[OK] Module 10 accounting validation confirmed.")

# ============================================================
# 03. STANDARDIZE DATES
# ============================================================

def normalize_dates(df):

    df = df.copy()

    df["mes"] = (
        pd.to_datetime(df["mes"])
        .dt.to_period("M")
        .dt.to_timestamp("M")
    )

    return df.sort_values("mes").reset_index(drop=True)


budget = normalize_dates(budget)

budget_drivers = normalize_dates(budget_drivers)

latest_estimate = normalize_dates(latest_estimate)

historical_master = normalize_dates(historical_master)

expected_dates = pd.date_range(
    "2027-01-31",
    periods=12,
    freq="ME"
)

for name, frame in [
    ("Budget", budget),
    ("Budget Drivers", budget_drivers)
]:

    if not pd.DatetimeIndex(
        frame["mes"]
    ).equals(expected_dates):

        raise ValueError(
            f"Invalid calendar: {name}"
        )

expected_le_dates = pd.date_range(
    "2026-01-31",
    periods=12,
    freq="ME"
)

if not pd.DatetimeIndex(
    latest_estimate["mes"]
).equals(expected_le_dates):

    raise ValueError("Invalid Latest Estimate calendar.")

BASE_ASSUMPTIONS = dict(
    zip(
        management_assumptions["Assumption"],
        management_assumptions["Value"]
    )
)

DERIVED = dict(
    zip(
        derived_assumptions["Assumption"],
        derived_assumptions["Value"]
    )
)

# ============================================================
# 04. FINANCIAL AUXILIARY FUNCTIONS
# ============================================================

def divide(a, b, default=np.nan):

    if not np.isfinite(a):
        return default

    if not np.isfinite(b):
        return default

    if abs(b) < 1e-12:
        return default

    return a / b


def money(value):

    return round(float(value), 2)


def clip_rate(value):

    return float(np.clip(value, 0, 1))


def currency_k(value, position=None):

    return f"R$ {value / 1000:,.0f}K"


def currency_m(value, position=None):

    return f"R$ {value / 1000000:,.2f}M"


def currency_label(value):

    if not np.isfinite(value):
        return "N/A"

    return f"R$ {value:,.2f}"


# ============================================================
# 05. SCENARIO MANAGEMENT ASSUMPTIONS
# ALL PARAMETERS ARE EDITABLE
# ============================================================

SCENARIOS = {

    "Worst Case": {

        "sales_volume_growth": -0.05,
        "average_ticket_growth": 0.01,
        "personnel_cost_growth": 0.09,
        "administrative_inflation": 0.08,
        "new_customer_growth": -0.10,
        "relative_churn_reduction": -0.20,
        "relative_roas_improvement": -0.15,
        "relative_cac_reduction": -0.20,
        "gross_margin_improvement": -0.03,
        "dso_reduction_days": -10,
        "dio_reduction_days": -15,
        "dpo_increase_days": -5,
        "marketing_opex_growth": 0.10,
        "campaign_investment_growth": 0.00,
        "campaign_roi_improvement": -0.15,
        "capex_multiplier": 0.80,
        "interest_multiplier": 1.30
    },

    "Base Case": {

        "sales_volume_growth":
            BASE_ASSUMPTIONS["sales_volume_growth"],

        "average_ticket_growth":
            BASE_ASSUMPTIONS["average_ticket_growth"],

        "personnel_cost_growth":
            BASE_ASSUMPTIONS["personnel_cost_growth"],

        "administrative_inflation":
            BASE_ASSUMPTIONS["administrative_inflation"],

        "new_customer_growth":
            BASE_ASSUMPTIONS["new_customer_growth"],

        "relative_churn_reduction":
            BASE_ASSUMPTIONS["relative_churn_reduction"],

        "relative_roas_improvement":
            BASE_ASSUMPTIONS["relative_roas_improvement"],

        "relative_cac_reduction":
            BASE_ASSUMPTIONS["relative_cac_reduction"],

        "gross_margin_improvement":
            BASE_ASSUMPTIONS["gross_margin_improvement"],

        "dso_reduction_days":
            BASE_ASSUMPTIONS["dso_reduction_days"],

        "dio_reduction_days":
            BASE_ASSUMPTIONS["dio_reduction_days"],

        "dpo_increase_days":
            BASE_ASSUMPTIONS["dpo_increase_days"],

        "marketing_opex_growth":
            BASE_ASSUMPTIONS["marketing_opex_growth"],

        "campaign_investment_growth":
            BASE_ASSUMPTIONS["campaign_investment_growth"],

        "campaign_roi_improvement":
            BASE_ASSUMPTIONS["campaign_roi_improvement"],

        "capex_multiplier": 1.00,
        "interest_multiplier": 1.00
    },

    "Best Case": {

        "sales_volume_growth": 0.25,
        "average_ticket_growth": 0.08,
        "personnel_cost_growth": 0.05,
        "administrative_inflation": 0.03,
        "new_customer_growth": 0.30,
        "relative_churn_reduction": 0.15,
        "relative_roas_improvement": 0.15,
        "relative_cac_reduction": 0.10,
        "gross_margin_improvement": 0.02,
        "dso_reduction_days": 5,
        "dio_reduction_days": 7,
        "dpo_increase_days": 5,
        "marketing_opex_growth": 0.15,
        "campaign_investment_growth": 0.20,
        "campaign_roi_improvement": 0.15,
        "capex_multiplier": 1.30,
        "interest_multiplier": 0.90
    }
}

SCENARIO_ORDER = [
    "Worst Case",
    "Base Case",
    "Best Case"
]

SCENARIO_COLORS = {
    "Worst Case": "#C0392B",
    "Base Case": "#2471A3",
    "Best Case": "#148F77"
}

scenario_assumptions = pd.DataFrame(
    SCENARIOS
).reset_index().rename(
    columns={"index": "Driver"}
)

# ============================================================
# 06. BUILD SCENARIO DRIVERS
# ============================================================

def build_scenario_drivers(scenario_name):

    assumptions = SCENARIOS[scenario_name]

    drivers = budget_drivers.copy()

    if scenario_name == "Base Case":
        return drivers

    records = []

    for index, base in drivers.iterrows():

        reference = latest_estimate.iloc[index]

        row = base.to_dict()

        revenue = reference["receita_liquida_brl"]

        ticket = divide(
            revenue,
            reference["vendas"],
            0
        )

        row["sales_volume"] = max(
            int(round(
                reference["vendas"]
                * (
                    1
                    + assumptions["sales_volume_growth"]
                )
            )),
            0
        )

        row["average_ticket"] = max(
            ticket
            * (
                1
                + assumptions["average_ticket_growth"]
            ),
            0
        )

        row["cogs_rate"] = clip_rate(
            divide(
                abs(reference["cmv_brl"]),
                revenue,
                0
            )
            - assumptions["gross_margin_improvement"]
        )

        row["personnel_cost"] = money(
            abs(reference["pessoal_brl"])
            * (
                1
                + assumptions["personnel_cost_growth"]
            )
        )

        row["administrative_cost"] = money(
            abs(reference["administrativo_brl"])
            * (
                1
                + assumptions["administrative_inflation"]
            )
        )

        row["marketing_opex"] = money(
            abs(reference["marketing_brl"])
            * (
                1
                + assumptions["marketing_opex_growth"]
            )
        )

        row["new_customers"] = max(
            int(round(
                reference["novos"]
                * (
                    1
                    + assumptions["new_customer_growth"]
                )
            )),
            0
        )

        row["churn_rate"] = clip_rate(
            reference["churn"]
            * (
                1
                - assumptions["relative_churn_reduction"]
            )
        )

        row["roas"] = max(
            reference["roas"]
            * (
                1
                + assumptions["relative_roas_improvement"]
            ),
            0
        )

        row["acquisition_cost_per_customer"] = max(
            reference["cac_brl"]
            * (
                1
                - assumptions["relative_cac_reduction"]
            ),
            0
        )

        row["campaign_investment"] = money(
            reference["investimento_campanha_brl"]
            * (
                1
                + assumptions["campaign_investment_growth"]
            )
        )

        row["campaign_roi"] = max(
            reference["roi"]
            * (
                1
                + assumptions["campaign_roi_improvement"]
            ),
            -1
        )

        row["dso_target"] = np.clip(
            reference["dso"]
            - assumptions["dso_reduction_days"],
            0,
            365
        )

        row["dio_target"] = np.clip(
            reference["dio"]
            - assumptions["dio_reduction_days"],
            0,
            365
        )

        row["dpo_target"] = np.clip(
            reference["dpo"]
            + assumptions["dpo_increase_days"],
            0,
            365
        )

        for column in [
            "maintenance_capex_brl",
            "technology_capex_brl",
            "growth_capex_brl"
        ]:

            row[column] = money(
                base[column]
                * assumptions["capex_multiplier"]
            )

        row["capex_brl"] = money(
            row["maintenance_capex_brl"]
            + row["technology_capex_brl"]
            + row["growth_capex_brl"]
        )

        row["monthly_interest_rate"] = (
            base["monthly_interest_rate"]
            * assumptions["interest_multiplier"]
        )

        records.append(row)

    return pd.DataFrame(records)


# ============================================================
# 07. OPENING BALANCES
# ============================================================

opening = {

    "cash":
        money(budget.iloc[0]["caixa_inicial_brl"]),

    "receivables":
        money(budget.iloc[0]["receivables_opening_brl"]),

    "inventory":
        money(budget.iloc[0]["inventory_opening_brl"]),

    "fixed_assets":
        money(budget.iloc[0]["fixed_assets_opening_brl"]),

    "payables":
        money(budget.iloc[0]["payables_opening_brl"]),

    "debt":
        money(budget.iloc[0]["debt_opening_brl"]),

    "equity":
        money(budget.iloc[0]["equity_opening_brl"]),

    "customers":
        int(budget.iloc[0]["clientes_iniciais"])
}

# ============================================================
# 08. INTEGRATED FINANCIAL SIMULATION ENGINE
# ============================================================

def simulate(drivers, scenario_name):

    drivers = normalize_dates(drivers)

    state = opening.copy()

    legacy_remaining = state["fixed_assets"]

    asset_cohorts = []

    records = []

    for _, d in drivers.iterrows():

        date = d["mes"]

        days = date.days_in_month

        previous = state.copy()

        # ----------------------------------------------------
        # REVENUE
        # ----------------------------------------------------

        volume = max(
            int(round(d["sales_volume"])),
            0
        )

        ticket = max(
            float(d["average_ticket"]),
            0
        )

        revenue = money(volume * ticket)

        deduction_rate = float(
            np.clip(
                d["revenue_deduction_rate"],
                0,
                0.95
            )
        )

        gross_revenue = money(
            divide(
                revenue,
                1 - deduction_rate,
                0
            )
        )

        deductions = money(
            gross_revenue - revenue
        )

        # ----------------------------------------------------
        # COSTS AND OPERATING EXPENSES
        # ----------------------------------------------------

        cogs = money(
            revenue * clip_rate(d["cogs_rate"])
        )

        gross_profit = money(
            revenue - cogs
        )

        personnel = money(
            max(d["personnel_cost"], 0)
        )

        administrative = money(
            max(d["administrative_cost"], 0)
        )

        marketing = money(
            max(d["marketing_opex"], 0)
        )

        opex = money(
            personnel + administrative + marketing
        )

        ebitda = money(
            gross_profit - opex
        )

        # ----------------------------------------------------
        # PROJECT-BASED CAPEX
        # ----------------------------------------------------

        maintenance = money(
            max(d["maintenance_capex_brl"], 0)
        )

        technology = money(
            max(d["technology_capex_brl"], 0)
        )

        growth = money(
            max(d["growth_capex_brl"], 0)
        )

        capex = money(
            maintenance + technology + growth
        )

        # ----------------------------------------------------
        # LEGACY ASSET DEPRECIATION
        # ----------------------------------------------------

        legacy_depreciation = money(
            min(
                max(
                    DERIVED["Legacy Monthly Depreciation"],
                    0
                ),
                legacy_remaining
            )
        )

        legacy_remaining = money(
            legacy_remaining - legacy_depreciation
        )

        # ----------------------------------------------------
        # NEW ASSET DEPRECIATION
        # STARTS IN THE MONTH AFTER ACQUISITION
        # ----------------------------------------------------

        new_depreciation = 0.0

        for cohort in asset_cohorts:

            depreciation = money(
                min(
                    cohort["monthly_depreciation"],
                    cohort["remaining"]
                )
            )

            cohort["remaining"] = money(
                cohort["remaining"] - depreciation
            )

            new_depreciation += depreciation

        for acquisition, life in [

            (
                maintenance,
                BASE_ASSUMPTIONS[
                    "maintenance_useful_life_months"
                ]
            ),

            (
                technology,
                BASE_ASSUMPTIONS[
                    "technology_useful_life_months"
                ]
            ),

            (
                growth,
                BASE_ASSUMPTIONS[
                    "growth_useful_life_months"
                ]
            )

        ]:

            if acquisition > 0:

                if life <= 0:
                    raise ValueError("Invalid asset useful life.")

                asset_cohorts.append({

                    "remaining": acquisition,

                    "monthly_depreciation":
                        acquisition / life
                })

        depreciation = money(
            legacy_depreciation
            + new_depreciation
        )

        state["fixed_assets"] = money(
            previous["fixed_assets"]
            + capex
            - depreciation
        )

        ebit = money(
            ebitda - depreciation
        )

        # ----------------------------------------------------
        # DEBT AND INTEREST
        # ----------------------------------------------------

        new_debt = money(
            BASE_ASSUMPTIONS[
                "annual_new_debt_brl"
            ] / 12
        )

        amortization = money(
            min(
                max(d["scheduled_amortization"], 0),
                previous["debt"] + new_debt
            )
        )

        state["debt"] = money(
            previous["debt"]
            + new_debt
            - amortization
        )

        interest = money(
            previous["debt"]
            * max(d["monthly_interest_rate"], 0)
        )

        ebt = money(
            ebit - interest
        )

        tax = money(
            max(ebt, 0)
            * clip_rate(d["effective_tax_rate"])
        )

        net_income = money(
            ebt - tax
        )

        # ----------------------------------------------------
        # ACCOUNTS RECEIVABLE
        # ----------------------------------------------------

        average_ar_target = (
            revenue
            * np.clip(d["dso_target"], 0, 365)
            / days
        )

        state["receivables"] = money(
            np.clip(
                2 * average_ar_target
                - previous["receivables"],
                0,
                previous["receivables"] + revenue
            )
        )

        collections = money(
            previous["receivables"]
            + revenue
            - state["receivables"]
        )

        # ----------------------------------------------------
        # INVENTORY
        # ----------------------------------------------------

        average_inventory_target = (
            cogs
            * np.clip(d["dio_target"], 0, 365)
            / days
        )

        state["inventory"] = money(
            max(
                2 * average_inventory_target
                - previous["inventory"],
                previous["inventory"] - cogs,
                0
            )
        )

        purchases = money(
            cogs
            + state["inventory"]
            - previous["inventory"]
        )

        # ----------------------------------------------------
        # ACCOUNTS PAYABLE
        # ----------------------------------------------------

        average_ap_target = (
            purchases
            * np.clip(d["dpo_target"], 0, 365)
            / days
        )

        state["payables"] = money(
            np.clip(
                2 * average_ap_target
                - previous["payables"],
                0,
                previous["payables"] + purchases
            )
        )

        supplier_payments = money(
            previous["payables"]
            + purchases
            - state["payables"]
        )

        # ----------------------------------------------------
        # CASH FLOW STATEMENT
        # ----------------------------------------------------

        ar_change = money(
            previous["receivables"]
            - state["receivables"]
        )

        inventory_change = money(
            previous["inventory"]
            - state["inventory"]
        )

        ap_change = money(
            state["payables"]
            - previous["payables"]
        )

        operating_cash_flow = money(
            net_income
            + depreciation
            + ar_change
            + inventory_change
            + ap_change
        )

        investing_cash_flow = money(-capex)

        dividends = money(
            BASE_ASSUMPTIONS[
                "annual_dividends_brl"
            ] / 12
        )

        equity_contribution = money(
            BASE_ASSUMPTIONS[
                "annual_equity_contribution_brl"
            ] / 12
        )

        financing_cash_flow = money(
            new_debt
            - amortization
            - dividends
            + equity_contribution
        )

        state["cash"] = money(
            previous["cash"]
            + operating_cash_flow
            + investing_cash_flow
            + financing_cash_flow
        )

        free_cash_flow = money(
            operating_cash_flow - capex
        )

        direct_cash_flow = money(
            collections
            - supplier_payments
            - opex
            - interest
            - tax
        )

        # ----------------------------------------------------
        # BALANCE SHEET
        # ----------------------------------------------------

        state["equity"] = money(
            previous["equity"]
            + net_income
            - dividends
            + equity_contribution
        )

        assets = money(
            state["cash"]
            + state["receivables"]
            + state["inventory"]
            + state["fixed_assets"]
        )

        liabilities_equity = money(
            state["payables"]
            + state["debt"]
            + state["equity"]
        )

        opening_assets = money(
            previous["cash"]
            + previous["receivables"]
            + previous["inventory"]
            + previous["fixed_assets"]
        )

        working_capital = money(
            state["receivables"]
            + state["inventory"]
            - state["payables"]
        )

        # ----------------------------------------------------
        # CUSTOMER AND MARKETING MODEL
        # ----------------------------------------------------

        new_customers = max(
            int(round(d["new_customers"])),
            0
        )

        lost_customers = min(
            int(round(
                previous["customers"]
                * clip_rate(d["churn_rate"])
            )),
            previous["customers"]
        )

        state["customers"] = (
            previous["customers"]
            + new_customers
            - lost_customers
        )

        exposure = previous["customers"]

        frequency = divide(
            volume,
            exposure,
            0
        )

        churn = divide(
            lost_customers,
            exposure,
            0
        )

        lifetime = divide(1, churn)

        media = money(
            revenue * max(d["media_rate"], 0)
        )

        attributed_revenue = money(
            media * max(d["roas"], 0)
        )

        acquisition_cost = money(
            new_customers
            * max(
                d["acquisition_cost_per_customer"],
                0
            )
        )

        campaign_investment = money(
            max(d["campaign_investment"], 0)
        )

        campaign_gain = money(
            campaign_investment
            * d["campaign_roi"]
        )

        cac = divide(
            acquisition_cost,
            new_customers
        )

        roas = divide(
            attributed_revenue,
            media
        )

        roi = divide(
            campaign_gain,
            campaign_investment
        )

        actual_ticket = divide(
            revenue,
            volume
        )

        ltv = (
            ticket
            * frequency
            * lifetime
        )

        # ----------------------------------------------------
        # WORKING CAPITAL KPIS
        # ----------------------------------------------------

        dso = divide(
            (
                previous["receivables"]
                + state["receivables"]
            ) / 2 * days,
            revenue
        )

        dio = divide(
            (
                previous["inventory"]
                + state["inventory"]
            ) / 2 * days,
            cogs
        )

        dpo = divide(
            (
                previous["payables"]
                + state["payables"]
            ) / 2 * days,
            purchases
        )

        # ----------------------------------------------------
        # FINANCIAL RECORD
        # ----------------------------------------------------

        records.append({

            "mes": date,
            "ano": date.year,
            "quarter": str(date.to_period("Q")),
            "cenario": "BUD",
            "Scenario": scenario_name,
            "days_in_period": days,

            "receita_bruta_brl": gross_revenue,
            "deducoes_brl": deductions,
            "receita_liquida_brl": revenue,
            "cmv_brl": cogs,
            "lucro_bruto_brl": gross_profit,

            "pessoal_brl": personnel,
            "administrativo_brl": administrative,
            "marketing_brl": marketing,
            "opex_brl": opex,

            "ebitda_brl": ebitda,
            "depreciacao_brl": depreciation,
            "ebit_brl": ebit,
            "juros_brl": interest,
            "ebt_brl": ebt,
            "ir_cs_brl": tax,
            "lucro_liquido_brl": net_income,

            "caixa_brl": state["cash"],
            "recebiveis_brl": state["receivables"],
            "estoque_brl": state["inventory"],

            "imobilizado_liquido_brl":
                state["fixed_assets"],

            "ativo_brl": assets,
            "fornecedores_brl": state["payables"],
            "divida_brl": state["debt"],

            "patrimonio_liquido_brl":
                state["equity"],

            "passivo_pl_brl": liabilities_equity,

            "total_liabilities_brl":
                state["payables"] + state["debt"],

            "net_debt_brl":
                state["debt"] - state["cash"],

            "working_capital_brl":
                working_capital,

            "caixa_inicial_brl":
                previous["cash"],

            "receivables_opening_brl":
                previous["receivables"],

            "inventory_opening_brl":
                previous["inventory"],

            "fixed_assets_opening_brl":
                previous["fixed_assets"],

            "payables_opening_brl":
                previous["payables"],

            "debt_opening_brl":
                previous["debt"],

            "equity_opening_brl":
                previous["equity"],

            "equity_closing_brl":
                state["equity"],

            "assets_opening_brl":
                opening_assets,

            "dfc_net_income_brl":
                net_income,

            "dfc_depreciation_brl":
                depreciation,

            "variacao_cr_brl": ar_change,
            "variacao_estoque_brl": inventory_change,
            "variacao_cp_brl": ap_change,

            "fco_brl": operating_cash_flow,
            "fci_brl": investing_cash_flow,

            "financing_cash_flow_brl":
                financing_cash_flow,

            "free_cash_flow_brl":
                free_cash_flow,

            "net_cash_movement_brl":
                money(
                    state["cash"]
                    - previous["cash"]
                ),

            "caixa_final_brl": state["cash"],

            "direct_operating_cash_flow_brl":
                direct_cash_flow,

            "capex_brl": capex,
            "maintenance_capex_brl": maintenance,
            "technology_capex_brl": technology,
            "growth_capex_brl": growth,

            "legacy_depreciation_brl":
                legacy_depreciation,

            "new_asset_depreciation_brl":
                money(new_depreciation),

            "compras_brl": purchases,
            "recebimentos_brl": collections,

            "pagamentos_fornecedores_brl":
                supplier_payments,

            "captacao_brl": new_debt,
            "amortizacao_brl": amortization,
            "dividends_brl": dividends,

            "equity_contribution_brl":
                equity_contribution,

            "vendas": volume,
            "novos": new_customers,
            "perdidos": lost_customers,

            "clientes_iniciais":
                previous["customers"],

            "clientes_finais":
                state["customers"],

            "customer_exposure": exposure,

            "frequency_weighted":
                frequency * exposure,

            "frequencia_mensal": frequency,
            "ticket_medio_brl": actual_ticket,
            "churn": churn,

            "customer_retention_rate":
                1 - churn,

            "customer_base_growth":
                divide(
                    state["customers"] - exposure,
                    exposure
                ),

            "customer_lifetime_months": lifetime,

            "revenue_per_customer_brl":
                divide(
                    revenue,
                    (
                        exposure
                        + state["customers"]
                    ) / 2
                ),

            "midia_brl": media,

            "receita_atribuida_brl":
                attributed_revenue,

            "custo_aquisicao_brl":
                acquisition_cost,

            "investimento_campanha_brl":
                campaign_investment,

            "ganho_liquido_brl":
                campaign_gain,

            "cac_brl": cac,
            "roas": roas,
            "roi": roi,
            "ltv_receita_brl": ltv,
            "ltv_to_cac": divide(ltv, cac),

            "gross_margin":
                divide(gross_profit, revenue),

            "ebitda_margin":
                divide(ebitda, revenue),

            "ebit_margin":
                divide(ebit, revenue),

            "margem_liquida":
                divide(net_income, revenue),

            "roe":
                divide(
                    net_income,
                    (
                        previous["equity"]
                        + state["equity"]
                    ) / 2
                ),

            "roa":
                divide(
                    net_income,
                    (
                        opening_assets
                        + assets
                    ) / 2
                ),

            "dso": dso,
            "dio": dio,
            "dpo": dpo,

            "cash_conversion_cycle":
                dso + dio - dpo,

            "capex_to_revenue":
                divide(capex, revenue),

            "free_cash_flow_margin":
                divide(free_cash_flow, revenue),

            "cash_conversion_ratio":
                divide(operating_cash_flow, ebitda),

            "interest_coverage":
                divide(ebit, interest),

            "debt_to_equity":
                divide(
                    state["debt"],
                    state["equity"]
                ),

            "equity_ratio":
                divide(
                    state["equity"],
                    assets
                ),

            "dso_target": d["dso_target"],
            "dio_target": d["dio_target"],
            "dpo_target": d["dpo_target"]

        })

    return pd.DataFrame(records)


# ============================================================
# 09. EXECUTE THREE SCENARIOS
# ============================================================

scenario_drivers = {}

scenario_results = {}

for scenario in SCENARIO_ORDER:

    scenario_drivers[scenario] = (
        build_scenario_drivers(scenario)
    )

    scenario_results[scenario] = simulate(
        scenario_drivers[scenario],
        scenario
    )

    print(f"[OK] Scenario generated: {scenario}")

monthly_scenarios = pd.concat(
    scenario_results.values(),
    ignore_index=True
)

all_scenario_drivers = pd.concat([

    frame.assign(Scenario=name)

    for name, frame in scenario_drivers.items()

], ignore_index=True)

# ============================================================
# 10. PERIOD AGGREGATION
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
    "ebt_brl",
    "ir_cs_brl",
    "lucro_liquido_brl",
    "fco_brl",
    "fci_brl",
    "financing_cash_flow_brl",
    "free_cash_flow_brl",
    "net_cash_movement_brl",
    "capex_brl",
    "maintenance_capex_brl",
    "technology_capex_brl",
    "growth_capex_brl",
    "compras_brl",
    "recebimentos_brl",
    "pagamentos_fornecedores_brl",
    "captacao_brl",
    "amortizacao_brl",
    "dividends_brl",
    "equity_contribution_brl",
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
    "variacao_cr_brl",
    "variacao_estoque_brl",
    "variacao_cp_brl"
]

STOCK_COLUMNS = [

    "caixa_brl",
    "caixa_final_brl",
    "recebiveis_brl",
    "estoque_brl",
    "imobilizado_liquido_brl",
    "ativo_brl",
    "fornecedores_brl",
    "divida_brl",
    "patrimonio_liquido_brl",
    "passivo_pl_brl",
    "working_capital_brl",
    "net_debt_brl",
    "clientes_finais"
]

OPENING_COLUMNS = [

    "caixa_inicial_brl",
    "equity_opening_brl",
    "assets_opening_brl",
    "receivables_opening_brl",
    "inventory_opening_brl",
    "payables_opening_brl",
    "fixed_assets_opening_brl",
    "debt_opening_brl",
    "clientes_iniciais"
]


def aggregate(df, period="FY2027"):

    df = df.sort_values("mes")

    result = {

        "Scenario": df["Scenario"].iloc[0],
        "Period": period,
        "months_included": len(df),
        "days_in_period":
            int(df["mes"].dt.days_in_month.sum())
    }

    for column in FLOW_COLUMNS:

        result[column] = df[column].sum(
            min_count=len(df)
        )

    for column in STOCK_COLUMNS:

        result[column] = df[column].iloc[-1]

    for column in OPENING_COLUMNS:

        result[column] = df[column].iloc[0]

    revenue = result["receita_liquida_brl"]

    ebitda = result["ebitda_brl"]

    net_income = result["lucro_liquido_brl"]

    days = result["days_in_period"]

    result["gross_margin"] = divide(
        result["lucro_bruto_brl"],
        revenue
    )

    result["ebitda_margin"] = divide(
        ebitda,
        revenue
    )

    result["ebit_margin"] = divide(
        result["ebit_brl"],
        revenue
    )

    result["margem_liquida"] = divide(
        net_income,
        revenue
    )

    result["roe"] = divide(
        net_income,
        (
            result["equity_opening_brl"]
            + result["patrimonio_liquido_brl"]
        ) / 2
    )

    result["roa"] = divide(
        net_income,
        (
            result["assets_opening_brl"]
            + result["ativo_brl"]
        ) / 2
    )

    result["dso"] = divide(
        (
            result["receivables_opening_brl"]
            + result["recebiveis_brl"]
        ) / 2 * days,
        revenue
    )

    result["dio"] = divide(
        (
            result["inventory_opening_brl"]
            + result["estoque_brl"]
        ) / 2 * days,
        result["cmv_brl"]
    )

    result["dpo"] = divide(
        (
            result["payables_opening_brl"]
            + result["fornecedores_brl"]
        ) / 2 * days,
        result["compras_brl"]
    )

    result["cash_conversion_cycle"] = (
        result["dso"]
        + result["dio"]
        - result["dpo"]
    )

    result["ticket_medio_brl"] = divide(
        revenue,
        result["vendas"]
    )

    result["churn"] = divide(
        result["perdidos"],
        result["customer_exposure"]
    )

    result["frequencia_mensal"] = divide(
        result["frequency_weighted"],
        result["customer_exposure"]
    )

    result["cac_brl"] = divide(
        result["custo_aquisicao_brl"],
        result["novos"]
    )

    result["roas"] = divide(
        result["receita_atribuida_brl"],
        result["midia_brl"]
    )

    result["roi"] = divide(
        result["ganho_liquido_brl"],
        result["investimento_campanha_brl"]
    )

    result["customer_lifetime_months"] = divide(
        1,
        result["churn"]
    )

    result["ltv_receita_brl"] = (
        result["ticket_medio_brl"]
        * result["frequencia_mensal"]
        * result["customer_lifetime_months"]
    )

    result["ltv_to_cac"] = divide(
        result["ltv_receita_brl"],
        result["cac_brl"]
    )

    result["capex_to_revenue"] = divide(
        result["capex_brl"],
        revenue
    )

    result["free_cash_flow_margin"] = divide(
        result["free_cash_flow_brl"],
        revenue
    )

    result["cash_conversion_ratio"] = divide(
        result["fco_brl"],
        ebitda
    )

    result["interest_coverage"] = divide(
        result["ebit_brl"],
        result["juros_brl"]
    )

    result["minimum_cash_brl"] = min(
        df["caixa_inicial_brl"].iloc[0],
        df["caixa_brl"].min()
    )

    result["negative_cash_months"] = int(
        df["caixa_brl"].lt(0).sum()
    )

    result["funding_gap_brl"] = max(
        -result["minimum_cash_brl"],
        0
    )

    return result


annual_scenarios = pd.DataFrame([

    aggregate(frame)

    for frame in scenario_results.values()
])

quarterly_scenarios = pd.DataFrame([

    aggregate(group, quarter)

    for scenario, frame in scenario_results.items()

    for quarter, group in frame.groupby("quarter")
])

base_annual = annual_scenarios.loc[
    annual_scenarios["Scenario"].eq("Base Case")
].iloc[0]

# ============================================================
# 11. INDEPENDENT VALIDATION ENGINE
# ============================================================

validation_records = []


def check(
    scenario,
    period,
    control,
    observed,
    expected,
    tolerance=0.05
):

    difference = observed - expected

    passed = (
        np.isfinite(observed)
        and np.isfinite(expected)
        and abs(difference) <= tolerance
    )

    validation_records.append({

        "Scenario": scenario,
        "Period": period,
        "Control": control,
        "Observed": observed,
        "Expected": expected,
        "Difference": difference,
        "Tolerance": tolerance,
        "Status": "PASS" if passed else "FAIL"
    })


def validate_simulation(df, name):

    for index, r in df.iterrows():

        period = r["mes"].strftime("%Y-%m")

        equations = [

            (
                "Gross to Net Revenue",
                r["receita_liquida_brl"],
                r["receita_bruta_brl"]
                - r["deducoes_brl"]
            ),

            (
                "Gross Profit",
                r["lucro_bruto_brl"],
                r["receita_liquida_brl"]
                - r["cmv_brl"]
            ),

            (
                "OPEX",
                r["opex_brl"],
                r["pessoal_brl"]
                + r["administrativo_brl"]
                + r["marketing_brl"]
            ),

            (
                "EBITDA",
                r["ebitda_brl"],
                r["lucro_bruto_brl"]
                - r["opex_brl"]
            ),

            (
                "EBIT",
                r["ebit_brl"],
                r["ebitda_brl"]
                - r["depreciacao_brl"]
            ),

            (
                "Net Income",
                r["lucro_liquido_brl"],
                r["ebit_brl"]
                - r["juros_brl"]
                - r["ir_cs_brl"]
            ),

            (
                "Balance Sheet",
                r["ativo_brl"],
                r["passivo_pl_brl"]
            ),

            (
                "Total Assets",
                r["ativo_brl"],
                r["caixa_brl"]
                + r["recebiveis_brl"]
                + r["estoque_brl"]
                + r["imobilizado_liquido_brl"]
            ),

            (
                "Liabilities and Equity",
                r["passivo_pl_brl"],
                r["fornecedores_brl"]
                + r["divida_brl"]
                + r["patrimonio_liquido_brl"]
            ),

            (
                "Accounts Receivable",
                r["recebiveis_brl"],
                r["receivables_opening_brl"]
                + r["receita_liquida_brl"]
                - r["recebimentos_brl"]
            ),

            (
                "Inventory",
                r["estoque_brl"],
                r["inventory_opening_brl"]
                + r["compras_brl"]
                - r["cmv_brl"]
            ),

            (
                "Accounts Payable",
                r["fornecedores_brl"],
                r["payables_opening_brl"]
                + r["compras_brl"]
                - r["pagamentos_fornecedores_brl"]
            ),

            (
                "Fixed Assets",
                r["imobilizado_liquido_brl"],
                r["fixed_assets_opening_brl"]
                + r["capex_brl"]
                - r["depreciacao_brl"]
            ),

            (
                "Financial Debt",
                r["divida_brl"],
                r["debt_opening_brl"]
                + r["captacao_brl"]
                - r["amortizacao_brl"]
            ),

            (
                "Equity Rollforward",
                r["patrimonio_liquido_brl"],
                r["equity_opening_brl"]
                + r["lucro_liquido_brl"]
                - r["dividends_brl"]
                + r["equity_contribution_brl"]
            ),

            (
                "Operating Cash Flow",
                r["fco_brl"],
                r["lucro_liquido_brl"]
                + r["depreciacao_brl"]
                + r["variacao_cr_brl"]
                + r["variacao_estoque_brl"]
                + r["variacao_cp_brl"]
            ),

            (
                "Direct vs Indirect Cash Flow",
                r["fco_brl"],
                r["direct_operating_cash_flow_brl"]
            ),

            (
                "Investing Cash Flow",
                r["fci_brl"],
                -r["capex_brl"]
            ),

            (
                "Financing Cash Flow",
                r["financing_cash_flow_brl"],
                r["captacao_brl"]
                - r["amortizacao_brl"]
                - r["dividends_brl"]
                + r["equity_contribution_brl"]
            ),

            (
                "Cash Flow Closing Balance",
                r["caixa_final_brl"],
                r["caixa_inicial_brl"]
                + r["fco_brl"]
                + r["fci_brl"]
                + r["financing_cash_flow_brl"]
            ),

            (
                "Cash Flow vs Balance Sheet",
                r["caixa_final_brl"],
                r["caixa_brl"]
            ),

            (
                "Free Cash Flow",
                r["free_cash_flow_brl"],
                r["fco_brl"] - r["capex_brl"]
            ),

            (
                "Customer Rollforward",
                r["clientes_finais"],
                r["clientes_iniciais"]
                + r["novos"]
                - r["perdidos"]
            ),

            (
                "CAPEX Categories",
                r["capex_brl"],
                r["maintenance_capex_brl"]
                + r["technology_capex_brl"]
                + r["growth_capex_brl"]
            )
        ]

        for control, observed, expected in equations:

            check(
                name,
                period,
                control,
                observed,
                expected
            )

        continuity = [

            (
                "caixa_inicial_brl",
                "caixa_brl",
                "cash"
            ),

            (
                "receivables_opening_brl",
                "recebiveis_brl",
                "receivables"
            ),

            (
                "inventory_opening_brl",
                "estoque_brl",
                "inventory"
            ),

            (
                "fixed_assets_opening_brl",
                "imobilizado_liquido_brl",
                "fixed_assets"
            ),

            (
                "payables_opening_brl",
                "fornecedores_brl",
                "payables"
            ),

            (
                "debt_opening_brl",
                "divida_brl",
                "debt"
            ),

            (
                "equity_opening_brl",
                "patrimonio_liquido_brl",
                "equity"
            ),

            (
                "clientes_iniciais",
                "clientes_finais",
                "customers"
            )
        ]

        for current, previous, opening_key in continuity:

            expected = (
                df.iloc[index - 1][previous]
                if index > 0
                else opening[opening_key]
            )

            check(
                name,
                period,
                f"Continuity - {current}",
                r[current],
                expected
            )


for scenario, frame in scenario_results.items():

    validate_simulation(
        frame,
        scenario
    )

# ============================================================
# 12. BASE CASE RECONCILIATION AGAINST MODULE 10
# ============================================================

base_case = scenario_results["Base Case"]

base_reconciliation = []

common_numeric_columns = [

    column for column in base_case.columns

    if column in budget.columns

    and pd.api.types.is_numeric_dtype(
        base_case[column]
    )

    and pd.api.types.is_numeric_dtype(
        budget[column]
    )
]

for column in common_numeric_columns:

    for index in range(12):

        observed = base_case.iloc[index][column]

        expected = budget.iloc[index][column]

        period = base_case.iloc[index]["mes"].strftime(
            "%Y-%m"
        )

        if pd.isna(observed) and pd.isna(expected):
            continue

        tolerance = (
            0.05
            if column.endswith("_brl")
            else 1e-7
        )

        check(
            "Base Case",
            period,
            f"Module 10 Reconciliation - {column}",
            observed,
            expected,
            tolerance
        )

        base_reconciliation.append({

            "Period": period,
            "Metric": column,
            "Module_10": expected,
            "Module_11": observed,
            "Difference": observed - expected
        })

base_reconciliation = pd.DataFrame(
    base_reconciliation
)

print("[OK] Base Case reconciliation calculated.")

# ============================================================
# 13. BREAK-EVEN ANALYSIS CONFIGURATION
# ============================================================

# IMPORTANT:
# COGS is treated as variable.
# Personnel and administrative expenses are fixed.
# Marketing OPEX is fixed by default.
#
# Change this parameter to classify a portion
# of marketing OPEX as variable.

VARIABLE_MARKETING_SHARE = 0.00

if not 0 <= VARIABLE_MARKETING_SHARE <= 1:

    raise ValueError(
        "VARIABLE_MARKETING_SHARE must be between 0 and 1."
    )

# ============================================================
# 14. BREAK-EVEN CALCULATION ENGINE
# ============================================================

def calculate_break_even(row, period):

    revenue = row["receita_liquida_brl"]

    volume = row["vendas"]

    ticket = divide(
        revenue,
        volume
    )

    variable_marketing = (
        row["marketing_brl"]
        * VARIABLE_MARKETING_SHARE
    )

    variable_cost = (
        row["cmv_brl"]
        + variable_marketing
    )

    fixed_opex = (
        row["opex_brl"]
        - variable_marketing
    )

    contribution = revenue - variable_cost

    contribution_margin = divide(
        contribution,
        revenue
    )

    variable_cost_per_order = divide(
        variable_cost,
        volume
    )

    contribution_per_order = divide(
        contribution,
        volume
    )

    depreciation = row["depreciacao_brl"]

    interest = row["juros_brl"]

    fixed_cost_levels = {

        "EBITDA": fixed_opex,

        "EBIT": fixed_opex + depreciation,

        "EBT": fixed_opex + depreciation + interest
    }

    results = []

    for level, fixed_cost in fixed_cost_levels.items():

        if (
            np.isfinite(contribution_margin)
            and contribution_margin > 0
            and contribution_per_order > 0
        ):

            break_even_revenue = (
                fixed_cost / contribution_margin
            )

            break_even_orders_exact = (
                fixed_cost / contribution_per_order
            )

            break_even_orders = int(
                np.ceil(break_even_orders_exact)
            )

            margin_of_safety = (
                revenue - break_even_revenue
            )

            margin_of_safety_pct = divide(
                margin_of_safety,
                revenue
            )

            status = (
                "ABOVE BREAK-EVEN"
                if margin_of_safety >= 0
                else "BELOW BREAK-EVEN"
            )

        else:

            break_even_revenue = np.nan

            break_even_orders_exact = np.nan

            break_even_orders = np.nan

            margin_of_safety = np.nan

            margin_of_safety_pct = np.nan

            status = "NO FINITE BREAK-EVEN"

        profit_metric = {

            "EBITDA": row["ebitda_brl"],

            "EBIT": row["ebit_brl"],

            "EBT": row["ebt_brl"]

        }[level]

        results.append({

            "Scenario": row["Scenario"],
            "Period": period,
            "Break_Even_Type": level,

            "Revenue_BRL": revenue,
            "Sales_Orders": volume,
            "Average_Ticket_BRL": ticket,

            "Variable_Cost_BRL": variable_cost,

            "Variable_Cost_Per_Order_BRL":
                variable_cost_per_order,

            "Fixed_Cost_BRL": fixed_cost,

            "Contribution_Margin_BRL":
                contribution,

            "Contribution_Margin_Pct":
                contribution_margin,

            "Contribution_Per_Order_BRL":
                contribution_per_order,

            "Break_Even_Revenue_BRL":
                break_even_revenue,

            "Break_Even_Orders_Exact":
                break_even_orders_exact,

            "Break_Even_Orders":
                break_even_orders,

            "Margin_of_Safety_BRL":
                margin_of_safety,

            "Margin_of_Safety_Pct":
                margin_of_safety_pct,

            "Profit_BRL": profit_metric,

            "Operating_Leverage":
                divide(
                    contribution,
                    row["ebit_brl"]
                ),

            "Status": status
        })

    return results


break_even_monthly_records = []

for _, row in monthly_scenarios.iterrows():

    break_even_monthly_records.extend(

        calculate_break_even(
            row,
            row["mes"].strftime("%Y-%m")
        )
    )

break_even_monthly = pd.DataFrame(
    break_even_monthly_records
)

break_even_annual_records = []

for _, row in annual_scenarios.iterrows():

    break_even_annual_records.extend(

        calculate_break_even(
            row,
            "FY2027"
        )
    )

break_even_annual = pd.DataFrame(
    break_even_annual_records
)

break_even_quarterly_records = []

for _, row in quarterly_scenarios.iterrows():

    break_even_quarterly_records.extend(

        calculate_break_even(
            row,
            row["Period"]
        )
    )

break_even_quarterly = pd.DataFrame(
    break_even_quarterly_records
)

# ============================================================
# 15. BREAK-EVEN VALIDATION
# ============================================================

for _, row in pd.concat([

    break_even_monthly,
    break_even_quarterly,
    break_even_annual

], ignore_index=True).iterrows():

    be_revenue = row["Break_Even_Revenue_BRL"]

    if np.isfinite(be_revenue):

        profit_at_break_even = (
            be_revenue
            * row["Contribution_Margin_Pct"]
            - row["Fixed_Cost_BRL"]
        )

        check(
            row["Scenario"],
            row["Period"],
            f"Break-Even Zero Profit - "
            f"{row['Break_Even_Type']}",
            profit_at_break_even,
            0
        )

        check(
            row["Scenario"],
            row["Period"],
            f"Contribution Reconciliation - "
            f"{row['Break_Even_Type']}",
            row["Contribution_Margin_BRL"]
            - row["Fixed_Cost_BRL"],
            row["Profit_BRL"]
        )

        whole_orders_profit = (

            row["Break_Even_Orders"]
            * row["Contribution_Per_Order_BRL"]

            - row["Fixed_Cost_BRL"]
        )

        check(
            row["Scenario"],
            row["Period"],
            "Whole Order Break-Even",
            float(whole_orders_profit >= -0.05),
            1,
            0
        )

print("[OK] Monthly, quarterly and annual break-even calculated.")

# ============================================================
# 16. ONE-WAY SENSITIVITY CONFIGURATION
# ============================================================

SENSITIVITY_RANGES = {

    "Sales Volume":
        [-0.20, -0.10, 0, 0.10, 0.20],

    "Average Ticket":
        [-0.20, -0.10, 0, 0.10, 0.20],

    "COGS Rate":
        [-0.20, -0.10, 0, 0.10, 0.20],

    "OPEX":
        [-0.20, -0.10, 0, 0.10, 0.20],

    "CAPEX":
        [-0.30, -0.15, 0, 0.15, 0.30],

    "CAC":
        [-0.20, -0.10, 0, 0.10, 0.20],

    "Churn":
        [-0.20, -0.10, 0, 0.10, 0.20],

    "DSO":
        [-10, -5, 0, 5, 10],

    "DIO":
        [-10, -5, 0, 5, 10],

    "DPO":
        [-10, -5, 0, 5, 10],

    "Interest Rate":
        [-0.30, -0.15, 0, 0.15, 0.30]
}

# ============================================================
# 17. DRIVER SHOCK ENGINE
# ============================================================

def apply_shock(drivers, driver, shock):

    df = drivers.copy()

    multiplier = 1 + shock

    mapping = {

        "Sales Volume": "sales_volume",

        "Average Ticket": "average_ticket",

        "COGS Rate": "cogs_rate",

        "CAC": "acquisition_cost_per_customer",

        "Churn": "churn_rate",

        "Interest Rate": "monthly_interest_rate"
    }

    if driver in mapping:

        column = mapping[driver]

        df[column] = (
            df[column] * multiplier
        ).clip(lower=0)

        if driver in ["COGS Rate", "Churn"]:

            df[column] = df[column].clip(
                upper=1
            )

    elif driver == "OPEX":

        for column in [

            "personnel_cost",
            "administrative_cost",
            "marketing_opex"

        ]:

            df[column] = (
                df[column] * multiplier
            ).clip(lower=0)

    elif driver == "CAPEX":

        for column in [

            "maintenance_capex_brl",
            "technology_capex_brl",
            "growth_capex_brl"

        ]:

            df[column] = (
                df[column] * multiplier
            ).clip(lower=0)

        df["capex_brl"] = df[[

            "maintenance_capex_brl",
            "technology_capex_brl",
            "growth_capex_brl"

        ]].sum(axis=1)

    elif driver in ["DSO", "DIO", "DPO"]:

        column = f"{driver.lower()}_target"

        df[column] = (
            df[column] + shock
        ).clip(0, 365)

    else:

        raise ValueError(
            f"Unknown sensitivity driver: {driver}"
        )

    return df


# ============================================================
# 18. ONE-WAY SENSITIVITY SIMULATIONS
# ============================================================

sensitivity_records = []

base_drivers = scenario_drivers["Base Case"]

SENSITIVITY_METRICS = [

    "receita_liquida_brl",
    "ebitda_brl",
    "ebit_brl",
    "lucro_liquido_brl",
    "caixa_brl",
    "free_cash_flow_brl",
    "working_capital_brl",
    "capex_brl",
    "cac_brl",
    "churn",
    "clientes_finais",
    "ltv_receita_brl",
    "minimum_cash_brl",
    "funding_gap_brl"
]

for driver, shocks in SENSITIVITY_RANGES.items():

    for shock in shocks:

        modified = apply_shock(
            base_drivers,
            driver,
            shock
        )

        simulation_name = (
            f"Sensitivity | {driver} | {shock:+g}"
        )

        result = simulate(
            modified,
            simulation_name
        )

        validate_simulation(
            result,
            simulation_name
        )

        annual = aggregate(result)

        record = {

            "Driver": driver,

            "Shock": shock,

            "Shock_Unit": (
                "DAYS"
                if driver in ["DSO", "DIO", "DPO"]
                else "RELATIVE"
            )
        }

        for metric in SENSITIVITY_METRICS:

            record[metric] = annual[metric]

            record[f"Delta_{metric}"] = (
                annual[metric]
                - base_annual[metric]
            )

            if shock == 0:

                if (
                    pd.isna(annual[metric])
                    and pd.isna(base_annual[metric])
                ):
                    continue

                check(
                    simulation_name,
                    "FY2027",
                    f"Zero Shock - {metric}",
                    annual[metric],
                    base_annual[metric],
                    0.05 if metric.endswith("_brl") else 1e-7
                )

        sensitivity_records.append(record)

sensitivity = pd.DataFrame(
    sensitivity_records
)

print(
    f"[OK] One-way sensitivity simulations: "
    f"{len(sensitivity)}"
)

# ============================================================
# 19. TWO-WAY SENSITIVITY ANALYSIS
# ============================================================

PRICE_VOLUME_GRID = [
    -0.20, -0.15, -0.10, -0.05,
    0,
    0.05, 0.10, 0.15, 0.20
]

WORKING_CAPITAL_GRID = [
    -10, -5, 0, 5, 10
]

price_volume_records = []

for volume_shock in PRICE_VOLUME_GRID:

    for ticket_shock in PRICE_VOLUME_GRID:

        modified = apply_shock(
            base_drivers,
            "Sales Volume",
            volume_shock
        )

        modified = apply_shock(
            modified,
            "Average Ticket",
            ticket_shock
        )

        name = (
            f"Price Volume | "
            f"{volume_shock:+.2f} | "
            f"{ticket_shock:+.2f}"
        )

        result = simulate(
            modified,
            name
        )

        validate_simulation(
            result,
            name
        )

        annual = aggregate(result)

        price_volume_records.append({

            "Volume_Shock": volume_shock,

            "Ticket_Shock": ticket_shock,

            "Revenue_BRL":
                annual["receita_liquida_brl"],

            "EBITDA_BRL":
                annual["ebitda_brl"],

            "Net_Income_BRL":
                annual["lucro_liquido_brl"],

            "Closing_Cash_BRL":
                annual["caixa_brl"]
        })

price_volume = pd.DataFrame(
    price_volume_records
)

working_capital_records = []

for dso_shock in WORKING_CAPITAL_GRID:

    for dpo_shock in WORKING_CAPITAL_GRID:

        modified = apply_shock(
            base_drivers,
            "DSO",
            dso_shock
        )

        modified = apply_shock(
            modified,
            "DPO",
            dpo_shock
        )

        name = (
            f"Working Capital | "
            f"{dso_shock:+g} | "
            f"{dpo_shock:+g}"
        )

        result = simulate(
            modified,
            name
        )

        validate_simulation(
            result,
            name
        )

        annual = aggregate(result)

        working_capital_records.append({

            "DSO_Shock": dso_shock,

            "DPO_Shock": dpo_shock,

            "Closing_Cash_BRL":
                annual["caixa_brl"],

            "Working_Capital_BRL":
                annual["working_capital_brl"],

            "Free_Cash_Flow_BRL":
                annual["free_cash_flow_brl"],

            "Funding_Gap_BRL":
                annual["funding_gap_brl"]
        })

working_capital_sensitivity = pd.DataFrame(
    working_capital_records
)

print(
    "[OK] Two-way sensitivity simulations: "
    f"{len(price_volume) + len(working_capital_sensitivity)}"
)

# ============================================================
# 20. TORNADO ANALYSIS
# ============================================================

tornado_records = []

for metric in [

    "ebitda_brl",
    "lucro_liquido_brl",
    "caixa_brl",
    "free_cash_flow_brl"

]:

    for driver, group in sensitivity.groupby("Driver"):

        low_shock = group.loc[
            group["Shock"].idxmin()
        ]

        high_shock = group.loc[
            group["Shock"].idxmax()
        ]

        low_impact = (
            low_shock[metric]
            - base_annual[metric]
        )

        high_impact = (
            high_shock[metric]
            - base_annual[metric]
        )

        tornado_records.append({

            "Metric": metric,
            "Driver": driver,

            "Low_Shock": low_shock["Shock"],
            "High_Shock": high_shock["Shock"],

            "Low_Shock_Impact_BRL": low_impact,

            "High_Shock_Impact_BRL": high_impact,

            "Impact_Range_BRL":
                abs(high_impact - low_impact),

            "Maximum_Absolute_Impact_BRL":
                max(
                    abs(low_impact),
                    abs(high_impact)
                )
        })

tornado = pd.DataFrame(
    tornado_records
)

# ============================================================
# 21. LIQUIDITY STRESS TEST
# ============================================================

# Additional editable management assumption.
# Minimum liquidity reserve is illustrative.

MINIMUM_CASH_RESERVE_BRL = 500000

STRESS_TESTS = {

    "Base Case": [],

    "Revenue Shock": [

        ("Sales Volume", -0.30),
        ("Average Ticket", -0.10)
    ],

    "Cost Inflation": [

        ("COGS Rate", 0.20),
        ("OPEX", 0.20)
    ],

    "Working Capital Shock": [

        ("DSO", 30),
        ("DIO", 30),
        ("DPO", -15)
    ],

    "Investment Shock": [

        ("CAPEX", 1.00)
    ],

    "Combined Severe Stress": [

        ("Sales Volume", -0.35),
        ("Average Ticket", -0.15),
        ("COGS Rate", 0.25),
        ("OPEX", 0.15),
        ("DSO", 30),
        ("DIO", 30),
        ("DPO", -15),
        ("CAPEX", 0.50),
        ("Interest Rate", 0.50)
    ]
}

stress_monthly_frames = []

stress_annual_records = []

for name, shocks in STRESS_TESTS.items():

    modified = base_drivers.copy()

    for driver, shock in shocks:

        modified = apply_shock(
            modified,
            driver,
            shock
        )

    result = simulate(
        modified,
        f"Stress | {name}"
    )

    validate_simulation(
        result,
        f"Stress | {name}"
    )

    result["Stress_Test"] = name

    result["Minimum_Cash_Reserve_BRL"] = (
        MINIMUM_CASH_RESERVE_BRL
    )

    result["Cash_Reserve_Gap_BRL"] = (

        MINIMUM_CASH_RESERVE_BRL

        - result["caixa_brl"]

    ).clip(lower=0)

    result["Funding_Gap_BRL"] = (
        -result["caixa_brl"]
    ).clip(lower=0)

    stress_monthly_frames.append(result)

    annual = aggregate(result)

    annual["Stress_Test"] = name

    annual["Reserve_Gap_BRL"] = max(

        MINIMUM_CASH_RESERVE_BRL

        - annual["minimum_cash_brl"],

        0
    )

    annual["Months_Below_Reserve"] = int(

        result["caixa_brl"]

        .lt(MINIMUM_CASH_RESERVE_BRL)

        .sum()
    )

    annual["Liquidity_Status"] = (

        "FUNDING REQUIRED"

        if annual["funding_gap_brl"] > 0

        else "BELOW RESERVE"

        if annual["Reserve_Gap_BRL"] > 0

        else "ADEQUATE"
    )

    stress_annual_records.append(annual)

stress_monthly = pd.concat(
    stress_monthly_frames,
    ignore_index=True
)

stress_annual = pd.DataFrame(
    stress_annual_records
)

print("[OK] Liquidity stress tests completed.")

# ============================================================
# 22. SCENARIO COMPARISON
# ============================================================

scenario_comparison_records = []

comparison_metrics = [

    "receita_liquida_brl",
    "ebitda_brl",
    "ebit_brl",
    "lucro_liquido_brl",
    "gross_margin",
    "ebitda_margin",
    "margem_liquida",
    "caixa_brl",
    "minimum_cash_brl",
    "fco_brl",
    "free_cash_flow_brl",
    "capex_brl",
    "working_capital_brl",
    "divida_brl",
    "net_debt_brl",
    "patrimonio_liquido_brl",
    "dso",
    "dio",
    "dpo",
    "cash_conversion_cycle",
    "vendas",
    "clientes_finais",
    "cac_brl",
    "roas",
    "churn",
    "roi",
    "ltv_receita_brl",
    "roe",
    "roa"
]

for metric in comparison_metrics:

    record = {"Metric": metric}

    for scenario in SCENARIO_ORDER:

        value = annual_scenarios.loc[

            annual_scenarios["Scenario"].eq(scenario),

            metric

        ].iloc[0]

        record[scenario] = value

        record[f"{scenario}_vs_Base"] = (
            value - base_annual[metric]
        )

    scenario_comparison_records.append(record)

scenario_comparison = pd.DataFrame(
    scenario_comparison_records
)

# ============================================================
# 23. DETERMINISTIC FINANCIAL RISK
# ============================================================

worst = annual_scenarios.loc[
    annual_scenarios["Scenario"].eq("Worst Case")
].iloc[0]

best = annual_scenarios.loc[
    annual_scenarios["Scenario"].eq("Best Case")
].iloc[0]

risk_summary = pd.DataFrame([

    [
        "Revenue at Risk",
        max(
            base_annual["receita_liquida_brl"]
            - worst["receita_liquida_brl"],
            0
        )
    ],

    [
        "EBITDA at Risk",
        max(
            base_annual["ebitda_brl"]
            - worst["ebitda_brl"],
            0
        )
    ],

    [
        "Net Income at Risk",
        max(
            base_annual["lucro_liquido_brl"]
            - worst["lucro_liquido_brl"],
            0
        )
    ],

    [
        "Closing Cash at Risk",
        max(
            base_annual["caixa_brl"]
            - worst["caixa_brl"],
            0
        )
    ],

    [
        "Free Cash Flow at Risk",
        max(
            base_annual["free_cash_flow_brl"]
            - worst["free_cash_flow_brl"],
            0
        )
    ],

    [
        "EBITDA Upside",
        best["ebitda_brl"]
        - base_annual["ebitda_brl"]
    ],

    [
        "Closing Cash Upside",
        best["caixa_brl"]
        - base_annual["caixa_brl"]
    ],

    [
        "Worst Case Funding Gap",
        worst["funding_gap_brl"]
    ]

], columns=["Risk_Metric", "Value_BRL"])

# ============================================================
# 24. SCENARIO EBITDA BRIDGES
# ============================================================

def create_ebitda_bridge(target, name):

    return pd.DataFrame({

        "Scenario": name,

        "Component": [

            "Base EBITDA",
            "Revenue Effect",
            "COGS Effect",
            "Personnel Effect",
            "Administrative Effect",
            "Marketing Effect",
            "Scenario EBITDA"
        ],

        "Value_BRL": [

            base_annual["ebitda_brl"],

            target["receita_liquida_brl"]
            - base_annual["receita_liquida_brl"],

            base_annual["cmv_brl"]
            - target["cmv_brl"],

            base_annual["pessoal_brl"]
            - target["pessoal_brl"],

            base_annual["administrativo_brl"]
            - target["administrativo_brl"],

            base_annual["marketing_brl"]
            - target["marketing_brl"],

            target["ebitda_brl"]
        ]
    })


worst_bridge = create_ebitda_bridge(
    worst,
    "Worst Case"
)

best_bridge = create_ebitda_bridge(
    best,
    "Best Case"
)

scenario_bridges = pd.concat([

    worst_bridge,
    best_bridge

], ignore_index=True)

for name, bridge in [

    ("Worst Case", worst_bridge),

    ("Best Case", best_bridge)

]:

    check(
        name,
        "FY2027",
        "EBITDA Bridge",
        bridge["Value_BRL"].iloc[:-1].sum(),
        bridge["Value_BRL"].iloc[-1]
    )

# ============================================================
# 25. MANAGEMENT RISK FLAGS
# ============================================================

risk_flag_records = []

for _, row in monthly_scenarios.iterrows():

    tests = [

        (
            "Negative Cash",
            row["caixa_brl"] < 0
        ),

        (
            "Cash Below Minimum Reserve",
            row["caixa_brl"] < MINIMUM_CASH_RESERVE_BRL
        ),

        (
            "Negative EBITDA",
            row["ebitda_brl"] < 0
        ),

        (
            "Negative EBIT",
            row["ebit_brl"] < 0
        ),

        (
            "Negative Net Income",
            row["lucro_liquido_brl"] < 0
        ),

        (
            "Negative Free Cash Flow",
            row["free_cash_flow_brl"] < 0
        ),

        (
            "Media Above Marketing OPEX",
            row["midia_brl"] > row["marketing_brl"]
        ),

        (
            "Acquisition Cost Above Marketing OPEX",
            row["custo_aquisicao_brl"]
            > row["marketing_brl"]
        ),

        (
            "Attributed Revenue Above Total Revenue",
            row["receita_atribuida_brl"]
            > row["receita_liquida_brl"]
        ),

        (
            "DSO Target Not Achieved",
            row["dso"] > row["dso_target"] + 0.5
        ),

        (
            "DIO Target Not Achieved",
            row["dio"] > row["dio_target"] + 0.5
        ),

        (
            "DPO Target Not Achieved",
            row["dpo"] < row["dpo_target"] - 0.5
        )
    ]

    for control, condition in tests:

        risk_flag_records.append({

            "Scenario": row["Scenario"],

            "Period": row["mes"].strftime("%Y-%m"),

            "Risk": control,

            "Status": (
                "REVIEW" if condition else "OK"
            )
        })

risk_flags = pd.DataFrame(
    risk_flag_records
)

active_risks = risk_flags.loc[
    risk_flags["Status"].eq("REVIEW")
].copy()

# ============================================================
# 26. VALIDATION REPORT
# ============================================================

validation = pd.DataFrame(
    validation_records
)

exceptions = validation.loc[
    validation["Status"].eq("FAIL")
].copy()

validation_summary = (

    validation.groupby("Status")

    .size()

    .reset_index(name="Controls")
)

total_controls = len(validation)

failed_controls = len(exceptions)

passed_controls = (
    total_controls - failed_controls
)

# ============================================================
# 27. EXECUTIVE SUMMARY
# ============================================================

executive_summary = pd.DataFrame([

    ["Module", "11 - Scenario & Sensitivity Analysis"],

    ["Financial Year", 2027],

    ["Main Scenarios", 3],

    ["Scenario Months", len(monthly_scenarios)],

    ["One-Way Simulations", len(sensitivity)],

    ["Price Volume Simulations", len(price_volume)],

    [
        "Working Capital Simulations",
        len(working_capital_sensitivity)
    ],

    ["Liquidity Stress Tests", len(STRESS_TESTS)],

    ["Total Simulation Runs",

        3
        + len(sensitivity)
        + len(price_volume)
        + len(working_capital_sensitivity)
        + len(STRESS_TESTS)
    ],

    [
        "Base Case Revenue",
        base_annual["receita_liquida_brl"]
    ],

    [
        "Base Case EBITDA",
        base_annual["ebitda_brl"]
    ],

    [
        "Worst Case EBITDA",
        worst["ebitda_brl"]
    ],

    [
        "Best Case EBITDA",
        best["ebitda_brl"]
    ],

    [
        "Base Case Closing Cash",
        base_annual["caixa_brl"]
    ],

    [
        "Worst Case Closing Cash",
        worst["caixa_brl"]
    ],

    [
        "Best Case Closing Cash",
        best["caixa_brl"]
    ],

    [
        "Minimum Cash Reserve",
        MINIMUM_CASH_RESERVE_BRL
    ],

    [
        "Variable Marketing Share",
        VARIABLE_MARKETING_SHARE
    ],

    ["Total Validation Controls", total_controls],

    ["Passed Controls", passed_controls],

    ["Failed Controls", failed_controls],

    ["Management Risk Flags", len(active_risks)],

    ["Original Input Files Modified", 0]

], columns=["Metric", "Value"])

# ============================================================
# 28. METHODOLOGY AND MODEL LIMITATIONS
# ============================================================

methodology = pd.DataFrame([

    [
        "Scenario Analysis",
        "Three deterministic management scenarios."
    ],

    [
        "Base Case",
        "Recalculated and reconciled against Module 10."
    ],

    [
        "Sensitivity",
        "One-way and two-way shocks applied to Base Case drivers."
    ],

    [
        "Volume",
        "Sales orders rounded to whole orders."
    ],

    [
        "Break-Even EBITDA",
        "Fixed operating costs divided by contribution margin."
    ],

    [
        "Break-Even EBIT",
        "Fixed operating costs plus depreciation."
    ],

    [
        "Break-Even EBT",
        "Fixed operating costs plus depreciation and interest."
    ],

    [
        "Variable Costs",
        "COGS plus configurable variable marketing allocation."
    ],

    [
        "Fixed Costs",
        "Personnel, administrative and remaining marketing OPEX."
    ],

    [
        "Marketing Allocation",
        "Variable marketing share applies to break-even analysis only."
    ],

    [
        "Contribution Margin",
        "Revenue less variable costs."
    ],

    [
        "Break-Even Orders",
        "Continuous break-even quantity rounded upward."
    ],

    [
        "Annual Break-Even",
        "Annual weighted-average ticket and variable cost."
    ],

    [
        "Margin of Safety",
        "Revenue above break-even divided by total revenue."
    ],

    [
        "Operating Leverage",
        "Contribution margin divided by EBIT."
    ],

    [
        "CAPEX",
        "Project-based schedule multiplied by scenario factors."
    ],

    [
        "Depreciation",
        "Legacy depreciation plus new asset cohorts."
    ],

    [
        "Working Capital",
        "Average balance targets with nonnegative transaction constraints."
    ],

    [
        "Liquidity Stress",
        "Monthly cash balances; no intramonth cash simulation."
    ],

    [
        "Funding Gap",
        "Maximum cumulative cash deficit; no automatic debt plug."
    ],

    [
        "Minimum Cash Reserve",
        "Illustrative management liquidity threshold."
    ],

    [
        "Cash at Risk",
        "Deterministic downside difference, not statistical VaR."
    ],

    [
        "Marketing KPIs",
        "CAC and churn shocks do not automatically change revenue or OPEX."
    ],

    [
        "Customer Model",
        "Sales volume and customer acquisition are independent drivers."
    ],

    [
        "Sensitivity Bounds",
        "Rates and balances are constrained to feasible ranges."
    ],

    [
        "Tornado Analysis",
        "Ranks impacts across specified driver shock ranges."
    ],

    [
        "Tax",
        "Historical effective tax rate applied to positive EBT."
    ],

    [
        "Scenario Probabilities",
        "No probability weights assigned."
    ],

    [
        "Historical Data",
        "Synthetic data limitations from Module 09A remain applicable."
    ],

    [
        "Data Preservation",
        "Previous module outputs and original inputs are read-only."
    ]

], columns=["Methodology", "Description"])

# ============================================================
# 29. EXCEL EXPORT ENGINE
# ============================================================

PERCENT_COLUMNS = {

    "gross_margin",
    "ebitda_margin",
    "ebit_margin",
    "margem_liquida",
    "roe",
    "roa",
    "roi",
    "churn",
    "churn_rate",
    "Contribution_Margin_Pct",
    "Margin_of_Safety_Pct",
    "customer_retention_rate",
    "customer_base_growth",
    "capex_to_revenue",
    "free_cash_flow_margin",
    "equity_ratio",
    "debt_to_equity",
    "cogs_rate",
    "effective_tax_rate",
    "monthly_interest_rate",
    "media_rate",
    "revenue_deduction_rate",
    "Volume_Shock",
    "Ticket_Shock"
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

            "num_format":
                "#,##0.00;[Red](#,##0.00);-"
        })

        percent_format = workbook.add_format({

            "num_format":
                "0.00%;[Red](0.00%);-"
        })

        integer_format = workbook.add_format({

            "num_format": "#,##0"
        })

        date_format = workbook.add_format({

            "num_format": "yyyy-mm-dd"
        })

        green = workbook.add_format({

            "bg_color": "#C6EFCE",
            "font_color": "#006100"
        })

        red = workbook.add_format({

            "bg_color": "#FFC7CE",
            "font_color": "#9C0006"
        })

        yellow = workbook.add_format({

            "bg_color": "#FFEB9C",
            "font_color": "#9C6500"
        })

        for sheet, df in reports.items():

            clean = df.replace(
                [np.inf, -np.inf],
                np.nan
            )

            clean.to_excel(
                writer,
                sheet_name=sheet,
                index=False
            )

            ws = writer.sheets[sheet]

            ws.freeze_panes(1, 1)

            ws.set_row(0, 34)

            if len(df.columns):

                ws.autofilter(
                    0,
                    0,
                    len(df),
                    len(df.columns) - 1
                )

            for index, column in enumerate(df.columns):

                ws.write(
                    0,
                    index,
                    column,
                    header_format
                )

                width = min(

                    max(

                        len(str(column)),

                        df[column]
                        .astype(str)
                        .map(len)
                        .max()
                        if not df.empty
                        else 10

                    ) + 3,

                    90
                )

                if column in PERCENT_COLUMNS:

                    fmt = percent_format

                elif pd.api.types.is_datetime64_any_dtype(
                    df[column]
                ):

                    fmt = date_format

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

                ws.set_column(
                    index,
                    index,
                    width,
                    fmt
                )

            if "Status" in df.columns and not df.empty:

                index = df.columns.get_loc("Status")

                for value, fmt in [

                    ("PASS", green),

                    ("OK", green),

                    ("ABOVE BREAK-EVEN", green),

                    ("FAIL", red),

                    ("BELOW BREAK-EVEN", red),

                    ("NO FINITE BREAK-EVEN", red),

                    ("REVIEW", yellow)

                ]:

                    ws.conditional_format(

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
# 30. EXPORT VALIDATION FIRST
# ============================================================

output_validation = (

    VALIDATION_DIR

    / "11_Scenario_Validation_Report.xlsx"
)

export_excel(

    output_validation,

    {
        "Executive_Summary": executive_summary,

        "Validation_Summary": validation_summary,

        "Detailed_Validation": validation,

        "Exceptions": exceptions,

        "Base_Reconciliation": base_reconciliation,

        "Risk_Flags": risk_flags,

        "Methodology": methodology
    }
)

if failed_controls > 0:

    print("\nVALIDATION FAILED.")

    print(
        exceptions.head(50).to_string(index=False)
    )

    raise RuntimeError(

        "Review Module 11 validation exceptions "
        "before using scenario results."
    )

print("[OK] All accounting validation controls passed.")

# ============================================================
# 31. EXPORT SCENARIO ANALYSIS
# ============================================================

export_excel(

    SCENARIO_DIR / "11_Scenario_Analysis_2027.xlsx",

    {
        "Executive_Summary": executive_summary,

        "Monthly_Scenarios": monthly_scenarios,

        "Quarterly_Scenarios": quarterly_scenarios,

        "Annual_Scenarios": annual_scenarios,

        "Scenario_Comparison": scenario_comparison,

        "EBITDA_Bridges": scenario_bridges,

        "Risk_Summary": risk_summary,

        "Risk_Flags": risk_flags,

        "Methodology": methodology
    }
)

export_excel(

    SCENARIO_DIR / "11_Scenario_Assumptions.xlsx",

    {
        "Scenario_Assumptions": scenario_assumptions,

        "Monthly_Drivers": all_scenario_drivers,

        "Budget_Assumptions": management_assumptions,

        "Derived_Assumptions": derived_assumptions,

        "Methodology": methodology
    }
)

# ============================================================
# 32. EXPORT SENSITIVITY ANALYSIS
# ============================================================

export_excel(

    SCENARIO_DIR / "11_Sensitivity_Analysis.xlsx",

    {
        "One_Way_Sensitivity": sensitivity,

        "Price_Volume": price_volume,

        "Working_Capital": working_capital_sensitivity,

        "Tornado_Analysis": tornado,

        "Methodology": methodology
    }
)

# ============================================================
# 33. EXPORT STRESS TEST
# ============================================================

export_excel(

    SCENARIO_DIR / "11_Stress_Test.xlsx",

    {
        "Annual_Stress_Test": stress_annual,

        "Monthly_Stress_Test": stress_monthly,

        "Risk_Summary": risk_summary,

        "Methodology": methodology
    }
)

# ============================================================
# 34. EXPORT BREAK-EVEN ANALYSIS
# ============================================================

export_excel(

    SCENARIO_DIR / "11_Break_Even_Analysis.xlsx",

    {
        "Annual_Break_Even": break_even_annual,

        "Quarterly_Break_Even": break_even_quarterly,

        "Monthly_Break_Even": break_even_monthly,

        "Methodology": methodology
    }
)

# ============================================================
# 35. DASH-READY MASTER DATASET
# ============================================================

# ============================================================
# 35. DASH-READY MASTER DATASET
# ============================================================

# Identify monthly metrics available in the dataset

monthly_comparison_metrics = [
    metric
    for metric in comparison_metrics
    if metric in monthly_scenarios.columns
]

# Identify metrics unavailable at monthly granularity

excluded_monthly_metrics = [
    metric
    for metric in comparison_metrics
    if metric not in monthly_scenarios.columns
]

print(
    "[INFO] Metrics excluded from monthly dataset:",
    excluded_monthly_metrics
)

# Validate identifier columns

monthly_id_vars = [
    "mes",
    "ano",
    "quarter",
    "cenario",
    "Scenario"
]

missing_id_vars = [
    col
    for col in monthly_id_vars
    if col not in monthly_scenarios.columns
]

if missing_id_vars:
    raise ValueError(
        f"Missing identifier columns: {missing_id_vars}"
    )

# Convert monthly scenarios into long format

scenario_long = monthly_scenarios.melt(
    id_vars=monthly_id_vars,
    value_vars=monthly_comparison_metrics,
    var_name="metric",
    value_name="value"
)

print(
    f"[OK] Dash-ready monthly dataset generated: "
    f"{len(scenario_long):,} rows."
)

# ============================================================
# 36. CHART ENGINE
# ============================================================

generated_charts = []

months = [

    "Jan", "Feb", "Mar", "Apr",
    "May", "Jun", "Jul", "Aug",
    "Sep", "Oct", "Nov", "Dec"
]

x = np.arange(12)


def finish_chart(fig, ax, filename, grid=True):

    if grid:

        ax.grid(
            True,
            alpha=0.18,
            axis="y"
        )

        ax.set_axisbelow(True)

    fig.text(

        0.99,
        0.01,

        "FIA CONSULTING TECH | FP&A MODEL",

        ha="right",

        fontsize=8,

        color="#777777"
    )

    fig.tight_layout(
        rect=[0, 0.025, 1, 1]
    )

    path = CHARTS_DIR / filename

    fig.savefig(

        path,

        dpi=220,

        bbox_inches="tight"
    )

    generated_charts.append(path)

    plt.show()

    plt.close(fig)


# ============================================================
# 37. SCENARIO COMPARISON CHARTS
# ============================================================

def scenario_chart(
    metric,
    title,
    filename,
    formatter=None,
    zero_line=False
):

    fig, ax = plt.subplots(
        figsize=(15, 7)
    )

    for scenario in SCENARIO_ORDER:

        frame = scenario_results[scenario]

        ax.plot(

            x,

            frame[metric],

            marker="o",

            linewidth=2.3,

            markersize=5,

            label=scenario,

            color=SCENARIO_COLORS[scenario]
        )

    if zero_line:

        ax.axhline(
            0,
            color="#333333",
            linestyle="--",
            linewidth=1
        )

    ax.set_xticks(x)

    ax.set_xticklabels(months)

    ax.set_title(title)

    if formatter is not None:

        ax.yaxis.set_major_formatter(
            formatter
        )

    ax.legend(
        loc="best"
    )

    finish_chart(
        fig,
        ax,
        filename
    )


scenario_chart_specs = [

    (
        "receita_liquida_brl",
        "2027 Net Revenue | Scenario Comparison",
        "11_01_Scenario_Revenue.png",
        mtick.FuncFormatter(currency_k)
    ),

    (
        "ebitda_brl",
        "2027 EBITDA | Scenario Comparison",
        "11_02_Scenario_EBITDA.png",
        mtick.FuncFormatter(currency_k)
    ),

    (
        "ebitda_margin",
        "2027 EBITDA Margin | Scenario Comparison",
        "11_03_Scenario_EBITDA_Margin.png",
        mtick.PercentFormatter(1)
    ),

    (
        "lucro_liquido_brl",
        "2027 Net Income | Scenario Comparison",
        "11_04_Scenario_Net_Income.png",
        mtick.FuncFormatter(currency_k)
    ),

    (
        "caixa_brl",
        "2027 Cash Position | Scenario Comparison",
        "11_05_Scenario_Cash.png",
        mtick.FuncFormatter(currency_m)
    ),

    (
        "free_cash_flow_brl",
        "2027 Free Cash Flow | Scenario Comparison",
        "11_06_Scenario_FCF.png",
        mtick.FuncFormatter(currency_k)
    ),

    (
        "capex_brl",
        "2027 CAPEX | Scenario Comparison",
        "11_07_Scenario_CAPEX.png",
        mtick.FuncFormatter(currency_k)
    ),

    (
        "working_capital_brl",
        "2027 Working Capital | Scenario Comparison",
        "11_08_Scenario_Working_Capital.png",
        mtick.FuncFormatter(currency_k)
    ),

    (
        "cash_conversion_cycle",
        "2027 Cash Conversion Cycle",
        "11_09_Scenario_CCC.png",
        None
    ),

    (
        "clientes_finais",
        "2027 Customer Base | Scenario Comparison",
        "11_10_Scenario_Customers.png",
        mtick.StrMethodFormatter("{x:,.0f}")
    )
]

for metric, title, filename, formatter in scenario_chart_specs:

    scenario_chart(

        metric,

        title,

        filename,

        formatter,

        zero_line=metric in [

            "ebitda_brl",
            "lucro_liquido_brl",
            "free_cash_flow_brl",
            "caixa_brl"
        ]
    )

# ============================================================
# 38. CLASSIC BREAK-EVEN CHART
# REVENUE VS TOTAL COST
# ============================================================

def break_even_chart(row, filename):

    scenario = row["Scenario"]

    level = row["Break_Even_Type"]

    price = row["Average_Ticket_BRL"]

    variable_cost = (
        row["Variable_Cost_Per_Order_BRL"]
    )

    fixed_cost = row["Fixed_Cost_BRL"]

    be_orders = row["Break_Even_Orders_Exact"]

    be_revenue = row["Break_Even_Revenue_BRL"]

    planned_orders = row["Sales_Orders"]

    fig, ax = plt.subplots(
        figsize=(15, 8)
    )

    if not np.isfinite(be_orders):

        ax.text(

            0.5,
            0.5,

            "No finite break-even point",

            ha="center",

            va="center",

            transform=ax.transAxes,

            fontsize=18
        )

        finish_chart(
            fig,
            ax,
            filename
        )

        return

    maximum_orders = max(

        planned_orders * 1.20,

        be_orders * 1.40,

        1
    )

    quantities = np.linspace(

        0,

        maximum_orders,

        500
    )

    revenue_line = quantities * price

    variable_cost_line = (

        quantities * variable_cost
    )

    total_cost_line = (

        fixed_cost + variable_cost_line
    )

    fixed_cost_line = np.full(

        len(quantities),

        fixed_cost
    )

    # Revenue line

    ax.plot(

        quantities,

        revenue_line,

        color="#148F77",

        linewidth=3,

        label="Total Revenue"
    )

    # Total cost line

    ax.plot(

        quantities,

        total_cost_line,

        color="#C0392B",

        linewidth=3,

        label="Total Costs"
    )

    # Fixed cost line

    ax.plot(

        quantities,

        fixed_cost_line,

        color="#7F8C8D",

        linestyle="--",

        linewidth=1.8,

        label="Fixed Costs"
    )

    # Loss area

    ax.fill_between(

        quantities,

        revenue_line,

        total_cost_line,

        where=revenue_line < total_cost_line,

        color="#E74C3C",

        alpha=0.12,

        interpolate=True,

        label="Loss Zone"
    )

    # Profit area

    ax.fill_between(

        quantities,

        revenue_line,

        total_cost_line,

        where=revenue_line >= total_cost_line,

        color="#27AE60",

        alpha=0.12,

        interpolate=True,

        label="Profit Zone"
    )

    # Break-even intersection

    ax.scatter(

        be_orders,

        be_revenue,

        color="#17202A",

        s=120,

        zorder=10
    )

    ax.axvline(

        be_orders,

        color="#17202A",

        linestyle="--",

        alpha=0.65
    )

    ax.axhline(

        be_revenue,

        color="#17202A",

        linestyle=":",

        alpha=0.55
    )

    ax.annotate(

        "BREAK-EVEN\n"

        f"{row['Break_Even_Orders']:,.0f} orders\n"

        f"{currency_label(be_revenue)}\n"

        f"{level} = R$ 0",

        xy=(be_orders, be_revenue),

        xytext=(

            be_orders + maximum_orders * 0.06,

            be_revenue + max(revenue_line) * 0.13
        ),

        arrowprops={

            "arrowstyle": "->",

            "color": "#17202A"
        },

        bbox={

            "boxstyle": "round,pad=0.6",

            "facecolor": "white",

            "edgecolor": "#17202A",

            "alpha": 0.95
        },

        fontsize=11
    )

    # Planned sales volume

    ax.axvline(

        planned_orders,

        color="#2471A3",

        linestyle="-.",

        linewidth=2,

        label="Planned Sales Volume"
    )

    ax.set_title(

        f"{level} Break-Even Analysis | "
        f"{scenario} | FY2027"
    )

    ax.set_xlabel(
        "Sales Volume (Orders)"
    )

    ax.set_ylabel(
        "Revenue and Costs (BRL)"
    )

    ax.xaxis.set_major_formatter(

        mtick.StrMethodFormatter("{x:,.0f}")
    )

    ax.yaxis.set_major_formatter(

        mtick.FuncFormatter(currency_m)
    )

    ax.set_xlim(
        0,
        maximum_orders
    )

    ax.set_ylim(bottom=0)

    ax.legend(
        loc="upper left"
    )

    finish_chart(

        fig,

        ax,

        filename
    )


# ============================================================
# 39. NINE CLASSIC BREAK-EVEN CHARTS
# 3 SCENARIOS X 3 BREAK-EVEN TYPES
# ============================================================

chart_number = 11

for scenario in SCENARIO_ORDER:

    for level in ["EBITDA", "EBIT", "EBT"]:

        row = break_even_annual.loc[

            break_even_annual["Scenario"].eq(scenario)

            &

            break_even_annual[
                "Break_Even_Type"
            ].eq(level)

        ].iloc[0]

        scenario_slug = scenario.replace(" ", "_")

        break_even_chart(

            row,

            f"11_{chart_number:02d}_"
            f"Break_Even_{level}_{scenario_slug}.png"
        )

        chart_number += 1

# ============================================================
# 40. PROFIT VS SALES VOLUME
# ZERO PROFIT INTERSECTION
# ============================================================

row = break_even_annual.loc[

    break_even_annual["Scenario"].eq("Base Case")

    &

    break_even_annual[
        "Break_Even_Type"
    ].eq("EBIT")

].iloc[0]

if np.isfinite(row["Break_Even_Orders_Exact"]):

    maximum_orders = max(

        row["Sales_Orders"] * 1.20,

        row["Break_Even_Orders_Exact"] * 1.40,

        1
    )

    quantities = np.linspace(

        0,

        maximum_orders,

        500
    )

    profit = (

        quantities

        * row["Contribution_Per_Order_BRL"]

        - row["Fixed_Cost_BRL"]
    )

    fig, ax = plt.subplots(
        figsize=(15, 8)
    )

    ax.plot(

        quantities,

        profit,

        color="#2471A3",

        linewidth=3,

        label="Operating Profit (EBIT)"
    )

    ax.axhline(

        0,

        color="#17202A",

        linewidth=1.5
    )

    ax.fill_between(

        quantities,

        profit,

        0,

        where=profit < 0,

        color="#C0392B",

        alpha=0.20
    )

    ax.fill_between(

        quantities,

        profit,

        0,

        where=profit >= 0,

        color="#148F77",

        alpha=0.20
    )

    be_orders = row["Break_Even_Orders_Exact"]

    ax.scatter(

        be_orders,

        0,

        s=140,

        color="#17202A",

        zorder=10
    )

    ax.axvline(

        be_orders,

        linestyle="--",

        color="#17202A"
    )

    ax.annotate(

        f"ZERO OPERATING PROFIT\n"

        f"{row['Break_Even_Orders']:,.0f} orders",

        xy=(be_orders, 0),

        xytext=(

            be_orders + maximum_orders * 0.08,

            max(profit) * 0.30
        ),

        arrowprops={

            "arrowstyle": "->"
        },

        bbox={

            "boxstyle": "round,pad=0.5",

            "facecolor": "white"
        }
    )

    ax.set_title(

        "Operating Profit vs Sales Volume | "
        "Base Case 2027"
    )

    ax.set_xlabel("Sales Volume (Orders)")

    ax.set_ylabel("Operating Profit (BRL)")

    ax.xaxis.set_major_formatter(

        mtick.StrMethodFormatter("{x:,.0f}")
    )

    ax.yaxis.set_major_formatter(

        mtick.FuncFormatter(currency_m)
    )

    ax.legend()

    finish_chart(

        fig,

        ax,

        "11_20_Profit_Zero_Break_Even.png"
    )

# ============================================================
# 41. MONTHLY BREAK-EVEN REVENUE
# ============================================================

for scenario, number in [

    ("Worst Case", 21),

    ("Base Case", 22),

    ("Best Case", 23)

]:

    subset = break_even_monthly.loc[

        break_even_monthly["Scenario"].eq(scenario)

        &

        break_even_monthly[
            "Break_Even_Type"
        ].eq("EBIT")

    ].sort_values("Period")

    fig, ax = plt.subplots(
        figsize=(15, 7)
    )

    ax.bar(

        x,

        subset["Revenue_BRL"],

        color=SCENARIO_COLORS[scenario],

        alpha=0.75,

        label="Planned Net Revenue"
    )

    ax.plot(

        x,

        subset["Break_Even_Revenue_BRL"],

        color="#C0392B",

        marker="o",

        linewidth=2.5,

        label="Operating Break-Even Revenue"
    )

    ax.set_xticks(x)

    ax.set_xticklabels(months)

    ax.yaxis.set_major_formatter(

        mtick.FuncFormatter(currency_k)
    )

    ax.set_title(

        f"Monthly Revenue vs Break-Even | {scenario}"
    )

    ax.legend()

    finish_chart(

        fig,

        ax,

        f"11_{number}_Monthly_Break_Even_"

        f"{scenario.replace(' ', '_')}.png"
    )

# ============================================================
# 42. MONTHLY BREAK-EVEN ORDERS
# ============================================================

subset = break_even_monthly.loc[

    break_even_monthly["Scenario"].eq("Base Case")

    &

    break_even_monthly["Break_Even_Type"].eq("EBIT")

].sort_values("Period")

fig, ax = plt.subplots(
    figsize=(15, 7)
)

ax.bar(

    x - 0.20,

    subset["Sales_Orders"],

    width=0.40,

    color="#2471A3",

    label="Planned Orders"
)

ax.bar(

    x + 0.20,

    subset["Break_Even_Orders"],

    width=0.40,

    color="#E67E22",

    label="Minimum Break-Even Orders"
)

ax.set_xticks(x)

ax.set_xticklabels(months)

ax.set_title(

    "Monthly Sales Orders vs Break-Even Orders"
)

ax.yaxis.set_major_formatter(

    mtick.StrMethodFormatter("{x:,.0f}")
)

ax.legend()

finish_chart(

    fig,

    ax,

    "11_24_Monthly_Break_Even_Orders.png"
)

# ============================================================
# 43. ANNUAL BREAK-EVEN COMPARISON
# ============================================================

fig, ax = plt.subplots(
    figsize=(13, 7)
)

positions = np.arange(3)

for index, level in enumerate([

    "EBITDA",

    "EBIT",

    "EBT"

]):

    values = [

        break_even_annual.loc[

            break_even_annual["Scenario"].eq(scenario)

            &

            break_even_annual[
                "Break_Even_Type"
            ].eq(level),

            "Break_Even_Revenue_BRL"

        ].iloc[0]

        for scenario in SCENARIO_ORDER
    ]

    ax.bar(

        positions + (index - 1) * 0.25,

        values,

        width=0.25,

        label=f"{level} Break-Even"
    )

ax.set_xticks(positions)

ax.set_xticklabels(SCENARIO_ORDER)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(currency_m)
)

ax.set_title(

    "Annual Break-Even Revenue | Three Profitability Levels"
)

ax.legend()

finish_chart(

    fig,

    ax,

    "11_25_Annual_Break_Even_Comparison.png"
)

# ============================================================
# 44. MARGIN OF SAFETY
# ============================================================

fig, ax = plt.subplots(
    figsize=(15, 7)
)

for scenario in SCENARIO_ORDER:

    subset = break_even_monthly.loc[

        break_even_monthly["Scenario"].eq(scenario)

        &

        break_even_monthly[
            "Break_Even_Type"
        ].eq("EBIT")

    ].sort_values("Period")

    ax.plot(

        x,

        subset["Margin_of_Safety_Pct"],

        marker="o",

        linewidth=2.5,

        color=SCENARIO_COLORS[scenario],

        label=scenario
    )

ax.axhline(

    0,

    linestyle="--",

    color="#C0392B"
)

ax.set_xticks(x)

ax.set_xticklabels(months)

ax.yaxis.set_major_formatter(

    mtick.PercentFormatter(1)
)

ax.set_title(

    "Monthly Margin of Safety | Operating Break-Even"
)

ax.legend()

finish_chart(

    fig,

    ax,

    "11_26_Margin_of_Safety.png"
)

# ============================================================
# 45. OPERATING LEVERAGE
# ============================================================

fig, ax = plt.subplots(
    figsize=(15, 7)
)

for scenario in SCENARIO_ORDER:

    subset = break_even_monthly.loc[

        break_even_monthly["Scenario"].eq(scenario)

        &

        break_even_monthly[
            "Break_Even_Type"
        ].eq("EBIT")

    ].sort_values("Period")

    ax.plot(

        x,

        subset["Operating_Leverage"],

        marker="o",

        linewidth=2.3,

        color=SCENARIO_COLORS[scenario],

        label=scenario
    )

ax.set_xticks(x)

ax.set_xticklabels(months)

ax.yaxis.set_major_formatter(

    mtick.StrMethodFormatter("{x:.1f}x")
)

ax.set_title(

    "Degree of Operating Leverage | 2027"
)

ax.legend()

finish_chart(

    fig,

    ax,

    "11_27_Operating_Leverage.png"
)

# ============================================================
# 46. TORNADO CHART ENGINE
# ============================================================

def tornado_chart(metric, title, filename):

    frame = tornado.loc[

        tornado["Metric"].eq(metric)

    ].sort_values(

        "Maximum_Absolute_Impact_BRL",

        ascending=True
    )

    fig, ax = plt.subplots(
        figsize=(14, 9)
    )

    positions = np.arange(len(frame))

    ax.barh(

        positions - 0.18,

        frame["Low_Shock_Impact_BRL"],

        height=0.34,

        color="#2471A3",

        label="Lower Driver Shock"
    )

    ax.barh(

        positions + 0.18,

        frame["High_Shock_Impact_BRL"],

        height=0.34,

        color="#E67E22",

        label="Upper Driver Shock"
    )

    ax.axvline(

        0,

        color="#17202A",

        linewidth=1.3
    )

    ax.set_yticks(positions)

    ax.set_yticklabels(frame["Driver"])

    ax.xaxis.set_major_formatter(

        mtick.FuncFormatter(currency_k)
    )

    ax.set_xlabel(

        "Financial Impact vs Base Case (BRL)"
    )

    ax.set_title(title)

    ax.legend()

    ax.grid(

        True,

        axis="x",

        alpha=0.18
    )

    finish_chart(

        fig,

        ax,

        filename,

        grid=False
    )


for metric, title, filename in [

    (
        "ebitda_brl",
        "Tornado Analysis | EBITDA Sensitivity",
        "11_28_Tornado_EBITDA.png"
    ),

    (
        "lucro_liquido_brl",
        "Tornado Analysis | Net Income Sensitivity",
        "11_29_Tornado_Net_Income.png"
    ),

    (
        "caixa_brl",
        "Tornado Analysis | Closing Cash Sensitivity",
        "11_30_Tornado_Cash.png"
    ),

    (
        "free_cash_flow_brl",
        "Tornado Analysis | Free Cash Flow Sensitivity",
        "11_31_Tornado_FCF.png"
    )

]:

    tornado_chart(
        metric,
        title,
        filename
    )

# ============================================================
# 47. TWO-WAY SENSITIVITY HEATMAP ENGINE
# ============================================================

def heatmap_chart(

    data,

    index,

    columns,

    values,

    title,

    filename,

    percent_labels=False

):

    matrix = data.pivot(

        index=index,

        columns=columns,

        values=values
    ).sort_index().sort_index(axis=1)

    fig, ax = plt.subplots(
        figsize=(13, 9)
    )

    image = ax.imshow(

        matrix.values / 1000000,

        cmap="RdYlGn",

        aspect="auto"
    )

    colorbar = fig.colorbar(

        image,

        ax=ax
    )

    colorbar.set_label(
        "BRL Millions"
    )

    ax.set_xticks(

        np.arange(len(matrix.columns))
    )

    ax.set_yticks(

        np.arange(len(matrix.index))
    )

    if percent_labels:

        ax.set_xticklabels([

            f"{value:+.0%}"

            for value in matrix.columns
        ])

        ax.set_yticklabels([

            f"{value:+.0%}"

            for value in matrix.index
        ])

    else:

        ax.set_xticklabels([

            f"{value:+g}d"

            for value in matrix.columns
        ])

        ax.set_yticklabels([

            f"{value:+g}d"

            for value in matrix.index
        ])

    for i in range(len(matrix.index)):

        for j in range(len(matrix.columns)):

            value = matrix.iloc[i, j]

            ax.text(

                j,

                i,

                f"{value / 1000000:.2f}M",

                ha="center",

                va="center",

                fontsize=9,

                color="#17202A"
            )

    ax.set_xlabel(

        columns.replace("_", " ")
    )

    ax.set_ylabel(

        index.replace("_", " ")
    )

    ax.set_title(title)

    finish_chart(

        fig,

        ax,

        filename,

        grid=False
    )


# ============================================================
# 48. PRICE AND VOLUME HEATMAPS
# ============================================================

heatmap_chart(

    price_volume,

    "Volume_Shock",

    "Ticket_Shock",

    "EBITDA_BRL",

    "Two-Way Sensitivity | Volume x Ticket | EBITDA",

    "11_32_Heatmap_Price_Volume_EBITDA.png",

    percent_labels=True
)

heatmap_chart(

    price_volume,

    "Volume_Shock",

    "Ticket_Shock",

    "Revenue_BRL",

    "Two-Way Sensitivity | Volume x Ticket | Revenue",

    "11_33_Heatmap_Price_Volume_Revenue.png",

    percent_labels=True
)

heatmap_chart(

    price_volume,

    "Volume_Shock",

    "Ticket_Shock",

    "Net_Income_BRL",

    "Two-Way Sensitivity | Volume x Ticket | Net Income",

    "11_34_Heatmap_Price_Volume_Net_Income.png",

    percent_labels=True
)

# ============================================================
# 49. WORKING CAPITAL HEATMAPS
# ============================================================

heatmap_chart(

    working_capital_sensitivity,

    "DSO_Shock",

    "DPO_Shock",

    "Closing_Cash_BRL",

    "Working Capital Sensitivity | DSO x DPO | Cash",

    "11_35_Heatmap_DSO_DPO_Cash.png"
)

heatmap_chart(

    working_capital_sensitivity,

    "DSO_Shock",

    "DPO_Shock",

    "Free_Cash_Flow_BRL",

    "Working Capital Sensitivity | DSO x DPO | FCF",

    "11_36_Heatmap_DSO_DPO_FCF.png"
)

# ============================================================
# 50. ONE-WAY SENSITIVITY CURVES
# ============================================================

for driver, number in [

    ("Sales Volume", 37),

    ("Average Ticket", 38),

    ("COGS Rate", 39),

    ("OPEX", 40),

    ("DSO", 41),

    ("DPO", 42)

]:

    subset = sensitivity.loc[

        sensitivity["Driver"].eq(driver)

    ].sort_values("Shock")

    fig, ax = plt.subplots(
        figsize=(13, 7)
    )

    for metric, label in [

        ("ebitda_brl", "EBITDA"),

        ("lucro_liquido_brl", "Net Income"),

        ("caixa_brl", "Closing Cash")

    ]:

        ax.plot(

            subset["Shock"],

            subset[f"Delta_{metric}"],

            marker="o",

            linewidth=2.3,

            label=label
        )

    ax.axhline(

        0,

        color="#17202A",

        linestyle="--"
    )

    ax.axvline(

        0,

        color="#777777",

        linestyle=":"
    )

    if driver in ["DSO", "DIO", "DPO"]:

        ax.xaxis.set_major_formatter(

            mtick.StrMethodFormatter("{x:+g} days")
        )

    else:

        ax.xaxis.set_major_formatter(

            mtick.PercentFormatter(1)
        )

    ax.yaxis.set_major_formatter(

        mtick.FuncFormatter(currency_k)
    )

    ax.set_title(

        f"One-Way Sensitivity | {driver}"
    )

    ax.set_ylabel(

        "Impact vs Base Case (BRL)"
    )

    ax.legend()

    finish_chart(

        fig,

        ax,

        f"11_{number}_Sensitivity_"

        f"{driver.replace(' ', '_')}.png"
    )

# ============================================================
# 51. LIQUIDITY STRESS TEST CHART
# ============================================================

fig, ax = plt.subplots(
    figsize=(16, 8)
)

for name in STRESS_TESTS:

    subset = stress_monthly.loc[

        stress_monthly["Stress_Test"].eq(name)

    ].sort_values("mes")

    ax.plot(

        x,

        subset["caixa_brl"],

        marker="o",

        linewidth=2,

        label=name
    )

ax.axhline(

    MINIMUM_CASH_RESERVE_BRL,

    color="#E67E22",

    linestyle="--",

    linewidth=2,

    label="Minimum Cash Reserve"
)

ax.axhline(

    0,

    color="#C0392B",

    linewidth=2,

    label="Zero Cash"
)

ax.set_xticks(x)

ax.set_xticklabels(months)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(currency_m)
)

ax.set_title(

    "Liquidity Stress Test | Monthly Cash Position"
)

ax.legend(

    loc="best",

    ncol=2
)

finish_chart(

    fig,

    ax,

    "11_43_Liquidity_Stress_Test.png"
)

# ============================================================
# 52. FUNDING REQUIREMENT
# ============================================================

fig, ax = plt.subplots(
    figsize=(14, 7)
)

stress_plot = stress_annual.sort_values(

    "Reserve_Gap_BRL",

    ascending=True
)

ax.barh(

    stress_plot["Stress_Test"],

    stress_plot["Reserve_Gap_BRL"],

    color="#E67E22",

    label="Cash Reserve Shortfall"
)

ax.barh(

    stress_plot["Stress_Test"],

    stress_plot["funding_gap_brl"],

    color="#C0392B",

    label="Actual Cash Deficit"
)

ax.xaxis.set_major_formatter(

    mtick.FuncFormatter(currency_k)
)

ax.set_title(

    "Liquidity Stress | Potential Funding Requirements"
)

ax.legend()

finish_chart(

    fig,

    ax,

    "11_44_Funding_Requirements.png"
)

# ============================================================
# 53. EBITDA WATERFALL CHART
# ============================================================

def waterfall_chart(df, title, filename):

    values = df["Value_BRL"].to_numpy()

    labels = df["Component"].tolist()

    bottoms = []

    heights = []

    colors = []

    running = values[0]

    bottoms.append(min(0, running))

    heights.append(abs(running))

    colors.append("#2471A3")

    for value in values[1:-1]:

        next_total = running + value

        bottoms.append(

            min(running, next_total)
        )

        heights.append(abs(value))

        colors.append(

            "#148F77" if value >= 0

            else "#C0392B"
        )

        running = next_total

    bottoms.append(min(0, values[-1]))

    heights.append(abs(values[-1]))

    colors.append("#2471A3")

    fig, ax = plt.subplots(
        figsize=(15, 8)
    )

    bars = ax.bar(

        np.arange(len(values)),

        heights,

        bottom=bottoms,

        color=colors
    )

    for index, bar in enumerate(bars):

        ax.text(

            bar.get_x() + bar.get_width() / 2,

            bottoms[index] + heights[index],

            f"{values[index] / 1000:+,.0f}K"

            if index not in [0, len(values) - 1]

            else f"{values[index] / 1000:,.0f}K",

            ha="center",

            va="bottom",

            fontsize=10
        )

    ax.set_xticks(

        np.arange(len(labels))
    )

    ax.set_xticklabels(

        labels,

        rotation=25,

        ha="right"
    )

    ax.yaxis.set_major_formatter(

        mtick.FuncFormatter(currency_m)
    )

    ax.set_title(title)

    finish_chart(

        fig,

        ax,

        filename
    )


waterfall_chart(

    worst_bridge,

    "EBITDA Bridge | Base Case to Worst Case",

    "11_45_EBITDA_Worst_Case_Bridge.png"
)

waterfall_chart(

    best_bridge,

    "EBITDA Bridge | Base Case to Best Case",

    "11_46_EBITDA_Best_Case_Bridge.png"
)

# ============================================================
# 54. FINANCIAL RISK CHART
# ============================================================

fig, ax = plt.subplots(
    figsize=(13, 7)
)

risk_plot = risk_summary.loc[

    risk_summary["Risk_Metric"].str.contains("at Risk")

].sort_values("Value_BRL")

ax.barh(

    risk_plot["Risk_Metric"],

    risk_plot["Value_BRL"],

    color="#C0392B",

    alpha=0.85
)

ax.xaxis.set_major_formatter(

    mtick.FuncFormatter(currency_k)
)

ax.set_title(

    "Deterministic Financial Downside Risk | FY2027"
)

finish_chart(

    fig,

    ax,

    "11_47_Financial_Downside_Risk.png"
)

# ============================================================
# 55. ANNUAL SCENARIO PROFITABILITY
# ============================================================

fig, ax = plt.subplots(
    figsize=(13, 7)
)

positions = np.arange(3)

for index, metric in enumerate([

    "ebitda_brl",

    "ebit_brl",

    "lucro_liquido_brl"

]):

    values = [

        annual_scenarios.loc[

            annual_scenarios["Scenario"].eq(scenario),

            metric

        ].iloc[0]

        for scenario in SCENARIO_ORDER
    ]

    label = {

        "ebitda_brl": "EBITDA",

        "ebit_brl": "EBIT",

        "lucro_liquido_brl": "Net Income"

    }[metric]

    ax.bar(

        positions + (index - 1) * 0.25,

        values,

        width=0.25,

        label=label
    )

ax.set_xticks(positions)

ax.set_xticklabels(SCENARIO_ORDER)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(currency_m)
)

ax.axhline(

    0,

    color="#17202A",

    linewidth=1
)

ax.set_title(

    "Annual Profitability | Worst, Base and Best Case"
)

ax.legend()

finish_chart(

    fig,

    ax,

    "11_48_Annual_Scenario_Profitability.png"
)

# ============================================================
# 56. HISTORICAL AND SCENARIO REVENUE
# ============================================================

history = historical_master.loc[

    historical_master["mes"].lt(
        pd.Timestamp("2027-01-01")
    )
].copy()

fig, ax = plt.subplots(
    figsize=(17, 8)
)

for source, color in [

    ("ACT", "#34495E"),

    ("FCST", "#8E44AD")

]:

    subset = history.loc[

        history["cenario"].eq(source)
    ]

    ax.plot(

        subset["mes"],

        subset["receita_liquida_brl"],

        color=color,

        linewidth=2.2,

        label=source
    )

for scenario in SCENARIO_ORDER:

    subset = scenario_results[scenario]

    dates = pd.concat([

        history["mes"].tail(1),

        subset["mes"]

    ], ignore_index=True)

    values = pd.concat([

        history["receita_liquida_brl"].tail(1),

        subset["receita_liquida_brl"]

    ], ignore_index=True)

    ax.plot(

        dates,

        values,

        color=SCENARIO_COLORS[scenario],

        linewidth=2.5,

        label=scenario
    )

ax.axvline(

    pd.Timestamp("2026-12-31"),

    linestyle="--",

    color="#777777"
)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(currency_k)
)

ax.set_title(

    "Integrated Revenue | Historical, Forecast and Scenarios"
)

ax.legend()

fig.autofmt_xdate()

finish_chart(

    fig,

    ax,

    "11_49_Integrated_Revenue_Scenarios.png"
)

# ============================================================
# 57. HISTORICAL AND SCENARIO CASH POSITION
# ============================================================

fig, ax = plt.subplots(
    figsize=(17, 8)
)

ax.plot(

    history["mes"],

    history["caixa_brl"],

    color="#34495E",

    linewidth=2.2,

    label="ACT + FCST"
)

for scenario in SCENARIO_ORDER:

    subset = scenario_results[scenario]

    dates = pd.concat([

        history["mes"].tail(1),

        subset["mes"]

    ], ignore_index=True)

    values = pd.concat([

        history["caixa_brl"].tail(1),

        subset["caixa_brl"]

    ], ignore_index=True)

    ax.plot(

        dates,

        values,

        color=SCENARIO_COLORS[scenario],

        linewidth=2.5,

        label=scenario
    )

ax.axhline(

    0,

    color="#C0392B",

    linestyle="--"
)

ax.axvline(

    pd.Timestamp("2026-12-31"),

    color="#777777",

    linestyle="--"
)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(currency_m)
)

ax.set_title(

    "Integrated Cash Position | Historical and Scenarios"
)

ax.legend()

fig.autofmt_xdate()

finish_chart(

    fig,

    ax,

    "11_50_Integrated_Cash_Scenarios.png"
)

# ============================================================
# 58. CONSOLE - EXECUTIVE SUMMARY
# ============================================================

print("\n" + "=" * 90)

print("MODULE 11 - EXECUTIVE SUMMARY")

print("=" * 90)

print(

    executive_summary.to_string(index=False)
)

# ============================================================
# 59. CONSOLE - ANNUAL SCENARIOS
# ============================================================

print("\n" + "=" * 90)

print("ANNUAL SCENARIO COMPARISON - FY2027")

print("=" * 90)

print(

    annual_scenarios[[

        "Scenario",

        "receita_liquida_brl",

        "ebitda_brl",

        "ebit_brl",

        "lucro_liquido_brl",

        "caixa_brl",

        "free_cash_flow_brl",

        "capex_brl"

    ]].to_string(index=False)
)

# ============================================================
# 60. CONSOLE - BREAK-EVEN ANALYSIS
# ============================================================

print("\n" + "=" * 90)

print("ANNUAL BREAK-EVEN ANALYSIS - FY2027")

print("=" * 90)

print(

    break_even_annual[[

        "Scenario",

        "Break_Even_Type",

        "Revenue_BRL",

        "Fixed_Cost_BRL",

        "Contribution_Margin_Pct",

        "Break_Even_Revenue_BRL",

        "Break_Even_Orders",

        "Margin_of_Safety_Pct",

        "Status"

    ]].to_string(index=False)
)

print("\nBASE CASE - OPERATING BREAK-EVEN")

base_be = break_even_annual.loc[

    break_even_annual["Scenario"].eq("Base Case")

    &

    break_even_annual[
        "Break_Even_Type"
    ].eq("EBIT")

].iloc[0]

print(

    "Annual Planned Revenue: ",

    currency_label(
        base_be["Revenue_BRL"]
    )
)

print(

    "Annual Break-Even Revenue: ",

    currency_label(
        base_be["Break_Even_Revenue_BRL"]
    )
)

print(

    "Average Ticket: ",

    currency_label(
        base_be["Average_Ticket_BRL"]
    )
)

print(

    "Contribution per Order: ",

    currency_label(
        base_be["Contribution_Per_Order_BRL"]
    )
)

print(

    "Minimum Sales Orders: ",

    f"{base_be['Break_Even_Orders']:,.0f}"
)

print(

    "Margin of Safety: ",

    f"{base_be['Margin_of_Safety_Pct']:.2%}"
)

# ============================================================
# 61. CONSOLE - LIQUIDITY STRESS
# ============================================================

print("\n" + "=" * 90)

print("LIQUIDITY STRESS TEST")

print("=" * 90)

print(

    stress_annual[[

        "Stress_Test",

        "minimum_cash_brl",

        "caixa_brl",

        "funding_gap_brl",

        "Reserve_Gap_BRL",

        "Liquidity_Status"

    ]].to_string(index=False)
)

# ============================================================
# 62. CONSOLE - TOP FINANCIAL DRIVERS
# ============================================================

print("\n" + "=" * 90)

print("TOP FIVE EBITDA SENSITIVITY DRIVERS")

print("=" * 90)

print(

    tornado.loc[

        tornado["Metric"].eq("ebitda_brl")

    ].sort_values(

        "Maximum_Absolute_Impact_BRL",

        ascending=False

    ).head(5).to_string(index=False)
)

# ============================================================
# 63. CONSOLE - ACCOUNTING VALIDATION
# ============================================================

print("\n" + "=" * 90)

print("INDEPENDENT ACCOUNTING VALIDATION")

print("=" * 90)

print(f"Total Controls: {total_controls}")

print(f"Passed Controls: {passed_controls}")

print(f"Failed Controls: {failed_controls}")

print(

    f"Success Rate: "

    f"{divide(passed_controls, total_controls, 0):.2%}"
)

print(

    f"Management Risk Flags: {len(active_risks)}"
)

# ============================================================
# 64. FINAL OUTPUT STATUS
# ============================================================

print("\n" + "=" * 90)

print("GENERATED OUTPUTS")

print("=" * 90)

for path in sorted(

    SCENARIO_DIR.glob("11_*")
):

    print(

        f"{path.name} | Exists: {path.exists()}"
    )

print(

    f"\nCharts Generated: {len(generated_charts)}"
)

print(

    f"Processing Time: "

    f"{time.perf_counter() - start_time:.2f} seconds"
)

print("\n" + "=" * 90)

print("SUCCESS: Scenario & Sensitivity Analysis completed.")

print("THREE INTEGRATED FINANCIAL SCENARIOS GENERATED.")

print("BASE CASE RECONCILED AGAINST MODULE 10.")

print("BREAK-EVEN ANALYSIS COMPLETED.")

print("SENSITIVITY AND LIQUIDITY STRESS TESTS COMPLETED.")

print("ORIGINAL INPUT FILES MODIFIED: 0")

print("READY FOR MODULE 12 - FINANCIAL CHARTS.")

print("=" * 90)

# ============================================================
# END OF MODULE 11
# FIA CONSULTING TECH
# ============================================================