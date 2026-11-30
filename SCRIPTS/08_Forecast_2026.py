# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 04:59:55 2026

@author: maxin
"""

# ============================================================
# FIA CONSULTING TECH
# FP&A FINANCIAL MODEL
# MODULE 08 - FORECAST 2026
# ============================================================
# Driver-Based Financial Planning
# Statistical Forecasting
# Time Series Backtesting
# Integrated Three-Statement Model
# ============================================================

from pathlib import Path
import time
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick

from sklearn.linear_model import LinearRegression

start_time = time.perf_counter()

# ============================================================
# 1. ENVIRONMENT CONFIGURATION
# ============================================================

pd.set_option("display.max_columns", None)
pd.set_option("display.max_rows", 150)
pd.set_option("display.width", 250)
pd.options.display.float_format = "{:,.2f}".format

BASE_DIR = Path(__file__).resolve().parent.parent

INPUT_DIR = BASE_DIR / "INPUT"
OUTPUT_DIR = BASE_DIR / "OUTPUT"

CONSOLIDATION_DIR = OUTPUT_DIR / "CONSOLIDATION"
FORECAST_DIR = OUTPUT_DIR / "FORECAST"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"
CHARTS_DIR = OUTPUT_DIR / "CHARTS"

for directory in [
    FORECAST_DIR,
    VALIDATION_DIR,
    CHARTS_DIR
]:
    directory.mkdir(parents=True, exist_ok=True)

MONEY_TOLERANCE = 0.01

FORECAST_HORIZON = 3

BACKTEST_MONTHS = 6

FORECAST_DATES = pd.date_range(
    start="2026-10-31",
    periods=FORECAST_HORIZON,
    freq="ME"
)

print("=" * 85)
print("FIA CONSULTING TECH")
print("FP&A FINANCIAL MODEL")
print("MODULE 08 - FORECAST 2026")
print("=" * 85)

# ============================================================
# 2. IMPORTACAO DO FINANCIAL MASTER DATASET
# ============================================================

master_path = (
    CONSOLIDATION_DIR
    / "07_Financial_Master_Dataset.xlsx"
)

if not master_path.exists():
    raise FileNotFoundError(master_path)

historical = pd.read_excel(
    master_path,
    sheet_name="Monthly_Master",
    engine="openpyxl"
)

historical["mes"] = (
    pd.to_datetime(historical["mes"])
    .dt.to_period("M")
    .dt.to_timestamp("M")
)

historical = (
    historical
    .sort_values("mes")
    .reset_index(drop=True)
)

expected_dates = pd.date_range(
    start="2023-10-31",
    periods=36,
    freq="ME"
)

if not pd.DatetimeIndex(
    historical["mes"]
).equals(expected_dates):

    raise ValueError(
        "Invalid historical calendar."
    )

print(f"[OK] Historical months: {len(historical)}")

# ============================================================
# 3. VERIFICACAO DA VALIDACAO DO MODULO 07
# ============================================================

previous_validation_path = (
    VALIDATION_DIR
    / "07_Consolidation_Validation_Report.xlsx"
)

previous_validation = pd.read_excel(
    previous_validation_path,
    sheet_name="Detailed_Validation"
)

previous_exceptions = previous_validation.loc[
    previous_validation["Status"] != "PASS"
]

if not previous_exceptions.empty:

    print(previous_exceptions.head(20))

    raise ValueError(
        "Module 07 contains unresolved exceptions. "
        "Review them before forecasting."
    )

print("[OK] Module 07 validation passed.")

# ============================================================
# 4. FUNCOES AUXILIARES
# ============================================================

def safe_divide(numerator, denominator):

    if not np.isfinite(denominator):
        return np.nan

    if denominator == 0:
        return np.nan

    return numerator / denominator


def series_divide(numerator, denominator):

    return numerator.div(
        denominator.replace(0, np.nan)
    )


def bounded(value, lower, upper):

    return float(
        np.clip(value, lower, upper)
    )


def money(value):

    return round(float(value), 2)


def load_input(filename):

    path = INPUT_DIR / filename

    df = pd.read_excel(
        path,
        sheet_name="Dados",
        engine="openpyxl"
    )

    if "mes" in df.columns:

        df["mes"] = (
            pd.to_datetime(df["mes"])
            .dt.to_period("M")
            .dt.to_timestamp("M")
        )

        df = df.sort_values("mes")

        if not pd.DatetimeIndex(
            df["mes"]
        ).equals(expected_dates):

            raise ValueError(
                f"Invalid input calendar: {filename}"
            )

    return df.reset_index(drop=True)

# ============================================================
# 5. IMPORTACAO DOS DRIVERS OPERACIONAIS
# ============================================================

opex_source = load_input(
    "09_Despesas_Operacionais.xlsx"
)

debt_source = load_input(
    "16_Endividamento.xlsx"
)

customer_source = load_input(
    "06_Clientes.xlsx"
)

fixed_assets_source = load_input(
    "11_Ativo_Imobilizado.xlsx"
)

# ============================================================
# 6. CONSTRUCAO DOS DRIVERS HISTORICOS
# ============================================================

drivers = historical[["mes"]].copy()

drivers["sales_volume"] = historical["vendas"]

drivers["average_ticket"] = series_divide(
    historical["receita_liquida_brl"],
    historical["vendas"]
)

drivers["revenue_deduction_rate"] = series_divide(
    historical["deducoes_brl"].abs(),
    historical["receita_bruta_brl"]
)

drivers["cogs_rate"] = series_divide(
    historical["cmv_brl"].abs(),
    historical["receita_liquida_brl"]
)

drivers["personnel_cost"] = (
    opex_source["pessoal_brl"].abs()
)

drivers["administrative_cost"] = (
    opex_source["administrativo_brl"].abs()
)

drivers["marketing_opex_rate"] = series_divide(
    opex_source["marketing_brl"].abs(),
    historical["receita_liquida_brl"]
)

drivers["new_customers"] = historical["novos"]

drivers["churn_rate"] = series_divide(
    historical["perdidos"],
    historical["clientes_iniciais"]
)

drivers["purchase_frequency"] = (
    customer_source["frequencia_mensal"]
)

drivers["media_rate"] = series_divide(
    historical["midia_brl"],
    historical["receita_liquida_brl"]
)

drivers["roas"] = series_divide(
    historical["receita_atribuida_brl"],
    historical["midia_brl"]
)

drivers["acquisition_cost_per_customer"] = series_divide(
    historical["custo_aquisicao_brl"],
    historical["novos"]
)

drivers["campaign_investment_rate"] = series_divide(
    historical["investimento_campanha_brl"],
    historical["receita_liquida_brl"]
)

drivers["campaign_roi"] = series_divide(
    historical["ganho_liquido_brl"],
    historical["investimento_campanha_brl"]
)

drivers["dso"] = historical["dso"]

drivers["dio"] = historical["dio"]

drivers["dpo"] = historical["dpo"]

drivers["capex_rate"] = series_divide(
    historical["capex_brl"].abs(),
    historical["receita_liquida_brl"]
)

drivers["depreciation_rate"] = series_divide(
    fixed_assets_source["depreciacao_brl"].abs(),
    fixed_assets_source["imobilizado_inicial_brl"]
)

drivers["monthly_interest_rate"] = series_divide(
    debt_source["juros_brl"].abs(),
    debt_source["saldo_inicial_brl"]
)

drivers["debt_amortization"] = (
    debt_source["amortizacao_brl"].abs()
)

historical_ebt = (
    historical["ebit_brl"]
    - historical["juros_brl"].abs()
)

drivers["effective_tax_rate"] = series_divide(
    historical["ir_cs_brl"].abs(),
    historical_ebt.where(historical_ebt > 0)
)

driver_names = [
    column for column in drivers.columns
    if column != "mes"
]

# ============================================================
# 7. VALIDACAO DOS DRIVERS
# ============================================================

for column in driver_names:

    drivers[column] = pd.to_numeric(
        drivers[column],
        errors="raise"
    )

    if not np.isfinite(drivers[column]).all():

        raise ValueError(
            f"Invalid or missing historical driver: {column}"
        )

print(f"[OK] Historical drivers: {len(driver_names)}")

# ============================================================
# 8. MODELOS ESTATISTICOS
# ============================================================

def moving_average(values, horizon):

    history = list(
        np.asarray(values, dtype=float)
    )

    predictions = []

    for _ in range(horizon):

        prediction = np.mean(history[-3:])

        predictions.append(prediction)

        history.append(prediction)

    return np.asarray(predictions)


def linear_regression(values, horizon):

    values = np.asarray(
        values,
        dtype=float
    )

    x_train = np.arange(
        len(values)
    ).reshape(-1, 1)

    model = LinearRegression()

    model.fit(
        x_train,
        values
    )

    x_future = np.arange(
        len(values),
        len(values) + horizon
    ).reshape(-1, 1)

    return model.predict(x_future)


def seasonal_naive(values, horizon):

    history = list(
        np.asarray(values, dtype=float)
    )

    predictions = []

    for _ in range(horizon):

        prediction = history[-12]

        predictions.append(prediction)

        history.append(prediction)

    return np.asarray(predictions)


models = {
    "Moving Average 3M": moving_average,
    "Linear Regression": linear_regression,
    "Seasonal Naive": seasonal_naive
}

# ============================================================
# 9. METRICAS DE PERFORMANCE
# ============================================================

def calculate_error_metrics(actual, predicted):

    actual = np.asarray(actual, dtype=float)

    predicted = np.asarray(
        predicted,
        dtype=float
    )

    errors = actual - predicted

    mae = np.mean(
        np.abs(errors)
    )

    rmse = np.sqrt(
        np.mean(errors ** 2)
    )

    denominator = np.sum(
        np.abs(actual)
    )

    wape = (
        np.sum(np.abs(errors)) / denominator
        if denominator > 0
        else np.nan
    )

    bias = np.mean(
        predicted - actual
    )

    return mae, rmse, wape, bias

# ============================================================
# 10. LIMITES ECONOMICOS DOS DRIVERS
# ============================================================

# Limites estruturais para evitar projecoes impossiveis.
# Nao representam metas aprovadas pela administracao.

driver_bounds = {

    "sales_volume": (1, np.inf),

    "average_ticket": (0.01, np.inf),

    "revenue_deduction_rate": (0, 0.95),

    "cogs_rate": (0, 1),

    "personnel_cost": (0, np.inf),

    "administrative_cost": (0, np.inf),

    "marketing_opex_rate": (0, 1),

    "new_customers": (0, np.inf),

    "churn_rate": (0, 0.99),

    "purchase_frequency": (0, np.inf),

    "media_rate": (0, 1),

    "roas": (0, np.inf),

    "acquisition_cost_per_customer": (0, np.inf),

    "campaign_investment_rate": (0, 1),

    "campaign_roi": (-1, np.inf),

    "dso": (0, 365),

    "dio": (0, 365),

    "dpo": (0, 365),

    "capex_rate": (0, 1),

    "depreciation_rate": (0, 1),

    "monthly_interest_rate": (0, 1),

    "debt_amortization": (0, np.inf),

    "effective_tax_rate": (0, 1)

}


def apply_bounds(values, driver_name):

    lower, upper = driver_bounds[driver_name]

    return np.clip(
        values,
        lower,
        upper
    )

# ============================================================
# 11. WALK-FORWARD BACKTESTING
# ============================================================

performance_records = []

backtest_records = []

selected_models = {}

forecast_drivers = pd.DataFrame({
    "mes": FORECAST_DATES
})

print("\n" + "=" * 85)
print("STATISTICAL MODEL SELECTION")
print("=" * 85)

for driver_name in driver_names:

    values = drivers[driver_name].to_numpy()

    driver_results = []

    for model_name, model_function in models.items():

        actual_values = []

        predicted_values = []

        # Backtesting temporal de ate tres meses.
        # Cada janela usa somente informacoes anteriores
        # ao respectivo ponto de previsao.

        first_origin = (
            len(values) - BACKTEST_MONTHS
        )

        for origin in range(
            first_origin,
            len(values)
        ):

            train = values[:origin]

            horizon = min(
                FORECAST_HORIZON,
                len(values) - origin
            )

            actual = values[
                origin:origin + horizon
            ]

            predicted = model_function(
                train,
                horizon
            )

            predicted = apply_bounds(
                predicted,
                driver_name
            )

            actual_values.extend(actual)

            predicted_values.extend(predicted)

            for step in range(horizon):

                backtest_records.append({

                    "Driver": driver_name,

                    "Model": model_name,

                    "Training_End": (
                        drivers["mes"].iloc[origin - 1]
                    ),

                    "Forecast_Date": (
                        drivers["mes"].iloc[origin + step]
                    ),

                    "Horizon": step + 1,

                    "Actual": actual[step],

                    "Predicted": predicted[step],

                    "Error": (
                        predicted[step] - actual[step]
                    )

                })

        mae, rmse, wape, bias = (
            calculate_error_metrics(
                actual_values,
                predicted_values
            )
        )

        result = {

            "Driver": driver_name,

            "Model": model_name,

            "MAE": mae,

            "RMSE": rmse,

            "WAPE": wape,

            "Bias": bias,

            "Backtest_Observations": len(actual_values)

        }

        driver_results.append(result)

        performance_records.append(result)

    # Selecionar o menor MAE para cada driver.
    # RMSE funciona como criterio de desempate.

    best_result = min(

        driver_results,

        key=lambda result: (
            result["MAE"],
            result["RMSE"]
        )

    )

    best_model = best_result["Model"]

    selected_models[driver_name] = best_model

    future_values = models[best_model](
        values,
        FORECAST_HORIZON
    )

    future_values = apply_bounds(
        future_values,
        driver_name
    )

    forecast_drivers[driver_name] = future_values

    print(
        f"{driver_name:<35}"
        f"{best_model:<25}"
        f"MAE: {best_result['MAE']:,.4f}"
    )

# ============================================================
# 12. RELATORIOS DE PERFORMANCE ESTATISTICA
# ============================================================

model_performance = pd.DataFrame(
    performance_records
)

model_performance["Selected"] = (
    model_performance.apply(

        lambda row: (
            row["Model"]
            == selected_models[row["Driver"]]
        ),

        axis=1

    )
)

selected_performance = model_performance.loc[
    model_performance["Selected"]
].copy()

backtest_detail = pd.DataFrame(
    backtest_records
)

# ============================================================
# 13. PREMISSAS GERENCIAIS
# ============================================================

# Estas premissas podem ser alteradas futuramente.
# Nao representam decisoes reais de uma empresa.

management_assumptions = {

    "new_debt_brl": 0.00,

    "dividends_brl": 0.00,

    "equity_contribution_brl": 0.00,

    "other_investing_cash_flow_brl": 0.00

}

assumptions_report = pd.DataFrame([

    {
        "Assumption": key,
        "Value": value
    }

    for key, value in management_assumptions.items()

])

# ============================================================
# 14. SALDOS DE ABERTURA DO FORECAST
# ============================================================

last_actual = historical.iloc[-1]

opening = {

    "cash": float(
        last_actual["caixa_brl"]
    ),

    "receivables": float(
        last_actual["recebiveis_brl"]
    ),

    "inventory": float(
        last_actual["estoque_brl"]
    ),

    "fixed_assets": float(
        last_actual["imobilizado_liquido_brl"]
    ),

    "payables": float(
        last_actual["fornecedores_brl"]
    ),

    "debt": float(
        last_actual["divida_brl"]
    ),

    "equity": float(
        last_actual["patrimonio_liquido_brl"]
    ),

    "customers": int(
        last_actual["clientes_finais"]
    )

}

print("\n[OK] September 2026 opening balances loaded.")

# ============================================================
# 15. INTEGRATED FORECAST ENGINE
# ============================================================

forecast_records = []

for _, driver in forecast_drivers.iterrows():

    date = driver["mes"]

    days = date.days_in_month

    # --------------------------------------------------------
    # 15.1 - CLIENTES E RECEITA
    # --------------------------------------------------------

    opening_customers = opening["customers"]

    new_customers = max(
        0,
        int(round(driver["new_customers"]))
    )

    lost_customers = min(

        opening_customers,

        max(

            0,

            int(round(
                opening_customers
                * driver["churn_rate"]
            ))

        )

    )

    closing_customers = (
        opening_customers
        + new_customers
        - lost_customers
    )

    average_customers = (
        opening_customers
        + closing_customers
    ) / 2

    sales_volume = max(
        1,
        int(round(driver["sales_volume"]))
    )

    average_ticket = driver["average_ticket"]

    net_revenue = money(
        sales_volume * average_ticket
    )

    gross_revenue = money(

        net_revenue
        / (1 - driver["revenue_deduction_rate"])

    )

    deductions = money(
        gross_revenue - net_revenue
    )

    # --------------------------------------------------------
    # 15.2 - CUSTOS E DESPESAS OPERACIONAIS
    # --------------------------------------------------------

    cogs = money(
        net_revenue * driver["cogs_rate"]
    )

    gross_profit = money(
        net_revenue - cogs
    )

    personnel = money(
        driver["personnel_cost"]
    )

    administrative = money(
        driver["administrative_cost"]
    )

    marketing_opex = money(
        net_revenue
        * driver["marketing_opex_rate"]
    )

    opex = money(
        personnel
        + administrative
        + marketing_opex
    )

    ebitda = money(
        gross_profit - opex
    )

    # --------------------------------------------------------
    # 15.3 - CAPEX E DEPRECIACAO
    # --------------------------------------------------------

    capex = money(
        net_revenue * driver["capex_rate"]
    )

    depreciation = money(

        min(

            opening["fixed_assets"] + capex,

            opening["fixed_assets"]
            * driver["depreciation_rate"]

        )

    )

    closing_fixed_assets = money(

        opening["fixed_assets"]
        + capex
        - depreciation

    )

    ebit = money(
        ebitda - depreciation
    )

    # --------------------------------------------------------
    # 15.4 - ENDIVIDAMENTO E JUROS
    # --------------------------------------------------------

    new_debt = money(
        management_assumptions["new_debt_brl"]
    )

    amortization = money(

        min(

            opening["debt"] + new_debt,

            driver["debt_amortization"]

        )

    )

    closing_debt = money(

        opening["debt"]
        + new_debt
        - amortization

    )

    interest = money(

        opening["debt"]
        * driver["monthly_interest_rate"]

    )

    ebt = money(
        ebit - interest
    )

    # --------------------------------------------------------
    # 15.5 - TRIBUTOS E LUCRO LIQUIDO
    # --------------------------------------------------------

    income_tax = money(

        max(ebt, 0)
        * driver["effective_tax_rate"]

    )

    net_income = money(
        ebt - income_tax
    )

    # --------------------------------------------------------
    # 15.6 - CONTAS A RECEBER
    # --------------------------------------------------------

    # O DSO historico utiliza saldo medio.
    # Isolamos matematicamente o saldo final.

    target_average_receivables = (

        net_revenue
        * driver["dso"]
        / days

    )

    closing_receivables = money(

        np.clip(

            2 * target_average_receivables
            - opening["receivables"],

            0,

            opening["receivables"] + net_revenue

        )

    )

    customer_receipts = money(

        opening["receivables"]
        + net_revenue
        - closing_receivables

    )

    # --------------------------------------------------------
    # 15.7 - ESTOQUES E COMPRAS
    # --------------------------------------------------------

    target_average_inventory = (

        cogs
        * driver["dio"]
        / days

    )

    closing_inventory = money(

        max(

            0,

            opening["inventory"] - cogs,

            2 * target_average_inventory
            - opening["inventory"]

        )

    )

    purchases = money(

        cogs
        + closing_inventory
        - opening["inventory"]

    )

    # --------------------------------------------------------
    # 15.8 - CONTAS A PAGAR
    # --------------------------------------------------------

    target_average_payables = (

        purchases
        * driver["dpo"]
        / days

    )

    closing_payables = money(

        np.clip(

            2 * target_average_payables
            - opening["payables"],

            0,

            opening["payables"] + purchases

        )

    )

    supplier_payments = money(

        opening["payables"]
        + purchases
        - closing_payables

    )

    # --------------------------------------------------------
    # 15.9 - FLUXO DE CAIXA OPERACIONAL
    # --------------------------------------------------------

    variation_receivables = money(

        opening["receivables"]
        - closing_receivables

    )

    variation_inventory = money(

        opening["inventory"]
        - closing_inventory

    )

    variation_payables = money(

        closing_payables
        - opening["payables"]

    )

    operating_cash_flow = money(

        net_income

        + depreciation

        + variation_receivables

        + variation_inventory

        + variation_payables

    )

    # --------------------------------------------------------
    # 15.10 - INVESTIMENTOS
    # --------------------------------------------------------

    investing_cash_flow = money(

        -capex

        + management_assumptions[
            "other_investing_cash_flow_brl"
        ]

    )

    # --------------------------------------------------------
    # 15.11 - FINANCIAMENTOS
    # --------------------------------------------------------

    dividends = money(
        management_assumptions["dividends_brl"]
    )

    equity_contribution = money(
        management_assumptions[
            "equity_contribution_brl"
        ]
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

    closing_cash = money(

        opening["cash"]
        + net_cash_movement

    )

    free_cash_flow = money(

        operating_cash_flow
        - capex

    )

    # --------------------------------------------------------
    # 15.12 - PATRIMONIO LIQUIDO
    # --------------------------------------------------------

    closing_equity = money(

        opening["equity"]
        + net_income
        - dividends
        + equity_contribution

    )

    # --------------------------------------------------------
    # 15.13 - BALANCO PATRIMONIAL
    # --------------------------------------------------------

    total_assets = money(

        closing_cash

        + closing_receivables

        + closing_inventory

        + closing_fixed_assets

    )

    total_liabilities = money(

        closing_payables
        + closing_debt

    )

    total_liabilities_equity = money(

        total_liabilities
        + closing_equity

    )

    opening_assets = money(

        opening["cash"]

        + opening["receivables"]

        + opening["inventory"]

        + opening["fixed_assets"]

    )

    average_equity = (

        opening["equity"]
        + closing_equity

    ) / 2

    average_assets = (

        opening_assets
        + total_assets

    ) / 2

    # --------------------------------------------------------
    # 15.14 - MARKETING ANALYTICS
    # --------------------------------------------------------

    media_spend = money(

        net_revenue
        * driver["media_rate"]

    )

    attributed_revenue = money(

        media_spend
        * driver["roas"]

    )

    acquisition_cost = money(

        new_customers

        * driver[
            "acquisition_cost_per_customer"
        ]

    )

    campaign_investment = money(

        net_revenue

        * driver["campaign_investment_rate"]

    )

    campaign_net_gain = money(

        campaign_investment

        * driver["campaign_roi"]

    )

    # --------------------------------------------------------
    # 15.15 - KPIs OPERACIONAIS
    # --------------------------------------------------------

    churn = safe_divide(

        lost_customers,

        opening_customers

    )

    retention = 1 - churn

    customer_lifetime = safe_divide(
        1,
        churn
    )

    actual_ticket = safe_divide(
        net_revenue,
        sales_volume
    )

    purchase_frequency = (
        driver["purchase_frequency"]
    )

    ltv = (

        actual_ticket

        * purchase_frequency

        * customer_lifetime

    )

    cac = safe_divide(

        acquisition_cost,

        new_customers

    )

    # --------------------------------------------------------
    # 15.16 - WORKING CAPITAL ANALYTICS
    # --------------------------------------------------------

    actual_dso = safe_divide(

        (
            opening["receivables"]
            + closing_receivables
        ) / 2,

        net_revenue

    ) * days

    actual_dio = safe_divide(

        (
            opening["inventory"]
            + closing_inventory
        ) / 2,

        cogs

    ) * days

    actual_dpo = safe_divide(

        (
            opening["payables"]
            + closing_payables
        ) / 2,

        purchases

    ) * days

    cash_conversion_cycle = (

        actual_dso

        + actual_dio

        - actual_dpo

    )

    working_capital = money(

        closing_receivables

        + closing_inventory

        - closing_payables

    )

    net_debt = money(

        closing_debt
        - closing_cash

    )

    # --------------------------------------------------------
    # 15.17 - FINANCIAL MASTER RECORD
    # --------------------------------------------------------

    record = {

        "mes": date,

        "ano": date.year,

        "month_number": date.month,

        "quarter": str(date.to_period("Q")),

        "cenario": "FCST",

        "period_status": "FORECAST",

        "data_status": "FORECAST GENERATED",

        "days_in_period": days,

        "months_included": 1,

        # DRE

        "receita_bruta_brl": gross_revenue,

        "deducoes_brl": deductions,

        "receita_liquida_brl": net_revenue,

        "cmv_brl": cogs,

        "lucro_bruto_brl": gross_profit,

        "pessoal_brl": personnel,

        "administrativo_brl": administrative,

        "marketing_brl": marketing_opex,

        "opex_brl": opex,

        "ebitda_brl": ebitda,

        "depreciacao_brl": depreciation,

        "ebit_brl": ebit,

        "juros_brl": interest,

        "ebt_brl": ebt,

        "ir_cs_brl": income_tax,

        "lucro_liquido_brl": net_income,

        # BALANCE SHEET

        "caixa_brl": closing_cash,

        "recebiveis_brl": closing_receivables,

        "estoque_brl": closing_inventory,

        "imobilizado_liquido_brl": closing_fixed_assets,

        "ativo_brl": total_assets,

        "fornecedores_brl": closing_payables,

        "divida_brl": closing_debt,

        "patrimonio_liquido_brl": closing_equity,

        "passivo_pl_brl": total_liabilities_equity,

        "total_liabilities_brl": total_liabilities,

        "equity_opening_brl": opening["equity"],

        "equity_closing_brl": closing_equity,

        "assets_opening_brl": opening_assets,

        "average_assets_brl": average_assets,

        "average_equity_brl": average_equity,

        "inventory_opening_brl": opening["inventory"],

        "receivables_opening_brl": opening["receivables"],

        "payables_opening_brl": opening["payables"],

        "fixed_assets_opening_brl": opening["fixed_assets"],

        "debt_opening_brl": opening["debt"],

        # CASH FLOW

        "caixa_inicial_brl": opening["cash"],

        "dfc_net_income_brl": net_income,

        "dfc_depreciation_brl": depreciation,

        "variacao_cr_brl": variation_receivables,

        "variacao_estoque_brl": variation_inventory,

        "variacao_cp_brl": variation_payables,

        "fco_brl": operating_cash_flow,

        "fci_brl": investing_cash_flow,

        "financing_cash_flow_brl": financing_cash_flow,

        "caixa_final_brl": closing_cash,

        "free_cash_flow_brl": free_cash_flow,

        "net_cash_movement_brl": net_cash_movement,

        "capex_brl": capex,

        "compras_brl": purchases,

        "recebimentos_brl": customer_receipts,

        "pagamentos_fornecedores_brl": supplier_payments,

        "captacao_brl": new_debt,

        "amortizacao_brl": amortization,

        "dividends_brl": dividends,

        "equity_contribution_brl": equity_contribution,

        # CUSTOMERS AND MARKETING

        "vendas": sales_volume,

        "novos": new_customers,

        "perdidos": lost_customers,

        "clientes_iniciais": opening_customers,

        "clientes_finais": closing_customers,

        "customer_exposure": opening_customers,

        "frequency_weighted": (
            purchase_frequency * opening_customers
        ),

        "frequencia_mensal": purchase_frequency,

        "midia_brl": media_spend,

        "receita_atribuida_brl": attributed_revenue,

        "custo_aquisicao_brl": acquisition_cost,

        "investimento_campanha_brl": campaign_investment,

        "ganho_liquido_brl": campaign_net_gain,

        # PRIMARY KPIs

        "roi": safe_divide(
            campaign_net_gain,
            campaign_investment
        ),

        "roas": safe_divide(
            attributed_revenue,
            media_spend
        ),

        "cac_brl": cac,

        "kpi_ebitda_brl": ebitda,

        "margem_liquida": safe_divide(
            net_income,
            net_revenue
        ),

        "churn": churn,

        "ticket_medio_brl": actual_ticket,

        "ltv_receita_brl": ltv,

        "roe": safe_divide(
            net_income,
            average_equity
        ),

        # ADDITIONAL KPIs

        "ebitda_margin": safe_divide(
            ebitda,
            net_revenue
        ),

        "ltv_to_cac": safe_divide(
            ltv,
            cac
        ),

        "customer_retention_rate": retention,

        "customer_base_growth": safe_divide(
            closing_customers - opening_customers,
            opening_customers
        ),

        "customer_lifetime_months": customer_lifetime,

        "revenue_per_customer_brl": safe_divide(
            net_revenue,
            average_customers
        ),

        # PROFITABILITY

        "gross_margin": safe_divide(
            gross_profit,
            net_revenue
        ),

        "ebit_margin": safe_divide(
            ebit,
            net_revenue
        ),

        "roa": safe_divide(
            net_income,
            average_assets
        ),

        "asset_turnover": safe_divide(
            net_revenue,
            average_assets
        ),

        # CAPITAL STRUCTURE

        "net_debt_brl": net_debt,

        "working_capital_brl": working_capital,

        "debt_to_equity": safe_divide(
            closing_debt,
            closing_equity
        ),

        "debt_to_assets": safe_divide(
            closing_debt,
            total_assets
        ),

        "equity_ratio": safe_divide(
            closing_equity,
            total_assets
        ),

        "cash_to_debt": safe_divide(
            closing_cash,
            closing_debt
        ),

        "interest_coverage": safe_divide(
            ebit,
            interest
        ),

        # CASH FLOW KPIs

        "cash_conversion_ratio": safe_divide(
            operating_cash_flow,
            ebitda
        ),

        "free_cash_flow_margin": safe_divide(
            free_cash_flow,
            net_revenue
        ),

        "capex_to_revenue": safe_divide(
            capex,
            net_revenue
        ),

        # WORKING CAPITAL KPIs

        "dso": actual_dso,

        "dio": actual_dio,

        "dpo": actual_dpo,

        "cash_conversion_cycle": cash_conversion_cycle

    }

    forecast_records.append(record)

    # --------------------------------------------------------
    # 15.18 - ROLLFORWARD PARA O PROXIMO MES
    # --------------------------------------------------------

    opening = {

        "cash": closing_cash,

        "receivables": closing_receivables,

        "inventory": closing_inventory,

        "fixed_assets": closing_fixed_assets,

        "payables": closing_payables,

        "debt": closing_debt,

        "equity": closing_equity,

        "customers": closing_customers

    }

    print(
        f"[FORECAST] {date:%Y-%m} | "
        f"Revenue: R$ {net_revenue:,.2f} | "
        f"EBITDA: R$ {ebitda:,.2f} | "
        f"Cash: R$ {closing_cash:,.2f}"
    )

forecast = pd.DataFrame(
    forecast_records
)

# ============================================================
# 16. INTEGRACAO ACTUAL + FORECAST
# ============================================================

historical["cenario"] = "ACT"

historical["data_status"] = "ACTUAL AVAILABLE"

combined = pd.concat(

    [historical, forecast],

    ignore_index=True,

    sort=False

)

combined = combined.sort_values(
    "mes"
).reset_index(drop=True)

combined["ltm_ebitda_brl"] = (

    combined["ebitda_brl"]

    .rolling(12, min_periods=12)

    .sum()

)

combined["net_debt_to_ltm_ebitda"] = series_divide(

    combined["net_debt_brl"],

    combined["ltm_ebitda_brl"]

)

forecast = combined.loc[

    combined["cenario"] == "FCST"

].copy().reset_index(drop=True)

# ============================================================
# 17. DEMONSTRACOES FINANCEIRAS PROJETADAS
# ============================================================

dre_columns = [

    "mes",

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

    "lucro_liquido_brl",

    "depreciacao_brl",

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

    "ltv_to_cac",

    "customer_retention_rate",

    "customer_base_growth",

    "customer_lifetime_months",

    "revenue_per_customer_brl",

    "roa",

    "dso",

    "dio",

    "dpo",

    "cash_conversion_cycle",

    "net_debt_to_ltm_ebitda"

]

forecast_dre = forecast[dre_columns].copy()

forecast_bp = forecast[bp_columns].copy()

forecast_dfc = forecast[dfc_columns].copy()

forecast_kpis = forecast[kpi_columns].copy()

# ============================================================
# 18. CONSOLIDACAO DO QUARTO TRIMESTRE
# ============================================================

first = forecast.iloc[0]

last = forecast.iloc[-1]

quarter_record = {

    "quarter": "2026Q4",

    "cenario": "FCST",

    "months_included": 3,

    "mes": last["mes"]

}

for column in dre_columns[1:]:

    quarter_record[column] = forecast[column].sum()

for column in bp_columns[1:]:

    quarter_record[column] = last[column]

for column in [

    "fco_brl",

    "fci_brl",

    "financing_cash_flow_brl",

    "free_cash_flow_brl",

    "capex_brl",

    "vendas",

    "novos",

    "perdidos"

]:

    quarter_record[column] = forecast[column].sum()

quarter_record["caixa_inicial_brl"] = (
    first["caixa_inicial_brl"]
)

quarter_record["caixa_final_brl"] = (
    last["caixa_final_brl"]
)

quarter_record["clientes_iniciais"] = (
    first["clientes_iniciais"]
)

quarter_record["clientes_finais"] = (
    last["clientes_finais"]
)

quarter_record["ebitda_margin"] = safe_divide(

    quarter_record["ebitda_brl"],

    quarter_record["receita_liquida_brl"]

)

quarter_record["margem_liquida"] = safe_divide(

    quarter_record["lucro_liquido_brl"],

    quarter_record["receita_liquida_brl"]

)

quarter_record["roe"] = safe_divide(

    quarter_record["lucro_liquido_brl"],

    (
        first["equity_opening_brl"]
        + last["patrimonio_liquido_brl"]
    ) / 2

)

quarter_record["roi"] = safe_divide(

    forecast["ganho_liquido_brl"].sum(),

    forecast["investimento_campanha_brl"].sum()

)

quarter_record["roas"] = safe_divide(

    forecast["receita_atribuida_brl"].sum(),

    forecast["midia_brl"].sum()

)

quarter_record["cac_brl"] = safe_divide(

    forecast["custo_aquisicao_brl"].sum(),

    forecast["novos"].sum()

)

quarter_record["churn"] = safe_divide(

    forecast["perdidos"].sum(),

    forecast["customer_exposure"].sum()

)

quarter_record["ticket_medio_brl"] = safe_divide(

    quarter_record["receita_liquida_brl"],

    quarter_record["vendas"]

)

quarter_record["customer_lifetime_months"] = safe_divide(

    1,

    quarter_record["churn"]

)

quarter_frequency = safe_divide(

    forecast["frequency_weighted"].sum(),

    forecast["customer_exposure"].sum()

)

quarter_record["ltv_receita_brl"] = (

    quarter_record["ticket_medio_brl"]

    * quarter_frequency

    * quarter_record["customer_lifetime_months"]

)

quarterly_forecast = pd.DataFrame([
    quarter_record
])

# ============================================================
# 19. VALIDATION ENGINE
# ============================================================

validation_records = []


def validate(
    control,
    period,
    calculated,
    expected,
    tolerance=MONEY_TOLERANCE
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

        "Period": period,

        "Calculated": calculated,

        "Expected": expected,

        "Difference": difference,

        "Tolerance": tolerance,

        "Status": status

    })

# ============================================================
# 20. VALIDACAO INDEPENDENTE MENSAL
# ============================================================

for index, row in forecast.iterrows():

    period = row["mes"]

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
            "OPEX Composition",

            row["opex_brl"],

            row["pessoal_brl"]
            + row["administrativo_brl"]
            + row["marketing_brl"]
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
            "Direct vs Indirect Cash Flow",

            row["fco_brl"],

            row["recebimentos_brl"]
            - row["pagamentos_fornecedores_brl"]
            - row["opex_brl"]
            - row["juros_brl"]
            - row["ir_cs_brl"]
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
            "Free Cash Flow",

            row["free_cash_flow_brl"],

            row["fco_brl"]
            - row["capex_brl"]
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
        ),

        (
            "Customer Rollforward",

            row["clientes_finais"],

            row["clientes_iniciais"]
            + row["novos"]
            - row["perdidos"]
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
        )

    ]

    for control, calculated, expected in controls:

        validate(
            control,
            period,
            calculated,
            expected
        )

    # Continuidade mensal dos saldos patrimoniais.

    previous = (

        last_actual

        if index == 0

        else forecast.iloc[index - 1]

    )

    continuity_controls = {

        "caixa_inicial_brl": "caixa_brl",

        "equity_opening_brl": "patrimonio_liquido_brl",

        "receivables_opening_brl": "recebiveis_brl",

        "inventory_opening_brl": "estoque_brl",

        "payables_opening_brl": "fornecedores_brl",

        "fixed_assets_opening_brl": (
            "imobilizado_liquido_brl"
        ),

        "debt_opening_brl": "divida_brl",

        "clientes_iniciais": "clientes_finais"

    }

    for opening_column, closing_column in (
        continuity_controls.items()
    ):

        validate(

            f"Continuity - {opening_column}",

            period,

            row[opening_column],

            previous[closing_column]

        )

    # Saldos operacionais nao negativos.

    for column in [

        "recebiveis_brl",

        "estoque_brl",

        "imobilizado_liquido_brl",

        "fornecedores_brl",

        "divida_brl",

        "clientes_finais",

        "compras_brl",

        "recebimentos_brl",

        "pagamentos_fornecedores_brl"

    ]:

        validate(

            f"Nonnegative Balance - {column}",

            period,

            min(row[column], 0),

            0

        )

# ============================================================
# 21. VALIDACOES DO TRIMESTRE
# ============================================================

validate(

    "Quarterly Balance Sheet Equation",

    "2026Q4",

    quarter_record["ativo_brl"],

    quarter_record["passivo_pl_brl"]

)

validate(

    "Quarterly Cash Flow Equation",

    "2026Q4",

    quarter_record["caixa_final_brl"],

    quarter_record["caixa_inicial_brl"]

    + quarter_record["fco_brl"]

    + quarter_record["fci_brl"]

    + quarter_record["financing_cash_flow_brl"]

)

validate(

    "Forecast Horizon",

    "2026Q4",

    len(forecast),

    3,

    0

)

validate(

    "Combined Actual and Forecast",

    "ACT+FCST",

    len(combined),

    39,

    0

)

validate(

    "Selected Models",

    "Model Selection",

    len(selected_performance),

    len(driver_names),

    0

)

# ============================================================
# 22. VALIDACAO DOS LIMITES DOS DRIVERS
# ============================================================

for _, row in forecast_drivers.iterrows():

    for driver_name in driver_names:

        lower, upper = driver_bounds[driver_name]

        value = row[driver_name]

        violation = max(

            lower - value,

            value - upper,

            0

        )

        validate(

            f"Driver Bounds - {driver_name}",

            row["mes"],

            violation,

            0,

            1e-9

        )

# ============================================================
# 23. CONSOLIDACAO DAS VALIDACOES
# ============================================================

validation = pd.DataFrame(
    validation_records
)

exceptions = validation.loc[

    validation["Status"] != "PASS"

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

    (validation["Status"] == "PASS").sum()

)

failed_tests = int(

    (validation["Status"] == "FAIL").sum()

)

review_tests = int(

    (validation["Status"] == "REVIEW").sum()

)

pass_rate = passed_tests / total_tests

# ============================================================
# 24. RISK FLAGS
# ============================================================

risk_records = []

for _, row in forecast.iterrows():

    for metric, condition, description in [

        (
            "Cash Position",
            row["caixa_brl"] < 0,
            "Negative cash balance; funding required"
        ),

        (
            "EBITDA",
            row["ebitda_brl"] < 0,
            "Negative operating profitability"
        ),

        (
            "Net Income",
            row["lucro_liquido_brl"] < 0,
            "Forecast accounting loss"
        ),

        (
            "Equity",
            row["patrimonio_liquido_brl"] < 0,
            "Negative equity"
        ),

        (
            "Free Cash Flow",
            row["free_cash_flow_brl"] < 0,
            "Negative free cash flow"
        )

    ]:

        risk_records.append({

            "Period": row["mes"],

            "Metric": metric,

            "Status": (
                "ALERT" if condition else "OK"
            ),

            "Description": description

        })

risk_flags = pd.DataFrame(
    risk_records
)

# ============================================================
# 25. FORECAST VS PRIOR YEAR
# ============================================================

prior_year = historical.loc[

    historical["quarter"] == "2025Q4"

].copy()

comparison_metrics = [

    "receita_liquida_brl",

    "lucro_bruto_brl",

    "opex_brl",

    "ebitda_brl",

    "lucro_liquido_brl",

    "fco_brl",

    "free_cash_flow_brl",

    "capex_brl",

    "vendas",

    "novos"

]

comparison_records = []

for metric in comparison_metrics:

    actual = prior_year[metric].sum()

    projected = forecast[metric].sum()

    delta = projected - actual

    comparison_records.append({

        "Metric": metric,

        "Actual_Q4_2025": actual,

        "Forecast_Q4_2026": projected,

        "Variance": delta,

        "Variance_Pct": safe_divide(

            delta,

            abs(actual)

        )

    })

forecast_comparison = pd.DataFrame(
    comparison_records
)

# ============================================================
# 26. EXECUTIVE SUMMARY
# ============================================================

executive_summary = pd.DataFrame([

    ["Historical Months", len(historical)],

    ["Forecast Months", len(forecast)],

    ["Forecast Drivers", len(driver_names)],

    ["Candidate Models", len(models)],

    ["Models Evaluated", len(model_performance)],

    ["Backtest Predictions", len(backtest_detail)],

    ["Validation Tests", total_tests],

    ["Passed Tests", passed_tests],

    ["Failed Tests", failed_tests],

    ["Review Tests", review_tests],

    ["Pass Rate (%)", pass_rate * 100],

    ["Q4 Net Revenue (BRL)",
     quarter_record["receita_liquida_brl"]],

    ["Q4 EBITDA (BRL)",
     quarter_record["ebitda_brl"]],

    ["Q4 EBITDA Margin (%)",
     quarter_record["ebitda_margin"] * 100],

    ["Q4 Net Income (BRL)",
     quarter_record["lucro_liquido_brl"]],

    ["Q4 Net Margin (%)",
     quarter_record["margem_liquida"] * 100],

    ["Q4 Operating Cash Flow (BRL)",
     quarter_record["fco_brl"]],

    ["Q4 Free Cash Flow (BRL)",
     quarter_record["free_cash_flow_brl"]],

    ["December Cash (BRL)",
     last["caixa_brl"]],

    ["December Total Assets (BRL)",
     last["ativo_brl"]],

    ["December Equity (BRL)",
     last["patrimonio_liquido_brl"]],

    ["December Financial Debt (BRL)",
     last["divida_brl"]],

    ["December Customer Base",
     last["clientes_finais"]],

    ["Risk Alerts",
     int((risk_flags["Status"] == "ALERT").sum())]

], columns=[

    "Metric",

    "Value"

])

# ============================================================
# 27. METODOLOGIA E DOCUMENTACAO
# ============================================================

methodology = pd.DataFrame([

    [
        "Historical Window",
        "October 2023 to September 2026"
    ],

    [
        "Forecast Window",
        "October to December 2026"
    ],

    [
        "Forecast Approach",
        "Driver-based integrated financial planning"
    ],

    [
        "Candidate Models",
        "Moving Average 3M, Linear Regression, Seasonal Naive"
    ],

    [
        "Backtesting",
        "Walk-forward; horizons from one to three months"
    ],

    [
        "Model Selection",
        "Minimum MAE; RMSE as tie-breaker"
    ],

    [
        "Revenue",
        "Forecast sales volume multiplied by net average ticket"
    ],

    [
        "Working Capital",
        "Average balance DSO, DIO and DPO targets"
    ],

    [
        "Working Capital Constraints",
        "Nonnegative purchases, receipts and supplier payments"
    ],

    [
        "Income Tax",
        "Effective tax rate applied to positive EBT"
    ],

    [
        "Depreciation",
        "Forecast rate applied to opening fixed assets"
    ],

    [
        "Interest",
        "Forecast monthly interest rate on opening debt"
    ],

    [
        "New Debt",
        "Zero unless management assumption is changed"
    ],

    [
        "Cash Flow",
        "Indirect method with direct-method reconciliation"
    ],

    [
        "Equity",
        "Opening equity plus net income and equity movements"
    ],

    [
        "Customer Churn",
        "Lost customers divided by opening customer base"
    ],

    [
        "LTV",
        "Revenue-based lifetime value"
    ],

    [
        "Forecast Type",
        "Deterministic point forecast"
    ],

    [
        "Limitations",
        "Synthetic data; no external macroeconomic drivers"
    ],

    [
        "Uncertainty",
        "No statistical prediction intervals in this module"
    ]

], columns=[

    "Methodology",

    "Description"

])

# ============================================================
# 28. EXPORTACAO PROFISSIONAL PARA EXCEL
# ============================================================

percentage_columns = [

    "roi",

    "churn",

    "margem_liquida",

    "roe",

    "roa",

    "gross_margin",

    "ebit_margin",

    "ebitda_margin",

    "customer_retention_rate",

    "customer_base_growth",

    "debt_to_assets",

    "equity_ratio",

    "free_cash_flow_margin",

    "capex_to_revenue",

    "Variance_Pct",

    "WAPE",

    "revenue_deduction_rate",

    "cogs_rate",

    "marketing_opex_rate",

    "churn_rate",

    "media_rate",

    "campaign_investment_rate",

    "campaign_roi",

    "capex_rate",

    "depreciation_rate",

    "monthly_interest_rate",

    "effective_tax_rate"

]

multiple_columns = [

    "roas",

    "ltv_to_cac",

    "asset_turnover",

    "debt_to_equity",

    "cash_to_debt",

    "interest_coverage",

    "cash_conversion_ratio",

    "net_debt_to_ltm_ebitda"

]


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

        pass_format = workbook.add_format({

            "bg_color": "#C6EFCE",

            "font_color": "#006100"

        })

        fail_format = workbook.add_format({

            "bg_color": "#FFC7CE",

            "font_color": "#9C0006"

        })

        review_format = workbook.add_format({

            "bg_color": "#FFEB9C",

            "font_color": "#9C6500"

        })

        for sheet_name, dataframe in reports.items():

            dataframe.to_excel(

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

                len(dataframe),

                len(dataframe.columns) - 1

            )

            for index, column in enumerate(
                dataframe.columns
            ):

                worksheet.write(

                    0,

                    index,

                    column,

                    header_format

                )

                width = min(

                    max(

                        [len(str(column))]

                        + dataframe[column]
                        .astype(str)
                        .map(len)
                        .tolist()

                    ) + 3,

                    65

                )

                if column in percentage_columns:

                    fmt = percentage_format

                elif column in multiple_columns:

                    fmt = multiple_format

                elif column in [

                    "ano",

                    "month_number",

                    "days_in_period",

                    "months_included",

                    "vendas",

                    "novos",

                    "perdidos",

                    "clientes_iniciais",

                    "clientes_finais",

                    "Horizon",

                    "PASS",

                    "FAIL",

                    "REVIEW"

                ]:

                    fmt = integer_format

                elif pd.api.types.is_numeric_dtype(
                    dataframe[column]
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

            if (
                "Status" in dataframe.columns
                and len(dataframe) > 0
            ):

                col = dataframe.columns.get_loc(
                    "Status"
                )

                for status, fmt in [

                    ("PASS", pass_format),

                    ("OK", pass_format),

                    ("FAIL", fail_format),

                    ("ALERT", fail_format),

                    ("REVIEW", review_format)

                ]:

                    worksheet.conditional_format(

                        1,

                        col,

                        len(dataframe),

                        col,

                        {

                            "type": "cell",

                            "criteria": "equal to",

                            "value": f'"{status}"',

                            "format": fmt

                        }

                    )

# ============================================================
# 29. EXPORTACAO DO FORECAST
# ============================================================

forecast_path = (

    FORECAST_DIR

    / "08_Forecast_2026.xlsx"

)

export_excel(

    forecast_path,

    {

        "Executive_Summary": executive_summary,

        "Monthly_Forecast": forecast,

        "Quarterly_Forecast": quarterly_forecast,

        "Forecast_DRE": forecast_dre,

        "Forecast_Balance_Sheet": forecast_bp,

        "Forecast_Cash_Flow": forecast_dfc,

        "Forecast_KPIs": forecast_kpis,

        "Actual_vs_Forecast": combined,

        "Q4_YoY_Comparison": forecast_comparison,

        "Risk_Flags": risk_flags,

        "Methodology": methodology

    }

)

# ============================================================
# 30. EXPORTACAO DOS DRIVERS
# ============================================================

drivers_path = (

    FORECAST_DIR

    / "08_Forecast_Drivers.xlsx"

)

bounds_report = pd.DataFrame([

    {

        "Driver": name,

        "Lower_Bound": limits[0],

        "Upper_Bound": (
            limits[1]
            if np.isfinite(limits[1])
            else "Unbounded"
        )

    }

    for name, limits in driver_bounds.items()

])

export_excel(

    drivers_path,

    {

        "Historical_Drivers": drivers,

        "Forecast_Drivers": forecast_drivers,

        "Management_Assumptions": assumptions_report,

        "Driver_Bounds": bounds_report,

        "Selected_Models": selected_performance

    }

)

# ============================================================
# 31. EXPORTACAO DA PERFORMANCE ESTATISTICA
# ============================================================

performance_path = (

    FORECAST_DIR

    / "08_Model_Performance.xlsx"

)

export_excel(

    performance_path,

    {

        "Model_Performance": model_performance,

        "Selected_Models": selected_performance,

        "Backtest_Detail": backtest_detail,

        "Methodology": methodology

    }

)

# ============================================================
# 32. EXPORTACAO DAS VALIDACOES
# ============================================================

validation_path = (

    VALIDATION_DIR

    / "08_Forecast_Validation_Report.xlsx"

)

export_excel(

    validation_path,

    {

        "Executive_Summary": executive_summary,

        "Control_Summary": control_summary,

        "Detailed_Validation": validation,

        "Exceptions": exceptions,

        "Risk_Flags": risk_flags

    }

)

# ============================================================
# 33. EXPORTACAO CSV
# ============================================================

csv_path = (

    FORECAST_DIR

    / "08_Forecast_2026.csv"

)

forecast.to_csv(

    csv_path,

    index=False,

    encoding="utf-8-sig",

    date_format="%Y-%m-%d"

)

# ============================================================
# 34. CONFIGURACAO DOS GRAFICOS
# ============================================================

plt.close("all")

generated_charts = []

forecast_start = pd.Timestamp(
    "2026-09-30"
)


def money_formatter(value, position):

    return f"R$ {value / 1_000_000:,.2f}M"


def finish_chart(fig, ax, filename):

    ax.grid(True, alpha=0.25)

    fig.autofmt_xdate()

    fig.tight_layout()

    path = CHARTS_DIR / filename

    fig.savefig(

        path,

        dpi=200,

        bbox_inches="tight"

    )

    generated_charts.append(path)

    plt.show()


def forecast_chart(
    column,
    title,
    filename,
    unit="BRL"
):

    fig, ax = plt.subplots(
        figsize=(14, 6)
    )

    ax.plot(

        historical["mes"],

        historical[column],

        linewidth=2,

        label="Actual"

    )

    bridge = pd.concat(

        [

            historical.tail(1),

            forecast

        ],

        ignore_index=True

    )

    ax.plot(

        bridge["mes"],

        bridge[column],

        linestyle="--",

        linewidth=2.5,

        marker="o",

        label="Forecast"

    )

    ax.axvline(

        forecast_start,

        linestyle=":",

        linewidth=1.5,

        label="Forecast Cutoff"

    )

    ax.axvspan(

        forecast_start,

        FORECAST_DATES[-1],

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

    elif unit == "Days":

        ax.set_ylabel("Days")

    elif unit == "BRL/Customer":

        ax.yaxis.set_major_formatter(

            mtick.StrMethodFormatter(
                "R$ {x:,.2f}"
            )

        )

    else:

        ax.set_ylabel(unit)

    ax.set_title(

        title,

        fontsize=15,

        fontweight="bold"

    )

    ax.legend()

    finish_chart(

        fig,

        ax,

        filename

    )

# ============================================================
# 35. FINANCIAL FORECAST CHARTS
# ============================================================

chart_specs = [

    (
        "receita_liquida_brl",
        "Net Revenue | Actual vs Forecast",
        "08_01_Revenue_Forecast.png",
        "BRL"
    ),

    (
        "ebitda_brl",
        "EBITDA | Actual vs Forecast",
        "08_02_EBITDA_Forecast.png",
        "BRL"
    ),

    (
        "lucro_liquido_brl",
        "Net Income | Actual vs Forecast",
        "08_03_Net_Income_Forecast.png",
        "BRL"
    ),

    (
        "ebitda_margin",
        "EBITDA Margin | Actual vs Forecast",
        "08_04_EBITDA_Margin.png",
        "%"
    ),

    (
        "margem_liquida",
        "Net Profit Margin | Actual vs Forecast",
        "08_05_Net_Margin.png",
        "%"
    ),

    (
        "caixa_brl",
        "Cash Position | Actual vs Forecast",
        "08_06_Cash_Position.png",
        "BRL"
    ),

    (
        "fco_brl",
        "Operating Cash Flow | Forecast",
        "08_07_Operating_Cash_Flow.png",
        "BRL"
    ),

    (
        "free_cash_flow_brl",
        "Free Cash Flow | Forecast",
        "08_08_Free_Cash_Flow.png",
        "BRL"
    ),

    (
        "ativo_brl",
        "Total Assets | Actual vs Forecast",
        "08_09_Total_Assets.png",
        "BRL"
    ),

    (
        "patrimonio_liquido_brl",
        "Equity | Actual vs Forecast",
        "08_10_Equity.png",
        "BRL"
    ),

    (
        "divida_brl",
        "Financial Debt | Actual vs Forecast",
        "08_11_Financial_Debt.png",
        "BRL"
    ),

    (
        "working_capital_brl",
        "Working Capital | Forecast",
        "08_12_Working_Capital.png",
        "BRL"
    ),

    (
        "cash_conversion_cycle",
        "Cash Conversion Cycle | Forecast",
        "08_13_Cash_Conversion_Cycle.png",
        "Days"
    ),

    (
        "clientes_finais",
        "Customer Base | Actual vs Forecast",
        "08_14_Customer_Base.png",
        "Customers"
    ),

    (
        "ticket_medio_brl",
        "Average Ticket | Actual vs Forecast",
        "08_15_Average_Ticket.png",
        "BRL/Customer"
    ),

    (
        "churn",
        "Customer Churn | Actual vs Forecast",
        "08_16_Churn.png",
        "%"
    ),

    (
        "roi",
        "Campaign ROI | Actual vs Forecast",
        "08_17_ROI.png",
        "%"
    ),

    (
        "roe",
        "Return on Equity | Actual vs Forecast",
        "08_18_ROE.png",
        "%"
    )

]

for column, title, filename, unit in chart_specs:

    forecast_chart(

        column,

        title,

        filename,

        unit

    )

# ============================================================
# 36. MODEL SELECTION DISTRIBUTION
# ============================================================

model_counts = (

    selected_performance["Model"]

    .value_counts()

)

fig, ax = plt.subplots(
    figsize=(10, 6)
)

ax.bar(

    model_counts.index,

    model_counts.values

)

ax.set_title(

    "Statistical Model Selection by Driver",

    fontsize=15,

    fontweight="bold"

)

ax.set_ylabel(
    "Number of Selected Drivers"
)

for index, value in enumerate(
    model_counts.values
):

    ax.text(

        index,

        value,

        str(value),

        ha="center",

        va="bottom"

    )

finish_chart(

    fig,

    ax,

    "08_19_Model_Selection.png"

)

# ============================================================
# 37. BACKTEST PERFORMANCE - WAPE
# ============================================================

plot_data = (

    selected_performance

    .dropna(subset=["WAPE"])

    .sort_values("WAPE")

)

fig, ax = plt.subplots(
    figsize=(13, 10)
)

ax.barh(

    plot_data["Driver"],

    plot_data["WAPE"]

)

ax.xaxis.set_major_formatter(

    mtick.PercentFormatter(1)

)

ax.set_title(

    "Selected Models | Historical Backtest WAPE",

    fontsize=15,

    fontweight="bold"

)

ax.set_xlabel(
    "Weighted Absolute Percentage Error"
)

finish_chart(

    fig,

    ax,

    "08_20_Backtest_WAPE.png"

)

# ============================================================
# 38. Q4 2025 VS Q4 2026
# ============================================================

comparison_plot = forecast_comparison.loc[

    forecast_comparison["Metric"].isin([

        "receita_liquida_brl",

        "ebitda_brl",

        "lucro_liquido_brl",

        "fco_brl",

        "free_cash_flow_brl"

    ])

].copy()

fig, ax = plt.subplots(
    figsize=(13, 6)
)

x = np.arange(
    len(comparison_plot)
)

width = 0.35

ax.bar(

    x - width / 2,

    comparison_plot["Actual_Q4_2025"],

    width,

    label="Q4 2025 Actual"

)

ax.bar(

    x + width / 2,

    comparison_plot["Forecast_Q4_2026"],

    width,

    label="Q4 2026 Forecast"

)

ax.set_xticks(x)

ax.set_xticklabels(

    comparison_plot["Metric"],

    rotation=30

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(
        money_formatter
    )

)

ax.set_title(

    "Quarterly Forecast | Year-over-Year Comparison",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

finish_chart(

    fig,

    ax,

    "08_21_Quarterly_YoY.png"

)

# ============================================================
# 39. CONSOLE - EXECUTIVE SUMMARY
# ============================================================

print("\n" + "=" * 85)

print("FORECAST 2026 - EXECUTIVE SUMMARY")

print("=" * 85)

print(

    executive_summary.to_string(
        index=False
    )

)

# ============================================================
# 40. CONSOLE - MONTHLY FORECAST
# ============================================================

print("\n" + "=" * 85)

print("MONTHLY FORECAST - OCTOBER TO DECEMBER 2026")

print("=" * 85)

print(

    forecast[[

        "mes",

        "receita_liquida_brl",

        "ebitda_brl",

        "lucro_liquido_brl",

        "caixa_brl",

        "free_cash_flow_brl"

    ]].to_string(index=False)

)

# ============================================================
# 41. CONSOLE - STATISTICAL PERFORMANCE
# ============================================================

print("\n" + "=" * 85)

print("SELECTED STATISTICAL MODELS")

print("=" * 85)

print(

    selected_performance[[

        "Driver",

        "Model",

        "MAE",

        "RMSE",

        "WAPE"

    ]].to_string(index=False)

)

# ============================================================
# 42. CONSOLE - VALIDATION
# ============================================================

print("\n" + "=" * 85)

print("INDEPENDENT FORECAST VALIDATION")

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
# 43. CONSOLE - FINANCIAL RISK FLAGS
# ============================================================

print("\n" + "=" * 85)

print("FORECAST FINANCIAL RISK FLAGS")

print("=" * 85)

alerts = risk_flags.loc[

    risk_flags["Status"] == "ALERT"

]

if alerts.empty:

    print("No financial risk flags identified.")

else:

    print(

        alerts.to_string(index=False)

    )

# ============================================================
# 44. CONFIRMACAO DOS OUTPUTS
# ============================================================

print("\n" + "=" * 85)

print("GENERATED OUTPUTS")

print("=" * 85)

generated_reports = [

    forecast_path,

    drivers_path,

    performance_path,

    validation_path,

    csv_path

]

for path in generated_reports:

    print(f"\n{path.name}")

    print(f"Path: {path}")

    print(f"File exists: {path.exists()}")

print(f"\nCharts Directory:\n{CHARTS_DIR}")

print(

    f"Charts generated: "

    f"{sum(path.exists() for path in generated_charts)}"

)

print(

    f"\nProcessing time: "

    f"{time.perf_counter() - start_time:.2f} seconds"

)

# ============================================================
# 45. FINAL STATUS
# ============================================================

print("\n" + "=" * 85)

if failed_tests == 0 and review_tests == 0:

    print(

        "SUCCESS: Forecast 2026 generated "
        "and validated."

    )

    print(

        "INTEGRATED THREE-STATEMENT FORECAST COMPLETED."

    )

    print(

        "READY FOR MODULE 09 - LATEST ESTIMATE 2026."

    )

else:

    print(

        "WARNING: Review forecast exceptions "
        "before proceeding."

    )

print("=" * 85)

# ============================================================
# END OF MODULE 08
# FIA CONSULTING TECH
# ============================================================