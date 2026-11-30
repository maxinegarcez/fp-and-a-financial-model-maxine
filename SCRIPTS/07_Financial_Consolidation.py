# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 04:49:53 2026

@author: maxin
"""

# ============================================================
# FIA CONSULTING TECH
# FP&A FINANCIAL MODEL
# MODULE 07 - FINANCIAL CONSOLIDATION
# ============================================================

from pathlib import Path
import time
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick

start_time = time.perf_counter()

# ============================================================
# 1. CONFIGURACAO DO AMBIENTE
# ============================================================

pd.set_option("display.max_columns", None)
pd.set_option("display.max_rows", 150)
pd.set_option("display.width", 250)

pd.options.display.float_format = "{:,.2f}".format

BASE_DIR = Path(__file__).resolve().parent.parent

INPUT_DIR = BASE_DIR / "INPUT"
OUTPUT_DIR = BASE_DIR / "OUTPUT"

DRE_DIR = OUTPUT_DIR / "DRE"
BP_DIR = OUTPUT_DIR / "BALANCE_SHEET"
DFC_DIR = OUTPUT_DIR / "CASH_FLOW"
KPI_DIR = OUTPUT_DIR / "KPIS"

CONSOLIDATION_DIR = OUTPUT_DIR / "CONSOLIDATION"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"
CHARTS_DIR = OUTPUT_DIR / "CHARTS"

for directory in [

    CONSOLIDATION_DIR,
    VALIDATION_DIR,
    CHARTS_DIR

]:

    directory.mkdir(parents=True, exist_ok=True)

MONEY_TOLERANCE = 0.01
RATIO_TOLERANCE = 0.0001

print("=" * 85)
print("FIA CONSULTING TECH")
print("FP&A FINANCIAL MODEL")
print("MODULE 07 - FINANCIAL CONSOLIDATION")
print("=" * 85)

# ============================================================
# 2. FUNCAO DE IMPORTACAO
# ============================================================

def load_monthly_data(path, preferred_sheets, required_columns):

    if not path.exists():

        raise FileNotFoundError(
            f"File not found: {path}"
        )

    with pd.ExcelFile(
        path,
        engine="openpyxl"
    ) as workbook:

        available_sheets = workbook.sheet_names

        ordered_sheets = [

            sheet for sheet in preferred_sheets
            if sheet in available_sheets

        ]

        ordered_sheets += [

            sheet for sheet in available_sheets
            if sheet not in ordered_sheets

        ]

        for sheet in ordered_sheets:

            df = pd.read_excel(
                workbook,
                sheet_name=sheet
            )

            if not set(required_columns).issubset(df.columns):

                continue

            df["mes"] = (

                pd.to_datetime(
                    df["mes"],
                    errors="raise"
                )
                .dt.to_period("M")
                .dt.to_timestamp("M")

            )

            df = df.sort_values("mes").reset_index(drop=True)

            if df["mes"].duplicated().any():

                continue

            print(
                f"[LOADED] {path.name} | "
                f"{sheet} | {len(df)} rows"
            )

            return df

    raise ValueError(

        f"No compatible worksheet found in {path.name}. "
        f"Available sheets: {available_sheets}"

    )

# ============================================================
# 3. DEFINICAO DAS COLUNAS FINANCEIRAS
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

dfc_columns = [

    "caixa_inicial_brl",
    "lucro_liquido_brl",
    "depreciacao_brl",
    "variacao_cr_brl",
    "variacao_estoque_brl",
    "variacao_cp_brl",
    "fco_brl",
    "fci_brl",
    "fcf_brl",
    "caixa_final_brl"

]

primary_kpis = [

    "roi",
    "roas",
    "cac_brl",
    "ebitda_brl",
    "margem_liquida",
    "churn",
    "ticket_medio_brl",
    "ltv_receita_brl",
    "roe"

]

additional_kpis = [

    "ebitda_margin",
    "ltv_to_cac",
    "customer_retention_rate",
    "customer_base_growth",
    "customer_lifetime_months",
    "revenue_per_customer_brl"

]

all_kpis = primary_kpis + additional_kpis

# ============================================================
# 4. IMPORTACAO DOS MODULOS ANTERIORES
# ============================================================

dre = load_monthly_data(

    DRE_DIR / "03_Income_Statement_Actual.xlsx",

    ["Monthly_DRE"],

    ["mes"] + dre_columns

)

bp = load_monthly_data(

    BP_DIR / "04_Balance_Sheet_Actual.xlsx",

    ["Complete_BP", "Monthly_BP"],

    ["mes"] + bp_columns

)

dfc = load_monthly_data(

    DFC_DIR / "05_Cash_Flow_Statement_Actual.xlsx",

    ["Monthly_DFC", "Monthly_Cash_Flow"],

    ["mes"] + dfc_columns

)

kpi = load_monthly_data(

    KPI_DIR / "06_Financial_Operational_KPIs_Actual.xlsx",

    ["Monthly_KPIs"],

    ["mes"] + all_kpis

)

kpi_drivers = load_monthly_data(

    KPI_DIR / "06_Financial_Operational_KPIs_Actual.xlsx",

    ["Calculation_Drivers"],

    [

        "mes",
        "vendas",
        "novos",
        "perdidos",
        "clientes_iniciais",
        "clientes_finais",
        "customer_exposure",
        "frequency_weighted",
        "midia_brl",
        "receita_atribuida_brl",
        "custo_aquisicao_brl",
        "investimento_campanha_brl",
        "ganho_liquido_brl"

    ]

)

calendar = pd.read_excel(

    INPUT_DIR / "02_Calendario.xlsx",
    sheet_name="Dados",
    engine="openpyxl"

)

calendar["mes"] = (

    pd.to_datetime(calendar["mes"], errors="raise")
    .dt.to_period("M")
    .dt.to_timestamp("M")

)

calendar = calendar.sort_values("mes").reset_index(drop=True)

# ============================================================
# 5. VALIDACAO DO CALENDARIO
# ============================================================

historical_dates = pd.date_range(

    start="2023-10-31",
    periods=36,
    freq="ME"

)

opening_date = pd.Timestamp("2023-09-30")

complete_bp_dates = historical_dates.insert(
    0,
    opening_date
)

for name, dataframe in {

    "Income Statement": dre,
    "Cash Flow Statement": dfc,
    "Financial KPIs": kpi,
    "KPI Drivers": kpi_drivers

}.items():

    if not pd.DatetimeIndex(
        dataframe["mes"]
    ).equals(historical_dates):

        raise ValueError(
            f"Invalid historical calendar: {name}"
        )

if not pd.DatetimeIndex(
    bp["mes"]
).equals(complete_bp_dates):

    raise ValueError(
        "Balance Sheet must contain 36 months "
        "and one opening balance."
    )

expected_calendar = pd.date_range(

    start="2023-10-31",
    periods=51,
    freq="ME"

)

if not pd.DatetimeIndex(
    calendar["mes"]
).equals(expected_calendar):

    raise ValueError(
        "Invalid planning calendar."
    )

print("\n[OK] Historical and planning calendars validated.")

# ============================================================
# 6. PREPARACAO DO BALANCO PATRIMONIAL
# ============================================================

bp_prepared = bp[["mes"] + bp_columns].copy()

bp_prepared["equity_opening_brl"] = (

    bp_prepared["patrimonio_liquido_brl"].shift(1)

)

bp_prepared["equity_closing_brl"] = (

    bp_prepared["patrimonio_liquido_brl"]

)

bp_prepared["assets_opening_brl"] = (

    bp_prepared["ativo_brl"].shift(1)

)

bp_prepared["inventory_opening_brl"] = (

    bp_prepared["estoque_brl"].shift(1)

)

bp_prepared["receivables_opening_brl"] = (

    bp_prepared["recebiveis_brl"].shift(1)

)

bp_prepared["payables_opening_brl"] = (

    bp_prepared["fornecedores_brl"].shift(1)

)

bp_prepared = bp_prepared.iloc[1:].reset_index(drop=True)

# ============================================================
# 7. PREPARACAO DA DFC
# ============================================================

# Renomear campos repetidos para preservar a rastreabilidade.

dfc_prepared = dfc[["mes"] + dfc_columns].copy()

dfc_prepared = dfc_prepared.rename(columns={

    "lucro_liquido_brl": "dfc_net_income_brl",

    "depreciacao_brl": "dfc_depreciation_brl",

    "fcf_brl": "financing_cash_flow_brl"

})

# IMPORTANTE:
# fcf_brl na base original significa fluxo de financiamento.
# Free Cash Flow sera calculado separadamente.

# ============================================================
# 8. PREPARACAO DOS KPIs
# ============================================================

kpi_prepared = kpi[["mes"] + all_kpis].copy()

kpi_prepared = kpi_prepared.rename(columns={

    "ebitda_brl": "kpi_ebitda_brl"

})

driver_columns = [

    "mes",
    "vendas",
    "novos",
    "perdidos",
    "clientes_iniciais",
    "clientes_finais",
    "customer_exposure",
    "frequency_weighted",
    "midia_brl",
    "receita_atribuida_brl",
    "custo_aquisicao_brl",
    "investimento_campanha_brl",
    "ganho_liquido_brl"

]

drivers = kpi_drivers[driver_columns].copy()

# ============================================================
# 9. IMPORTACAO DO CAPEX E DAS COMPRAS
# ============================================================

fixed_assets = load_monthly_data(

    INPUT_DIR / "11_Ativo_Imobilizado.xlsx",

    ["Dados"],

    ["mes", "capex_brl"]

)

inventory = load_monthly_data(

    INPUT_DIR / "14_Estoques.xlsx",

    ["Dados"],

    ["mes", "compras_brl"]

)

for name, dataframe in {

    "Fixed Assets": fixed_assets,
    "Inventory": inventory

}.items():

    if not pd.DatetimeIndex(
        dataframe["mes"]
    ).equals(historical_dates):

        raise ValueError(
            f"Invalid historical calendar: {name}"
        )

# ============================================================
# 10. CONSTRUCAO DO FINANCIAL MASTER DATASET
# ============================================================

master = dre[["mes"] + dre_columns].copy()

for dataframe in [

    bp_prepared,
    dfc_prepared,
    kpi_prepared,
    drivers,
    fixed_assets[["mes", "capex_brl"]],
    inventory[["mes", "compras_brl"]]

]:

    master = master.merge(

        dataframe,

        on="mes",

        how="inner",

        validate="one_to_one"

    )

master = master.sort_values("mes").reset_index(drop=True)

if len(master) != 36:

    raise ValueError(
        "Financial Master Dataset must contain 36 months."
    )

numeric_columns = master.columns.drop("mes")

master[numeric_columns] = master[numeric_columns].apply(

    pd.to_numeric,
    errors="raise"

)

# ============================================================
# 11. DIMENSOES TEMPORAIS
# ============================================================

master["ano"] = master["mes"].dt.year

master["month_number"] = master["mes"].dt.month

master["quarter"] = (

    master["mes"].dt.to_period("Q").astype(str)

)

master["cenario"] = "ACT"

master["days_in_period"] = (

    master["mes"].dt.days_in_month

)

master["months_included"] = 1

# ============================================================
# 12. FUNCAO DE DIVISAO SEGURA
# ============================================================

def safe_divide(numerator, denominator):

    return numerator.div(

        denominator.replace(0, np.nan)

    )

# ============================================================
# 13. MOTOR DE CALCULO DOS INDICADORES CONSOLIDADOS
# ============================================================

def calculate_financial_metrics(dataframe):

    df = dataframe.copy()

    # --------------------------------------------------------
    # ESTRUTURA PATRIMONIAL
    # --------------------------------------------------------

    df["total_liabilities_brl"] = (

        df["fornecedores_brl"]
        + df["divida_brl"]

    )

    df["net_debt_brl"] = (

        df["divida_brl"]
        - df["caixa_brl"]

    )

    df["working_capital_brl"] = (

        df["recebiveis_brl"]
        + df["estoque_brl"]
        - df["fornecedores_brl"]

    )

    df["average_equity_brl"] = (

        df["equity_opening_brl"]
        + df["equity_closing_brl"]

    ) / 2

    df["average_assets_brl"] = (

        df["assets_opening_brl"]
        + df["ativo_brl"]

    ) / 2

    # --------------------------------------------------------
    # RENTABILIDADE
    # --------------------------------------------------------

    df["gross_margin"] = safe_divide(

        df["lucro_bruto_brl"],
        df["receita_liquida_brl"]

    )

    df["ebitda_margin"] = safe_divide(

        df["ebitda_brl"],
        df["receita_liquida_brl"]

    )

    df["ebit_margin"] = safe_divide(

        df["ebit_brl"],
        df["receita_liquida_brl"]

    )

    df["margem_liquida"] = safe_divide(

        df["lucro_liquido_brl"],
        df["receita_liquida_brl"]

    )

    df["roe"] = safe_divide(

        df["lucro_liquido_brl"],
        df["average_equity_brl"]

    )

    df["roa"] = safe_divide(

        df["lucro_liquido_brl"],
        df["average_assets_brl"]

    )

    df["asset_turnover"] = safe_divide(

        df["receita_liquida_brl"],
        df["average_assets_brl"]

    )

    # --------------------------------------------------------
    # ENDIVIDAMENTO
    # --------------------------------------------------------

    df["debt_to_equity"] = safe_divide(

        df["divida_brl"],
        df["patrimonio_liquido_brl"]

    )

    df["debt_to_assets"] = safe_divide(

        df["divida_brl"],
        df["ativo_brl"]

    )

    df["equity_ratio"] = safe_divide(

        df["patrimonio_liquido_brl"],
        df["ativo_brl"]

    )

    df["cash_to_debt"] = safe_divide(

        df["caixa_brl"],
        df["divida_brl"]

    )

    df["interest_coverage"] = safe_divide(

        df["ebit_brl"],
        df["juros_brl"].abs()

    )

    # --------------------------------------------------------
    # FLUXO DE CAIXA
    # --------------------------------------------------------

    df["free_cash_flow_brl"] = (

        df["fco_brl"]
        - df["capex_brl"].abs()

    )

    df["net_cash_movement_brl"] = (

        df["fco_brl"]
        + df["fci_brl"]
        + df["financing_cash_flow_brl"]

    )

    df["cash_conversion_ratio"] = safe_divide(

        df["fco_brl"],
        df["ebitda_brl"]

    )

    df["free_cash_flow_margin"] = safe_divide(

        df["free_cash_flow_brl"],
        df["receita_liquida_brl"]

    )

    df["capex_to_revenue"] = safe_divide(

        df["capex_brl"].abs(),
        df["receita_liquida_brl"]

    )

    # --------------------------------------------------------
    # WORKING CAPITAL
    # --------------------------------------------------------

    average_receivables = (

        df["receivables_opening_brl"]
        + df["recebiveis_brl"]

    ) / 2

    average_inventory = (

        df["inventory_opening_brl"]
        + df["estoque_brl"]

    ) / 2

    average_payables = (

        df["payables_opening_brl"]
        + df["fornecedores_brl"]

    ) / 2

    df["dso"] = (

        safe_divide(

            average_receivables,
            df["receita_liquida_brl"]

        ) * df["days_in_period"]

    )

    df["dio"] = (

        safe_divide(

            average_inventory,
            df["cmv_brl"].abs()

        ) * df["days_in_period"]

    )

    df["dpo"] = (

        safe_divide(

            average_payables,
            df["compras_brl"].abs()

        ) * df["days_in_period"]

    )

    df["cash_conversion_cycle"] = (

        df["dso"]
        + df["dio"]
        - df["dpo"]

    )

    # --------------------------------------------------------
    # MARKETING E CLIENTES
    # --------------------------------------------------------

    df["roi"] = safe_divide(

        df["ganho_liquido_brl"],
        df["investimento_campanha_brl"]

    )

    df["roas"] = safe_divide(

        df["receita_atribuida_brl"],
        df["midia_brl"]

    )

    df["cac_brl"] = safe_divide(

        df["custo_aquisicao_brl"],
        df["novos"]

    )

    df["churn"] = safe_divide(

        df["perdidos"],
        df["customer_exposure"]

    )

    df["ticket_medio_brl"] = safe_divide(

        df["receita_liquida_brl"],
        df["vendas"]

    )

    df["frequencia_mensal"] = safe_divide(

        df["frequency_weighted"],
        df["customer_exposure"]

    )

    df["customer_lifetime_months"] = safe_divide(

        pd.Series(1.0, index=df.index),
        df["churn"]

    )

    df["ltv_receita_brl"] = (

        df["ticket_medio_brl"]
        * df["frequencia_mensal"]
        * df["customer_lifetime_months"]

    )

    df["ltv_to_cac"] = safe_divide(

        df["ltv_receita_brl"],
        df["cac_brl"]

    )

    df["customer_retention_rate"] = (

        1 - df["churn"]

    )

    df["customer_base_growth"] = safe_divide(

        df["clientes_finais"]
        - df["clientes_iniciais"],

        df["clientes_iniciais"]

    )

    average_customers = (

        df["clientes_iniciais"]
        + df["clientes_finais"]

    ) / 2

    df["revenue_per_customer_brl"] = safe_divide(

        df["receita_liquida_brl"],
        average_customers

    )

    return df

# ============================================================
# 14. CALCULO DO MASTER DATASET MENSAL
# ============================================================

master_monthly = calculate_financial_metrics(master)

master_monthly["period_status"] = "CLOSED MONTH"

# ============================================================
# 15. REGRAS DE CONSOLIDACAO
# ============================================================

# DRE e DFC: fluxos acumulados.
# Balanco Patrimonial: saldo de fechamento.
# Saldos iniciais: primeiro registro do periodo.
# KPIs: recalculados a partir dos componentes.

flow_columns = dre_columns + [

    "dfc_net_income_brl",
    "dfc_depreciation_brl",
    "variacao_cr_brl",
    "variacao_estoque_brl",
    "variacao_cp_brl",
    "fco_brl",
    "fci_brl",
    "financing_cash_flow_brl",
    "capex_brl",
    "compras_brl",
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
    "days_in_period",
    "months_included"

]

opening_columns = [

    "caixa_inicial_brl",
    "equity_opening_brl",
    "assets_opening_brl",
    "inventory_opening_brl",
    "receivables_opening_brl",
    "payables_opening_brl",
    "clientes_iniciais"

]

closing_columns = bp_columns + [

    "caixa_final_brl",
    "equity_closing_brl",
    "clientes_finais",
    "mes"

]

aggregation_rules = {

    column: "sum"

    for column in flow_columns

}

aggregation_rules.update({

    column: "first"

    for column in opening_columns

})

aggregation_rules.update({

    column: "last"

    for column in closing_columns

})

# ============================================================
# 16. MOTOR DE CONSOLIDACAO
# ============================================================

def consolidate_financial_data(dataframe, period):

    result = (

        dataframe
        .sort_values("mes")
        .groupby(period, as_index=False)
        .agg(aggregation_rules)

    )

    result = calculate_financial_metrics(result)

    result["cenario"] = "ACT"

    return result

# ============================================================
# 17. CONSOLIDACAO TRIMESTRAL
# ============================================================

master_quarterly = consolidate_financial_data(

    master_monthly,

    "quarter"

)

master_quarterly["period_status"] = np.where(

    master_quarterly["months_included"] == 3,

    "FULL QUARTER",

    "PARTIAL QUARTER"

)

# ============================================================
# 18. CONSOLIDACAO ANUAL
# ============================================================

master_annual = consolidate_financial_data(

    master_monthly,

    "ano"

)

master_annual["period_status"] = np.where(

    master_annual["months_included"] == 12,

    "FULL YEAR",

    "PARTIAL YEAR"

)

# ============================================================
# 19. ROLLING 12 MONTHS - LTM
# ============================================================

ltm_records = []

for position in range(11, len(master_monthly)):

    window = master_monthly.iloc[

        position - 11:position + 1

    ].copy()

    window["ltm_period"] = (

        window["mes"].iloc[-1].strftime("%Y-%m")

    )

    consolidated = consolidate_financial_data(

        window,

        "ltm_period"

    )

    ltm_records.append(consolidated)

master_ltm = pd.concat(

    ltm_records,

    ignore_index=True

)

master_ltm["period_status"] = "ROLLING 12 MONTHS"

# ============================================================
# 20. NET DEBT / LTM EBITDA
# ============================================================

master_ltm["net_debt_to_ltm_ebitda"] = safe_divide(

    master_ltm["net_debt_brl"],

    master_ltm["ebitda_brl"]

)

master_monthly = master_monthly.merge(

    master_ltm[[

        "mes",
        "net_debt_to_ltm_ebitda"

    ]],

    on="mes",

    how="left",

    validate="one_to_one"

)

# ============================================================
# 21. ANALISE VERTICAL DA DRE
# ============================================================

def vertical_income_statement(dataframe, period):

    result = dataframe[[period]].copy()

    for column in dre_columns:

        result[column] = safe_divide(

            dataframe[column],

            dataframe["receita_liquida_brl"]

        )

    return result


vertical_dre_monthly = vertical_income_statement(

    master_monthly,

    "mes"

)

vertical_dre_quarterly = vertical_income_statement(

    master_quarterly,

    "quarter"

)

vertical_dre_annual = vertical_income_statement(

    master_annual,

    "ano"

)

# ============================================================
# 22. ANALISE VERTICAL DO BALANCO
# ============================================================

def vertical_balance_sheet(dataframe, period):

    result = dataframe[[period]].copy()

    for column in bp_columns:

        result[column] = safe_divide(

            dataframe[column],

            dataframe["ativo_brl"]

        )

    return result


vertical_bp_monthly = vertical_balance_sheet(

    master_monthly,

    "mes"

)

vertical_bp_quarterly = vertical_balance_sheet(

    master_quarterly,

    "quarter"

)

vertical_bp_annual = vertical_balance_sheet(

    master_annual,

    "ano"

)

# ============================================================
# 23. ANALISE HORIZONTAL
# ============================================================

analysis_columns = [

    "receita_bruta_brl",
    "receita_liquida_brl",
    "cmv_brl",
    "lucro_bruto_brl",
    "opex_brl",
    "ebitda_brl",
    "ebit_brl",
    "lucro_liquido_brl",
    "ativo_brl",
    "caixa_brl",
    "divida_brl",
    "patrimonio_liquido_brl",
    "working_capital_brl",
    "fco_brl",
    "free_cash_flow_brl",
    "capex_brl",
    "clientes_finais",
    "vendas"

]


def horizontal_analysis(dataframe, period, lag):

    result = dataframe[[period]].copy()

    for column in analysis_columns:

        previous = dataframe[column].shift(lag)

        result[column] = safe_divide(

            dataframe[column] - previous,

            previous.abs()

        )

    return result


mom_analysis = horizontal_analysis(

    master_monthly,

    "mes",

    1

)

yoy_analysis = horizontal_analysis(

    master_monthly,

    "mes",

    12

)

qoq_analysis = horizontal_analysis(

    master_quarterly,

    "quarter",

    1

)

# ============================================================
# 24. COMPARACAO YTD - PERIODOS EQUIVALENTES
# ============================================================

ytd_records = []

for year in [2024, 2025, 2026]:

    subset = master_monthly.loc[

        (master_monthly["ano"] == year)

        &

        (master_monthly["month_number"] <= 9)

    ].copy()

    if len(subset) == 9:

        consolidated = consolidate_financial_data(

            subset,

            "ano"

        )

        ytd_records.append(consolidated)

ytd_comparison = pd.concat(

    ytd_records,

    ignore_index=True

)

ytd_comparison["period_status"] = "JAN-SEP YTD"

ytd_growth = horizontal_analysis(

    ytd_comparison,

    "ano",

    1

)

# ============================================================
# 25. PREPARACAO DO CALENDARIO DE PLANEJAMENTO
# ============================================================

planning_calendar = calendar[["mes"]].copy()

planning_calendar["ano"] = (

    planning_calendar["mes"].dt.year

)

planning_calendar["quarter"] = (

    planning_calendar["mes"]
    .dt.to_period("Q")
    .astype(str)

)

planning_calendar["cenario"] = np.select(

    [

        planning_calendar["mes"] <= pd.Timestamp(
            "2026-09-30"
        ),

        planning_calendar["mes"] <= pd.Timestamp(
            "2026-12-31"
        )

    ],

    [

        "ACT",

        "FCST"

    ],

    default="BUD"

)

planning_calendar["data_status"] = np.where(

    planning_calendar["cenario"] == "ACT",

    "ACTUAL AVAILABLE",

    "PENDING MODEL"

)

# ============================================================
# 26. PLANNING MASTER DATASET - 51 MESES
# ============================================================

planning_master = planning_calendar.merge(

    master_monthly.drop(columns=[

        "ano",
        "quarter",
        "cenario"

    ]),

    on="mes",

    how="left",

    validate="one_to_one"

)

# Valores futuros permanecem vazios.
# Nenhuma projecao sera fabricada nesta etapa.

# ============================================================
# 27. ESTRUTURA DO LATEST ESTIMATE 2026
# ============================================================

latest_estimate_template = planning_master.loc[

    planning_master["ano"] == 2026

].copy()

latest_estimate_template["source_scenario"] = (

    latest_estimate_template["cenario"]

)

latest_estimate_template["cenario"] = "LE"

# ============================================================
# 28. FORMATO LONG PARA APLICACAO WEB
# ============================================================

# Formato tidy data:
# Data | Cenario | Categoria | Indicador | Valor

percentage_metrics = [

    "roi",
    "gross_margin",
    "ebitda_margin",
    "ebit_margin",
    "margem_liquida",
    "roe",
    "roa",
    "debt_to_assets",
    "equity_ratio",
    "churn",
    "customer_retention_rate",
    "customer_base_growth",
    "free_cash_flow_margin",
    "capex_to_revenue"

]

multiple_metrics = [

    "roas",
    "ltv_to_cac",
    "asset_turnover",
    "debt_to_equity",
    "cash_to_debt",
    "interest_coverage",
    "cash_conversion_ratio",
    "net_debt_to_ltm_ebitda"

]

days_metrics = [

    "dso",
    "dio",
    "dpo",
    "cash_conversion_cycle"

]

metric_categories = {

    "Income Statement": dre_columns,

    "Balance Sheet": bp_columns + [

        "total_liabilities_brl",
        "net_debt_brl",
        "working_capital_brl"

    ],

    "Cash Flow": [

        "caixa_inicial_brl",
        "fco_brl",
        "fci_brl",
        "financing_cash_flow_brl",
        "free_cash_flow_brl",
        "caixa_final_brl",
        "capex_brl",
        "net_cash_movement_brl"

    ],

    "Financial KPIs": [

        "gross_margin",
        "ebitda_margin",
        "ebit_margin",
        "margem_liquida",
        "roe",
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
        "net_debt_to_ltm_ebitda"

    ],

    "Working Capital": days_metrics,

    "Operational KPIs": [

        "roi",
        "roas",
        "cac_brl",
        "churn",
        "ticket_medio_brl",
        "ltv_receita_brl",
        "ltv_to_cac",
        "customer_retention_rate",
        "customer_base_growth",
        "customer_lifetime_months",
        "revenue_per_customer_brl",
        "clientes_finais",
        "novos",
        "perdidos",
        "vendas"

    ]

}

metric_dictionary_records = []

for category, metrics in metric_categories.items():

    for metric in metrics:

        if metric in percentage_metrics:

            unit = "%"

        elif metric in multiple_metrics:

            unit = "x"

        elif metric in days_metrics:

            unit = "Days"

        elif metric.endswith("_brl"):

            unit = "BRL"

        elif metric == "customer_lifetime_months":

            unit = "Months"

        else:

            unit = "Units"

        metric_dictionary_records.append({

            "category": category,
            "metric": metric,
            "unit": unit

        })

metric_dictionary = pd.DataFrame(

    metric_dictionary_records

).drop_duplicates(subset=["metric"])

long_metrics = metric_dictionary["metric"].tolist()

master_long = planning_master.melt(

    id_vars=[

        "mes",
        "ano",
        "quarter",
        "cenario",
        "data_status"

    ],

    value_vars=long_metrics,

    var_name="metric",

    value_name="value"

)

master_long = master_long.merge(

    metric_dictionary,

    on="metric",

    how="left",

    validate="many_to_one"

)

master_long = master_long[[

    "mes",
    "ano",
    "quarter",
    "cenario",
    "data_status",
    "category",
    "metric",
    "unit",
    "value"

]]

# ============================================================
# 29. MOTOR DE VALIDACAO
# ============================================================

validation_records = []


def validate_values(

    control,

    periods,

    calculated,

    reference,

    tolerance=MONEY_TOLERANCE

):

    calculated = np.asarray(

        calculated,

        dtype=float

    )

    reference = np.asarray(

        reference,

        dtype=float

    )

    if not (

        len(periods)
        == len(calculated)
        == len(reference)

    ):

        raise ValueError(

            f"Invalid validation dimensions: {control}"

        )

    for period, calc, ref in zip(

        periods,

        calculated,

        reference

    ):

        difference = calc - ref

        if not np.isfinite(calc) or not np.isfinite(ref):

            status = "REVIEW"

        elif abs(difference) <= tolerance + 1e-9:

            status = "PASS"

        else:

            status = "FAIL"

        validation_records.append({

            "Control": control,

            "Period": period,

            "Calculated": calc,

            "Reference": ref,

            "Difference": difference,

            "Tolerance": tolerance,

            "Status": status

        })

# ============================================================
# 30. VALIDACOES CRUZADAS DAS DEMONSTRACOES
# ============================================================

def validate_financial_statements(dataframe, period, label):

    dates = dataframe[period]

    validate_values(

        f"{label} - Balance Sheet Equation",

        dates,

        dataframe["ativo_brl"],

        dataframe["total_liabilities_brl"]
        + dataframe["patrimonio_liquido_brl"]

    )

    validate_values(

        f"{label} - Assets Composition",

        dates,

        dataframe["ativo_brl"],

        dataframe["caixa_brl"]
        + dataframe["recebiveis_brl"]
        + dataframe["estoque_brl"]
        + dataframe["imobilizado_liquido_brl"]

    )

    validate_values(

        f"{label} - Cash Flow vs Balance Sheet",

        dates,

        dataframe["caixa_final_brl"],

        dataframe["caixa_brl"]

    )

    validate_values(

        f"{label} - Net Income Reconciliation",

        dates,

        dataframe["lucro_liquido_brl"],

        dataframe["dfc_net_income_brl"]

    )

    validate_values(

        f"{label} - Depreciation Reconciliation",

        dates,

        dataframe["depreciacao_brl"],

        dataframe["dfc_depreciation_brl"]

    )

    validate_values(

        f"{label} - Cash Flow Equation",

        dates,

        dataframe["caixa_inicial_brl"]
        + dataframe["net_cash_movement_brl"],

        dataframe["caixa_final_brl"]

    )

    validate_values(

        f"{label} - Equity Rollforward",

        dates,

        dataframe["equity_opening_brl"]
        + dataframe["lucro_liquido_brl"],

        dataframe["equity_closing_brl"]

    )

    validate_values(

        f"{label} - EBITDA Equation",

        dates,

        dataframe["ebit_brl"]
        + dataframe["depreciacao_brl"],

        dataframe["ebitda_brl"]

    )

    validate_values(

        f"{label} - Customer Rollforward",

        dates,

        dataframe["clientes_iniciais"]
        + dataframe["novos"]
        - dataframe["perdidos"],

        dataframe["clientes_finais"],

        0

    )


validate_financial_statements(

    master_monthly,

    "mes",

    "Monthly"

)

validate_financial_statements(

    master_quarterly,

    "quarter",

    "Quarterly"

)

validate_financial_statements(

    master_annual,

    "ano",

    "Annual"

)

validate_financial_statements(

    master_ltm,

    "ltm_period",

    "LTM"

)

# ============================================================
# 31. CONCILIACAO DOS 15 KPIs COM O MODULO 06
# ============================================================

for column in all_kpis:

    tolerance = (

        MONEY_TOLERANCE

        if column.endswith("_brl")

        else RATIO_TOLERANCE

    )

    validate_values(

        f"KPI Reconciliation - {column}",

        master_monthly["mes"],

        master_monthly[column],

        kpi[column],

        tolerance

    )

# ============================================================
# 32. VALIDACAO DOS FLUXOS CONSOLIDADOS
# ============================================================

for column in flow_columns:

    validate_values(

        f"Quarterly Consolidation - {column}",

        master_quarterly["quarter"],

        master_quarterly[column],

        master_monthly.groupby("quarter")[column]
        .sum()
        .to_numpy()

    )

    validate_values(

        f"Annual Consolidation - {column}",

        master_annual["ano"],

        master_annual[column],

        master_monthly.groupby("ano")[column]
        .sum()
        .to_numpy()

    )

# ============================================================
# 33. VALIDACAO DOS SALDOS DE FECHAMENTO
# ============================================================

for column in bp_columns:

    validate_values(

        f"Quarterly Closing Balance - {column}",

        master_quarterly["quarter"],

        master_quarterly[column],

        master_monthly.groupby("quarter")[column]
        .last()
        .to_numpy()

    )

    validate_values(

        f"Annual Closing Balance - {column}",

        master_annual["ano"],

        master_annual[column],

        master_monthly.groupby("ano")[column]
        .last()
        .to_numpy()

    )

# ============================================================
# 34. VALIDACAO DO PLANNING MASTER
# ============================================================

validate_values(

    "Planning Calendar - Total Months",

    ["Calendar"],

    [len(planning_master)],

    [51],

    0

)

for scenario, expected_count in {

    "ACT": 36,

    "FCST": 3,

    "BUD": 12

}.items():

    actual_count = (

        planning_master["cenario"] == scenario

    ).sum()

    validate_values(

        f"Planning Calendar - {scenario}",

        [scenario],

        [actual_count],

        [expected_count],

        0

    )

future_rows = planning_master.loc[

    planning_master["cenario"] != "ACT"

]

validate_values(

    "Future Periods - No Fabricated Financial Data",

    ["Future Periods"],

    [

        future_rows[dre_columns + bp_columns]
        .notna()
        .sum()
        .sum()

    ],

    [0],

    0

)

# ============================================================
# 35. CONSOLIDACAO DAS VALIDACOES
# ============================================================

validation = pd.DataFrame(validation_records)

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

pass_rate = (

    passed_tests / total_tests

    if total_tests else 0

)

# ============================================================
# 36. EXECUTIVE SUMMARY
# ============================================================

latest = master_monthly.iloc[-1]

latest_ltm = master_ltm.iloc[-1]

executive_summary = pd.DataFrame([

    ["Historical Months", len(master_monthly)],

    ["Historical Quarters", len(master_quarterly)],

    ["Annual Periods", len(master_annual)],

    ["LTM Periods", len(master_ltm)],

    ["Planning Calendar Months", len(planning_master)],

    ["Forecast Months", 3],

    ["Budget Months", 12],

    ["Master Dataset Columns", len(master_monthly.columns)],

    ["Long Dataset Rows", len(master_long)],

    ["Validation Tests", total_tests],

    ["Passed Tests", passed_tests],

    ["Failed Tests", failed_tests],

    ["Review Tests", review_tests],

    ["Pass Rate (%)", pass_rate * 100],

    ["LTM Net Revenue (BRL)",
     latest_ltm["receita_liquida_brl"]],

    ["LTM EBITDA (BRL)",
     latest_ltm["ebitda_brl"]],

    ["LTM Net Income (BRL)",
     latest_ltm["lucro_liquido_brl"]],

    ["LTM EBITDA Margin (%)",
     latest_ltm["ebitda_margin"] * 100],

    ["LTM Net Profit Margin (%)",
     latest_ltm["margem_liquida"] * 100],

    ["LTM ROE (%)",
     latest_ltm["roe"] * 100],

    ["LTM ROA (%)",
     latest_ltm["roa"] * 100],

    ["Total Assets (BRL)",
     latest["ativo_brl"]],

    ["Equity (BRL)",
     latest["patrimonio_liquido_brl"]],

    ["Cash Position (BRL)",
     latest["caixa_brl"]],

    ["Net Debt (BRL)",
     latest["net_debt_brl"]],

    ["Working Capital (BRL)",
     latest["working_capital_brl"]],

    ["LTM Free Cash Flow (BRL)",
     latest_ltm["free_cash_flow_brl"]],

    ["Net Debt / LTM EBITDA (x)",
     latest_ltm["net_debt_to_ltm_ebitda"]],

    ["DSO (Days)", latest_ltm["dso"]],

    ["DIO (Days)", latest_ltm["dio"]],

    ["DPO (Days)", latest_ltm["dpo"]],

    ["Cash Conversion Cycle (Days)",
     latest_ltm["cash_conversion_cycle"]],

    ["Customer Base", latest["clientes_finais"]]

], columns=[

    "Metric",

    "Value"

])

# ============================================================
# 37. MANAGEMENT SCORECARD
# ============================================================

scorecard_columns = [

    "receita_liquida_brl",
    "lucro_bruto_brl",
    "ebitda_brl",
    "lucro_liquido_brl",
    "gross_margin",
    "ebitda_margin",
    "margem_liquida",
    "roe",
    "roa",
    "caixa_brl",
    "ativo_brl",
    "patrimonio_liquido_brl",
    "net_debt_brl",
    "working_capital_brl",
    "fco_brl",
    "free_cash_flow_brl",
    "dso",
    "dio",
    "dpo",
    "cash_conversion_cycle",
    "clientes_finais",
    "roi",
    "roas",
    "cac_brl",
    "churn",
    "ticket_medio_brl",
    "ltv_receita_brl",
    "ltv_to_cac"

]

management_scorecard = (

    master_monthly
    .set_index("mes")[scorecard_columns]
    .T

)

management_scorecard.columns = (

    management_scorecard.columns.strftime("%Y-%m")

)

management_scorecard.index.name = "Metric"

management_scorecard = management_scorecard.reset_index()

# ============================================================
# 38. DICIONARIO DAS PREMISSAS METODOLOGICAS
# ============================================================

methodology = pd.DataFrame([

    [
        "Consolidation Scope",
        "Single synthetic company; temporal consolidation"
    ],

    [
        "Income Statement",
        "Sum of period flows"
    ],

    [
        "Balance Sheet",
        "Closing balances; no summation of stocks"
    ],

    [
        "Cash Flow Statement",
        "Sum of period cash flows"
    ],

    [
        "Financial KPIs",
        "Recalculated using consolidated drivers"
    ],

    [
        "Free Cash Flow",
        "Operating cash flow less CAPEX"
    ],

    [
        "Financing Cash Flow",
        "Original source field fcf_brl"
    ],

    [
        "DSO",
        "Average receivables / Net revenue * Period days"
    ],

    [
        "DIO",
        "Average inventory / COGS * Period days"
    ],

    [
        "DPO",
        "Average payables / Purchases * Period days"
    ],

    [
        "Cash Conversion Cycle",
        "DSO + DIO - DPO"
    ],

    [
        "ROE",
        "Net income / Average opening and closing equity"
    ],

    [
        "ROA",
        "Net income / Average opening and closing assets"
    ],

    [
        "LTV",
        "Revenue-based LTV using monthly churn"
    ],

    [
        "Churn",
        "Exposure-weighted monthly churn"
    ],

    [
        "Horizontal Analysis",
        "(Current - Previous) / Absolute previous value"
    ],

    [
        "Vertical Income Statement",
        "Each line divided by net revenue"
    ],

    [
        "Vertical Balance Sheet",
        "Each line divided by total assets"
    ],

    [
        "LTM",
        "Rolling 12 complete historical months"
    ],

    [
        "YTD",
        "Comparable January to September periods"
    ],

    [
        "ACT",
        "October 2023 to September 2026"
    ],

    [
        "FCST",
        "October to December 2026"
    ],

    [
        "LE",
        "2026 actual plus forecast"
    ],

    [
        "BUD",
        "January to December 2027"
    ],

    [
        "Future Financial Values",
        "Undefined until forecast and budget execution"
    ]

], columns=[

    "Methodology",

    "Description"

])

# ============================================================
# 39. FUNCAO DE EXPORTACAO PARA EXCEL
# ============================================================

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

            worksheet.set_row(0, 30)

            worksheet.autofilter(

                0,

                0,

                len(dataframe),

                len(dataframe.columns) - 1

            )

            analysis_sheet = (

                sheet_name.startswith("Vertical_")

                or sheet_name in [

                    "MoM_Analysis",

                    "YoY_Analysis",

                    "QoQ_Analysis",

                    "YTD_Growth"

                ]

            )

            for index, column in enumerate(dataframe.columns):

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

                if (

                    analysis_sheet

                    and index > 0

                ):

                    fmt = percentage_format

                elif column in percentage_metrics:

                    fmt = percentage_format

                elif column in multiple_metrics:

                    fmt = multiple_format

                elif column in [

                    "ano",

                    "month_number",

                    "months_included",

                    "days_in_period",

                    "clientes_finais",

                    "clientes_iniciais",

                    "novos",

                    "perdidos",

                    "vendas",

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

            # Formato individual das linhas do scorecard.

            if sheet_name == "Management_Scorecard":

                for row, metric in enumerate(

                    dataframe["Metric"],

                    start=1

                ):

                    if metric in percentage_metrics:

                        fmt = percentage_format

                    elif metric in multiple_metrics:

                        fmt = multiple_format

                    else:

                        fmt = number_format

                    for col in range(

                        1,

                        len(dataframe.columns)

                    ):

                        value = dataframe.iloc[row - 1, col]

                        if pd.notna(value) and np.isfinite(value):

                            worksheet.write_number(

                                row,

                                col,

                                float(value),

                                fmt

                            )

            # Formato do dataset longo conforme a unidade.

            if sheet_name == "Financial_Long":

                value_col = dataframe.columns.get_loc("value")

                for row, (value, unit) in enumerate(

                    zip(

                        dataframe["value"],

                        dataframe["unit"]

                    ),

                    start=1

                ):

                    if pd.isna(value):

                        continue

                    if unit == "%":

                        fmt = percentage_format

                    elif unit == "x":

                        fmt = multiple_format

                    elif unit == "Units":

                        fmt = integer_format

                    else:

                        fmt = number_format

                    worksheet.write_number(

                        row,

                        value_col,

                        float(value),

                        fmt

                    )

            # Formatacao condicional das validacoes.

            if (

                "Status" in dataframe.columns

                and len(dataframe) > 0

            ):

                col = dataframe.columns.get_loc("Status")

                for status, fmt in [

                    ("PASS", pass_format),

                    ("FAIL", fail_format),

                    ("REVIEW", review_format)

                ]:

                    worksheet.conditional_format(

                        1,

                        col,

                        len(dataframe),

                        col,

                        {

                            "type": "text",

                            "criteria": "containing",

                            "value": status,

                            "format": fmt

                        }

                    )

# ============================================================
# 40. EXPORTACAO DO FINANCIAL MASTER DATASET
# ============================================================

master_report_path = (

    CONSOLIDATION_DIR

    / "07_Financial_Master_Dataset.xlsx"

)

export_excel(

    master_report_path,

    {

        "Executive_Summary": executive_summary,

        "Monthly_Master": master_monthly,

        "Quarterly_Master": master_quarterly,

        "Annual_Master": master_annual,

        "LTM_Master": master_ltm,

        "Management_Scorecard": management_scorecard,

        "Financial_Long": master_long,

        "Metric_Dictionary": metric_dictionary,

        "Methodology": methodology

    }

)

# ============================================================
# 41. EXPORTACAO DAS ANALISES FINANCEIRAS
# ============================================================

analysis_report_path = (

    CONSOLIDATION_DIR

    / "07_Financial_Analysis.xlsx"

)

export_excel(

    analysis_report_path,

    {

        "Vertical_DRE_Monthly": vertical_dre_monthly,

        "Vertical_DRE_Quarterly": vertical_dre_quarterly,

        "Vertical_DRE_Annual": vertical_dre_annual,

        "Vertical_BP_Monthly": vertical_bp_monthly,

        "Vertical_BP_Quarterly": vertical_bp_quarterly,

        "Vertical_BP_Annual": vertical_bp_annual,

        "MoM_Analysis": mom_analysis,

        "YoY_Analysis": yoy_analysis,

        "QoQ_Analysis": qoq_analysis,

        "YTD_Comparison": ytd_comparison,

        "YTD_Growth": ytd_growth

    }

)

# ============================================================
# 42. EXPORTACAO DA BASE DE PLANEJAMENTO
# ============================================================

planning_report_path = (

    CONSOLIDATION_DIR

    / "07_Planning_Master_Template.xlsx"

)

export_excel(

    planning_report_path,

    {

        "Planning_Calendar": planning_calendar,

        "Planning_Master": planning_master,

        "Latest_Estimate_2026": latest_estimate_template,

        "Methodology": methodology

    }

)

# ============================================================
# 43. EXPORTACAO DAS VALIDACOES
# ============================================================

validation_report_path = (

    VALIDATION_DIR

    / "07_Consolidation_Validation_Report.xlsx"

)

export_excel(

    validation_report_path,

    {

        "Executive_Summary": executive_summary,

        "Control_Summary": control_summary,

        "Detailed_Validation": validation,

        "Exceptions": exceptions

    }

)

# ============================================================
# 44. EXPORTACAO CSV PARA FUTURA APLICACAO WEB
# ============================================================

csv_master_path = (

    CONSOLIDATION_DIR

    / "07_Financial_Master_Monthly.csv"

)

csv_long_path = (

    CONSOLIDATION_DIR

    / "07_Financial_Master_Long.csv"

)

master_monthly.to_csv(

    csv_master_path,

    index=False,

    encoding="utf-8-sig",

    date_format="%Y-%m-%d"

)

master_long.to_csv(

    csv_long_path,

    index=False,

    encoding="utf-8-sig",

    date_format="%Y-%m-%d"

)

# ============================================================
# 45. CONFIGURACAO DOS GRAFICOS
# ============================================================

plt.close("all")

generated_charts = []


def money_formatter(value, position):

    return f"R$ {value / 1_000_000:,.2f}M"


def finish_chart(fig, ax, filename):

    ax.grid(True, alpha=0.25)

    fig.autofmt_xdate()

    fig.tight_layout()

    chart_path = CHARTS_DIR / filename

    fig.savefig(

        chart_path,

        dpi=200,

        bbox_inches="tight"

    )

    generated_charts.append(chart_path)

    plt.show()


def line_chart(

    dataframe,

    x_column,

    series,

    title,

    filename,

    unit="BRL"

):

    fig, ax = plt.subplots(figsize=(14, 6))

    for column, label in series:

        ax.plot(

            dataframe[x_column],

            dataframe[column],

            linewidth=2,

            label=label

        )

    if unit == "BRL":

        ax.yaxis.set_major_formatter(

            mtick.FuncFormatter(money_formatter)

        )

    elif unit == "%":

        ax.yaxis.set_major_formatter(

            mtick.PercentFormatter(1.0)

        )

    elif unit == "Days":

        ax.set_ylabel("Days")

    elif unit == "x":

        ax.set_ylabel("Multiple (x)")

    ax.set_title(

        title,

        fontsize=15,

        fontweight="bold"

    )

    ax.legend()

    finish_chart(fig, ax, filename)

# ============================================================
# 46. GRAFICO 01 - INTEGRATED PROFITABILITY
# ============================================================

line_chart(

    master_monthly,

    "mes",

    [

        ("receita_liquida_brl", "Net Revenue"),

        ("lucro_bruto_brl", "Gross Profit"),

        ("ebitda_brl", "EBITDA"),

        ("lucro_liquido_brl", "Net Income")

    ],

    "Integrated Financial Performance",

    "07_01_Integrated_Profitability.png"

)

# ============================================================
# 47. GRAFICO 02 - LTM PROFITABILITY
# ============================================================

line_chart(

    master_ltm,

    "mes",

    [

        ("receita_liquida_brl", "LTM Revenue"),

        ("ebitda_brl", "LTM EBITDA"),

        ("lucro_liquido_brl", "LTM Net Income")

    ],

    "Rolling 12 Months | Financial Performance",

    "07_02_LTM_Profitability.png"

)

# ============================================================
# 48. GRAFICO 03 - PROFITABILITY MARGINS
# ============================================================

line_chart(

    master_ltm,

    "mes",

    [

        ("gross_margin", "Gross Margin"),

        ("ebitda_margin", "EBITDA Margin"),

        ("ebit_margin", "EBIT Margin"),

        ("margem_liquida", "Net Profit Margin")

    ],

    "LTM Profitability Margins",

    "07_03_LTM_Margins.png",

    "%"

)

# ============================================================
# 49. GRAFICO 04 - RETURN ON CAPITAL
# ============================================================

line_chart(

    master_ltm,

    "mes",

    [

        ("roe", "Return on Equity"),

        ("roa", "Return on Assets")

    ],

    "LTM Return on Equity and Assets",

    "07_04_Return_on_Capital.png",

    "%"

)

# ============================================================
# 50. GRAFICO 05 - CASH GENERATION
# ============================================================

line_chart(

    master_monthly,

    "mes",

    [

        ("fco_brl", "Operating Cash Flow"),

        ("free_cash_flow_brl", "Free Cash Flow"),

        ("lucro_liquido_brl", "Net Income")

    ],

    "Cash Generation vs Accounting Profit",

    "07_05_Cash_Generation.png"

)

# ============================================================
# 51. GRAFICO 06 - LTM CASH GENERATION
# ============================================================

line_chart(

    master_ltm,

    "mes",

    [

        ("fco_brl", "LTM Operating Cash Flow"),

        ("free_cash_flow_brl", "LTM Free Cash Flow")

    ],

    "Rolling 12 Months | Cash Generation",

    "07_06_LTM_Cash_Generation.png"

)

# ============================================================
# 52. GRAFICO 07 - CAPITAL STRUCTURE
# ============================================================

line_chart(

    master_monthly,

    "mes",

    [

        ("ativo_brl", "Total Assets"),

        ("patrimonio_liquido_brl", "Equity"),

        ("total_liabilities_brl", "Total Liabilities")

    ],

    "Capital Structure Evolution",

    "07_07_Capital_Structure.png"

)

# ============================================================
# 53. GRAFICO 08 - NET DEBT AND LIQUIDITY
# ============================================================

line_chart(

    master_monthly,

    "mes",

    [

        ("caixa_brl", "Cash"),

        ("divida_brl", "Financial Debt"),

        ("net_debt_brl", "Net Debt")

    ],

    "Liquidity and Net Debt Evolution",

    "07_08_Liquidity_Net_Debt.png"

)

# ============================================================
# 54. GRAFICO 09 - WORKING CAPITAL
# ============================================================

line_chart(

    master_monthly,

    "mes",

    [

        ("recebiveis_brl", "Receivables"),

        ("estoque_brl", "Inventory"),

        ("fornecedores_brl", "Payables"),

        ("working_capital_brl", "Working Capital")

    ],

    "Operating Working Capital",

    "07_09_Working_Capital.png"

)

# ============================================================
# 55. GRAFICO 10 - CASH CONVERSION CYCLE
# ============================================================

line_chart(

    master_ltm,

    "mes",

    [

        ("dso", "DSO"),

        ("dio", "DIO"),

        ("dpo", "DPO"),

        ("cash_conversion_cycle", "Cash Conversion Cycle")

    ],

    "LTM Working Capital Efficiency",

    "07_10_Cash_Conversion_Cycle.png",

    "Days"

)

# ============================================================
# 56. GRAFICO 11 - YOY REVENUE AND EBITDA GROWTH
# ============================================================

line_chart(

    yoy_analysis,

    "mes",

    [

        ("receita_liquida_brl", "Revenue Growth"),

        ("ebitda_brl", "EBITDA Growth"),

        ("lucro_liquido_brl", "Net Income Growth")

    ],

    "Year-over-Year Financial Growth",

    "07_11_YoY_Growth.png",

    "%"

)

# ============================================================
# 57. GRAFICO 12 - QUARTERLY PERFORMANCE
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

x = np.arange(len(master_quarterly))

width = 0.25

for offset, column, label in [

    (-width, "receita_liquida_brl", "Net Revenue"),

    (0, "ebitda_brl", "EBITDA"),

    (width, "lucro_liquido_brl", "Net Income")

]:

    ax.bar(

        x + offset,

        master_quarterly[column],

        width,

        label=label

    )

ax.set_xticks(x)

ax.set_xticklabels(

    master_quarterly["quarter"],

    rotation=45

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(money_formatter)

)

ax.set_title(

    "Quarterly Financial Performance",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

finish_chart(

    fig,

    ax,

    "07_12_Quarterly_Performance.png"

)

# ============================================================
# 58. GRAFICO 13 - YTD COMPARABLE PERFORMANCE
# ============================================================

fig, ax = plt.subplots(figsize=(12, 6))

x = np.arange(len(ytd_comparison))

width = 0.25

for offset, column, label in [

    (-width, "receita_liquida_brl", "Net Revenue"),

    (0, "ebitda_brl", "EBITDA"),

    (width, "lucro_liquido_brl", "Net Income")

]:

    ax.bar(

        x + offset,

        ytd_comparison[column],

        width,

        label=label

    )

ax.set_xticks(x)

ax.set_xticklabels(

    ytd_comparison["ano"].astype(str)

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(money_formatter)

)

ax.set_title(

    "Comparable YTD Performance | January - September",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

finish_chart(

    fig,

    ax,

    "07_13_YTD_Performance.png"

)

# ============================================================
# 59. GRAFICO 14 - NET DEBT / LTM EBITDA
# ============================================================

line_chart(

    master_ltm,

    "mes",

    [

        ("net_debt_to_ltm_ebitda", "Net Debt / LTM EBITDA")

    ],

    "Financial Leverage | Net Debt to LTM EBITDA",

    "07_14_Financial_Leverage.png",

    "x"

)

# ============================================================
# 60. GRAFICO 15 - PLANNING TIMELINE
# ============================================================

fig, ax = plt.subplots(figsize=(15, 4))

scenario_positions = {

    "ACT": 0,

    "FCST": 1,

    "BUD": 2

}

for scenario, position in scenario_positions.items():

    subset = planning_calendar.loc[

        planning_calendar["cenario"] == scenario

    ]

    ax.scatter(

        subset["mes"],

        np.full(len(subset), position),

        s=65,

        label=scenario

    )

ax.set_yticks([0, 1, 2])

ax.set_yticklabels([

    "Actual",

    "Forecast",

    "Budget"

])

ax.set_title(

    "FP&A Planning Timeline | 2023 - 2027",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

finish_chart(

    fig,

    ax,

    "07_15_Planning_Timeline.png"

)

# ============================================================
# 61. RESULTADOS NO CONSOLE
# ============================================================

print("\n" + "=" * 85)

print("FINANCIAL CONSOLIDATION - EXECUTIVE SUMMARY")

print("=" * 85)

print(

    executive_summary.to_string(index=False)

)

# ============================================================
# 62. RESULTADO ANUAL CONSOLIDADO
# ============================================================

print("\n" + "=" * 85)

print("ANNUAL FINANCIAL CONSOLIDATION")

print("=" * 85)

print(

    master_annual[[

        "ano",

        "months_included",

        "period_status",

        "receita_liquida_brl",

        "ebitda_brl",

        "lucro_liquido_brl",

        "ativo_brl",

        "caixa_brl",

        "free_cash_flow_brl"

    ]].to_string(index=False)

)

# ============================================================
# 63. RESULTADO YTD
# ============================================================

print("\n" + "=" * 85)

print("COMPARABLE YTD PERFORMANCE")

print("=" * 85)

print(

    ytd_comparison[[

        "ano",

        "receita_liquida_brl",

        "ebitda_brl",

        "lucro_liquido_brl",

        "fco_brl",

        "free_cash_flow_brl"

    ]].to_string(index=False)

)

# ============================================================
# 64. PLANNING CALENDAR SUMMARY
# ============================================================

print("\n" + "=" * 85)

print("PLANNING CALENDAR SUMMARY")

print("=" * 85)

print(

    planning_calendar.groupby("cenario")

    .agg(

        Months=("mes", "count"),

        Start_Date=("mes", "min"),

        End_Date=("mes", "max")

    )

    .to_string()

)

# ============================================================
# 65. VALIDACAO FINAL
# ============================================================

print("\n" + "=" * 85)

print("INDEPENDENT CONSOLIDATION VALIDATION")

print("=" * 85)

print(f"Validation tests: {total_tests:,}")

print(f"Passed tests: {passed_tests:,}")

print(f"Failed tests: {failed_tests:,}")

print(f"Review tests: {review_tests:,}")

print(f"Pass rate: {pass_rate:.2%}")

if exceptions.empty:

    print("No exceptions identified.")

else:

    print("\nExceptions by control:")

    print(

        exceptions.groupby(["Control", "Status"])

        .size()

        .to_string()

    )

    print("\nFirst 30 exceptions:")

    print(

        exceptions.head(30).to_string(index=False)

    )

# ============================================================
# 66. CONFIRMACAO DOS OUTPUTS
# ============================================================

print("\n" + "=" * 85)

print("GENERATED OUTPUTS")

print("=" * 85)

generated_reports = [

    master_report_path,

    analysis_report_path,

    planning_report_path,

    validation_report_path,

    csv_master_path,

    csv_long_path

]

for report in generated_reports:

    print(f"\n{report.name}")

    print(f"Path: {report}")

    print(f"File exists: {report.exists()}")

print(f"\nCharts Directory:\n{CHARTS_DIR}")

print(

    f"Charts generated: "

    f"{sum(path.exists() for path in generated_charts)}"

)

print(

    f"\nProcessing time: "

    f"{time.perf_counter() - start_time:.2f} seconds"

)

print("\n" + "=" * 85)

if failed_tests == 0 and review_tests == 0:

    print(

        "SUCCESS: Financial Master Dataset "
        "consolidated and validated."

    )

    print(

        "HISTORICAL FINANCIAL CONSOLIDATION COMPLETED."

    )

    print(

        "READY FOR MODULE 08 - FORECAST 2026."

    )

else:

    print(

        "WARNING: Review consolidation exceptions "
        "before starting Forecast 2026."

    )

print("=" * 85)

# ============================================================
# END OF MODULE 07
# ============================================================