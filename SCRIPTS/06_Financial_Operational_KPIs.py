# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 04:43:17 2026

@author: maxin
"""

# ============================================================
# FIA CONSULTING TECH
# FP&A FINANCIAL MODEL
# MODULE 06 - FINANCIAL & OPERATIONAL KPIs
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
pd.set_option("display.width", 240)

pd.options.display.float_format = "{:,.4f}".format

BASE_DIR = Path(__file__).resolve().parent.parent

INPUT_DIR = BASE_DIR / "INPUT"
OUTPUT_DIR = BASE_DIR / "OUTPUT"

DRE_DIR = OUTPUT_DIR / "DRE"
BP_DIR = OUTPUT_DIR / "BALANCE_SHEET"
KPI_DIR = OUTPUT_DIR / "KPIS"
CHARTS_DIR = OUTPUT_DIR / "CHARTS"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"

for directory in [
    KPI_DIR,
    CHARTS_DIR,
    VALIDATION_DIR
]:

    directory.mkdir(parents=True, exist_ok=True)

MONEY_TOLERANCE = 0.01
RATIO_TOLERANCE = 0.0001

print("=" * 80)
print("FIA CONSULTING TECH")
print("FP&A FINANCIAL MODEL")
print("MODULE 06 - FINANCIAL & OPERATIONAL KPIs")
print("=" * 80)

# ============================================================
# 2. FUNCAO DE IMPORTACAO
# ============================================================

def load_data(path, sheet_name="Dados"):

    if not path.exists():
        raise FileNotFoundError(path)

    df = pd.read_excel(
        path,
        sheet_name=sheet_name,
        engine="openpyxl"
    )

    df["mes"] = (
        pd.to_datetime(df["mes"], errors="raise")
        .dt.to_period("M")
        .dt.to_timestamp("M")
    )

    df = df.sort_values("mes").reset_index(drop=True)

    if df["mes"].duplicated().any():

        raise ValueError(
            f"Duplicate months: {path.name}"
        )

    print(f"[LOADED] {path.name} | {sheet_name}")

    return df

# ============================================================
# 3. IMPORTACAO DAS FONTES
# ============================================================

sales = load_data(
    INPUT_DIR / "05_Vendas.xlsx"
)

customers = load_data(
    INPUT_DIR / "06_Clientes.xlsx"
)

marketing = load_data(
    INPUT_DIR / "07_Marketing.xlsx"
)

investments = load_data(
    INPUT_DIR / "15_Investimentos.xlsx"
)

dre = load_data(
    DRE_DIR / "03_Income_Statement_Actual.xlsx",
    "Monthly_DRE"
)

bp = load_data(
    BP_DIR / "04_Balance_Sheet_Actual.xlsx",
    "Complete_BP"
)

kpi_reference = load_data(
    INPUT_DIR / "21_Indicadores.xlsx"
)

# ============================================================
# 4. VALIDACAO DO CALENDARIO
# ============================================================

historical_dates = pd.date_range(
    start="2023-10-01",
    periods=36,
    freq="ME"
)

opening_date = pd.Timestamp("2023-09-30")

complete_dates = historical_dates.insert(
    0, opening_date
)

sources = {

    "Sales": sales,
    "Customers": customers,
    "Marketing": marketing,
    "Investments": investments,
    "Income Statement": dre,
    "KPI Reference": kpi_reference

}

for name, dataframe in sources.items():

    if not pd.DatetimeIndex(
        dataframe["mes"]
    ).equals(historical_dates):

        raise ValueError(
            f"Invalid historical calendar: {name}"
        )

if not pd.DatetimeIndex(
    bp["mes"]
).equals(complete_dates):

    raise ValueError(
        "Invalid Balance Sheet calendar."
    )

print("\n[OK] Historical calendar validated.")

# ============================================================
# 5. PATRIMONIO LIQUIDO MEDIO
# ============================================================

equity = bp[[
    "mes",
    "patrimonio_liquido_brl"
]].copy()

equity["equity_opening_brl"] = (
    equity["patrimonio_liquido_brl"].shift(1)
)

equity["equity_closing_brl"] = (
    equity["patrimonio_liquido_brl"]
)

equity["equity_average_brl"] = (

    equity["equity_opening_brl"]
    + equity["equity_closing_brl"]

) / 2

equity = equity.iloc[1:].reset_index(drop=True)

equity = equity[[

    "mes",
    "equity_opening_brl",
    "equity_closing_brl",
    "equity_average_brl"

]]

# ============================================================
# 6. INTEGRACAO DAS BASES OPERACIONAIS
# ============================================================

kpi = sales[[

    "mes",
    "vendas",
    "receita_bruta_brl",
    "receita_liquida_brl"

]].copy()

kpi = kpi.merge(

    customers,

    on="mes",
    how="inner",
    validate="one_to_one"

)

kpi = kpi.merge(

    marketing,

    on="mes",
    how="inner",
    validate="one_to_one"

)

kpi = kpi.merge(

    investments,

    on="mes",
    how="inner",
    validate="one_to_one"

)

kpi = kpi.merge(

    dre[[

        "mes",
        "ebit_brl",
        "depreciacao_brl",
        "lucro_liquido_brl"

    ]],

    on="mes",
    how="inner",
    validate="one_to_one"

)

kpi = kpi.merge(

    equity,

    on="mes",
    how="inner",
    validate="one_to_one"

)

kpi = kpi.sort_values("mes").reset_index(drop=True)

if len(kpi) != 36:

    raise ValueError(
        "Unexpected number of historical months."
    )

numeric_columns = kpi.columns.drop("mes")

kpi[numeric_columns] = kpi[numeric_columns].apply(
    pd.to_numeric,
    errors="raise"
)

if not np.isfinite(
    kpi[numeric_columns].to_numpy()
).all():

    raise ValueError(
        "Invalid numeric values in source data."
    )

# ============================================================
# 7. FUNCAO DE DIVISAO SEGURA
# ============================================================

def safe_divide(numerator, denominator):

    return numerator.div(
        denominator.replace(0, np.nan)
    )

# ============================================================
# 8. MOTOR DE CALCULO DOS KPIs
# ============================================================

def calculate_kpis(dataframe):

    df = dataframe.copy()

    # --------------------------------------------------------
    # KPI 01 - RETURN ON INVESTMENT
    # --------------------------------------------------------

    df["roi"] = safe_divide(

        df["ganho_liquido_brl"],
        df["investimento_campanha_brl"]

    )

    # --------------------------------------------------------
    # KPI 02 - RETURN ON ADVERTISING SPEND
    # --------------------------------------------------------

    df["roas"] = safe_divide(

        df["receita_atribuida_brl"],
        df["midia_brl"]

    )

    # --------------------------------------------------------
    # KPI 03 - CUSTOMER ACQUISITION COST
    # --------------------------------------------------------

    df["cac_brl"] = safe_divide(

        df["custo_aquisicao_brl"],
        df["novos"]

    )

    # --------------------------------------------------------
    # KPI 04 - EBITDA
    # --------------------------------------------------------

    df["ebitda_brl"] = (

        df["ebit_brl"]
        + df["depreciacao_brl"]

    )

    # --------------------------------------------------------
    # KPI 05 - NET PROFIT MARGIN
    # --------------------------------------------------------

    df["margem_liquida"] = safe_divide(

        df["lucro_liquido_brl"],
        df["receita_liquida_brl"]

    )

    # --------------------------------------------------------
    # KPI 06 - CHURN RATE
    # --------------------------------------------------------

    # Para periodos consolidados, representa uma taxa
    # mensal ponderada pela exposicao da base de clientes.

    df["churn"] = safe_divide(

        df["perdidos"],
        df["customer_exposure"]

    )

    # --------------------------------------------------------
    # KPI 07 - AVERAGE TICKET
    # --------------------------------------------------------

    df["ticket_medio_brl"] = safe_divide(

        df["receita_liquida_brl"],
        df["vendas"]

    )

    # --------------------------------------------------------
    # KPI 08 - CUSTOMER LIFETIME VALUE
    # --------------------------------------------------------

    df["customer_lifetime_months"] = safe_divide(

        pd.Series(1.0, index=df.index),

        df["churn"]

    )

    df["ltv_receita_brl"] = (

        df["ticket_medio_brl"]
        * df["frequencia_mensal"]
        * df["customer_lifetime_months"]

    )

    # --------------------------------------------------------
    # KPI 09 - RETURN ON EQUITY
    # --------------------------------------------------------

    df["equity_average_brl"] = (

        df["equity_opening_brl"]
        + df["equity_closing_brl"]

    ) / 2

    df["roe"] = safe_divide(

        df["lucro_liquido_brl"],
        df["equity_average_brl"]

    )

    # --------------------------------------------------------
    # KPIs COMPLEMENTARES
    # --------------------------------------------------------

    df["ebitda_margin"] = safe_divide(

        df["ebitda_brl"],
        df["receita_liquida_brl"]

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

    df["average_customers"] = (

        df["clientes_iniciais"]
        + df["clientes_finais"]

    ) / 2

    df["revenue_per_customer_brl"] = safe_divide(

        df["receita_liquida_brl"],
        df["average_customers"]

    )

    return df

# ============================================================
# 9. CALCULO MENSAL
# ============================================================

kpi["customer_exposure"] = (
    kpi["clientes_iniciais"]
)

kpi["frequency_weighted"] = (

    kpi["frequencia_mensal"]
    * kpi["customer_exposure"]

)

kpi_monthly = calculate_kpis(kpi)

kpi_monthly["ano"] = (
    kpi_monthly["mes"].dt.year
)

kpi_monthly["quarter"] = (

    kpi_monthly["mes"]
    .dt.to_period("Q")
    .astype(str)

)

kpi_monthly["cenario"] = "ACT"

# ============================================================
# 10. ORGANIZACAO DOS INDICADORES
# ============================================================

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

percentage_columns = [

    "roi",
    "margem_liquida",
    "churn",
    "roe",
    "ebitda_margin",
    "customer_retention_rate",
    "customer_base_growth"

]

multiple_columns = [

    "roas",
    "ltv_to_cac"

]

# ============================================================
# 11. CONSOLIDACAO TRIMESTRAL E ANUAL
# ============================================================

# Os indicadores nao sao simplesmente somados
# ou calculados pela media dos percentuais mensais.

sum_columns = [

    "vendas",
    "receita_bruta_brl",
    "receita_liquida_brl",
    "novos",
    "perdidos",
    "midia_brl",
    "receita_atribuida_brl",
    "custo_aquisicao_brl",
    "investimento_campanha_brl",
    "retorno_bruto_estimado_brl",
    "ganho_liquido_brl",
    "ebit_brl",
    "depreciacao_brl",
    "lucro_liquido_brl",
    "customer_exposure",
    "frequency_weighted"

]

aggregation_rules = {

    column: "sum"

    for column in sum_columns

}

aggregation_rules.update({

    "clientes_iniciais": "first",
    "clientes_finais": "last",
    "equity_opening_brl": "first",
    "equity_closing_brl": "last"

})


def consolidate_kpis(dataframe, period):

    result = (

        dataframe
        .sort_values("mes")
        .groupby(period, as_index=False)
        .agg(aggregation_rules)

    )

    result["frequencia_mensal"] = safe_divide(

        result["frequency_weighted"],
        result["customer_exposure"]

    )

    result = calculate_kpis(result)

    result["cenario"] = "ACT"

    return result


kpi_quarterly = consolidate_kpis(

    kpi_monthly,
    "quarter"

)

kpi_annual = consolidate_kpis(

    kpi_monthly,
    "ano"

)

months_per_year = (

    kpi_monthly.groupby("ano").size()

)

kpi_annual["months_included"] = (

    kpi_annual["ano"].map(months_per_year)

)

kpi_annual["period_status"] = np.where(

    kpi_annual["months_included"] == 12,

    "FULL YEAR",

    "PARTIAL YEAR"

)

# ============================================================
# 12. TABELAS GERENCIAIS
# ============================================================

monthly_report = kpi_monthly[[

    "mes",
    "ano",
    "quarter",
    "cenario"

] + all_kpis].copy()

quarterly_report = kpi_quarterly[[

    "quarter",
    "cenario"

] + all_kpis].copy()

annual_report = kpi_annual[[

    "ano",
    "months_included",
    "period_status",
    "cenario"

] + all_kpis].copy()

# ============================================================
# 13. DICIONARIO DOS KPIs
# ============================================================

kpi_dictionary = pd.DataFrame([

    ["roi", "Return on Investment",
     "Net gain / Campaign investment", "%"],

    ["roas", "Return on Advertising Spend",
     "Attributed revenue / Media spend", "x"],

    ["cac_brl", "Customer Acquisition Cost",
     "Acquisition cost / New customers", "BRL"],

    ["ebitda_brl", "EBITDA",
     "EBIT + Depreciation", "BRL"],

    ["margem_liquida", "Net Profit Margin",
     "Net income / Net revenue", "%"],

    ["churn", "Monthly Churn Rate",
     "Lost customers / Customer exposure", "%"],

    ["ticket_medio_brl", "Average Ticket",
     "Net revenue / Sales volume", "BRL"],

    ["ltv_receita_brl", "Customer Lifetime Value",
     "Average ticket * Monthly frequency / Monthly churn",
     "BRL"],

    ["roe", "Return on Equity",
     "Net income / Average equity", "%"],

    ["ebitda_margin", "EBITDA Margin",
     "EBITDA / Net revenue", "%"],

    ["ltv_to_cac", "LTV to CAC",
     "Revenue-based LTV / CAC", "x"],

    ["customer_retention_rate", "Monthly Retention Rate",
     "1 - Monthly churn", "%"],

    ["customer_base_growth", "Customer Base Growth",
     "(Closing customers - Opening customers) / Opening customers",
     "%"],

    ["customer_lifetime_months", "Estimated Customer Lifetime",
     "1 / Monthly churn", "Months"],

    ["revenue_per_customer_brl", "Revenue per Customer",
     "Period net revenue / Average customer base", "BRL"]

], columns=[

    "Field",
    "Indicator",
    "Formula",
    "Unit"

])

# ============================================================
# 14. ANALISE DE TENDENCIAS
# ============================================================

def growth_analysis(dataframe, period, lag):

    result = dataframe[[period]].copy()

    for column in all_kpis:

        previous = dataframe[column].shift(lag)

        result[column] = safe_divide(

            dataframe[column] - previous,

            previous.abs()

        )

    return result


mom_analysis = growth_analysis(

    monthly_report,
    "mes",
    1

)

yoy_analysis = growth_analysis(

    monthly_report,
    "mes",
    12

)

qoq_analysis = growth_analysis(

    quarterly_report,
    "quarter",
    1

)

# ============================================================
# 15. MEDIA MOVEL DE TRES MESES
# ============================================================

rolling_analysis = monthly_report[["mes"]].copy()

for column in all_kpis:

    rolling_analysis[column] = (

        monthly_report[column]
        .rolling(window=3, min_periods=3)
        .mean()

    )

# ============================================================
# 16. VALIDACAO INDEPENDENTE
# ============================================================

validation_results = []


def validate_values(

    control,
    periods,
    calculated,
    reference,
    tolerance

):

    calculated = np.asarray(calculated, dtype=float)
    reference = np.asarray(reference, dtype=float)

    if not (

        len(periods)
        == len(calculated)
        == len(reference)

    ):

        raise ValueError(
            f"Incompatible lengths: {control}"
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

        validation_results.append({

            "Control": control,
            "Period": period,
            "Calculated": calc,
            "Reference": ref,
            "Difference": difference,
            "Tolerance": tolerance,
            "Status": status

        })

# ============================================================
# 17. CONCILIACAO COM OS NOVE KPIs ORIGINAIS
# ============================================================

comparison = monthly_report.merge(

    kpi_reference,

    on="mes",

    how="outer",

    suffixes=("_calculated", "_reference"),

    validate="one_to_one"

)

for column in primary_kpis:

    tolerance = (

        MONEY_TOLERANCE

        if column.endswith("_brl")

        else RATIO_TOLERANCE

    )

    validate_values(

        f"Reference Reconciliation - {column}",

        comparison["mes"],

        comparison[f"{column}_calculated"],

        comparison[f"{column}_reference"],

        tolerance

    )

# ============================================================
# 18. CONCILIACAO DO EBITDA COM A DRE
# ============================================================

validate_values(

    "EBITDA vs Income Statement",

    kpi_monthly["mes"],

    kpi_monthly["ebitda_brl"],

    dre["ebitda_brl"],

    MONEY_TOLERANCE

)

# ============================================================
# 19. CONCILIACAO DA RECEITA COM A DRE
# ============================================================

validate_values(

    "Net Revenue vs Income Statement",

    kpi_monthly["mes"],

    kpi_monthly["receita_liquida_brl"],

    dre["receita_liquida_brl"],

    MONEY_TOLERANCE

)

# ============================================================
# 20. CUSTOMER ROLLFORWARD
# ============================================================

validate_values(

    "Customer Rollforward",

    kpi_monthly["mes"],

    kpi_monthly["clientes_iniciais"]
    + kpi_monthly["novos"]
    - kpi_monthly["perdidos"],

    kpi_monthly["clientes_finais"],

    0

)

# ============================================================
# 21. CONTINUIDADE DA BASE DE CLIENTES
# ============================================================

validate_values(

    "Customer Base Continuity",

    kpi_monthly["mes"].iloc[1:],

    kpi_monthly["clientes_iniciais"].iloc[1:],

    kpi_monthly["clientes_finais"].iloc[:-1],

    0

)

# ============================================================
# 22. VALIDACAO DO GANHO LIQUIDO
# ============================================================

validate_values(

    "Investment Net Gain",

    kpi_monthly["mes"],

    kpi_monthly["retorno_bruto_estimado_brl"]
    - kpi_monthly["investimento_campanha_brl"],

    kpi_monthly["ganho_liquido_brl"],

    MONEY_TOLERANCE

)

# ============================================================
# 23. VALIDACAO DA RETENCAO
# ============================================================

validate_values(

    "Churn plus Retention",

    kpi_monthly["mes"],

    kpi_monthly["churn"]
    + kpi_monthly["customer_retention_rate"],

    np.ones(len(kpi_monthly)),

    RATIO_TOLERANCE

)

# ============================================================
# 24. VALIDACAO DO EBITDA CONSOLIDADO
# ============================================================

validate_values(

    "Quarterly EBITDA Consolidation",

    kpi_quarterly["quarter"],

    kpi_quarterly["ebitda_brl"],

    kpi_monthly.groupby("quarter")["ebitda_brl"]
    .sum()
    .to_numpy(),

    MONEY_TOLERANCE

)

validate_values(

    "Annual EBITDA Consolidation",

    kpi_annual["ano"],

    kpi_annual["ebitda_brl"],

    kpi_monthly.groupby("ano")["ebitda_brl"]
    .sum()
    .to_numpy(),

    MONEY_TOLERANCE

)

# ============================================================
# 25. CONSOLIDACAO DAS VALIDACOES
# ============================================================

kpi_validation = pd.DataFrame(validation_results)

kpi_exceptions = kpi_validation.loc[

    kpi_validation["Status"] != "PASS"

].copy()

control_summary = (

    kpi_validation
    .groupby(["Control", "Status"])
    .size()
    .unstack(fill_value=0)
    .reset_index()

)

total_tests = len(kpi_validation)

passed_tests = int(

    (kpi_validation["Status"] == "PASS").sum()

)

failed_tests = int(

    (kpi_validation["Status"] == "FAIL").sum()

)

review_tests = int(

    (kpi_validation["Status"] == "REVIEW").sum()

)

pass_rate = (

    passed_tests / total_tests

    if total_tests else 0

)

# ============================================================
# 26. EXECUTIVE SUMMARY
# ============================================================

latest = monthly_report.iloc[-1]

executive_summary = pd.DataFrame({

    "Metric": [

        "Historical Months",
        "Historical Quarters",
        "Primary KPIs",
        "Additional KPIs",
        "Validation Tests",
        "Passed Tests",
        "Failed Tests",
        "Review Tests",
        "Pass Rate (%)",
        "ROI (%)",
        "ROAS (x)",
        "CAC (BRL)",
        "EBITDA (BRL)",
        "Net Profit Margin (%)",
        "Churn Rate (%)",
        "Average Ticket (BRL)",
        "LTV (BRL)",
        "ROE (%)",
        "EBITDA Margin (%)",
        "LTV / CAC (x)",
        "Customer Retention (%)",
        "Customer Base Growth (%)",
        "Customer Lifetime (Months)",
        "Revenue per Customer (BRL)"

    ],

    "Value": [

        len(monthly_report),
        len(quarterly_report),
        len(primary_kpis),
        len(additional_kpis),
        total_tests,
        passed_tests,
        failed_tests,
        review_tests,
        pass_rate * 100,
        latest["roi"] * 100,
        latest["roas"],
        latest["cac_brl"],
        latest["ebitda_brl"],
        latest["margem_liquida"] * 100,
        latest["churn"] * 100,
        latest["ticket_medio_brl"],
        latest["ltv_receita_brl"],
        latest["roe"] * 100,
        latest["ebitda_margin"] * 100,
        latest["ltv_to_cac"],
        latest["customer_retention_rate"] * 100,
        latest["customer_base_growth"] * 100,
        latest["customer_lifetime_months"],
        latest["revenue_per_customer_brl"]

    ]

})

# ============================================================
# 27. SCORECARD GERENCIAL
# ============================================================

scorecard = monthly_report.set_index("mes")[

    all_kpis

].T

scorecard.columns = (

    scorecard.columns.strftime("%Y-%m")

)

scorecard.index.name = "KPI"

scorecard = scorecard.reset_index()

# ============================================================
# 28. EXPORTACAO PROFISSIONAL PARA EXCEL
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

        percent_format = workbook.add_format({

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

                if (

                    column in percentage_columns

                    or (

                        sheet_name in [

                            "MoM_Analysis",
                            "YoY_Analysis",
                            "QoQ_Analysis"

                        ]

                        and column in all_kpis

                    )

                ):

                    worksheet.set_column(

                        index,
                        index,
                        width,
                        percent_format

                    )

                elif column in multiple_columns:

                    worksheet.set_column(

                        index,
                        index,
                        width,
                        multiple_format

                    )

                elif column in [

                    "ano",
                    "months_included",
                    "PASS",
                    "FAIL",
                    "REVIEW"

                ]:

                    worksheet.set_column(

                        index,
                        index,
                        width,
                        integer_format

                    )

                elif pd.api.types.is_numeric_dtype(

                    dataframe[column]

                ):

                    worksheet.set_column(

                        index,
                        index,
                        width,
                        number_format

                    )

                else:

                    worksheet.set_column(

                        index,
                        index,
                        width

                    )

            # Formatar o scorecard por indicador

            if sheet_name == "KPI_Scorecard":

                for row, indicator in enumerate(

                    dataframe["KPI"], start=1

                ):

                    if indicator in percentage_columns:

                        fmt = percent_format

                    elif indicator in multiple_columns:

                        fmt = multiple_format

                    else:

                        fmt = number_format

                    for col in range(

                        1, len(dataframe.columns)

                    ):

                        value = dataframe.iloc[row - 1, col]

                        if pd.notna(value):

                            worksheet.write_number(

                                row,
                                col,
                                float(value),
                                fmt

                            )

            # Formatar status das validacoes

            if (

                "Status" in dataframe.columns

                and len(dataframe) > 0

            ):

                col = dataframe.columns.get_loc(

                    "Status"

                )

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
# 29. EXPORTACAO DOS INDICADORES
# ============================================================

kpi_report_path = (

    KPI_DIR
    / "06_Financial_Operational_KPIs_Actual.xlsx"

)

export_excel(

    kpi_report_path,

    {

        "Executive_Summary": executive_summary,

        "Monthly_KPIs": monthly_report,

        "Quarterly_KPIs": quarterly_report,

        "Annual_KPIs": annual_report,

        "KPI_Scorecard": scorecard,

        "KPI_Dictionary": kpi_dictionary,

        "Calculation_Drivers": kpi_monthly,

        "Quarterly_Drivers": kpi_quarterly,

        "Annual_Drivers": kpi_annual,

        "MoM_Analysis": mom_analysis,

        "YoY_Analysis": yoy_analysis,

        "QoQ_Analysis": qoq_analysis,

        "Rolling_3M": rolling_analysis

    }

)

# ============================================================
# 30. EXPORTACAO DAS VALIDACOES
# ============================================================

validation_path = (

    VALIDATION_DIR
    / "06_KPI_Validation_Report.xlsx"

)

export_excel(

    validation_path,

    {

        "Executive_Summary": executive_summary,

        "Control_Summary": control_summary,

        "Detailed_Validation": kpi_validation,

        "Exceptions": kpi_exceptions

    }

)

# ============================================================
# 31. CONFIGURACAO DOS GRAFICOS
# ============================================================

plt.close("all")

generated_charts = []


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


def money_formatter(value, position):

    return f"R$ {value:,.0f}"


def multiple_formatter(value, position):

    return f"{value:.2f}x"

# ============================================================
# 32. MOTOR AUTOMATIZADO DE GRAFICOS
# ============================================================

chart_definitions = [

    (
        "roi",
        "Return on Investment",
        "06_01_ROI.png"
    ),

    (
        "roas",
        "Return on Advertising Spend",
        "06_02_ROAS.png"
    ),

    (
        "cac_brl",
        "Customer Acquisition Cost",
        "06_03_CAC.png"
    ),

    (
        "ebitda_brl",
        "EBITDA Evolution",
        "06_04_EBITDA.png"
    ),

    (
        "margem_liquida",
        "Net Profit Margin",
        "06_05_Net_Profit_Margin.png"
    ),

    (
        "churn",
        "Customer Churn Rate",
        "06_06_Churn.png"
    ),

    (
        "ticket_medio_brl",
        "Average Ticket Evolution",
        "06_07_Average_Ticket.png"
    ),

    (
        "ltv_receita_brl",
        "Customer Lifetime Value",
        "06_08_LTV.png"
    ),

    (
        "roe",
        "Return on Equity",
        "06_09_ROE.png"
    ),

    (
        "ebitda_margin",
        "EBITDA Margin",
        "06_10_EBITDA_Margin.png"
    ),

    (
        "ltv_to_cac",
        "LTV to CAC Ratio",
        "06_11_LTV_to_CAC.png"
    ),

    (
        "customer_retention_rate",
        "Customer Retention Rate",
        "06_12_Customer_Retention.png"
    ),

    (
        "customer_base_growth",
        "Customer Base Growth",
        "06_13_Customer_Growth.png"
    ),

    (
        "customer_lifetime_months",
        "Estimated Customer Lifetime",
        "06_14_Customer_Lifetime.png"
    ),

    (
        "revenue_per_customer_brl",
        "Revenue per Customer",
        "06_15_Revenue_per_Customer.png"
    )

]

for column, title, filename in chart_definitions:

    fig, ax = plt.subplots(figsize=(14, 6))

    ax.plot(

        monthly_report["mes"],

        monthly_report[column],

        linewidth=2,

        label="Actual"

    )

    ax.plot(

        rolling_analysis["mes"],

        rolling_analysis[column],

        linewidth=2,

        linestyle="--",

        label="3-Month Moving Average"

    )

    if column in percentage_columns:

        ax.yaxis.set_major_formatter(

            mtick.PercentFormatter(1.0)

        )

    elif column in multiple_columns:

        ax.yaxis.set_major_formatter(

            mtick.FuncFormatter(
                multiple_formatter
            )

        )

    elif column.endswith("_brl"):

        ax.yaxis.set_major_formatter(

            mtick.FuncFormatter(
                money_formatter
            )

        )

    else:

        ax.set_ylabel("Months")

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
# 33. GRAFICO COMPARATIVO - LTV VS CAC
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.plot(

    monthly_report["mes"],

    monthly_report["ltv_receita_brl"],

    linewidth=2,

    label="Lifetime Value"

)

ax.plot(

    monthly_report["mes"],

    monthly_report["cac_brl"],

    linewidth=2,

    label="Acquisition Cost"

)

ax.set_title(

    "Customer Economics | LTV vs CAC",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(money_formatter)

)

ax.legend()

finish_chart(

    fig,
    ax,
    "06_16_LTV_vs_CAC.png"

)

# ============================================================
# 34. GRAFICO - CUSTOMER BASE
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.plot(

    kpi_monthly["mes"],

    kpi_monthly["clientes_finais"],

    linewidth=2,

    label="Closing Customer Base"

)

ax.set_title(

    "Customer Base Evolution",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(

    mtick.StrMethodFormatter("{x:,.0f}")

)

ax.legend()

finish_chart(

    fig,
    ax,
    "06_17_Customer_Base.png"

)

# ============================================================
# 35. GRAFICO - CUSTOMER ACQUISITION AND CHURN
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.bar(

    kpi_monthly["mes"],

    kpi_monthly["novos"],

    width=20,

    label="New Customers"

)

ax.bar(

    kpi_monthly["mes"],

    -kpi_monthly["perdidos"],

    width=20,

    label="Lost Customers"

)

ax.axhline(0, linewidth=1)

ax.set_title(

    "Customer Acquisition and Churn",

    fontsize=15,

    fontweight="bold"

)

ax.legend()

finish_chart(

    fig,
    ax,
    "06_18_Acquisition_and_Churn.png"

)

# ============================================================
# 36. GRAFICO - PROFITABILITY RATIOS
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

for column, label in [

    ("ebitda_margin", "EBITDA Margin"),

    ("margem_liquida", "Net Profit Margin"),

    ("roe", "Monthly ROE")

]:

    ax.plot(

        monthly_report["mes"],

        monthly_report[column],

        linewidth=2,

        label=label

    )

ax.set_title(

    "Profitability Ratios",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(

    mtick.PercentFormatter(1.0)

)

ax.legend()

finish_chart(

    fig,
    ax,
    "06_19_Profitability_Ratios.png"

)

# ============================================================
# 37. GRAFICO - QUARTERLY EBITDA
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.bar(

    quarterly_report["quarter"],

    quarterly_report["ebitda_brl"]

)

ax.set_title(

    "Quarterly EBITDA Evolution",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(money_formatter)

)

ax.tick_params(axis="x", rotation=45)

finish_chart(

    fig,
    ax,
    "06_20_Quarterly_EBITDA.png"

)

# ============================================================
# 38. RESULTADOS FINAIS NO CONSOLE
# ============================================================

print("\n" + "=" * 80)
print("FINANCIAL & OPERATIONAL KPIs")
print("EXECUTIVE SUMMARY - SEPTEMBER 2026")
print("=" * 80)

print(

    executive_summary.to_string(index=False)

)

print("\n" + "=" * 80)
print("ANNUAL FINANCIAL & OPERATIONAL KPIs")
print("=" * 80)

print(

    annual_report[[

        "ano",
        "months_included",
        "period_status",
        "roi",
        "roas",
        "cac_brl",
        "ebitda_brl",
        "margem_liquida",
        "churn",
        "ticket_medio_brl",
        "ltv_receita_brl",
        "roe"

    ]].to_string(index=False)

)

print("\n" + "=" * 80)
print("INDEPENDENT KPI VALIDATION")
print("=" * 80)

print(f"Validation tests: {total_tests:,}")
print(f"Passed tests: {passed_tests:,}")
print(f"Failed tests: {failed_tests:,}")
print(f"Review tests: {review_tests:,}")
print(f"Pass rate: {pass_rate:.2%}")

if kpi_exceptions.empty:

    print("No exceptions identified.")

else:

    print("\nExceptions by control:")

    print(

        kpi_exceptions
        .groupby(["Control", "Status"])
        .size()
        .to_string()

    )

    print("\nFirst 30 exceptions:")

    print(

        kpi_exceptions.head(30)
        .to_string(index=False)

    )

print("\n" + "=" * 80)
print("GENERATED OUTPUTS")
print("=" * 80)

print(f"\nKPI Report:\n{kpi_report_path}")

print(f"File exists: {kpi_report_path.exists()}")

print(f"\nValidation Report:\n{validation_path}")

print(f"File exists: {validation_path.exists()}")

print(f"\nCharts Directory:\n{CHARTS_DIR}")

print(

    f"Charts generated: "

    f"{sum(path.exists() for path in generated_charts)}"

)

print(

    f"\nProcessing time: "

    f"{time.perf_counter() - start_time:.2f} seconds"

)

print("\n" + "=" * 80)

if failed_tests == 0 and review_tests == 0:

    print(

        "SUCCESS: Financial & Operational KPIs "
        "calculated and validated."

    )

else:

    print(

        "WARNING: Review KPI calculation conventions "
        "and reconciliation exceptions."

    )

print("=" * 80)

# ============================================================
# END OF MODULE 06
# ============================================================

