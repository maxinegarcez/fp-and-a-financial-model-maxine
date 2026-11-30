# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 04:27:34 2026

@author: maxin
"""

# ============================================================
# FIA CONSULTING TECH
# FP&A FINANCIAL MODEL
# MODULE 05 - CASH FLOW STATEMENT
# INDIRECT METHOD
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
pd.set_option("display.width", 220)
pd.options.display.float_format = "{:,.2f}".format

BASE_DIR = Path(__file__).resolve().parent.parent

INPUT_DIR = BASE_DIR / "INPUT"
OUTPUT_DIR = BASE_DIR / "OUTPUT"

DRE_DIR = OUTPUT_DIR / "DRE"
BP_DIR = OUTPUT_DIR / "BALANCE_SHEET"
DFC_DIR = OUTPUT_DIR / "CASH_FLOW"
CHARTS_DIR = OUTPUT_DIR / "CHARTS"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"

for directory in [DFC_DIR, CHARTS_DIR, VALIDATION_DIR]:
    directory.mkdir(parents=True, exist_ok=True)

TOLERANCE = 0.01

print("=" * 80)
print("FIA CONSULTING TECH")
print("FP&A FINANCIAL MODEL")
print("MODULE 05 - CASH FLOW STATEMENT")
print("INDIRECT METHOD")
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
        raise ValueError(f"Duplicate months: {path.name}")

    print(f"[LOADED] {path.name} | {sheet_name}")

    return df

# ============================================================
# 3. IMPORTACAO DOS MODULOS ANTERIORES
# ============================================================

# DRE reconstruida pelo modulo 03

dre = load_data(
    DRE_DIR / "03_Income_Statement_Actual.xlsx",
    "Monthly_DRE"
)

# BP reconstruido pelo modulo 04
# Inclui o saldo de abertura de setembro de 2023

bp = load_data(
    BP_DIR / "04_Balance_Sheet_Actual.xlsx",
    "Complete_BP"
)

# Bases operacionais primarias

fixed_assets = load_data(
    INPUT_DIR / "11_Ativo_Imobilizado.xlsx"
)

debt = load_data(
    INPUT_DIR / "16_Endividamento.xlsx"
)

treasury = load_data(
    INPUT_DIR / "10_Tesouraria.xlsx"
)

# DFC original utilizada exclusivamente para validacao

dfc_reference = load_data(
    INPUT_DIR / "20_DFC.xlsx"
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
    "Income Statement": dre,
    "Fixed Assets": fixed_assets,
    "Debt": debt,
    "Treasury": treasury,
    "Cash Flow Reference": dfc_reference
}

for name, dataframe in sources.items():

    actual_dates = pd.DatetimeIndex(dataframe["mes"])

    if not actual_dates.equals(historical_dates):

        raise ValueError(
            f"Invalid historical calendar: {name}"
        )

if not pd.DatetimeIndex(bp["mes"]).equals(complete_dates):

    raise ValueError(
        "Invalid Balance Sheet calendar."
    )

print("\n[OK] Historical calendar validated.")

# ============================================================
# 5. VARIACOES PATRIMONIAIS
# ============================================================

# Aumento de ativos operacionais consome caixa.
# Aumento de passivos operacionais gera caixa.

bp_movements = bp[["mes"]].copy()

bp_movements["caixa_inicial_bp_brl"] = (
    bp["caixa_brl"].shift(1)
)

bp_movements["caixa_final_bp_brl"] = (
    bp["caixa_brl"]
)

bp_movements["variacao_cr_brl"] = (
    -bp["recebiveis_brl"].diff()
)

bp_movements["variacao_estoque_brl"] = (
    -bp["estoque_brl"].diff()
)

bp_movements["variacao_cp_brl"] = (
    bp["fornecedores_brl"].diff()
)

# Excluir o saldo de abertura das movimentacoes

bp_movements = (
    bp_movements.iloc[1:]
    .reset_index(drop=True)
)

# ============================================================
# 6. INTEGRACAO DAS BASES
# ============================================================

dfc = dre[[
    "mes",
    "receita_liquida_brl",
    "lucro_liquido_brl",
    "ebitda_brl",
    "depreciacao_brl"
]].copy()

dfc = dfc.merge(
    bp_movements,
    on="mes",
    how="inner",
    validate="one_to_one"
)

dfc = dfc.merge(
    fixed_assets[[
        "mes",
        "capex_brl"
    ]],
    on="mes",
    how="inner",
    validate="one_to_one"
)

dfc = dfc.merge(
    debt[[
        "mes",
        "captacao_brl",
        "amortizacao_brl"
    ]],
    on="mes",
    how="inner",
    validate="one_to_one"
)

dfc = dfc.sort_values("mes").reset_index(drop=True)

if len(dfc) != 36:

    raise ValueError(
        "Unexpected number of historical months."
    )

numeric_columns = dfc.columns.drop("mes")

dfc[numeric_columns] = dfc[numeric_columns].apply(
    pd.to_numeric,
    errors="raise"
)

if not np.isfinite(dfc[numeric_columns].to_numpy()).all():

    raise ValueError(
        "Invalid numeric values in source data."
    )

# ============================================================
# 7. FLUXO DE CAIXA OPERACIONAL - CFO
# ============================================================

dfc["working_capital_impact_brl"] = (
    dfc["variacao_cr_brl"]
    + dfc["variacao_estoque_brl"]
    + dfc["variacao_cp_brl"]
)

dfc["fco_brl"] = (
    dfc["lucro_liquido_brl"]
    + dfc["depreciacao_brl"]
    + dfc["working_capital_impact_brl"]
)

# ============================================================
# 8. FLUXO DE CAIXA DE INVESTIMENTOS - CFI
# ============================================================

dfc["fci_brl"] = -dfc["capex_brl"]

# ============================================================
# 9. FLUXO DE CAIXA DE FINANCIAMENTOS - CFF
# ============================================================

# fcf_brl representa Financing Cash Flow
# na nomenclatura da base sintetica original.

dfc["fcf_brl"] = (
    dfc["captacao_brl"]
    - dfc["amortizacao_brl"]
)

# ============================================================
# 10. VARIACAO LIQUIDA DE CAIXA
# ============================================================

dfc["net_cash_change_brl"] = (
    dfc["fco_brl"]
    + dfc["fci_brl"]
    + dfc["fcf_brl"]
)

# ============================================================
# 11. RECONSTRUCAO INDEPENDENTE DO CAIXA
# ============================================================

opening_cash = float(
    bp.loc[
        bp["mes"] == opening_date,
        "caixa_brl"
    ].iloc[0]
)

# O caixa final e calculado cumulativamente.
# Nao utilizamos o caixa final do BP como resultado.

dfc["caixa_final_brl"] = (
    opening_cash
    + dfc["net_cash_change_brl"].cumsum()
)

dfc["caixa_inicial_brl"] = (
    dfc["caixa_final_brl"]
    .shift(1, fill_value=opening_cash)
)

dfc["cash_reconciliation_brl"] = (
    dfc["caixa_final_brl"]
    - dfc["caixa_final_bp_brl"]
)

# ============================================================
# 12. FREE CASH FLOW
# ============================================================

# Fluxo de caixa livre simplificado:
# Fluxo operacional menos CAPEX.

dfc["free_cash_flow_brl"] = (
    dfc["fco_brl"]
    - dfc["capex_brl"]
)

# ============================================================
# 13. INDICADORES COMPLEMENTARES DE CAIXA
# ============================================================

def safe_divide(numerator, denominator):

    return numerator.div(
        denominator.replace(0, np.nan)
    )


def calculate_ratios(dataframe):

    df = dataframe.copy()

    df["operating_cash_flow_margin"] = safe_divide(
        df["fco_brl"],
        df["receita_liquida_brl"]
    )

    df["cash_conversion_ebitda"] = safe_divide(
        df["fco_brl"],
        df["ebitda_brl"]
    )

    df["cash_conversion_net_income"] = safe_divide(
        df["fco_brl"],
        df["lucro_liquido_brl"]
    )

    df["capex_to_revenue"] = safe_divide(
        df["capex_brl"],
        df["receita_liquida_brl"]
    )

    df["free_cash_flow_margin"] = safe_divide(
        df["free_cash_flow_brl"],
        df["receita_liquida_brl"]
    )

    return df

# ============================================================
# 14. ORGANIZACAO DA DFC MENSAL
# ============================================================

financial_columns = [

    "caixa_inicial_brl",
    "lucro_liquido_brl",
    "depreciacao_brl",
    "variacao_cr_brl",
    "variacao_estoque_brl",
    "variacao_cp_brl",
    "working_capital_impact_brl",
    "fco_brl",
    "capex_brl",
    "fci_brl",
    "captacao_brl",
    "amortizacao_brl",
    "fcf_brl",
    "net_cash_change_brl",
    "caixa_final_brl",
    "free_cash_flow_brl",
    "receita_liquida_brl",
    "ebitda_brl"

]

dfc_monthly = dfc[
    ["mes"] + financial_columns
].copy()

dfc_monthly = calculate_ratios(dfc_monthly)

dfc_monthly["ano"] = (
    dfc_monthly["mes"].dt.year
)

dfc_monthly["quarter"] = (
    dfc_monthly["mes"]
    .dt.to_period("Q")
    .astype(str)
)

dfc_monthly["cenario"] = "ACT"

# ============================================================
# 15. CONSOLIDACAO TRIMESTRAL E ANUAL
# ============================================================

# Fluxos sao somados.
# Caixa inicial: primeiro saldo do periodo.
# Caixa final: ultimo saldo do periodo.

flow_columns = [

    column for column in financial_columns

    if column not in [
        "caixa_inicial_brl",
        "caixa_final_brl"
    ]

]

aggregation_rules = {
    column: "sum"
    for column in flow_columns
}

aggregation_rules["caixa_inicial_brl"] = "first"
aggregation_rules["caixa_final_brl"] = "last"


def consolidate_cash_flow(dataframe, period):

    result = (

        dataframe
        .sort_values("mes")
        .groupby(period, as_index=False)
        .agg(aggregation_rules)

    )

    result = result[
        [period] + financial_columns
    ]

    result = calculate_ratios(result)

    result["cenario"] = "ACT"

    return result


dfc_quarterly = consolidate_cash_flow(
    dfc_monthly,
    "quarter"
)

dfc_annual = consolidate_cash_flow(
    dfc_monthly,
    "ano"
)

months_per_year = (
    dfc_monthly.groupby("ano").size()
)

dfc_annual["months_included"] = (
    dfc_annual["ano"].map(months_per_year)
)

dfc_annual["period_status"] = np.where(
    dfc_annual["months_included"] == 12,
    "FULL YEAR",
    "PARTIAL YEAR"
)

# ============================================================
# 16. DFC GERENCIAL
# ============================================================

line_labels = {

    "caixa_inicial_brl": "Opening Cash Balance",

    "lucro_liquido_brl": "Net Income",

    "depreciacao_brl": "Depreciation",

    "variacao_cr_brl": "Change in Receivables",

    "variacao_estoque_brl": "Change in Inventory",

    "variacao_cp_brl": "Change in Payables",

    "working_capital_impact_brl":
        "Working Capital Impact",

    "fco_brl": "OPERATING CASH FLOW",

    "capex_brl": "Capital Expenditure",

    "fci_brl": "INVESTING CASH FLOW",

    "captacao_brl": "Debt Proceeds",

    "amortizacao_brl": "Debt Repayments",

    "fcf_brl": "FINANCING CASH FLOW",

    "net_cash_change_brl": "NET CASH CHANGE",

    "caixa_final_brl": "CLOSING CASH BALANCE",

    "free_cash_flow_brl": "FREE CASH FLOW"

}

management_columns = list(line_labels.keys())

dfc_management = (

    dfc_monthly
    .set_index("mes")[management_columns]
    .T
    .rename(index=line_labels)

)

dfc_management.columns = (
    dfc_management.columns.strftime("%Y-%m")
)

dfc_management.index.name = "Cash Flow Statement"

dfc_management = dfc_management.reset_index()

# ============================================================
# 17. ANALISE VERTICAL
# ============================================================

# Cada fluxo como proporcao da receita liquida.

vertical_analysis = dfc_monthly[["mes"]].copy()

for column in flow_columns:

    vertical_analysis[column] = safe_divide(
        dfc_monthly[column],
        dfc_monthly["receita_liquida_brl"]
    )

# ============================================================
# 18. ANALISE HORIZONTAL
# ============================================================

def growth_analysis(dataframe, period_column, lag):

    result = dataframe[[period_column]].copy()

    for column in financial_columns:

        previous = dataframe[column].shift(lag)

        result[column] = safe_divide(
            dataframe[column] - previous,
            previous.abs()
        )

    return result


mom_analysis = growth_analysis(
    dfc_monthly,
    "mes",
    1
)

yoy_analysis = growth_analysis(
    dfc_monthly,
    "mes",
    12
)

qoq_analysis = growth_analysis(
    dfc_quarterly,
    "quarter",
    1
)

# ============================================================
# 19. FUNCAO DE VALIDACAO INDEPENDENTE
# ============================================================

validation_results = []


def validate_values(
    control,
    periods,
    calculated,
    reference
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

        valid = (
            np.isfinite(calc)
            and np.isfinite(ref)
            and abs(difference) <= TOLERANCE + 1e-9
        )

        validation_results.append({

            "Control": control,
            "Period": period,
            "Calculated": calc,
            "Reference": ref,
            "Difference": difference,
            "Status": "PASS" if valid else "FAIL"

        })

# ============================================================
# 20. CONCILIACAO COM A DFC ORIGINAL
# ============================================================

comparison_columns = [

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

comparison = dfc_monthly.merge(
    dfc_reference,
    on="mes",
    how="outer",
    suffixes=("_calculated", "_reference"),
    validate="one_to_one"
)

for column in comparison_columns:

    validate_values(

        f"Reference Reconciliation - {column}",

        comparison["mes"],

        comparison[f"{column}_calculated"],

        comparison[f"{column}_reference"]

    )

# ============================================================
# 21. CONCILIACAO DO CAIXA FINAL COM O BP
# ============================================================

validate_values(

    "Closing Cash vs Balance Sheet",

    dfc["mes"],

    dfc["caixa_final_brl"],

    dfc["caixa_final_bp_brl"]

)

# ============================================================
# 22. CONCILIACAO DO CAIXA INICIAL COM O BP
# ============================================================

validate_values(

    "Opening Cash vs Balance Sheet",

    dfc["mes"],

    dfc["caixa_inicial_brl"],

    dfc["caixa_inicial_bp_brl"]

)

# ============================================================
# 23. CONCILIACAO COM A TESOURARIA
# ============================================================

validate_values(

    "Closing Cash vs Treasury",

    dfc["mes"],

    dfc["caixa_final_brl"],

    treasury["caixa_final_brl"]

)

validate_values(

    "Opening Cash vs Treasury",

    dfc["mes"],

    dfc["caixa_inicial_brl"],

    treasury["caixa_inicial_brl"]

)

validate_values(

    "Net Cash Change vs Treasury",

    dfc["mes"],

    dfc["net_cash_change_brl"],

    treasury["recebimentos_brl"]
    - treasury["pagamentos_brl"]

)

# ============================================================
# 24. VALIDACAO DA EQUACAO DA DFC
# ============================================================

validate_values(

    "Cash Flow Equation - Monthly",

    dfc_monthly["mes"],

    dfc_monthly["caixa_inicial_brl"]
    + dfc_monthly["fco_brl"]
    + dfc_monthly["fci_brl"]
    + dfc_monthly["fcf_brl"],

    dfc_monthly["caixa_final_brl"]

)

validate_values(

    "Cash Flow Equation - Quarterly",

    dfc_quarterly["quarter"],

    dfc_quarterly["caixa_inicial_brl"]
    + dfc_quarterly["fco_brl"]
    + dfc_quarterly["fci_brl"]
    + dfc_quarterly["fcf_brl"],

    dfc_quarterly["caixa_final_brl"]

)

validate_values(

    "Cash Flow Equation - Annual",

    dfc_annual["ano"],

    dfc_annual["caixa_inicial_brl"]
    + dfc_annual["fco_brl"]
    + dfc_annual["fci_brl"]
    + dfc_annual["fcf_brl"],

    dfc_annual["caixa_final_brl"]

)

# ============================================================
# 25. CONTINUIDADE DOS SALDOS DE CAIXA
# ============================================================

validate_values(

    "Monthly Cash Continuity",

    dfc_monthly["mes"].iloc[1:],

    dfc_monthly["caixa_inicial_brl"].iloc[1:],

    dfc_monthly["caixa_final_brl"].iloc[:-1]

)

validate_values(

    "Quarterly Cash Continuity",

    dfc_quarterly["quarter"].iloc[1:],

    dfc_quarterly["caixa_inicial_brl"].iloc[1:],

    dfc_quarterly["caixa_final_brl"].iloc[:-1]

)

validate_values(

    "Annual Cash Continuity",

    dfc_annual["ano"].iloc[1:],

    dfc_annual["caixa_inicial_brl"].iloc[1:],

    dfc_annual["caixa_final_brl"].iloc[:-1]

)

# ============================================================
# 26. CONSOLIDACAO DAS VALIDACOES
# ============================================================

dfc_validation = pd.DataFrame(validation_results)

dfc_exceptions = dfc_validation.loc[
    dfc_validation["Status"] == "FAIL"
].copy()

control_summary = (

    dfc_validation
    .groupby(["Control", "Status"])
    .size()
    .unstack(fill_value=0)
    .reset_index()

)

total_tests = len(dfc_validation)

passed_tests = int(
    (dfc_validation["Status"] == "PASS").sum()
)

failed_tests = len(dfc_exceptions)

pass_rate = (
    passed_tests / total_tests
    if total_tests else 0
)

# ============================================================
# 27. INDICADORES DE CAIXA
# ============================================================

ratio_columns = [

    "operating_cash_flow_margin",

    "cash_conversion_ebitda",

    "cash_conversion_net_income",

    "capex_to_revenue",

    "free_cash_flow_margin"

]

cash_flow_ratios = dfc_monthly[

    ["mes", "free_cash_flow_brl"]
    + ratio_columns

].copy()

# ============================================================
# 28. EXECUTIVE SUMMARY
# ============================================================

total_revenue = dfc["receita_liquida_brl"].sum()
total_ebitda = dfc["ebitda_brl"].sum()
total_net_income = dfc["lucro_liquido_brl"].sum()
total_cfo = dfc["fco_brl"].sum()
total_capex = dfc["capex_brl"].sum()
total_free_cash_flow = dfc["free_cash_flow_brl"].sum()


def scalar_ratio(numerator, denominator):

    return (
        numerator / denominator
        if denominator != 0
        else np.nan
    )


executive_summary = pd.DataFrame({

    "Metric": [

        "Historical Months",
        "Historical Quarters",
        "Validation Tests",
        "Passed Tests",
        "Failed Tests",
        "Pass Rate (%)",
        "Opening Cash (BRL)",
        "Operating Cash Flow (BRL)",
        "Investing Cash Flow (BRL)",
        "Financing Cash Flow (BRL)",
        "Net Cash Change (BRL)",
        "Closing Cash (BRL)",
        "Total CAPEX (BRL)",
        "Free Cash Flow (BRL)",
        "Operating Cash Flow Margin (%)",
        "Cash Conversion EBITDA (%)",
        "Cash Conversion Net Income (%)",
        "CAPEX to Revenue (%)",
        "Free Cash Flow Margin (%)"

    ],

    "Value": [

        len(dfc_monthly),
        len(dfc_quarterly),
        total_tests,
        passed_tests,
        failed_tests,
        pass_rate * 100,
        opening_cash,
        total_cfo,
        dfc["fci_brl"].sum(),
        dfc["fcf_brl"].sum(),
        dfc["net_cash_change_brl"].sum(),
        dfc["caixa_final_brl"].iloc[-1],
        total_capex,
        total_free_cash_flow,

        scalar_ratio(
            total_cfo, total_revenue
        ) * 100,

        scalar_ratio(
            total_cfo, total_ebitda
        ) * 100,

        scalar_ratio(
            total_cfo, total_net_income
        ) * 100,

        scalar_ratio(
            total_capex, total_revenue
        ) * 100,

        scalar_ratio(
            total_free_cash_flow, total_revenue
        ) * 100

    ]

})

# ============================================================
# 29. EXPORTACAO PROFISSIONAL PARA EXCEL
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

            "num_format":
                "0.00%;[Red](0.00%)"

        })

        integer_format = workbook.add_format({

            "num_format": "0"

        })

        pass_format = workbook.add_format({

            "bg_color": "#C6EFCE",
            "font_color": "#006100"

        })

        fail_format = workbook.add_format({

            "bg_color": "#FFC7CE",
            "font_color": "#9C0006"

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

                    60

                )

                is_percentage = (

                    column in ratio_columns

                    or (

                        sheet_name in [

                            "Vertical_Analysis",
                            "MoM_Analysis",
                            "YoY_Analysis",
                            "QoQ_Analysis"

                        ]

                        and column in financial_columns

                    )

                )

                if is_percentage:

                    worksheet.set_column(
                        index,
                        index,
                        width,
                        percent_format
                    )

                elif column in [

                    "ano",
                    "months_included",
                    "PASS",
                    "FAIL"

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

            if (
                "Status" in dataframe.columns
                and len(dataframe) > 0
            ):

                col = dataframe.columns.get_loc(
                    "Status"
                )

                for status, fmt in [

                    ("PASS", pass_format),
                    ("FAIL", fail_format)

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
# 30. EXPORTACAO DA DFC
# ============================================================

dfc_report_path = (
    DFC_DIR / "05_Cash_Flow_Statement_Actual.xlsx"
)

export_excel(

    dfc_report_path,

    {

        "Executive_Summary": executive_summary,

        "Monthly_DFC": dfc_monthly,

        "Quarterly_DFC": dfc_quarterly,

        "Annual_DFC": dfc_annual,

        "Management_DFC": dfc_management,

        "Cash_Flow_Ratios": cash_flow_ratios,

        "Vertical_Analysis": vertical_analysis,

        "MoM_Analysis": mom_analysis,

        "YoY_Analysis": yoy_analysis,

        "QoQ_Analysis": qoq_analysis

    }

)

# ============================================================
# 31. EXPORTACAO DA VALIDACAO
# ============================================================

validation_path = (

    VALIDATION_DIR
    / "05_Cash_Flow_Validation_Report.xlsx"

)

export_excel(

    validation_path,

    {

        "Executive_Summary": executive_summary,

        "Control_Summary": control_summary,

        "Detailed_Validation": dfc_validation,

        "Exceptions": dfc_exceptions

    }

)

# ============================================================
# 32. CONFIGURACAO DOS GRAFICOS
# ============================================================

plt.close("all")

generated_charts = []


def format_millions(value, position):

    return f"R$ {value / 1_000_000:,.2f}M"


money_formatter = mtick.FuncFormatter(
    format_millions
)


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

# ============================================================
# 33. GRAFICO 01 - EVOLUCAO DO CAIXA
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.plot(
    dfc_monthly["mes"],
    dfc_monthly["caixa_final_brl"],
    linewidth=2,
    label="Closing Cash"
)

ax.set_title(
    "Cash Balance Evolution",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend()

finish_chart(
    fig, ax,
    "05_01_Cash_Balance_Evolution.png"
)

# ============================================================
# 34. GRAFICO 02 - CFO, CFI E CFF
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

for column, label in [

    ("fco_brl", "Operating Cash Flow"),

    ("fci_brl", "Investing Cash Flow"),

    ("fcf_brl", "Financing Cash Flow")

]:

    ax.plot(
        dfc_monthly["mes"],
        dfc_monthly[column],
        linewidth=2,
        label=label
    )

ax.axhline(0, linewidth=1)

ax.set_title(
    "Cash Flow by Activity",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend()

finish_chart(
    fig, ax,
    "05_02_Cash_Flow_Activities.png"
)

# ============================================================
# 35. GRAFICO 03 - FREE CASH FLOW
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.bar(
    dfc_monthly["mes"],
    dfc_monthly["free_cash_flow_brl"],
    width=20
)

ax.axhline(0, linewidth=1)

ax.set_title(
    "Monthly Free Cash Flow",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(money_formatter)

finish_chart(
    fig, ax,
    "05_03_Free_Cash_Flow.png"
)

# ============================================================
# 36. GRAFICO 04 - EBITDA VS OPERATING CASH FLOW
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

for column, label in [

    ("ebitda_brl", "EBITDA"),

    ("fco_brl", "Operating Cash Flow"),

    ("free_cash_flow_brl", "Free Cash Flow")

]:

    ax.plot(
        dfc_monthly["mes"],
        dfc_monthly[column],
        linewidth=2,
        label=label
    )

ax.set_title(
    "EBITDA vs Cash Generation",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend()

finish_chart(
    fig, ax,
    "05_04_EBITDA_vs_Cash_Generation.png"
)

# ============================================================
# 37. GRAFICO 05 - IMPACTO DO CAPITAL DE GIRO
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

for column, label in [

    ("variacao_cr_brl", "Receivables Impact"),

    ("variacao_estoque_brl", "Inventory Impact"),

    ("variacao_cp_brl", "Payables Impact"),

    ("working_capital_impact_brl", "Net Impact")

]:

    ax.plot(
        dfc_monthly["mes"],
        dfc_monthly[column],
        linewidth=2,
        label=label
    )

ax.axhline(0, linewidth=1)

ax.set_title(
    "Working Capital Impact on Cash Flow",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend()

finish_chart(
    fig, ax,
    "05_05_Working_Capital_Impact.png"
)

# ============================================================
# 38. GRAFICO 06 - CAPEX
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.bar(
    dfc_monthly["mes"],
    dfc_monthly["capex_brl"],
    width=20
)

ax.set_title(
    "Capital Expenditure Evolution",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(money_formatter)

finish_chart(
    fig, ax,
    "05_06_CAPEX_Evolution.png"
)

# ============================================================
# 39. GRAFICO 07 - CASH CONVERSION
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

for column, label in [

    ("cash_conversion_ebitda", "CFO / EBITDA"),

    ("cash_conversion_net_income", "CFO / Net Income")

]:

    ax.plot(
        dfc_monthly["mes"],
        dfc_monthly[column],
        linewidth=2,
        label=label
    )

ax.axhline(1, linewidth=1, linestyle="--")

ax.set_title(
    "Cash Conversion Ratios",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(
    mtick.PercentFormatter(1.0)
)

ax.legend()

finish_chart(
    fig, ax,
    "05_07_Cash_Conversion.png"
)

# ============================================================
# 40. GRAFICO 08 - CASH FLOW MARGINS
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

for column, label in [

    ("operating_cash_flow_margin", "CFO Margin"),

    ("free_cash_flow_margin", "Free Cash Flow Margin"),

    ("capex_to_revenue", "CAPEX / Revenue")

]:

    ax.plot(
        dfc_monthly["mes"],
        dfc_monthly[column],
        linewidth=2,
        label=label
    )

ax.set_title(
    "Cash Flow Margins",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(
    mtick.PercentFormatter(1.0)
)

ax.legend()

finish_chart(
    fig, ax,
    "05_08_Cash_Flow_Margins.png"
)

# ============================================================
# 41. GRAFICO 09 - CASH FLOW TRIMESTRAL
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

x = np.arange(len(dfc_quarterly))
width = 0.25

for offset, column, label in [

    (-width, "fco_brl", "Operating"),

    (0, "fci_brl", "Investing"),

    (width, "fcf_brl", "Financing")

]:

    ax.bar(
        x + offset,
        dfc_quarterly[column],
        width,
        label=label
    )

ax.set_xticks(x)

ax.set_xticklabels(
    dfc_quarterly["quarter"],
    rotation=45
)

ax.axhline(0, linewidth=1)

ax.set_title(
    "Quarterly Cash Flow by Activity",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend()

finish_chart(
    fig, ax,
    "05_09_Quarterly_Cash_Flow.png"
)

# ============================================================
# 42. GRAFICO 10 - WATERFALL DE CAIXA
# ============================================================

waterfall_labels = [

    "Opening Cash",

    "Operating",

    "Investing",

    "Financing",

    "Closing Cash"

]

waterfall_values = [

    opening_cash,

    dfc["fco_brl"].sum(),

    dfc["fci_brl"].sum(),

    dfc["fcf_brl"].sum(),

    dfc["caixa_final_brl"].iloc[-1]

]

waterfall_bottoms = [0]

running_total = opening_cash

for value in waterfall_values[1:4]:

    waterfall_bottoms.append(
        min(running_total, running_total + value)
    )

    running_total += value

waterfall_bottoms.append(0)

fig, ax = plt.subplots(figsize=(13, 7))

bars = ax.bar(

    waterfall_labels,

    [abs(value) for value in waterfall_values],

    bottom=waterfall_bottoms

)

for bar, value in zip(bars, waterfall_values):

    ax.annotate(

        f"{value / 1_000_000:,.2f}M",

        (
            bar.get_x() + bar.get_width() / 2,
            bar.get_y() + bar.get_height()
        ),

        ha="center",
        va="bottom"

    )

ax.set_title(
    "Cash Flow Bridge | October 2023 - September 2026",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(money_formatter)

finish_chart(
    fig, ax,
    "05_10_Cash_Flow_Waterfall.png"
)

# ============================================================
# 43. RESULTADOS FINAIS NO CONSOLE
# ============================================================

print("\n" + "=" * 80)
print("CASH FLOW STATEMENT - EXECUTIVE SUMMARY")
print("=" * 80)

print(
    executive_summary.to_string(index=False)
)

print("\n" + "=" * 80)
print("ANNUAL CASH FLOW STATEMENT")
print("=" * 80)

print(

    dfc_annual[[

        "ano",

        "months_included",

        "period_status",

        "fco_brl",

        "fci_brl",

        "fcf_brl",

        "free_cash_flow_brl",

        "caixa_final_brl"

    ]].to_string(index=False)

)

print("\n" + "=" * 80)
print("INDEPENDENT CASH FLOW VALIDATION")
print("=" * 80)

print(f"Validation tests: {total_tests:,}")

print(f"Passed tests: {passed_tests:,}")

print(f"Failed tests: {failed_tests:,}")

print(f"Pass rate: {pass_rate:.2%}")

if dfc_exceptions.empty:

    print("No exceptions identified.")

else:

    print(
        dfc_exceptions.head(30)
        .to_string(index=False)
    )

print("\n" + "=" * 80)
print("GENERATED OUTPUTS")
print("=" * 80)

print(f"\nCash Flow Report:\n{dfc_report_path}")

print(f"File exists: {dfc_report_path.exists()}")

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

if failed_tests == 0:

    print(
        "SUCCESS: Cash Flow Statement reconstructed "
        "and validated."
    )

    print(
        "INTEGRATED THREE-STATEMENT MODEL "
        "- HISTORICAL PHASE COMPLETED."
    )

else:

    print(
        "WARNING: Review Cash Flow "
        "reconciliation exceptions."
    )

print("=" * 80)

# ============================================================
# END OF MODULE 05
# ============================================================