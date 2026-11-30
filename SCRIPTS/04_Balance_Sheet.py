# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 04:18:58 2026

@author: maxin
"""

# ============================================================
# FIA CONSULTING TECH
# FP&A FINANCIAL MODEL
# MODULE 04 - BALANCE SHEET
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
pd.set_option("display.width", 200)

pd.options.display.float_format = "{:,.2f}".format

BASE_DIR = Path(__file__).resolve().parent.parent

INPUT_DIR = BASE_DIR / "INPUT"
OUTPUT_DIR = BASE_DIR / "OUTPUT"

BP_DIR = OUTPUT_DIR / "BALANCE_SHEET"
DRE_DIR = OUTPUT_DIR / "DRE"
CHARTS_DIR = OUTPUT_DIR / "CHARTS"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"

for directory in [BP_DIR, CHARTS_DIR, VALIDATION_DIR]:
    directory.mkdir(parents=True, exist_ok=True)

TOLERANCE = 0.01

print("=" * 80)
print("FIA CONSULTING TECH")
print("FP&A FINANCIAL MODEL")
print("MODULE 04 - BALANCE SHEET")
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

    if "mes" in df.columns:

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

    print(f"[LOADED] {path.name}")

    return df

# ============================================================
# 3. IMPORTACAO DAS FONTES PRIMARIAS
# ============================================================

treasury = load_data(
    INPUT_DIR / "10_Tesouraria.xlsx"
)

fixed_assets = load_data(
    INPUT_DIR / "11_Ativo_Imobilizado.xlsx"
)

receivables = load_data(
    INPUT_DIR / "12_Contas_a_Receber.xlsx"
)

payables = load_data(
    INPUT_DIR / "13_Contas_a_Pagar.xlsx"
)

inventory = load_data(
    INPUT_DIR / "14_Estoques.xlsx"
)

debt = load_data(
    INPUT_DIR / "16_Endividamento.xlsx"
)

# BP original: referencia e saldos de abertura

bp_reference = load_data(
    INPUT_DIR / "19_Balanco_Patrimonial.xlsx"
)

# Importacao da DRE reconstruida pelo modulo 03

dre = load_data(
    DRE_DIR / "03_Income_Statement_Actual.xlsx",
    sheet_name="Monthly_DRE"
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

    "Treasury": treasury,
    "Fixed Assets": fixed_assets,
    "Receivables": receivables,
    "Payables": payables,
    "Inventory": inventory,
    "Debt": debt,
    "Income Statement": dre

}

for name, dataframe in sources.items():

    actual_dates = pd.DatetimeIndex(
        dataframe["mes"]
    )

    if not actual_dates.equals(historical_dates):

        raise ValueError(
            f"Invalid historical calendar: {name}"
        )

if not pd.DatetimeIndex(
    bp_reference["mes"]
).equals(complete_dates):

    raise ValueError(
        "Invalid Balance Sheet reference calendar."
    )

print("\n[OK] Historical calendar validated.")

# ============================================================
# 5. SALDOS DE ABERTURA
# ============================================================

opening_balance = bp_reference.loc[
    bp_reference["mes"] == opening_date
].copy()

if len(opening_balance) != 1:

    raise ValueError(
        "Opening Balance Sheet not found or duplicated."
    )

opening_equity = float(
    opening_balance["patrimonio_liquido_brl"].iloc[0]
)

print(
    f"\nOpening Balance Date: {opening_date.date()}"
)

print(
    f"Opening Equity: BRL {opening_equity:,.2f}"
)

# ============================================================
# 6. INTEGRACAO DAS BASES OPERACIONAIS
# ============================================================

bp = treasury[[
    "mes",
    "caixa_final_brl"
]].rename(columns={

    "caixa_final_brl": "caixa_brl"

})

# Contas a receber

bp = bp.merge(

    receivables[[
        "mes",
        "saldo_final_brl"
    ]].rename(columns={

        "saldo_final_brl": "recebiveis_brl"

    }),

    on="mes",
    how="inner",
    validate="one_to_one"

)

# Estoques

bp = bp.merge(

    inventory[[
        "mes",
        "estoque_final_brl"
    ]].rename(columns={

        "estoque_final_brl": "estoque_brl"

    }),

    on="mes",
    how="inner",
    validate="one_to_one"

)

# Imobilizado liquido

bp = bp.merge(

    fixed_assets[[
        "mes",
        "imobilizado_final_brl"
    ]].rename(columns={

        "imobilizado_final_brl":
        "imobilizado_liquido_brl"

    }),

    on="mes",
    how="inner",
    validate="one_to_one"

)

# Fornecedores

bp = bp.merge(

    payables[[
        "mes",
        "saldo_final_brl"
    ]].rename(columns={

        "saldo_final_brl": "fornecedores_brl"

    }),

    on="mes",
    how="inner",
    validate="one_to_one"

)

# Endividamento

bp = bp.merge(

    debt[[
        "mes",
        "saldo_final_brl"
    ]].rename(columns={

        "saldo_final_brl": "divida_brl"

    }),

    on="mes",
    how="inner",
    validate="one_to_one"

)

# Integracao com a DRE calculada

bp = bp.merge(

    dre[[
        "mes",
        "lucro_liquido_brl"
    ]],

    on="mes",
    how="inner",
    validate="one_to_one"

)

bp = bp.sort_values("mes").reset_index(drop=True)

if len(bp) != 36:

    raise ValueError(
        "Unexpected number of historical months."
    )

numeric_columns = bp.columns.drop("mes")

bp[numeric_columns] = bp[numeric_columns].apply(
    pd.to_numeric,
    errors="raise"
)

if not np.isfinite(
    bp[numeric_columns].to_numpy()
).all():

    raise ValueError(
        "Invalid numeric values in source data."
    )

# ============================================================
# 7. RECONSTRUCAO DO PATRIMONIO LIQUIDO
# ============================================================

# Premissa:
# Ausencia de dividendos, aportes adicionais
# e outros ajustes diretos no patrimonio liquido.

bp["lucro_acumulado_brl"] = (
    bp["lucro_liquido_brl"].cumsum()
)

bp["patrimonio_liquido_brl"] = (

    opening_equity
    + bp["lucro_acumulado_brl"]

)

# ============================================================
# 8. RECONSTRUCAO DO ATIVO
# ============================================================

bp["ativo_brl"] = (

    bp["caixa_brl"]
    + bp["recebiveis_brl"]
    + bp["estoque_brl"]
    + bp["imobilizado_liquido_brl"]

)

# ============================================================
# 9. RECONSTRUCAO DO PASSIVO E PL
# ============================================================

bp["passivo_total_brl"] = (

    bp["fornecedores_brl"]
    + bp["divida_brl"]

)

bp["passivo_pl_brl"] = (

    bp["passivo_total_brl"]
    + bp["patrimonio_liquido_brl"]

)

# ============================================================
# 10. EQUACAO PATRIMONIAL
# ============================================================

bp["bp_diferenca_brl"] = (

    bp["ativo_brl"]
    - bp["passivo_pl_brl"]

)

bp["balance_status"] = np.where(

    bp["bp_diferenca_brl"].abs()
    <= TOLERANCE + 1e-9,

    "PASS",

    "FAIL"

)

# ============================================================
# 11. ORGANIZACAO DAS CONTAS PATRIMONIAIS
# ============================================================

financial_columns = [

    "caixa_brl",
    "recebiveis_brl",
    "estoque_brl",
    "imobilizado_liquido_brl",
    "ativo_brl",
    "fornecedores_brl",
    "divida_brl",
    "passivo_total_brl",
    "patrimonio_liquido_brl",
    "passivo_pl_brl"

]

bp_monthly = bp[

    ["mes"] + financial_columns

].copy()

# ============================================================
# 12. FUNCAO DE DIVISAO SEGURA
# ============================================================

def safe_divide(numerator, denominator):

    return numerator.div(
        denominator.replace(0, np.nan)
    )

# ============================================================
# 13. INDICADORES PATRIMONIAIS
# ============================================================

def calculate_ratios(dataframe):

    df = dataframe.copy()

    # Capital de giro liquido operacional

    df["working_capital_brl"] = (

        df["recebiveis_brl"]
        + df["estoque_brl"]
        - df["fornecedores_brl"]

    )

    # Divida liquida

    df["net_debt_brl"] = (

        df["divida_brl"]
        - df["caixa_brl"]

    )

    # Debt-to-Equity

    df["debt_to_equity"] = safe_divide(

        df["divida_brl"],
        df["patrimonio_liquido_brl"]

    )

    # Equity Ratio

    df["equity_ratio"] = safe_divide(

        df["patrimonio_liquido_brl"],
        df["ativo_brl"]

    )

    # Debt-to-Assets

    df["debt_to_assets"] = safe_divide(

        df["divida_brl"],
        df["ativo_brl"]

    )

    # Cash-to-Debt

    df["cash_to_debt"] = safe_divide(

        df["caixa_brl"],
        df["divida_brl"]

    )

    return df

bp_monthly = calculate_ratios(bp_monthly)

bp_monthly["ano"] = (
    bp_monthly["mes"].dt.year
)

bp_monthly["quarter"] = (

    bp_monthly["mes"]
    .dt.to_period("Q")
    .astype(str)

)

bp_monthly["cenario"] = "ACT"

# ============================================================
# 14. INCLUSAO DO BALANCO DE ABERTURA
# ============================================================

opening_balance["passivo_total_brl"] = (

    opening_balance["fornecedores_brl"]
    + opening_balance["divida_brl"]

)

opening_balance = opening_balance[

    ["mes"] + financial_columns

].copy()

opening_balance = calculate_ratios(
    opening_balance
)

opening_balance["ano"] = opening_date.year

opening_balance["quarter"] = str(
    opening_date.to_period("Q")
)

opening_balance["cenario"] = "OPENING"

bp_complete = pd.concat(

    [opening_balance, bp_monthly],

    ignore_index=True

).sort_values("mes").reset_index(drop=True)

# ============================================================
# 15. CONSOLIDACAO TRIMESTRAL
# ============================================================

# Contas patrimoniais sao estoques de valor.
# Utilizar o ultimo saldo do trimestre.
# Nunca somar os saldos mensais.

bp_quarterly = (

    bp_monthly
    .sort_values("mes")
    .groupby("quarter", sort=True)
    .tail(1)
    .reset_index(drop=True)

)

# ============================================================
# 16. CONSOLIDACAO ANUAL
# ============================================================

bp_annual = (

    bp_monthly
    .sort_values("mes")
    .groupby("ano", sort=True)
    .tail(1)
    .reset_index(drop=True)

)

bp_annual["period_status"] = np.where(

    bp_annual["mes"].dt.month == 12,

    "YEAR END",

    "INTERIM"

)

# ============================================================
# 17. ANALISE VERTICAL
# ============================================================

vertical_analysis = bp_complete[[
    "mes",
    "cenario"
]].copy()

asset_columns = [

    "caixa_brl",
    "recebiveis_brl",
    "estoque_brl",
    "imobilizado_liquido_brl",
    "ativo_brl"

]

liability_columns = [

    "fornecedores_brl",
    "divida_brl",
    "passivo_total_brl",
    "patrimonio_liquido_brl",
    "passivo_pl_brl"

]

for column in asset_columns:

    vertical_analysis[column] = safe_divide(

        bp_complete[column],
        bp_complete["ativo_brl"]

    )

for column in liability_columns:

    vertical_analysis[column] = safe_divide(

        bp_complete[column],
        bp_complete["passivo_pl_brl"]

    )

# ============================================================
# 18. ANALISE HORIZONTAL - MONTH OVER MONTH
# ============================================================

mom_analysis = bp_complete[["mes"]].copy()

for column in financial_columns:

    previous = bp_complete[column].shift(1)

    mom_analysis[column] = safe_divide(

        bp_complete[column] - previous,

        previous.abs()

    )

mom_analysis = (
    mom_analysis.iloc[1:].reset_index(drop=True)
)

# ============================================================
# 19. ANALISE HORIZONTAL - YEAR OVER YEAR
# ============================================================

yoy_analysis = bp_complete[["mes"]].copy()

for column in financial_columns:

    previous = bp_complete[column].shift(12)

    yoy_analysis[column] = safe_divide(

        bp_complete[column] - previous,

        previous.abs()

    )

yoy_analysis = (
    yoy_analysis.iloc[1:].reset_index(drop=True)
)

# ============================================================
# 20. ANALISE HORIZONTAL - QUARTER OVER QUARTER
# ============================================================

quarterly_with_opening = pd.concat(

    [opening_balance, bp_quarterly],

    ignore_index=True

).sort_values("mes").reset_index(drop=True)

qoq_analysis = quarterly_with_opening[[
    "quarter"
]].copy()

for column in financial_columns:

    previous = quarterly_with_opening[column].shift(1)

    qoq_analysis[column] = safe_divide(

        quarterly_with_opening[column] - previous,

        previous.abs()

    )

qoq_analysis = (
    qoq_analysis.iloc[1:].reset_index(drop=True)
)

# ============================================================
# 21. BALANCO PATRIMONIAL GERENCIAL
# ============================================================

line_labels = {

    "caixa_brl": "Cash and Equivalents",

    "recebiveis_brl": "Accounts Receivable",

    "estoque_brl": "Inventory",

    "imobilizado_liquido_brl": "Net Fixed Assets",

    "ativo_brl": "TOTAL ASSETS",

    "fornecedores_brl": "Accounts Payable",

    "divida_brl": "Financial Debt",

    "passivo_total_brl": "TOTAL LIABILITIES",

    "patrimonio_liquido_brl": "Equity",

    "passivo_pl_brl": "TOTAL LIABILITIES AND EQUITY"

}

bp_management = (

    bp_complete
    .set_index("mes")[financial_columns]
    .T
    .rename(index=line_labels)

)

bp_management.columns = (

    bp_management.columns.strftime("%Y-%m")

)

bp_management.index.name = "Balance Sheet"

bp_management = bp_management.reset_index()

# ============================================================
# 22. FUNCAO DE VALIDACAO
# ============================================================

validation_results = []

def validate_values(
    control,
    dates,
    calculated,
    reference
):

    calculated = np.asarray(
        calculated, dtype=float
    )

    reference = np.asarray(
        reference, dtype=float
    )

    if not (
        len(dates)
        == len(calculated)
        == len(reference)
    ):

        raise ValueError(
            f"Incompatible lengths: {control}"
        )

    for date, calc, ref in zip(
        dates,
        calculated,
        reference
    ):

        difference = calc - ref

        valid = (

            np.isfinite(calc)

            and np.isfinite(ref)

            and abs(difference)
            <= TOLERANCE + 1e-9

        )

        validation_results.append({

            "Control": control,
            "Month": date,
            "Calculated": calc,
            "Reference": ref,
            "Difference": difference,
            "Status": "PASS" if valid else "FAIL"

        })

# ============================================================
# 23. VALIDACAO INDEPENDENTE CONTRA O BP ORIGINAL
# ============================================================

# O saldo de abertura foi importado da referencia.
# Portanto, a comparacao independente contempla
# somente os 36 meses reconstruidos.

bp_reference_historical = bp_reference.loc[

    bp_reference["mes"].isin(historical_dates)

].copy()

comparison_columns = [

    column for column in financial_columns

    if column in bp_reference_historical.columns

]

comparison = bp_monthly.merge(

    bp_reference_historical,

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
# 24. VALIDACAO DA EQUACAO PATRIMONIAL
# ============================================================

validate_values(

    "Balance Sheet Equation",

    bp_complete["mes"],

    bp_complete["ativo_brl"],

    bp_complete["passivo_pl_brl"]

)

# ============================================================
# 25. VALIDACAO DO PATRIMONIO LIQUIDO COM A DRE
# ============================================================

equity_variation = (

    bp_complete["patrimonio_liquido_brl"]
    .diff()
    .iloc[1:]

)

validate_values(

    "Equity Movement vs Net Income",

    bp_monthly["mes"],

    equity_variation,

    dre["lucro_liquido_brl"]

)

# ============================================================
# 26. VALIDACAO DOS SALDOS DE ABERTURA
# ============================================================

opening_checks = [

    (
        "Opening Cash",
        "caixa_brl",
        treasury["caixa_inicial_brl"].iloc[0]
    ),

    (
        "Opening Receivables",
        "recebiveis_brl",
        receivables["saldo_inicial_brl"].iloc[0]
    ),

    (
        "Opening Inventory",
        "estoque_brl",
        inventory["estoque_inicial_brl"].iloc[0]
    ),

    (
        "Opening Fixed Assets",
        "imobilizado_liquido_brl",
        fixed_assets["imobilizado_inicial_brl"].iloc[0]
    ),

    (
        "Opening Payables",
        "fornecedores_brl",
        payables["saldo_inicial_brl"].iloc[0]
    ),

    (
        "Opening Debt",
        "divida_brl",
        debt["saldo_inicial_brl"].iloc[0]
    )

]

for control, column, reference in opening_checks:

    validate_values(

        control,

        [opening_date],

        [opening_balance[column].iloc[0]],

        [reference]

    )

# ============================================================
# 27. CONSOLIDACAO DAS VALIDACOES
# ============================================================

bp_validation = pd.DataFrame(
    validation_results
)

bp_exceptions = bp_validation.loc[

    bp_validation["Status"] == "FAIL"

].copy()

control_summary = (

    bp_validation
    .groupby(["Control", "Status"])
    .size()
    .unstack(fill_value=0)
    .reset_index()

)

total_tests = len(bp_validation)

passed_tests = int(

    (bp_validation["Status"] == "PASS").sum()

)

failed_tests = len(bp_exceptions)

pass_rate = (

    passed_tests / total_tests

    if total_tests > 0

    else 0

)

# ============================================================
# 28. EXECUTIVE SUMMARY
# ============================================================

latest = bp_monthly.iloc[-1]

executive_summary = pd.DataFrame({

    "Metric": [

        "Historical Months",
        "Historical Quarters",
        "Opening Balances",
        "Validation Tests",
        "Passed Tests",
        "Failed Tests",
        "Pass Rate (%)",
        "Total Assets (BRL)",
        "Total Liabilities (BRL)",
        "Equity (BRL)",
        "Cash (BRL)",
        "Financial Debt (BRL)",
        "Net Debt (BRL)",
        "Operating Working Capital (BRL)",
        "Debt-to-Equity (x)",
        "Equity Ratio (%)",
        "Debt-to-Assets (%)",
        "Cash-to-Debt (x)"

    ],

    "Value": [

        len(bp_monthly),
        len(bp_quarterly),
        len(opening_balance),
        total_tests,
        passed_tests,
        failed_tests,
        pass_rate * 100,
        latest["ativo_brl"],
        latest["passivo_total_brl"],
        latest["patrimonio_liquido_brl"],
        latest["caixa_brl"],
        latest["divida_brl"],
        latest["net_debt_brl"],
        latest["working_capital_brl"],
        latest["debt_to_equity"],
        latest["equity_ratio"] * 100,
        latest["debt_to_assets"] * 100,
        latest["cash_to_debt"]

    ]

})

# ============================================================
# 29. TABELA DE INDICADORES PATRIMONIAIS
# ============================================================

balance_sheet_ratios = bp_monthly[[

    "mes",
    "working_capital_brl",
    "net_debt_brl",
    "debt_to_equity",
    "equity_ratio",
    "debt_to_assets",
    "cash_to_debt"

]].copy()

# ============================================================
# 30. FUNCAO DE EXPORTACAO PARA EXCEL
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

        integer_format = workbook.add_format({

            "num_format": "0"

        })

        percent_format = workbook.add_format({

            "num_format":
            "0.00%;[Red](0.00%)"

        })

        ratio_format = workbook.add_format({

            "num_format": '0.00"x"'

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

                0, 0,

                len(dataframe),

                len(dataframe.columns) - 1

            )

            for index, column in enumerate(
                dataframe.columns
            ):

                worksheet.write(

                    0, index,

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

                    55

                )

                is_percentage = (

                    column in [

                        "equity_ratio",
                        "debt_to_assets"

                    ]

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

                        index, index,

                        width,

                        percent_format

                    )

                elif column in [

                    "debt_to_equity",
                    "cash_to_debt"

                ]:

                    worksheet.set_column(

                        index, index,

                        width,

                        ratio_format

                    )

                elif column in [

                    "ano",
                    "PASS",
                    "FAIL"

                ]:

                    worksheet.set_column(

                        index, index,

                        width,

                        integer_format

                    )

                elif pd.api.types.is_numeric_dtype(
                    dataframe[column]
                ):

                    worksheet.set_column(

                        index, index,

                        width,

                        number_format

                    )

                else:

                    worksheet.set_column(

                        index, index, width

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

                        1, col,

                        len(dataframe), col,

                        {

                            "type": "text",

                            "criteria": "containing",

                            "value": status,

                            "format": fmt

                        }

                    )

# ============================================================
# 31. EXPORTACAO DO BALANCO PATRIMONIAL
# ============================================================

bp_report_path = (

    BP_DIR / "04_Balance_Sheet_Actual.xlsx"

)

export_excel(

    bp_report_path,

    {

        "Executive_Summary": executive_summary,

        "Opening_Balance": opening_balance,

        "Monthly_BP": bp_monthly,

        "Complete_BP": bp_complete,

        "Quarterly_BP": bp_quarterly,

        "Annual_BP": bp_annual,

        "Management_BP": bp_management,

        "Balance_Sheet_Ratios": balance_sheet_ratios,

        "Vertical_Analysis": vertical_analysis,

        "MoM_Analysis": mom_analysis,

        "YoY_Analysis": yoy_analysis,

        "QoQ_Analysis": qoq_analysis

    }

)

# ============================================================
# 32. EXPORTACAO DA VALIDACAO
# ============================================================

validation_path = (

    VALIDATION_DIR
    / "04_Balance_Sheet_Validation_Report.xlsx"

)

export_excel(

    validation_path,

    {

        "Executive_Summary": executive_summary,

        "Control_Summary": control_summary,

        "Detailed_Validation": bp_validation,

        "Exceptions": bp_exceptions

    }

)

# ============================================================
# 33. CONFIGURACAO DOS GRAFICOS
# ============================================================

plt.close("all")

generated_charts = []

def format_millions(value, position):

    return f"R$ {value / 1_000_000:,.1f}M"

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
# 34. GRAFICO 01 - ATIVO, PASSIVO E PL
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

for column, label in [

    ("ativo_brl", "Total Assets"),

    ("passivo_total_brl", "Total Liabilities"),

    ("patrimonio_liquido_brl", "Equity")

]:

    ax.plot(

        bp_complete["mes"],

        bp_complete[column],

        label=label,

        linewidth=2

    )

ax.set_title(

    "Balance Sheet Evolution",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend()

finish_chart(

    fig, ax,

    "04_01_Balance_Sheet_Evolution.png"

)

# ============================================================
# 35. GRAFICO 02 - COMPOSICAO DO ATIVO
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.stackplot(

    bp_complete["mes"],

    bp_complete["caixa_brl"],

    bp_complete["recebiveis_brl"],

    bp_complete["estoque_brl"],

    bp_complete["imobilizado_liquido_brl"],

    labels=[

        "Cash",

        "Accounts Receivable",

        "Inventory",

        "Net Fixed Assets"

    ],

    alpha=0.85

)

ax.set_title(

    "Asset Composition",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend(loc="upper left")

finish_chart(

    fig, ax,

    "04_02_Asset_Composition.png"

)

# ============================================================
# 36. GRAFICO 03 - ESTRUTURA DE CAPITAL
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.stackplot(

    bp_complete["mes"],

    bp_complete["fornecedores_brl"],

    bp_complete["divida_brl"],

    bp_complete["patrimonio_liquido_brl"],

    labels=[

        "Accounts Payable",

        "Financial Debt",

        "Equity"

    ],

    alpha=0.85

)

ax.set_title(

    "Liabilities and Equity Composition",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend(loc="upper left")

finish_chart(

    fig, ax,

    "04_03_Capital_Structure.png"

)

# ============================================================
# 37. GRAFICO 04 - CAPITAL DE GIRO OPERACIONAL
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.plot(

    bp_complete["mes"],

    bp_complete["working_capital_brl"],

    linewidth=2,

    label="Operating Working Capital"

)

ax.axhline(0, linewidth=1)

ax.set_title(

    "Operating Working Capital Evolution",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend()

finish_chart(

    fig, ax,

    "04_04_Working_Capital.png"

)

# ============================================================
# 38. GRAFICO 05 - CAIXA E ENDIVIDAMENTO
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

for column, label in [

    ("caixa_brl", "Cash"),

    ("divida_brl", "Financial Debt"),

    ("net_debt_brl", "Net Debt")

]:

    ax.plot(

        bp_complete["mes"],

        bp_complete[column],

        label=label,

        linewidth=2

    )

ax.axhline(0, linewidth=1)

ax.set_title(

    "Cash, Financial Debt and Net Debt",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend()

finish_chart(

    fig, ax,

    "04_05_Cash_and_Debt.png"

)

# ============================================================
# 39. GRAFICO 06 - INDICADORES DE SOLVENCIA
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

for column, label in [

    ("equity_ratio", "Equity Ratio"),

    ("debt_to_assets", "Debt-to-Assets")

]:

    ax.plot(

        bp_complete["mes"],

        bp_complete[column],

        linewidth=2,

        label=label

    )

ax.set_title(

    "Solvency Ratios",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(

    mtick.PercentFormatter(1.0)

)

ax.legend()

finish_chart(

    fig, ax,

    "04_06_Solvency_Ratios.png"

)

# ============================================================
# 40. GRAFICO 07 - DEBT TO EQUITY
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.plot(

    bp_complete["mes"],

    bp_complete["debt_to_equity"],

    linewidth=2,

    label="Debt-to-Equity"

)

ax.set_title(

    "Financial Leverage | Debt-to-Equity",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(

    mtick.FuncFormatter(

        lambda value, position: f"{value:.2f}x"

    )

)

ax.legend()

finish_chart(

    fig, ax,

    "04_07_Financial_Leverage.png"

)

# ============================================================
# 41. GRAFICO 08 - EVOLUCAO TRIMESTRAL DO PL
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.bar(

    bp_quarterly["quarter"],

    bp_quarterly["patrimonio_liquido_brl"]

)

ax.set_title(

    "Quarterly Equity Evolution",

    fontsize=15,

    fontweight="bold"

)

ax.yaxis.set_major_formatter(money_formatter)

ax.tick_params(axis="x", rotation=45)

finish_chart(

    fig, ax,

    "04_08_Quarterly_Equity.png"

)

# ============================================================
# 42. RESULTADOS FINAIS NO CONSOLE
# ============================================================

print("\n" + "=" * 80)
print("BALANCE SHEET - EXECUTIVE SUMMARY")
print("=" * 80)

print(

    executive_summary.to_string(index=False)

)

print("\n" + "=" * 80)
print("ANNUAL BALANCE SHEET")
print("=" * 80)

print(

    bp_annual[[

        "ano",

        "mes",

        "period_status",

        "ativo_brl",

        "passivo_total_brl",

        "patrimonio_liquido_brl",

        "net_debt_brl",

        "working_capital_brl"

    ]].to_string(index=False)

)

print("\n" + "=" * 80)
print("INDEPENDENT BALANCE SHEET VALIDATION")
print("=" * 80)

print(f"Validation tests: {total_tests:,}")

print(f"Passed tests: {passed_tests:,}")

print(f"Failed tests: {failed_tests:,}")

print(f"Pass rate: {pass_rate:.2%}")

if bp_exceptions.empty:

    print("No exceptions identified.")

else:

    print(

        bp_exceptions.head(30)
        .to_string(index=False)

    )

print("\n" + "=" * 80)
print("GENERATED OUTPUTS")
print("=" * 80)

print(f"\nBalance Sheet Report:\n{bp_report_path}")

print(f"File exists: {bp_report_path.exists()}")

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

        "SUCCESS: Balance Sheet reconstructed "

        "and validated."

    )

else:

    print(

        "WARNING: Review Balance Sheet "

        "reconciliation exceptions."

    )

print("=" * 80)

# ============================================================
# END OF MODULE 04
# ============================================================