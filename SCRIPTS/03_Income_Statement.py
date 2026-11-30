# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 04:05:48 2026

@author: maxin
"""

# ============================================================
# FIA CONSULTING TECH
# FP&A FINANCIAL MODEL
# MODULE 03 - INCOME STATEMENT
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

DRE_DIR = OUTPUT_DIR / "DRE"
CHARTS_DIR = OUTPUT_DIR / "CHARTS"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"

for directory in [DRE_DIR, CHARTS_DIR, VALIDATION_DIR]:
    directory.mkdir(parents=True, exist_ok=True)

TOLERANCE = 0.01

print("=" * 80)
print("FIA CONSULTING TECH")
print("FP&A FINANCIAL MODEL")
print("MODULE 03 - INCOME STATEMENT")
print("=" * 80)

# ============================================================
# 2. FUNCAO DE IMPORTACAO DAS BASES
# ============================================================

def load_data(filename):

    path = INPUT_DIR / filename

    if not path.exists():
        raise FileNotFoundError(path)

    df = pd.read_excel(
        path,
        sheet_name="Dados",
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
                f"Duplicate months: {filename}"
            )

    print(f"[LOADED] {filename}")

    return df

# ============================================================
# 3. IMPORTACAO DAS FONTES PRIMARIAS
# ============================================================

sales = load_data("05_Vendas.xlsx")

costs = load_data("08_Custos.xlsx")

opex = load_data("09_Despesas_Operacionais.xlsx")

fixed_assets = load_data("11_Ativo_Imobilizado.xlsx")

debt = load_data("16_Endividamento.xlsx")

taxes = load_data("17_Tributos.xlsx")

# DRE original utilizada exclusivamente como referencia

dre_reference = load_data("18_DRE.xlsx")

# ============================================================
# 4. VALIDACAO DO CALENDARIO HISTORICO
# ============================================================

expected_dates = pd.date_range(
    start="2023-10-01",
    periods=36,
    freq="ME"
)

sources = {
    "Sales": sales,
    "Costs": costs,
    "OPEX": opex,
    "Fixed Assets": fixed_assets,
    "Debt": debt,
    "Taxes": taxes,
    "DRE Reference": dre_reference
}

for name, dataframe in sources.items():

    actual_dates = pd.DatetimeIndex(dataframe["mes"])

    if not actual_dates.equals(expected_dates):

        raise ValueError(
            f"Invalid historical calendar: {name}"
        )

print("\n[OK] Historical calendar validated.")

# ============================================================
# 5. INTEGRACAO DAS FONTES PRIMARIAS
# ============================================================

dre = sales[[
    "mes",
    "receita_bruta_brl"
]].copy()

dre = dre.merge(
    taxes[[
        "mes",
        "deducoes_receita_brl",
        "ir_cs_brl"
    ]],
    on="mes",
    how="inner",
    validate="one_to_one"
)

dre = dre.merge(
    costs[[
        "mes",
        "cmv_brl"
    ]],
    on="mes",
    how="inner",
    validate="one_to_one"
)

dre = dre.merge(
    opex[[
        "mes",
        "pessoal_brl",
        "administrativo_brl",
        "marketing_brl"
    ]],
    on="mes",
    how="inner",
    validate="one_to_one"
)

dre = dre.merge(
    fixed_assets[[
        "mes",
        "depreciacao_brl"
    ]],
    on="mes",
    how="inner",
    validate="one_to_one"
)

dre = dre.merge(
    debt[[
        "mes",
        "juros_brl"
    ]],
    on="mes",
    how="inner",
    validate="one_to_one"
)

dre = dre.rename(columns={
    "deducoes_receita_brl": "deducoes_brl"
})

if len(dre) != 36:
    raise ValueError("Unexpected number of historical months.")

numeric_columns = dre.columns.drop("mes")

dre[numeric_columns] = dre[numeric_columns].apply(
    pd.to_numeric,
    errors="raise"
)

if not np.isfinite(dre[numeric_columns].to_numpy()).all():
    raise ValueError("Invalid numeric values in source data.")

# ============================================================
# 6. RECONSTRUCAO INDEPENDENTE DA DRE
# ============================================================

# Receita liquida

dre["receita_liquida_brl"] = (
    dre["receita_bruta_brl"]
    - dre["deducoes_brl"]
)

# Lucro bruto

dre["lucro_bruto_brl"] = (
    dre["receita_liquida_brl"]
    - dre["cmv_brl"]
)

# Despesas operacionais

dre["opex_brl"] = (
    dre["pessoal_brl"]
    + dre["administrativo_brl"]
    + dre["marketing_brl"]
)

# EBITDA

dre["ebitda_brl"] = (
    dre["lucro_bruto_brl"]
    - dre["opex_brl"]
)

# EBIT

dre["ebit_brl"] = (
    dre["ebitda_brl"]
    - dre["depreciacao_brl"]
)

# Earnings Before Taxes

dre["ebt_brl"] = (
    dre["ebit_brl"]
    - dre["juros_brl"]
)

# Lucro liquido

dre["lucro_liquido_brl"] = (
    dre["ebt_brl"]
    - dre["ir_cs_brl"]
)

# ============================================================
# 7. FUNCAO DE DIVISAO SEGURA
# ============================================================

def safe_divide(numerator, denominator):

    denominator = denominator.replace(0, np.nan)

    return numerator.div(denominator)

# ============================================================
# 8. CALCULO DAS MARGENS FINANCEIRAS
# ============================================================

def calculate_margins(dataframe):

    df = dataframe.copy()

    df["margem_bruta"] = safe_divide(
        df["lucro_bruto_brl"],
        df["receita_liquida_brl"]
    )

    df["margem_ebitda"] = safe_divide(
        df["ebitda_brl"],
        df["receita_liquida_brl"]
    )

    df["margem_ebit"] = safe_divide(
        df["ebit_brl"],
        df["receita_liquida_brl"]
    )

    df["margem_liquida"] = safe_divide(
        df["lucro_liquido_brl"],
        df["receita_liquida_brl"]
    )

    return df

# ============================================================
# 9. ORGANIZACAO DA DRE
# ============================================================

financial_columns = [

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

dre = dre[["mes"] + financial_columns].copy()

dre_monthly = calculate_margins(dre)

dre_monthly["ano"] = dre_monthly["mes"].dt.year

dre_monthly["quarter"] = (
    dre_monthly["mes"].dt.to_period("Q").astype(str)
)

dre_monthly["cenario"] = "ACT"

# ============================================================
# 10. ANALISE VERTICAL
# ============================================================

# Receita liquida = 100%

vertical_analysis = dre[["mes"]].copy()

for column in financial_columns:

    vertical_analysis[column] = safe_divide(
        dre[column],
        dre["receita_liquida_brl"]
    )

# ============================================================
# 11. ANALISE HORIZONTAL - MONTH OVER MONTH
# ============================================================

mom_analysis = dre[["mes"]].copy()

for column in financial_columns:

    previous = dre[column].shift(1)

    mom_analysis[column] = safe_divide(
        dre[column] - previous,
        previous.abs()
    )

# ============================================================
# 12. ANALISE HORIZONTAL - YEAR OVER YEAR
# ============================================================

yoy_analysis = dre[["mes"]].copy()

for column in financial_columns:

    previous = dre[column].shift(12)

    yoy_analysis[column] = safe_divide(
        dre[column] - previous,
        previous.abs()
    )

# ============================================================
# 13. CONSOLIDACAO TRIMESTRAL
# ============================================================

dre_quarterly = (
    dre_monthly.groupby(
        "quarter",
        as_index=False
    )[financial_columns]
    .sum()
)

dre_quarterly = calculate_margins(dre_quarterly)

dre_quarterly["cenario"] = "ACT"

# Quarter over Quarter

qoq_analysis = dre_quarterly[["quarter"]].copy()

for column in financial_columns:

    previous = dre_quarterly[column].shift(1)

    qoq_analysis[column] = safe_divide(
        dre_quarterly[column] - previous,
        previous.abs()
    )

# ============================================================
# 14. CONSOLIDACAO ANUAL
# ============================================================

dre_annual = (
    dre_monthly.groupby(
        "ano",
        as_index=False
    )[financial_columns]
    .sum()
)

months_per_year = (
    dre_monthly.groupby("ano")
    .size()
)

dre_annual["months_included"] = (
    dre_annual["ano"].map(months_per_year)
)

dre_annual["period_status"] = np.where(

    dre_annual["months_included"] == 12,

    "FULL YEAR",

    "PARTIAL YEAR"

)

dre_annual = calculate_margins(dre_annual)

dre_annual["cenario"] = "ACT"

# ============================================================
# 15. DRE GERENCIAL - FORMATO TRADICIONAL
# ============================================================

line_labels = {

    "receita_bruta_brl": "Gross Revenue",
    "deducoes_brl": "(-) Revenue Deductions",
    "receita_liquida_brl": "Net Revenue",
    "cmv_brl": "(-) COGS",
    "lucro_bruto_brl": "Gross Profit",
    "pessoal_brl": "(-) Personnel Expenses",
    "administrativo_brl": "(-) Administrative Expenses",
    "marketing_brl": "(-) Marketing Expenses",
    "opex_brl": "(-) Total OPEX",
    "ebitda_brl": "EBITDA",
    "depreciacao_brl": "(-) Depreciation",
    "ebit_brl": "EBIT",
    "juros_brl": "(-) Interest Expenses",
    "ebt_brl": "EBT",
    "ir_cs_brl": "(-) Income Taxes",
    "lucro_liquido_brl": "Net Income"

}

dre_management = (
    dre.set_index("mes")[financial_columns]
    .T
    .rename(index=line_labels)
)

dre_management.columns = (
    dre_management.columns.strftime("%Y-%m")
)

dre_management.index.name = "Income Statement"

dre_management = dre_management.reset_index()

# ============================================================
# 16. VALIDACAO INDEPENDENTE CONTRA A DRE ORIGINAL
# ============================================================

comparison_columns = [

    column for column in financial_columns

    if column in dre_reference.columns

]

comparison = dre.merge(
    dre_reference,
    on="mes",
    how="outer",
    suffixes=("_calculated", "_reference"),
    validate="one_to_one"
)

validation_results = []

for column in comparison_columns:

    calculated_column = f"{column}_calculated"

    reference_column = f"{column}_reference"

    for _, row in comparison.iterrows():

        calculated = row[calculated_column]

        reference = row[reference_column]

        difference = calculated - reference

        valid = (
            np.isfinite(calculated)
            and np.isfinite(reference)
            and abs(difference) <= TOLERANCE + 1e-9
        )

        validation_results.append({

            "Month": row["mes"],
            "Account": column,
            "Calculated": calculated,
            "Reference": reference,
            "Difference": difference,
            "Status": "PASS" if valid else "FAIL"

        })

dre_validation = pd.DataFrame(validation_results)

dre_exceptions = dre_validation[
    dre_validation["Status"] == "FAIL"
].copy()

total_tests = len(dre_validation)

passed_tests = int(
    (dre_validation["Status"] == "PASS").sum()
)

failed_tests = len(dre_exceptions)

pass_rate = passed_tests / total_tests

# ============================================================
# 17. EXECUTIVE SUMMARY
# ============================================================

executive_summary = pd.DataFrame({

    "Metric": [

        "Historical Months",
        "Historical Quarters",
        "Calendar Years Included",
        "Validation Tests",
        "Passed Tests",
        "Failed Tests",
        "Pass Rate (%)",
        "Total Gross Revenue (BRL)",
        "Total Net Revenue (BRL)",
        "Total EBITDA (BRL)",
        "Total Net Income (BRL)",
        "Historical EBITDA Margin (%)",
        "Historical Net Margin (%)"

    ],

    "Value": [

        len(dre_monthly),
        len(dre_quarterly),
        len(dre_annual),
        total_tests,
        passed_tests,
        failed_tests,
        pass_rate * 100,
        dre["receita_bruta_brl"].sum(),
        dre["receita_liquida_brl"].sum(),
        dre["ebitda_brl"].sum(),
        dre["lucro_liquido_brl"].sum(),

        (
            dre["ebitda_brl"].sum()
            / dre["receita_liquida_brl"].sum()
            * 100
        ) if dre["receita_liquida_brl"].sum() != 0
        else np.nan,

        (
            dre["lucro_liquido_brl"].sum()
            / dre["receita_liquida_brl"].sum()
            * 100
        ) if dre["receita_liquida_brl"].sum() != 0
        else np.nan

    ]

})

# ============================================================
# 18. FUNCAO DE EXPORTACAO PROFISSIONAL PARA EXCEL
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

            "num_format": "#,##0.00;[Red](#,##0.00)"

        })

        percent_format = workbook.add_format({

            "num_format": "0.00%;[Red](0.00%)"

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

                    40

                )

                is_percentage = (

                    str(column).startswith("margem_")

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

            if "Status" in dataframe.columns and len(dataframe):

                col = dataframe.columns.get_loc("Status")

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
# 19. EXPORTACAO DA DRE
# ============================================================

dre_report_path = (
    DRE_DIR / "03_Income_Statement_Actual.xlsx"
)

export_excel(

    dre_report_path,

    {

        "Executive_Summary": executive_summary,

        "Monthly_DRE": dre_monthly,

        "Quarterly_DRE": dre_quarterly,

        "Annual_DRE": dre_annual,

        "Management_DRE": dre_management,

        "Vertical_Analysis": vertical_analysis,

        "MoM_Analysis": mom_analysis,

        "YoY_Analysis": yoy_analysis,

        "QoQ_Analysis": qoq_analysis

    }

)

# ============================================================
# 20. EXPORTACAO DA VALIDACAO
# ============================================================

validation_path = (
    VALIDATION_DIR / "03_DRE_Validation_Report.xlsx"
)

export_excel(

    validation_path,

    {

        "Executive_Summary": executive_summary,

        "Detailed_Validation": dre_validation,

        "Exceptions": dre_exceptions

    }

)

# ============================================================
# 21. CONFIGURACAO DOS GRAFICOS
# ============================================================

plt.close("all")

def format_millions(value, position):

    return f"R$ {value / 1_000_000:,.1f}M"

money_formatter = mtick.FuncFormatter(
    format_millions
)

def finish_chart(fig, ax, filename):

    ax.grid(
        True,
        alpha=0.25
    )

    fig.autofmt_xdate()

    fig.tight_layout()

    fig.savefig(

        CHARTS_DIR / filename,

        dpi=200,

        bbox_inches="tight"

    )

    plt.show()

# ============================================================
# 22. GRAFICO 01 - RECEITA BRUTA E LIQUIDA
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.plot(
    dre_monthly["mes"],
    dre_monthly["receita_bruta_brl"],
    label="Gross Revenue",
    linewidth=2
)

ax.plot(
    dre_monthly["mes"],
    dre_monthly["receita_liquida_brl"],
    label="Net Revenue",
    linewidth=2
)

ax.set_title(
    "Gross Revenue vs Net Revenue | Monthly Actual",
    fontsize=15,
    fontweight="bold"
)

ax.set_ylabel("BRL")

ax.yaxis.set_major_formatter(money_formatter)

ax.legend()

finish_chart(
    fig,
    ax,
    "03_01_Revenue.png"
)

# ============================================================
# 23. GRAFICO 02 - EBITDA, EBIT E LUCRO LIQUIDO
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

for column, label in [

    ("ebitda_brl", "EBITDA"),

    ("ebit_brl", "EBIT"),

    ("lucro_liquido_brl", "Net Income")

]:

    ax.plot(

        dre_monthly["mes"],

        dre_monthly[column],

        label=label,

        linewidth=2

    )

ax.axhline(0, linewidth=1)

ax.set_title(
    "EBITDA, EBIT and Net Income | Monthly Actual",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend()

finish_chart(
    fig,
    ax,
    "03_02_Profitability.png"
)

# ============================================================
# 24. GRAFICO 03 - MARGENS FINANCEIRAS
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

for column, label in [

    ("margem_bruta", "Gross Margin"),

    ("margem_ebitda", "EBITDA Margin"),

    ("margem_ebit", "EBIT Margin"),

    ("margem_liquida", "Net Margin")

]:

    ax.plot(

        dre_monthly["mes"],

        dre_monthly[column],

        label=label,

        linewidth=2

    )

ax.set_title(
    "Financial Margins | Monthly Actual",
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
    "03_03_Financial_Margins.png"
)

# ============================================================
# 25. GRAFICO 04 - COMPOSICAO DO OPEX
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.stackplot(

    dre_monthly["mes"],

    dre_monthly["pessoal_brl"],

    dre_monthly["administrativo_brl"],

    dre_monthly["marketing_brl"],

    labels=[

        "Personnel",

        "Administrative",

        "Marketing"

    ],

    alpha=0.85

)

ax.set_title(
    "Operating Expenses Composition",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend(loc="upper left")

finish_chart(
    fig,
    ax,
    "03_04_OPEX_Composition.png"
)

# ============================================================
# 26. GRAFICO 05 - EBITDA TRIMESTRAL
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.bar(

    dre_quarterly["quarter"],

    dre_quarterly["ebitda_brl"]

)

ax.set_title(
    "Quarterly EBITDA | Actual",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(money_formatter)

ax.tick_params(axis="x", rotation=45)

finish_chart(
    fig,
    ax,
    "03_05_Quarterly_EBITDA.png"
)

# ============================================================
# 27. GRAFICO 06 - EVOLUCAO ANUAL
# ============================================================

fig, ax = plt.subplots(figsize=(12, 6))

x = np.arange(len(dre_annual))

width = 0.25

ax.bar(
    x - width,
    dre_annual["receita_liquida_brl"],
    width,
    label="Net Revenue"
)

ax.bar(
    x,
    dre_annual["ebitda_brl"],
    width,
    label="EBITDA"
)

ax.bar(
    x + width,
    dre_annual["lucro_liquido_brl"],
    width,
    label="Net Income"
)

year_labels = [

    f"{year}\n({months} months)"

    for year, months in zip(

        dre_annual["ano"],

        dre_annual["months_included"]

    )

]

ax.set_xticks(x)

ax.set_xticklabels(year_labels)

ax.set_title(
    "Annual Financial Performance | Actual",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(money_formatter)

ax.legend()

finish_chart(
    fig,
    ax,
    "03_06_Annual_Performance.png"
)

# ============================================================
# 28. GRAFICO 07 - CRESCIMENTO YOY DA RECEITA
# ============================================================

fig, ax = plt.subplots(figsize=(14, 6))

ax.plot(

    yoy_analysis["mes"],

    yoy_analysis["receita_liquida_brl"],

    linewidth=2,

    marker="o",

    markersize=4

)

ax.axhline(0, linewidth=1)

ax.set_title(
    "Net Revenue Growth | Year over Year",
    fontsize=15,
    fontweight="bold"
)

ax.yaxis.set_major_formatter(
    mtick.PercentFormatter(1.0)
)

finish_chart(
    fig,
    ax,
    "03_07_Revenue_YoY.png"
)

# ============================================================
# 29. RESULTADO FINAL NO CONSOLE
# ============================================================

print("\n" + "=" * 80)
print("INCOME STATEMENT - EXECUTIVE SUMMARY")
print("=" * 80)

print(executive_summary.to_string(index=False))

print("\n" + "=" * 80)
print("ANNUAL INCOME STATEMENT")
print("=" * 80)

print(

    dre_annual[[

        "ano",

        "months_included",

        "period_status",

        "receita_liquida_brl",

        "ebitda_brl",

        "lucro_liquido_brl"

    ]].to_string(index=False)

)

print("\n" + "=" * 80)
print("INDEPENDENT DRE VALIDATION")
print("=" * 80)

print(f"Validation tests: {total_tests:,}")

print(f"Passed tests: {passed_tests:,}")

print(f"Failed tests: {failed_tests:,}")

print(f"Pass rate: {pass_rate:.2%}")

if dre_exceptions.empty:

    print("No exceptions identified.")

else:

    print(dre_exceptions.head(30).to_string(index=False))

print("\n" + "=" * 80)
print("GENERATED OUTPUTS")
print("=" * 80)

print(f"\nDRE Report:\n{dre_report_path}")

print(f"File exists: {dre_report_path.exists()}")

print(f"\nValidation Report:\n{validation_path}")

print(f"File exists: {validation_path.exists()}")

print(f"\nCharts Directory:\n{CHARTS_DIR}")

print("\nCharts generated: 7")

print(

    f"\nProcessing time: "

    f"{time.perf_counter() - start_time:.2f} seconds"

)

print("\n" + "=" * 80)

if failed_tests == 0:

    print("SUCCESS: Income Statement reconstructed and validated.")

else:

    print("WARNING: Review DRE reconciliation exceptions.")

print("=" * 80)

# ============================================================
# END OF MODULE 03
# ============================================================