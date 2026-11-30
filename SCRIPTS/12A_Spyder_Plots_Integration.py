# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 14:36:16 2026

@author: maxin
"""

# ============================================================
# FIA CONSULTING TECH
# INTEGRATED FP&A FINANCIAL MODEL
# MODULE 12A - SPYDER PLOTS INTEGRATION
# ADVANCED FINANCIAL VISUALIZATION | DARK MODE
# ============================================================

from pathlib import Path
import time

import pandas as pd
import numpy as np

import matplotlib.pyplot as plt
import matplotlib.dates as mdates

from matplotlib.ticker import (
    FuncFormatter,
    PercentFormatter
)

start_time = time.perf_counter()

# ============================================================
# 01. ENVIRONMENT
# ============================================================

BASE_DIR = Path(__file__).resolve().parent.parent

OUTPUT_DIR = BASE_DIR / "OUTPUT"

DASHBOARD_DIR = OUTPUT_DIR / "DASHBOARD"

SCENARIO_DIR = OUTPUT_DIR / "SCENARIOS"

BUDGET_DIR = OUTPUT_DIR / "BUDGET"

LE_DIR = OUTPUT_DIR / "LATEST_ESTIMATE"

VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"

CHART_DIR = OUTPUT_DIR / "CHARTS" / "12A_DARK_MODE"

CHART_DIR.mkdir(
    parents=True,
    exist_ok=True
)

VALIDATION_DIR.mkdir(
    parents=True,
    exist_ok=True
)

# Display charts in Spyder.

SHOW_PLOTS = True

# Save high-resolution PNG files.

SAVE_PNG = True

DPI = 200

FIGSIZE = (14, 7)

plt.close("all")

# ============================================================
# 02. CENTRALIZED DARK MODE THEME
# ============================================================

THEME = {

    "background": "#000000",
    "panel": "#080C14",
    "text": "#F1F5F9",
    "muted": "#94A3B8",
    "grid": "#263449",

    "blue": "#008CFF",
    "cyan": "#00E5FF",
    "green": "#00D68F",
    "red": "#FF416C",
    "orange": "#FFB020",
    "purple": "#A855F7",
    "pink": "#EC4899",
    "white": "#FFFFFF",

    "ACT": "#94A3B8",
    "FCST": "#A855F7",
    "BUD": "#008CFF",

    "Worst Case": "#FF416C",
    "Base Case": "#008CFF",
    "Best Case": "#00D68F"
}

PALETTE = [

    THEME["blue"],
    THEME["cyan"],
    THEME["green"],
    THEME["purple"],
    THEME["orange"],
    THEME["pink"],
    THEME["red"]
]

plt.style.use("dark_background")

plt.rcParams.update({

    "figure.facecolor": THEME["background"],

    "axes.facecolor": THEME["background"],

    "axes.edgecolor": THEME["grid"],

    "axes.labelcolor": THEME["text"],

    "axes.titlecolor": THEME["white"],

    "xtick.color": THEME["muted"],

    "ytick.color": THEME["muted"],

    "text.color": THEME["text"],

    "grid.color": THEME["grid"],

    "grid.alpha": 0.45,

    "font.family": "DejaVu Sans",

    "font.size": 11,

    "axes.titlesize": 17,

    "axes.titleweight": "bold",

    "legend.facecolor": THEME["panel"],

    "legend.edgecolor": THEME["grid"],

    "legend.fontsize": 10,

    "figure.max_open_warning": 0,

    "savefig.facecolor": THEME["background"]
})

print("=" * 90)
print("FIA CONSULTING TECH")
print("MODULE 12A - SPYDER PLOTS INTEGRATION")
print("MATPLOTLIB | DARK MODE")
print("=" * 90)

# ============================================================
# 03. LOAD DATA
# ============================================================

def read_excel(path, sheet):

    if not path.exists():

        raise FileNotFoundError(
            f"Required file not found: {path}"
        )

    frame = pd.read_excel(
        path,
        sheet_name=sheet
    )

    if "mes" in frame.columns:

        frame["mes"] = pd.to_datetime(
            frame["mes"]
        )

    return frame


master_path = (

    DASHBOARD_DIR /
    "12_Visualization_Master.csv"
)

if not master_path.exists():

    raise FileNotFoundError(

        "Module 12 visualization dataset not found. "
        "Run Module 12 before Module 12A."
    )

master = pd.read_csv(master_path)

master["mes"] = pd.to_datetime(
    master["mes"]
)

master = master.sort_values(
    "mes"
).reset_index(drop=True)

annual = pd.read_csv(

    DASHBOARD_DIR /
    "12_Annual_Financial_Summary.csv"
)

budget = read_excel(

    BUDGET_DIR /
    "10_Annual_Budget_2027.xlsx",

    "Monthly_Budget"
)

latest_estimate = read_excel(

    LE_DIR /
    "09_Latest_Estimate_2026.xlsx",

    "Monthly_LE"
)

scenarios = read_excel(

    SCENARIO_DIR /
    "11_Scenario_Analysis_2027.xlsx",

    "Monthly_Scenarios"
)

annual_scenarios = read_excel(

    SCENARIO_DIR /
    "11_Scenario_Analysis_2027.xlsx",

    "Annual_Scenarios"
)

break_even_monthly = read_excel(

    SCENARIO_DIR /
    "11_Break_Even_Analysis.xlsx",

    "Monthly_Break_Even"
)

break_even_annual = read_excel(

    SCENARIO_DIR /
    "11_Break_Even_Analysis.xlsx",

    "Annual_Break_Even"
)

price_volume = read_excel(

    SCENARIO_DIR /
    "11_Sensitivity_Analysis.xlsx",

    "Price_Volume"
)

working_capital_sensitivity = read_excel(

    SCENARIO_DIR /
    "11_Sensitivity_Analysis.xlsx",

    "Working_Capital"
)

tornado = read_excel(

    SCENARIO_DIR /
    "11_Sensitivity_Analysis.xlsx",

    "Tornado_Analysis"
)

stress_monthly = read_excel(

    SCENARIO_DIR /
    "11_Stress_Test.xlsx",

    "Monthly_Stress_Test"
)

stress_annual = read_excel(

    SCENARIO_DIR /
    "11_Stress_Test.xlsx",

    "Annual_Stress_Test"
)

print("[OK] Financial datasets imported.")

# ============================================================
# 04. FINANCIAL FORMATTERS
# ============================================================

def brl_formatter(value, position=None):

    sign = "-" if value < 0 else ""

    absolute = abs(value)

    if absolute >= 1_000_000_000:

        return f"{sign}R$ {absolute / 1e9:,.2f}B"

    if absolute >= 1_000_000:

        return f"{sign}R$ {absolute / 1e6:,.2f}M"

    if absolute >= 1_000:

        return f"{sign}R$ {absolute / 1e3:,.1f}K"

    return f"{sign}R$ {absolute:,.0f}"


BRL_FORMAT = FuncFormatter(brl_formatter)

NUMBER_FORMAT = FuncFormatter(

    lambda value, position:
        f"{value:,.0f}"
)

RATIO_FORMAT = FuncFormatter(

    lambda value, position:
        f"{value:,.1f}x"
)

PERCENT_FORMAT = PercentFormatter(

    xmax=1,

    decimals=1
)

# ============================================================
# 05. CHART ENGINE
# ============================================================

chart_registry = []

chart_errors = []

chart_counter = 0


def create_figure():

    fig, ax = plt.subplots(
        figsize=FIGSIZE
    )

    ax.set_axisbelow(True)

    ax.grid(

        True,

        linestyle="--",

        linewidth=0.6,

        alpha=0.4
    )

    ax.spines["top"].set_visible(False)

    ax.spines["right"].set_visible(False)

    return fig, ax


def apply_format(ax, unit):

    if unit == "BRL":

        ax.yaxis.set_major_formatter(
            BRL_FORMAT
        )

    elif unit == "PERCENT":

        ax.yaxis.set_major_formatter(
            PERCENT_FORMAT
        )

    elif unit == "COUNT":

        ax.yaxis.set_major_formatter(
            NUMBER_FORMAT
        )

    elif unit == "RATIO":

        ax.yaxis.set_major_formatter(
            RATIO_FORMAT
        )


def format_dates(ax):

    ax.xaxis.set_major_locator(

        mdates.MonthLocator(
            interval=4
        )
    )

    ax.xaxis.set_major_formatter(

        mdates.DateFormatter(
            "%b %Y"
        )
    )

    plt.setp(

        ax.get_xticklabels(),

        rotation=35,

        ha="right"
    )


def add_legend(ax):

    handles, labels = ax.get_legend_handles_labels()

    if handles:

        ax.legend(
            loc="best"
        )


def finish_chart(fig, title, name):

    global chart_counter

    chart_counter += 1

    chart_id = f"12A_{chart_counter:02d}"

    fig.suptitle(

        title,

        fontsize=18,

        fontweight="bold",

        color=THEME["white"],

        y=0.96
    )

    fig.text(

        0.02,

        0.02,

        "FIA CONSULTING TECH | FP&A ANALYTICS",

        fontsize=9,

        color=THEME["cyan"]
    )

    fig.text(

        0.98,

        0.02,

        "SYNTHETIC FINANCIAL DATA",

        fontsize=8,

        color=THEME["muted"],

        ha="right"
    )

    fig.tight_layout(

        rect=[0.02, 0.06, 0.98, 0.91]
    )

    path = CHART_DIR / f"{chart_id}_{name}.png"

    if SAVE_PNG:

        fig.savefig(

            path,

            dpi=DPI,

            bbox_inches="tight",

            facecolor=THEME["background"]
        )

    chart_registry.append({

        "Chart_ID": chart_id,

        "Chart": title,

        "File": str(path) if SAVE_PNG else "",

        "Status": "PASS"
    })

    print(

        f"[PLOT {chart_counter:02d}] {title}"
    )

    if SHOW_PLOTS:

        plt.show()

    plt.close(fig)


def run_chart(builder, title, name):

    existing_figures = set(
        plt.get_fignums()
    )

    try:

        fig = builder()

        finish_chart(

            fig,

            title,

            name
        )

    except Exception as error:

        chart_errors.append({

            "Chart": title,

            "Error": str(error)
        })

        print(

            f"[ERROR] {title}: {error}"
        )

    finally:

        new_figures = (

            set(plt.get_fignums())

            - existing_figures
        )

        for number in new_figures:

            plt.close(number)

# ============================================================
# 06. REUSABLE VISUALIZATION FUNCTIONS
# ============================================================

def integrated_line(metric, unit="BRL"):

    fig, ax = create_figure()

    previous = None

    for scenario in ["ACT", "FCST", "BUD"]:

        frame = master.loc[

            master["cenario"].eq(scenario)

        ].copy()

        if frame.empty:

            continue

        if previous is not None:

            frame = pd.concat(

                [previous.tail(1), frame],

                ignore_index=True
            )

        ax.plot(

            frame["mes"],

            frame[metric],

            color=THEME[scenario],

            linewidth=2.8,

            marker="o",

            markersize=3.5,

            linestyle=(

                "-" if scenario == "ACT"

                else "--"
            ),

            label=scenario
        )

        previous = frame

    ax.axvline(

        pd.Timestamp("2026-09-30"),

        color=THEME["purple"],

        linestyle=":",

        alpha=0.7
    )

    ax.axvline(

        pd.Timestamp("2026-12-31"),

        color=THEME["blue"],

        linestyle=":",

        alpha=0.7
    )

    format_dates(ax)

    apply_format(ax, unit)

    add_legend(ax)

    return fig


def multi_line(
    frame,
    metrics,
    labels,
    unit="BRL"
):

    fig, ax = create_figure()

    for index, metric in enumerate(metrics):

        ax.plot(

            frame["mes"],

            frame[metric],

            color=PALETTE[index % len(PALETTE)],

            linewidth=2.5,

            marker="o",

            markersize=3,

            label=labels[index]
        )

    format_dates(ax)

    apply_format(ax, unit)

    add_legend(ax)

    return fig


def grouped_bar(
    frame,
    x_column,
    metrics,
    labels,
    unit="BRL"
):

    fig, ax = create_figure()

    x = np.arange(len(frame))

    width = 0.8 / len(metrics)

    for index, metric in enumerate(metrics):

        offset = (

            index - (len(metrics) - 1) / 2

        ) * width

        ax.bar(

            x + offset,

            frame[metric],

            width=width,

            color=PALETTE[index % len(PALETTE)],

            label=labels[index]
        )

    ax.set_xticks(x)

    ax.set_xticklabels(

        frame[x_column].astype(str),

        rotation=25,

        ha="right"
    )

    apply_format(ax, unit)

    add_legend(ax)

    return fig


def scenario_line(metric, unit="BRL"):

    fig, ax = create_figure()

    for scenario in [

        "Worst Case",

        "Base Case",

        "Best Case"
    ]:

        frame = scenarios.loc[

            scenarios["Scenario"].eq(scenario)

        ].sort_values("mes")

        ax.plot(

            frame["mes"],

            frame[metric],

            linewidth=2.8,

            marker="o",

            color=THEME[scenario],

            label=scenario
        )

    ax.xaxis.set_major_formatter(

        mdates.DateFormatter("%b")
    )

    apply_format(ax, unit)

    add_legend(ax)

    return fig


def donut(labels, values):

    values = np.asarray(

        values,

        dtype=float
    )

    if not np.isfinite(values).all():

        raise ValueError(
            "Nonfinite donut values."
        )

    if np.any(values < 0) or values.sum() <= 0:

        raise ValueError(

            "Donut requires nonnegative values "
            "and a positive total."
        )

    fig, ax = plt.subplots(

        figsize=(12, 8)
    )

    wedges, texts, percentages = ax.pie(

        values,

        labels=labels,

        colors=PALETTE[:len(values)],

        autopct="%1.1f%%",

        startangle=90,

        pctdistance=0.80,

        wedgeprops=dict(

            width=0.35,

            edgecolor=THEME["background"]
        ),

        textprops=dict(

            color=THEME["white"],

            fontsize=11
        )
    )

    ax.text(

        0,

        0,

        brl_formatter(values.sum()),

        ha="center",

        va="center",

        fontsize=22,

        fontweight="bold",

        color=THEME["cyan"]
    )

    ax.set_aspect("equal")

    return fig


def planning_comparison(metric, unit="BRL"):

    fig, ax = create_figure()

    le = latest_estimate.sort_values("mes")

    bud = budget.sort_values("mes")

    x = np.arange(12)

    ax.bar(

        x - 0.19,

        le[metric],

        width=0.38,

        color=THEME["cyan"],

        label="2026 Latest Estimate"
    )

    ax.bar(

        x + 0.19,

        bud[metric],

        width=0.38,

        color=THEME["blue"],

        label="2027 Budget"
    )

    ax.set_xticks(x)

    ax.set_xticklabels(

        bud["mes"].dt.strftime("%b")
    )

    apply_format(ax, unit)

    add_legend(ax)

    return fig

# ============================================================
# 07. EXECUTIVE FINANCIAL OVERVIEW
# ============================================================

for metric, title, name in [

    (
        "receita_liquida_brl",
        "Integrated Net Revenue | 51 Months",
        "Integrated_Revenue"
    ),

    (
        "ebitda_brl",
        "Integrated EBITDA | 51 Months",
        "Integrated_EBITDA"
    ),

    (
        "lucro_liquido_brl",
        "Integrated Net Income | 51 Months",
        "Integrated_Net_Income"
    ),

    (
        "caixa_brl",
        "Integrated Cash Position | 51 Months",
        "Integrated_Cash"
    ),

    (
        "free_cash_flow_brl",
        "Integrated Free Cash Flow | 51 Months",
        "Integrated_FCF"
    )
]:

    run_chart(

        lambda m=metric:
            integrated_line(m),

        title,

        name
    )


run_chart(

    lambda: grouped_bar(

        annual,

        "Period",

        [

            "receita_liquida_brl",

            "ebitda_brl",

            "lucro_liquido_brl"
        ],

        [

            "Revenue",

            "EBITDA",

            "Net Income"
        ]
    ),

    "Annual Financial Performance",

    "Annual_Performance"
)


run_chart(

    lambda: multi_line(

        master,

        [

            "ltm_revenue_brl",

            "ltm_ebitda_brl",

            "ltm_net_income_brl"
        ],

        [

            "LTM Revenue",

            "LTM EBITDA",

            "LTM Net Income"
        ]
    ),

    "Last Twelve Months | Financial Performance",

    "LTM_Performance"
)

# ============================================================
# 08. PROFITABILITY
# ============================================================

run_chart(

    lambda: multi_line(

        master,

        [

            "gross_margin",

            "ebitda_margin",

            "margem_liquida"
        ],

        [

            "Gross Margin",

            "EBITDA Margin",

            "Net Margin"
        ],

        "PERCENT"
    ),

    "Profitability Margin Evolution",

    "Profitability_Margins"
)


run_chart(

    lambda: multi_line(

        master,

        [

            "revenue_mom",

            "revenue_yoy"
        ],

        [

            "Month over Month",

            "Year over Year"
        ],

        "PERCENT"
    ),

    "Revenue Growth | MoM and YoY",

    "Revenue_Growth"
)


run_chart(

    lambda: multi_line(

        master,

        [

            "cmv_brl",

            "opex_brl",

            "depreciacao_brl"
        ],

        [

            "COGS",

            "OPEX",

            "Depreciation"
        ]
    ),

    "Operating Cost Structure",

    "Operating_Costs"
)

# ============================================================
# 09. INCOME STATEMENT WATERFALL
# ============================================================

def waterfall(labels, values, totals):

    fig, ax = create_figure()

    running = 0

    for index, value in enumerate(values):

        if index in totals:

            bottom = min(0, value)

            height = abs(value)

            running = value

            color = THEME["blue"]

        else:

            next_value = running + value

            bottom = min(running, next_value)

            height = abs(value)

            color = (

                THEME["green"]

                if value >= 0

                else THEME["red"]
            )

            running = next_value

        ax.bar(

            index,

            height,

            bottom=bottom,

            color=color,

            width=0.68
        )

        ax.annotate(

            brl_formatter(value),

            xy=(index, bottom + height),

            xytext=(0, 7),

            textcoords="offset points",

            ha="center",

            fontsize=9
        )

    ax.axhline(

        0,

        color=THEME["white"],

        linewidth=0.8
    )

    ax.set_xticks(
        np.arange(len(labels))
    )

    ax.set_xticklabels(

        labels,

        rotation=30,

        ha="right"
    )

    apply_format(ax, "BRL")

    ax.margins(y=0.15)

    return fig


def income_statement_waterfall():

    r = budget.sum(
        numeric_only=True
    )

    labels = [

        "Gross Revenue",

        "Deductions",

        "Net Revenue",

        "COGS",

        "Gross Profit",

        "OPEX",

        "EBITDA",

        "Depreciation",

        "EBIT",

        "Interest",

        "Taxes",

        "Net Income"
    ]

    values = [

        r["receita_bruta_brl"],

        -abs(r["deducoes_brl"]),

        r["receita_liquida_brl"],

        -abs(r["cmv_brl"]),

        r["lucro_bruto_brl"],

        -abs(r["opex_brl"]),

        r["ebitda_brl"],

        -abs(r["depreciacao_brl"]),

        r["ebit_brl"],

        -abs(r["juros_brl"]),

        -abs(r["ir_cs_brl"]),

        r["lucro_liquido_brl"]
    ]

    return waterfall(

        labels,

        values,

        totals={0, 2, 4, 6, 8, 11}
    )


run_chart(

    income_statement_waterfall,

    "Income Statement Waterfall | Budget 2027",

    "Income_Statement_Waterfall"
)

# ============================================================
# 10. BALANCE SHEET
# ============================================================

run_chart(

    lambda: multi_line(

        master,

        [

            "ativo_brl",

            "patrimonio_liquido_brl",

            "total_liabilities_brl"
        ],

        [

            "Total Assets",

            "Equity",

            "Liabilities"
        ]
    ),

    "Balance Sheet Evolution",

    "Balance_Sheet"
)


def asset_composition():

    fig, ax = create_figure()

    ax.stackplot(

        master["mes"],

        master["caixa_brl"],

        master["recebiveis_brl"],

        master["estoque_brl"],

        master["imobilizado_liquido_brl"],

        labels=[

            "Cash",

            "Receivables",

            "Inventory",

            "Fixed Assets"
        ],

        colors=PALETTE[:4],

        alpha=0.85
    )

    format_dates(ax)

    apply_format(ax, "BRL")

    add_legend(ax)

    return fig


run_chart(

    asset_composition,

    "Asset Composition | Stacked Area",

    "Asset_Composition"
)


closing_budget = budget.sort_values(

    "mes"

).iloc[-1]


run_chart(

    lambda: donut(

        [

            "Cash",

            "Receivables",

            "Inventory",

            "Fixed Assets"
        ],

        [

            closing_budget["caixa_brl"],

            closing_budget["recebiveis_brl"],

            closing_budget["estoque_brl"],

            closing_budget["imobilizado_liquido_brl"]
        ]
    ),

    "Asset Composition | December 2027",

    "Asset_Donut"
)


run_chart(

    lambda: multi_line(

        master,

        [

            "divida_brl",

            "net_debt_brl"
        ],

        [

            "Financial Debt",

            "Net Debt"
        ]
    ),

    "Financial Debt and Net Debt",

    "Financial_Debt"
)


run_chart(

    lambda: multi_line(

        master,

        [

            "equity_ratio",

            "debt_to_equity"
        ],

        [

            "Equity Ratio",

            "Debt to Equity"
        ],

        "PERCENT"
    ),

    "Capital Structure Ratios",

    "Capital_Structure"
)

# ============================================================
# 11. CASH FLOW AND TREASURY
# ============================================================

run_chart(

    lambda: multi_line(

        master,

        [

            "fco_brl",

            "fci_brl",

            "financing_cash_flow_brl"
        ],

        [

            "Operating Cash Flow",

            "Investing Cash Flow",

            "Financing Cash Flow"
        ]
    ),

    "Cash Flow Statement | Three Activities",

    "Cash_Flow_Activities"
)


run_chart(

    lambda: multi_line(

        master,

        [

            "fco_brl",

            "free_cash_flow_brl"
        ],

        [

            "Operating Cash Flow",

            "Free Cash Flow"
        ]
    ),

    "Operating Cash Flow versus Free Cash Flow",

    "Operating_and_Free_Cash_Flow"
)


def cash_flow_waterfall():

    frame = budget.sort_values("mes")

    return waterfall(

        [

            "Opening Cash",

            "Operating",

            "Investing",

            "Financing",

            "Closing Cash"
        ],

        [

            frame["caixa_inicial_brl"].iloc[0],

            frame["fco_brl"].sum(),

            frame["fci_brl"].sum(),

            frame["financing_cash_flow_brl"].sum(),

            frame["caixa_final_brl"].iloc[-1]
        ],

        totals={0, 4}
    )


run_chart(

    cash_flow_waterfall,

    "Cash Flow Bridge | Budget 2027",

    "Cash_Flow_Waterfall"
)


run_chart(

    lambda: multi_line(

        master,

        [

            "cash_conversion_ratio",

            "free_cash_flow_margin"
        ],

        [

            "CFO / EBITDA",

            "FCF Margin"
        ],

        "PERCENT"
    ),

    "Cash Conversion Efficiency",

    "Cash_Conversion_Efficiency"
)

# ============================================================
# 12. WORKING CAPITAL
# ============================================================

run_chart(

    lambda: multi_line(

        master,

        [

            "recebiveis_brl",

            "estoque_brl",

            "fornecedores_brl"
        ],

        [

            "Receivables",

            "Inventory",

            "Payables"
        ]
    ),

    "Working Capital Components",

    "Working_Capital_Components"
)


run_chart(

    lambda: integrated_line(

        "working_capital_brl"
    ),

    "Net Operating Working Capital",

    "Working_Capital"
)


run_chart(

    lambda: multi_line(

        master,

        ["dso", "dio", "dpo"],

        ["DSO", "DIO", "DPO"],

        "COUNT"
    ),

    "Working Capital Days | DSO, DIO and DPO",

    "Working_Capital_Days"
)


run_chart(

    lambda: integrated_line(

        "cash_conversion_cycle",

        "COUNT"
    ),

    "Cash Conversion Cycle | Days",

    "Cash_Conversion_Cycle"
)

# ============================================================
# 13. CUSTOMER AND MARKETING ANALYTICS
# ============================================================

for metric, title, name, unit in [

    (

        "clientes_finais",

        "Active Customer Base",

        "Customer_Base",

        "COUNT"
    ),

    (

        "cac_brl",

        "Customer Acquisition Cost",

        "CAC",

        "BRL"
    ),

    (

        "ltv_receita_brl",

        "Revenue-Based Customer Lifetime Value",

        "LTV",

        "BRL"
    ),

    (

        "ltv_to_cac",

        "Customer Unit Economics | LTV / CAC",

        "LTV_CAC",

        "RATIO"
    ),

    (

        "churn",

        "Customer Churn Rate",

        "Churn",

        "PERCENT"
    ),

    (

        "roas",

        "Return on Advertising Spend",

        "ROAS",

        "RATIO"
    ),

    (

        "roi",

        "Campaign Return on Investment",

        "ROI",

        "PERCENT"
    )
]:

    run_chart(

        lambda m=metric, u=unit:

            integrated_line(m, u),

        title,

        name
    )


run_chart(

    lambda: multi_line(

        master,

        ["novos", "perdidos"],

        ["New Customers", "Lost Customers"],

        "COUNT"
    ),

    "Customer Acquisition and Loss",

    "Customer_Acquisition"
)

# ============================================================
# 14. BUDGET VERSUS LATEST ESTIMATE
# ============================================================

for metric, title, name in [

    (

        "receita_liquida_brl",

        "Budget versus Latest Estimate | Revenue",

        "Budget_LE_Revenue"
    ),

    (

        "ebitda_brl",

        "Budget versus Latest Estimate | EBITDA",

        "Budget_LE_EBITDA"
    ),

    (

        "lucro_liquido_brl",

        "Budget versus Latest Estimate | Net Income",

        "Budget_LE_Net_Income"
    ),

    (

        "opex_brl",

        "Budget versus Latest Estimate | OPEX",

        "Budget_LE_OPEX"
    ),

    (

        "capex_brl",

        "Budget versus Latest Estimate | CAPEX",

        "Budget_LE_CAPEX"
    ),

    (

        "caixa_brl",

        "Budget versus Latest Estimate | Closing Cash",

        "Budget_LE_Cash"
    )
]:

    run_chart(

        lambda m=metric:

            planning_comparison(m),

        title,

        name
    )

# ============================================================
# 15. SCENARIO ANALYSIS
# ============================================================

for metric, title, name in [

    (

        "receita_liquida_brl",

        "Revenue | Worst, Base and Best Case",

        "Scenario_Revenue"
    ),

    (

        "ebitda_brl",

        "EBITDA | Worst, Base and Best Case",

        "Scenario_EBITDA"
    ),

    (

        "lucro_liquido_brl",

        "Net Income | Worst, Base and Best Case",

        "Scenario_Net_Income"
    ),

    (

        "caixa_brl",

        "Cash Position | Worst, Base and Best Case",

        "Scenario_Cash"
    ),

    (

        "free_cash_flow_brl",

        "Free Cash Flow | Scenario Comparison",

        "Scenario_FCF"
    ),

    (

        "capex_brl",

        "CAPEX | Scenario Comparison",

        "Scenario_CAPEX"
    )
]:

    run_chart(

        lambda m=metric:

            scenario_line(m),

        title,

        name
    )

# ============================================================
# 16. TORNADO SENSITIVITY ANALYSIS
# ============================================================

def tornado_chart(metric):

    frame = tornado.loc[

        tornado["Metric"].eq(metric)

    ].sort_values(

        "Maximum_Absolute_Impact_BRL"
    )

    if frame.empty:

        raise ValueError(

            f"No tornado records for {metric}"
        )

    fig, ax = create_figure()

    y = np.arange(len(frame))

    ax.barh(

        y - 0.18,

        frame["Low_Shock_Impact_BRL"],

        height=0.34,

        color=THEME["cyan"],

        label="Lower Driver Shock"
    )

    ax.barh(

        y + 0.18,

        frame["High_Shock_Impact_BRL"],

        height=0.34,

        color=THEME["orange"],

        label="Upper Driver Shock"
    )

    ax.set_yticks(y)

    ax.set_yticklabels(

        frame["Driver"]
    )

    ax.axvline(

        0,

        color=THEME["white"],

        linewidth=1.5
    )

    ax.xaxis.set_major_formatter(

        BRL_FORMAT
    )

    add_legend(ax)

    return fig


for metric, title, name in [

    (

        "ebitda_brl",

        "Tornado Analysis | EBITDA",

        "Tornado_EBITDA"
    ),

    (

        "caixa_brl",

        "Tornado Analysis | Closing Cash",

        "Tornado_Cash"
    ),

    (

        "lucro_liquido_brl",

        "Tornado Analysis | Net Income",

        "Tornado_Net_Income"
    )
]:

    run_chart(

        lambda m=metric:

            tornado_chart(m),

        title,

        name
    )

# ============================================================
# 17. SENSITIVITY HEATMAPS
# ============================================================

def heatmap(
    frame,
    row,
    column,
    metric,
    percent_axes=False
):

    matrix = frame.pivot(

        index=row,

        columns=column,

        values=metric

    ).sort_index().sort_index(axis=1)

    data = matrix.to_numpy(

        dtype=float
    ) / 1_000_000

    fig, ax = create_figure()

    image = ax.imshow(

        data,

        cmap="viridis",

        aspect="auto",

        origin="lower"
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

    if percent_axes:

        xlabels = [

            f"{value:+.0%}"

            for value in matrix.columns
        ]

        ylabels = [

            f"{value:+.0%}"

            for value in matrix.index
        ]

    else:

        xlabels = [

            f"{value:+g}d"

            for value in matrix.columns
        ]

        ylabels = [

            f"{value:+g}d"

            for value in matrix.index
        ]

    ax.set_xticklabels(xlabels)

    ax.set_yticklabels(ylabels)

    ax.set_xlabel(

        column.replace("_", " ")
    )

    ax.set_ylabel(

        row.replace("_", " ")
    )

    ax.grid(False)

    for i in range(data.shape[0]):

        for j in range(data.shape[1]):

            value = data[i, j]

            if np.isfinite(value):

                normalized = image.norm(value)

                color = (

                    "#000000"

                    if normalized > 0.65

                    else "#FFFFFF"
                )

                ax.text(

                    j,

                    i,

                    f"{value:.2f}",

                    ha="center",

                    va="center",

                    color=color,

                    fontsize=9
                )

    return fig


run_chart(

    lambda: heatmap(

        price_volume,

        "Volume_Shock",

        "Ticket_Shock",

        "EBITDA_BRL",

        True
    ),

    "Price and Volume Sensitivity | EBITDA",

    "Price_Volume_Heatmap"
)


run_chart(

    lambda: heatmap(

        working_capital_sensitivity,

        "DSO_Shock",

        "DPO_Shock",

        "Closing_Cash_BRL"
    ),

    "DSO and DPO Sensitivity | Closing Cash",

    "Working_Capital_Cash_Heatmap"
)


run_chart(

    lambda: heatmap(

        working_capital_sensitivity,

        "DSO_Shock",

        "DPO_Shock",

        "Free_Cash_Flow_BRL"
    ),

    "DSO and DPO Sensitivity | Free Cash Flow",

    "Working_Capital_FCF_Heatmap"
)

# ============================================================
# 18. THREE-DIMENSIONAL FINANCIAL SENSITIVITY
# ============================================================

def sensitivity_surface():

    matrix = price_volume.pivot(

        index="Volume_Shock",

        columns="Ticket_Shock",

        values="EBITDA_BRL"

    ).sort_index().sort_index(axis=1)

    x, y = np.meshgrid(

        matrix.columns.to_numpy() * 100,

        matrix.index.to_numpy() * 100
    )

    z = matrix.to_numpy(

        dtype=float

    ) / 1_000_000

    fig = plt.figure(

        figsize=(14, 9)
    )

    ax = fig.add_subplot(

        111,

        projection="3d"
    )

    surface = ax.plot_surface(

        x,

        y,

        z,

        cmap="viridis",

        edgecolor="#263449",

        linewidth=0.3,

        antialiased=True
    )

    ax.set_xlabel(

        "Average Ticket Shock (%)",

        labelpad=15
    )

    ax.set_ylabel(

        "Sales Volume Shock (%)",

        labelpad=15
    )

    ax.set_zlabel(

        "EBITDA (BRL M)",

        labelpad=12
    )

    ax.view_init(

        elev=30,

        azim=-135
    )

    for axis in [

        ax.xaxis,

        ax.yaxis,

        ax.zaxis
    ]:

        axis.pane.set_facecolor(

            THEME["panel"]
        )

        axis.pane.set_edgecolor(

            THEME["grid"]
        )

    fig.colorbar(

        surface,

        ax=ax,

        shrink=0.65,

        pad=0.12,

        label="EBITDA (BRL M)"
    )

    return fig


run_chart(

    sensitivity_surface,

    "3D Financial Sensitivity | Price x Volume x EBITDA",

    "EBITDA_Surface_3D"
)

# ============================================================
# 19. EBITDA CONTOUR
# ============================================================

def sensitivity_contour():

    matrix = price_volume.pivot(

        index="Volume_Shock",

        columns="Ticket_Shock",

        values="EBITDA_BRL"

    ).sort_index().sort_index(axis=1)

    x, y = np.meshgrid(

        matrix.columns.to_numpy() * 100,

        matrix.index.to_numpy() * 100
    )

    z = matrix.to_numpy(

        dtype=float

    ) / 1_000_000

    fig, ax = create_figure()

    filled = ax.contourf(

        x,

        y,

        z,

        levels=20,

        cmap="viridis"
    )

    lines = ax.contour(

        x,

        y,

        z,

        levels=10,

        colors=THEME["white"],

        linewidths=0.6
    )

    ax.clabel(

        lines,

        inline=True,

        fontsize=9,

        fmt="%.2fM"
    )

    fig.colorbar(

        filled,

        ax=ax,

        label="EBITDA (BRL M)"
    )

    ax.set_xlabel(

        "Average Ticket Shock (%)"
    )

    ax.set_ylabel(

        "Sales Volume Shock (%)"
    )

    return fig


run_chart(

    sensitivity_contour,

    "EBITDA Profitability Contour",

    "EBITDA_Contour"
)

# ============================================================
# 20. BREAK-EVEN ANALYSIS
# CLASSIC REVENUE AND TOTAL COST INTERSECTION
# ============================================================

def break_even_row(scenario, level):

    frame = break_even_annual.loc[

        break_even_annual["Scenario"].eq(scenario)

        &

        break_even_annual[
            "Break_Even_Type"
        ].eq(level)
    ]

    if len(frame) != 1:

        raise ValueError(

            f"Expected one break-even record: "
            f"{scenario} | {level}"
        )

    return frame.iloc[0]


def classic_break_even(scenario, level):

    row = break_even_row(

        scenario,

        level
    )

    price = float(

        row["Average_Ticket_BRL"]
    )

    variable = float(

        row["Variable_Cost_Per_Order_BRL"]
    )

    fixed = float(

        row["Fixed_Cost_BRL"]
    )

    planned = float(

        row["Sales_Orders"]
    )

    be_orders = float(

        row["Break_Even_Orders_Exact"]
    )

    be_revenue = float(

        row["Break_Even_Revenue_BRL"]
    )

    if (

        not np.isfinite(be_orders)

        or be_orders < 0

        or price <= variable
    ):

        raise ValueError(

            "No economically valid positive "
            "break-even intersection."
        )

    maximum = max(

        planned * 1.20,

        be_orders * 1.50,

        1
    )

    quantity = np.linspace(

        0,

        maximum,

        1000
    )

    revenue = quantity * price

    total_cost = fixed + quantity * variable

    fig, ax = create_figure()

    ax.plot(

        quantity,

        revenue,

        color=THEME["green"],

        linewidth=3,

        label="Total Revenue"
    )

    ax.plot(

        quantity,

        total_cost,

        color=THEME["red"],

        linewidth=3,

        label="Total Costs"
    )

    ax.axhline(

        fixed,

        color=THEME["orange"],

        linestyle="--",

        linewidth=1.8,

        label="Fixed Costs"
    )

    # Loss area.

    ax.fill_between(

        quantity,

        revenue,

        total_cost,

        where=(revenue < total_cost),

        color=THEME["red"],

        alpha=0.18,

        interpolate=True,

        label="Loss Zone"
    )

    # Profit area.

    ax.fill_between(

        quantity,

        revenue,

        total_cost,

        where=(revenue >= total_cost),

        color=THEME["green"],

        alpha=0.18,

        interpolate=True,

        label="Profit Zone"
    )

    # Exact break-even point.

    ax.scatter(

        be_orders,

        be_revenue,

        color=THEME["cyan"],

        s=160,

        marker="D",

        edgecolors=THEME["white"],

        zorder=10
    )

    ax.axvline(

        be_orders,

        color=THEME["cyan"],

        linestyle=":",

        linewidth=2
    )

    ax.axhline(

        be_revenue,

        color=THEME["cyan"],

        linestyle=":",

        linewidth=1
    )

    ax.axvline(

        planned,

        color=THEME["blue"],

        linestyle="--",

        linewidth=2,

        label="Planned Orders"
    )

    text = (

        f"BREAK-EVEN POINT\n"

        f"Exact orders: {be_orders:,.2f}\n"

        f"Minimum whole orders: "

        f"{int(np.ceil(be_orders)):,}\n"

        f"Revenue: R$ {be_revenue:,.2f}\n"

        f"{level} = R$ 0"
    )

    ax.annotate(

        text,

        xy=(be_orders, be_revenue),

        xytext=(0.05, 0.94),

        textcoords="axes fraction",

        va="top",

        fontsize=11,

        color=THEME["white"],

        bbox=dict(

            boxstyle="round,pad=0.7",

            facecolor=THEME["panel"],

            edgecolor=THEME["cyan"]
        ),

        arrowprops=dict(

            arrowstyle="->",

            color=THEME["cyan"],

            linewidth=1.8
        )
    )

    ax.set_xlabel(

        "Sales Orders"
    )

    ax.set_ylabel(

        "Revenue and Costs (BRL)"
    )

    ax.xaxis.set_major_formatter(

        NUMBER_FORMAT
    )

    apply_format(ax, "BRL")

    ax.set_xlim(left=0)

    ax.set_ylim(bottom=0)

    ax.legend(

        loc="lower right"
    )

    return fig

# Generate nine independent break-even charts.

for scenario in [

    "Worst Case",

    "Base Case",

    "Best Case"
]:

    for level in [

        "EBITDA",

        "EBIT",

        "EBT"
    ]:

        run_chart(

            lambda s=scenario, l=level:

                classic_break_even(s, l),

            f"{level} Break-Even | {scenario}",

            f"Break_Even_{level}_"

            f"{scenario.replace(' ', '_')}"
        )

# ============================================================
# 21. PROFIT CROSSING ZERO
# ============================================================

def profit_zero_chart(level):

    fig, ax = create_figure()

    valid_rows = []

    for scenario in [

        "Worst Case",

        "Base Case",

        "Best Case"
    ]:

        row = break_even_row(

            scenario,

            level
        )

        be_orders = float(

            row["Break_Even_Orders_Exact"]
        )

        contribution = float(

            row["Contribution_Per_Order_BRL"]
        )

        if (

            np.isfinite(be_orders)

            and be_orders >= 0

            and contribution > 0
        ):

            valid_rows.append(

                (scenario, row)
            )

    if not valid_rows:

        raise ValueError(

            "No valid break-even records."
        )

    maximum = max(

        max(

            row["Sales_Orders"] * 1.2,

            row["Break_Even_Orders_Exact"] * 1.5

        )

        for _, row in valid_rows
    )

    quantity = np.linspace(

        0,

        maximum,

        1000
    )

    for scenario, row in valid_rows:

        profit = (

            quantity

            * row["Contribution_Per_Order_BRL"]

            - row["Fixed_Cost_BRL"]
        )

        be_orders = row[

            "Break_Even_Orders_Exact"
        ]

        ax.plot(

            quantity,

            profit,

            linewidth=3,

            color=THEME[scenario],

            label=scenario
        )

        ax.scatter(

            be_orders,

            0,

            s=120,

            marker="D",

            color=THEME[scenario],

            edgecolors=THEME["white"],

            zorder=10
        )

        ax.annotate(

            f"{be_orders:,.0f} orders",

            xy=(be_orders, 0),

            xytext=(

                0,

                20 + 18 * len(ax.texts)
            ),

            textcoords="offset points",

            color=THEME[scenario],

            fontsize=10,

            ha="center",

            arrowprops=dict(

                arrowstyle="-",

                color=THEME[scenario]
            )
        )

    ax.axhline(

        0,

        color=THEME["white"],

        linewidth=2,

        label="Zero Profit"
    )

    ax.set_xlabel(

        "Sales Orders"
    )

    ax.set_ylabel(

        f"{level} (BRL)"
    )

    ax.xaxis.set_major_formatter(

        NUMBER_FORMAT
    )

    apply_format(ax, "BRL")

    add_legend(ax)

    return fig


for level in [

    "EBITDA",

    "EBIT",

    "EBT"
]:

    run_chart(

        lambda l=level:

            profit_zero_chart(l),

        f"{level} | Zero Profit Intersection",

        f"{level}_Zero_Profit"
    )

# ============================================================
# 22. MONTHLY BREAK-EVEN REVENUE
# ============================================================

def monthly_break_even_chart():

    frame = break_even_monthly.loc[

        break_even_monthly["Scenario"].eq(

            "Base Case"
        )

        &

        break_even_monthly[
            "Break_Even_Type"
        ].eq("EBIT")

    ].sort_values("Period")

    fig, ax = create_figure()

    x = np.arange(len(frame))

    ax.bar(

        x,

        frame["Revenue_BRL"],

        color=THEME["blue"],

        alpha=0.8,

        label="Planned Revenue"
    )

    ax.plot(

        x,

        frame["Break_Even_Revenue_BRL"],

        color=THEME["red"],

        linewidth=3,

        marker="D",

        label="Break-Even Revenue"
    )

    ax.set_xticks(x)

    ax.set_xticklabels(

        frame["Period"].astype(str),

        rotation=30,

        ha="right"
    )

    apply_format(ax, "BRL")

    add_legend(ax)

    return fig


run_chart(

    monthly_break_even_chart,

    "Monthly Revenue versus EBIT Break-Even",

    "Monthly_Break_Even_Revenue"
)

# ============================================================
# 23. MONTHLY BREAK-EVEN ORDERS
# ============================================================

def monthly_break_even_orders():

    frame = break_even_monthly.loc[

        break_even_monthly["Scenario"].eq(

            "Base Case"
        )

        &

        break_even_monthly[
            "Break_Even_Type"
        ].eq("EBIT")

    ].sort_values("Period")

    return grouped_bar(

        frame,

        "Period",

        [

            "Sales_Orders",

            "Break_Even_Orders"
        ],

        [

            "Planned Orders",

            "Minimum Break-Even Orders"
        ],

        "COUNT"
    )


run_chart(

    monthly_break_even_orders,

    "Monthly Sales Orders versus Break-Even Orders",

    "Monthly_Break_Even_Orders"
)

# ============================================================
# 24. ANNUAL BREAK-EVEN COMPARISON
# ============================================================

def annual_break_even_comparison():

    frame = break_even_annual.pivot(

        index="Scenario",

        columns="Break_Even_Type",

        values="Break_Even_Revenue_BRL"

    ).reindex([

        "Worst Case",

        "Base Case",

        "Best Case"

    ]).reset_index()

    return grouped_bar(

        frame,

        "Scenario",

        [

            "EBITDA",

            "EBIT",

            "EBT"
        ],

        [

            "EBITDA Break-Even",

            "EBIT Break-Even",

            "EBT Break-Even"
        ]
    )


run_chart(

    annual_break_even_comparison,

    "Annual Break-Even | EBITDA, EBIT and EBT",

    "Annual_Break_Even_Comparison"
)

# ============================================================
# 25. MARGIN OF SAFETY AND OPERATING LEVERAGE
# ============================================================

def break_even_ratio(metric, unit):

    fig, ax = create_figure()

    for scenario in [

        "Worst Case",

        "Base Case",

        "Best Case"
    ]:

        frame = break_even_monthly.loc[

            break_even_monthly[
                "Scenario"
            ].eq(scenario)

            &

            break_even_monthly[
                "Break_Even_Type"
            ].eq("EBIT")

        ].sort_values("Period")

        values = frame[metric].replace(

            [np.inf, -np.inf],

            np.nan
        )

        ax.plot(

            frame["Period"].astype(str),

            values,

            color=THEME[scenario],

            linewidth=2.8,

            marker="o",

            label=scenario
        )

    ax.axhline(

        0,

        color=THEME["white"],

        linewidth=1
    )

    plt.setp(

        ax.get_xticklabels(),

        rotation=30,

        ha="right"
    )

    apply_format(ax, unit)

    add_legend(ax)

    return fig


run_chart(

    lambda: break_even_ratio(

        "Margin_of_Safety_Pct",

        "PERCENT"
    ),

    "Margin of Safety | Scenario Comparison",

    "Margin_of_Safety"
)


run_chart(

    lambda: break_even_ratio(

        "Operating_Leverage",

        "RATIO"
    ),

    "Degree of Operating Leverage",

    "Operating_Leverage"
)

# ============================================================
# 26. LIQUIDITY STRESS TEST
# ============================================================

def liquidity_stress_chart():

    fig, ax = create_figure()

    for index, (name, frame) in enumerate(

        stress_monthly.groupby("Stress_Test")
    ):

        frame = frame.sort_values("mes")

        ax.plot(

            frame["mes"],

            frame["caixa_brl"],

            color=PALETTE[index % len(PALETTE)],

            linewidth=2.5,

            marker="o",

            label=name
        )

    reserve = stress_monthly[

        "Minimum_Cash_Reserve_BRL"
    ].iloc[0]

    ax.axhline(

        reserve,

        color=THEME["orange"],

        linestyle="--",

        linewidth=2,

        label="Minimum Cash Reserve"
    )

    ax.axhline(

        0,

        color=THEME["red"],

        linewidth=2,

        label="Zero Cash"
    )

    ax.xaxis.set_major_formatter(

        mdates.DateFormatter("%b")
    )

    apply_format(ax, "BRL")

    add_legend(ax)

    return fig


run_chart(

    liquidity_stress_chart,

    "Liquidity Stress Test | Monthly Cash Position",

    "Liquidity_Stress"
)


run_chart(

    lambda: grouped_bar(

        stress_annual,

        "Stress_Test",

        [

            "minimum_cash_brl",

            "caixa_brl"
        ],

        [

            "Minimum Cash",

            "Closing Cash"
        ]
    ),

    "Minimum and Closing Cash | Stress Tests",

    "Stress_Minimum_Cash"
)


run_chart(

    lambda: grouped_bar(

        stress_annual,

        "Stress_Test",

        [

            "Reserve_Gap_BRL",

            "funding_gap_brl"
        ],

        [

            "Reserve Shortfall",

            "Funding Gap"
        ]
    ),

    "Potential Funding Requirements",

    "Funding_Gap"
)

# ============================================================
# 27. CAPEX AND INVESTMENT ANALYTICS
# ============================================================

def integrated_capex():

    fig, ax = create_figure()

    colors = [

        THEME.get(scenario, THEME["blue"])

        for scenario in master["cenario"]
    ]

    ax.bar(

        master["mes"],

        master["capex_brl"],

        width=20,

        color=colors
    )

    format_dates(ax)

    apply_format(ax, "BRL")

    return fig


run_chart(

    integrated_capex,

    "Capital Expenditure | Historical and Planned",

    "Integrated_CAPEX"
)


def project_capex():

    fig, ax = create_figure()

    frame = budget.sort_values("mes")

    x = np.arange(len(frame))

    bottom = np.zeros(len(frame))

    for metric, label, color in [

        (

            "maintenance_capex_brl",

            "Maintenance",

            THEME["cyan"]
        ),

        (

            "technology_capex_brl",

            "Technology",

            THEME["blue"]
        ),

        (

            "growth_capex_brl",

            "Growth",

            THEME["purple"]
        )
    ]:

        values = frame[metric].to_numpy()

        ax.bar(

            x,

            values,

            bottom=bottom,

            color=color,

            label=label
        )

        bottom += values

    ax.set_xticks(x)

    ax.set_xticklabels(

        frame["mes"].dt.strftime("%b")
    )

    apply_format(ax, "BRL")

    add_legend(ax)

    return fig


run_chart(

    project_capex,

    "Project-Based CAPEX | Budget 2027",

    "Project_Based_CAPEX"
)


run_chart(

    lambda: donut(

        [

            "Maintenance",

            "Technology",

            "Growth"
        ],

        [

            budget["maintenance_capex_brl"].sum(),

            budget["technology_capex_brl"].sum(),

            budget["growth_capex_brl"].sum()
        ]
    ),

    "CAPEX Investment Allocation | Budget 2027",

    "CAPEX_Allocation"
)


run_chart(

    lambda: multi_line(

        master,

        [

            "capex_brl",

            "depreciacao_brl"
        ],

        [

            "CAPEX",

            "Depreciation"
        ]
    ),

    "CAPEX versus Depreciation",

    "CAPEX_Depreciation"
)


run_chart(

    lambda: integrated_line(

        "imobilizado_liquido_brl"
    ),

    "Net Fixed Asset Evolution",

    "Fixed_Assets"
)


run_chart(

    lambda: integrated_line(

        "capex_to_revenue",

        "PERCENT"
    ),

    "Capital Investment Intensity",

    "CAPEX_Intensity"
)

# ============================================================
# 28. FINAL VALIDATION
# ============================================================

registry = pd.DataFrame(

    chart_registry,

    columns=[

        "Chart_ID",

        "Chart",

        "File",

        "Status"
    ]
)

errors = pd.DataFrame(

    chart_errors,

    columns=[

        "Chart",

        "Error"
    ]
)

expected_charts = 74

exported_files = 0

if SAVE_PNG:

    exported_files = sum(

        Path(record["File"]).exists()

        and Path(record["File"]).stat().st_size > 0

        for record in chart_registry
    )

validation = pd.DataFrame([

    {

        "Control": "Integrated Financial Months",

        "Expected": 51,

        "Observed": len(master),

        "Status": (

            "PASS"

            if len(master) == 51

            else "FAIL"
        )
    },

    {

        "Control": "Chart Generation Errors",

        "Expected": 0,

        "Observed": len(errors),

        "Status": (

            "PASS"

            if errors.empty

            else "FAIL"
        )
    },

    {

        "Control": "Expected Charts",

        "Expected": expected_charts,

        "Observed": len(registry),

        "Status": (

            "PASS"

            if len(registry) == expected_charts

            else "FAIL"
        )
    },

    {

        "Control": "PNG Exports",

        "Expected": (

            len(registry) if SAVE_PNG else 0
        ),

        "Observed": exported_files,

        "Status": (

            "PASS"

            if exported_files == (

                len(registry) if SAVE_PNG else 0
            )

            else "FAIL"
        )
    }
])

summary = pd.DataFrame([

    ["Module", "12A - Spyder Plots Integration"],

    ["Visual Theme", "FIA Dark Mode"],

    ["Integrated Months", len(master)],

    ["Expected Charts", expected_charts],

    ["Generated Charts", len(registry)],

    ["Chart Errors", len(errors)],

    ["PNG Files Verified", exported_files],

    ["Original Financial Inputs Modified", 0],

    ["External API Calls", 0],

    ["Internet Required", "NO"],

    [

        "Processing Time Seconds",

        round(

            time.perf_counter() - start_time,

            2
        )
    ]

], columns=[

    "Metric",

    "Value"
])

report_path = (

    VALIDATION_DIR /

    "12A_Spyder_Plots_Validation.xlsx"
)

with pd.ExcelWriter(

    report_path,

    engine="xlsxwriter"

) as writer:

    for sheet, frame in {

        "Executive_Summary": summary,

        "Detailed_Validation": validation,

        "Chart_Registry": registry,

        "Chart_Errors": errors

    }.items():

        frame.to_excel(

            writer,

            sheet_name=sheet,

            index=False
        )

        worksheet = writer.sheets[sheet]

        worksheet.freeze_panes(1, 0)

        worksheet.set_column(

            0,

            max(len(frame.columns) - 1, 0),

            35
        )

registry.to_csv(

    CHART_DIR /

    "12A_Chart_Registry.csv",

    index=False,

    encoding="utf-8-sig"
)

# ============================================================
# 29. EXECUTIVE SUMMARY
# ============================================================

print("\n" + "=" * 90)

print("MODULE 12A - EXECUTIVE SUMMARY")

print("=" * 90)

print(

    summary.to_string(index=False)
)

print("\nVALIDATION")

print(

    validation.to_string(index=False)
)

if not errors.empty:

    print("\nCHART ERRORS")

    print(

        errors.to_string(index=False)
    )

print("\nOUTPUT DIRECTORY")

print(CHART_DIR)

print("\nVALIDATION REPORT")

print(report_path)

print("\n" + "=" * 90)

if validation["Status"].eq("PASS").all():

    print(

        "SUCCESS: SPYDER PLOTS INTEGRATION COMPLETED."
    )

    print(

        "DARK MODE FINANCIAL CHARTS GENERATED."
    )

    print(

        "BREAK-EVEN VISUALIZATIONS COMPLETED."
    )

    print(

        "ORIGINAL FINANCIAL INPUTS MODIFIED: 0"
    )

    print(

        "READY FOR MODULE 13 - DASH WEB APPLICATION."
    )

else:

    print(

        "MODULE 12A COMPLETED WITH EXCEPTIONS."
    )

    print(

        "Review the validation report."
    )

print("=" * 90)

# ============================================================
# END OF MODULE 12A
# FIA CONSULTING TECH
# ============================================================