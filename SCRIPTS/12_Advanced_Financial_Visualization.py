# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 14:23:50 2026

@author: maxin
"""

# -*- coding: utf-8 -*-

# ============================================================
# FIA CONSULTING TECH
# INTEGRATED FP&A FINANCIAL MODEL
# MODULE 12 - ADVANCED FINANCIAL VISUALIZATION
# INTERACTIVE FINANCIAL ANALYTICS | DARK MODE
# ============================================================

from pathlib import Path
import time
import json
import html

import pandas as pd
import numpy as np

import plotly
import plotly.express as px
import plotly.graph_objects as go
import plotly.io as pio

from plotly.subplots import make_subplots

start_time = time.perf_counter()

# ============================================================
# 01. ENVIRONMENT CONFIGURATION
# ============================================================

BASE_DIR = Path(__file__).resolve().parent.parent

OUTPUT_DIR = BASE_DIR / "OUTPUT"

CONSOLIDATION_DIR = OUTPUT_DIR / "CONSOLIDATION"
FORECAST_DIR = OUTPUT_DIR / "FORECAST"
LE_DIR = OUTPUT_DIR / "LATEST_ESTIMATE"
BUDGET_DIR = OUTPUT_DIR / "BUDGET"
SCENARIO_DIR = OUTPUT_DIR / "SCENARIOS"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"

INTERACTIVE_DIR = OUTPUT_DIR / "INTERACTIVE_CHARTS"
DASHBOARD_DIR = OUTPUT_DIR / "DASHBOARD"

CATEGORIES = [
    "EXECUTIVE",
    "PROFITABILITY",
    "BALANCE_SHEET",
    "CASH_FLOW",
    "WORKING_CAPITAL",
    "CUSTOMER_MARKETING",
    "PLANNING",
    "SCENARIOS",
    "BREAK_EVEN",
    "INVESTMENTS"
]

for directory in [
    INTERACTIVE_DIR,
    DASHBOARD_DIR,
    VALIDATION_DIR
]:
    directory.mkdir(parents=True, exist_ok=True)

for category in CATEGORIES:
    (INTERACTIVE_DIR / category).mkdir(
        parents=True,
        exist_ok=True
    )

pd.set_option("display.max_columns", None)
pd.set_option("display.width", 220)

# ============================================================
# 02. CENTRALIZED VISUAL IDENTITY
# CHANGE ALL DASHBOARD COLORS HERE
# ============================================================

THEME = {

    "background": "#000000",
    "panel": "#080C14",
    "plot_background": "#000000",

    "text": "#F1F5F9",
    "muted_text": "#94A3B8",
    "grid": "#1E293B",
    "border": "#263449",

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
    "LE": "#00E5FF",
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
    THEME["red"],
    THEME["muted_text"]
]

# True: opens every chart in the default browser.
# False: exports all charts without opening 75 browser tabs.

SHOW_EACH_CHART = False

# Opens the main executive dashboard after processing.

OPEN_EXECUTIVE_DASHBOARD = True

pio.renderers.default = "browser"

PLOT_CONFIG = {

    "responsive": True,
    "displaylogo": False,
    "scrollZoom": True,

    "toImageButtonOptions": {

        "format": "png",
        "filename": "FIA_Financial_Chart",
        "height": 900,
        "width": 1600,
        "scale": 2
    }
}

print("=" * 90)
print("FIA CONSULTING TECH")
print("MODULE 12 - ADVANCED FINANCIAL VISUALIZATION")
print("INTERACTIVE ANALYTICS | DARK MODE")
print("=" * 90)

print(f"Plotly Version: {plotly.__version__}")

# ============================================================
# 03. CUSTOM PLOTLY TEMPLATE
# ============================================================

template = go.layout.Template(

    layout=go.Layout(

        paper_bgcolor=THEME["background"],

        plot_bgcolor=THEME["plot_background"],

        font=dict(
            family="Arial, sans-serif",
            size=13,
            color=THEME["text"]
        ),

        title=dict(
            font=dict(
                size=23,
                color=THEME["white"]
            ),
            x=0.02,
            xanchor="left"
        ),

        colorway=PALETTE,

        xaxis=dict(
            gridcolor=THEME["grid"],
            linecolor=THEME["border"],
            zerolinecolor=THEME["border"],
            showgrid=True
        ),

        yaxis=dict(
            gridcolor=THEME["grid"],
            linecolor=THEME["border"],
            zerolinecolor=THEME["border"],
            showgrid=True
        ),

        hoverlabel=dict(
            bgcolor=THEME["panel"],
            font_color=THEME["white"],
            bordercolor=THEME["cyan"]
        ),

        legend=dict(
            bgcolor="rgba(0,0,0,0)",
            font=dict(size=12)
        )
    )
)

pio.templates["fia_dark"] = template
pio.templates.default = "fia_dark"

# ============================================================
# 04. LOAD VALIDATED FINANCIAL DATA
# ============================================================

def read_sheet(path, sheet):

    if not path.exists():
        raise FileNotFoundError(
            f"Required file not found: {path}"
        )

    frame = pd.read_excel(
        path,
        sheet_name=sheet
    )

    if "mes" in frame.columns:

        frame["mes"] = (
            pd.to_datetime(frame["mes"])
            .dt.to_period("M")
            .dt.to_timestamp("M")
        )

    return frame


def verify_validation(path):

    report = read_sheet(
        path,
        "Detailed_Validation"
    )

    if report.empty:
        raise ValueError(
            f"Empty validation report: {path.name}"
        )

    if "Status" not in report.columns:
        raise KeyError(
            f"Missing Status column: {path.name}"
        )

    status = (
        report["Status"]
        .astype(str)
        .str.strip()
        .str.upper()
    )

    if not status.eq("PASS").all():

        raise RuntimeError(
            f"Previous module validation failed: "
            f"{path.name}"
        )

    print(
        f"[OK] Validation confirmed: {path.name}"
    )

    return len(report)


module_10_controls = verify_validation(

    VALIDATION_DIR /
    "10_Budget_Validation_Report.xlsx"
)

module_11_controls = verify_validation(

    VALIDATION_DIR /
    "11_Scenario_Validation_Report.xlsx"
)

# ------------------------------------------------------------
# Historical Actual
# ------------------------------------------------------------

actual = read_sheet(

    CONSOLIDATION_DIR /
    "07_Financial_Master_Dataset.xlsx",

    "Monthly_Master"
)

# ------------------------------------------------------------
# Forecast 2026
# ------------------------------------------------------------

forecast = read_sheet(

    FORECAST_DIR /
    "08_Forecast_2026.xlsx",

    "Monthly_Forecast"
)

# ------------------------------------------------------------
# Latest Estimate 2026
# ------------------------------------------------------------

latest_estimate = read_sheet(

    LE_DIR /
    "09_Latest_Estimate_2026.xlsx",

    "Monthly_LE"
)

# ------------------------------------------------------------
# Budget 2027
# ------------------------------------------------------------

budget = read_sheet(

    BUDGET_DIR /
    "10_Annual_Budget_2027.xlsx",

    "Monthly_Budget"
)

# ------------------------------------------------------------
# Scenario Analysis
# ------------------------------------------------------------

scenario_path = (

    SCENARIO_DIR /
    "11_Scenario_Analysis_2027.xlsx"
)

scenarios = read_sheet(
    scenario_path,
    "Monthly_Scenarios"
)

annual_scenarios = read_sheet(
    scenario_path,
    "Annual_Scenarios"
)

scenario_bridges = read_sheet(
    scenario_path,
    "EBITDA_Bridges"
)

# ------------------------------------------------------------
# Sensitivity Analysis
# ------------------------------------------------------------

sensitivity_path = (

    SCENARIO_DIR /
    "11_Sensitivity_Analysis.xlsx"
)

sensitivity = read_sheet(
    sensitivity_path,
    "One_Way_Sensitivity"
)

price_volume = read_sheet(
    sensitivity_path,
    "Price_Volume"
)

working_capital_sensitivity = read_sheet(
    sensitivity_path,
    "Working_Capital"
)

tornado = read_sheet(
    sensitivity_path,
    "Tornado_Analysis"
)

# ------------------------------------------------------------
# Liquidity Stress Tests
# ------------------------------------------------------------

stress_monthly = read_sheet(

    SCENARIO_DIR /
    "11_Stress_Test.xlsx",

    "Monthly_Stress_Test"
)

stress_annual = read_sheet(

    SCENARIO_DIR /
    "11_Stress_Test.xlsx",

    "Annual_Stress_Test"
)

# ------------------------------------------------------------
# Break-Even Analysis
# ------------------------------------------------------------

break_even_path = (

    SCENARIO_DIR /
    "11_Break_Even_Analysis.xlsx"
)

break_even_monthly = read_sheet(
    break_even_path,
    "Monthly_Break_Even"
)

break_even_quarterly = read_sheet(
    break_even_path,
    "Quarterly_Break_Even"
)

break_even_annual = read_sheet(
    break_even_path,
    "Annual_Break_Even"
)

print("[OK] Financial datasets imported.")

# ============================================================
# 05. BUILD INTEGRATED 51-MONTH MASTER DATASET
# ============================================================

actual = actual.assign(cenario="ACT")
forecast = forecast.assign(cenario="FCST")
budget = budget.assign(cenario="BUD")

master = pd.concat(

    [actual, forecast, budget],

    ignore_index=True,

    sort=False

).sort_values("mes").reset_index(drop=True)

expected_dates = pd.date_range(

    "2023-10-31",

    periods=51,

    freq="ME"
)

if not pd.DatetimeIndex(
    master["mes"]
).equals(expected_dates):

    raise ValueError(
        "Integrated financial calendar must contain "
        "51 consecutive months."
    )

if master["mes"].duplicated().any():

    raise ValueError(
        "Duplicated months detected."
    )

master["ano"] = master["mes"].dt.year

master["quarter"] = (

    master["mes"]
    .dt.to_period("Q")
    .astype(str)
)

master["month_number"] = master["mes"].dt.month

master["month_label"] = (

    master["mes"]
    .dt.strftime("%b %Y")
)

master["ltm_revenue_brl"] = (

    master["receita_liquida_brl"]
    .rolling(12, min_periods=12)
    .sum()
)

master["ltm_ebitda_brl"] = (

    master["ebitda_brl"]
    .rolling(12, min_periods=12)
    .sum()
)

master["ltm_net_income_brl"] = (

    master["lucro_liquido_brl"]
    .rolling(12, min_periods=12)
    .sum()
)

master["revenue_yoy"] = (

    master["receita_liquida_brl"]
    .pct_change(12, fill_method=None)
)

master["revenue_mom"] = (

    master["receita_liquida_brl"]
    .pct_change(fill_method=None)
)

master["total_liabilities_brl"] = (

    master["fornecedores_brl"]
    + master["divida_brl"]
)

master["net_debt_brl"] = (

    master["divida_brl"]
    - master["caixa_brl"]
)

master["free_cash_flow_brl"] = (

    master["fco_brl"]
    - master["capex_brl"].abs()
)

master["working_capital_brl"] = (

    master["recebiveis_brl"]
    + master["estoque_brl"]
    - master["fornecedores_brl"]
)

master["current_ratio"] = (

    master["caixa_brl"]
    + master["recebiveis_brl"]
    + master["estoque_brl"]

).div(

    master["fornecedores_brl"]
    .replace(0, np.nan)
)

# This liquidity proxy excludes financial debt because
# the model does not provide debt maturity classification.

master.rename(

    columns={
        "current_ratio": "operating_liquidity_proxy"
    },

    inplace=True
)

master.replace(
    [np.inf, -np.inf],
    np.nan,
    inplace=True
)

print(
    f"[OK] Integrated master dataset: "
    f"{len(master)} months."
)

# ============================================================
# 06. DATA VALIDATION
# ============================================================

validation_records = []


def validate(name, condition, detail=""):

    validation_records.append({

        "Control": name,

        "Status": (
            "PASS" if bool(condition) else "FAIL"
        ),

        "Detail": str(detail)
    })


validate(
    "Integrated Calendar",
    len(master) == 51,
    len(master)
)

validate(
    "Actual Months",
    master["cenario"].eq("ACT").sum() == 36
)

validate(
    "Forecast Months",
    master["cenario"].eq("FCST").sum() == 3
)

validate(
    "Budget Months",
    master["cenario"].eq("BUD").sum() == 12
)

validate(
    "Unique Months",
    not master["mes"].duplicated().any()
)

validate(
    "Latest Estimate Months",
    len(latest_estimate) == 12
)

validate(
    "Scenario Months",
    len(scenarios) == 36
)

validate(
    "Annual Scenarios",
    len(annual_scenarios) == 3
)

validate(
    "Monthly Break-Even Records",
    len(break_even_monthly) == 108
)

validate(
    "Quarterly Break-Even Records",
    len(break_even_quarterly) == 36
)

validate(
    "Annual Break-Even Records",
    len(break_even_annual) == 9
)

validate(
    "One-Way Sensitivity",
    len(sensitivity) == 55
)

validate(
    "Price Volume Sensitivity",
    len(price_volume) == 81
)

validate(
    "Working Capital Sensitivity",
    len(working_capital_sensitivity) == 25
)

validate(
    "Balance Sheet Reconciliation",

    np.allclose(
        master["ativo_brl"],
        master["passivo_pl_brl"],
        atol=0.05,
        rtol=0
    )
)

validate(
    "Cash Flow Reconciliation",

    np.allclose(

        master["caixa_final_brl"],

        master["caixa_inicial_brl"]
        + master["fco_brl"]
        + master["fci_brl"]
        + master["financing_cash_flow_brl"],

        atol=0.05,
        rtol=0
    )
)

validate(
    "EBITDA Reconciliation",

    np.allclose(

        master["ebitda_brl"],

        master["receita_liquida_brl"]
        - master["cmv_brl"].abs()
        - master["opex_brl"].abs(),

        atol=0.05,
        rtol=0
    )
)

validation = pd.DataFrame(validation_records)

if validation["Status"].eq("FAIL").any():

    print(
        validation.loc[
            validation["Status"].eq("FAIL")
        ].to_string(index=False)
    )

    raise RuntimeError(
        "Financial visualization validation failed."
    )

print("[OK] Financial visualization controls passed.")

# ============================================================
# 07. ANNUAL FINANCIAL SUMMARY
# ============================================================

FLOW_METRICS = [

    "receita_liquida_brl",
    "receita_bruta_brl",
    "deducoes_brl",
    "cmv_brl",
    "lucro_bruto_brl",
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
    "capex_brl",
    "vendas",
    "novos",
    "perdidos",
    "midia_brl",
    "receita_atribuida_brl",
    "custo_aquisicao_brl"
]

STOCK_METRICS = [

    "caixa_brl",
    "recebiveis_brl",
    "estoque_brl",
    "imobilizado_liquido_brl",
    "ativo_brl",
    "fornecedores_brl",
    "divida_brl",
    "patrimonio_liquido_brl",
    "net_debt_brl",
    "working_capital_brl",
    "clientes_finais"
]


def safe_divide(a, b):

    if pd.isna(a) or pd.isna(b):
        return np.nan

    if abs(b) < 1e-12:
        return np.nan

    return a / b


def aggregate_period(frame, label):

    frame = frame.sort_values("mes")

    result = {

        "Period": label,
        "Months": len(frame)
    }

    for metric in FLOW_METRICS:

        if metric in frame.columns:

            result[metric] = frame[metric].sum(
                min_count=len(frame)
            )

    for metric in STOCK_METRICS:

        if metric in frame.columns:

            result[metric] = frame[metric].iloc[-1]

    revenue = result["receita_liquida_brl"]

    result["gross_margin"] = safe_divide(
        result["lucro_bruto_brl"],
        revenue
    )

    result["ebitda_margin"] = safe_divide(
        result["ebitda_brl"],
        revenue
    )

    result["margem_liquida"] = safe_divide(
        result["lucro_liquido_brl"],
        revenue
    )

    result["ticket_medio_brl"] = safe_divide(
        revenue,
        result["vendas"]
    )

    result["roas"] = safe_divide(
        result["receita_atribuida_brl"],
        result["midia_brl"]
    )

    result["cac_brl"] = safe_divide(
        result["custo_aquisicao_brl"],
        result["novos"]
    )

    result["minimum_cash_brl"] = min(

        frame["caixa_inicial_brl"].iloc[0],

        frame["caixa_brl"].min()
    )

    return result


annual_summary = pd.DataFrame([

    aggregate_period(

        master.loc[master["ano"].eq(year)],

        {
            2023: "2023 ACT - Q4",
            2024: "2024 ACT",
            2025: "2025 ACT",
            2026: "2026 LE",
            2027: "2027 BUD"

        }[year]
    )

    for year in range(2023, 2028)
])

le_annual = aggregate_period(
    latest_estimate,
    "2026 LE"
)

budget_annual = aggregate_period(
    budget,
    "2027 BUD"
)

# ============================================================
# 08. CHART REGISTRY AND EXPORT ENGINE
# ============================================================

chart_registry = []

figures = {}

chart_errors = []

chart_counter = 0


def style_figure(fig, title, height=620):

    fig.update_layout(

        template="fia_dark",

        title=title,

        height=height,

        autosize=True,

        margin=dict(
            l=75,
            r=55,
            t=100,
            b=85
        ),

        hovermode="closest",

        legend=dict(

            orientation="h",

            yanchor="bottom",

            y=-0.25,

            xanchor="left",

            x=0
        )
    )

    fig.add_annotation(

        text="FIA CONSULTING TECH | FP&A ANALYTICS",

        xref="paper",
        yref="paper",

        x=1,
        y=1.13,

        showarrow=False,

        font=dict(
            size=10,
            color=THEME["muted_text"]
        ),

        xanchor="right"
    )

    return fig


def register_chart(
    fig,
    category,
    name,
    title,
    height=620
):

    global chart_counter

    chart_counter += 1

    chart_id = f"12_{chart_counter:02d}"

    filename = f"{chart_id}_{name}.html"

    json_filename = f"{chart_id}_{name}.json"

    path = INTERACTIVE_DIR / category / filename

    json_path = (

        INTERACTIVE_DIR
        / category
        / json_filename
    )

    fig = style_figure(
        fig,
        title,
        height
    )

    # Standalone HTML, sharing one local Plotly JS file
    # per category directory.

    fig.write_html(

        str(path),

        include_plotlyjs="directory",

        full_html=True,

        config=PLOT_CONFIG,

        auto_open=False
    )

    # Serialized figure for reuse by Dash.

    fig.write_json(str(json_path))

    chart_registry.append({

        "Chart_ID": chart_id,
        "Category": category,
        "Title": title,
        "HTML_File": str(
            path.relative_to(OUTPUT_DIR)
        ),
        "JSON_File": str(
            json_path.relative_to(OUTPUT_DIR)
        ),
        "Status": "PASS"
    })

    figures[chart_id] = fig

    print(
        f"[CHART {chart_counter:02d}] "
        f"{title}"
    )

    if SHOW_EACH_CHART:

        fig.show(config=PLOT_CONFIG)

    return fig


def build_chart(
    builder,
    category,
    name,
    title,
    height=620
):

    try:

        fig = builder()

        return register_chart(
            fig,
            category,
            name,
            title,
            height
        )

    except Exception as error:

        chart_errors.append({

            "Category": category,
            "Chart": name,
            "Error": str(error)
        })

        print(
            f"[CHART ERROR] {name}: {error}"
        )

        return None

# ============================================================
# 09. REUSABLE CHART FUNCTIONS
# ============================================================

def line_chart(
    frame,
    metrics,
    labels=None,
    percent=False,
    currency=True
):

    fig = go.Figure()

    labels = labels or metrics

    for index, metric in enumerate(metrics):

        fig.add_trace(

            go.Scatter(

                x=frame["mes"],

                y=frame[metric],

                name=labels[index],

                mode="lines+markers",

                line=dict(

                    color=PALETTE[
                        index % len(PALETTE)
                    ],

                    width=2.8
                ),

                marker=dict(size=5),

                connectgaps=False
            )
        )

    if percent:

        fig.update_yaxes(tickformat=".1%")

    elif currency:

        fig.update_yaxes(
            tickprefix="R$ ",
            tickformat="~s"
        )

    fig.update_xaxes(
        tickformat="%b %Y",
        rangeslider_visible=False
    )

    return fig


def integrated_line(metric, label):

    fig = go.Figure()

    previous = None

    for scenario in ["ACT", "FCST", "BUD"]:

        subset = master.loc[

            master["cenario"].eq(scenario)

        ].copy()

        if previous is not None:

            subset = pd.concat(

                [previous.tail(1), subset],

                ignore_index=True
            )

        fig.add_trace(

            go.Scatter(

                x=subset["mes"],

                y=subset[metric],

                mode="lines+markers",

                name=scenario,

                line=dict(

                    color=THEME[scenario],

                    width=3,

                    dash=(
                        "solid"
                        if scenario == "ACT"
                        else "dash"
                    )
                ),

                marker=dict(size=5),

                hovertemplate=(

                    "%{x|%b %Y}<br>"

                    + label

                    + ": R$ %{y:,.2f}"

                    + "<extra></extra>"
                )
            )
        )

        previous = subset

    fig.update_yaxes(

        tickprefix="R$ ",

        tickformat="~s"
    )

    fig.update_xaxes(

        rangeslider_visible=True,

        tickformat="%b %Y"
    )

    return fig


def bar_chart(
    frame,
    x,
    metrics,
    labels=None,
    currency=True,
    percent=False,
    stacked=False
):

    fig = go.Figure()

    labels = labels or metrics

    for index, metric in enumerate(metrics):

        fig.add_trace(

            go.Bar(

                x=frame[x],

                y=frame[metric],

                name=labels[index],

                marker_color=PALETTE[
                    index % len(PALETTE)
                ]
            )
        )

    fig.update_layout(

        barmode=(
            "stack" if stacked else "group"
        )
    )

    if percent:

        fig.update_yaxes(tickformat=".1%")

    elif currency:

        fig.update_yaxes(

            tickprefix="R$ ",

            tickformat="~s"
        )

    return fig


def scenario_line(metric, percent=False, currency=True):

    fig = go.Figure()

    for name in [

        "Worst Case",
        "Base Case",
        "Best Case"

    ]:

        frame = scenarios.loc[

            scenarios["Scenario"].eq(name)

        ].sort_values("mes")

        fig.add_trace(

            go.Scatter(

                x=frame["mes"],

                y=frame[metric],

                name=name,

                mode="lines+markers",

                line=dict(

                    color=THEME[name],

                    width=3
                )
            )
        )

    if percent:

        fig.update_yaxes(tickformat=".1%")

    elif currency:

        fig.update_yaxes(
            tickprefix="R$ ",
            tickformat="~s"
        )

    return fig


def donut_chart(labels, values):

    values = np.asarray(
        values,
        dtype=float
    )

    if np.any(values < 0):

        raise ValueError(
            "Donut charts require nonnegative values."
        )

    fig = go.Figure(

        go.Pie(

            labels=labels,

            values=values,

            hole=0.65,

            marker=dict(colors=PALETTE),

            textinfo="label+percent",

            hovertemplate=(

                "%{label}<br>"

                "R$ %{value:,.2f}<br>"

                "%{percent}"

                "<extra></extra>"
            )
        )
    )

    return fig


def heatmap_chart(
    frame,
    index,
    columns,
    values,
    percentage_axes=False
):

    matrix = frame.pivot(

        index=index,

        columns=columns,

        values=values

    ).sort_index().sort_index(axis=1)

    x_labels = [

        f"{value:+.0%}"

        if percentage_axes

        else f"{value:+g}d"

        for value in matrix.columns
    ]

    y_labels = [

        f"{value:+.0%}"

        if percentage_axes

        else f"{value:+g}d"

        for value in matrix.index
    ]

    fig = go.Figure(

        go.Heatmap(

            x=x_labels,

            y=y_labels,

            z=matrix.values / 1000000,

            colorscale=[

                [0, "#8B1538"],
                [0.5, "#172554"],
                [1, "#00D68F"]
            ],

            texttemplate="%{z:.2f}M",

            colorbar=dict(
                title="BRL M"
            ),

            hovertemplate=(

                "X: %{x}<br>"

                "Y: %{y}<br>"

                "R$ %{z:.3f}M"

                "<extra></extra>"
            )
        )
    )

    fig.update_xaxes(
        title=columns.replace("_", " ")
    )

    fig.update_yaxes(
        title=index.replace("_", " ")
    )

    return fig

# ============================================================
# 10. EXECUTIVE FINANCIAL OVERVIEW
# 8 CHARTS
# ============================================================

CATEGORY = "EXECUTIVE"


def executive_kpis():

    metrics = [

        (
            "Net Revenue",
            "receita_liquida_brl"
        ),

        (
            "EBITDA",
            "ebitda_brl"
        ),

        (
            "Net Income",
            "lucro_liquido_brl"
        ),

        (
            "Closing Cash",
            "caixa_brl"
        ),

        (
            "Free Cash Flow",
            "free_cash_flow_brl"
        ),

        (
            "EBITDA Margin",
            "ebitda_margin"
        )
    ]

    fig = make_subplots(

        rows=2,

        cols=3,

        specs=[

            [
                {"type": "indicator"},
                {"type": "indicator"},
                {"type": "indicator"}
            ],

            [
                {"type": "indicator"},
                {"type": "indicator"},
                {"type": "indicator"}
            ]
        ]
    )

    for index, (label, metric) in enumerate(metrics):

        is_percent = metric == "ebitda_margin"

        value = budget_annual[metric]

        reference = le_annual[metric]

        fig.add_trace(

            go.Indicator(

                mode="number+delta",

                value=value,

                title=dict(
                    text=label
                ),

                number=dict(

                    prefix=(
                        "" if is_percent else "R$ "
                    ),

                    valueformat=(
                        ".1%" if is_percent else ".3s"
                    ),

                    font=dict(
                        color=THEME["cyan"],
                        size=36
                    )
                ),

                delta=dict(

                    reference=reference,

                    relative=not is_percent,

                    valueformat=".1%",

                    increasing=dict(
                        color=THEME["green"]
                    ),

                    decreasing=dict(
                        color=THEME["red"]
                    )
                )
            ),

            row=index // 3 + 1,

            col=index % 3 + 1
        )

    return fig


build_chart(
    executive_kpis,
    CATEGORY,
    "Executive_KPI_Cards",
    "Executive Financial Overview | Budget 2027",
    650
)

for metric, name, title in [

    (
        "receita_liquida_brl",
        "Integrated_Revenue",
        "Integrated Net Revenue | 51 Months"
    ),

    (
        "ebitda_brl",
        "Integrated_EBITDA",
        "Integrated EBITDA | 51 Months"
    ),

    (
        "lucro_liquido_brl",
        "Integrated_Net_Income",
        "Integrated Net Income | 51 Months"
    ),

    (
        "caixa_brl",
        "Integrated_Cash",
        "Integrated Cash Position | 51 Months"
    ),

    (
        "free_cash_flow_brl",
        "Integrated_FCF",
        "Integrated Free Cash Flow | 51 Months"
    )
]:

    build_chart(

        lambda m=metric, t=title:
            integrated_line(m, t),

        CATEGORY,

        name,

        title
    )

build_chart(

    lambda: bar_chart(

        annual_summary,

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

    CATEGORY,

    "Annual_Financial_Performance",

    "Annual Financial Performance"
)

build_chart(

    lambda: line_chart(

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

    CATEGORY,

    "LTM_Financial_Performance",

    "Last Twelve Months | Financial Performance"
)

# ============================================================
# 11. REVENUE AND PROFITABILITY
# 8 CHARTS
# ============================================================

CATEGORY = "PROFITABILITY"

build_chart(

    lambda: line_chart(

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

        percent=True
    ),

    CATEGORY,

    "Profitability_Margins",

    "Profitability Margin Evolution"
)

build_chart(

    lambda: line_chart(

        master,

        [
            "revenue_mom",
            "revenue_yoy"
        ],

        [
            "Month over Month",
            "Year over Year"
        ],

        percent=True
    ),

    CATEGORY,

    "Revenue_Growth",

    "Revenue Growth | MoM and YoY"
)

build_chart(

    lambda: bar_chart(

        master,

        "mes",

        [
            "cmv_brl",
            "opex_brl",
            "depreciacao_brl"
        ],

        [
            "COGS",
            "OPEX",
            "Depreciation"
        ],

        stacked=True
    ),

    CATEGORY,

    "Cost_Structure",

    "Monthly Cost Structure"
)


def income_waterfall():

    r = budget_annual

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
        0,
        -abs(r["cmv_brl"]),
        0,
        -abs(r["opex_brl"]),
        0,
        -abs(r["depreciacao_brl"]),
        0,
        -abs(r["juros_brl"]),
        -abs(r["ir_cs_brl"]),
        0
    ]

    measures = [

        "absolute",
        "relative",
        "total",
        "relative",
        "total",
        "relative",
        "total",
        "relative",
        "total",
        "relative",
        "relative",
        "total"
    ]

    fig = go.Figure(

        go.Waterfall(

            x=labels,

            y=values,

            measure=measures,

            increasing=dict(
                marker=dict(color=THEME["green"])
            ),

            decreasing=dict(
                marker=dict(color=THEME["red"])
            ),

            totals=dict(
                marker=dict(color=THEME["blue"])
            ),

            connector=dict(
                line=dict(color=THEME["muted_text"])
            )
        )
    )

    fig.update_yaxes(

        tickprefix="R$ ",

        tickformat="~s"
    )

    return fig


build_chart(

    income_waterfall,

    CATEGORY,

    "Income_Statement_Waterfall",

    "Income Statement Waterfall | Budget 2027"
)


def revenue_sankey():

    r = budget_annual

    labels = [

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

        abs(r["cmv_brl"]),
        r["lucro_bruto_brl"],
        abs(r["opex_brl"]),
        r["ebitda_brl"],
        abs(r["depreciacao_brl"]),
        r["ebit_brl"],
        abs(r["juros_brl"]),
        abs(r["ir_cs_brl"]),
        r["lucro_liquido_brl"]
    ]

    if min(values) < 0:

        raise ValueError(
            "Sankey requires positive financial flows."
        )

    fig = go.Figure(

        go.Sankey(

            node=dict(

                pad=25,

                thickness=22,

                label=labels,

                color=[

                    THEME["blue"],
                    THEME["red"],
                    THEME["cyan"],
                    THEME["orange"],
                    THEME["green"],
                    THEME["purple"],
                    THEME["blue"],
                    THEME["red"],
                    THEME["orange"],
                    THEME["green"]
                ]
            ),

            link=dict(

                source=[
                    0, 0, 2, 2, 4, 4, 6, 6, 6
                ],

                target=[
                    1, 2, 3, 4, 5, 6, 7, 8, 9
                ],

                value=values,

                color="rgba(0,140,255,0.25)"
            ),

            valueformat=",.2f",

            valuesuffix=" BRL"
        )
    )

    return fig


build_chart(

    revenue_sankey,

    CATEGORY,

    "Revenue_Sankey",

    "Revenue Allocation | From Revenue to Net Income",

    720
)

build_chart(

    lambda: donut_chart(

        [
            "COGS",
            "OPEX",
            "Depreciation",
            "Interest",
            "Taxes",
            "Net Income"
        ],

        [

            abs(budget_annual["cmv_brl"]),

            abs(budget_annual["opex_brl"]),

            abs(budget_annual["depreciacao_brl"]),

            abs(budget_annual["juros_brl"]),

            abs(budget_annual["ir_cs_brl"]),

            budget_annual["lucro_liquido_brl"]
        ]
    ),

    CATEGORY,

    "Revenue_Allocation_Donut",

    "Net Revenue Allocation | Budget 2027"
)


def revenue_seasonality():

    matrix = master.pivot(

        index="ano",

        columns="month_number",

        values="receita_liquida_brl"
    ).reindex(columns=range(1, 13))

    fig = go.Figure(

        go.Heatmap(

            x=[

                "Jan", "Feb", "Mar", "Apr",
                "May", "Jun", "Jul", "Aug",
                "Sep", "Oct", "Nov", "Dec"
            ],

            y=matrix.index.astype(str),

            z=matrix.values / 1000,

            colorscale="Viridis",

            texttemplate="%{z:.0f}K",

            colorbar=dict(title="BRL K"),

            hoverongaps=False
        )
    )

    return fig


build_chart(

    revenue_seasonality,

    CATEGORY,

    "Revenue_Seasonality",

    "Revenue Seasonality | Monthly Heatmap"
)

build_chart(

    lambda: px.scatter(

        master,

        x="receita_liquida_brl",

        y="ebitda_brl",

        color="cenario",

        color_discrete_map=THEME,

        hover_data=["mes"],

        labels={

            "receita_liquida_brl": "Net Revenue",

            "ebitda_brl": "EBITDA"
        }
    ),

    CATEGORY,

    "Revenue_EBITDA_Scatter",

    "Revenue versus EBITDA | Operating Scale"
)

# ============================================================
# 12. BALANCE SHEET AND FINANCIAL STRUCTURE
# 7 CHARTS
# ============================================================

CATEGORY = "BALANCE_SHEET"

build_chart(

    lambda: line_chart(

        master,

        [
            "ativo_brl",
            "patrimonio_liquido_brl",
            "total_liabilities_brl"
        ],

        [
            "Total Assets",
            "Equity",
            "Total Liabilities"
        ]
    ),

    CATEGORY,

    "Balance_Sheet_Evolution",

    "Balance Sheet Evolution"
)


def assets_area():

    fig = go.Figure()

    for index, (metric, label) in enumerate([

        ("caixa_brl", "Cash"),

        ("recebiveis_brl", "Receivables"),

        ("estoque_brl", "Inventory"),

        ("imobilizado_liquido_brl", "Fixed Assets")

    ]):

        fig.add_trace(

            go.Scatter(

                x=master["mes"],

                y=master[metric],

                name=label,

                stackgroup="assets",

                mode="lines",

                line=dict(
                    color=PALETTE[index]
                )
            )
        )

    fig.update_yaxes(

        tickprefix="R$ ",

        tickformat="~s"
    )

    return fig


build_chart(

    assets_area,

    CATEGORY,

    "Assets_Stacked_Area",

    "Asset Composition | Stacked Area"
)

build_chart(

    lambda: donut_chart(

        [
            "Cash",
            "Receivables",
            "Inventory",
            "Fixed Assets"
        ],

        [
            budget_annual["caixa_brl"],
            budget_annual["recebiveis_brl"],
            budget_annual["estoque_brl"],
            budget_annual["imobilizado_liquido_brl"]
        ]
    ),

    CATEGORY,

    "Asset_Composition_Donut",

    "Asset Composition | December 2027"
)


def balance_sheet_treemap():

    return go.Figure(

        go.Treemap(

            labels=[

                "Assets",
                "Cash",
                "Receivables",
                "Inventory",
                "Fixed Assets"
            ],

            parents=[

                "",
                "Assets",
                "Assets",
                "Assets",
                "Assets"
            ],

            values=[

                budget_annual["ativo_brl"],

                budget_annual["caixa_brl"],

                budget_annual["recebiveis_brl"],

                budget_annual["estoque_brl"],

                budget_annual["imobilizado_liquido_brl"]
            ],

            branchvalues="total",

            marker=dict(colors=PALETTE[:5]),

            textinfo="label+value+percent parent"
        )
    )


build_chart(

    balance_sheet_treemap,

    CATEGORY,

    "Asset_Treemap",

    "Balance Sheet | Asset Treemap"
)

build_chart(

    lambda: line_chart(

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

    CATEGORY,

    "Debt_and_Net_Debt",

    "Financial Debt and Net Debt"
)

build_chart(

    lambda: line_chart(

        master,

        [
            "equity_ratio",
            "debt_to_equity"
        ],

        [
            "Equity Ratio",
            "Debt to Equity"
        ],

        percent=True
    ),

    CATEGORY,

    "Capital_Structure_Ratios",

    "Capital Structure Ratios"
)

build_chart(

    lambda: donut_chart(

        [
            "Suppliers",
            "Financial Debt",
            "Equity"
        ],

        [
            budget_annual["fornecedores_brl"],
            budget_annual["divida_brl"],
            budget_annual["patrimonio_liquido_brl"]
        ]
    ),

    CATEGORY,

    "Capital_Structure_Donut",

    "Funding Structure | December 2027"
)

# ============================================================
# 13. CASH FLOW AND TREASURY
# 8 CHARTS
# ============================================================

CATEGORY = "CASH_FLOW"

build_chart(

    lambda: bar_chart(

        master,

        "mes",

        [
            "fco_brl",
            "fci_brl",
            "financing_cash_flow_brl"
        ],

        [
            "Operating",
            "Investing",
            "Financing"
        ]
    ),

    CATEGORY,

    "Cash_Flow_Components",

    "Cash Flow Statement | Three Activities"
)

build_chart(

    lambda: line_chart(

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

    CATEGORY,

    "Operating_and_Free_Cash_Flow",

    "Operating Cash Flow versus Free Cash Flow"
)


def cash_waterfall():

    values = [

        budget["caixa_inicial_brl"].iloc[0],

        budget["fco_brl"].sum(),

        budget["fci_brl"].sum(),

        budget["financing_cash_flow_brl"].sum(),

        0
    ]

    fig = go.Figure(

        go.Waterfall(

            x=[

                "Opening Cash",
                "Operating Cash Flow",
                "Investing Cash Flow",
                "Financing Cash Flow",
                "Closing Cash"
            ],

            y=values,

            measure=[

                "absolute",
                "relative",
                "relative",
                "relative",
                "total"
            ],

            increasing=dict(
                marker=dict(color=THEME["green"])
            ),

            decreasing=dict(
                marker=dict(color=THEME["red"])
            ),

            totals=dict(
                marker=dict(color=THEME["blue"])
            )
        )
    )

    fig.update_yaxes(
        tickprefix="R$ ",
        tickformat="~s"
    )

    return fig


build_chart(

    cash_waterfall,

    CATEGORY,

    "Cash_Flow_Waterfall",

    "Cash Flow Bridge | Budget 2027"
)

build_chart(

    lambda: line_chart(

        master,

        [
            "cash_conversion_ratio",
            "free_cash_flow_margin"
        ],

        [
            "CFO / EBITDA",
            "FCF Margin"
        ],

        percent=True
    ),

    CATEGORY,

    "Cash_Conversion_Ratios",

    "Cash Conversion Efficiency"
)


def cash_candlestick():

    records = []

    for quarter, frame in master.groupby("quarter"):

        frame = frame.sort_values("mes")

        opening_cash = frame[
            "caixa_inicial_brl"
        ].iloc[0]

        observed = np.r_[

            opening_cash,

            frame["caixa_brl"].to_numpy()
        ]

        records.append({

            "quarter": quarter,

            "date": frame["mes"].iloc[-1],

            "open": opening_cash,

            "high": observed.max(),

            "low": observed.min(),

            "close": frame["caixa_brl"].iloc[-1]
        })

    data = pd.DataFrame(records)

    fig = go.Figure(

        go.Candlestick(

            x=data["date"],

            open=data["open"],

            high=data["high"],

            low=data["low"],

            close=data["close"],

            increasing_line_color=THEME["green"],

            decreasing_line_color=THEME["red"]
        )
    )

    fig.update_yaxes(
        tickprefix="R$ ",
        tickformat="~s"
    )

    fig.update_xaxes(
        rangeslider_visible=True
    )

    return fig


build_chart(

    cash_candlestick,

    CATEGORY,

    "Quarterly_Cash_Candlestick",

    "Quarterly Cash Range | Observed Monthly Balances"
)


def liquidity_stress_chart():

    fig = go.Figure()

    for name, frame in stress_monthly.groupby(
        "Stress_Test"
    ):

        frame = frame.sort_values("mes")

        fig.add_trace(

            go.Scatter(

                x=frame["mes"],

                y=frame["caixa_brl"],

                mode="lines+markers",

                name=name
            )
        )

    reserve = stress_monthly[
        "Minimum_Cash_Reserve_BRL"
    ].iloc[0]

    fig.add_hline(

        y=reserve,

        line_color=THEME["orange"],

        line_dash="dash",

        annotation_text="Minimum Cash Reserve"
    )

    fig.add_hline(

        y=0,

        line_color=THEME["red"]
    )

    fig.update_yaxes(
        tickprefix="R$ ",
        tickformat="~s"
    )

    return fig


build_chart(

    liquidity_stress_chart,

    CATEGORY,

    "Liquidity_Stress_Test",

    "Liquidity Stress Test | Monthly Cash"
)

build_chart(

    lambda: bar_chart(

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

    CATEGORY,

    "Stress_Minimum_Cash",

    "Minimum and Closing Cash | Stress Tests"
)

build_chart(

    lambda: bar_chart(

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

    CATEGORY,

    "Funding_Requirements",

    "Potential Funding Requirements"
)

# ============================================================
# 14. WORKING CAPITAL MANAGEMENT
# 7 CHARTS
# ============================================================

CATEGORY = "WORKING_CAPITAL"

build_chart(

    lambda: line_chart(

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

    CATEGORY,

    "Working_Capital_Components",

    "Working Capital Components"
)

build_chart(

    lambda: integrated_line(

        "working_capital_brl",

        "Working Capital"
    ),

    CATEGORY,

    "Net_Working_Capital",

    "Net Operating Working Capital"
)

build_chart(

    lambda: line_chart(

        master,

        ["dso", "dio", "dpo"],

        ["DSO", "DIO", "DPO"],

        currency=False
    ),

    CATEGORY,

    "DSO_DIO_DPO",

    "Working Capital Days | DSO, DIO and DPO"
)

build_chart(

    lambda: line_chart(

        master,

        ["cash_conversion_cycle"],

        ["Cash Conversion Cycle"],

        currency=False
    ),

    CATEGORY,

    "Cash_Conversion_Cycle",

    "Cash Conversion Cycle | Days"
)

build_chart(

    lambda: heatmap_chart(

        working_capital_sensitivity,

        "DSO_Shock",

        "DPO_Shock",

        "Closing_Cash_BRL"
    ),

    CATEGORY,

    "DSO_DPO_Cash_Heatmap",

    "Working Capital Sensitivity | Closing Cash"
)

build_chart(

    lambda: heatmap_chart(

        working_capital_sensitivity,

        "DSO_Shock",

        "DPO_Shock",

        "Free_Cash_Flow_BRL"
    ),

    CATEGORY,

    "DSO_DPO_FCF_Heatmap",

    "Working Capital Sensitivity | Free Cash Flow"
)

build_chart(

    lambda: line_chart(

        master,

        ["operating_liquidity_proxy"],

        ["Operating Liquidity Proxy"],

        currency=False
    ),

    CATEGORY,

    "Operating_Liquidity_Proxy",

    "Operating Liquidity Proxy | Excludes Debt Maturities"
)

# ============================================================
# 15. CUSTOMER AND MARKETING ANALYTICS
# 8 CHARTS
# ============================================================

CATEGORY = "CUSTOMER_MARKETING"

build_chart(

    lambda: line_chart(

        master,

        ["clientes_finais"],

        ["Active Customers"],

        currency=False
    ),

    CATEGORY,

    "Customer_Base",

    "Customer Base Evolution"
)

build_chart(

    lambda: bar_chart(

        master,

        "mes",

        ["novos", "perdidos"],

        ["New Customers", "Lost Customers"],

        currency=False
    ),

    CATEGORY,

    "Customer_Acquisition_and_Loss",

    "Customer Acquisition versus Customer Loss"
)

build_chart(

    lambda: line_chart(

        master,

        [
            "churn",
            "customer_retention_rate"
        ],

        [
            "Churn Rate",
            "Retention Rate"
        ],

        percent=True
    ),

    CATEGORY,

    "Churn_and_Retention",

    "Customer Churn and Retention"
)

build_chart(

    lambda: line_chart(

        master,

        ["cac_brl"],

        ["Customer Acquisition Cost"]
    ),

    CATEGORY,

    "CAC_Evolution",

    "Customer Acquisition Cost | CAC"
)

build_chart(

    lambda: line_chart(

        master,

        ["ltv_receita_brl"],

        ["Revenue-Based LTV"]
    ),

    CATEGORY,

    "LTV_Evolution",

    "Customer Lifetime Value | Revenue-Based"
)

build_chart(

    lambda: line_chart(

        master,

        ["ltv_to_cac"],

        ["LTV / CAC"],

        currency=False
    ),

    CATEGORY,

    "LTV_to_CAC",

    "Customer Unit Economics | LTV / CAC"
)

build_chart(

    lambda: line_chart(

        master,

        ["roas", "roi"],

        ["ROAS", "Campaign ROI"],

        currency=False
    ),

    CATEGORY,

    "ROAS_and_ROI",

    "Marketing Return | ROAS and ROI"
)


def customer_bubble():

    frame = master[[

        "mes",
        "cenario",
        "cac_brl",
        "ltv_receita_brl",
        "receita_liquida_brl",
        "clientes_finais"

    ]].dropna()

    frame = frame.loc[

        frame["clientes_finais"].gt(0)
    ]

    return px.scatter(

        frame,

        x="cac_brl",

        y="ltv_receita_brl",

        size="clientes_finais",

        color="cenario",

        color_discrete_map=THEME,

        hover_data=[

            "mes",
            "receita_liquida_brl"
        ],

        size_max=45,

        labels={

            "cac_brl": "CAC (BRL)",

            "ltv_receita_brl": "Revenue LTV (BRL)",

            "clientes_finais": "Customers"
        }
    )


build_chart(

    customer_bubble,

    CATEGORY,

    "Customer_Unit_Economics_Bubble",

    "Customer Unit Economics | CAC, LTV and Scale"
)

# ============================================================
# 16. BUDGET, FORECAST AND LATEST ESTIMATE
# 8 CHARTS
# ============================================================

CATEGORY = "PLANNING"


def planning_comparison(metric, currency=True):

    fig = go.Figure()

    for frame, name, color in [

        (
            latest_estimate,
            "2026 LE",
            THEME["cyan"]
        ),

        (
            budget,
            "2027 BUD",
            THEME["blue"]
        )
    ]:

        frame = frame.sort_values("mes")

        fig.add_trace(

            go.Bar(

                x=frame["mes"].dt.strftime("%b"),

                y=frame[metric],

                name=name,

                marker_color=color
            )
        )

    fig.update_layout(barmode="group")

    if currency:

        fig.update_yaxes(
            tickprefix="R$ ",
            tickformat="~s"
        )

    return fig


for metric, name, title in [

    (
        "receita_liquida_brl",
        "Budget_LE_Revenue",
        "Budget versus Latest Estimate | Revenue"
    ),

    (
        "ebitda_brl",
        "Budget_LE_EBITDA",
        "Budget versus Latest Estimate | EBITDA"
    ),

    (
        "lucro_liquido_brl",
        "Budget_LE_Net_Income",
        "Budget versus Latest Estimate | Net Income"
    ),

    (
        "opex_brl",
        "Budget_LE_OPEX",
        "Budget versus Latest Estimate | OPEX"
    ),

    (
        "capex_brl",
        "Budget_LE_CAPEX",
        "Budget versus Latest Estimate | CAPEX"
    ),

    (
        "caixa_brl",
        "Budget_LE_Cash",
        "Budget versus Latest Estimate | Closing Cash"
    )
]:

    build_chart(

        lambda m=metric:
            planning_comparison(m),

        CATEGORY,

        name,

        title
    )


def budget_growth_gauge():

    growth = safe_divide(

        budget_annual["receita_liquida_brl"],

        le_annual["receita_liquida_brl"]
    ) - 1

    value = growth * 100

    lower = min(-20, value - 5)

    upper = max(50, value + 10)

    return go.Figure(

        go.Indicator(

            mode="gauge+number",

            value=value,

            number=dict(suffix="%"),

            title=dict(

                text="Budget Revenue Growth vs 2026 LE"
            ),

            gauge=dict(

                axis=dict(
                    range=[lower, upper]
                ),

                bar=dict(
                    color=THEME["cyan"]
                ),

                bgcolor=THEME["panel"],

                bordercolor=THEME["border"],

                steps=[

                    dict(

                        range=[lower, 0],

                        color="#50152B"
                    ),

                    dict(

                        range=[0, upper],

                        color="#102C32"
                    )
                ],

                threshold=dict(

                    line=dict(
                        color=THEME["white"],
                        width=3
                    ),

                    value=0
                )
            )
        )
    )


build_chart(

    budget_growth_gauge,

    CATEGORY,

    "Budget_Revenue_Growth_Gauge",

    "Budget Revenue Growth | Management Gauge"
)


def budget_bullet():

    fig = go.Figure(

        go.Indicator(

            mode="number+gauge+delta",

            value=budget_annual["ebitda_brl"],

            number=dict(

                prefix="R$ ",

                valueformat=".3s"
            ),

            delta=dict(

                reference=le_annual["ebitda_brl"],

                relative=True,

                valueformat=".1%"
            ),

            gauge=dict(

                shape="bullet",

                axis=dict(

                    range=[

                        min(
                            0,
                            le_annual["ebitda_brl"],
                            budget_annual["ebitda_brl"]
                        ),

                        max(

                            le_annual["ebitda_brl"],

                            budget_annual["ebitda_brl"],

                            1

                        ) * 1.3
                    ]
                ),

                bar=dict(
                    color=THEME["blue"]
                ),

                threshold=dict(

                    line=dict(

                        color=THEME["orange"],

                        width=4
                    ),

                    value=le_annual["ebitda_brl"]
                )
            ),

            title=dict(
                text="2027 Budget vs 2026 LE EBITDA"
            )
        )
    )

    return fig


build_chart(

    budget_bullet,

    CATEGORY,

    "Budget_EBITDA_Bullet",

    "EBITDA Budget Benchmark | Bullet Chart"
)

# ============================================================
# 17. SCENARIO AND SENSITIVITY ANALYSIS
# 8 CHARTS
# ============================================================

CATEGORY = "SCENARIOS"

for metric, name, title in [

    (
        "receita_liquida_brl",
        "Scenario_Revenue",
        "Revenue | Worst, Base and Best Case"
    ),

    (
        "ebitda_brl",
        "Scenario_EBITDA",
        "EBITDA | Worst, Base and Best Case"
    ),

    (
        "caixa_brl",
        "Scenario_Cash",
        "Cash | Worst, Base and Best Case"
    )
]:

    build_chart(

        lambda m=metric:
            scenario_line(m),

        CATEGORY,

        name,

        title
    )


def tornado_chart():

    frame = tornado.loc[

        tornado["Metric"].eq("ebitda_brl")

    ].sort_values(

        "Maximum_Absolute_Impact_BRL"
    )

    fig = go.Figure()

    fig.add_trace(

        go.Bar(

            y=frame["Driver"],

            x=frame["Low_Shock_Impact_BRL"],

            orientation="h",

            name="Lower Driver Shock",

            marker_color=THEME["cyan"]
        )
    )

    fig.add_trace(

        go.Bar(

            y=frame["Driver"],

            x=frame["High_Shock_Impact_BRL"],

            orientation="h",

            name="Upper Driver Shock",

            marker_color=THEME["orange"]
        )
    )

    fig.update_layout(barmode="group")

    fig.update_xaxes(

        tickprefix="R$ ",

        tickformat="~s",

        zeroline=True,

        zerolinecolor=THEME["white"]
    )

    return fig


build_chart(

    tornado_chart,

    CATEGORY,

    "EBITDA_Tornado",

    "Tornado Analysis | EBITDA Sensitivity",

    750
)

build_chart(

    lambda: heatmap_chart(

        price_volume,

        "Volume_Shock",

        "Ticket_Shock",

        "EBITDA_BRL",

        percentage_axes=True
    ),

    CATEGORY,

    "Price_Volume_EBITDA_Heatmap",

    "Price and Volume Sensitivity | EBITDA"
)


def sensitivity_surface():

    matrix = price_volume.pivot(

        index="Volume_Shock",

        columns="Ticket_Shock",

        values="EBITDA_BRL"

    ).sort_index().sort_index(axis=1)

    fig = go.Figure(

        go.Surface(

            x=matrix.columns.to_numpy() * 100,

            y=matrix.index.to_numpy() * 100,

            z=matrix.values / 1000000,

            colorscale="Viridis",

            colorbar=dict(title="EBITDA M"),

            contours=dict(

                z=dict(

                    show=True,

                    usecolormap=True,

                    project_z=True
                )
            )
        )
    )

    fig.update_layout(

        scene=dict(

            xaxis_title="Ticket Shock (%)",

            yaxis_title="Volume Shock (%)",

            zaxis_title="EBITDA (BRL M)",

            bgcolor=THEME["background"],

            xaxis=dict(

                backgroundcolor=THEME["panel"],

                gridcolor=THEME["grid"]
            ),

            yaxis=dict(

                backgroundcolor=THEME["panel"],

                gridcolor=THEME["grid"]
            ),

            zaxis=dict(

                backgroundcolor=THEME["panel"],

                gridcolor=THEME["grid"]
            )
        )
    )

    return fig


build_chart(

    sensitivity_surface,

    CATEGORY,

    "EBITDA_Sensitivity_Surface_3D",

    "3D Financial Sensitivity | Price x Volume x EBITDA",

    800
)


def sensitivity_contour():

    matrix = price_volume.pivot(

        index="Volume_Shock",

        columns="Ticket_Shock",

        values="EBITDA_BRL"

    ).sort_index().sort_index(axis=1)

    fig = go.Figure(

        go.Contour(

            x=matrix.columns.to_numpy() * 100,

            y=matrix.index.to_numpy() * 100,

            z=matrix.values / 1000000,

            colorscale="Viridis",

            contours=dict(

                coloring="heatmap",

                showlabels=True
            ),

            colorbar=dict(title="EBITDA M")
        )
    )

    fig.update_xaxes(
        title="Average Ticket Shock (%)"
    )

    fig.update_yaxes(
        title="Sales Volume Shock (%)"
    )

    return fig


build_chart(

    sensitivity_contour,

    CATEGORY,

    "EBITDA_Contour",

    "EBITDA Profitability Contour"
)


def scenario_bridge_chart():

    frame = scenario_bridges.loc[

        scenario_bridges["Scenario"].eq("Worst Case")
    ]

    values = frame["Value_BRL"].tolist()

    values[-1] = 0

    measures = (

        ["absolute"]

        + ["relative"] * (len(values) - 2)

        + ["total"]
    )

    fig = go.Figure(

        go.Waterfall(

            x=frame["Component"],

            y=values,

            measure=measures,

            increasing=dict(
                marker=dict(color=THEME["green"])
            ),

            decreasing=dict(
                marker=dict(color=THEME["red"])
            ),

            totals=dict(
                marker=dict(color=THEME["blue"])
            )
        )
    )

    fig.update_yaxes(
        tickprefix="R$ ",
        tickformat="~s"
    )

    return fig


build_chart(

    scenario_bridge_chart,

    CATEGORY,

    "Worst_Case_EBITDA_Bridge",

    "EBITDA Bridge | Base to Worst Case"
)

# ============================================================
# 18. BREAK-EVEN AND OPERATING LEVERAGE
# 7 INTERACTIVE CHARTS
# ============================================================

CATEGORY = "BREAK_EVEN"

# ------------------------------------------------------------
# Interactive classic break-even
# Scenario and profitability level selectors
# ------------------------------------------------------------

def interactive_break_even():

    fig = go.Figure()

    buttons = []

    trace_groups = []

    labels = []

    annotations = []

    for _, row in break_even_annual.iterrows():

        be_orders = row["Break_Even_Orders_Exact"]

        if not np.isfinite(be_orders):

            continue

        scenario = row["Scenario"]

        level = row["Break_Even_Type"]

        price = row["Average_Ticket_BRL"]

        variable = row[
            "Variable_Cost_Per_Order_BRL"
        ]

        fixed = row["Fixed_Cost_BRL"]

        planned = row["Sales_Orders"]

        be_revenue = row["Break_Even_Revenue_BRL"]

        maximum = max(

            planned * 1.2,

            be_orders * 1.5,

            1
        )

        quantity = np.linspace(
            0,
            maximum,
            500
        )

        revenue = quantity * price

        total_cost = fixed + quantity * variable

        first_trace = len(fig.data)

        visible = (

            scenario == "Base Case"

            and level == "EBIT"
        )

        fig.add_trace(

            go.Scatter(

                x=quantity,

                y=revenue,

                name="Total Revenue",

                line=dict(

                    color=THEME["green"],

                    width=4
                ),

                visible=visible
            )
        )

        fig.add_trace(

            go.Scatter(

                x=quantity,

                y=total_cost,

                name="Total Costs",

                line=dict(

                    color=THEME["red"],

                    width=4
                ),

                visible=visible
            )
        )

        fig.add_trace(

            go.Scatter(

                x=quantity,

                y=np.full(
                    len(quantity),
                    fixed
                ),

                name="Fixed Costs",

                line=dict(

                    color=THEME["orange"],

                    dash="dash"
                ),

                visible=visible
            )
        )

        fig.add_trace(

            go.Scatter(

                x=[be_orders],

                y=[be_revenue],

                name="Break-Even",

                mode="markers",

                marker=dict(

                    size=16,

                    color=THEME["cyan"],

                    symbol="diamond"
                ),

                visible=visible
            )
        )

        fig.add_trace(

            go.Scatter(

                x=[planned, planned],

                y=[0, planned * price],

                name="Planned Orders",

                line=dict(

                    color=THEME["blue"],

                    dash="dot",

                    width=3
                ),

                visible=visible
            )
        )

        trace_groups.append(

            list(
                range(first_trace, first_trace + 5)
            )
        )

        labels.append(f"{scenario} | {level}")

        annotations.append(

            dict(

                x=be_orders,

                y=be_revenue,

                text=(

                    "<b>BREAK-EVEN</b><br>"

                    f"Exact orders: {be_orders:,.2f}<br>"

                    f"Minimum whole orders: "
                    f"{row['Break_Even_Orders']:,.0f}<br>"

                    f"Revenue: R$ {be_revenue:,.2f}<br>"

                    f"{level} = R$ 0"
                ),

                showarrow=True,

                arrowhead=2,

                ax=100,

                ay=-100,

                bgcolor=THEME["panel"],

                bordercolor=THEME["cyan"],

                font=dict(color=THEME["white"])
            )
        )

    if not trace_groups:

        raise ValueError(
            "No finite break-even point available."
        )

    active = (

        labels.index("Base Case | EBIT")

        if "Base Case | EBIT" in labels

        else 0
    )

    for index, group in enumerate(trace_groups):

        visibility = [

            trace_index in group

            for trace_index in range(len(fig.data))
        ]

        buttons.append(

            dict(

                label=labels[index],

                method="update",

                args=[

                    {"visible": visibility},

                    {
                        "annotations": [
                            annotations[index]
                        ]
                    }
                ]
            )
        )

    for index, trace in enumerate(fig.data):

        trace.visible = (
            index in trace_groups[active]
        )

    fig.update_layout(

        annotations=[annotations[active]],

        updatemenus=[

            dict(

                buttons=buttons,

                active=active,

                direction="down",

                x=0.02,

                y=1.04,

                bgcolor=THEME["panel"],

                bordercolor=THEME["cyan"],

                font=dict(
                    color=THEME["white"]
                )
            )
        ]
    )

    fig.update_xaxes(

        title="Sales Orders",

        tickformat=",.0f"
    )

    fig.update_yaxes(

        title="Revenue and Costs",

        tickprefix="R$ ",

        tickformat="~s"
    )

    return fig


build_chart(

    interactive_break_even,

    CATEGORY,

    "Interactive_Classic_Break_Even",

    "Interactive Break-Even | Revenue versus Total Costs",

    800
)

# ------------------------------------------------------------
# Profit crossing zero
# ------------------------------------------------------------

def profit_zero_chart():

    fig = go.Figure()

    for scenario in [

        "Worst Case",
        "Base Case",
        "Best Case"
    ]:

        row = break_even_annual.loc[

            break_even_annual["Scenario"].eq(scenario)

            &

            break_even_annual[
                "Break_Even_Type"
            ].eq("EBIT")

        ].iloc[0]

        be_orders = row["Break_Even_Orders_Exact"]

        if not np.isfinite(be_orders):

            continue

        maximum = max(

            row["Sales_Orders"] * 1.2,

            be_orders * 1.5
        )

        quantity = np.linspace(
            0,
            maximum,
            500
        )

        profit = (

            quantity

            * row["Contribution_Per_Order_BRL"]

            - row["Fixed_Cost_BRL"]
        )

        fig.add_trace(

            go.Scatter(

                x=quantity,

                y=profit,

                name=scenario,

                line=dict(

                    color=THEME[scenario],

                    width=3
                )
            )
        )

        fig.add_trace(

            go.Scatter(

                x=[be_orders],

                y=[0],

                mode="markers",

                marker=dict(

                    size=13,

                    color=THEME[scenario],

                    symbol="diamond"
                ),

                name=f"{scenario} Break-Even",

                hovertemplate=(

                    "Break-Even Orders: %{x:,.2f}"

                    "<br>EBIT = R$ 0"

                    "<extra></extra>"
                )
            )
        )

    fig.add_hline(

        y=0,

        line_color=THEME["white"],

        line_width=2,

        annotation_text="ZERO OPERATING PROFIT"
    )

    fig.update_xaxes(
        title="Sales Orders"
    )

    fig.update_yaxes(

        title="Operating Profit",

        tickprefix="R$ ",

        tickformat="~s"
    )

    return fig


build_chart(

    profit_zero_chart,

    CATEGORY,

    "Profit_Zero_Intersection",

    "Operating Profit | Zero Profit Intersection",

    750
)


def monthly_break_even_chart():

    frame = break_even_monthly.loc[

        break_even_monthly["Scenario"].eq("Base Case")

        &

        break_even_monthly[
            "Break_Even_Type"
        ].eq("EBIT")

    ].sort_values("Period")

    fig = go.Figure()

    fig.add_trace(

        go.Bar(

            x=frame["Period"],

            y=frame["Revenue_BRL"],

            name="Planned Revenue",

            marker_color=THEME["blue"]
        )
    )

    fig.add_trace(

        go.Scatter(

            x=frame["Period"],

            y=frame["Break_Even_Revenue_BRL"],

            name="Break-Even Revenue",

            mode="lines+markers",

            line=dict(

                color=THEME["red"],

                width=4
            )
        )
    )

    fig.update_yaxes(

        tickprefix="R$ ",

        tickformat="~s"
    )

    return fig


build_chart(

    monthly_break_even_chart,

    CATEGORY,

    "Monthly_Break_Even_Revenue",

    "Monthly Revenue versus Operating Break-Even"
)


def monthly_break_even_orders():

    frame = break_even_monthly.loc[

        break_even_monthly["Scenario"].eq("Base Case")

        &

        break_even_monthly[
            "Break_Even_Type"
        ].eq("EBIT")

    ].sort_values("Period")

    return bar_chart(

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

        currency=False
    )


build_chart(

    monthly_break_even_orders,

    CATEGORY,

    "Monthly_Break_Even_Orders",

    "Monthly Sales Orders versus Break-Even Orders"
)


def annual_break_even_comparison():

    fig = go.Figure()

    for index, level in enumerate([

        "EBITDA",
        "EBIT",
        "EBT"

    ]):

        frame = break_even_annual.loc[

            break_even_annual[
                "Break_Even_Type"
            ].eq(level)
        ]

        fig.add_trace(

            go.Bar(

                x=frame["Scenario"],

                y=frame["Break_Even_Revenue_BRL"],

                name=level,

                marker_color=PALETTE[index]
            )
        )

    fig.update_layout(barmode="group")

    fig.update_yaxes(

        tickprefix="R$ ",

        tickformat="~s"
    )

    return fig


build_chart(

    annual_break_even_comparison,

    CATEGORY,

    "Annual_Break_Even_Comparison",

    "Annual Break-Even | EBITDA, EBIT and EBT"
)


def break_even_ratio_chart(metric, percent=False):

    fig = go.Figure()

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

        fig.add_trace(

            go.Scatter(

                x=frame["Period"],

                y=frame[metric],

                name=scenario,

                mode="lines+markers",

                line=dict(

                    color=THEME[scenario],

                    width=3
                )
            )
        )

    if percent:

        fig.update_yaxes(tickformat=".1%")

    else:

        fig.update_yaxes(ticksuffix="x")

    return fig


build_chart(

    lambda: break_even_ratio_chart(

        "Margin_of_Safety_Pct",

        percent=True
    ),

    CATEGORY,

    "Margin_of_Safety",

    "Margin of Safety | Scenario Comparison"
)

build_chart(

    lambda: break_even_ratio_chart(

        "Operating_Leverage"
    ),

    CATEGORY,

    "Operating_Leverage",

    "Degree of Operating Leverage"
)

# ============================================================
# 19. CAPEX AND INVESTMENT ANALYTICS
# 6 CHARTS
# ============================================================

CATEGORY = "INVESTMENTS"

build_chart(

    lambda: bar_chart(

        master,

        "mes",

        ["capex_brl"],

        ["Capital Expenditure"]
    ),

    CATEGORY,

    "Integrated_CAPEX",

    "Capital Expenditure | Historical and Planned"
)

build_chart(

    lambda: bar_chart(

        budget,

        "mes",

        [

            "maintenance_capex_brl",

            "technology_capex_brl",

            "growth_capex_brl"
        ],

        [

            "Maintenance",

            "Technology",

            "Growth"
        ],

        stacked=True
    ),

    CATEGORY,

    "Project_Based_CAPEX",

    "Project-Based CAPEX | Budget 2027"
)

build_chart(

    lambda: donut_chart(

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

    CATEGORY,

    "CAPEX_Allocation",

    "CAPEX Investment Allocation | Budget 2027"
)

build_chart(

    lambda: line_chart(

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

    CATEGORY,

    "CAPEX_vs_Depreciation",

    "Capital Expenditure versus Depreciation"
)

build_chart(

    lambda: line_chart(

        master,

        ["imobilizado_liquido_brl"],

        ["Net Fixed Assets"]
    ),

    CATEGORY,

    "Fixed_Asset_Evolution",

    "Net Fixed Asset Evolution"
)

build_chart(

    lambda: line_chart(

        master,

        ["capex_to_revenue"],

        ["CAPEX / Revenue"],

        percent=True
    ),

    CATEGORY,

    "CAPEX_Intensity",

    "Capital Investment Intensity"
)

# ============================================================
# 20. EXPORT VISUALIZATION MASTER DATASET
# ============================================================

master_path = (

    DASHBOARD_DIR /

    "12_Visualization_Master.csv"
)

master.to_csv(

    master_path,

    index=False,

    encoding="utf-8-sig"
)

annual_summary.to_csv(

    DASHBOARD_DIR /

    "12_Annual_Financial_Summary.csv",

    index=False,

    encoding="utf-8-sig"
)

# ============================================================
# 21. EXPORT CHART REGISTRY
# ============================================================

registry_path = (

    DASHBOARD_DIR /

    "12_Chart_Registry.json"
)

with open(

    registry_path,

    "w",

    encoding="utf-8"

) as file:

    json.dump(

        chart_registry,

        file,

        ensure_ascii=False,

        indent=4
    )

registry_df = pd.DataFrame(
    chart_registry
)

registry_df.to_csv(

    DASHBOARD_DIR /

    "12_Chart_Registry.csv",

    index=False,

    encoding="utf-8-sig"
)

# ============================================================
# 22. HTML DASHBOARD DESIGN SYSTEM
# ============================================================

CSS = f"""

* {{
    box-sizing: border-box;
}}

body {{

    margin: 0;

    background: {THEME["background"]};

    color: {THEME["text"]};

    font-family: Arial, sans-serif;
}}

header {{

    padding: 30px 40px;

    background: {THEME["panel"]};

    border-bottom: 2px solid {THEME["blue"]};
}}

.brand {{

    font-size: 13px;

    letter-spacing: 4px;

    color: {THEME["cyan"]};

    font-weight: bold;
}}

h1 {{

    font-size: 32px;

    margin-bottom: 10px;
}}

h2 {{

    color: {THEME["cyan"]};

    margin-top: 40px;
}}

.subtitle {{

    color: {THEME["muted_text"]};

    line-height: 1.6;
}}

nav {{

    display: flex;

    flex-wrap: wrap;

    gap: 12px;

    padding: 20px 40px;

    background: {THEME["panel"]};
}}

nav a {{

    color: {THEME["text"]};

    text-decoration: none;

    padding: 10px 16px;

    border: 1px solid {THEME["border"]};

    border-radius: 6px;
}}

nav a:hover {{

    color: {THEME["cyan"]};

    border-color: {THEME["cyan"]};
}}

main {{

    max-width: 1800px;

    margin: auto;

    padding: 25px 40px;
}}

.grid {{

    display: grid;

    grid-template-columns:
        repeat(auto-fit, minmax(480px, 1fr));

    gap: 22px;
}}

.chart-card {{

    background: {THEME["background"]};

    border: 1px solid {THEME["border"]};

    border-radius: 10px;

    overflow: hidden;

    padding: 8px;
}}

.catalog-card {{

    background: {THEME["panel"]};

    border: 1px solid {THEME["border"]};

    border-radius: 8px;

    padding: 20px;

    margin-bottom: 12px;
}}

.catalog-card a {{

    color: {THEME["cyan"]};

    text-decoration: none;
}}

.catalog-card a:hover {{

    color: {THEME["white"]};
}}

footer {{

    padding: 30px 40px;

    color: {THEME["muted_text"]};

    border-top: 1px solid {THEME["border"]};

    font-size: 12px;
}}

@media(max-width: 700px) {{

    .grid {{
        grid-template-columns: 1fr;
    }}

    main {{
        padding: 15px;
    }}

    header {{
        padding: 20px;
    }}

    nav {{
        padding: 15px;
    }}
}}

"""

# ============================================================
# 23. HTML CHART CATALOG
# ============================================================

catalog_sections = []

for category in CATEGORIES:

    records = [

        record

        for record in chart_registry

        if record["Category"] == category
    ]

    section = [

        f'<section id="{category}">',

        f"<h2>{category.replace('_', ' ')}</h2>"
    ]

    for record in records:

        title = html.escape(record["Title"])

        relative_path = (

            "../"

            + record["HTML_File"].replace("\\", "/")
        )

        section.append(

            f"""

            <div class="catalog-card">

                <a href="{html.escape(relative_path)}"
                   target="_blank">

                    {record["Chart_ID"]} |
                    {title}

                </a>

            </div>

            """
        )

    section.append("</section>")

    catalog_sections.append(
        "\n".join(section)
    )

navigation = "\n".join([

    f'<a href="#{category}">'
    f'{category.replace("_", " ")}'
    f'</a>'

    for category in CATEGORIES
])

catalog_html = f"""

<!DOCTYPE html>

<html lang="en">

<head>

    <meta charset="UTF-8">

    <meta name="viewport"
          content="width=device-width, initial-scale=1">

    <title>FIA | Financial Chart Catalog</title>

    <style>{CSS}</style>

</head>

<body>

<header>

    <div class="brand">
        FIA CONSULTING TECH
    </div>

    <h1>Interactive Financial Chart Catalog</h1>

    <div class="subtitle">

        Integrated FP&A Financial Model<br>

        {len(chart_registry)} Interactive Visualizations

    </div>

</header>

<nav>

    <a href="12_Executive_Dashboard.html">
        Executive Dashboard
    </a>

    {navigation}

</nav>

<main>

    {''.join(catalog_sections)}

</main>

<footer>

    FIA CONSULTING TECH |
    Synthetic Financial Analytics |
    Module 12

</footer>

</body>

</html>

"""

catalog_path = (

    DASHBOARD_DIR /

    "12_Chart_Catalog.html"
)

catalog_path.write_text(

    catalog_html,

    encoding="utf-8"
)

# ============================================================
# 24. EXECUTIVE DASHBOARD HTML
# ============================================================

# Embed Plotly JavaScript once, locally.
# The dashboard remains functional without internet.

plotly_js = plotly.offline.get_plotlyjs()

dashboard_categories = [

    "EXECUTIVE",

    "PROFITABILITY",

    "CASH_FLOW",

    "PLANNING",

    "SCENARIOS",

    "BREAK_EVEN"
]

dashboard_sections = []

for category in dashboard_categories:

    records = [

        record

        for record in chart_registry

        if record["Category"] == category
    ]

    # Select the first two charts in each category.

    selected = records[:2]

    if not selected:

        continue

    section = [

        f'<section id="{category}">',

        f"<h2>{category.replace('_', ' ')}</h2>",

        '<div class="grid">'
    ]

    for record in selected:

        fig = figures[record["Chart_ID"]]

        chart_html = fig.to_html(

            full_html=False,

            include_plotlyjs=False,

            config=PLOT_CONFIG
        )

        section.append(

            '<div class="chart-card">'

            + chart_html

            + '</div>'
        )

    section.append("</div></section>")

    dashboard_sections.append(
        "\n".join(section)
    )

dashboard_navigation = "\n".join([

    f'<a href="#{category}">'
    f'{category.replace("_", " ")}'
    f'</a>'

    for category in dashboard_categories
])

dashboard_html = f"""

<!DOCTYPE html>

<html lang="en">

<head>

    <meta charset="UTF-8">

    <meta name="viewport"
          content="width=device-width, initial-scale=1">

    <title>FIA | Executive FP&A Dashboard</title>

    <style>{CSS}</style>

    <script>{plotly_js}</script>

</head>

<body>

<header>

    <div class="brand">
        FIA CONSULTING TECH
    </div>

    <h1>Executive Financial Intelligence</h1>

    <div class="subtitle">

        Integrated FP&A Financial Model<br>

        Actual 2023-2026 |
        Forecast 2026 |
        Budget 2027<br>

        Scenario Analysis |
        Sensitivity |
        Break-Even |
        Liquidity

    </div>

</header>

<nav>

    <a href="12_Chart_Catalog.html">
        Full Chart Catalog
    </a>

    {dashboard_navigation}

</nav>

<main>

    {''.join(dashboard_sections)}

</main>

<footer>

    FIA CONSULTING TECH |
    Synthetic Financial Data |
    Interactive Executive Analytics

</footer>

</body>

</html>

"""

dashboard_path = (

    DASHBOARD_DIR /

    "12_Executive_Dashboard.html"
)

dashboard_path.write_text(

    dashboard_html,

    encoding="utf-8"
)

# ============================================================
# 25. CHART FILE VALIDATION
# ============================================================

for record in chart_registry:

    html_path = OUTPUT_DIR / record["HTML_File"]

    json_path = OUTPUT_DIR / record["JSON_File"]

    validate(

        f'{record["Chart_ID"]} HTML Export',

        html_path.exists()

        and html_path.stat().st_size > 0,

        html_path.name
    )

    validate(

        f'{record["Chart_ID"]} JSON Export',

        json_path.exists()

        and json_path.stat().st_size > 0,

        json_path.name
    )

    try:

        restored = pio.read_json(
            str(json_path)
        )

        validate(

            f'{record["Chart_ID"]} JSON Restoration',

            len(restored.data) > 0
        )

    except Exception as error:

        validate(

            f'{record["Chart_ID"]} JSON Restoration',

            False,

            str(error)
        )

validate(

    "Executive Dashboard Export",

    dashboard_path.exists()

    and dashboard_path.stat().st_size > 0
)

validate(

    "Chart Catalog Export",

    catalog_path.exists()

    and catalog_path.stat().st_size > 0
)

validate(

    "Chart Registry Export",

    registry_path.exists()
)

validate(

    "Expected Chart Count",

    len(chart_registry) == 75,

    f"Generated: {len(chart_registry)} / 75"
)

validate(

    "Chart Generation Errors",

    len(chart_errors) == 0,

    len(chart_errors)
)

# ============================================================
# 26. FINAL VALIDATION REPORT
# ============================================================

validation = pd.DataFrame(
    validation_records
)

exceptions = validation.loc[

    validation["Status"].eq("FAIL")
]

error_df = pd.DataFrame(

    chart_errors,

    columns=[

        "Category",

        "Chart",

        "Error"
    ]
)

category_summary = (

    registry_df.groupby("Category")

    .size()

    .reset_index(name="Charts")
)

executive_summary = pd.DataFrame([

    ["Module", "12 - Advanced Financial Visualization"],

    ["Visual Theme", "FIA Dark Mode"],

    ["Integrated Months", len(master)],

    ["Actual Months", 36],

    ["Forecast Months", 3],

    ["Budget Months", 12],

    ["Expected Interactive Charts", 75],

    ["Generated Interactive Charts", len(chart_registry)],

    ["Chart Generation Errors", len(chart_errors)],

    ["Total Validation Controls", len(validation)],

    [

        "Passed Controls",

        validation["Status"].eq("PASS").sum()
    ],

    ["Failed Controls", len(exceptions)],

    ["Module 10 Controls", module_10_controls],

    ["Module 11 Controls", module_11_controls],

    ["Original Input Files Modified", 0],

    ["External API Calls", 0],

    ["Internet Required", "NO"]

], columns=["Metric", "Value"])

methodology = pd.DataFrame([

    [

        "Financial Data",

        "Read-only consumption of previous module outputs."
    ],

    [

        "Integrated Timeline",

        "36 Actual + 3 Forecast + 12 Budget months."
    ],

    [

        "Latest Estimate",

        "Separate comparison dataset, not duplicated in timeline."
    ],

    [

        "Annual Aggregation",

        "Flows summed; closing balances taken from final month."
    ],

    [

        "2023 Annual Period",

        "Partial year containing October to December only."
    ],

    [

        "Break-Even",

        "Validated Module 11 results and linear cost assumptions."
    ],

    [

        "Candlestick",

        "Quarterly opening and observed monthly cash balances."
    ],

    [

        "Liquidity Proxy",

        "Operating current assets divided by suppliers; "
        "not a conventional current ratio."
    ],

    [

        "Customer LTV",

        "Revenue-based LTV, not contribution-based LTV."
    ],

    [

        "Budget Comparison",

        "2027 Budget versus 2026 Latest Estimate."
    ],

    [

        "Gauge and Bullet",

        "Planning benchmarks, not Actual versus Budget."
    ],

    [

        "Interactive Charts",

        "HTML and Plotly JSON formats."
    ],

    [

        "Dark Theme",

        "Centralized corporate visual identity."
    ],

    [

        "Offline Availability",

        "Plotly JavaScript stored locally."
    ],

    [

        "Sensitivity",

        "Deterministic financial shocks, not probabilities."
    ],

    [

        "Dashboard",

        "Static interactive HTML; no live financial recalculation."
    ]

], columns=["Methodology", "Description"])

validation_path = (

    VALIDATION_DIR /

    "12_Visualization_Validation.xlsx"
)

with pd.ExcelWriter(

    validation_path,

    engine="xlsxwriter"

) as writer:

    reports = {

        "Executive_Summary": executive_summary,

        "Detailed_Validation": validation,

        "Exceptions": exceptions,

        "Chart_Registry": registry_df,

        "Category_Summary": category_summary,

        "Chart_Errors": error_df,

        "Methodology": methodology
    }

    workbook = writer.book

    header_format = workbook.add_format({

        "bold": True,

        "font_color": "#FFFFFF",

        "bg_color": "#101820",

        "border": 1
    })

    for sheet, frame in reports.items():

        frame.to_excel(

            writer,

            sheet_name=sheet,

            index=False
        )

        worksheet = writer.sheets[sheet]

        worksheet.freeze_panes(1, 0)

        for index, column in enumerate(frame.columns):

            worksheet.write(

                0,

                index,

                column,

                header_format
            )

            width = min(

                max(

                    len(str(column)),

                    frame[column]
                    .astype(str)
                    .map(len)
                    .max()

                    if not frame.empty

                    else 15
                ) + 3,

                100
            )

            worksheet.set_column(

                index,

                index,

                width
            )

# ============================================================
# 27. CONSOLE EXECUTIVE SUMMARY
# ============================================================

print("\n" + "=" * 90)

print("MODULE 12 - EXECUTIVE SUMMARY")

print("=" * 90)

print(
    executive_summary.to_string(index=False)
)

print("\n" + "=" * 90)

print("INTERACTIVE CHARTS BY CATEGORY")

print("=" * 90)

print(
    category_summary.to_string(index=False)
)

print("\n" + "=" * 90)

print("OUTPUT FILES")

print("=" * 90)

for path in sorted(DASHBOARD_DIR.glob("12_*")):

    print(

        f"{path.name} | "

        f"{path.stat().st_size / 1024:,.1f} KB"
    )

print(

    f"\nProcessing Time: "

    f"{time.perf_counter() - start_time:.2f} seconds"
)

# ============================================================
# 28. FINAL STATUS
# ============================================================

print("\n" + "=" * 90)

if len(exceptions) == 0:

    print(
        "SUCCESS: Advanced Financial Visualization completed."
    )

    print(
        "75 INTERACTIVE FINANCIAL CHARTS GENERATED."
    )

    print(
        "DARK MODE EXECUTIVE DASHBOARD GENERATED."
    )

    print(
        "PLOTLY JSON COMPONENTS READY FOR DASH."
    )

    print(
        "ORIGINAL INPUT FILES MODIFIED: 0"
    )

    print(
        "READY FOR MODULE 13 - DASH WEB APPLICATION."
    )

else:

    print(
        "MODULE 12 COMPLETED WITH EXCEPTIONS."
    )

    print(
        "Review the visualization validation report."
    )

    print(
        exceptions.to_string(index=False)
    )

    if chart_errors:

        print("\nCHART GENERATION ERRORS:")

        print(
            error_df.to_string(index=False)
        )

print("=" * 90)

# ============================================================
# 29. OPEN EXECUTIVE DASHBOARD
# ============================================================

if OPEN_EXECUTIVE_DASHBOARD:

    import webbrowser

    webbrowser.open(
        dashboard_path.resolve().as_uri()
    )

# ============================================================
# END OF MODULE 12
# FIA CONSULTING TECH
# ============================================================