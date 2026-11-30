# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 14:43:36 2026

@author: maxin
"""


# ============================================================
# FIA CONSULTING TECH
# MODULE 13 - DASH WEB APPLICATION
# FINANCIAL INTELLIGENCE & PLANNING PLATFORM
# ============================================================

from pathlib import Path
import math
import threading
import webbrowser

import numpy as np
import pandas as pd

import plotly.graph_objects as go
import plotly.express as px

from dash import (
    Dash,
    html,
    dcc,
    Input,
    Output,
    dash_table
)

import dash_bootstrap_components as dbc


# ============================================================
# 01. PROJECT ENVIRONMENT
# ============================================================

BASE_DIR = Path(__file__).resolve().parent.parent

OUTPUT_DIR = BASE_DIR / "OUTPUT"

BUDGET_DIR = OUTPUT_DIR / "BUDGET"
LE_DIR = OUTPUT_DIR / "LATEST_ESTIMATE"
SCENARIO_DIR = OUTPUT_DIR / "SCENARIOS"

WEB_DIR = BASE_DIR / "WEB_APP"

WEB_DIR.mkdir(parents=True, exist_ok=True)

HOST = "127.0.0.1"
PORT = 8050

OPEN_BROWSER = True

APP_URL = f"http://{HOST}:{PORT}"

print("=" * 90)
print("FIA CONSULTING TECH")
print("MODULE 13 - DASH WEB APPLICATION")
print("FINANCIAL INTELLIGENCE & PLANNING PLATFORM")
print("=" * 90)


# ============================================================
# 02. VISUAL IDENTITY
# ============================================================

C = {

    "background": "#000000",
    "panel": "#090E17",
    "card": "#101827",
    "border": "#243247",

    "white": "#F8FAFC",
    "muted": "#94A3B8",

    "blue": "#008CFF",
    "cyan": "#00E5FF",
    "green": "#00D68F",
    "red": "#FF416C",
    "orange": "#FFB020",
    "purple": "#A855F7",
    "pink": "#EC4899",

    "ACT": "#94A3B8",
    "FCST": "#A855F7",
    "BUD": "#008CFF",

    "Worst Case": "#FF416C",
    "Base Case": "#008CFF",
    "Best Case": "#00D68F"
}

PALETTE = [

    C["blue"],
    C["cyan"],
    C["green"],
    C["purple"],
    C["orange"],
    C["pink"],
    C["red"]
]

SCENARIOS = [

    "Worst Case",
    "Base Case",
    "Best Case"
]


# ============================================================
# 03. DATA IMPORT
# ============================================================

def load_excel(path, sheet):

    if not path.exists():

        raise FileNotFoundError(
            f"Required file not found: {path}"
        )

    df = pd.read_excel(
        path,
        sheet_name=sheet
    )

    if "mes" in df.columns:

        df["mes"] = pd.to_datetime(
            df["mes"]
        )

    return df


master = load_excel(

    BUDGET_DIR / "10_Budget_Master_Dataset.xlsx",

    "Monthly_Master"
)

budget = load_excel(

    BUDGET_DIR / "10_Annual_Budget_2027.xlsx",

    "Monthly_Budget"
)

latest_estimate = load_excel(

    LE_DIR / "09_Latest_Estimate_2026.xlsx",

    "Monthly_LE"
)

scenarios = load_excel(

    SCENARIO_DIR / "11_Scenario_Analysis_2027.xlsx",

    "Monthly_Scenarios"
)

annual_scenarios = load_excel(

    SCENARIO_DIR / "11_Scenario_Analysis_2027.xlsx",

    "Annual_Scenarios"
)

break_even = load_excel(

    SCENARIO_DIR / "11_Break_Even_Analysis.xlsx",

    "Annual_Break_Even"
)

price_volume = load_excel(

    SCENARIO_DIR / "11_Sensitivity_Analysis.xlsx",

    "Price_Volume"
)

working_capital = load_excel(

    SCENARIO_DIR / "11_Sensitivity_Analysis.xlsx",

    "Working_Capital"
)

tornado = load_excel(

    SCENARIO_DIR / "11_Sensitivity_Analysis.xlsx",

    "Tornado_Analysis"
)

stress = load_excel(

    SCENARIO_DIR / "11_Stress_Test.xlsx",

    "Monthly_Stress_Test"
)

master = master.sort_values("mes")

budget = budget.sort_values("mes")

latest_estimate = latest_estimate.sort_values("mes")

scenarios = scenarios.sort_values("mes")

actual = master.loc[
    master["cenario"].eq("ACT")
].copy()

forecast = master.loc[
    master["cenario"].eq("FCST")
].copy()

if len(master) != 51:

    raise ValueError(
        f"Expected 51 financial months. Found {len(master)}."
    )

if len(budget) != 12:

    raise ValueError(
        "Budget must contain 12 months."
    )

print("[OK] Integrated financial master loaded.")
print("[OK] Budget and Latest Estimate loaded.")
print("[OK] Scenario and sensitivity datasets loaded.")
print("[OK] Break-even and stress test datasets loaded.")


# ============================================================
# 04. FINANCIAL FORMATTERS
# ============================================================

def money(value):

    if pd.isna(value):

        return "N/A"

    sign = "-" if value < 0 else ""

    value = abs(value)

    if value >= 1_000_000:

        return f"{sign}R$ {value / 1e6:,.2f}M"

    if value >= 1_000:

        return f"{sign}R$ {value / 1e3:,.2f}K"

    return f"{sign}R$ {value:,.2f}"


def percentage(value):

    if pd.isna(value):

        return "N/A"

    return f"{value:.2%}"


def number(value):

    if pd.isna(value):

        return "N/A"

    return f"{value:,.0f}"


def ratio(value):

    if pd.isna(value):

        return "N/A"

    return f"{value:,.2f}x"


def divide(a, b):

    return a / b if b != 0 else np.nan


# ============================================================
# 05. PLOTLY DARK MODE ENGINE
# ============================================================

def style_figure(fig, title, unit="BRL"):

    fig.update_layout(

        template="plotly_dark",

        title=dict(

            text=title,

            font=dict(
                size=19,
                color=C["white"]
            ),

            x=0.03
        ),

        paper_bgcolor=C["background"],

        plot_bgcolor=C["background"],

        font=dict(

            family="Arial",

            color=C["white"],

            size=12
        ),

        colorway=PALETTE,

        height=420,

        margin=dict(
            l=65,
            r=30,
            t=75,
            b=65
        ),

        hovermode="closest",

        legend=dict(

            orientation="h",

            y=-0.20,

            bgcolor="rgba(0,0,0,0)"
        )
    )

    fig.update_xaxes(

        gridcolor=C["border"],

        zerolinecolor=C["border"]
    )

    fig.update_yaxes(

        gridcolor=C["border"],

        zerolinecolor=C["muted"]
    )

    if unit == "BRL":

        fig.update_yaxes(
            tickprefix="R$ ",
            tickformat="~s"
        )

    elif unit == "PERCENT":

        fig.update_yaxes(
            tickformat=".1%"
        )

    elif unit == "COUNT":

        fig.update_yaxes(
            tickformat=",.0f"
        )

    elif unit == "RATIO":

        fig.update_yaxes(
            ticksuffix="x",
            tickformat=".1f"
        )

    return fig


# ============================================================
# 06. REUSABLE CHART FUNCTIONS
# ============================================================

def line_chart(df, metric, title, unit="BRL"):

    fig = go.Figure()

    fig.add_trace(

        go.Scatter(

            x=df["mes"],

            y=df[metric],

            mode="lines+markers",

            line=dict(
                color=C["cyan"],
                width=3
            ),

            marker=dict(size=5),

            name=title
        )
    )

    return style_figure(fig, title, unit)


def multi_line(df, metrics, labels, title, unit="BRL"):

    fig = go.Figure()

    for i, metric in enumerate(metrics):

        fig.add_trace(

            go.Scatter(

                x=df["mes"],

                y=df[metric],

                name=labels[i],

                mode="lines+markers",

                line=dict(

                    color=PALETTE[i % len(PALETTE)],

                    width=3
                ),

                marker=dict(size=4)
            )
        )

    return style_figure(fig, title, unit)


def integrated_chart(metric, title, unit="BRL", df=None):

    data = master if df is None else df

    fig = go.Figure()

    for scenario in ["ACT", "FCST", "BUD"]:

        frame = data.loc[
            data["cenario"].eq(scenario)
        ]

        if frame.empty:

            continue

        fig.add_trace(

            go.Scatter(

                x=frame["mes"],

                y=frame[metric],

                name=scenario,

                mode="lines+markers",

                line=dict(

                    color=C[scenario],

                    width=3,

                    dash="solid" if scenario == "ACT" else "dash"
                )
            )
        )

    return style_figure(fig, title, unit)


def scenario_chart(metric, title, unit="BRL", selected=None):

    selected = SCENARIOS if selected is None else selected

    fig = go.Figure()

    for scenario in selected:

        frame = scenarios.loc[
            scenarios["Scenario"].eq(scenario)
        ]

        fig.add_trace(

            go.Scatter(

                x=frame["mes"],

                y=frame[metric],

                name=scenario,

                mode="lines+markers",

                line=dict(

                    color=C.get(scenario, C["blue"]),

                    width=3
                )
            )
        )

    return style_figure(fig, title, unit)


def budget_comparison(metric, title, unit="BRL"):

    fig = go.Figure()

    fig.add_bar(

        x=latest_estimate["mes"].dt.strftime("%b"),

        y=latest_estimate[metric],

        name="2026 Latest Estimate",

        marker_color=C["cyan"]
    )

    fig.add_bar(

        x=budget["mes"].dt.strftime("%b"),

        y=budget[metric],

        name="2027 Budget",

        marker_color=C["blue"]
    )

    fig.update_layout(barmode="group")

    return style_figure(fig, title, unit)


def donut_chart(labels, values, title):

    fig = go.Figure(

        go.Pie(

            labels=labels,

            values=values,

            hole=0.68,

            marker=dict(colors=PALETTE),

            textinfo="label+percent"
        )
    )

    fig.update_layout(

        annotations=[dict(

            text=money(sum(values)),

            x=0.5,

            y=0.5,

            showarrow=False,

            font=dict(
                size=22,
                color=C["cyan"]
            )
        )]
    )

    return style_figure(fig, title)


def heatmap_chart(df, row, col, metric, title):

    matrix = df.pivot(

        index=row,

        columns=col,

        values=metric

    ).sort_index().sort_index(axis=1)

    fig = go.Figure(

        go.Heatmap(

            x=matrix.columns,

            y=matrix.index,

            z=matrix.to_numpy() / 1e6,

            colorscale="Viridis",

            text=np.round(
                matrix.to_numpy() / 1e6,
                2
            ),

            texttemplate="%{text}",

            colorbar=dict(title="BRL M")
        )
    )

    fig = style_figure(fig, title, "NONE")

    fig.update_xaxes(title=col.replace("_", " "))

    fig.update_yaxes(title=row.replace("_", " "))

    return fig


def surface_chart():

    matrix = price_volume.pivot(

        index="Volume_Shock",

        columns="Ticket_Shock",

        values="EBITDA_BRL"

    ).sort_index().sort_index(axis=1)

    fig = go.Figure(

        go.Surface(

            x=matrix.columns.to_numpy() * 100,

            y=matrix.index.to_numpy() * 100,

            z=matrix.to_numpy() / 1e6,

            colorscale="Viridis",

            colorbar=dict(title="EBITDA M")
        )
    )

    fig = style_figure(

        fig,

        "3D Sensitivity | Price x Volume x EBITDA",

        "NONE"
    )

    fig.update_layout(

        height=650,

        scene=dict(

            xaxis_title="Ticket Shock (%)",

            yaxis_title="Volume Shock (%)",

            zaxis_title="EBITDA (BRL M)",

            bgcolor=C["background"]
        )
    )

    return fig


# ============================================================
# 07. DASH APPLICATION
# ============================================================

app = Dash(

    __name__,

    external_stylesheets=[dbc.themes.DARKLY],

    suppress_callback_exceptions=True,

    title="FIA Consulting Tech | Financial Intelligence"
)

server = app.server


# ============================================================
# 08. INTERFACE COMPONENTS
# ============================================================

CARD_STYLE = {

    "backgroundColor": C["card"],

    "border": f"1px solid {C['border']}",

    "borderRadius": "12px",

    "padding": "20px",

    "height": "100%"
}


def kpi_card(title, value, subtitle="", color=None):

    color = color or C["cyan"]

    return dbc.Card(

        dbc.CardBody([

            html.Div(

                title,

                style={

                    "color": C["muted"],

                    "fontSize": "13px",

                    "textTransform": "uppercase",

                    "letterSpacing": "1px"
                }
            ),

            html.H2(

                value,

                style={

                    "color": color,

                    "fontWeight": "700",

                    "marginTop": "12px"
                }
            ),

            html.Div(

                subtitle,

                style={

                    "fontSize": "12px",

                    "color": C["muted"]
                }
            )
        ]),

        style=CARD_STYLE
    )


def graph(fig):

    return dcc.Graph(

        figure=fig,

        config={

            "displaylogo": False,

            "responsive": True,

            "scrollZoom": True,

            "toImageButtonOptions": {

                "format": "png",

                "scale": 3
            }
        },

        style={"width": "100%"}
    )


def chart_panel(fig, width=6):

    return dbc.Col(

        html.Div(

            graph(fig),

            style={

                "backgroundColor": C["background"],

                "border": f"1px solid {C['border']}",

                "borderRadius": "12px",

                "overflow": "hidden"
            }
        ),

        xs=12,

        lg=width,

        className="mb-4"
    )


def chart_row(*figures):

    width = 12 if len(figures) == 1 else 6

    return dbc.Row([

        chart_panel(fig, width)

        for fig in figures
    ])


def section_title(title, description):

    return html.Div([

        html.H2(

            title,

            style={

                "fontWeight": "700",

                "color": C["white"]
            }
        ),

        html.P(

            description,

            style={"color": C["muted"]}
        ),

        html.Hr(

            style={"borderColor": C["border"]}
        )
    ])


def financial_table(df, columns=None):

    frame = df.copy()

    if columns is not None:

        frame = frame[columns]

    for col in frame.columns:

        if pd.api.types.is_datetime64_any_dtype(frame[col]):

            frame[col] = frame[col].dt.strftime("%Y-%m")

        elif pd.api.types.is_numeric_dtype(frame[col]):

            frame[col] = frame[col].round(4)

    return dash_table.DataTable(

        data=frame.to_dict("records"),

        columns=[

            {

                "name": col.replace("_", " ").title(),

                "id": col
            }

            for col in frame.columns
        ],

        page_size=15,

        sort_action="native",

        filter_action="native",

        export_format="csv",

        style_table={

            "overflowX": "auto"
        },

        style_header={

            "backgroundColor": C["panel"],

            "color": C["cyan"],

            "fontWeight": "bold",

            "border": f"1px solid {C['border']}"
        },

        style_cell={

            "backgroundColor": C["background"],

            "color": C["white"],

            "border": f"1px solid {C['border']}",

            "fontFamily": "Arial",

            "fontSize": 12,

            "padding": "10px",

            "minWidth": "110px",

            "textAlign": "right"
        },

        style_data_conditional=[

            {

                "if": {"row_index": "odd"},

                "backgroundColor": C["panel"]
            }
        ]
    )


# ============================================================
# 09. SIDEBAR NAVIGATION
# ============================================================

PAGES = [

    ("overview", "Executive Overview"),

    ("dre", "Income Statement"),

    ("balance", "Balance Sheet"),

    ("cashflow", "Cash Flow"),

    ("profitability", "Profitability"),

    ("workingcapital", "Working Capital"),

    ("customers", "Customer Analytics"),

    ("forecast", "Forecast 2026"),

    ("budget", "Annual Budget 2027"),

    ("scenarios", "Scenario Analysis"),

    ("sensitivity", "Sensitivity Analysis"),

    ("breakeven", "Break-Even Simulator"),

    ("capex", "CAPEX & Investments")
]

sidebar = html.Div([

    html.Div([

        html.H2(

            "FIA",

            style={

                "color": C["cyan"],

                "fontSize": "44px",

                "fontWeight": "900",

                "letterSpacing": "6px"
            }
        ),

        html.Div(

            "CONSULTING TECH",

            style={

                "fontSize": "12px",

                "letterSpacing": "3px"
            }
        ),

        html.P(

            "Financial Intelligence",

            style={

                "fontSize": "12px",

                "color": C["muted"],

                "marginTop": "15px"
            }
        )
    ]),

    html.Hr(),

    dbc.Nav([

        dbc.NavLink(

            label,

            href=f"/{path}",

            active="exact",

            style={

                "fontSize": "13px",

                "padding": "11px",

                "borderRadius": "6px"
            }
        )

        for path, label in PAGES

    ], vertical=True, pills=True),

    html.Hr(),

    html.Div(

        "FP&A | DATA SCIENCE | ANALYTICS",

        style={

            "fontSize": "10px",

            "color": C["muted"]
        }
    ),

    html.Div(

        "Synthetic Data Demonstration",

        style={

            "fontSize": "10px",

            "color": C["muted"],

            "marginTop": "8px"
        }
    )

], style={

    "backgroundColor": C["panel"],

    "padding": "24px 18px",

    "height": "100%",

    "minHeight": "100vh",

    "borderRight": f"1px solid {C['border']}"
})


# ============================================================
# 10. MAIN APPLICATION LAYOUT
# ============================================================

app.layout = html.Div([

    dcc.Location(

        id="url",

        refresh=False
    ),

    dbc.Row([

        dbc.Col(

            sidebar,

            xs=12,

            md=3,

            xl=2,

            className="p-0"
        ),

        dbc.Col([

            html.Div([

                html.Span(

                    "FIA CONSULTING TECH",

                    style={

                        "color": C["cyan"],

                        "fontWeight": "bold"
                    }
                ),

                html.Span(

                    " | Financial Planning & Analysis",

                    style={"color": C["muted"]}
                )

            ], className="mb-4"),

            dcc.Loading(

                html.Div(id="page-content"),

                color=C["cyan"]
            ),

            html.Hr(),

            html.Footer(

                "FIA Consulting Tech | "

                "Integrated FP&A Financial Model | "

                "Illustrative synthetic data",

                style={

                    "color": C["muted"],

                    "fontSize": "11px",

                    "paddingBottom": "20px"
                }
            )

        ], xs=12, md=9, xl=10, className="p-4")

    ], className="g-0")

], style={

    "backgroundColor": C["background"],

    "color": C["white"],

    "minHeight": "100vh",

    "fontFamily": "Arial"
})


# ============================================================
# 11. EXECUTIVE OVERVIEW
# ============================================================

def overview_page():

    revenue = budget["receita_liquida_brl"].sum()

    ebitda = budget["ebitda_brl"].sum()

    net_income = budget["lucro_liquido_brl"].sum()

    closing_cash = budget["caixa_brl"].iloc[-1]

    revenue_le = latest_estimate[
        "receita_liquida_brl"
    ].sum()

    revenue_growth = divide(
        revenue - revenue_le,
        revenue_le
    )

    return html.Div([

        section_title(

            "Executive Overview",

            "Integrated financial intelligence | FY2027 Budget"
        ),

        dbc.Row([

            dbc.Col(

                kpi_card(

                    "Net Revenue",

                    money(revenue),

                    f"Growth vs LE: {percentage(revenue_growth)}"
                ),

                xs=12, sm=6, xl=3,

                className="mb-4"
            ),

            dbc.Col(

                kpi_card(

                    "EBITDA",

                    money(ebitda),

                    f"Margin: {percentage(divide(ebitda, revenue))}",

                    C["green"]
                ),

                xs=12, sm=6, xl=3,

                className="mb-4"
            ),

            dbc.Col(

                kpi_card(

                    "Net Income",

                    money(net_income),

                    f"Margin: {percentage(divide(net_income, revenue))}",

                    C["blue"]
                ),

                xs=12, sm=6, xl=3,

                className="mb-4"
            ),

            dbc.Col(

                kpi_card(

                    "Closing Cash",

                    money(closing_cash),

                    "December 2027",

                    C["purple"]
                ),

                xs=12, sm=6, xl=3,

                className="mb-4"
            )
        ]),

        html.H5("Integrated Financial Timeline"),

        dcc.Checklist(

            id="overview-filter",

            options=[

                {"label": " Actual", "value": "ACT"},

                {"label": " Forecast", "value": "FCST"},

                {"label": " Budget", "value": "BUD"}
            ],

            value=["ACT", "FCST", "BUD"],

            inline=True,

            labelStyle={"marginRight": "25px"},

            className="mb-4"
        ),

        dbc.Row([

            dbc.Col(

                dcc.Graph(id="overview-revenue"),

                xs=12, lg=6
            ),

            dbc.Col(

                dcc.Graph(id="overview-ebitda"),

                xs=12, lg=6
            )
        ]),

        chart_row(

            integrated_chart(

                "caixa_brl",

                "Cash Position"
            ),

            integrated_chart(

                "free_cash_flow_brl",

                "Free Cash Flow"
            )
        )
    ])


@app.callback(

    Output("overview-revenue", "figure"),

    Output("overview-ebitda", "figure"),

    Input("overview-filter", "value")
)
def update_overview(selected):

    selected = selected or []

    frame = master.loc[
        master["cenario"].isin(selected)
    ]

    return (

        integrated_chart(

            "receita_liquida_brl",

            "Net Revenue | Integrated Timeline",

            df=frame
        ),

        integrated_chart(

            "ebitda_brl",

            "EBITDA | Integrated Timeline",

            df=frame
        )
    )


# ============================================================
# 12. INCOME STATEMENT PAGE
# ============================================================

def dre_page():

    totals = budget.sum(numeric_only=True)

    fig = go.Figure(

        go.Waterfall(

            x=[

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
            ],

            measure=[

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
            ],

            y=[

                totals["receita_bruta_brl"],

                -abs(totals["deducoes_brl"]),

                0,

                -abs(totals["cmv_brl"]),

                0,

                -abs(totals["opex_brl"]),

                0,

                -abs(totals["depreciacao_brl"]),

                0,

                -abs(totals["juros_brl"]),

                -abs(totals["ir_cs_brl"]),

                0
            ],

            increasing=dict(
                marker=dict(color=C["green"])
            ),

            decreasing=dict(
                marker=dict(color=C["red"])
            ),

            totals=dict(
                marker=dict(color=C["blue"])
            )
        )
    )

    return html.Div([

        section_title(

            "Income Statement",

            "Revenue, operating expenses and financial performance"
        ),

        chart_row(

            style_figure(

                fig,

                "Income Statement Waterfall | FY2027"
            )
        ),

        chart_row(

            multi_line(

                master,

                [

                    "receita_liquida_brl",

                    "lucro_bruto_brl",

                    "ebitda_brl",

                    "lucro_liquido_brl"
                ],

                [

                    "Revenue",

                    "Gross Profit",

                    "EBITDA",

                    "Net Income"
                ],

                "Profit and Loss Evolution"
            ),

            multi_line(

                master,

                [

                    "cmv_brl",

                    "opex_brl",

                    "depreciacao_brl"
                ],

                ["COGS", "OPEX", "Depreciation"],

                "Operating Cost Structure"
            )
        ),

        financial_table(

            master,

            [

                "mes",

                "cenario",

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
        )
    ])


# ============================================================
# 13. BALANCE SHEET PAGE
# ============================================================

def balance_page():

    closing = budget.iloc[-1]

    return html.Div([

        section_title(

            "Balance Sheet",

            "Assets, liabilities and capital structure"
        ),

        chart_row(

            multi_line(

                master,

                [

                    "ativo_brl",

                    "total_liabilities_brl",

                    "patrimonio_liquido_brl"
                ],

                ["Assets", "Liabilities", "Equity"],

                "Balance Sheet Evolution"
            ),

            donut_chart(

                [

                    "Cash",

                    "Receivables",

                    "Inventory",

                    "Fixed Assets"
                ],

                [

                    closing["caixa_brl"],

                    closing["recebiveis_brl"],

                    closing["estoque_brl"],

                    closing["imobilizado_liquido_brl"]
                ],

                "Asset Composition | December 2027"
            )
        ),

        chart_row(

            multi_line(

                master,

                ["divida_brl", "net_debt_brl"],

                ["Financial Debt", "Net Debt"],

                "Financial Debt and Net Debt"
            ),

            multi_line(

                master,

                ["equity_ratio", "debt_to_equity"],

                ["Equity Ratio", "Debt to Equity"],

                "Capital Structure",

                "PERCENT"
            )
        ),

        financial_table(

            master,

            [

                "mes",

                "cenario",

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
        )
    ])


# ============================================================
# 14. CASH FLOW PAGE
# ============================================================

def cashflow_page():

    return html.Div([

        section_title(

            "Cash Flow & Treasury",

            "Liquidity, cash generation and financing activities"
        ),

        chart_row(

            integrated_chart(

                "caixa_brl",

                "Integrated Cash Position"
            ),

            multi_line(

                master,

                [

                    "fco_brl",

                    "fci_brl",

                    "financing_cash_flow_brl"
                ],

                [

                    "Operating",

                    "Investing",

                    "Financing"
                ],

                "Cash Flow Activities"
            )
        ),

        chart_row(

            multi_line(

                master,

                [

                    "fco_brl",

                    "free_cash_flow_brl"
                ],

                ["Operating Cash Flow", "Free Cash Flow"],

                "Cash Generation"
            ),

            multi_line(

                master,

                [

                    "cash_conversion_ratio",

                    "free_cash_flow_margin"
                ],

                ["CFO / EBITDA", "FCF Margin"],

                "Cash Conversion Efficiency",

                "PERCENT"
            )
        ),

        financial_table(

            master,

            [

                "mes",

                "cenario",

                "caixa_inicial_brl",

                "fco_brl",

                "fci_brl",

                "financing_cash_flow_brl",

                "free_cash_flow_brl",

                "caixa_final_brl"
            ]
        )
    ])


# ============================================================
# 15. PROFITABILITY PAGE
# ============================================================

def profitability_page():

    return html.Div([

        section_title(

            "Profitability & Financial KPIs",

            "Margins, returns and operating efficiency"
        ),

        chart_row(

            multi_line(

                master,

                [

                    "gross_margin",

                    "ebitda_margin",

                    "ebit_margin",

                    "margem_liquida"
                ],

                [

                    "Gross Margin",

                    "EBITDA Margin",

                    "EBIT Margin",

                    "Net Margin"
                ],

                "Profitability Margins",

                "PERCENT"
            ),

            multi_line(

                master,

                ["roe", "roa"],

                ["ROE", "ROA"],

                "Return on Equity and Assets | Monthly",

                "PERCENT"
            )
        ),

        chart_row(

            integrated_chart(

                "asset_turnover",

                "Asset Turnover | Monthly",

                "RATIO"
            ),

            integrated_chart(

                "interest_coverage",

                "Interest Coverage",

                "RATIO"
            )
        )
    ])


# ============================================================
# 16. WORKING CAPITAL PAGE
# ============================================================

def workingcapital_page():

    return html.Div([

        section_title(

            "Working Capital Management",

            "Receivables, inventory, payables and cash conversion"
        ),

        chart_row(

            multi_line(

                master,

                [

                    "recebiveis_brl",

                    "estoque_brl",

                    "fornecedores_brl"
                ],

                ["Receivables", "Inventory", "Payables"],

                "Working Capital Components"
            ),

            integrated_chart(

                "working_capital_brl",

                "Net Operating Working Capital"
            )
        ),

        chart_row(

            multi_line(

                master,

                ["dso", "dio", "dpo"],

                ["DSO", "DIO", "DPO"],

                "Working Capital Days",

                "COUNT"
            ),

            integrated_chart(

                "cash_conversion_cycle",

                "Cash Conversion Cycle",

                "COUNT"
            )
        )
    ])


# ============================================================
# 17. CUSTOMER ANALYTICS PAGE
# ============================================================

def customers_page():

    return html.Div([

        section_title(

            "Customer & Marketing Analytics",

            "Customer economics and marketing performance"
        ),

        chart_row(

            integrated_chart(

                "clientes_finais",

                "Active Customer Base",

                "COUNT"
            ),

            multi_line(

                master,

                ["novos", "perdidos"],

                ["New Customers", "Lost Customers"],

                "Customer Acquisition and Loss",

                "COUNT"
            )
        ),

        chart_row(

            integrated_chart(

                "cac_brl",

                "Customer Acquisition Cost"
            ),

            integrated_chart(

                "ltv_receita_brl",

                "Revenue-Based Lifetime Value"
            )
        ),

        chart_row(

            integrated_chart(

                "ltv_to_cac",

                "LTV / CAC",

                "RATIO"
            ),

            integrated_chart(

                "churn",

                "Customer Churn",

                "PERCENT"
            )
        ),

        chart_row(

            integrated_chart(

                "roas",

                "Return on Advertising Spend",

                "RATIO"
            ),

            integrated_chart(

                "roi",

                "Campaign Return on Investment",

                "PERCENT"
            )
        )
    ])


# ============================================================
# 18. FORECAST PAGE
# ============================================================

def forecast_page():

    frame = master.loc[
        master["cenario"].isin(["ACT", "FCST"])
    ]

    return html.Div([

        section_title(

            "Forecast 2026",

            "Historical actuals and Q4 predictive forecast"
        ),

        chart_row(

            integrated_chart(

                "receita_liquida_brl",

                "Revenue Forecast",

                df=frame
            ),

            integrated_chart(

                "ebitda_brl",

                "EBITDA Forecast",

                df=frame
            )
        ),

        chart_row(

            integrated_chart(

                "lucro_liquido_brl",

                "Net Income Forecast",

                df=frame
            ),

            integrated_chart(

                "caixa_brl",

                "Cash Position Forecast",

                df=frame
            )
        ),

        financial_table(

            forecast,

            [

                "mes",

                "cenario",

                "receita_liquida_brl",

                "ebitda_brl",

                "lucro_liquido_brl",

                "caixa_brl",

                "free_cash_flow_brl"
            ]
        )
    ])


# ============================================================
# 19. BUDGET PAGE
# ============================================================

def budget_page():

    return html.Div([

        section_title(

            "Annual Budget 2027",

            "FY2027 Budget versus FY2026 Latest Estimate"
        ),

        chart_row(

            budget_comparison(

                "receita_liquida_brl",

                "Revenue | Budget vs LE"
            ),

            budget_comparison(

                "ebitda_brl",

                "EBITDA | Budget vs LE"
            )
        ),

        chart_row(

            budget_comparison(

                "lucro_liquido_brl",

                "Net Income | Budget vs LE"
            ),

            budget_comparison(

                "opex_brl",

                "OPEX | Budget vs LE"
            )
        ),

        chart_row(

            budget_comparison(

                "capex_brl",

                "CAPEX | Budget vs LE"
            ),

            budget_comparison(

                "caixa_brl",

                "Closing Cash | Budget vs LE"
            )
        ),

        financial_table(

            budget,

            [

                "mes",

                "receita_liquida_brl",

                "ebitda_brl",

                "lucro_liquido_brl",

                "capex_brl",

                "free_cash_flow_brl",

                "caixa_brl"
            ]
        )
    ])


# ============================================================
# 20. SCENARIO ANALYSIS PAGE
# ============================================================

def scenarios_page():

    return html.Div([

        section_title(

            "Scenario Analysis",

            "Integrated Worst, Base and Best Case simulations"
        ),

        dcc.Checklist(

            id="scenario-selection",

            options=[

                {"label": f" {s}", "value": s}

                for s in SCENARIOS
            ],

            value=SCENARIOS,

            inline=True,

            labelStyle={"marginRight": "25px"},

            className="mb-4"
        ),

        dbc.Row([

            dbc.Col(

                dcc.Graph(id="scenario-revenue"),

                xs=12, lg=6
            ),

            dbc.Col(

                dcc.Graph(id="scenario-ebitda"),

                xs=12, lg=6
            ),

            dbc.Col(

                dcc.Graph(id="scenario-cash"),

                xs=12, lg=6
            ),

            dbc.Col(

                dcc.Graph(id="scenario-fcf"),

                xs=12, lg=6
            )
        ]),

        financial_table(

            annual_scenarios,

            [

                "Scenario",

                "receita_liquida_brl",

                "ebitda_brl",

                "lucro_liquido_brl",

                "caixa_brl",

                "minimum_cash_brl",

                "free_cash_flow_brl"
            ]
        )
    ])


@app.callback(

    Output("scenario-revenue", "figure"),

    Output("scenario-ebitda", "figure"),

    Output("scenario-cash", "figure"),

    Output("scenario-fcf", "figure"),

    Input("scenario-selection", "value")
)
def update_scenarios(selected):

    selected = selected or []

    return (

        scenario_chart(

            "receita_liquida_brl",

            "Scenario Revenue",

            selected=selected
        ),

        scenario_chart(

            "ebitda_brl",

            "Scenario EBITDA",

            selected=selected
        ),

        scenario_chart(

            "caixa_brl",

            "Scenario Cash Position",

            selected=selected
        ),

        scenario_chart(

            "free_cash_flow_brl",

            "Scenario Free Cash Flow",

            selected=selected
        )
    )


# ============================================================
# 21. SENSITIVITY ANALYSIS PAGE
# ============================================================

def tornado_chart():

    frame = tornado.loc[
        tornado["Metric"].eq("ebitda_brl")
    ].sort_values("Maximum_Absolute_Impact_BRL")

    fig = go.Figure()

    fig.add_bar(

        y=frame["Driver"],

        x=frame["Low_Shock_Impact_BRL"],

        orientation="h",

        name="Lower Shock",

        marker_color=C["cyan"]
    )

    fig.add_bar(

        y=frame["Driver"],

        x=frame["High_Shock_Impact_BRL"],

        orientation="h",

        name="Upper Shock",

        marker_color=C["orange"]
    )

    fig.update_layout(barmode="group")

    fig = style_figure(

        fig,

        "Tornado Analysis | EBITDA",

        "NONE"
    )

    fig.update_xaxes(

        tickprefix="R$ ",

        tickformat="~s"
    )

    return fig


def stress_chart():

    fig = go.Figure()

    for i, (name, frame) in enumerate(

        stress.groupby("Stress_Test")
    ):

        frame = frame.sort_values("mes")

        fig.add_trace(

            go.Scatter(

                x=frame["mes"],

                y=frame["caixa_brl"],

                name=name,

                mode="lines+markers",

                line=dict(

                    color=PALETTE[i % len(PALETTE)],

                    width=3
                )
            )
        )

    fig.add_hline(

        y=0,

        line_color=C["red"],

        line_dash="dash"
    )

    return style_figure(

        fig,

        "Liquidity Stress Test"
    )


def sensitivity_page():

    return html.Div([

        section_title(

            "Sensitivity & Stress Testing",

            "Financial response to changes in business drivers"
        ),

        chart_row(

            tornado_chart()
        ),

        chart_row(

            heatmap_chart(

                price_volume,

                "Volume_Shock",

                "Ticket_Shock",

                "EBITDA_BRL",

                "Price and Volume Sensitivity | EBITDA"
            ),

            heatmap_chart(

                working_capital,

                "DSO_Shock",

                "DPO_Shock",

                "Closing_Cash_BRL",

                "Working Capital Sensitivity | Cash"
            )
        ),

        chart_row(

            surface_chart()
        ),

        chart_row(

            stress_chart()
        )
    ])


# ============================================================
# 22. BREAK-EVEN SIMULATOR
# ============================================================

def get_break_even_row(scenario, level):

    frame = break_even.loc[

        break_even["Scenario"].eq(scenario)

        &

        break_even["Break_Even_Type"].eq(level)
    ]

    if len(frame) != 1:

        raise ValueError(

            f"Invalid break-even selection: {scenario} / {level}"
        )

    return frame.iloc[0]


def slider_control(title, component_id, minimum, maximum):

    return html.Div([

        html.Label(

            title,

            style={

                "color": C["white"],

                "fontWeight": "bold"
            }
        ),

        dcc.Slider(

            id=component_id,

            min=minimum,

            max=maximum,

            step=1,

            value=0,

            marks={

                minimum: f"{minimum}%",

                0: "0%",

                maximum: f"+{maximum}%"
            },

            tooltip={

                "placement": "bottom",

                "always_visible": True
            }
        )

    ], className="mb-5")


def breakeven_page():

    return html.Div([

        section_title(

            "Break-Even Simulator",

            "Interactive cost-volume-profit analysis"
        ),

        dbc.Row([

            dbc.Col([

                html.Label("Business Scenario"),

                dcc.Dropdown(

                    id="be-scenario",

                    options=SCENARIOS,

                    value="Base Case",

                    clearable=False,

                    style={"color": "#000000"}
                )

            ], xs=12, md=6, className="mb-4"),

            dbc.Col([

                html.Label("Profitability Level"),

                dcc.Dropdown(

                    id="be-level",

                    options=["EBITDA", "EBIT", "EBT"],

                    value="EBIT",

                    clearable=False,

                    style={"color": "#000000"}
                )

            ], xs=12, md=6, className="mb-4")
        ]),

        dbc.Row([

            dbc.Col([

                html.Div([

                    html.H5("Simulation Controls"),

                    html.Hr(),

                    slider_control(

                        "Average Ticket Adjustment",

                        "be-price",

                        -40,

                        40
                    ),

                    slider_control(

                        "Variable Cost Adjustment",

                        "be-variable",

                        -40,

                        40
                    ),

                    slider_control(

                        "Fixed Cost Adjustment",

                        "be-fixed",

                        -40,

                        40
                    ),

                    slider_control(

                        "Planned Sales Volume Adjustment",

                        "be-volume",

                        -50,

                        50
                    )

                ], style=CARD_STYLE)

            ], xs=12, lg=3, className="mb-4"),

            dbc.Col([

                html.Div(id="be-kpi-container"),

                dcc.Graph(id="be-intersection"),

                dcc.Graph(id="be-profit-zero")

            ], xs=12, lg=9)
        ]),

        html.P(

            "This simulator assumes constant unit price, "

            "constant variable cost per order and fixed costs "

            "within the modeled activity range. It is a "

            "cost-volume-profit simulation, not a full "

            "three-statement financial recalculation.",

            style={

                "fontSize": "12px",

                "color": C["muted"]
            }
        )
    ])


# ============================================================
# 23. LIVE BREAK-EVEN CALLBACK
# ============================================================

@app.callback(

    Output("be-kpi-container", "children"),

    Output("be-intersection", "figure"),

    Output("be-profit-zero", "figure"),

    Input("be-scenario", "value"),

    Input("be-level", "value"),

    Input("be-price", "value"),

    Input("be-variable", "value"),

    Input("be-fixed", "value"),

    Input("be-volume", "value")
)
def update_break_even(

    scenario,

    level,

    price_shock,

    variable_shock,

    fixed_shock,

    volume_shock
):

    row = get_break_even_row(

        scenario,

        level
    )

    price = float(

        row["Average_Ticket_BRL"]

    ) * (1 + price_shock / 100)

    variable = float(

        row["Variable_Cost_Per_Order_BRL"]

    ) * (1 + variable_shock / 100)

    fixed = float(

        row["Fixed_Cost_BRL"]

    ) * (1 + fixed_shock / 100)

    planned_orders = max(

        0,

        round(

            float(row["Sales_Orders"])

            * (1 + volume_shock / 100)
        )
    )

    contribution = price - variable

    valid = (

        contribution > 0

        and price > 0

        and fixed >= 0
    )

    if valid:

        exact_orders = fixed / contribution

        minimum_orders = math.ceil(exact_orders)

        be_revenue = exact_orders * price

        safety_margin = divide(

            planned_orders - exact_orders,

            planned_orders
        )

    else:

        exact_orders = np.nan

        minimum_orders = np.nan

        be_revenue = np.nan

        safety_margin = np.nan

    planned_profit = (

        planned_orders * contribution - fixed
    )

    maximum = max(

        planned_orders * 1.25,

        exact_orders * 1.5 if valid else 0,

        1
    )

    quantity = np.linspace(

        0,

        maximum,

        600
    )

    revenue = quantity * price

    total_cost = fixed + quantity * variable

    profit = revenue - total_cost

    cards = dbc.Row([

        dbc.Col(

            kpi_card(

                "Break-Even Orders",

                number(minimum_orders),

                "Minimum whole orders"
            ),

            xs=12, md=6, xl=3,

            className="mb-3"
        ),

        dbc.Col(

            kpi_card(

                "Break-Even Revenue",

                money(be_revenue),

                f"{level} = R$ 0"
            ),

            xs=12, md=6, xl=3,

            className="mb-3"
        ),

        dbc.Col(

            kpi_card(

                "Margin of Safety",

                percentage(safety_margin),

                "Relative to planned orders",

                C["green"] if safety_margin >= 0 else C["red"]
            ),

            xs=12, md=6, xl=3,

            className="mb-3"
        ),

        dbc.Col(

            kpi_card(

                f"Planned {level}",

                money(planned_profit),

                f"{planned_orders:,} orders",

                C["green"] if planned_profit >= 0 else C["red"]
            ),

            xs=12, md=6, xl=3,

            className="mb-3"
        )
    ])

    # --------------------------------------------------------
    # Classic revenue and total cost intersection
    # --------------------------------------------------------

    fig1 = go.Figure()

    fig1.add_trace(

        go.Scatter(

            x=quantity,

            y=revenue,

            name="Total Revenue",

            line=dict(

                color=C["green"],

                width=4
            )
        )
    )

    fig1.add_trace(

        go.Scatter(

            x=quantity,

            y=total_cost,

            name="Total Costs",

            line=dict(

                color=C["red"],

                width=4
            )
        )
    )

    fig1.add_hline(

        y=fixed,

        line_dash="dash",

        line_color=C["orange"],

        annotation_text="Fixed Costs"
    )

    fig1.add_vline(

        x=planned_orders,

        line_color=C["blue"],

        line_dash="dash",

        annotation_text="Planned Orders"
    )

    if valid:

        fig1.add_trace(

            go.Scatter(

                x=[exact_orders],

                y=[be_revenue],

                mode="markers",

                name="Break-Even Point",

                marker=dict(

                    size=16,

                    color=C["cyan"],

                    symbol="diamond",

                    line=dict(

                        color=C["white"],

                        width=2
                    )
                )
            )
        )

        fig1.add_vline(

            x=exact_orders,

            line_color=C["cyan"],

            line_dash="dot"
        )

        fig1.add_hline(

            y=be_revenue,

            line_color=C["cyan"],

            line_dash="dot"
        )

        fig1.add_annotation(

            x=exact_orders,

            y=be_revenue,

            text=(

                f"BREAK-EVEN<br>"

                f"{exact_orders:,.2f} exact orders<br>"

                f"{minimum_orders:,} whole orders<br>"

                f"R$ {be_revenue:,.2f}"
            ),

            showarrow=True,

            arrowcolor=C["cyan"],

            ax=90,

            ay=-90,

            bgcolor=C["panel"],

            bordercolor=C["cyan"],

            borderpad=10
        )

        fig1.add_vrect(

            x0=0,

            x1=exact_orders,

            fillcolor=C["red"],

            opacity=0.08,

            line_width=0,

            layer="below"
        )

        fig1.add_vrect(

            x0=exact_orders,

            x1=maximum,

            fillcolor=C["green"],

            opacity=0.08,

            line_width=0,

            layer="below"
        )

    else:

        fig1.add_annotation(

            x=0.5,

            y=0.9,

            xref="paper",

            yref="paper",

            text="No feasible break-even under these assumptions",

            showarrow=False,

            font=dict(color=C["red"], size=16)
        )

    fig1 = style_figure(

        fig1,

        f"{level} Break-Even | Revenue vs Total Costs"
    )

    fig1.update_layout(height=520)

    fig1.update_xaxes(

        title="Sales Orders",

        tickformat=",.0f"
    )

    # --------------------------------------------------------
    # Profit crossing the zero axis
    # --------------------------------------------------------

    fig2 = go.Figure()

    fig2.add_trace(

        go.Scatter(

            x=quantity,

            y=np.where(profit <= 0, profit, np.nan),

            name="Loss Zone",

            line=dict(color=C["red"], width=3),

            fill="tozeroy"
        )
    )

    fig2.add_trace(

        go.Scatter(

            x=quantity,

            y=np.where(profit >= 0, profit, np.nan),

            name="Profit Zone",

            line=dict(color=C["green"], width=3),

            fill="tozeroy"
        )
    )

    fig2.add_hline(

        y=0,

        line_color=C["white"],

        line_width=2
    )

    if valid:

        fig2.add_trace(

            go.Scatter(

                x=[exact_orders],

                y=[0],

                mode="markers+text",

                name="Zero Profit",

                text=[f"{exact_orders:,.2f} orders"],

                textposition="top center",

                marker=dict(

                    size=15,

                    color=C["cyan"],

                    symbol="diamond"
                )
            )
        )

    fig2 = style_figure(

        fig2,

        f"{level} | Profit Crossing Zero"
    )

    fig2.update_xaxes(

        title="Sales Orders",

        tickformat=",.0f"
    )

    return cards, fig1, fig2


# ============================================================
# 24. CAPEX PAGE
# ============================================================

def capex_page():

    fig = go.Figure()

    categories = [

        ("maintenance_capex_brl", "Maintenance"),

        ("technology_capex_brl", "Technology"),

        ("growth_capex_brl", "Growth")
    ]

    for i, (metric, label) in enumerate(categories):

        fig.add_bar(

            x=budget["mes"],

            y=budget[metric],

            name=label,

            marker_color=PALETTE[i]
        )

    fig.update_layout(barmode="stack")

    return html.Div([

        section_title(

            "CAPEX & Investment Planning",

            "Project-based capital expenditure and fixed assets"
        ),

        chart_row(

            style_figure(

                fig,

                "Project-Based CAPEX | Budget 2027"
            ),

            donut_chart(

                ["Maintenance", "Technology", "Growth"],

                [

                    budget["maintenance_capex_brl"].sum(),

                    budget["technology_capex_brl"].sum(),

                    budget["growth_capex_brl"].sum()
                ],

                "Capital Investment Allocation"
            )
        ),

        chart_row(

            multi_line(

                master,

                ["capex_brl", "depreciacao_brl"],

                ["CAPEX", "Depreciation"],

                "CAPEX and Depreciation"
            ),

            integrated_chart(

                "imobilizado_liquido_brl",

                "Net Fixed Assets"
            )
        ),

        chart_row(

            integrated_chart(

                "capex_to_revenue",

                "Capital Investment Intensity",

                "PERCENT"
            )
        ),

        financial_table(

            budget,

            [

                "mes",

                "maintenance_capex_brl",

                "technology_capex_brl",

                "growth_capex_brl",

                "capex_brl",

                "depreciacao_brl",

                "imobilizado_liquido_brl"
            ]
        )
    ])


# ============================================================
# 25. PAGE ROUTING
# ============================================================

PAGE_FUNCTIONS = {

    "/": overview_page,

    "/overview": overview_page,

    "/dre": dre_page,

    "/balance": balance_page,

    "/cashflow": cashflow_page,

    "/profitability": profitability_page,

    "/workingcapital": workingcapital_page,

    "/customers": customers_page,

    "/forecast": forecast_page,

    "/budget": budget_page,

    "/scenarios": scenarios_page,

    "/sensitivity": sensitivity_page,

    "/breakeven": breakeven_page,

    "/capex": capex_page
}


@app.callback(

    Output("page-content", "children"),

    Input("url", "pathname")
)
def render_page(pathname):

    builder = PAGE_FUNCTIONS.get(pathname)

    if builder is None:

        return html.Div([

            html.H2("404 | Page Not Found"),

            dbc.Button(

                "Return to Overview",

                href="/overview",

                color="primary"
            )
        ])

    try:

        return builder()

    except Exception as error:

        print(

            f"[PAGE ERROR] {pathname}: {error}"
        )

        return dbc.Alert([

            html.H4("Page generation error"),

            html.P(str(error)),

            html.P(

                "Check the source dataset and column names."
            )

        ], color="danger")


# ============================================================
# 26. APPLICATION VALIDATION
# ============================================================

print("\n" + "=" * 90)

print("MODULE 13 - APPLICATION VALIDATION")

print("=" * 90)

page_results = []

for path, builder in PAGE_FUNCTIONS.items():

    if path == "/":

        continue

    try:

        builder()

        status = "PASS"

        error_message = ""

    except Exception as error:

        status = "FAIL"

        error_message = str(error)

    page_results.append({

        "Page": path,

        "Status": status,

        "Error": error_message
    })

    print(f"[{status}] {path}")


# Test all nine default break-even configurations.

for scenario in SCENARIOS:

    for level in ["EBITDA", "EBIT", "EBT"]:

        try:

            update_break_even(

                scenario,

                level,

                0,

                0,

                0,

                0
            )

            status = "PASS"

            error_message = ""

        except Exception as error:

            status = "FAIL"

            error_message = str(error)

        page_results.append({

            "Page": f"Break-Even: {scenario} / {level}",

            "Status": status,

            "Error": error_message
        })


validation = pd.DataFrame(page_results)

validation_dir = OUTPUT_DIR / "VALIDATION"

validation_dir.mkdir(

    parents=True,

    exist_ok=True
)

validation.to_excel(

    validation_dir / "13_Dash_Application_Validation.xlsx",

    index=False
)

print("\n", validation.to_string(index=False))

print("\nIntegrated financial months:", len(master))

print("Application pages:", len(PAGES))

print("Validation failures:", validation["Status"].eq("FAIL").sum())

print("Original financial inputs modified: 0")

print("External financial API calls: 0")


# ============================================================
# 27. START LOCAL WEB SERVER
# ============================================================

if __name__ == "__main__":

    print("\n" + "=" * 90)

    print("FIA FINANCIAL INTELLIGENCE PLATFORM")

    print("LOCAL WEB SERVER")

    print("APPLICATION URL:", APP_URL)

    print("=" * 90)

    if validation["Status"].eq("FAIL").any():

        print(

            "WARNING: Some application components "

            "require review. The server will still start."
        )

    else:

        print("SUCCESS: APPLICATION COMPONENTS VALIDATED.")

    if OPEN_BROWSER:

        threading.Timer(

            2.0,

            lambda: webbrowser.get(r'C:\Program Files\Google\Chrome\Application\chrome.exe %s').open(APP_URL)

        ).start()

    app.run(

        host=HOST,

        port=PORT,

        debug=False,

        use_reloader=False
    )

# ============================================================
# END OF MODULE 13
# FIA CONSULTING TECH
# ============================================================