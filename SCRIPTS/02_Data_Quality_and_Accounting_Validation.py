# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 03:55:31 2026

@author: maxin
"""
# ============================================================
# FIA CONSULTING TECH
# FP&A FINANCIAL MODEL
# MODULE 02 - DATA QUALITY AND ACCOUNTING VALIDATION
# ============================================================

from pathlib import Path
from datetime import datetime
import time
import pandas as pd
import numpy as np

start_time = time.perf_counter()

# ============================================================
# 1. CONFIGURACAO DO AMBIENTE
# ============================================================

pd.set_option("display.max_columns", None)
pd.set_option("display.max_rows", 150)
pd.set_option("display.width", 180)

pd.options.display.float_format = "{:,.2f}".format

BASE_DIR = Path(__file__).resolve().parent.parent

INPUT_DIR = BASE_DIR / "INPUT"
OUTPUT_DIR = BASE_DIR / "OUTPUT"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"

VALIDATION_DIR.mkdir(parents=True, exist_ok=True)

# Tolerancia monetaria para diferencas de arredondamento
TOLERANCE = 0.01

print("=" * 80)
print("FIA CONSULTING TECH")
print("FP&A FINANCIAL MODEL")
print("MODULE 02 - DATA QUALITY AND ACCOUNTING VALIDATION")
print("=" * 80)

# ============================================================
# 2. IMPORTACAO DAS BASES
# ============================================================

datasets = {}

for file in sorted(INPUT_DIR.glob("*.xlsx")):

    if file.name.startswith("~$"):
        continue

    df = pd.read_excel(
        file,
        sheet_name="Dados",
        engine="openpyxl"
    )

    # Padronizacao das datas para fechamento mensal

    if "mes" in df.columns:

        df["mes"] = (
            pd.to_datetime(df["mes"], errors="raise")
            .dt.to_period("M")
            .dt.to_timestamp("M")
        )

        df = df.sort_values("mes").reset_index(drop=True)

    datasets[file.stem] = df

    print(f"[LOADED] {file.name}")

# ============================================================
# 3. IDENTIFICACAO DAS BASES
# ============================================================

calendar = datasets["02_Calendario"]
accounts = datasets["03_Plano_de_Contas"]
ledger = datasets["04_Contabilidade"]

sales = datasets["05_Vendas"]
customers = datasets["06_Clientes"]
marketing = datasets["07_Marketing"]
costs = datasets["08_Custos"]
opex = datasets["09_Despesas_Operacionais"]

treasury = datasets["10_Tesouraria"]
fixed_assets = datasets["11_Ativo_Imobilizado"]
receivables = datasets["12_Contas_a_Receber"]
payables = datasets["13_Contas_a_Pagar"]
inventory = datasets["14_Estoques"]
investments = datasets["15_Investimentos"]
debt = datasets["16_Endividamento"]
taxes = datasets["17_Tributos"]

dre = datasets["18_DRE"]
bp = datasets["19_Balanco_Patrimonial"]
dfc = datasets["20_DFC"]
kpis = datasets["21_Indicadores"]

reference_validation = datasets["22_Validacao_Contabil"]

# ============================================================
# 4. ESTRUTURA DOS REGISTROS DE VALIDACAO
# ============================================================

validation_results = []

# ============================================================
# 5. FUNCAO GENERICA DE VALIDACAO
# ============================================================

def validate(
    control_id,
    control_name,
    source,
    dates,
    calculated,
    reported,
    tolerance=TOLERANCE,
    failure_status="FAIL"
):

    calculated = np.asarray(calculated, dtype=float)
    reported = np.asarray(reported, dtype=float)

    if len(calculated) != len(reported):
        raise ValueError(
            f"Incompatible lengths: {control_id}"
        )

    if len(dates) != len(calculated):
        raise ValueError(
            f"Incompatible date length: {control_id}"
        )

    differences = calculated - reported

    for i in range(len(differences)):

        valid = (
            np.isfinite(calculated[i])
            and np.isfinite(reported[i])
            and abs(differences[i]) <= tolerance + 1e-9
        )

        validation_results.append({

            "Control_ID": control_id,
            "Control_Name": control_name,
            "Source": source,
            "Month": dates[i],
            "Calculated_Value": calculated[i],
            "Reported_Value": reported[i],
            "Difference": differences[i],
            "Tolerance": tolerance,
            "Status": "PASS" if valid else failure_status

        })

# ============================================================
# 6. VALIDACAO TEMPORAL
# ============================================================

historical_dates = pd.date_range(
    start="2023-10-01",
    periods=36,
    freq="ME"
)

planning_dates = pd.date_range(
    start="2023-10-01",
    periods=51,
    freq="ME"
)

opening_date = pd.Timestamp("2023-09-30")

historical_files = [

    "05_Vendas",
    "06_Clientes",
    "07_Marketing",
    "08_Custos",
    "09_Despesas_Operacionais",
    "10_Tesouraria",
    "11_Ativo_Imobilizado",
    "12_Contas_a_Receber",
    "13_Contas_a_Pagar",
    "14_Estoques",
    "15_Investimentos",
    "16_Endividamento",
    "17_Tributos",
    "18_DRE",
    "20_DFC",
    "21_Indicadores",
    "22_Validacao_Contabil"

]

def validate_calendar(control_id, source, actual, expected):

    actual = pd.DatetimeIndex(actual)
    expected = pd.DatetimeIndex(expected)

    valid = (
        len(actual) == len(expected)
        and actual.is_unique
        and actual.equals(expected)
    )

    validation_results.append({

        "Control_ID": control_id,
        "Control_Name": "Calendar Integrity",
        "Source": source,
        "Month": pd.NaT,
        "Calculated_Value": len(actual),
        "Reported_Value": len(expected),
        "Difference": len(actual) - len(expected),
        "Tolerance": 0,
        "Status": "PASS" if valid else "FAIL"

    })

for file_name in historical_files:

    validate_calendar(
        "V01",
        file_name,
        datasets[file_name]["mes"],
        historical_dates
    )

validate_calendar(
    "V02",
    "02_Calendario",
    calendar["mes"],
    planning_dates
)

validate_calendar(
    "V02",
    "19_Balanco_Patrimonial",
    bp["mes"],
    historical_dates.insert(0, opening_date)
)

# ============================================================
# 7. VALIDACAO OPERACIONAL
# ============================================================

# V03 - Receita liquida

validate(
    "V03", "Net Revenue", "Sales",
    sales["mes"].tolist(),
    sales["receita_bruta_brl"] - sales["deducoes_brl"],
    sales["receita_liquida_brl"]
)

# V04 - Movimentacao de clientes

validate(
    "V04", "Customer Rollforward", "Customers",
    customers["mes"].tolist(),
    customers["clientes_iniciais"]
    + customers["novos"]
    - customers["perdidos"],
    customers["clientes_finais"],
    tolerance=0
)

# V05 - Tesouraria

validate(
    "V05", "Cash Rollforward", "Treasury",
    treasury["mes"].tolist(),
    treasury["caixa_inicial_brl"]
    + treasury["recebimentos_brl"]
    - treasury["pagamentos_brl"],
    treasury["caixa_final_brl"]
)

# V06 - Imobilizado

validate(
    "V06", "Fixed Assets Rollforward", "Fixed Assets",
    fixed_assets["mes"].tolist(),
    fixed_assets["imobilizado_inicial_brl"]
    + fixed_assets["capex_brl"]
    - fixed_assets["depreciacao_brl"],
    fixed_assets["imobilizado_final_brl"]
)

# V07 - Contas a receber

validate(
    "V07", "Receivables Rollforward", "Receivables",
    receivables["mes"].tolist(),
    receivables["saldo_inicial_brl"]
    + receivables["vendas_liquidas_brl"]
    - receivables["recebimentos_brl"],
    receivables["saldo_final_brl"]
)

# V08 - Contas a pagar

validate(
    "V08", "Payables Rollforward", "Payables",
    payables["mes"].tolist(),
    payables["saldo_inicial_brl"]
    + payables["compras_brl"]
    - payables["pagamentos_brl"],
    payables["saldo_final_brl"]
)

# V09 - Estoques

validate(
    "V09", "Inventory Rollforward", "Inventory",
    inventory["mes"].tolist(),
    inventory["estoque_inicial_brl"]
    + inventory["compras_brl"]
    - inventory["cmv_brl"],
    inventory["estoque_final_brl"]
)

# V10 - Investimentos

validate(
    "V10", "Investment Net Gain", "Investments",
    investments["mes"].tolist(),
    investments["retorno_bruto_estimado_brl"]
    - investments["investimento_campanha_brl"],
    investments["ganho_liquido_brl"]
)

# V11 - Endividamento

validate(
    "V11", "Debt Rollforward", "Debt",
    debt["mes"].tolist(),
    debt["saldo_inicial_brl"]
    + debt["captacao_brl"]
    - debt["amortizacao_brl"],
    debt["saldo_final_brl"]
)

# ============================================================
# 8. VALIDACAO DA DRE
# ============================================================

validate(
    "V12", "Gross Profit", "DRE",
    dre["mes"].tolist(),
    dre["receita_liquida_brl"] - dre["cmv_brl"],
    dre["lucro_bruto_brl"]
)

validate(
    "V13", "EBITDA", "DRE",
    dre["lucro_bruto_brl"].index.map(
        lambda i: dre.loc[i, "mes"]
    ).tolist(),
    dre["lucro_bruto_brl"] - dre["opex_brl"],
    dre["ebitda_brl"]
)

validate(
    "V14", "EBIT", "DRE",
    dre["mes"].tolist(),
    dre["ebitda_brl"] - dre["depreciacao_brl"],
    dre["ebit_brl"]
)

validate(
    "V15", "Net Income", "DRE",
    dre["mes"].tolist(),
    dre["ebit_brl"]
    - dre["juros_brl"]
    - dre["ir_cs_brl"],
    dre["lucro_liquido_brl"]
)

# ============================================================
# 9. VALIDACAO DO BALANCO PATRIMONIAL
# ============================================================

validate(
    "V16", "Total Assets", "Balance Sheet",
    bp["mes"].tolist(),
    bp["caixa_brl"]
    + bp["recebiveis_brl"]
    + bp["estoque_brl"]
    + bp["imobilizado_liquido_brl"],
    bp["ativo_brl"]
)

validate(
    "V17", "Liabilities and Equity", "Balance Sheet",
    bp["mes"].tolist(),
    bp["fornecedores_brl"]
    + bp["divida_brl"]
    + bp["patrimonio_liquido_brl"],
    bp["passivo_pl_brl"]
)

validate(
    "V18", "Balance Sheet Equation", "Balance Sheet",
    bp["mes"].tolist(),
    bp["ativo_brl"],
    bp["passivo_pl_brl"]
)

# ============================================================
# 10. VALIDACAO DA DFC
# ============================================================

validate(
    "V19", "Cash Flow Equation", "Cash Flow",
    dfc["mes"].tolist(),
    dfc["caixa_inicial_brl"]
    + dfc["fco_brl"]
    + dfc["fci_brl"]
    + dfc["fcf_brl"],
    dfc["caixa_final_brl"]
)

# ============================================================
# 11. INTEGRACAO ENTRE DEMONSTRACOES
# ============================================================

# Funcao de conciliacao por mes.
# Outer merge permite identificar datas ausentes.

def reconcile(
    control_id,
    control_name,
    left,
    right,
    left_column,
    right_column,
    source,
    tolerance=TOLERANCE,
    failure_status="FAIL"
):

    left_data = left[["mes", left_column]].rename(
        columns={left_column: "calculated"}
    )

    right_data = right[["mes", right_column]].rename(
        columns={right_column: "reported"}
    )

    merged = left_data.merge(
        right_data,
        on="mes",
        how="outer",
        validate="one_to_one"
    ).sort_values("mes")

    validate(
        control_id,
        control_name,
        source,
        merged["mes"].tolist(),
        merged["calculated"],
        merged["reported"],
        tolerance,
        failure_status
    )

bp_historical = bp[bp["mes"].isin(historical_dates)].copy()

# V20 - DFC versus BP

reconcile(
    "V20", "Cash Flow vs Balance Sheet",
    dfc, bp_historical,
    "caixa_final_brl", "caixa_brl",
    "DFC / BP"
)

# V21 - Tesouraria versus BP

reconcile(
    "V21", "Treasury vs Balance Sheet",
    treasury, bp_historical,
    "caixa_final_brl", "caixa_brl",
    "Treasury / BP"
)

# V22 - Variacao do patrimonio liquido
# Pressupoe ausencia de dividendos e aportes de capital.
# Diferencas serao classificadas como REVIEW.

equity = bp[["mes", "patrimonio_liquido_brl"]].copy()

equity["equity_variation"] = (
    equity["patrimonio_liquido_brl"].diff()
)

equity = equity[
    equity["mes"].isin(historical_dates)
]

reconcile(
    "V22", "Equity Variation vs Net Income",
    equity, dre,
    "equity_variation", "lucro_liquido_brl",
    "BP / DRE",
    failure_status="REVIEW"
)

# V23 - Lucro liquido DRE versus DFC

reconcile(
    "V23", "Net Income Reconciliation",
    dre, dfc,
    "lucro_liquido_brl", "lucro_liquido_brl",
    "DRE / DFC"
)

# ============================================================
# 12. CONTINUIDADE DOS SALDOS MENSAIS
# ============================================================

rollforward_tables = [

    (treasury, "Treasury",
     "caixa_inicial_brl", "caixa_final_brl"),

    (fixed_assets, "Fixed Assets",
     "imobilizado_inicial_brl", "imobilizado_final_brl"),

    (receivables, "Receivables",
     "saldo_inicial_brl", "saldo_final_brl"),

    (payables, "Payables",
     "saldo_inicial_brl", "saldo_final_brl"),

    (inventory, "Inventory",
     "estoque_inicial_brl", "estoque_final_brl"),

    (debt, "Debt",
     "saldo_inicial_brl", "saldo_final_brl"),

    (customers, "Customers",
     "clientes_iniciais", "clientes_finais"),

    (dfc, "Cash Flow",
     "caixa_inicial_brl", "caixa_final_brl")

]

for dataframe, name, opening, closing in rollforward_tables:

    current = dataframe.sort_values("mes").copy()

    current["previous_closing"] = current[closing].shift(1)

    current = current.iloc[1:]

    validate(
        "V24",
        "Monthly Balance Continuity",
        name,
        current["mes"].tolist(),
        current[opening],
        current["previous_closing"],
        tolerance=0 if name == "Customers" else TOLERANCE
    )

# ============================================================
# 13. VALIDACAO DO PLANO DE CONTAS
# ============================================================

valid_accounts = set(
    accounts["conta"].astype(str).str.strip()
)

debit_accounts = ledger["debito"].astype(str).str.strip()
credit_accounts = ledger["credito"].astype(str).str.strip()

invalid_debits = ledger[
    ~debit_accounts.isin(valid_accounts)
].copy()

invalid_credits = ledger[
    ~credit_accounts.isin(valid_accounts)
].copy()

validate(
    "V25", "Invalid Debit Accounts", "General Ledger",
    [pd.NaT],
    [len(invalid_debits)],
    [0],
    tolerance=0
)

validate(
    "V25", "Invalid Credit Accounts", "General Ledger",
    [pd.NaT],
    [len(invalid_credits)],
    [0],
    tolerance=0
)

# ============================================================
# 14. VALIDACAO CONTABIL
# ============================================================

# Cada registro possui uma conta de debito,
# uma conta de credito e um unico valor.
#
# O equilibrio de debitos e creditos e estrutural.
# Este controle nao substitui uma conciliacao independente.

ledger_check = ledger.copy()

ledger_check["valid_debit"] = debit_accounts.isin(
    valid_accounts
)

ledger_check["valid_credit"] = credit_accounts.isin(
    valid_accounts
)

ledger_check["valid_amount"] = (
    pd.to_numeric(
        ledger_check["valor_brl"],
        errors="coerce"
    ).notna()
    & np.isfinite(
        pd.to_numeric(
            ledger_check["valor_brl"],
            errors="coerce"
        )
    )
)

ledger_check["valid_entry"] = (
    ledger_check["valid_debit"]
    & ledger_check["valid_credit"]
    & ledger_check["valid_amount"]
)

invalid_entries = ledger_check[
    ~ledger_check["valid_entry"]
].copy()

validate(
    "V26", "Journal Entry Integrity", "General Ledger",
    [pd.NaT],
    [len(invalid_entries)],
    [0],
    tolerance=0
)

ledger_summary = (
    ledger.groupby("mes", as_index=False)
    .agg(
        journal_entries=("valor_brl", "count"),
        total_amount_brl=("valor_brl", "sum")
    )
)

ledger_summary["total_debit_brl"] = (
    ledger_summary["total_amount_brl"]
)

ledger_summary["total_credit_brl"] = (
    ledger_summary["total_amount_brl"]
)

ledger_summary["difference_brl"] = (
    ledger_summary["total_debit_brl"]
    - ledger_summary["total_credit_brl"]
)

ledger_summary["Control_Type"] = "Structural Balance"

# ============================================================
# 15. CONSOLIDACAO DOS RESULTADOS
# ============================================================

df_validation = pd.DataFrame(validation_results)

df_exceptions = df_validation[
    df_validation["Status"] != "PASS"
].copy()

df_control_summary = (
    df_validation.groupby(
        ["Control_ID", "Control_Name", "Status"]
    )
    .size()
    .unstack(fill_value=0)
    .reset_index()
)

total_tests = len(df_validation)

passed_tests = int(
    (df_validation["Status"] == "PASS").sum()
)

failed_tests = int(
    (df_validation["Status"] == "FAIL").sum()
)

review_tests = int(
    (df_validation["Status"] == "REVIEW").sum()
)

pass_rate = (
    passed_tests / total_tests
    if total_tests > 0 else 0
)

df_summary = pd.DataFrame({

    "Metric": [
        "Total Validation Tests",
        "Passed Tests",
        "Failed Tests",
        "Review Tests",
        "Pass Rate (%)",
        "Monetary Tolerance (BRL)",
        "Processing Time (Seconds)"
    ],

    "Value": [
        total_tests,
        passed_tests,
        failed_tests,
        review_tests,
        round(pass_rate * 100, 2),
        TOLERANCE,
        round(time.perf_counter() - start_time, 2)
    ]

})

# ============================================================
# 16. EXPORTACAO DO RELATORIO EXCEL
# ============================================================

report_path = (
    VALIDATION_DIR /
    "02_Accounting_Validation_Report.xlsx"
)

with pd.ExcelWriter(
    report_path,
    engine="xlsxwriter",
    datetime_format="yyyy-mm-dd"
) as writer:

    reports = {

        "Executive_Summary": df_summary,
        "Control_Summary": df_control_summary,
        "Detailed_Validation": df_validation,
        "Exceptions": df_exceptions,
        "Ledger_Summary": ledger_summary,
        "Invalid_Debits": invalid_debits,
        "Invalid_Credits": invalid_credits,
        "Invalid_Entries": invalid_entries,
        "Reference_Validation": reference_validation

    }

    workbook = writer.book

    header_format = workbook.add_format({
        "bold": True,
        "font_color": "#FFFFFF",
        "bg_color": "#17365D",
        "border": 1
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

    number_format = workbook.add_format({
        "num_format": "#,##0.00"
    })

    for sheet_name, dataframe in reports.items():

        dataframe.to_excel(
            writer,
            sheet_name=sheet_name,
            index=False
        )

        worksheet = writer.sheets[sheet_name]

        worksheet.freeze_panes(1, 0)

        if len(dataframe.columns) > 0:

            worksheet.autofilter(
                0, 0,
                len(dataframe),
                len(dataframe.columns) - 1
            )

        for index, column in enumerate(dataframe.columns):

            worksheet.write(
                0, index, column, header_format
            )

            max_length = max(
                [len(str(column))]
                + dataframe[column].astype(str).map(len).tolist()
            )

            width = min(max_length + 3, 55)

            if pd.api.types.is_numeric_dtype(dataframe[column]):

                worksheet.set_column(
                    index, index, width, number_format
                )

            else:

                worksheet.set_column(
                    index, index, width
                )

        if "Status" in dataframe.columns and len(dataframe) > 0:

            col = dataframe.columns.get_loc("Status")

            for status, fmt in [

                ("PASS", pass_format),
                ("FAIL", fail_format),
                ("REVIEW", review_format)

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
# 17. RESULTADO FINAL
# ============================================================

print("\n" + "=" * 80)
print("ACCOUNTING VALIDATION - EXECUTIVE SUMMARY")
print("=" * 80)

print(df_summary.to_string(index=False))

print("\n" + "=" * 80)
print("CONTROL SUMMARY")
print("=" * 80)

print(df_control_summary.to_string(index=False))

print("\n" + "=" * 80)
print("EXCEPTIONS")
print("=" * 80)

if df_exceptions.empty:

    print("No exceptions identified.")

else:

    print(df_exceptions.head(30).to_string(index=False))

    print(f"\nTotal exceptions: {len(df_exceptions)}")

print("\n" + "=" * 80)
print("VALIDATION REPORT")
print("=" * 80)

print(f"\nReport saved at:\n{report_path}")

print("\nFile exists:", report_path.exists())

if failed_tests == 0 and review_tests == 0:

    print("\nSUCCESS: All implemented validation tests passed.")

else:

    print("\nWARNING: Review the identified exceptions.")

print("=" * 80)

# ============================================================
# END OF MODULE 02
# ============================================================
