# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 03:49:51 2026

@author: maxin
"""
# ============================================================
# FIA CONSULTING TECH
# FP&A FINANCIAL MODEL
# MODULE 01 - DATA LOADING AND VALIDATION
# ============================================================

# ============================================================
# 1. IMPORTACAO DAS BIBLIOTECAS
# ============================================================

from pathlib import Path
from datetime import datetime
import time
import pandas as pd

start_time = time.perf_counter()

# ============================================================
# 2. CONFIGURACAO DE EXIBICAO DO PANDAS
# ============================================================

pd.set_option("display.max_columns", None)
pd.set_option("display.max_rows", 100)
pd.set_option("display.width", 150)

pd.options.display.float_format = "{:,.2f}".format

# ============================================================
# 3. IDENTIFICACAO AUTOMATICA DO PROJETO
# ============================================================

# Este script esta localizado dentro da pasta SCRIPTS.
# Portanto, parent.parent retorna a raiz do projeto.

BASE_DIR = Path(__file__).resolve().parent.parent

INPUT_DIR = BASE_DIR / "INPUT"
OUTPUT_DIR = BASE_DIR / "OUTPUT"
VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"

VALIDATION_DIR.mkdir(parents=True, exist_ok=True)

print("=" * 75)
print("FIA CONSULTING TECH")
print("FP&A FINANCIAL MODEL")
print("MODULE 01 - DATA LOADING AND VALIDATION")
print("=" * 75)

print(f"\nProject directory: {BASE_DIR}")
print(f"Input directory: {INPUT_DIR}")
print(f"Output directory: {OUTPUT_DIR}")

# ============================================================
# 4. VALIDACAO DO DIRETORIO DE INPUT
# ============================================================

if not INPUT_DIR.is_dir():
    raise FileNotFoundError(
        f"INPUT directory not found: {INPUT_DIR}"
    )

# ============================================================
# 5. LISTA DE ARQUIVOS ESPERADOS
# ============================================================

expected_files = [

    "00_Dicionario_de_Dados.xlsx",
    "01_Premissas.xlsx",
    "02_Calendario.xlsx",
    "03_Plano_de_Contas.xlsx",
    "04_Contabilidade.xlsx",
    "05_Vendas.xlsx",
    "06_Clientes.xlsx",
    "07_Marketing.xlsx",
    "08_Custos.xlsx",
    "09_Despesas_Operacionais.xlsx",
    "10_Tesouraria.xlsx",
    "11_Ativo_Imobilizado.xlsx",
    "12_Contas_a_Receber.xlsx",
    "13_Contas_a_Pagar.xlsx",
    "14_Estoques.xlsx",
    "15_Investimentos.xlsx",
    "16_Endividamento.xlsx",
    "17_Tributos.xlsx",
    "18_DRE.xlsx",
    "19_Balanco_Patrimonial.xlsx",
    "20_DFC.xlsx",
    "21_Indicadores.xlsx",
    "22_Validacao_Contabil.xlsx"

]

# ============================================================
# 6. LOCALIZACAO AUTOMATICA DOS ARQUIVOS EXCEL
# ============================================================

# Exclui arquivos temporarios criados pelo Excel.

excel_files = sorted(

    file for file in INPUT_DIR.glob("*.xlsx")

    if not file.name.startswith("~$")

)

found_files = [file.name for file in excel_files]

missing_files = sorted(
    set(expected_files) - set(found_files)
)

extra_files = sorted(
    set(found_files) - set(expected_files)
)

print("\n" + "=" * 75)
print("FILE INVENTORY")
print("=" * 75)

print(f"Expected files: {len(expected_files)}")
print(f"Files found: {len(excel_files)}")
print(f"Missing files: {len(missing_files)}")
print(f"Additional files: {len(extra_files)}")

if missing_files:

    print("\nWARNING - Missing files:")

    for file in missing_files:
        print(f" - {file}")

if extra_files:

    print("\nAdditional files:")

    for file in extra_files:
        print(f" - {file}")

if not excel_files:
    raise FileNotFoundError(
        "No Excel files found in INPUT directory."
    )

# ============================================================
# 7. CRIACAO DAS ESTRUTURAS DE ARMAZENAMENTO
# ============================================================

# Dicionario principal:
# Cada arquivo contem um dicionario com suas respectivas abas.

datasets = {}

# Registros de controle

import_log = []
quality_log = []
column_log = []

# ============================================================
# 8. IMPORTACAO AUTOMATICA DE TODOS OS ARQUIVOS
# ============================================================

print("\n" + "=" * 75)
print("DATA IMPORT PROCESS")
print("=" * 75)

for file in excel_files:

    file_key = file.stem

    try:

        # Importa todas as abas do arquivo Excel.

        sheets = pd.read_excel(
            file,
            sheet_name=None,
            engine="openpyxl"
        )

        datasets[file_key] = sheets

        print(f"\n[OK] {file.name}")

        total_rows = 0

        # Processamento individual de cada aba.

        for sheet_name, df in sheets.items():

            rows, columns = df.shape

            total_rows += rows

            null_values = int(
                df.isna().sum().sum()
            )

            duplicate_rows = int(
                df.duplicated().sum()
            )

            total_cells = rows * columns

            null_percentage = (
                null_values / total_cells * 100
                if total_cells > 0
                else 0
            )

            print(
                f"    Sheet: {sheet_name}"
                f" | Rows: {rows:,}"
                f" | Columns: {columns}"
            )

            # Classificacao preliminar da qualidade.

            if rows == 0 or columns == 0:

                quality_status = "EMPTY"

            elif null_values > 0 or duplicate_rows > 0:

                quality_status = "REVIEW"

            else:

                quality_status = "OK"

            # Registro da qualidade da aba.

            quality_log.append({

                "File": file.name,
                "Sheet": sheet_name,
                "Rows": rows,
                "Columns": columns,
                "Total_Cells": total_cells,
                "Null_Values": null_values,
                "Null_Percentage": round(
                    null_percentage, 2
                ),
                "Duplicate_Rows": duplicate_rows,
                "Status": quality_status

            })

            # Inventario detalhado das colunas.

            for column in df.columns:

                column_log.append({

                    "File": file.name,
                    "Sheet": sheet_name,
                    "Column": str(column),
                    "Data_Type": str(df[column].dtype),
                    "Non_Null_Values": int(
                        df[column].notna().sum()
                    ),
                    "Null_Values": int(
                        df[column].isna().sum()
                    ),
                    "Unique_Values": int(
                        df[column].nunique()
                    )

                })

        # Registro da importacao do arquivo.

        import_log.append({

            "File": file.name,
            "Sheets": len(sheets),
            "Total_Rows": total_rows,
            "Size_KB": round(
                file.stat().st_size / 1024, 2
            ),
            "Status": "SUCCESS",
            "Error": "",
            "Imported_At": datetime.now()

        })

    except Exception as error:

        print(f"\n[ERROR] {file.name}")
        print(str(error))

        import_log.append({

            "File": file.name,
            "Sheets": 0,
            "Total_Rows": 0,
            "Size_KB": round(
                file.stat().st_size / 1024, 2
            ),
            "Status": "ERROR",
            "Error": str(error),
            "Imported_At": datetime.now()

        })

# ============================================================
# 9. CONVERSAO DOS LOGS EM DATAFRAMES
# ============================================================

df_import_log = pd.DataFrame(import_log)

df_quality_log = pd.DataFrame(
    quality_log,
    columns=[
        "File", "Sheet", "Rows", "Columns",
        "Total_Cells", "Null_Values",
        "Null_Percentage", "Duplicate_Rows", "Status"
    ]
)

df_column_log = pd.DataFrame(column_log)

df_missing_files = pd.DataFrame({

    "Missing_Files": missing_files

})

df_extra_files = pd.DataFrame({

    "Additional_Files": extra_files

})

# ============================================================
# 10. RESUMO EXECUTIVO DA IMPORTACAO
# ============================================================

successful_imports = int(
    (df_import_log["Status"] == "SUCCESS").sum()
)

failed_imports = int(
    (df_import_log["Status"] == "ERROR").sum()
)

total_sheets = int(
    df_import_log["Sheets"].sum()
)

total_rows = int(
    df_import_log["Total_Rows"].sum()
)

total_nulls = int(
    df_quality_log["Null_Values"].sum()
)

total_duplicates = int(
    df_quality_log["Duplicate_Rows"].sum()
)

elapsed_time = round(
    time.perf_counter() - start_time, 2
)

df_summary = pd.DataFrame({

    "Metric": [

        "Expected Files",
        "Files Found",
        "Successful Imports",
        "Failed Imports",
        "Missing Files",
        "Additional Files",
        "Total Sheets",
        "Total Rows",
        "Total Null Values",
        "Total Duplicate Rows",
        "Processing Time Before Export (Seconds)"

    ],

    "Value": [

        len(expected_files),
        len(excel_files),
        successful_imports,
        failed_imports,
        len(missing_files),
        len(extra_files),
        total_sheets,
        total_rows,
        total_nulls,
        total_duplicates,
        elapsed_time

    ]

})

# ============================================================
# 11. EXPORTACAO DO RELATORIO DE VALIDACAO
# ============================================================

report_path = (
    VALIDATION_DIR / "01_Data_Import_Report.xlsx"
)

with pd.ExcelWriter(

    report_path,
    engine="xlsxwriter",
    datetime_format="yyyy-mm-dd hh:mm:ss"

) as writer:

    reports = {

        "Executive_Summary": df_summary,
        "Import_Log": df_import_log,
        "Data_Quality": df_quality_log,
        "Column_Inventory": df_column_log,
        "Missing_Files": df_missing_files,
        "Additional_Files": df_extra_files

    }

    workbook = writer.book

    header_format = workbook.add_format({

        "bold": True,
        "font_color": "#FFFFFF",
        "bg_color": "#17365D",
        "border": 1,
        "text_wrap": True,
        "valign": "vcenter"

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

                0,
                0,
                len(dataframe),
                len(dataframe.columns) - 1

            )

        for index, column in enumerate(
            dataframe.columns
        ):

            worksheet.write(
                0, index, column, header_format
            )

            values = dataframe[column].astype(str)

            max_length = max(

                [len(str(column))] +
                values.map(len).tolist()

            )

            worksheet.set_column(

                index,
                index,
                min(max_length + 3, 60)

            )

# ============================================================
# 12. RESULTADO FINAL NO CONSOLE
# ============================================================

print("\n" + "=" * 75)
print("EXECUTIVE SUMMARY")
print("=" * 75)

print(df_summary.to_string(index=False))

print("\n" + "=" * 75)
print("VALIDATION REPORT")
print("=" * 75)

print(f"\nReport saved at:\n{report_path}")

print("\n" + "=" * 75)

if failed_imports == 0 and not missing_files:

    print("SUCCESS: All expected files imported.")

else:

    print("WARNING: Review the import report.")

print("=" * 75)

# ============================================================
# END OF MODULE 01
# ============================================================

