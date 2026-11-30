# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 15:21:27 2026

@author: maxin
"""

# ============================================================
# FIA CONSULTING TECH
# INTEGRATED FP&A FINANCIAL MODEL
# MODULE 14B - PLOTLY CLOUD DEPLOYMENT
# DYNAMIC FINANCIAL INTELLIGENCE PLATFORM
# ============================================================

from pathlib import Path
from importlib.metadata import version
from importlib.metadata import PackageNotFoundError

import ast
import shutil
import subprocess
import zipfile
import json
import time
import os
import sys
import re

import pandas as pd

start_time = time.perf_counter()

# ============================================================
# 01. PROJECT ENVIRONMENT
# ============================================================

BASE_DIR = Path(__file__).resolve().parent.parent

SCRIPTS_DIR = BASE_DIR / "SCRIPTS"

OUTPUT_DIR = BASE_DIR / "OUTPUT"

WEB_DIR = BASE_DIR / "WEB_APP"

VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"

DEPLOY_DIR = WEB_DIR / "PLOTLY_CLOUD_DEPLOYMENT"

APP_SOURCE = SCRIPTS_DIR / "13_Dash_Web_Application.py"

APP_DIR = DEPLOY_DIR / "application"

APP_TARGET = APP_DIR / "app.py"

ZIP_PATH = DEPLOY_DIR / "FIA_Dynamic_Financial_Platform.zip"

PLOTLY_CLOUD_URL = "https://cloud.plotly.com/"

OPEN_CHROME = True

RUN_APPLICATION_TESTS = True

DEPLOY_DIR.mkdir(parents=True, exist_ok=True)

VALIDATION_DIR.mkdir(parents=True, exist_ok=True)

print("=" * 90)

print("FIA CONSULTING TECH")

print("MODULE 14B - PLOTLY CLOUD DEPLOYMENT")

print("DYNAMIC FINANCIAL INTELLIGENCE PLATFORM")

print("=" * 90)

# ============================================================
# 02. SOURCE APPLICATION VALIDATION
# ============================================================

if not APP_SOURCE.is_file():

    raise FileNotFoundError(

        f"Module 13 not found:\n{APP_SOURCE}"
    )

original_code = APP_SOURCE.read_text(

    encoding="utf-8-sig"
)

try:

    ast.parse(original_code)

except SyntaxError as error:

    raise SyntaxError(

        f"Module 13 contains a syntax error: {error}"
    )

print("[OK] Module 13 source application located.")

print("[OK] Original Python syntax validated.")

# ============================================================
# 03. REQUIRED FINANCIAL DATASETS
# ============================================================

REQUIRED_DATASETS = [

    "BUDGET/10_Budget_Master_Dataset.xlsx",

    "BUDGET/10_Annual_Budget_2027.xlsx",

    "LATEST_ESTIMATE/09_Latest_Estimate_2026.xlsx",

    "SCENARIOS/11_Scenario_Analysis_2027.xlsx",

    "SCENARIOS/11_Break_Even_Analysis.xlsx",

    "SCENARIOS/11_Sensitivity_Analysis.xlsx",

    "SCENARIOS/11_Stress_Test.xlsx"
]

dataset_validation = []

for relative_path in REQUIRED_DATASETS:

    source = OUTPUT_DIR / relative_path

    exists = source.is_file()

    dataset_validation.append({

        "Dataset": relative_path,

        "Exists": exists,

        "Status": "PASS" if exists else "FAIL",

        "Size_MB": (

            round(source.stat().st_size / 1024**2, 4)

            if exists else 0
        )
    })

datasets_df = pd.DataFrame(dataset_validation)

print("\nREQUIRED FINANCIAL DATASETS")

print(datasets_df.to_string(index=False))

missing_datasets = datasets_df.loc[

    datasets_df["Status"].eq("FAIL")
]

if not missing_datasets.empty:

    raise FileNotFoundError(

        "Required financial datasets are missing:\n"

        + missing_datasets.to_string(index=False)
    )

print("\n[OK] All required financial datasets located.")

# ============================================================
# 04. CLEAN DEPLOYMENT DIRECTORY
# ============================================================

# Only the dedicated cloud application directory
# is rebuilt. Original project files remain untouched.

if APP_DIR.exists():

    shutil.rmtree(APP_DIR)

APP_DIR.mkdir(parents=True, exist_ok=True)

CLOUD_OUTPUT_DIR = APP_DIR / "OUTPUT"

CLOUD_ASSETS_DIR = APP_DIR / "assets"

CLOUD_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

CLOUD_ASSETS_DIR.mkdir(parents=True, exist_ok=True)

print("[OK] Cloud deployment directory prepared.")

# ============================================================
# 05. COPY REQUIRED FINANCIAL DATASETS
# ============================================================

copied_datasets = []

for relative_path in REQUIRED_DATASETS:

    source = OUTPUT_DIR / relative_path

    destination = CLOUD_OUTPUT_DIR / relative_path

    destination.parent.mkdir(

        parents=True,

        exist_ok=True
    )

    shutil.copy2(source, destination)

    copied_datasets.append(destination)

    print(f"[OK] Dataset copied: {relative_path}")

# ============================================================
# 06. VALIDATE REQUIRED EXCEL SHEETS
# ============================================================

REQUIRED_SHEETS = {

    "BUDGET/10_Budget_Master_Dataset.xlsx": [

        "Monthly_Master"
    ],

    "BUDGET/10_Annual_Budget_2027.xlsx": [

        "Monthly_Budget"
    ],

    "LATEST_ESTIMATE/09_Latest_Estimate_2026.xlsx": [

        "Monthly_LE"
    ],

    "SCENARIOS/11_Scenario_Analysis_2027.xlsx": [

        "Monthly_Scenarios",

        "Annual_Scenarios"
    ],

    "SCENARIOS/11_Break_Even_Analysis.xlsx": [

        "Annual_Break_Even"
    ],

    "SCENARIOS/11_Sensitivity_Analysis.xlsx": [

        "Price_Volume",

        "Working_Capital",

        "Tornado_Analysis"
    ],

    "SCENARIOS/11_Stress_Test.xlsx": [

        "Monthly_Stress_Test"
    ]
}

sheet_validation = []

for relative_path, required_sheets in REQUIRED_SHEETS.items():

    workbook = CLOUD_OUTPUT_DIR / relative_path

    with pd.ExcelFile(

        workbook,

        engine="openpyxl"

    ) as excel_file:

        available_sheets = excel_file.sheet_names

        for sheet in required_sheets:

            exists = sheet in available_sheets

            rows = 0

            columns = 0

            if exists:

                frame = pd.read_excel(

                    excel_file,

                    sheet_name=sheet
                )

                rows = len(frame)

                columns = len(frame.columns)

            status = (

                "PASS"

                if exists and rows > 0

                else "FAIL"
            )

            sheet_validation.append({

                "Workbook": relative_path,

                "Sheet": sheet,

                "Rows": rows,

                "Columns": columns,

                "Status": status
            })

sheets_df = pd.DataFrame(sheet_validation)

print("\nEXCEL SHEET VALIDATION")

print(sheets_df.to_string(index=False))

if not sheets_df["Status"].eq("PASS").all():

    raise ValueError(

        "One or more required Excel sheets failed validation."
    )

print("\n[OK] Required Excel sheets validated.")

# ============================================================
# 07. ADAPT MODULE 13 FOR CLOUD EXECUTION
# ============================================================

# The AST is used to identify Python statements safely.
# The original Module 13 is not modified.

source_tree = ast.parse(original_code)

source_lines = original_code.splitlines(keepends=True)

validation_start = None

for index, line in enumerate(source_lines):

    if re.search(

        r"#\s*26\.\s*.*VALIDATION",

        line,

        flags=re.IGNORECASE

    ):

        validation_start = index

        break

# Preserve the local validation code separately.

if validation_start is not None:

    local_validation_code = "".join(

        source_lines[validation_start:]
    )

    (

        DEPLOY_DIR / "Module_13_Local_Validation.txt"

    ).write_text(

        local_validation_code,

        encoding="utf-8"
    )

    cloud_code = "".join(

        source_lines[:validation_start]
    )

else:

    cloud_code = original_code

    print(

        "[WARNING] Section 26 heading not identified."

    )

    print(

        "The application test will check cloud compatibility."
    )

# ============================================================
# 08. REMOVE LOCAL SERVER STARTUP
# ============================================================

# Remove the original if __name__ == "__main__" block,
# including the automatic local browser launch.

cloud_tree = ast.parse(cloud_code)

cloud_lines = cloud_code.splitlines(keepends=True)

remove_ranges = []

for node in cloud_tree.body:

    if isinstance(node, ast.If):

        condition = ast.unparse(node.test)

        if "__name__" in condition and "__main__" in condition:

            remove_ranges.append((

                node.lineno - 1,

                node.end_lineno
            ))

for first, last in sorted(

    remove_ranges,

    reverse=True

):

    del cloud_lines[first:last]

cloud_code = "".join(cloud_lines)

# ============================================================
# 09. PORTABLE CLOUD PATHS
# ============================================================

# Module 13 originally runs from the SCRIPTS folder.
# The cloud application runs directly from its own root.

path_pattern = (

    r"(?m)^BASE_DIR\s*=\s*"

    r"Path\(__file__\)\.resolve\(\)\.parent\.parent"

    r"[ \t]*$"
)

cloud_code, path_replacements = re.subn(

    path_pattern,

    "BASE_DIR = Path(__file__).resolve().parent",

    cloud_code
)

if path_replacements != 1:

    raise ValueError(

        "Could not safely adapt BASE_DIR in Module 13. "

        "Check the original path declaration."
    )

# Disable browser auto-launch.

cloud_code = re.sub(

    r"(?m)^OPEN_BROWSER\s*=\s*True\s*$",

    "OPEN_BROWSER = False",

    cloud_code
)

# Avoid hard-coded local server configuration.

cloud_code = re.sub(

    r'(?m)^HOST\s*=\s*["\'][^"\']+["\']\s*$',

    'HOST = "0.0.0.0"',

    cloud_code
)

# ============================================================
# 10. ADD CLOUD SERVER ENTRY POINT
# ============================================================

cloud_entry_point = '''

# ============================================================
# FIA CONSULTING TECH - CLOUD SERVER ENTRY POINT
# ============================================================

import os as _cloud_os

server = app.server

if __name__ == "__main__":

    app.run(

        host="0.0.0.0",

        port=int(_cloud_os.environ.get("PORT", "8050")),

        debug=False,

        use_reloader=False
    )

'''

cloud_code = (

    cloud_code.rstrip()

    + "\n\n"

    + cloud_entry_point
)

# Validate the transformed Python application.

ast.parse(cloud_code)

APP_TARGET.write_text(

    cloud_code,

    encoding="utf-8"
)

print("[OK] Portable cloud application created.")

print("[OK] Local browser startup removed.")

print("[OK] Cloud server entry point configured.")

print("[OK] Cloud application syntax validated.")

# ============================================================
# 11. PYTHON DEPENDENCIES
# ============================================================

REQUIRED_PACKAGES = [

    "dash",

    "dash-bootstrap-components",

    "plotly",

    "pandas",

    "numpy",

    "openpyxl",

    "xlsxwriter"
]

dependency_records = []

requirements = []

for package in REQUIRED_PACKAGES:

    try:

        installed_version = version(package)

        requirements.append(

            f"{package}=={installed_version}"
        )

        dependency_records.append({

            "Package": package,

            "Version": installed_version,

            "Status": "PASS"
        })

    except PackageNotFoundError:

        dependency_records.append({

            "Package": package,

            "Version": "NOT INSTALLED",

            "Status": "FAIL"
        })

dependencies_df = pd.DataFrame(dependency_records)

print("\nPYTHON DEPENDENCIES")

print(dependencies_df.to_string(index=False))

if not dependencies_df["Status"].eq("PASS").all():

    raise ImportError(

        "One or more required Python packages are missing."
    )

# Gunicorn is a production WSGI server.
# It is installed by the cloud environment, not Windows.

requirements.append("gunicorn>=23.0,<24.0")

requirements_path = APP_DIR / "requirements.txt"

requirements_path.write_text(

    "\n".join(requirements) + "\n",

    encoding="utf-8"
)

print("[OK] requirements.txt generated.")

# ============================================================
# 12. CLOUD RUNTIME INFORMATION
# ============================================================

runtime_information = {

    "Local_Python_Version": sys.version.split()[0],

    "Application_Framework": "Dash",

    "Application_Entry_Point": "app.py",

    "WSGI_Entry_Point": "app:server",

    "Server_Host": "0.0.0.0",

    "Port": "Environment variable PORT or 8050",

    "Data_Source": "Synthetic financial datasets",

    "Deployment_Type": "Dynamic Python Web Application"
}

(

    DEPLOY_DIR / "runtime_information.json"

).write_text(

    json.dumps(runtime_information, indent=4),

    encoding="utf-8"
)

# ============================================================
# 13. COPY APPLICATION ASSETS
# ============================================================

# Copy only compatible web assets.
# No credentials or original financial inputs are copied.

ALLOWED_ASSETS = {

    ".css",

    ".js",

    ".png",

    ".jpg",

    ".jpeg",

    ".svg",

    ".webp",

    ".ico",

    ".woff",

    ".woff2"
}

asset_sources = [

    BASE_DIR / "assets",

    SCRIPTS_DIR / "assets"
]

copied_assets = []

for asset_source in asset_sources:

    if not asset_source.exists():

        continue

    for file in asset_source.rglob("*"):

        if not file.is_file():

            continue

        if file.suffix.lower() not in ALLOWED_ASSETS:

            continue

        relative_path = file.relative_to(asset_source)

        destination = CLOUD_ASSETS_DIR / relative_path

        destination.parent.mkdir(

            parents=True,

            exist_ok=True
        )

        shutil.copy2(file, destination)

        copied_assets.append(destination)

print(f"[OK] Web assets copied: {len(copied_assets)}")

# ============================================================
# 14. CLOUD APPLICATION README
# ============================================================

README = """
# FIA Consulting Tech

## Integrated FP&A Financial Intelligence & Planning Platform

Dynamic financial analytics application developed with Python,
Dash, Plotly, Pandas and NumPy.

### Financial Architecture

- Integrated Income Statement
- Balance Sheet
- Indirect Cash Flow Statement
- Financial and Operational KPIs
- Predictive Forecast 2026
- Latest Estimate 2026
- Annual Budget 2027
- Scenario and Sensitivity Analysis
- Working Capital Management
- CAPEX and Investment Planning
- Dynamic Break-Even Simulation

### Application Structure

app.py
requirements.txt
assets/
OUTPUT/

### Local Execution

pip install -r requirements.txt

python app.py

### Production WSGI Entry Point

app:server

Example production command on a compatible Linux host:

gunicorn app:server --bind 0.0.0.0:$PORT

### Data Disclaimer

All financial data is synthetic and is provided exclusively
for educational, analytical and professional portfolio
demonstration purposes.

The application does not represent the financial statements
of an actual company.

### Developer

FIA Consulting Tech

Transforming Financial Data into Strategic Intelligence.
"""

(APP_DIR / "README.md").write_text(

    README.strip(),

    encoding="utf-8"
)

print("[OK] Application documentation generated.")

# ============================================================
# 15. AUTOMATED APPLICATION TEST SCRIPT
# ============================================================

# Tests the application in a separate Python process.
# This avoids blocking the Spyder IPython Console.

TEST_CODE = r'''
import json
import traceback
import math

results = []


def record(control, status, detail=""):

    results.append({

        "Control": control,

        "Status": status,

        "Detail": str(detail)
    })


try:

    import app as application

    record(

        "Cloud application import",

        "PASS",

        "app.py imported successfully"
    )

except Exception:

    record(

        "Cloud application import",

        "FAIL",

        traceback.format_exc()
    )

    print("FIA_TEST_RESULTS=" + json.dumps(results))

    raise SystemExit(1)


# ------------------------------------------------------------
# WSGI SERVER VALIDATION
# ------------------------------------------------------------

try:

    server = application.server

    assert server is not None

    record(

        "WSGI server",

        "PASS",

        "app:server available"
    )

except Exception:

    record(

        "WSGI server",

        "FAIL",

        traceback.format_exc()
    )


# ------------------------------------------------------------
# HTTP ENDPOINT VALIDATION
# ------------------------------------------------------------

try:

    client = application.server.test_client()

    for route in [

        "/",

        "/_dash-layout",

        "/_dash-dependencies"
    ]:

        response = client.get(route)

        record(

            "HTTP endpoint " + route,

            "PASS" if response.status_code == 200 else "FAIL",

            "HTTP " + str(response.status_code)
        )

except Exception:

    record(

        "HTTP endpoint validation",

        "FAIL",

        traceback.format_exc()
    )


# ------------------------------------------------------------
# FINANCIAL APPLICATION PAGE VALIDATION
# ------------------------------------------------------------

pages = [

    "overview_page",

    "dre_page",

    "balance_page",

    "cashflow_page",

    "profitability_page",

    "workingcapital_page",

    "customers_page",

    "forecast_page",

    "budget_page",

    "scenarios_page",

    "sensitivity_page",

    "breakeven_page",

    "capex_page"
]

for page in pages:

    try:

        builder = getattr(application, page)

        layout = builder()

        assert layout is not None

        record(

            "Page: " + page,

            "PASS",

            "Layout generated"
        )

    except Exception:

        record(

            "Page: " + page,

            "FAIL",

            traceback.format_exc()
        )


# ------------------------------------------------------------
# DASH CALLBACK REGISTRATION
# ------------------------------------------------------------

try:

    callback_count = len(application.app.callback_map)

    record(

        "Dash callback registration",

        "PASS" if callback_count > 0 else "FAIL",

        str(callback_count) + " registered callbacks"
    )

except Exception:

    record(

        "Dash callback registration",

        "FAIL",

        traceback.format_exc()
    )


# ------------------------------------------------------------
# DYNAMIC BREAK-EVEN SIMULATOR
# ------------------------------------------------------------

scenarios = [

    "Worst Case",

    "Base Case",

    "Best Case"
]

levels = [

    "EBITDA",

    "EBIT",

    "EBT"
]

for scenario in scenarios:

    for level in levels:

        try:

            result = application.update_break_even(

                scenario,

                level,

                0,

                0,

                0,

                0
            )

            assert result is not None

            record(

                "Break-even: " + scenario + " / " + level,

                "PASS",

                "Default simulation executed"
            )

        except Exception:

            record(

                "Break-even: " + scenario + " / " + level,

                "FAIL",

                traceback.format_exc()
            )


# ------------------------------------------------------------
# BREAK-EVEN SENSITIVITY TESTS
# ------------------------------------------------------------

shocks = [

    ("Price Increase", 10, 0, 0, 0),

    ("Price Reduction", -10, 0, 0, 0),

    ("Variable Cost Increase", 0, 20, 0, 0),

    ("Fixed Cost Increase", 0, 0, 20, 0),

    ("Volume Reduction", 0, 0, 0, -30),

    ("Combined Shock", -20, 20, 20, -30)
]

for name, price, variable, fixed, volume in shocks:

    try:

        result = application.update_break_even(

            "Base Case",

            "EBIT",

            price,

            variable,

            fixed,

            volume
        )

        assert result is not None

        record(

            "Sensitivity: " + name,

            "PASS",

            "Simulation executed"
        )

    except Exception:

        record(

            "Sensitivity: " + name,

            "FAIL",

            traceback.format_exc()
        )


# ------------------------------------------------------------
# TEST OUTPUT
# ------------------------------------------------------------

print("FIA_TEST_RESULTS=" + json.dumps(results))

failed = any(

    result["Status"] == "FAIL"

    for result in results
)

raise SystemExit(1 if failed else 0)
'''

test_script = DEPLOY_DIR / "test_cloud_application.py"

test_script.write_text(

    TEST_CODE,

    encoding="utf-8"
)

# ============================================================
# 16. EXECUTE APPLICATION TESTS
# ============================================================

test_records = []

if RUN_APPLICATION_TESTS:

    print("\n" + "=" * 90)

    print("EXECUTING CLOUD APPLICATION TESTS")

    print("=" * 90)

    try:

        process = subprocess.run(

            [

                sys.executable,

                "-c",

                TEST_CODE
            ],

            cwd=str(APP_DIR),

            capture_output=True,

            text=True,

            encoding="utf-8",

            errors="replace",

            timeout=240
        )

        test_log = (

            "STANDARD OUTPUT\n"

            + process.stdout

            + "\n\nSTANDARD ERROR\n"

            + process.stderr
        )

        (

            DEPLOY_DIR / "application_test_log.txt"

        ).write_text(

            test_log,

            encoding="utf-8"
        )

        for line in process.stdout.splitlines():

            if line.startswith("FIA_TEST_RESULTS="):

                test_records = json.loads(

                    line.split("=", 1)[1]
                )

        if not test_records:

            test_records.append({

                "Control": "Application test execution",

                "Status": "FAIL",

                "Detail": (

                    process.stderr

                    or "No test results returned."
                )
            })

        elif process.returncode != 0 and all(

            record["Status"] == "PASS"

            for record in test_records

        ):

            test_records.append({

                "Control": "Application process exit",

                "Status": "FAIL",

                "Detail": str(process.returncode)
            })

    except subprocess.TimeoutExpired:

        test_records.append({

            "Control": "Application test execution",

            "Status": "FAIL",

            "Detail": "Application tests exceeded 240 seconds."
        })

else:

    test_records.append({

        "Control": "Application test execution",

        "Status": "NOT TESTED",

        "Detail": "Tests disabled by configuration."
    })

tests_df = pd.DataFrame(test_records)

print("\nAPPLICATION TEST RESULTS")

print(

    tests_df[["Control", "Status"]].to_string(index=False)
)

failed_tests = tests_df.loc[

    tests_df["Status"].eq("FAIL")
]

# ============================================================
# 17. REMOVE TEST-GENERATED CACHE FILES
# ============================================================

for cache in APP_DIR.rglob("__pycache__"):

    if cache.is_dir():

        shutil.rmtree(cache)

# ============================================================
# 18. PUBLICATION SECURITY VALIDATION
# ============================================================

BLOCKED_EXTENSIONS = {

    ".env",

    ".pem",

    ".key",

    ".p12",

    ".pfx",

    ".db",

    ".sqlite",

    ".pickle",

    ".pkl"
}

BLOCKED_NAMES = {

    "credentials.json",

    "secrets.json",

    "service_account.json",

    ".env",

    ".git"
}

blocked_files = []

for file in APP_DIR.rglob("*"):

    if file.is_file():

        if (

            file.suffix.lower() in BLOCKED_EXTENSIONS

            or file.name.lower() in BLOCKED_NAMES
        ):

            blocked_files.append(str(file))

# Check that no unexpected Excel datasets are included.

expected_workbooks = {

    path.resolve()

    for path in copied_datasets
}

unexpected_workbooks = [

    str(file)

    for file in APP_DIR.rglob("*.xlsx")

    if file.resolve() not in expected_workbooks
]

# Check for remaining hard-coded Windows paths.

windows_paths = re.findall(

    r"""(?<![\w])(?:[A-Za-z]:\\|[A-Za-z]:/(?!/))[^"'\n]+""",

    cloud_code
)

# ============================================================
# 19. FINAL DEPLOYMENT VALIDATION
# ============================================================

validation_records = [

    {

        "Control": "Original Module 13 available",

        "Status": "PASS"
    },

    {

        "Control": "Cloud app.py available",

        "Status": (

            "PASS"

            if APP_TARGET.is_file()

            else "FAIL"
        )
    },

    {

        "Control": "Python requirements available",

        "Status": (

            "PASS"

            if requirements_path.is_file()

            else "FAIL"
        )
    },

    {

        "Control": "Required financial datasets",

        "Status": (

            "PASS"

            if datasets_df["Status"].eq("PASS").all()

            else "FAIL"
        )
    },

    {

        "Control": "Required Excel sheets",

        "Status": (

            "PASS"

            if sheets_df["Status"].eq("PASS").all()

            else "FAIL"
        )
    },

    {

        "Control": "Portable application paths",

        "Status": (

            "PASS"

            if path_replacements == 1

            and not windows_paths

            else "FAIL"
        )
    },

    {

        "Control": "Local application tests",

        "Status": (

            "PASS"

            if tests_df["Status"].eq("PASS").all()

            else "FAIL"
        )
    },

    {

        "Control": "Blocked file extensions",

        "Status": (

            "PASS"

            if not blocked_files

            else "FAIL"
        )
    },

    {

        "Control": "Unexpected financial workbooks",

        "Status": (

            "PASS"

            if not unexpected_workbooks

            else "FAIL"
        )
    }
]

validation_df = pd.DataFrame(validation_records)

deployment_ready = validation_df[

    "Status"

].eq("PASS").all()

# ============================================================
# 20. BUILD CLOUD DEPLOYMENT PACKAGE
# ============================================================

public_files = [

    file

    for file in APP_DIR.rglob("*")

    if file.is_file()
]

total_bytes = sum(

    file.stat().st_size

    for file in public_files
)

total_mb = total_bytes / 1024**2

if ZIP_PATH.exists():

    ZIP_PATH.unlink()

if deployment_ready:

    with zipfile.ZipFile(

        ZIP_PATH,

        mode="w",

        compression=zipfile.ZIP_DEFLATED,

        compresslevel=6

    ) as archive:

        for file in public_files:

            archive.write(

                file,

                arcname=file.relative_to(APP_DIR)
            )

    print("\n[OK] Cloud deployment ZIP generated.")

else:

    print(

        "\n[WARNING] Deployment package blocked "

        "because validation failed."
    )

# ============================================================
# 21. DEPLOYMENT MANIFEST
# ============================================================

manifest = {

    "Project": "FIA Consulting Tech",

    "Module": "14B",

    "Application": "Dynamic Financial Intelligence Platform",

    "Framework": "Dash",

    "Deployment": "Plotly Cloud",

    "Financial_Datasets": len(copied_datasets),

    "Validated_Excel_Sheets": len(sheets_df),

    "Application_Tests": len(tests_df),

    "Passed_Tests": int(

        tests_df["Status"].eq("PASS").sum()
    ),

    "Failed_Tests": int(

        tests_df["Status"].eq("FAIL").sum()
    ),

    "Application_Files": len(public_files),

    "Application_Size_MB": round(total_mb, 2),

    "Deployment_Ready": bool(deployment_ready),

    "Cloud_Publication_Completed": False
}

manifest_path = (

    DEPLOY_DIR / "deployment_manifest.json"
)

manifest_path.write_text(

    json.dumps(manifest, indent=4),

    encoding="utf-8"
)

# ============================================================
# 22. EXECUTIVE SUMMARY
# ============================================================

summary = pd.DataFrame([

    ["Module", "14B - Plotly Cloud Deployment"],

    ["Application", "Dynamic Financial Intelligence Platform"],

    ["Financial Datasets", len(copied_datasets)],

    ["Validated Excel Sheets", len(sheets_df)],

    ["Application Tests", len(tests_df)],

    [

        "Passed Tests",

        int(tests_df["Status"].eq("PASS").sum())
    ],

    [

        "Failed Tests",

        int(tests_df["Status"].eq("FAIL").sum())
    ],

    ["Application Files", len(public_files)],

    ["Application Size MB", round(total_mb, 2)],

    ["Blocked Files", len(blocked_files)],

    ["Unexpected Workbooks", len(unexpected_workbooks)],

    ["Original Financial Inputs Modified", 0],

    ["Original Module 13 Modified", 0],

    ["Deployment Ready", str(deployment_ready)],

    ["Cloud Publication", "PENDING - Manual upload"],

    [

        "Processing Time Seconds",

        round(time.perf_counter() - start_time, 2)
    ]

], columns=["Metric", "Value"])

# ============================================================
# 23. EXPORT VALIDATION REPORT
# ============================================================

report_path = (

    VALIDATION_DIR /

    "14B_Plotly_Cloud_Deployment_Validation.xlsx"
)

with pd.ExcelWriter(

    report_path,

    engine="xlsxwriter"

) as writer:

    report_sheets = {

        "Executive_Summary": summary,

        "Deployment_Validation": validation_df,

        "Dataset_Validation": datasets_df,

        "Excel_Sheet_Validation": sheets_df,

        "Dependencies": dependencies_df,

        "Application_Tests": tests_df,

        "Failed_Tests": failed_tests,

        "Security_Check": pd.DataFrame({

            "Blocked_Files": pd.Series(

                blocked_files,

                dtype="object"
            ),

            "Unexpected_Workbooks": pd.Series(

                unexpected_workbooks,

                dtype="object"
            ),

            "Windows_Paths": pd.Series(

                windows_paths,

                dtype="object"
            )
        })
    }

    workbook = writer.book

    header_format = workbook.add_format({

        "bold": True,

        "font_color": "#FFFFFF",

        "bg_color": "#101827",

        "border": 1
    })

    pass_format = workbook.add_format({

        "font_color": "#00875A",

        "bg_color": "#D1FAE5"
    })

    fail_format = workbook.add_format({

        "font_color": "#B91C1C",

        "bg_color": "#FEE2E2"
    })

    for sheet_name, frame in report_sheets.items():

        frame.to_excel(

            writer,

            sheet_name=sheet_name,

            index=False
        )

        worksheet = writer.sheets[sheet_name]

        worksheet.freeze_panes(1, 0)

        for col, column_name in enumerate(frame.columns):

            worksheet.write(

                0,

                col,

                column_name,

                header_format
            )

            worksheet.set_column(

                col,

                col,

                45 if column_name != "Detail" else 90
            )

        if "Status" in frame.columns and len(frame) > 0:

            status_col = frame.columns.get_loc("Status")

            worksheet.conditional_format(

                1,

                status_col,

                len(frame),

                status_col,

                {

                    "type": "text",

                    "criteria": "containing",

                    "value": "PASS",

                    "format": pass_format
                }
            )

            worksheet.conditional_format(

                1,

                status_col,

                len(frame),

                status_col,

                {

                    "type": "text",

                    "criteria": "containing",

                    "value": "FAIL",

                    "format": fail_format
                }
            )

print("[OK] Deployment validation report exported.")

# ============================================================
# 24. FORCE GOOGLE CHROME
# ============================================================

def open_in_chrome(address):

    candidates = [

        Path(

            r"C:\Program Files\Google\Chrome"
            r"\Application\chrome.exe"
        ),

        Path(

            r"C:\Program Files (x86)\Google\Chrome"
            r"\Application\chrome.exe"
        ),

        Path(

            os.environ.get("LOCALAPPDATA", "")

        ) / "Google" / "Chrome" /

        "Application" / "chrome.exe"
    ]

    chrome_on_path = shutil.which("chrome")

    if chrome_on_path:

        candidates.append(Path(chrome_on_path))

    for chrome in candidates:

        if chrome.is_file():

            subprocess.Popen([

                str(chrome),

                address
            ])

            return True

    print("[WARNING] Google Chrome executable not found.")

    print("Open manually in Google Chrome:")

    print(address)

    return False

# ============================================================
# 25. FINAL EXECUTIVE REPORT
# ============================================================

print("\n" + "=" * 90)

print("MODULE 14B - EXECUTIVE SUMMARY")

print("=" * 90)

print(summary.to_string(index=False))

print("\nDEPLOYMENT VALIDATION")

print(validation_df.to_string(index=False))

print("\nAPPLICATION DIRECTORY")

print(APP_DIR)

print("\nDEPLOYMENT ZIP")

print(ZIP_PATH)

print("\nVALIDATION REPORT")

print(report_path)

if deployment_ready:

    print("\n" + "=" * 90)

    print("SUCCESS: PLOTLY CLOUD PACKAGE GENERATED.")

    print("APPLICATION TESTS PASSED.")

    print("READY FOR MANUAL CLOUD DEPLOYMENT.")

    print("ORIGINAL FINANCIAL INPUTS MODIFIED: 0")

    print("=" * 90)

    if OPEN_CHROME:

        open_in_chrome(PLOTLY_CLOUD_URL)

else:

    print("\n" + "=" * 90)

    print("DEPLOYMENT BLOCKED - REVIEW VALIDATION.")

    print("=" * 90)

    if not failed_tests.empty:

        print("\nFAILED APPLICATION TESTS")

        print(

            failed_tests.to_string(index=False)
        )

if os.name == "nt":

    os.startfile(str(DEPLOY_DIR))

# ============================================================
# END OF MODULE 14B
# FIA CONSULTING TECH
# ============================================================