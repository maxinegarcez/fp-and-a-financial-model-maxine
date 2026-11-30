# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 14:53:57 2026

@author: maxin
"""

# ============================================================
# FIA CONSULTING TECH
# INTEGRATED FP&A FINANCIAL MODEL
# MODULE 14A - NETLIFY STATIC DEPLOYMENT
# PUBLIC FINANCIAL INTELLIGENCE DASHBOARD
# ============================================================

from pathlib import Path
from html.parser import HTMLParser
from urllib.parse import urlsplit, unquote

import shutil
import subprocess
import zipfile
import json
import time
import html
import re
import os

import pandas as pd

start_time = time.perf_counter()

# ============================================================
# 01. PROJECT ENVIRONMENT
# ============================================================

BASE_DIR = Path(__file__).resolve().parent.parent

OUTPUT_DIR = BASE_DIR / "OUTPUT"

DASHBOARD_DIR = OUTPUT_DIR / "DASHBOARD"

INTERACTIVE_DIR = OUTPUT_DIR / "INTERACTIVE_CHARTS"

WEB_DIR = BASE_DIR / "WEB_APP"

DEPLOY_DIR = WEB_DIR / "NETLIFY_DEPLOYMENT"

PUBLIC_DIR = DEPLOY_DIR / "public"

VALIDATION_DIR = OUTPUT_DIR / "VALIDATION"

ZIP_PATH = DEPLOY_DIR / "FIA_Financial_Dashboard.zip"

NETLIFY_URL = "https://app.netlify.com/drop"

OPEN_CHROME = True

DEPLOY_DIR.mkdir(parents=True, exist_ok=True)

VALIDATION_DIR.mkdir(parents=True, exist_ok=True)

print("=" * 90)
print("FIA CONSULTING TECH")
print("MODULE 14A - NETLIFY STATIC DEPLOYMENT")
print("=" * 90)

# ============================================================
# 02. SOURCE VALIDATION
# ============================================================

if not DASHBOARD_DIR.exists():

    raise FileNotFoundError(
        f"Dashboard directory not found: {DASHBOARD_DIR}"
    )

if not INTERACTIVE_DIR.exists():

    raise FileNotFoundError(
        f"Interactive charts directory not found: {INTERACTIVE_DIR}"
    )

dashboard_source = (
    DASHBOARD_DIR / "12_Executive_Dashboard.html"
)

catalog_source = (
    DASHBOARD_DIR / "12_Chart_Catalog.html"
)

if not dashboard_source.exists():

    raise FileNotFoundError(
        f"Executive dashboard not found: {dashboard_source}"
    )

source_charts = sorted(
    INTERACTIVE_DIR.rglob("*.html")
)

if not source_charts:

    raise ValueError(
        "No interactive HTML charts found."
    )

print("[OK] Executive dashboard located.")

print(
    f"[OK] Interactive charts located: "
    f"{len(source_charts)}"
)

# ============================================================
# 03. CLEAN PUBLICATION DIRECTORY
# ============================================================

# Only the dedicated publication directory is rebuilt.
# Original financial files remain untouched.

if PUBLIC_DIR.exists():

    shutil.rmtree(PUBLIC_DIR)

PUBLIC_DIR.mkdir(parents=True, exist_ok=True)

PUBLIC_OUTPUT = PUBLIC_DIR / "OUTPUT"

PUBLIC_DASHBOARD = PUBLIC_OUTPUT / "DASHBOARD"

PUBLIC_CHARTS = PUBLIC_OUTPUT / "INTERACTIVE_CHARTS"

PUBLIC_ASSETS = PUBLIC_DIR / "assets"

for directory in [

    PUBLIC_DASHBOARD,

    PUBLIC_CHARTS,

    PUBLIC_ASSETS

]:

    directory.mkdir(parents=True, exist_ok=True)

# ============================================================
# 04. COPY PUBLIC WEB COMPONENTS
# ============================================================

# Only web-compatible files are copied.
# Excel workbooks, Python scripts and source databases
# are not included in the public deployment.

ALLOWED_EXTENSIONS = {

    ".html",

    ".htm",

    ".js",

    ".css",

    ".png",

    ".jpg",

    ".jpeg",

    ".svg",

    ".webp",

    ".ico",

    ".woff",

    ".woff2"
}

copied_files = []


def copy_web_files(source, destination):

    for file in source.rglob("*"):

        if not file.is_file():

            continue

        if file.suffix.lower() not in ALLOWED_EXTENSIONS:

            continue

        relative_path = file.relative_to(source)

        target = destination / relative_path

        target.parent.mkdir(

            parents=True,

            exist_ok=True
        )

        shutil.copy2(file, target)

        copied_files.append(target)


copy_web_files(

    DASHBOARD_DIR,

    PUBLIC_DASHBOARD
)

copy_web_files(

    INTERACTIVE_DIR,

    PUBLIC_CHARTS
)

print(
    f"[OK] Web components copied: "
    f"{len(copied_files)}"
)

# ============================================================
# 05. SHARED PLOTLY JAVASCRIPT
# ============================================================

# Provides a local Plotly JavaScript library.
# Avoids dependence on external CDN availability.

from plotly.offline import get_plotlyjs

plotly_js_path = PUBLIC_ASSETS / "plotly.min.js"

plotly_js_path.write_text(

    get_plotlyjs(),

    encoding="utf-8"
)

print("[OK] Plotly JavaScript library prepared.")

# ============================================================
# 06. NORMALIZE LOCAL FILE REFERENCES
# ============================================================

def relative_url(target, origin):

    return os.path.relpath(

        target,

        origin.parent

    ).replace("\\", "/")


def normalize_html(file):

    content = file.read_text(

        encoding="utf-8",

        errors="replace"
    )

    shared_js = relative_url(

        plotly_js_path,

        file
    )

    # Replace external or local Plotly library references.

    content = re.sub(

        r'(<script\b[^>]*\bsrc=["\'])'
        r'[^"\']*plotly[^"\']*\.js'
        r'(?:\?[^"\']*)?(["\'])',

        lambda match: (

            match.group(1)

            + shared_js

            + match.group(2)
        ),

        content,

        flags=re.IGNORECASE
    )

    # Replace absolute Windows file references when
    # the corresponding file exists in the public package.

    def replace_reference(match):

        prefix = match.group(1)

        reference = match.group(2)

        suffix = match.group(3)

        normalized = unquote(

            reference

        ).replace("\\", "/")

        upper = normalized.upper()

        marker = "/OUTPUT/"

        if marker in upper:

            position = upper.index(marker)

            relative = normalized[

                position + len(marker):

            ]

            candidate = PUBLIC_OUTPUT / relative

            if candidate.is_file():

                return (

                    prefix

                    + relative_url(candidate, file)

                    + suffix
                )

        return match.group(0)

    content = re.sub(

        r'(\b(?:href|src)=["\'])'
        r'([^"\']+)'
        r'(["\'])',

        replace_reference,

        content,

        flags=re.IGNORECASE
    )

    file.write_text(

        content,

        encoding="utf-8"
    )


for file in PUBLIC_DIR.rglob("*.html"):

    normalize_html(file)

print("[OK] HTML references normalized.")

# ============================================================
# 07. DARK MODE CSS
# ============================================================

CSS = """
:root {
    --background: #000000;
    --panel: #090e17;
    --card: #101827;
    --border: #243247;
    --text: #f8fafc;
    --muted: #94a3b8;
    --blue: #008cff;
    --cyan: #00e5ff;
    --green: #00d68f;
    --purple: #a855f7;
}

* {
    box-sizing: border-box;
}

body {
    margin: 0;
    background: var(--background);
    color: var(--text);
    font-family: Arial, Helvetica, sans-serif;
}

header {
    padding: 24px 6%;
    border-bottom: 1px solid var(--border);
    background: var(--panel);
}

.brand {
    color: var(--cyan);
    font-size: 26px;
    font-weight: 900;
    letter-spacing: 5px;
}

.brand-subtitle {
    color: var(--muted);
    font-size: 11px;
    letter-spacing: 3px;
    margin-top: 8px;
}

main {
    max-width: 1450px;
    margin: auto;
    padding: 45px 5%;
}

.hero {
    padding: 40px 0 60px;
}

.eyebrow {
    color: var(--cyan);
    font-size: 12px;
    letter-spacing: 3px;
    text-transform: uppercase;
}

h1 {
    font-size: clamp(36px, 6vw, 72px);
    line-height: 1.1;
    max-width: 950px;
    margin: 20px 0;
}

h2 {
    margin-top: 45px;
    font-size: 28px;
}

p {
    color: var(--muted);
    line-height: 1.7;
}

.buttons {
    display: flex;
    flex-wrap: wrap;
    gap: 15px;
    margin-top: 30px;
}

.button {
    display: inline-block;
    padding: 15px 24px;
    border-radius: 8px;
    text-decoration: none;
    font-weight: bold;
    color: white;
    background: var(--blue);
}

.button.secondary {
    background: var(--panel);
    border: 1px solid var(--cyan);
    color: var(--cyan);
}

.grid {
    display: grid;
    grid-template-columns:
        repeat(auto-fit, minmax(230px, 1fr));
    gap: 20px;
    margin: 25px 0;
}

.card {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 25px;
}

.card strong {
    color: var(--cyan);
    font-size: 35px;
    display: block;
    margin-bottom: 12px;
}

.card h3 {
    color: var(--text);
    font-size: 17px;
}

.card a {
    color: var(--cyan);
    text-decoration: none;
}

.card:hover {
    border-color: var(--cyan);
}

.chart-link {
    display: block;
    padding: 12px;
    margin-bottom: 8px;
    background: var(--panel);
    border: 1px solid var(--border);
    border-radius: 6px;
    color: var(--text);
    text-decoration: none;
}

.chart-link:hover {
    border-color: var(--cyan);
    color: var(--cyan);
}

.notice {
    padding: 20px;
    border-left: 3px solid var(--cyan);
    background: var(--panel);
    margin-top: 40px;
}

footer {
    border-top: 1px solid var(--border);
    padding: 30px 6%;
    color: var(--muted);
    font-size: 12px;
}
"""

(PUBLIC_ASSETS / "style.css").write_text(

    CSS,

    encoding="utf-8"
)

# ============================================================
# 08. BUILD INTERACTIVE CHART CATALOG
# ============================================================

published_charts = sorted(

    PUBLIC_CHARTS.rglob("*.html")
)

categories = {}

for chart in published_charts:

    relative = chart.relative_to(PUBLIC_CHARTS)

    category = (

        relative.parts[0]

        if len(relative.parts) > 1

        else "FINANCIAL_ANALYTICS"
    )

    categories.setdefault(

        category,

        []
    ).append(chart)

catalog_sections = []

chart_registry = []

for category, charts in sorted(categories.items()):

    category_title = category.replace(

        "_", " "

    ).title()

    links = []

    for chart in charts:

        chart_title = chart.stem.replace(

            "_", " "

        )

        chart_url = chart.relative_to(

            PUBLIC_DIR

        ).as_posix()

        links.append(

            f'<a class="chart-link" '

            f'href="{html.escape(chart_url)}" '

            f'target="_blank" '

            f'rel="noopener">'

            f'{html.escape(chart_title)}</a>'
        )

        chart_registry.append({

            "Category": category_title,

            "Chart": chart_title,

            "URL": chart_url
        })

    catalog_sections.append(

        f'<section class="card">'

        f'<h3>{html.escape(category_title)}</h3>'

        f'<p>{len(charts)} interactive visualizations</p>'

        + "".join(links)

        + "</section>"
    )

catalog_html = f"""
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport"
          content="width=device-width, initial-scale=1.0">
    <title>FIA | Interactive Chart Library</title>
    <link rel="stylesheet" href="assets/style.css">
</head>
<body>

<header>
    <div class="brand">FIA</div>
    <div class="brand-subtitle">CONSULTING TECH</div>
</header>

<main>

    <div class="eyebrow">Financial Intelligence</div>

    <h1>Interactive Chart Library</h1>

    <p>
        Explore financial performance, predictive forecasting,
        scenario analysis, working capital, profitability
        and investment planning.
    </p>

    <a class="button secondary" href="index.html">
        Return to Home
    </a>

    <div class="grid">

        {''.join(catalog_sections)}

    </div>

</main>

<footer>
    FIA Consulting Tech | Synthetic Financial Data
</footer>

</body>
</html>
"""

(PUBLIC_DIR / "charts.html").write_text(

    catalog_html,

    encoding="utf-8"
)

print("[OK] Public chart catalog created.")

# ============================================================
# 09. BUILD PUBLIC LANDING PAGE
# ============================================================

dashboard_url = (

    "OUTPUT/DASHBOARD/"
    "12_Executive_Dashboard.html"
)

index_html = f"""
<!DOCTYPE html>
<html lang="en">

<head>

    <meta charset="UTF-8">

    <meta name="viewport"
          content="width=device-width, initial-scale=1.0">

    <meta name="description"
          content="FIA Consulting Tech Integrated FP&A
          Financial Intelligence Dashboard.">

    <title>FIA Consulting Tech | Financial Intelligence</title>

    <link rel="stylesheet" href="assets/style.css">

</head>

<body>

<header>

    <div class="brand">FIA</div>

    <div class="brand-subtitle">
        CONSULTING TECH
    </div>

</header>

<main>

    <section class="hero">

        <div class="eyebrow">
            Corporate Finance | Data Science | Analytics
        </div>

        <h1>
            Financial Intelligence &amp; Planning Platform
        </h1>

        <p>
            An integrated financial planning and analytics
            platform combining accounting, predictive
            forecasting, budgeting, scenario analysis,
            business intelligence and financial modeling.
        </p>

        <div class="buttons">

            <a class="button"
               href="{dashboard_url}">
                Launch Executive Dashboard
            </a>

            <a class="button secondary"
               href="charts.html">
                Explore Interactive Charts
            </a>

        </div>

    </section>

    <div class="grid">

        <div class="card">
            <strong>51</strong>
            Financial Months
            <p>October 2023 - December 2027</p>
        </div>

        <div class="card">
            <strong>36</strong>
            Historical Months
            <p>Integrated actual financial performance</p>
        </div>

        <div class="card">
            <strong>3</strong>
            Forecast Months
            <p>Predictive financial forecasting</p>
        </div>

        <div class="card">
            <strong>12</strong>
            Budget Months
            <p>FY2027 annual financial planning</p>
        </div>

        <div class="card">
            <strong>3</strong>
            Financial Scenarios
            <p>Worst, Base and Best Case</p>
        </div>

        <div class="card">
            <strong>{len(published_charts)}</strong>
            Interactive Visualizations
            <p>Plotly financial analytics</p>
        </div>

    </div>

    <h2>Financial Intelligence Capabilities</h2>

    <div class="grid">

        <div class="card">
            <h3>Financial Statements</h3>
            <p>
                Integrated Income Statement,
                Balance Sheet and Cash Flow.
            </p>
        </div>

        <div class="card">
            <h3>Predictive Forecasting</h3>
            <p>
                Time-series forecasting and
                financial driver modeling.
            </p>
        </div>

        <div class="card">
            <h3>Annual Budget</h3>
            <p>
                Driver-based financial planning
                and management assumptions.
            </p>
        </div>

        <div class="card">
            <h3>Scenario Analysis</h3>
            <p>
                Financial simulations under
                alternative business conditions.
            </p>
        </div>

        <div class="card">
            <h3>Break-Even Analysis</h3>
            <p>
                EBITDA, EBIT and EBT break-even
                in revenue and sales orders.
            </p>
        </div>

        <div class="card">
            <h3>Capital Investment</h3>
            <p>
                CAPEX planning, depreciation
                and investment allocation.
            </p>
        </div>

        <div class="card">
            <h3>Working Capital</h3>
            <p>
                DSO, DIO, DPO and
                Cash Conversion Cycle.
            </p>
        </div>

        <div class="card">
            <h3>Customer Analytics</h3>
            <p>
                CAC, LTV, Churn,
                ROI and ROAS.
            </p>
        </div>

        <div class="card">
            <h3>Sensitivity Analysis</h3>
            <p>
                Tornado charts, heatmaps,
                stress tests and 3D surfaces.
            </p>
        </div>

    </div>

    <div class="notice">

        <strong>Demonstration Notice</strong>

        <p>
            This platform uses synthetic financial data
            for educational, analytical and professional
            portfolio demonstration purposes.
            It does not represent the financial statements
            of an actual company.
        </p>

        <p>
            This static edition provides interactive
            visualizations of previously calculated results.
            Server-side Python simulations are not included.
        </p>

    </div>

</main>

<footer>

    FIA Consulting Tech |
    Financial Intelligence &amp; Planning |
    Professional Portfolio

</footer>

</body>

</html>
"""

(PUBLIC_DIR / "index.html").write_text(

    index_html,

    encoding="utf-8"
)

print("[OK] Public landing page created.")

# ============================================================
# 10. NETLIFY CONFIGURATION
# ============================================================

netlify_config = """
[build]
  publish = "."

[[headers]]
  for = "/*"

  [headers.values]
    X-Content-Type-Options = "nosniff"
    Referrer-Policy = "strict-origin-when-cross-origin"
"""

(PUBLIC_DIR / "netlify.toml").write_text(

    netlify_config.strip(),

    encoding="utf-8"
)

# Headers for manual static deployment.

headers = """
/*
  X-Content-Type-Options: nosniff
  Referrer-Policy: strict-origin-when-cross-origin
"""

(PUBLIC_DIR / "_headers").write_text(

    headers.strip(),

    encoding="utf-8"
)

robots = """
User-agent: *
Allow: /
"""

(PUBLIC_DIR / "robots.txt").write_text(

    robots.strip(),

    encoding="utf-8"
)

print("[OK] Netlify configuration created.")

# ============================================================
# 11. VALIDATE INTERNAL HTML LINKS
# ============================================================

class LinkParser(HTMLParser):

    def __init__(self):

        super().__init__()

        self.links = []

    def handle_starttag(self, tag, attrs):

        attributes = dict(attrs)

        for key in ["href", "src"]:

            if key in attributes:

                self.links.append(attributes[key])


link_results = []

for file in PUBLIC_DIR.rglob("*.html"):

    parser = LinkParser()

    parser.feed(

        file.read_text(

            encoding="utf-8",

            errors="replace"
        )
    )

    for reference in parser.links:

        if not reference:

            continue

        if reference.startswith(

            ("#", "data:", "mailto:", "javascript:")

        ):

            continue

        parsed = urlsplit(reference)

        if parsed.scheme in ["http", "https"]:

            continue

        if reference.startswith("//"):

            continue

        if parsed.scheme:

            status = "FAIL"

        else:

            path = unquote(parsed.path)

            if not path:

                continue

            if path.startswith("/"):

                target = PUBLIC_DIR / path.lstrip("/")

            else:

                target = file.parent / path

            target = target.resolve()

            inside_public = target.is_relative_to(

                PUBLIC_DIR.resolve()
            )

            status = (

                "PASS"

                if inside_public and target.exists()

                else "FAIL"
            )

        link_results.append({

            "HTML_File": str(

                file.relative_to(PUBLIC_DIR)
            ),

            "Reference": reference,

            "Status": status
        })

links_df = pd.DataFrame(

    link_results,

    columns=[

        "HTML_File",

        "Reference",

        "Status"
    ]
)

broken_links = links_df.loc[

    links_df["Status"].eq("FAIL")
]

# ============================================================
# 12. PUBLICATION SECURITY CHECK
# ============================================================

BLOCKED_EXTENSIONS = {

    ".xlsx",

    ".xls",

    ".csv",

    ".py",

    ".env",

    ".pem",

    ".key",

    ".db",

    ".sqlite",

    ".pkl",

    ".pickle",

    ".parquet"
}

blocked_files = [

    file

    for file in PUBLIC_DIR.rglob("*")

    if file.is_file()

    and (

        file.suffix.lower() in BLOCKED_EXTENSIONS

        or file.name.startswith(".")
    )
]

public_files = [

    file

    for file in PUBLIC_DIR.rglob("*")

    if file.is_file()
]

total_bytes = sum(

    file.stat().st_size

    for file in public_files
)

total_mb = total_bytes / (1024 ** 2)

# ============================================================
# 13. DEPLOYMENT VALIDATION
# ============================================================

validation = pd.DataFrame([

    {

        "Control": "Root index.html",

        "Status": (

            "PASS"

            if (PUBLIC_DIR / "index.html").exists()

            else "FAIL"
        )
    },

    {

        "Control": "Executive dashboard",

        "Status": (

            "PASS"

            if (PUBLIC_DIR / dashboard_url).exists()

            else "FAIL"
        )
    },

    {

        "Control": "Interactive chart library",

        "Status": (

            "PASS"

            if len(published_charts) > 0

            else "FAIL"
        )
    },

    {

        "Control": "Internal HTML links",

        "Status": (

            "PASS"

            if broken_links.empty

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

        "Control": "Plotly JavaScript",

        "Status": (

            "PASS"

            if plotly_js_path.exists()

            else "FAIL"
        )
    }
])

deployment_ready = validation[

    "Status"

].eq("PASS").all()

# ============================================================
# 14. CREATE DEPLOYMENT ZIP
# ============================================================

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

                arcname=file.relative_to(PUBLIC_DIR)
            )

    print("[OK] Deployment ZIP created.")

else:

    print(

        "[WARNING] ZIP not generated because "

        "deployment validation failed."
    )

# ============================================================
# 15. EXPORT DEPLOYMENT REPORT
# ============================================================

summary = pd.DataFrame([

    ["Module", "14A - Netlify Deployment"],

    ["Publication Type", "Static HTML"],

    ["Interactive Charts", len(published_charts)],

    ["Chart Categories", len(categories)],

    ["Public Files", len(public_files)],

    ["Public Package Size MB", round(total_mb, 2)],

    ["Internal Links Checked", len(links_df)],

    ["Broken Internal Links", len(broken_links)],

    ["Blocked Files", len(blocked_files)],

    ["Original Financial Inputs Modified", 0],

    ["Deployment Ready", str(deployment_ready)],

    ["Publication Completed", "NO - Manual upload required"],

    [

        "Processing Time Seconds",

        round(time.perf_counter() - start_time, 2)
    ]

], columns=["Metric", "Value"])

report_path = (

    VALIDATION_DIR /

    "14A_Netlify_Deployment_Validation.xlsx"
)

with pd.ExcelWriter(

    report_path,

    engine="xlsxwriter"

) as writer:

    for sheet, frame in {

        "Executive_Summary": summary,

        "Validation": validation,

        "Internal_Links": links_df,

        "Broken_Links": broken_links,

        "Chart_Registry": pd.DataFrame(chart_registry)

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

            40
        )

# ============================================================
# 16. SAVE DEPLOYMENT MANIFEST
# ============================================================

manifest = {

    "project": "FIA Consulting Tech",

    "application": "Financial Intelligence Dashboard",

    "deployment": "Netlify Static",

    "charts": len(published_charts),

    "categories": len(categories),

    "public_files": len(public_files),

    "size_mb": round(total_mb, 2),

    "deployment_ready": bool(deployment_ready),

    "publication_completed": False
}

(DEPLOY_DIR / "deployment_manifest.json").write_text(

    json.dumps(

        manifest,

        indent=4
    ),

    encoding="utf-8"
)

# ============================================================
# 17. FORCE GOOGLE CHROME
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

    print(

        "[WARNING] Chrome executable not located."

    )

    print("Open manually in Google Chrome:")

    print(address)

    return False

# ============================================================
# 18. EXECUTIVE SUMMARY
# ============================================================

print("\n" + "=" * 90)

print("MODULE 14A - EXECUTIVE SUMMARY")

print("=" * 90)

print(summary.to_string(index=False))

print("\nVALIDATION")

print(validation.to_string(index=False))

print("\nPUBLICATION DIRECTORY")

print(PUBLIC_DIR)

print("\nDEPLOYMENT ZIP")

print(ZIP_PATH)

print("\nVALIDATION REPORT")

print(report_path)

if deployment_ready:

    print("\n" + "=" * 90)

    print("SUCCESS: NETLIFY PACKAGE GENERATED.")

    print("READY FOR MANUAL CLOUD DEPLOYMENT.")

    print("PUBLICATION DIRECTORY: public")

    print("ORIGINAL FINANCIAL INPUTS MODIFIED: 0")

    print("=" * 90)

    if OPEN_CHROME:

        open_in_chrome(

            (PUBLIC_DIR / "index.html").as_uri()
        )

        open_in_chrome(NETLIFY_URL)

    if os.name == "nt":

        os.startfile(str(DEPLOY_DIR))

else:

    print("\nDEPLOYMENT BLOCKED.")

    print("Review the validation report.")

    if not broken_links.empty:

        print("\nBROKEN LINKS")

        print(broken_links.to_string(index=False))

# ============================================================
# END OF MODULE 14A
# FIA CONSULTING TECH
# ============================================================