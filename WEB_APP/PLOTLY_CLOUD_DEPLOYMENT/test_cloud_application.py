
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
