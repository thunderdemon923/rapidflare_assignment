from pathlib import Path
import pytest
from ingest import normalise, product_type, KNOWN_SPEC_TYPES


def test_number_with_thousands_separator():
    assert normalise("1,705 TOPS") == (1705, "TOPS", None, None)


def test_range_and_unit():
    assert normalise("15–60 W") == ("15–60", "W", 15.0, 60.0)


def test_yes_is_preserved():
    assert normalise("Yes") == ("Yes", None, None, None)


def test_zero_is_not_blank():
    assert normalise("0") == (0, None, None, None)


def test_descriptive_value_is_preserved():
    assert normalise("Depends on power mode") == ("Depends on power mode", None, None, None)


def test_product_type_rule_system():
    records = [{"attribute": "Ethernet Ports", "raw_value": "4", "spec_type": "I/O"}]
    assert product_type(records) == "System"


def test_product_type_rule_module_default():
    assert product_type([]) == "Module / Dev Kit"


def test_known_spec_types_are_available():
    assert "Performance" in KNOWN_SPEC_TYPES
    assert "Environmental" in KNOWN_SPEC_TYPES


@pytest.mark.integration
def test_generated_catalog_has_expected_product_count():
    """Run after ingest.py: pytest tests/ -m integration."""
    import pandas as pd
    path = Path("output/catalog.xlsx")
    if not path.exists():
        pytest.skip("Run the ingestion pipeline first to create output/catalog.xlsx")
    catalog = pd.read_excel(path, sheet_name="Catalog")
    assert len(catalog) == 20
    assert catalog["name"].is_unique


@pytest.mark.integration
def test_reference_spot_checks_when_catalog_exists():
    """Checks key facts from the supplied shared context against parsed PDFs."""
    import pandas as pd
    path = Path("output/catalog.xlsx")
    if not path.exists():
        pytest.skip("Run the ingestion pipeline first to create output/catalog.xlsx")
    catalog = pd.read_excel(path, sheet_name="Catalog").set_index("name")
    checks = [
        ("Neousys NRU-120S", "Min Operating Temp (device)", -25),
        ("Neousys NRU-120S", "Max Power Consumption", 30),
    ]
    for product, column, expected in checks:
        if product in catalog.index and column in catalog.columns:
            assert catalog.loc[product, column] == expected


def test_description_dgpu_capability_is_not_confused_with_power_qualifier():
    from ingest import parse_description
    warnings = []
    text = ("IGX Orin MicroATX board kit with dGPU support; "
            "up to 125 W without dGPU; 10-year lifecycle (until 2033).")
    rows = parse_description(text, "igx.pdf", warnings)
    values = {r["attribute"]: r["raw_value"] for r in rows}
    assert values["dGPU Support"] == "Yes"
    assert values["Lifecycle Year"] == "2033"
    assert values["Power (description)"] == "up to 125 W"


def test_explicit_no_dgpu_support_is_preserved():
    from ingest import parse_description
    rows = parse_description("IGX module; no dGPU support.", "igx.pdf", [])
    assert [r["raw_value"] for r in rows if r["attribute"] == "dGPU Support"] == ["No"]
