"""Check the Steppe Zero input and expression tabs without changing them."""

import argparse
from collections import defaultdict
import csv
import io
import math
import re
from urllib.parse import urlencode
from urllib.request import urlopen

WORKBOOK_ID = "1uxHzdkGqnOcCx97q8r-d02dafD_lkRDajSzejNCcrIw"
# Read the same input tabs as ImportData.py, using the editable workbook copy.
INPUT_TABS = (
    "key_assumptions_data",
    "electricity_data_test",
    "heating_data_test",
    "transport_data_test",
)
EXPRESSION_TAB = "heating_expressions"
SCENARIO = "Current Accounts"
REGION = "Astana"


def load_rows(tab):
    """Read the editable workbook using the same CSV export style as ImportData."""
    query = urlencode({"tqx": "out:csv", "headers": 1, "sheet": tab})
    url = f"https://docs.google.com/spreadsheets/d/{WORKBOOK_ID}/gviz/tq?{query}"
    with urlopen(url, timeout=30) as response:
        content = response.read().decode("utf-8-sig")
    return list(csv.DictReader(io.StringIO(content)))


def clean_expressions(rows, scenario=SCENARIO):
    """Return enabled rows and reject incomplete or duplicate destinations."""
    columns = ("Branch", "Variable", "Units", "Scenario", "Expression", "Status")
    if not rows:
        raise ValueError("The expressions tab is empty.")
    missing = set(columns) - rows[0].keys()
    if missing:
        raise ValueError(f"Missing expression columns: {', '.join(sorted(missing))}")

    # Only rows marked Ready are candidates for writing to LEAP.
    ready_rows = []
    destinations = set()
    # The header is row 1, so data starts at spreadsheet row 2.
    for row_number, row in enumerate(rows, start=2):
        fields = {column: (row[column] or "").strip() for column in columns}
        if fields["Status"].casefold() != "ready":
            continue
        if not all(fields.values()):
            raise ValueError(f"Row {row_number}: fill every required column on a Ready row.")
        if fields["Scenario"].casefold() != scenario.casefold():
            continue
        target = (fields["Branch"], fields["Variable"])
        key = tuple(value.casefold() for value in target)
        if key in destinations:
            raise ValueError(f"Row {row_number}: duplicate destination {target}.")
        destinations.add(key)
        ready_rows.append(fields)
    return ready_rows


def unit_key(unit):
    """Group common spelling variants while preserving distinct units and scales."""
    unit = " ".join(unit.strip().split())
    aliases = {
        "m²": "m²",
        "m2": "m²",
        "square meter": "m²",
        "square meters": "m²",
        "square metre": "m²",
        "square metres": "m²",
        "%": "percent",
        "percent": "percent",
        "percentage": "percent",
    }
    return aliases.get(unit.casefold(), unit)


def destination(branch, variable):
    # Match ImportData.py: Key Assumption values go into Activity Level.
    branch = branch.casefold().strip("\\")
    for prefix in ("key assumption\\", "key assumptions\\", "key\\"):
        if branch.startswith(prefix):
            return ("key\\" + branch[len(prefix):], "activity level")
    return branch, variable.casefold()


def audit_inputs(tables, expressions, scenario=SCENARIO):
    """Report issues on source rows and compare units only for the same destination."""
    issues = []
    units = defaultdict(dict)
    values = defaultdict(dict)
    required = {"Branch", "Variable", "Scenario", "Units", "Year", "Value", "Data status"}

    # Check each tab before comparing records across tabs.
    for tab, rows in tables.items():
        if not rows or not required.issubset(rows[0]):
            missing = required - rows[0].keys() if rows else required
            issues.append(f"{tab}: missing columns or input rows ({', '.join(sorted(missing))}).")
            continue

        for row_number, source_row in enumerate(rows, start=2):
            row = {column: (source_row.get(column) or "").strip() for column in required}
            if not any(row.values()):
                continue
            # Skip rows marked as references or excluded from the import.
            if row["Data status"].casefold() == "not a leap input" or row["Variable"].casefold() == "reference":
                continue
            if row["Scenario"] and row["Scenario"].casefold() != scenario.casefold():
                continue
            location = f"{tab} row {row_number}"
            missing = [name for name in ("Branch", "Variable", "Scenario", "Value") if not row[name]]
            if missing:
                issues.append(f"{location}: missing {', '.join(missing)}.")
                continue

            target = destination(row["Branch"], row["Variable"])
            unit = unit_key(row["Units"])
            units[target].setdefault(unit, location)
            year = row["Year"]
            if not re.fullmatch(r"[0-9]{4}", year) or not 1900 <= int(year) <= 2200:
                issues.append(f"{location}: year {year!r} should be a four-digit year.")
                year = None

            # Check number formatting before removing commas or a percent sign.
            value = row["Value"]
            number_text = value.removesuffix("%").strip()
            if "," in number_text and not re.fullmatch(
                r"[+-]?[0-9]{1,3}(?:,[0-9]{3})+(?:\.[0-9]+)?", number_text
            ):
                issues.append(f"{location}: check number formatting in {value!r}.")
                continue
            try:
                numeric = float(number_text.replace(",", ""))
            except ValueError:
                numeric = math.nan
            if not math.isfinite(numeric):
                issues.append(f"{location}: {value!r} is not a finite numeric value.")
                continue

            percent_unit = unit == "percent" or unit.casefold() in {"share", "% share"}
            if value.endswith("%") and unit and not percent_unit:
                issues.append(f"{location}: percentage value has units {row['Units']!r}.")
            if unit.casefold() in {"share", "% share"} and not 0 <= numeric <= 100:
                issues.append(f"{location}: share must be between 0 and 100.")
            if year:
                values[target, year, unit].setdefault(numeric, location)

    # Compare units only when records feed the same LEAP input.
    for target, found in units.items():
        if len(found) > 1:
            details = ", ".join(f"{unit or '(blank)'} at {location}" for unit, location in found.items())
            issues.append(f"{target[0]}: {target[1]} has inconsistent input units ({details}).")

    # Flag different values reported for the same input, year and unit.
    for (target, year, _unit), found in values.items():
        if len(found) > 1:
            locations = ", ".join(found.values())
            issues.append(f"{target[0]}: {target[1]} has competing {year} values ({locations}).")

    # Check whether source units match the units expected by Ready expressions.
    for row in expressions:
        target = destination(row["Branch"], row["Variable"])
        expected = unit_key(row["Units"])
        for unit, location in units.get(target, {}).items():
            if not unit:
                issues.append(
                    f"{location}: missing input units for {row['Branch']}: {row['Variable']} "
                    f"(expected {row['Units']!r})."
                )
            elif unit != expected:
                issues.append(
                    f"{location}: input unit {unit!r} differs from expression unit "
                    f"{row['Units']!r} for {row['Branch']}: {row['Variable']}."
                )

    return issues


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--tab", default=EXPRESSION_TAB)
    parser.add_argument(
        "--expressions-only", action="store_true", help="Skip the observation tabs."
    )
    args = parser.parse_args()
    rows = clean_expressions(load_rows(args.tab))
    print(f"{len(rows)} Ready expression(s) for {REGION}, {SCENARIO}.")
    for row in rows:
        print(f"{row['Branch']}: {row['Variable']} <- {row['Expression']}")

    if not args.expressions_only:
        tables = {tab: load_rows(tab) for tab in INPUT_TABS}
        issues = audit_inputs(tables, rows)
        print(f"{len(issues)} input issue(s) to review for {SCENARIO}.")
        for issue in issues:
            print(f"- {issue}")


if __name__ == "__main__":
    main()
