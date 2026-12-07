"""Preview or apply enabled expressions to the open Steppe Zero area."""

import math
from pathlib import Path
import sys

# Allow both direct execution from this folder and import by a future main script.
if not __package__ and "__file__" in globals():
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from CleanData.CleanData import EXPRESSION_TAB, REGION, SCENARIO, clean_expressions


def input_variable(leap, branch_path, variable_name):
    if not leap.Branches.Exists(branch_path):
        raise ValueError(f"Branch not found: {branch_path}")
    branch = leap.Branch(branch_path)
    if not branch.VariableExists(variable_name):
        raise ValueError(f"Variable not found: {branch_path}: {variable_name}")
    # LEAP only accepts expressions on input variables.
    var = branch.Variable(variable_name)
    if not var.IsData:
        raise ValueError(f"Not an input variable: {branch_path}: {variable_name}")
    return var


def configure_expressions(leap, rows, *, apply=False, replace_existing=False):
    """Validate all Ready rows before writing any expressions."""
    # Use the region and scenario already active after ImportData.py.
    region = leap.ActiveRegion
    scenario = leap.ActiveScenario
    region_name = str(getattr(region, "Name", region))
    scenario_name = str(getattr(scenario, "Name", scenario))
    if (region_name.casefold(), scenario_name.casefold()) != (
        REGION.casefold(), SCENARIO.casefold()
    ):
        raise ValueError(
            f"Select {REGION} and {SCENARIO} in LEAP first. "
            f"Currently selected: {region_name}, {scenario_name}."
        )

    print(f"Area: {leap.ActiveArea} | Region: {REGION} | Scenario: {SCENARIO}")
    base_year = leap.BaseYear
    changes = []

    # Check all Ready rows before writing any expressions.
    for row in rows:
        label = f"{row['Branch']}: {row['Variable']}"
        target = input_variable(leap, row["Branch"], row["Variable"])
        # This pilot supports direct links. A link keeps the input in one place.
        expression = row["Expression"]
        source_path, separator, source_name = expression.partition(":")
        if not separator or source_name.strip() != "Activity Level":
            raise ValueError(f"{label}: expected a direct link to Activity Level.")
        if (source_path.strip().casefold(), source_name.strip().casefold()) == (
            row["Branch"].casefold(), row["Variable"].casefold()
        ):
            raise ValueError(f"{label}: an expression cannot refer to itself.")
        source = input_variable(leap, source_path.strip(), source_name.strip())
        # A direct link copies the number as-is, so units and scale must match.
        if (target.DataUnitID, target.Scale) != (source.DataUnitID, source.Scale):
            raise ValueError(
                f"{label}: unit or scale differs from the source "
                f"({target.DataUnitText} vs {source.DataUnitText})."
            )
        if str(target.DataUnitText).strip().casefold() != row["Units"].casefold():
            raise ValueError(
                f"{label}: workbook expects {row['Units']}, "
                f"but LEAP displays {target.DataUnitText}."
            )
        # Check that the source has a usable value in LEAP's base year.
        source_value = float(source.Value(base_year))
        if not str(source.Expression or "").strip() or not math.isfinite(source_value) or source_value <= 0:
            raise ValueError(f"{label}: source needs a positive value in {base_year}.")

        # Keep existing numbers and formulas unless replacement was requested.
        current = str(target.Expression or "").strip()
        if current == expression:
            print(f"Already configured: {label}")
            continue
        if current and not replace_existing:
            print(f"Review existing value: {label}")
            print(f"  Current: {current}\n  Proposed: {expression}")
            continue

        print(f"{'Apply' if apply else 'Preview'}: {label} = {expression}")
        print(f"  Source value in {base_year}: {source_value:g} {row['Units']}")
        changes.append((target, label, expression, current, source_value))

    # Write only when requested, then check the calculated value.
    if apply:
        for target, label, expression, current, expected in changes:
            try:
                target.Expression = expression
                actual = float(target.Value(base_year))
                if not math.isclose(actual, expected, rel_tol=1e-9, abs_tol=1e-9):
                    raise ValueError(f"{label}: expected {expected:g}, found {actual:g}.")
            except Exception:
                # Restore the old expression if this change fails its check.
                target.Expression = current
                raise
            print(f"Verified in {base_year}: {label} = {actual:g}")
    return len(changes)


# %% Run after ImportData.py in the same interactive window
if __name__ == "__main__":
    if not all(name in globals() for name in ("leap", "load_branches", "url")):
        raise RuntimeError(
            "Run AllBranches.py and ImportData.py in this interactive window first."
        )

    # Load only the expression instructions. The source values are already in LEAP.
    expression_data = load_branches(url, EXPRESSION_TAB)
    expression_rows = clean_expressions(expression_data.fillna("").to_dict("records"))

    # Leave existing values in place unless you have reviewed the proposed replacement.
    count = configure_expressions(leap, expression_rows, apply=True, replace_existing=False)
    print(f"{count} expression(s) applied.")
