"""Unit tests for Critical Attributes evaluation engine (SOI-EDC-QC-001 v2.0).

Covers Issues #6 (JS reasons: cross-form reference, complex logic, long code)
and Issue #7 (Alert critical attributes without 'Send message when true/false').
"""

import pytest
from src.critical_attributes import (
    _clean_js_strings_and_comments,
    evaluate_row_critical_attributes,
    get_js_critical_reasons,
    has_complex_js_logic,
    has_cross_form_reference,
    is_long_js_code,
)


def test_clean_js_strings_and_comments():
    expr = 'var x = "hello // world"; // comment\n/* multi\nline */ var y = \'test\';'
    cleaned = _clean_js_strings_and_comments(expr)
    assert "// comment" not in cleaned
    assert "multi" not in cleaned
    assert '""' in cleaned


def test_has_cross_form_reference():
    # Built-in JS object and method calls should NOT trigger cross-form reference
    assert not has_cross_form_reference("Math.round(x)")
    assert not has_cross_form_reference("Date.parse(val)")
    assert not has_cross_form_reference("val.toString()")
    assert not has_cross_form_reference("val.toLowerCase()")
    assert not has_cross_form_reference("val.startsWith('A')")
    assert not has_cross_form_reference("val.contains('A')")
    assert not has_cross_form_reference("multisel.contains(1)")
    assert not has_cross_form_reference("d.getFullYear()")
    assert not has_cross_form_reference("arr.length")
    assert not has_cross_form_reference("x > 10 && y < 20")

    # Cross-form references SHOULD trigger
    assert has_cross_form_reference("$THIS.VS.VSDAT")
    assert has_cross_form_reference("SCR.DM.SEX == 'F'")
    assert has_cross_form_reference("ITEM1.SUBFIELD.VAL")
    assert has_cross_form_reference("EXIT.DS.DSSTDAT != null")


def test_has_complex_js_logic():
    # Simple logic - not complex
    assert not has_complex_js_logic("x > 10")
    assert not has_complex_js_logic("if (x > 10) { return true; } else { return false; }")
    assert not has_complex_js_logic("x > 10 ? 1 : 0")

    # Regular expressions
    assert has_complex_js_logic("new RegExp('^[0-9]+$')")
    assert has_complex_js_logic("/^[A-Z]{3}$/.test(val)")
    assert has_complex_js_logic("val.match(/abc/)")

    # Nested if / else if
    assert has_complex_js_logic("if (x > 10) {} else if (x > 5) {}")
    assert has_complex_js_logic("if (a) { if (b) { return 1; } }")

    # Nested ternary
    assert has_complex_js_logic("a ? 1 : b ? 2 : 3")

    # Loops, switch, or nested functions
    assert has_complex_js_logic("for (var i = 0; i < 5; i++) {}")
    assert has_complex_js_logic("while (x > 0) { x--; }")
    assert has_complex_js_logic("switch (val) { case 1: break; }")
    assert has_complex_js_logic("function sameDay(d1, d2) { return true; }")


def test_is_long_js_code():
    # Short code
    assert not is_long_js_code("x > 10 && y < 20")
    assert not is_long_js_code("AETERM != null && AESER == 1")

    # Long characters (>= 150 chars)
    long_chars = "x = " + " + ".join([f"item_{i}" for i in range(25)])
    assert is_long_js_code(long_chars)

    # Multi-line (>= 4 non-empty lines)
    multiline = "var a = 1;\nvar b = 2;\nvar c = 3;\nreturn a + b + c;"
    assert is_long_js_code(multiline)


def test_get_js_critical_reasons():
    # None
    assert get_js_critical_reasons("x > 10") == []

    # Single reason
    assert get_js_critical_reasons("EXIT.DS.DSSTDAT != null") == ["cross-form reference"]
    assert get_js_critical_reasons("if (a) { return 1; } else if (b) { return 2; }") == ["complex logic"]
    assert get_js_critical_reasons("var a = 1;\nvar b = 2;\nvar c = 3;\nreturn a + b + c;") == ["long code"]

    # Multiple reasons
    combo = "var ref = EXIT.DS.DSSTDAT;\nif (ref != null) {\n  return 1;\n} else if (ref == 0) {\n  return 0;\n}"
    reasons = get_js_critical_reasons(combo)
    assert reasons == ["cross-form reference", "complex logic", "long code"]


def test_evaluate_items_and_groups():
    headers = [
        "Item OID",
        "Type",
        "Show/Hide on simple condition",
        "Show/Hide on advanced condition",
        "Enable edit for roles",
        "Show to roles",
    ]

    # Standard row with default roles
    row_standard = ["ITEM_1", "Text", "", "", "All roles", "All roles"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Items and Groups", headers, row_standard)
    assert crit is None
    assert method == "Configuration Review"

    # Function type item
    row_func = ["ITEM_2", "Function", "", "", "All roles", "All roles"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Items and Groups", headers, row_func)
    assert crit == "Type"
    assert method is None

    # Simple show/hide condition (without cross-form reference)
    row_sh = ["ITEM_3", "Text", "AGE > 18", "", "All roles", "All roles"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Items and Groups", headers, row_sh)
    assert crit == "Show/Hide on simple condition"
    assert method is None

    # Simple show/hide condition (with cross-form reference)
    row_sh_cf = ["ITEM_3B", "Text", "$THIS.DM.AGE > 18", "", "All roles", "All roles"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Items and Groups", headers, row_sh_cf)
    assert crit == "Show/Hide on simple condition (cross-form reference)"
    assert method is None

    # Restricted role
    row_role = ["ITEM_4", "Text", "", "", "Investigator", "All roles"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Items and Groups", headers, row_role)
    assert crit == "Enable edit for roles"
    assert method is None


def test_evaluate_events_and_activities():
    headers = ["Event OID", "Event Name", "Visibility condition"]

    # No visibility condition
    crit, method = evaluate_row_critical_attributes("Viedoc - Events", headers, ["EV1", "Visit 1", ""])
    assert crit is None
    assert method == "Configuration Review"

    # With simple visibility condition
    crit, method = evaluate_row_critical_attributes("Viedoc - Events", headers, ["EV2", "Visit 2", "SEX == 1"])
    assert crit == "Visibility condition"
    assert method is None

    # With cross-form visibility condition
    crit, method = evaluate_row_critical_attributes("Viedoc - Events", headers, ["EV3", "Visit 3", "SCR.DM.SEX == 1"])
    assert crit == "Visibility condition (cross-form reference)"
    assert method is None

    # Activities sheet with complex logic
    crit, method = evaluate_row_critical_attributes(
        "Viedoc - Activities", headers, ["ACT1", "Act 1", "a ? 1 : b ? 2 : 3"]
    )
    assert crit == "Visibility condition (complex logic)"
    assert method is None


def test_evaluate_forms_and_codelists():
    headers = ["Form OID", "Form Name", "Item visibility"]
    # Form with default Item visibility == "All"
    crit, method = evaluate_row_critical_attributes("Viedoc - Forms", headers, ["FORM1", "Demographics", "All"])
    assert crit is None
    assert method == "Configuration Review"

    # Form with Item visibility != "All" triggers critical attribute (Issue #9)
    crit, method = evaluate_row_critical_attributes("Viedoc - Forms", headers, ["FORM2", "Medical History", "Roles"])
    assert crit == "Item visibility"
    assert method is None

    # Form with lowercase/missing item visibility
    crit, method = evaluate_row_critical_attributes("Viedoc - Forms", headers, ["FORM3", "Vitals", "all"])
    assert crit is None
    assert method == "Configuration Review"

    cl_headers = ["Code List ID", "Data Type", "Code", "Text"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Code lists", cl_headers, ["CL1", "Integer", "1", "Male"])
    assert crit is None
    assert method == "Configuration Review"


def test_evaluate_functions():
    headers = ["Function ID", "JavaScript Expression"]

    # Issue #10: Simple math function - no JS reasons -> critical attribute is None, but method is None (must be reviewed)
    row_simple = ["FN1", "Math.round(WEIGHT / (HEIGHT * HEIGHT))"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Functions", headers, row_simple)
    assert crit is None
    assert method is None

    # Function with cross-form reference -> critical factor kept, method is None
    row_cross = ["FN2", "$THIS.VS.HEIGHT * 100"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Functions", headers, row_cross)
    assert crit == "JavaScript Expression (cross-form reference)"
    assert method is None

    # Function with long code -> critical factor kept, method is None
    row_long = ["FN3", "var a = 1;\nvar b = 2;\nvar c = 3;\nvar d = 4;\nreturn a + b + c + d;"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Functions", headers, row_long)
    assert crit == "JavaScript Expression (long code)"
    assert method is None


def test_evaluate_data_checks():
    headers = ["OID", "Check Name", "True Expression", "Allows form save"]

    # Standard check, allows save Yes
    row_std = ["RC_01", "Age check", "AGE < 18", "Yes"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Data Checks", headers, row_std)
    assert crit is None
    assert method == "Configuration Review"

    # Cross-form reference in expression
    row_cross = ["RC_02", "Visit date", "$THIS.VS.VSDAT > SCR.DM.BRTHDAT", "Yes"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Data Checks", headers, row_cross)
    assert crit == "True Expression (cross-form reference)"
    assert method is None

    # Blocking query (Allows form save == No)
    row_block = ["RC_03", "Required check", "VAL == null", "No"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Data Checks", headers, row_block)
    assert crit == "Allows form save"
    assert method is None

    # Both complex JS and blocking query
    row_both = [
        "RC_04",
        "Complex blocker",
        "var ref = EXIT.DS.DSSTDAT;\nif (ref != null) {\n  return 1;\n} else if (ref == 0) {\n  return 0;\n}",
        "No",
    ]
    crit, method = evaluate_row_critical_attributes("Viedoc - Data Checks", headers, row_both)
    assert crit == "True Expression (cross-form reference, complex logic, long code), Allows form save"
    assert method is None

    # Special rule: _NOFUTURE checks never require dynamic subject testing
    row_nofuture = ["RC_DATE_NOFUTURE", "Future date check", "$THIS.VS.VSDAT > new Date()", "No"]
    crit, method = evaluate_row_critical_attributes("Viedoc - Data Checks", headers, row_nofuture)
    assert crit is None
    assert method == "Configuration Review"


def test_evaluate_alerts_issue7():
    """Verifies Issue #7: Alert critical attributes do NOT show 'Send message when true/false',
    only other attributes if applicable, while preserving dynamic testing (method is None).
    """
    headers = ["Alert ID", "Alert Name", "Send message when TRUE/FALSE", "Condition"]

    # Active alert with simple condition:
    # Critical Attributes should be None (NOT 'Send message when true/false'), method should be None (dynamic testing)
    crit, method = evaluate_row_critical_attributes(
        "Viedoc - Alerts", headers, ["ALT1", "Simple Alert", "TRUE", "AGE > 18"]
    )
    assert crit is None
    assert method is None

    # Active alert with cross-form reference condition:
    crit, method = evaluate_row_critical_attributes(
        "Viedoc - Alerts", headers, ["ALT2", "Cross Alert", "TRUE", "$THIS.VS.VSDAT != null"]
    )
    assert crit == "Condition (cross-form reference)"
    assert method is None

    # Active alert with complex logic condition:
    crit, method = evaluate_row_critical_attributes(
        "Viedoc - Alerts", headers, ["ALT3", "Complex Alert", "TRUE", "if (a) { return 1; } else if (b) { return 0; }"]
    )
    assert crit == "Condition (complex logic)"
    assert method is None


def test_evaluate_modified_qc_method_issue17():
    """Verifies Issue #17: MODIFIED rows determine QC Method from changed attributes only."""
    from src.critical_attributes import evaluate_modified_qc_method

    item_headers = [
        "Form ID",
        "Item group ID",
        "Item ID",
        "Type",
        "Label width",
        "Show on simple condition",
        "Enable edit for roles",
    ]
    # Item has an existing visibility condition, but only non-critical 'Label width' changed
    row_with_vis = ["DM", "DMG", "AGE", "Text", "200", "SEX == 1", "All roles"]
    crit, full_method = evaluate_row_critical_attributes("Viedoc - Items and Groups", item_headers, row_with_vis)
    assert crit == "Show on simple condition"
    assert full_method is None  # NEW row still evaluates all attributes

    mod_method_noncrit = evaluate_modified_qc_method(
        "Viedoc - Items and Groups", item_headers, row_with_vis, ["Label width"]
    )
    assert mod_method_noncrit == "Configuration Review"

    # Item has a Function type and its Type changed (critical)
    row_func = ["VS", "VSG", "BMI", "Function", "100", "", "All roles"]
    assert evaluate_modified_qc_method(
        "Viedoc - Items and Groups", item_headers, row_func, ["Type"]
    ) is None

    # Previously active visibility condition was REMOVED/cleared (critical)
    row_vis_removed = ["DM", "DMG", "AGE", "Text", "100", "", "All roles"]
    assert evaluate_modified_qc_method(
        "Viedoc - Items and Groups", item_headers, row_vis_removed, ["Show on simple condition"]
    ) is None

    # Events: Visibility condition removed vs non-critical label change
    ev_headers = ["Study event ID", "Name", "Visibility condition"]
    assert evaluate_modified_qc_method(
        "Viedoc - Events", ev_headers, ["EV1", "Visit 1 Renamed", "SEX == 1"], ["Name"]
    ) == "Configuration Review"
    assert evaluate_modified_qc_method(
        "Viedoc - Events", ev_headers, ["EV1", "Visit 1", ""], ["Visibility condition"]
    ) is None

    # Active Viedoc - Alerts exception: always dynamic testing regardless of changed field
    alert_headers = ["Internal description of alert", "Action type", "Condition", "Message subject"]
    assert evaluate_modified_qc_method(
        "Viedoc - Alerts", alert_headers, ["ALT1", "Send email", "AGE > 18", "New subject"], ["Message subject"]
    ) is None

    # _NOFUTURE Data Check exception: always Configuration Review
    dc_headers = ["OID", "True Expression", "Allows form save", "Error message"]
    assert evaluate_modified_qc_method(
        "Viedoc - Data Checks", dc_headers, ["RC_DATE_NOFUTURE", "DT > new Date()", "No", "Msg"], ["True Expression"]
    ) == "Configuration Review"
    assert evaluate_modified_qc_method(
        "Viedoc - Data Checks", dc_headers, ["RC_DATE_CHECK", "DT > new Date()", "Yes", "Msg"], ["Error message"]
    ) == "Configuration Review"
    assert evaluate_modified_qc_method(
        "Viedoc - Data Checks", dc_headers, ["RC_DATE_CHECK", "DT > new Date()", "No", "Msg"], ["Allows form save"]
    ) is None

