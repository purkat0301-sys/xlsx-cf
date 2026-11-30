from pathlib import Path
from xlsx_cf.scan import scan

EX = Path(__file__).resolve().parents[1] / "examples"


def test_clean():
    assert scan(EX / "clean.xlsx") == []


def test_rules():
    findings = scan(EX / "rules.xlsx")
    assert len(findings) == 2
    by_ref = {f.ref: f for f in findings}
    amount = by_ref["A2:A20"]
    assert amount.sheet == "Orders"
    assert amount.type == "cellIs"
    assert amount.operator == "greaterThan"
    assert amount.formula == "100"
    assert amount.priority == "1"
    status = by_ref["B2:B20"]
    assert status.type == "containsText"
    assert "held" in status.formula
