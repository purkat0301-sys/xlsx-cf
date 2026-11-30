import json
from pathlib import Path
from xlsx_cf.cli import main

EX = Path(__file__).resolve().parents[1] / "examples"


def test_clean():
    assert main([str(EX / "clean.xlsx")]) == 0


def test_rules(capsys):
    assert main([str(EX / "rules.xlsx"), "--format", "json"]) == 0
    data = json.loads(capsys.readouterr().out)
    assert data["rules"] == 2


def test_missing():
    assert main(["/no/file.xlsx"]) == 2
