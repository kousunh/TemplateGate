import json

import pytest
import yaml

from templategate.cli import main


@pytest.fixture
def declaration(tmp_path):
    path = tmp_path / "edit.yaml"
    path.write_text("""version: 1
task: Update quantity to 120
target: excel
allow:
  - selector: 計画表!B4:B5
    attributes: [value]
    reason: Update quantities
require:
  - id: quantity
    at: 計画表!B4
    equals: 120
    evidence: {source: task, quote: "quantity to 120"}
  - {id: second, at: 計画表!B5, changed: true}
""", encoding="utf-8")
    return path


def test_seal_verify_and_pin(fixtures, declaration, capsys, tmp_path):
    inputs = ["--baseline", str(fixtures["excel_baseline"]), "--declaration", str(declaration)]
    assert main(["declare", *inputs, "--json"]) == 0
    seal = json.loads(capsys.readouterr().out)
    assert seal["digest"].startswith("sha256:") and isinstance(seal["warnings"], list)
    assert main(["declare", *inputs]) == 0
    assert capsys.readouterr().out.strip() == seal["digest"]
    args = ["verify", *inputs, "--candidate", str(fixtures["excel_good"])]
    assert main(args) == 0
    assert capsys.readouterr().out.startswith("SELF-CHECK PASS")
    assert main([*args, "--pin", seal["digest"]]) == 0
    assert capsys.readouterr().out.startswith("PASS (pinned)")
    assert main([*args, "--pin", "sha256:" + "0" * 64]) == 1
    assert "Binding" in capsys.readouterr().out
    output = tmp_path / "report.json"
    assert main([*args, "--report", "json", "--output", str(output),
                 "--policy", str(fixtures["excel_policy"]), "--semantic", "review"]) == 3
    data = json.loads(output.read_text(encoding="utf-8"))
    assert data["kind"] == "verify" and data["digest"] == seal["digest"]
    assert data["policy"]["semantic"]["mode"] == "review"


def test_failed_edit_and_noop(fixtures, declaration, capsys):
    args = ["verify", "--baseline", str(fixtures["excel_baseline"]),
            "--declaration", str(declaration), "--candidate"]
    assert main([*args, str(fixtures["excel_bad"])]) == 1
    assert capsys.readouterr().out.startswith("FAIL")
    assert main([*args, str(fixtures["excel_baseline"])]) == 1
    text = capsys.readouterr().out
    assert "Unused edit" in text and "Unmet" in text


def test_review_and_invalid(fixtures, declaration, capsys):
    raw = yaml.safe_load(declaration.read_text(encoding="utf-8"))
    del raw["require"][0]["evidence"]
    raw["review"] = ["Confirm the unit"]
    declaration.write_text(yaml.safe_dump(raw), encoding="utf-8")
    inputs = ["--baseline", str(fixtures["excel_baseline"]), "--declaration", str(declaration)]
    args = ["verify", *inputs, "--candidate", str(fixtures["excel_good"])]
    assert main(args) == 3
    text = capsys.readouterr().out
    assert text.startswith("NEEDS REVIEW") and "Unresolved" in text and "Confirm the unit" in text
    declaration.write_text("version: 99", encoding="utf-8")
    assert main(["declare", *inputs]) == 2
    assert main(args) == 2
    assert capsys.readouterr().err


def test_invalid_input_combinations():
    assert main(["verify", "--batch", "manifest", "--candidate", "candidate"]) == 2
    assert main(["declare", "--baseline", "baseline"]) == 2
    assert main(["verify", "--baseline", "baseline", "--declaration", "declaration"]) == 2
