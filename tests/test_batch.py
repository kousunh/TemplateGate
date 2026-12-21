import hashlib
import json
import shutil

import pytest
import yaml

from templategate.cli import main


@pytest.fixture
def batch(tmp_path, fixtures):
    (tmp_path / "in").mkdir()
    (tmp_path / "out").mkdir()
    for name in ("a", "b", "c"):
        shutil.copyfile(fixtures["excel_baseline"], tmp_path / f"in/{name}.xlsx")
        candidate = "excel_baseline" if name == "c" else "excel_good"
        shutil.copyfile(fixtures[candidate], tmp_path / f"out/{name}.xlsx")
    declaration = """version: 1
task: Update quantities
allow:
  - selector: 計画表!B4:B5
    attributes: [value]
    reason: New quantities
require:
  - {id: quantity, at: 計画表!B4, changed: true}
  - {id: second, at: 計画表!B5, changed: true}
"""
    (tmp_path / "default.yaml").write_text(declaration, encoding="utf-8")
    (tmp_path / "other.yaml").write_text(declaration.replace("New quantities", "Second quantity"), encoding="utf-8")
    return tmp_path / "batch.yaml", {
        "version": 1, "declaration": "default.yaml",
        "cover": {"dir": "in", "pattern": "*.xlsx"},
        "items": [
            {"baseline": "in/a.xlsx", "candidate": "out/a.xlsx"},
            {"baseline": "in/b.xlsx", "candidate": "out/b.xlsx",
             "declaration": "other.yaml", "reason": "Second quantity"},
            {"baseline": "in/c.xlsx", "candidate": "out/c.xlsx",
             "unchanged": True, "reason": "Already current"},
        ],
    }


def _write(batch):
    path, raw = batch
    path.write_text(yaml.safe_dump(raw), encoding="utf-8")
    return ["--batch", str(path)]


def _verify(batch, capsys, code, *options):
    assert main(["verify", *_write(batch), "--report", "json", *options]) == code
    return json.loads(capsys.readouterr().out)


def test_batch_digest_and_exceptions(batch, capsys):
    path, raw = batch
    assert main(["declare", *_write(batch), "--json"]) == 0
    pin = json.loads(capsys.readouterr().out)["digest"]
    data = _verify(batch, capsys, 0, "--pin", pin)
    assert data["kind"] == "verify-batch" and data["assurance"] == "pinned"
    assert data["summary"] == {"pass": 3, "fail": 0, "review": 0, "exceptions": 2}
    assert [i["exception"] for i in data["items"]] == [None, "declaration", "unchanged"]
    digests = [i["result"]["digest"] for i in data["items"][:2]]
    digests.append("unchanged:" + hashlib.sha256((path.parent / "in/c.xlsx").read_bytes()).hexdigest())
    payload = json.dumps({"manifest": raw, "items": digests}, sort_keys=True,
                         separators=(",", ":"), ensure_ascii=False).encode()
    assert pin == "sha256:" + hashlib.sha256(payload).hexdigest()
    assert main(["verify", *_write(batch)]) == 0
    text = capsys.readouterr().out
    assert text.startswith("SELF-CHECK PASS") and "Already current" in text and "Second quantity" in text
    raw["items"][2]["reason"] = "Revised reason"
    changed = _verify(batch, capsys, 1, "--pin", pin)
    assert changed["assurance"] == "self" and changed["digest"] != pin


@pytest.mark.parametrize("index,key,value", [
    (1, "reason", ""), (2, "reason", None), (2, "unchanged", "yes"),
    (2, "declaration", "other.yaml"), (0, "skip", True),
    (1, "baseline", "in/./a.xlsx"), (1, "candidate", "out/../out/a.xlsx"),
])
def test_bad_manifest(batch, index, key, value, capsys):
    row = batch[1]["items"][index]
    if value is None:
        del row[key]
    else:
        row[key] = value
    for command in ("declare", "verify"):
        assert main([command, *_write(batch)]) == 2
        assert capsys.readouterr().err


def test_unlisted(batch, capsys):
    batch[1]["items"].pop()
    assert main(["declare", *_write(batch), "--json"]) == 0
    assert "c.xlsx" in json.loads(capsys.readouterr().out)["warnings"][0]
    data = _verify(batch, capsys, 1)
    assert data["summary"]["fail"] == 0
    assert data["unlisted"] == [str(batch[0].parent / "in/c.xlsx")]


def test_review_then_missing_candidate(batch, capsys):
    root = batch[0].parent
    with (root / "other.yaml").open("a", encoding="utf-8") as file:
        file.write("review: [Confirm unit]\n")
    data = _verify(batch, capsys, 3)
    assert data["summary"]["review"] == 1
    (root / "out/a.xlsx").unlink()
    assert main(["declare", *_write(batch), "--json"]) == 0
    pin = json.loads(capsys.readouterr().out)["digest"]
    data = _verify(batch, capsys, 1, "--pin", pin)
    assert data["assurance"] == "pinned"
    assert data["items"][0]["result"]["status"] == "fail"
    assert data["summary"]["review"] == data["summary"]["fail"] == 1


def test_unchanged_change_and_degradation(batch, capsys, monkeypatch, fixtures):
    shutil.copyfile(fixtures["excel_good"], batch[0].parent / "out/c.xlsx")
    assert main(["verify", *_write(batch)]) == 1
    assert "Already current" in capsys.readouterr().out
    monkeypatch.setattr("templategate.batch.diff_report", lambda *args: ([], {"candidate": "damage"}))
    data = _verify(batch, capsys, 1)
    assert data["items"][2]["result"]["degraded"] == {"candidate": "damage"}


def test_manifest_policy_and_override(batch, capsys, fixtures):
    path, raw = batch
    raw["policy"] = "deny.yaml"
    (path.parent / "deny.yaml").write_text("version: 1\ntarget: excel\nallow: []\n", encoding="utf-8")
    assert _verify(batch, capsys, 1)["summary"]["fail"] == 2
    assert main(["verify", *_write(batch)]) == 1
    assert "Human policy failed" in capsys.readouterr().out
    # The manifest's policy was sealed with it; another cannot take its place.
    assert main(["verify", *_write(batch), "--policy", str(fixtures["excel_policy"])]) == 2
    assert "cannot replace" in capsys.readouterr().err
    assert _verify(batch, capsys, 1, "--policy", str(path.parent / "deny.yaml"))["status"] == "fail"


def test_unchanged_only_seals_without_candidate(batch, capsys):
    path, raw = batch
    raw["items"] = raw["items"][2:]
    del raw["declaration"], raw["cover"]
    root = path.parent
    (root / "out/c.xlsx").unlink()
    assert main(["declare", *_write(batch)]) == 0
    pin = capsys.readouterr().out.strip()
    shutil.copyfile(root / "in/c.xlsx", root / "out/c.xlsx")
    assert _verify(batch, capsys, 0, "--pin", pin)["assurance"] == "pinned"
    for folder in ("in", "out"):
        shutil.copyfile(root / "out/a.xlsx", root / folder / "c.xlsx")
    data = _verify(batch, capsys, 1, "--pin", pin)
    assert data["digest"] != pin and data["summary"]["pass"] == 1
    assert main(["verify", *_write(batch), "--pin", pin]) == 1
    assert "Binding" in capsys.readouterr().out


@pytest.mark.parametrize("manifest", [
    "version: 1\nitems: []", "version: 1\nitems: [", "version: 1\nversion: 1\nitems: []",
    "version: 1\nitems: [{baseline: a.xlsx, candidate: b.xlsx}]",
])
def test_manifest_errors(tmp_path, manifest, capsys):
    path = tmp_path / "manifest.yaml"
    path.write_text(manifest, encoding="utf-8")
    assert main(["declare", "--batch", str(path)]) == 2
    assert capsys.readouterr().err


@pytest.mark.parametrize("pattern", [".", "./", "/absolute.xlsx", "../*.xlsx"])
def test_invalid_cover_pattern(batch, capsys, pattern):
    batch[1]["cover"]["pattern"] = pattern
    assert main(["declare", *_write(batch)]) == 2
    assert "cover" in capsys.readouterr().err


def test_unchanged_respects_policy_semantic_mode(batch, capsys):
    path, raw = batch
    raw["items"] = raw["items"][2:]
    del raw["cover"]
    raw["policy"] = "review.yaml"
    (path.parent / "review.yaml").write_text(
        "version: 1\nsemantic: {mode: review}\n", encoding="utf-8")
    # No semantic command configured, so the review is unresolved.
    assert _verify(batch, capsys, 3)["summary"]["review"] == 1
    assert main(["verify", *_write(batch), "--semantic", "off"]) == 2
    assert "semantic" in capsys.readouterr().err
