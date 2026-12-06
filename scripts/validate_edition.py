#!/usr/bin/env python3
"""Validate manifest.json and all edition JSON files before deploying."""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
MANIFEST_PATH = ROOT / "data" / "manifest.json"

def validate():
    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    assert "latestDate" in manifest and "editions" in manifest, "manifest missing required fields"
    assert len(manifest["editions"]) >= 1, "manifest must contain at least one edition"

    dates = []
    for entry in manifest["editions"]:
        for key in ("date", "displayDate", "edition", "pages", "leadHeadline", "counts", "file"):
            assert key in entry, f"manifest entry missing {key}"
        ed_path = ROOT / entry["file"]
        assert ed_path.exists(), f"missing edition file: {ed_path}"
        ed = json.loads(ed_path.read_text(encoding="utf-8"))
        for key in ("date", "displayDate", "newspaper", "executiveSummary", "topThemes", "prelims", "mains", "prelimsMcqs", "mainsQuestions"):
            assert key in ed, f"{ed_path.name} missing {key}"
        assert ed["date"] == entry["date"], f"date mismatch in {ed_path.name}"
        assert len(ed["prelims"]) == entry["counts"]["prelims"], f"prelims count mismatch in {ed_path.name}"
        assert len(ed["mains"]) == entry["counts"]["mains"], f"mains count mismatch in {ed_path.name}"
        assert len(ed["prelimsMcqs"]) == entry["counts"]["mcqs"], f"mcq count mismatch in {ed_path.name}"
        assert len(ed["mainsQuestions"]) == entry["counts"]["mainsQuestions"], f"mainsQuestions count mismatch in {ed_path.name}"

        for p in ed["prelims"]:
            for pk in ("id", "subject", "gs", "title", "summary", "laymanTerms", "keyFacts", "prelimsTrap", "followUpReading"):
                assert pk in p and p[pk], f"prelims item {p.get('id')} missing {pk} in {ed_path.name}"
        for m in ed["mains"]:
            for mk in ("id", "gs", "title", "syllabus", "laymanTerms", "context", "dimensions", "wayForward", "followUpReading"):
                assert mk in m and m[mk], f"mains item {m.get('id')} missing {mk} in {ed_path.name}"
        for q in ed["prelimsMcqs"]:
            assert 0 <= q["correctIndex"] < len(q["options"]), f"invalid correctIndex in {q['id']}"
        dates.append(ed["date"])

    assert manifest["latestDate"] in dates, "latestDate not found in editions"
    print(f"OK: Validated {len(dates)} edition(s): {', '.join(dates)}")

if __name__ == "__main__":
    validate()
