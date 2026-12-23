from pathlib import Path
import re
import subprocess

import pytest


ROOT = Path(__file__).resolve().parents[1]


def term_pattern(term):
    return re.compile(r"(?<![A-Za-z0-9])" + re.escape(term) + r"(?![A-Za-z0-9])", re.IGNORECASE)


def test_firm_terms_not_in_git_files():
    terms_file = ROOT / "scan_terms.txt"
    if not terms_file.exists():
        pytest.skip("private scan_terms.txt not present (clean clone)")

    terms = [line.strip() for line in terms_file.read_text(encoding="utf-8").splitlines() if line.strip()]
    if not terms:
        pytest.skip("private scan_terms.txt contains no terms")

    listed = subprocess.run(
        ["git", "ls-files", "-co", "--exclude-standard", "-z"],
        cwd=ROOT,
        check=True,
        capture_output=True,
    ).stdout.split(b"\0")
    matches = []
    invalid_utf8 = 0
    excluded_dirs = {".git", ".venv", ".pytest_cache"}
    for raw_path in filter(None, listed):
        relative = Path(raw_path.decode("utf-8", errors="surrogateescape"))
        if relative.as_posix() == "scan_terms.txt" or any(part in excluded_dirs for part in relative.parts):
            continue
        path = ROOT / relative
        if not path.is_file():
            continue
        try:
            text = path.read_text(encoding="utf-8")
        except UnicodeDecodeError:
            invalid_utf8 += 1
            continue
        found = [term for term in terms if term_pattern(term).search(text)]
        if found:
            matches.append(f"{relative}: {', '.join(found)}")
    assert not matches, (
        "Private scan terms found in candidate text files:\n" + "\n".join(matches)
        + f"\nSkipped invalid UTF-8 files: {invalid_utf8}"
    )


def test_scan_matcher_word_boundaries():
    zq = term_pattern("ZQ")
    assert not zq.search("zqx azq ozqa")
    assert zq.search("ZQ-P")
    assert zq.search("(ZQ)")
    assert zq.search("zq team")
    number = term_pattern("9900990")
    assert not number.search("199009901")
    assert number.search("ref 9900990.")

def test_license_has_owner():
    license_file = ROOT / "LICENSE"
    assert license_file.is_file()
    assert "Kakali Bandyopadhyay" in license_file.read_text(encoding="utf-8")


def test_readme_has_requested_skeleton():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    for heading in ("Question", "Approach", "Results", "Repo structure", "Quickstart", "Method and limits"):
        assert f"## {heading}" in readme


def test_readme_has_label_line():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    assert "Illustrative CDD on public data and a simulated target, synthetic sales data, illustrative assumptions. No primary interviews were conducted. Not investment advice." in readme


def test_data_folder_has_no_data_yet():
    allowed = {
        "README.md", ".gitkeep", "macro_food_fx.csv", "source_registry.json",
        "manual_entries.csv", "listed_peers.csv", "retail_ecommerce.csv", "regulation.csv",
    }
    data_dir = ROOT / "data"
    unexpected = []
    for path in data_dir.rglob("*"):
        if not path.is_file():
            continue
        rel = path.relative_to(data_dir).as_posix()
        if rel.startswith("public/_drafts/") or path.name == ".gitkeep" or path.name in allowed or (rel.startswith("public/raw/") and rel.endswith(".json")):
            continue
        if rel.startswith("synthetic/") and path.suffix == ".csv":
            continue
        unexpected.append(rel)
    assert not unexpected, f"Unexpected data files present: {unexpected}"
