"""Compare locked Cargo dependencies and declared licenses across all targets."""
import argparse
import difflib
import json
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
BASELINE = ROOT / "docs/test-protocols/dependency_inventory.tsv"
REGISTRY = "registry+https://github.com/rust-lang/crates.io-index"


def inventory(metadata):
    members = set(metadata["workspace_members"])
    rows = []
    for package in metadata["packages"]:
        if package["id"] in members:
            continue
        name = package["name"]
        if package["source"] != REGISTRY:
            raise ValueError(f"{name} needs a source review")
        license_expr = package["license"]
        if not license_expr or not license_expr.strip() or not license_expr.isprintable():
            raise ValueError(f"{name} needs a license metadata review")
        rows.append((name, package["version"], license_expr))
    return "".join("\t".join(row) + "\n" for row in sorted(rows))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--print", action="store_true", help="write candidate TSV to stdout")
    args = parser.parse_args()
    metadata = subprocess.check_output(
        ["cargo", "metadata", "--locked", "--format-version", "1"], cwd=ROOT)
    try:
        actual = inventory(json.loads(metadata))
    except ValueError as error:
        raise SystemExit(str(error)) from error
    if args.print:
        sys.stdout.write(actual)
        return 0
    before = BASELINE.read_text(encoding="utf-8")
    if before != actual:
        sys.stderr.writelines(difflib.unified_diff(
            before.splitlines(True), actual.splitlines(True),
            fromfile="recorded dependency inventory", tofile="locked Cargo metadata"))
        return 1
    print(f"Matched {len(actual.splitlines())} external dependency versions")
    return 0


if __name__ == "__main__":
    sys.exit(main())
