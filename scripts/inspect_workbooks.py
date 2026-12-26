"""Inspect local workbooks offline, one bounded subprocess per input."""
import argparse
import json
import math
from pathlib import Path
import subprocess
import sys


def inspect_workbook(path, *, binary="inspect_workbook", timeout=60.0, calculate=False,
                     roundtrip=False):
    """Return a report without writing the workbook, or raise on an incomplete inspection."""
    if not math.isfinite(timeout) or timeout <= 0:
        raise ValueError("timeout must be finite and positive")
    command = [str(binary)]
    if calculate:
        command.append("--calculate")
    if roundtrip:
        command.append("--roundtrip")
    command.extend(["--", str(path)])
    result = subprocess.run(command, capture_output=True, encoding="utf-8", timeout=timeout)
    if result.returncode:
        raise RuntimeError(result.stderr.strip() or f"process returned {result.returncode}")
    report = json.loads(result.stdout)
    if (not isinstance(report, dict) or report.get("schema") != 1
            or not isinstance(report.get("sheets"), list)):
        raise ValueError("unsupported workbook report")
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--binary", default="inspect_workbook")
    parser.add_argument("--timeout", type=float, default=60)
    parser.add_argument("--calculate", action="store_true")
    parser.add_argument("--roundtrip", action="store_true")
    parser.add_argument("paths", type=Path, nargs="+")
    args = parser.parse_args()
    failures = 0
    for index, path in enumerate(args.paths, 1):
        print(f"[{index}/{len(args.paths)}] {path.name}", file=sys.stderr, flush=True)
        try:
            report = inspect_workbook(path, binary=args.binary, timeout=args.timeout,
                                      calculate=args.calculate, roundtrip=args.roundtrip)
            row = {"file": str(path), "report": report}
        except (OSError, RuntimeError, ValueError, subprocess.TimeoutExpired) as exc:
            row = {"file": str(path), "error": str(exc)}
            failures += 1
        print(json.dumps(row, ensure_ascii=False), flush=True)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
