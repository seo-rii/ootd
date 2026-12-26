"""Check generated worksheet cases through the offline inspector, without external files."""
import argparse
import io
import math
from pathlib import Path
import random
import subprocess
import tempfile
import zipfile

from .inspect_workbooks import inspect_workbook
from .workbook_bench import fixture


PARSE_ERRORS = {
    "duplicate": "duplicate worksheet cell coordinate:",
    "invalid": "invalid worksheet cell reference:",
}
SHEET = "xl/worksheets/sheet1.xml"


def generate(seed, count):
    rng = random.Random(seed)
    for i in range(count):
        kind = ("valid", "duplicate", "invalid", "error")[i % 4]
        cells = rng.randint(1, 64) * 10
        original = io.BytesIO()
        fixture(original, cells, rng.choice(("dense", "sparse")))
        column = rng.choice("BCDEFGHIJ").encode()
        changed = io.BytesIO()
        with zipfile.ZipFile(original) as source, zipfile.ZipFile(changed, "w") as target:
            parts = source.namelist()
            rng.shuffle(parts)
            for name in parts:
                data = source.read(name)
                if name == SHEET:
                    if kind in PARSE_ERRORS:
                        ref = b"A1" if kind == "duplicate" else column + b"0"
                        data = data.replace(b'r="' + column + b'1"', b'r="' + ref + b'"', 1)
                    elif kind == "error":
                        start, end = data.index(b"<f>") + 3, data.index(b"</f>")
                        data = data[:start] + b"1/0" + data[end:]
                compression = rng.choice((zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED))
                target.writestr(zipfile.ZipInfo(name), data, compress_type=compression)
        yield kind, cells, changed.getvalue()


def check(path, kind, cells, binary, timeout):
    original = path.read_bytes()
    try:
        report = inspect_workbook(path, binary=binary, timeout=timeout,
                                  calculate=True, roundtrip=True)
    except RuntimeError as error:
        if (kind in PARSE_ERRORS and str(error).startswith("Error: OmError { code: Parse,")
                and PARSE_ERRORS[kind] in str(error)):
            return
        raise
    finally:
        if path.read_bytes() != original:
            raise ValueError("input changed during inspection")

    sheets = report.get("sheets") or []
    calc = report.get("calculation") or {}
    saved = report.get("roundtrip") or {}
    if (kind in PARSE_ERRORS or report.get("externalAccessAttempted") is not False
            or len(sheets) != 1 or sheets[0].get("cells") != cells + 1
            or sheets[0].get("formulas") != 1 or calc.get("complete") is not True
            or calc.get("evaluated") != int(kind == "valid")
            or calc.get("errors") != int(kind == "error")
            or saved.get("reopened") is not True or saved.get("sheetLayoutMatches") is not True):
        raise ValueError(f"unexpected {kind} case report: {report}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--binary", required=True, type=Path)
    parser.add_argument("--seed", type=int, default=17)
    parser.add_argument("--cases", type=int, default=64)
    parser.add_argument("--timeout", type=float, default=30)
    args = parser.parse_args()
    if not 1 <= args.cases <= 10000 or not math.isfinite(args.timeout) or args.timeout <= 0:
        parser.error("choose 1..10000 cases and a finite positive timeout")
    with tempfile.TemporaryDirectory(dir=Path.cwd()) as directory:
        path = Path(directory) / "input.xlsx"
        for index, (kind, cells, data) in enumerate(generate(args.seed, args.cases), 1):
            path.write_bytes(data)
            try:
                check(path, kind, cells, args.binary.resolve(), args.timeout)
            except (OSError, RuntimeError, ValueError, subprocess.TimeoutExpired) as error:
                raise SystemExit(
                    f"seed={args.seed} case={index} kind={kind} cells={cells}: {error}") from error
    print(f"Passed {args.cases} generated cases with seed {args.seed}")


if __name__ == "__main__":
    main()
