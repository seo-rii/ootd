"""Generate repeatable XLSX workloads and measure the release workbook_profile example."""
import argparse
import json
import math
from pathlib import Path
import statistics
import subprocess
import tempfile
import zipfile

REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006"
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml"


# Each numeric cell consumes five XML events, plus row/sheet wrappers. Keep
# individual parts well below the default 5,000,000-event input limit.
ROWS_PER_SHEET = 50_000


def fixture(path, cells, shape):
    if shape not in ("dense", "sparse") or not 10 <= cells <= 1_000_000 or cells % 10:
        raise ValueError("expected 10 to 1000000 numeric cells in complete rows of ten")
    rows = cells // 10
    chunks = [min(rows - start, ROWS_PER_SHEET) for start in range(0, rows, ROWS_PER_SHEET)]
    with zipfile.ZipFile(path, "w") as z:
        def part(name, xml):
            z.writestr(zipfile.ZipInfo(name), xml.encode())

        overrides, links, sheets = [], [], []
        for number in range(1, len(chunks) + 1):
            target = f"worksheets/sheet{number}.xml"
            name = "Sales" if number == 1 else f"Sales{number}"
            overrides.append(f'<Override PartName="/xl/{target}" ContentType="{MIME}.worksheet+xml"/>')
            links.append(f'<Relationship Id="rId{number}" Type="{REL}/worksheet" Target="{target}"/>')
            sheets.append(f'<sheet name="{name}" sheetId="{number}" r:id="rId{number}"/>')

        part("[Content_Types].xml", f'<Types xmlns="{PKG}/content-types">'
             '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
             f'<Override PartName="/xl/workbook.xml" ContentType="{MIME}.sheet.main+xml"/>'
             + "".join(overrides) + '</Types>')
        part("_rels/.rels", f'<Relationships xmlns="{PKG}/relationships">'
             f'<Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        part("xl/_rels/workbook.xml.rels", f'<Relationships xmlns="{PKG}/relationships">'
             + "".join(links) + '</Relationships>')
        part("xl/workbook.xml", f'<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>'
             + "".join(sheets) + '</sheets></workbook>')
        for number, count in enumerate(chunks, start=1):
            stride = 1 if shape == "dense" else min(1000, 1048576 // max(count - 1, 1))
            with z.open(zipfile.ZipInfo(f"xl/worksheets/sheet{number}.xml"), "w") as sheet:
                sheet.write(f'<worksheet xmlns="{MAIN}"><sheetData>'.encode())
                for i in range(count):
                    row = i + 1 if stride == 1 else max(1, i * stride)
                    data = "".join(f'<c r="{c}{row}"><v>{i + 1}</v></c>' for c in "ABCDEFGHIJ")
                    if i == count - 1 and number == 1:
                        last_row = row
                        data += f'<c r="K{row}"><f>COUNTIF(A1:A{row},"&gt;0")</f><v>{count}</v></c>'
                    sheet.write(f'<row r="{row}">{data}</row>'.encode())
                sheet.write(b"</sheetData></worksheet>")
    return last_row


def parse_sample(output):
    required = {"open_ms", "clean_save_ms", "edit_ms", "calculate_ms", "dirty_save_ms", "reopen_ms"}
    values = {}
    for field in output.split():
        key, raw = field.split("=", 1)
        value = float(raw)
        if key in values or not math.isfinite(value) or value < 0:
            raise ValueError(f"invalid metric: {field}")
        values[key] = value
    if required - values.keys():
        raise ValueError(f"missing metrics: {sorted(required - values.keys())}")
    return values


def child_cpu_ms():
    import resource
    usage = resource.getrusage(resource.RUSAGE_CHILDREN)
    return (usage.ru_utime + usage.ru_stime) * 1000


def sample(binary, path, last_row, count, cpu):
    command = [binary.resolve(), path, str(last_row), str(count)]
    if cpu:
        start = child_cpu_ms()
    output = subprocess.check_output(command, text=True)
    values = parse_sample(output)
    if cpu:
        values["process_cpu_ms"] = child_cpu_ms() - start
    return values


def measure(binary, reference, path, last_row, count, runs, cpu):
    current, previous = [], []
    order = [(binary, current)]
    if reference:
        order.insert(0, (reference, previous))
    for _ in range(runs):
        for executable, samples in order:
            samples.append(sample(executable, path, last_row, count, cpu))
        order.reverse()
    return summarize(current), summarize(previous) if previous else None


def summarize(samples):
    if not samples or any(s.keys() != samples[0].keys() for s in samples):
        raise ValueError("inconsistent measurement samples")
    return {k: statistics.median(s[k] for s in samples) for k in samples[0]}


def regressions(previous, current, percent):
    if not previous or previous.keys() != current.keys():
        raise ValueError("incompatible metrics")
    if not all(math.isfinite(v) and v >= 0 for s in (previous, current) for v in s.values()):
        raise ValueError("invalid measurement")
    return [k for k in current if current[k] > previous[k] * (1 + percent / 100)]


def compare(previous, current, percent):
    if previous.get("runs") != current.get("runs"):
        raise ValueError("compare identical sample counts")
    if previous["cases"].keys() != current["cases"].keys() or not current["cases"]:
        raise ValueError("compare identical workload sets")
    return [f"{case}/{metric}" for case, values in current["cases"].items()
            for metric in regressions(previous["cases"][case], values, percent)]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("binary", type=Path)
    parser.add_argument("--cells", type=int, nargs="+", default=[10_000, 100_000])
    parser.add_argument("--shape", choices=["dense", "sparse"], nargs="+", default=["dense", "sparse"])
    parser.add_argument("--runs", type=int, default=3)
    comparison = parser.add_mutually_exclusive_group()
    comparison.add_argument("--baseline", type=Path)
    comparison.add_argument("--reference-binary", type=Path,
                            help="alternate executable order on each generated fixture")
    parser.add_argument("--cpu", action="store_true", help="include child CPU time on Unix")
    parser.add_argument("--tolerance", type=float, default=10.0)
    options = parser.parse_args()
    if options.runs < 1 or not math.isfinite(options.tolerance) or options.tolerance < 0:
        parser.error("expected positive runs and finite nonnegative tolerance")
    if options.cpu:
        try:
            child_cpu_ms()
        except ImportError:
            parser.error("--cpu requires the Unix resource module")
    results = {"runs": options.runs, "cases": {}}
    reference = {"runs": options.runs, "cases": {}}
    with tempfile.TemporaryDirectory(dir=Path.cwd()) as folder:
        path = Path(folder) / "input.xlsx"
        for shape in options.shape:
            for cells in options.cells:
                last_row = fixture(path, cells, shape)
                current, previous = measure(
                    options.binary, options.reference_binary, path, last_row,
                    min(ROWS_PER_SHEET, cells // 10), options.runs, options.cpu)
                case = f"{shape}-{cells}"
                results["cases"][case] = current
                if previous is not None:
                    reference["cases"][case] = previous
    if options.reference_binary:
        results["reference"] = reference
    print(json.dumps(results, indent=2, allow_nan=False))
    if options.baseline or options.reference_binary:
        if options.baseline:
            reference = json.loads(options.baseline.read_text())
        failures = compare(reference, results, options.tolerance)
        if failures:
            raise SystemExit("Regression in " + ", ".join(failures))


if __name__ == "__main__":
    main()
