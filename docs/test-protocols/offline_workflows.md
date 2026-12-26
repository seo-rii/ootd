# Offline workbook workflows

Run the public API integration tests from the repository root.

```sh
cargo test --locked -p excel-runtime --test offline_workflows
```

The tests construct their inputs in memory. The sales ledger starts from hand-written
OOXML so the input formulas and cached values are independent of the runtime's save path.
No customer files, network access, desktop applications or credentials are needed.

## Expected observations

| Scenario | Observations |
| --- | --- |
| Sales ledger | The original total is 3,900. A clean save and five consecutive edits survive reopening. Each total equals 1,250 times the new quantity plus 150. The check reads cached values before recalculation. |
| Cell fidelity | The item name contains Korean text and an escaped ampersand. The amount keeps its formula and number format. An absent cell at D3 and a styled blank at E2 both read as empty, and their distinct model states survive. The styles part keeps its bytes and compression. |
| Session recovery | Eight iterations keep a second workbook open. Malformed worksheet XML leaves the active workbook and collection count intact. A 16-byte sink fails after a partial write. Pending edits remain available and a retry to a fresh sink reopens with the expected total. |
| Handle lifetime | Closing the edited workbook restores the previous one. Every previously closed workbook, sheet and range handle remains stale when a replacement opens. The collection ends empty. |
| Diagnostics | A zero divisor produces one `#DIV/0!` at `Summary!B3`. Changing the divisor to five clears the fault from the next calculation report and saves a cached result of 780. |
| Grid limits | Thirty isolated cells cover the first and last rows, the Z to AA transition, and XFD1048576. Four writes pair A1 with an invalid second area. Each fails before changing the values or dirty state. |

Record the commit, platform, Rust version, command and test result with a release check.
Keep authorized real-world workbook results separate from these generated cases. A passing
run establishes the listed behaviors for the tested runtime. Peak memory, unbounded session
growth and repair-free opening in desktop Excel need separate evidence. See the
[workbook benchmark](workbook_bench.md) and [desktop Excel protocol](behavioral_excel_oracle.md).

## Generated inspector cases

Run from the repository root. Adjust the executable path if Cargo uses another target directory.

```sh
cargo build --locked -p excel-oracle --example inspect_workbook
python3 -m scripts.check_workbook_cases --binary target/debug/examples/inspect_workbook --seed 17 --cases 64
```

The generator varies worksheet size, row spacing, ZIP entry order and compression using a
recorded seed. Each group of four includes one ordinary formula, a duplicate coordinate,
an invalid row and a division by zero. Both malformed cases require the expected parse
diagnostic. Timeouts, crashes and unrelated errors fail the run. Successful inputs require
the expected cell and calculation counts, no external access and a matching sheet layout
after reopening. A formula error counts separately from an ordinary evaluated value.
Every case also checks that the inspector left the input bytes unchanged.

Use the reported seed with the same Python version and set `--cases` to the reported
one-based case number to reproduce a failure. The limit is 10,000 cases. `--timeout`
sets a positive per-process timeout in seconds. These generated cases supplement the
public API checks above, which verify actual cell values and formatting.
