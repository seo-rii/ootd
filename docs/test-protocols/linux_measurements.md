# Linux measurements, 2026-12-27

## Workload and scope

The host ran Linux x86-64 on eight AMD EPYC 7B12 virtual CPUs with Rust 1.94.0. Other jobs
competed for CPU and memory throughout the measurements. Run the [workbook protocol](workbook_bench.md)
on a quiet machine before adopting latency limits. These generated files contain numeric
data and one formula. They provide no independent application or customer-file evidence.

The baseline was `80e76ac` with the same `workbook_profile` example as the candidate,
built in a separate Cargo target. The candidate used the release build after `4bec2f9`,
before the reusable format probe and threaded matrix kernel. These workloads call load
directly and do not multiply matrices. Both versions checked the edited value and the
cached formula result on reopening every file.

## Workbook results

Times are wall seconds except for the edit column, which is in milliseconds. RSS is the
process high-water mark in MiB. Clean save returns bytes. Edited save also prepares and
verifies a replacement baseline.

| Numeric cells | Version | Open | Clean save | Edit (ms) | Calculate | Edited save | Reopen | Peak MiB |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| 100,000 dense | Baseline | 3.410 | 1.415 | 0.0139 | 0.666 | 11.163 | 5.067 | 214.5 |
| 100,000 dense | Candidate | 3.566 | 2.137 | 0.0202 | 0.073 | 7.225 | 3.155 | 179.5 |
| 100,000 sparse | Baseline | 7.870 | 5.474 | 0.0347 | 2.431 | 26.636 | 7.522 | 214.7 |
| 100,000 sparse | Candidate | 7.476 | 4.875 | 0.0197 | 0.173 | 17.223 | 6.143 | 178.3 |
| 1,000,000 dense | Baseline | 62.723 | 33.130 | 0.0204 | 9.179 | 126.300 | 56.904 | 1,576.5 |
| 1,000,000 dense | Candidate | 73.396 | 29.804 | 0.0251 | 1.154 | 126.245 | 71.858 | 1,195.0 |

For 100,000 cells, the table uses the median of three samples per version, alternating
which binary ran first. The whole-process CPU medians were 4.313 to 3.983 seconds for
dense inputs and 4.460 to 3.961 seconds for sparse inputs. The 10% wall-time screen
flagged the dense clean save and single edit. An earlier run measuring each version
separately also flagged edited saves and sparse opens. Those findings varied with host
contention. The 1,000,000-cell rows each have a single observation on two sheets.
Large opens and reopens were slower in that observation. Edited save was nearly unchanged.

Peak RSS fell by 16.3% for the paired dense case, 17.0% for the sparse case and 24.2%
for one million cells. The 50% reduction goal remains open. The measured open and save
times exceeded the proposed 1-second and 5-second targets. The writer avoids buffering
an extra output ZIP on supported paths. Package mutation, worksheet XML and reopen
verification still require substantial memory.

## Incremental workbook calculation

The [single-edit example](../interfaces/incremental_calculation.md) compares identical
workbooks after a warm calculation. Each sample checks the reports and every output.
The release runtime used the same candidate build. The table gives five-sample medians.

| Formula rows | Full (ms) | Incremental (ms) | Recalculated | Reused |
| ---: | ---: | ---: | ---: | ---: |
| 1,000 | 29.820 | 1.188 | 1 | 999 |
| 10,000 | 295.643 | 199.371 | 1 | 9,999 |

Only the smaller workload reached the provisional 10 ms goal. Detecting edits and
building a complete report and serialization snapshot still scale with stored cells.
Tests also bound reads for sparse criteria ranges and compare incremental and full
results after changes, insertions and clears.

## Matrix product

The [standalone probe](../../scripts/bench_mmult.rs) exercises the kernel from `20f41f5`.
Two 208 by 208 matrices give independent output rows and a partial column block.
For these measurements the driver used the real 88-byte `office_common::CellValue`
and `rustc --edition 2024 -O`. Follow the file header for the optional runtime type
and CPU affinity settings. Each process warmed up once and timed five products.

| Available CPUs | Default compilation (ms) | With loop vectorization disabled (ms) |
| ---: | ---: | ---: |
| 1 | 57.216 | 102.182 |
| 2 | 44.870 | 50.490 |
| 4 | 27.044 | 28.932 |

Output bytes agreed across all runs. LLVM emitted packed double-precision multiplies
and additions in the default build. With `-C no-vectorize-loops` the tested inner loop used
scalar instructions. The number of CPUs bounds the requested worker count. A failed
thread launch can send work back to the caller. Timing variance on this shared host
precludes a scaling guarantee. No architecture-specific SIMD or parallel formula
evaluation is required for this path.

## Functional evidence

The [offline checks](offline_workflows.md) exercised a hand-written sales ledger,
error recovery, stale handles, protected cells, malformed coordinates and grid limits.
The inspector completed 64 cases for each of seeds 17 and 641. These checks keep
generated files separate from private inputs. No desktop Excel session, real-world
corpus, release tag or publication was part of these measurements.
