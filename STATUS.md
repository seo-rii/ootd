# OOTD Status

This document is the current source of truth for implementation and verification status.
`PLAN.md` remains the historical implementation log, while `ROADMAP.md` defines active work.

The 2026-12-27 Linux checks cover synthetic workbooks and local runtime behavior.
See [measurements and limitations](docs/test-protocols/linux_measurements.md).

## Status Vocabulary

- **Implemented**: the stated bounded surface has model, runtime, codec, and regression coverage.
- **Partial**: useful behavior exists, but important lifecycle or compatibility semantics remain.
- **Preserve-only**: existing package data is retained where covered, without a general typed mutation API.
- **Unsupported**: no supported behavior is claimed; an explicit error is preferred over approximation.
- **Oracle-verified**: a supported behavior matches a pinned run from real desktop Excel.

No OOTD behavior is Oracle-verified yet. Existing compatibility evidence is synthetic and
contract-based until Milestone M1 pins the first behavioral Excel corpus.

## Compatibility Surface

| Area | Status | Current boundary | Next verification gate |
|---|---|---|---|
| Office OM source intake | Partial | Schema, template, capture planning, Windows launcher, receipt, and normalization paths exist; the real TypeLib/PIA bundle is not pinned | Real Windows capture bundle with build, channel, architecture, and locale |
| Behavioral Excel oracle | Partial | Typed cases, exact-byte run manifests, a bounded symlink-refusing suite/case/input/observation and case-fragment loader, an exact suite capture-plan preflight, deterministic complete-run assembly with canonical observation paths, fresh-root atomic materialization, a cross-platform fragment assembly CLI with JSON receipt, a source-contract-tested Windows suite wrapper, a two-independent-run completeness/fingerprint/typed-drift gate, comparison/report bridge, `ExcelRuntime` adapter, .NET contract tests, and an isolated COM runner/watchdog exist; no real Excel observation is pinned | Parse and execute the wrapper twice on a pinned Windows Excel profile, pass the repeated-capture gate, then commit and replay the first required corpus |
| OPC package loading | Partial | ZIP parts and opaque bytes are retained; default loading enforces finite ZIP and XML depth/event/text/attribute budgets; public package construction is fallible and atomically normalizes valid root-relative names while rejecting malformed or case/percent-equivalent duplicate identities; ZIP load, part add, and serialization share that identity validator; `[Content_Types].xml` requires the exact package root expanded name, resolves prefixed direct declarations, rejects missing required attributes and case/canonical duplicates, and prevents opaque nested same-local nodes from changing typed resolution; `.rels` parsing likewise requires the exact package root namespace and direct typed children, rejects foreign/nested same-local edges, duplicate IDs, root escapes, invalid modes, and malformed XML, and accepts arbitrary bound prefixes; final XLSX save independently requires bounded manifest/cache/part coverage, every canonical non-root relationship part to have a non-relationship owner, and global internal relationship-target closure after policy cleanup; loaded support snapshots require live sheet owners, owner-relative relationship parts, canonical inventories, and coherent source/summary maps, while mutation/save additionally require retained internal targets to be declared | Strict-versus-repair separation, M3 property/fuzz coverage, and dependency policy |
| Workbook and worksheet model | Partial | Workbook, sheet, cell, name, chart, drawing, and basic dynamic-array state are modeled; `ExcelLimits` validates every supported range command and direct cell/spill mutation, checked cardinality prevents `u32` area overflow, and common/model mutation plus save preflight reject non-finite worksheet numbers; the worksheet-data ownership map, live workbook-model metadata, and live worksheet collection are private, decoded/by-value reconstruction is validated, paired insert/remove plus existing-owner replacement commands prevent external orphan keys, immutable worksheet inspection exposes no mutable element, scalar metadata uses explicit commands, and workbook-ID reassignment validates every chart source before atomically committing all owned identities; production worksheet rename/visibility, chart-sheet package binding, and exact-permutation ordering use validated commands, with partial/retargeted binding rejected and runtime reorder preflighted before XML replacement; runtime worksheet rename prepares fallible defined-name/chart-source retargets on cloned substate and only then commits live worksheet/name/chart state, so failure preserves the model and dirty domains; placement-target sheet-block Copy prepares the full batch in a cloned target runtime and restores workbook/package/support, dirty, object/handle, and selection state on any later-sheet failure; target-less collection Copy wraps new-workbook creation and publication in an outer source-anchored snapshot so later-sheet failure removes the prepared workbook and restores registry/session state; Worksheet Add uses the same runtime snapshot across Count, template, native package-graph creation, calc-chain invalidation, and session updates, so late XML failure leaves no owner or orphan part; individual worksheet/chart-sheet Delete uses that snapshot through package graph, calc-chain, stale-handle, and selection cleanup, so late content-types failure restores complete target and session state; collection Delete adds an outer block snapshot so a later sheet failure restores earlier successful deletions; single- and multi-area `Range.Clear` preflight spill children through one model command before atomically clearing cell/style, owned spill metadata, and dirty tracking; `Range.ClearFormats` uses a separate style-only command that preserves blank spill-child cells and topology; `Range.Replace` prepares all changed cells from one immutable snapshot and commits once after spill-child preflight, clearing an edited dynamic anchor's old extent while preserving its formula kind; row/column `Range.Sort` prepares one destination map and refuses any changed spill anchor or child before committing plain-cell rearrangement; all four `Range.Fill` directions prepare one ordered destination-only overlay for single/multi-area input and reject every source or destination spill anchor/child before committing, including unchanged destinations; single-area `Range.Copy Destination` validates every source against its owning workbook, prepares styled-blank/A1-shifted replacements immutably, and rejects every destination spill anchor/child before one same- or cross-workbook destination commit; single-area `Range.Cut Destination` prepares source-clear and destination maps from immutable views, completes spill-aware commands on cloned same/cross-workbook state, and commits neither owner until all validation succeeds while preserving overlap and exact-formula move semantics; cell-materializing custom `Range.PasteSpecial` likewise prepares every non-skipped destination plus style-preserving Cut source clear before spill-aware same/cross-workbook publication, rejects non-finite arithmetic results during planning, and leaves workbook/session state unchanged on late operation errors; `Range.Insert`/`Delete` stage all four cell-payload shifts from one immutable sparse snapshot, validate every Insert target before one command commit, reject full-corridor intersections with materialized or unmaterialized dynamic spills, retarget A1 cell formulas and absolute defined names and move merged cells, validation and conditional-format ranges, hyperlinks, auto-filters, selections, row/column metadata, comment and VML note anchors, chart series sources, chart-frame anchors, table ranges, and picture and shape anchors, and unshare moved shared-formula groups, for whole-row and whole-column shifts, shift partial corridors as bands that move references and structure wholly inside them and split conditional formats they cut, and still fail closed before mutation when any workbook-owned 3D or relative-name reference cannot yet be retargeted, with R1C1 cell formulas and names retargeted through their A1 form and validation and conditional-format rule formulas and x14 range lists retargeted with their ranges, reject QName-inventoried merged-cell, standard/x14 multi-area data-validation, typed table, raw row/column metadata, resolved chart-source, or typed one/two-cell drawing-anchor ranges only when they intersect the exact shift corridor, and reject reference-bearing table formulas, and validation or conditional-format formulas on other sheets that would change, workbook-wide before corridor planning; unresolved A1/R1C1 chart sources, 3D chart ranges, and opaque/unresolved/cell-bound absolute drawing anchors also fail closed on their owner scope, while absolute/free-floating anchors remain eligible; structural editing remains partial for ambiguous owner and intersection cases; model load/save preflight rejects empty collections, model-internal worksheet identity and ownership drift, partial/duplicate bindings, missing or orphan worksheet data, dangling local-name scope, inconsistent spill topology, and non-finite cell numbers; post-materialization XLSX save matches each worksheet identity and binding against the discovered package graph; chart/drawing preflight rejects map/model/workbook/host drift, duplicate canonical raw-part ownership, broken sheet-to-drawing-to-chart relationships, and support-snapshot owner/inventory drift while preserving drawingless chart sheets, loaded shared charts, and normal source-snapshot invalidation subsets | Move remaining payload and graph DTO fields through validated commands, then add Oracle-backed mutation and save/reopen cases |
| XLSX load/save | Partial | No-op and targeted dirty-save preservation have broad synthetic regression coverage; package-root `officeDocument` discovery supports nonstandard workbook/owner-relationships URIs for exact Transitional and Strict dialects; Strict main namespaces, core relationship types, both accepted main content types, relocated shared strings/calc chain, same-dialect cell edits, and runtime SaveAs are covered, while mixed/unknown dialect signals fail closed; workbook core, shared-string, and worksheet-cell parsing matches namespace URI plus local name, accepts arbitrary valid SpreadsheetML/relationship prefixes, preserves foreign same-local nodes, and inherits source prefixes for generated typed nodes; canonical and future/vendor error cells share a typed lexical contract, so an unrecognized `t="e"` token survives forced dirty-cell save/reopen exactly instead of collapsing to `#UNKNOWN!`; worksheet `t="d"` cells use a validated raw-preserving ISO date/date-time type, retain exact fractional-second/timezone lexicals through dirty save/reopen, reject invalid values with part/cell context, and expose serial conversion only under explicit 1900/1904 and offset policies; shared and inline rich strings retain separate display/phonetic text plus exact formatting runs, whitespace, foreign subtrees, and namespace context; repeated shared references share the raw payload, and dirty rewrite/reopen preserves it without flattening; worksheet cell value channels distinguish a missing `v` element from a present one in both cell element forms, treat a formula without `v` as an uncomputed cache, fail closed on unknown cell types and on empty or invalid boolean/numeric/shared-index/error lexicals, resolve XML entity references in formula and value text, and rewrite booleans and numbers through one canonical lexical contract; shared-formula groups (master, `si`, `ref`, explicit children) and data tables load as validated formula groups, fail closed on unknown formula types and incoherent `si`/`ref`/anchor/overlap state, keep every group attribute and formula-less child `<f/>` through dirty rewrite, and reject payload/transfer/structural mutation of group-owned cells atomically; runtime open translates each shared child's master formula to its position so children calculate and report `Range.Formula` while save keeps the source child element; workbook sheet records require valid names, bounded unique IDs, and unique resolvable typed relationships instead of inventing fallback identities or empty part URIs; worksheet-scoped names require numeric in-range `localSheetId`; worksheet row indices and cell style lexicals fail closed, declared row/cell addresses must agree, duplicate coordinates cannot overwrite even when an empty cell is otherwise elided, and non-finite numeric lexicals fail parse while rewrite independently refuses invalid in-memory values; worksheet single-cell A1 parsing uses checked arithmetic, explicit absolute-marker grammar, and the shared `XFD1048576` grid boundary; codec load/save grid preflight rejects out-of-grid cell, dirty-cell, dynamic-array, and spill coordinates; load/save and chart-materialization model-topology preflight rejects invalid worksheet topology, ownership, scoped-name, spill-owner state, and non-finite cell numbers before serialization; post-materialization binding preflight matches worksheet count/order/ID, relationship ID, normalized target and dialect-derived kind to the current discovered package and rejects multiple sheets resolving to one canonical part; filesystem saves use verified preparation, same-directory durable temporary files, atomic replace/create-new, and post-write baseline commit; calculation-state rewrites update `calcPr` and remove stale calc chains; read-only Save cannot overwrite its source; codec options fail closed outside the implemented Excel365 lossless-preservation policy; encrypted OOXML CFB containers are detected before ZIP parsing; signed packages are readable but every rewrite is rejected before output; active-content paths, content types, and relationships are inventoried; typed preserve/refuse/strip snapshot policies include ownership-aware closure cleanup and deterministic audit output; external workbook/DDE/OLE/connection/query/data-model markers have a deterministic package inventory and cached parts survive unrelated edits; the Windows Oracle refuses known external-data markers and records source/copy preflight audits before COM activation | Remaining QName parser families, root/parent structure and package-metadata namespace validation, common range grammar and reference-consumer migration, Markup Compatibility, whole-group replacement, foreign array metadata extension, Strict chart/drawing/structural mutation and cross-dialect conversion, tracked real-world corpus, Agile Encryption support, signed-package validation/strip policy, complex active-content Excel reopen evidence, external-data refresh/provider boundary, and repair-free Oracle output |
| Runtime object model | Partial | Application, workbook, worksheet, range, names, selection, clipboard, and chart-related dispatch are available; `Workbook.Saved` uses prompt-only state, typed workbook dirty domains have a command/save-failure transition contract, pathless `Workbook.Save` fails closed, `SaveAs` rejects unsupported options before write, `Workbooks.Open` implements read-only and rejects unsupported options before read, signed-package Save/SaveAs/SaveCopyAs/Close(save) paths fail before output, active-content macro-to-non-macro conversion fails before output by default, and an explicit snapshot API returns stripped bytes plus audit without mutating the open baseline; external data defaults to offline preserve, exposes a no-attempt report, and supports typed refuse-before-registration; backend-free refresh/spelling/fixed-format export/print methods and `Range.PasteSpecial` selectors without modeled metadata results return `Unsupported`; `Chart.Paste` likewise rejects all nine selectors whose format/metadata meaning is not modeled, plus Cut range clipboards whose source-move semantics are not implemented, before consuming workbook, chart, or clipboard session state; `Chart.Paste xlPasteValues` rolls back chart, dirty, handle-registry, allocator, Find, and clipboard state when later value validation fails, while successful Copy-based all/values/formula paste scopes its internal dispatch handles without hiding legitimate stale caller handles; `Workbook.Close` has a deterministic headless state table; workbook calculation mode is synchronized with `Application.Calculation` | Remaining host callback/provider and Oracle isolation policies, generated member coverage, and behavioral Oracle cases |
| Scalar formula calculation | Partial | Broad deterministic function coverage exists behind an internal `calc` module; changed results are serialized as cached values, a public report classifies address-level outcomes without overwriting unresolved caches, and complete/partial/uncomputed states drive coherent `calcPr` metadata; rich-text cells project display text through ordinary coercion while `PHONETIC` reads the separately preserved phonetic channel | Shared coercion/reference model and Excel differential corpus |
| Formula2 and dynamic arrays | Partial | Seventeen array functions produce two-dimensional spill results; model value, A1/R1C1 formula families, `ClearContents`, Fill source/destination, `Range.Copy`/`Cut Destination`, and cell-payload `Range.Insert`/`Delete` commands reject spill topology edits atomically; worksheet array formula metadata restores and writes spill state across synthetic save/reopen; A1 `anchor#` resolves a materialized extent, and direct spill anchors are ordered across sheets with cycle detection before scalar dependents recalculate; load classifies `t="array"` formulas through workbook cell metadata (`cm` → `XLDAPR` `fDynamic`), so only real dynamic arrays spill and every other array formula is a protected fixed-size legacy array, and save writes the dynamic `cm` plus a created `xl/metadata.xml` so new dynamic arrays reopen as dynamic in Excel; `Calculate` fills legacy arrays into their fixed range with Excel's repeat and `#N/A` rules | Remaining runtime mutation paths, copied Formula2/group semantics beyond the current fail-closed boundary, indirect spill dependencies, appending to foreign cell-metadata parts, and Oracle agreement |
| Charts and drawings | Partial | Typed chart mutation and lossless-first relationship graph lifecycle cover a broad surface; structural Insert/Delete rejects intersecting typed one/two-cell anchors and unlocalizable opaque anchors before mutation while preserving absolute/free-floating and non-intersecting anchors; `Chart.Paste` rejects all selectors with no modeled format/metadata result and Cut range clipboards before touching chart, workbook, object-handle, or clipboard session state, values paste uses a destination transaction so late validation failure restores the complete pre-call state, and internal source/series dispatch handles do not survive successful or failed calls | Keep broader paste/style behavior gated on typed formatting plus Excel Oracle evidence, and otherwise remain feature-frozen until PivotChart work |
| Styles and themes | Preserve-only | Raw bytes and typed summaries are retained; general typed style allocation and mutation are incomplete | Corpus preservation before broader typed editing |
| Macros and unsupported package parts | Partial | OOXML macro-bearing variants and opaque parts are retained within covered unsigned same-format/macro-capable saves; VBA/XLM/dialog/ActiveX/OLE/custom UI markers are inventoried; macro-enabled to non-macro conversion fails closed instead of partially stripping VBA; explicit typed strip removes active roots, exclusive descendants, incoming anchors, relationship/content-type declarations, and returns an audit while retaining shared descendants; encrypted OOXML containers are identified without claiming their hidden inner package kind; OPC signature artifacts are inventoried but signed packages cannot be rewritten | Real Excel active-content corpus, complex VML/control cleanup evidence, Agile Encryption, and signature validation/strip |
| Pivot tables, caches, slicers, and timelines | Preserve-only | Known pivot/cache/slicer/timeline parts, related opaque closure, external targets, shared-cache incoming edges, raw bytes, content types, compression, and owner relationships are inventoried; clean and unrelated-cell saves are guarded; direct Worksheet and sheet-collection rename/copy/delete and cross-workbook move fail before mutation while same-workbook reorder is retained and chart-driven sheet changes have a conservative preflight | Tracked real corpus and Excel reopen without repair |

## Verification Baseline

- Rust MSRV: 1.88; development toolchain: 1.94.0.
- Linux workspace tests: enabled in CI.
- Run `cargo test --workspace --locked` for the current inventory. The
  [offline workflows](docs/test-protocols/offline_workflows.md) exercise generated sales,
  calculation errors, interrupted writes, stale handles and recovery.
- OPC package clones share their parts until mutation. Canonical indexes preserve ZIP order.
  A retained `XlsxProbe` avoids a second decompression. Seekable writer output and owned save
  preparation reduce temporary copies. Load and verified save still hold full models in memory.
- Dense materializations have a 4,194,304-slot limit. Sparse clears preserve spill and group
  protections without expanding an empty grid. See the [range contract](docs/interfaces/excel_grid_limits.md).
- M2 boundary progress: the `excel-xlsx` and `excel-runtime` unit tests now live outside their
  library roots with test identities unchanged; calculation and recalculation/writeback are
  isolated; shared strings, relationships, and worksheet cell codec logic are isolated; Application,
  Workbook/Workbooks, WorksheetFunction, and Worksheet/sheet-collection dispatch are grouped by
  object surface; Names/Name, Range/Areas, and the chart-family helper surface are also isolated;
  seven dispatch modules now own the remaining inline Range, Workbook and chart operations.
- M3 input safety: default OPC ZIP loading is resource-bounded; canonical part identities are
  enforced across load/mutation/save; relationship attributes, IDs, target modes, and internal
  targets fail closed; XML-bearing parts receive a shared bounded well-formedness preflight. ZIP
  output uses a canonical DOS epoch for every entry, so wall-clock boundaries cannot perturb
  repeated package bytes or artifact hashes.
- OPC content-types boundary: `[Content_Types].xml` must have the package content-types `Types`
  expanded root name, while arbitrary bound prefixes are accepted. Only direct namespace-matching
  `Default` and `Override` children affect resolution. Required unqualified attributes, absolute
  canonical override names, case-insensitive default duplicates, canonical override duplicates,
  and empty typed content are enforced; unknown attributes/subtrees stay opaque and nested
  same-local poison declarations are ignored. Default extension lookup uses the final path segment
  of canonical case/percent part identity, so dotted parent directories cannot type an
  extensionless part. Before active-content inventory, a bounded strict parse requires every cached
  part type to equal current manifest resolution; final Preserve/Refuse and post-Strip validation
  also requires the manifest, complete non-manifest part coverage, and no orphan canonical
  Override or manifest-self Override. Strip protects and validates the relocated Transitional or
  Strict workbook main part discovered from the package root relationship. The synthetic contract
  is documented in `docs/interfaces/opc_content_types.md`.
- OPC relationships boundary: parsed `.rels` parts must have the package relationships
  `Relationships` expanded root name and direct namespace-matching `Relationship` children;
  arbitrary bound prefixes are accepted. Wrong/missing root namespaces, foreign or nested
  same-local entries, and root text/CDATA fail closed. Required unqualified attributes, duplicate
  IDs across filtered external entries, target modes, and normalized internal targets retain their
  strict contract. Preserve/Refuse serialization checks every recognized root/owner relationship
  part, requires every canonical non-root relationship part to have an existing non-relationship
  owner, and rejects an internal target without a canonical package part; external targets are
  exempt. Only the canonical package-root relationship identity is ownerless. Empty owner stems,
  manifest/relationship owners, single-segment `.rels`, nested reserved `_rels` directories,
  invalid URI placement, and misplaced relationships content types fail closed. Relationship-part
  recognition shares package lookup's case/percent-normalized identity. Active-content traversal
  uses the same derivation, and Strip applies the closure gate after cleanup so removable orphan
  active markers remain repairable but no ownerless part or dangling edge reaches output. Details
  are in `docs/interfaces/opc_relationships.md`.
- Workbook sheet-record boundary: each typed sheet requires a nonblank valid name, a unique
  nonzero unsigned 32-bit ID, and a unique relationship ID resolving to a supported internal sheet
  relationship. Names are unique under the runtime's ASCII-insensitive comparison. Missing,
  malformed, out-of-range, duplicate, or dangling declarations return `Parse`; load and save
  validation never invent IDs, `SheetN`, default kinds, or empty part URIs. An internal save rewrite
  can reconcile transient source-name lag by sheet identity, then the final workbook part must pass
  the full strict parser before serialization. Implicit repair remains unsupported. Details are in
  `docs/interfaces/workbook_sheet_records.md`.
- Worksheet row/cell-record boundary: present `row@r` values must be positive decimal indices;
  declared cell rows must match their containers; style lexicals must be unsigned decimal values;
  and every coordinate is unique even when an empty cell is omitted from the semantic map. Parse
  errors carry the worksheet part and available cell address, while numeric style-range invariant
  errors identify the same context. Implicit repair remains unsupported. Details are in
  `docs/interfaces/worksheet_cell_records.md`.
- Worksheet A1 cell-reference boundary: ASCII column/row grammar, optional absolute markers,
  enclosing-row shorthand, checked accumulation, and `XFD1048576` bounds are enforced without
  allocating normalized copies. Grammar, overflow, and bounds errors retain the original input;
  synthetic coverage exhaustively round-trips every valid Excel column at the last row. Common
  range endpoints and cross-consumer grammar migration remain open. Details are in
  `docs/interfaces/worksheet_a1_cell_references.md`.
- Excel grid/model boundary: `office_common::ExcelLimits` owns the `XFD1048576` maximum and full
  grid cardinality. Validated range construction, every supported model range command, direct
  cell/spill mutation, worksheet/runtime/chart/name limit consumers, and XLSX load/save preflight
  use that contract. `Rect`/`RangeArea` expose checked `u64` and `usize` cell counts, and runtime
  materialization paths no longer multiply range dimensions in `u32`. Public raw DTO-field closure
  remains OOTD-031/OOTD-054. Details are in `docs/interfaces/excel_grid_limits.md`.
- Workbook-state save boundary: decoded and live states must retain unique bounded worksheet IDs,
  valid case-insensitive names, owning workbook identity, unique complete relationship/part
  bindings, exactly one worksheet-data entry per live owner, resolvable local-name scopes, and
  coherent dynamic spill ownership. The worksheet-data map and live workbook-model metadata are
  private; codec construction passes a public parts DTO through full validation, runtime sheet
  lifecycle uses paired worksheet/data insert and remove commands, replacement requires an
  existing live owner, and chart materialization no longer invents default data. Model metadata
  uses immutable inspection plus explicit scalar commands; workbook identity remains an atomic
  graph-wide command, and format metadata changes remain the final leg of package retagging.
  Cell/source-XML mutation and worksheet-data access reject unknown sheet IDs with `NotFound` and no
  state change. Malformed loaded local scopes fail parsing, and every violation is rejected before
  serialization or chart-graph materialization. Unbound chart-sheet records alone may reach the
  separate XLSX graph preflight.
  Post-materialization save then matches worksheet count/order/ID, relationship, target and kind
  against the discovered package graph and rejects canonical target aliases. The chart/drawing
  graph boundary additionally requires stable map/model/workbook/host identity, one typed owner per
  canonical raw part, and resolved sheet-to-drawing-to-chart relationships; package-bound
  drawingless chart sheets and shared loaded charts retain preserve-only behavior. Loaded
  worksheet/drawing/chart support snapshots must also retain live sheet keys, exact host and
  relationship owners, canonical part inventories, coherent source/summary maps, and declared
  internal targets; normal drawing-source invalidation may retain inventory-only entries.
  Workbook-ID reassignment validates direct and full chart-source ranges in a prepared chart map
  before atomically committing model, worksheet, chart, drawing, and chart-frame ownership; runtime
  handle allocation and reload/save callers propagate failure. Production worksheet metadata,
  package binding, and ordering use validated commands; runtime reorder preflights the exact
  identity permutation before workbook XML replacement. The live worksheet collection now exposes
  only an immutable slice, and by-value parts reconstruction must pass through full model
  validation. Worksheet rename stages all fallible defined-name and chart-source rewrites on cloned
  substate before committing the live worksheet/name/chart state; rejected operations preserve the
  model and dirty domains. Placement-target sheet-block Copy stages the entire batch in a cloned
  target runtime and rolls back workbook/package/support, dirty, object/handle, and selection state
  on failure. Worksheet Add uses the same snapshot for Count/template/native graph/calc-chain/session
  mutations, and individual Delete keeps owner/package/support/calc-chain/handle/session changes
  atomic through late content-types failures. Collection Delete adds an outer all-or-none snapshot
  around the validated sheet block, including later-sheet graph failures. Target-less collection
  Copy now rolls back new-workbook registration, allocators, active state, and selection when a later
  source sheet fails. `WorksheetData` payload fields and remaining graph fields remain open under
  `OOTD-054`; `Range.Clear`, style-only `ClearFormats`, `Range.Replace`, `Range.Sort`, all four
  `Range.Fill` directions, `Range.Copy Destination`, transactional `Range.Cut Destination`, and
  cell-materializing custom `Range.PasteSpecial`, and cell-payload `Range.Insert`/`Delete` are the
  first payload mutations routed through spill-aware atomic model commands. Metadata-only
  `Range.PasteSpecial` selectors with no modeled result fail closed while preserving Copy/Cut,
  Find, and workbook dirty state. Format/metadata-only `Chart.Paste` selectors use the same
  selector-first fail-closed contract and preserve the full chart/workbook/object/session snapshot.
  `Chart.Paste xlPasteValues` additionally snapshots the destination before series replacement and
  restores chart topology, dirty domains, existing Series handles, allocators, Find, and clipboard
  state if the later value-source dispatch fails.
  Values/formula paste also reuses its caller chart handle and removes every internal handle created
  after the call-local allocator boundary, preserving only the intended stale transition for
  replaced caller-owned Series handles; cross-workbook preflight failure retains the whole session.
  A1/R1C1 cell-formula and defined-name owners fail closed before structural mutation; QName-aware
  merged-cell plus standard/x14 multi-area data-validation ranges fail closed only when they
  intersect the exact shift corridor, and reference-bearing standard/x14 validation formulas fail
  closed workbook-wide before corridor planning. Exact dialect-aware worksheet `tablePart` markers
  now resolve to internal, existing, correctly typed table parts with bounded ranges and direct
  calculated/totals formulas; malformed bindings fail load/save, A1-bearing table formulas block
  workbook-wide, and only an intersecting table range blocks an otherwise reference-free shift.
  Direct row attributes/opaque children and bounded direct column ranges are also inventoried as
  full-axis owners; malformed owner ranges fail load and only an intersecting shift corridor is
  blocked, while non-intersecting edits preserve raw XML through save/reopen. Actual table/row/column
  retargeting plus chart sources and drawing anchors remain outside this bounded command.
  Details are in
  `docs/interfaces/workbook_state_save_validation.md`,
  `docs/interfaces/chart_drawing_graph_validation.md`, and
  `docs/interfaces/support_snapshot_validation.md`.
- CI portability: Ubuntu Rust 1.94, Ubuntu MSRV Rust 1.88, and Windows Rust 1.94 run as independent
  test lanes. A bounded rustfmt gate checks tracked Rust files with three guarded size exceptions.
  Strict Clippy covers six foundational and model crates. Runtime and XLSX checks still have
  outstanding warnings.
- M4 spill lifecycle: model value, A1/R1C1 formula families, `ClearContents`, Fill, Copy, Cut, and
  cell-payload Insert/Delete commands preflight all targets or complete shift corridors and reject
  spill children without partial mutation; single- and multi-area R1C1
  runtime dispatch now uses the same model command, and anchor edits atomically clear their current
  owned extent. Worksheet `t="array"`/`ref` metadata restores spill ranges on load, is emitted for
  newly calculated Formula2 extents, and is removed when an anchor becomes an ordinary formula;
  direct `A1#` dependencies are ordered across worksheets, including cycle handling. Indirect
  spill chains and real Excel metadata agreement remain open.
- Persistence dirty-state boundary: `Workbook.Saved` now changes only the prompt-facing dirty
  state. Public `WorkbookDirtyDomains` independently reports prompt, semantic, serialization,
  formula-cache, package-graph, and external-refresh state. Runtime mutations use a shared
  semantic marker, calculation writeback raises formula-cache/serialization state without
  changing prompt state, and calc-chain invalidation is visible as package-graph state. Only a
  successful verified baseline commit clears these domains and the consumed calculation snapshot.
  Filesystem and host-writer failures preserve the complete snapshot, while `SaveCopyAs` writes a
  copy without committing it. The command matrix is documented in
  `docs/interfaces/workbook_dirty_domains.md`; OOTD-065 inventory/reporting leaves external refresh
  inactive until an audited backend exists.
- Save target boundary: `Workbook.Save` requires an existing source path and returns a stable
  `InvalidState` error before serialization when none exists, leaving both clean and dirty
  workbooks open and unchanged so callers must choose `SaveAs`.
- SaveAs option boundary: `Password`, `WriteResPassword`, `ReadOnlyRecommended`, `CreateBackup`,
  `AccessMode`, `ConflictResolution`, `AddToMru`, `TextCodepage`, `TextVisualLayout`, and `Local`
  accept only omission-equivalent defaults. Unsupported values fail with stable diagnostics before
  package preparation or target creation and preserve source identity and all dirty domains.
- Open option boundary: `ReadOnly` is implemented and omitted/zero `UpdateLinks` is an explicit
  offline-preserve/no-update policy. External workbook, DDE/OLE, connection, query-table, and
  data-model markers are reported without contacting their targets; a typed `Refuse` policy fails
  before handle registration. Thirteen unsupported link/password/text-import/edit/notify/converter/
  MRU/locale/repair option classes fail with stable diagnostics before filesystem read.
- Codec option boundary: `LoadOptions` and `SaveOptions` accept only `Excel365`,
  unknown-part preservation, calc-chain inventory, and lossless save. Other profiles and
  destructive/skip/lossy modes return stable `Unsupported` before OPC parsing or serialization.
- OOXML dialect boundary: exact package-root relationship, workbook root namespace, and resolved
  main content type determine Transitional versus Strict. Known mixed-dialect relationships and
  unknown main types fail closed. Strict no-op, worksheet-cell edit, calc-chain invalidation, and
  same-format runtime save are synthetic preserve-only capabilities; Strict chart/drawing or
  worksheet-collection mutation and every Strict↔Transitional conversion return `Unsupported`.
- SpreadsheetML QName boundary: workbook core, shared-string, and worksheet-cell typed nodes are
  matched by the loaded dialect namespace URI plus local name. Arbitrary valid element prefixes,
  relationship-ID prefixes, and worksheet namespace redeclarations are accepted; generated dirty
  nodes inherit the nearest typed owner prefix while foreign same-local nodes and no-op source parts
  remain preserved. Broader parser migration, root/parent structure, Markup Compatibility, and
  real Excel evidence remain open. The current slice is documented in
  `docs/interfaces/spreadsheetml_qnames.md`.
- Rich-text cell boundary: shared and inline strings expose display text separately from phonetic
  text while preserving exact formatting runs, `xml:space`, `rPh`/`phoneticPr`, foreign subtrees,
  entity lexical, comments/processing instructions, root attributes, and namespace context. The
  public builder and serde boundary reparse the raw item and reject source QName, token-boundary,
  metadata, or semantic-projection drift. Shared-string references clone one `Arc`-backed raw
  payload. Dirty rewrite materializes shared rich text as a namespace-safe inline string without
  changing an item-level default namespace and reuses unchanged inline XML exactly; save/reopen
  retains both semantic channels. Ordinary runtime value, search, sort, chart, and formula paths use
  display text, while `PHONETIC` uses the phonetic channel. Desktop Excel evidence remains open.
- Cell value-channel boundary: a worksheet cell without a `v`/`is` child has no value regardless
  of `t`, in both `<c/>` and `<c></c>` forms; a formula cell without `v` is an uncomputed cache and
  never a cached empty string, while `t="str"` with an empty `v` is an empty string. Unknown cell
  types, duplicate or inline-string-misplaced `v` elements, empty boolean/numeric/error/date/
  shared-index lexicals, non-XSD boolean spellings, non-finite or non-decimal numbers, and unknown
  XML entities fail closed with part and cell context, while `&amp;`-style references in formula
  and value text are resolved instead of dropped. Rewrites emit `0`/`1` and the shortest
  round-trip decimal, so touched cells reopen to the identical typed value while untouched cells
  keep their bytes. The contract is `docs/interfaces/worksheet_cell_values.md`; Excel evidence for
  `true`/`false` and empty-`v` tolerance remains open.
- Execution backend boundary: correctly shaped refresh, spelling, fixed-format export, and print
  calls on Workbook, Worksheet, Chart, and sheet collections return stable `Unsupported` after
  object validation when no backend is configured. Malformed arguments retain their existing
  validation errors, and rejected calls create no output artifact or workbook state change;
  rejected refresh also records no external-access attempt.
- Encrypted OOXML boundary: a bounded CFB v3/v4 DIFAT/FAT/directory walk requires a root entry and
  both non-empty `EncryptionInfo` and `EncryptedPackage` streams before returning
  `EncryptedWorkbookUnsupported`. Legacy and partial compound containers are not misclassified;
  omitted/empty Password reaches this detection while non-empty Open/SaveAs Password remains
  rejected before read/prepare. Decryption, encryption, verifier, integrity, and inner-format
  identification remain unsupported.
- OPC digital-signature boundary: the codec inventories `_xmlsignatures` paths, signature
  content types, and origin/signature/certificate relationship markers while keeping the workbook
  readable. Any source or current artifact, including a content-type-only orphan, makes clean and
  dirty rewrites return `SignedPackageMutationUnsupported` before filesystem or host-writer output.
  The source inventory cannot be bypassed by manually replacing public package parts. Digest,
  certificate, and trust validation, explicit strip+audit, and re-signing remain unsupported.
- Active-content boundary: the codec inventories source/current VBA project/data/signature,
  XLM/dialog sheet, ActiveX/control property, OLE/embedded package, and custom UI markers from
  paths, content types, and relationships. Same-format and macro-capable saves preserve their part
  bytes and graph. XLSM/XLTM to XLSX/XLTX conversion returns
  `ActiveContentConversionUnsupported` before target creation instead of stripping only
  `vbaProject.bin`; the Windows Oracle rejects the same markers before Excel activation. Host code
  can explicitly select preserve/refuse/strip for snapshot serialization. Strip removes exclusive
  relationship closure, incoming XML anchors, active/orphan manifest entries, and macro/dialog sheet
  entries, retains shared descendants, and returns a deterministic audit without committing the
  open runtime baseline. Complex real-world ActiveX/VML/OLE/custom UI Oracle evidence remains open.
- External-data boundary: runtime opens preserve cached external workbook, DDE/OLE, connection,
  query-table, and Data Model artifacts without update, refresh, provider, filesystem-target, or
  network attempts; a typed refusal policy rejects markers before handle registration. The Windows
  Oracle applies a stricter refusal scan to the source and sandbox copy before COM construction and
  atomically records accepted/rejected preflight decisions. A host refresh callback and pinned
  isolated-Excel corpus remain unsupported.
- Read-only save boundary: `Workbook.Save` never overwrites a read-only source. `SaveAs` and
  `SaveCopyAs` use create-new targets for read-only workbooks; copy preserves the original
  read-only identity, while SaveAs detaches the open workbook to the new writable source.
- Close lifecycle boundary: all 48 combinations of prompt-dirty/source/SaveChanges/Filename/
  DisplayAlerts are regression-tested. Explicit save without a target and prompt-required
  headless close fail while leaving the workbook open; explicit discard and alerts-disabled
  omitted close are deterministic, and read-only close-save requires a create-new Filename.
- Durable save transaction: Save, SaveAs, SaveCopyAs, and Close(save) prepare and verify output,
  write a permission-preserving temporary file in the target directory, flush and sync it, then
  atomically replace or create the target and sync the parent before committing runtime state.
  Pre-replace fault injection preserves original bytes and dirty state; post-replace sync failure
  leaves a valid output and retryable dirty runtime. Host writers commit the baseline only after
  write and flush succeed.
- Formula cache persistence: scalar recalculation compares the evaluated value with the loaded
  cache and marks changed formula cells and their worksheet serialization-dirty without changing
  the prompt-facing `Workbook.Saved` state. A precedent-change → Calculate → Save → reopen
  regression verifies the new cached value and original formula text together.
- Calculation diagnostics: `calculate_workbook_with_report` returns deterministic one-based cell
  addresses for evaluated, unsupported, external-workbook, circular, volatile, and Excel-error
  outcomes. Unsupported and external formulas retain their previous cached values; volatile is an
  overlapping annotation, and unresolved categories make the report incomplete.
- Calculation environment: `ExcelRuntime::set_environment` injects a system or fixed clock, a
  UTC offset, and an optional random seed. Each calculation cycle evaluates against one
  `CalcContext`, so `NOW`/`TODAY` observe one clock reading in the workbook 1900/1904 date system
  and `RAND`/`RANDBETWEEN`/`RANDARRAY` draw from a reproducible per-session stream. Every
  calendar conversion in formula evaluation honors the workbook 1900/1904 date system. The
  contract is `docs/interfaces/runtime_environment.md`.
- Calculation order: each cycle memoizes every formula cell result and evaluates lexical
  precedents in post-order on an explicit stack, so volatile results are consistent across
  dependents, shared precedents are evaluated once, and deep chains or long cycles cannot
  overflow the native stack. Run-time references (`INDIRECT`/`OFFSET`) still recurse. The
  [incremental API](docs/interfaces/incremental_calculation.md) retains eligible static scalar
  dependencies across edits and falls back to full calculation for volatile or dynamic inputs.
  With `calcPr@iterate` enabled, workbook calculation
  iterates circular references up to `iterateCount` passes or until results move by at most
  `iterateDelta`. The contract is `docs/interfaces/calculation_order.md`.
- Calculation metadata lifecycle: `calcPr` mode, source `calcId`, and cache-completion state are
  parsed into typed codec state. A complete workbook calculation records completed caches; partial
  or uncomputed inputs set `calcId=0` and force full recalculation on load. A SHA-256 digest of
  formula inputs prevents a completed snapshot from surviving later cell/name/sheet/date-system
  mutations. Rewritten calculation state removes calc-chain part/relationship/content-type
  artifacts, preserves unknown `calcPr` attributes, and inserts a missing element before later
  workbook extension children.
- M5 pivot preservation: the codec inventories seven known pivot package kinds plus their internal
  opaque closure, incoming/shared and outgoing/external relationships, content types, compression,
  and raw bytes. Save-time gates protect clean and unrelated-cell edits and reject drift or dangling
  internal targets. Runtime preflight rejects unsafe direct Worksheet and sheet-collection
  lifecycle operations atomically and preserves same-workbook reorder across save/reopen.
  Chart-driven sheet lifecycle changes also check pivot ownership. The codec borrows the
  current payloads for verification. A separate persistent raw snapshot, typed pivot mutation
  and real Excel reopen evidence remain outstanding concerns.
- Behavioral Oracle foundation: Rust and .NET contracts, runtime adapter, differential gate bridge,
  COM runner, watchdog, exact suite capture-plan preflight, and the bounded fragment assembly/publish
  CLI are implemented and synthetic/fake-backed tests pass. A source-contract-tested Windows suite
  wrapper connects them, but this Linux host cannot parse or execute it.
- Real Excel behavioral cases: none pinned yet; the current Linux host cannot execute desktop Excel.
- Tracked corpus/golden XLSX fixtures: none yet; synthetic workbooks are generated inside tests.

## Stability

All crates are pre-1.0 and `publish = false`. Public APIs and serialized internal state may
change as compatibility evidence and internal boundaries evolve.
