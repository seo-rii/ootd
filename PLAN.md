# OOTD Phase 1 Plan

> This file is the historical implementation log. Use `STATUS.md` for current compatibility
> claims and `ROADMAP.md` for the active M0-M5 sequence. Historical completion markers are not
> evidence of real Excel agreement unless `STATUS.md` marks the surface as Oracle-verified.

## Goal

`ootd`는 단순한 `.xlsx` 파서/라이터가 아니라, 문서 번들에서 정의한 대로 Excel Object Model 호환 코어를 향해 가는 Rust 기반 라이브러리로 시작한다.

이번 첫 구현의 목표는 전체 제품을 한 번에 만들지 않고, 이후 확장이 가능한 최소 토대를 세우는 것이다.

## Reference Documents

- `excel_compatibility_bundle/excel_compatibility_architecture.md`
- `excel_compatibility_bundle/excel_project_structure_and_interfaces.md`
- `excel_compatibility_bundle/excel_engine_principles_and_pitfalls.md`
- `excel_compatibility_bundle/excel_test_corpus_and_validation_guide.md`
- `excel_compatibility_bundle/core_interfaces.rs`
- `excel_compatibility_bundle/sources.toml`
- `excel_compatibility_bundle/office-idl.schema.json`

## Fixed Principles

1. Object Model은 내부 저장 구조가 아니라 facade로 유지한다.
2. 포맷 codec은 runtime/calc를 직접 알지 않게 분리한다.
3. 초기 `.xlsx` 지원은 feature-complete보다 lossless-first round-trip을 우선한다.
4. unknown part, relationship, extension은 typed model과 별개로 보존 가능한 구조를 둔다.
5. 테스트는 synthetic fixture와 byte/package round-trip 검증을 기준으로 쌓는다.

## 2026-07-27 Compatibility Audit Execution Plan

이 절은 `79f8d6f` 기준 전체 Rust workspace, XLSX/OPC codec, runtime/object dispatch,
calculation, chart/pivot preservation, Windows Excel Oracle, CI와 문서 구조를 다시 감사한
결과의 실행 순서다. 상세 위험과 근거는 로컬 `RISK_REGISTER.md`의 stable ID
`OOTD-001`~`OOTD-044`에 있고, 아래 ID는 그대로 GitHub Issue 제목과 commit trace에
사용한다.

기능 breadth보다 다음 세 gate를 먼저 닫는다.

1. 성공한 저장은 durable output과 동일한 새 baseline을 commit하며 실패 시 live state와
   기존 파일을 유지한다.
2. 구현하지 않은 public argument/member/security policy는 성공처럼 보이지 않고
   fail-closed한다.
3. compatibility 표시는 synthetic test만으로 올리지 않고 pin된 desktop Excel observation을
   요구한다.

각 번호는 독립적으로 review/revert 가능한 work unit이다. behavior 변경은 반드시 실패
회귀를 먼저 확인하고 구현한 뒤 focused test, crate test, workspace locked test 순으로
확장한다. 한 work unit이 통과하면 conventional commit으로 현재 branch에 commit/push한 뒤
다음 번호로 이동한다. `RISK_REGISTER.md`, workspace `STAGING.md`, `MISTAKES.md`는 commit하지
않는다.

### Audit Wave 1 — Persistence And Data-Preservation Invariants

새 편집 기능은 이 wave의 release blocker가 닫힐 때까지 확대하지 않는다.

1. `OOTD-001` — 완료 (2026-07-27): Save/SaveAs의 durable output을 codec으로 다시
   검증·적재한 뒤 runtime baseline으로 commit한다. cell, defined name, chart, drawing의
   두 번 연속 저장과 기존 object handle 보존 회귀를 고정했다.
2. `OOTD-002` — 완료 (2026-07-27): `Workbook.Saved`를 사용자 저장 경고용
   `prompt_dirty`로 분리해 `Saved = true`가 worksheet/name/chart/drawing serialization
   delta를 지우지 않게 했다. 값·수식·clear/replace/sort/insert/delete/copy/cut/paste/fill
   mutation은 실제 변경일 때만 prompt 상태를 올리고, no-op assignment는 clean 상태를
   유지한다. `OOTD-046`의 formula-cache/package-graph 등 나머지 dirty-domain 분해는
   후속 work unit으로 남는다.
3. `OOTD-003` — 완료 (2026-07-27): source path가 없는 `Workbook.Save`는 serialization
   전에 stable `InvalidState` 오류로 `SaveAs`를 요구한다. clean/dirty workbook 모두
   열린 상태와 prompt/semantic state를 유지한다.
4. `OOTD-004` — 완료 (2026-07-27): read-only `Workbook.Save`를 거부하고 원본을
   overwrite하지 않는다. `SaveAs`/`SaveCopyAs`는 OS-level create-new로 새 filename만
   허용한다. `SaveCopyAs`는 read-only source identity를 유지하고, 성공한 `SaveAs`는 새
   writable source로 분리된다.
5. `OOTD-005` — 완료 (2026-07-27): prompt-dirty/source/SaveChanges/Filename/
   DisplayAlerts의 48개 조합을 상태표로 고정했다. 명시적 save는 실제 target이 있어야
   닫히며, prompt callback이 없는 headless runtime은 alert가 활성화된 dirty close에서
   stable 오류를 반환한다. read-only close-save는 create-new Filename만 허용한다.
6. `OOTD-006` + `OOTD-045` — 완료 (2026-07-27): Save/SaveAs/SaveCopyAs/Close(save)를
   verified prepare → same-directory temporary write/flush/sync → atomic replace/create-new →
   parent sync 순서로 통합했다. replace 전 5단계와 replace 후 sync fault를 주입해 원본 또는
   새 output의 유효성, temporary cleanup, 열린 runtime의 dirty state 보존을 고정했다.
   host writer API도 write/flush 성공 뒤에만 새 baseline을 commit한다.
7. `OOTD-007` — 완료 (2026-07-27): scalar formula 재계산 결과가 기존 cache와 다를 때
   formula cell과 worksheet를 serialization dirty로 기록한다. precedent 변경 → Calculate →
   Save → reopen 회귀로 formula text와 새 cached `<v>`가 함께 보존됨을 고정했다.
8. `OOTD-008` — 완료 (2026-07-27): public `CalculationReport`가 formula cell을
   evaluated/unsupported/external/circular/volatile/error로 주소별 분류한다. unsupported와
   external formula는 stale cache를 덮어쓰지 않으며, circular는 기존 `#CALC!` 결과와 별도
   진단을 함께 제공한다.
9. `OOTD-009` — 완료 (2026-07-27): `calcPr`의 mode/state/calcId를 typed state로
   복원하고, 미계산·부분 계산은 `calcId=0`, `calcCompleted=0`,
   `fullCalcOnLoad=1`, `forceFullCalc=1`로 Excel 재계산을 강제한다. 완전 계산은
   cache 완료 flag를 기록하며, calculation input이 이후 mutation으로 달라지면
   완료 snapshot을 재사용하지 않는다. 모든 재작성 경로는 stale calc chain을 제거하고
   원본 manual/autoNoTable mode와 알 수 없는 `calcPr` attribute를 보존한다.
10. `OOTD-046` — 완료 (2026-07-27): public `WorkbookDirtyDomains` snapshot으로
    prompt/semantic/serialization/formula-cache/package-graph/external-refresh 상태를
    독립적으로 관찰할 수 있게 했다. 기존 workbook mutation 지점은 공통 semantic marker를
    사용하며, 계산 cache writeback은 prompt/semantic 상태를 올리지 않고 formula-cache와
    serialization만 올린다. calc-chain 제거가 필요한 worksheet/name/calculation 변경은
    package-graph domain에 드러나고, 성공한 save baseline commit만 모든 domain과 계산
    snapshot을 정리한다. command별 전이표를 `docs/interfaces/workbook_dirty_domains.md`에
    고정하고, 모든 filesystem failure point, host write/flush failure, `SaveCopyAs`, 성공
    commit에서 전체 snapshot 보존/정리를 회귀로 검증한다. 아직 지원하지 않는 external
    refresh의 domain은 `false`로 고정하며 실제 활성화는 `OOTD-065`가 소유한다.

Wave 1 exit gate:

- 직전 성공 저장의 모든 semantic/package 변경이 이후 저장에서 사라지지 않는다.
- 저장 실패는 기존 파일, source path, live model, object handles와 dirty domain을 유지한다.
- `Saved = true`는 prompt 정책만 바꾸며 serializable delta를 제거하지 않는다.
- 계산 후 저장한 formula text/cache와 재계산 metadata가 서로 모순되지 않는다.

### Audit Wave 2 — Fail-Closed Public And Security Contracts

1. `OOTD-010` — 완료 (2026-07-27): `Workbook.SaveAs`의 Password,
   WriteResPassword, ReadOnlyRecommended, CreateBackup, AccessMode, ConflictResolution,
   AddToMru, TextCodepage, TextVisualLayout, Local을 type-check한 뒤, 생략과 실제 default
   equivalent만 허용한다. 나머지는 package prepare/file write 전에 stable `Unsupported`로
   거부하고 target/source identity/dirty domains 불변을 10-case matrix로 고정했다.
   capability 표는 `docs/interfaces/workbook_save_as.md`에 있다.
2. `OOTD-011` — 완료 (2026-07-27): `Workbooks.Open`의 `ReadOnly`는 실제 runtime/save
   policy에 연결하고, UpdateLinks는 생략/0/false를 offline no-update로 고정했다. Format,
   password, write reservation, read-only recommendation, text import, editable/notify/converter,
   MRU/local, repair/extract 옵션은 생략/default-equivalent만 허용하며 non-default는
   filesystem read 전에 stable `Unsupported`로 거부한다. 13-case matrix와 capability 표는
   `docs/interfaces/workbooks_open.md`에 있다.
3. `OOTD-012` — 완료 (2026-07-27): codec option은 현재 검증된
   `Excel365 + preserve_unknown_parts=true + read_calc_chain=true + lossless=true` 조합만
   허용한다. Excel2016/2021 profile, unknown-part drop, calc-chain skip, lossy save는
   package parse/serialization 전에 stable `Unsupported`로 거부한다. 각 field/profile의
   관찰 가능한 결과와 capability 표는 `docs/interfaces/xlsx_codec_options.md`에 있다.
4. `OOTD-013` — 완료 (2026-07-27): refresh, spelling, fixed-format export, print backend가
   없는 Workbook/Worksheet/Chart/시트 컬렉션 method는 public argument와 object validity를
   먼저 검증한 뒤 stable `Unsupported`를 반환한다. 정상 형태의 호출이 `Empty` 성공을
   위장하지 않고, export/print artifact와 workbook state를 만들거나 바꾸지 않음을
   20-surface matrix로 고정했다. capability 표는
   `docs/interfaces/unsupported_execution_methods.md`에 있다.
5. `OOTD-062` — 1단계 완료 (2026-07-27): CFB v3/v4 header와 DIFAT/FAT/directory
   chain을 입력 sector 수로 제한해 검사하고, root + non-empty `EncryptionInfo` +
   `EncryptedPackage` stream이 모두 있는 container만
   `EncryptedWorkbookUnsupported`로 분류한다. legacy/부분 CFB 오인 방지, direct open,
   `Workbooks.Open`의 omitted/empty/non-empty Password 경계를 고정했다. 2단계 완료
   (2026-12-23): Agile/Standard 암호화를 암호로 풀어 열고, 저장할 때 같은 암호로 다시 암호화한다.
   세부 계약은 `docs/interfaces/encrypted_ooxml.md`에 있다.
6. `OOTD-063` — 완료 (2026-07-27): `_xmlsignatures` path, OPC signature content type,
   origin/signature/certificate relationship type을 source/current package에서 inventory한다.
   서명 artifact가 하나라도 있으면 clean/dirty 구분 없이 모든 codec/runtime/file/host-writer
   rewrite를 stable `SignedPackageMutationUnsupported`로 출력 생성 전에 거부하고 source
   bytes, 열린 workbook, dirty domains를 유지한다. 암호학적 검증과 re-signing은 지원하지
   않는다. 2단계 완료 (2026-12-24): 서명을 명시적으로 지우고 지운 항목을 보고받은 뒤에는
   저장할 수 있다. 세부 계약은 `docs/interfaces/digital_signatures.md`에 있다.
7. `OOTD-022` 완료 + `OOTD-064` 1단계 완료 (2026-07-28): VBA project/data/signature,
   XLM/dialog sheet, ActiveX/control property, OLE/embedded package, custom UI를 path,
   content type, relationship marker로 source/current package에서 inventory한다. same-format과
   macro-capable target은 part graph를 보존하고, active-content가 있는 XLSM/XLTM→XLSX/XLTX는
   stable `ActiveContentConversionUnsupported`로 target 생성 전에 거부한다. Windows Oracle도
   같은 marker를 bounded XML preflight에서 Excel 실행 전에 차단한다. 세부 계약은
   `docs/interfaces/active_content.md`에 있다.
8. `OOTD-064` 2단계 완료 (2026-07-28, synthetic contract): typed
   `Preserve`/`Refuse`/`Strip` 정책, exclusive relationship closure 및 incoming anchor 제거,
   shared descendant 보존, active/orphan content-type·relationship 정리, macro/dialog sheet
   anchor 삭제와 deterministic `ActiveContentAuditManifest`를 codec/runtime snapshot API에
   연결했다. signed package는 독립 서명 정책이 먼저 거부한다. 복합 ActiveX/VML/OLE 및
   custom UI 실제 Excel fixture는 OOTD-064의 Oracle evidence 단계로 계속 열어 둔다.
9. `OOTD-065` 1단계 완료 (2026-07-28, synthetic contract): external workbook cache,
   DDE/OLE link, connection, queryTable, data-model의 path/content-type/relationship inventory와
   typed `OfflinePreserve`/`Refuse` open policy를 구현했다. 기본 open/save는 외부 접근 없이
   cache를 보존하고 access report는 update/refresh/access 미시도를 반환한다. Refuse는 handle
   등록 전에 stable error로 차단한다.
10. `OOTD-041` + `OOTD-065` Oracle preflight 단계 완료 (2026-07-28, synthetic/fake-backed):
    Windows runner가 COM session 생성 전에 source와 sandbox copy를 각각 bounded scan하며,
    external-link/connection/query-table/Data Model의 path/content-type/relationship marker를
    거부한다. 각 허용/거부 결정은 `manifest/preflight`에 원자적으로 기록되고 ordinary
    external hyperlink는 외부 데이터로 오인하지 않는다. host refresh/provider callback과
    실제 Excel corpus는 계속 열려 있다.
11. `OOTD-044` + `OOTD-059`: machine-readable capability manifest를 source of truth로 두고
   README/STATUS/ROADMAP/archived bundle drift를 CI에서 검출한다.

Wave 2 exit gate:

- 성공한 public call은 파일, 상태, event 또는 documented return이라는 관찰 가능한 결과가
  있다.
- 미지원 optional argument, 암호화, repair, refresh, active-content 정책은 silent ignore가
  없다.
- open만으로 외부 network/provider 접근이 일어나지 않는다.

### Audit Wave 3 — OOXML Discovery, Parsing, References And Invariants

1. `OOTD-014` 완료 (2026-07-28, synthetic): `/_rels/.rels`의 단일 internal
   `officeDocument` 관계에서 workbook main part와 owner `.rels` URI를 계산한다. 비표준
   `documents/book/main.xml`, 상위 경로를 거치는 worksheet target, 이동된 calc-chain으로
   sniff/load/no-op save/cell edit/save/reopen과 dangling/external/duplicate fail-closed를
   고정했다. runtime format retag/SaveAs도 발견된 main part의 content-type override를
   갱신한다. 세부 계약은 `docs/interfaces/ooxml_main_document.md`에 있다.
2. `OOTD-060` + `OOTD-020` 완료 (2026-07-28, synthetic): exact
   Strict/Transitional namespace·relationship·content-type table을 package-derived dialect로
   연결했다. Strict 비표준 main/shared-string/calc-chain fixture의 load/no-op/cell edit/reopen,
   runtime same-format SaveAs, mixed dialect·duplicate root·unknown content-type fail-closed를
   고정했다. 2026-12-24부터 Strict 패키지는 열 때 Transitional로 옮기고 저장할 때 되돌리므로
   drawing/chart/worksheet-structure mutation과 Strict→Transitional 변환이 된다. 반대 방향은
   `Unsupported`이며 실제 Excel evidence는 아직 없다. 세부 계약은
   `docs/interfaces/ooxml_dialect.md`에 있다.
3. `OOTD-015` + `OOTD-049` 1단계 완료 (2026-07-28, synthetic): workbook core,
   shared strings, worksheet cell codec가 namespace URI+local name으로 typed node를 판별하고
   arbitrary SpreadsheetML/relationship prefix와 namespace 재선언을 읽는다. dirty rewrite는
   기존 owner prefix를 새 `calcPr`, dimension, row, cell, formula/value/inline-string node에
   상속하며 foreign same-local node와 no-op raw part를 보존한다. 나머지 parser family,
   root/parent structure, unknown prefix/duplicate expanded attribute 진단과 공통 raw-fragment
   splice는 계속 열린다. 세부 계약은 `docs/interfaces/spreadsheetml_qnames.md`에 있다.
4. `OOTD-061`: Markup Compatibility/AlternateContent/extLst owner-aware 보존 정책을
   QName layer 위에 도입한다.
5. `OOTD-016` 완료 (2026-07-28, synthetic): workbook `sheet` record는 유효한 name,
   `1..=u32::MAX` sheetId와 실제 workbook relationship을 모두 요구하며 sheet ID,
   ASCII-case-insensitive name, relationship ID 중복을 fail-closed한다. 순번 ID, `SheetN`,
   default kind, 빈 part URI를 더는 발명하지 않고 save preflight도 실제 owner `.rels` graph로
   같은 검증을 수행한다. runtime copy/rename 뒤 source XML name이 잠시 뒤처지는 save rewrite는
   identity로 이름을 갱신한 뒤 최종 workbook part를 strict 재검증한다. implicit repair는 없으며
   explicit report가 있는 RepairMode는 아직 unsupported다. 세부 계약은
   `docs/interfaces/workbook_sheet_records.md`에 있다.
6. `OOTD-017` 완료 (2026-07-28, synthetic): worksheet `row@r`의 malformed/zero 값을
   fail-closed하고, `c@r`의 container-row 불일치와 `c@s` lexical 오류를 거부한다. 좌표는
   blank-cell elision 전에 선점하므로 empty/populated 조합을 포함한 duplicate cell이 map
   overwrite로 숨지 않는다. 오류는 worksheet part와 가능한 cell 주소를 포함하며 numeric
   style ID의 `cellXfs` 범위 진단도 part/cell 문맥을 사용한다. implicit repair는 없고 세부
   계약은 `docs/interfaces/worksheet_cell_records.md`에 있다.
   **다음:** `OOTD-018`/`OOTD-048` 공통 reference AST와 consumer migration.
7. `OOTD-018` 1단계 완료 (2026-07-29, synthetic): worksheet single-cell A1 parser는 ASCII
   column+row grammar, optional absolute marker와 enclosing-row 축약을 명시적으로 해석한다.
   base-26/base-10 누적은 checked arithmetic를 사용하고 `XFD1048576`을 즉시 상한으로
   적용하며, malformed suffix/range/sheet qualification/marker와 긴 overflow 입력을 원문이
   포함된 `Parse`로 거부한다. 모든 16,384개 column의 last-row formatter/parser round trip을
   고정했다. 세부 계약은 `docs/interfaces/worksheet_a1_cell_references.md`에 있다.
   **다음:** `OOTD-019`의 공통 grid/area 계약 위에서 `OOTD-018`의 공통 range AST와
   `OOTD-048` consumer migration을 완료한다.
8. `OOTD-019` 완료 (2026-07-29, synthetic): `office-common::ExcelLimits`가 row
   `1..=1_048_576`, column `1..=16_384`와 full-grid cardinality를 단일 계약으로 제공한다.
   `RangeArea`/`RangeSet`, model range read/write/clear, fallible direct cell/spill mutation,
   worksheet/runtime/chart/name consumer의 상한이 이 계약을 사용한다. `Rect`/`RangeArea`의
   `u64`/`usize` checked count를 allocation/indexing 경로에 연결해 `u32` 곱셈 overflow를
   제거했고, XLSX load/save preflight는 public field 우회로 생긴 invalid cell/dirty/spill
   state를 출력 전에 거부한다. raw public DTO field 자체를 닫는 작업은 `OOTD-031`/`OOTD-054`에
   남아 있다. 세부 계약은 `docs/interfaces/excel_grid_limits.md`에 있다.
   **다음:** 남은 package/model invariant `OOTD-031`~`OOTD-033`을 닫은 뒤 공통 reference AST
   `OOTD-018`/`OOTD-048`을 완료한다.
9. `OOTD-021`: Strict graph 편집과 Strict→Transitional 변환은 2026-12-24에 완료했다. 남은 것은
   Transitional→Strict 변환과 실제 Excel에서 여는 증거다.
10. `OOTD-029` 완료 (2026-07-28, synthetic): `[Content_Types].xml`은 package content-types
   namespace의 `Types` root만 수용하고 arbitrary bound prefix를 해석한다. 같은 namespace의
   direct `Default`/`Override`만 typed declaration으로 사용하며 required unqualified attribute,
   case-insensitive extension duplicate, canonical/absolute part-name duplicate와 empty-content
   구조를 fail-closed한다. opaque extension subtree의 same-local poison은 적용하지 않는다.
   세부 계약은 `docs/interfaces/opc_content_types.md`에 있다.
11. `OOTD-030` 완료 (2026-07-28, synthetic): 모든 typed `.rels` parse 경로가 package
   relationships namespace의 `Relationships` root와 direct `Relationship` expanded name을
   요구하고 arbitrary bound prefix를 수용한다. wrong/missing root namespace, foreign 또는
   nested same-local element, root text/CDATA를 fail-closed하며 기존 required unqualified
   attribute, duplicate ID, target mode와 internal target validation을 유지한다. 세부 계약은
   `docs/interfaces/opc_relationships.md`에 있다.
12. `OOTD-031` 1단계 완료 (2026-07-29, synthetic): public infallible `OpcPackage::new`를
   제거하고 `try_new`가 모든 part name을 package-relative spelling으로 정규화한 뒤 malformed
   name과 case/percent-equivalent identity duplicate를 package 생성 전에 원자적으로 거부한다.
   ZIP load, `add_part`, `to_bytes`도 같은 canonical identity validator를 사용하며 production
   재구성 경로는 오류를 전파하고 pinned fixture만 명시적으로 실패한다. 세부 계약은
   `docs/interfaces/opc_package_construction.md`에 있다.
   2단계 완료 (2026-07-29, synthetic): `WorkbookState::validate_for_save()`가 nonempty sheet
   collection, model-internal sheet ID/name/binding uniqueness, workbook ownership,
   worksheet-data presence, defined-name scope와 dynamic-array spill topology를 load/save 및
   chart graph materialization 경계에서 검증한다. malformed/out-of-range `localSheetId` load와
   dangling live-model local name은 fail-closed하며, unbound chart-sheet record의 완전한
   `(None, None)` 쌍만 별도 graph preflight 전 상태로 허용한다. 세부 계약은
   `docs/interfaces/workbook_state_save_validation.md`에 있다.
   3단계 완료 (2026-07-29, synthetic): state-only chart graph materialization 뒤 현재
   package의 discovered workbook part와 owner-relative relationships를 다시 읽어 model의 sheet
   count/order/ID, relationship ID, normalized target와 dialect-derived kind를 대조한다. target
   part 존재와 canonical OPC identity 기준 1:1 sheet ownership도 강제하며, name/visibility
   rewrite는 계속 허용한다.
   4단계 완료 (2026-07-29, synthetic): Preserve/Refuse 최종 serialization과 active-content
   Strip 완료 경계에서 package의 root 및 owner `.rels`를 전부 parse해 normalized internal
   target이 실제 canonical part로 resolve되는지 검증한다. External target은 package part를
   요구하지 않으며, relationship-part 판별도 OPC lookup과 같은 case/percent canonical
   identity를 사용한다. Strip은 orphan active marker를 먼저 정리한 뒤 남은 closure를
   검사한다. 세부 계약은 `docs/interfaces/opc_relationships.md`에 있다.
   5단계 완료 (2026-07-29, synthetic): active-content policy inventory 전에 bounded
   `[Content_Types].xml` parse와 exact part cache 대조를 수행하고, Preserve/Refuse 최종
   serialization 및 Strip cleanup 직후에는 manifest 존재, 모든 실제 part의 content-type
   coverage, canonical Override target 존재를 강제하고 manifest 자체를 향한 Override를
   거부한다. Default extension은 canonical identity의 마지막 path segment에서만 계산하며
   Strip Override cleanup도 OPC lookup과 같은 case/percent canonical identity를 사용한다.
   Strip의 workbook 보호·가시성 검증은 root relationship로 발견한 relocated
   Transitional/Strict main part를 기준으로 한다. public snapshot `Option`을 지워 검사를
   우회할 수 없으며 세부 계약은
   `docs/interfaces/opc_content_types.md`에 있다.
   6단계 완료 (2026-07-29, synthetic): final Preserve/Refuse 및 post-Strip relationship
   closure가 canonical case/percent identity로 모든 non-root `.rels`의 owner part 존재를
   강제한다. package-root alias만 owner 면제이고 empty owner, manifest owner, rel-of-rel,
   single-segment `.rels`, 중첩된 reserved `_rels` directory, relationships MIME의 잘못된 URI
   배치를 거부한다. active-content traversal도 같은 owner derivation을 사용해 root-level 및
   percent-aliased owner 관계를 정리하며, Strip 뒤 살아남은 ownerless part는 출력되지 않는다.
   `TEST-003` 완료 (2026-07-29, synthetic): `OpcPackage::to_bytes()`가 모든 ZIP entry에
   canonical DOS epoch `1980-01-01 00:00:00`을 명시해 wall clock을 직렬화에 주입하지 않는다.
   동일 package의 반복 output bytes와 entry metadata를 `office-opc` 회귀로 고정한다.
   7단계 완료 (2026-07-29, synthetic): public chart graph materializer의 no-op fast path와
   direct codec save가 모두 완전 materialized chart/drawing state를 실제 serialization package에
   대해 검증한다. map key/model ID와 workbook/host ownership, chart-frame binding, canonical raw
   part 단일 소유권, host sheet `.rels`의 drawing edge, drawing `.rels`의 chart rId/target을
   fail-closed한다. package-bound drawingless chart sheet와 materialized shared chart는 preserve-only
   예외로 유지하되 새 state-only shared graph 생성은 계속 거부한다. 세부 계약은
   `docs/interfaces/chart_drawing_graph_validation.md`에 있다.
   8단계 완료 (2026-07-29, synthetic): codec load, public chart/drawing materializer의 pre/post
   경계와 direct save가 worksheet/drawing support snapshot의 live sheet key, host part와
   owner-relative `.rels`를 검증한다. drawing relationship ID/binding/part inventory, canonical
   part uniqueness, source/summary map과 internal summary target도 일관되어야 한다. 새로
   materialize된 graph는 historical snapshot을 요구하지 않고, 변경된 drawing source/summary와
   relationship source가 inventory의 subset으로 invalidate되는 정상 경로는 유지한다. 세부 계약은
   `docs/interfaces/support_snapshot_validation.md`에 있다.
13. `OOTD-032` 완료 (2026-07-29, synthetic): `insert_cell`,
   `set_worksheet_source_xml`과 worksheet-data accessor가 live worksheet collection에 없는
   `SheetId`를 `NotFound`로 거부하고 전체 state를 유지한다. private
   `entry(...).or_default()` mutation helper를 제거했으며, pre-seeded orphan entry도 public
   mutable accessor로 열리지 않는다. `validate_for_save`는 public field 우회로 생긴 extra
   `worksheet_data` key를 `InvalidState`로 serialization/graph materialization 전에
   거부한다. `excel-model` 84개 회귀가 통과하며 세부 계약은
   `docs/interfaces/workbook_state_save_validation.md`에 있다.
   **다음:** `OOTD-033` atomic workbook-ID reassignment를 완료한 뒤 `OOTD-054` private
   command 전환을 진행한다.
14. `OOTD-033` 완료 (2026-07-29, synthetic): `assign_workbook_id`가 `OmResult`를 반환하고,
   chart map만 prepare clone해 모든 series `name`/`x_values`/`values`/`bubble_size`의 direct 및
   full-reference range를 검증·재구성한 뒤 model/worksheet/chart/drawing/chart-frame identity를
   한 번에 commit한다. malformed deserialized range는 chart/series/source context가 있는
   `InvalidState`를 반환하며 원본 state 전체가 유지된다. runtime open은 성공 후에만 handle을
   소비하고 active-content strip 및 prepared-save reload도 오류를 전파한다. `excel-model`
   86개 회귀가 통과하며 세부 계약은
   `docs/interfaces/workbook_state_save_validation.md`에 있다.
   **다음:** `OOTD-054` public field encapsulation을 작은 command boundary로 단계화한 뒤
   `OOTD-018`/`OOTD-048` common reference subsystem을 진행한다.
15. `OOTD-054` 1단계 완료 (2026-07-29, synthetic): `WorkbookState.worksheet_data` key
   topology를 private으로 전환하고 read-only map/accessor, validated construction DTO,
   existing-owner replacement, paired worksheet/data insert·remove와 dirty-clean command로
   외부 orphan insert/rekey를 닫았다. runtime add/copy/delete와 codec construction이 같은
   command 경계를 사용하고 chart-sheet materialization은 missing data를 default로 만들지 않고
   fail-closed한다. `excel-model` 90개 회귀가 통과하며 세부 계약은
   `docs/interfaces/workbook_state_save_validation.md`에 있다.
   2단계 완료 (2026-07-29, synthetic): live `WorkbookState.model`을 private으로 전환하고
   immutable getter와 display name/date system/add-in/format metadata command를 추가했다.
   workbook ID는 range-bearing chart source까지 검증하는 atomic reassignment만 허용한다.
   runtime dispatch, save baseline, active-content strip/reload와 XLSX codec/test가 모두 이
   경계를 사용한다. format command는 package content type과 detected format을 함께 갱신하는
   기존 retag transaction의 마지막 단계로만 사용하며 단독 format conversion을 주장하지
   않는다. `excel-model` 91개 회귀가 통과한다.
   3단계 완료 (2026-07-29, synthetic): worksheet rename/visibility, chart-sheet package
   binding과 exact-permutation reorder를 validated command로 전환했다. chart binding은 완전
   unbound 또는 동일한 complete binding만 허용하고 partial/retarget/duplicate를 mutation 전에
   거부하며 세 owner field를 함께 commit한다. runtime move는 모델 permutation을 먼저
   preflight하고 workbook XML 생성·교체 성공 뒤에만 order를 commit하며 collection move의
   destructive drain을 제거했다. visibility의 read-only/last-visible/selection 정책은 기존
   runtime에 유지한다. `excel-model` 94개 회귀가 통과한다.
   4단계 완료 (2026-07-29, synthetic): live worksheet collection을 private으로 전환하고
   immutable slice getter만 공개했다. mutable element/collection getter 없이 1,117개
   cross-crate access를 read-only getter와 기존 rename/visibility/bind/reorder/insert/remove
   command로 이관했다. by-value `into_parts`는 consumed state를 construction DTO로만 돌려주며
   `try_new` 전체 invariant 검증 없이는 live state로 복원할 수 없다. package mismatch 회귀는
   unchecked 우회 대신 이 validated reconstruction을 사용한다. `excel-model` 95개 회귀가
   통과한다.
   5단계 완료 (2026-07-29, synthetic): runtime worksheet rename은 old/new worksheet view와
   cloned defined-name/chart state에서 모든 fallible reference resolution과 retarget을 먼저
   수행한다. 성공 뒤에만 live worksheet rename과 준비된 name/chart state를 commit하며,
   unknown-sheet full reference가 앞선 chart raw rewrite 뒤 실패하는 회귀에서도 전체
   `WorkbookState`와 dirty domain이 보존된다. workbook/package 전체 clone은 추가하지 않았다.
   `excel-runtime` 721개 회귀가 통과한다.
   6단계 완료 (2026-07-29, synthetic): placement target이 있는 sheet-collection Copy는 대상
   `RuntimeWorkbook` clone에서 전체 sheet block을 준비하고, 모든 복사가 성공한 뒤에만 그
   clone을 live target으로 유지한다. 중간 오류면 원본 target과 object/stale registry,
   workbook/object handle allocator, active workbook/chart, selection, clipboard/find state를
   복원하고 준비 중 만들어진 임시 workbook도 제거한다. 두 chart sheet 중 두 번째 binding
   오류가 첫 번째 복사와 package/dirty/handle state를 남기지 않는 RED 회귀를 고정했으며
   `excel-runtime` 722개 회귀가 통과한다. correctness-first target clone 비용은
   `OOTD-034`/`OOTD-056` COW 후속에 남긴다.
   7단계 완료 (2026-07-29, synthetic): Copy 전용 snapshot/rollback을 공통
   `RuntimeWorkbookMutationSnapshot` 경계로 승격하고 `Worksheets.Add` 전체를 같은 prepared
   target에 묶었다. Count와 chart/dialog/macro sheet graph 생성, template 임시 workbook,
   workbook/content-type/relationship rewrite, model/support insert, calc-chain invalidation,
   handle/selection 갱신 중 어느 단계가 실패해도 원본 runtime과 session state를 복원한다.
   malformed workbook XML 때문에 chart/drawing part 생성 뒤 실패하는 `Charts.Add` RED가
   orphan graph part와 handle을 남기지 않으며 `excel-runtime` 723개 회귀가 통과한다.
   8단계 완료 (2026-07-29, synthetic): 개별 worksheet/chart-sheet Delete를 첫 live owner
   제거부터 workbook/relationship/content-type/package graph rewrite, calc-chain invalidation,
   stale handle과 selection/session 정리까지 같은 `RuntimeWorkbookMutationSnapshot`에 묶었다.
   malformed `[Content_Types].xml` 때문에 chart/drawing/model/support 제거 뒤 실패하는
   `Chart.Delete` RED가 전체 target runtime과 handle state를 복원한다. persistence snapshot
   회귀도 model/package뿐 아니라 support/pending graph, chart support source, calculation과
   dirty state를 비교하도록 확장했으며 `excel-runtime` 724개 회귀가 통과한다.
   9단계 완료 (2026-07-29, synthetic): `Sheets`/`Worksheets`/`Charts.Delete`의 검증 완료
   sheet block 전체를 외부 `RuntimeWorkbookMutationSnapshot`에 묶었다. 각 sheet의 중첩
   transaction이 성공해도 뒤쪽 sheet의 graph preflight나 mutation이 실패하면 collection
   호출 전 model/package/support/dirty 및 handle/session 상태로 복원한다. clean worksheet
   삭제 뒤 dangling opaque relationship을 가진 worksheet가 실패하는 RED가 첫 삭제 잔존을
   막으며 `excel-runtime` 725개 회귀가 통과한다.
   10단계 완료 (2026-07-29, synthetic): target-less
   `Sheets`/`Worksheets`/`Charts.Copy`를 source workbook에 고정한 외부
   `RuntimeWorkbookMutationSnapshot`에 묶었다. 새 workbook 등록과 기본 sheet 제거, 전체
   sheet block 복사·rename, handle/active-selection 갱신 중 실패하면 준비 중 workbook을
   제거하고 registry/allocator/active state를 호출 전으로 복원한다. 두 chart sheet 중 두
   번째 binding이 없는 RED가 첫 chart를 담은 새 workbook 등록 잔존을 막으며
   `excel-runtime` 726개 회귀가 통과한다.
   11단계 완료 (2026-07-29, synthetic): single-area와 multi-area `Range.Clear`의 직접
   `WorksheetData.cells/dirty/dirty_cells` mutation을
   `WorkbookState::clear_range_with_change` command로 교체했다. command는 전체 좌표의 spill
   child를 commit 전에 검사하고, 허용된 anchor의 spill metadata/owned extent와 cell/style,
   dirty tracking을 함께 갱신한다. `K10`과 `A20,K10`에서 materialized spill child 때문에
   실패하는 RED가 정상 cell을 포함한 workbook/dirty/session 불변을 고정하며
   `excel-runtime` 727개 회귀가 통과한다.
   12단계 완료 (2026-07-29, synthetic): single-area와 multi-area `Range.ClearFormats`의
   직접 style/cell/dirty mutation을 `WorkbookState::clear_range_formats_with_change`
   command로 교체했다. style-only edit는 spill child를 허용하되 topology에 참여하는 blank
   cell shell을 삭제하지 않으며 owner/range/dynamic metadata를 바꾸지 않는다. blank
   materialized spill child를 대상으로 한 `K10`과 `A1,K10` RED가 cell identity와 valid save
   topology를 고정하며 `excel-model` 97개와 `excel-runtime` 728개 회귀가 통과한다.
   13단계 완료 (2026-07-29, synthetic): single-area와 multi-area `Range.Replace`가 모든
   대상의 replacement plan을 immutable worksheet snapshot에서 만든 뒤
   `WorkbookState::replace_cells_with_change`로 한 번에 commit한다. command는 변경될 모든
   좌표의 spill child를 선검사하고, dynamic anchor formula replacement에서는 기존 owned
   extent를 지우면서 formula kind를 유지해 다음 calculation이 새 spill을 만들게 한다.
   `K10`과 `A20,K10` RED가 앞선 normal replacement를 포함한 workbook/dirty/session 불변을
   고정하며 `excel-model` 99개와 `excel-runtime` 730개 회귀가 통과한다.
   14단계 완료 (2026-07-29, synthetic): row/column `Range.Sort`의 직접 cell/dirty mutation을
   immutable source snapshot에서 준비한 destination map과
   `WorkbookState::rearrange_cells_with_change` command로 교체했다. command는 changed
   destination 전체의 spill anchor/child를 commit 전에 거부하고, 허용된 plain-cell batch와
   semantic dirty를 같은 mutable runtime borrow에서 commit한다. row sort의 `I10`과 column
   sort의 `J9` normal destination이 `J10` spill anchor보다 먼저 오는 RED가 두 orientation의
   workbook/dirty/session 불변을 고정하며 `excel-model` 101개와 `excel-runtime` 731개
   회귀가 통과한다.
   15단계 완료 (2026-07-30, synthetic): `Range.FillDown/Right/Up/Left`의 네 직접
   cell/dirty mutation과 multi-area 재귀 dispatch를 제거했다. runtime은 원본 cell map 위에
   destination-only overlay를 두고 area 순서대로 Fill을 시뮬레이션해 overlap 의미와 A1
   formula shift를 유지하며, 최종 source/destination 집합을
   `WorkbookState::fill_cells_with_change`로 한 번만 commit한다. command는 실제 값 변화와
   무관하게 비자명한 Fill의 모든 source/destination spill anchor/child를 먼저 거부한다.
   네 방향 destination·source-only spill RED, multi-area 앞선 area rollback, overlap 회귀가
   workbook/dirty/session 불변과 기존 의미를 고정하며 `excel-model` 104개와
   `excel-runtime` 735개 회귀가 통과한다.
   16단계 완료 (2026-07-30, synthetic): single-area `Range.Copy Destination`의 직접
   destination cell/dirty mutation을 immutable source snapshot과 최종 replacement map으로
   교체했다. source workbook은 복제 전에 모든 source coordinate의 spill anchor/child를
   검증하고, destination workbook은 실제 diff와 무관하게 전체 destination을 선검사한 뒤
   `WorkbookState::copy_cells_with_change`로 한 번만 commit한다. styled blank와 A1 formula
   shift, same/cross-workbook 의미는 유지한다. normal destination 뒤 spill anchor, spill
   anchor/child source, cross-workbook destination spill RED가 양쪽 workbook/dirty/session
   불변을 고정하며 `excel-model` 107개와 `excel-runtime` 738개 회귀가 통과한다.
   17단계 완료 (2026-07-30, synthetic): single-area `Range.Cut Destination`의 source write와
   destination clear/write를 immutable transfer plan과 prepared `WorkbookState` transaction으로
   이관했다. source와 destination의 모든 좌표를 diff 전에 spill anchor/child 검사하고,
   same-workbook은 하나의 state clone, cross-workbook은 양쪽 state clone에서 모든 fallible
   command를 끝낸 뒤 live state를 교체한다. same-sheet overlap은 destination 우선 의미를,
   styled source blank shell과 formula 이동 원문은 기존대로 유지한다. 기본 all-like Cut-mode
   `PasteSpecial`도 같은 경계를 사용하며 내부 임시 Range handle을 성공/실패 모두 회수한다.
   normal destination 뒤 spill anchor, anchor/child source, cross-sheet/workbook rollback,
   PasteSpecial session rollback, overlap RED가 양쪽 workbook/dirty/session 불변을 고정하며
   `excel-model` 110개와 `excel-runtime` 744개 회귀가 통과한다.
   18단계 완료 (2026-07-30, synthetic): cell-materializing custom `Range.PasteSpecial`의
   cell-by-cell destination write와 후속 Cut source clear를 immutable transfer plan으로
   교체했다. Copy/Cut mode와 read-only owner, 전체 source spill topology를 mutation 전에
   검증하고, SkipBlanks가 실제로 건너뛴 target만 replacement map에서 제외한다. Copy는
   destination command 하나로,
   Cut은 same-workbook cloned state 또는 cross-workbook 양쪽 cloned state에서 destination/source
   command를 모두 끝낸 뒤 live owner를 교체한다. 같은 시트 overlap과 A1 Copy shift/exact Cut,
   style-preserving clear 의미는 유지한다. 늦은 type/divide-by-zero, source/destination spill,
   SkipBlanks, overlap, cross-sheet/workbook commit RED가 양쪽 workbook/dirty/session 불변을 고정하며
   `excel-model` 110개와 `excel-runtime` 752개 회귀가 통과한다.
   19단계 완료 (2026-08-01, synthetic): `Range.Insert`/`Delete`의 네 방향 live lane
   mutation을 `WorkbookState::shift_cells_with_change` command로 교체했다. command는 전체
   shift corridor와 dynamic spill range/anchor/owner의 기하학적 교차를 실제 child cell
   materialization 여부와 무관하게 먼저 거부한다. immutable sparse cell snapshot의 모든
   source를 지운 final map 위에 허용된 shifted target을 덮고, Insert의 전체 target bounds를
   검증한 뒤 한 번만 commit한다. 뒤 column/row overflow와 Insert/Delete 네 방향 spill
   anchor/child, unmaterialized spill child RED가 workbook/dirty/session 불변을 고정하며,
   multi-lane Insert의 formula/cache payload가 save/reopen된다. `excel-model` 112개와
   `excel-runtime` 756개 회귀가 통과한다. formula/name/table/chart/drawing reference와 raw
   row/column metadata retarget은 이 cell-payload 단계의 호환성 주장에 포함하지 않는다.
   `BUG-004` 완료 (2026-08-01, synthetic): observable metadata mutation이 없는
   `xlPasteComments`, `xlPasteValidation`, `xlPasteColumnWidths` `Range.PasteSpecial`을
   Paste selector 해석 단계에서 이름이 포함된 stable `Unsupported`로 거절한다.
   Copy/Cut과 writable/read-only destination 회귀는 source/destination workbook snapshot,
   dirty domain, Find/CutCopyMode/clipboard session이 모두 불변임을 고정하며,
   `excel-model` 112개와 `excel-runtime` 759개 회귀가 통과한다.
   `BUG-005` 완료 (2026-08-01, synthetic): observable chart/format delta가 없는
   `xlPasteFormats`, `xlPasteComments`, `xlPasteValidation`, `xlPasteColumnWidths` `Chart.Paste`를
   Type selector 해석 단계에서 named `Unsupported`로 거절한다. 네 selector ×
   Copy/Cut, writable/read-only chart destination, clipboard 없음 회귀가 양쪽 workbook/chart
   snapshot, dirty domain, object registry/allocator, Find/CutCopyMode/clipboard session 불변과
   selector-first 오류 메시지를 고정하며 `excel-runtime` 762개 회귀가 통과한다.
   `BUG-006` 완료 (2026-08-01, synthetic): `Chart.Paste xlPasteValues`가 source array를
   읽은 뒤 첫 chart mutation 직전에 runtime workbook transaction을 열고, series topology
   교체, dirty 전파, 기존 series handle stale 처리, 임시 handle dispatch와 fallible
   `Series.Values` 설정을 하나의 commit/rollback 경계로 묶는다. non-finite source value가
   후반 검증에서 거절되는 same/cross-workbook Copy 회귀가 source/destination persistence
   snapshot, dirty domain, object registry/stale set/allocator, 기존 Series handle과
   Find/CutCopyMode/clipboard 상태를 정확히 복원하며 `excel-runtime` 764개 회귀가 통과한다.
   `BUG-007` 완료 (2026-08-08, synthetic): `Chart.Paste`가 values/formula source 적용을
   위해 생성하던 비공개 Chart/Range/SeriesCollection/Series handle을 allocator 경계 안에
   가두고, caller가 준 chart handle을 재사용한다. 성공 시 기존 caller-owned Series handle만
   의도대로 stale 처리하고 내부 handle과 allocator 증분은 제거하며, cross-workbook formula
   실패 시 source/destination workbook·dirty·전체 session을 그대로 복원한다. Copy 기반
   values/formula 성공과 formula 실패 회귀를 더해 `excel-runtime` 767개가 통과한다.
   `BUG-008` 완료 (2026-08-09, synthetic): `Chart.Paste`는 Copy와 동일하게 source data만
   적용하면서 Cut clipboard를 소비하던 경로를 제거했다. Cut mode는 destination mutability나
   chart mutation 전에 stable `Unsupported`로 거절하며, all/formulas/values와 same/cross-
   workbook 회귀가 source/destination persistence snapshot, dirty domain, object registry,
   Find/CutCopyMode/clipboard session을 그대로 보존한다. `excel-runtime` 769개가 통과한다.
   `BUG-009` 완료 (2026-08-09, synthetic): observable format mutation 없이 base source/value
   동작만 실행하던 `xlPasteAllExceptBorders`, `xlPasteAllUsingSourceTheme`,
   `xlPasteAllMergingConditionalFormats`, `xlPasteFormulasAndNumberFormats`,
   `xlPasteValuesAndNumberFormats`를 selector 이름이 포함된 stable `Unsupported`로 거절한다.
   다섯 selector와 기존 metadata-only 네 selector의 Copy/Cut, writable/read-only destination,
   clipboard 없음 회귀가 양쪽 workbook, dirty domain과 전체 session 불변을 고정한다.
   `excel-runtime` 769개가 통과한다.
   `OOTD-023` 완료 (2026-08-09, synthetic): `CellValue::try_number`와 validation contract가
   `NaN`/`±∞`를 거절하고, OM-to-cell coercion, direct/batch model mutation,
   `WorkbookState::validate_for_save`, worksheet numeric lexical parse/rewrite 경계가 같은
   invariant를 강제한다. `Range.PasteSpecial` arithmetic은 finite operands가 overflow한 결과도
   replacement 계획 안에서 거절해 late-cell 실패가 workbook/dirty/session을 바꾸지 않는다.
   `excel-model` 113개, `excel-runtime` 770개, `excel-xlsx` 2,921개 회귀가 통과한다.
   `ARCH-024` formula-owner 1단계 완료 (2026-08-09, synthetic): common reference 계층의 bounded
   A1 lexical detector가 quoted text와 function/name token을 건너뛰면서 cell/absolute/whole-axis
   reference를 식별한다. structural shift command는 workbook 전체 cell formula inventory에서
   A1 reference 또는 R1C1 family를 발견하면 corridor 계산과 live mutation 전에 stable
   `Unsupported`로 거절한다. Insert/Delete runtime 회귀는 외부 owner와 이동 owner 모두에서
   workbook/dirty/session snapshot 불변을 고정하고, reference-free formula payload의 기존
   save/reopen 성공 경로도 유지한다. `office-common` 27개, `excel-model` 114개,
   `excel-runtime` 771개 회귀가 통과한다.
   `ARCH-024` defined-name owner 2단계 완료 (2026-08-09, synthetic): workbook/worksheet scope의
   모든 defined name `FormulaSource`를 같은 structural preflight에 연결했다. bounded A1
   reference 또는 R1C1 source가 있는 이름은 scope와 display name을 포함한 stable
   `Unsupported`로 live mutation 전에 거절한다. 두 scope와 Insert/Delete runtime 회귀는
   workbook/dirty/session 불변을 고정하고, A1-family reference-free constant name은 기존
   structural shift와 save/reopen에서 그대로 보존된다. `excel-model` 115개와
   `excel-runtime` 772개 회귀가 통과한다.
   `ARCH-024` merged-cell owner 3a단계 완료 (2026-08-09, synthetic): worksheet
   `mergeCells/mergeCell@ref`를 namespace URI/local-name과 direct-parent depth로 읽어 bounded
   `Rect` inventory에 올린다. foreign/nested same-local node는 무시하고 missing/out-of-grid/
   inverted ref는 part URI가 있는 parse error로 거절한다. Insert/Delete의 실제 shift corridor와
   교차하는 merge만 scope/range-bearing `Unsupported`로 preflight하며 workbook/dirty/session을
   보존한다. 비교차 merge는 Insert와 save/reopen 뒤에도 유지된다. `excel-model` 116개,
   `excel-runtime` 773개, `excel-xlsx` 2,923개 회귀가 통과한다.
   `ARCH-024` standard data-validation owner 3b단계 완료 (2026-08-09, synthetic): worksheet
   `dataValidations/dataValidation@sqref`를 namespace URI/local-name과 direct-parent depth로
   읽고, whitespace-separated multi-area reference를 bounded `Rect` inventory로 확장한다.
   foreign/nested same-local node는 무시하고 missing/empty/out-of-grid/inverted/malformed sqref는
   part URI가 있는 parse error로 거절한다. Insert/Delete의 실제 shift corridor와 교차하는
   validation range만 sheet/range-bearing `Unsupported`로 preflight하며 workbook/dirty/session을
   보존한다. 비교차 validation은 Insert와 save/reopen 뒤에도 원문과 inventory가 유지된다.
   `excel-model` 117개, `excel-runtime` 774개, `excel-xlsx` 2,925개 회귀가 통과한다.
   `ARCH-024` standard data-validation formula-owner 3c단계 완료 (2026-08-09, synthetic): direct
   `dataValidation`의 QName-aware `formula1/formula2` text와 CDATA를 source order로 inventory한다.
   common bounded A1 detector가 reference-bearing validation formula를 발견하면 적용 `sqref`와
   shift corridor의 교차 여부와 무관하게 workbook-wide structural preflight에서 formula owner
   diagnostics를 포함한 `Unsupported`로 거절한다. reference-free number/string formula는 기존
   비교차 Insert/save/reopen 경로를 유지하고, formula simple-content에 nested XML이 있으면 part
   URI가 있는 parse error로 fail-closed한다. `excel-model` 118개, `excel-runtime` 775개,
   `excel-xlsx` 2,925개 회귀가 통과한다.
   `ARCH-024` x14 data-validation owner 3d단계 완료 (2026-08-09, synthetic): worksheet direct
   `extLst/ext/x14:dataValidations` 경로에서 exact Office 2010 Excel namespace의 owner와
   `xm:sqref`, `x14:formula1/formula2/xm:f`를 QName/depth-aware하게 inventory한다. multi-area
   sqref와 text/CDATA/XML general reference를 decoding하며 foreign/nested same-local tree는
   무시한다. empty/missing/duplicate/wrong-namespace/nested-value/out-of-grid/inverted/malformed
   owner는 part URI가 있는 parse error로 거절한다. standard owner와 같은 교차-range 및
   workbook-wide reference-formula preflight를 사용하고, reference-free 비교차 Insert는 x14
   XML과 inventory를 save/reopen에서 보존한다. `excel-model` 118개, `excel-runtime` 776개,
   `excel-xlsx` 2,927개 회귀가 통과한다.
   `ARCH-024` table relationship-owner 3e단계 완료 (2026-08-09, synthetic): worksheet direct
   `tableParts/tablePart@r:id`를 active Strict/Transitional dialect의 SpreadsheetML 및 Office
   Document Relationships QName으로 inventory한다. foreign/nested same-local tree는 무시하고,
   empty container와 missing/empty/duplicate relationship ID는 part URI가 있는 parse error로
   거절한다. table part target/range와 structured formula 의미가 아직 model에 없으므로 table
   relationship owner가 하나라도 있으면 workbook-wide structural preflight에서 worksheet/ID를
   포함한 stable `Unsupported`로 거절하고 workbook/dirty/session을 보존한다. `excel-model`
   119개, `excel-runtime` 777개, `excel-xlsx` 2,929개 회귀가 통과한다.
   `ARCH-024` relationship-bound table owner 3f단계 완료 (2026-08-09, synthetic): worksheet
   marker를 실제 relationship에 결합하고 active dialect table type, internal target, target part,
   exact content type와 SpreadsheetML table root를 검증한다. bounded `table@ref`와 direct
   `calculatedColumnFormula`/`totalsRowFormula`를 typed owner로 inventory하며 malformed 또는
   불완전한 binding은 load/save에서 fail-closed한다. A1 reference-bearing table formula는
   workbook-wide로 거절하고, 실제 shift corridor와 교차하는 table range만 거절한다.
   reference-free table의 비교차 Insert는 save/reopen 뒤에도 table part와 owner inventory를
   보존한다. `excel-model` 120개, `excel-runtime` 777개, `excel-xlsx` 2,932개 회귀가 통과한다.
   `ARCH-024` raw row/column metadata owner 3g단계 완료 (2026-08-09, synthetic): direct
   `sheetData/row`의 non-identity attribute와 non-cell opaque child를 full-row owner로,
   direct `cols/col@min/@max`를 bounded full-column owner로 QName-aware inventory한다. foreign 및
   nested same-local node는 무시하고 missing/malformed/out-of-grid/inverted column 범위와 duplicate
   direct row index는 part URI가 있는 parse error로 거절한다. 실제 shift corridor와 교차하는
   row/column owner만 stable `Unsupported`로 거절하며, 비교차 Insert는 raw XML과 typed inventory를
   save/reopen에서 보존한다. `excel-model` 121개, `excel-runtime` 778개, `excel-xlsx` 2,934개
   회귀가 통과한다.
   `ARCH-024` chart-source owner 3h단계 완료 (2026-08-09, synthetic): 모든 chart series의
   name/x-values/values/bubble-size 직접 source와 optional full-reference의 typed `RangeSet`을
   structural preflight에 연결한다. workbook identity와 range shape를 검증하고, target worksheet의
   실제 shift corridor와 교차하는 source만 chart/series/slot/sheet/range diagnostics를 포함한
   stable `Unsupported`로 거절한다. 위치를 증명할 수 없는 unresolved A1/R1C1 source와 3D range도
   mutation 전에 fail-closed한다. 비교차 Insert는 chart formula와 cell 이동을 save/reopen에서
   보존하고 Insert/Delete 실패는 workbook/dirty/session snapshot을 유지한다. `excel-model` 122개,
   `excel-runtime` 779개, `excel-xlsx` 2,934개 회귀가 통과한다.
   `ARCH-024` drawing-anchor owner 3i단계 완료 (2026-08-10, synthetic): target worksheet를
   host하는 drawing의 typed one-cell/two-cell marker를 checked 0-based→1-based grid range로
   변환하고 실제 shift corridor와 교차할 때만 drawing/object/sheet/range diagnostics를 포함한
   stable `Unsupported`로 거절한다. absolute/free-floating anchor는 cell owner가 아니므로
   허용하고, 좌표를 모델에서 증명할 수 없는 opaque/unresolved anchor와 cell-bound absolute
   조합은 mutation 전에 보수적으로 fail-closed한다. 비교차 Insert는 cell 이동과 two-cell
   drawing XML/typed anchor를 save/reopen에서 보존하며 교차 Insert/Delete와 opaque owner 실패는
   workbook/dirty/session snapshot을 유지한다. `excel-model` 123개, `excel-runtime` 780개,
   `excel-xlsx` 2,934개 회귀가 통과한다.
   `OOTD-043`/`OOTD-085` corpus replay 기반 1단계 완료 (2026-08-10, synthetic): 고정
   `manifest/suite_manifest.json`에서 case/input을, 각 run의 `manifest/run_manifest.json`에서
   observation을 읽는 bounded `PinnedSuiteArtifacts` 경로를 추가했다. root/parent/file symlink,
   non-regular file, Windows portable-path alias와 크기 초과를 fail-closed하고 suite/case/input/
   observation metadata 및 exact SHA-256을 replay 전에 검증한다. 변조와 symlink regression을
   포함한 `excel-oracle` 23개 테스트가 통과한다. 실제 Excel observation은 아직 없다.
   `OOTD-043`/`OOTD-085` repeated-capture 기반 2단계 완료 (2026-08-10, synthetic): suite의 exact
   desktop Excel engine fingerprint에 묶인 두 run이 case-insensitive하게 distinct한 ID를 갖고,
   양쪽 모든 `mustMatch` case가 완료되며 canonical typed observation이 exact comparison에서
   일치할 때만 `RepeatedExcelRunEvidence`를 반환한다. status drift, failed/incomplete required case,
   reused run ID, non-Excel engine과 첫 mismatch path를 fail-closed한다. 기존 Excel↔OOTD 비교와
   공유하는 typed payload comparator는 engine-kind entry contract를 분리했다. `excel-oracle` 24개
   테스트가 통과한다. 실제 Excel observation은 아직 없다.
   `OOTD-043`/`OOTD-085` suite-run assembly 기반 3단계 완료 (2026-08-10, synthetic): Windows
   watchdog가 case별로 만든 non-empty suite subset manifest/observation을 full-run과 동일한
   metadata/hash/typed contract로 읽는다. 동일 exact run ID/profile/engine fragment만 허용하고,
   누락·중복·cross-run 조합 및 tampered observation을 거절한 뒤 suite 순서와 canonical
   `observations/<case-id>/oracle.json` 경로를 가진 complete in-memory `RunBundle`로 조립한다.
   `excel-oracle` 26개 테스트가 통과한다. 실제 Excel observation은 아직 없다.
   `OOTD-043`/`OOTD-085` atomic run materialization 기반 4단계 완료 (2026-08-10, synthetic):
   existing destination과 symlink parent를 거절하고 complete coverage/canonical path/hash/size/
   engine/typed observation을 재검증한 뒤 unique sibling temp root에 create-new·flush·sync한다.
   observation을 먼저, manifest를 마지막에 쓰고 destination 재검사 후 한 번의 directory rename으로
   공개한다. 실패 시 temp root를 정리하고 기존 destination은 보존한다. publish/reload, existing
   sentinel, tampered-before-output regression을 포함한 `excel-oracle` 28개 테스트가 통과한다.
   실제 Excel observation은 아직 없다.
   `OOTD-043`/`OOTD-085` fragment assembly CLI 기반 5단계 완료 (2026-08-11, synthetic):
   `excel-oracle assemble-run`이 suite root, 반복 fragment root와 fresh output root를 명시적으로
   받아 기존 bounded loader/assembler/atomic publisher를 하나의 cross-platform command로 연결한다.
   최대 fragment 수를 4,096개로 제한하고 command-line 계약 오류와 artifact 검증/공개 오류를
   exit 2/1로 구분하며 성공 시 run ID, case/observation 수와 canonical artifact 경로를 JSON receipt로
   반환한다. complete two-case publish/reload, incomplete coverage no-output와 missing-value process
   regression을 포함한 `excel-oracle` 31개 테스트가 통과한다. 실제 Excel observation은 아직 없다.
   `OOTD-043`/`OOTD-085` capture-plan preflight 기반 6단계 완료 (2026-08-11, synthetic):
   `excel-oracle capture-plan`이 suite manifest 계약과 모든 case/input의 bounded path/type/size 및
   exact SHA-256을 검증한 뒤에만 suite 순서, 상대 case/input 경로, 고정 hash와 expected Excel
   profile을 JSON으로 반환한다. 변조 input은 plan stdout 없이 exit 1로 거부한다. process regression을
   포함한 `excel-oracle` 32개 테스트가 통과한다. 실제 Excel observation은 아직 없다.
   `OOTD-043`/`OOTD-085` Windows suite orchestration 기반 7단계 완료 (2026-08-11,
   source-contract): `run-suite.ps1`이 preflight 성공 전에는 capture root를 만들지 않고, 각
   case/input source와 private verified copy의 SHA-256을 다시 확인한 뒤 child PowerShell에서 기존
   case watchdog를 순서대로 실행한다. 하나라도 non-zero이면 final output 없이 중단하고 diagnostic
   capture plan/fragment/status를 남긴다. 모든 case 성공 뒤에만 반복 fragment 인수로 atomic assembly를
   실행하고 JSON receipt/status를 기록한다. 4개 source-contract 회귀를 포함한 Python 계약 13개가
   통과한다. 현재 Linux host에는 PowerShell/.NET이 없어 script parse/runtime 및 Excel COM 실행은
   검증하지 못했다.
   `OOTD-024` 완료 (2026-08-11, synthetic): canonical `#UNKNOWN!`과 source에서 읽은 알 수 없는
   오류 lexical을 구분하는 `CellError::UnknownLexical(String)`을 추가하고 known/unknown error
   token의 parse/render contract를 common value model에 통합했다. worksheet dirty rewrite,
   formula/chart text rendering, calculation input digest와 Oracle observation이 같은 exact lexical을
   사용하며, 알 수 없는 `t="e"` 셀을 강제 dirty-save/reopen해 원문을 보존하는 회귀를 고정했다.
   `excel-xlsx` 2,936개와 `excel-oracle` 33개 회귀가 통과한다.
   `OOTD-025` 완료 (2026-08-11, synthetic): worksheet `t="d"` 값을 검증된
   `IsoDateTime` typed value로 읽고 date/date-time, fractional second와 timezone offset의 exact
   lexical을 dirty-save/reopen에서도 보존한다. 잘못된 calendar/time/offset은 part URI와 cell
   coordinate를 포함해 fail-closed하며, locale coercion은 수행하지 않는다. Excel serial 변환은
   호출자가 1900/1904 date system과 wall-clock 보존/UTC normalization 정책을 모두 명시하는
   API로만 제공한다. Rust 1.88 compile, `office-common` 31개와 `excel-xlsx` 2,938개를 포함한
   workspace 전체 회귀가 통과한다.
   `OOTD-026` 완료 (2026-08-14, synthetic): shared/inline string의 표시 문자열과 phonetic
   문자열을 분리하고, formatting run, `xml:space`, `rPh`/`phoneticPr`, foreign subtree와
   namespace context를 검증된 exact raw OOXML sidecar에 보존한다. public builder와 serde 입력은
   source QName, token boundary, root metadata 및 display/phonetic projection을 raw payload에서
   다시 검증해 불일치 상태를 거부한다. 같은 shared-string을 참조하는 cell은 raw payload를
   `Arc`로 공유하며, dirty rewrite는 item-level default namespace 의미까지 유지하는 inline
   string으로 materialize하고 기존 inline rich text는 원문을 재사용한다. 일반 runtime
   값·검색·정렬·차트·수식 coercion은 표시 문자열을 사용하고 `PHONETIC`만 보존된 phonetic
   channel을 사용한다. Rust 1.88 workspace compile, `office-common` 39개, `excel-runtime` 781개,
   `excel-xlsx` 2,942개와 `excel-oracle` 33개를 포함한 workspace 전체 회귀가 통과한다.
   entity reference 수정 (2026-09-03, synthetic): quick-xml이 `&amp;`/`&lt;`/character
   reference를 별도 GeneralRef event로 내보내는데 worksheet cell parser가 Text/CDATA만 처리해
   `<f>A1&amp;"x"</f>`가 `A1"x"`로 로드되고 dirty rewrite가 손상된 수식/값을 저장했다. 공용
   decoder로 reference를 해석하고 알 수 없는 entity는 fail-closed하며 load/dirty-save/reopen
   회귀를 `cell_value_fidelity` module로 고정했다.
   `OOTD-066` 완료 (2026-09-05, synthetic): worksheet cell의 value channel을 `v` element 존재
   여부로 모델링해 `<c/>`와 `<c></c>` 두 형태가 동일하게 동작한다. `t`만 있고 값이 없는 cell은
   Blank(스타일이 없으면 materialize하지 않음), `v` 없는 formula cell은 uncomputed cache,
   `t="str"`의 빈 `v`만 빈 문자열이다. 알 수 없는 `t`, 중복 또는 inlineStr 내부의 `v`, 빈
   b/d/e/n/s lexical, XSD 4형식 이외의 boolean, finite xsd:double 문법 밖의 숫자, 잘못된 shared
   index는 part/cell context와 함께 fail-closed한다. boolean/numeric canonical lexical과 빈
   error lexical validation을 `office-common`에 두고 model preflight와 rewriter가 공유한다.
   26개 cell channel의 load/no-op/unrelated-edit/touched-rewrite/reopen matrix를 고정했다.
   `office-common` 43개, `excel-xlsx` 2,952개를 포함한 workspace 전체 회귀가
   통과한다. 계약은 `docs/interfaces/worksheet_cell_values.md`.
   **외부 gate:** pinned Windows Excel host에서 wrapper를 실행해 서로 다른 run ID의 독립 run 두
   개를 수집하고 repeated-capture gate를 통과시킨다.
   `OOTD-027`/`OOTD-028`/`OOTD-067` group model 완료 (2026-09-30, synthetic): shared formula
   master/`si`/`ref`/child와 data table을 `WorksheetData.formula_groups`로 모델링하고, 빈 `<f/>`
   element를 읽으며, 알 수 없는 `t`, 누락·잘못된·중복 `si`, master 없는 child, range 밖 child,
   top-left가 아닌 data table anchor, 두 group 또는 spill이 함께 소유한 cell을 fail-closed한다.
   dirty rewrite는 `t`/`ref`/`si`를 지우지 않고 child의 빈 `<f/>`를 그대로 다시 쓴다. 모든 public
   값·수식·transfer·fill·sort·structural shift command가 group cell을 원자적으로 거부하고 format-only
   command는 허용하며 save preflight가 일관되지 않은 group을 거부한다. shared/legacy-array/
   dynamic-array/normal/data-table의 load/no-op/unrelated-edit/touched-rewrite/targeted-mutation/
   reopen matrix를 고정했다. 계약은 `docs/interfaces/worksheet_formula_groups.md`.
   shared child 계산 완료 (2026-09-30, synthetic): runtime open이 master 수식을 R1C1로 거쳐 각
   child 위치로 옮겨 상대 참조는 이동하고 절대 참조는 유지된다. `Range.Formula`, dependency scan,
   `Calculate`가 child를 formula cell로 다루고 열린 workbook을 dirty로 만들지 않으며, child 수식
   편집은 fail-closed하고 save는 원래 `<f t="shared" si="N"/>`와 갱신된 `<v>`만 쓴다.
   `OOTD-038`/`OOTD-039`/`OOTD-047` environment 주입 완료 (2026-09-30, synthetic):
   `ExcelRuntime::set_environment`가 system/fixed `RuntimeClock`, UTC offset, random seed를
   받는다. calculation cycle마다 하나의 `CalcContext`를 사용해 모든 `NOW`/`TODAY` cell이 같은
   clock reading을 workbook 1900/1904 date system serial로 보고, `RAND`/`RANDBETWEEN`/`RANDARRAY`는
   process-global generator 대신 seed로 재현 가능한 session stream을 쓴다. 계약은
   `docs/interfaces/runtime_environment.md`.
   workbook date system 평가 완료 (2026-09-30, synthetic): `DATE`/`DATEVALUE`/`YEAR`부터
   `WORKDAY`/`NETWORKDAYS`, `TEXT` date format, coupon/day-count 재무 함수까지 모든 calendar 변환이
   `CalcContext`의 `DateSystem` 하나를 거친다. 1904 workbook은 serial 0을 1904-01-01로 보고 그
   이전 날짜를 `#NUM!`으로 거부한다.
   **다음 로컬:** `OOTD-040`/`OOTD-050`/`OOTD-051` common value/coercion/reference/error model,
   calculation session dependency graph, SCC/cycle, memoization과 calc monolith 분리.
   진행 (2026-09-30, synthetic): calculation cycle마다 formula cell 결과를 memoize해 volatile cell이
   모든 dependent에게 하나의 값을 주고 공유 precedent는 한 번만 평가된다. lexical dependency
   graph를 explicit stack post-order로 평가해 4,000-cell chain과 3,000-cell cycle이 stack overflow로
   process를 중단시키지 않는다. lexical back edge는 provisional이라 `A1`의 `=AREAS(A1:B2)` 같은
   reference-only cycle은 정상 계산된다. 계약은 `docs/interfaces/calculation_order.md`.
   calc monolith를 family별로 분리했다: context, evaluator, scalar/aggregate function table,
   date/time, text, lookup, numeric, engineering, matrix, financial, A1/R1C1 reference text와 7개
   family별 `FormulaParser` impl block. `calc/mod.rs`는 공용 type, expression grammar, dispatch만
   남아 약 4,100줄이다. common value/coercion/error model은 같은 ID로 남아 있다.
   persistent dependency index 완료 (2026-12-24): 각 formula가 실제로 읽은 영역을 보관하고
   `Application.Calculate`는 변경이 닿는 formula만 계산한다. test와 corpus sweep의 `recalculate`
   stage가 그 결과를 전체 계산과 비교한다.
   dynamic-array cell metadata 완료 (2026-09-30, synthetic): load가 workbook `sheetMetadata`
   part를 해석해 `cm`이 `XLDAPR` `fDynamic="1"`로 이어질 때만 `t="array"`를 dynamic array로 보고,
   나머지는 보호되는 고정 크기 `LegacyArray` group으로 모델링한다. save는 모든 dynamic anchor에
   dynamic `cm`을 쓰고 package에 없으면 `xl/metadata.xml`, relationship, content-type override를
   추가해 새 `Formula2` 배열이 Excel에서 `{=...}` CSE 배열로 열리지 않게 한다. dynamic anchor가
   아닌 cell의 stale dynamic `cm`은 지우고 외부 cell-metadata part에 추가하는 것은 거부한다.
   계약은 `docs/interfaces/dynamic_array_metadata.md`.
   iterative calculation 완료 (2026-09-30, synthetic, `OOTD-075`): `calcPr`의 `iterate`/
   `iterateCount`/`iterateDelta`를 검증된 `WorkbookIteration`으로 round-trip하고, iteration이 켜지면
   workbook 계산이 pass를 반복하며 circular reference는 이전 pass 값을 읽고 iteration 상한이나
   maximum change 이하 수렴에서 멈춘다. iteration이 없으면 circular reference는 `#CALC!`로 남는다.
   **다음 로컬:** `OOTD-076`/`OOTD-077` locale coercion과 `@`/`#` 연산자 의미.
   진행 (2026-09-30, synthetic): codec이 cell formula를 file grammar와 typed grammar 사이에서
   변환한다(`_xlfn.`/`_xlfn._xlws.` future function, `LET`/`LAMBDA`의 `_xlpm.` parameter,
   `_xlfn.SINGLE`↔`@`, `_xlfn.ANCHORARRAY`↔`#`). Excel 수식이 입력한 그대로 평가·표시되고 입력한
   수식은 Excel이 요구하는 prefix와 함께 저장되어 `#NAME?`으로 열리지 않는다. runtime은 `@`를
   수식의 행/열 implicit intersection으로 평가하고 `#N/A` 같은 error literal을 해석한다.
   `RuntimeEnvironment::locale`(소수/그룹 구분자와 숫자 날짜 순서, system separator를 끄면
   `Application.DecimalSeparator`/`ThousandsSeparator`가 대신함)이 `VALUE`/`DATEVALUE` coercion을
   결정한다. 계약은 `docs/interfaces/formula_file_grammar.md`와
   `docs/interfaces/runtime_environment.md`. 2026-12-24부터 `RuntimeLocale::language`가 언어를
   밝히지 않은 숫자 서식(`aaa`, `ggge`, `[DBNum1]`, 동아시아 내장 날짜)의 표시를 결정한다. 계약은
   `docs/interfaces/cell_text.md`.
   **다음 로컬:** `OOTD-078` defined name scope, built-in/hidden name, constant, multi-area/3D/
   external reference와 lifecycle retargeting.
   진행 (2026-09-30, synthetic): name이 constant, name chain, 단일/다중 area range, sheet scope
   shadowing, 호출 가능한 `LAMBDA` name, array constant로 평가된다. evaluator에 cell formula와
   함수 인수의 `&` 연결과 numeric aggregate용 inline `{…}` array constant를 추가했다. name formula의
   상대 참조는 A1 기준 저장 형식대로 호출 cell에서 해석되고 grid 밖으로 나가면 wrap한다. 전체 행/열
   `Insert`/`Delete`는 거부하는 대신 cell formula와 절대 참조 defined name을 Excel처럼 확장·축소·
   `#REF!`로 retarget한다. merged cell, validation/conditional format range, hyperlink, auto filter,
   selection, 행/열 metadata도 기록된 shift log를 XLSX rewriter가 replay해 함께 이동하고, comment와
   VML note anchor도 각 part에서 이동한다. chart series source와 chart frame anchor도 이동한다.
   table은 행 편집에서 이동·확장하고 양옆 열 편집에서 이동한다. 그림과 도형도 drawing part 안에서
   이동한다. shift가 이동하거나 다시 쓰는 shared formula group은 일반 formula로 풀린다. 부분
   corridor, R1C1, 3D, 상대 name, table 내부 열 편집, table header나
   comment가 있는 cell 삭제는 여전히 fail-closed한다. 계약은
   `docs/interfaces/defined_name_evaluation.md`.
16. `OOTD-055`: part, relationship, sheet, cell, member/argument와 repair/security context를
   structured error에 추가한다.

Wave 3 exit gate:

- 합법적인 alternate prefix/main-part URI는 보존되고 malformed/ambiguous package는
  deterministic error 또는 명시적 repair report를 낸다.
- public mutation만으로 orphan sheet, dangling relationship, partial identity rebind를
  만들 수 없다.
- 모든 reference consumer가 동일한 syntax와 XFD1048576 limit를 사용한다.

### Audit Wave 4 — Cell, Formula And Calculation Fidelity

1. `OOTD-023` + `OOTD-024` + `OOTD-025` + `OOTD-026` + `OOTD-066` 완료: cell type별
   blank/missing/formula-cache fidelity model과 load/edit/save matrix가 고정되었다.
2. `OOTD-027` + `OOTD-028` + `OOTD-067`: normal/shared/legacy-array/data-table/dynamic-array
   formula group model, group-level mutation preflight와 shared child 계산 완료.
3. `OOTD-038` + `OOTD-039` + `OOTD-047`: clock, timezone, locale, date system, RNG와 runtime
   policy를 workbook/session `RuntimeEnvironment`/`CalcContext`에 주입한다. clock, UTC offset,
   RNG 주입과 date 함수의 1904 해석 완료; locale은 `OOTD-076`에 남아 있다.
4. `OOTD-040` + `OOTD-050` + `OOTD-051`: common value/coercion/reference/error model,
   calculation session dependency graph, SCC/cycle, memoization을 만들고 calc monolith를
   function family별로 분리한다.
5. `OOTD-075` + `OOTD-076` + `OOTD-077`: calculation mode/iteration, locale coercion,
   `@`/`#`와 modern dynamic-array metadata를 Excel observation에 맞춘다.
6. `OOTD-078`: defined name scope, built-in/hidden name, constants, multi-area/3D/external
   reference와 lifecycle retargeting을 완성한다.

Wave 4 exit gate:

- cell type과 formula group마다 no-op, unrelated edit, targeted mutation, save/reopen matrix가
  있다.
- 한 calculation cycle의 clock/RNG/volatile result와 dependency order가 결정적이다.
- 지원하지 못한 formula와 cycle/partial calculation은 stale cache를 성공 결과로 위장하지
  않는다.

### Audit Wave 5 — Excel-Proved Practical Compatibility

1. `OOTD-041` + `OOTD-042` + `OOTD-043` + `OOTD-085`: Oracle preflight를 closure 기반으로
   강화하고, format-aware case schema와 첫 hash-pinned end-to-end Excel corpus를 만든다.
2. `OOTD-079`: existing chart series/category/title formula retarget과 cache invalidation을
   preservation-first capability로 고정한다.
3. `OOTD-080`: pivot cache worksheet source range retarget과 refresh-on-open을 shared-owner
   preflight 뒤 제한적으로 지원한다.
4. `OOTD-068`: style/theme/number-format typed mutation과 deduplicating allocator를 구현한다.
5. `OOTD-069`: row/column metadata, dimensions, merge/unmerge mutation을 구현한다.
6. `OOTD-070`: table, structured reference, AutoFilter와 SortState를 구현한다.
7. `OOTD-071`: data validation과 range/sheet lifecycle retargeting을 구현한다.
8. `OOTD-072`: conditional formatting priority/dxf/extension preservation을 구현한다.
9. `OOTD-073`: hyperlink, legacy note/VML, threaded comments/person closure를 구현한다.
10. `OOTD-074`: worksheet view/pane/selection/page/print settings을 구현한다.
11. `OOTD-081`: typed pivot/cache를 cache records부터 PivotTable, slicer/timeline,
    PivotChart 순의 독립 capability gate로 연다.
12. `OOTD-082`: drawing/image/shape/OLE lifecycle과 row/column anchor update를 구현한다.
13. `OOTD-083` + `OOTD-084`: OM lifecycle/identity/collection semantics와
    alerts/events/headless prompt suppression 정책을 behavioral Oracle case로 고정한다.
14. `OOTD-086`: Excel build/channel/architecture/locale/date-system/package-kind profile
    matrix를 compatibility release gate로 연결한다.

Wave 5 exit gate:

- 필수 corpus는 input/OOTD output/Excel output/observation/profile manifest를 hash-pinning한다.
- Excel open/save/reopen에서 repair가 없고 pivot refresh, chart appearance/anchor, formula
  result와 package graph가 case rule에 맞는다.
- release note는 profile별 pass/known-difference/unsupported를 자동 생성한다.

### Cross-Cutting Refactoring And Resource Ratchets

아래 항목은 관련 wave의 invariant가 먼저 고정된 뒤 별도 commit으로 수행한다. semantic
변경과 mechanical movement를 한 commit에 섞지 않는다.

- `OOTD-034` + `OOTD-035` + `OOTD-056`: immutable `Arc<[u8]>` part store, COW/digest
  snapshot, single-pass sniff/load, streaming/reuse writer와 peak RSS/save-latency gate.
- `OOTD-036` + `OOTD-037`: source/detected/target format과 decoded/runtime identity 책임 분리.
- `OOTD-052`: runtime/xlsx/chart encoder monolith를 persistence, registry, package discovery,
  workbook/worksheet/style/drawing/active-content boundary로 분해.
- `OOTD-053`: IDL에서 member identity, argument schema, defaults/aliases와 dispatch skeleton을
  생성하고 handwritten semantics만 유지.
- `OOTD-057`: runtime/xlsx test monolith를 fixture DSL과 domain module로 분해하면서 test
  name/count hash를 유지.
- `OOTD-058`: runtime/xlsx strict Clippy ratchet, .NET build/unit lane, parser/rewrite fuzz와
  resource/performance gate 확대.

### Immediate Regression Inventory

Wave 작업은 아래 이름을 우선 사용한다. 이름이 이미 존재하면 같은 contract를 확장하고
중복 test를 만들지 않는다.

- `sequential_save_commits_previous_cell_edits`
- `sequential_save_commits_defined_name_edits`
- `sequential_save_commits_chart_and_drawing_edits`
- `saved_true_does_not_clear_serialization_dirty`
- `save_without_source_path_fails`
- `read_only_save_never_overwrites_source`
- `close_save_changes_without_target_fails_without_closing`
- `atomic_save_failure_preserves_original_and_dirty_state`
- `passwords_are_given_changed_and_taken_away`
- `open_corruptload_nondefault_is_rejected_until_repair_exists`
- `calculate_save_reopen_persists_formula_cached_value`
- `unsupported_formula_is_reported_and_forces_recalc_on_open`
- `root_relationship_discovers_nonstandard_workbook_part`
- `prefixed_spreadsheetml_round_trips`
- `duplicate_cell_and_invalid_sheet_id_fail_closed`
- `a1_parser_rejects_beyond_xfd1048576_and_overflow`
- `iso_date_cell_round_trips`
- `shared_formula_attributes_round_trip`
- `legacy_array_and_dynamic_spill_have_distinct_edit_rules`
- `macro_to_xlsx_conversion_has_no_orphan_active_content`
- `pivot_source_ref_update_opens_and_refreshes_in_excel`
- `chart_formula_retarget_preserves_anchor_and_style`

### Compatibility Completion Definition

어떤 surface도 다음 evidence를 모두 갖기 전에는 `Oracle-verified` 또는 무조건적인
“Excel-compatible”로 표시하지 않는다.

1. typed input/output/error/unsupported contract
2. malformed/edge synthetic contract test
3. no-op 및 unrelated-edit round-trip preservation
4. targeted mutation과 relationship closure validation
5. pin된 desktop Excel profile의 repair-free open/save/reopen
6. value/formula/package graph/object-model differential observation
7. external access, macro, signature, prompt security policy
8. input 대비 memory/time resource gate
9. build/locale/format별 capability manifest entry

증거가 부족한 surface는 `Partial`, `Preserve-only`, `Experimental`, `Unsupported` 중 하나로
남긴다.

## Implemented So Far

- `docs`
  - 심화 구현 전에 따라야 할 공식 spec root와 intake 순서를 `docs/spec_roots.md`에 정리했다.
  - Excel OM source acquisition 절차와 환경별 pinning 경계를 `docs/specs/om_source_acquisition.md`에 정리했다.
  - future Windows runner가 따라야 할 input/output contract를 `docs/specs/windows_capture_runner.md`에 정리했다.
  - Step 1 확정 범위를 `dispid`, getter/setter origin, alias/type info, inheritance metadata까지로 고정했다.
- `specs/pinned`
  - `om_sources.toml`을 추가해 Excel 16.0 type library, `Microsoft.Office.Interop.Excel` PIA, 그리고 Windows capture 시점에 확정해야 할 channel/build/arch 필드를 분리해 고정했다.
  - `windows_capture.template.toml`과 `office_idl_excel_om.template.json`을 추가해 capture runner input과 canonical dataset placeholder를 고정했다.
  - `excel_pia_public_surface.template.json`을 추가해 synthetic PIA public surface capture JSON shape를 고정했다.
  - `raw_typelib_identity.template.json`을 추가해 type library GUID/IID/CLSID capture JSON shape를 고정했다.
  - Step 1에서 member-level origin, alias, inheritance metadata를 템플릿에 반영했다.
- `office-idl`
  - bundled schema를 Rust struct로 적재하고 JSON load helper를 제공한다.
  - optional sidecar metadata를 통해 namespace, type library GUID, IID, CLSID, origin, alias, inheritance 같은 capture identity를 보존한다.
- `office-codegen`
  - IDL 문서를 읽어 요약 통계를 만드는 최소 codegen metadata 경로를 제공한다.
  - pinned OM source manifest를 읽고 capture readiness를 요약하는 최소 loader를 제공한다.
  - synthetic PIA public surface capture JSON을 `office-idl` document로 정규화하는 최소 extractor 경로를 제공한다.
  - raw type library identity와 PIA surface를 함께 읽어 library/version alignment를 검증하는 capture bundle 경로를 제공한다.
  - capture bundle 정규화 시 document/interface/class sidecar metadata에 type library GUID, IID, CLSID를 주입한다.
- `office-capture`
  - pinned Windows capture template을 로드하고 Windows absolute path와 capture root boundary를 검증한다.
  - raw/snapshot/log/manifest/checksum output layout을 `capture_root` 기준으로 정규화한다.
  - portable test 환경에서도 검증 가능한 raw bundle writer와 manifest/checksum writer를 제공한다.
- `office-common`
  - runtime/codec가 공유하는 error, id, workbook/sheet metadata primitive를 정리한다.
- `office-opc`
  - ZIP package를 entry 단위로 로드하고 원본 bytes를 보존한다.
- `excel-model`
  - workbook/sheet/opaque part 상태를 묶는 canonical state를 제공한다.
  - worksheet cell storage와 rectangular range read/write를 제공한다.
- `excel-xlsx`
  - `workbook.xml`과 `workbook.xml.rels`에서 sheet metadata와 target uri를 추출한다.
  - worksheet cell과 shared string을 읽어 model에 적재한다.
  - dirty worksheet save에서 `sheetData`와 `dimension`을 다시 써서 변경 값을 package에 반영한다.
  - 기존 worksheet의 row/cell/formula 속성과 metadata row를 가능한 범위에서 유지하면서 dirty save를 수행한다.
  - dirty cell이 아닌 기존 cell은 raw XML fragment를 재사용해 shared string storage와 lightweight opaque payload를 가능한 범위에서 보존한다.
  - dirty row가 아닌 기존 row는 raw XML fragment를 재사용해 row 내부 non-cell payload와 원래 row layout을 가능한 범위에서 보존한다.
  - dirty row와 dirty cell도 original child sequence를 따라 opaque payload를 다시 써서 row-local/cell-local unknown XML을 가능한 범위에서 보존한다.
  - dirty row에 새 cell을 삽입할 때도 original segment order를 기준으로 다음 existing cell 및 trailing opaque payload 앞에 배치해 row-level XML 순서를 최대한 유지한다.
- `excel-runtime`
  - load/save orchestration, workbook/session lookup, object-handle dispatch, range get/set을 제공한다.
  - `Application.Calculate`, `Application.Evaluate`, `Worksheet.Evaluate`와 numeric-first formula evaluator를 제공한다.
  - arithmetic/comparison/logical/math helper, aggregate/count/statistical helper, criteria aggregate, lookup/reference and reference metadata helper, date/time serial/week/text-parse helper, error/info helper, focused text helper formula subset을 회귀 테스트와 함께 제공한다.

## Implementation Order

### Phase 0. Workspace bootstrap

- Rust workspace와 공통 메타데이터를 만든다.
- `docs/`, `specs/`, `fixtures/`, `crates/` 기본 구조를 만든다.
- 번들에 들어 있던 스펙 레지스트리와 IDL schema를 canonical 위치로 옮긴다.

### Phase 1. Build-time contract and core primitives

- `spec intake`
  - 심화 OM 작업 전에 `docs/spec_roots.md` 기준으로 공식 문서 루트와 machine-readable source acquisition path를 고정한다.
  - Excel type library/PIA 추출물을 `office-idl` canonical dataset으로 정규화하는 경로를 준비한다.
  - `specs/pinned/om_sources.toml`에 stable identity와 pending Windows capture field를 분리해 source pinning을 시작한다.
  - `dispid`, getter/setter origin, alias/type info, inheritance metadata를 capture contract의 Step 1 범위로 고정한다.
- `office-idl`
  - canonical schema를 Rust 타입으로 적재하는 crate를 만든다.
  - 지원 상태, interface/member/typeRef를 serde 기반으로 로드 가능하게 만든다.
- `office-codegen`
  - 아직 전체 codegen은 하지 않더라도, IDL을 읽어 Rust-friendly metadata로 변환하는 최소 파이프라인을 만든다.
- `office-common`
  - error, ids, value, range/address primitive를 정리한다.

### Phase 2. Lossless XLSX foundation

- `office-opc`
  - ZIP package 엔트리와 relationship/content-type 보존 레이어를 만든다.
- `excel-model`
  - workbook/worksheet/cell의 최소 canonical model을 만든다.
- `excel-xlsx`
  - `.xlsx` sniff/load/save 최소 경로를 만든다.
  - workbook/sheet 메타데이터와 opaque part 보존을 우선 지원한다.
  - no-op save에서 package 손실이 없도록 round-trip 테스트를 추가한다.

### Phase 3. Runtime vertical slice

- `excel-runtime`
  - `create_workbook`, `open_workbook`, `save_workbook`, `get/set range values`의 최소 host를 만든다.
  - `Application`/`Workbook`/`Worksheet`/`Range` 중심의 object-handle dispatch vertical slice를 연결한다.
  - numeric-first formula evaluator와 `Application.Calculate`/`Evaluate`, `Worksheet.Evaluate`를 같은 runtime slice에 묶는다.
  - dynamic array, string/date-heavy semantics, broader parity는 후속 단계로 남긴다.

## Next Execution Plan

아래 순서는 현재 코드베이스 기준의 실제 다음 작업 순서다.
핵심 선행 조건은 `Windows capture -> canonical office-idl dataset -> facade/runtime integration` 흐름이다.

### Step 1. Capture Schema Hardening

- 상태
  - core schema/template/codegen hardening 완료
  - 실제 Windows capture artifact로 검증하는 단계는 Step 2 이후에 이어진다.
- 목표
  - Windows에서 추출할 raw artifact shape를 member-level까지 고정한다.
  - `dispid`, getter/setter origin, alias/type info, inheritance metadata를 capture contract에 포함할지 확정한다.
- 산출물
  - `specs/pinned/*.template.json` 업데이트
  - `office-idl` sidecar metadata 확장
  - synthetic capture regression 추가
- 선행 의존성
  - 없음
- 병렬화 가능
  - `office-idl` schema/type 확장
  - synthetic capture fixture 확장
  - capture/output contract 문서 보강

### Step 2. Windows Capture Runner Implementation

- 상태
  - `office-capture` crate 기반 config loader, output layout resolver, raw bundle writer, manifest/checksum writer 구현 완료
  - invocation plan 계산과 PowerShell script emission 구현 완료
  - execution bundle materialization과 receipt template까지 구현 완료
  - execution receipt file 기반 bundle completion까지 구현 완료
  - 실제 Windows host execution lifecycle은 다음 slice로 남아 있다.

- 목표
  - `windows_capture.template.toml`을 읽고 실제 Windows + Excel 환경에서 raw capture bundle을 생성한다.
  - 먼저 invocation plan을 계산하고, 필요하면 emission-only script를 생성한다.
  - `capture_manifest.json`, `raw_typelib_identity.json`, `excel_pia_identity.json`, `excel_pia_public_surface.json`, snapshot artifact를 일관된 경로에 쓴다.
  - `office_idl_excel_om.json`은 생성하지 않고 downstream extractor 전용 경로로 예약한다.
- 산출물
  - runner script 또는 executable
  - invocation plan / emission script
  - config loader
  - raw output writer
  - manifest/checksum/log layout
- 선행 의존성
  - Step 1
- 병렬화 가능
  - config/CLI loader 구현
  - invocation plan / script emission 구현
  - `oleview`/`tlbimp` invocation wrapper
  - output path/layout validation 테스트
  - manifest/checksum schema tests

### Step 2.1. Step 2 Contract Tests And Docs

- 상태
  - output layout, downstream reservation, failure-mode contract 문서화 완료
  - layout regression은 `office-capture` crate 테스트로 고정했다.
  - invocation plan과 script emission boundary를 문서에 추가했고, manual `oleview` 단계와 automated interop reflection 범위를 구분했다.

- 목표
  - Windows capture runner의 실패 조건, path layout, downstream boundary를 문서와 테스트로 고정한다.
- 산출물
  - `docs/specs/windows_capture_runner.md` contract update
  - `specs/pinned/windows_capture.template.toml` layout update
  - output layout regression tests
- 선행 의존성
  - Step 1
- 병렬화 가능
  - docs/template tightening
  - output layout regression tests
  - failure-mode expectation tests

### Step 2.2. Direct-Exec Preparation

- 상태
  - `scripts/capture.ps1`, `manifest/execution_plan.json`, `manifest/execution_receipt.template.json` materialization 구현 완료
  - receipt-aware `capture_manifest.json` completion 경로를 library 테스트로 고정했다.
  - `manifest/execution_receipt.json`을 읽어 completion하는 CLI/library 경로도 구현 완료
- 목표
  - emitted PowerShell script를 output bundle 안에 파일로 materialize한다.
  - `capture_manifest.json`과 `output_checksums.json`의 completion boundary를 direct-exec 전/후로 나눈다.
  - Windows host에서 script를 실행할 때 어떤 receipt가 완료로 간주되는지 명시한다.
- 산출물
  - emitted script path
  - execution bundle materialization helper
  - execution receipt file path
  - receipt/manifest completion contract
- 선행 의존성
  - Step 2.1
- 병렬화 가능
  - emitted script path layout 문서화
  - receipt/manifest completion boundary 정의
  - direct-exec preflight expectation tests

### Step 2.3. Direct-Exec Launcher Generation

- 상태
  - launcher path는 `scripts/run_capture.cmd`로 고정했고, launcher status template/result path는 `manifest/direct_exec_status.template.json`과 `manifest/direct_exec_status.json`으로 고정했다.
  - capture receipt path는 `manifest/execution_receipt.template.json`과 `manifest/execution_receipt.json`으로 고정했다.
  - launcher materialization과 receipt-driven completion, 그리고 launcher/status template materialization은 끝났다.
- 목표
  - generated launcher를 `scripts/run_capture.cmd`에 두고, launcher status template/result를 `manifest/direct_exec_status.template.json`과 `manifest/direct_exec_status.json`에 둔다.
  - capture receipt는 `manifest/execution_receipt.template.json`과 `manifest/execution_receipt.json`으로 유지한다.
  - launcher generation 이후 남는 direct-exec wrapper boundary를 다음 slice로 넘긴다.
- 산출물
  - generated launcher path
  - launcher status template path
  - launcher status result path
  - capture receipt path
  - direct-launch wrapper boundary definition
- 선행 의존성
  - Step 2.2
- 병렬화 가능
  - launcher path layout 문서화
  - status template/result path contract 문서화
  - launcher generation regression tests

### Step 2.4. Direct-Exec Runtime Orchestration

- 상태
  - `run_execution_bundle` library path와 `--run-execution-bundle DIR` CLI mode를 추가해 Windows host에서 `scripts/run_capture.cmd`를 spawn하고 `manifest/direct_exec_status.json`을 읽은 뒤 final manifest/checksum completion까지 잇는 wrapper를 구현했다.
  - non-Windows host rejection과 materialized launcher/script preflight failure는 테스트로 고정했다.
  - 남은 일은 실제 Windows host에서 end-to-end validation을 돌리고 manual `oleview` step 운영 방식을 다듬는 것이다.
- 목표
  - Windows host에서 `scripts/run_capture.cmd`를 실제로 실행하는 wrapper를 안정적으로 제공한다.
  - process exit code, host identity, tool invocation result, status file population을 launcher/status/receipt contract에 맞춰 연결한다.
  - `manifest/direct_exec_status.json`과 `manifest/execution_receipt.json`을 실행 결과로 갱신하고, final manifest completion을 그 결과와 연결한다.
- 산출물
  - Windows process spawn wrapper
  - host identity/status writer
  - tool result/exit code propagation
  - final manifest orchestration
  - non-Windows/preflight regression tests
- 선행 의존성
  - Step 2.3
- 병렬화 가능
  - Windows host validation fixture 수집
  - `oleview` manual-step UX 정리
  - failure-path regression tests

### Step 3. Canonical OM Dataset Generation

- 상태
  - `office-codegen` generator path가 capture bundle directory를 canonical `office-idl` JSON output으로 정규화한다.
  - synthetic bundle regression과 capture bundle validator로 contract를 고정했다.
  - 실제 Windows-captured bundle을 pinning하는 일은 아직 남아 있다.
- 목표
  - `office-codegen`에서 capture bundle directory를 읽어 canonical `office-idl` JSON output을 생성한다.
  - `typeLibraryGuid`, `iid`, `clsid`, `dispid`, property normalization을 모두 canonical dataset으로 고정한다.
- 산출물
  - capture bundle validator
  - canonical JSON writer
  - synthetic bundle regression
- 선행 의존성
  - Step 2
- 병렬화 가능
  - typelib identity mapping
  - PIA member normalization
  - snapshot comparison / coverage report
  - canonical JSON write regression

### Step 4. OM Metadata Tables And Coverage Report

- 상태
  - `office-codegen` registry/coverage path가 pinned dataset을 기준으로 우선 surface metadata table을 만든다.
  - `Application`, `Workbook`, `Worksheet`는 registry에 들어오고, `Range`는 synthetic dataset에서 missing focus surface로 보고될 수 있다.
  - Step 5 dispatch 경로는 이 registry를 metadata source로 사용한다.
- 목표
  - pinned dataset을 기준으로 `Application`, `Workbook`, `Worksheet`, `Range` 우선 surface의 metadata table을 만든다.
  - 현재 구현 범위와 미구현 범위를 support state와 missing focus surface 기준으로 보고 가능하게 만든다.
- 산출물
  - focus surface registry
  - coverage summary
  - missing focus surface reporting
  - synthetic regression
- 선행 의존성
  - Step 3
- 병렬화 가능
  - `Application`/`Workbook` surface table
  - `Worksheet`/`Range` surface table
  - coverage summary/report generator
  - missing focus surface regression

### Step 5. Runtime Dispatch Vertical Slice

- 상태
  - `excel-runtime`의 object-handle dispatch slice를 workbook/worksheet/range facade 기준으로 구현했다.
  - Step 4 registry를 dispatch metadata source로 연결했고, stale-handle rejection과 member gating까지 포함하는 최소 vertical slice를 닫았다.
  - 현재 범위는 `Application`/`Workbooks`/`Workbook`/`Worksheets`/`Worksheet`/`Range`의 최소 get/set/invoke와 `Variant`/`OmValue` coercion, stale object rejection, collection item lookup, workbook/worksheet mutation의 일부까지다.

- 목표
  - `excel-runtime`에 object handle 기반 최소 dispatch를 붙인다.
  - `Workbook`, `Worksheet`, `Range` thin facade를 `office-idl` metadata 기준으로 연결한다.
  - Step 4 registry를 dispatch metadata source로 사용한다.
  - handle lifecycle, property/method dispatch, stale-handle rejection, and minimal coercion을 한 slice로 묶는다.
- 산출물
  - application/workbooks/worksheets/range handle lifecycle
  - dispatch get/set/invoke
  - stale object rejection
  - metadata-backed member gating
  - `Variant`/`OmValue` coercion path
- 선행 의존성
  - Step 4
- 병렬화 가능
  - workbook/session handle lifecycle
  - worksheet/range property dispatch
  - coercion/error mapping 회귀 테스트
  - metadata gating regression tests

### Step 5.1. Runtime Calculation And Evaluate Slice

- 상태
  - `Application.Calculate`, `Application.Evaluate`, `Worksheet.Evaluate`를 runtime dispatch에 연결했다.
  - 수식 엔진은 arithmetic, comparison, logical, math helper, aggregate/count/statistical helper, criteria aggregate, lookup/reference and reference metadata helper, date/time serial/week helper, error/info helper subset을 현재 regression으로 고정했다.
  - A1 reference, sheet-qualified A1 reference, in-cell `FormulaR1C1` conversion 경로를 현재 계산 slice에 연결했다.
- 목표
  - runtime mutation path에서 실제로 쓸 수 있는 numeric-first 계산 경로를 확보한다.
  - `Evaluate` entry point와 in-cell formula recalculation이 같은 parser/evaluator를 공유하게 한다.
  - 지원하지 않는 수식은 workbook state를 오염시키지 않고 예측 가능한 오류로 남긴다.
- 산출물
  - formula parser/evaluator
  - `Application.Calculate`
  - `Application.Evaluate` / `Worksheet.Evaluate`
  - calculation regression tests
- 선행 의존성
  - Step 5
- 병렬화 가능
  - scalar/logical helper expansion
  - aggregate/criteria function expansion
  - error/info helper expansion
  - runtime calculation 문서화

### Step 6. XLSX Fidelity Follow-up

- 현재 위치
  - `Step 6.1`부터 `Step 6.4`까지는 완료됐다.
  - `Step 6.5`는 `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1900`까지 완료됐고, broader style/theme typed preservation만 명시 PENDING으로 남아 있다.
  - `Step 6.6`은 hyperlink/comment mutation-aware rewrite와 chart/drawing raw graph preservation 회귀를 `Step 6.6b2b2b2b2b2f2b2cj`까지 확장했다.
  - 현재 남은 범위는 deeper `style/theme` typed preservation과 추가 XLSX fidelity/corpus 확장이다.
- 세부 단계
  - `Step 6.1 DONE` worksheet rewrite baseline과 raw XML preservation
  - 범위: dirty worksheet save, `mergeCells`, raw row/cell fragment, row/cell opaque payload 보존
  - `Step 6.2 DONE` formula cached value / calcChain handling
  - 범위: untouched formula cached value 보존, dirty mutation 시 stale `calcChain` invalidation, clean save에서 calcChain 유지
  - `Step 6.3 DONE` style/theme artifact byte preservation과 support-part guard
  - 범위: `styles.xml`, `theme1.xml`, workbook rels byte-preservation, styled blank / styled formula cell round-trip, explicit styles/theme support-part fail-fast
  - `Step 6.4 DONE` worksheet-local hyperlink/comment support integrity
  - 범위: `sheet rels`, `comments.xml`, `vmlDrawing` target 추적, `r:id`/relationship type 검증, `comments.xml` comment anchor ref drift 검증
  - `Step 6.5a DONE` styles.xml typed validation
  - 범위: typed stylesheet summary, style-id to cellXfs bounds validation, broken xf component reference rejection, custom `numFmtId` definition validation, minimal `theme1.xml` typed root validation
  - `Step 6.5b1 DONE` workbook-level style/theme/calcChain relationship integrity와 stylesheet structural validation
  - 범위: `xl/_rels/workbook.xml.rels`에서 explicit styles/theme/calcChain relationship id, type, target drift를 save 전에 검증하고, `styles.xml` root/count structural drift를 typed validation으로 고정
  - `Step 6.5b2a DONE` theme semantics와 stylesheet style-graph typed validation
  - 범위: `themeElements` 아래 `clrScheme`/`fontScheme`/`fmtScheme` semantic child를 typed summary로 추적하고, `styles.xml`의 `cellStyles`/`tableStyles` graph를 typed validation과 회귀 테스트로 고정
  - `Step 6.5b2b1 DONE` stylesheet container multiplicity와 theme duplicate semantic-child regressions
  - 범위: duplicate `cellStyles`/`tableStyles` container를 structural validation으로 거부하고, duplicate `themeElements`/`fontScheme` 회귀를 테스트로 고정
  - `Step 6.5b2b2a DONE` theme root-level child set/order typed preservation
  - 범위: `theme1.xml`의 direct child set과 order를 typed summary로 추적하고, root-level child set/order drift를 dirty save 회귀로 고정
  - `Step 6.5b2b2b DONE` optional theme root semantic-child multiplicity validation
  - 범위: `objectDefaults`/`extraClrSchemeLst`/`custClrLst`/`extLst` 같은 optional root semantic child를 typed field로 보존하고 duplicate child를 structural validation으로 거부
  - `Step 6.5b2b2c1 DONE` cellStyleXfs typed style-graph validation
  - 범위: `cellStyleXfs`를 count-only에서 typed `xf` summary로 승격하고, base style graph의 custom `numFmtId`/font/fill/border reference를 save 전에 검증
  - `Step 6.5b2b2c2a DONE` tableStyles entry-name typed preservation
  - 범위: `tableStyles`의 local `tableStyle` entry name을 typed summary로 보존하고, missing/duplicate entry name을 structural validation으로 거부
  - `Step 6.5b2b2c2b1 DONE` cellStyles identity typed preservation과 uniqueness validation
  - 범위: `cellStyle`의 `name`/`xfId` required attr와 `builtinId`/`customBuiltin`/`hidden` attr를 typed summary로 보존하고, duplicate style name과 duplicate `builtinId`를 structural validation으로 거부
  - `Step 6.5b2b2c2b2a DONE` cellStyles required-name validation
  - 범위: `cellStyle`의 `name` attr를 required semantic field로 승격하고, 이름 없는 `cellStyle` entry를 structural validation으로 거부
  - `Step 6.5b2b2c2b2b1 DONE` cellStyles customBuiltin/builtinId cross-validation
  - 범위: `cellStyle`가 `customBuiltin="1"`을 가지면 `builtinId`도 함께 가져야 한다는 semantic constraint를 typed validation으로 고정
  - `Step 6.5b2b2c2b2b2a DONE` optional stylesheet root semantic-child multiplicity validation
  - 범위: `styles.xml` root의 optional `colors`/`dxfs`/`extLst` child presence와 `dxfs` entry count를 typed summary로 보존하고, duplicate container 및 mismatched `dxfs` count를 structural validation으로 거부
  - `Step 6.5b2b2c2b2b2b1 DONE` non-empty style-name validation
  - 범위: `cellStyle`와 `tableStyle`의 `name` attr를 non-empty semantic field로 취급하고, 빈 문자열 name entry를 structural validation으로 거부
  - `Step 6.5b2b2c2b2b2b2a DONE` dxfs structural validation regressions
  - 범위: optional `dxfs` root child의 duplicate container와 declared `count` drift를 regression으로 고정하고 typed summary 검증 경로를 보강
  - `Step 6.5b2b2c2b2b2b2b1 DONE` tableStyles default-name non-empty validation
  - 범위: `defaultTableStyle`와 `defaultPivotStyle`를 non-empty semantic field로 취급하고, 빈 문자열 기본 스타일 이름을 structural validation으로 거부
  - `Step 6.5b2b2c2b2b2b2b2a DONE` colors child semantic multiplicity validation
  - 범위: optional `colors` root child 아래 `indexedColors`와 `mruColors` presence를 typed summary로 보존하고 duplicate child를 structural validation으로 거부
  - `Step 6.5b2b2c2b2b2b2b2b1 DONE` cellXfs apply-flag typed preservation
  - 범위: `cellXfs`의 `applyNumberFormat`/`applyFont`/`applyFill`/`applyBorder`/`applyAlignment`/`applyProtection` attr를 typed summary로 보존하고, dirty save에서 apply-flag drift를 structural regression으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2a DONE` clrScheme child set/order typed preservation
  - 범위: `theme1.xml`의 `<clrScheme>` direct child set과 order를 typed summary로 추적하고, color-scheme child set/order drift를 dirty save 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b1 DONE` custom numFmt formatCode typed preservation
  - 범위: `styles.xml`의 custom `numFmtId`를 존재 여부만이 아니라 `numFmtId -> formatCode` typed summary로 보존하고, custom format code drift를 dirty save 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2a DONE` cellStyleXfs apply-flag typed preservation
  - 범위: `cellStyleXfs`의 `applyNumberFormat`/`applyFill` 같은 style-base apply flag를 typed summary로 고정하고, base style apply-flag drift를 dirty save 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b1 DONE` fontScheme child set/order typed preservation
  - 범위: `theme1.xml`의 `<fontScheme>` direct child set과 order를 typed summary로 추적하고, font-scheme child set/order drift를 dirty save 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2a DONE` fmtScheme child set/order typed preservation
  - 범위: `theme1.xml`의 `<fmtScheme>` direct child set과 order를 typed summary로 추적하고, format-scheme child set/order drift를 dirty save 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b1 DONE` colors child set/order typed preservation
  - 범위: `styles.xml`의 `<colors>` direct child set과 order를 typed summary로 추적하고, colors child set/order drift를 dirty save 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2a DONE` tableStyles entry set/order typed preservation
  - 범위: `tableStyles`의 local `tableStyle` entry sequence를 typed summary로 보존하고, entry order/set drift를 dirty save 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1 DONE` custom numFmt entry order typed preservation
  - 범위: `styles.xml`의 custom `numFmt` entry를 id->code map뿐 아니라 실제 entry sequence로도 typed summary에 고정해서, custom format set은 같아도 entry order만 바뀌는 drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b2 DONE` xf nested alignment/protection typed preservation
  - 범위: `cellStyleXfs` / `cellXfs`의 `<alignment>` / `<protection>` child attr set/value를 typed summary에 고정해서, xf apply-flag만 같고 nested child semantics가 drift하는 케이스도 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b3 DONE` tableStyle attr-map typed preservation
  - 범위: `tableStyles`의 각 `tableStyle` entry에서 `name` 외의 local attr set/value도 typed summary로 고정해서, entry sequence는 같아도 `table` / `pivot` 같은 entry-local semantics가 drift하는 케이스를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b4 DONE` cellStyle attr-map typed preservation
  - 범위: `cellStyles`의 각 `cellStyle` entry에서 typed field 외의 local attr set/value도 summary에 고정해서, `name/xfId/builtinId/customBuiltin/hidden`이 같아도 `iLevel` 같은 entry-local semantics drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b5 DONE` fill child attr-map typed preservation
  - 범위: `styles.xml`의 각 `<fill>` entry에서 direct child sequence와 child attr-map을 typed summary로 고정해서, `fillId` range와 count는 같아도 `patternFill patternType` 같은 fill-local semantics drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b6 DONE` font child attr-map typed preservation
  - 범위: `styles.xml`의 각 `<font>` entry에서 direct child sequence와 child attr-map을 typed summary로 고정해서, `fontId` range와 count는 같아도 `name val` 같은 font-local semantics drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b7 DONE` border child attr-map typed preservation
  - 범위: `styles.xml`의 각 `<border>` entry에서 direct child sequence와 child attr-map을 typed summary로 고정해서, `borderId` range와 count는 같아도 border child order나 local attrs drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b8 DONE` dxf child attr-map typed preservation
  - 범위: `styles.xml`의 각 `<dxf>` entry에서 direct child sequence와 child attr-map을 typed summary로 고정해서, `dxfs` container/count는 같아도 `numFmt` 같은 dxf-local semantics drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b9 DONE` fill nested descendant typed preservation
  - 범위: `styles.xml`의 각 `<fill>` entry에서 `patternFill` 같은 direct child 아래 nested child sequence와 attr-map도 typed summary로 고정해서, `patternType`은 같아도 `fgColor`/`bgColor` 같은 nested fill semantics drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b10 DONE` border nested descendant typed preservation
  - 범위: `styles.xml`의 각 `<border>` entry에서 `left/right/top/bottom` 같은 direct child 아래 nested child sequence와 attr-map도 typed summary로 고정해서, border child attr은 같아도 nested `color` 같은 semantics drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b11 DONE` dxf nested descendant typed preservation
  - 범위: `styles.xml`의 각 `<dxf>` entry에서 direct child 아래 nested child sequence와 attr-map도 typed summary로 고정해서, direct dxf child는 같아도 nested `font/color` 같은 semantics drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b12 DONE` theme clrScheme nested descendant typed preservation
  - 범위: `theme1.xml`의 `<clrScheme>` direct child(`dk1/lt1/...`) 아래 nested child sequence와 attr-map도 typed summary로 고정해서, color-scheme child order는 같아도 nested `sysClr/srgbClr` semantics drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b13 DONE` theme fontScheme nested descendant typed preservation
  - 범위: `theme1.xml`의 `<fontScheme>` direct child(`majorFont/minorFont`) 아래 nested child sequence와 attr-map도 typed summary로 고정해서, font-scheme child order는 같아도 nested `latin/font` typeface/script semantics drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b14 DONE` theme fmtScheme nested descendant typed preservation
  - 범위: `theme1.xml`의 `<fmtScheme>` direct child(`fillStyleLst/lnStyleLst/effectStyleLst/bgFillStyleLst`) 아래 nested child sequence와 attr-map도 typed summary로 고정해서, format-scheme child order는 같아도 nested `solidFill/ln/effectStyle` semantics drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b15 DONE` theme fmtScheme fill grandchild typed preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr .../></solidFill></fillStyleLst>` 경로를 한 단계 더 깊은 typed summary로 고정해서, nested `solidFill`은 같아도 grandchild `schemeClr` semantics drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b16 DONE` theme fmtScheme effect great-grandchild typed preservation
  - 범위: `theme1.xml`의 `<fmtScheme><effectStyleLst><effectStyle><effectLst><outerShdw .../></effectLst></effectStyle></effectStyleLst>` 경로를 한 단계 더 깊은 typed summary로 고정해서, grandchild `effectLst`는 같아도 great-grandchild `outerShdw` semantics drift를 dirty save 회귀로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b17 DONE` theme fmtScheme bgFill great-grandchild typed preservation
  - 범위: `theme1.xml`의 `<fmtScheme><bgFillStyleLst><gradFill><gsLst><gs pos=\"...\"/></gsLst></gradFill></bgFillStyleLst>` 경로를 typed summary와 dirty save 회귀로 고정해서, grandchild `gsLst`는 같아도 great-grandchild `gs@pos` semantics drift를 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b18 DONE` theme fmtScheme effect color great-great-grandchild typed preservation
  - 범위: `theme1.xml`의 `<fmtScheme><effectStyleLst><effectStyle><effectLst><outerShdw ...><schemeClr .../></outerShdw></effectLst></effectStyle></effectStyleLst>` 경로를 한 단계 더 깊은 typed summary와 dirty save 회귀로 고정해서, great-grandchild `outerShdw`는 같아도 great-great-grandchild `schemeClr` semantics drift를 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b19 DONE` theme fmtScheme bgFill color great-great-grandchild typed preservation
  - 범위: `theme1.xml`의 `<fmtScheme><bgFillStyleLst><gradFill><gsLst><gs ...><schemeClr .../></gs></gsLst></gradFill></bgFillStyleLst>` 경로를 한 단계 더 깊은 typed summary와 dirty save 회귀로 고정해서, great-grandchild `gs`는 같아도 great-great-grandchild `schemeClr` semantics drift를 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b20 DONE` theme fmtScheme fill color great-grandchild typed preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../></schemeClr></solidFill></fillStyleLst>` 경로를 existing great-grandchild typed summary와 dirty save 회귀로 고정해서, grandchild `schemeClr`는 같아도 great-grandchild `tint` semantics drift를 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b21 DONE` theme fmtScheme fill color transform sequence typed preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../></schemeClr></solidFill></fillStyleLst>` 경로에서 great-grandchild transform child sequence와 attr-map을 typed summary와 dirty save 회귀로 고정해서, 동일한 transform set이라도 `tint/satMod` order drift를 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b22 DONE` theme fmtScheme fill color transform set preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../></schemeClr></solidFill></fillStyleLst>` 경로에서 great-grandchild transform child set도 dirty save 회귀로 고정해서, 동일한 prefix가 남아도 sibling `satMod` 삭제 같은 set drift를 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b23 DONE` theme fmtScheme fill color second-transform attr preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../></schemeClr></solidFill></fillStyleLst>` 경로에서 second transform `satMod@val`도 dirty save 회귀로 고정해서, sequence/set은 같아도 trailing transform attr drift를 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b24 DONE` theme fmtScheme fill color second-transform name preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../></schemeClr></solidFill></fillStyleLst>` 경로에서 trailing transform tag name도 dirty save 회귀로 고정해서, attr/value가 같아도 `satMod`를 다른 transform tag로 바꾸는 type drift를 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b25 DONE` theme fmtScheme fill color first-transform name preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../></schemeClr></solidFill></fillStyleLst>` 경로에서 leading transform tag name도 dirty save 회귀로 고정해서, trailing transform이 그대로여도 `tint`를 다른 transform tag로 바꾸는 type drift를 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b26 DONE` theme fmtScheme fill color first-transform set preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../></schemeClr></solidFill></fillStyleLst>` 경로에서 leading transform child set도 dirty save 회귀로 고정해서, trailing transform이 남아 있어도 `tint` 삭제 같은 set drift를 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b27 DONE` theme fmtScheme fill color first-transform attr-with-siblings preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../></schemeClr></solidFill></fillStyleLst>` 경로에서 sibling이 함께 있는 상태의 leading transform `tint@val`도 dirty save 회귀로 고정해서, 단일-child case와 별개로 leading transform attr drift를 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b28 DONE` theme fmtScheme fill color extra-transform preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../></schemeClr></solidFill></fillStyleLst>` 경로에서 extra sibling transform 추가도 dirty save 회귀로 고정해서, 기존 sequence/set 뒤에 `shade` 같은 transform이 더 붙는 addition drift를 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b29 DONE` theme fmtScheme fill color duplicate-transform preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../></schemeClr></solidFill></fillStyleLst>` 경로에서 existing transform tag의 duplicate sibling 추가도 dirty save 회귀로 고정해서, 단순한 새로운 tag 추가뿐 아니라 duplicate `satMod` addition drift도 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b30 DONE` theme fmtScheme fill color duplicate-transform load coverage
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../><satMod .../></schemeClr></solidFill></fillStyleLst>` fixture를 load assertion으로 고정해서, parser가 duplicate `satMod` sibling도 collapse 없이 순서와 attr-map 그대로 수집하는지 검증
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b31 DONE` theme fmtScheme fill color extra-transform load coverage
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../><shade .../></schemeClr></solidFill></fillStyleLst>` fixture를 load assertion으로 고정해서, parser가 extra sibling transform도 순서와 attr-map 그대로 수집하는지 검증
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b32 DONE` theme fmtScheme fill color front-inserted transform load coverage
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><shade .../><tint .../><satMod .../></schemeClr></solidFill></fillStyleLst>` fixture를 load assertion으로 고정해서, parser가 prepended transform sibling도 순서와 attr-map 그대로 수집하는지 검증
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b33 DONE` theme fmtScheme fill color extra-transform attr preservation
  - 범위: 기존 3-transform fixture `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../><shade .../></schemeClr></solidFill></fillStyleLst>`를 load한 뒤 trailing extra transform `shade@val`만 drift시켜도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, extra transform addition뿐 아니라 그 attr drift도 typed summary mismatch로 검출되게 함
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b34 DONE` theme fmtScheme fill color middle-inserted transform load coverage
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><shade .../><satMod .../></schemeClr></solidFill></fillStyleLst>` fixture를 load assertion으로 고정해서, parser가 가운데에 끼어든 extra sibling transform도 순서와 attr-map 그대로 수집하는지 검증
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b35 DONE` theme fmtScheme fill color middle-transform attr preservation
  - 범위: middle-inserted 3-transform fixture `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><shade .../><satMod .../></schemeClr></solidFill></fillStyleLst>`를 load한 뒤 가운데 `shade@val`만 drift시켜도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, extra transform attr drift 검출이 trailing 위치에만 한정되지 않게 함
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b36 DONE` theme fmtScheme fill color middle-transform name preservation
  - 범위: 같은 middle-inserted 3-transform fixture에서 가운데 `<shade .../>` tag 자체를 `<lumMod .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, middle-position extra transform 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b37 DONE` theme fmtScheme fill color middle-transform set preservation
  - 범위: 같은 middle-inserted 3-transform fixture에서 가운데 `<shade .../>` sibling을 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, middle-position extra transform 검출이 attr/name drift뿐 아니라 transform set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b38 DONE` theme fmtScheme fill color front-transform attr preservation
  - 범위: front-inserted 3-transform fixture `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><shade .../><tint .../><satMod .../></schemeClr></solidFill></fillStyleLst>`를 load한 뒤 맨 앞 `shade@val`만 drift시켜도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, prepended extra transform 검출도 load-only가 아니라 save-side attr drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b39 DONE` theme fmtScheme fill color front-transform name preservation
  - 범위: 같은 front-inserted 3-transform fixture에서 맨 앞 `<shade .../>` tag 자체를 `<lumMod .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, prepended extra transform 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b40 DONE` theme fmtScheme fill color front-transform set preservation
  - 범위: 같은 front-inserted 3-transform fixture에서 맨 앞 `<shade .../>` sibling을 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, prepended extra transform 검출이 attr/name drift뿐 아니라 transform set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b41 DONE` theme fmtScheme fill color extra-transform name preservation
  - 범위: trailing extra-transform fixture `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../><shade .../></schemeClr></solidFill></fillStyleLst>`를 load한 뒤 마지막 `<shade .../>` tag 자체를 `<lumMod .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, trailing extra transform 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b42 DONE` theme fmtScheme fill color extra-transform set preservation
  - 범위: 같은 trailing extra-transform fixture에서 마지막 `<shade .../>` sibling을 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, trailing extra transform 검출이 attr/name drift뿐 아니라 transform set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b43 DONE` theme fmtScheme fill color duplicate-transform attr preservation
  - 범위: duplicate-transform fixture `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../><satMod .../></schemeClr></solidFill></fillStyleLst>`를 load한 뒤 trailing duplicate `satMod@val`만 drift시켜도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, duplicate sibling 검출이 load coverage에만 머물지 않고 attr drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b44 DONE` theme fmtScheme fill color duplicate-transform name preservation
  - 범위: 같은 duplicate-transform fixture에서 trailing duplicate `<satMod .../>` tag 자체를 `<lumMod .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, duplicate sibling 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b45 DONE` theme fmtScheme fill color duplicate-transform set preservation
  - 범위: 같은 duplicate-transform fixture에서 trailing duplicate `<satMod .../>` sibling을 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, duplicate sibling 검출이 attr/name drift뿐 아니라 transform set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b46 DONE` theme fmtScheme effect color great-great-grandchild name preservation
  - 범위: `<fmtScheme><effectStyleLst><effectStyle><effectLst><outerShdw ...><schemeClr .../></outerShdw></effectLst></effectStyle></effectStyleLst>` fixture를 load한 뒤 great-great-grandchild `<schemeClr .../>` tag 자체를 `<srgbClr .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, effect color descendant 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b47 DONE` theme fmtScheme effect color great-great-grandchild set preservation
  - 범위: 같은 effect color fixture에서 great-great-grandchild `<schemeClr .../>` child를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, effect color descendant 검출이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b48 DONE` theme fmtScheme bgFill color great-great-grandchild name preservation
  - 범위: `<fmtScheme><bgFillStyleLst><gradFill><gsLst><gs ...><schemeClr .../></gs></gsLst></gradFill></bgFillStyleLst>` fixture를 load한 뒤 great-great-grandchild `<schemeClr .../>` tag 자체를 `<srgbClr .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, bgFill color descendant 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b49 DONE` theme fmtScheme bgFill color great-great-grandchild set preservation
  - 범위: 같은 bgFill color fixture에서 great-great-grandchild `<schemeClr .../>` child를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, bgFill color descendant 검출이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b50 DONE` theme fmtScheme effect great-grandchild name preservation
  - 범위: `<fmtScheme><effectStyleLst><effectStyle><effectLst><outerShdw .../></effectLst></effectStyle></effectStyleLst>` fixture를 load한 뒤 great-grandchild `<outerShdw .../>` tag 자체를 `<innerShdw .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, effect descendant 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b51 DONE` theme fmtScheme effect great-grandchild set preservation
  - 범위: 같은 effect fixture에서 great-grandchild `<outerShdw .../>` child를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, effect descendant 검출이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b52 DONE` theme fmtScheme bgFill great-grandchild name preservation
  - 범위: `<fmtScheme><bgFillStyleLst><gradFill><gsLst><gs .../></gsLst></gradFill></bgFillStyleLst>` fixture를 load한 뒤 great-grandchild `<gs .../>` tag 자체를 `<tileRect .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, bgFill descendant 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b53 DONE` theme fmtScheme bgFill great-grandchild set preservation
  - 범위: 같은 bgFill fixture에서 great-grandchild `<gs .../>` child를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, bgFill descendant 검출이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b54 DONE` fill nested descendant name preservation
  - 범위: `styles.xml`의 `<fill><patternFill ...><fgColor .../><bgColor .../></patternFill></fill>` fixture를 load한 뒤 nested child `<fgColor .../>` tag 자체를 `<color .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fill nested descendant 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b55 DONE` fill nested descendant set preservation
  - 범위: 같은 fill fixture에서 nested child `<bgColor .../>`를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fill nested descendant 검출이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b56 DONE` border nested descendant name preservation
  - 범위: `styles.xml`의 `<border><left ...><color .../></left>...</border>` fixture를 load한 뒤 nested child `<color .../>` tag 자체를 `<fgColor .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, border nested descendant 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b57 DONE` border nested descendant set preservation
  - 범위: 같은 border fixture에서 nested child `<color .../>`를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, border nested descendant 검출이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b58 DONE` dxf nested descendant name preservation
  - 범위: `styles.xml`의 `<dxf><font><color .../></font></dxf>` fixture를 load한 뒤 nested child `<color .../>` tag 자체를 `<schemeClr .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, dxf nested descendant 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b59 DONE` dxf nested descendant set preservation
  - 범위: 같은 dxf fixture에서 nested child `<color .../>`를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, dxf nested descendant 검출이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b60 DONE` fill nested descendant order preservation
  - 범위: 같은 fill fixture에서 nested child `<fgColor .../><bgColor .../>` 순서를 뒤집어도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fill nested descendant 검출이 attr/name/set drift뿐 아니라 sibling order drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b61 DONE` font child order preservation
  - 범위: `styles.xml`의 `<font><sz .../><name .../></font>` fixture를 load한 뒤 child 순서를 뒤집어도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, font child 검출이 attr drift뿐 아니라 sibling order drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b62 DONE` font child name preservation
  - 범위: 같은 font fixture에서 child `<name .../>` tag 자체를 `<family .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, font child 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b63 DONE` font child set preservation
  - 범위: 같은 font fixture에서 child `<name .../>`를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, font child 검출이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b64 DONE` fill child name preservation
  - 범위: `styles.xml`의 `<fill><patternFill .../></fill>` fixture를 load한 뒤 child `<patternFill .../>` tag 자체를 `<solidFill .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fill child 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b65 DONE` fill child set preservation
  - 범위: 같은 fill fixture에서 child `<patternFill .../>`를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fill child 검출이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b66 DONE` border child attr preservation
  - 범위: `styles.xml`의 `<border><left style="thin"/>...</border>` fixture를 load한 뒤 direct child attr `style="thin"`을 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, border child 검출이 order drift뿐 아니라 attr drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b67 DONE` border child name preservation
  - 범위: 같은 border fixture에서 child `<right/>` tag 자체를 `<diagonal/>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, border child 검출이 order drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b68 DONE` border child set preservation
  - 범위: 같은 border fixture에서 child `<right/>`를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, border child 검출이 order/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b69 DONE` dxf child name preservation
  - 범위: `styles.xml`의 `<dxf><numFmt .../></dxf>` fixture를 load한 뒤 child `<numFmt .../>` tag 자체를 `<font .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, dxf child 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b70 DONE` dxf child set preservation
  - 범위: 같은 dxf fixture에서 child `<numFmt .../>`를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, dxf child 검출이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b71 DONE` theme clrScheme nested child name preservation
  - 범위: `theme1.xml`의 `<clrScheme><dk1><sysClr .../></dk1><lt1><srgbClr .../></lt1></clrScheme>` fixture를 load한 뒤 nested child `<sysClr .../>` tag 자체를 `<srgbClr .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, clrScheme nested descendant 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b72 DONE` theme clrScheme nested child set preservation
  - 범위: 같은 clrScheme fixture에서 nested child `<sysClr .../>`를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, clrScheme nested descendant 검출이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b73 DONE` theme fontScheme nested child order preservation
  - 범위: `theme1.xml`의 `<fontScheme><majorFont><latin .../><font .../></majorFont>...</fontScheme>` fixture를 load한 뒤 nested child 순서를 뒤집어도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fontScheme nested descendant 검출이 attr drift뿐 아니라 sibling order drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b74 DONE` theme fontScheme nested child name preservation
  - 범위: 같은 fontScheme fixture에서 nested child `<font .../>` tag 자체를 `<ea .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fontScheme nested descendant 검출이 attr/order drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b75 DONE` theme fontScheme nested child set preservation
  - 범위: 같은 fontScheme fixture에서 nested child `<font .../>`를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fontScheme nested descendant 검출이 attr/order/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b76 DONE` theme fmtScheme nested child name preservation
  - 범위: `theme1.xml`의 `<fmtScheme><effectStyleLst><effectStyle/></effectStyleLst>...</fmtScheme>` fixture를 load한 뒤 nested child `<effectStyle/>` tag 자체를 `<effectLst/>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fmtScheme nested descendant 검출이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b77 DONE` theme fmtScheme nested child set preservation
  - 범위: 같은 fmtScheme fixture에서 nested child `<effectStyle/>`를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fmtScheme nested descendant 검출이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b78 DONE` cellXf protection attr preservation
  - 범위: `styles.xml`의 `cellXfs` fixture에서 `<protection locked="0"/>` attr를 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellXf typed preservation이 alignment attr뿐 아니라 protection attr drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b79 DONE` cellXf applyAlignment flag preservation
  - 범위: 같은 `cellXfs` fixture에서 `applyAlignment="1"` flag를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellXf typed preservation이 nested alignment/protection body뿐 아니라 apply flag drift도 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b80 DONE` cellXf applyProtection flag preservation
  - 범위: 같은 `cellXfs` fixture에서 `applyProtection="1"` flag를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellXf typed preservation이 protection body와 apply flag의 조합 drift도 막도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b81 DONE` cellStyleXf alignment attr preservation
  - 범위: `styles.xml`의 `cellStyleXfs` fixture에서 `<alignment horizontal="center" wrapText="1"/>` attr를 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellStyleXf typed preservation이 protection attr뿐 아니라 alignment attr drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b82 DONE` cellStyleXf applyAlignment flag preservation
  - 범위: 같은 `cellStyleXfs` fixture에서 `applyAlignment="1"` flag를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellStyleXf typed preservation이 nested alignment body뿐 아니라 apply flag drift도 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b83 DONE` cellStyleXf applyProtection flag preservation
  - 범위: 같은 `cellStyleXfs` fixture에서 `applyProtection="1"` flag를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellStyleXf typed preservation이 protection body와 apply flag의 조합 drift도 막도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b84 DONE` theme fmtScheme fill grandchild name preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr .../></solidFill></fillStyleLst>` fixture를 load한 뒤 grandchild `<schemeClr .../>` tag 자체를 `<srgbClr .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fill grandchild typed preservation이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b85 DONE` theme fmtScheme fill grandchild set preservation
  - 범위: 같은 fill grandchild fixture에서 `<schemeClr .../>` child를 통째로 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fill grandchild typed preservation이 attr/name drift뿐 아니라 child set drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b86 DONE` theme fmtScheme fill color great-grandchild name preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../></schemeClr></solidFill></fillStyleLst>` fixture를 load한 뒤 great-grandchild `<tint .../>` tag 자체를 `<shade .../>`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fill color great-grandchild typed preservation이 attr drift뿐 아니라 tag/name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b87 DONE` theme clrScheme name preservation
  - 범위: `theme1.xml`의 `<clrScheme name="Office">...</clrScheme>` fixture를 load한 뒤 container `name` attr를 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, theme color scheme typed preservation이 child sequence뿐 아니라 scheme name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b88 DONE` theme fontScheme name preservation
  - 범위: `theme1.xml`의 `<fontScheme name="Office">...</fontScheme>` fixture를 load한 뒤 container `name` attr를 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, theme font scheme typed preservation이 child sequence뿐 아니라 scheme name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b89 DONE` theme fmtScheme name preservation
  - 범위: `theme1.xml`의 `<fmtScheme name="Office">...</fmtScheme>` fixture를 load한 뒤 container `name` attr를 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, theme format scheme typed preservation이 child sequence뿐 아니라 scheme name drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b90 DONE` cellStyleXf protection attr preservation
  - 범위: `styles.xml`의 `cellStyleXfs` fixture에서 `<protection locked="0" hidden="1"/>` attr를 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellStyleXf typed preservation이 alignment attr과 apply flag뿐 아니라 protection attr drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b91 DONE` theme fmtScheme fill color extra-transform order preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod .../><shade .../></schemeClr></solidFill></fillStyleLst>` fixture를 load한 뒤 trailing extra transform sibling order를 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, extra-transform typed preservation이 attr/name/set뿐 아니라 sibling order drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b92 DONE` theme fmtScheme fill color middle-transform order preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><shade .../><satMod .../></schemeClr></solidFill></fillStyleLst>` fixture를 load한 뒤 middle inserted transform sibling order를 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, middle-transform typed preservation이 attr/name/set뿐 아니라 sibling order drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b93 DONE` theme fmtScheme fill color front-transform order preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><shade .../><tint .../><satMod .../></schemeClr></solidFill></fillStyleLst>` fixture를 load한 뒤 front inserted transform sibling order를 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, front-transform typed preservation이 attr/name/set뿐 아니라 sibling order drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b94 DONE` theme fmtScheme fill color duplicate-transform order preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../><satMod val="120000"/><satMod val="90000"/></schemeClr></solidFill></fillStyleLst>` fixture를 load한 뒤 duplicate transform sibling order를 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, duplicate-transform typed preservation이 attr/name/set뿐 아니라 sibling order drift까지 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b95 DONE` cellStyle name preservation
  - 범위: `styles.xml`의 `<cellStyle name="Normal" .../>` fixture를 load한 뒤 `name` 값을 다른 non-empty 값으로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `CellStyleSummary` typed preservation이 `xfId/builtinId/hidden/attr_map`뿐 아니라 `name` drift도 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b96 DONE` cellStyle customBuiltin flag preservation
  - 범위: 같은 `cellStyle` fixture에서 valid `builtinId`를 유지한 채 `customBuiltin="1"` flag만 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `CellStyleSummary.custom_builtin` drift도 typed styles summary로 막도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b97 DONE` tableStyles defaultPivotStyle preservation
  - 범위: `styles.xml`의 `<tableStyles ... defaultPivotStyle="PivotStyleMedium9"/>` fixture를 load한 뒤 `defaultPivotStyle`을 다른 non-empty 값으로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `TableStylesSummary.default_pivot_style` drift를 empty-validation과 별개로 typed summary에서 검출하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b98 DONE` theme fmtScheme fill color only-transform addition preservation
  - 범위: `theme1.xml`의 `<fmtScheme><fillStyleLst><solidFill><schemeClr ...><tint .../></schemeClr></solidFill></fillStyleLst>` fixture를 load한 뒤 only-transform branch에 extra sibling transform을 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, single-transform color descendant 검출이 sibling addition drift도 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b99 DONE` cellStyles count preservation
  - 범위: `styles.xml`의 `<cellStyles count="1">...</cellStyles>` fixture를 load한 뒤 declared `count`를 실제 entry 수와 다르게 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `cellStyles` container count mismatch가 parser-level validation으로 유지되도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b100 DONE` cellStyleXfs count preservation
  - 범위: `styles.xml`의 `<cellStyleXfs count="1">...</cellStyleXfs>` fixture를 load한 뒤 declared `count`를 실제 entry 수와 다르게 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `cellStyleXfs` container count mismatch가 parser-level validation으로 유지되도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b101 DONE` theme optional root child name preservation
  - 범위: `theme1.xml`의 single `<a:objectDefaults/>` fixture를 load한 뒤 같은 root-level slot의 child name을 다른 optional child 이름으로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.root_child_names` drift를 pure deletion/addition과 별개로 typed summary에서 검출하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b102 DONE` theme extLst presence preservation
  - 범위: base `theme1.xml` fixture를 load한 뒤 absent `<a:extLst/>` optional child를 하나 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.has_extension_list` boolean drift를 duplicate validation과 별개로 typed summary에서 검출하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b103 DONE` theme extraClrSchemeLst presence preservation
  - 범위: base `theme1.xml` fixture를 load한 뒤 absent `<a:extraClrSchemeLst/>` optional child를 하나 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.has_extra_color_scheme_list` boolean drift를 duplicate validation과 별개로 typed summary에서 검출하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b104 DONE` theme custClrLst presence preservation
  - 범위: base `theme1.xml` fixture를 load한 뒤 absent `<a:custClrLst/>` optional child를 하나 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.has_custom_color_list` boolean drift를 duplicate validation과 별개로 typed summary에서 검출하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b105 DONE` theme clrScheme child name preservation
  - 범위: `theme1.xml`의 `<clrScheme>` child-name fixture를 load한 뒤 immediate child tag 하나를 다른 local name으로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.color_scheme_child_names` typed preservation이 order/set뿐 아니라 name drift도 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b106 DONE` theme fontScheme child name preservation
  - 범위: `theme1.xml`의 `<fontScheme>` child-name fixture를 load한 뒤 immediate child tag 하나를 다른 local name으로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.font_scheme_child_names` typed preservation이 order/set뿐 아니라 name drift도 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b107 DONE` theme fmtScheme child name preservation
  - 범위: `theme1.xml`의 `<fmtScheme>` child-name fixture를 load한 뒤 immediate child tag 하나를 다른 local name으로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.format_scheme_child_names` typed preservation이 order/set뿐 아니라 name drift도 포함하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b108 DONE` themeElements clrScheme required-child symmetry
  - 범위: base `theme1.xml` fixture를 load한 뒤 `<a:themeElements>` 안의 required `<a:clrScheme .../>` child를 삭제하거나 duplicate로 늘려도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `clrScheme` count invariant가 parser-level validation으로 대칭 보존되도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b109 DONE` themeElements fontScheme missing-child preservation
  - 범위: base `theme1.xml` fixture를 load한 뒤 `<a:themeElements>` 안의 required `<a:fontScheme .../>` child를 삭제해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, 기존 duplicate-side coverage와 짝을 이루는 missing-child symmetry를 parser-level validation으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b110 DONE` themeElements fmtScheme duplicate-child preservation
  - 범위: base `theme1.xml` fixture를 load한 뒤 `<a:themeElements>` 안의 required `<a:fmtScheme .../>` child를 duplicate로 늘려도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, 기존 missing-side coverage와 짝을 이루는 duplicate-child symmetry를 parser-level validation으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b111 DONE` themeElements required-child count symmetry batch
  - 범위: `themeElements`의 required child count validation을 `clrScheme/fontScheme/fmtScheme` 전부에 대해 missing/duplicate 대칭으로 채워서, theme immediate-child count mismatch coverage를 완성
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b112 DONE` styles optional root child name preservation
  - 범위: base `styles.xml` fixture를 load한 뒤 `<tableStyles .../>` root child를 다른 optional root child 이름으로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `StylesheetSummary.root_child_names` drift를 pure insertion/deletion과 별개로 typed summary에서 검출하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b113 DONE` styles extLst presence preservation
  - 범위: base `styles.xml` fixture를 load한 뒤 absent `<extLst/>` root container를 하나 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `StylesheetSummary.has_extension_list` boolean drift를 duplicate validation과 별개로 typed summary에서 검출하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b114 DONE` styles dxfs presence preservation
  - 범위: base `styles.xml` fixture를 load한 뒤 absent `<dxfs count="0"/>` root container를 하나 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `StylesheetSummary.has_dxfs` 및 `dxf_entries_count` drift를 duplicate/count validation과 별개로 typed summary에서 검출하도록 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b115 DONE` styles numFmts container count symmetry
  - 범위: custom `numFmts` fixture를 load한 뒤 `<numFmts>` declared `count`를 실제 entry 수와 다르게 바꾸거나 container를 duplicate해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `numFmts` direct-container count/container invariant를 parser-level validation으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b116 DONE` styles fonts container count symmetry
  - 범위: base `styles.xml` fixture를 load한 뒤 `<fonts>` declared `count`를 실제 entry 수와 다르게 바꾸거나 container를 duplicate해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `fonts` direct-container count/container invariant를 parser-level validation으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b117 DONE` styles fills container count symmetry
  - 범위: base `styles.xml` fixture를 load한 뒤 `<fills>` declared `count`를 실제 entry 수와 다르게 바꾸거나 container를 duplicate해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `fills` direct-container count/container invariant를 parser-level validation으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b118 DONE` styles borders container count symmetry
  - 범위: base `styles.xml` fixture를 load한 뒤 `<borders>` declared `count`를 실제 entry 수와 다르게 바꾸거나 container를 duplicate해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `borders` direct-container count/container invariant를 parser-level validation으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b119 DONE` styles cellStyleXfs duplicate-container preservation
  - 범위: base `styles.xml` fixture를 load한 뒤 `<cellStyleXfs>` container를 duplicate해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, 기존 count-drift coverage와 별개로 container duplication invariant를 parser-level validation으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b120 DONE` styles cellXfs duplicate-container preservation
  - 범위: base `styles.xml` fixture를 load한 뒤 `<cellXfs>` container를 duplicate해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, 기존 count-drift coverage와 별개로 container duplication invariant를 parser-level validation으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b121 DONE` styles custom numFmt duplicate-id preservation
  - 범위: multiple custom `numFmt` fixture를 load한 뒤 second `numFmtId`를 first와 같게 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, duplicate custom `numFmtId` validation을 parser-level 회귀로 보강
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b122 DONE` styles cellXf duplicate alignment-child preservation
  - 범위: `xf` alignment fixture를 load한 뒤 worksheet-level `cellXf` 안에 `<alignment .../>` child를 하나 더 붙여도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, duplicate `<alignment>` child validation을 parser-level 회귀로 보강
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b123 DONE` styles cellStyleXf duplicate alignment-child preservation
  - 범위: 같은 `xf` alignment fixture를 load한 뒤 `cellStyleXf` 안에 `<alignment .../>` child를 하나 더 붙여도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, duplicate `<alignment>` child validation의 style-xf surface를 보강
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b124 DONE` styles cellXf duplicate protection-child preservation
  - 범위: `xf` protection fixture를 load한 뒤 worksheet-level `cellXf` 안에 `<protection .../>` child를 하나 더 붙여도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, duplicate `<protection>` child validation을 parser-level 회귀로 보강
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b125 DONE` styles cellStyleXf duplicate protection-child preservation
  - 범위: 같은 `xf` protection fixture를 load한 뒤 `cellStyleXf` 안에 `<protection .../>` child를 하나 더 붙여도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, duplicate `<protection>` child validation의 style-xf surface를 보강
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b126 DONE` styles custom numFmt missing-id validation
  - 범위: custom `numFmt` fixture를 load한 뒤 `<numFmt>`의 required `numFmtId` attr를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `parse_num_fmt`의 missing-id validation branch를 parser-level regression으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b127 DONE` styles custom numFmt missing-formatCode validation
  - 범위: custom `numFmt` fixture를 load한 뒤 `<numFmt>`의 required `formatCode` attr를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `parse_num_fmt`의 missing-formatCode validation branch를 parser-level regression으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b128 DONE` styles custom numFmt empty-formatCode validation
  - 범위: custom `numFmt` fixture를 load한 뒤 `<numFmt formatCode="..."/>` 값을 empty string으로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `parse_num_fmt`의 empty-formatCode validation branch를 parser-level regression으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b129 DONE` theme clrScheme child addition preservation
  - 범위: `clrScheme` child fixture를 load한 뒤 immediate child를 duplicate로 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.color_scheme_child_names`의 addition-side set drift를 보강
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b130 DONE` theme clrScheme nested child addition preservation
  - 범위: `clrScheme` nested child fixture를 load한 뒤 nested color child를 duplicate로 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.color_scheme_child_nested_names`의 addition-side set drift를 보강
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b131 DONE` theme fontScheme nested child addition preservation
  - 범위: `fontScheme` nested child fixture를 load한 뒤 nested font child를 duplicate로 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.font_scheme_child_nested_names`의 addition-side set drift를 보강
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b132 DONE` theme fontScheme child addition preservation
  - 범위: `fontScheme` child fixture를 load한 뒤 immediate child를 duplicate로 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.font_scheme_child_names`의 addition-side set drift를 보강
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b133 DONE` theme fmtScheme child addition preservation
  - 범위: `fmtScheme` child fixture를 load한 뒤 immediate child를 duplicate로 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.format_scheme_child_names`의 addition-side set drift를 보강
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b134 DONE` theme fmtScheme nested child addition preservation
  - 범위: `fmtScheme` nested child fixture를 load한 뒤 nested child를 duplicate로 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `ThemePartSummary.format_scheme_child_nested_names`의 addition-side set drift를 보강
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b135 DONE` theme fmtScheme fill grandchild addition preservation
  - 범위: `fillStyleLst` fixture를 load한 뒤 grandchild fill sibling을 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, removal-only였던 `format_scheme_grandchild_names` set drift를 addition-side 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b136 DONE` theme fmtScheme effect great-grandchild addition preservation
  - 범위: `effectStyleLst` fixture를 load한 뒤 great-grandchild effect sibling을 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, removal-only였던 `format_scheme_great_grandchild_names` effect branch set drift를 addition-side 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b137 DONE` theme fmtScheme bgFill great-grandchild addition preservation
  - 범위: `bgFillStyleLst` fixture를 load한 뒤 great-grandchild bgFill sibling을 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, removal-only였던 `format_scheme_great_grandchild_names` bgFill branch set drift를 addition-side 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b138 DONE` theme fmtScheme effect color great-great-grandchild addition preservation
  - 범위: `outerShdw` color fixture를 load한 뒤 great-great-grandchild color sibling을 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, removal-only였던 `format_scheme_great_great_grandchild_names` effect-color branch set drift를 addition-side 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b139 DONE` theme fmtScheme bgFill color great-great-grandchild addition preservation
  - 범위: `gs` color fixture를 load한 뒤 great-great-grandchild color sibling을 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, removal-only였던 `format_scheme_great_great_grandchild_names` bgFill-color branch set drift를 addition-side 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b140 DONE` theme fmtScheme fill color only-transform duplicate addition preservation
  - 범위: single-transform color fixture를 load한 뒤 only child `<a:tint .../>`를 same-name duplicate sibling으로 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, heterogeneous transform addition만 있던 single-transform branch를 duplicate addition symmetry까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b141 DONE` styles dxf numFmt missing-id validation
  - 범위: `dxf > numFmt` fixture를 load한 뒤 `<numFmt>`의 required `numFmtId` attr를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `parse_num_fmt`의 missing-id validation branch를 `dxfs` 경로 parser-level regression까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b142 DONE` styles dxf numFmt missing-formatCode validation
  - 범위: `dxf > numFmt` fixture를 load한 뒤 `<numFmt>`의 required `formatCode` attr를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `parse_num_fmt`의 missing-formatCode validation branch를 `dxfs` 경로 parser-level regression까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b143 DONE` styles dxf numFmt empty-formatCode validation
  - 범위: `dxf > numFmt` fixture를 load한 뒤 `<numFmt formatCode="..."/>` 값을 empty string으로 바꿔도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `parse_num_fmt`의 empty-formatCode validation branch를 `dxfs` 경로 parser-level regression까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b144 DONE` styles dxf child addition preservation
  - 범위: `dxf > numFmt` fixture를 load한 뒤 sibling direct child를 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, removal-only였던 `DxfSummary.child_names` direct-child set drift를 addition-side 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b145 DONE` styles dxf nested child addition preservation
  - 범위: `dxf > font > color` fixture를 load한 뒤 nested child를 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, removal-only였던 `DxfSummary.nested_child_names` nested-child set drift를 addition-side 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b146 DONE` styles dxf multiple-child load coverage
  - 범위: multi-child `dxf` synthetic workbook(`numFmt -> font/color`)을 load해서, `StylesheetSummary.dxfs[*].child_names`와 nested attr-map sequence가 direct-child order를 collapse하지 않고 그대로 수집되는지 load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b147 DONE` styles dxf multiple-nested-child load coverage
  - 범위: multi-nested-child `dxf > font` synthetic workbook(`color -> name`)을 load해서, `StylesheetSummary.dxfs[*].nested_child_names`와 nested attr-map sequence가 nested-child order를 collapse하지 않고 그대로 수집되는지 load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b148 DONE` styles dxf child order preservation
  - 범위: multi-child `dxf` fixture를 load한 뒤 direct child order를 `numFmt -> font`에서 `font -> numFmt`로 뒤집어도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `DxfSummary.child_names` sequence typed preservation을 multi-entry case까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b149 DONE` styles dxf nested child order preservation
  - 범위: multi-nested-child `dxf > font` fixture를 load한 뒤 nested child order를 `color -> name`에서 `name -> color`로 뒤집어도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `DxfSummary.nested_child_names` sequence typed preservation을 multi-entry case까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b150 DONE` styles custom numFmt non-numeric id validation
  - 범위: custom `numFmt` fixture를 load한 뒤 `<numFmt numFmtId="...">`를 non-numeric 값으로 바꿔도 save가 parse failure로 fail-fast 되는지 회귀로 고정해서, `parse_num_fmt`의 `u64` parse branch를 `numFmts` 경로 parser-level regression으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b151 DONE` styles dxf numFmt non-numeric id validation
  - 범위: `dxf > numFmt` fixture를 load한 뒤 `<numFmt numFmtId="...">`를 non-numeric 값으로 바꿔도 save가 parse failure로 fail-fast 되는지 회귀로 고정해서, 같은 `parse_num_fmt`의 `dxfs` 경로 `u64` parse branch를 parser-level regression으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b152 DONE` styles custom numFmt addition preservation
  - 범위: multi-entry custom `numFmt` fixture를 load한 뒤 새 `<numFmt>` sibling을 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, `custom_num_fmt_ids_in_order`/`custom_num_fmts` typed summary를 addition-side set drift까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b153 DONE` styles numFmts non-numeric count validation
  - 범위: custom `numFmt` container fixture를 load한 뒤 `<numFmts count="...">`를 non-numeric 값으로 바꿔도 save가 parse failure로 fail-fast 되는지 회귀로 고정해서, `parse_count_attr`의 `numFmts` 경로 parse branch를 parser-level regression으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b154 DONE` styles dxfs non-numeric count validation
  - 범위: `dxfs` fixture를 load한 뒤 `<dxfs count="...">`를 non-numeric 값으로 바꿔도 save가 parse failure로 fail-fast 되는지 회귀로 고정해서, `parse_count_attr`의 `dxfs` 경로 parse branch를 parser-level regression으로 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b155 DONE` theme fmtScheme fill grandchild attr-key deletion preservation
  - 범위: `fillStyleLst > solidFill > schemeClr` fixture를 load한 뒤 `schemeClr@val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, value drift만 있던 attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b156 DONE` theme fmtScheme effect great-grandchild attr-key deletion preservation
  - 범위: `effectStyleLst > effectStyle > effectLst > outerShdw` fixture를 load한 뒤 `outerShdw@blurRad` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, value drift만 있던 attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b157 DONE` theme fmtScheme effect color great-great-grandchild attr-key deletion preservation
  - 범위: `outerShdw > schemeClr` fixture를 load한 뒤 `schemeClr@val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, effect color attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b158 DONE` theme fmtScheme bgFill great-grandchild attr-key deletion preservation
  - 범위: `bgFillStyleLst > gradFill > gsLst > gs` fixture를 load한 뒤 `gs@pos` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, bgFill stop attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b159 DONE` theme fmtScheme bgFill color great-great-grandchild attr-key deletion preservation
  - 범위: `gs > schemeClr` fixture를 load한 뒤 `schemeClr@val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, bgFill color attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b160 DONE` theme root name attr deletion preservation
  - 범위: theme root fixture를 load한 뒤 `<a:theme name="...">`의 `name` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, root-level name attr typed preservation을 value drift에서 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b161 DONE` theme clrScheme name attr deletion preservation
  - 범위: `clrScheme` fixture를 load한 뒤 `<a:clrScheme name="...">`의 `name` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, color-scheme name attr typed preservation을 value drift에서 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b162 DONE` theme fontScheme name attr deletion preservation
  - 범위: `fontScheme` fixture를 load한 뒤 `<a:fontScheme name="...">`의 `name` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, font-scheme name attr typed preservation을 value drift에서 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b163 DONE` theme fmtScheme name attr deletion preservation
  - 범위: `fmtScheme` fixture를 load한 뒤 `<a:fmtScheme name="...">`의 `name` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, format-scheme name attr typed preservation을 value drift에서 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b164 DONE` styles fill child addition preservation
  - 범위: baseline `fill` fixture를 load한 뒤 `<fill>` direct child sibling을 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, removal-only였던 `FillSummary.child_names` direct-child set drift를 addition-side 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b165 DONE` styles fill nested child addition preservation
  - 범위: `patternFill > fgColor/bgColor` fixture를 load한 뒤 nested child sibling을 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, removal-only였던 `FillSummary.nested_child_names` nested-child set drift를 addition-side 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b166 DONE` styles font child addition preservation
  - 범위: baseline `font` fixture를 load한 뒤 `<font>` direct child sibling을 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, removal-only였던 `FontSummary.child_names` direct-child set drift를 addition-side 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b167 DONE` styles border child addition preservation
  - 범위: `border` fixture를 load한 뒤 `<border>` direct child sibling을 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, removal-only였던 `BorderSummary.child_names` direct-child set drift를 addition-side 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b168 DONE` styles border nested child addition preservation
  - 범위: `left > color` fixture를 load한 뒤 nested child sibling을 하나 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, removal-only였던 `BorderSummary.nested_child_names` nested-child set drift를 addition-side 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b169 DONE` styles fill child attr-key deletion preservation
  - 범위: baseline `fill` fixture를 load한 뒤 `patternFill@patternType` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fill child attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b170 DONE` styles fill nested child attr-key deletion preservation
  - 범위: `patternFill > fgColor/bgColor` fixture를 load한 뒤 `fgColor@rgb` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fill nested child attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b171 DONE` styles font child attr-key deletion preservation
  - 범위: baseline `font` fixture를 load한 뒤 `name@val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, font child attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b172 DONE` styles border child attr-key deletion preservation
  - 범위: `border` fixture를 load한 뒤 `left@style` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, border child attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b173 DONE` styles border nested child attr-key deletion preservation
  - 범위: `left > color` fixture를 load한 뒤 `color@rgb` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, border nested child attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b174 DONE` styles dxf nested child attr-key deletion preservation
  - 범위: `dxf > font > color` fixture를 load한 뒤 `color@rgb` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, dxf nested child attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b175 DONE` styles cellStyle optional attr-key deletion preservation
  - 범위: optional `iLevel` attr가 있는 `cellStyle` fixture를 load한 뒤 `iLevel` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellStyle attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b176 DONE` styles tableStyles defaultTableStyle attr-key deletion preservation
  - 범위: baseline `tableStyles` fixture를 load한 뒤 `defaultTableStyle` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, tableStyles default attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b177 DONE` styles tableStyles defaultPivotStyle attr-key deletion preservation
  - 범위: baseline `tableStyles` fixture를 load한 뒤 `defaultPivotStyle` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, tableStyles default attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b178 DONE` styles tableStyle entry attr-key deletion preservation
  - 범위: `tableStyle` attr fixture를 load한 뒤 entry-level `pivot` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, tableStyle entry attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b179 DONE` styles font same-name duplicate addition preservation
  - 범위: baseline `font` fixture를 load한 뒤 existing `<name .../>` child를 한 번 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, font child addition typed preservation을 same-name duplicate 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b180 DONE` styles border same-name duplicate addition preservation
  - 범위: baseline `border` fixture를 load한 뒤 existing `<right/>` child를 한 번 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, border child addition typed preservation을 same-name duplicate 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b181 DONE` styles dxf child same-name duplicate addition preservation
  - 범위: baseline `dxf > numFmt` fixture를 load한 뒤 existing `<numFmt .../>` child를 한 번 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, dxf child addition typed preservation을 same-name duplicate 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b182 DONE` styles dxf nested child same-name duplicate addition preservation
  - 범위: `dxf > font > color` fixture를 load한 뒤 existing `<color .../>` child를 한 번 더 추가해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, dxf nested child addition typed preservation을 same-name duplicate 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b183 DONE` theme fmtScheme fill color single-transform attr-key deletion preservation
  - 범위: single-transform `fmtScheme fill color` fixture를 load한 뒤 `<a:tint val="..."/>`의 `val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, single-transform attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b184 DONE` theme fmtScheme fill color second-transform attr-key deletion preservation
  - 범위: `tint -> satMod` sequence fixture를 load한 뒤 second transform `<a:satMod val="..."/>`의 `val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, second-transform attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b185 DONE` theme fmtScheme fill color first-transform attr-key deletion with siblings preservation
  - 범위: `tint -> satMod` sequence fixture를 load한 뒤 leading transform `<a:tint val="..."/>`의 `val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, sibling이 있는 first-transform attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b186 DONE` theme fmtScheme fill color extra-transform attr-key deletion preservation
  - 범위: `tint -> satMod -> shade` fixture를 load한 뒤 trailing extra transform `<a:shade val="..."/>`의 `val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, extra-transform attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b187 DONE` theme fmtScheme fill color middle-transform attr-key deletion preservation
  - 범위: `tint -> shade -> satMod` fixture를 load한 뒤 middle transform `<a:shade val="..."/>`의 `val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, middle-transform attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b188 DONE` theme fmtScheme fill color front-transform attr-key deletion preservation
  - 범위: `shade -> tint -> satMod` fixture를 load한 뒤 front transform `<a:shade val="..."/>`의 `val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, front-transform attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b189 DONE` theme fmtScheme fill color duplicate-transform attr-key deletion preservation
  - 범위: duplicate-transform fixture를 load한 뒤 trailing duplicate `<a:satMod val="..."/>`의 `val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, duplicate-transform attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b190 DONE` theme clrScheme nested child lastClr attr-key deletion preservation
  - 범위: `clrScheme` value-child fixture를 load한 뒤 nested `sysClr@lastClr` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, clrScheme nested child attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b191 DONE` theme clrScheme nested child val attr-key deletion preservation
  - 범위: `clrScheme` value-child fixture를 load한 뒤 nested `sysClr@val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, clrScheme nested child attr-map typed preservation을 다른 attr key까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b192 DONE` theme fontScheme nested child typeface attr-key deletion preservation
  - 범위: `fontScheme` value-child fixture를 load한 뒤 nested `latin@typeface` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fontScheme nested child attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b193 DONE` theme fontScheme nested child script attr-key deletion preservation
  - 범위: `fontScheme` value-child fixture를 load한 뒤 nested `font@script` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fontScheme nested child attr-map typed preservation을 다른 attr key까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b194 DONE` theme fmtScheme nested child width attr-key deletion preservation
  - 범위: `fmtScheme` value-child fixture를 load한 뒤 nested `ln@w` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fmtScheme nested child attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b195 DONE` styles cellXf alignment attr-key deletion preservation
  - 범위: `cellXf` alignment fixture를 load한 뒤 `alignment@vertical` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellXf alignment attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b196 DONE` styles cellStyleXf alignment attr-key deletion preservation
  - 범위: `cellStyleXf` alignment fixture를 load한 뒤 `alignment@wrapText` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellStyleXf alignment attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b197 DONE` styles cellXf protection attr-key deletion preservation
  - 범위: `cellXf` protection fixture를 load한 뒤 `protection@locked` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellXf protection attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b198 DONE` styles cellStyleXf protection attr-key deletion preservation
  - 범위: `cellStyleXf` protection fixture를 load한 뒤 `protection@hidden` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellStyleXf protection attr-map typed preservation을 key deletion 대칭까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b199 DONE` styles tableStyle table attr-key deletion preservation
  - 범위: `tableStyle` attr fixture를 load한 뒤 entry-level `table` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, tableStyle entry attr-map typed preservation을 다른 attr key까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b200 DONE` styles cellXf alignment second attr-key deletion preservation
  - 범위: `cellXf` alignment fixture를 load한 뒤 `alignment@horizontal` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellXf alignment attr-map typed preservation을 second attr key까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b201 DONE` styles cellStyleXf alignment second attr-key deletion preservation
  - 범위: `cellStyleXf` alignment fixture를 load한 뒤 `alignment@horizontal` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellStyleXf alignment attr-map typed preservation을 second attr key까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b202 DONE` styles cellStyleXf protection second attr-key deletion preservation
  - 범위: `cellStyleXf` protection fixture를 load한 뒤 `protection@locked` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, cellStyleXf protection attr-map typed preservation을 second attr key까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b203 DONE` theme clrScheme alternate nested child attr-key deletion preservation
  - 범위: `clrScheme` value-child fixture를 load한 뒤 alternate nested child `srgbClr@val` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, clrScheme nested child attr-map typed preservation을 alternate branch까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b204 DONE` theme fontScheme alternate nested child attr-key deletion preservation
  - 범위: `fontScheme` value-child fixture를 load한 뒤 script-font branch의 `font@typeface` attr key 자체를 제거해도 dirty save가 fail-fast로 막히는지 회귀로 고정해서, fontScheme nested child attr-map typed preservation을 alternate branch까지 확장
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b205 DONE` theme optional extension-list name-drift preservation
  - 범위: `theme1.xml`에 optional `<extLst/>`가 이미 있는 상태에서 같은 root-level optional child를 `<custClrLst/>`로 바꾸는 회귀를 추가해서, optional root child presence만이 아니라 child name drift도 dirty save에서 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b206 DONE` theme optional extra-color-scheme-list name-drift preservation
  - 범위: `theme1.xml`에 optional `<extraClrSchemeLst/>`가 이미 있는 상태에서 이를 `<custClrLst/>`로 바꾸는 회귀를 추가해서, optional root child의 same-count name drift도 dirty save에서 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b207 DONE` theme optional custom-color-list name-drift preservation
  - 범위: `theme1.xml`에 optional `<custClrLst/>`가 이미 있는 상태에서 이를 `<extLst/>`로 바꾸는 회귀를 추가해서, optional root child의 same-count name drift도 dirty save에서 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b208 DONE` styles colors-container name-drift preservation
  - 범위: `styles.xml`에 `<colors>...</colors>` container가 이미 있는 상태에서 이를 `<extLst/>`로 바꾸는 회귀를 추가해서, optional styles container의 same-count name drift도 dirty save에서 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b209 DONE` styles extension-list-container name-drift preservation
  - 범위: `styles.xml`에 optional `<extLst/>` container가 이미 있는 상태에서 이를 `<colors/>`로 바꾸는 회귀를 추가해서, optional styles container의 same-count name drift도 dirty save에서 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b210 DONE` styles dxfs-container name-drift preservation
  - 범위: `styles.xml`에 `<dxfs>...</dxfs>` container가 이미 있는 상태에서 이를 `<extLst/>`로 바꾸는 회귀를 추가해서, optional styles container의 same-count name drift도 dirty save에서 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b211 DONE` theme optional extension-list positive-load preservation
  - 범위: `theme1.xml`에 optional `<extLst/>`를 추가한 입력을 load해서 `root_child_names`와 `has_extension_list`가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b212 DONE` theme optional extra-color-scheme-list positive-load preservation
  - 범위: `theme1.xml`에 optional `<extraClrSchemeLst/>`를 추가한 입력을 load해서 `root_child_names`와 `has_extra_color_scheme_list`가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b213 DONE` theme optional custom-color-list positive-load preservation
  - 범위: `theme1.xml`에 optional `<custClrLst/>`를 추가한 입력을 load해서 `root_child_names`와 `has_custom_color_list`가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b214 DONE` styles extension-list positive-load preservation
  - 범위: `styles.xml`에 optional `<extLst/>` container를 추가한 입력을 load해서 `root_child_names`와 `has_extension_list`가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b215 DONE` styles empty dxfs positive-load preservation
  - 범위: `styles.xml`에 빈 `<dxfs count="0"/>` container를 추가한 입력을 load해서 `root_child_names`, `has_dxfs`, `dxf_entries_count=0`이 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b216 DONE` styles empty colors positive-load preservation
  - 범위: `styles.xml`에 빈 `<colors/>` container를 추가한 입력을 load해서 `root_child_names`, `has_colors`, empty child sequence가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b217 DONE` styles colors-container addition preservation
  - 범위: `styles.xml`에 optional `<colors/>` container를 새로 추가하는 dirty-save 회귀를 추가해서, colors container도 extLst/dxfs와 대칭적으로 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b218 DONE` theme optional extension-list alternate name-drift preservation
  - 범위: `theme1.xml`에 optional `<extLst/>`가 이미 있는 상태에서 이를 남은 third optional root child `<extraClrSchemeLst/>`로 바꾸는 회귀를 추가해서, optional root child same-count name drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b219 DONE` theme optional extra-color-scheme-list alternate name-drift preservation
  - 범위: `theme1.xml`에 optional `<extraClrSchemeLst/>`가 이미 있는 상태에서 이를 `<extLst/>`로 바꾸는 회귀를 추가해서, optional root child same-count name drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b220 DONE` theme optional custom-color-list alternate name-drift preservation
  - 범위: `theme1.xml`에 optional `<custClrLst/>`가 이미 있는 상태에서 이를 남은 third optional root child `<extraClrSchemeLst/>`로 바꾸는 회귀를 추가해서, optional root child same-count name drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b221 DONE` styles colors-container alternate name-drift preservation
  - 범위: `styles.xml`에 `<colors>...</colors>` container가 이미 있는 상태에서 이를 남은 third optional container `<dxfs count="0"/>`로 바꾸는 회귀를 추가해서, optional styles container same-count name drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b222 DONE` styles extension-list-container alternate name-drift preservation
  - 범위: `styles.xml`에 optional `<extLst/>` container가 이미 있는 상태에서 이를 `<dxfs count="0"/>`로 바꾸는 회귀를 추가해서, optional styles container same-count name drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b223 DONE` styles dxfs-container alternate name-drift preservation
  - 범위: `styles.xml`에 `<dxfs>...</dxfs>` container가 이미 있는 상태에서 이를 `<colors/>`로 바꾸는 회귀를 추가해서, optional styles container same-count name drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b224 DONE` theme optional extension-list order-drift preservation
  - 범위: `theme1.xml`에 optional `<extLst/>`가 이미 있는 상태에서 이를 `objectDefaults` 앞뒤 순서만 바꾸는 회귀를 추가해서, optional root child presence/name만이 아니라 root child order drift도 dirty save에서 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b225 DONE` theme optional extra-color-scheme-list order-drift preservation
  - 범위: `theme1.xml`에 optional `<extraClrSchemeLst/>`가 이미 있는 상태에서 이를 `objectDefaults` 앞뒤 순서만 바꾸는 회귀를 추가해서, optional root child order drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b226 DONE` theme optional custom-color-list order-drift preservation
  - 범위: `theme1.xml`에 optional `<custClrLst/>`가 이미 있는 상태에서 이를 `objectDefaults` 앞뒤 순서만 바꾸는 회귀를 추가해서, optional root child order drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b227 DONE` styles colors-container order-drift preservation
  - 범위: `styles.xml`에 optional `<colors>...</colors>` container가 이미 있는 상태에서 이를 `tableStyles` 뒤로 보내는 회귀를 추가해서, optional styles container root order drift도 dirty save에서 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b228 DONE` styles extension-list-container order-drift preservation
  - 범위: `styles.xml`에 optional `<extLst/>` container가 이미 있는 상태에서 이를 `tableStyles` 뒤로 보내는 회귀를 추가해서, optional styles container root order drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b229 DONE` styles dxfs-container order-drift preservation
  - 범위: `styles.xml`에 optional `<dxfs count="0"/>` container가 이미 있는 상태에서 이를 `tableStyles` 뒤로 보내는 회귀를 추가해서, optional styles container root order drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b230 DONE` styles cellXfs non-numeric count parse preservation
  - 범위: `cellXfs@count`를 숫자 대신 문자열로 깨뜨린 입력을 dirty save 회귀로 추가해서, cellXfs count parser가 mismatch뿐 아니라 malformed count도 `Parse`로 fail-fast 하도록 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b231 DONE` styles cellStyles non-numeric count parse preservation
  - 범위: `cellStyles@count`를 숫자 대신 문자열로 깨뜨린 입력을 dirty save 회귀로 추가해서, cellStyles count parser malformed case를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b232 DONE` styles cellStyleXfs non-numeric count parse preservation
  - 범위: `cellStyleXfs@count`를 숫자 대신 문자열로 깨뜨린 입력을 dirty save 회귀로 추가해서, cellStyleXfs count parser malformed case를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b233 DONE` styles fonts non-numeric count parse preservation
  - 범위: `fonts@count`를 숫자 대신 문자열로 깨뜨린 입력을 dirty save 회귀로 추가해서, fonts count parser malformed case를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b234 DONE` styles fills non-numeric count parse preservation
  - 범위: `fills@count`를 숫자 대신 문자열로 깨뜨린 입력을 dirty save 회귀로 추가해서, fills count parser malformed case를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b235 DONE` styles borders non-numeric count parse preservation
  - 범위: `borders@count`를 숫자 대신 문자열로 깨뜨린 입력을 dirty save 회귀로 추가해서, borders count parser malformed case를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b236 DONE` styles tableStyles non-numeric count parse preservation
  - 범위: `tableStyles@count`를 숫자 대신 문자열로 깨뜨린 입력을 dirty save 회귀로 추가해서, tableStyles count parser malformed case를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b237 DONE` styles dxfs non-numeric count parse preservation
  - 범위: `dxfs@count`를 숫자 대신 문자열로 깨뜨린 입력을 dirty save 회귀로 추가해서, dxfs count parser malformed case를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b238 DONE` styles cellXfs count-attr presence preservation
  - 범위: `cellXfs@count` attr key 자체를 제거한 dirty save 회귀를 추가하고 typed summary가 count-attr presence도 보존하도록 올려서, malformed/non-numeric뿐 아니라 attr deletion도 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b239 DONE` styles cellStyles count-attr presence preservation
  - 범위: `cellStyles@count` attr key 자체를 제거한 dirty save 회귀를 추가하고 typed summary가 count-attr presence도 보존하도록 올려서, count attr deletion을 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b240 DONE` styles cellStyleXfs count-attr presence preservation
  - 범위: `cellStyleXfs@count` attr key 자체를 제거한 dirty save 회귀를 추가하고 typed summary가 count-attr presence도 보존하도록 올려서, count attr deletion을 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b241 DONE` styles numFmts count-attr presence preservation
  - 범위: `numFmts@count` attr key 자체를 제거한 dirty save 회귀를 추가하고 typed summary가 count-attr presence도 보존하도록 올려서, count attr deletion을 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b242 DONE` styles fonts count-attr presence preservation
  - 범위: `fonts@count` attr key 자체를 제거한 dirty save 회귀를 추가하고 typed summary가 count-attr presence도 보존하도록 올려서, count attr deletion을 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b243 DONE` styles fills count-attr presence preservation
  - 범위: `fills@count` attr key 자체를 제거한 dirty save 회귀를 추가하고 typed summary가 count-attr presence도 보존하도록 올려서, count attr deletion을 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b244 DONE` styles borders count-attr presence preservation
  - 범위: `borders@count` attr key 자체를 제거한 dirty save 회귀를 추가하고 typed summary가 count-attr presence도 보존하도록 올려서, count attr deletion을 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b245 DONE` styles tableStyles count-attr presence preservation
  - 범위: `tableStyles@count` attr key 자체를 제거한 dirty save 회귀를 추가하고 typed summary가 count-attr presence도 보존하도록 올려서, count attr deletion을 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b246 DONE` styles dxfs count-attr presence preservation
  - 범위: `dxfs@count` attr key 자체를 제거한 dirty save 회귀를 추가하고 typed summary가 count-attr presence도 보존하도록 올려서, count attr deletion을 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b247 DONE` styles base count-attr positive-load preservation
  - 범위: 기본 `styles.xml` load assertion에 `fonts/fills/borders/cellStyleXfs/cellStyles/tableStyles/cellXfs`의 count-attr presence flag와 `numFmts/dxfs` absence flag를 추가해서, 새 typed summary 필드가 positive-load path에서도 실제로 채워지는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b248 DONE` styles numFmts and dxfs count-attr positive-load preservation
  - 범위: custom `numFmt`와 empty `dxfs` load assertion에 count-attr presence flag를 추가해서, optional count-bearing container의 positive-load path도 typed summary로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b249 DONE` styles colors-child boolean positive-load preservation
  - 범위: `colors` child sequence load assertion에 `has_indexed_colors/has_mru_colors` boolean도 함께 검증해서, child order뿐 아니라 presence flags도 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b250 DONE` styles tableStyles false-path positive-load preservation
  - 범위: `<tableStyles/>`를 제거한 `styles.xml` load test를 추가해서, `table_styles.is_none()`와 count-attr absence가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b251 DONE` theme objectDefaults false-path positive-load preservation
  - 범위: `<a:objectDefaults/>`를 제거한 `theme1.xml` load test를 추가해서, `root_child_names`와 `has_object_defaults=false`가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b252 DONE` styles fill-child parent-boundary parse preservation
  - 범위: `fills` 바로 아래에 `patternFill`을 orphan으로 두는 dirty save 회귀를 추가해서, fill child outside `<fill>` malformed branch를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b253 DONE` styles alignment parent-boundary parse preservation
  - 범위: `cellXfs` 아래 `xf` 대신 wrapper를 두고 그 안에 `alignment`를 넣는 dirty save 회귀를 추가해서, `<alignment>` outside `<xf>` malformed branch를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b254 DONE` styles duplicate indexedColors parse preservation
  - 범위: `colors` 아래 `indexedColors`를 중복 추가한 dirty save 회귀를 추가해서, duplicate `<indexedColors>` malformed branch를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b255 DONE` styles duplicate mruColors parse preservation
  - 범위: `colors` 아래 `mruColors`를 중복 추가한 dirty save 회귀를 추가해서, duplicate `<mruColors>` malformed branch를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b256 DONE` styles dxfs count mismatch parse preservation
  - 범위: `dxfs@count`를 실제 entry 수와 다르게 깨뜨린 dirty save 회귀를 추가해서, dxfs count mismatch malformed branch를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b257 DONE` styles dxf-child parent-boundary parse preservation
  - 범위: `dxfs` 바로 아래에 `numFmt`를 orphan으로 두는 dirty save 회귀를 추가해서, dxf child outside `<dxf>` malformed branch를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b258 DONE` styles font-child parent-boundary parse preservation
  - 범위: `fonts` 아래 `font` 대신 wrapper를 두고 그 안에 `name` child를 넣는 dirty save 회귀를 추가해서, font child outside `<font>` malformed branch를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b259 DONE` styles border-child parent-boundary parse preservation
  - 범위: `borders` 아래 `border` 대신 wrapper를 두고 그 안에 `left` child를 넣는 dirty save 회귀를 추가해서, border child outside `<border>` malformed branch를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b260 DONE` styles protection parent-boundary parse preservation
  - 범위: `cellStyleXfs` 아래 `xf` 대신 wrapper를 두고 그 안에 `protection` child를 넣는 dirty save 회귀를 추가해서, `<protection>` outside `<xf>` malformed branch를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b261 DONE` styles cellStyle iLevel addition preservation
  - 범위: baseline `cellStyle`에 `iLevel="1"`을 추가하는 dirty save 회귀를 추가해서, existing removal/value-drift coverage와 대칭으로 pure addition-side attr drift도 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b262 DONE` styles tableStyle pivot addition preservation
  - 범위: `table="1"`만 있던 `tableStyle` entry에 `pivot="1"`을 추가하는 dirty save 회귀를 추가해서, tableStyle attr-map의 pure addition-side drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b263 DONE` styles tableStyle table addition preservation
  - 범위: `pivot="1"`만 있던 `tableStyle` entry에 `table="1"`을 추가하는 dirty save 회귀를 추가해서, tableStyle attr-map의 반대편 addition-side drift도 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b264 DONE` theme optional-root combination positive-load preservation
  - 범위: `objectDefaults + extraClrSchemeLst + custClrLst + extLst`가 함께 있는 `theme1.xml` load 회귀를 추가해서, root child sequence와 optional-root presence booleans가 조합 상태에서도 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b265 DONE` theme optional-root false-path combination positive-load preservation
  - 범위: `objectDefaults` 없이 `extraClrSchemeLst + custClrLst + extLst`만 있는 `theme1.xml` load 회귀를 추가해서, false-path와 remaining optional-root presence booleans의 독립성을 typed summary로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b266 DONE` styles optional-root combination positive-load preservation
  - 범위: `colors + dxfs + extLst + tableStyles`가 함께 있는 `styles.xml` load 회귀를 추가해서, root child sequence와 optional container/count-attr booleans가 조합 상태에서도 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b267 DONE` styles optional-root false-path combination positive-load preservation
  - 범위: `tableStyles` 없이 `colors + dxfs + extLst`만 있는 `styles.xml` load 회귀를 추가해서, optional container false-path와 remaining presence/count-attr booleans의 독립성을 typed summary로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b268 DONE` styles tableStyles defaultTableStyle false-path positive-load preservation
  - 범위: `tableStyle` entries는 유지한 채 `defaultTableStyle`만 제거한 `styles.xml` load 회귀를 추가해서, `default_table_style=None`과 entry attr-map 보존이 typed summary에 독립적으로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b269 DONE` styles tableStyles defaultPivotStyle false-path positive-load preservation
  - 범위: `tableStyle` entries는 유지한 채 `defaultPivotStyle`만 제거한 `styles.xml` load 회귀를 추가해서, `default_pivot_style=None`과 entry attr-map 보존이 typed summary에 독립적으로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b270 DONE` styles cellStyle hidden positive-load preservation
  - 범위: baseline `cellStyle`에 `hidden="1"`을 추가한 `styles.xml` load 회귀를 추가해서, `hidden` semantic field와 attr_map이 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b271 DONE` styles cellStyle customBuiltin positive-load preservation
  - 범위: baseline `cellStyle`에 `customBuiltin="1"`을 추가한 `styles.xml` load 회귀를 추가해서, `custom_builtin` semantic field와 attr_map이 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b272 DONE` styles tableStyles dual-default false-path positive-load preservation
  - 범위: `tableStyle` entries는 유지한 채 `defaultTableStyle/defaultPivotStyle`를 둘 다 제거한 `styles.xml` load 회귀를 추가해서, 두 optional default field가 동시에 `None`이어도 entry attr-map 보존이 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b273 DONE` styles tableStyle combined attr-map positive-load preservation
  - 범위: single `tableStyle` entry에 `table="1" + pivot="1"`을 함께 넣은 `styles.xml` load 회귀를 추가해서, combined attr-map이 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b274 DONE` styles cellStyle builtinId false-path positive-load preservation
  - 범위: baseline `cellStyle`에서 `builtinId`만 제거한 `styles.xml` load 회귀를 추가해서, `builtin_id=None` false-path와 attr_map 축소가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b275 DONE` styles cellStyle hidden+customBuiltin mixed positive-load preservation
  - 범위: baseline `cellStyle`에 `hidden="1" + customBuiltin="1"`을 함께 넣은 `styles.xml` load 회귀를 추가해서, mixed semantic booleans와 attr_map이 typed summary에 동시에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b276 DONE` styles tableStyle explicit-zero attr-map positive-load preservation
  - 범위: existing `tableStyle` entries의 `table/pivot`를 `"1"` 대신 `"0"`으로 둔 `styles.xml` load 회귀를 추가해서, explicit false-path attr values도 typed summary attr_map에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b277 DONE` styles cellStyle explicit-false flags positive-load preservation
  - 범위: baseline `cellStyle`에 `customBuiltin="0" + hidden="0"`을 함께 넣은 `styles.xml` load 회귀를 추가해서, false semantic booleans와 explicit false attr_map이 동시에 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b278 DONE` styles dxfs multi-entry positive-load preservation
  - 범위: `numFmt` dxf와 nested `font(color,name)` dxf가 함께 있는 `styles.xml` load 회귀를 추가해서, multi-entry `dxfs` order/count와 per-entry child+nested summary가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b279 DONE` styles xf attrs-without-apply-flags positive-load preservation
  - 범위: `alignment/protection` child는 유지하되 `applyAlignment/applyProtection`는 제거한 `cellStyleXf/cellXf` load 회귀를 추가해서, child attr_map과 apply-flag false-path가 독립적으로 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b280 DONE` styles xf font/border apply-flags positive-load preservation
  - 범위: `cellStyleXf/cellXf`에 `applyFont="1" + applyBorder="1"`을 추가한 `styles.xml` load 회귀를 추가해서, 기존 number/fill/alignment/protection 외의 apply flags와 `xfId`/child absence false-path가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b281 DONE` theme theme-name false-path positive-load preservation
  - 범위: root `<a:theme>`의 `name` attr를 제거한 `theme1.xml` load 회귀를 추가해서, `theme_name=None` false-path와 root child sequence 보존이 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b282 DONE` theme color-scheme-name false-path positive-load preservation
  - 범위: `<a:clrScheme>`의 `name` attr를 제거한 `theme1.xml` load 회귀를 추가해서, `color_scheme_name=None` false-path가 sibling scheme name들과 독립적으로 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b283 DONE` theme font-scheme-name false-path positive-load preservation
  - 범위: `<a:fontScheme>`의 `name` attr를 제거한 `theme1.xml` load 회귀를 추가해서, `font_scheme_name=None` false-path가 remaining scheme name들과 독립적으로 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b284 DONE` theme format-scheme-name false-path positive-load preservation
  - 범위: `<a:fmtScheme>`의 `name` attr를 제거한 `theme1.xml` load 회귀를 추가해서, `format_scheme_name=None` false-path가 remaining scheme name들과 독립적으로 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b285 DONE` styles xf explicit-false font/border flags positive-load preservation
  - 범위: `cellStyleXf/cellXf`에 `applyFont="0" + applyBorder="0"`을 명시한 `styles.xml` load 회귀를 추가해서, explicit false attr와 `apply_number_format`/`xfId` 보존이 typed summary에 독립적으로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b286 DONE` styles cellXf missing-xfId mixed positive-load preservation
  - 범위: `alignment/protection` child와 apply flags는 유지하되 `cellXf`의 `xfId`만 제거한 `styles.xml` load 회귀를 추가해서, `xf_id=None` false-path와 child attr_map 보존이 동시에 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b287 DONE` styles xf alignment-only mixed positive-load preservation
  - 범위: `cellStyleXf/cellXf`에서 `protection` child와 `applyProtection`만 제거한 `styles.xml` load 회귀를 추가해서, `alignment_attrs` 보존과 `apply_protection=false`/`protection_attrs=None` mixed state가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b288 DONE` styles xf protection-only mixed positive-load preservation
  - 범위: `cellStyleXf/cellXf`에서 `alignment` child와 `applyAlignment`만 제거한 `styles.xml` load 회귀를 추가해서, `protection_attrs` 보존과 `apply_alignment=false`/`alignment_attrs=None` mixed state가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b289 DONE` styles xf alignment-only false-flag positive-load preservation
  - 범위: `alignment` child만 남기고 `applyAlignment/applyProtection`를 둘 다 제거한 `styles.xml` load 회귀를 추가해서, child attr-map 보존과 dual false apply-flag state의 독립성이 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b290 DONE` styles xf protection-only false-flag positive-load preservation
  - 범위: `protection` child만 남기고 `applyAlignment/applyProtection`를 둘 다 제거한 `styles.xml` load 회귀를 추가해서, child attr-map 보존과 dual false apply-flag state의 독립성이 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b291 DONE` styles dxfs multi-entry no-count positive-load preservation
  - 범위: multi-entry `dxfs`에서 `count` attr만 제거한 `styles.xml` load 회귀를 추가해서, `has_dxfs_count_attr=false` false-path와 multi-entry `DxfSummary` vector 보존이 typed summary에 동시에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b292 DONE` styles dxfs empty-entry vector positive-load preservation
  - 범위: empty `dxf` entry와 populated `dxf` entry가 함께 있는 `styles.xml` load 회귀를 추가해서, 빈 entry의 empty summary와 trailing populated summary가 순서대로 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b293 DONE` styles cellStyleXf number/fill explicit-false positive-load preservation
  - 범위: `cellStyleXfs`에 `applyNumberFormat="0" + applyFill="1"`와 `applyNumberFormat="1" + applyFill="0"`를 각각 둔 load 회귀를 추가해서, `apply_number_format`/`apply_fill` explicit-false independence가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b294 DONE` styles cellXf number/fill explicit-false positive-load preservation
  - 범위: existing `cellXf` entries에 opposite explicit false attr를 얹은 load 회귀를 추가해서, `apply_number_format`/`apply_fill` explicit-false independence가 `cellXfs` vector에서도 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b295 DONE` styles cellStyleXf number-format-only positive-load preservation
  - 범위: `workbook_with_cell_style_xf_apply_flags` fixture에서 `applyFill`만 제거한 `styles.xml` load 회귀를 추가해서, `apply_number_format=true`와 `apply_fill=false` one-sided mixed state가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b296 DONE` styles cellStyleXf fill-only positive-load preservation
  - 범위: 같은 fixture에서 `applyNumberFormat`만 제거한 `styles.xml` load 회귀를 추가해서, `apply_fill=true`와 `apply_number_format=false` one-sided mixed state가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b297 DONE` styles cellStyleXf dual explicit-false number/fill positive-load preservation
  - 범위: 같은 fixture의 `applyNumberFormat/applyFill`를 둘 다 `"0"`으로 바꾼 `styles.xml` load 회귀를 추가해서, dual explicit false attr values가 typed summary boolean false-path로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b298 DONE` styles cellXf dual explicit-false number/fill positive-load preservation
  - 범위: baseline `cellXf` entries의 `applyNumberFormat/applyFill`를 둘 다 `"0"`으로 바꾼 `styles.xml` load 회귀를 추가해서, dual explicit false attr values와 unchanged ids가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b299 DONE` styles xf font-only positive-load preservation
  - 범위: `cellStyleXf/cellXf`에 `applyFont`만 추가한 `styles.xml` load 회귀를 추가해서, `apply_font=true`와 `apply_border=false` one-sided mixed state가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b300 DONE` styles xf border-only positive-load preservation
  - 범위: `cellStyleXf/cellXf`에 `applyBorder`만 추가한 `styles.xml` load 회귀를 추가해서, `apply_border=true`와 `apply_font=false` one-sided mixed state가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b301 DONE` styles cellStyleXf font/border explicit-false independence positive-load preservation
  - 범위: `cellStyleXfs`에 `applyFont="0" + applyBorder="1"`와 `applyFont="1" + applyBorder="0"`를 각각 둔 load 회귀를 추가해서, `apply_font`/`apply_border` explicit-false independence가 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b302 DONE` styles cellXf font/border explicit-false independence positive-load preservation
  - 범위: existing `cellXf` entries에 opposite explicit false attr를 얹은 load 회귀를 추가해서, `apply_font`/`apply_border` explicit-false independence가 `cellXfs` vector에서도 typed summary에 그대로 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b303 DONE` styles dxfs trailing-empty vector positive-load preservation
  - 범위: populated `dxf` 뒤에 empty `dxf`가 오는 `styles.xml` load 회귀를 추가해서, trailing empty entry summary도 vector 순서대로 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b304 DONE` styles dxfs empty-leading no-count positive-load preservation
  - 범위: empty-leading multi-entry `dxfs`에서 `count` attr를 제거한 `styles.xml` load 회귀를 추가해서, empty entry summary와 `has_dxfs_count_attr=false` false-path가 동시에 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b305 DONE` styles dxfs trailing-empty no-count positive-load preservation
  - 범위: trailing-empty multi-entry `dxfs`에서 `count` attr를 제거한 `styles.xml` load 회귀를 추가해서, trailing empty entry summary와 no-count false-path가 동시에 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b306 DONE` styles dxfs multi-entry nested-attr preservation
  - 범위: two-entry `dxfs` fixture를 load한 뒤 second `dxf > font > color@rgb`를 바꿔도 dirty save가 fail-fast로 막히는지 회귀를 추가해서, per-entry nested attr-map drift가 multi-entry vector에서도 그대로 검출되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b307 DONE` styles dxfs multi-entry second-entry name preservation
  - 범위: two-entry `dxfs` fixture를 load한 뒤 second `dxf`의 direct child를 `font`에서 `fill`로 바꿔도 dirty save가 fail-fast로 막히는지 회귀를 추가해서, per-entry child-name drift가 trailing entry에서도 그대로 검출되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b308 DONE` styles dxfs multi-entry set preservation
  - 범위: two-entry `dxfs` fixture를 load한 뒤 trailing `dxf` entry를 통째로 삭제하고 `count`도 맞춰도 dirty save가 fail-fast로 막히는지 회귀를 추가해서, parser count mismatch와 별개로 `dxfs` vector set drift를 typed summary에서 검출하도록 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b309 DONE` styles dxfs multi-entry order preservation
  - 범위: two-entry `dxfs` fixture를 load한 뒤 two `dxf` entry 순서를 뒤집어도 dirty save가 fail-fast로 막히는지 회귀를 추가해서, multi-entry `dxfs` vector order drift도 typed summary에서 검출되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b310 DONE` styles dxfs empty-populated-empty vector positive-load preservation
  - 범위: empty/populated/empty 3-entry `dxfs` load 회귀를 추가해서, middle populated entry와 양끝 empty entry가 vector 순서대로 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b311 DONE` styles dxfs empty-populated-empty no-count positive-load preservation
  - 범위: 같은 3-entry `dxfs`에서 `count` attr를 제거한 load 회귀를 추가해서, empty-edge vector 보존과 `has_dxfs_count_attr=false` false-path가 동시에 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b312 DONE` styles dxfs populated-empty-populated vector positive-load preservation
  - 범위: populated/empty/populated 3-entry `dxfs` load 회귀를 추가해서, middle empty entry가 populated neighbors 사이에서도 vector 순서대로 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b313 DONE` styles dxfs populated-empty-populated no-count positive-load preservation
  - 범위: 같은 3-entry `dxfs`에서 `count` attr를 제거한 load 회귀를 추가해서, middle empty entry 보존과 `has_dxfs_count_attr=false` false-path가 동시에 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b314 DONE` styles cellXf without-xfId alignment-only positive-load preservation
  - 범위: `xfId` 없는 `cellXf`에서 `alignment`만 남기고 `protection`을 제거한 load 회귀를 추가해서, `xf_id=None` 상태에서도 one-sided alignment summary가 정확히 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b315 DONE` styles cellXf without-xfId protection-only positive-load preservation
  - 범위: `xfId` 없는 `cellXf`에서 `protection`만 남기고 `alignment`를 제거한 load 회귀를 추가해서, `xf_id=None` 상태에서도 one-sided protection summary가 정확히 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b316 DONE` styles cellXf without-xfId alignment-only flagless positive-load preservation
  - 범위: `xfId` 없는 `cellXf`에서 apply flags 없이 `alignment` child만 남기는 load 회귀를 추가해서, `apply_alignment=false`와 retained alignment attr-map이 함께 반영되는 false-path를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b317 DONE` styles cellXf without-xfId protection-only flagless positive-load preservation
  - 범위: `xfId` 없는 `cellXf`에서 apply flags 없이 `protection` child만 남기는 load 회귀를 추가해서, `apply_protection=false`와 retained protection attr-map이 함께 반영되는 false-path를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b318 DONE` styles cellXf without-xfId alignment-only save drift rejection
  - 범위: `xfId` 없는 alignment-only `cellXf`를 load한 뒤 alignment attr drift를 주는 dirty-save 회귀를 추가해서, same family의 no-`xfId` summary drift도 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b319 DONE` styles cellXf without-xfId protection-only save drift rejection
  - 범위: `xfId` 없는 protection-only `cellXf`를 load한 뒤 protection attr drift를 주는 dirty-save 회귀를 추가해서, no-`xfId` protection branch의 save-side typed summary drift도 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b320 DONE` styles cellXf without-xfId alignment-only flagless apply drift rejection
  - 범위: `xfId` 없는 flagless alignment-only `cellXf`를 load한 뒤 `applyAlignment`를 추가하는 dirty-save 회귀를 추가해서, false-path boolean drift가 no-`xfId` branch에서도 fail-fast로 막히는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b321 DONE` styles cellXf without-xfId protection-only flagless apply drift rejection
  - 범위: `xfId` 없는 flagless protection-only `cellXf`를 load한 뒤 `applyProtection`를 추가하는 dirty-save 회귀를 추가해서, false-path boolean drift가 no-`xfId` branch에서도 fail-fast로 막히는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b322 DONE` styles cellXf without-xfId alignment+protection flagless positive-load preservation
  - 범위: `xfId` 없는 `cellXf`에서 apply flags 없이 `alignment/protection` child를 함께 유지하는 load 회귀를 추가해서, dual false apply flags와 retained two-child attr-map이 동시에 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b323 DONE` styles cellXf without-xfId alignment+protection explicit-false positive-load preservation
  - 범위: `xfId` 없는 `cellXf`에서 `applyAlignment="0" applyProtection="0"`과 두 child를 함께 유지하는 load 회귀를 추가해서, explicit-false dual boolean과 retained attr-map이 동시에 typed summary에 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b324 DONE` styles cellXf without-xfId alignment-false protection-true positive-load preservation
  - 범위: `xfId` 없는 `cellXf`에서 `applyAlignment="0" applyProtection="1"`과 두 child를 함께 유지하는 load 회귀를 추가해서, explicit-false independence와 retained two-child attr-map이 함께 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b325 DONE` styles cellXf without-xfId alignment-true protection-false positive-load preservation
  - 범위: `xfId` 없는 `cellXf`에서 `applyAlignment="1" applyProtection="0"`과 두 child를 함께 유지하는 load 회귀를 추가해서, 반대 방향 explicit-false independence와 retained two-child attr-map이 함께 반영되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b326 DONE` styles cellXf without-xfId alignment+protection flagless applyAlignment drift rejection
  - 범위: `xfId` 없는 dual-child flagless `cellXf`를 load한 뒤 `applyAlignment`를 추가하는 dirty-save 회귀를 추가해서, dual-child false-path boolean drift가 save-side에서도 fail-fast로 막히는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b327 DONE` styles cellXf without-xfId alignment+protection flagless applyProtection drift rejection
  - 범위: `xfId` 없는 dual-child flagless `cellXf`를 load한 뒤 `applyProtection`를 추가하는 dirty-save 회귀를 추가해서, 같은 branch의 opposite boolean drift도 fail-fast로 막히는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b328 DONE` styles cellXf without-xfId alignment+protection explicit-false applyAlignment drift rejection
  - 범위: `xfId` 없는 explicit-false dual-child `cellXf`를 load한 뒤 `applyAlignment="0"`을 `"1"`로 바꾸는 dirty-save 회귀를 추가해서, explicit-false branch의 boolean drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b329 DONE` styles cellXf without-xfId alignment+protection explicit-false applyProtection drift rejection
  - 범위: `xfId` 없는 explicit-false dual-child `cellXf`를 load한 뒤 `applyProtection="0"`을 `"1"`로 바꾸는 dirty-save 회귀를 추가해서, 같은 explicit-false branch의 opposite boolean drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b330 DONE` styles cellXf without-xfId alignment-false protection-true applyAlignment drift rejection
  - 범위: `xfId` 없는 mixed explicit-false `cellXf`에서 `applyAlignment="0"`을 `"1"`로 바꾸는 dirty-save 회귀를 추가해서, mixed branch의 false-side boolean drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b331 DONE` styles cellXf without-xfId alignment-true protection-false applyProtection drift rejection
  - 범위: `xfId` 없는 mixed explicit-false `cellXf`에서 `applyProtection="0"`을 `"1"`로 바꾸는 dirty-save 회귀를 추가해서, opposite mixed branch의 false-side boolean drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b332 DONE` styles cellXf without-xfId alignment+protection flagless alignment-child removal rejection
  - 범위: `xfId` 없는 dual-child flagless `cellXf`에서 `alignment` child를 제거하는 dirty-save 회귀를 추가해서, same branch의 child set drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b333 DONE` styles cellXf without-xfId alignment+protection flagless protection-child removal rejection
  - 범위: `xfId` 없는 dual-child flagless `cellXf`에서 `protection` child를 제거하는 dirty-save 회귀를 추가해서, opposite child set drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b334 DONE` styles cellXf without-xfId alignment+protection explicit-false duplicate-alignment rejection
  - 범위: `xfId` 없는 explicit-false dual-child `cellXf`에서 `alignment` child를 duplicate시키는 dirty-save 회귀를 추가해서, no-`xfId` explicit-false branch의 duplicate child rejection을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b335 DONE` styles cellXf without-xfId alignment+protection explicit-false duplicate-protection rejection
  - 범위: `xfId` 없는 explicit-false dual-child `cellXf`에서 `protection` child를 duplicate시키는 dirty-save 회귀를 추가해서, 같은 branch의 opposite duplicate child rejection을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b336 DONE` styles cellXf without-xfId alignment-only vertical attr removal rejection
  - 범위: `xfId` 없는 alignment-only `cellXf`를 load한 뒤 `alignment@vertical` key를 제거하는 dirty-save 회귀를 추가해서, no-`xfId` alignment attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b337 DONE` styles cellXf without-xfId protection-only locked attr removal rejection
  - 범위: `xfId` 없는 protection-only `cellXf`를 load한 뒤 `protection@locked` key를 제거하는 dirty-save 회귀를 추가해서, no-`xfId` protection attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b338 DONE` styles cellXf without-xfId alignment+protection flagless vertical attr removal rejection
  - 범위: `xfId` 없는 dual-child flagless `cellXf`를 load한 뒤 `alignment@vertical` key를 제거하는 dirty-save 회귀를 추가해서, dual-child false-path branch의 attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b339 DONE` styles cellXf without-xfId alignment+protection explicit-false locked attr removal rejection
  - 범위: `xfId` 없는 explicit-false dual-child `cellXf`를 load한 뒤 `protection@locked` key를 제거하는 dirty-save 회귀를 추가해서, explicit-false dual-child branch의 attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b340 DONE` styles cellXf without-xfId alignment-only horizontal attr removal rejection
  - 범위: `xfId` 없는 alignment-only `cellXf`를 load한 뒤 `alignment@horizontal` key를 제거하는 dirty-save 회귀를 추가해서, no-`xfId` alignment attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b341 DONE` styles cellXf without-xfId alignment+protection flagless horizontal attr removal rejection
  - 범위: `xfId` 없는 dual-child flagless `cellXf`를 load한 뒤 `alignment@horizontal` key를 제거하는 dirty-save 회귀를 추가해서, dual-child false-path branch의 opposite alignment attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b342 DONE` styles cellXf without-xfId alignment+protection explicit-false horizontal attr removal rejection
  - 범위: `xfId` 없는 explicit-false dual-child `cellXf`를 load한 뒤 `alignment@horizontal` key를 제거하는 dirty-save 회귀를 추가해서, explicit-false dual-child branch의 opposite alignment attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b343 DONE` styles cellXf without-xfId alignment-false protection-true horizontal attr removal rejection
  - 범위: `xfId` 없는 mixed explicit-false `cellXf`를 load한 뒤 `alignment@horizontal` key를 제거하는 dirty-save 회귀를 추가해서, mixed explicit-false branch의 alignment attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b344 DONE` styles cellXf without-xfId alignment+protection flagless locked attr removal rejection
  - 범위: `xfId` 없는 dual-child flagless `cellXf`를 load한 뒤 `protection@locked` key를 제거하는 dirty-save 회귀를 추가해서, dual-child false-path branch의 protection attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b345 DONE` styles cellXf without-xfId alignment+protection explicit-false vertical attr removal rejection
  - 범위: `xfId` 없는 explicit-false dual-child `cellXf`를 load한 뒤 `alignment@vertical` key를 제거하는 dirty-save 회귀를 추가해서, explicit-false dual-child branch의 remaining alignment attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b346 DONE` styles cellXf without-xfId alignment-false protection-true vertical attr removal rejection
  - 범위: `xfId` 없는 mixed explicit-false `cellXf`를 load한 뒤 `alignment@vertical` key를 제거하는 dirty-save 회귀를 추가해서, mixed branch의 remaining alignment attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b347 DONE` styles cellXf without-xfId alignment-false protection-true locked attr removal rejection
  - 범위: `xfId` 없는 mixed explicit-false `cellXf`를 load한 뒤 `protection@locked` key를 제거하는 dirty-save 회귀를 추가해서, same mixed branch의 protection attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b348 DONE` styles cellXf without-xfId alignment-true protection-false locked attr removal rejection
  - 범위: `xfId` 없는 opposite mixed explicit-false `cellXf`를 load한 뒤 `protection@locked` key를 제거하는 dirty-save 회귀를 추가해서, opposite mixed branch의 protection attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b349 DONE` styles cellXf without-xfId alignment+protection flagless duplicate-alignment rejection
  - 범위: `xfId` 없는 dual-child flagless `cellXf`에서 `alignment` child를 duplicate시키는 dirty-save 회귀를 추가해서, same branch의 duplicate child rejection을 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b350 DONE` styles cellXf without-xfId alignment+protection flagless duplicate-protection rejection
  - 범위: `xfId` 없는 dual-child flagless `cellXf`에서 `protection` child를 duplicate시키는 dirty-save 회귀를 추가해서, same branch의 opposite duplicate child rejection을 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b351 DONE` styles cellXf without-xfId alignment-only duplicate-alignment rejection
  - 범위: `xfId` 없는 alignment-only `cellXf`에서 `alignment` child를 duplicate시키는 dirty-save 회귀를 추가해서, single-child no-`xfId` branch의 duplicate child rejection을 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b352 DONE` styles cellXf without-xfId protection-only duplicate-protection rejection
  - 범위: `xfId` 없는 protection-only `cellXf`에서 `protection` child를 duplicate시키는 dirty-save 회귀를 추가해서, opposite single-child no-`xfId` branch의 duplicate child rejection을 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b353 DONE` styles cellXf without-xfId alignment-true protection-false vertical attr removal rejection
  - 범위: `xfId` 없는 opposite mixed explicit-false `cellXf`를 load한 뒤 `alignment@vertical` key를 제거하는 dirty-save 회귀를 추가해서, opposite mixed branch의 remaining alignment attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b354 DONE` styles cellXf without-xfId alignment-true protection-false horizontal attr removal rejection
  - 범위: `xfId` 없는 opposite mixed explicit-false `cellXf`를 load한 뒤 `alignment@horizontal` key를 제거하는 dirty-save 회귀를 추가해서, opposite mixed branch의 opposite alignment attr-key drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b355 DONE` styles cellXf without-xfId alignment-false protection-true alignment child removal rejection
  - 범위: `xfId` 없는 mixed explicit-false `cellXf`를 load한 뒤 false-side `alignment` child를 제거하는 dirty-save 회귀를 추가해서, same mixed branch의 child-set drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b356 DONE` styles cellXf without-xfId alignment-true protection-false protection child removal rejection
  - 범위: `xfId` 없는 opposite mixed explicit-false `cellXf`를 load한 뒤 false-side `protection` child를 제거하는 dirty-save 회귀를 추가해서, opposite mixed branch의 child-set drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b357 DONE` styles cellXf without-xfId alignment-false protection-true duplicate-alignment rejection
  - 범위: `xfId` 없는 mixed explicit-false `cellXf`에서 false-side `alignment` child를 duplicate시키는 dirty-save 회귀를 추가해서, same mixed branch의 duplicate child rejection을 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b358 DONE` styles cellXf without-xfId alignment-true protection-false duplicate-protection rejection
  - 범위: `xfId` 없는 opposite mixed explicit-false `cellXf`에서 false-side `protection` child를 duplicate시키는 dirty-save 회귀를 추가해서, opposite mixed branch의 duplicate child rejection을 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b359 DONE` theme optional object-defaults alternate name-drift to extra-color-scheme-list preservation
  - 범위: `theme1.xml`의 root-level `<objectDefaults/>`를 `<extraClrSchemeLst/>`로 바꾸는 dirty-save 회귀를 추가해서, optional root child same-count name drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b360 DONE` theme optional object-defaults alternate name-drift to custom-color-list preservation
  - 범위: `theme1.xml`의 root-level `<objectDefaults/>`를 `<custClrLst/>`로 바꾸는 dirty-save 회귀를 추가해서, optional root child same-count name drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b361 DONE` theme optional extension-list alternate name-drift to object-defaults preservation
  - 범위: `theme1.xml`에 optional `<extLst/>`가 이미 있는 상태에서 이를 `<objectDefaults/>`로 바꾸는 dirty-save 회귀를 추가해서, optional root child same-count name drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b362 DONE` theme optional extra-color-scheme-list alternate name-drift to object-defaults preservation
  - 범위: `theme1.xml`에 optional `<extraClrSchemeLst/>`가 이미 있는 상태에서 이를 `<objectDefaults/>`로 바꾸는 dirty-save 회귀를 추가해서, optional root child same-count name drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b363 DONE` theme optional custom-color-list alternate name-drift to object-defaults preservation
  - 범위: `theme1.xml`에 optional `<custClrLst/>`가 이미 있는 상태에서 이를 `<objectDefaults/>`로 바꾸는 dirty-save 회귀를 추가해서, optional root child same-count name drift permutation을 더 촘촘히 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b364 DONE` styles multi-entry custom numFmt entry-removal preservation
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 trailing `<numFmt .../>` entry를 통째로 제거하는 dirty-save 회귀를 추가해서, multi-entry custom numFmt set drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b365 DONE` styles multi-entry custom numFmt trailing-id drift preservation
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 second entry의 `numFmtId`를 다른 unique 값으로 바꾸는 dirty-save 회귀를 추가해서, multi-entry custom numFmt trailing-id drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b366 DONE` styles multi-entry custom numFmt first-formatCode drift preservation
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 first entry의 `formatCode`를 바꾸는 dirty-save 회귀를 추가해서, multi-entry custom numFmt leading format drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b367 DONE` styles multi-entry custom numFmt second-formatCode drift preservation
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 second entry의 `formatCode`를 바꾸는 dirty-save 회귀를 추가해서, multi-entry custom numFmt trailing format drift를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b368 DONE` styles multi-entry custom numFmt leading-id drift to undefined-reference rejection
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 first entry의 `numFmtId`를 다른 unique 값으로 바꾸는 dirty-save 회귀를 추가해서, referencing `xf`가 stale custom numFmtId를 가리킬 때 fail-fast로 막음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b369 DONE` styles multi-entry custom numFmt trailing-formatCode missing rejection
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 second entry의 `formatCode`를 제거하는 dirty-save 회귀를 추가해서, trailing custom numFmt의 malformed missing-formatCode branch를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b370 DONE` styles multi-entry custom numFmt trailing-formatCode empty rejection
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 second entry의 `formatCode=""`로 비우는 dirty-save 회귀를 추가해서, trailing custom numFmt의 malformed empty-formatCode branch를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b371 DONE` styles multi-entry custom numFmt trailing-id non-numeric rejection
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 second entry의 `numFmtId`를 non-numeric 값으로 바꾸는 dirty-save 회귀를 추가해서, trailing custom numFmt의 malformed id parse branch를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b372 DONE` styles tableStyle outside-tableStyles malformed preservation
  - 범위: `styles.xml`에서 `<tableStyle>`를 `<tableStyles>` 밖으로 밀어내는 dirty-save 회귀를 추가해서, parent-boundary malformed branch를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b373 DONE` styles multi-entry custom numFmt leading-entry removal malformed preservation
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 leading `<numFmt .../>` entry를 제거하는 dirty-save 회귀를 추가해서, referenced custom numFmt definition disappearance를 save-side에서 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b374 DONE` theme malformed clrScheme nested-before-direct preservation
  - 범위: `theme1.xml`의 `clrScheme` value-child fixture에서 nested color child를 direct `clrScheme` child보다 앞에 두는 dirty-save 회귀를 추가해서, `nested clrScheme child before clrScheme child` parser branch를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b375 DONE` theme malformed fontScheme nested-before-direct preservation
  - 범위: `theme1.xml`의 `fontScheme` value-child fixture에서 nested font child를 direct `fontScheme` child보다 앞에 두는 dirty-save 회귀를 추가해서, `nested fontScheme child before fontScheme child` parser branch를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b376 DONE` theme malformed fmtScheme nested-before-direct preservation
  - 범위: `theme1.xml`의 `fmtScheme` value-child fixture에서 nested format child를 direct `fmtScheme` child보다 앞에 두는 dirty-save 회귀를 추가해서, `nested fmtScheme child before fmtScheme child` parser branch를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b377 DONE` styles multi-entry custom numFmt leading-id missing rejection
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 first entry의 `numFmtId`를 제거하는 dirty-save 회귀를 추가해서, leading custom numFmt의 malformed missing-id branch를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b378 DONE` styles multi-entry custom numFmt trailing-id missing rejection
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 second entry의 `numFmtId`를 제거하는 dirty-save 회귀를 추가해서, trailing custom numFmt의 malformed missing-id branch를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b379 DONE` styles multi-entry custom numFmt leading-formatCode missing rejection
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 first entry의 `formatCode`를 제거하는 dirty-save 회귀를 추가해서, leading custom numFmt의 malformed missing-formatCode branch를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b380 DONE` styles multi-entry custom numFmt leading-formatCode empty rejection
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 first entry의 `formatCode=""`로 비우는 dirty-save 회귀를 추가해서, leading custom numFmt의 malformed empty-formatCode branch를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b381 DONE` styles multi-entry custom numFmt leading-id non-numeric rejection
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 load한 뒤 first entry의 `numFmtId`를 non-numeric 값으로 바꾸는 dirty-save 회귀를 추가해서, leading custom numFmt의 malformed id parse branch를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b382 DONE` styles multi-entry custom numFmt three-entry load preservation
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 세 개 entry로 확장한 뒤 load assertion을 추가해서, `custom_num_fmt_ids_in_order`와 `custom_num_fmts` 맵이 3-entry sibling sequence를 count attr과 함께 그대로 보존하는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b383 DONE` styles multi-entry custom numFmt three-entry no-count load preservation
  - 범위: 두 개의 custom `numFmt` entry가 있는 `styles.xml` fixture를 세 개 entry로 확장하고 `<numFmts>`의 `count` attr을 제거한 뒤 load assertion을 추가해서, 3-entry sibling sequence가 no-count branch에서도 동일하게 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b384 DONE` styles empty numFmts presence load preservation
  - 범위: base `styles.xml` fixture에 empty `<numFmts count="0"/>` container를 삽입한 load assertion을 추가해서, empty custom numFmt container presence와 root child order가 count attr과 함께 typed summary에 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b385 DONE` styles empty numFmts no-count load preservation
  - 범위: base `styles.xml` fixture에 empty `<numFmts/>` container를 삽입한 load assertion을 추가해서, empty custom numFmt container presence가 no-count branch에서도 typed summary에 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b386 DONE` styles cellStyleXfs no-count load preservation
  - 범위: base `styles.xml` fixture에서 `<cellStyleXfs>`의 `count` attr만 제거한 load assertion을 추가해서, `cell_style_xfs_count`와 `cell_style_xfs` vector가 no-count branch에서도 동일하게 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b387 DONE` styles cellStyles no-count load preservation
  - 범위: base `styles.xml` fixture에서 `<cellStyles>`의 `count` attr만 제거한 load assertion을 추가해서, `cellStyles` entry semantic fields가 no-count branch에서도 동일하게 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b388 DONE` styles cellXfs no-count load preservation
  - 범위: base `styles.xml` fixture에서 `<cellXfs>`의 `count` attr만 제거한 load assertion을 추가해서, `cellXfs` vector와 representative apply flags가 no-count branch에서도 동일하게 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b389 DONE` styles tableStyles no-count load preservation
  - 범위: populated `tableStyles` fixture에서 `<tableStyles>`의 `count` attr만 제거한 load assertion을 추가해서, default styles와 table/pivot attr-map이 no-count branch에서도 동일하게 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b390 DONE` styles empty tableStyles no-count load preservation
  - 범위: base `styles.xml` fixture의 empty `<tableStyles>`에서 `count` attr을 제거한 load assertion을 추가해서, empty tableStyles container와 default style attrs가 no-count branch에서도 동일하게 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b391 DONE` styles optional-root dxfs no-count load preservation
  - 범위: `colors + dxfs + extLst + tableStyles` optional root container fixture에서 empty `<dxfs>`의 `count` attr을 제거한 load assertion을 추가해서, root child sequence와 empty dxfs summary가 no-count branch에서도 동일하게 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b392 DONE` styles optional-root tableStyles no-count load preservation
  - 범위: `colors + dxfs + extLst + tableStyles` optional root container fixture에서 empty `<tableStyles>`의 `count` attr을 제거한 load assertion을 추가해서, root child sequence와 default style attrs가 no-count branch에서도 동일하게 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b393 DONE` styles optional-root dxfs+tableStyles no-count load preservation
  - 범위: `colors + dxfs + extLst + tableStyles` optional root container fixture에서 empty `<dxfs>`와 empty `<tableStyles>`의 `count` attr을 함께 제거한 load assertion을 추가해서, dual no-count 조합도 typed summary에 동일하게 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b394 DONE` styles optional-root without-colors load preservation
  - 범위: `dxfs + extLst + tableStyles`만 남기고 optional root `colors` container를 생략한 load assertion을 추가해서, middle optional-root omission에서도 root child sequence와 presence booleans가 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b395 DONE` styles optional-root without-dxfs load preservation
  - 범위: `colors + extLst + tableStyles`만 남기고 optional root `dxfs` container를 생략한 load assertion을 추가해서, `has_dxfs` false-path와 surrounding root child sequence가 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b396 DONE` styles optional-root without-extLst load preservation
  - 범위: `colors + dxfs + tableStyles`만 남기고 optional root `extLst` container를 생략한 load assertion을 추가해서, `has_extension_list` false-path와 surrounding root child sequence가 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b397 DONE` theme optional-root extra+custom pair load preservation
  - 범위: `theme1.xml` fixture에 `<extraClrSchemeLst/>`와 `<custClrLst/>`를 함께 추가한 load assertion을 추가해서, theme optional root child pairwise presence가 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b398 DONE` theme optional-root extra+ext pair load preservation
  - 범위: `theme1.xml` fixture에 `<extraClrSchemeLst/>`와 `<extLst/>`를 함께 추가한 load assertion을 추가해서, theme optional root child pairwise presence가 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b399 DONE` theme optional-root custom+ext pair load preservation
  - 범위: `theme1.xml` fixture에 `<custClrLst/>`와 `<extLst/>`를 함께 추가한 load assertion을 추가해서, theme optional root child pairwise presence가 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b400 DONE` theme optional-root extra+custom pair without objectDefaults load preservation
  - 범위: `theme1.xml` fixture에서 `<objectDefaults/>`를 제거한 뒤 `<extraClrSchemeLst/> + <custClrLst/>` pairwise 조합의 load assertion을 추가해서, without-objectDefaults branch에서도 pairwise presence가 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b401 DONE` theme optional-root extra+ext pair without objectDefaults load preservation
  - 범위: `theme1.xml` fixture에서 `<objectDefaults/>`를 제거한 뒤 `<extraClrSchemeLst/> + <extLst/>` pairwise 조합의 load assertion을 추가해서, without-objectDefaults branch에서도 pairwise presence가 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b402 DONE` theme optional-root custom+ext pair without objectDefaults load preservation
  - 범위: `theme1.xml` fixture에서 `<objectDefaults/>`를 제거한 뒤 `<custClrLst/> + <extLst/>` pairwise 조합의 load assertion을 추가해서, without-objectDefaults branch에서도 pairwise presence가 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b403 DONE` styles optional-root without tableStyles/colors load preservation
  - 범위: `styles.xml` optional root fixture에서 `tableStyles`와 `colors`를 함께 생략한 load assertion을 추가해서, `dxfs + extLst` pairwise 조합의 root child sequence와 booleans가 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b404 DONE` styles optional-root without tableStyles/dxfs load preservation
  - 범위: `styles.xml` optional root fixture에서 `tableStyles`와 `dxfs`를 함께 생략한 load assertion을 추가해서, `colors + extLst` pairwise 조합의 root child sequence와 booleans가 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b405 DONE` styles optional-root without tableStyles/extLst load preservation
  - 범위: `styles.xml` optional root fixture에서 `tableStyles`와 `extLst`를 함께 생략한 load assertion을 추가해서, `colors + dxfs` pairwise 조합의 root child sequence와 booleans가 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b406 DONE` theme optional-root extra-only without objectDefaults load preservation
  - 범위: `theme1.xml` fixture에서 `<objectDefaults/>`를 제거한 뒤 `<extraClrSchemeLst/>` 하나만 남기는 load assertion을 추가해서, single optional root child도 without-objectDefaults branch에서 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b407 DONE` theme optional-root custom-only without objectDefaults load preservation
  - 범위: `theme1.xml` fixture에서 `<objectDefaults/>`를 제거한 뒤 `<custClrLst/>` 하나만 남기는 load assertion을 추가해서, single optional root child도 without-objectDefaults branch에서 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b408 DONE` theme optional-root ext-only without objectDefaults load preservation
  - 범위: `theme1.xml` fixture에서 `<objectDefaults/>`를 제거한 뒤 `<extLst/>` 하나만 남기는 load assertion을 추가해서, single optional root child도 without-objectDefaults branch에서 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b409 DONE` styles optional-root colors-only without tableStyles load preservation
  - 범위: `styles.xml` fixture에서 `<tableStyles>`를 제거한 뒤 `<colors>` 하나만 남기는 load assertion을 추가해서, single optional root container도 without-tableStyles branch에서 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b410 DONE` styles optional-root dxfs-only without tableStyles load preservation
  - 범위: `styles.xml` fixture에서 `<tableStyles>`를 제거한 뒤 `<dxfs>` 하나만 남기는 load assertion을 추가해서, single optional root container도 without-tableStyles branch에서 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b411 DONE` styles optional-root extLst-only without tableStyles load preservation
  - 범위: `styles.xml` fixture에서 `<tableStyles>`를 제거한 뒤 `<extLst>` 하나만 남기는 load assertion을 추가해서, single optional root container도 without-tableStyles branch에서 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b412 DONE` styles optional-root dxfs-only without tableStyles no-count load preservation
  - 범위: `styles.xml` fixture에서 `<tableStyles>`를 제거한 뒤 empty `<dxfs/>` 하나만 남기는 load assertion을 추가해서, single optional root container의 `has_dxfs_count_attr` false-path도 without-tableStyles branch에서 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b413 DONE` styles optional-root dxfs+ext without tableStyles no-count load preservation
  - 범위: `styles.xml` fixture에서 `<tableStyles>`를 제거한 뒤 `<dxfs/> + <extLst/>` 조합의 load assertion을 추가해서, pairwise without-tableStyles branch의 `has_dxfs_count_attr` false-path를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b414 DONE` styles optional-root colors+dxfs without tableStyles no-count load preservation
  - 범위: `styles.xml` fixture에서 `<tableStyles>`를 제거한 뒤 `<colors> + <dxfs/>` 조합의 load assertion을 추가해서, pairwise without-tableStyles branch의 `has_dxfs_count_attr` false-path를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b415 DONE` styles optional-root colors+dxfs+ext without tableStyles no-count load preservation
  - 범위: `styles.xml` fixture에서 `<tableStyles>`를 제거한 뒤 `<colors> + <dxfs/> + <extLst/>` 조합의 load assertion을 추가해서, all-optional without-tableStyles branch의 `has_dxfs_count_attr` false-path를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b416 DONE` styles optional-root without colors tableStyles no-count load preservation
  - 범위: `styles.xml` fixture에서 `without-colors` single-optional branch의 `<tableStyles count>`를 제거한 load assertion을 추가해서, `has_table_styles_count_attr` false-path도 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b417 DONE` styles optional-root without dxfs tableStyles no-count load preservation
  - 범위: `styles.xml` fixture에서 `without-dxfs` single-optional branch의 `<tableStyles count>`를 제거한 load assertion을 추가해서, `has_table_styles_count_attr` false-path도 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b418 DONE` styles optional-root without extLst tableStyles no-count load preservation
  - 범위: `styles.xml` fixture에서 `without-extLst` single-optional branch의 `<tableStyles count>`를 제거한 load assertion을 추가해서, `has_table_styles_count_attr` false-path도 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b419 DONE` styles optional-root without colors dxfs no-count load preservation
  - 범위: `styles.xml` fixture에서 `without-colors` single-optional branch의 `<dxfs count>`를 제거한 load assertion을 추가해서, `has_dxfs_count_attr` false-path도 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b420 DONE` styles optional-root without colors dxfs+tableStyles dual no-count load preservation
  - 범위: `styles.xml` fixture에서 `without-colors` single-optional branch의 `<dxfs count>`와 `<tableStyles count>`를 함께 제거한 load assertion을 추가해서, dual false-path 조합도 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b421 DONE` styles optional-root without extLst dxfs no-count load preservation
  - 범위: `styles.xml` fixture에서 `without-extLst` single-optional branch의 `<dxfs count>`를 제거한 load assertion을 추가해서, `has_dxfs_count_attr` false-path도 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b422 DONE` styles optional-root without extLst dxfs+tableStyles dual no-count load preservation
  - 범위: `styles.xml` fixture에서 `without-extLst` single-optional branch의 `<dxfs count>`와 `<tableStyles count>`를 함께 제거한 load assertion을 추가해서, dual false-path 조합도 typed summary에 그대로 보존되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b423 DONE` styles optional-root tableStyles addition drift rejection
  - 범위: `styles.xml`을 `without-tableStyles`로 load한 뒤 `<tableStyles/>`를 다시 추가하고 dirty save를 수행하는 회귀를 추가해서, absent optional-root container의 addition drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b424 DONE` styles optional-root tableStyles to extLst name drift rejection
  - 범위: existing `<tableStyles/>` root container를 `<extLst/>`로 바꾸는 dirty save 회귀를 추가해서, tableStyles root-child name drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b425 DONE` styles optional-root tableStyles to colors name drift rejection
  - 범위: existing `<tableStyles/>` root container를 `<colors/>`로 바꾸는 dirty save 회귀를 추가해서, tableStyles root-child name drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b426 DONE` styles optional-root tableStyles to dxfs name drift rejection
  - 범위: existing `<tableStyles/>` root container를 `<dxfs/>`로 바꾸는 dirty save 회귀를 추가해서, tableStyles root-child name drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b427 DONE` styles optional-root tableStyles order drift rejection
  - 범위: `<colors/> + <tableStyles/>` 조합을 load한 뒤 root child 순서를 뒤집는 dirty save 회귀를 추가해서, tableStyles root-child order drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b428 DONE` styles optional-root tableStyles removal drift rejection
  - 범위: existing `<tableStyles/>` root container를 제거한 뒤 dirty save를 수행하는 회귀를 추가해서, present optional-root container의 removal drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b429 DONE` styles optional-root colors removal drift rejection
  - 범위: existing `<colors/>` root container를 제거한 뒤 dirty save를 수행하는 회귀를 추가해서, present optional-root container의 removal drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b430 DONE` styles optional-root extLst removal drift rejection
  - 범위: existing `<extLst/>` root container를 제거한 뒤 dirty save를 수행하는 회귀를 추가해서, present optional-root container의 removal drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b431 DONE` styles optional-root dxfs removal drift rejection
  - 범위: existing `<dxfs/>` root container를 제거한 뒤 dirty save를 수행하는 회귀를 추가해서, present optional-root container의 removal drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b432 DONE` theme optional-root objectDefaults removal drift rejection
  - 범위: existing `<a:objectDefaults/>` root child를 제거한 뒤 dirty save를 수행하는 회귀를 추가해서, present optional theme child의 removal drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b433 DONE` theme optional-root extLst removal drift rejection
  - 범위: existing `<a:extLst/>` root child를 제거한 뒤 dirty save를 수행하는 회귀를 추가해서, present optional theme child의 removal drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b434 DONE` theme optional-root extraClrSchemeLst removal drift rejection
  - 범위: existing `<a:extraClrSchemeLst/>` root child를 제거한 뒤 dirty save를 수행하는 회귀를 추가해서, present optional theme child의 removal drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b435 DONE` theme optional-root custClrLst removal drift rejection
  - 범위: existing `<a:custClrLst/>` root child를 제거한 뒤 dirty save를 수행하는 회귀를 추가해서, present optional theme child의 removal drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b436 DONE` styles numFmts container removal drift rejection
  - 범위: existing `<numFmts/>` root container를 제거한 뒤 dirty save를 수행하는 회귀를 추가해서, present styles root container의 removal drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b437 DONE` styles numFmts container addition drift rejection
  - 범위: absent `numFmts` root container를 추가한 뒤 dirty save를 수행하는 회귀를 추가해서, absent styles root container의 addition drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b438 DONE` styles numFmts container name drift rejection
  - 범위: existing `<numFmts/>` root container를 다른 root child 이름으로 바꾸는 dirty save 회귀를 추가해서, numFmts root-child name drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b439 DONE` styles numFmts container order drift rejection
  - 범위: existing `<numFmts/>` root container의 root child 순서를 뒤집는 dirty save 회귀를 추가해서, numFmts root-child order drift를 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b440 DONE` theme optional-root duplicate objectDefaults load reject
  - 범위: `theme1.xml`에 duplicate `<a:objectDefaults/>`를 삽입한 load 회귀를 추가해서, optional root child duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b441 DONE` theme optional-root duplicate extraClrSchemeLst load reject
  - 범위: `theme1.xml`에 duplicate `<a:extraClrSchemeLst/>`를 삽입한 load 회귀를 추가해서, optional root child duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b442 DONE` theme optional-root duplicate custClrLst load reject
  - 범위: `theme1.xml`에 duplicate `<a:custClrLst/>`를 삽입한 load 회귀를 추가해서, optional root child duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b443 DONE` theme optional-root duplicate extLst load reject
  - 범위: `theme1.xml`에 duplicate `<a:extLst/>`를 삽입한 load 회귀를 추가해서, optional root child duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b444 DONE` styles duplicate numFmts container load reject
  - 범위: `styles.xml`에 duplicate `<numFmts/>` root container를 삽입한 load 회귀를 추가해서, root container duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b445 DONE` styles duplicate fonts container load reject
  - 범위: `styles.xml`에 duplicate `<fonts/>` root container를 삽입한 load 회귀를 추가해서, root container duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b446 DONE` styles duplicate fills container load reject
  - 범위: `styles.xml`에 duplicate `<fills/>` root container를 삽입한 load 회귀를 추가해서, root container duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b447 DONE` styles duplicate borders container load reject
  - 범위: `styles.xml`에 duplicate `<borders/>` root container를 삽입한 load 회귀를 추가해서, root container duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b448 DONE` styles duplicate cellStyleXfs container load reject
  - 범위: `styles.xml`에 duplicate `<cellStyleXfs/>` root container를 삽입한 load 회귀를 추가해서, root container duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b449 DONE` styles duplicate cellStyles container load reject
  - 범위: `styles.xml`에 duplicate `<cellStyles/>` root container를 삽입한 load 회귀를 추가해서, root container duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b450 DONE` styles duplicate tableStyles container load reject
  - 범위: `styles.xml`에 duplicate `<tableStyles/>` root container를 삽입한 load 회귀를 추가해서, root container duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b451 DONE` styles duplicate cellXfs container load reject
  - 범위: `styles.xml`에 duplicate `<cellXfs/>` root container를 삽입한 load 회귀를 추가해서, root container duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b452 DONE` styles duplicate colors container load reject
  - 범위: `styles.xml`에 duplicate `<colors/>` root container를 삽입한 load 회귀를 추가해서, root container duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b453 DONE` styles duplicate extLst container load reject
  - 범위: `styles.xml`에 duplicate `<extLst/>` root container를 삽입한 load 회귀를 추가해서, root container duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b454 DONE` styles duplicate dxfs container load reject
  - 범위: `styles.xml`에 duplicate `<dxfs/>` root container를 삽입한 load 회귀를 추가해서, root container duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b455 DONE` theme duplicate themeElements child load reject
  - 범위: `theme1.xml` root 아래 duplicate `<a:themeElements/>` branch를 삽입한 load 회귀를 추가해서, required root child duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b456 DONE` theme duplicate clrScheme child load reject
  - 범위: `<a:themeElements>` 안에 duplicate `<a:clrScheme/>`를 삽입한 load 회귀를 추가해서, required child duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b457 DONE` theme duplicate fontScheme child load reject
  - 범위: `<a:themeElements>` 안에 duplicate `<a:fontScheme/>`를 삽입한 load 회귀를 추가해서, required child duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b458 DONE` theme duplicate fmtScheme child load reject
  - 범위: `<a:themeElements>` 안에 duplicate `<a:fmtScheme/>`를 삽입한 load 회귀를 추가해서, required child duplicate parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b459 DONE` theme missing themeElements load reject
  - 범위: `theme1.xml`에서 `<a:themeElements/>` block을 제거한 load 회귀를 추가해서, required root child missing parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b460 DONE` theme missing clrScheme load reject
  - 범위: `<a:themeElements>` 안에서 `<a:clrScheme/>`를 제거한 load 회귀를 추가해서, required child missing parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b461 DONE` theme missing fontScheme load reject
  - 범위: `<a:themeElements>` 안에서 `<a:fontScheme/>`를 제거한 load 회귀를 추가해서, required child missing parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b462 DONE` theme missing fmtScheme load reject
  - 범위: `<a:themeElements>` 안에서 `<a:fmtScheme/>`를 제거한 load 회귀를 추가해서, required child missing parser guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b463 DONE` styles missing fonts container load reject
  - 범위: `styles.xml`에서 required `<fonts/>` root container를 제거한 load 회귀를 추가해서, `cellStyleXf`의 `fontId` range guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b464 DONE` styles missing fills container load reject
  - 범위: `styles.xml`에서 required `<fills/>` root container를 제거한 load 회귀를 추가해서, `cellStyleXf`의 `fillId` range guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b465 DONE` styles missing borders container load reject
  - 범위: `styles.xml`에서 required `<borders/>` root container를 제거한 load 회귀를 추가해서, `cellStyleXf`의 `borderId` range guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b466 DONE` styles missing cellStyleXfs container load reject
  - 범위: `styles.xml`에서 required `<cellStyleXfs/>` root container를 제거한 load 회귀를 추가해서, `cellStyle`의 `xfId` range guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b467 DONE` styles missing cellXfs container load reject
  - 범위: `styles.xml`에서 required `<cellXfs/>` root container를 제거한 load 회귀를 추가해서, worksheet cell `style id` range guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b468 DONE` theme wrong-root load reject
  - 범위: `theme1.xml` root를 `<a:notTheme>`로 바꾼 load 회귀를 추가해서, theme parser의 root-name guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b469 DONE` theme empty-part load reject
  - 범위: empty `theme1.xml` part를 로드하는 회귀를 추가해서, theme parser의 EOF-empty guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b470 DONE` styles wrong-root load reject
  - 범위: `styles.xml` root를 `<notStyleSheet>`로 바꾼 load 회귀를 추가해서, styles parser의 root-name guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b471 DONE` styles empty-part load reject
  - 범위: empty `styles.xml` part를 로드하는 회귀를 추가해서, styles parser의 EOF-empty guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b472 DONE` styles alignment outside xf load reject
  - 범위: `<alignment>`가 `<xf>` 밖에 나타나는 malformed `styles.xml` load 회귀를 추가해서, parser의 parent-boundary guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b473 DONE` styles protection outside xf load reject
  - 범위: `<protection>`이 `<xf>` 밖에 나타나는 malformed `styles.xml` load 회귀를 추가해서, parser의 parent-boundary guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b474 DONE` styles duplicate cellStyle name load reject
  - 범위: duplicate `cellStyle name`을 가진 malformed `styles.xml` load 회귀를 추가해서, stylesheet validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b475 DONE` styles font child outside font load reject
  - 범위: font direct child가 `<font>` 밖에 나타나는 malformed `styles.xml` load 회귀를 추가해서, parser의 parent-boundary guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b476 DONE` styles fill child outside fill load reject
  - 범위: fill direct child가 `<fill>` 밖에 나타나는 malformed `styles.xml` load 회귀를 추가해서, parser의 parent-boundary guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b477 DONE` styles border child outside border load reject
  - 범위: border direct child가 `<border>` 밖에 나타나는 malformed `styles.xml` load 회귀를 추가해서, parser의 parent-boundary guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b478 DONE` styles dxf child outside dxf load reject
  - 범위: dxf direct child가 `<dxf>` 밖에 나타나는 malformed `styles.xml` load 회귀를 추가해서, parser의 parent-boundary guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b479 DONE` styles cellStyle missing name load reject
  - 범위: `styles.xml`의 `<cellStyle>`에서 required `name` attr를 제거한 load 회귀를 추가해서, parser의 required-attr guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b480 DONE` styles cellStyle empty name load reject
  - 범위: `styles.xml`의 `<cellStyle name="">` empty-name load 회귀를 추가해서, parser의 non-empty-name guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b481 DONE` styles cellStyle missing xfId load reject
  - 범위: `styles.xml`의 `<cellStyle>`에서 required `xfId` attr를 제거한 load 회귀를 추가해서, parser의 required-attr guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b482 DONE` styles duplicate cellStyle builtinId load reject
  - 범위: duplicate `cellStyle builtinId`를 가진 malformed `styles.xml` load 회귀를 추가해서, stylesheet validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b483 DONE` styles customBuiltin cellStyle without builtinId load reject
  - 범위: `customBuiltin="1"`인데 `builtinId`가 없는 malformed `styles.xml` load 회귀를 추가해서, stylesheet validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b484 DONE` styles empty defaultTableStyle load reject
  - 범위: `styles.xml <tableStyles defaultTableStyle="">` empty-default load 회귀를 추가해서, parser의 non-empty-default guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b485 DONE` styles empty defaultPivotStyle load reject
  - 범위: `styles.xml <tableStyles defaultPivotStyle="">` empty-default load 회귀를 추가해서, parser의 non-empty-default guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b486 DONE` styles tableStyle missing name load reject
  - 범위: `styles.xml`의 `<tableStyle>`에서 required `name` attr를 제거한 load 회귀를 추가해서, parser의 required-attr guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b487 DONE` styles tableStyle empty name load reject
  - 범위: `styles.xml <tableStyle name="">` empty-name load 회귀를 추가해서, parser의 non-empty-name guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b488 DONE` styles duplicate tableStyle name load reject
  - 범위: duplicate `tableStyle name`을 가진 malformed `styles.xml` load 회귀를 추가해서, stylesheet validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b489 DONE` styles cellStyle xfId range load reject
  - 범위: `styles.xml`의 `cellStyle xfId`가 `cellStyleXfs` 범위를 벗어나는 load 회귀를 추가해서, stylesheet validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b490 DONE` styles duplicate indexedColors child load reject
  - 범위: duplicate `<indexedColors/>` child를 가진 malformed `styles.xml` load 회귀를 추가해서, colors child duplicate guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b491 DONE` styles duplicate mruColors child load reject
  - 범위: duplicate `<mruColors/>` child를 가진 malformed `styles.xml` load 회귀를 추가해서, colors child duplicate guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b492 DONE` styles duplicate custom numFmtId load reject
  - 범위: duplicate custom `numFmtId`를 가진 malformed root `<numFmts>` load 회귀를 추가해서, stylesheet validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b493 DONE` styles custom numFmt missing id load reject
  - 범위: root `<numFmt>`에서 required `numFmtId` attr를 제거한 load 회귀를 추가해서, shared `parse_num_fmt` required-attr guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b494 DONE` styles custom numFmt missing formatCode load reject
  - 범위: root `<numFmt>`에서 required `formatCode` attr를 제거한 load 회귀를 추가해서, shared `parse_num_fmt` required-attr guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b495 DONE` styles custom numFmt empty formatCode load reject
  - 범위: root `<numFmt formatCode="">` empty-format load 회귀를 추가해서, shared `parse_num_fmt` non-empty guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b496 DONE` styles custom numFmt non-numeric id load reject
  - 범위: root `<numFmt numFmtId="abc">` malformed-id load 회귀를 추가해서, shared `parse_num_fmt` numeric parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b497 DONE` styles dxf numFmt missing id load reject
  - 범위: `dxfs > dxf > numFmt`에서 required `numFmtId` attr를 제거한 load 회귀를 추가해서, shared `parse_num_fmt` required-attr guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b498 DONE` styles dxf numFmt missing formatCode load reject
  - 범위: `dxfs > dxf > numFmt`에서 required `formatCode` attr를 제거한 load 회귀를 추가해서, shared `parse_num_fmt` required-attr guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b499 DONE` styles dxf numFmt empty formatCode load reject
  - 범위: `dxfs > dxf > numFmt formatCode=""` empty-format load 회귀를 추가해서, shared `parse_num_fmt` non-empty guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b500 DONE` styles dxf numFmt non-numeric id load reject
  - 범위: `dxfs > dxf > numFmt numFmtId="abc"` malformed-id load 회귀를 추가해서, shared `parse_num_fmt` numeric parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b501 DONE` styles second custom numFmt missing id load reject
  - 범위: multi-entry root `<numFmts>`에서 second `<numFmt>`의 required `numFmtId` attr를 제거한 load 회귀를 추가해서, later-sibling `parse_num_fmt` required-attr guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b502 DONE` styles second custom numFmt missing formatCode load reject
  - 범위: multi-entry root `<numFmts>`에서 second `<numFmt>`의 required `formatCode` attr를 제거한 load 회귀를 추가해서, later-sibling `parse_num_fmt` required-attr guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b503 DONE` styles second custom numFmt empty formatCode load reject
  - 범위: multi-entry root `<numFmts>`에서 second `<numFmt formatCode="">` empty-format load 회귀를 추가해서, later-sibling `parse_num_fmt` non-empty guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b504 DONE` styles second custom numFmt non-numeric id load reject
  - 범위: multi-entry root `<numFmts>`에서 second `<numFmt numFmtId="abc">` malformed-id load 회귀를 추가해서, later-sibling `parse_num_fmt` numeric parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b505 DONE` styles duplicate cellXf alignment child load reject
  - 범위: `cellXfs > xf` 아래 duplicate `<alignment/>` child를 가진 malformed `styles.xml` load 회귀를 추가해서, xf duplicate-child guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b506 DONE` styles duplicate cellStyleXf alignment child load reject
  - 범위: `cellStyleXfs > xf` 아래 duplicate `<alignment/>` child를 가진 malformed `styles.xml` load 회귀를 추가해서, xf duplicate-child guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b507 DONE` styles duplicate cellXf protection child load reject
  - 범위: `cellXfs > xf` 아래 duplicate `<protection/>` child를 가진 malformed `styles.xml` load 회귀를 추가해서, xf duplicate-child guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b508 DONE` styles duplicate cellStyleXf protection child load reject
  - 범위: `cellStyleXfs > xf` 아래 duplicate `<protection/>` child를 가진 malformed `styles.xml` load 회귀를 추가해서, xf duplicate-child guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b509 DONE` styles non-numeric numFmts count load reject
  - 범위: root `<numFmts count="abc">` malformed-count load 회귀를 추가해서, count parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b510 DONE` styles non-numeric fonts count load reject
  - 범위: root `<fonts count="abc">` malformed-count load 회귀를 추가해서, count parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b511 DONE` styles non-numeric fills count load reject
  - 범위: root `<fills count="abc">` malformed-count load 회귀를 추가해서, count parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b512 DONE` styles non-numeric borders count load reject
  - 범위: root `<borders count="abc">` malformed-count load 회귀를 추가해서, count parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b513 DONE` styles non-numeric cellStyleXfs count load reject
  - 범위: root `<cellStyleXfs count="abc">` malformed-count load 회귀를 추가해서, count parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b514 DONE` styles non-numeric cellStyles count load reject
  - 범위: root `<cellStyles count="abc">` malformed-count load 회귀를 추가해서, count parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b515 DONE` styles non-numeric tableStyles count load reject
  - 범위: root `<tableStyles count="abc">` malformed-count load 회귀를 추가해서, count parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b516 DONE` styles non-numeric cellXfs count load reject
  - 범위: root `<cellXfs count="abc">` malformed-count load 회귀를 추가해서, count parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b517 DONE` styles non-numeric dxfs count load reject
  - 범위: root `<dxfs count="abc">` malformed-count load 회귀를 추가해서, count parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b518 DONE` styles first custom numFmt missing id load reject
  - 범위: multi-entry root `<numFmts>`에서 first `<numFmt>`의 required `numFmtId` attr를 제거한 load 회귀를 추가해서, leading-sibling `parse_num_fmt` required-attr guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b519 DONE` styles first custom numFmt missing formatCode load reject
  - 범위: multi-entry root `<numFmts>`에서 first `<numFmt>`의 required `formatCode` attr를 제거한 load 회귀를 추가해서, leading-sibling `parse_num_fmt` required-attr guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b520 DONE` styles first custom numFmt empty formatCode load reject
  - 범위: multi-entry root `<numFmts>`에서 first `<numFmt formatCode="">` empty-format load 회귀를 추가해서, leading-sibling `parse_num_fmt` non-empty guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b521 DONE` styles first custom numFmt non-numeric id load reject
  - 범위: multi-entry root `<numFmts>`에서 first `<numFmt numFmtId="abc">` malformed-id load 회귀를 추가해서, leading-sibling `parse_num_fmt` numeric parse guard를 `Parse`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b522 DONE` styles mismatched numFmts count load reject
  - 범위: root `<numFmts count>`가 actual entry 수와 어긋나는 load 회귀를 추가해서, count validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b523 DONE` styles mismatched fonts count load reject
  - 범위: root `<fonts count>`가 actual entry 수와 어긋나는 load 회귀를 추가해서, count validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b524 DONE` styles mismatched fills count load reject
  - 범위: root `<fills count>`가 actual entry 수와 어긋나는 load 회귀를 추가해서, count validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b525 DONE` styles mismatched borders count load reject
  - 범위: root `<borders count>`가 actual entry 수와 어긋나는 load 회귀를 추가해서, count validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b526 DONE` styles mismatched cellStyleXfs count load reject
  - 범위: root `<cellStyleXfs count>`가 actual entry 수와 어긋나는 load 회귀를 추가해서, count validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b527 DONE` styles mismatched cellStyles count load reject
  - 범위: root `<cellStyles count>`가 actual entry 수와 어긋나는 load 회귀를 추가해서, count validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b528 DONE` styles mismatched tableStyles count load reject
  - 범위: root `<tableStyles count>`가 actual entry 수와 어긋나는 load 회귀를 추가해서, count validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b529 DONE` styles mismatched cellXfs count load reject
  - 범위: root `<cellXfs count>`가 actual entry 수와 어긋나는 load 회귀를 추가해서, count validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b530 DONE` styles mismatched dxfs count load reject
  - 범위: root `<dxfs count>`가 actual entry 수와 어긋나는 load 회귀를 추가해서, count validation guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b531 DONE` styles cellStyleXf undefined custom numFmt load reject
  - 범위: `cellStyleXf`가 matching `<numFmts>` entry 없이 custom `numFmtId`를 참조하는 load 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b532 DONE` styles cellStyleXf out-of-range fillId load reject
  - 범위: `cellStyleXf fillId`가 `fills` 범위를 벗어나는 load 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b533 DONE` styles cellXf undefined custom numFmt load reject
  - 범위: `cellXf`가 matching `<numFmts>` entry 없이 custom `numFmtId`를 참조하는 load 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b534 DONE` styles cellXf out-of-range fillId load reject
  - 범위: `cellXf fillId`가 `fills` 범위를 벗어나는 load 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b535 DONE` styles cellXf out-of-range xfId load reject
  - 범위: `cellXf xfId`가 `cellStyleXfs` 범위를 벗어나는 load 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b536 DONE` styles cellStyleXf out-of-range fontId load reject
  - 범위: `cellStyleXf fontId`가 `fonts` 범위를 벗어나는 load 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b537 DONE` styles cellStyleXf out-of-range borderId load reject
  - 범위: `cellStyleXf borderId`가 `borders` 범위를 벗어나는 load 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b538 DONE` styles cellXf out-of-range fontId load reject
  - 범위: `cellXf fontId`가 `fonts` 범위를 벗어나는 load 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b539 DONE` styles cellXf out-of-range borderId load reject
  - 범위: `cellXf borderId`가 `borders` 범위를 벗어나는 load 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b540 DONE` styles save reject broken cellStyleXf font reference
  - 범위: dirty `styles.xml`의 `cellStyleXf fontId`가 `fonts` 범위를 벗어나는 save 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b541 DONE` styles save reject broken cellStyleXf border reference
  - 범위: dirty `styles.xml`의 `cellStyleXf borderId`가 `borders` 범위를 벗어나는 save 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b542 DONE` styles save reject broken cellXf font reference
  - 범위: dirty `styles.xml`의 `cellXf fontId`가 `fonts` 범위를 벗어나는 save 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b543 DONE` styles save reject broken cellXf border reference
  - 범위: dirty `styles.xml`의 `cellXf borderId`가 `borders` 범위를 벗어나는 save 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b544 DONE` styles save reject broken cellXf style reference
  - 범위: dirty `styles.xml`의 `cellXf xfId`가 `cellStyleXfs` 범위를 벗어나는 save 회귀를 추가해서, direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b545 DONE` styles save reject cellXf xfId attr removal
  - 범위: dirty `styles.xml`에서 tracked `cellXf xfId` attr를 제거한 save 회귀를 추가해서, optional attr removal이 typed styles summary drift로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b546 DONE` styles save reject removed fonts container
  - 범위: dirty `styles.xml`에서 required `<fonts>` container를 제거한 save 회귀를 추가해서, `cellStyleXf fontId` direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b547 DONE` styles save reject removed fills container
  - 범위: dirty `styles.xml`에서 required `<fills>` container를 제거한 save 회귀를 추가해서, `cellStyleXf fillId` direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b548 DONE` styles save reject removed borders container
  - 범위: dirty `styles.xml`에서 required `<borders>` container를 제거한 save 회귀를 추가해서, `cellStyleXf borderId` direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b549 DONE` styles save reject removed cellStyleXfs container
  - 범위: dirty `styles.xml`에서 required `<cellStyleXfs>` container를 제거한 save 회귀를 추가해서, `cellXf xfId` direct reference guard를 `InvalidState`로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b550 DONE` styles save reject removed cellXfs container
  - 범위: dirty `styles.xml`에서 required `<cellXfs>` container를 제거한 save 회귀를 추가해서, referenced cellXf drop이 typed styles summary drift로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b551 DONE` theme fmtScheme effect added great-grandchild load coverage
  - 범위: `effectStyleLst > effectStyle > effectLst` 아래 duplicate `outerShdw` sibling을 가진 theme load 회귀를 추가해서, deep sequence/attr-map 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b552 DONE` theme fmtScheme effect added great-great-grandchild load coverage
  - 범위: `effectStyleLst > effectStyle > effectLst > outerShdw` 아래 added color sibling을 가진 theme load 회귀를 추가해서, deep sequence/attr-map 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b553 DONE` theme fmtScheme bgFill added great-grandchild load coverage
  - 범위: `bgFillStyleLst > gradFill > gsLst` 아래 duplicate `gs` sibling을 가진 theme load 회귀를 추가해서, deep sequence/attr-map 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b554 DONE` theme fmtScheme bgFill added great-great-grandchild load coverage
  - 범위: `bgFillStyleLst > gradFill > gsLst > gs` 아래 added color sibling을 가진 theme load 회귀를 추가해서, deep sequence/attr-map 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b555 DONE` theme clrScheme added child load coverage
  - 범위: `clrScheme` 아래 duplicate terminal color child를 가진 theme load 회귀를 추가해서, child sequence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b556 DONE` theme clrScheme added nested child load coverage
  - 범위: `clrScheme` child 아래 duplicate color-value child를 가진 theme load 회귀를 추가해서, nested sequence/attr-map 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b557 DONE` theme fontScheme added child load coverage
  - 범위: `fontScheme` 아래 duplicate `major/minorFont` sibling을 가진 theme load 회귀를 추가해서, child sequence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b558 DONE` theme fontScheme added nested child load coverage
  - 범위: `fontScheme` child 아래 duplicate nested font child를 가진 theme load 회귀를 추가해서, nested sequence/attr-map 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b559 DONE` theme fmtScheme added child load coverage
  - 범위: `fmtScheme` 아래 duplicate direct child를 가진 theme load 회귀를 추가해서, child sequence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b560 DONE` theme fmtScheme added nested child load coverage
  - 범위: `fmtScheme` direct child 아래 duplicate nested child를 가진 theme load 회귀를 추가해서, nested sequence/attr-map 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b561 DONE` theme fmtScheme fill added grandchild load coverage
  - 범위: `fillStyleLst` 아래 second `solidFill` sibling이 추가된 theme load 회귀를 추가해서, grandchild sequence/attr-map과 trailing empty descendant vectors 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b562 DONE` styles fill added child load coverage
  - 범위: second `fill` entry 아래 duplicate `patternFill` child를 가진 styles load 회귀를 추가해서, child sequence/attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b563 DONE` styles fill added nested child load coverage
  - 범위: `patternFill` 아래 duplicate nested `bgColor` child를 가진 styles load 회귀를 추가해서, nested sequence/attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b564 DONE` styles font added child load coverage
  - 범위: `font` 아래 trailing `family` child가 추가된 styles load 회귀를 추가해서, child sequence/attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b565 DONE` styles border added child load coverage
  - 범위: `border` 아래 trailing `diagonal` child가 추가된 styles load 회귀를 추가해서, child sequence/attr-map과 empty nested vectors 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b566 DONE` styles border added nested child load coverage
  - 범위: `left` border 아래 duplicate `color` nested child를 가진 styles load 회귀를 추가해서, nested sequence/attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b567 DONE` styles dxf added child load coverage
  - 범위: `dxf` 아래 trailing `font` child가 추가된 styles load 회귀를 추가해서, child sequence/attr-map과 empty nested vectors 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b568 DONE` styles dxf added nested child load coverage
  - 범위: `dxf > font` 아래 trailing `name` nested child가 추가된 styles load 회귀를 추가해서, nested sequence/attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b569 DONE` styles numFmts added container exact load mirror
  - 범위: base styles에서 `<numFmts>` container를 새로 삽입하는 exact mutation load 회귀를 추가해서, root child order와 custom numFmt id/code 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b570 DONE` styles tableStyle added table attr exact load mirror
  - 범위: `tableStyleMedium2` entry에 trailing `table="1"` attr을 추가하는 exact mutation load 회귀를 추가해서, style attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b571 DONE` styles cellStyle iLevel exact load mirror
  - 범위: base styles의 `cellStyle`에 trailing `iLevel="1"` attr을 추가하는 exact mutation load 회귀를 추가해서, cellStyle attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b572 DONE` styles font same-name duplicate child load coverage
  - 범위: `font` 아래 duplicate `name` child를 가진 styles load 회귀를 추가해서, same-name child sequence/attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b573 DONE` styles border same-name duplicate child load coverage
  - 범위: `border` 아래 duplicate `right` child를 가진 styles load 회귀를 추가해서, same-name child sequence/attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b574 DONE` styles dxf same-name duplicate child load coverage
  - 범위: `dxf` 아래 duplicate `numFmt` child를 가진 styles load 회귀를 추가해서, same-name child sequence/attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b575 DONE` styles dxf same-name duplicate nested child load coverage
  - 범위: `dxf > font` 아래 duplicate `color` nested child를 가진 styles load 회귀를 추가해서, same-name nested child sequence/attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b576 DONE` styles custom numFmt order exact load mirror
  - 범위: two-entry custom `numFmt` 순서를 뒤집는 exact mutation load 회귀를 추가해서, `custom_num_fmt_ids_in_order` 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b577 DONE` styles tableStyle order exact load mirror
  - 범위: two-entry `tableStyle` 순서를 뒤집는 exact mutation load 회귀를 추가해서, `style_names`와 attr-map order 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b578 DONE` styles dxf child order exact load mirror
  - 범위: `dxf` direct child 순서를 뒤집는 exact mutation load 회귀를 추가해서, child sequence와 nested attr-map order 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b579 DONE` styles dxf nested child order exact load mirror
  - 범위: `dxf > font` nested child 순서를 뒤집는 exact mutation load 회귀를 추가해서, nested sequence/attr-map order 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b580 DONE` theme fill transform order exact load mirror
  - 범위: `fmtScheme fill color` transform 순서를 뒤집는 exact mutation load 회귀를 추가해서, great-grandchild transform sequence/attr-map order 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b581 DONE` theme effect great-grandchild order exact load mirror
  - 범위: duplicate `outerShdw` sibling 순서를 뒤집는 exact mutation load 회귀를 추가해서, effect great-grandchild sequence/attr-map order 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b582 DONE` theme effect great-great-grandchild order exact load mirror
  - 범위: `outerShdw` color child 순서를 뒤집는 exact mutation load 회귀를 추가해서, effect great-great-grandchild sequence/attr-map order 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b583 DONE` theme bgFill great-grandchild order exact load mirror
  - 범위: duplicate `gs` sibling 순서를 뒤집는 exact mutation load 회귀를 추가해서, bgFill great-grandchild sequence/attr-map order 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b584 DONE` theme bgFill great-great-grandchild order exact load mirror
  - 범위: `gs` color child 순서를 뒤집는 exact mutation load 회귀를 추가해서, bgFill great-great-grandchild sequence/attr-map order 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b585 DONE` styles numFmts container order exact load mirror
  - 범위: single-entry `numFmts` container를 `fonts` 뒤로 옮기는 exact mutation load 회귀를 추가해서, root child sequence와 custom numFmt summary 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b586 DONE` styles tableStyles-colors root order exact load mirror
  - 범위: `tableStyles`를 `colors` 앞에 두는 exact mutation load 회귀를 추가해서, root child sequence와 colors child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b587 DONE` styles tableStyles-extensionList root order exact load mirror
  - 범위: `tableStyles`를 `extLst` 앞에 두는 exact mutation load 회귀를 추가해서, root child sequence와 extension-list presence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b588 DONE` styles tableStyles-dxfs root order exact load mirror
  - 범위: `tableStyles`를 `dxfs` 앞에 두는 exact mutation load 회귀를 추가해서, root child sequence와 dxfs empty-container summary 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b589 DONE` styles colors child order exact load mirror
  - 범위: `colors` 아래 `indexedColors/mruColors` 순서를 뒤집는 exact mutation load 회귀를 추가해서, child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b590 DONE` theme custom theme-name positive-load mirror
  - 범위: root `<a:theme>`의 `name` 값을 `Custom Theme`로 바꾸는 positive-load 회귀를 추가해서, non-default theme name 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b591 DONE` theme custom color-scheme-name positive-load mirror
  - 범위: `<a:clrScheme name>` 값을 `Custom`으로 바꾸는 positive-load 회귀를 추가해서, non-default color scheme name 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b592 DONE` theme custom font-scheme-name positive-load mirror
  - 범위: `<a:fontScheme name>` 값을 `Custom`으로 바꾸는 positive-load 회귀를 추가해서, non-default font scheme name 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b593 DONE` theme custom format-scheme-name positive-load mirror
  - 범위: `<a:fmtScheme name>` 값을 `Custom`으로 바꾸는 positive-load 회귀를 추가해서, non-default format scheme name 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b594 DONE` theme root child order exact load mirror
  - 범위: `themeElements/objectDefaults` 순서를 뒤집는 exact mutation load 회귀를 추가해서, root child sequence와 themeElements child sequence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b595 DONE` themeElements child order exact load mirror
  - 범위: `clrScheme/fontScheme/fmtScheme` 순서를 바꾸는 exact mutation load 회귀를 추가해서, themeElements child sequence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b596 DONE` theme clrScheme child order exact load mirror
  - 범위: `clrScheme`의 leading child 순서를 뒤집는 exact mutation load 회귀를 추가해서, color-scheme child sequence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b597 DONE` theme fontScheme child order exact load mirror
  - 범위: `fontScheme`의 `majorFont/minorFont` 순서를 뒤집는 exact mutation load 회귀를 추가해서, font-scheme child sequence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b598 DONE` theme fmtScheme child order exact load mirror
  - 범위: `fmtScheme`의 leading child 순서를 뒤집는 exact mutation load 회귀를 추가해서, format-scheme child sequence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b599 DONE` theme extLst root order exact load mirror
  - 범위: `extLst`를 `objectDefaults` 앞에 두는 exact mutation load 회귀를 추가해서, root child sequence와 optional-root presence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b600 DONE` theme extraClrSchemeLst root order exact load mirror
  - 범위: `extraClrSchemeLst`를 `objectDefaults` 앞에 두는 exact mutation load 회귀를 추가해서, root child sequence와 optional-root presence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b601 DONE` theme custClrLst root order exact load mirror
  - 범위: `custClrLst`를 `objectDefaults` 앞에 두는 exact mutation load 회귀를 추가해서, root child sequence와 optional-root presence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b602 DONE` styles custom defaultTableStyle positive-load mirror
  - 범위: `tableStyles@defaultTableStyle` 값을 `TableStyleLight1`로 바꾸는 positive-load 회귀를 추가해서, non-default defaultTableStyle과 existing tableStyle attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b603 DONE` styles custom defaultPivotStyle positive-load mirror
  - 범위: `tableStyles@defaultPivotStyle` 값을 `PivotStyleLight16`로 바꾸는 positive-load 회귀를 추가해서, non-default defaultPivotStyle과 existing tableStyle attr-map 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b604 DONE` styles colors indexed-only positive-load mirror
  - 범위: `colors`에서 `mruColors`를 제거한 positive-load 회귀를 추가해서, indexed-only child set 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b605 DONE` styles colors mru-only positive-load mirror
  - 범위: `colors`에서 `indexedColors`를 제거한 positive-load 회귀를 추가해서, mru-only child set 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b606 DONE` styles all-optional root reorder exact load mirror
  - 범위: `tableStyles`를 `colors/dxfs/extLst` 앞에 두는 exact mutation load 회귀를 추가해서, all-optional root child sequence와 presence booleans 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b607 DONE` styles all-optional root reorder without dxfs count attr
  - 범위: `dxfs@count`가 없는 all-optional fixture에서 `tableStyles`를 앞에 두는 exact mutation load 회귀를 추가해서, root child sequence와 dxfs count-attr false-path 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b608 DONE` styles all-optional root reorder without tableStyles count attr
  - 범위: `tableStyles@count`가 없는 all-optional fixture에서 `tableStyles`를 앞에 두는 exact mutation load 회귀를 추가해서, root child sequence와 tableStyles count-attr false-path 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b609 DONE` styles all-optional root reorder without dxfs and tableStyles count attrs
  - 범위: `dxfs@count`와 `tableStyles@count`가 모두 없는 all-optional fixture에서 `tableStyles`를 앞에 두는 exact mutation load 회귀를 추가해서, dual false-path 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b610 DONE` styles tableStyles-to-extLst positive-load mirror
  - 범위: `tableStyles` container를 `extLst`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 root child sequence와 presence booleans 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b611 DONE` styles tableStyles-to-colors positive-load mirror
  - 범위: `tableStyles` container를 `colors`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 colors empty-container summary 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b612 DONE` styles tableStyles-to-dxfs positive-load mirror
  - 범위: `tableStyles` container를 `dxfs`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 dxfs empty-container summary 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b613 DONE` styles colors-to-extLst positive-load mirror
  - 범위: `colors` container를 `extLst`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 root child sequence와 optional-root presence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b614 DONE` styles colors-to-dxfs positive-load mirror
  - 범위: `colors` container를 `dxfs`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 dxfs empty-container summary와 root child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b615 DONE` styles extLst-to-colors positive-load mirror
  - 범위: `extLst` container를 `colors`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 colors empty-container summary와 root child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b616 DONE` styles extLst-to-dxfs positive-load mirror
  - 범위: `extLst` container를 `dxfs`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 dxfs empty-container summary와 root child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b617 DONE` styles dxfs-to-extLst positive-load mirror
  - 범위: populated `dxfs` container를 `extLst`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 optional-root presence와 root child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b618 DONE` styles dxfs-to-colors positive-load mirror
  - 범위: populated `dxfs` container를 `colors`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 colors empty-container summary와 root child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b619 DONE` styles colors-to-tableStyles positive-load mirror without target present
  - 범위: `tableStyles`가 없는 colors-only optional-root fixture에서 `colors` container를 `tableStyles`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 tableStyles default attrs와 root child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b620 DONE` styles dxfs-to-tableStyles positive-load mirror without target present
  - 범위: `tableStyles`가 없는 dxfs-only optional-root fixture에서 `dxfs` container를 `tableStyles`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 tableStyles default attrs와 root child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b621 DONE` styles extLst-to-tableStyles positive-load mirror without target present
  - 범위: `tableStyles`가 없는 extLst-only optional-root fixture에서 `extLst` container를 `tableStyles`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 tableStyles default attrs와 root child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b622 DONE` styles extLst-to-dxfs positive-load mirror with colors and tableStyles present
  - 범위: `colors + extLst + tableStyles` optional-root fixture에서 `extLst` container를 `dxfs`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 dxfs empty-container summary와 root child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b623 DONE` styles dxfs-to-extLst positive-load mirror with colors and tableStyles present
  - 범위: `colors + dxfs + tableStyles` optional-root fixture에서 `dxfs` container를 `extLst`로 치환하는 positive-load 회귀를 추가해서, valid container rename 시 optional-root presence와 root child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b624 DONE` theme fontScheme nested child reorder exact load mirror
  - 범위: `majorFont` nested child 순서를 `latin -> font`에서 `font -> latin`으로 바꾸는 positive-load 회귀를 추가해서, `font_scheme_child_nested_names`와 attr-map order 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b625 DONE` styles extLst-to-dxfs no-count positive-load mirror with colors and tableStyles present
  - 범위: `colors + extLst + tableStyles` optional-root fixture에서 `extLst`를 `<dxfs/>`로 치환하는 positive-load 회귀를 추가해서, dxfs count-attr false-path와 root child sequence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b626 DONE` styles dxfs-to-extLst no-count positive-load mirror with colors and tableStyles present
  - 범위: `colors + <dxfs/> + tableStyles` optional-root fixture에서 `dxfs`를 `extLst`로 치환하는 positive-load 회귀를 추가해서, dxfs count-attr false-path 제거와 optional-root presence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b627 DONE` styles extLst-to-dxfs no-count positive-load mirror with colors and tableStyles present and tableStyles count attr absent
  - 범위: `colors + extLst + tableStyles` optional-root fixture에서 `tableStyles@count`가 없는 branch에 `extLst -> <dxfs/>` positive-load 회귀를 추가해서, dual false-path 중 dxfs count-attr false-path와 tableStyles count-attr false-path 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b628 DONE` styles dxfs-to-extLst no-count positive-load mirror with colors and tableStyles present and tableStyles count attr absent
  - 범위: `colors + <dxfs/> + tableStyles` optional-root fixture에서 `tableStyles@count`가 없는 branch에 `dxfs -> extLst` positive-load 회귀를 추가해서, tableStyles count-attr false-path와 optional-root presence 보존을 typed styles summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b629 DONE` theme fontScheme nested child name exact load mirror
  - 범위: `fontScheme` nested child의 `font -> ea` name drift exact mutation load 회귀를 추가해서, `font_scheme_child_nested_names`와 attr-map 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b630 DONE` theme fontScheme latin typeface attr-removal exact load mirror
  - 범위: `fontScheme` nested `latin@typeface` 제거 exact mutation load 회귀를 추가해서, majorFont latin attr-map empty case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b631 DONE` theme fontScheme font typeface attr-removal exact load mirror
  - 범위: `fontScheme` nested `font@typeface` 제거 exact mutation load 회귀를 추가해서, script-only attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b632 DONE` theme fontScheme font script attr-removal exact load mirror
  - 범위: `fontScheme` nested `font@script` 제거 exact mutation load 회귀를 추가해서, typeface-only attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b633 DONE` theme fontScheme majorFont child-removal exact load mirror
  - 범위: `majorFont`에서 nested `font` child를 제거하는 exact mutation load 회귀를 추가해서, one-sided nested child set 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b634 DONE` theme fontScheme child name exact load mirror
  - 범위: `fontScheme` immediate child의 `minorFont -> minorFontAlt` name drift exact mutation load 회귀를 추가해서, `font_scheme_child_names` sequence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b635 DONE` theme fontScheme child-removal exact load mirror
  - 범위: `fontScheme` immediate child `minorFont` 제거 exact mutation load 회귀를 추가해서, one-sided direct child set 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b636 DONE` theme fontScheme nested attr-value exact load mirror
  - 범위: `fontScheme` nested `latin@typeface`의 `Cambria -> Aptos` exact mutation load 회귀를 추가해서, nested attr-map value drift 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b637 DONE` theme fmtScheme nested attr-value exact load mirror
  - 범위: `fmtScheme` nested `ln@w`의 `9525 -> 19050` exact mutation load 회귀를 추가해서, nested attr-map value drift 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b638 DONE` theme fmtScheme nested child name exact load mirror
  - 범위: `fmtScheme` nested child의 `effectStyle -> effectLst` exact mutation load 회귀를 추가해서, nested child name drift 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b639 DONE` theme fmtScheme nested child-removal exact load mirror
  - 범위: `fmtScheme` nested `effectStyle` 제거 exact mutation load 회귀를 추가해서, one-sided nested child set 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b640 DONE` theme fmtScheme fill grandchild attr-value exact load mirror
  - 범위: `fmtScheme` fill grandchild `schemeClr@val`의 `phClr -> tx1` exact mutation load 회귀를 추가해서, grandchild attr-map value drift 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b641 DONE` theme fmtScheme fill grandchild attr-removal exact load mirror
  - 범위: `fmtScheme` fill grandchild `schemeClr@val` 제거 exact mutation load 회귀를 추가해서, empty grandchild attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b642 DONE` theme fmtScheme fill grandchild name exact load mirror
  - 범위: `fmtScheme` fill grandchild의 `schemeClr -> srgbClr` exact mutation load 회귀를 추가해서, grandchild name drift 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b643 DONE` theme fmtScheme fill grandchild-removal exact load mirror
  - 범위: `fmtScheme` fill grandchild `schemeClr` 제거 exact mutation load 회귀를 추가해서, one-sided grandchild set 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b644 DONE` theme fmtScheme child-removal exact load mirror
  - 범위: `fmtScheme` direct child `bgFillStyleLst` 제거 exact mutation load 회귀를 추가해서, one-sided child sequence 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b645 DONE` theme fmtScheme child name exact load mirror
  - 범위: `fmtScheme` direct child의 `bgFillStyleLst -> bgFillStyleAlt` exact mutation load 회귀를 추가해서, child name drift 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b646 DONE` theme fmtScheme custom-name exact load mirror on child fixture
  - 범위: child-bearing `fmtScheme` fixture에서 `name="Office" -> "Custom"` exact mutation load 회귀를 추가해서, richer fixture의 `format_scheme_name` drift 보존을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b647 DONE` theme fmtScheme name-removal exact load mirror on child fixture
  - 범위: child-bearing `fmtScheme` fixture에서 `name` attr 제거 exact mutation load 회귀를 추가해서, richer fixture의 `format_scheme_name == None` case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b648 DONE` theme clrScheme nested-before-parent exact load mirror
  - 범위: `clrScheme` nested child가 parent child보다 먼저 나오는 exact mutation load 회귀를 추가해서, malformed shape가 typed theme summary에서 direct-child sequence로 어떻게 수집되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b649 DONE` theme fontScheme nested-before-parent exact load mirror
  - 범위: `fontScheme` nested child가 parent child보다 먼저 나오는 exact mutation load 회귀를 추가해서, malformed shape가 typed theme summary에서 direct-child/nested-child sequence로 어떻게 수집되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b650 DONE` theme fmtScheme nested-before-parent exact load mirror
  - 범위: `fmtScheme` nested child가 parent child보다 먼저 나오는 exact mutation load 회귀를 추가해서, malformed shape가 typed theme summary에서 direct-child/nested-child sequence로 어떻게 수집되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b651 DONE` theme fmtScheme effect great-grandchild attr-removal exact load mirror
  - 범위: `fmtScheme` effect great-grandchild `outerShdw@blurRad` 제거 exact mutation load 회귀를 추가해서, empty attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b652 DONE` theme fmtScheme effect great-great-grandchild attr-removal exact load mirror
  - 범위: `fmtScheme` effect great-great-grandchild `schemeClr@val` 제거 exact mutation load 회귀를 추가해서, empty attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b653 DONE` theme fmtScheme bgFill great-grandchild attr-removal exact load mirror
  - 범위: `fmtScheme` bgFill great-grandchild `gs@pos` 제거 exact mutation load 회귀를 추가해서, empty attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b654 DONE` theme fmtScheme bgFill great-great-grandchild attr-removal exact load mirror
  - 범위: `fmtScheme` bgFill great-great-grandchild `schemeClr@val` 제거 exact mutation load 회귀를 추가해서, empty attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b655 DONE` theme fmtScheme fill color attr-value exact load mirror
  - 범위: single-transform `fmtScheme fill color` fixture에서 `tint@val` value drift exact mutation load 회귀를 추가해서, drifted attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b656 DONE` theme fmtScheme fill color attr-removal exact load mirror
  - 범위: single-transform `fmtScheme fill color` fixture에서 `tint@val` 제거 exact mutation load 회귀를 추가해서, empty attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b657 DONE` theme fmtScheme fill color name exact load mirror
  - 범위: single-transform `fmtScheme fill color` fixture에서 `tint -> shade` exact mutation load 회귀를 추가해서, renamed transform child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b658 DONE` theme fmtScheme fill color removal exact load mirror
  - 범위: single-transform `fmtScheme fill color` fixture에서 `tint` child 제거 exact mutation load 회귀를 추가해서, empty transform-sequence case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b659 DONE` theme fmtScheme fill color second-transform attr-value exact load mirror
  - 범위: `tint + satMod` sequence fixture에서 trailing `satMod@val` value drift exact mutation load 회귀를 추가해서, second-transform attr-map drift를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b660 DONE` theme fmtScheme fill color second-transform attr-removal exact load mirror
  - 범위: `tint + satMod` sequence fixture에서 trailing `satMod@val` 제거 exact mutation load 회귀를 추가해서, empty second-transform attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b661 DONE` theme fmtScheme fill color second-transform name exact load mirror
  - 범위: `tint + satMod` sequence fixture에서 trailing `satMod -> shade` exact mutation load 회귀를 추가해서, renamed second transform child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b662 DONE` theme fmtScheme fill color second-transform removal exact load mirror
  - 범위: `tint + satMod` sequence fixture에서 trailing `satMod` child 제거 exact mutation load 회귀를 추가해서, shrunk transform-sequence case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b663 DONE` theme fmtScheme fill color first-transform attr-value exact load mirror
  - 범위: `tint + satMod` sequence fixture에서 leading `tint@val` value drift exact mutation load 회귀를 추가해서, sibling이 있는 first-transform attr-map drift를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b664 DONE` theme fmtScheme fill color first-transform attr-removal exact load mirror
  - 범위: `tint + satMod` sequence fixture에서 leading `tint@val` 제거 exact mutation load 회귀를 추가해서, empty first-transform attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b665 DONE` theme fmtScheme fill color first-transform name exact load mirror
  - 범위: `tint + satMod` sequence fixture에서 leading `tint -> shade` exact mutation load 회귀를 추가해서, renamed first transform child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b666 DONE` theme fmtScheme fill color first-transform removal exact load mirror
  - 범위: `tint + satMod` sequence fixture에서 leading `tint` child 제거 exact mutation load 회귀를 추가해서, shrunk transform-sequence case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b667 DONE` theme fmtScheme fill color extra-transform attr-value exact load mirror
  - 범위: `tint + satMod + shade` sequence fixture에서 trailing `shade@val` value drift exact mutation load 회귀를 추가해서, extra-transform attr-map drift를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b668 DONE` theme fmtScheme fill color extra-transform attr-removal exact load mirror
  - 범위: `tint + satMod + shade` sequence fixture에서 trailing `shade@val` 제거 exact mutation load 회귀를 추가해서, empty extra-transform attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b669 DONE` theme fmtScheme fill color extra-transform name exact load mirror
  - 범위: `tint + satMod + shade` sequence fixture에서 trailing `shade -> lumMod` exact mutation load 회귀를 추가해서, renamed extra transform child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b670 DONE` theme fmtScheme fill color extra-transform removal exact load mirror
  - 범위: `tint + satMod + shade` sequence fixture에서 trailing `shade` child 제거 exact mutation load 회귀를 추가해서, shrunk extra-transform sequence case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b671 DONE` theme fmtScheme fill color duplicate-transform attr-value exact load mirror
  - 범위: duplicate-transform fixture에서 trailing duplicate `satMod@val` value drift exact mutation load 회귀를 추가해서, duplicate branch attr-map drift를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b672 DONE` theme fmtScheme fill color duplicate-transform attr-removal exact load mirror
  - 범위: duplicate-transform fixture에서 trailing duplicate `satMod@val` 제거 exact mutation load 회귀를 추가해서, empty duplicate attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b673 DONE` theme fmtScheme fill color duplicate-transform name exact load mirror
  - 범위: duplicate-transform fixture에서 trailing duplicate `satMod -> shade` exact mutation load 회귀를 추가해서, renamed duplicate transform child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b674 DONE` theme fmtScheme fill color duplicate-transform removal exact load mirror
  - 범위: duplicate-transform fixture에서 trailing duplicate `satMod` child 제거 exact mutation load 회귀를 추가해서, shrunk duplicate-transform sequence case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b675 DONE` theme fmtScheme fill color front-transform attr-value exact load mirror
  - 범위: front-inserted fixture에서 leading `shade@val` value drift exact mutation load 회귀를 추가해서, front-transform attr-map drift를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b676 DONE` theme fmtScheme fill color front-transform attr-removal exact load mirror
  - 범위: front-inserted fixture에서 leading `shade@val` 제거 exact mutation load 회귀를 추가해서, empty front-transform attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b677 DONE` theme fmtScheme fill color front-transform name exact load mirror
  - 범위: front-inserted fixture에서 leading `shade -> lumMod` exact mutation load 회귀를 추가해서, renamed front transform child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b678 DONE` theme fmtScheme fill color front-transform removal exact load mirror
  - 범위: front-inserted fixture에서 leading `shade` child 제거 exact mutation load 회귀를 추가해서, shrunk front-transform sequence case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b679 DONE` theme fmtScheme fill color front-transform order exact load mirror
  - 범위: front-inserted fixture에서 leading `shade`를 middle position으로 reorder하는 exact mutation load 회귀를 추가해서, middle-sequence summary shape를 직접 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b680 DONE` theme fmtScheme fill color middle-transform order exact load mirror
  - 범위: middle-inserted fixture에서 middle `shade`를 trailing position으로 reorder하는 exact mutation load 회귀를 추가해서, extra-sequence summary shape를 직접 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b681 DONE` theme fmtScheme fill color middle-transform attr-value exact load mirror
  - 범위: middle-inserted fixture에서 middle `shade@val` value drift exact mutation load 회귀를 추가해서, middle-transform attr-map drift를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b682 DONE` theme fmtScheme fill color middle-transform attr-removal exact load mirror
  - 범위: middle-inserted fixture에서 middle `shade@val` 제거 exact mutation load 회귀를 추가해서, empty middle-transform attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b683 DONE` theme fmtScheme fill color middle-transform name exact load mirror
  - 범위: middle-inserted fixture에서 middle `shade -> lumMod` exact mutation load 회귀를 추가해서, renamed middle transform child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b684 DONE` theme fmtScheme fill color middle-transform removal exact load mirror
  - 범위: middle-inserted fixture에서 middle `shade` child 제거 exact mutation load 회귀를 추가해서, shrunk middle-transform sequence case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b685 DONE` theme fmtScheme fill color only-transform addition exact load mirror
  - 범위: single-transform fixture에서 trailing `satMod` 추가 exact mutation load 회귀를 추가해서, `tint + satMod` shape를 explicit mutation load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b686 DONE` theme fmtScheme fill color only-transform duplicate exact load mirror
  - 범위: single-transform fixture에서 `tint` sibling duplicate exact mutation load 회귀를 추가해서, duplicated single-transform sequence와 attr-map을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b687 DONE` theme fmtScheme fill color duplicate-transform order exact load mirror
  - 범위: duplicate-transform fixture에서 trailing duplicate `satMod` 순서 교체 exact mutation load 회귀를 추가해서, reordered duplicate attr-map sequence를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b688 DONE` theme fmtScheme fill color extra-transform order exact load mirror
  - 범위: extra-transform fixture에서 trailing `shade`를 middle position으로 reorder하는 exact mutation load 회귀를 추가해서, reordered extra sequence shape를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b689 DONE` theme fmtScheme effect great-grandchild attr-value exact load mirror
  - 범위: `effect > effectLst > outerShdw` fixture에서 `blurRad` value drift exact mutation load 회귀를 추가해서, drifted attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b690 DONE` theme fmtScheme effect great-grandchild name exact load mirror
  - 범위: `effect > effectLst > outerShdw` fixture에서 `outerShdw -> innerShdw` exact mutation load 회귀를 추가해서, renamed great-grandchild를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b691 DONE` theme fmtScheme effect great-grandchild removal exact load mirror
  - 범위: `effect > effectLst > outerShdw` fixture에서 child removal exact mutation load 회귀를 추가해서, empty great-grandchild sequence case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b692 DONE` theme fmtScheme effect great-great-grandchild attr-value exact load mirror
  - 범위: `effect > effectLst > outerShdw > schemeClr` fixture에서 `val` value drift exact mutation load 회귀를 추가해서, drifted attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b693 DONE` theme fmtScheme effect great-great-grandchild name exact load mirror
  - 범위: `effect > effectLst > outerShdw > schemeClr` fixture에서 `schemeClr -> srgbClr` exact mutation load 회귀를 추가해서, renamed great-great-grandchild를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b694 DONE` theme fmtScheme effect great-great-grandchild removal exact load mirror
  - 범위: `effect > effectLst > outerShdw > schemeClr` fixture에서 child removal exact mutation load 회귀를 추가해서, empty great-great-grandchild sequence case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b695 DONE` theme fmtScheme bgFill great-grandchild attr-value exact load mirror
  - 범위: `bgFill > gsLst > gs` fixture에서 `pos` value drift exact mutation load 회귀를 추가해서, drifted attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b696 DONE` theme fmtScheme bgFill great-grandchild name exact load mirror
  - 범위: `bgFill > gsLst > gs` fixture에서 `gs -> tileRect` exact mutation load 회귀를 추가해서, renamed great-grandchild를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b697 DONE` theme fmtScheme bgFill great-grandchild removal exact load mirror
  - 범위: `bgFill > gsLst > gs` fixture에서 child removal exact mutation load 회귀를 추가해서, empty great-grandchild sequence case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b698 DONE` theme fmtScheme bgFill great-great-grandchild attr-value exact load mirror
  - 범위: `bgFill > gsLst > gs > schemeClr` fixture에서 `val` value drift exact mutation load 회귀를 추가해서, drifted attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b699 DONE` theme fmtScheme bgFill great-great-grandchild name exact load mirror
  - 범위: `bgFill > gsLst > gs > schemeClr` fixture에서 `schemeClr -> srgbClr` exact mutation load 회귀를 추가해서, renamed great-great-grandchild를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b700 DONE` theme fmtScheme bgFill great-great-grandchild removal exact load mirror
  - 범위: `bgFill > gsLst > gs > schemeClr` fixture에서 child removal exact mutation load 회귀를 추가해서, empty great-great-grandchild sequence case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b701 DONE` theme clrScheme child removal exact load mirror
  - 범위: `clrScheme` direct-child fixture에서 trailing `folHlink` child 제거 exact mutation load 회귀를 추가해서, shrunk child sequence를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b702 DONE` theme clrScheme child-name exact load mirror
  - 범위: `clrScheme` direct-child fixture에서 `folHlink -> folHlinkAlt` exact mutation load 회귀를 추가해서, renamed child sequence를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b703 DONE` theme clrScheme nested-child attr-value exact load mirror
  - 범위: `clrScheme > sysClr` fixture에서 `lastClr` value drift exact mutation load 회귀를 추가해서, drifted nested attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b704 DONE` theme clrScheme nested-child lastClr-removal exact load mirror
  - 범위: `clrScheme > sysClr` fixture에서 `lastClr` attr 제거 exact mutation load 회귀를 추가해서, partial nested attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b705 DONE` theme clrScheme nested-child val-removal exact load mirror
  - 범위: `clrScheme > sysClr` fixture에서 `val` attr 제거 exact mutation load 회귀를 추가해서, partial nested attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b706 DONE` theme clrScheme nested-srgb-child val-removal exact load mirror
  - 범위: `clrScheme > srgbClr` fixture에서 `val` attr 제거 exact mutation load 회귀를 추가해서, empty nested attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b707 DONE` theme clrScheme nested-child name exact load mirror
  - 범위: `clrScheme > sysClr` fixture에서 `sysClr -> srgbClr` exact mutation load 회귀를 추가해서, renamed nested child와 preserved attr-map을 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b708 DONE` theme clrScheme nested-child removal exact load mirror
  - 범위: `clrScheme > sysClr` fixture에서 child 제거 exact mutation load 회귀를 추가해서, empty nested child sequence case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b709 DONE` theme clrScheme custom-name exact load mirror on child fixture
  - 범위: `clrScheme` direct-child fixture에서 `name="Office" -> name="Custom"` exact mutation load 회귀를 추가해서, renamed scheme attr와 unchanged child sequence를 같은 fixture 기준으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b710 DONE` theme clrScheme name-removal exact load mirror on child fixture
  - 범위: `clrScheme` direct-child fixture에서 `name` attr 제거 exact mutation load 회귀를 추가해서, missing scheme attr와 unchanged child sequence를 같은 fixture 기준으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b711 DONE` theme fontScheme custom-name exact load mirror on child fixture
  - 범위: `fontScheme` direct-child fixture에서 `name="Office" -> name="Custom"` exact mutation load 회귀를 추가해서, renamed scheme attr와 unchanged child sequence를 같은 fixture 기준으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b712 DONE` theme fontScheme name-removal exact load mirror on child fixture
  - 범위: `fontScheme` direct-child fixture에서 `name` attr 제거 exact mutation load 회귀를 추가해서, missing scheme attr와 unchanged child sequence를 같은 fixture 기준으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b713 DONE` theme fmtScheme nested-child w-attr-removal exact load mirror
  - 범위: `fmtScheme > lnStyleLst > ln` fixture에서 `w` attr 제거 exact mutation load 회귀를 추가해서, empty nested attr-map case를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b714 DONE` theme custom-color-list instead of extension-list exact load mirror
  - 범위: optional-root fixture에서 `extLst -> custClrLst` exact mutation load 회귀를 추가해서, renamed optional root child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b715 DONE` theme extra-color-scheme-list instead of extension-list exact load mirror
  - 범위: optional-root fixture에서 `extLst -> extraClrSchemeLst` exact mutation load 회귀를 추가해서, renamed optional root child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b716 DONE` theme extension-list instead of extra-color-scheme-list exact load mirror
  - 범위: optional-root fixture에서 `extraClrSchemeLst -> extLst` exact mutation load 회귀를 추가해서, renamed optional root child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b717 DONE` theme custom-color-list instead of extra-color-scheme-list exact load mirror
  - 범위: optional-root fixture에서 `extraClrSchemeLst -> custClrLst` exact mutation load 회귀를 추가해서, renamed optional root child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b718 DONE` theme extension-list instead of custom-color-list exact load mirror
  - 범위: optional-root fixture에서 `custClrLst -> extLst` exact mutation load 회귀를 추가해서, renamed optional root child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b719 DONE` theme extra-color-scheme-list instead of custom-color-list exact load mirror
  - 범위: optional-root fixture에서 `custClrLst -> extraClrSchemeLst` exact mutation load 회귀를 추가해서, renamed optional root child를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b720 DONE` theme duplicate objectDefaults reject via extension-list rename exact load mirror
  - 범위: optional-root fixture에서 `extLst -> objectDefaults` exact mutation load 회귀를 추가해서, rename로 생긴 duplicate `objectDefaults` parser reject를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b721 DONE` theme duplicate objectDefaults reject via extra-color-scheme-list rename exact load mirror
  - 범위: optional-root fixture에서 `extraClrSchemeLst -> objectDefaults` exact mutation load 회귀를 추가해서, rename로 생긴 duplicate `objectDefaults` parser reject를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b722 DONE` theme duplicate objectDefaults reject via custom-color-list rename exact load mirror
  - 범위: optional-root fixture에서 `custClrLst -> objectDefaults` exact mutation load 회귀를 추가해서, rename로 생긴 duplicate `objectDefaults` parser reject를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b723 DONE` theme duplicate extra-color-scheme-list reject via extension-list rename exact load mirror
  - 범위: pairwise optional-root fixture에서 `extLst -> extraClrSchemeLst` exact mutation load 회귀를 추가해서, rename로 생긴 duplicate `extraClrSchemeLst` parser reject를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b724 DONE` theme duplicate extra-color-scheme-list reject via custom-color-list rename exact load mirror
  - 범위: pairwise optional-root fixture에서 `custClrLst -> extraClrSchemeLst` exact mutation load 회귀를 추가해서, rename로 생긴 duplicate `extraClrSchemeLst` parser reject를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b725 DONE` theme duplicate custom-color-list reject via extension-list rename exact load mirror
  - 범위: pairwise optional-root fixture에서 `extLst -> custClrLst` exact mutation load 회귀를 추가해서, rename로 생긴 duplicate `custClrLst` parser reject를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b726 DONE` theme duplicate custom-color-list reject via extra-color-scheme-list rename exact load mirror
  - 범위: pairwise optional-root fixture에서 `extraClrSchemeLst -> custClrLst` exact mutation load 회귀를 추가해서, rename로 생긴 duplicate `custClrLst` parser reject를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b727 DONE` theme duplicate extension-list reject via extra-color-scheme-list rename exact load mirror
  - 범위: pairwise optional-root fixture에서 `extraClrSchemeLst -> extLst` exact mutation load 회귀를 추가해서, rename로 생긴 duplicate `extLst` parser reject를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b728 DONE` theme duplicate extension-list reject via custom-color-list rename exact load mirror
  - 범위: pairwise optional-root fixture에서 `custClrLst -> extLst` exact mutation load 회귀를 추가해서, rename로 생긴 duplicate `extLst` parser reject를 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b729 DONE` theme objectDefaults instead of extension-list without existing objectDefaults exact load mirror
  - 범위: no-objectDefaults single-optional fixture에서 `extLst -> objectDefaults` exact mutation load 회귀를 추가해서, renamed optional root child가 base objectDefaults shape로 수집되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b730 DONE` theme objectDefaults instead of extra-color-scheme-list without existing objectDefaults exact load mirror
  - 범위: no-objectDefaults single-optional fixture에서 `extraClrSchemeLst -> objectDefaults` exact mutation load 회귀를 추가해서, renamed optional root child가 base objectDefaults shape로 수집되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b731 DONE` theme objectDefaults instead of custom-color-list without existing objectDefaults exact load mirror
  - 범위: no-objectDefaults single-optional fixture에서 `custClrLst -> objectDefaults` exact mutation load 회귀를 추가해서, renamed optional root child가 base objectDefaults shape로 수집되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b732 DONE` theme objectDefaults and custom-color-list instead of extra-color-scheme-list without existing objectDefaults exact load mirror
  - 범위: no-objectDefaults pairwise fixture에서 `extraClrSchemeLst -> objectDefaults` exact mutation load 회귀를 추가해서, objectDefaults+custClrLst mixed shape를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b733 DONE` theme extra-color-scheme-list and objectDefaults instead of custom-color-list without existing objectDefaults exact load mirror
  - 범위: no-objectDefaults pairwise fixture에서 `custClrLst -> objectDefaults` exact mutation load 회귀를 추가해서, extraClrSchemeLst+objectDefaults mixed shape를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b734 DONE` theme objectDefaults and extension-list instead of extra-color-scheme-list without existing objectDefaults exact load mirror
  - 범위: no-objectDefaults pairwise fixture에서 `extraClrSchemeLst -> objectDefaults` exact mutation load 회귀를 추가해서, objectDefaults+extLst mixed shape를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b735 DONE` theme extra-color-scheme-list and objectDefaults instead of extension-list without existing objectDefaults exact load mirror
  - 범위: no-objectDefaults pairwise fixture에서 `extLst -> objectDefaults` exact mutation load 회귀를 추가해서, extraClrSchemeLst+objectDefaults mixed shape를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b736 DONE` theme objectDefaults and extension-list instead of custom-color-list without existing objectDefaults exact load mirror
  - 범위: no-objectDefaults pairwise fixture에서 `custClrLst -> objectDefaults` exact mutation load 회귀를 추가해서, objectDefaults+extLst mixed shape를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b737 DONE` theme custom-color-list and objectDefaults instead of extension-list without existing objectDefaults exact load mirror
  - 범위: no-objectDefaults pairwise fixture에서 `extLst -> objectDefaults` exact mutation load 회귀를 추가해서, custClrLst+objectDefaults mixed shape를 typed theme summary assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b738 DONE` theme without objectDefaults positive dirty-save mirror
  - 범위: base theme fixture에서 `objectDefaults`를 제거한 accepted optional-root shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b739 DONE` theme extra-color-scheme-list without objectDefaults positive dirty-save mirror
  - 범위: no-objectDefaults single-optional fixture의 `extraClrSchemeLst` variant를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b740 DONE` theme custom-color-list without objectDefaults positive dirty-save mirror
  - 범위: no-objectDefaults single-optional fixture의 `custClrLst` variant를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b741 DONE` theme extension-list without objectDefaults positive dirty-save mirror
  - 범위: no-objectDefaults single-optional fixture의 `extLst` variant를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b742 DONE` reordered theme root-child sequence positive dirty-save mirror
  - 범위: accepted reordered root-child theme fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b743 DONE` theme custom-color-list instead of extension-list positive dirty-save mirror
  - 범위: optional-root rename fixture의 `extLst -> custClrLst` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b744 DONE` theme extension-list instead of extra-color-scheme-list positive dirty-save mirror
  - 범위: optional-root rename fixture의 `extraClrSchemeLst -> extLst` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b745 DONE` theme extra-color-scheme-list instead of extension-list positive dirty-save mirror
  - 범위: optional-root rename fixture의 `extLst -> extraClrSchemeLst` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b746 DONE` theme custom-color-list instead of extra-color-scheme-list positive dirty-save mirror
  - 범위: optional-root rename fixture의 `extraClrSchemeLst -> custClrLst` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b747 DONE` theme extension-list instead of custom-color-list positive dirty-save mirror
  - 범위: optional-root rename fixture의 `custClrLst -> extLst` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b748 DONE` theme extra-color-scheme-list instead of custom-color-list positive dirty-save mirror
  - 범위: optional-root rename fixture의 `custClrLst -> extraClrSchemeLst` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b749 DONE` theme optional root children without objectDefaults positive dirty-save mirror
  - 범위: no-objectDefaults all-optional fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b750 DONE` theme extra and custom color lists without objectDefaults positive dirty-save mirror
  - 범위: no-objectDefaults pairwise fixture의 `extraClrSchemeLst + custClrLst` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b751 DONE` theme extra-color-scheme and extension-list without objectDefaults positive dirty-save mirror
  - 범위: no-objectDefaults pairwise fixture의 `extraClrSchemeLst + extLst` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b752 DONE` theme custom-color-list and extension-list without objectDefaults positive dirty-save mirror
  - 범위: no-objectDefaults pairwise fixture의 `custClrLst + extLst` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b753 DONE` objectDefaults instead of extension-list without existing objectDefaults positive dirty-save mirror
  - 범위: no-existing-objectDefaults single-optional fixture의 `extLst -> objectDefaults` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b754 DONE` objectDefaults instead of extra-color-scheme-list without existing objectDefaults positive dirty-save mirror
  - 범위: no-existing-objectDefaults single-optional fixture의 `extraClrSchemeLst -> objectDefaults` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b755 DONE` objectDefaults instead of custom-color-list without existing objectDefaults positive dirty-save mirror
  - 범위: no-existing-objectDefaults single-optional fixture의 `custClrLst -> objectDefaults` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b756 DONE` objectDefaults and custom-color-list instead of extra-color-scheme-list without existing objectDefaults positive dirty-save mirror
  - 범위: no-existing-objectDefaults pairwise fixture의 `extraClrSchemeLst -> objectDefaults` accepted mixed shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b757 DONE` extra-color-scheme-list and objectDefaults instead of custom-color-list without existing objectDefaults positive dirty-save mirror
  - 범위: no-existing-objectDefaults pairwise fixture의 `custClrLst -> objectDefaults` accepted mixed shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b758 DONE` objectDefaults and extension-list instead of extra-color-scheme-list without existing objectDefaults positive dirty-save mirror
  - 범위: no-existing-objectDefaults pairwise fixture의 `extraClrSchemeLst -> objectDefaults` accepted mixed shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b759 DONE` extra-color-scheme-list and objectDefaults instead of extension-list without existing objectDefaults positive dirty-save mirror
  - 범위: no-existing-objectDefaults pairwise fixture의 `extLst -> objectDefaults` accepted mixed shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b760 DONE` objectDefaults and extension-list instead of custom-color-list without existing objectDefaults positive dirty-save mirror
  - 범위: no-existing-objectDefaults pairwise fixture의 `custClrLst -> objectDefaults` accepted mixed shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b761 DONE` custom-color-list and objectDefaults instead of extension-list without existing objectDefaults positive dirty-save mirror
  - 범위: no-existing-objectDefaults pairwise fixture의 `extLst -> objectDefaults` accepted mixed shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b762 DONE` theme extra and custom color lists positive dirty-save mirror
  - 범위: objectDefaults가 유지된 `extraClrSchemeLst + custClrLst` accepted addition shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b763 DONE` theme extra-color-scheme and extension-list positive dirty-save mirror
  - 범위: objectDefaults가 유지된 `extraClrSchemeLst + extLst` accepted addition shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b764 DONE` theme custom-color-list and extension-list positive dirty-save mirror
  - 범위: objectDefaults가 유지된 `custClrLst + extLst` accepted addition shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b765 DONE` theme all optional root children positive dirty-save mirror
  - 범위: objectDefaults가 유지된 `extraClrSchemeLst + custClrLst + extLst` accepted addition shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b766 DONE` theme without name attr positive dirty-save mirror
  - 범위: theme root `name` attr 제거 accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b767 DONE` custom theme name positive dirty-save mirror
  - 범위: theme root `name="Custom Theme"` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b768 DONE` theme without color-scheme name positive dirty-save mirror
  - 범위: `clrScheme@name` 제거 accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b769 DONE` custom color-scheme name positive dirty-save mirror
  - 범위: `clrScheme@name="Custom"` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b770 DONE` theme without font-scheme name positive dirty-save mirror
  - 범위: `fontScheme@name` 제거 accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b771 DONE` custom font-scheme name positive dirty-save mirror
  - 범위: `fontScheme@name="Custom"` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b772 DONE` theme without format-scheme name positive dirty-save mirror
  - 범위: `fmtScheme@name` 제거 accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b773 DONE` custom format-scheme name positive dirty-save mirror
  - 범위: `fmtScheme@name="Custom"` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b774 DONE` reordered themeElements child sequence positive dirty-save mirror
  - 범위: accepted `themeElements` child order permutation을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b775 DONE` theme extension-list presence positive dirty-save mirror
  - 범위: single optional-root `extLst` accepted addition shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b776 DONE` reordered theme extension-list positive dirty-save mirror
  - 범위: single optional-root `extLst` reordered accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b777 DONE` theme extra-color-scheme-list presence positive dirty-save mirror
  - 범위: single optional-root `extraClrSchemeLst` accepted addition shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b778 DONE` reordered theme extra-color-scheme-list positive dirty-save mirror
  - 범위: single optional-root `extraClrSchemeLst` reordered accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b779 DONE` theme custom-color-list presence positive dirty-save mirror
  - 범위: single optional-root `custClrLst` accepted addition shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b780 DONE` reordered theme custom-color-list positive dirty-save mirror
  - 범위: single optional-root `custClrLst` reordered accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b781 DONE` color-scheme child sequence positive dirty-save mirror
  - 범위: accepted `clrScheme` child sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b782 DONE` added color-scheme child sequence positive dirty-save mirror
  - 범위: accepted duplicate `folHlink` child sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b783 DONE` reordered color-scheme child sequence positive dirty-save mirror
  - 범위: accepted reordered `clrScheme` child sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b784 DONE` color-scheme nested child before parent positive dirty-save mirror
  - 범위: accepted `clrScheme` nested child-before-parent fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b785 DONE` font-scheme child sequence positive dirty-save mirror
  - 범위: accepted `fontScheme` child sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b786 DONE` added font-scheme child sequence positive dirty-save mirror
  - 범위: accepted duplicate `minorFont` child sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b787 DONE` reordered font-scheme child sequence positive dirty-save mirror
  - 범위: accepted reordered `fontScheme` child sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b788 DONE` font-scheme nested child before parent positive dirty-save mirror
  - 범위: accepted `fontScheme` nested child-before-parent fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b789 DONE` format-scheme child sequence positive dirty-save mirror
  - 범위: accepted `fmtScheme` child sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b790 DONE` added format-scheme child sequence positive dirty-save mirror
  - 범위: accepted duplicate `bgFillStyleLst` child sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b791 DONE` reordered format-scheme child sequence positive dirty-save mirror
  - 범위: accepted reordered `fmtScheme` child sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b792 DONE` format-scheme nested child before parent positive dirty-save mirror
  - 범위: accepted `fmtScheme` nested child-before-parent fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b793 DONE` color-scheme child name drift positive dirty-save mirror
  - 범위: accepted `clrScheme` direct-child name drift fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b794 DONE` color-scheme nested child attr-value drift positive dirty-save mirror
  - 범위: accepted `clrScheme` nested child attr-value drift fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b795 DONE` font-scheme child name drift positive dirty-save mirror
  - 범위: accepted `fontScheme` direct-child name drift fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b796 DONE` font-scheme nested child attr-value drift positive dirty-save mirror
  - 범위: accepted `fontScheme` nested child attr-value drift fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b797 DONE` format-scheme child name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` direct-child name drift fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b798 DONE` format-scheme nested child attr-value drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` nested child attr-value drift fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b799 DONE` custom color-scheme name on child fixture positive dirty-save mirror
  - 범위: accepted child-fixture `clrScheme@name="Custom"` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b800 DONE` color-scheme without name on child fixture positive dirty-save mirror
  - 범위: accepted child-fixture `clrScheme@name` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b801 DONE` color-scheme nested child attr-maps positive dirty-save mirror
  - 범위: accepted child-fixture `clrScheme` value-child baseline shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b802 DONE` custom font-scheme name on child fixture positive dirty-save mirror
  - 범위: accepted child-fixture `fontScheme@name="Custom"` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b803 DONE` font-scheme without name on child fixture positive dirty-save mirror
  - 범위: accepted child-fixture `fontScheme@name` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b804 DONE` font-scheme nested child attr-maps positive dirty-save mirror
  - 범위: accepted child-fixture `fontScheme` value-child baseline shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b805 DONE` custom format-scheme name on child fixture positive dirty-save mirror
  - 범위: accepted child-fixture `fmtScheme@name="Custom"` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b806 DONE` format-scheme without name on child fixture positive dirty-save mirror
  - 범위: accepted child-fixture `fmtScheme@name` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b807 DONE` format-scheme nested child attr-maps positive dirty-save mirror
  - 범위: accepted child-fixture `fmtScheme` value-child baseline shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b808 DONE` color-scheme nested child lastClr attr removal positive dirty-save mirror
  - 범위: accepted child-fixture `clrScheme` nested `sysClr@lastClr` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b809 DONE` color-scheme nested child val attr removal positive dirty-save mirror
  - 범위: accepted child-fixture `clrScheme` nested `sysClr@val` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b810 DONE` color-scheme nested srgb child val attr removal positive dirty-save mirror
  - 범위: accepted child-fixture `clrScheme` nested `srgbClr@val` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b811 DONE` color-scheme nested child name drift positive dirty-save mirror
  - 범위: accepted child-fixture `clrScheme` nested child `sysClr -> srgbClr` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b812 DONE` color-scheme nested child removal positive dirty-save mirror
  - 범위: accepted child-fixture `clrScheme` nested child removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b813 DONE` added color-scheme nested child attr-maps positive dirty-save mirror
  - 범위: accepted child-fixture `clrScheme` nested duplicate-child attr-map shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b814 DONE` font-scheme nested child name drift positive dirty-save mirror
  - 범위: accepted child-fixture `fontScheme` nested child `font -> ea` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b815 DONE` font-scheme nested child typeface attr removal positive dirty-save mirror
  - 범위: accepted child-fixture `fontScheme` nested `latin@typeface` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b816 DONE` font-scheme nested script child typeface attr removal positive dirty-save mirror
  - 범위: accepted child-fixture `fontScheme` nested `font@typeface` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b817 DONE` font-scheme nested child script attr removal positive dirty-save mirror
  - 범위: accepted child-fixture `fontScheme` nested `font@script` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b818 DONE` font-scheme nested child removal positive dirty-save mirror
  - 범위: accepted child-fixture `fontScheme` nested child removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b819 DONE` added font-scheme nested child attr-maps positive dirty-save mirror
  - 범위: accepted child-fixture `fontScheme` nested duplicate-child attr-map shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b820 DONE` format-scheme nested child w attr removal positive dirty-save mirror
  - 범위: accepted child-fixture `fmtScheme` nested `ln@w` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b821 DONE` format-scheme nested child name drift positive dirty-save mirror
  - 범위: accepted child-fixture `fmtScheme` nested child `effectStyle -> effectLst` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b822 DONE` format-scheme nested child removal positive dirty-save mirror
  - 범위: accepted child-fixture `fmtScheme` nested child removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b823 DONE` added format-scheme nested child attr-maps positive dirty-save mirror
  - 범위: accepted child-fixture `fmtScheme` nested duplicate-child attr-map shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b824 DONE` format-scheme fill grandchild attr-value drift positive dirty-save mirror
  - 범위: accepted `fmtScheme > fillStyleLst > solidFill > schemeClr@val` drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b825 DONE` format-scheme fill grandchild val attr removal positive dirty-save mirror
  - 범위: accepted `fmtScheme > fillStyleLst > solidFill > schemeClr@val` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b826 DONE` format-scheme fill grandchild name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme > fillStyleLst > solidFill > schemeClr -> srgbClr` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b827 DONE` format-scheme fill grandchild removal positive dirty-save mirror
  - 범위: accepted `fmtScheme > fillStyleLst > solidFill` grandchild removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b828 DONE` added format-scheme fill grandchild attr-maps positive dirty-save mirror
  - 범위: accepted `fmtScheme > fillStyleLst > solidFill` duplicate grandchild attr-map shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b829 DONE` format-scheme fill grandchild baseline positive dirty-save mirror
  - 범위: accepted `fmtScheme > fillStyleLst > solidFill > schemeClr` baseline fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b830 DONE` format-scheme fill-color great-grandchild baseline positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color great-grandchild baseline fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b831 DONE` format-scheme effect great-grandchild baseline positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect great-grandchild baseline fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b832 DONE` format-scheme bgFill great-grandchild baseline positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill great-grandchild baseline fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b833 DONE` fill-color great-grandchild attr-value drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color single-transform `tint@val` drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b834 DONE` fill-color great-grandchild val attr removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color single-transform `tint@val` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b835 DONE` fill-color great-grandchild name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color single-transform `tint -> shade` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b836 DONE` fill-color great-grandchild removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color single-transform removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b837 DONE` fill-color only-transform addition positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color single-transform 뒤 추가 transform shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b838 DONE` fill-color only-transform duplicate positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color single-transform duplicate shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b839 DONE` fill-color transform sequence baseline positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color `tint -> satMod` sequence baseline fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b840 DONE` fill-color transform sequence reorder positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color `satMod -> tint` reordered sequence shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b841 DONE` fill-color second-transform attr-value drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color second transform `satMod@val` drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b842 DONE` fill-color second-transform val attr removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color second transform `satMod@val` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b843 DONE` fill-color second-transform name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color second transform `satMod -> shade` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b844 DONE` fill-color second-transform removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color second transform removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b845 DONE` fill-color first-transform attr-value drift with siblings positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color sibling-preserving first transform `tint@val` drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b846 DONE` fill-color first-transform val attr removal with siblings positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color sibling-preserving first transform `tint@val` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b847 DONE` fill-color first-transform name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color sibling-preserving first transform `tint -> shade` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b848 DONE` fill-color first-transform removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color sibling-preserving first transform removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b849 DONE` fill-color duplicate-transform baseline positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color duplicate-transform baseline fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b850 DONE` fill-color duplicate-transform attr-value drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color trailing duplicate transform `satMod@val` drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b851 DONE` fill-color duplicate-transform val attr removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color trailing duplicate transform `satMod@val` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b852 DONE` fill-color duplicate-transform name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color trailing duplicate transform `satMod -> shade` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b853 DONE` fill-color duplicate-transform removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color trailing duplicate transform removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b854 DONE` fill-color duplicate-transform order drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color duplicate-transform order drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b855 DONE` fill-color extra-transform baseline positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color extra-transform baseline fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b856 DONE` fill-color extra-transform attr-value drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color extra transform `shade@val` drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b857 DONE` fill-color extra-transform val attr removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color extra transform `shade@val` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b858 DONE` fill-color extra-transform name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color extra transform `shade -> lumMod` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b859 DONE` fill-color extra-transform removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color extra transform removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b860 DONE` fill-color extra-transform order drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color extra-transform order drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b861 DONE` fill-color front-inserted transform baseline positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color front-inserted transform baseline fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b862 DONE` fill-color front-transform attr-value drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color front transform `shade@val` drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b863 DONE` fill-color front-transform val attr removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color front transform `shade@val` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b864 DONE` fill-color front-transform name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color front transform `shade -> lumMod` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b865 DONE` fill-color front-transform removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color front transform removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b866 DONE` fill-color front-transform order drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color front transform order drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b867 DONE` fill-color middle-inserted transform baseline positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color middle-inserted transform baseline fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b868 DONE` fill-color middle-transform attr-value drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color middle transform `shade@val` drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b869 DONE` fill-color middle-transform val attr removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color middle transform `shade@val` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b870 DONE` fill-color middle-transform name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color middle transform `shade -> lumMod` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b871 DONE` fill-color middle-transform removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color middle transform removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b872 DONE` fill-color middle-transform order drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` fill-color middle transform order drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b873 DONE` effect great-grandchild blurRad attr removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect great-grandchild `outerShdw@blurRad` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b874 DONE` effect great-grandchild attr-value drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect great-grandchild `outerShdw@blurRad` drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b875 DONE` effect great-grandchild name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect great-grandchild `outerShdw -> innerShdw` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b876 DONE` effect great-grandchild removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect great-grandchild removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b877 DONE` effect added great-grandchild sequence positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect duplicate `outerShdw` sequence shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b878 DONE` effect reordered great-grandchild sequence positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect reordered `outerShdw` sequence shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b879 DONE` bgFill great-grandchild pos attr removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill great-grandchild `gs@pos` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b880 DONE` bgFill great-grandchild attr-value drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill great-grandchild `gs@pos` drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b881 DONE` bgFill great-grandchild name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill great-grandchild `gs -> tileRect` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b882 DONE` bgFill great-grandchild removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill great-grandchild removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b883 DONE` bgFill added great-grandchild sequence positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill duplicate `gs` sequence shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b884 DONE` bgFill reordered great-grandchild sequence positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill reordered `gs` sequence shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b885 DONE` effect great-great-grandchild baseline positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect great-great-grandchild baseline attr-map shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b886 DONE` effect great-great-grandchild val attr removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect great-great-grandchild `schemeClr@val` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b887 DONE` effect great-great-grandchild attr-value drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect great-great-grandchild `schemeClr@val` drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b888 DONE` effect great-great-grandchild name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect great-great-grandchild `schemeClr -> srgbClr` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b889 DONE` effect great-great-grandchild removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect great-great-grandchild removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b890 DONE` effect added great-great-grandchild sequence positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect duplicate color child sequence shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b891 DONE` effect reordered great-great-grandchild sequence positive dirty-save mirror
  - 범위: accepted `fmtScheme` effect reordered color child sequence shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b892 DONE` bgFill great-great-grandchild baseline positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill great-great-grandchild baseline attr-map shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b893 DONE` bgFill great-great-grandchild val attr removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill great-great-grandchild `schemeClr@val` 제거 shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b894 DONE` bgFill great-great-grandchild attr-value drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill great-great-grandchild `schemeClr@val` drift shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b895 DONE` bgFill great-great-grandchild name drift positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill great-great-grandchild `schemeClr -> srgbClr` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b896 DONE` bgFill great-great-grandchild removal positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill great-great-grandchild removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b897 DONE` bgFill added great-great-grandchild sequence positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill duplicate color child sequence shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b898 DONE` bgFill reordered great-great-grandchild sequence positive dirty-save mirror
  - 범위: accepted `fmtScheme` bgFill reordered color child sequence shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b899 DONE` custom numFmt baseline positive dirty-save mirror
  - 범위: accepted multi-entry custom `numFmt` fixture baseline을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b900 DONE` reordered custom numFmt positive dirty-save mirror
  - 범위: accepted custom `numFmt` entry reorder shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b901 DONE` no-count custom numFmt positive dirty-save mirror
  - 범위: accepted `numFmts` without `count` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b902 DONE` tableStyle attr-map baseline positive dirty-save mirror
  - 범위: accepted `tableStyle` attr-map fixture baseline을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b903 DONE` added tableStyle attr positive dirty-save mirror
  - 범위: accepted added `tableStyle@table` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b904 DONE` cellStyle attr-map baseline positive dirty-save mirror
  - 범위: accepted `cellStyle` attr-map fixture baseline을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b905 DONE` added cellStyle iLevel positive dirty-save mirror
  - 범위: accepted added `cellStyle@iLevel` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b906 DONE` explicit-false cellStyle flags positive dirty-save mirror
  - 범위: accepted `cellStyle customBuiltin=\"0\" hidden=\"0\"` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b907 DONE` fill nested child attr-map baseline positive dirty-save mirror
  - 범위: accepted fill nested child attr-map fixture baseline을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b908 DONE` added fill child attr-map positive dirty-save mirror
  - 범위: accepted duplicate fill child shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b909 DONE` added fill nested child attr-map positive dirty-save mirror
  - 범위: accepted added fill nested child shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b910 DONE` added font child attr-map positive dirty-save mirror
  - 범위: accepted added font child attr-map shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b911 DONE` duplicated font child attr-map positive dirty-save mirror
  - 범위: accepted duplicated font child attr-map shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b912 DONE` border child attr-map baseline positive dirty-save mirror
  - 범위: accepted border child attr-map fixture baseline을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b913 DONE` added border child attr-map positive dirty-save mirror
  - 범위: accepted added border child attr-map shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b914 DONE` duplicated border child attr-map positive dirty-save mirror
  - 범위: accepted duplicated border child attr-map shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b915 DONE` border nested child attr-map baseline positive dirty-save mirror
  - 범위: accepted border nested child attr-map fixture baseline을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b916 DONE` added border nested child attr-map positive dirty-save mirror
  - 범위: accepted added border nested child attr-map shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b917 DONE` dxf child attr-map baseline positive dirty-save mirror
  - 범위: accepted `dxf > numFmt` fixture baseline을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b918 DONE` added dxf child attr-map positive dirty-save mirror
  - 범위: accepted added `dxf > font` child shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b919 DONE` duplicated dxf child attr-map positive dirty-save mirror
  - 범위: accepted duplicated `dxf > numFmt` child shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b920 DONE` dxf nested child attr-map baseline positive dirty-save mirror
  - 범위: accepted `dxf > font > color` fixture baseline을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b921 DONE` added dxf nested child attr-map positive dirty-save mirror
  - 범위: accepted added `dxf > font > name` nested child shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b922 DONE` duplicated dxf nested child attr-map positive dirty-save mirror
  - 범위: accepted duplicated `dxf > font > color` nested child shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b923 DONE` dxf multiple child sequence baseline positive dirty-save mirror
  - 범위: accepted `dxf > numFmt + font` child-sequence baseline fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b924 DONE` reordered dxf multiple child sequence positive dirty-save mirror
  - 범위: accepted reordered `dxf > font + numFmt` child sequence shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b925 DONE` dxf multiple nested child sequence baseline positive dirty-save mirror
  - 범위: accepted `dxf > font > color + name` nested-sequence baseline fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b926 DONE` reordered dxf multiple nested child sequence positive dirty-save mirror
  - 범위: accepted reordered `dxf > font > name + color` nested sequence shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b927 DONE` multiple dxf entries positive dirty-save mirror
  - 범위: accepted 2-entry `dxfs@count` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b928 DONE` multiple dxf entries without count attr positive dirty-save mirror
  - 범위: accepted 2-entry no-`count` `dxfs` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b929 DONE` empty and populated dxf entries positive dirty-save mirror
  - 범위: accepted `dxfs` empty/populated 2-entry shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b930 DONE` populated and empty dxf entries positive dirty-save mirror
  - 범위: accepted `dxfs` populated/empty 2-entry shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b931 DONE` empty and populated dxf entries without count attr positive dirty-save mirror
  - 범위: accepted no-`count` `dxfs` empty/populated 2-entry shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b932 DONE` populated and empty dxf entries without count attr positive dirty-save mirror
  - 범위: accepted no-`count` `dxfs` populated/empty 2-entry shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b933 DONE` empty-populated-empty dxf entries positive dirty-save mirror
  - 범위: accepted `dxfs` empty/populated/empty 3-entry shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b934 DONE` empty-populated-empty dxf entries without count attr positive dirty-save mirror
  - 범위: accepted no-`count` `dxfs` empty/populated/empty 3-entry shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b935 DONE` populated-empty-populated dxf entries positive dirty-save mirror
  - 범위: accepted `dxfs` populated/empty/populated 3-entry shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b936 DONE` populated-empty-populated dxf entries without count attr positive dirty-save mirror
  - 범위: accepted no-`count` `dxfs` populated/empty/populated 3-entry shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b937 DONE` tableStyles without defaultTableStyle positive dirty-save mirror
  - 범위: accepted `tableStyles` without `defaultTableStyle` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b938 DONE` tableStyles without defaultPivotStyle positive dirty-save mirror
  - 범위: accepted `tableStyles` without `defaultPivotStyle` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b939 DONE` custom defaultTableStyle positive dirty-save mirror
  - 범위: accepted custom `defaultTableStyle` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b940 DONE` custom defaultPivotStyle positive dirty-save mirror
  - 범위: accepted custom `defaultPivotStyle` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b941 DONE` tableStyles without default attrs positive dirty-save mirror
  - 범위: accepted default-less `tableStyles` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b942 DONE` tableStyle explicit-zero flags positive dirty-save mirror
  - 범위: accepted explicit-zero `tableStyle@table/pivot` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b943 DONE` tableStyle combined attr-map positive dirty-save mirror
  - 범위: accepted combined `tableStyle@table+pivot` attr-map shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b944 DONE` cellStyle without builtinId positive dirty-save mirror
  - 범위: accepted builtin-less `cellStyle` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b945 DONE` cellStyle hidden+customBuiltin positive dirty-save mirror
  - 범위: accepted `cellStyle customBuiltin=\"1\" hidden=\"1\"` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b946 DONE` cellStyle hidden positive dirty-save mirror
  - 범위: accepted `cellStyle hidden=\"1\"` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b947 DONE` cellStyle customBuiltin positive dirty-save mirror
  - 범위: accepted `cellStyle customBuiltin=\"1\"` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b948 DONE` styles extension-list presence positive dirty-save mirror
  - 범위: accepted root-level `<extLst/>` insertion shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b949 DONE` reordered tableStyles/extLst positive dirty-save mirror
  - 범위: accepted reordered `tableStyles + extLst` root order shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b950 DONE` extension-list instead of tableStyles positive dirty-save mirror
  - 범위: accepted `extLst`-for-`tableStyles` replacement shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b951 DONE` colors instead of extension-list positive dirty-save mirror
  - 범위: accepted `colors`-for-`extLst` replacement shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b952 DONE` dxfs instead of extension-list positive dirty-save mirror
  - 범위: accepted `dxfs`-for-`extLst` replacement shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b953 DONE` styles without tableStyles positive dirty-save mirror
  - 범위: accepted root-level `tableStyles` removal shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b954 DONE` empty dxfs container positive dirty-save mirror
  - 범위: accepted empty root-level `dxfs` insertion shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b955 DONE` reordered tableStyles/dxfs positive dirty-save mirror
  - 범위: accepted reordered `tableStyles + dxfs` root order shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b956 DONE` dxfs instead of tableStyles positive dirty-save mirror
  - 범위: accepted `dxfs`-for-`tableStyles` replacement shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b957 DONE` empty colors container positive dirty-save mirror
  - 범위: accepted empty root-level `colors` insertion shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b958 DONE` reordered tableStyles/colors positive dirty-save mirror
  - 범위: accepted reordered `tableStyles + colors` root order shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b959 DONE` colors instead of tableStyles positive dirty-save mirror
  - 범위: accepted `colors`-for-`tableStyles` replacement shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b960 DONE` dxfs without count attr positive dirty-save mirror
  - 범위: accepted root-level `<dxfs>` countless shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b961 DONE` extension-list instead of dxfs positive dirty-save mirror
  - 범위: accepted `extLst`-for-`dxfs` replacement shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b962 DONE` colors instead of dxfs positive dirty-save mirror
  - 범위: accepted `colors`-for-`dxfs` replacement shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b963 DONE` styles all optional root containers positive dirty-save mirror
  - 범위: accepted `colors + dxfs + extLst + tableStyles` root shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b964 DONE` reordered all optional root containers positive dirty-save mirror
  - 범위: accepted reordered `tableStyles + colors + dxfs + extLst` root shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b965 DONE` all optional root containers without dxfs count attr positive dirty-save mirror
  - 범위: accepted all-optional root shape with countless `<dxfs/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b966 DONE` reordered all optional root containers without dxfs count attr positive dirty-save mirror
  - 범위: accepted reordered all-optional root shape with countless `<dxfs/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b967 DONE` all optional root containers without tableStyles count attr positive dirty-save mirror
  - 범위: accepted all-optional root shape with countless `<tableStyles .../>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b968 DONE` reordered all optional root containers without tableStyles count attr positive dirty-save mirror
  - 범위: accepted reordered all-optional root shape with countless `<tableStyles .../>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b969 DONE` optional root containers without tableStyles positive dirty-save mirror
  - 범위: accepted `colors + dxfs + extLst` no-`tableStyles` root shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b970 DONE` dxfs-only optional root without tableStyles and without count attr positive dirty-save mirror
  - 범위: accepted countless `dxfs`-only no-`tableStyles` root shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b971 DONE` dxfs plus extension-list without tableStyles and without count attr positive dirty-save mirror
  - 범위: accepted countless `dxfs + extLst` no-`tableStyles` root shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b972 DONE` extension-list instead of colors positive dirty-save mirror
  - 범위: accepted `extLst`-for-`colors` replacement shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b973 DONE` dxfs instead of colors positive dirty-save mirror
  - 범위: accepted `dxfs`-for-`colors` replacement shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b974 DONE` tableStyles instead of colors without existing tableStyles positive dirty-save mirror
  - 범위: accepted no-existing-`tableStyles` root lattice에서 `tableStyles`-for-`colors` replacement shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b975 DONE` tableStyles instead of dxfs without existing tableStyles positive dirty-save mirror
  - 범위: accepted no-existing-`tableStyles` root lattice에서 `tableStyles`-for-`dxfs` replacement shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b976 DONE` tableStyles instead of extension-list without existing tableStyles positive dirty-save mirror
  - 범위: accepted no-existing-`tableStyles` root lattice에서 `tableStyles`-for-`extLst` replacement shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b977 DONE` xf alignment and protection positive dirty-save mirror
  - 범위: baseline `xf` alignment/protection accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b978 DONE` xf alignment and protection without apply flags positive dirty-save mirror
  - 범위: accepted no-`applyAlignment`/no-`applyProtection` `xf` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b979 DONE` cellXf without xfId with alignment and protection positive dirty-save mirror
  - 범위: accepted no-`xfId` `cellXf` alignment+protection shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b980 DONE` cellXf without xfId alignment-only without apply flags positive dirty-save mirror
  - 범위: accepted no-`xfId` no-flag `cellXf` alignment-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b981 DONE` cellXf without xfId protection-only without apply flags positive dirty-save mirror
  - 범위: accepted no-`xfId` no-flag `cellXf` protection-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b982 DONE` colors child sequence positive dirty-save mirror
  - 범위: baseline populated `<colors>` child sequence accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b983 DONE` reordered colors child sequence positive dirty-save mirror
  - 범위: accepted reordered `<colors>` child sequence shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b984 DONE` colors with only indexedColors positive dirty-save mirror
  - 범위: accepted indexed-only `<colors>` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b985 DONE` colors with only mruColors positive dirty-save mirror
  - 범위: accepted mru-only `<colors>` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b986 DONE` cellStyleXf apply flags positive dirty-save mirror
  - 범위: baseline `cellStyleXf applyNumberFormat/applyFill` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b987 DONE` cellStyleXf explicit false number-format and fill flags positive dirty-save mirror
  - 범위: accepted split explicit-false `cellStyleXf` flag shapes를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b988 DONE` cellStyleXf number-format only positive dirty-save mirror
  - 범위: accepted `cellStyleXf` number-format-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b989 DONE` cellStyleXf fill only positive dirty-save mirror
  - 범위: accepted `cellStyleXf` fill-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b990 DONE` cellStyleXf dual explicit false number-format and fill positive dirty-save mirror
  - 범위: accepted dual-explicit-false `cellStyleXf` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b991 DONE` cellXf dual explicit false number-format and fill positive dirty-save mirror
  - 범위: accepted dual-explicit-false `cellXf` number-format/fill shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b992 DONE` xf apply font and border flags positive dirty-save mirror
  - 범위: baseline `applyFont/applyBorder` accepted shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b993 DONE` xf explicit false font and border flags positive dirty-save mirror
  - 범위: accepted explicit-false `applyFont/applyBorder` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b994 DONE` xf font-only positive dirty-save mirror
  - 범위: accepted `applyFont`-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b995 DONE` xf border-only positive dirty-save mirror
  - 범위: accepted `applyBorder`-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b996 DONE` cellStyleXf explicit false font and border independence positive dirty-save mirror
  - 범위: accepted split explicit-false independence `cellStyleXf` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b997 DONE` cellXf explicit false font and border independence positive dirty-save mirror
  - 범위: accepted split explicit-false independence `cellXf` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b998 DONE` cellXf without xfId alignment and protection without apply flags positive dirty-save mirror
  - 범위: accepted no-`xfId` no-flag `cellXf` alignment+protection shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b999 DONE` cellXf without xfId explicit false alignment and protection positive dirty-save mirror
  - 범위: accepted no-`xfId` explicit-false alignment+protection shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1000 DONE` cellXf without xfId alignment false protection true positive dirty-save mirror
  - 범위: accepted no-`xfId` `applyAlignment="0" applyProtection="1"` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1001 DONE` cellXf without xfId alignment true protection false positive dirty-save mirror
  - 범위: accepted no-`xfId` `applyAlignment="1" applyProtection="0"` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1002 DONE` xf alignment without protection positive dirty-save mirror
  - 범위: accepted `xf` alignment-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1003 DONE` xf protection without alignment positive dirty-save mirror
  - 범위: accepted `xf` protection-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1004 DONE` xf alignment without protection and without apply flags positive dirty-save mirror
  - 범위: accepted no-flag `xf` alignment-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1005 DONE` xf protection without alignment and without apply flags positive dirty-save mirror
  - 범위: accepted no-flag `xf` protection-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1006 DONE` xf alignment-only mixed positive dirty-save mirror
  - 범위: accepted mixed `cellStyleXf/cellXf` alignment-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1007 DONE` xf protection-only mixed positive dirty-save mirror
  - 범위: accepted mixed `cellStyleXf/cellXf` protection-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1008 DONE` xf alignment-only false-flags positive dirty-save mirror
  - 범위: accepted false-flag `xf` alignment-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1009 DONE` xf protection-only false-flags positive dirty-save mirror
  - 범위: accepted false-flag `xf` protection-only shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1010 DONE` cellXf without xfId alignment-only positive dirty-save mirror
  - 범위: accepted no-`xfId` `applyAlignment="1"` alignment-only `cellXf` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1011 DONE` cellXf without xfId protection-only positive dirty-save mirror
  - 범위: accepted no-`xfId` `applyProtection="1"` protection-only `cellXf` shape를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1012 DONE` added numFmts container positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 added root `numFmts` container를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1013 DONE` reordered numFmts container positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered root `numFmts` container를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1014 DONE` three custom numFmt codes positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 3-entry custom `numFmt` container를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1015 DONE` three custom numFmt codes without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 count-less 3-entry custom `numFmt` container를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1016 DONE` fonts without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<fonts>` no-`count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1017 DONE` fills without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<fills>` no-`count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1018 DONE` borders without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<borders>` no-`count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1019 DONE` cellStyleXfs without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<cellStyleXfs>` no-`count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1020 DONE` cellStyles without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<cellStyles>` no-`count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1021 DONE` cellXfs without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<cellXfs>` no-`count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1022 DONE` tableStyles without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 populated `<tableStyles>` no-`count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1023 DONE` empty tableStyles without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 empty `<tableStyles>` no-`count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1024 DONE` tableStyle name sequence positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 multi-entry `tableStyle` name sequence를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1025 DONE` reordered tableStyle name sequence positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered multi-entry `tableStyle` name sequence를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1026 DONE` fill child attr-map positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 baseline `fill` child attr-map branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1027 DONE` font child attr-map positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 baseline `font` child attr-map branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1028 DONE` empty numFmts container positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 empty `<numFmts count="0"/>` container를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1029 DONE` empty numFmts container without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 empty `<numFmts/>` container를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1030 DONE` styles optional-root colors-only positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 populated `<colors>` only without `<tableStyles>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1031 DONE` styles optional-root dxfs+extLst positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<dxfs count="0"/> + <extLst/>` without `<tableStyles>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1032 DONE` styles optional-root colors+dxfs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 populated `<colors> + <dxfs count="0"/>` without `<tableStyles>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1033 DONE` styles optional-root colors+extLst positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 populated `<colors> + <extLst/>` without `<tableStyles>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1034 DONE` styles optional-root colors+dxfs(no-count) positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 populated `<colors> + <dxfs/>` without `<tableStyles>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1035 DONE` cellStyleXf alignment+protection no-apply-flags positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellStyleXf`의 alignment/protection child는 유지하되 `applyAlignment/applyProtection`가 없는 branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1036 DONE` cellStyleXf alignment-only positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellStyleXf` alignment-only branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1037 DONE` cellStyleXf protection-only positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellStyleXf` protection-only branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1038 DONE` cellStyleXf alignment-only no-apply-flags positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellStyleXf` alignment-only with falsey apply-flags branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1039 DONE` cellStyleXf protection-only no-apply-flags positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellStyleXf` protection-only with falsey apply-flags branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1040 DONE` cellStyleXf applyFont+applyBorder positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellStyleXf`의 `applyFont="1" applyBorder="1"` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1041 DONE` cellStyleXf explicit-false applyFont+applyBorder positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellStyleXf`의 `applyFont="0" applyBorder="0"` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1042 DONE` cellStyleXf applyFont-only positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellStyleXf`의 `applyFont="1"` only branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1043 DONE` cellStyleXf applyBorder-only positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellStyleXf`의 `applyBorder="1"` only branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1044 DONE` cellXf without-xfId font+border load mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + `applyFont="1" applyBorder="1"` branch를 load assertion과 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1045 DONE` cellXf without-xfId explicit-false font+border load mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + `applyFont="0" applyBorder="0"` branch를 load assertion과 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1046 DONE` cellXf without-xfId font-only load mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + `applyFont="1"` only branch를 load assertion과 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1047 DONE` cellXf without-xfId border-only load mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + `applyBorder="1"` only branch를 load assertion과 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1048 DONE` cellXf without-xfId number-only load mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + number-format-only branch를 load assertion과 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1049 DONE` cellXf without-xfId fill-only load mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + fill-only branch를 load assertion과 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1050 DONE` cellXf without-xfId explicit-false number/fill on number entry load mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + number-entry `applyNumberFormat="0" applyFill="0"` branch를 load assertion과 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1051 DONE` cellXf without-xfId explicit-false number/fill on fill entry load mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + fill-entry `applyNumberFormat="0" applyFill="0"` branch를 load assertion과 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1052 DONE` cellXf without-xfId mixed explicit-false number/fill flags load mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + number-entry `applyNumberFormat="1" applyFill="0"`와 fill-entry `applyNumberFormat="0" applyFill="1"` branch를 load assertion과 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1053 DONE` cellXf without-xfId mixed explicit-false number/fill flags positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + mixed explicit-false number/fill flags branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1054 DONE` cellXf true dual explicit-false number/fill flags positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 number-entry/fill-entry 모두 `applyNumberFormat="0" applyFill="0"`인 true dual-false branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1055 DONE` cellXf without-xfId true dual explicit-false number/fill flags load mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + number-entry/fill-entry true dual-false branch를 load assertion과 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1056 DONE` cellXf without-xfId true dual explicit-false number/fill flags positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + number-entry/fill-entry 모두 `applyNumberFormat="0" applyFill="0"`인 true dual-false branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1057 DONE` cellXf without-xfId number-only+fill-only multi-entry load mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + number-only entry와 fill-only entry를 같은 workbook에서 함께 유지하는 multi-entry branch를 load assertion과 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1058 DONE` cellXf without-xfId number-only+fill-only multi-entry positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + number-only/fill-only multi-entry branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1059 DONE` cellXf without-xfId explicit-false font/border independence load mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + first entry `applyFont="0" applyBorder="1"`와 second entry `applyFont="1" applyBorder="0"` branch를 load assertion과 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1060 DONE` cellXf without-xfId explicit-false font/border independence positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `cellXf`의 `xfId` 제거 + explicit-false font/border independence multi-entry branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1061 DONE` styles optional-root without colors with tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>` omitted + `<dxfs count="0"/> <extLst/> <tableStyles .../>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1062 DONE` styles optional-root without dxfs with tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<dxfs>` omitted + `<colors>... </colors> <extLst/> <tableStyles .../>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1063 DONE` styles optional-root without extLst with tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<extLst>` omitted + `<colors>... </colors> <dxfs count="0"/> <tableStyles .../>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1064 DONE` styles optional-root without colors and without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>` omitted + `<dxfs count="0"/> <extLst/> <tableStyles .../>` with no `tableStyles@count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1065 DONE` styles optional-root without dxfs and without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<dxfs>` omitted + `<colors>... </colors> <extLst/> <tableStyles .../>` with no `tableStyles@count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1066 DONE` styles optional-root without extLst and without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<extLst>` omitted + `<colors>... </colors> <dxfs count="0"/> <tableStyles .../>` with no `tableStyles@count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1067 DONE` styles dxfs instead of extension list with colors and tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> <extLst/> <tableStyles .../>`에서 `<extLst/> -> <dxfs count="0"/>` rename branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1068 DONE` styles extension list instead of dxfs with colors and tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> <dxfs count="0"/> <tableStyles .../>`에서 `<dxfs count="0"/> -> <extLst/>` rename branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1069 DONE` styles dxfs without count attr instead of extension list with colors and tableStyles and without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> <extLst/> <tableStyles .../>` with no `tableStyles@count`에서 `<extLst/> -> <dxfs/>` rename branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1070 DONE` styles extension list instead of dxfs without count attr with colors and tableStyles and without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> <dxfs/> <tableStyles .../>` with no `tableStyles@count`에서 `<dxfs/> -> <extLst/>` rename branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1071 DONE` styles optional-root without colors and without dxfs count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>` omitted + `<dxfs/> <extLst/> <tableStyles .../>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1072 DONE` styles dxfs without count attr instead of extension list with colors and tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> <extLst/> <tableStyles .../>`에서 `<extLst/> -> <dxfs/>` rename branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1073 DONE` styles optional-root without colors and without dxfs and tableStyles count attrs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>` omitted + `<dxfs/> <extLst/> <tableStyles .../>` with no `tableStyles@count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1074 DONE` styles extension list instead of dxfs without count attr with colors and tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> <dxfs/> <tableStyles .../>`에서 `<dxfs/> -> <extLst/>` rename branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1075 DONE` styles optional-root without extension list and without dxfs count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<extLst>` omitted + `<colors>... </colors> <dxfs/> <tableStyles .../>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1076 DONE` styles optional-root without extension list and without dxfs and tableStyles count attrs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<extLst>` omitted + `<colors>... </colors> <dxfs/> <tableStyles .../>` with no `tableStyles@count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1077 DONE` styles optional-root dxfs-only without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<dxfs count="0"/>` only without `<tableStyles>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1078 DONE` styles extension list-only without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/>` only without `<tableStyles>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1079 DONE` styles optional-root colors+extension list without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> + <extLst/>` without `<tableStyles>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1080 DONE` styles optional-root colors+dxfs without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> + <dxfs count="0"/>` without `<tableStyles>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1081 DONE` styles optional-root dxfs+extension list without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<dxfs count="0"/> + <extLst/>` without `<tableStyles>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1082 DONE` styles optional-root colors+dxfs(no-count)+extension list without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> + <dxfs/> + <extLst/>` without `<tableStyles>` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1083 DONE` tableStyles instead of colors without existing tableStyles and without count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> -> <tableStyles .../>` replacement without existing `<tableStyles>` and without `tableStyles@count` branch를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1084 DONE` tableStyles instead of dxfs without existing tableStyles and without count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<dxfs count="0"/> -> <tableStyles .../>` replacement without existing `<tableStyles>` and without `tableStyles@count` branch를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1085 DONE` tableStyles instead of extension list without existing tableStyles and without count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> -> <tableStyles .../>` replacement without existing `<tableStyles>` and without `tableStyles@count` branch를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1086 DONE` styles all-optional root without dxfs and tableStyles count attrs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> + <dxfs/> + <extLst/> + <tableStyles .../>` with no `dxfs@count` and no `tableStyles@count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1087 DONE` reordered styles all-optional root without dxfs and tableStyles count attrs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered `<tableStyles .../> + <colors>... </colors> + <dxfs/> + <extLst/>` with no `dxfs@count` and no `tableStyles@count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1088 DONE` tableStyles instead of colors without existing tableStyles and without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> -> <tableStyles .../>` replacement without existing `<tableStyles>` and without `tableStyles@count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1089 DONE` tableStyles instead of dxfs without existing tableStyles and without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<dxfs count="0"/> -> <tableStyles .../>` replacement without existing `<tableStyles>` and without `tableStyles@count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1090 DONE` tableStyles instead of extension list without existing tableStyles and without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> -> <tableStyles .../>` replacement without existing `<tableStyles>` and without `tableStyles@count` branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1091 DONE` reordered tableStyles without count attr and extension list root-order load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <extLst/>` reordered root child branch with no `tableStyles@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1092 DONE` reordered tableStyles without count attr and extension list positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <extLst/>` reordered root child branch with no `tableStyles@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1093 DONE` reordered tableStyles without count attr and dxfs root-order load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <dxfs count="0"/>` reordered root child branch with no `tableStyles@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1094 DONE` reordered tableStyles without count attr and dxfs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <dxfs count="0"/>` reordered root child branch with no `tableStyles@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1095 DONE` reordered tableStyles without count attr and colors root-order load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <colors><indexedColors/><mruColors/></colors>` reordered root child branch with no `tableStyles@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1096 DONE` reordered tableStyles without count attr and colors positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <colors><indexedColors/><mruColors/></colors>` reordered root child branch with no `tableStyles@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1097 DONE` reordered tableStyles and empty colors root-order load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles ... count="0"/> + <colors/>` reordered root child branch를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1098 DONE` reordered tableStyles and empty colors positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles ... count="0"/> + <colors/>` reordered root child branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1099 DONE` reordered tableStyles without count attr and empty colors root-order load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <colors/>` reordered root child branch with no `tableStyles@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1100 DONE` reordered tableStyles without count attr and empty colors positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <colors/>` reordered root child branch with no `tableStyles@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1101 DONE` reordered styles optional-root containers without colors load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles ... count="0"/> + <dxfs count="0"/> + <extLst/>` reordered single-omission branch without `<colors>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1102 DONE` reordered styles optional-root containers without colors positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles ... count="0"/> + <dxfs count="0"/> + <extLst/>` reordered single-omission branch without `<colors>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1103 DONE` reordered styles optional-root containers without dxfs load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles ... count="0"/> + <colors>... </colors> + <extLst/>` reordered single-omission branch without `<dxfs>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1104 DONE` reordered styles optional-root containers without dxfs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles ... count="0"/> + <colors>... </colors> + <extLst/>` reordered single-omission branch without `<dxfs>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1105 DONE` reordered styles optional-root containers without extension list load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles ... count="0"/> + <colors>... </colors> + <dxfs count="0"/>` reordered single-omission branch without `<extLst>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1106 DONE` reordered styles optional-root containers without extension list positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles ... count="0"/> + <colors>... </colors> + <dxfs count="0"/>` reordered single-omission branch without `<extLst>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1107 DONE` reordered styles optional-root containers without colors and without tableStyles count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <dxfs count="0"/> + <extLst/>` reordered single-omission branch without `<colors>` and without `tableStyles@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1108 DONE` reordered styles optional-root containers without colors and without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <dxfs count="0"/> + <extLst/>` reordered single-omission branch without `<colors>` and without `tableStyles@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1109 DONE` reordered styles optional-root containers without dxfs and without tableStyles count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <colors>... </colors> + <extLst/>` reordered single-omission branch without `<dxfs>` and without `tableStyles@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1110 DONE` reordered styles optional-root containers without dxfs and without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <colors>... </colors> + <extLst/>` reordered single-omission branch without `<dxfs>` and without `tableStyles@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1111 DONE` reordered styles optional-root containers without extension list and without tableStyles count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <colors>... </colors> + <dxfs count="0"/>` reordered single-omission branch without `<extLst>` and without `tableStyles@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1112 DONE` reordered styles optional-root containers without extension list and without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <colors>... </colors> + <dxfs count="0"/>` reordered single-omission branch without `<extLst>` and without `tableStyles@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1113 DONE` styles optional-root dxfs and extension list without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<dxfs count="0"/> + <extLst/>` canonical 2-child branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1114 DONE` styles optional-root colors and dxfs without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> + <dxfs count="0"/>` canonical 2-child branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1115 DONE` styles optional-root colors and extension list without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors>... </colors> + <extLst/>` canonical 2-child branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1116 DONE` reordered styles optional-root containers without tableStyles and without colors load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> + <dxfs count="0"/>` reordered 2-child branch without `<tableStyles>` and without `<colors>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1117 DONE` reordered styles optional-root containers without tableStyles and without colors positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> + <dxfs count="0"/>` reordered 2-child branch without `<tableStyles>` and without `<colors>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1124 DONE` reordered styles optional-root containers without colors and without dxfs count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles ... count="0"/> + <extLst/> + <dxfs/>` reordered single-omission branch without `<colors>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1125 DONE` reordered styles optional-root containers without colors and without dxfs count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles ... count="0"/> + <extLst/> + <dxfs/>` reordered single-omission branch without `<colors>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1126 DONE` reordered styles optional-root containers without colors and without dxfs and tableStyles count attrs load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <extLst/> + <dxfs/>` reordered single-omission branch without `<colors>` and without `dxfs@count` and `tableStyles@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1127 DONE` reordered styles optional-root containers without colors and without dxfs and tableStyles count attrs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <extLst/> + <dxfs/>` reordered single-omission branch without `<colors>` and without `dxfs@count` and `tableStyles@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1128 DONE` reordered styles optional-root containers without extension list and without dxfs count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles ... count="0"/> + <dxfs/> + <colors>... </colors>` reordered single-omission branch without `<extLst>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1129 DONE` reordered styles optional-root containers without extension list and without dxfs count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles ... count="0"/> + <dxfs/> + <colors>... </colors>` reordered single-omission branch without `<extLst>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1130 DONE` reordered styles optional-root containers without extension list and without dxfs and tableStyles count attrs load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <dxfs/> + <colors>... </colors>` reordered single-omission branch without `<extLst>` and without `dxfs@count` and `tableStyles@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1131 DONE` reordered styles optional-root containers without extension list and without dxfs and tableStyles count attrs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<tableStyles .../> + <dxfs/> + <colors>... </colors>` reordered single-omission branch without `<extLst>` and without `dxfs@count` and `tableStyles@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1132 DONE` reordered styles optional-root containers without tableStyles and without dxfs load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> + <colors>... </colors>` reordered 2-child branch without `<tableStyles>` and without `<dxfs>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1133 DONE` reordered styles optional-root containers without tableStyles and without dxfs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> + <colors>... </colors>` reordered 2-child branch without `<tableStyles>` and without `<dxfs>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1134 DONE` reordered styles optional-root containers without tableStyles and without extension list load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<dxfs count="0"/> + <colors>... </colors>` reordered 2-child branch without `<tableStyles>` and without `<extLst>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1135 DONE` reordered styles optional-root containers without tableStyles and without extension list positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<dxfs count="0"/> + <colors>... </colors>` reordered 2-child branch without `<tableStyles>` and without `<extLst>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1136 DONE` reordered styles optional-root dxfs and extension list without tableStyles and without count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> + <dxfs/>` reordered 2-child branch without `<tableStyles>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1137 DONE` reordered styles optional-root dxfs and extension list without tableStyles and without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> + <dxfs/>` reordered 2-child branch without `<tableStyles>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1138 DONE` reordered styles optional-root containers without tableStyles and without extension list and without count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<dxfs/> + <colors>... </colors>` reordered 2-child branch without `<tableStyles>` and without `<extLst>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1139 DONE` reordered styles optional-root containers without tableStyles and without extension list and without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<dxfs/> + <colors>... </colors>` reordered 2-child branch without `<tableStyles>` and without `<extLst>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1140 DONE` reordered styles optional-root containers without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> + <colors>... </colors> + <dxfs count="0"/>` reordered 3-child branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1141 DONE` reordered styles optional-root containers without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> + <colors>... </colors> + <dxfs count="0"/>` reordered 3-child branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1142 DONE` reordered styles optional-root containers without tableStyles and without dxfs count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> + <colors>... </colors> + <dxfs/>` reordered 3-child branch without `<tableStyles>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1143 DONE` reordered styles optional-root containers without tableStyles and without dxfs count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> + <colors>... </colors> + <dxfs/>` reordered 3-child branch without `<tableStyles>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1144 DONE` reordered styles optional-root dxfs and extension list without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> + <dxfs count="0"/>` reordered 2-child branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1145 DONE` reordered styles optional-root dxfs and extension list without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<extLst/> + <dxfs count="0"/>` reordered 2-child branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1146 DONE` color scheme child removal positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `clrScheme` direct-child removal branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1147 DONE` font scheme child removal positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `fontScheme` direct-child removal branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1148 DONE` format scheme child removal positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `fmtScheme` direct-child removal branch를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1149 DONE` empty styles optional-root colors container without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 empty `<colors/>` only branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1150 DONE` empty styles optional-root colors container without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 empty `<colors/>` only branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1151 DONE` empty styles optional-root colors and extension list without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 empty `<colors/> + <extLst/>` canonical branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1152 DONE` empty styles optional-root colors and extension list without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 empty `<colors/> + <extLst/>` canonical branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1153 DONE` reordered empty styles optional-root containers without tableStyles and without dxfs load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered `<extLst/> + <colors/>` branch without `<tableStyles>` and without `<dxfs>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1154 DONE` reordered empty styles optional-root containers without tableStyles and without dxfs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered `<extLst/> + <colors/>` branch without `<tableStyles>` and without `<dxfs>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1155 DONE` styles optional-root colors with only indexedColors without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors><indexedColors/></colors>` only branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1156 DONE` styles optional-root colors with only indexedColors without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors><indexedColors/></colors>` only branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1157 DONE` styles optional-root colors with only mruColors without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors><mruColors/></colors>` only branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1158 DONE` styles optional-root colors with only mruColors without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors><mruColors/></colors>` only branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1159 DONE` reordered styles optional-root colors child sequence without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered `<colors><mruColors/><indexedColors/></colors>` branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1160 DONE` reordered styles optional-root colors child sequence without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered `<colors><mruColors/><indexedColors/></colors>` branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1161 DONE` styles optional-root colors with only indexedColors and dxfs without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors><indexedColors/></colors> + <dxfs count="0"/>` branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1162 DONE` styles optional-root colors with only indexedColors and dxfs without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors><indexedColors/></colors> + <dxfs count="0"/>` branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1163 DONE` styles optional-root colors with only indexedColors and extension list without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors><indexedColors/></colors> + <extLst/>` branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1164 DONE` styles optional-root colors with only indexedColors and extension list without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors><indexedColors/></colors> + <extLst/>` branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1165 DONE` styles optional-root colors with only mruColors and dxfs without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors><mruColors/></colors> + <dxfs count="0"/>` branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1166 DONE` styles optional-root colors with only mruColors and dxfs without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors><mruColors/></colors> + <dxfs count="0"/>` branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1167 DONE` reordered styles optional-root colors child sequence and dxfs without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered `<colors><mruColors/><indexedColors/></colors> + <dxfs count="0"/>` branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1168 DONE` reordered styles optional-root colors child sequence and dxfs without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered `<colors><mruColors/><indexedColors/></colors> + <dxfs count="0"/>` branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1169 DONE` styles optional-root colors with only mruColors and extension list without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors><mruColors/></colors> + <extLst/>` branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1170 DONE` styles optional-root colors with only mruColors and extension list without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors><mruColors/></colors> + <extLst/>` branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1171 DONE` reordered styles optional-root colors child sequence and extension list without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered `<colors><mruColors/><indexedColors/></colors> + <extLst/>` branch without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1172 DONE` reordered styles optional-root colors child sequence and extension list without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered `<colors><mruColors/><indexedColors/></colors> + <extLst/>` branch without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1173 DONE` styles optional-root colors with only indexedColors and dxfs without tableStyles and without count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors><indexedColors/></colors> + <dxfs/>` branch without `<tableStyles>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1174 DONE` styles optional-root colors with only indexedColors and dxfs without tableStyles and without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors><indexedColors/></colors> + <dxfs/>` branch without `<tableStyles>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1175 DONE` styles optional-root colors with only mruColors and dxfs without tableStyles and without count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors><mruColors/></colors> + <dxfs/>` branch without `<tableStyles>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1176 DONE` styles optional-root colors with only mruColors and dxfs without tableStyles and without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors><mruColors/></colors> + <dxfs/>` branch without `<tableStyles>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1177 DONE` reordered styles optional-root colors child sequence and dxfs without tableStyles and without count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered `<colors><mruColors/><indexedColors/></colors> + <dxfs/>` branch without `<tableStyles>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1178 DONE` reordered styles optional-root colors child sequence and dxfs without tableStyles and without count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered `<colors><mruColors/><indexedColors/></colors> + <dxfs/>` branch without `<tableStyles>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1179 DONE` styles optional-root colors with only indexedColors and without dxfs count attr without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors><indexedColors/></colors> + <dxfs/> + <extLst/>` canonical 3-child branch without `<tableStyles>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1180 DONE` styles optional-root colors with only indexedColors and without dxfs count attr without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors><indexedColors/></colors> + <dxfs/> + <extLst/>` canonical 3-child branch without `<tableStyles>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1181 DONE` styles optional-root colors with only mruColors and without dxfs count attr without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 `<colors><mruColors/></colors> + <dxfs/> + <extLst/>` canonical 3-child branch without `<tableStyles>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1182 DONE` styles optional-root colors with only mruColors and without dxfs count attr without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 `<colors><mruColors/></colors> + <dxfs/> + <extLst/>` canonical 3-child branch without `<tableStyles>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1183 DONE` reordered styles optional-root colors child sequence and without dxfs count attr without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered `<colors><mruColors/><indexedColors/></colors> + <dxfs/> + <extLst/>` canonical-order root branch without `<tableStyles>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1184 DONE` reordered styles optional-root colors child sequence and without dxfs count attr without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered `<colors><mruColors/><indexedColors/></colors> + <dxfs/> + <extLst/>` canonical-order root branch without `<tableStyles>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1185 DONE` styles all-optional root containers with only indexedColors without dxfs count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 all-optional canonical branch `<colors><indexedColors/></colors> + <dxfs/> + <extLst/> + <tableStyles count="0".../>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1186 DONE` styles all-optional root containers with only indexedColors without dxfs count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 all-optional canonical branch `<colors><indexedColors/></colors> + <dxfs/> + <extLst/> + <tableStyles count="0".../>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1187 DONE` styles all-optional root containers with only mruColors without dxfs count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 all-optional canonical branch `<colors><mruColors/></colors> + <dxfs/> + <extLst/> + <tableStyles count="0".../>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1188 DONE` styles all-optional root containers with only mruColors without dxfs count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 all-optional canonical branch `<colors><mruColors/></colors> + <dxfs/> + <extLst/> + <tableStyles count="0".../>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1189 DONE` styles all-optional root containers with reordered colors child sequence without dxfs count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 all-optional canonical branch `<colors><mruColors/><indexedColors/></colors> + <dxfs/> + <extLst/> + <tableStyles count="0".../>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1190 DONE` styles all-optional root containers with reordered colors child sequence without dxfs count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 all-optional canonical branch `<colors><mruColors/><indexedColors/></colors> + <dxfs/> + <extLst/> + <tableStyles count="0".../>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1191 DONE` reordered styles all-optional root containers with only indexedColors without dxfs count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered all-optional branch `<tableStyles count="0".../> + <colors><indexedColors/></colors> + <dxfs/> + <extLst/>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1192 DONE` reordered styles all-optional root containers with only indexedColors without dxfs count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered all-optional branch `<tableStyles count="0".../> + <colors><indexedColors/></colors> + <dxfs/> + <extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1193 DONE` reordered styles all-optional root containers with only mruColors without dxfs count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered all-optional branch `<tableStyles count="0".../> + <colors><mruColors/></colors> + <dxfs/> + <extLst/>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1194 DONE` reordered styles all-optional root containers with only mruColors without dxfs count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered all-optional branch `<tableStyles count="0".../> + <colors><mruColors/></colors> + <dxfs/> + <extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1195 DONE` reordered styles all-optional root containers with reordered colors child sequence without dxfs count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered all-optional branch `<tableStyles count="0".../> + <colors><mruColors/><indexedColors/></colors> + <dxfs/> + <extLst/>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1196 DONE` reordered styles all-optional root containers with reordered colors child sequence without dxfs count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered all-optional branch `<tableStyles count="0".../> + <colors><mruColors/><indexedColors/></colors> + <dxfs/> + <extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1197 DONE` styles all-optional root containers with only indexedColors without tableStyles count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 canonical all-optional branch `<colors><indexedColors/></colors> + <dxfs count="0"/> + <extLst/> + <tableStyles .../>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1198 DONE` styles all-optional root containers with only indexedColors without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 canonical all-optional branch `<colors><indexedColors/></colors> + <dxfs count="0"/> + <extLst/> + <tableStyles .../>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1199 DONE` styles all-optional root containers with only mruColors without tableStyles count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 canonical all-optional branch `<colors><mruColors/></colors> + <dxfs count="0"/> + <extLst/> + <tableStyles .../>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1200 DONE` styles all-optional root containers with only mruColors without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 canonical all-optional branch `<colors><mruColors/></colors> + <dxfs count="0"/> + <extLst/> + <tableStyles .../>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1201 DONE` styles all-optional root containers with reordered colors child sequence without tableStyles count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 canonical all-optional branch `<colors><mruColors/><indexedColors/></colors> + <dxfs count="0"/> + <extLst/> + <tableStyles .../>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1202 DONE` styles all-optional root containers with reordered colors child sequence without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 canonical all-optional branch `<colors><mruColors/><indexedColors/></colors> + <dxfs count="0"/> + <extLst/> + <tableStyles .../>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1203 DONE` styles all-optional root containers with only indexedColors without dxfs and tableStyles count attrs load preservation
  - 범위: accepted dirty `styles.xml` shape인 canonical all-optional dual-no-count branch `<colors><indexedColors/></colors> + <dxfs/> + <extLst/> + <tableStyles .../>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1204 DONE` styles all-optional root containers with only indexedColors without dxfs and tableStyles count attrs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 canonical all-optional dual-no-count branch `<colors><indexedColors/></colors> + <dxfs/> + <extLst/> + <tableStyles .../>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1205 DONE` styles all-optional root containers with only mruColors without dxfs and tableStyles count attrs load preservation
  - 범위: accepted dirty `styles.xml` shape인 canonical all-optional dual-no-count branch `<colors><mruColors/></colors> + <dxfs/> + <extLst/> + <tableStyles .../>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1206 DONE` styles all-optional root containers with only mruColors without dxfs and tableStyles count attrs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 canonical all-optional dual-no-count branch `<colors><mruColors/></colors> + <dxfs/> + <extLst/> + <tableStyles .../>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1207 DONE` styles all-optional root containers with reordered colors child sequence without dxfs and tableStyles count attrs load preservation
  - 범위: accepted dirty `styles.xml` shape인 canonical all-optional dual-no-count branch `<colors><mruColors/><indexedColors/></colors> + <dxfs/> + <extLst/> + <tableStyles .../>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1208 DONE` styles all-optional root containers with reordered colors child sequence without dxfs and tableStyles count attrs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 canonical all-optional dual-no-count branch `<colors><mruColors/><indexedColors/></colors> + <dxfs/> + <extLst/> + <tableStyles .../>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1209 DONE` reordered styles all-optional root containers with only indexedColors without tableStyles count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered all-optional branch `<tableStyles .../> + <colors><indexedColors/></colors> + <dxfs count="0"/> + <extLst/>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1210 DONE` reordered styles all-optional root containers with only indexedColors without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered all-optional branch `<tableStyles .../> + <colors><indexedColors/></colors> + <dxfs count="0"/> + <extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1211 DONE` reordered styles all-optional root containers with only mruColors without tableStyles count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered all-optional branch `<tableStyles .../> + <colors><mruColors/></colors> + <dxfs count="0"/> + <extLst/>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1212 DONE` reordered styles all-optional root containers with only mruColors without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered all-optional branch `<tableStyles .../> + <colors><mruColors/></colors> + <dxfs count="0"/> + <extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1213 DONE` reordered styles all-optional root containers with reordered colors child sequence without tableStyles count attr load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered all-optional branch `<tableStyles .../> + <colors><mruColors/><indexedColors/></colors> + <dxfs count="0"/> + <extLst/>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1214 DONE` reordered styles all-optional root containers with reordered colors child sequence without tableStyles count attr positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered all-optional branch `<tableStyles .../> + <colors><mruColors/><indexedColors/></colors> + <dxfs count="0"/> + <extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1215 DONE` reordered styles all-optional root containers with only indexedColors without dxfs and tableStyles count attrs load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered dual-no-count branch `<tableStyles .../> + <colors><indexedColors/></colors> + <dxfs/> + <extLst/>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1216 DONE` reordered styles all-optional root containers with only indexedColors without dxfs and tableStyles count attrs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered dual-no-count branch `<tableStyles .../> + <colors><indexedColors/></colors> + <dxfs/> + <extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1217 DONE` reordered styles all-optional root containers with only mruColors without dxfs and tableStyles count attrs load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered dual-no-count branch `<tableStyles .../> + <colors><mruColors/></colors> + <dxfs/> + <extLst/>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1218 DONE` reordered styles all-optional root containers with only mruColors without dxfs and tableStyles count attrs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered dual-no-count branch `<tableStyles .../> + <colors><mruColors/></colors> + <dxfs/> + <extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1219 DONE` reordered styles all-optional root containers with reordered colors child sequence without dxfs and tableStyles count attrs load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered dual-no-count branch `<tableStyles .../> + <colors><mruColors/><indexedColors/></colors> + <dxfs/> + <extLst/>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1220 DONE` reordered styles all-optional root containers with reordered colors child sequence without dxfs and tableStyles count attrs positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered dual-no-count branch `<tableStyles .../> + <colors><mruColors/><indexedColors/></colors> + <dxfs/> + <extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1221 DONE` reordered styles optional-root colors with only indexedColors and without dxfs count attr without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<extLst/> + <colors><indexedColors/></colors> + <dxfs/>` without `<tableStyles>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1222 DONE` reordered styles optional-root colors with only indexedColors and without dxfs count attr without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<extLst/> + <colors><indexedColors/></colors> + <dxfs/>` without `<tableStyles>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1223 DONE` reordered styles optional-root colors with only mruColors and without dxfs count attr without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<extLst/> + <colors><mruColors/></colors> + <dxfs/>` without `<tableStyles>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1224 DONE` reordered styles optional-root colors with only mruColors and without dxfs count attr without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<extLst/> + <colors><mruColors/></colors> + <dxfs/>` without `<tableStyles>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1225 DONE` reordered styles optional-root colors child sequence and without dxfs count attr without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<extLst/> + <colors><mruColors/><indexedColors/></colors> + <dxfs/>` without `<tableStyles>` and without `dxfs@count`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1226 DONE` reordered styles optional-root colors child sequence and without dxfs count attr without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<extLst/> + <colors><mruColors/><indexedColors/></colors> + <dxfs/>` without `<tableStyles>` and without `dxfs@count`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1227 DONE` reordered styles optional-root colors with only indexedColors and extension list without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<extLst/> + <colors><indexedColors/></colors>` without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1228 DONE` reordered styles optional-root colors with only indexedColors and extension list without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<extLst/> + <colors><indexedColors/></colors>` without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1229 DONE` reordered styles optional-root colors with only mruColors and extension list without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<extLst/> + <colors><mruColors/></colors>` without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1230 DONE` reordered styles optional-root colors with only mruColors and extension list without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<extLst/> + <colors><mruColors/></colors>` without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1231 DONE` reordered styles optional-root colors child sequence and extension list without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<extLst/> + <colors><mruColors/><indexedColors/></colors>` without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1232 DONE` reordered styles optional-root colors child sequence and extension list without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<extLst/> + <colors><mruColors/><indexedColors/></colors>` without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1233 DONE` reordered styles optional-root colors with only indexedColors and dxfs without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<dxfs count="0"/> + <colors><indexedColors/></colors>` without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1234 DONE` reordered styles optional-root colors with only indexedColors and dxfs without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<dxfs count="0"/> + <colors><indexedColors/></colors>` without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1235 DONE` reordered styles optional-root colors with only mruColors and dxfs without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<dxfs count="0"/> + <colors><mruColors/></colors>` without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1236 DONE` reordered styles optional-root colors with only mruColors and dxfs without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<dxfs count="0"/> + <colors><mruColors/></colors>` without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1237 DONE` reordered styles optional-root colors child sequence and dxfs without tableStyles load preservation
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<dxfs count="0"/> + <colors><mruColors/><indexedColors/></colors>` without `<tableStyles>`를 typed load assertion으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1238 DONE` reordered styles optional-root colors child sequence and dxfs without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 reordered optional-root branch `<dxfs count="0"/> + <colors><mruColors/><indexedColors/></colors>` without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1239 DONE` styles optional-root containers with only colors and without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 canonical optional-root branch `<colors><indexedColors/><mruColors/></colors>` without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1240 DONE` styles optional-root containers with only dxfs and without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 canonical optional-root branch `<dxfs count="0"/>` without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1241 DONE` styles optional-root containers with only extension list and without tableStyles positive dirty-save mirror
  - 범위: accepted dirty `styles.xml` shape인 canonical optional-root branch `<extLst/>` without `<tableStyles>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1242 DONE` theme extension list presence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:objectDefaults/> + <a:extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1243 DONE` theme extra color scheme list presence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:objectDefaults/> + <a:extraClrSchemeLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1244 DONE` theme custom color list presence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:objectDefaults/> + <a:custClrLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1245 DONE` reordered theme extension list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:extLst/> + <a:objectDefaults/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1246 DONE` reordered theme extra color scheme list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:extraClrSchemeLst/> + <a:objectDefaults/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1247 DONE` reordered theme custom color list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:custClrLst/> + <a:objectDefaults/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1248 DONE` theme extra and custom color lists exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:objectDefaults/> + <a:extraClrSchemeLst/> + <a:custClrLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1249 DONE` theme extra color scheme and extension list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:objectDefaults/> + <a:extraClrSchemeLst/> + <a:extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1250 DONE` theme custom color list and extension list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:objectDefaults/> + <a:custClrLst/> + <a:extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1251 DONE` custom color list instead of extension list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:extLst/> -> <a:custClrLst/>` replacement를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1252 DONE` extra color scheme list instead of extension list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:extLst/> -> <a:extraClrSchemeLst/>` replacement를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1253 DONE` extension list instead of extra color scheme list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:extraClrSchemeLst/> -> <a:extLst/>` replacement를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1254 DONE` custom color list instead of extra color scheme list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:extraClrSchemeLst/> -> <a:custClrLst/>` replacement를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1255 DONE` extension list instead of custom color list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:custClrLst/> -> <a:extLst/>` replacement를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1256 DONE` extra color scheme list instead of custom color list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:custClrLst/> -> <a:extraClrSchemeLst/>` replacement를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1257 DONE` theme all optional root children exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:objectDefaults/> + <a:extraClrSchemeLst/> + <a:custClrLst/> + <a:extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1258 DONE` reordered theme root child sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `<a:objectDefaults/>`가 `<a:themeElements>` 앞에 오는 root child 순서를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1259 DONE` theme optional root children without objectDefaults exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:extraClrSchemeLst/> + <a:custClrLst/> + <a:extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1260 DONE` theme extra color scheme list without objectDefaults exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:extraClrSchemeLst/>` 단독 optional root child를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1261 DONE` theme custom color list without objectDefaults exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:custClrLst/>` 단독 optional root child를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1262 DONE` theme extension list without objectDefaults exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:extLst/>` 단독 optional root child를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1263 DONE` theme extra and custom color lists without objectDefaults exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:extraClrSchemeLst/> + <a:custClrLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1264 DONE` theme extra color scheme and extension list without objectDefaults exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:extraClrSchemeLst/> + <a:extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1265 DONE` theme custom color list and extension list without objectDefaults exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:custClrLst/> + <a:extLst/>`를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1266 DONE` objectDefaults instead of extension list without existing objectDefaults exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:extLst/> -> <a:objectDefaults/>` replacement를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1267 DONE` objectDefaults instead of extra color scheme list without existing objectDefaults exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:extraClrSchemeLst/> -> <a:objectDefaults/>` replacement를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1268 DONE` objectDefaults instead of custom color list without existing objectDefaults exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:custClrLst/> -> <a:objectDefaults/>` replacement를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1269 DONE` objectDefaults and custom color list instead of extra color scheme list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:extraClrSchemeLst/> + <a:custClrLst/>`에서 extra list를 objectDefaults로 치환한 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1270 DONE` extra color scheme list and objectDefaults instead of custom color list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:extraClrSchemeLst/> + <a:custClrLst/>`에서 custom list를 objectDefaults로 치환한 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1271 DONE` objectDefaults and extension list instead of extra color scheme list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:extraClrSchemeLst/> + <a:extLst/>`에서 extra list를 objectDefaults로 치환한 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1272 DONE` extra color scheme list and objectDefaults instead of extension list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:extraClrSchemeLst/> + <a:extLst/>`에서 extension list를 objectDefaults로 치환한 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1273 DONE` objectDefaults and extension list instead of custom color list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:custClrLst/> + <a:extLst/>`에서 custom list를 objectDefaults로 치환한 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1274 DONE` custom color list and objectDefaults instead of extension list exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults 없는 `<a:custClrLst/> + <a:extLst/>`에서 extension list를 objectDefaults로 치환한 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1275 DONE` theme without objectDefaults exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 objectDefaults root child 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1276 DONE` theme without name attr exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 theme root `name` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1277 DONE` custom theme name exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 theme root custom `name` attr 값을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1278 DONE` theme without color scheme name exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `clrScheme` name attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1279 DONE` custom color scheme name exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `clrScheme` custom name attr 값을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1280 DONE` theme without font scheme name exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `fontScheme` name attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1281 DONE` custom font scheme name exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `fontScheme` custom name attr 값을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1282 DONE` theme without format scheme name exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `fmtScheme` name attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1283 DONE` custom format scheme name exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 `fmtScheme` custom name attr 값을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1284 DONE` reordered themeElements child sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` shape인 themeElements의 clr/font/fmt child 순서 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1285 DONE` color scheme child sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme child sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1286 DONE` added color scheme child sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme child 추가 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1287 DONE` reordered color scheme child sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme child 순서 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1288 DONE` color scheme child removal exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme child 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1289 DONE` color scheme child name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme child 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1290 DONE` custom color scheme name on child fixture exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme child fixture의 custom `clrScheme` name attr 값을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1291 DONE` color scheme without name on child fixture exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme child fixture의 `clrScheme` name attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1292 DONE` color scheme nested child attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme nested child attr-map fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1293 DONE` color scheme nested child attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme nested child attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1294 DONE` color scheme nested child without lastClr attr exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme nested child `lastClr` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1295 DONE` color scheme nested child without val attr exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme nested child `val` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1296 DONE` color scheme nested srgb child without val attr exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme nested `srgbClr` val attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1297 DONE` color scheme nested child name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme nested child 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1298 DONE` color scheme nested child removal exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme nested child 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1299 DONE` color scheme nested child before parent exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme nested child가 parent 앞에 위치하는 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1300 DONE` font scheme nested child before parent exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme nested child가 parent 앞에 위치하는 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1301 DONE` format scheme nested child before parent exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme nested child가 parent 앞에 위치하는 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1302 DONE` added color scheme nested child attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` color scheme nested child attr-map 추가 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1303 DONE` font scheme child sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme child sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1304 DONE` added font scheme child sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme child 추가 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1305 DONE` reordered font scheme child sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme child 순서 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1306 DONE` font scheme child name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme child 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1307 DONE` font scheme child removal exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme child 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1308 DONE` custom font scheme name on child fixture exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme child fixture의 custom `fontScheme` name attr 값을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1309 DONE` font scheme without name on child fixture exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme child fixture의 `fontScheme` name attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1310 DONE` font scheme nested child attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme nested child attr-map fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1311 DONE` reordered font scheme nested child attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme nested child attr-map 순서 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1312 DONE` font scheme nested child attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme nested child attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1313 DONE` font scheme nested child name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme nested child 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1314 DONE` font scheme nested child typeface attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme nested child `typeface` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1315 DONE` font scheme nested script typeface attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme nested script child `typeface` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1316 DONE` font scheme nested child script attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme nested child `script` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1317 DONE` font scheme nested child removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme nested child 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1318 DONE` added font scheme nested child attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` font scheme nested child attr-map 추가 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1319 DONE` format scheme child sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme child sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1320 DONE` added format scheme child sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme child 추가 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1321 DONE` reordered format scheme child sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme child 순서 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1322 DONE` format scheme child removal exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme child 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1323 DONE` format scheme child name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme child 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1324 DONE` custom format scheme name on child fixture exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme child fixture의 custom `fmtScheme` name attr 값을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1325 DONE` format scheme without name on child fixture exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme child fixture의 `fmtScheme` name attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1326 DONE` format scheme nested child attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme nested child attr-map fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1327 DONE` format scheme nested child attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme nested child attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1328 DONE` format scheme nested child w attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme nested child `w` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1329 DONE` format scheme nested child name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme nested child 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1330 DONE` format scheme nested child removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme nested child 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1331 DONE` added format scheme nested child attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme nested child attr-map 추가 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1332 DONE` format scheme fill grandchild attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill grandchild attr-map fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1333 DONE` format scheme fill grandchild attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill grandchild attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1334 DONE` format scheme fill grandchild val attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill grandchild `val` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1335 DONE` format scheme fill grandchild name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill grandchild 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1336 DONE` format scheme fill grandchild removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill grandchild 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1337 DONE` added format scheme fill grandchild attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill grandchild attr-map 추가 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1338 DONE` format scheme fill color great-grandchild attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color great-grandchild attr-map fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1339 DONE` format scheme fill color great-grandchild attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color great-grandchild attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1340 DONE` format scheme fill color great-grandchild val attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color great-grandchild `val` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1341 DONE` format scheme fill color great-grandchild name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color great-grandchild 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1342 DONE` format scheme fill color great-grandchild removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color great-grandchild 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1343 DONE` format scheme fill color second transform attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color second transform attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1344 DONE` format scheme fill color second transform val attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color second transform `val` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1345 DONE` format scheme fill color second transform name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color second transform 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1346 DONE` format scheme fill color second transform removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color second transform 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1347 DONE` format scheme fill color only transform added exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color only-transform 추가 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1348 DONE` format scheme fill color only transform duplicated exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color only-transform duplicate 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1349 DONE` format scheme fill color great-grandchild sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color great-grandchild sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1350 DONE` reordered format scheme fill color great-grandchild sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color great-grandchild 순서 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1351 DONE` format scheme fill color first transform attr value drift with siblings exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color first transform sibling 포함 attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1352 DONE` format scheme fill color first transform val attr removed with siblings exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color first transform sibling 포함 `val` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1353 DONE` format scheme fill color first transform name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color first transform 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1354 DONE` format scheme fill color first transform removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color first transform 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1355 DONE` format scheme fill color duplicate transform sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color duplicate transform sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1356 DONE` format scheme fill color duplicate transform attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color duplicate transform attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1357 DONE` format scheme fill color duplicate transform val attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color duplicate transform `val` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1358 DONE` format scheme fill color duplicate transform name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color duplicate transform 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1359 DONE` format scheme fill color duplicate transform removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color duplicate transform 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1360 DONE` format scheme fill color duplicate transform order drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color duplicate transform order drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1361 DONE` format scheme fill color extra transform sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color extra transform sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1362 DONE` format scheme fill color extra transform attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color extra transform attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1363 DONE` format scheme fill color extra transform val attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color extra transform `val` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1364 DONE` format scheme fill color extra transform name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color extra transform 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1365 DONE` format scheme fill color extra transform removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color extra transform 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1366 DONE` format scheme fill color extra transform order drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color extra transform order drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1367 DONE` format scheme fill color front inserted transform sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color front inserted transform sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1368 DONE` format scheme fill color front transform attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color front transform attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1369 DONE` format scheme fill color front transform val attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color front transform `val` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1370 DONE` format scheme fill color front transform name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color front transform 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1371 DONE` format scheme fill color front transform removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color front transform 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1372 DONE` format scheme fill color front transform order drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color front transform order drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1373 DONE` format scheme fill color middle inserted transform sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color middle inserted transform sequence fixture를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1374 DONE` format scheme fill color middle transform attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color middle transform attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1375 DONE` format scheme fill color middle transform val attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color middle transform `val` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1376 DONE` format scheme fill color middle transform name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color middle transform 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1377 DONE` format scheme fill color middle transform removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color middle transform 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1378 DONE` format scheme fill color middle transform order drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme fill color middle transform order drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1379 DONE` format scheme effect great-grandchild attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect great-grandchild attr maps를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1380 DONE` format scheme bg fill great-grandchild attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill great-grandchild attr maps를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1381 DONE` format scheme effect great-grandchild blurRad attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect great-grandchild `blurRad` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1382 DONE` format scheme effect great-grandchild attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect great-grandchild attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1383 DONE` format scheme effect great-grandchild name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect great-grandchild 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1384 DONE` format scheme effect great-grandchild removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect great-grandchild 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1385 DONE` format scheme effect added great-grandchild sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect added great-grandchild sequence를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1386 DONE` format scheme effect reordered great-grandchild sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect reordered great-grandchild sequence를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1387 DONE` format scheme bg fill great-grandchild pos attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill great-grandchild `pos` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1388 DONE` format scheme bg fill great-grandchild attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill great-grandchild attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1389 DONE` format scheme bg fill great-grandchild name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill great-grandchild 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1390 DONE` format scheme bg fill great-grandchild removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill great-grandchild 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1391 DONE` format scheme bg fill added great-grandchild sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill added great-grandchild sequence를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1392 DONE` format scheme bg fill reordered great-grandchild sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill reordered great-grandchild sequence를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1393 DONE` format scheme effect great-great-grandchild attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect great-great-grandchild attr maps를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1394 DONE` format scheme effect great-great-grandchild val attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect great-great-grandchild `val` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1395 DONE` format scheme effect great-great-grandchild attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect great-great-grandchild attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1396 DONE` format scheme effect great-great-grandchild name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect great-great-grandchild 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1397 DONE` format scheme effect great-great-grandchild removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect great-great-grandchild 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1398 DONE` format scheme effect added great-great-grandchild sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect added great-great-grandchild sequence를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1399 DONE` format scheme effect reordered great-great-grandchild sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme effect reordered great-great-grandchild sequence를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1400 DONE` format scheme bg fill great-great-grandchild attr maps exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill great-great-grandchild attr maps를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1401 DONE` format scheme bg fill great-great-grandchild val attr removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill great-great-grandchild `val` attr 삭제를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1402 DONE` format scheme bg fill great-great-grandchild attr value drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill great-great-grandchild attr value drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1403 DONE` format scheme bg fill great-great-grandchild name drift exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill great-great-grandchild 이름 drift를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1404 DONE` format scheme bg fill great-great-grandchild removed exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill great-great-grandchild 제거 변형을 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1405 DONE` format scheme bg fill added great-great-grandchild sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill added great-great-grandchild sequence를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1406 DONE` format scheme bg fill reordered great-great-grandchild sequence exact positive dirty-save mirror
  - 범위: accepted dirty `theme1.xml` format scheme bg fill reordered great-great-grandchild sequence를 dirty-save exact-preserve 회귀로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1407 DONE` styles xf attr-map typed preservation
  - 범위: accepted dirty `styles.xml` cellStyleXf/cellXf 자체 attr-map을 typed styles summary에 포함해서 `quotePrefix` 같은 보조 attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1408 DONE` theme scheme direct child attr-map typed preservation
  - 범위: accepted dirty `theme1.xml` `clrScheme`/`fontScheme`/`fmtScheme` 직접 자식 attr-map을 typed theme summary에 포함해서 direct child attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1409 DONE` styles colors palette entry typed preservation
  - 범위: accepted dirty `styles.xml` `colors` 아래 `indexedColors`/`mruColors` 직접 자식 attr-map과 nested color entry 이름/attr-map을 typed styles summary에 포함해서 palette entry drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1410 DONE` styles tableStyles container attr-map typed preservation
  - 범위: accepted dirty `styles.xml` `tableStyles` 컨테이너 자체 attr-map을 typed styles summary에 포함해서 extra/default/count 계열 컨테이너 attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1411 DONE` styles cellStyles container attr-map typed preservation
  - 범위: accepted dirty `styles.xml` `cellStyles` 컨테이너 자체 attr-map을 typed styles summary에 포함해서 container extra attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1412 DONE` styles numFmts container attr-map typed preservation
  - 범위: accepted dirty `styles.xml` `numFmts` 컨테이너 자체 attr-map을 typed styles summary에 포함해서 container extra attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1413 DONE` styles colors container attr-map typed preservation
  - 범위: accepted dirty `styles.xml` `colors` 컨테이너 자체 attr-map을 typed styles summary에 포함해서 container extra attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1414 DONE` remaining styles root container attr-map typed preservation
  - 범위: accepted dirty `styles.xml` `fonts`/`fills`/`borders`/`cellStyleXfs`/`cellXfs`/`dxfs`/`extLst` 컨테이너 자체 attr-map을 typed styles summary에 포함해서 root container extra attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1415 DONE` theme root and scheme container attr-map typed preservation
  - 범위: accepted dirty `theme1.xml` root, root child, 그리고 `themeElements` 직속 `clrScheme`/`fontScheme`/`fmtScheme` 컨테이너 자체 attr-map을 typed theme summary에 포함해서 theme container extra attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1416 DONE` custom numFmt entry attr-map typed preservation
  - 범위: accepted dirty `styles.xml` 개별 `numFmt` entry 자체 attr-map을 typed styles summary에 포함해서 custom numFmt extra attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1417 DONE` styles root attr-map typed preservation
  - 범위: accepted dirty `styles.xml` `styleSheet` root 자체 attr-map을 typed styles summary에 포함해서 namespace/custom root attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1418 DONE` tableStyle child attr-map typed preservation
  - 범위: accepted dirty `styles.xml` `tableStyles` 아래 non-empty `tableStyle` 직접 자식 이름/attr-map을 typed styles summary에 포함해서 table style element drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1419 DONE` styles root child attr-map typed preservation
  - 범위: accepted dirty `styles.xml` `styleSheet` direct root child별 attr-map을 typed styles summary에 포함해서 unknown root child extra attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1420 DONE` cellStyle child attr-map typed preservation
  - 범위: accepted dirty `styles.xml` non-empty `cellStyle` 직접 자식 이름/attr-map을 typed styles summary에 포함해서 cell style extension child drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1421 DONE` xf child sequence and attr-map typed preservation
  - 범위: accepted dirty `styles.xml` `cellStyleXfs`/`cellXfs`의 `xf` 직접 자식 sequence와 attr-map을 typed styles summary에 포함해서 alignment/protection order 및 unknown xf child drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1422 DONE` style entry attr-map typed preservation
  - 범위: accepted dirty `styles.xml` `font`/`fill`/`border`/`dxf` entry 자체 attr-map을 typed styles summary와 회귀 테스트로 고정해서 entry-level extra attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1423 DONE` styles extLst child attr-map typed preservation
  - 범위: accepted dirty `styles.xml` 루트 `extLst` direct child 이름/attr-map을 typed styles summary에 포함해서 ext child order/attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1424 DONE` styles extLst nested child attr-map typed preservation
  - 범위: accepted dirty `styles.xml` 루트 `extLst` direct child 아래 한 단계 nested child 이름/attr-map을 typed styles summary에 포함해서 ext payload order/attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1425 DONE` theme extLst child attr-map typed preservation
  - 범위: accepted dirty `theme1.xml` 루트 `extLst` direct child 이름/attr-map을 typed theme summary에 포함해서 theme extension child order/attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1426 DONE` styles extLst great-grandchild attr-map typed preservation
  - 범위: accepted dirty `styles.xml` 루트 `extLst` payload leaf 한 단계 더 깊은 이름/attr-map을 typed styles summary에 포함해서 ext payload leaf order/attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1427 DONE` fill gradient stop color typed preservation
  - 범위: accepted dirty `styles.xml` `fill > gradientFill > stop > color` 경로의 이름/attr-map을 typed styles summary에 포함해서 gradient stop color drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1428 DONE` styles extLst great-great-grandchild attr-map typed preservation
  - 범위: accepted dirty `styles.xml` 루트 `extLst` payload leaf 아래 한 단계 더 깊은 이름/attr-map을 typed styles summary에 포함해서 ext payload branch leaf order/attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1429 DONE` styles extLst subtree text typed preservation
  - 범위: accepted dirty `styles.xml` 루트 `extLst`의 direct child, nested child, great-grandchild text와 CDATA를 typed styles summary에 포함해서 subtree text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1430 DONE` styles extLst great-great-grandchild text typed preservation
  - 범위: accepted dirty `styles.xml` 루트 `extLst` payload branch leaf 아래 한 단계 더 깊은 text와 CDATA를 typed styles summary에 포함해서 deepest tracked subtree text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1431 DONE` styles extLst container text typed preservation
  - 범위: accepted dirty `styles.xml` 루트 `extLst` 컨테이너 자체의 plain text와 CDATA를 typed styles summary에 포함해서 container-level mixed text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1432 DONE` xf extLst child attr-map typed preservation
  - 범위: accepted dirty `styles.xml`의 `cellStyleXfs/cellXfs > xf > extLst` direct child 이름/attr-map을 typed styles summary에 포함해서 xf extension child order/attr drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1433 DONE` xf extLst child text typed preservation
  - 범위: accepted dirty `styles.xml`의 `cellStyleXfs/cellXfs > xf > extLst` direct child text와 CDATA를 typed styles summary에 포함해서 xf extension child text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1434 DONE` xf extLst nested child typed preservation
  - 범위: accepted dirty `styles.xml`의 `cellStyleXfs/cellXfs > xf > extLst > * > *` nested child 이름/attr-map/text와 CDATA를 typed styles summary에 포함해서 xf extension nested child drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1435 DONE` xf extLst great-grandchild typed preservation
  - 범위: accepted dirty `styles.xml`의 `cellStyleXfs/cellXfs > xf > extLst > * > * > *` great-grandchild 이름/attr-map/text와 CDATA를 typed styles summary에 포함해서 xf extension payload leaf drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1436 DONE` xf extLst great-great-grandchild typed preservation
  - 범위: accepted dirty `styles.xml`의 `cellStyleXfs/cellXfs > xf > extLst > * > * > * > *` great-great-grandchild 이름/attr-map/text와 CDATA를 typed styles summary에 포함해서 xf extension deepest payload leaf drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1437 DONE` theme extLst child text typed preservation
  - 범위: accepted dirty `theme1.xml` 루트 `extLst` direct child text와 CDATA를 typed theme summary에 포함해서 theme extension child text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1438 DONE` theme extLst nested child typed preservation
  - 범위: accepted dirty `theme1.xml` 루트 `extLst > * > *` nested child 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension nested child drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1439 DONE` styles colors container text typed preservation
  - 범위: accepted dirty `styles.xml`의 `styleSheet > colors` 컨테이너 plain text와 CDATA를 typed styles summary에 포함해서 colors mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1440 DONE` styles colors child text typed preservation
  - 범위: accepted dirty `styles.xml`의 `styleSheet > colors > indexedColors|mruColors` direct child plain text와 CDATA를 typed styles summary에 포함해서 colors child mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1441 DONE` styles colors nested child text typed preservation
  - 범위: accepted dirty `styles.xml`의 `styleSheet > colors > indexedColors > rgbColor` 와 `mruColors > color` nested child plain text와 CDATA를 typed styles summary에 포함해서 colors nested-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1442 DONE` fills child text typed preservation
  - 범위: accepted dirty `styles.xml`의 `fills/fill > patternFill|gradientFill` direct child plain text와 CDATA를 typed styles summary에 포함해서 fill child mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1443 DONE` fills nested child text typed preservation
  - 범위: accepted dirty `styles.xml`의 `fills/fill/patternFill > fgColor|bgColor` nested child plain text와 CDATA를 typed styles summary에 포함해서 fill nested child mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1444 DONE` fills gradient stop color text typed preservation
  - 범위: accepted dirty `styles.xml`의 `fills/fill/gradientFill > stop > color` leaf plain text와 CDATA를 typed styles summary에 포함해서 fill gradient leaf mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1445 DONE` borders nested child text typed preservation
  - 범위: accepted dirty `styles.xml`의 `borders/border/* > color` nested child plain text와 CDATA를 typed styles summary에 포함해서 border nested child mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1446 DONE` dxf nested child text typed preservation
  - 범위: accepted dirty `styles.xml`의 `dxfs/dxf/* > color|name` nested child plain text와 CDATA를 typed styles summary에 포함해서 dxf nested child mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1447 DONE` theme clrScheme nested child text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `clrScheme > * > sysClr|srgbClr` nested child plain text와 CDATA를 typed theme summary에 포함해서 clrScheme nested child mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1448 DONE` theme root text typed preservation
  - 범위: accepted dirty `theme1.xml` 루트 `<theme>` mixed plain text와 CDATA를 typed theme summary에 포함해서 theme root mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1449 DONE` theme fontScheme nested child text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `fontScheme > * > latin|font` nested child plain text와 CDATA를 typed theme summary에 포함해서 fontScheme nested child mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1450 DONE` theme fmtScheme nested child text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `fmtScheme > * > solidFill|ln|effectStyle` nested child plain text와 CDATA를 typed theme summary에 포함해서 fmtScheme nested child mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1451 DONE` theme fmtScheme grandchild text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `fmtScheme > fillStyleLst > solidFill > schemeClr` grandchild plain text와 CDATA를 typed theme summary에 포함해서 fmtScheme grandchild mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1452 DONE` theme fmtScheme great-grandchild text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `fmtScheme > fillStyleLst > solidFill > schemeClr > tint` great-grandchild plain text와 CDATA를 typed theme summary에 포함해서 fmtScheme great-grandchild mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1453 DONE` theme fmtScheme fill color transform sequence text preservation
  - 범위: accepted dirty `theme1.xml`의 `fmtScheme > fillStyleLst > solidFill > schemeClr > tint|satMod` great-grandchild sequence plain text와 CDATA를 typed theme summary에 포함해서 fill color sibling-transform text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1454 DONE` theme fmtScheme effect great-grandchild text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `fmtScheme > effectStyleLst > effectStyle > effectLst > outerShdw` great-grandchild plain text와 CDATA를 typed theme summary에 포함해서 effect branch mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1455 DONE` theme fmtScheme bgFill great-grandchild text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `fmtScheme > bgFillStyleLst > gradFill > gsLst > gs` great-grandchild plain text와 CDATA를 typed theme summary에 포함해서 bgFill branch mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1456 DONE` theme fmtScheme effect schemeClr text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `fmtScheme > effectStyleLst > effectStyle > effectLst > outerShdw > schemeClr` great-great-grandchild plain text와 CDATA를 typed theme summary에 포함해서 effect color leaf mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1457 DONE` theme fmtScheme bgFill schemeClr text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `fmtScheme > bgFillStyleLst > gradFill > gsLst > gs > schemeClr` great-great-grandchild plain text와 CDATA를 typed theme summary에 포함해서 bgFill color leaf mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1458 DONE` theme fmtScheme effect schemeClr name preservation
  - 범위: accepted dirty `theme1.xml`의 `fmtScheme > effectStyleLst > effectStyle > effectLst > outerShdw > schemeClr` great-great-grandchild tag-name drift를 dirty save 회귀로 고정해서 `schemeClr -> srgbClr` 치환을 fail-fast로 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1459 DONE` theme fmtScheme effect schemeClr set preservation
  - 범위: accepted dirty `theme1.xml`의 `fmtScheme > effectStyleLst > effectStyle > effectLst > outerShdw > schemeClr` great-great-grandchild set drift를 dirty save 회귀로 고정해서 color leaf 제거를 fail-fast로 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1460 DONE` theme fmtScheme bgFill schemeClr name preservation
  - 범위: accepted dirty `theme1.xml`의 `fmtScheme > bgFillStyleLst > gradFill > gsLst > gs > schemeClr` great-great-grandchild tag-name drift를 dirty save 회귀로 고정해서 `schemeClr -> srgbClr` 치환을 fail-fast로 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1461 DONE` theme fmtScheme bgFill schemeClr set preservation
  - 범위: accepted dirty `theme1.xml`의 `fmtScheme > bgFillStyleLst > gradFill > gsLst > gs > schemeClr` great-great-grandchild set drift를 dirty save 회귀로 고정해서 color leaf 제거를 fail-fast로 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1462 DONE` styles dxf entry attr-map drift regression
  - 범위: accepted dirty `styles.xml`의 `dxfs > dxf` entry attr-map 일반 drift를 dirty save 회귀로 고정해서 direct `dxf` entry-level extra attr value 변경을 fail-fast로 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1463 DONE` styles fill entry attr-map drift regression
  - 범위: accepted dirty `styles.xml`의 `fills > fill` entry attr-map 일반 drift를 dirty save 회귀로 고정해서 direct `fill` entry-level extra attr value 변경을 fail-fast로 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1464 DONE` styles border entry attr-map drift regression
  - 범위: accepted dirty `styles.xml`의 `borders > border` entry attr-map 일반 drift를 dirty save 회귀로 고정해서 direct `border` entry-level extra attr value 변경을 fail-fast로 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1465 DONE` theme extraClrSchemeLst child typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extraClrSchemeLst > *` direct child 이름/attr-map/sequence를 typed theme summary에 포함해서 extra color scheme list child attr/name/set/order drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1466 DONE` theme custClrLst child typed preservation
  - 범위: accepted dirty `theme1.xml`의 `custClrLst > *` direct child 이름/attr-map/sequence를 typed theme summary에 포함해서 custom color list child attr/name/set/order drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1467 DONE` theme custClrLst nested child typed preservation
  - 범위: accepted dirty `theme1.xml`의 `custClrLst > custClr > *` nested child 이름/attr-map/sequence를 typed theme summary에 포함해서 custom color payload attr/name/set drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1468 DONE` theme extraClrSchemeLst nested child typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extraClrSchemeLst > extraClrScheme > clrScheme` nested child 이름/attr-map/sequence를 typed theme summary에 포함해서 extra color scheme payload attr/name/set drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1469 DONE` theme extraClrScheme clrScheme child typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extraClrSchemeLst > extraClrScheme > clrScheme > *` grandchild 이름/attr-map/sequence를 typed theme summary에 포함해서 extra color scheme leaf attr/name/set/order drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1470 DONE` theme extraClrScheme clrScheme nested child typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extraClrSchemeLst > extraClrScheme > clrScheme > * > *` nested child 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 extra color scheme value attr/name/set/text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1471 DONE` theme custom color nested value typed preservation
  - 범위: accepted dirty `theme1.xml`의 `custClrLst > custClr > * > *` grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 custom color payload attr/name/set/order/text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1472 DONE` theme custom color nested child text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `custClrLst > custClr > srgbClr|sysClr` plain text와 CDATA를 typed theme summary에 포함해서 custom color nested child mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1473 DONE` theme custom color entry text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `custClrLst > custClr` plain text와 CDATA를 typed theme summary에 포함해서 custom color entry mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1474 DONE` theme custom color container text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `custClrLst` plain text와 CDATA를 typed theme summary에 포함해서 custom color list container mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1475 DONE` theme extra color scheme list container text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extraClrSchemeLst` plain text와 CDATA를 typed theme summary에 포함해서 extra color scheme list container mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1476 DONE` theme extension list container text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst` plain text와 CDATA를 typed theme summary에 포함해서 theme extension list container mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1477 DONE` theme extension list great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > *` great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension payload leaf drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1478 DONE` theme extension list great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > *` great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension payload leaf-below-leaf drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1479 DONE` theme extension list great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > *` great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension deeper payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1480 DONE` theme extension list great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > *` great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension deepest payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1481 DONE` theme extension list great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > *` great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension ultra-deep payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1482 DONE` theme extension list great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > *` great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension deeper-than-ultra payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1483 DONE` theme extension list great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-9 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1484 DONE` theme extension list great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-10 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1485 DONE` theme extension list great-great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-11 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1486 DONE` theme extension list great-great-great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-12 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1487 DONE` theme extension list great-great-great-great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-13 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1488 DONE` theme extension list great-great-great-great-great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-14 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1489 DONE` theme extension list great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-15 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1490 DONE` theme extension list great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-16 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1491 DONE` theme extension list great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-17 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1492 DONE` theme extension list great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-18 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1493 DONE` theme extension list great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-19 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1494 DONE` theme extension list great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-20 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1495 DONE` theme extension list great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-21 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1496 DONE` theme extension list great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild typed preservation
  - 범위: accepted dirty `theme1.xml`의 `extLst > ext > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > * > *` great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-great-grandchild 이름/attr-map/text와 CDATA를 typed theme summary에 포함해서 theme extension depth-22 payload drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1497 DONE` themeElements container text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `<themeElements>` container text와 CDATA를 typed theme summary에 포함해서 themeElements container text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1498 DONE` theme scheme container text typed preservation
  - 범위: accepted dirty `theme1.xml`의 `<clrScheme>`, `<fontScheme>`, `<fmtScheme>` container text와 CDATA를 typed theme summary에 포함해서 scheme container text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1499 DONE` styles root text typed preservation
  - 범위: accepted dirty `styles.xml` root `<styleSheet>` mixed plain text와 CDATA를 typed styles summary에 포함해서 root mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1500 DONE` styles fonts container text typed preservation
  - 범위: accepted dirty `styles.xml`의 `<fonts>` container text와 CDATA를 typed styles summary에 포함해서 fonts container mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1501 DONE` themeElements container attr-map drift regression
  - 범위: `theme1.xml` fixture의 `<a:themeElements custom="elements">` attr value가 drift할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, 이미 수집 중인 root-child attr-map typed preservation이 themeElements sibling에도 대칭적으로 적용되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1502 DONE` styles numFmts container text typed preservation
  - 범위: accepted dirty `styles.xml`의 `<numFmts>` container text와 CDATA를 typed styles summary에 포함해서 numFmts container mixed-text drift를 save 전에 차단
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1503 DONE` theme fontScheme container attr-map drift regression
  - 범위: `theme1.xml` fixture의 `<a:fontScheme custom="font">` attr value가 drift할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, 이미 수집 중인 themeElements child attr-map typed preservation이 fontScheme sibling에도 대칭적으로 적용되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1504 DONE` theme formatScheme container attr-map drift regression
  - 범위: `theme1.xml` fixture의 `<a:fmtScheme custom="fmt">` attr value가 drift할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, 이미 수집 중인 themeElements child attr-map typed preservation이 fmtScheme sibling에도 대칭적으로 적용되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1505 DONE` theme objectDefaults attr-map drift regression
  - 범위: `theme1.xml` fixture의 `<a:objectDefaults custom="object"/>` attr value가 drift할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, 이미 수집 중인 root-child attr-map typed preservation이 objectDefaults sibling에도 대칭적으로 적용되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1506 DONE` theme extraClrSchemeLst container attr-map drift regression
  - 범위: optional root fixture의 `<a:extraClrSchemeLst custom="extra">` attr value가 drift할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, optional root sibling attr-map typed preservation이 extraClrSchemeLst container에도 대칭적으로 적용되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1507 DONE` theme custClrLst container attr-map drift regression
  - 범위: optional root fixture의 `<a:custClrLst custom="custom">` attr value가 drift할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, optional root sibling attr-map typed preservation이 custClrLst container에도 대칭적으로 적용되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1508 DONE` theme extLst container attr-map drift regression
  - 범위: optional root fixture의 `<a:extLst custom="themeExtLst">` attr value가 drift할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, optional root sibling attr-map typed preservation이 extLst container에도 대칭적으로 적용되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1509 DONE` theme extLst container extra-attr removal regression
  - 범위: optional root fixture의 `<a:extLst custom="themeExtLst">`에서 extra attr를 제거할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, optional root sibling attr-map preservation의 key-deletion 대칭을 extLst container에도 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1510 DONE` theme custClrLst container extra-attr removal regression
  - 범위: optional root fixture의 `<a:custClrLst custom="custom">`에서 extra attr를 제거할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, optional root sibling attr-map preservation의 key-deletion 대칭을 custClrLst container에도 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1511 DONE` theme extraClrSchemeLst child extra-attr removal regression
  - 범위: optional root fixture의 `<a:extraClrScheme name="Extra One"/>`에서 child attr를 제거할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, extraClrSchemeLst child attr-map preservation의 key-deletion 대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1512 DONE` theme custClrLst child extra-attr removal regression
  - 범위: optional root fixture의 `<a:custClr name="Custom One"/>`에서 child attr를 제거할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, custClrLst child attr-map preservation의 key-deletion 대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1513 DONE` theme extraClrSchemeLst nested child extra-attr removal regression
  - 범위: optional root fixture의 `<a:clrScheme name="Office"/>`에서 nested child attr를 제거할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, extraClrSchemeLst nested child attr-map preservation의 key-deletion 대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1514 DONE` theme custClrLst nested child extra-attr removal regression
  - 범위: optional root fixture의 nested child `<a:sysClr val="windowText" lastClr="000000"/>`에서 extra attr를 제거할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, custClrLst nested child attr-map preservation의 key-deletion 대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1515 DONE` theme extraClrSchemeLst grandchild extra-attr removal regression
  - 범위: optional root fixture의 grandchild `<a:dk1 phase="dark"/>`에서 extra attr를 제거할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, extraClrSchemeLst grandchild attr-map preservation의 key-deletion 대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1516 DONE` theme custClrLst grandchild extra-attr removal regression
  - 범위: optional root fixture의 grandchild `<a:alpha val="50000"/>`에서 extra attr를 제거할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, custClrLst grandchild attr-map preservation의 key-deletion 대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1517 DONE` theme extraClrSchemeLst great-grandchild extra-attr removal regression
  - 범위: optional root fixture의 great-grandchild `<a:sysClr val="windowText" lastClr="000000"/>`에서 extra attr를 제거할 때 dirty save가 fail-fast로 막히는지 회귀를 추가해서, extraClrSchemeLst great-grandchild attr-map preservation의 key-deletion 대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1518 DONE` theme extraClrScheme grandchild without phase attr load mirror
  - 범위: `extraClrSchemeLst` grandchild fixture의 `<a:dk1 phase="dark"/>`에서 `phase` attr를 제거한 입력을 load했을 때 theme summary가 빈 attr-map으로 그대로 수집하는지 회귀를 추가해서, 이미 닫힌 save key-deletion 회귀와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1519 DONE` theme custClr grandchild without val attr load mirror
  - 범위: `custClrLst` grandchild fixture의 `<a:alpha val="50000"/>`에서 `val` attr를 제거한 입력을 load했을 때 theme summary가 빈 attr-map으로 그대로 수집하는지 회귀를 추가해서, 이미 닫힌 save key-deletion 회귀와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1520 DONE` theme extraClrScheme nested child without name attr load mirror
  - 범위: `extraClrSchemeLst` nested child fixture의 `<a:clrScheme name="Office"/>`에서 `name` attr를 제거한 입력을 load했을 때 theme summary가 빈 attr-map으로 그대로 수집하는지 회귀를 추가해서, 이미 닫힌 save key-deletion 회귀와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1521 DONE` theme custClr nested child without lastClr attr load mirror
  - 범위: `custClrLst` nested child fixture의 `<a:sysClr val="windowText" lastClr="000000"/>`에서 `lastClr` attr를 제거한 입력을 load했을 때 theme summary가 축소된 attr-map으로 그대로 수집하는지 회귀를 추가해서, 이미 닫힌 save key-deletion 회귀와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1522 DONE` theme extraClrScheme child without name attr load mirror
  - 범위: `extraClrSchemeLst` child fixture의 `<a:extraClrScheme name="Extra One"/>`에서 `name` attr를 제거한 입력을 load했을 때 theme summary가 빈 attr-map으로 그대로 수집하는지 회귀를 추가해서, 이미 닫힌 save key-deletion 회귀와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1523 DONE` theme custClr child without name attr load mirror
  - 범위: `custClrLst` child fixture의 `<a:custClr name="Custom One"/>`에서 `name` attr를 제거한 입력을 load했을 때 theme summary가 빈 attr-map으로 그대로 수집하는지 회귀를 추가해서, 이미 닫힌 save key-deletion 회귀와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1524 DONE` theme extraClrSchemeLst grandchild positive dirty-save mirror
  - 범위: `extraClrSchemeLst` grandchild fixture를 dirty save해도 theme XML이 byte-for-byte 보존되는지 positive mirror를 추가해서, 같은 branch에서 이미 닫힌 save reject/load mirror 회귀와 preserve-path를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1525 DONE` theme custClrLst grandchild positive dirty-save mirror
  - 범위: `custClrLst` grandchild fixture를 dirty save해도 theme XML이 byte-for-byte 보존되는지 positive mirror를 추가해서, 같은 branch에서 이미 닫힌 save reject/load mirror 회귀와 preserve-path를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1526 DONE` theme extraClrSchemeLst child positive dirty-save mirror
  - 범위: `extraClrSchemeLst` child fixture를 dirty save해도 theme XML이 byte-for-byte 보존되는지 positive mirror를 추가해서, 같은 branch에서 이미 닫힌 save reject/load mirror 회귀와 preserve-path를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1527 DONE` theme custClrLst child positive dirty-save mirror
  - 범위: `custClrLst` child fixture를 dirty save해도 theme XML이 byte-for-byte 보존되는지 positive mirror를 추가해서, 같은 branch에서 이미 닫힌 save reject/load mirror 회귀와 preserve-path를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1528 DONE` theme extraClrSchemeLst nested-child positive dirty-save mirror
  - 범위: `extraClrSchemeLst` nested-child fixture를 dirty save해도 theme XML이 byte-for-byte 보존되는지 positive mirror를 추가해서, 같은 branch에서 이미 닫힌 save reject/load mirror 회귀와 preserve-path를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1529 DONE` theme custClrLst nested-child positive dirty-save mirror
  - 범위: `custClrLst` nested-child fixture를 dirty save해도 theme XML이 byte-for-byte 보존되는지 positive mirror를 추가해서, 같은 branch에서 이미 닫힌 save reject/load mirror 회귀와 preserve-path를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1530 DONE` theme extraClrSchemeLst great-grandchild positive dirty-save mirror
  - 범위: `extraClrSchemeLst` great-grandchild fixture를 dirty save해도 theme XML이 byte-for-byte 보존되는지 positive mirror를 추가해서, 같은 branch에서 이미 닫힌 save reject/load mirror 회귀와 preserve-path를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1531 DONE` theme extraClrSchemeLst great-grandchild without lastClr attr load mirror
  - 범위: `extraClrSchemeLst` great-grandchild fixture의 `<a:sysClr val="windowText" lastClr="000000"/>`에서 `lastClr` attr를 제거한 입력을 load했을 때 theme summary가 축소된 attr-map으로 그대로 수집하는지 회귀를 추가해서, 이미 닫힌 save key-deletion 회귀와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1532 DONE` theme extLst childful no-custom attr load mirror
  - 범위: child-bearing `extLst` fixture의 `<a:extLst custom="themeExtLst">`에서 `custom` attr를 제거한 입력을 load했을 때 root child attr-map이 빈 map으로 수집되고 child attr-map은 그대로 보존되는지 회귀를 추가해서, 이미 닫힌 save key-deletion 회귀와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1533 DONE` theme extLst childful no-custom positive dirty-save mirror
  - 범위: child-bearing no-custom `extLst` fixture를 dirty save해도 theme XML이 byte-for-byte 보존되는지 positive mirror를 추가해서, 같은 branch에서 이미 닫힌 save reject/load mirror 회귀와 preserve-path를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1534 DONE` theme extraClrSchemeLst great-grandchild sysClr without val attr load mirror
  - 범위: `extraClrSchemeLst` great-grandchild fixture의 `<a:sysClr val="windowText" lastClr="000000"/>`에서 `val` attr를 제거한 입력을 load했을 때 theme summary가 축소된 attr-map으로 그대로 수집하는지 회귀를 추가해서, 이미 닫힌 save key-deletion 회귀와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1535 DONE` theme extraClrSchemeLst great-grandchild srgbClr without val attr load mirror
  - 범위: `extraClrSchemeLst` great-grandchild fixture의 `<a:srgbClr val="FFFFFF"/>`에서 `val` attr를 제거한 입력을 load했을 때 theme summary가 빈 attr-map으로 그대로 수집하는지 회귀를 추가해서, 같은 leaf-depth attr-map 축소 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1536 DONE` theme extraClrSchemeLst great-grandchild without lastClr attr positive dirty-save mirror
  - 범위: `extraClrSchemeLst` great-grandchild fixture의 `<a:sysClr val="windowText" lastClr="000000"/>`에서 `lastClr` attr를 제거한 입력을 dirty save해도 theme XML이 byte-for-byte 보존되는지 positive mirror를 추가해서, 이미 닫힌 load mirror와 save reject 회귀를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1537 DONE` theme extraClrSchemeLst great-grandchild sysClr without val attr positive dirty-save mirror
  - 범위: `extraClrSchemeLst` great-grandchild fixture의 첫 `<a:sysClr>`에서 `val` attr를 제거한 입력을 dirty save해도 attr-less leaf가 byte-for-byte 보존되는지 positive mirror를 추가해서, 바로 직전에 닫힌 load mirror와 기존 save drift 회귀를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1538 DONE` theme extraClrSchemeLst great-grandchild srgbClr without val attr positive dirty-save mirror
  - 범위: `extraClrSchemeLst` great-grandchild fixture의 `<a:srgbClr val="FFFFFF"/>`를 attr-less leaf로 줄인 입력을 dirty save해도 theme XML이 그대로 유지되는지 positive mirror를 추가해서, 1535 load mirror와 같은 leaf-depth preserve-path를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1539 DONE` theme custClrLst child without name attr positive dirty-save mirror
  - 범위: `custClrLst` child fixture의 첫 `<a:custClr name="Custom One"/>`에서 `name` attr를 제거한 입력을 dirty save해도 theme XML이 byte-for-byte 보존되는지 positive mirror를 추가해서, 기존 load mirror와 save reject 회귀를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1540 DONE` theme custClrLst nested child without lastClr attr positive dirty-save mirror
  - 범위: `custClrLst` nested child fixture의 `<a:sysClr val="windowText" lastClr="000000"/>`에서 `lastClr` attr를 제거한 입력을 dirty save해도 attr-map 축소 상태가 byte-for-byte 보존되는지 positive mirror를 추가해서, 이미 닫힌 load mirror와 save reject 회귀를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1541 DONE` theme custClrLst grandchild without val attr positive dirty-save mirror
  - 범위: `custClrLst` grandchild fixture의 `<a:alpha val="50000"/>`를 attr-less leaf로 줄인 입력을 dirty save해도 theme XML이 그대로 유지되는지 positive mirror를 추가해서, 같은 depth의 load mirror와 save reject 회귀를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1542 DONE` styles tableStyle child without custom attr load mirror
  - 범위: `tableStyle` child fixture의 `firstColumnStripe` child에서 `custom` attr를 제거한 입력을 load했을 때 styles summary가 축소된 child attr-map으로 그대로 수집되는지 회귀를 추가해서, 기존 save reject와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1543 DONE` styles tableStyle child without custom attr positive dirty-save mirror
  - 범위: 같은 `tableStyle` child attr-less fixture를 dirty save해도 `styles.xml`이 byte-for-byte 보존되는지 positive mirror를 추가해서, 방금 닫은 load mirror와 기존 key-deletion save reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1544 DONE` styles cellStyle child without custom attr load mirror
  - 범위: `cellStyle` child fixture의 `<extLst custom="cell"/>`에서 `custom` attr를 제거한 입력을 load했을 때 child attr-map이 빈 map으로 수집되는지 회귀를 추가해서, 기존 save reject와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1545 DONE` styles cellStyle child without custom attr positive dirty-save mirror
  - 범위: 같은 attr-less `cellStyle` child fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1544 load mirror와 기존 extra-attr deletion save reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1546 DONE` styles extLst child without custom attr load mirror
  - 범위: stylesheet `extLst` child fixture의 첫 `<ext ... custom="one"/>`에서 `custom` attr를 제거한 입력을 load했을 때 child attr-map이 축소된 형태로 그대로 수집되는지 회귀를 추가해서, 기존 save reject와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1547 DONE` styles extLst child without custom attr positive dirty-save mirror
  - 범위: 같은 attr-less `extLst` child fixture를 dirty save해도 `styles.xml`이 byte-for-byte 보존되는지 positive mirror를 추가해서, 1546 load mirror와 existing deletion save reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1548 DONE` styles extLst nested child without preserved attr load mirror
  - 범위: stylesheet `extLst` nested child fixture의 첫 `<payload preserved="yes"/>`에서 `preserved` attr를 제거한 입력을 load했을 때 nested child attr-map이 빈 map으로 수집되는지 회귀를 추가해서, 기존 save reject와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1549 DONE` styles extLst nested child without preserved attr positive dirty-save mirror
  - 범위: 같은 attr-less nested-child fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1548 load mirror와 deletion save reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1550 DONE` styles extLst great-grandchild without custom attr load mirror
  - 범위: stylesheet `extLst` great-grandchild fixture의 첫 `<leaf custom="x"/>`에서 `custom` attr를 제거한 입력을 load했을 때 great-grandchild attr-map이 빈 map으로 축소 수집되는지 회귀를 추가해서, 기존 save reject와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1551 DONE` styles extLst great-grandchild without custom attr positive dirty-save mirror
  - 범위: 같은 attr-less great-grandchild fixture를 dirty save해도 `styles.xml`이 byte-for-byte 보존되는지 positive mirror를 추가해서, 1550 load mirror와 deletion save reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1552 DONE` styles extLst great-great-grandchild without code attr load mirror
  - 범위: stylesheet `extLst` great-great-grandchild fixture의 첫 `<bud code="alpha"/>`에서 `code` attr를 제거한 입력을 load했을 때 deepest attr-map이 빈 map으로 수집되는지 회귀를 추가해서, 기존 save reject와 load mirror를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1553 DONE` styles extLst great-great-grandchild without code attr positive dirty-save mirror
  - 범위: 같은 attr-less great-great-grandchild fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1552 load mirror와 deletion save reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1554 DONE` theme extLst great-grandchild without custom attr load mirror
  - 범위: theme `extLst` great-grandchild fixture의 첫 `<a:leaf custom="x"/>`에서 `custom` attr를 제거한 입력을 load했을 때 great-grandchild attr-map이 빈 map으로 축소 수집되는지 회귀를 추가해서, 기존 save reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1555 DONE` theme extLst great-grandchild without custom attr positive dirty-save mirror
  - 범위: 같은 attr-less great-grandchild fixture를 dirty save해도 `theme1.xml`이 byte-for-byte 보존되는지 positive mirror를 추가해서, 1554 load mirror와 existing attr-map drift reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1556 DONE` theme extLst great-great-grandchild without code attr load mirror
  - 범위: theme `extLst` great-great-grandchild fixture의 첫 `<a:bud code="alpha"/>`에서 `code` attr를 제거한 입력을 load했을 때 deepest attr-map이 빈 map으로 수집되는지 회귀를 추가해서, 기존 save reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1557 DONE` theme extLst great-great-grandchild without code attr positive dirty-save mirror
  - 범위: 같은 attr-less great-great-grandchild fixture를 dirty save해도 `theme1.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1556 load mirror와 existing attr-map drift reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1558 DONE` xf extLst child extra-attr removal regression
  - 범위: `xf` extension-list child fixture의 첫 `<ext uri="urn:style1" custom="styleOne"/>`에서 `custom` attr를 제거한 입력을 save했을 때 typed styles summary drift를 fail-fast로 잡는 reject 회귀를 추가해서, 기존 attr-map drift/order/text 회귀와 key-deletion 축을 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1559 DONE` xf extLst child without custom attr load mirror
  - 범위: 같은 attr-less `xf` extension-list child fixture를 load했을 때 첫 child attr-map이 `{ uri }`로 축소 수집되는지 회귀를 추가해서, 방금 닫은 save reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1560 DONE` xf extLst child without custom attr positive dirty-save mirror
  - 범위: 같은 attr-less `xf` extension-list child fixture를 dirty save해도 `styles.xml`이 byte-for-byte 보존되는지 positive mirror를 추가해서, 1559 load mirror와 1558 reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1561 DONE` xf extLst nested child extra-attr removal regression
  - 범위: `xf` extension-list nested child fixture의 첫 `<payload preserved="yes">...`에서 `preserved` attr를 제거한 입력을 save했을 때 typed styles summary drift를 잡는 reject 회귀를 추가해서, 기존 nested attr/name/text 회귀와 key-deletion 축을 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1562 DONE` xf extLst nested child without preserved attr load mirror
  - 범위: 같은 attr-less nested-child fixture를 load했을 때 첫 nested child attr-map이 빈 map으로 수집되는지 회귀를 추가해서, 1561 reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1563 DONE` xf extLst nested child without preserved attr positive dirty-save mirror
  - 범위: 같은 attr-less nested-child fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1562 load mirror와 1561 reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1564 DONE` fill nested child without rgb attr load mirror
  - 범위: fill nested-child fixture의 `<fgColor rgb="FFFF0000"/>`에서 `rgb` attr를 제거한 입력을 load했을 때 nested child attr-map이 빈 map으로 수집되는지 회귀를 추가해서, 기존 rgb-removal save reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1565 DONE` fill nested child without rgb attr positive dirty-save mirror
  - 범위: 같은 attr-less fill nested-child fixture를 dirty save해도 `styles.xml`이 byte-for-byte 보존되는지 positive mirror를 추가해서, 1564 load mirror와 existing rgb-removal reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1566 DONE` border nested child without rgb attr load mirror
  - 범위: border nested-child fixture의 `<color rgb="FFFF0000"/>`에서 `rgb` attr를 제거한 입력을 load했을 때 first nested color attr-map이 빈 map으로 수집되는지 회귀를 추가해서, 기존 rgb-removal save reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1567 DONE` border nested child without rgb attr positive dirty-save mirror
  - 범위: 같은 attr-less border nested-child fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1566 load mirror와 existing rgb-removal reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1568 DONE` dxf nested child without rgb attr load mirror
  - 범위: dxf nested-child fixture의 `<color rgb="FFFF0000"/>`에서 `rgb` attr를 제거한 입력을 load했을 때 nested child attr-map이 빈 map으로 수집되는지 회귀를 추가해서, 기존 rgb-removal save reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1569 DONE` dxf nested child without rgb attr positive dirty-save mirror
  - 범위: 같은 attr-less dxf nested-child fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1568 load mirror와 existing rgb-removal reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1570 DONE` fill gradient stop color without rgb attr load mirror
  - 범위: gradient fill stop fixture의 `<color rgb="FFFF0000"/>`에서 `rgb` attr를 제거한 입력을 load했을 때 stop grandchild attr-map이 빈 map으로 수집되는지 회귀를 추가해서, 기존 rgb-removal save reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1571 DONE` fill gradient stop color without rgb attr positive dirty-save mirror
  - 범위: 같은 attr-less gradient stop color fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1570 load mirror와 existing rgb-removal reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1572 DONE` fill gradient stop position attr removal regression
  - 범위: gradient fill stop fixture의 `<stop position="0">`에서 `position` attr를 제거한 채 dirty save를 시도하면 typed styles summary drift를 감지하고 저장을 거부하는 회귀를 추가해서, stop nested-child attr-set 변경도 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1573 DONE` fill gradient stop without position attr load mirror
  - 범위: 같은 attr-less gradient stop fixture를 load했을 때 stop nested child attr-map이 빈 map으로 수집되는지 회귀를 추가해서, 1572 reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1574 DONE` fill gradient stop without position attr positive dirty-save mirror
  - 범위: 같은 attr-less gradient stop fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1573 load mirror와 1572 reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1575 DONE` fill gradient stop color baseline positive dirty-save mirror
  - 범위: canonical gradient stop color fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 baseline preserve 회귀를 추가해서, 34860 load attr-map coverage와 existing attrs-drift reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1576 DONE` tableStyle child attr-map baseline positive dirty-save mirror
  - 범위: tableStyle child entry fixture를 dirty save해도 `styles.xml`이 그대로 유지되는 baseline preserve 회귀를 추가해서, existing child attr-map load/reject 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1577 DONE` style entry attr-map baseline positive dirty-save mirror
  - 범위: style entry attr-map fixture를 dirty save해도 `styles.xml`이 그대로 유지되는 baseline preserve 회귀를 추가해서, existing font/fill/border/dxf entry attr-map load/reject 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1578 DONE` font child without val attr load mirror
  - 범위: `workbook_with_styles_and_theme_bytes()`의 `<name val="Calibri"/>`에서 `val` attr를 제거한 입력을 load했을 때 두 번째 font child attr-map이 빈 map으로 수집되는지 회귀를 추가해서, existing val-removal reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1579 DONE` font child without val attr positive dirty-save mirror
  - 범위: 같은 attr-less font child fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1578 load mirror와 existing val-removal reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1580 DONE` fill child without patternType attr load mirror
  - 범위: `workbook_with_styles_and_theme_bytes()`의 두 번째 `<patternFill patternType="gray125"/>`에서 `patternType` attr를 제거한 입력을 load했을 때 두 번째 fill child attr-map이 빈 map으로 수집되는지 회귀를 추가해서, existing patternType-removal reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1581 DONE` fill child without patternType attr positive dirty-save mirror
  - 범위: 같은 attr-less fill child fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1580 load mirror와 existing patternType-removal reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1582 DONE` border child without style attr load mirror
  - 범위: `workbook_with_border_children_bytes()`의 `<left style="thin"/>`에서 `style` attr를 제거한 입력을 load했을 때 첫 번째 border child attr-map이 빈 map으로 수집되는지 회귀를 추가해서, existing style-removal reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1583 DONE` border child without style attr positive dirty-save mirror
  - 범위: 같은 attr-less border child fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1582 load mirror와 existing style-removal reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1584 DONE` cellStyle child attr-map baseline positive dirty-save mirror
  - 범위: `workbook_with_cell_style_child_bytes()` baseline fixture를 dirty save해도 `styles.xml`이 그대로 유지되는 preserve 회귀를 추가해서, existing cellStyle child attr-map load/reject 축을 positive path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1585 DONE` themeElements container without custom attr load mirror
  - 범위: `workbook_with_theme_container_attrs_bytes()`의 `<a:themeElements custom="elements">`에서 `custom` attr를 제거한 입력을 load했을 때 첫 번째 root child attr-map만 빈 map으로 수집되는지 회귀를 추가해서, existing themeElements container attr-drift reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1586 DONE` themeElements container without custom attr positive dirty-save mirror
  - 범위: 같은 attr-less `themeElements` container fixture를 dirty save해도 `theme1.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1585 load mirror와 existing container-attr reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1587 DONE` xf child without custom attr load mirror
  - 범위: `workbook_with_xf_child_sequence_bytes()`의 `cellStyleXfs` 쪽 `<extLst custom="styleXf"/>`에서 `custom` attr를 제거한 입력을 load했을 때 해당 child attr-map만 빈 map으로 수집되는지 회귀를 추가해서, existing attr-removal reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1588 DONE` xf child without custom attr positive dirty-save mirror
  - 범위: 같은 attr-less `xf` child fixture를 dirty save해도 `styles.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1587 load mirror와 existing attr-removal reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1589 DONE` clrScheme container without custom attr load mirror
  - 범위: `workbook_with_theme_container_attrs_bytes()`의 `<a:clrScheme name="Office" custom="clr"/>`에서 `custom` attr를 제거한 입력을 load했을 때 첫 번째 `themeElements` child attr-map이 `name`만 남는지 회귀를 추가해서, existing color-scheme container attr-drift reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1590 DONE` clrScheme container without custom attr positive dirty-save mirror
  - 범위: 같은 attr-less `clrScheme` container fixture를 dirty save해도 `theme1.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1589 load mirror와 existing container-attr reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1591 DONE` fontScheme container without custom attr load mirror
  - 범위: `workbook_with_theme_container_attrs_bytes()`의 `<a:fontScheme name="Office" custom="font"/>`에서 `custom` attr를 제거한 입력을 load했을 때 두 번째 `themeElements` child attr-map이 `name`만 남는지 회귀를 추가해서, existing font-scheme container attr-drift reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1592 DONE` fontScheme container without custom attr positive dirty-save mirror
  - 범위: 같은 attr-less `fontScheme` container fixture를 dirty save해도 `theme1.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1591 load mirror와 existing container-attr reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1593 DONE` fmtScheme container without custom attr load mirror
  - 범위: `workbook_with_theme_container_attrs_bytes()`의 `<a:fmtScheme name="Office" custom="fmt"/>`에서 `custom` attr를 제거한 입력을 load했을 때 세 번째 `themeElements` child attr-map이 `name`만 남는지 회귀를 추가해서, existing format-scheme container attr-drift reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1594 DONE` fmtScheme container without custom attr positive dirty-save mirror
  - 범위: 같은 attr-less `fmtScheme` container fixture를 dirty save해도 `theme1.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1593 load mirror와 existing container-attr reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1595 DONE` objectDefaults container without custom attr load mirror
  - 범위: `workbook_with_theme_container_attrs_bytes()`의 `<a:objectDefaults custom="object"/>`에서 `custom` attr를 제거한 입력을 load했을 때 두 번째 root child attr-map만 빈 map으로 수집되는지 회귀를 추가해서, existing objectDefaults attr-removal reject와 load detail coverage를 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1596 DONE` objectDefaults container without custom attr positive dirty-save mirror
  - 범위: 같은 attr-less `objectDefaults` fixture를 dirty save해도 `theme1.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1595 load mirror와 existing objectDefaults attr-removal reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1597 DONE` theme root without custom attr load mirror
  - 범위: `workbook_with_theme_container_attrs_bytes()`의 root `<a:theme ... custom="theme">`에서 `custom` attr를 제거한 입력을 load했을 때 `root_attr_map`의 `custom`만 사라지고 child attr-maps는 그대로 유지되는지 회귀를 추가해서, root-level optional attr omission의 load detail을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1598 DONE` theme root extra attr removal regression
  - 범위: 같은 root attr-less fixture로 dirty save를 시도했을 때 typed theme summary drift를 감지하고 저장을 거부하는 회귀를 추가해서, root-level optional attr omission도 fail-fast로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1599 DONE` theme root without custom attr positive dirty-save mirror
  - 범위: 같은 attr-less theme root fixture를 dirty save해도 `theme1.xml`이 그대로 유지되는지 positive mirror를 추가해서, 1597 load mirror와 1598 reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1600 DONE` themeElements container extra attr removal regression
  - 범위: `workbook_with_theme_container_attrs_bytes()`의 `<a:themeElements custom="elements">`에서 `custom` attr를 제거한 dirty input을 저장할 때 typed theme summary drift로 fail-fast하는 회귀를 추가해서, existing attr-map drift reject와 1585/1586 attr-less symmetry 사이의 reject gap을 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1601 DONE` clrScheme container extra attr removal regression
  - 범위: 같은 fixture의 `<a:clrScheme name="Office" custom="clr">`에서 `custom` attr를 제거한 dirty input 저장을 거부하는 회귀를 추가해서, existing attr-map drift reject와 1589/1590 attr-less symmetry 사이의 reject gap을 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1602 DONE` fontScheme container extra attr removal regression
  - 범위: 같은 fixture의 `<a:fontScheme name="Office" custom="font">`에서 `custom` attr를 제거한 dirty input 저장을 거부하는 회귀를 추가해서, existing attr-map drift reject와 1591/1592 attr-less symmetry 사이의 reject gap을 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1603 DONE` fmtScheme container extra attr removal regression
  - 범위: 같은 fixture의 `<a:fmtScheme name="Office" custom="fmt">`에서 `custom` attr를 제거한 dirty input 저장을 거부하는 회귀를 추가해서, existing attr-map drift reject와 1593/1594 attr-less symmetry 사이의 reject gap을 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1604 DONE` extraClrScheme child without name attr positive dirty-save mirror
  - 범위: `workbook_with_theme_extra_color_scheme_list_children_bytes()`의 첫 `<a:extraClrScheme name="Extra One">`에서 `name` attr를 제거한 입력을 dirty save해도 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load omission mirror를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1605 DONE` extraClrScheme nested child without name attr positive dirty-save mirror
  - 범위: `workbook_with_theme_extra_color_scheme_list_nested_children_bytes()`의 첫 `<a:clrScheme name="Office">`에서 `name` attr를 제거한 입력을 dirty save해도 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing nested-child load omission mirror를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1606 DONE` theme extLst great-grandchild extra attr removal regression
  - 범위: `workbook_with_theme_extension_list_great_grandchildren_bytes()`의 `<a:node custom="x">`에서 `custom` attr를 제거한 dirty input 저장을 거부하는 회귀를 추가해서, existing attr-map/name/text drift 군과 load omission mirror 사이의 reject gap을 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1607 DONE` theme extLst great-great-grandchild extra attr removal regression
  - 범위: `workbook_with_theme_extension_list_great_great_grandchildren_bytes()`의 `<a:leaf code="alpha">`에서 `code` attr를 제거한 dirty input 저장을 거부하는 회귀를 추가해서, existing attr-map/name/text drift 군과 load omission mirror 사이의 reject gap을 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1608 DONE` theme extLst great-great-great-grandchild extra attr removal regression
  - 범위: `workbook_with_theme_extension_list_great_great_great_grandchildren_bytes()`의 `<a:bud note="i">`에서 `note` attr를 제거한 dirty input 저장을 거부하는 회귀를 추가해서, deeper theme extLst descendant omission도 같은 fail-fast 규칙으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1609 DONE` styles fonts container extra attr removal regression
  - 범위: `workbook_with_stylesheet_root_container_attrs_bytes()`의 `<fonts custom="fonts">`에서 `custom` attr를 제거한 dirty input 저장을 거부하는 회귀를 추가해서, existing attr-map/text drift 군과 root-container symmetry를 맞춤
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1610 DONE` styles dxfs container extra attr removal regression
  - 범위: 같은 helper의 `<dxfs count="0" custom="dxfs">`에서 `custom` attr를 제거한 dirty input 저장을 거부하는 회귀를 추가해서, existing attr-map/name/order drift 군과 root-container symmetry를 맞춤
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1611 DONE` styles extLst container extra attr removal regression
  - 범위: 같은 helper의 `<extLst custom="extLst">`에서 `custom` attr를 제거한 dirty input 저장을 거부하는 회귀를 추가해서, existing attr-map/name/text/order drift 군과 root-container symmetry를 맞춤
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1612 DONE` theme root text positive dirty-save mirror
  - 범위: `workbook_with_theme_root_text_bytes()` fixture를 dirty save해도 root plain-text+CDATA가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1613 DONE` themeElements text positive dirty-save mirror
  - 범위: `workbook_with_theme_elements_text_bytes()` fixture를 dirty save해도 `themeElements` container text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1614 DONE` theme scheme container text positive dirty-save mirror
  - 범위: `workbook_with_theme_scheme_container_text_bytes()` fixture를 dirty save해도 `clrScheme`/`fontScheme`/`fmtScheme` container text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1615 DONE` theme name omission positive dirty-save mirror
  - 범위: base `theme1.xml` fixture의 root `name="Office Theme"`를 제거한 입력을 dirty save해도 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load omission과 reject를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1616 DONE` extraClrScheme grandchild attr omission positive dirty-save mirror
  - 범위: `workbook_with_theme_extra_color_scheme_list_grandchildren_bytes()`의 첫 grandchild `phase="dark"`를 제거한 입력을 dirty save해도 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load omission과 reject 사이의 preserve gap을 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1617 DONE` theme extLst great-great-great-grandchild attr omission load mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_grandchildren_bytes()`의 첫 descendant `note="i"`를 제거한 입력을 load했을 때 typed attr-map에서 첫 항목만 비어 있게 수집되는지 회귀를 추가해서, deeper extLst descendant omission도 load-path에서 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1618 DONE` theme extLst great-great-great-grandchild attr omission positive dirty-save mirror
  - 범위: 같은 `note="i"` omission fixture를 dirty save해도 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing reject와 1617 load mirror를 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1619 DONE` styles root text positive dirty-save mirror
  - 범위: `workbook_with_stylesheet_root_text_bytes()` fixture를 dirty save해도 root plain-text+CDATA가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1620 DONE` styles fonts container text positive dirty-save mirror
  - 범위: `workbook_with_stylesheet_fonts_text_bytes()` fixture를 dirty save해도 `fonts` container text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1621 DONE` styles numFmts container text positive dirty-save mirror
  - 범위: `workbook_with_stylesheet_num_fmts_text_bytes()` fixture를 dirty save해도 `numFmts` container text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1622 DONE` styles colors container text positive dirty-save mirror
  - 범위: `workbook_with_stylesheet_colors_text_bytes()` fixture를 dirty save해도 `colors` container text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1623 DONE` styles extLst container text positive dirty-save mirror
  - 범위: `workbook_with_stylesheet_extension_list_container_text_bytes()` fixture를 dirty save해도 `extLst` container text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1624 DONE` styles colors child and nested-child text positive dirty-save mirror
  - 범위: `workbook_with_stylesheet_color_entries_text_bytes()` fixture를 dirty save해도 `colors` child/nested child plain-text+CDATA가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1625 DONE` styles extLst child and nested text positive dirty-save mirror
  - 범위: `workbook_with_stylesheet_extension_list_text_bytes()` fixture를 dirty save해도 `extLst` child/nested descendant text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1626 DONE` styles extLst great-great-grandchild text positive dirty-save mirror
  - 범위: `workbook_with_stylesheet_extension_list_great_great_grandchild_text_bytes()` fixture를 dirty save해도 deeper `extLst` great-great-grandchild text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1627 DONE` theme extLst container text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_container_text_bytes()` fixture를 dirty save해도 `theme1.xml`의 `extLst` container text가 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1628 DONE` theme extraClrSchemeLst container text positive dirty-save mirror
  - 범위: `workbook_with_theme_extra_color_scheme_list_container_text_bytes()` fixture를 dirty save해도 `extraClrSchemeLst` container text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1629 DONE` theme custClrLst container text positive dirty-save mirror
  - 범위: `workbook_with_theme_custom_color_list_container_text_bytes()` fixture를 dirty save해도 `custClrLst` container text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1630 DONE` theme extLst child text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_child_text_bytes()` fixture를 dirty save해도 `extLst` child text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1631 DONE` theme custClrLst child text positive dirty-save mirror
  - 범위: `workbook_with_theme_custom_color_list_child_text_bytes()` fixture를 dirty save해도 `custClrLst` child text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1632 DONE` theme custClrLst nested-child text positive dirty-save mirror
  - 범위: `workbook_with_theme_custom_color_list_nested_child_text_bytes()` fixture를 dirty save해도 `custClrLst` nested child text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1633 DONE` theme custClrLst grandchild text positive dirty-save mirror
  - 범위: `workbook_with_theme_custom_color_list_grandchild_text_bytes()` fixture를 dirty save해도 `custClrLst` grandchild text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1634 DONE` theme extraClrSchemeLst deeper text positive dirty-save mirror
  - 범위: `workbook_with_theme_extra_color_scheme_list_nested_child_text_bytes()` fixture를 dirty save해도 deeper `extraClrSchemeLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1635 DONE` theme extLst great-grandchild text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_grandchild_text_bytes()` fixture를 dirty save해도 `extLst` great-grandchild text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1636 DONE` theme extLst great-great-grandchild text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_grandchild_text_bytes()` fixture를 dirty save해도 `extLst` great-great-grandchild text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1637 DONE` theme extLst great-great-great-grandchild text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 deeper `extLst` great-great-great-grandchild text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1638 DONE` theme extLst fourth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 fourth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1639 DONE` theme extLst fifth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 fifth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1640 DONE` theme extLst sixth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 sixth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1641 DONE` theme extLst seventh-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 seventh-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1642 DONE` theme extLst eighth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 eighth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1643 DONE` theme extLst ninth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 ninth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1644 DONE` theme extLst tenth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 tenth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1645 DONE` theme extLst eleventh-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 eleventh-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1646 DONE` theme extLst twelfth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 twelfth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1647 DONE` theme extLst thirteenth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 thirteenth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1648 DONE` theme extLst fourteenth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 fourteenth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1649 DONE` theme extLst fifteenth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 fifteenth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1650 DONE` theme extLst sixteenth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 sixteenth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1651 DONE` theme extLst seventeenth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 seventeenth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1652 DONE` theme extLst eighteenth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 eighteenth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1653 DONE` theme extLst nineteenth-depth text positive dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchild_text_bytes()` fixture를 dirty save해도 nineteenth-depth `extLst` text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1654 DONE` theme clrScheme nested-child text positive dirty-save mirror
  - 범위: `workbook_with_theme_color_scheme_nested_child_text_bytes()` fixture를 dirty save해도 `clrScheme` nested child text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1655 DONE` theme fontScheme nested-child text positive dirty-save mirror
  - 범위: `workbook_with_theme_font_scheme_nested_child_text_bytes()` fixture를 dirty save해도 `fontScheme` nested child text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1656 DONE` theme fmtScheme nested-child text positive dirty-save mirror
  - 범위: `workbook_with_theme_format_scheme_nested_child_text_bytes()` fixture를 dirty save해도 `fmtScheme` nested child text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1657 DONE` theme fmtScheme fill grandchild text positive dirty-save mirror
  - 범위: `workbook_with_theme_format_scheme_fill_grandchild_text_bytes()` fixture를 dirty save해도 `fmtScheme` fill grandchild text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1658 DONE` theme fmtScheme fill-color great-grandchild text positive dirty-save mirror
  - 범위: `workbook_with_theme_format_scheme_fill_color_great_grandchild_text_bytes()` fixture를 dirty save해도 deeper `fmtScheme` fill-color text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1659 DONE` styles fill child text positive dirty-save mirror
  - 범위: `workbook_with_fill_child_text_bytes()` fixture를 dirty save해도 fill child text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1660 DONE` styles fill nested-child text positive dirty-save mirror
  - 범위: `workbook_with_fill_nested_child_text_bytes()` fixture를 dirty save해도 fill nested child text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1661 DONE` styles fill gradient-stop color text positive dirty-save mirror
  - 범위: `workbook_with_fill_gradient_stop_color_text_bytes()` fixture를 dirty save해도 fill gradient-stop color text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1662 DONE` styles border nested-child text positive dirty-save mirror
  - 범위: `workbook_with_border_color_text_bytes()` fixture를 dirty save해도 border nested child text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1663 DONE` styles dxf nested-child text positive dirty-save mirror
  - 범위: `workbook_with_dxf_font_color_text_bytes()` fixture를 dirty save해도 dxf nested child text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1664 DONE` styles xf extLst child text positive dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_child_text_bytes()` fixture를 dirty save해도 xf extLst child text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1665 DONE` styles xf extLst great-grandchild text positive dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_great_grandchildren_bytes()` fixture를 dirty save해도 xf extLst great-grandchild text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1666 DONE` styles xf extLst great-great-grandchild text positive dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_great_great_grandchildren_bytes()` fixture를 dirty save해도 xf extLst great-great-grandchild text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1667 DONE` theme fmtScheme effect great-grandchild text positive dirty-save mirror
  - 범위: `workbook_with_theme_format_scheme_effect_great_grandchild_text_bytes()` fixture를 dirty save해도 `fmtScheme` effect great-grandchild text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1668 DONE` theme fmtScheme effect great-great-grandchild text positive dirty-save mirror
  - 범위: `workbook_with_theme_format_scheme_effect_great_great_grandchild_text_bytes()` fixture를 dirty save해도 `fmtScheme` effect great-great-grandchild text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1669 DONE` theme fmtScheme bgFill great-grandchild text positive dirty-save mirror
  - 범위: `workbook_with_theme_format_scheme_bg_fill_great_grandchild_text_bytes()` fixture를 dirty save해도 `fmtScheme` bgFill great-grandchild text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1670 DONE` theme fmtScheme bgFill great-great-grandchild text positive dirty-save mirror
  - 범위: `workbook_with_theme_format_scheme_bg_fill_great_great_grandchild_text_bytes()` fixture를 dirty save해도 `fmtScheme` bgFill great-great-grandchild text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1671 DONE` styles xf extLst nested-child text positive dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_nested_children_bytes()` fixture를 dirty save해도 xf extLst nested child text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군과 existing attr-omission preserve 사이의 direct text preserve gap을 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1672 DONE` theme fmtScheme fill-color text sequence positive dirty-save mirror
  - 범위: `workbook_with_theme_format_scheme_fill_color_great_grandchild_sequence_text_bytes()` fixture를 dirty save해도 second transform text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject 군과 sequence preserve 사이의 direct text preserve gap을 닫음
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1673 DONE` theme fmtScheme fill-color text sequence positive dirty-save mirror in theme xml
  - 범위: 같은 text-sequence fixture를 `_in_theme_xml` naming 계열로도 고정해서, 같은 preserve family 안에서 base sequence와 text-sequence가 대칭적으로 존재하도록 맞춤
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1674 DONE` styles colors child text direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_color_entries_text_bytes()` fixture를 dirty save해도 colors child text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, 기존 combined preserve에서 direct child preserve로 세분화된 대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1675 DONE` styles colors nested-child text direct dirty-save mirror
  - 범위: 같은 fixture를 dirty save해도 colors nested child text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, combined preserve에 가려져 있던 nested-child direct mirror도 분리 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1676 DONE` styles extLst child text direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_extension_list_text_bytes()` fixture를 dirty save해도 extLst child text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, 기존 combined preserve에서 direct child preserve로 세분화된 대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1677 DONE` styles extLst nested-child text direct dirty-save mirror
  - 범위: 같은 fixture를 dirty save해도 extLst nested child text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, combined preserve에 가려져 있던 nested-child direct mirror도 분리 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1678 DONE` styles extLst great-grandchild text direct dirty-save mirror
  - 범위: 같은 fixture를 dirty save해도 extLst great-grandchild text가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, combined preserve에 가려져 있던 great-grandchild direct mirror도 분리 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1679 DONE` styles root attr-map direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_root_attrs_bytes()` fixture를 dirty save해도 root attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject root attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1680 DONE` styles root-child attr-map direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_unknown_root_child_attrs_bytes()` fixture를 dirty save해도 unknown root child attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject root-child attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1681 DONE` styles root-container attr-map direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_root_container_attrs_bytes()` fixture를 dirty save해도 root container attr-map들이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, fonts/fills/borders/cellXfs/dxfs/extLst container attr-map reject 군을 하나의 preserve fixture로 묶어 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1682 DONE` styles extLst child attr-map direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_extension_list_children_bytes()` fixture를 dirty save해도 extLst child attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject extLst child attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1683 DONE` styles extLst nested-child attr-map direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_extension_list_nested_children_bytes()` fixture를 dirty save해도 extLst nested-child attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject extLst nested-child attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1684 DONE` styles extLst great-grandchild attr-map direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_extension_list_great_grandchildren_bytes()` fixture를 dirty save해도 extLst great-grandchild attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject extLst great-grandchild attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1685 DONE` styles extLst great-great-grandchild attr-map direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_extension_list_great_great_grandchildren_bytes()` fixture를 dirty save해도 extLst great-great-grandchild attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject extLst great-great-grandchild attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1686 DONE` theme container attr-map direct dirty-save mirror
  - 범위: `workbook_with_theme_container_attrs_bytes()` fixture를 dirty save해도 root/themeElements/clrScheme/fontScheme/fmtScheme/objectDefaults attr-map이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject theme container attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1687 DONE` theme extLst child attr-map direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_children_bytes()` fixture를 dirty save해도 extLst child attr-map이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject theme extLst child attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1688 DONE` styles custom numFmt attr-map direct dirty-save mirror
  - 범위: `workbook_with_multiple_custom_num_fmt_bytes()` fixture에 custom attr를 주입한 `numFmt` entries를 dirty save해도 각 custom numFmt attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject custom numFmt attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1689 DONE` styles numFmts container attr-map direct dirty-save mirror
  - 범위: `workbook_with_custom_num_fmt_bytes()` fixture의 `<numFmts>` container에 custom attr를 주입해 dirty save해도 container attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject numFmts container attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1690 DONE` styles colors container attr-map direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_colors_children_bytes()` fixture의 `<colors>` container에 custom attr를 주입해 dirty save해도 colors container attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject colors container attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1691 DONE` styles cellStyles container attr-map direct dirty-save mirror
  - 범위: `workbook_with_styles_and_theme_bytes()` fixture의 `<cellStyles>` container에 custom attr를 주입해 dirty save해도 cellStyles container attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject cellStyles container attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1692 DONE` styles tableStyles container attr-map direct dirty-save mirror
  - 범위: `workbook_with_styles_and_theme_bytes()` fixture의 `<tableStyles>` container에 custom attr를 주입해 dirty save해도 tableStyles container attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject tableStyles container attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1693 DONE` styles cellStyleXf attr-map direct dirty-save mirror
  - 범위: `workbook_with_cell_style_xf_apply_flags_bytes()` fixture의 top-level cellStyleXf에 extra attr를 주입해 dirty save해도 xf attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject cellStyleXf attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1694 DONE` styles cellXf attr-map direct dirty-save mirror
  - 범위: `workbook_with_styles_and_theme_bytes()` fixture의 top-level cellXf에 extra attr를 주입해 dirty save해도 xf attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject cellXf attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1695 DONE` theme extLst nested-children base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_nested_children_bytes()` fixture를 dirty save해도 nested-child name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject theme extLst nested-child 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1696 DONE` theme extLst great-grandchildren base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_grandchildren_bytes()` fixture를 dirty save해도 great-grandchild name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject theme extLst great-grandchild 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1697 DONE` theme extLst great-great-grandchildren base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_grandchildren_bytes()` fixture를 dirty save해도 great-great-grandchild name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject theme extLst great-great-grandchild 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1698 DONE` theme extLst great-great-great-grandchildren base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 deeper descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject theme extLst deeper descendant 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1699 DONE` theme extLst great-great-great-great-grandchildren base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 deeper descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject theme extLst deeper descendant 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1700 DONE` styles xf child attr-map direct dirty-save mirror
  - 범위: `workbook_with_xf_child_sequence_bytes()` fixture를 dirty save해도 xf child attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject xf child attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1701 DONE` styles xf extLst child attr-map direct dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_children_bytes()` fixture를 dirty save해도 xf extLst child attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject xf extLst child attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1702 DONE` styles xf extLst nested-child attr-map direct dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_nested_children_bytes()` fixture를 dirty save해도 xf extLst nested-child attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject xf extLst nested-child attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1703 DONE` styles xf extLst great-grandchild attr-map direct dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_great_grandchildren_bytes()` fixture를 dirty save해도 xf extLst great-grandchild attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject xf extLst great-grandchild attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1704 DONE` styles xf extLst great-great-grandchild attr-map direct dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_great_great_grandchildren_bytes()` fixture를 dirty save해도 xf extLst great-great-grandchild attr-map이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject xf extLst great-great-grandchild attr-map 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1705 DONE` theme extLst depth5 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth5 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth5 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1706 DONE` theme extLst depth6 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth6 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth6 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1707 DONE` theme extLst depth7 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth7 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth7 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1708 DONE` theme extLst depth8 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth8 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth8 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1709 DONE` theme extLst depth9 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth9 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth9 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1710 DONE` styles xf extLst nested-child name direct dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_nested_child_names_bytes()` fixture를 dirty save해도 xf extLst nested-child name이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject nested-child name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1711 DONE` styles xf extLst great-grandchild name direct dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_great_grandchild_names_bytes()` fixture를 dirty save해도 xf extLst great-grandchild name이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject great-grandchild name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1712 DONE` styles xf extLst great-great-grandchild name direct dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_great_great_grandchild_names_bytes()` fixture를 dirty save해도 xf extLst great-great-grandchild name이 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject great-great-grandchild name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1713 DONE` theme extLst depth10 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth10 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth10 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1714 DONE` theme extLst depth11 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth11 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth11 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1715 DONE` theme extLst depth12 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth12 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth12 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1716 DONE` theme extLst depth13 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth13 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth13 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1717 DONE` theme extLst depth14 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth14 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth14 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1718 DONE` theme extLst depth15 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth15 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth15 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1719 DONE` theme extLst depth16 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth16 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth16 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1720 DONE` theme extLst depth17 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth17 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth17 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1721 DONE` theme extLst depth18 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth18 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth18 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1722 DONE` theme extLst depth19 base fixture direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth19 descendant name/attr-map/text가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth19 extLst 축을 base fixture preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1723 DONE` theme extLst nested-child name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_nested_children_bytes()` fixture를 dirty save해도 nested-child name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject nested-child name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1724 DONE` theme extLst great-grandchild name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_grandchildren_bytes()` fixture를 dirty save해도 great-grandchild name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject great-grandchild name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1725 DONE` theme extLst great-great-grandchild name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_grandchildren_bytes()` fixture를 dirty save해도 great-great-grandchild name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject great-great-grandchild name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1726 DONE` theme extLst great-great-great-grandchild name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 deeper descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject deeper descendant name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1727 DONE` theme extLst great-great-great-great-grandchild name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 deeper descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject deeper descendant name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1728 DONE` theme extLst depth5 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth5 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth5 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1729 DONE` theme extLst depth6 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth6 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth6 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1730 DONE` theme extLst depth7 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth7 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth7 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1731 DONE` theme extLst depth8 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth8 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth8 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1732 DONE` theme extLst depth9 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth9 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth9 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1733 DONE` theme extLst depth10 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth10 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth10 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1734 DONE` theme extLst depth11 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth11 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth11 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1735 DONE` theme extLst depth12 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth12 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth12 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1736 DONE` theme extLst depth13 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth13 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth13 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1737 DONE` theme extLst depth14 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth14 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth14 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1738 DONE` theme extLst depth15 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth15 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth15 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1739 DONE` theme extLst depth16 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth16 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth16 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1740 DONE` theme extLst depth17 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth17 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth17 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1741 DONE` theme extLst depth18 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth18 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth18 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1742 DONE` theme extLst depth19 name direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_great_grandchildren_bytes()` fixture를 dirty save해도 depth19 descendant name이 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject depth19 name 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1743 DONE` stylesheet extLst child shape direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_extension_list_children_bytes()` fixture를 dirty save해도 child-level `extLst` subtree shape/order가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject child order drift 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1744 DONE` stylesheet extLst nested-child shape direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_extension_list_nested_children_bytes()` fixture를 dirty save해도 nested-child `extLst` subtree shape/order가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject nested-child order drift 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1745 DONE` stylesheet extLst great-grandchild shape direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_extension_list_great_grandchildren_bytes()` fixture를 dirty save해도 great-grandchild `extLst` subtree shape/order가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject great-grandchild order drift 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1746 DONE` stylesheet extLst great-great-grandchild shape direct dirty-save mirror
  - 범위: `workbook_with_stylesheet_extension_list_great_great_grandchildren_bytes()` fixture를 dirty save해도 great-great-grandchild `extLst` subtree shape/order가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, existing load/reject great-great-grandchild order drift 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1747 DONE` xf extLst child shape direct dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_children_bytes()` fixture를 dirty save해도 xf child-level `extLst` subtree shape/order가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, xf extLst typed child summary를 preserve-path까지 직접 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1748 DONE` xf extLst nested-child shape direct dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_nested_children_bytes()` fixture를 dirty save해도 xf nested-child `extLst` subtree shape/order가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, xf extLst typed nested-child summary를 preserve-path까지 직접 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1749 DONE` xf extLst great-grandchild shape direct dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_great_grandchildren_bytes()` fixture를 dirty save해도 xf great-grandchild `extLst` subtree shape/order가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, xf extLst typed great-grandchild summary를 preserve-path까지 직접 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1750 DONE` xf extLst great-great-grandchild shape direct dirty-save mirror
  - 범위: `workbook_with_xf_extension_list_great_great_grandchildren_bytes()` fixture를 dirty save해도 xf great-great-grandchild `extLst` subtree shape/order가 포함된 `styles.xml`이 그대로 유지되는지 회귀를 추가해서, xf extLst typed great-great-grandchild summary를 preserve-path까지 직접 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1751 DONE` theme extLst child shape direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_children_bytes()` fixture를 dirty save해도 child-level `extLst` subtree shape/order가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing child order drift 축을 preserve-path까지 직접 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1752 DONE` theme extLst child omitted-custom-attr dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_children_bytes()` fixture에서 child `custom` extra attr를 제거한 변형을 dirty save해도 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing child extra-attr removal 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1753 DONE` theme extLst nested-child omitted-code-attr dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_nested_children_bytes()` fixture에서 nested-child `code` extra attr를 제거한 변형을 dirty save해도 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing nested-child extra-attr removal 축을 preserve-path까지 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1754 DONE` theme extLst nested-child text direct dirty-save mirror
  - 범위: `workbook_with_theme_extension_list_nested_children_bytes()` fixture를 dirty save해도 nested-child text/cdata가 포함된 `theme1.xml`이 그대로 유지되는지 회귀를 추가해서, existing nested-child text drift 축을 preserve-path까지 직접 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1755 DONE` styles fills container attr-drift reject parity
  - 범위: `workbook_with_stylesheet_root_container_attrs_bytes()` 기반 save-reject 회귀에 fills container attr drift 축을 추가해서, root container typed styles parity를 fonts/dxfs 수준으로 맞춤
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1756 DONE` styles fills container extra-attr reject parity
  - 범위: `workbook_with_stylesheet_root_container_attrs_bytes()` 기반 save-reject 회귀에 fills container extra-attr removal 축을 추가해서, root container typed styles parity를 fonts/dxfs 수준으로 맞춤
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1757 DONE` styles borders container attr-drift reject parity
  - 범위: `workbook_with_stylesheet_root_container_attrs_bytes()` 기반 save-reject 회귀에 borders container attr drift 축을 추가해서, root container typed styles parity를 fonts/dxfs 수준으로 맞춤
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1758 DONE` styles borders container extra-attr reject parity
  - 범위: `workbook_with_stylesheet_root_container_attrs_bytes()` 기반 save-reject 회귀에 borders container extra-attr removal 축을 추가해서, root container typed styles parity를 fonts/dxfs 수준으로 맞춤
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1759 DONE` styles cellStyleXfs container attr-drift reject parity
  - 범위: `workbook_with_stylesheet_root_container_attrs_bytes()` 기반 save-reject 회귀에 cellStyleXfs container attr drift 축을 추가해서, root container typed styles parity를 cellXfs/dxfs 수준으로 맞춤
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1760 DONE` styles cellStyleXfs container extra-attr reject parity
  - 범위: `workbook_with_stylesheet_root_container_attrs_bytes()` 기반 save-reject 회귀에 cellStyleXfs container extra-attr removal 축을 추가해서, root container typed styles parity를 cellXfs/dxfs 수준으로 맞춤
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1761 DONE` styles cellXfs container extra-attr reject parity
  - 범위: `workbook_with_stylesheet_root_container_attrs_bytes()` 기반 save-reject 회귀에 cellXfs container extra-attr removal 축을 추가해서, existing attr-drift 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1762 DONE` styles font entry extra-attr reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 font entry extra-attr removal 축을 추가해서, existing attr-drift 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1763 DONE` styles fill entry extra-attr reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 fill entry extra-attr removal 축을 추가해서, existing attr-drift 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1764 DONE` styles border entry extra-attr reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 border entry extra-attr removal 축을 추가해서, existing attr-drift 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1765 DONE` cellStyle child name reject parity
  - 범위: `workbook_with_cell_style_child_bytes()` 기반 save-reject 회귀에 child element name drift 축을 추가해서, existing attr/extra-attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1766 DONE` cellStyle child set reject parity
  - 범위: `workbook_with_cell_style_child_bytes()` 기반 save-reject 회귀에 child set drift 축을 추가해서, existing attr/extra-attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1767 DONE` theme fmtScheme effect great-grandchild order reject parity
  - 범위: `workbook_with_theme_format_scheme_effect_great_grandchild_bytes()` 기반 save-reject 회귀에 reordered great-grandchild sequence 축을 추가해서, existing set/add 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1768 DONE` theme fmtScheme bgFill great-grandchild order reject parity
  - 범위: `workbook_with_theme_format_scheme_bg_fill_great_grandchild_bytes()` 기반 save-reject 회귀에 reordered great-grandchild sequence 축을 추가해서, existing set/add 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1769 DONE` cellStyleXfs container name reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 `cellStyleXfs` container name drift 축을 추가해서, existing duplicate/remove 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1770 DONE` cellStyleXfs container order reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 `cellStyleXfs` container sibling order drift 축을 추가해서, existing duplicate/remove 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1771 DONE` cellXfs container name reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 `cellXfs` container name drift 축을 추가해서, existing duplicate/remove 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1772 DONE` cellXfs container order reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 `cellXfs` container sibling order drift 축을 추가해서, existing duplicate/remove 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1773 DONE` cellStyles container name reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 `cellStyles` container name drift 축을 추가해서, existing attr/duplicate 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1774 DONE` cellStyles container order reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 `cellStyles` container sibling order drift 축을 추가해서, existing attr/duplicate 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1775 DONE` cellStyles container remove reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 `cellStyles` container removal 축을 추가해서, existing attr/duplicate/name/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1776 DONE` cellStyles container add reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 `cellStyles` container re-addition 축을 추가해서, existing attr/duplicate/name/order/remove 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1777 DONE` fonts container name reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 top-level `fonts` container name drift 축을 추가해서, existing attr/duplicate/remove 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1778 DONE` fonts container order reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 top-level `fonts` container sibling order drift 축을 추가해서, existing attr/duplicate/remove 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1779 DONE` fills container name reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 top-level `fills` container name drift 축을 추가해서, existing attr/duplicate/remove 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1780 DONE` fills container order reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 top-level `fills` container sibling order drift 축을 추가해서, existing attr/duplicate/remove 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1781 DONE` borders container name reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 top-level `borders` container name drift 축을 추가해서, existing attr/duplicate/remove 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1782 DONE` borders container order reject parity
  - 범위: base stylesheet 기반 save-reject 회귀에 top-level `borders` container sibling order drift 축을 추가해서, existing attr/duplicate/remove 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1783 DONE` tableStyle child name reject parity
  - 범위: `workbook_with_table_style_child_entries_bytes()` 기반 save-reject 회귀에 `tableStyleElement` child name drift 축을 추가해서, existing attr/extra-attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1784 DONE` tableStyle child set reject parity
  - 범위: `workbook_with_table_style_child_entries_bytes()` 기반 save-reject 회귀에 `tableStyleElement` child set drift 축을 추가해서, existing attr/extra-attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1785 DONE` tableStyle child order reject parity
  - 범위: `workbook_with_table_style_child_entries_bytes()` 기반 save-reject 회귀에 `tableStyleElement` sibling order drift 축을 추가해서, existing attr/extra-attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1786 DONE` indexedColors child extra-attr reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 save-reject 회귀에 `indexedColors` child extra-attr removal 축을 추가해서, existing attr-drift 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1787 DONE` extLst child name reject parity
  - 범위: `workbook_with_stylesheet_extension_list_children_bytes()` 기반 save-reject 회귀에 `extLst` direct child name drift 축을 추가해서, existing attr/extra-attr/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1788 DONE` extLst child set reject parity
  - 범위: `workbook_with_stylesheet_extension_list_children_bytes()` 기반 save-reject 회귀에 `extLst` direct child set drift 축을 추가해서, existing attr/extra-attr/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1789 DONE` extLst nested child name reject parity
  - 범위: `workbook_with_stylesheet_extension_list_nested_children_bytes()` 기반 save-reject 회귀에 `extLst` nested child name drift 축을 추가해서, existing attr/extra-attr/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1790 DONE` extLst nested child set reject parity
  - 범위: `workbook_with_stylesheet_extension_list_nested_children_bytes()` 기반 save-reject 회귀에 `extLst` nested child set drift 축을 추가해서, existing attr/extra-attr/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1791 DONE` extLst great-grandchild name reject parity
  - 범위: `workbook_with_stylesheet_extension_list_great_grandchildren_bytes()` 기반 save-reject 회귀에 `extLst` great-grandchild name drift 축을 추가해서, existing attr/extra-attr/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1792 DONE` extLst great-grandchild set reject parity
  - 범위: `workbook_with_stylesheet_extension_list_great_grandchildren_bytes()` 기반 save-reject 회귀에 `extLst` great-grandchild set drift 축을 추가해서, existing attr/extra-attr/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1793 DONE` extLst great-great-grandchild name reject parity
  - 범위: `workbook_with_stylesheet_extension_list_great_great_grandchildren_bytes()` 기반 save-reject 회귀에 `extLst` great-great-grandchild name drift 축을 추가해서, existing attr/extra-attr/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1794 DONE` extLst great-great-grandchild set reject parity
  - 범위: `workbook_with_stylesheet_extension_list_great_great_grandchildren_bytes()` 기반 save-reject 회귀에 `extLst` great-great-grandchild set drift 축을 추가해서, existing attr/extra-attr/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1795 DONE` mruColors child extra-attr reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 save-reject 회귀에 `mruColors` child extra-attr removal 축을 추가해서, existing `indexedColors` child extra-attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1796 DONE` mruColors entry attr reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 save-reject 회귀에 `mruColors` nested `color` entry attr drift 축을 추가해서, existing `indexedColors` nested entry attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1797 DONE` mruColors entry name reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 save-reject 회귀에 `mruColors` nested `color` entry name drift 축을 추가해서, existing colors nested child name 축을 `mruColors` 브랜치까지 좁혀 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1798 DONE` mruColors child set reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 save-reject 회귀에 `mruColors` child set drift 축을 추가해서, existing `indexedColors`/root child set 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1799 DONE` mruColors nested child set reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 save-reject 회귀에 `mruColors` nested child removal에 따른 set drift 축을 추가해서, existing nested child/name 축을 removal 방향까지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1800 DONE` mruColors child attr reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 save-reject 회귀에 `mruColors` child attr drift 축을 추가해서, existing `indexedColors` child attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1801 DONE` indexedColors child set reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 save-reject 회귀에 `indexedColors` child set drift 축을 추가해서, existing child attr/extra-attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1802 DONE` indexedColors nested child set reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 save-reject 회귀에 `indexedColors` nested child removal에 따른 set drift 축을 추가해서, existing `mruColors` nested child set 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1803 DONE` colors child name reject parity
  - 범위: `workbook_with_stylesheet_colors_children_bytes()` 기반 save-reject 회귀에 `colors` direct child name drift 축을 추가해서, existing child order/set 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1804 DONE` mruColors child name reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 save-reject 회귀에 `mruColors` child name drift 축을 추가해서, existing `mruColors` child attr/set 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1805 DONE` indexedColors child name reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 save-reject 회귀에 `indexedColors` child name drift 축을 추가해서, existing `indexedColors` child attr/set 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1806 DONE` indexedColor entry name reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 save-reject 회귀에 `indexedColors` nested `rgbColor` entry name drift 축을 추가해서, existing `indexedColor` entry attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1807 DONE` tableStyle entry name reject parity
  - 범위: `workbook_with_table_style_entries_bytes()` 기반 save-reject 회귀에 `tableStyle` entry name drift 축을 추가해서, existing tableStyle entry attr/set/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1808 DONE` fill entry order reject parity
  - 범위: `workbook_with_styles_and_theme_bytes()` 기반 save-reject 회귀에 sibling `<fill>` entry order drift 축을 추가해서, existing font/border/dxf/tableStyle entry order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1809 DONE` fill entry name reject parity
  - 범위: `workbook_with_styles_and_theme_bytes()` 기반 save-reject 회귀에 direct `<fill>` entry name drift 축을 추가해서, existing fill entry order 및 sibling entry name 계열과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1810 DONE` font entry name reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 direct `<font>` entry name drift 축을 추가해서, existing font entry attr/extra-attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1811 DONE` dxf entry name reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 direct `<dxf>` entry name drift 축을 추가해서, existing dxf entry attr/extra-attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1812 DONE` border entry name reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 direct `<border>` entry name drift 축을 추가해서, existing border entry attr/extra-attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1813 DONE` dxf entry numFmt name reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<dxf>/<numFmt>` child name drift 축을 추가해서, existing dxf entry attr/name 및 nested numFmt attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1814 DONE` fill entry patternFill name reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<fill>/<patternFill>` child name drift 축을 추가해서, existing fill entry attr/extra-attr 및 nested fill child attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1815 DONE` font entry child name reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<font>/<name>` child name drift 축을 추가해서, existing font entry attr/name 및 nested font child attr/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1816 DONE` fill entry patternFill attr reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<fill>/<patternFill>` child attr drift 축을 추가해서, existing fill entry attr/extra-attr 및 nested fill child name 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1817 DONE` font entry child attr reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<font>/<name>` child attr drift 축을 추가해서, existing font entry attr/name 및 nested font child name/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1818 DONE` font entry child order reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<font>` child order drift 축을 추가해서, existing font entry attr/name 및 nested font child attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1819 DONE` font entry child set reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<font>` child set drift 축을 추가해서, existing font entry attr/name 및 nested font child attr/order 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1820 DONE` fill entry patternFill set reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<fill>/<patternFill>` child set drift 축을 추가해서, existing fill entry attr/extra-attr 및 nested fill child name/attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1821 DONE` fill entry patternFill extra-attr reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<fill>/<patternFill>` child extra-attr removal 축을 추가해서, existing fill entry attr/extra-attr 및 nested fill child name/attr/set 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1822 DONE` font entry child extra-attr reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<font>/<name>` child extra-attr removal 축을 추가해서, existing font entry attr/name 및 nested font child attr/order/set 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1823 DONE` dxf entry numFmt formatCode missing reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<dxf>/<numFmt>` child의 `formatCode` missing 축을 추가해서, existing dxf entry attr/name 및 nested numFmt name 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1824 DONE` dxf entry numFmt formatCode empty reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<dxf>/<numFmt>` child의 `formatCode=""` 축을 추가해서, existing dxf entry attr/name 및 nested numFmt required-attr missing 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1825 DONE` dxf entry numFmtId missing reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<dxf>/<numFmt>` child의 `numFmtId` missing 축을 추가해서, existing dxf entry attr/name 및 nested numFmt required-attr validation 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1826 DONE` dxf entry numFmtId non-numeric reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<dxf>/<numFmt>` child의 `numFmtId` parse-failure 축을 추가해서, existing dxf entry attr/name 및 nested numFmt required-attr validation 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1827 DONE` dxf entry numFmt attr reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<dxf>/<numFmt>` child attr drift 축을 추가해서, existing dxf entry attr/name 및 nested numFmt required-attr validation 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1828 DONE` dxf entry numFmt set reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<dxf>/<numFmt>` child set drift 축을 추가해서, existing dxf entry attr/name 및 nested numFmt attr/name 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1829 DONE` fill entry patternFill duplicate reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<fill>/<patternFill>` child duplication 축을 추가해서, existing fill entry attr/extra-attr 및 nested fill child name/attr/set 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1830 DONE` font entry name child duplicate reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<font>/<name>` child duplication 축을 추가해서, existing font entry attr/name 및 nested font child attr/order/set 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1831 DONE` dxf entry numFmt duplicate reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<dxf>/<numFmt>` child duplication 축을 추가해서, existing dxf entry attr/name 및 nested numFmt attr/set 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1832 DONE` border entry child added reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<border>` child addition 축을 추가해서, existing border entry attr/name 및 empty-entry 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1833 DONE` border entry left child duplicate reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<border>/<left>` child duplication 축을 추가해서, existing border entry attr/name 및 child-added 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1834 DONE` dxf entry child added reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<dxf>` child addition 축을 추가해서, existing dxf entry attr/name 및 numFmt child validation 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1835 DONE` font entry child added reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<font>` child addition 축을 추가해서, existing font entry attr/name 및 child duplicate/order/set 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1836 DONE` dxf entry child order reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<dxf>` child order drift 축을 추가해서, existing dxf entry attr/name 및 child-added 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1837 DONE` fill entry patternFill text reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<fill>/<patternFill>` child text drift 축을 추가해서, existing fill entry attr/extra-attr 및 nested fill child name/attr/duplicate 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1838 DONE` fill entry patternFill cdata reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<fill>/<patternFill>` child CDATA text drift 축을 추가해서, existing fill entry attr/extra-attr 및 nested fill child plain-text 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1839 DONE` dxf entry numFmt nested child added reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<dxf>/<numFmt>/<extLst>` child-added 축을 추가해서, existing dxf entry attr/name 및 nested descendant preservation gap을 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1840 DONE` fill entry patternFill grandchild added reject parity
  - 범위: `workbook_with_style_entry_attr_maps_bytes()` 기반 save-reject 회귀에 nested `<fill>/<patternFill>/<fgColor>` grandchild-added 축을 추가해서, existing fill entry attr/child/text 축과 grandchild preservation gap을 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1841 DONE` xf extLst nested child text reject parity
  - 범위: `workbook_with_xf_extension_list_nested_children_bytes()` 기반 save-reject 회귀에 `<xf>/<extLst>/<ext>/<payload>` plain-text drift 축을 추가해서, existing nested child attr/name 및 cdata 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1842 DONE` xf extLst great-grandchild text reject parity
  - 범위: `workbook_with_xf_extension_list_great_grandchildren_bytes()` 기반 save-reject 회귀에 `<xf>/<extLst>/<ext>/<payload>/<leaf>` plain-text drift 축을 추가해서, existing great-grandchild attr/name 및 cdata 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1843 DONE` xf extLst great-great-grandchild text reject parity
  - 범위: `workbook_with_xf_extension_list_great_great_grandchildren_bytes()` 기반 save-reject 회귀에 `<xf>/<extLst>/<ext>/<payload>/<leaf>/<node>` plain-text drift 축을 추가해서, existing great-great-grandchild attr/name 및 cdata 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1844 DONE` stylesheet extLst great-grandchild text reject parity
  - 범위: `workbook_with_stylesheet_extension_list_text_bytes()` 기반 save-reject 회귀에 root `<extLst>/<ext>/<payload>/<leaf>` plain-text drift 축을 추가해서, existing nested child / great-grandchild cdata / great-great-grandchild plain-text 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1845 DONE` stylesheet extLst child cdata reject parity
  - 범위: `workbook_with_stylesheet_extension_list_text_bytes()` 기반 save-reject 회귀에 root `<extLst>/<ext>` child CDATA text drift 축을 추가해서, existing child plain-text 및 container text 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1846 DONE` stylesheet extLst nested child cdata reject parity
  - 범위: `workbook_with_stylesheet_extension_list_text_bytes()` 기반 save-reject 회귀에 root `<extLst>/<ext>/<payload>` nested child CDATA text drift 축을 추가해서, existing nested child plain-text 및 great-grandchild text 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1847 DONE` theme extLst child name reject parity
  - 범위: `workbook_with_theme_extension_list_children_bytes()` 기반 save-reject 회귀에 theme `<a:extLst>/<a:ext>` child name drift 축을 추가해서, existing child attr/order/text 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1848 DONE` theme extLst child set reject parity
  - 범위: `workbook_with_theme_extension_list_children_bytes()` 기반 save-reject 회귀에 theme `<a:extLst>` child set drift 축을 추가해서, existing child attr/order/text 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1849 DONE` theme clrScheme srgb child text reject parity
  - 범위: `workbook_with_theme_color_scheme_nested_child_text_bytes()` 기반 save-reject 회귀에 `<a:clrScheme>` 두 번째 nested `<a:srgbClr>` plain-text drift 축을 추가해서, existing nested child text/cdata 및 srgb attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1850 DONE` theme fontScheme font child text reject parity
  - 범위: `workbook_with_theme_font_scheme_nested_child_text_bytes()` 기반 save-reject 회귀에 `<a:fontScheme>` 두 번째 nested `<a:font>` plain-text drift 축을 추가해서, existing nested child text/cdata 및 child attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1851 DONE` theme fmtScheme effectStyle child text reject parity
  - 범위: `workbook_with_theme_format_scheme_nested_child_text_bytes()` 기반 save-reject 회귀에 `<a:fmtScheme>` 두 번째 nested `<a:effectStyle>` plain-text drift 축을 추가해서, existing nested child text/cdata 및 child attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1852 DONE` theme custClrLst nested sysClr child text reject parity
  - 범위: `workbook_with_theme_custom_color_list_nested_child_text_bytes()` 기반 save-reject 회귀에 `<a:custClrLst>` 두 번째 nested `<a:sysClr>` plain-text drift 축을 추가해서, existing nested child text/cdata 및 nested attr 축과 대칭적으로 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1853 DONE` theme extraClrSchemeLst lt1 srgb child text reject parity
  - 범위: `workbook_with_theme_extra_color_scheme_list_nested_child_text_bytes()` 기반 save-reject 회귀에 첫 번째 extraClrScheme의 `<a:lt1>/<a:srgbClr>` plain-text drift 축을 추가해서, existing sysClr plain-text 및 srgb CDATA 축 사이의 비대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1854 DONE` theme extraClrSchemeLst accent1 srgb child text reject parity
  - 범위: `workbook_with_theme_extra_color_scheme_list_nested_child_text_bytes()` 기반 save-reject 회귀에 두 번째 extraClrScheme의 `<a:accent1>/<a:srgbClr>` plain-text drift 축을 추가해서, existing first-scheme plain-text/cdata 축 밖에 남아 있던 별도 leaf 보존 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1855 DONE` theme extraClrSchemeLst sysClr cdata reject parity
  - 범위: `workbook_with_theme_extra_color_scheme_list_nested_child_text_bytes()` 기반 save-reject 회귀에 첫 번째 extraClrScheme의 `<a:dk1>/<a:sysClr>` CDATA drift 축을 추가해서, existing plain-text 축과 middle-leaf CDATA 축 사이의 비대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1856 DONE` theme extraClrSchemeLst accent1 srgb cdata reject parity
  - 범위: `workbook_with_theme_extra_color_scheme_list_nested_child_text_bytes()` 기반 save-reject 회귀에 두 번째 extraClrScheme의 `<a:accent1>/<a:srgbClr>` CDATA drift 축을 추가해서, existing middle-leaf CDATA 축 밖에 남아 있던 별도 leaf 보존 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1857 DONE` theme custClrLst shade grandchild text reject parity
  - 범위: `workbook_with_theme_custom_color_list_grandchild_text_bytes()` 기반 save-reject 회귀에 첫 번째 custom color의 `<a:shade>` plain-text drift 축을 추가해서, existing first-leaf plain-text 및 middle-leaf CDATA 축 사이의 비대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1858 DONE` theme custClrLst satMod grandchild text reject parity
  - 범위: `workbook_with_theme_custom_color_list_grandchild_text_bytes()` 기반 save-reject 회귀에 두 번째 custom color의 `<a:satMod>` plain-text drift 축을 추가해서, existing earlier-leaf 축 밖에 남아 있던 별도 leaf 보존 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1859 DONE` theme custClrLst alpha grandchild cdata reject parity
  - 범위: `workbook_with_theme_custom_color_list_grandchild_text_bytes()` 기반 save-reject 회귀에 첫 번째 custom color의 `<a:alpha>` CDATA drift 축을 추가해서, existing middle-leaf CDATA 축과 분리된 first-leaf CDATA 보존 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1860 DONE` theme custClrLst satMod grandchild cdata reject parity
  - 범위: `workbook_with_theme_custom_color_list_grandchild_text_bytes()` 기반 save-reject 회귀에 두 번째 custom color의 `<a:satMod>` CDATA drift 축을 추가해서, existing middle-leaf CDATA 축 밖에 남아 있던 tail-leaf CDATA 보존 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1861 DONE` theme custClrLst second child text reject parity
  - 범위: `workbook_with_theme_custom_color_list_child_text_bytes()` 기반 save-reject 회귀에 두 번째 custom color child plain-text drift 축을 추가해서, existing first-child plain-text 및 second-child CDATA 축 사이의 비대칭을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1862 DONE` theme custClrLst first child cdata reject parity
  - 범위: `workbook_with_theme_custom_color_list_child_text_bytes()` 기반 save-reject 회귀에 첫 번째 custom color child CDATA drift 축을 추가해서, existing first-child plain-text 및 second-child CDATA 축 사이에 남아 있던 first-child CDATA 보존 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1863 DONE` stylesheet colors second child text reject parity
  - 범위: `workbook_with_stylesheet_color_entries_text_bytes()` 기반 save-reject 회귀에 `<mruColors>` own plain-text drift 축을 추가해서, existing indexedColors child text/cdata 및 nested color text/cdata 축 사이에 남아 있던 second child plain-text 보존 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1864 DONE` theme clrScheme nested child attr-map dirty-save parity
  - 범위: `workbook_with_theme_color_scheme_value_children_bytes()` 기반 dirty-save 회귀에 `<a:clrScheme>` nested `<a:sysClr>/<a:srgbClr>` attr-map 보존 축을 추가해서, existing nested child text dirty-save 및 load/save-reject attr 검증 사이에 남아 있던 attr-map round-trip 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1865 DONE` styles/theme no-op untouched-part preservation
  - 범위: `workbook_with_styles_and_theme_bytes()` 기반 no-op save 회귀에 `styles.xml`, `theme1.xml`, `workbook.xml.rels` untouched-part byte preservation 축을 추가해서, existing dirty-save untouched-part 보존 회귀와 대칭적인 no-op save 계약을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1866 DONE` stylesheet colors child attr-map dirty-save parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 dirty-save 회귀에 `<colors>/<indexedColors>`와 seeded `<mruColors>` direct child attr-map 보존 축을 추가해서, existing load/save-reject attr 검증과 text-only dirty-save 회귀 사이에 남아 있던 direct child attr-map round-trip 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1867 DONE` stylesheet colors nested child attr-map dirty-save parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 dirty-save 회귀에 `<colors>/<indexedColors>/<rgbColor>`와 `<mruColors>/<color>` nested child attr-map 보존 축을 추가해서, existing load/save-reject nested attr 검증과 text-only dirty-save 회귀 사이에 남아 있던 nested child attr round-trip 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1868 DONE` theme clrScheme child attr-map dirty-save parity
  - 범위: `workbook_with_theme_color_scheme_children_bytes()` 기반 dirty-save 회귀에 `<a:clrScheme>/<a:dk1>` direct child attr-map 보존 축을 추가해서, existing load/save-reject child attr 검증과 nested attr-only dirty-save 회귀 사이에 남아 있던 direct child attr round-trip 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1869 DONE` theme fontScheme child attr-map dirty-save parity
  - 범위: `workbook_with_theme_font_scheme_children_bytes()` 기반 dirty-save 회귀에 `<a:fontScheme>/<a:majorFont>` direct child attr-map 보존 축을 추가해서, existing load/save-reject child attr 검증과 nested attr-only dirty-save 회귀 사이에 남아 있던 direct child attr round-trip 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1870 DONE` theme fmtScheme child attr-map dirty-save parity
  - 범위: `workbook_with_theme_format_scheme_children_bytes()` 기반 dirty-save 회귀에 `<a:fmtScheme>/<a:fillStyleLst>` direct child attr-map 보존 축을 추가해서, existing load/save-reject child attr 검증과 nested attr-only dirty-save 회귀 사이에 남아 있던 direct child attr round-trip 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1871 DONE` theme objectDefaults subtree tracking
  - 범위: `ThemePartSummary`가 `objectDefaults` 직계 child names/attr maps를 추적하도록 확장하고, `workbook_with_theme_object_defaults_child_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<a:objectDefaults>` subtree 추가가 summary drift로 잡히지 않던 실제 구현 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1872 DONE` stylesheet cellStyle child text tracking
  - 범위: `CellStyleSummary`가 child text를 추적하도록 확장하고, `workbook_with_cell_style_child_text_bytes()` 기반 load/dirty-save/save-reject(text+cdata) 회귀로 `<cellStyle>` child text drift가 summary drift로 잡히지 않던 실제 구현 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1873 DONE` stylesheet cellStyle name dirty-save mirror
  - 범위: `workbook_with_styles_and_theme_bytes()` 기반 accepted-dirty 회귀에 `<cellStyle name="Normal"> -> <cellStyle name="Accent">` mirror 축을 추가해서, existing load/save-reject와 sibling dirty-save mirrors 사이의 `cellStyle@name` accepted-shape 보존 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1874 DONE` stylesheet font child text tracking
  - 범위: `FontSummary`가 child text를 추적하도록 확장하고, `workbook_with_font_child_text_bytes()` 기반 load/dirty-save/save-reject(text+cdata) 회귀로 `<font>` child text drift가 summary drift로 잡히지 않던 실제 구현 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1875 DONE` stylesheet tableStyle child text tracking
  - 범위: `TableStylesSummary`가 `tableStyle` child text를 추적하도록 확장하고, `workbook_with_table_style_child_text_bytes()` 기반 load/dirty-save/save-reject(text+cdata) 회귀로 `<tableStyleElement>` text drift가 summary drift로 잡히지 않던 실제 구현 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1876 DONE` theme fontScheme child text tracking
  - 범위: `ThemePartSummary`가 `fontScheme` direct child text를 추적하도록 확장하고, `workbook_with_theme_font_scheme_child_text_bytes()` 기반 load/dirty-save/save-reject(text+cdata) 회귀로 `<a:majorFont>/<a:minorFont>` direct text drift가 summary drift로 잡히지 않던 실제 구현 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1877 DONE` worksheet VML shape attr-map tracking
  - 범위: `VmlDrawingPartSummary`가 shape attr-map을 추적하도록 확장하고, `workbook_with_vml_shape_attrs_bytes()` 기반 load/dirty-save/save-reject 회귀로 explicit worksheet VML shape attr drift가 support-part semantics 비교에서 빠지던 실제 구현 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1878 DONE` worksheet VML shape subtree tracking
  - 범위: `VmlDrawingPartSummary`가 top-level `<v:shape>` inner XML을 추적하도록 확장하고, `workbook_with_vml_shape_child_subtree_bytes()` 기반 load/dirty-save/save-reject 회귀로 `ClientData` 등 shape subtree drift가 support-part semantics 비교에서 빠지던 실제 구현 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1879 DONE` stylesheet font nested child tracking
  - 범위: `FontSummary`가 direct font child 아래 nested child name/attr/text를 추적하도록 확장하고, `workbook_with_font_nested_color_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<font><color><tint>...</tint></color></font>` descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1880 DONE` stylesheet border grandchild tracking
  - 범위: `BorderSummary`가 border side child 아래 color grandchild name/attr/text를 추적하도록 확장하고, `workbook_with_border_color_tint_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<border><left><color><tint>...</tint></color></left></border>` descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1881 DONE` stylesheet dxf grandchild tracking
  - 범위: `DxfSummary`가 dxf child 아래 nested grandchild name/attr/text를 추적하도록 확장하고, `workbook_with_dxf_font_color_tint_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<dxf><font><color><tint>...</tint></color></font></dxf>` descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1882 DONE` stylesheet font grandchild tracking
  - 범위: `FontSummary`가 font child 아래 nested grandchild name/attr/text를 추적하도록 확장하고, `workbook_with_font_color_tint_alpha_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<font><color><tint><alpha>...</alpha></tint></color></font>` deeper descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1883 DONE` stylesheet fill great-grandchild tracking
  - 범위: `FillSummary`가 fill child 아래 nested great-grandchild name/attr/text를 추적하도록 확장하고, `workbook_with_fill_gradient_stop_color_tint_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<fill><gradientFill><stop><color><tint>...</tint></color></stop></gradientFill></fill>` deeper descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1884 DONE` stylesheet border great-grandchild tracking
  - 범위: `BorderSummary`가 border child 아래 nested great-grandchild name/attr/text를 추적하도록 확장하고, `workbook_with_border_color_tint_alpha_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<border><left><color><tint><alpha>...</alpha></tint></color></left></border>` deeper descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1885 DONE` stylesheet dxf great-grandchild tracking
  - 범위: `DxfSummary`가 dxf child 아래 nested great-grandchild name/attr/text를 추적하도록 확장하고, `workbook_with_dxf_font_color_tint_alpha_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<dxf><font><color><tint><alpha>...</alpha></tint></color></font></dxf>` deeper descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1886 DONE` theme custClrLst great-grandchild tracking
  - 범위: `ThemePartSummary`가 `custClrLst` child 아래 nested great-grandchild name/attr/text를 추적하도록 확장하고, `workbook_with_theme_custom_color_list_great_grandchildren_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<a:custClrLst><a:custClr><a:srgbClr><a:alpha><a:lumMod>...</a:lumMod></a:alpha></a:srgbClr></a:custClr></a:custClrLst>` deeper descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1887 DONE` theme extraClrSchemeLst great-great-grandchild tracking
  - 범위: `ThemePartSummary`가 `extraClrSchemeLst` child 아래 nested great-great-grandchild name/attr/text를 추적하도록 확장하고, `workbook_with_theme_extra_color_scheme_list_great_great_grandchildren_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<a:extraClrSchemeLst><a:extraClrScheme><a:clrScheme><a:dk1><a:sysClr><a:lumMod>...</a:lumMod></a:sysClr></a:dk1></a:clrScheme></a:extraClrScheme></a:extraClrSchemeLst>` deeper descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1888 DONE` theme objectDefaults great-great-grandchild tracking
  - 범위: `ThemePartSummary`가 `objectDefaults` child 아래 nested great-great-grandchild name/attr/text를 추적하도록 확장하고, `workbook_with_theme_object_defaults_great_great_grandchild_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<a:objectDefaults><a:spDef><a:spPr><a:solidFill><a:srgbClr><a:alpha>...</a:alpha></a:srgbClr></a:solidFill></a:spPr></a:spDef></a:objectDefaults>` deeper descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1889 DONE` stylesheet colors grandchild tracking
  - 범위: `StylesheetSummary`가 `colors` child 아래 nested grandchild name/attr/text를 추적하도록 확장하고, `workbook_with_stylesheet_color_entry_grandchildren_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<colors><indexedColors><rgbColor><tint>...</tint></rgbColor></indexedColors><mruColors><color><tint>...</tint></color></mruColors></colors>` deeper descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1889b DONE` stylesheet colors grandchild name/set reject parity
  - 범위: `workbook_with_stylesheet_color_entry_grandchildren_bytes()` 기반 save-reject 회귀를 확장해서 `tint` element name drift, sibling addition, sibling removal이 모두 `colors_grandchild_names`/set summary drift로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1889c DONE` stylesheet colors nested entry extra-attr reject parity
  - 범위: `workbook_with_stylesheet_color_entries_bytes()` 기반 seed input에 indexed `rgbColor`와 mru `color` entry extra attr를 주입한 뒤 제거하는 save-reject 회귀를 추가해서 `colors_nested_child_attr_maps`가 loaded extra attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1889d DONE` stylesheet colors grandchild extra-attr reject parity
  - 범위: `workbook_with_stylesheet_color_entry_grandchildren_bytes()` 기반 seed input에 indexed/mru `tint` grandchild extra attr를 주입한 뒤 제거하는 save-reject 회귀를 추가해서 `colors_grandchild_attr_maps`가 loaded extra attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1890 DONE` stylesheet colors great-grandchild tracking
  - 범위: `StylesheetSummary`가 `colors` child 아래 nested great-grandchild name/attr/text를 추적하도록 확장하고, `workbook_with_stylesheet_color_entry_great_grandchildren_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<colors><indexedColors><rgbColor><tint><alpha>...</alpha></tint></rgbColor></indexedColors><mruColors><color><tint><alpha>...</alpha></tint></color></mruColors></colors>` deeper descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1890b DONE` stylesheet colors great-grandchild name/set reject parity
  - 범위: `workbook_with_stylesheet_color_entry_great_grandchildren_bytes()` 기반 save-reject 회귀를 확장해서 `alpha` element name drift, sibling addition, sibling removal이 모두 `colors_great_grandchild_names`/set summary drift로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1890c DONE` stylesheet colors great-grandchild extra-attr reject parity
  - 범위: `workbook_with_stylesheet_color_entry_great_grandchildren_bytes()` 기반 seed input에 indexed/mru `alpha` great-grandchild extra attr를 주입한 뒤 제거하는 save-reject 회귀를 추가해서 `colors_great_grandchild_attr_maps`가 loaded extra attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1891 DONE` stylesheet colors great-great-grandchild tracking
  - 범위: `StylesheetSummary`가 `colors` child 아래 nested great-great-grandchild name/attr/text를 추적하도록 확장하고, `workbook_with_stylesheet_color_entry_great_great_grandchildren_bytes()` 기반 load/dirty-save/save-reject 회귀로 `<colors><indexedColors><rgbColor><tint><alpha><lumMod>...</lumMod></alpha></tint></rgbColor></indexedColors><mruColors><color><tint><alpha><lumMod>...</lumMod></alpha></tint></color></mruColors></colors>` deeper descendant drift가 summary drift에서 빠지던 공백을 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1892 DONE` stylesheet colors great-great-grandchild name/set reject parity
  - 범위: `workbook_with_stylesheet_color_entry_great_great_grandchildren_bytes()` 기반 save-reject 회귀를 확장해서 `lumMod` element name drift, sibling addition, sibling removal이 모두 `colors_great_great_grandchild_names`/set summary drift로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1892b DONE` stylesheet colors great-great-grandchild extra-attr reject parity
  - 범위: `workbook_with_stylesheet_color_entry_great_great_grandchildren_bytes()` 기반 seed input에 indexed/mru `lumMod` great-great-grandchild extra attr를 주입한 뒤 제거하는 save-reject 회귀를 추가해서 `colors_great_great_grandchild_attr_maps`가 loaded extra attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b PENDING` broader style/theme typed preservation
  - 범위: custom `numFmt` entry order, tableStyle attr-map, cellStyle attr-map, fill child attr-map, font child attr-map, border child attr-map, dxf child attr-map, fill nested descendant typed preservation, border nested descendant typed preservation, dxf nested descendant typed preservation, theme clrScheme nested descendant typed preservation, theme fontScheme nested descendant typed preservation, theme fmtScheme nested descendant typed preservation, theme fmtScheme fill grandchild typed preservation, theme fmtScheme effect great-grandchild typed preservation, theme fmtScheme bgFill great-grandchild typed preservation, theme fmtScheme fill color great-grandchild typed preservation, theme fmtScheme fill color transform sequence typed preservation, theme fmtScheme fill color transform set preservation, theme fmtScheme fill color second-transform attr preservation, theme fmtScheme fill color second-transform name preservation, theme fmtScheme fill color first-transform name preservation, theme fmtScheme fill color first-transform set preservation, theme fmtScheme fill color first-transform attr-with-siblings preservation, theme fmtScheme fill color extra-transform preservation, theme fmtScheme fill color duplicate-transform preservation, theme fmtScheme fill color duplicate-transform load coverage, theme fmtScheme fill color extra-transform load coverage 외의 남은 style/theme artifact를 더 높은 수준의 typed preservation 대상으로 승격하고, style/theme cross-artifact 무결성을 더 엄격히 검증
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1893 DONE` stylesheet fill child extra-attr reject parity
  - 범위: base `patternFill` child에 loaded extra attr를 주입한 뒤 dirty save 전에 제거하는 회귀를 추가해서 `FillSummary.child_attr_maps`가 직접 fill child attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1894 DONE` stylesheet font child extra-attr reject parity
  - 범위: base `name` font child에 loaded extra attr를 주입한 뒤 dirty save 전에 제거하는 회귀를 추가해서 `FontSummary.child_attr_maps`가 직접 font child attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1895 DONE` stylesheet border child extra-attr reject parity
  - 범위: base `left` border child에 loaded extra attr를 주입한 뒤 dirty save 전에 제거하는 회귀를 추가해서 `BorderSummary.child_attr_maps`가 직접 border child attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1896 DONE` stylesheet dxf child extra-attr reject parity
  - 범위: base `numFmt` dxf child에 loaded extra attr를 주입한 뒤 dirty save 전에 제거하는 회귀를 추가해서 `DxfSummary.child_attr_maps`가 직접 dxf child attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1897 DONE` stylesheet fill nested-child extra-attr reject parity
  - 범위: base `patternFill/fgColor` nested child에 loaded extra attr를 주입한 뒤 dirty save 전에 제거하는 회귀를 추가해서 `FillSummary.nested_child_attr_maps`가 nested fill child attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1898 DONE` stylesheet font nested-child extra-attr reject parity
  - 범위: base `color/tint` nested child에 loaded extra attr를 주입한 뒤 dirty save 전에 제거하는 회귀를 추가해서 `FontSummary.nested_child_attr_maps`가 nested font child attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1899 DONE` stylesheet border nested-child extra-attr reject parity
  - 범위: base `left/color` nested child에 loaded extra attr를 주입한 뒤 dirty save 전에 제거하는 회귀를 추가해서 `BorderSummary.nested_child_attr_maps`가 nested border child attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1900 DONE` stylesheet dxf nested-child extra-attr reject parity
  - 범위: base `font/color` dxf nested child에 loaded extra attr를 주입한 뒤 dirty save 전에 제거하는 회귀를 추가해서 `DxfSummary.nested_child_attr_maps`가 nested dxf child attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1901 DONE` theme objectDefaults descendant extra-attr reject parity
  - 범위: `objectDefaults` child/nested/grandchild/great-grandchild/great-great-grandchild에 loaded extra attr가 있는 seed input에서 dirty save 직전 해당 attr를 제거하는 회귀를 추가해서 `object_defaults_child_attr_maps` 계열 summary가 descendant attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1902 DONE` theme clrScheme child attr omission reject parity
  - 범위: `clrScheme` direct child에 로드된 extra attr가 dirty save 직전 제거되는 회귀를 추가해서 기존 nested `sysClr`/`srgbClr` attr-removal coverage와 함께 `clr_scheme_child_attr_maps`가 direct child attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1903 DONE` theme font/fmtScheme child attr omission reject parity
  - 범위: `fontScheme` direct child와 `fmtScheme` direct child에 로드된 extra attr가 dirty save 직전 제거되는 회귀를 추가해서 `font_scheme_child_attr_maps`/`format_scheme_child_attr_maps`가 direct scheme child attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1904 DONE` theme extraClrSchemeLst great-great-grandchild attr omission reject parity
  - 범위: `extraClrSchemeLst` great-great-grandchild `<a:lumMod val="75000">`의 loaded `val` attr가 dirty save 직전 제거되는 회귀를 추가해서 `extra_color_scheme_list_great_great_grandchild_attr_maps`가 deeper descendant attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1905 DONE` theme custClrLst great-grandchild attr omission reject parity
  - 범위: `custClrLst` great-grandchild `<a:lumMod val="75000">`의 loaded `val` attr가 dirty save 직전 제거되는 회귀를 추가해서 `custom_color_list_great_grandchild_attr_maps`가 deeper descendant attr omission도 fail-fast로 막는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1906 DONE` theme optional color deep descendant name/set reject parity
  - 범위: `extraClrSchemeLst` great-great-grandchild와 `custClrLst` great-grandchild의 `<a:lumMod>` leaf name drift 및 leaf 제거 회귀를 추가해서 optional color-list deeper descendant `*_names`/set drift도 attr/text drift와 대칭적으로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1907 DONE` theme objectDefaults great-great-grandchild name/set reject parity
  - 범위: `objectDefaults` great-great-grandchild `<a:alpha>` leaf name drift 및 leaf 제거 회귀를 추가해서 `object_defaults_child_great_great_grandchild_names`/set drift도 attr/text drift와 대칭적으로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1908 DONE` theme objectDefaults mid-depth name/set reject parity
  - 범위: `objectDefaults` grandchild `<a:solidFill>` 및 great-grandchild `<a:srgbClr>`의 leaf name drift/leaf 제거 회귀를 추가해서 mid-depth `object_defaults_child_*_names`/set drift도 attr/text drift와 대칭적으로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1909 DONE` theme objectDefaults shallow name/set reject parity
  - 범위: `objectDefaults` child `<a:spDef>` 및 nested child `<a:spPr>`의 name drift/child 제거 회귀를 추가해서 shallow `object_defaults_child_names`/nested child set drift도 attr/text drift와 대칭적으로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1910 DONE` theme fontScheme first nested child name/set reject parity
  - 범위: `fontScheme` nested child 중 첫 `<a:latin>` leaf의 name drift 및 제거 회귀를 추가해서 뒤쪽 `<a:font>` 중심 name/set drift와 대칭적으로 `font_scheme_nested_child_names`/set drift가 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1911 DONE` themeElements immediate child name reject parity
  - 범위: `themeElements` immediate child `<a:clrScheme>`의 tag name drift 회귀를 추가해서 기존 child order/set drift와 대칭적으로 `theme_elements_child_names` drift가 dirty save에서 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1912 DONE` themeElements required child name drift symmetry
  - 범위: `themeElements` immediate child `<a:fontScheme>` 및 `<a:fmtScheme>` tag name drift 회귀를 추가해서 필수 child 3종 모두 name drift가 parser-level structural validation에서 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1913 DONE` theme clrScheme srgb nested child name/set reject parity
  - 범위: `clrScheme` nested color child 중 `<a:srgbClr>` leaf의 name drift 및 제거 회귀를 추가해서 기존 `<a:sysClr>` 중심 name/set drift와 대칭적으로 color nested child drift가 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1914 DONE` theme clrScheme first direct child name/set reject parity
  - 범위: `clrScheme` direct child 중 첫 `<a:dk1>`의 name drift 및 제거 회귀를 추가해서 trailing `<a:folHlink>` 중심 name/set drift와 대칭적으로 direct child drift가 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1915 DONE` theme clrScheme second direct child name/set reject parity
  - 범위: `clrScheme` direct child 중 두 번째 `<a:lt1>`의 name drift 및 제거 회귀를 추가해서 `<a:dk1>`/`<a:folHlink>` 중심 name/set drift와 대칭적으로 direct child drift가 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1916 DONE` theme clrScheme accent direct child name/set reject parity
  - 범위: `clrScheme` direct child 중 `<a:accent1>`의 name drift 및 제거 회귀를 추가해서 base color child sequence 중 accent slot도 direct child drift가 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1917 DONE` theme clrScheme second accent direct child name/set reject parity
  - 범위: `clrScheme` direct child 중 `<a:accent2>`의 name drift 및 제거 회귀를 추가해서 accent child sequence 안에서도 sibling별 direct child drift가 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1918 DONE` theme clrScheme third accent direct child name/set reject parity
  - 범위: `clrScheme` direct child 중 `<a:accent3>`의 name drift 및 제거 회귀를 추가해서 accent child sequence의 중간 sibling drift도 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1919 DONE` theme clrScheme fourth accent direct child name/set reject parity
  - 범위: `clrScheme` direct child 중 `<a:accent4>`의 name drift 및 제거 회귀를 추가해서 accent child sequence의 추가 sibling drift도 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1920 DONE` theme clrScheme trailing accent direct child name/set reject parity
  - 범위: `clrScheme` direct child 중 `<a:accent5>`와 `<a:accent6>`의 name drift 및 제거 회귀를 함께 추가해서 accent child sequence의 남은 trailing sibling drift도 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1921 DONE` theme clrScheme hlink direct child name/set reject parity
  - 범위: `clrScheme` direct child 중 `<a:hlink>`의 name drift 및 제거 회귀를 추가해서 기존 `<a:folHlink>` 중심 hyperlink child drift와 대칭적으로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1922 DONE` theme fontScheme first direct child name/set reject parity
  - 범위: `fontScheme` direct child 중 `<a:majorFont>`의 name drift 및 제거 회귀를 추가해서 기존 `<a:minorFont>` 중심 direct child drift와 대칭적으로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1923 DONE` theme fontScheme first direct child add reject parity
  - 범위: `fontScheme` direct child 중 `<a:majorFont>` 중복 추가 회귀를 더해 기존 `<a:minorFont>` 중복 추가 drift와 대칭적으로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1924 DONE` theme fontScheme first nested child add reject parity
  - 범위: `fontScheme` nested child 중 `<a:latin>` 중복 추가 회귀를 더해 기존 `<a:font>` 중복 추가 drift와 대칭적으로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1925 DONE` theme fmtScheme first direct child name/set/add reject parity
  - 범위: `fmtScheme` direct child 중 `<a:fillStyleLst>`의 name drift, 제거, 중복 추가 회귀를 더해 기존 `<a:bgFillStyleLst>` 중심 direct child drift와 대칭적으로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1926 DONE` theme fmtScheme middle direct child name/set/add reject parity
  - 범위: `fmtScheme` direct child 중 `<a:lnStyleLst>`와 `<a:effectStyleLst>`의 name drift, 제거, 중복 추가 회귀를 더해 direct child sequence의 중간 sibling drift도 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1927 DONE` theme fmtScheme first nested child name/set/add reject parity
  - 범위: `fmtScheme` nested child 중 `<a:solidFill>`의 name drift, 제거, 중복 추가 회귀를 더해 기존 `<a:effectStyle>` 중심 nested child drift와 대칭적으로 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1928 DONE` theme fmtScheme line/bgFill nested child name/set/add reject parity
  - 범위: `fmtScheme` nested child 중 `<a:ln>`과 bgFill의 `<a:solidFill>` name drift, 제거, 중복 추가 회귀를 더해 nested child sibling drift 전반이 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1929 DONE` theme fmtScheme fill-color first transform duplicate reject parity
  - 범위: `fmtScheme` fill color transform sequence에서 첫 transform `<a:tint>` 중복 추가 회귀를 명시적으로 더해 first-transform sibling drift도 dirty save에서 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1930 DONE` theme fmtScheme fill-color second transform duplicate reject parity
  - 범위: `fmtScheme` fill color transform sequence에서 두 번째 transform `<a:satMod>` 중복 추가 회귀를 명시적으로 더해 second-transform sibling drift도 dirty save에서 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1931 DONE` theme fmtScheme fill-color inserted transform duplicate reject parity
  - 범위: `fmtScheme` fill color transform sequence에서 front/middle inserted `<a:shade>` 중복 추가 회귀를 더해 삽입 위치별 transform duplicate drift도 dirty save에서 fail-fast 되는지 고정
  - `Step 6.5b2b2c2b2b2b2b2b2b2b2b2b1932 DONE` theme fmtScheme effect/bgFill great-grandchild duplicate reject parity
  - 범위: `fmtScheme` effect/bgFill great-grandchild에서 동일 child exact duplicate 회귀를 더해 added/order drift뿐 아니라 duplicate drift도 dirty save에서 fail-fast 되는지 고정
  - `Step 6.6a DONE` worksheet hyperlink-ref integrity regression
  - 범위: worksheet support가 추적한 hyperlink `ref` 목록을 load assertion과 dirty save 회귀로 고정하고, hyperlink `ref` drift/삭제를 fail-fast로 막음
  - `Step 6.6b1 DONE` worksheet-local relationship binding integrity
  - 범위: worksheet XML의 hyperlink `ref + r:id`, `legacyDrawing r:id`, 그리고 `sheet rels`의 hyperlink/comment/VML normalized target binding을 load assertion과 dirty save 회귀로 고정
  - `Step 6.6b2a DONE` worksheet hyperlink semantic typed preservation
  - 범위: worksheet hyperlink의 `location`/`display`/`tooltip` semantic field를 typed summary로 보존하고, internal/external hyperlink drift를 dirty save 회귀로 고정
  - `Step 6.6b2b1 DONE` hyperlink/comment anchor-aware dimension preservation
  - 범위: blank-only hyperlink/comment anchor cell이 raw `<c>` 없이 존재해도 dirty save의 `dimension` 계산에 anchor 좌표를 포함해서 worksheet extent drift를 막음
  - `Step 6.6b2b2a DONE` comments.xml semantic typed preservation
  - 범위: `comments.xml`의 authors와 comment `ref/authorId/text`를 typed summary로 보존하고, comment text/author drift를 dirty save 회귀로 고정
  - `Step 6.6b2b2b1 DONE` VML drawing semantic typed preservation
  - 범위: `vmlDrawing` part의 root/shape id summary를 typed하게 보존하고, shape identity drift를 dirty save 회귀로 고정
  - `Step 6.6b2b2b2a DONE` blank-anchor placeholder materialization regression
  - 범위: blank-only hyperlink/comment anchor cell을 한 번 dirty mutation으로 만들었다가 다시 비웠을 때, dirty save가 anchor 좌표에 placeholder `<c>`를 실제로 materialize하는 경로를 회귀로 고정
  - `Step 6.6b2b2b2b1 DONE` anchored placeholder attr-preserving rewrite
  - 범위: hyperlink/comment anchor cell이 dirty blank placeholder로 내려갈 때 원래 cell template의 non-value attr를 함께 materialize해서 worksheet rewrite가 cell-level metadata를 덜 잃게 함
  - `Step 6.6b2b2b2b2a DONE` anchored placeholder opaque-child preserving rewrite
  - 범위: hyperlink/comment anchor cell이 dirty blank placeholder로 내려갈 때 원래 cell-level opaque child payload(`<extLst>` 등)를 함께 materialize해서 worksheet rewrite가 cell child metadata도 덜 잃게 함
  - `Step 6.6b2b2b2b2b1 DONE` rewrite path consumes typed anchor summaries
  - 범위: worksheet rewrite가 legacy `hyperlink_refs`/`comment_anchor_refs` 없이도 typed hyperlink/comment summaries만으로 dimension/placeholder 경로를 유지하도록 고정
  - `Step 6.6b2b2b2b2b2a DONE` anchored placeholder segment-order preserving rewrite
  - 범위: hyperlink/comment anchor placeholder `<c>`를 dirty row에 materialize할 때, original segment order를 따라 다음 existing cell과 trailing row opaque payload 앞에 배치해서 row-level XML 순서 drift를 막음
  - `Step 6.6b2b2b2b2b2b DONE` absolute hyperlink ref anchor normalization
  - 범위: worksheet hyperlink의 absolute A1 ref(`$A$1`, `$A$1:$B$2`)를 canonical anchor/range 좌표로 normalize해서 typed hyperlink summary와 dirty save placeholder/dimension rewrite가 absolute ref anchor도 일반 ref와 동일하게 처리하도록 회귀로 고정
  - `Step 6.6b2b2b2b2b2c DONE` comment-only typed anchor rewrite regression
  - 범위: hyperlink summary가 전혀 없어도 `comments.xml` typed summary만으로 blank comment anchor의 dimension/placeholder rewrite 경로가 유지되도록 dirty save 회귀로 고정
  - `Step 6.6b2b2b2b2b2d DONE` internal hyperlink blank-anchor rewrite regression
  - 범위: worksheet `sheet rels`가 없어도 internal hyperlink(`location=...`, no `r:id`) typed summary를 수집하고, blank anchor의 dimension/placeholder rewrite 경로를 dirty save 회귀로 고정
  - `Step 6.6b2b2b2b2b2e DONE` absolute comment ref anchor normalization
  - 범위: comments.xml의 absolute A1 ref(`$C$3`)를 typed comment summary와 dirty save placeholder/dimension rewrite에서 일반 ref와 동일하게 처리하도록 dirty save 회귀로 고정
  - `Step 6.6b2b2b2b2b2f1 DONE` anchored dirty hyperlink drift recovery
  - 범위: support anchor placeholder를 실제로 materialize해야 하는 dirty worksheet에서는 pre-save worksheet hyperlink semantic drift를 rewrite 뒤 검증으로 넘겨서, package worksheet XML의 internal hyperlink display/location drift를 source-based rewrite로 복구할 수 있게 함
  - `Step 6.6b2b2b2b2b2f2a DONE` anchored dirty hyperlink relationship target recovery
  - 범위: support anchor placeholder를 실제로 materialize해야 하는 dirty worksheet에서는 tracked external hyperlink binding의 `sheet rels` target drift를 save 전에 source binding으로 복구해서, anchored dirty save가 worksheet placeholder rewrite와 함께 hyperlink relationship target도 복원하도록 고정
  - `Step 6.6b2b2b2b2b2f2b1 DONE` anchored dirty comments relationship recovery
  - 범위: support anchor placeholder를 실제로 materialize해야 하는 dirty worksheet에서는 tracked comments binding의 `sheet rels` type/target drift를 save 전에 source binding으로 복구해서, comment-only anchored dirty save가 worksheet placeholder rewrite와 함께 comments relationship binding도 복원하도록 고정
  - `Step 6.6b2b2b2b2b2f2b2a DONE` anchored dirty comments.xml ref recovery
  - 범위: support anchor placeholder를 실제로 materialize해야 하는 dirty worksheet에서는 tracked `comments.xml` comment `ref` drift를 save 전에 typed comment summary 기준으로 복구해서, comment-only anchored dirty save가 worksheet placeholder rewrite와 함께 comments part anchor ref도 복원하도록 고정
  - `Step 6.6b2b2b2b2b2f2b2b DONE` anchored dirty VML relationship recovery
  - 범위: support anchor placeholder를 실제로 materialize해야 하는 dirty worksheet에서는 tracked `vmlDrawing` binding의 `sheet rels` type/target drift를 save 전에 source binding으로 복구해서, comment-only anchored dirty save가 worksheet placeholder rewrite와 함께 VML relationship binding도 복원하도록 고정
  - `Step 6.6b2b2b2b2b2f2b2c DONE` hyperlink/comment mutation-aware rewrite
  - 범위: support anchor placeholder를 실제로 materialize해야 하는 dirty worksheet에서는 tracked `comments.xml` / `vmlDrawing` part source bytes를 save 전에 그대로 복구해서, comment text/author drift와 typed summary 밖의 VML body drift도 worksheet placeholder rewrite와 함께 원본 artifact로 되돌리도록 고정
  - `Step 6.6b2b2b2b2b2f2b2d DONE` comments rich-text structure tracking
  - 범위: `comments.xml` typed summary에 comment attr map과 `<text>` inner XML을 추가로 추적해서 rich-text run/property drift를 clean save validator로 fail-fast시키고, blank comment anchor 기반 anchored dirty save에서도 comments part를 원본 rich-text 구조로 복원하도록 회귀를 고정
  - `Step 6.6b2b2b2b2b2f2b2e DONE` VML root/non-shape tracking
  - 범위: `vmlDrawing` typed summary에 root attr map, top-level child order, root-level non-shape outer XML을 추가로 추적해서 `o:shapelayout`/`v:shapetype` 같은 shape 바깥 payload drift와 root attr drift를 clean save validator로 fail-fast시키고, dirty save에서도 해당 VML artifact를 원본 그대로 복원하도록 회귀를 고정
  - `Step 6.6b2b2b2b2b2f2b2f DONE` comments root/container tracking
  - 범위: `comments.xml` typed summary에 root name/attr map, top-level child order, `authors`/`commentList` container attr map, root-level extra child outer XML을 추가로 추적해서 container/root drift와 `<extLst>` 같은 comment 바깥 payload drift를 clean save validator로 fail-fast시키고, blank comment anchor 기반 anchored dirty save에서도 comments artifact를 원본 그대로 복원하도록 회귀를 고정
  - `Step 6.6b2b2b2b2b2f2b2g DONE` external hyperlink relationship attr recovery
  - 범위: external hyperlink `sheet rels` binding에 `TargetMode`를 함께 추적하고, anchored dirty save의 hyperlink relationship rewrite가 `Target`뿐 아니라 `Type`과 `TargetMode`도 원본 binding으로 복구하도록 해서, blank external hyperlink anchor recovery가 relationship attr drift까지 comments/VML parity로 복원되게 고정
  - `Step 6.6b2b2b2b2b2f2b2h DONE` worksheet rels structural fidelity
  - 범위: worksheet `sheet rels` support에 원본 relationships part source bytes와 typed summary(root attr map, ordered relationship entry attr maps, canonical internal target, TargetMode, extra attr)를 함께 추적해서 root attr drift, relationship order drift, tracked/opaque relationship attr drift를 clean save validator로 fail-fast시키고, blank comment anchor 기반 anchored dirty save에서는 `sheet rels` 전체를 원본 artifact로 복구하도록 회귀를 고정
  - `Step 6.6b2b2b2b2b2f2b2i DONE` worksheet hyperlinks structural fidelity
  - 범위: worksheet support에 `<hyperlinks>` container typed summary(root attr map, child order, non-hyperlink child outer XML, per-`<hyperlink>` attr map/inner XML)를 추가로 추적해서 container attr drift와 hyperlink extra attr drift를 clean save validator로 fail-fast시키고, blank external hyperlink anchor 기반 anchored dirty save에서는 rewritten worksheet XML이 hyperlink container 구조까지 원본과 일치하도록 회귀를 고정
  - `Step 6.6b2b2b2b2b2f2b2j DONE` worksheet legacyDrawing structural fidelity
  - 범위: worksheet support에 `<legacyDrawing>` element typed summary(attr map, inner XML)를 추가로 추적해서 element extra attr drift를 clean save validator로 fail-fast시키고, blank comment anchor 기반 anchored dirty save에서는 rewritten worksheet XML이 `legacyDrawing` element attr map까지 원본과 일치하도록 회귀를 고정
  - `Step 6.6b2b2b2b2b2f2b2k DONE` worksheet combined blank hyperlink/comment anchor dirty-save preservation
  - 범위: `workbook_with_blank_hyperlink_comment_anchor_bytes()`와 legacy ref list를 비운 fallback path를 재사용해서 blank `C3` placeholder materialization이 실제 dirty save를 만들도록 고정하고, 그 과정에서도 `comments1.xml`, `vmlDrawing1.vml`, `sheet1.xml.rels`가 원본 bytes와 정확히 일치하는지 회귀로 검증
  - `Step 6.6b2b2b2b2b2f2b2l DONE` worksheet absolute-ref hyperlink rels byte preservation
  - 범위: `workbook_with_absolute_ref_hyperlink_anchor_bytes()`와 hyperlink ref list를 비운 fallback path를 재사용해서 absolute-ref hyperlink anchor의 blank `C3` placeholder materialization이 dirty save를 실제로 타도록 고정하고, 그 와중에도 `xl/worksheets/_rels/sheet1.xml.rels`가 원본 bytes와 정확히 일치하는지 회귀로 검증
  - `Step 6.6b2b2b2b2b2f2b2m DONE` worksheet absolute-ref anchor reopen regressions
  - 범위: absolute-ref comment/hyperlink anchor dirty save 회귀에 reopen 검증을 추가해서 `B2` dirty mutation이 실제 저장 결과로 남아 있는지, blank `C3` anchor가 reopen 후에도 materialize되지 않는지, absolute-ref comment anchor fallback은 `worksheet_support_parts.comment_anchor_refs`에서 `$C$3`를 계속 유지하는지까지 함께 고정
  - `Step 6.6b2b2b2b2b2f2b2n DONE` worksheet combined blank anchor legacyDrawing attr recovery
  - 범위: `workbook_with_blank_hyperlink_comment_anchor_bytes()`와 legacy ref list를 비운 combined fallback path에서 worksheet XML의 `<legacyDrawing>` attr drift를 주입한 뒤, dirty save가 `legacy_drawing_summaries`와 serialized `legacyDrawing` element를 원본 형태로 복구하는지 회귀로 검증
  - `Step 6.6b2b2b2b2b2f2b2o DONE` worksheet absolute-ref comment artifact byte preservation
  - 범위: `workbook_with_absolute_ref_comment_anchor_bytes()`와 `comment_anchor_refs`를 비운 fallback path를 재사용해서 absolute-ref comment anchor dirty save 후에도 `comments1.xml`, `vmlDrawing1.vml`, `sheet1.xml.rels`가 원본 bytes와 정확히 일치하는지 회귀로 검증
  - `Step 6.6b2b2b2b2b2f2b2p DONE` worksheet internal hyperlink anchor reopen regression
  - 범위: `workbook_with_blank_internal_hyperlink_anchor_bytes()`의 fallback path에서 dirty save 후 reopen 검증을 추가해서 `B2` 변경값이 저장 결과로 유지되고, internal hyperlink blank anchor `C3`는 reopen 후에도 실제 셀로 materialize되지 않는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2q DONE` worksheet hyperlink anchor reopen support refs regressions
  - 범위: internal/absolute hyperlink anchor fallback placeholder 테스트에 reopen 후 `worksheet_support_parts.hyperlink_refs` 검증을 추가해서 cleared legacy ref list가 dirty save 이후 `C3` 또는 `$C$3` anchor ref로 다시 복구되는지 round-trip 기준으로 고정
  - `Step 6.6b2b2b2b2b2f2b2r DONE` worksheet hyperlink r:id drift recovery
  - 범위: `workbook_with_blank_external_hyperlink_anchor_and_hyperlinks_container_attrs_bytes()` fallback path에서 worksheet XML의 `<hyperlink>` `r:id` binding drift를 주입한 뒤, dirty save가 `hyperlinks_part_summary`와 serialized hyperlink attr map을 기준으로 원래 `rId1` binding을 복구하는지 회귀로 검증
  - `Step 6.6b2b2b2b2b2f2b2s DONE` worksheet internal hyperlink location drift recovery
  - 범위: `workbook_with_blank_internal_hyperlink_anchor_bytes()` fallback path에서 internal hyperlink `location` attr drift를 주입한 뒤, dirty save가 `location="Sheet1!A1"`를 원본대로 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 검증
  - `Step 6.6b2b2b2b2b2f2b2t DONE` worksheet external hyperlink tooltip drift recovery
  - 범위: `workbook_with_blank_external_hyperlink_anchor_and_hyperlinks_container_attrs_bytes()` fallback path에서 worksheet XML의 external hyperlink `tooltip` attr drift를 주입한 뒤, dirty save가 `hyperlinks_part_summary`의 원본 attr map을 기준으로 `tooltip="Visit example"`을 복구하는지 회귀로 검증
  - `Step 6.6b2b2b2b2b2f2b2u DONE` worksheet external hyperlink display drift recovery
  - 범위: `workbook_with_blank_external_hyperlink_anchor_and_hyperlinks_container_attrs_bytes()` fallback path에서 worksheet XML의 external hyperlink `display` attr drift를 주입한 뒤, dirty save가 `hyperlinks_part_summary`의 원본 attr map을 기준으로 `display="Example"`을 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 검증
  - `Step 6.6b2b2b2b2b2f2b2v DONE` worksheet external hyperlink tooltip standalone recovery
  - 범위: 통합 hyperlinks summary 복구 회귀와 별도로, external hyperlink `tooltip` 단독 drift가 `hyperlinks_part_summary` 원본 attr map으로 복구되고 blank anchor `C3`가 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2w DONE` worksheet hyperlink relationship extra-attr recovery
  - 범위: absolute-ref external hyperlink fallback path에서 tracked `rId1` hyperlink relationship의 extra attr drift를 주입한 뒤, dirty save가 worksheet rels typed/source binding을 기준으로 `data-extra="1"`을 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2x DONE` worksheet hyperlink relationship inner-XML recovery
  - 범위: absolute-ref external hyperlink fallback path에서 tracked `rId1` hyperlink relationship의 inner XML drift를 주입한 뒤, dirty save가 worksheet rels source bytes와 hyperlink binding rewrite를 거쳐 `<ext preserve="1"/>`을 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2y DONE` worksheet hyperlink relationship root-attr recovery
  - 범위: absolute-ref external hyperlink fallback path에서 sheet rels root attr drift를 주입한 뒤, dirty save가 worksheet rels source bytes와 hyperlink binding rewrite를 거쳐 `data-root="alpha"`/`data-layout="preserve"`를 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2z DONE` worksheet hyperlink relationship order recovery
  - 범위: absolute-ref external hyperlink fallback path에서 opaque relationship과 tracked hyperlink relationship의 order drift를 주입한 뒤, dirty save가 worksheet rels source bytes를 기준으로 원래 `rId9` before `rId1` 순서와 opaque attr를 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2aa DONE` worksheet hyperlink fallback opaque relationship target recovery
  - 범위: absolute-ref external hyperlink fallback path에서 opaque relationship `rId9`의 target drift를 주입한 뒤, dirty save가 worksheet rels source bytes를 기준으로 `https://opaque.example/preserve`와 opaque attr를 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ab DONE` worksheet hyperlink fallback opaque relationship type recovery
  - 범위: absolute-ref external hyperlink fallback path에서 opaque relationship `rId9`의 type drift를 주입한 뒤, dirty save가 worksheet rels source bytes를 기준으로 `https://example.com/relationships/opaque`와 opaque target/attr를 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ac DONE` worksheet hyperlink fallback opaque relationship TargetMode recovery
  - 범위: absolute-ref external hyperlink fallback path에서 opaque relationship `rId9`의 `TargetMode` drift를 주입한 뒤, dirty save가 worksheet rels source bytes를 기준으로 `TargetMode="External"`과 opaque type/target/attr를 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ad DONE` worksheet hyperlink fallback opaque relationship extra-attr recovery
  - 범위: absolute-ref external hyperlink fallback path에서 opaque relationship `rId9`의 extra attr drift를 주입한 뒤, dirty save가 worksheet rels source bytes를 기준으로 `data-extra="1"`과 opaque type/target/TargetMode를 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ae DONE` worksheet hyperlink fallback opaque relationship inner-XML recovery
  - 범위: absolute-ref external hyperlink fallback path에서 opaque relationship `rId9`의 inner XML drift를 주입한 뒤, dirty save가 worksheet rels source bytes를 기준으로 `<ext preserve="1"/>`과 opaque type/target/TargetMode/attr를 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2af DONE` worksheet hyperlink inner-XML recovery
  - 범위: external hyperlink blank-anchor fallback path에서 worksheet `<hyperlink>` inner XML drift를 주입한 뒤, dirty save가 `hyperlinks_part_summary` 원본 구조를 기준으로 `<ext preserve="1"/>`을 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ag DONE` worksheet hyperlinks root-extra-child recovery
  - 범위: external hyperlink blank-anchor fallback path에서 worksheet `<hyperlinks>` container의 root extra child drift를 주입한 뒤, dirty save가 `hyperlinks_part_summary` 원본 구조를 기준으로 `<extLst>` payload를 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ah DONE` worksheet hyperlinks child-order recovery
  - 범위: external hyperlink blank-anchor fallback path에서 worksheet `<hyperlinks>` container child order drift를 주입한 뒤, dirty save가 `hyperlinks_part_summary` 원본 구조를 기준으로 `<hyperlink>` before `<extLst>` 순서를 복구하고 blank anchor `C3`는 reopen 후에도 비물질화 상태를 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ai DONE` chart relationships clean-save byte preservation
  - 범위: embedded chart와 chartsheet drawing inventory clean-save 회귀에서 chart support style/color 관계를 담은 `xl/charts/_rels/chartN.xml.rels`도 원본 bytes와 정확히 일치하는지 검증해서 chart support part 자체뿐 아니라 chart relationship part까지 lossless 보존 표면으로 고정
  - `Step 6.6b2b2b2b2b2f2b2aj DONE` drawing and sheet relationship clean-save byte preservation
  - 범위: embedded chart/chartsheet drawing inventory clean-save 회귀에서 `xl/worksheets/_rels/sheetN.xml.rels`, `xl/chartsheets/_rels/sheetN.xml.rels`, `xl/drawings/_rels/drawingN.xml.rels`도 원본 bytes와 정확히 일치하는지 검증해서 sheet-to-drawing 및 drawing-to-chart 관계 part 보존까지 chart raw graph의 byte-preservation 표면으로 고정
  - `Step 6.6b2b2b2b2b2f2b2ak DONE` drawing part clean-save byte preservation
  - 범위: embedded chart와 chartsheet drawing inventory clean-save 회귀에서 `xl/drawings/drawingN.xml` 자체도 원본 bytes와 정확히 일치하는지 검증해서 anchor/graphicFrame/clientData/extLst 등 DrawingML placement payload의 raw preservation을 byte-level 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2al DONE` chartsheet part clean-save byte preservation
  - 범위: chartsheet drawing inventory clean-save 회귀에서 `xl/chartsheets/sheetN.xml` 자체도 원본 bytes와 정확히 일치하는지 검증해서 chart sheet host part의 raw preservation을 byte-level 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2am DONE` embedded chart host worksheet clean-save byte preservation
  - 범위: embedded chart drawing inventory clean-save 회귀에서 `<drawing r:id="...">`를 포함한 `xl/worksheets/sheetN.xml` host part 자체가 원본 bytes와 정확히 일치하는지 검증해서 worksheet-to-drawing binding payload의 raw preservation을 byte-level 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2an DONE` chartsheet workbook relationships clean-save byte preservation
  - 범위: chartsheet drawing inventory clean-save 회귀에서 `xl/_rels/workbook.xml.rels`의 chartsheet relationship rewrite 결과가 저장 후에도 원본 bytes와 정확히 일치하는지 검증해서 workbook-to-chartsheet binding table의 raw preservation을 byte-level 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ao DONE` chartsheet chart content-types clean-save byte preservation
  - 범위: chartsheet drawing inventory clean-save 회귀에서 chartsheet/drawing/chart/chartStyle/chartColorStyle content type override를 포함한 `[Content_Types].xml`이 저장 후에도 원본 bytes와 정확히 일치하는지 검증해서 chart raw graph의 package-level content type table 보존을 byte-level 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ap DONE` embedded chart content-types clean-save byte preservation
  - 범위: embedded chart drawing inventory clean-save 회귀에서 drawing/chart/chartStyle/chartColorStyle content type override를 포함한 `[Content_Types].xml`이 저장 후에도 원본 bytes와 정확히 일치하는지 검증해서 embedded chart raw graph의 package-level content type table 보존을 byte-level 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2aq DONE` embedded chart drawing raw shape object preservation
  - 범위: embedded chart drawing에 chart anchor와 non-chart shape anchor가 같이 있는 경우 drawing inventory가 chart는 `ChartFrame`, shape는 `UnsupportedRaw`로 유지하고, clean save 후 `xl/drawings/drawingN.xml`/drawing rels/chart part bytes가 그대로 보존되는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2aq2 DONE` chartsheet chart drawing raw shape object preservation
  - 범위: chartsheet drawing에 chart anchor와 non-chart shape anchor가 같이 있는 경우 chart sheet host에서 drawing inventory가 chart는 `ChartFrame`, shape는 `UnsupportedRaw`로 유지하고, clean save 후 workbook rels/chartsheet/drawing/drawing rels/chart/content type bytes가 그대로 보존되는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2aq3 DONE` embedded chart drawing unknown relationship preservation
  - 범위: embedded chart drawing rels가 chart anchor와 무관한 알 수 없는 internal relationship으로 opaque part를 함께 가리키는 경우 chart inventory를 유지하면서 drawing rels source bytes, opaque target part bytes, content type, host worksheet/rels, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2aq4 DONE` chartsheet chart drawing unknown relationship preservation
  - 범위: chartsheet chart drawing rels가 chart anchor와 무관한 알 수 없는 internal relationship으로 opaque part를 함께 가리키는 경우 chart sheet host에서 chart inventory를 유지하면서 drawing rels source bytes, opaque target part bytes, workbook rels, chartsheet/rels, content type, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2aq5 DONE` embedded chart drawing external unknown relationship preservation
  - 범위: embedded chart drawing rels가 chart anchor와 무관한 `TargetMode="External"` unknown relationship을 함께 가진 경우 대상 part가 없어도 missing part로 오판하지 않고 drawing rels source bytes, content type, host worksheet/rels, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2aq6 DONE` chartsheet chart drawing external unknown relationship preservation
  - 범위: chartsheet chart drawing rels가 chart anchor와 무관한 `TargetMode="External"` unknown relationship을 함께 가진 경우 대상 part가 없어도 missing part로 오판하지 않고 drawing rels source bytes, workbook rels, chartsheet/rels, content type, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2aq7 DONE` drawing opaque relationship summary overlay
  - 범위: drawing rels의 non-chart internal/external relationship을 `DrawingPartSummary::opaque_relationships`에 입력 순서대로 typed summary로 올리고, internal target은 package URI로 정규화하며 external target과 `TargetMode`는 그대로 보존해서 향후 dirty-save drift 감지 기반을 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ar DONE` embedded chart drawing image relationship preservation
  - 범위: embedded chart drawing에 chart anchor와 picture anchor가 같이 있고 drawing rels에 image relationship/media part가 공존하는 경우 chart inventory는 chart part만 typed로 수집하면서도 opaque image relationship, media bytes, content type, host worksheet/rels, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2as DONE` chartsheet drawing image relationship preservation
  - 범위: chartsheet drawing에 chart anchor와 picture anchor가 같이 있고 drawing rels에 image relationship/media part가 공존하는 경우 chart sheet host, workbook rels, drawing rels의 opaque image relationship, media bytes, content type, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2at DONE` embedded chart user-shapes relationship preservation
  - 범위: embedded chart XML의 `c:userShapes r:id`와 chart rels의 opaque `chartUserShapes` relationship/userShapes part가 style/color support part로 typed 수집되지 않아도 chart rels source bytes, userShapes part, content type, host worksheet/rels, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2au DONE` chartsheet chart user-shapes relationship preservation
  - 범위: chartsheet chart XML의 `c:userShapes r:id`와 chart rels의 opaque `chartUserShapes` relationship/userShapes part가 style/color support part로 typed 수집되지 않아도 chart sheet host, workbook rels, chart rels source bytes, userShapes part, content type, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2av DONE` embedded chart external-data relationship preservation
  - 범위: embedded chart XML의 `c:externalData r:id`와 chart rels의 opaque externalLink relationship/externalLink part가 style/color support part로 typed 수집되지 않아도 chart rels source bytes, externalLink part, content type, host worksheet/rels, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2aw DONE` chartsheet chart external-data relationship preservation
  - 범위: chartsheet chart XML의 `c:externalData r:id`와 chart rels의 opaque externalLink relationship/externalLink part가 style/color support part로 typed 수집되지 않아도 chart sheet host, workbook rels, chart rels source bytes, externalLink part, content type, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ax DONE` embedded chart external TargetMode relationship preservation
  - 범위: embedded chart XML의 `c:externalData r:id`가 chart rels에서 `TargetMode="External"` externalLink relationship을 직접 가리키는 경우 대상 part가 없어도 missing part로 오판하지 않고 chart rels source bytes, content type, host worksheet/rels, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ay DONE` chartsheet chart external TargetMode relationship preservation
  - 범위: chartsheet chart XML의 `c:externalData r:id`가 chart rels에서 `TargetMode="External"` externalLink relationship을 직접 가리키는 경우 대상 part가 없어도 missing part로 오판하지 않고 chart sheet host, workbook rels, chart rels source bytes, content type, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2az DONE` embedded chart missing chart rels preservation
  - 범위: embedded chart가 drawing rels로 chart part에 연결되어 있지만 `xl/charts/_rels/chartN.xml.rels`가 원본 package에 없는 경우 chart relationship inventory가 빈 상태로 유지되고 clean save가 chart rels part를 새로 만들지 않으며 content type, host worksheet/rels, drawing/chart bytes를 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ba DONE` chartsheet chart missing chart rels preservation
  - 범위: chartsheet chart가 drawing rels로 chart part에 연결되어 있지만 `xl/charts/_rels/chartN.xml.rels`가 원본 package에 없는 경우 chart relationship inventory가 빈 상태로 유지되고 clean save가 chart rels part를 새로 만들지 않으며 chart sheet host, workbook rels, content type, drawing/chart bytes를 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bb DONE` embedded chart empty chart rels preservation
  - 범위: embedded chart가 빈 `xl/charts/_rels/chartN.xml.rels` part를 실제로 가진 경우 missing rels와 구분해 chart relationship inventory에 rels part uri/source bytes를 보존하고 clean save에서도 빈 chart rels part, content type, host worksheet/rels, drawing/chart bytes를 그대로 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bc DONE` chartsheet chart empty chart rels preservation
  - 범위: chartsheet chart가 빈 `xl/charts/_rels/chartN.xml.rels` part를 실제로 가진 경우 missing rels와 구분해 chart relationship inventory에 rels part uri/source bytes를 보존하고 clean save에서도 빈 chart rels part, chart sheet host, workbook rels, content type, drawing/chart bytes를 그대로 유지하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bd DONE` embedded chart opaque hyperlink relationship preservation
  - 범위: embedded chart의 chart rels에 chart XML에서 직접 typed 참조하지 않는 external hyperlink relationship과 root/relationship opaque attrs가 있는 경우 style/color support part로 오인하지 않고 chart rels source bytes, content type, host worksheet/rels, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2be DONE` chartsheet chart opaque hyperlink relationship preservation
  - 범위: chartsheet chart의 chart rels에 chart XML에서 직접 typed 참조하지 않는 external hyperlink relationship과 root/relationship opaque attrs가 있는 경우 style/color support part로 오인하지 않고 chart rels source bytes, chart sheet host, workbook rels, content type, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bf DONE` embedded chart opaque package relationship preservation
  - 범위: embedded chart의 chart rels가 chart XML에서 직접 typed 참조하지 않는 internal `package` relationship으로 `xl/embeddings/oleObjectN.bin` 같은 opaque binary part를 가리키는 경우 style/color support part로 오인하지 않고 chart rels source bytes, embedding part bytes, content type, host worksheet/rels, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bg DONE` chartsheet chart opaque package relationship preservation
  - 범위: chartsheet chart의 chart rels가 chart XML에서 직접 typed 참조하지 않는 internal `package` relationship으로 `xl/embeddings/oleObjectN.bin` 같은 opaque binary part를 가리키는 경우 style/color support part로 오인하지 않고 chart rels source bytes, embedding part bytes, chart sheet host, workbook rels, content type, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bh DONE` embedded chart opaque image relationship preservation
  - 범위: embedded chart의 chart rels가 chart XML에서 직접 typed 참조하지 않는 internal image relationship으로 `xl/media/...` image part를 가리키는 경우 style/color support part로 오인하지 않고 chart rels source bytes, media part bytes, content type, host worksheet/rels, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bi DONE` chartsheet chart opaque image relationship preservation
  - 범위: chartsheet chart의 chart rels가 chart XML에서 직접 typed 참조하지 않는 internal image relationship으로 `xl/media/...` image part를 가리키는 경우 style/color support part로 오인하지 않고 chart rels source bytes, media part bytes, chart sheet host, workbook rels, content type, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bj DONE` embedded chart opaque vmlDrawing relationship preservation
  - 범위: embedded chart의 chart rels가 chart XML에서 직접 typed 참조하지 않는 internal `vmlDrawing` relationship으로 VML drawing part를 가리키는 경우 style/color support part로 오인하지 않고 chart rels source bytes, VML part bytes, content type, host worksheet/rels, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bk DONE` chartsheet chart opaque vmlDrawing relationship preservation
  - 범위: chartsheet chart의 chart rels가 chart XML에서 직접 typed 참조하지 않는 internal `vmlDrawing` relationship으로 VML drawing part를 가리키는 경우 style/color support part로 오인하지 않고 chart rels source bytes, VML part bytes, chart sheet host, workbook rels, content type, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bl DONE` embedded chart opaque customXml relationship preservation
  - 범위: embedded chart의 chart rels가 chart XML에서 직접 typed 참조하지 않는 internal `customXml` relationship으로 package root의 `customXml/itemN.xml` part를 가리키는 경우 style/color support part로 오인하지 않고 chart rels source bytes, customXml part bytes, content type, host worksheet/rels, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bm DONE` chartsheet chart opaque customXml relationship preservation
  - 범위: chartsheet chart의 chart rels가 chart XML에서 직접 typed 참조하지 않는 internal `customXml` relationship으로 package root의 `customXml/itemN.xml` part를 가리키는 경우 style/color support part로 오인하지 않고 chart rels source bytes, customXml part bytes, chart sheet host, workbook rels, content type, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bn DONE` embedded chart unknown relationship type preservation
  - 범위: embedded chart의 chart rels가 chart XML에서 직접 typed 참조하지 않는 알 수 없는 relationship type으로 internal opaque part를 가리키는 경우 style/color support part로 오인하지 않고 chart rels source bytes, opaque target part bytes, content type, host worksheet/rels, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bo DONE` chartsheet chart unknown relationship type preservation
  - 범위: chartsheet chart의 chart rels가 chart XML에서 직접 typed 참조하지 않는 알 수 없는 relationship type으로 internal opaque part를 가리키는 경우 style/color support part로 오인하지 않고 chart rels source bytes, opaque target part bytes, chart sheet host, workbook rels, content type, drawing/chart bytes를 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bp DONE` chart opaque relationship summary overlay
  - 범위: chart rels의 style/color support relationship을 제외한 internal/external relationship을 `ChartPartSummary::opaque_relationships`에 입력 순서대로 typed summary로 올리고, internal target은 package URI로 정규화하며 external target과 `TargetMode`는 그대로 보존해서 향후 dirty-save drift 감지 기반을 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bq DONE` chartsheet chart opaque relationship summary regression
  - 범위: chartsheet chart rels의 external hyperlink와 internal package relationship도 `ChartPartSummary::opaque_relationships`에 typed summary로 노출되는지 회귀로 고정해서 embedded/chartsheet chart inventory summary 표면을 맞춤
  - `Step 6.6b2b2b2b2b2f2b2br DONE` chart userShapes/externalData opaque summary regression
  - 범위: embedded/chartsheet chart XML에서 직접 참조되는 `chartUserShapes`와 `externalLink` 관계도 `ChartPartSummary::opaque_relationships`에 typed summary로 노출되는지 회귀로 고정해서 source-byte 보존과 typed overlay 사이의 gap을 줄임
  - `Step 6.6b2b2b2b2b2f2b2bs DONE` mixed chart support and opaque relationship summary
  - 범위: chartsheet drawing inventory의 chart rels에 style/color support relationship과 opaque non-support relationship이 섞여 있는 경우 support relationship collection은 style/color만 순서대로 유지하고 `ChartPartSummary::opaque_relationships`는 opaque target을 package URI로 정규화하며 chart rels source bytes, support parts, opaque target part, content type을 clean save에서 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bt DONE` chart opaque relationship target inventory
  - 범위: chart rels의 non-style/color internal opaque relationship target이 package 안에 존재하는 경우 `SheetDrawingSupportParts`가 URI와 source bytes를 별도 inventory로 노출해서 raw graph overlay가 전체 package clone뿐 아니라 chart support summary 표면에서도 opaque target part를 추적하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bu DONE` drawing opaque relationship target inventory
  - 범위: drawing rels의 non-chart internal opaque relationship target이 package 안에 존재하는 경우 `SheetDrawingSupportParts`가 URI와 source bytes를 별도 inventory로 노출해서 embedded worksheet와 chartsheet drawing raw graph overlay가 opaque target part를 직접 추적하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bv DONE` sheet drawing support save validation
  - 범위: clean save 직전에 sheet drawing support inventory가 추적하는 host sheet/rels, drawing parts/rels, drawing opaque targets, chart parts/rels, chart support parts, chart opaque targets가 package에서 사라진 경우 명시적으로 실패하게 해서 raw graph overlay가 silent data loss를 허용하지 않는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bw DONE` sheet drawing support source byte validation
  - 범위: clean save 직전에 sheet drawing support inventory가 원본 source bytes를 보유한 drawing parts/rels, drawing opaque targets, chart parts/rels, chart support parts, chart opaque targets의 bytes가 package 안에서 변경된 경우 명시적으로 실패하게 해서 raw graph overlay가 silent drift를 허용하지 않는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2bx DONE` sheet drawing support summary validation
  - 범위: clean save 직전에 drawing/chart part를 다시 파싱해 `SheetDrawingSupportParts`의 typed drawing/chart summary와 비교하고 summary overlay가 package bytes와 달라진 경우 명시적으로 실패하게 해서 raw graph overlay의 semantic drift를 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2by DONE` chart summary save validation regression
  - 범위: clean save 직전에 `SheetDrawingSupportParts::chart_summaries`가 package의 chart part/relationships에서 재구성한 summary와 달라진 경우 `explicit chart summary changed` 오류로 실패하는지 직접 회귀로 고정해서 drawing summary drift와 chart summary drift 양쪽 save gate를 테스트로 덮음
  - `Step 6.6b2b2b2b2b2f2b2bz DONE` chart opaque target save validation regression
  - 범위: chart rels의 internal opaque target part가 package 안에서 bytes drift되거나 삭제된 경우 clean save가 `explicit chart opaque relationship target part ...` 오류로 실패하는지 직접 회귀로 고정해서 drawing opaque target과 chart opaque target 양쪽 save gate를 테스트로 덮음
  - `Step 6.6b2b2b2b2b2f2b2ca DONE` chart support target save validation regression
  - 범위: chart style/color support target part가 package 안에서 bytes drift되거나 삭제된 경우 clean save가 `explicit chart support part ...` 오류로 실패하는지 직접 회귀로 고정해서 chart support relationship target save gate를 테스트로 덮음
  - `Step 6.6b2b2b2b2b2f2b2cb DONE` chart relationships part save validation regression
  - 범위: chart relationship part 자체가 package 안에서 bytes drift되거나 삭제된 경우 clean save가 `explicit chart relationships part ...` 오류로 실패하는지 직접 회귀로 고정해서 chart rels source-byte/missing save gate를 테스트로 덮음
  - `Step 6.6b2b2b2b2b2f2b2cc DONE` drawing relationships part save validation regression
  - 범위: drawing relationship part 자체가 package 안에서 bytes drift되거나 삭제된 경우 clean save가 `explicit drawing relationships part ...` 오류로 실패하는지 직접 회귀로 고정해서 drawing rels source-byte/missing save gate를 테스트로 덮음
  - `Step 6.6b2b2b2b2b2f2b2cd DONE` drawing part save validation regression
  - 범위: drawing part 자체가 package 안에서 bytes drift되거나 삭제된 경우 clean save가 `explicit drawing part ...` 오류로 실패하는지 직접 회귀로 고정해서 drawing part source-byte/missing save gate를 테스트로 덮음
  - `Step 6.6b2b2b2b2b2f2b2ce DONE` chart part save validation regression
  - 범위: chart part 자체가 package 안에서 bytes drift되거나 삭제된 경우 clean save가 `explicit drawing chart part ...` 오류로 실패하는지 직접 회귀로 고정해서 chart part source-byte/missing save gate를 테스트로 덮음
  - `Step 6.6b2b2b2b2b2f2b2cf DONE` sheet drawing host save validation regression
  - 범위: sheet drawing support inventory가 추적하는 host sheet part 또는 host relationships part가 package에서 삭제된 경우 clean save가 `explicit drawing host ... part is missing` 오류로 실패하는지 직접 회귀로 고정해서 drawing host save gate를 테스트로 덮음
  - `Step 6.6b2b2b2b2b2f2b2cg DONE` sheet drawing host source byte validation
  - 범위: sheet drawing support inventory가 host sheet part와 host relationships part의 source bytes를 수집하고 clean save 직전에 해당 bytes가 package 안에서 drift된 경우 `explicit drawing host ... bytes changed` 오류로 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ch DONE` empty sheet drawing host bytes invariant
  - 범위: drawing 관계가 없는 worksheet에서도 host sheet source bytes는 수집하되, host bytes만으로는 sheet drawing support inventory가 non-empty가 되지 않는다는 invariant를 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ci DONE` embedded drawing host source byte inventory parity
  - 범위: embedded chart drawing support inventory도 chartsheet와 동일하게 host worksheet part와 host relationships part source bytes를 typed/raw graph 표면에 노출하는지 기존 embedded chart fixture에서 직접 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2cj DONE` chartsheet drawing relationship source byte inventory parity
  - 범위: chartsheet drawing inventory fixture에서 drawing rels와 chart rels source bytes가 `SheetDrawingSupportParts` raw graph 표면에 직접 노출되는지 고정해서 host/chart/drawing part bytes와 relationship part bytes 검증 표면을 맞춤
  - `Step 6.6b2b2b2b2b2f2b2ck DONE` embedded chart drawing/chart source byte inventory parity
  - 범위: embedded chart drawing inventory fixture에서 drawing part/rels와 chart part/rels source bytes가 `SheetDrawingSupportParts` raw graph 표면에 직접 노출되는지 고정해서 chartsheet source-byte parity와 맞춤
  - `Step 6.6b2b2b2b2b2f2b2cl DONE` chartsheet drawing/chart source byte inventory parity
  - 범위: chartsheet drawing inventory fixture에서 drawing part와 chart part source bytes가 `SheetDrawingSupportParts` raw graph 표면에 직접 노출되는지 고정해서 embedded source-byte parity와 맞춤
  - `Step 6.6b2b2b2b2b2f2b2cm DONE` embedded drawing host save validation parity
  - 범위: embedded chart drawing support inventory가 추적하는 host worksheet part와 host relationships part가 package에서 삭제되거나 bytes drift된 경우 clean save가 명시적으로 실패하는지 회귀로 고정해서 chartsheet host validation과 맞춤
  - `Step 6.6b2b2b2b2b2f2b2cn DONE` embedded chart support part save validation parity
  - 범위: embedded chart drawing support inventory가 추적하는 chart style support part가 package에서 삭제되거나 bytes drift된 경우 clean save가 명시적으로 실패하는지 회귀로 고정해서 chartsheet chart support validation과 맞춤
  - `Step 6.6b2b2b2b2b2f2b2co DONE` embedded chart relationships save validation parity
  - 범위: embedded chart drawing support inventory가 추적하는 chart relationships part가 package에서 삭제되거나 bytes drift된 경우 clean save가 명시적으로 실패하는지 회귀로 고정해서 chartsheet chart rels validation과 맞춤
  - `Step 6.6b2b2b2b2b2f2b2cp DONE` embedded chart opaque target save validation parity
  - 범위: embedded chart drawing support inventory가 추적하는 chart opaque relationship target part가 package에서 삭제되거나 bytes drift된 경우 clean save가 명시적으로 실패하는지 회귀로 고정해서 chartsheet chart opaque target validation과 맞춤
  - `Step 6.6b2b2b2b2b2f2b2cq DONE` chartsheet chart opaque target save validation parity
  - 범위: chartsheet chart drawing support inventory가 추적하는 `chartUserShapes` opaque relationship target part가 package에서 삭제되거나 bytes drift된 경우 clean save가 명시적으로 실패하는지 회귀로 고정해서 embedded userShapes validation과 맞춤
  - `Step 6.6b2b2b2b2b2f2b2cr DONE` chart externalData opaque target save validation parity
  - 범위: embedded/chartsheet chart drawing support inventory가 추적하는 `externalData` externalLink target part가 package에서 삭제되거나 bytes drift된 경우 clean save가 명시적으로 실패하는지 회귀로 고정해서 userShapes opaque target validation과 맞춤
  - `Step 6.6b2b2b2b2b2f2b2cs DONE` chart external TargetMode opaque overlay invariant
  - 범위: embedded/chartsheet chart external TargetMode 관계는 `ChartOpaqueRelationshipSummary`에 target/TargetMode를 보존하되 internal opaque target part inventory에는 올리지 않는다는 invariant를 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ct DONE` drawing external TargetMode opaque overlay invariant
  - 범위: embedded/chartsheet drawing external TargetMode 관계는 `DrawingOpaqueRelationshipSummary`에 target/TargetMode를 보존하되 internal opaque target part inventory에는 올리지 않는다는 invariant를 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2cu DONE` chartsheet drawing opaque target save validation parity
  - 범위: chartsheet drawing support inventory가 추적하는 drawing opaque relationship target part가 package에서 삭제되거나 bytes drift된 경우 clean save가 명시적으로 실패하는지 회귀로 고정해서 embedded drawing opaque target validation과 맞춤
  - `Step 6.6b2b2b2b2b2f2b2cv DONE` chart support external TargetMode overlay invariant
  - 범위: embedded/chartsheet chart style/color support 관계가 `TargetMode="External"`일 때 `ChartSupportRelationshipBinding`에 target mode를 보존하되 internal chart support part inventory에는 올리지 않는다는 invariant를 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2cw DONE` chart support TargetMode case-insensitive external handling
  - 범위: embedded/chartsheet chart style/color support 관계가 mixed-case `TargetMode` external 값을 쓰더라도 원문 target mode는 summary에 보존하고 외부 target은 internal chart support part로 로드하지 않는다는 invariant를 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2cx DONE` chart/drawing opaque TargetMode case-insensitive external handling
  - 범위: embedded/chartsheet chart externalLink와 drawing opaque external 관계가 mixed-case `TargetMode` external 값을 쓰더라도 원문 target mode는 summary에 보존하고 외부 target은 internal opaque target part inventory에 올리지 않는다는 invariant를 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2cy DONE` chartsheet chart part save validation parity
  - 범위: chartsheet drawing support inventory가 추적하는 chart summary와 chart part가 save 직전에 drift되거나 삭제된 경우 clean save가 명시적으로 실패하는지 회귀로 고정해서 embedded chart part validation과 맞춤
  - `Step 6.6b2b2b2b2b2f2b2cz DONE` chartsheet drawing part save validation parity
  - 범위: chartsheet drawing support inventory가 추적하는 drawing summary와 drawing part가 save 직전에 drift되거나 삭제된 경우 clean save가 명시적으로 실패하는지 회귀로 고정해서 embedded drawing part validation과 맞춤
  - `Step 6.6b2b2b2b2b2f2b2d DONE` chartsheet drawing relationships save validation parity
  - 범위: chartsheet drawing support inventory가 추적하는 drawing relationships part가 save 직전에 drift되거나 삭제된 경우 clean save가 명시적으로 실패하는지 회귀로 고정해서 embedded drawing relationships validation과 맞춤
  - `Step 6.6b2b2b2b2b2f2b2da DONE` chart colors support part save validation parity
  - 범위: embedded/chartsheet chart drawing support inventory가 추적하는 chart color style support part가 save 직전에 drift되거나 삭제된 경우 clean save가 명시적으로 실패하는지 회귀로 고정해서 chart style support validation과 맞춤
  - `Step 6.6b2b2b2b2b2f2b2db DONE` workbook relationships source byte save validation
  - 범위: workbook-level relationship graph가 save 직전에 source bytes drift된 경우 clean save가 명시적으로 실패하도록 `WorkbookSupportParts`에 workbook rels source bytes를 보존하고 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dc DONE` workbook relationships structural summary overlay
  - 범위: workbook-level relationships part의 root attr, extra root child, relationship order, extra attrs, normalized target을 `WorkbookSupportParts` raw graph summary로 노출해 worksheet/drawing/chart rels structural overlay와 parity를 맞춤
  - `Step 6.6b2b2b2b2b2f2b2dd DONE` workbook relationships summary save validation
  - 범위: clean save validation에서 workbook relationships structural summary drift를 source-byte drift와 분리해 명시적으로 실패시키고, XML declaration 같은 summary-equivalent byte drift는 기존 source-byte gate가 계속 잡도록 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2de DONE` dirty-save workbook relationships summary bypass regression
  - 범위: dirty worksheet save에서 calcChain invalidation이 workbook relationships summary/source bytes를 의도적으로 바꾸는 경우 final save validation이 strict summary/source-byte gate로 오판하지 않고, saved rels summary에서 calcChain 관계가 제거되는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2df DONE` workbook external relationship summary preservation
  - 범위: workbook-level relationships part의 `TargetMode="External"` 계열 외부 관계가 package target part로 오인되지 않고, raw graph summary에서 target/TargetMode/extra attrs를 원문대로 보존하며 clean save 후에도 유지되는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dg DONE` package content types source byte validation
  - 범위: workbook support raw graph가 `[Content_Types].xml` source bytes를 추적해 clean validation에서 drift를 명시적으로 실패시키고, dirty calcChain invalidation에서는 content type override 제거로 인한 의도적 byte 변경을 final validation이 오판하지 않도록 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dh DONE` package content types missing part validation
  - 범위: workbook support raw graph가 추적하는 `[Content_Types].xml` part가 clean validation 직전에 삭제된 경우 missing part 오류로 명시 실패하도록 회귀로 고정하고, validation 옵션 이름을 package source-byte 범위에 맞게 정리
  - `Step 6.6b2b2b2b2b2f2b2di DONE` root package relationships source and summary validation
  - 범위: package-level `_rels/.rels` source bytes와 structural summary를 `WorkbookSupportParts` raw graph에 올리고, clean validation 직전에 missing/source-byte drift/summary drift를 명시적으로 실패시키도록 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dj DONE` root package external relationship summary preservation
  - 범위: package-level `_rels/.rels`의 `TargetMode="External"` 계열 외부 관계가 package target part로 오인되지 않고, raw graph summary에서 target/TargetMode/extra attrs를 원문대로 보존하며 clean save 후에도 유지되는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dk DONE` dirty-save root package relationships preservation
  - 범위: dirty worksheet save에서 calcChain invalidation이 workbook rels/content types는 의도적으로 변경하더라도 root package relationships `_rels/.rels` source bytes와 structural summary는 그대로 보존되는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dl DONE` package-level raw graph inventory parity
  - 범위: load 시 `[Content_Types].xml`, root `_rels/.rels`, workbook relationships source bytes와 normalized structural summaries가 `WorkbookSupportParts` raw graph 표면에 직접 노출되는지 한 번에 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dm DONE` content types structural summary overlay
  - 범위: `[Content_Types].xml`의 root attrs, child order, Default/Override attrs를 `ContentTypesPartSummary`로 추적하고 clean validation에서 source-byte drift와 structural summary drift를 분리해 실패하도록 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dn DONE` content types structural inventory regression
  - 범위: `[Content_Types].xml` root extra child, Default/Override extra attrs, child order가 `ContentTypesPartSummary`에 직접 노출되고 clean save에서 원문대로 보존되는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2do DONE` calcChain content types strip preservation
  - 범위: dirty calcChain invalidation이 `[Content_Types].xml`에서 calcChain override만 제거하고 root attrs, unknown root child, 다른 Default/Override extra attrs 및 chart style override는 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dp DONE` calcChain workbook relationships strip preservation
  - 범위: dirty calcChain invalidation이 workbook relationships part에서 calcChain 관계만 제거하고 root attrs, unknown root child, unrelated relationship extra attrs/inner XML은 그대로 보존하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dq DONE` dirty calcChain package XML structure preservation
  - 범위: 실제 load → dirty worksheet mutation → save 경로에서 calcChain invalidation이 `[Content_Types].xml` 및 workbook relationships의 root attrs, unknown root child, unrelated attrs/inner XML을 보존하면서 calcChain metadata만 제거하는지 통합 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dr DONE` content types child-order validation
  - 범위: clean validation에서 `[Content_Types].xml`의 `Default`/`Override` child order drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ds DONE` workbook relationships order validation
  - 범위: clean validation에서 workbook relationships part의 relationship order drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dt DONE` package relationships order validation
  - 범위: clean validation에서 root package relationships `_rels/.rels`의 relationship order drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2du DONE` package relationships inner XML validation
  - 범위: clean validation에서 root package relationships `_rels/.rels`의 relationship inner XML drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dv DONE` workbook relationships inner XML validation
  - 범위: clean validation에서 workbook relationships part의 relationship inner XML drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dw DONE` content types root-extra-child validation
  - 범위: clean validation에서 `[Content_Types].xml` root의 unknown child drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dx DONE` package relationships root-extra-child validation
  - 범위: clean validation에서 root package relationships `_rels/.rels` root의 unknown child drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dy DONE` workbook relationships root-extra-child validation
  - 범위: clean validation에서 workbook relationships part root의 unknown child drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2dz DONE` content types entry-attr validation
  - 범위: clean validation에서 `[Content_Types].xml`의 `Default`/`Override` entry-local extra attr drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ea DONE` package relationships entry-attr validation
  - 범위: clean validation에서 root package relationships `_rels/.rels`의 relationship entry-local extra attr drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2eb DONE` workbook relationships entry-attr validation
  - 범위: clean validation에서 workbook relationships part의 relationship entry-local extra attr drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ec DONE` package raw graph root-attr validation
  - 범위: clean validation에서 `[Content_Types].xml`, root package relationships `_rels/.rels`, workbook relationships part의 loaded root extra attr drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ed DONE` package raw graph loaded root-child validation
  - 범위: clean validation에서 `[Content_Types].xml`, root package relationships `_rels/.rels`, workbook relationships part의 loaded root extra child drift가 source-byte drift 이전의 structural summary drift로 명시 실패하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ee DONE` relationships root preservation
  - 범위: load/clean-save 경로에서 root package relationships `_rels/.rels` 및 workbook relationships part의 root extra attr, root extra child, relationship extra attr가 structural summary와 원문 보존 양쪽에 남는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ef DONE` relationships inner XML preservation
  - 범위: load/clean-save 경로에서 root package relationships `_rels/.rels` 및 workbook relationships part의 relationship inner XML이 structural summary와 원문 보존 양쪽에 남는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2eg DONE` package raw graph byte preservation
  - 범위: clean load/save 경로에서 `[Content_Types].xml`, root package relationships `_rels/.rels`, workbook relationships part bytes가 원본 그대로 보존되는지 상위 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2eh DONE` dirty calcChain package relationships preservation
  - 범위: 실제 dirty calcChain invalidation save 경로에서 root package relationships `_rels/.rels`의 root attrs, root extra child, relationship attrs/inner XML이 byte-level로 그대로 보존되는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ei DONE` dirty calcChain exact strip output
  - 범위: 실제 dirty calcChain invalidation save 경로에서 `[Content_Types].xml` 및 workbook relationships part가 calcChain strip helper의 exact output과 byte-level로 일치하는지 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ej DONE` worksheet support byte preservation
  - 범위: clean load/save 경로에서 worksheet XML, worksheet relationships, comments, VML drawing support part bytes가 원본 그대로 보존되는지 상위 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ek DONE` style/theme byte preservation
  - 범위: clean load/save 경로에서 `xl/styles.xml` 및 `xl/theme/theme1.xml` support part bytes가 원본 그대로 보존되는지 상위 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2el DONE` dirty style/theme byte preservation
  - 범위: dirty worksheet save 경로에서도 `xl/styles.xml` 및 `xl/theme/theme1.xml` support part bytes가 원본 그대로 보존되는지 상위 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2em DONE` workbook part byte preservation
  - 범위: clean load/save 및 dirty worksheet save 경로에서 `xl/workbook.xml` part bytes가 원본 그대로 보존되는지 상위 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2en DONE` dirty package raw graph byte preservation
  - 범위: 일반 dirty worksheet save 경로에서 `[Content_Types].xml`, root package relationships `_rels/.rels`, workbook relationships part bytes가 원본 그대로 보존되는지 상위 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2eo DONE` dirty unmodified package part byte preservation
  - 범위: 워크시트 하나만 dirty인 저장 경로에서 해당 worksheet XML만 재작성되고 workbook/styles/theme/package relationship 계열 파트 bytes는 원본 그대로 보존되는지 상위 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2ep DONE` dirty package part compression method preservation
  - 범위: mixed ZIP compression method를 가진 workbook에서 dirty worksheet save 후에도 모든 package part의 compression method가 원본과 동일하게 유지되는지 상위 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2eq DONE` dirty package part order preservation
  - 범위: dirty worksheet save 후 package part entry 순서가 원본과 동일하게 유지되는지 상위 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2er DONE` dirty package part content type preservation
  - 범위: dirty worksheet save 후 모든 package part의 resolved content type이 원본과 동일하게 유지되는지 상위 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2es DONE` clean all package part byte preservation
  - 범위: clean load/save 경로에서 synthetic workbook의 모든 package part bytes가 원본 그대로 보존되는지 상위 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2et DONE` clean package part metadata preservation
  - 범위: mixed ZIP compression method를 가진 workbook의 clean load/save 경로에서 package part entry 순서, compression method, resolved content type metadata가 원본과 동일하게 유지되는지 상위 회귀로 고정
  - `Step 6.6b2b2b2b2b2f2b2eu DONE` clean package part set preservation
  - 범위: clean load/save 경로에서 package part set이 원본과 동일해 임의 part 추가/삭제가 발생하지 않는지 상위 회귀로 고정
- 목표
  - 현재 core worksheet rewrite 이후 남아 있는 fidelity gap을 좁힌다.
  - style/theme/merge/comment/hyperlink/formula cached-value 계열 보존을 순차적으로 올린다.
- 산출물
  - lossless preservation slice별 구현
  - synthetic workbook regression fixture 확대
- 선행 의존성
  - 없음
  - 다만 Step 5와 충돌하지 않게 write scope를 분리한다.
- 병렬화 가능
  - `Step 6.5` style/theme typed preservation
  - `Step 6.6` hyperlink/comment mutation-aware rewrite
  - synthetic workbook regression fixture 확대

### Step 7. Windows Oracle And Corpus Validation

- 진행
  - `Step 7.1 DONE` OM source pending output summary
  - 범위: `OmCaptureSummary`가 Windows capture runner가 materialize해야 하는 pending output 파일명을 순서대로 노출하고, pinned `om_sources.toml` regression이 count뿐 아니라 exact output contract를 검증하도록 고정
  - `Step 7.2 DONE` office-capture pending output summary
  - 범위: `office-capture` plan/JSON summary가 manifest/log/checksum을 제외한 실제 Windows capture payload 파일명 5개를 순서대로 노출해 `om_sources.toml` pending output contract와 runner materialization surface를 연결하도록 고정
  - `Step 7.3 DONE` execution plan pending output contract
  - 범위: materialized `execution_plan.json`과 in-memory `CaptureExecutionPlan`이 Windows capture payload 파일명 5개를 순서대로 노출해 execution bundle 검증 표면에서도 pending output contract를 직접 확인하도록 고정
  - `Step 7.4 DONE` execution receipt expected output contract
  - 범위: materialized `execution_receipt.template.json`이 Windows capture payload 파일명 5개를 `expectedCaptureOutputs`로 담아 실행자/자동화가 receipt 단계에서도 pending output contract를 확인할 수 있도록 고정
  - `Step 7.5 DONE` capture manifest expected output contract
  - 범위: `capture_manifest.json`이 Windows capture payload 파일명 5개를 `expectedCaptureOutputs`로 담고, completion manifest에서는 receipt의 expected output contract와 일치하는지 검증하도록 고정
  - `Step 7.6 DONE` capture checksum expected output coverage
  - 범위: `output_checksums.json`의 relative output path set이 manifest의 `expectedCaptureOutputs` payload 파일명 전체를 덮는지 회귀로 고정
  - `Step 7.7 DONE` completion receipt expected output validation
  - 범위: execution receipt가 `expectedCaptureOutputs`를 명시한 경우 completion 단계에서 plan의 Windows capture payload contract와 정확히 일치하지 않으면 명시적으로 실패하도록 고정
  - `Step 7.8 DONE` legacy execution receipt compatibility
  - 범위: `expectedCaptureOutputs`가 없는 기존 execution receipt JSON도 completion에서 계속 허용하되, manifest-level expected output contract는 plan 기준으로 기록되는지 회귀로 고정
  - `Step 7.9 DONE` capture expected output contract documentation
  - 범위: Windows capture runner 문서가 5개 payload 파일명 contract와 plan/receipt/manifest/checksum 검증 표면, legacy receipt 호환 정책을 현재 구현과 맞게 설명하도록 갱신
  - `Step 7.10 DONE` capture manifest writable output coverage
  - 범위: `capture_manifest.json`의 `writableOutputs` payload 경로 basename 집합이 `expectedCaptureOutputs`와 정확히 일치하는지 회귀로 고정해 manifest가 실행자가 써야 하는 실제 output path contract를 빠짐없이 노출하도록 검증
  - `Step 7.11 DONE` execution plan declared output coverage
  - 범위: `execution_plan.json`의 command/manual step output basename 집합이 `pending_capture_outputs` payload contract를 정확히 덮는지 회귀로 고정해 실행 계획과 capture payload contract가 분리되어 drift되지 않도록 검증
  - `Step 7.12 DONE` direct exec status path contract
  - 범위: `direct_exec_status.template.json`의 capture script, receipt, manifest, checksum 경로가 materialized execution bundle의 canonical path contract와 일치하는지 회귀로 고정해 direct launcher 결과와 completion 입력이 같은 파일들을 가리키도록 검증
  - `Step 7.13 DONE` completion missing payload artifact validation
  - 범위: completion 단계가 5개 Windows capture payload 파일 각각의 누락을 `MissingArtifact`와 정확한 logical name으로 실패시키는지 회귀로 고정해 incomplete oracle capture bundle이 manifest/checksum으로 닫히지 않도록 검증
  - `Step 7.14 DONE` completion receipt status validation
  - 범위: execution receipt의 command/manual step result가 `completed`가 아닌 경우 completion 단계가 manifest/checksum을 닫지 않고 명시적으로 실패하도록 검증해 pending/failed oracle capture 결과가 성공 bundle로 승격되지 않도록 고정
  - `Step 7.15 DONE` modern receipt result coverage validation
  - 범위: `expectedCaptureOutputs`가 있는 execution receipt는 조건 없는 command result와 manual step result 이름이 execution plan과 맞아야 completion이 진행되도록 검증해 누락되거나 알 수 없는 capture step 결과가 성공 bundle에 포함되지 않도록 고정
  - `Step 7.16 DONE` capture receipt validation contract documentation
  - 범위: Windows capture runner 문서가 modern receipt의 completed status requirement, command/manual result name coverage, 조건부 fallback command optional 정책, 실패 시 manifest/checksum 미생성 contract를 현재 구현과 맞게 설명하도록 갱신
  - `Step 7.17 DONE` codegen capture manifest contract validation
  - 범위: `office-codegen` capture bundle loader가 completed `capture_manifest.json`과 `output_checksums.json`이 있으면 expected payload, writable output basename, checksum coverage contract를 검증해 incomplete oracle capture bundle이 canonical `office-idl` 생성 입력으로 승격되지 않도록 고정
  - `Step 7.18 DONE` codegen embedded receipt contract validation
  - 범위: `office-codegen` capture bundle loader가 completed manifest의 embedded `executionReceipt`를 재검증해 expected payload mismatch, unknown/missing result name, pending/failed command/manual status가 canonical `office-idl` 생성 입력으로 통과하지 않도록 고정
  - `Step 7.19 DONE` codegen checksum-listed payload existence validation
  - 범위: `office-codegen` capture bundle loader가 `output_checksums.json`에 listed된 expected payload relative path를 bundle root 아래 실제 파일로 재검증해 checksum manifest만 완성된 incomplete bundle이 canonical `office-idl` 생성 입력으로 통과하지 않도록 고정
  - `Step 7.20 DONE` codegen checksum digest validation
  - 범위: `office-codegen` capture bundle loader가 checksum-listed expected payload 파일의 실제 SHA-256 digest를 `output_checksums.json` 값과 비교해 stale/tampered oracle capture artifact가 canonical `office-idl` 생성 입력으로 통과하지 않도록 고정
  - `Step 7.21 DONE` codegen checksum validator contract documentation
  - 범위: Windows capture runner 문서가 `office-codegen`의 completed bundle 재검증 범위(expected payload, writable output basename, checksum coverage, file existence, SHA-256 digest, embedded receipt contract)를 현재 구현과 맞게 설명하도록 갱신
  - `Step 7.22 DONE` codegen checksum relative path validation
  - 범위: `office-codegen` capture bundle loader가 `output_checksums.json` keys를 bundle-relative path로 제한해 absolute/rooted/drive-qualified checksum path가 bundle root 밖 artifact를 가리키거나 portable validation을 우회하지 못하도록 고정
  - `Step 7.23 DONE` codegen checksum unique payload path validation
  - 범위: `office-codegen` capture bundle loader가 expected payload filename별 checksum path를 정확히 하나로 제한해 duplicate basename checksum entries가 임의 path 선택이나 stale artifact 검증 우회를 만들지 못하도록 고정
  - `Step 7.24 DONE` codegen checksum exact payload path validation
  - 범위: `office-codegen` capture bundle loader가 expected payload filename별 checksum key를 canonical relative path와 정확히 대조해 같은 basename의 wrong-directory checksum entry가 실제 loader input과 다른 artifact를 검증하지 못하도록 고정
  - `Step 7.25 DONE` codegen checksum exact payload name-set validation
  - 범위: `office-codegen` capture bundle loader가 `output_checksums.json` payload filename set을 manifest-level `expectedCaptureOutputs`와 정확히 대조해 예상 외 checksum payload가 completed oracle bundle contract에 섞이지 못하도록 고정
  - `Step 7.26 DONE` codegen writable output exact logical key validation
  - 범위: `office-codegen` capture bundle loader가 completed `capture_manifest.json`의 `writableOutputs` logical key set을 canonical 5개 output key와 정확히 대조해 예상 외 writable output entry가 oracle bundle contract에 섞이지 못하도록 고정
  - `Step 7.27 DONE` codegen writable output exact path validation
  - 범위: `office-codegen` capture bundle loader가 completed `capture_manifest.json`의 `writableOutputs` logical key별 path 값을 canonical relative output path suffix와 대조해 basename만 맞는 wrong-directory writable output이 oracle bundle contract를 통과하지 못하도록 고정
  - `Step 7.28 DONE` codegen embedded receipt duplicate result validation
  - 범위: `office-codegen` capture bundle loader가 completed manifest의 embedded `executionReceipt.commandResults`와 `manualStepResults`에서 같은 result name이 중복되는 경우를 거부해 receipt result coverage가 set collapse로 통과하지 못하도록 고정
  - `Step 7.29 DONE` codegen expected output duplicate validation
  - 범위: `office-codegen` capture bundle loader가 completed manifest와 embedded `executionReceipt`의 `expectedCaptureOutputs`에서 duplicate payload name을 거부해 expected output coverage가 set collapse로 통과하지 못하도록 고정
  - `Step 7.30 DONE` capture manifest/checksum exact output contract regression
  - 범위: `office-capture`가 생성하는 completed `capture_manifest.json`과 `output_checksums.json` 테스트가 payload/known auxiliary writable output logical key set, canonical path suffix, payload plus `capture.log` checksum filename set을 expected output contract와 exact match로 검증하도록 강화하고, `office-codegen` validator가 known auxiliary writable/checksum output은 허용하되 payload key/path는 계속 exact 검증하도록 정렬
  - `Step 7.31 DONE` capture completion duplicate command result validation
  - 범위: `office-capture` completion 단계가 modern receipt `commandResults`에서 같은 command name이 중복되는 경우를 result mismatch로 거부해 duplicate command result가 required command coverage로 접혀 completed bundle로 승격되지 못하도록 고정
  - `Step 7.32 DONE` capture completion duplicate manual result regression
  - 범위: `office-capture` completion 단계가 modern receipt `manualStepResults`에서 같은 manual step name이 중복되는 경우도 result mismatch로 거부되는지 회귀로 고정해 manual step coverage가 duplicate entry로 통과하지 못하도록 보강
  - `Step 7.33 DONE` capture completion duplicate expected output regression
  - 범위: `office-capture` completion 단계가 modern receipt `expectedCaptureOutputs`에 duplicate payload name이 들어간 경우를 expected output mismatch로 거부하는지 회귀로 고정해 expected output coverage가 duplicate entry로 통과하지 못하도록 보강
  - `Step 7.34 DONE` capture pending output source centralization
  - 범위: `office-capture`가 plan summary, execution plan/receipt template, completion expected-output validation에서 쓰는 pending capture payload filename 목록을 `pending_capture_output_names()` helper로 중앙화해 같은 5개 payload contract가 코드 경로별 inline 목록으로 drift되지 않도록 정리
  - `Step 7.35 DONE` capture writable output contract source centralization
  - 범위: `office-capture` completed bundle 테스트가 writable output logical key/suffix와 payload writable key mapping을 `writable_output_map()` 및 `payload_writable_output_keys()` helper에서 가져오도록 정리해 manifest/checksum output contract 회귀가 코드 경로별 inline 목록과 drift되지 않도록 보강
  - `Step 7.36 DONE` codegen source registry test corpus summary
  - 범위: `specs/sources.toml` registry를 valid TOML schema로 정리하고, `office-codegen`이 enabled official/open-source/synthetic/real-world corpus와 validation mode를 typed summary로 읽어 후속 oracle/corpus runner가 같은 source contract를 재사용할 수 있도록 고정
  - `Step 7.37 DONE` codegen differential report model
  - 범위: `office-codegen`에 Excel oracle 결과와 runtime 결과를 비교한 case-level outcome, status counts, artifact links를 담는 serde 가능한 `DifferentialReport` 모델과 builder를 추가해 후속 oracle/corpus runner가 동일한 regression report contract를 출력할 수 있도록 고정
  - `Step 7.38 DONE` codegen differential report import validation
  - 범위: `office-codegen`이 differential report JSON/path를 다시 로드하면서 `caseCount`와 `statusCounts`가 실제 case list와 일치하는지 검증하도록 추가해 후속 runner가 생성한 stale/malformed regression report가 downstream gate를 통과하지 못하도록 고정
  - `Step 7.39 DONE` codegen differential report gate summary
  - 범위: `office-codegen`이 differential report에서 failed/missing-oracle/missing-runtime case를 blocking regression으로 분류하고 unsupported/skipped는 별도 non-blocking count로 노출하는 gate summary를 제공해 후속 CI/oracle runner가 동일한 pass/fail 기준을 재사용할 수 있도록 고정
  - `Step 7.40 DONE` codegen differential report export path
  - 범위: `office-codegen`이 differential report를 validate 후 pretty JSON artifact로 저장하고 다시 import 가능한지 검증하는 writer API를 추가해 후속 oracle/corpus runner가 report 생성/검증/게이트까지 같은 contract로 연결할 수 있도록 고정
  - `Step 7.41 DONE` codegen differential report source context
  - 범위: `office-codegen` differential report에 source registry 기반 project/profile/corpus/validation context를 선택적으로 부착하는 builder를 추가해 후속 oracle/corpus runner의 report artifact가 어떤 source contract에서 생성됐는지 추적 가능하도록 고정
  - `Step 7.42 DONE` codegen differential report context validation
  - 범위: `office-codegen`이 differential report의 source registry context를 현재 `SourceRegistrySummary`와 대조하고 context 누락 또는 profile/corpus/validation drift를 contract error로 거부하도록 추가해 다른 registry에서 생성된 report가 같은 CI gate에 섞이지 못하도록 고정
  - `Step 7.43 DONE` codegen differential report context-aware gate
  - 범위: `office-codegen`이 differential report gate summary 생성 전에 source registry context를 검증하는 wrapper API를 제공해 CI/oracle runner가 stale 또는 다른 registry에서 생성된 report를 blocking summary로 계산하기 전에 동일 contract error로 거부하도록 고정
  - `Step 7.44 DONE` codegen differential report context-aware gate import
  - 범위: `office-codegen`이 differential report JSON artifact path를 로드하면서 stale count 검증과 source registry context 검증을 거친 뒤 gate summary를 반환하는 import API를 제공해 CI/oracle runner가 파일 기반 regression report를 단일 계약 경로로 판정하도록 고정
  - `Step 7.45 DONE` codegen differential gate summary artifact writer
  - 범위: `office-codegen`이 context-aware differential report artifact를 gate summary JSON으로 저장하는 writer API를 제공해 CI/oracle runner가 검증된 report에서 pass/fail 요약 artifact를 생성하고 downstream job이 동일한 pretty JSON contract를 소비하도록 고정
  - `Step 7.46 DONE` codegen differential gate summary import validation
  - 범위: `office-codegen`이 gate summary JSON/path artifact를 다시 로드하면서 `blockingCaseCount`, `blockingCases`, `passed` invariant를 검증하도록 추가해 downstream CI job이 stale 또는 손상된 gate artifact를 pass/fail 판단 입력으로 쓰지 못하도록 고정
  - `Step 7.47 DONE` differential regression artifact contract documentation
  - 범위: `docs/specs/differential_regression_reports.md`에 source registry context, differential report JSON, gate summary JSON, context-aware report-to-gate artifact flow, contract error와 compatibility failure 구분을 문서화해 후속 CI/oracle runner가 Step 7.37~7.46 API를 같은 입출력 계약으로 구현하도록 고정
  - `Step 7.48 DONE` codegen differential artifact filename contract
  - 범위: `office-codegen`이 `differential_report.json`과 `differential_gate_summary.json` canonical artifact filename을 typed `DifferentialArtifactContract` API로 노출하고 문서와 회귀 테스트로 고정해 후속 CI/oracle runner가 report/gate artifact 이름을 별도 inline 문자열로 drift시키지 않도록 보강
  - `Step 7.49 DONE` codegen differential artifact path contract
  - 범위: `office-codegen`이 output root 아래 canonical report/gate summary path를 계산하는 `DifferentialArtifactPaths`와 `differential_artifact_paths` API를 제공하고 문서와 회귀 테스트로 고정해 후속 CI/oracle runner가 filename join 규칙을 별도 구현하지 않도록 보강
  - `Step 7.50 DONE` codegen differential output-root writer
  - 범위: `office-codegen`이 output root 하나로 `differential_report.json`과 `differential_gate_summary.json`을 canonical path에 쓰고 source registry context 검증을 거친 gate summary와 실제 path set을 반환하는 writer API를 제공해 후속 CI/oracle runner의 artifact materialization 경로를 단일 계약으로 고정
  - `Step 7.51 DONE` codegen differential output-root preflight validation
  - 범위: output-root writer가 report count와 source registry context를 파일/디렉터리 생성 전에 검증하도록 강화하고 context 누락 시 report-only partial artifact가 남지 않는지 회귀로 고정해 CI/oracle runner artifact materialization이 stale context를 안전하게 거부하도록 보강
  - `Step 7.52 DONE` codegen differential output-root import validation
  - 범위: output root에서 canonical report/gate artifact를 함께 로드하고 source registry context와 gate invariant뿐 아니라 저장된 gate summary가 report-derived gate와 일치하는지 검증하는 API를 추가해 downstream CI job이 drift된 gate artifact를 독립 pass/fail 입력으로 쓰지 못하도록 고정
  - `Step 7.53 DONE` codegen validated differential bundle outcome accessors
  - 범위: 검증된 `DifferentialArtifactBundle`에서 `passed`, `blocking_case_count`, `blocking_cases`를 직접 조회하는 accessor를 추가해 downstream CI job이 raw gate JSON 필드 재해석 없이 output-root import 결과만으로 pass/fail 판단을 수행하도록 고정
  - `Step 7.54 DONE` codegen differential duplicate case validation
  - 범위: differential report import/write validation이 `case.name` 중복을 contract error로 거부하도록 추가해 duplicate case가 blocking list, artifact links, status summary에서 하나의 regression identity로 접히거나 모호해지지 않도록 고정
  - `Step 7.55 DONE` codegen differential case artifact reference validation
  - 범위: differential report import/write validation이 case artifact key/path의 empty value와 절대경로 또는 `..` parent traversal path를 contract error로 거부하도록 추가해 downstream CI artifact links가 output root 밖을 가리키거나 빈 logical artifact로 접히지 않도록 고정
  - `Step 7.56 DONE` codegen differential gate blocking case validation
  - 범위: differential gate summary import/write validation이 `blockingCases`의 빈 case name과 중복 case name을 contract error로 거부하도록 추가해 standalone gate artifact도 report의 regression identity contract와 동일하게 유지되도록 고정
  - `Step 7.57 DONE` codegen differential gate blocking status count validation
  - 범위: differential gate summary import/write validation이 `blockingCaseCount`와 blocking status count 합계(`failedCaseCount + incompleteOracleCount + missingRuntimeCount`)의 불일치를 contract error로 거부하도록 추가해 standalone gate artifact가 blocking case list와 status summary를 서로 다른 pass/fail 근거로 노출하지 못하도록 고정
  - `Step 7.58 DONE` codegen validated differential gate summary API
  - 범위: in-memory differential report에서 gate summary를 만들기 전에 report `caseCount`/`statusCounts` contract를 검증하는 `try_summarize_differential_gate` API를 추가하고 context-aware gate summary 경로도 동일 검증을 거치도록 강화해 stale report object가 file import를 우회해 gate 판정으로 들어가지 못하도록 고정
  - `Step 7.59 DONE` codegen differential case name validation
  - 범위: differential report import/write validation이 빈 `case.name`을 contract error로 거부하도록 추가해 report case identity와 gate `blockingCases` identity contract가 empty string으로 어긋나지 않도록 고정
  - `Step 7.60 DONE` codegen differential case surface/member validation
  - 범위: differential report import/write validation이 present-but-empty `case.surface`와 `case.member` 값을 contract error로 거부하도록 추가해 downstream grouping/filtering이 missing field와 empty classification을 서로 다르게 해석하지 않도록 고정
  - `Step 7.61 DONE` codegen differential report metadata validation
  - 범위: differential report import/write validation이 빈 `library`, `version`, `profile` 값을 contract error로 거부하도록 추가해 report provenance와 profile routing metadata가 빈 문자열로 artifact boundary를 통과하지 못하도록 고정
  - `Step 7.62 DONE` codegen differential source context shape validation
  - 범위: differential report import/write validation이 present `context`의 빈 string field, 빈 list entry, 중복 corpus group/validation mode를 contract error로 거부하도록 추가해 source registry 비교 전에도 malformed provenance shape가 artifact boundary를 통과하지 못하도록 고정
  - `Step 7.63 DONE` codegen differential source context count validation
  - 범위: differential report import/write validation이 present `context.enabledCorpusGroups`/`context.validationModes` 빈 list와 `enabledCorpusSourceCount < enabledCorpusGroups.len()` count mismatch를 contract error로 거부하도록 추가해 provenance list/count가 서로 모순된 artifact를 source registry 비교 전 단계에서 차단
  - `Step 7.64 DONE` codegen differential source context validation preflight
  - 범위: public `validate_differential_report_source_context` API가 source registry context 비교 전에 report `caseCount`/`statusCounts`/shape contract를 검증하도록 강화해 in-memory stale report가 context만 맞다는 이유로 validation path를 통과하지 못하도록 고정
  - `Step 7.65 DONE` codegen differential context profile validation
  - 범위: differential report import/write validation이 present `context.defaultProfile`과 report-level `profile` 불일치를 contract error로 거부하도록 추가해 context-aware 경로가 아니어도 artifact 내부 profile provenance가 서로 모순되지 않도록 고정
  - `Step 7.66 DONE` codegen differential output-root path preflight
  - 범위: output-root report/gate writer가 canonical artifact path가 이미 디렉터리인 경우를 파일 쓰기 전에 contract error로 거부하도록 추가해 gate path 충돌이 report-only partial artifact를 남기지 못하도록 고정
  - `Step 7.67 DONE` codegen differential output-root import path preflight
  - 범위: output-root import path도 canonical artifact path가 이미 디렉터리인 경우를 report/gate read 전에 contract error로 거부하도록 writer와 동일한 preflight를 공유해 CI artifact path 충돌이 platform I/O error로 누수되지 않도록 고정
  - `Step 7.68 DONE` codegen differential case artifact current-dir validation
  - 범위: differential case artifact path validation이 `.`와 `./...` current-dir component를 contract error로 거부하도록 추가해 report artifact link가 output root 자체나 canonicalization 의존 경로로 흐르지 않도록 고정
  - `Step 7.69 DONE` codegen differential blank string validation
  - 범위: differential report/gate validation이 metadata, context fields/list entries, case identity/classification, artifact key/path, blocking case name의 whitespace-only 문자열을 contract error로 거부하도록 강화해 JSON artifact boundary에서 실질적으로 빈 provenance와 case identity가 통과하지 못하도록 고정
  - `Step 7.70 DONE` codegen differential trimmed string validation
  - 범위: differential report/gate validation이 metadata, context fields/list entries, case identity/classification, artifact key/path, blocking case name의 leading/trailing whitespace를 contract error로 거부하도록 추가해 눈에 보이지 않는 identity/provenance drift와 duplicate ambiguity가 CI artifact boundary를 통과하지 못하도록 고정
  - `Step 7.71 DONE` codegen differential empty case set validation
  - 범위: differential report validation이 빈 `cases` 목록을 contract error로 거부하도록 추가해 oracle/runtime 비교가 한 건도 실행되지 않은 artifact가 자동 pass gate로 해석되지 못하도록 고정
  - `Step 7.72 DONE` codegen differential gate count overflow validation
  - 범위: differential gate validation이 blocking status count 합계(`failedCaseCount + incompleteOracleCount + missingRuntimeCount`)의 `usize` overflow를 contract error로 거부하도록 추가해 malformed JSON artifact가 debug/release별 산술 동작 차이나 panic으로 누수되지 않도록 고정
  - `Step 7.73 DONE` codegen differential artifact backslash validation
  - 범위: differential case artifact path validation이 backslash를 contract error로 거부하도록 추가해 Linux CI에서 Windows-style separator/traversal 문자열이 portable relative artifact link로 잘못 통과하지 못하도록 고정
  - `Step 7.74 DONE` codegen differential artifact empty segment validation
  - 범위: differential case artifact path validation이 trailing slash와 double slash로 생기는 empty path segment를 contract error로 거부하도록 추가해 artifact link가 디렉터리 경로나 canonicalization 의존 경로로 흐르지 않도록 고정
  - `Step 7.75 DONE` codegen differential artifact canonical name collision validation
  - 범위: differential case artifact path validation이 `differential_report.json`과 `differential_gate_summary.json` canonical artifact filename 충돌을 contract error로 거부하도록 추가해 case 부속 artifact가 report/gate 계약 산출물과 같은 output-root path로 해석되지 않도록 고정
  - `Step 7.76 DONE` codegen differential artifact subdirectory validation
  - 범위: differential case artifact path validation이 output root 직하 단일 파일명을 contract error로 거부하고 `reports/...`처럼 artifact subdirectory 아래의 portable relative path만 허용하도록 추가해 case 부속 artifact가 canonical artifact namespace와 섞이지 않도록 고정
  - `Step 7.77 DONE` codegen differential artifact key identifier validation
  - 범위: differential case artifact key validation이 ASCII identifier(`[_A-Za-z][_A-Za-z0-9]*`) 형식이 아닌 key를 contract error로 거부하도록 추가해 downstream CI가 artifact map key를 stable machine identifier로 안전하게 사용할 수 있도록 고정
  - `Step 7.78 DONE` codegen differential duplicate artifact path validation
  - 범위: differential report validation이 report 전체에서 중복 case artifact path를 contract error로 거부하도록 추가해 여러 case/key가 같은 output-root 파일을 공유하거나 덮어쓰는 artifact ambiguity를 차단
  - `Step 7.79 DONE` codegen differential canonical artifact namespace validation
  - 범위: differential case artifact path validation이 `differential_report.json/...`와 `differential_gate_summary.json/...`처럼 canonical artifact filename을 top-level namespace로 쓰는 경로를 contract error로 거부하도록 추가해 case artifact subdirectory가 report/gate 파일 경로와 충돌하지 못하도록 고정
  - `Step 7.80 DONE` codegen differential canonical artifact symlink preflight
  - 범위: output-root report/gate writer와 loader가 canonical artifact path symlink를 contract error로 거부하도록 추가해 CI artifact materialization/import가 output root 밖의 파일을 따라가거나 report-only partial artifact를 남기지 못하도록 고정
  - `Step 7.81 DONE` codegen differential output-root symlink preflight
  - 범위: output-root report/gate writer와 loader가 output root 자체가 symlink인 경우를 contract error로 거부하도록 추가해 CI artifact root가 다른 디렉터리로 우회되어 report/gate를 쓰거나 읽지 못하도록 고정
  - `Step 7.82 DONE` codegen differential output-root file preflight regression
  - 범위: output-root report/gate writer와 loader가 output root path가 기존 파일인 경우를 contract error로 거부하는 회귀 테스트를 추가해 artifact root shape 오류가 platform I/O error로 누수되거나 partial artifact write로 이어지지 않도록 고정
  - `Step 7.83 DONE` codegen differential artifact path segment whitespace validation
  - 범위: differential case artifact path validation이 각 path segment의 leading/trailing whitespace를 contract error로 거부하도록 추가해 `reports /...`나 `reports/ trace.json`처럼 눈에 잘 띄지 않는 artifact path drift가 CI artifact boundary를 통과하지 못하도록 고정
  - `Step 7.84 DONE` codegen differential artifact portable path character validation
  - 범위: differential case artifact path validation이 Windows-reserved portable path characters와 control character를 contract error로 거부하도록 추가해 `C:/...`, `reports/runtime:trace.json`, `reports/runtime?.json` 같은 platform-dependent artifact path가 CI artifact boundary를 통과하지 못하도록 고정
  - `Step 7.85 DONE` codegen differential artifact reserved device segment validation
  - 범위: differential case artifact path validation이 `CON`, `NUL`, `COM1`, `LPT1` 등 Windows reserved device name segment를 extension/case-insensitive contract error로 거부하도록 추가해 platform-dependent artifact path가 CI artifact boundary를 통과하지 못하도록 고정
  - `Step 7.86 DONE` codegen differential artifact trailing-dot segment validation
  - 범위: differential case artifact path validation이 trailing-dot path segment를 contract error로 거부하도록 추가해 Windows/CI artifact 환경에서 `reports/runtime.`이나 `reports./...`가 다른 파일/디렉터리명으로 정규화되어 충돌하는 일을 차단
  - `Step 7.87 DONE` codegen differential artifact case-insensitive duplicate validation
  - 범위: differential report validation이 report 전체 artifact path를 exact match뿐 아니라 ASCII case-insensitive match로도 중복 거부하도록 추가해 `reports/Shared.json`과 `reports/shared.json`이 platform-dependent artifact storage에서 같은 파일로 접히지 않도록 고정
  - `Step 7.88 DONE` codegen differential case identity case-insensitive duplicate validation
  - 범위: differential report `case.name`과 gate `blockingCases` validation이 exact match뿐 아니라 ASCII case-insensitive match로도 중복 거부하도록 추가해 `Application.Version`과 `application.version` 같은 regression identity drift가 CI gate/report boundary를 통과하지 못하도록 고정
  - `Step 7.89 DONE` codegen differential source context case-insensitive duplicate validation
  - 범위: differential report context의 `enabledCorpusGroups`와 `validationModes` list validation이 exact match뿐 아니라 ASCII case-insensitive match로도 중복 거부하도록 추가해 `official_ms`/`Official_MS`, `openxml_validator`/`OpenXML_Validator` 같은 provenance drift가 source registry context boundary를 통과하지 못하도록 고정
  - `Step 7.90 DONE` codegen differential profile/context identifier validation
  - 범위: differential report `profile`과 context routing/source id fields(`defaultProfile`, `defaultMode`, `primaryOmArtifact`, `primaryOoxmlSource`)가 ASCII identifier가 아닌 경우를 contract error로 거부하도록 추가해 profile/source provenance key가 whitespace 또는 display-name 형태로 CI artifact boundary를 통과하지 못하도록 고정
  - `Step 7.91 DONE` codegen differential source context list identifier validation
  - 범위: differential report context의 `enabledCorpusGroups`와 `validationModes` list entries가 ASCII identifier가 아닌 경우를 contract error로 거부하도록 추가해 `official ms`, `render snapshot` 같은 display-name 형태 provenance가 source registry context boundary를 통과하지 못하도록 고정
  - `Step 7.92 DONE` codegen source registry identifier validation
  - 범위: source registry TOML load가 `default_profile`, `default_mode`, OM artifact ids, OOXML source ids, profile keys를 ASCII identifier로 검증하고 `default_profile`이 declared profile key와 매칭되는지도 확인해 malformed registry provenance가 differential report context 생성 전 boundary를 통과하지 못하도록 고정
  - `Step 7.93 DONE` codegen source registry context presence validation
  - 범위: source registry TOML load가 enabled corpus groups, group-covering enabled corpus source count, validation modes를 non-empty contract로 검증해 differential report context 생성 뒤가 아니라 source registry boundary에서 빈 corpus/validation provenance를 즉시 거부하도록 고정
  - `Step 7.94 DONE` codegen source registry auxiliary map token validation
  - 범위: source registry TOML load가 `binary_formats`/`behavior` map keys를 ASCII identifier로, values를 non-blank ASCII token으로 검증해 auxiliary provenance map이 whitespace/display-name 형태 source ids를 포함한 채 registry boundary를 통과하지 못하도록 고정
  - `Step 7.95 DONE` codegen source registry case-insensitive key collision validation
  - 범위: source registry TOML load가 profile keys와 `binary_formats`/`behavior` map keys의 ASCII case-insensitive duplicate를 contract error로 거부하도록 추가해 `excel_365`/`Excel_365`, `xlsb`/`XLSB`, `compatibility`/`Compatibility` 같은 provenance key drift가 registry boundary를 통과하지 못하도록 고정
  - `Step 7.96 DONE` codegen source registry corpus source consistency validation
  - 범위: source registry TOML load가 `official_ms`/`open_source` parent corpus enable flag와 child source toggles의 불일치를 contract error로 거부해 disabled group의 stray source와 enabled group의 empty source set이 differential context provenance로 요약되지 않도록 고정
  - `Step 7.97 DONE` codegen source project name token validation
  - 범위: source registry `project.name`과 differential report context `projectName`이 ASCII token이 아닌 경우를 contract error로 거부하도록 추가해 `excel compat core` 같은 display-name 형태 project provenance가 source registry/report boundary를 통과하지 못하도록 고정
  - `Step 7.98 DONE` codegen differential case surface/member identifier validation
  - 범위: differential report case의 optional `surface`/`member`가 ASCII identifier가 아닌 경우를 contract error로 거부하도록 추가해 `Application Object`, `Value 2` 같은 display-name 형태 OM dispatch key가 regression report boundary를 통과하지 못하도록 고정
  - `Step 7.99 DONE` codegen differential case artifact key case-insensitive collision validation
  - 범위: differential report case artifact keys의 ASCII case-insensitive duplicate를 contract error로 거부하도록 추가해 `runtimeTrace`/`RuntimeTrace` 같은 artifact logical-key drift가 case artifact map boundary를 통과하지 못하도록 고정
  - `Step 7.100 DONE` codegen differential report metadata token validation
  - 범위: differential report `library`와 `version`이 ASCII token이 아닌 경우를 contract error로 거부하도록 추가해 `Microsoft Excel`, `16.0 beta` 같은 display-name 형태 report provenance가 metadata boundary를 통과하지 못하도록 고정
  - `Step 7.101 DONE` codegen differential case outcome string validation
  - 범위: differential report case의 optional `expected`/`actual`/`message`가 present일 때 빈 문자열이거나 leading/trailing whitespace를 포함하면 contract error로 거부하도록 추가해 outcome payload가 의미 없는 blank 또는 trim-sensitive display text로 report boundary를 통과하지 못하도록 고정
  - `Step 7.102 DONE` codegen differential status outcome shape validation
  - 범위: differential report case status별 `expected`/`actual`/`message` 필수/금지 조합을 contract error로 검증해 `passed`, `failed`, `missingOracle`, `missingRuntime`, `unsupported`, `skipped` outcome shape가 downstream gate와 리포트 작성 규칙 사이에서 drift되지 않도록 고정
  - `Step 7.103 DONE` codegen differential case member surface pairing validation
  - 범위: differential report case에서 `member`가 present이면 `surface`도 반드시 present하도록 contract error로 검증해 member-level regression identity가 어느 OM surface에 속하는지 잃은 채 report/gate boundary를 통과하지 못하도록 고정
  - `Step 7.104 DONE` codegen differential artifact unknown field validation
  - 범위: differential report root/context/case와 gate summary JSON에서 unknown field를 deserialize 단계에서 거부하도록 고정해 후속 runner/CI artifact schema drift가 조용히 무시된 채 gating boundary를 통과하지 못하도록 보강
  - `Step 7.105 DONE` codegen differential direct writer path preflight
  - 범위: 단일 `write_differential_report_to_path`/`write_differential_gate_to_path` 경로도 destination이 directory 또는 symlink이면 contract error로 거부하도록 보강해 canonical output-root writer를 우회한 직접 artifact materialization에서도 platform I/O error 누수나 symlink overwrite가 발생하지 않도록 고정
  - `Step 7.106 DONE` codegen differential direct loader path preflight
  - 범위: 단일 `load_differential_report_from_path`/`load_differential_gate_from_path` 경로도 source가 directory 또는 symlink이면 contract error로 거부하도록 보강해 canonical output-root loader를 우회한 직접 artifact import에서도 platform I/O error 누수나 symlink-follow가 발생하지 않도록 고정
  - `Step 7.107 DONE` codegen differential direct artifact parent symlink preflight
  - 범위: 단일 differential report/gate load/write path의 parent directory가 symlink인 경우도 contract error로 거부하도록 보강해 직접 artifact API가 symlink parent 아래의 우회 경로를 따라 읽거나 쓰지 못하도록 고정
  - `Step 7.108 DONE` codegen differential output-root parent symlink preflight
  - 범위: canonical output-root writer/loader도 output root parent directory가 symlink인 경우를 contract error로 거부하도록 보강해 output-root API가 새 artifact root를 symlink parent 아래 우회 경로에 만들거나 가져오지 못하도록 고정
  - `Step 7.109 DONE` codegen differential parent file path preflight
  - 범위: direct artifact load/write와 canonical output-root writer/loader에서 parent path가 존재하지만 directory가 아닌 경우를 contract error로 거부하도록 추가해 parent file 아래 경로가 platform I/O error로 누수되지 않도록 고정
  - `Step 7.110 DONE` codegen differential statusCounts unknown field validation
  - 범위: differential report nested `statusCounts` JSON에서도 unknown field를 deserialize 단계에서 거부하도록 고정해 status histogram schema drift가 report root unknown-field guard를 우회해 조용히 무시되지 않도록 보강
  - `Step 7.111 DONE` codegen differential gate non-blocking count overflow validation
  - 범위: standalone differential gate summary validation이 `unsupportedCaseCount + skippedCaseCount` overflow를 contract error로 거부하도록 추가해 malformed gate artifact의 non-blocking status summary가 debug/release별 산술 차이나 downstream overflow로 누수되지 않도록 고정
  - `Step 7.112 DONE` excel-model chart bubble source workbook id reassignment
  - 범위: `WorkbookState::assign_workbook_id`가 chart series의 `name`, `x_values`, `values`뿐 아니라 `bubble_size` source의 resolved `RangeSet` workbook id도 함께 갱신하도록 보강해 workbook copy/move 후 bubble chart size source가 이전 workbook id를 유지하지 않도록 고정
  - `Step 7.113 DONE` excel-runtime chart type bubble source clearing regression
  - 범위: `Chart.ChartType`을 bubble chart에서 non-bubble chart로 변경하면 `Series.BubbleSizes`, `Series.Formula`, model source, saved chart XML에서 stale `bubbleSize` source가 제거되는지 회귀 테스트로 고정해 chart type 변환 후 버블 전용 source가 남아 object model/save 경계에 노출되지 않도록 보강
  - `Step 7.114 DONE` excel-runtime series chart type bubble source clearing regression
  - 범위: `Series.ChartType` 경로로 bubble chart를 non-bubble chart로 변경해도 `Series.BubbleSizes`, `Series.Formula`, saved chart XML에서 stale `bubbleSize` source가 제거되는지 회귀 테스트로 고정해 series-level chart type setter가 chart-level 정리 invariant를 우회하지 못하도록 보강
  - `Step 7.115 DONE` excel-runtime chart group chart type bubble source clearing regression
  - 범위: `ChartGroup.ChartType` 경로로 bubble chart를 non-bubble chart로 변경해도 `Series.BubbleSizes`, `Series.Formula`, saved chart XML에서 stale `bubbleSize` source가 제거되는지 회귀 테스트로 고정해 chart-group-level chart type setter가 chart-level 정리 invariant를 우회하지 못하도록 보강
  - `Step 7.116 DONE` excel-runtime chart type bubble-only property clearing
  - 범위: bubble chart에서 non-bubble chart로 `Chart.ChartType`을 변경하면 `bubbleScale`, `showNegBubbles`, `bubble3D` chart-level 속성도 model/getter/saved XML에서 제거되도록 보강해 series `bubbleSize` source만 정리되고 bubble-only chart group properties가 non-bubble XML에 남는 경계를 차단
  - `Step 7.117 DONE` excel-runtime forwarded chart type bubble-only property clearing regression
  - 범위: `Series.ChartType`과 `ChartGroup.ChartType` 위임 경로로 bubble chart를 non-bubble chart로 변경해도 `bubbleScale`, `showNegBubbles`, `bubble3D` 속성이 getter/model/saved XML/reopen 경계에서 제거되는지 회귀 테스트로 고정해 chart-level setter 외부 진입점이 bubble-only property 정리 invariant를 우회하지 못하도록 보강
  - `Step 7.118 DONE` excel-runtime chart type pie-group property clearing
  - 범위: `Chart.ChartType` 변경 경로가 대상 chart type에서 지원하지 않는 `firstSliceAng`, `holeSize`, `secondPieSize`, `sizeRepresents`, `splitType`, `splitPos` chart-group 설정을 model/saved XML/reopen 경계에서 제거하도록 보강해 pie/doughnut/of-pie/bubble-only numeric setting이 line/bar 등 호환되지 않는 chart group XML에 남는 경계를 차단
  - `Step 7.119 DONE` excel-runtime chart type 3D property clearing
  - 범위: 3D chart에서 2D chart로 `Chart.ChartType`을 변경하면 `view3D`와 `gapDepth` 설정을 model/saved XML/reopen 경계에서 제거하도록 보강해 `rotX`, `hPercent`, `rotY`, `depthPercent`, `rAngAx`, `perspective`, `gapDepth` 같은 3D-only chart XML이 2D chart group에 남는 경계를 차단
  - `Step 7.120 DONE` excel-runtime chart type unsupported series formatting clearing
  - 범위: `Chart.ChartType` 변경 경로가 대상 chart type에서 지원하지 않는 `Series.BarShape`, `Series.Smooth`, `Series.MarkerStyle`, `Series.MarkerSize` override를 model/saved XML 경계에서 제거하도록 보강해 3D bar shape와 line/scatter/radar marker/smooth formatting이 2D bar 등 호환되지 않는 chart XML에 남는 경계를 차단
  - `Step 7.121 DONE` excel-runtime chart type point explosion clearing
  - 범위: `Chart.ChartType` 변경 경로가 pie/doughnut 계열에서만 지원되는 point-level `Explosion` override를 대상 chart type에서 지원하지 않을 때 model/getter/saved XML 경계에서 제거하도록 보강해 line/bar 등 호환되지 않는 chart XML에 stale `<c:dPt><c:explosion>`이 남지 않도록 차단
  - `Step 7.122 DONE` excel-runtime chart serializer point explosion guard
  - 범위: dirty chart typed serializer가 chart type에서 지원하지 않는 point-level `Explosion` override를 XML로 재방출하지 않도록 보강해 로드된 malformed/legacy chart state가 제목 등 unrelated chart edit 후 non-pie chart XML에 stale `<c:dPt><c:explosion>`을 남기는 경계를 차단
  - `Step 7.123 DONE` excel-runtime chart patcher point explosion insert guard
  - 범위: loaded non-pie chart의 unsupported point-level `Explosion`을 `Point.ClearFormats` 같은 point formatting 경로가 dirty로 만든 경우에도 chart XML patcher가 `<c:explosion>`을 새로 삽입하지 않도록 보강해 patch-save insertion 경계에서 stale point explosion이 되살아나지 않도록 차단
  - `Step 7.124 DONE` excel-runtime chart type stock line flag clearing
  - 범위: stock chart type이 기본으로 켜는 `hiLowLines`/`upDownBars`가 bar 등 line/stock line flag를 지원하지 않는 chart group으로 `Chart.ChartType` 변경될 때 model/getter/saved XML 경계에서 제거되도록 보강해 stock 전용 line flags가 non-stock chart XML에 남지 않도록 차단
  - `Step 7.125 DONE` excel-runtime chart type standard pie line flag clearing
  - 범위: `Chart.ChartType`을 표준 pie/doughnut 계열로 변경할 때 `serLines`/`dropLines` chart-group flags를 model/getter/saved XML 경계에서 제거하도록 보강해 bar/line 계열에서 켜진 line flags가 pie/doughnut chart XML에 남지 않도록 차단
  - `Step 7.126 DONE` excel-runtime forwarded chart type line flag cleanup regression
  - 범위: `Series.ChartType`과 `ChartGroup.ChartType` 위임 경로로 표준 pie 계열 전환을 수행해도 `serLines`/`dropLines` cleanup invariant가 getter/saved XML 경계에서 유지되는지 회귀 테스트로 고정해 chart-level setter 외부 진입점이 line flag 정리를 우회하지 못하도록 보강
  - `Step 7.127 DONE` excel-runtime chart type line flag cleanup reopen regression
  - 범위: stock-to-bar 및 bar-to-pie line flag cleanup 테스트가 saved XML뿐 아니라 reopen 후 `ChartGroup` object model getter에서도 제거 상태를 유지하는지 검증하도록 보강해 persistence/readback 경계에서 cleanup invariant가 drift되지 않도록 고정
  - `Step 7.128 DONE` excel-runtime chart type line flag stale handle cleanup
  - 범위: `Chart.ChartType` 변경이 `hiLowLines`/`upDownBars` 또는 `serLines`/`dropLines` chart-group flags를 제거할 때 기존 `HiLoLines`/`UpBars`/`DownBars`/`SeriesLines`/`DropLines` runtime handles도 stale 처리하도록 보강해 flag cleanup 후 삭제된 line object handle이 계속 사용되지 않도록 차단
  - `Step 7.129 DONE` excel-runtime chart axis child stale regression
  - 범위: `Axis.Delete`와 `Chart.ChartType` 축 제거 경로가 `AxisTitle`, `TickLabels`, axis title border, child `Format` handles까지 stale 처리하는지 회귀 테스트로 고정해 축 컨테이너 삭제 후 하위 runtime object가 계속 사용되는 경계를 차단
  - `Step 7.130 DONE` excel-runtime legend child stale regression
  - 범위: `Legend.Delete`가 `LegendEntries`, `LegendEntry`, `LegendKey`, legend entry `Format`, legend key `Border` handles까지 stale 처리하는지 회귀 테스트로 고정해 legend 컨테이너 삭제 후 하위 runtime object가 계속 사용되는 경계를 차단
  - `Step 7.131 DONE` excel-runtime data labels child stale regression
  - 범위: `DataLabels.Delete`가 `DataLabels.Format`, format child, 개별 `DataLabel`, data label `Format`, data label `Border` handles까지 stale 처리하는지 회귀 테스트로 고정해 data labels collection 삭제 후 하위 runtime object가 계속 사용되는 경계를 차단
  - `Step 7.132 DONE` excel-runtime series child stale regression
  - 범위: `Series.Delete`가 삭제된/재인덱싱된 `Series`, `Series.Format`, `Points`, `Point`, point `Format`, `DataLabels`, data labels `Format`, `DataLabel`, data label `Border` handles까지 stale 처리하는지 회귀 테스트로 고정해 series collection 변형 후 stale child runtime object가 계속 사용되는 경계를 차단
  - `Step 7.133 DONE` excel-runtime chart clear child stale regression
  - 범위: `ChartArea.Clear`/`ClearContents`와 `PlotArea.Clear`/`ClearContents`가 series를 비울 때 기존 `Series`, `Series.Format`, `Points`, `Point`, point `Format`, `DataLabels`, data labels `Format`, `DataLabel`, data label `Border` handles까지 stale 처리하는지 회귀 테스트로 고정해 chart clear 경로가 삭제된 series child runtime object를 계속 사용하지 못하도록 차단
  - `Step 7.134 DONE` excel-runtime chart visibility child stale regression
  - 범위: `Chart.HasTitle = false`와 `Chart.HasLegend = false`가 `ChartTitle`, chart title `Format`, chart title `Border`, legend collection/item/key, legend entry `Format`, legend key `Border` handles까지 stale 처리하는지 회귀 테스트로 고정해 parent visibility setter 경로가 삭제된 title/legend child runtime object를 계속 사용하지 못하도록 차단
  - `Step 7.135 DONE` excel-runtime SetElement child stale regression
  - 범위: `Chart.SetElement(msoElementChartTitleNone)`와 `Chart.SetElement(msoElementLegendNone)`가 `ChartTitle`, chart title `Format`, chart title `Border`, legend collection/item/key, legend entry `Format`, legend key `Border` handles까지 stale 처리하는지 회귀 테스트로 고정해 layout helper 경로가 삭제된 title/legend child runtime object를 계속 사용하지 못하도록 차단
  - `Step 7.136 DONE` excel-runtime embedded chart delete child stale regression
  - 범위: embedded `Chart.Delete`가 `ChartArea`, `PlotArea`, `SeriesCollection`, `Series`, `Series.Format` handles까지 stale 처리하는지 회귀 테스트로 고정해 chart object 삭제 경로가 삭제된 chart child runtime object를 계속 사용하지 못하도록 차단
  - `Step 7.137 DONE` excel-runtime chart object delete child stale regression
  - 범위: persisted embedded `ChartObject.Delete`가 `Chart`, `ChartArea`, `PlotArea`, `SeriesCollection`, `Series`, `Series.Format` handles까지 stale 처리하는지 회귀 테스트로 고정해 drawing container 삭제 경로가 삭제된 chart child runtime object를 계속 사용하지 못하도록 차단
  - `Step 7.138 DONE` excel-runtime chart objects delete child stale regression
  - 범위: `ChartObjects.Delete`가 collection에 속한 `ChartObject`, `Chart`, `ChartArea`, `PlotArea`, `SeriesCollection` handles까지 stale 처리하는지 회귀 테스트로 고정해 chart object collection 삭제 경로가 삭제된 chart child runtime object를 계속 사용하지 못하도록 차단
  - `Step 7.139 DONE` excel-runtime chart location child stale regression
  - 범위: embedded `Chart.Location(xlLocationAsNewSheet)`가 이전 embedded `Chart`, `ChartArea`, `SeriesCollection`, `Series`, `Series.Format` handles까지 stale 처리하는지 회귀 테스트로 고정해 chart host 이동 경로가 이전 host의 chart child runtime object를 계속 사용하지 못하도록 차단
  - `Step 7.140 DONE` excel-runtime chart move child stale regression
  - 범위: embedded `Chart.Move`가 이전 embedded `Chart`, `ChartArea`, `SeriesCollection`, `Series`, `Series.Format` handles까지 stale 처리하는지 회귀 테스트로 고정해 chart sheet promotion 경로가 이전 embedded host의 chart child runtime object를 계속 사용하지 못하도록 차단
  - `Step 7.141 DONE` excel-runtime charts move child stale regression
  - 범위: `Charts.Move`가 source workbook의 `Chart`, `ChartArea`, `SeriesCollection` handles까지 stale 처리하는지 회귀 테스트로 고정해 chart sheet workbook 이동 경로가 source workbook의 chart child runtime object를 계속 사용하지 못하도록 차단
  - `Step 7.142 DONE` excel-runtime chart location as object child stale regression
  - 범위: chart sheet `Chart.Location(xlLocationAsObject)`가 기존 chart-sheet `Chart`, `ChartArea`, `SeriesCollection`, `Series`, `Series.Format` handles까지 stale 처리하는지 회귀 테스트로 고정해 chart sheet에서 embedded host로 내려오는 이동 경로가 이전 chart-sheet child runtime object를 계속 사용하지 못하도록 차단
  - `Step 7.143 DONE` excel-runtime charts delete child stale regression
  - 범위: `Charts.Delete`가 collection에 속한 chart sheets의 `Chart`, `ChartArea`, `SeriesCollection` handles까지 stale 처리하는지 회귀 테스트로 고정해 chart sheet collection 삭제 경로가 삭제된 chart child runtime object를 계속 사용하지 못하도록 차단
  - `Step 7.144 DONE` excel-runtime charts copy source child handle regression
  - 범위: `Charts.Copy` without targets가 source workbook의 `Chart`, `ChartArea`, `SeriesCollection` handles를 stale 처리하지 않고 원본 chart sheet collection에 계속 연결해 두는지 회귀 테스트로 고정해 copy 경로가 source chart child runtime object를 새 workbook 이동/삭제처럼 잘못 무효화하지 않도록 차단
  - `Step 7.145 DONE` excel-runtime charts copy placement source child handle regression
  - 범위: placement target을 지정한 `Charts.Copy`가 source workbook의 `Chart`, `ChartArea`, `SeriesCollection` handles를 stale 처리하지 않고 원본 chart sheet collection에 계속 연결해 두는지 회귀 테스트로 고정해 in-workbook copy 경로가 source chart child runtime object를 이동/삭제처럼 잘못 무효화하지 않도록 차단
  - `Step 7.146 DONE` excel-runtime charts move placement child handle regression
  - 범위: placement target을 지정한 `Charts.Move`가 같은 workbook 내 chart sheet 순서 이동 후에도 기존 `Chart`, `ChartArea`, `SeriesCollection` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 in-workbook move 경로가 chart child runtime object를 workbook 이동/삭제처럼 잘못 무효화하지 않도록 차단
  - `Step 7.147 DONE` excel-runtime charts move all source child stale regression
  - 범위: `Charts.Move` without targets가 source workbook에서 이동되는 모든 chart sheet의 `Chart`, `ChartArea`, `SeriesCollection` handles를 stale 처리하는지 회귀 테스트로 고정해 새 workbook 이동 경로가 일부 source chart child runtime object만 무효화하고 나머지를 남기지 않도록 차단
  - `Step 7.148 DONE` excel-runtime read-only charts copy source handle regression
  - 범위: read-only source workbook에서 `Charts.Copy` without targets를 수행해도 source workbook의 `Chart`, `ChartArea`, `SeriesCollection` handles가 stale 처리되지 않고 계속 동작하는지 회귀 테스트로 고정해 read-only copy 경로가 source chart child runtime object를 이동/삭제처럼 잘못 무효화하지 않도록 차단
  - `Step 7.149 DONE` excel-runtime read-only charts mutator child handle regression
  - 범위: read-only workbook에서 `Charts.Add`/`Charts.Delete`/`Charts.Move`/`Charts.Visible` 변경이 거부된 뒤 기존 `Chart`, `ChartArea`, `SeriesCollection` handles가 stale 처리되지 않고 계속 동작하는지 회귀 테스트로 고정해 rejected mutator 경로가 chart child runtime object를 부분적으로 무효화하지 않도록 차단
  - `Step 7.150 DONE` excel-runtime chart sheet copy/move child handle regression
  - 범위: chart sheet `Chart.Copy` placement와 same-workbook `Chart.Move`가 기존 `ChartArea`, `SeriesCollection` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 chart sheet handle의 sheet-semantics copy/move 경로가 chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.151 DONE` excel-runtime read-only chart sheet copy child handle regression
  - 범위: read-only chart sheet `Chart.Copy` without targets가 source `ChartArea`, `SeriesCollection` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 read-only chart sheet copy 경로가 source chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.152 DONE` excel-runtime chart sheet copy source child handle regression
  - 범위: chart sheet `Chart.Copy` without targets가 새 workbook을 만들 때도 source workbook의 `Chart`, `ChartArea`, `SeriesCollection` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 normal chart sheet copy 경로가 source chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.153 DONE` excel-runtime embedded chart copy child handle regression
  - 범위: embedded `Chart.Copy`가 기존 `ChartArea`, `PlotArea`, `SeriesCollection`, `Series`, `Series.Format` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 non-destructive embedded chart copy 경로가 chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.154 DONE` excel-runtime read-only embedded copy child handle regression
  - 범위: read-only workbook의 embedded chart copy methods가 기존 `ChartArea`, `PlotArea`, `SeriesCollection`, `Series` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 read-only copy/copy-picture 경로가 chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.155 DONE` excel-runtime chart object duplicate source child handle regression
  - 범위: `ChartObject.Duplicate`가 새 embedded chart object를 만들 때 기존 `Chart`, `ChartArea`, `PlotArea`, `SeriesCollection` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 duplicate 경로가 source chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.156 DONE` excel-runtime chart objects duplicate source child handle regression
  - 범위: `ChartObjects.Duplicate`가 collection member를 복제할 때 기존 `ChartObject`, `Chart`, `ChartArea`, `PlotArea`, `SeriesCollection` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 collection-level duplicate 경로가 source chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.157 DONE` excel-runtime chart CopyPicture source child handle regression
  - 범위: writable workbook의 `ChartObject.CopyPicture`, `ChartObjects.CopyPicture`, `Chart.CopyPicture`가 headless copy mode를 설정할 때 기존 `ChartArea`, `PlotArea`, `SeriesCollection`, `Series` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 picture-copy 경로가 source chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.158 DONE` excel-runtime chart Copy source child handle regression
  - 범위: writable workbook의 `ChartObject.Copy`, `ChartObjects.Copy`, `ShapeRange.Copy`가 headless copy mode를 설정할 때 기존 `ChartArea`, `PlotArea`, `SeriesCollection`, `Series` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 container/shape copy 경로가 source chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.159 DONE` excel-runtime chart Cut source child handle regression
  - 범위: writable workbook의 `ChartObject.Cut`, `ChartObjects.Cut`, `ShapeRange.Cut`가 headless cut mode를 설정할 때 기존 `ChartArea`, `PlotArea`, `SeriesCollection`, `Series` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 container/shape cut 경로가 source chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.160 DONE` excel-runtime chart layout source child handle regression
  - 범위: `ChartObjects.Add`와 `ChartObject`/`ChartObjects`/`ShapeRange`의 z-order, 위치, 회전, 크기 변경을 연속 수행해도 기존 `ChartArea`, `PlotArea`, `SeriesCollection`, `Series`, `Series.Format` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 비파괴 drawing layout 변경이 source chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.161 DONE` excel-runtime read-only chart layout child handle regression
  - 범위: read-only workbook의 `ChartObject`/`ChartObjects`/`ShapeRange` duplicate, add, z-order, 위치, 회전, 크기, flip 변경이 거부된 뒤에도 기존 `ChartArea`, `PlotArea`, `SeriesCollection`, `Series`, `Series.Format` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 rejected drawing layout mutation이 source chart child runtime object를 부분적으로 무효화하지 않도록 차단
  - `Step 7.162 DONE` excel-runtime chart container setter child handle regression
  - 범위: writable workbook의 `ChartObject`/`ChartObjects`/`ShapeRange`/embedded `Chart` container setter와 read-only setter rejection 경로가 기존 `ChartArea`, `PlotArea`, `SeriesCollection`, `Series`, `Series.Format` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 metadata/placement/geometry/visibility/protection setter가 source chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.163 DONE` excel-runtime ShapeRange Flip source child handle regression
  - 범위: writable workbook의 단일 `ShapeRange.Flip(msoFlipHorizontal)`과 복수 chart selection `ShapeRange.Flip(msoFlipVertical)`을 연속 수행해도 기존 `ChartArea`, `PlotArea`, `SeriesCollection`, `Series`, `Series.Format` handles를 stale 처리하지 않고 유지하는지 회귀 테스트로 고정해 drawing transform 변경이 source chart child runtime object를 잘못 무효화하지 않도록 차단
  - `Step 7.164 DONE` excel-runtime read-only chart activation and selection child handle regression
  - 범위: read-only workbook에서 `ChartObject.Activate`/`Select`, `ChartObjects.Select`, `ShapeRange.Select`, embedded `Chart.Activate`/`Select`/`Deselect`를 연속 수행해도 기존 `ChartArea`, `PlotArea`, `SeriesCollection`, `Series`, `Series.Format` handles와 workbook saved state를 유지하는지 회귀 테스트로 고정해 non-mutating selection state 변경이 chart child runtime object나 workbook dirty state를 잘못 변경하지 않도록 차단
  - `Step 7.165 DONE` chart plot-area manual layout model and geometry support
  - 범위: OOXML `plotArea/layout/manualLayout`의 target, edge/factor modes, x/y/width/height 비율을 typed `ChartManualLayout` overlay로 읽고 fallback chart serializer에도 보존하며, embedded chart container의 point 크기를 기준으로 `PlotArea.Left`/`Top`/`Width`/`Height`와 `Inside*` geometry를 계산하도록 연결하고 unrelated dirty chart save 후에도 manual layout XML이 유지되는지 회귀 테스트로 고정
  - `Step 7.166 DONE` chart PlotArea geometry setter and lossless manual-layout patch support
  - 범위: embedded chart의 `PlotArea.Left`/`Top`/`Width`/`Height`와 `Inside*` point setter를 edge/factor `ChartManualLayout` mutation으로 연결하고 read-only/invalid geometry rejection, find/copy state reset, source child handle 유지, save/reopen을 회귀 테스트로 고정하며, 기존 `manualLayout`만 교체하거나 layout이 없으면 schema 순서상 첫 child로 생성하고 layout-level `extLst`만 있는 경우에도 extension 앞에 한 번만 삽입해 unknown subtree를 보존하도록 dirty chart XML patcher를 확장
  - `Step 7.167 DONE` filtered chart category full-reference support
  - 범위: OOXML `c15:fullRef/c15:sqref`를 chart source의 typed full-reference overlay로 읽어 `ChartGroup.FullCategoryCollection`의 count/name과 `ChartCategory.IsFiltered`를 visible/full cell membership 기준으로 계산하고, workbook-id remap과 worksheet rename에서 전체 참조도 함께 갱신하며, source setter는 수정된 source의 stale `fullRef`만 제거하고 sibling/다른 source extension은 유지하도록 dirty chart XML patcher와 fallback serializer를 확장
  - `Step 7.168 DONE` filtered chart series collection and lossless mutation support
  - 범위: OOXML `c15:filtered*Series/c15:ser`를 stable `c:idx` identity와 함께 typed series overlay로 읽고, `SeriesCollection`은 visible series만, `FullSeriesCollection`은 filtered series를 포함한 plot order로 노출하며 `Series.IsFiltered` read/write와 dynamic parent를 pinned OM surface에 연결하고, loaded single-group chart에서는 원본 series subtree만 chart group과 filtered extension 사이에서 이동해 sibling extension/series formatting을 보존하며 새 chart fallback serializer도 schema-correct `c15:ser`를 생성하도록 구현
  - `Step 7.169 DONE` combo and secondary filtered-series lossless structural mutation
  - 범위: loaded chart의 series를 unique `c:idx`로 실제 chart group에 매핑하고 group별 direct-series insertion point와 `extLst` removal/addition을 독립 계획해 bar/line 등 각 group type에 맞는 `c15:filtered*Series` wrapper를 사용하며, combo/secondary filter-only save는 generic fallback serializer를 거치지 않고 원본 subtree/opaque sibling extension/formatting/axis binding을 보존하고 다른 chart content mutation과 혼합된 저장은 explicit unsupported로 차단하도록 chart content dirty 원인을 분리
  - `Step 7.170 DONE` Volume-HLC and Volume-OHLC typed combo chart support
  - 범위: `xlStockVHLC`/`xlStockVOHLC`를 aggregate chart type으로 추가하고 plot order 기준 첫 series를 primary volume column group, 나머지를 shared category axis와 secondary value axis를 쓰는 HLC/OHLC stock group으로 정규화하며, `SetSourceData`/NewSeries/Delete/PlotOrder 경로에서 이 invariant를 유지하고 exact 4/5-series validation, group별 ChartType/series surface, `crossAx` axis graph, barChart+stockChart serialization, group ownership 기반 load classification과 save/reopen 회귀를 구현
  - `Step 7.171 DONE` loaded heterogeneous combo chart lossless local content patching
  - 범위: loaded bar+line 및 volume+stock chart의 원본 group 순서/type, unique `c:idx` series membership, axis kind/raw ID topology를 저장 전에 검증하고, topology가 유지되는 title, 기존 series source/order/format, 기존 axis property edit를 각 원본 subtree에 patch해 opaque group extension/formatting/axis refs를 보존하며, series 추가·삭제·group 이동·axis reshape처럼 typed fallback serializer가 원본 heterogeneous XML을 잃을 수 있는 변경은 explicit `Unsupported`로 차단
  - `Step 7.172 DONE` loaded heterogeneous chart-group typed overlay and local property patching
  - 범위: loaded chart group의 XML 순서/type/axis group/raw axis ID/stable series `c:idx` ownership과 group-level 속성을 `ChartGroupModel` overlay로 보존하고, `ChartGroups` 및 type-specific shortcut collection, group-local `SeriesCollection`, `ChartType`, gap/overlap/vary/line/data-label 등 getter/setter를 실제 owning group에 연결하며, bar+line 및 volume+stock의 서로 다른 group 속성을 sibling group이나 opaque extension/series formatting을 건드리지 않고 원본 subtree에 patch하고 save/reopen하는 회귀를 구현
  - `Step 7.173 DONE` loaded combo filtered-series and content patch composition
  - 범위: loaded heterogeneous combo chart에서 stable `c:idx` 기반 filtered-series extension 이동을 먼저 적용한 뒤 group-local property와 일반 chart/series content patch를 같은 원본 XML에 연속 적용하도록 저장 파이프라인을 통합하고, bar series refilter와 `Values` 변경, bar group `GapWidth`, chart legend 변경을 한 save에서 수행해 sibling filtered line wrappers, opaque group extension, series formatting을 보존하고 save/reopen하는 회귀를 구현
  - `Step 7.174 DONE` loaded combo stable series topology patching
  - 범위: loaded multi-group chart의 series raw `c:idx`를 정확히 하나의 `ChartGroupModel`에 귀속시키는 partition invariant를 도입하고, `Chart.SeriesCollection.NewSeries`, 선택한 `ChartGroup.SeriesCollection.Add`, direct/filtered `Series.Delete`, 동일 chart type의 기존 primary/secondary group 간 `Series.AxisGroup` 이동을 원본 group shell/axis graph는 고정한 채 구조 patch로 처리하며, 새 filtered series wrapper 생성, 마지막 series 삭제 후 빈 group shell, 원본 series subtree/formatting/opaque extension 보존과 save/reopen을 검증하고 cross-family 및 loaded group-axis topology 변경은 mutation 전에 원자적으로 거절
  - `Step 7.175 DONE` loaded volume-stock atomic source replacement
  - 범위: loaded `xlStockVHLC`/`xlStockVOHLC`의 `Chart.SetSourceData`를 4/5-series cardinality로 mutation 전에 검증하고 기존 plot-order별 raw `c:idx`를 새 series에 재사용한 뒤 volume primary/stock secondary group membership을 재구성해 group shell/axis graph/group-local property를 보존하며 source와 group property를 한 save에서 patch하고 재로드하는 회귀를 구현하고, invalid source cardinality와 개별 NewSeries/Delete/PlotOrder role 변경은 workbook dirty state 없이 원자적으로 거절
  - `Step 7.176 DONE` loaded combo same-family chart-group creation
  - 범위: loaded heterogeneous combo chart에서 `Series.AxisGroup` 대상 축 세트에 동일 chart family group이 없으면 source group의 typed 속성을 복제한 새 group shell을 기존 group 뒤와 axis 앞에 schema 순서대로 추가하고, 대상 axis group의 raw axis ID를 재사용해 direct/filtered series subtree를 stable `c:idx`로 이동하며 후속 series 이동은 같은 새 group을 재사용하도록 구현; loaded group identity, 기존 runtime group handle 안정성, inline series name/opaque extension/formatting 보존, 양방향 primary-secondary 이동, save-twice/reopen 회귀를 고정
  - `Step 7.177 DONE` loaded single-group secondary axis topology creation
  - 범위: category/date + value axis를 가진 loaded 단일 chart group에서 `Series.AxisGroup = xlSecondary`가 stable `c:idx` series를 source group에서 분리하고 secondary value axis와 동일 family group을 append하도록 구현; 새 group은 category/date axis를 공유하고 새 value axis의 stable raw ID와 crossing을 연결하며, 원본 direct/filtered series subtree, formatting, axis title, group/plot opaque extension을 보존하는 local XML patch와 save-twice/reopen 회귀를 고정하고 지원하지 않는 axis shape는 workbook dirty 전 원자적으로 거절
  - `Step 7.178 DONE` loaded XY chart paired axis topology creation
  - 범위: chart group의 `axId` ownership을 기준으로 loaded scatter/bubble의 두 value axis를 같은 primary/secondary pair로 분류하고, loaded 단일 XY group의 `Series.AxisGroup` 이동이 대상 X/Y value axis 두 개를 stable raw ID로 함께 append해 상호 crossing한 뒤 동일 family group을 생성하도록 구현; 기존 대상 XY group이 있으면 그 group의 axis 순서를 재사용하고 partial target pair는 mutation 전 원자적으로 거절하며, direct/filtered series, formatting, axis title, opaque extension, save-twice/reopen 보존 회귀를 고정
  - `Step 7.179 DONE` loaded empty chart-group and exclusive-axis pruning
  - 범위: loaded multi-group chart에서 `Series.Delete` 또는 `Series.AxisGroup` 이동으로 비필수 group이 비면 원본 group XML을 제거하고, 그 group만 참조하던 category/value 또는 XY value-axis pair도 함께 제거하되 sole group과 secondary group만 남게 되는 primary placeholder는 유지하도록 구현; runtime group/axis child handle을 stale 처리하고, group add/move/remove가 섞인 XML sequence를 stable `loaded_index`로 재구성해 direct/filtered series subtree와 surviving opaque extension을 보존하며 save-twice/reopen 회귀를 고정하고, axis topology 변경 시 surviving `crossAx`를 유효한 target으로 재연결하며 실제 series topology mutation만 구조 patch를 실행하도록 dirty 원인을 분리해 unsupported group과 누락 `c:idx`를 가진 chart의 title-only edit도 보존; multi-group `scatterStyle`/`radarStyle`/`ofPieType`/`shape`/`explosion` discriminator를 각 group overlay에 독립 보존하도록 loader를 보강
  - `Step 7.180 DONE` loaded ChartGroup whole-group axis retargeting
  - 범위: stable loaded chart-group overlay에서 `ChartGroup.AxisGroup` setter가 선택한 group의 direct/filtered series만 stable raw `c:idx` ownership으로 primary/secondary axis group에 함께 이동하고, 기존 group XML shell과 `loaded_index`를 유지한 채 direct child `axId`를 원본 위치에서 patch하도록 구현; 대상 axis set을 재사용하거나 primary-to-secondary 이동에 필요한 value axis를 생성하고 더 이상 참조되지 않는 source-exclusive axis를 제거한 뒤 surviving `crossAx`를 복구하며, group/series/line handles는 유지하고 실제 axis topology가 바뀔 때 axis child handles만 stale 처리하도록 연결; bar+line fixture의 양방향 이동과 다른 secondary family group 격리, filtered wrapper/formatting/drop-lines/opaque extension 및 namespaced `val` 속성 보존, save-twice/reopen을 고정하고 read-only, 불완전 loaded overlay, 3D secondary, volume-stock role 변경은 workbook dirty 전에 원자적으로 거절
  - `Step 7.181 DONE` loaded first-axis-bound ChartGroup primary placeholder round-trip
  - 범위: 첫 axis-bound loaded `ChartGroup` 전체를 secondary로 이동할 때 같은 family와 원래 axis binding을 가진 빈 primary placeholder를 원본 group 앞에 삽입해 sole group뿐 아니라 뒤에 sibling primary group이 남는 경우에도 loader의 first-group primary invariant를 유지하고, 원본 loaded shell의 direct/filtered series·formatting·opaque extension은 secondary group에 그대로 보존하도록 구현; 구조 변경 시 group child handle은 stale 처리하되 series handle은 유지하고, 재로드 후 group을 primary로 되돌리면 중복 placeholder와 secondary-exclusive category/value axis 또는 scatter paired value axes를 제거해 원래 group 순서와 axis topology로 복원하며 양방향 save-twice/reopen, axis crossing, filtered series, sibling combo loaded-index mapping과 scatter opaque subtree 보존을 고정
  - `Step 7.182 DONE` loaded chart axis visibility tombstone round-trip
  - 범위: OOXML axis의 `c:delete` absent/false/true를 typed tri-state overlay로 보존하고 `Axis.Delete`와 `Chart.HasAxis(...)=false`가 group-bound axis subtree, `axId`, `crossAx`를 물리 제거하지 않고 tombstone으로 숨기도록 통합; runtime `Axes`/`HasAxis`는 active axis view만 노출하되 serializer/topology는 physical axis vector를 유지하고, `Chart.HasAxis(...)=true`는 기존 axis를 중복 생성 없이 복구하며 scatter paired value axes를 함께 전환하고 모든 axis child handle을 stale 처리하도록 구현; loaded axis의 기존 prefix/attribute/scaling/opaque extension과 이름 충돌 XML을 유지한 국소 `c:delete` 삽입·재작성, fallback/new-axis 직렬화, save-twice/reopen 회귀를 고정
  - `Step 7.183 DONE` atomic loaded chart axis visibility mutation preflight
  - 범위: `Axis.Delete`와 `Chart.HasAxis` visibility setter를 cloned `ChartModel` 후보에 먼저 적용하고 실제 loaded chart part의 lossless patch/fallback serialization 및 XML 재파싱이 성공한 뒤에만 live model과 dirty/stale/global state를 교체하도록 transaction 경계를 추가; chart namespace URI와 direct-child depth를 기준으로 누락·중복 `axId`, axis 간 중복 identity, 중복 `c:delete`를 mutation 시점에 검증하고 generic patch 뒤 visibility rewrite의 semantic convergence를 보장하며, alias/rebound namespace, expanded `axId`, foreign `val` attribute 충돌을 원형 보존; 실패 시 saved state, axis/collection/deep-child handle, Find/Copy 상태와 원본 chart bytes를 유지하고 malformed chart의 동일값 대입은 preflight 없는 exact-byte no-op으로 남기는 회귀를 고정
  - `Step 7.184 DONE` drawing-less chart sheet host preservation validation
  - 범위: chart sheet가 `<drawing>` relationship을 갖지 않아도 host chartsheet part URI와 원본 bytes를 drawing preservation inventory에 유지해 clean save에서 exact bytes를 보존하고, package graph에서 host part가 삭제되거나 원본과 다르게 변조되면 기존 drawing host validation이 save 전에 `InvalidState`로 차단하도록 loader 경계를 보강; 일반 worksheet의 empty drawing inventory 생략 동작은 유지하고 load/classification, clean-save, missing/drift 회귀를 고정
  - `Step 7.185 DONE` application default chart type creation semantics
  - 범위: 성공만 반환하던 `Chart.SetDefaultChart`의 built-in numeric `XlChartType` 경로를 application-level default chart state에 연결하고 `Workbooks.Add(xlWBATChart)`, `Charts.Add`, `ChartObjects.Add`가 이후 생성하는 native chart sheet와 embedded chart에 동일한 기본 type을 적용하도록 구현; 기존 chart와 workbook dirty 상태는 바꾸지 않아 read-only chart에서도 호출할 수 있고, custom template 이름과 미지원 숫자 상수는 기존 default를 유지한 채 명시적으로 거절하며, pie/doughnut의 no-axis 및 scatter/bubble의 paired value-axis 초기화와 save/reopen 회귀를 고정
  - `Step 7.186 DONE` codec-owned lossless chart XML encoder
  - 범위: runtime에 있던 약 1.1만 줄의 loaded chart patch-first/fallback serializer와 topology/convergence preflight를 `excel-xlsx::encode_chart_model_xml` 단일 writer로 이전하고 `XlsxCodec::save`가 loaded dirty `ChartModel`을 직접 encoding하도록 저장 책임을 codec으로 통합; runtime의 preflight, 신규 embedded/chart-sheet part 생성, 최종 save도 같은 encoder를 재사용하며 encoder 결과 chart type 검증, title-only direct codec save에서 unknown extension과 drawing/drawing rels 원형 보존, save/reopen 회귀를 고정하고 state-only chart graph materialization만 후속 단계로 유지
  - `Step 7.187 DONE` codec-owned state-only chart package graph materialization
  - 범위: `raw_part_uri`가 없는 embedded/chart-sheet chart, drawing, host sheet를 `excel-xlsx`가 package part, relationship, content type, workbook sheet order까지 결정적으로 materialize하도록 통합하고 runtime의 중복 graph allocator 약 800줄을 제거; existing drawing append와 worksheet copy/move의 stale `<drawing>` placeholder 재바인딩, live relationship 충돌·partial graph·mixed binding 거부, prefixed namespace/root-depth XML 삽입, stale content-type URI 예약, materialized relationship target 검증, state-only non-visual ID 충돌 재할당, 원자적 public materializer와 save-twice/reopen 회귀를 고정
  - `Step 7.188 DONE` opaque DrawingML anchor preservation on worksheet copy and move
  - 범위: chart와 같은 drawing part에 있는 relationship-free shape/textbox anchor를 raw XML, root namespace, object order, non-visual ID와 함께 typed drawing inventory에 보존하고 codec-owned state-only materializer가 chart frame과 opaque anchor를 원래 순서로 직렬화하도록 확장; same-workbook worksheet copy와 cross-workbook move가 opaque anchor를 새 drawing identity로 복제하고 save/reopen 후에도 내용과 순서를 유지하는 회귀를 고정하며, image/hyperlink/OLE처럼 drawing relationship과 support part 복제가 필요한 opaque object 및 chart-sheet opaque sibling은 target mutation 전에 명시적으로 `Unsupported` 처리해 silent content loss를 차단
  - `Step 7.189 DONE` recursive opaque drawing relationship graph copy for worksheets
  - 범위: worksheet placement copy와 cross-workbook move가 opaque anchor의 drawing relationship을 원본 workbook에서 mutation 전에 preflight하고 internal target의 transitive OPC part graph를 shared/cyclic identity를 유지한 채 수집하도록 구현; codec-owned materializer가 opaque rId를 보존하면서 chart rId 충돌을 회피하고 target part/하위 `.rels` URI, content type, 본문 및 relationship ZIP compression을 재할당하며 root/child relationship XML의 namespace prefix, unknown attribute/순서, external URL과 explicit Internal/External `TargetMode`는 target만 국소 rewrite해 보존하도록 연결; same-workbook image URI 충돌, external hyperlink, cross-workbook image move, shared target, recursive OLE child 관계, prefixed `.rels` load, save-twice/reopen과 dangling target 원자적 실패 회귀를 고정
  - `Step 7.190 DONE` complete chart-sheet drawing inventory copy and move
  - 범위: chart-sheet placement copy와 cross-workbook move가 primary chart frame만 재생성하던 경로를 확장해 relationship-free shape/textbox, internal image/OLE 및 external hyperlink를 가진 opaque sibling과 추가 embedded chart frame을 원래 drawing object 순서로 함께 state-only graph에 복제하도록 구현; 모든 chart의 workbook/sheet/chart/object identity와 style/color support source를 target-local identity로 remap하고 worksheet용 pending relationship closure materializer를 chart-sheet host에도 연결하며, source graph preflight를 target mutation 전에 수행해 dangling internal target은 원자적으로 거절; primary+opaque+embedded 순서, style/color 동시 보존, external hyperlink copy, internal image cross-workbook move, save-twice/reopen 회귀를 고정
  - `Step 7.191 DONE` recursive chart-owned opaque relationship graph copy
  - 범위: chart part의 `chartUserShapes`, `externalData`, package/image 및 unknown relationship을 owner chart의 pending graph로 캡처하고 internal target의 transitive OPC closure를 target-local URI로 재할당하며 external target과 explicit `TargetMode`, root/child `.rels` prefix·unknown attribute·순서, chart XML의 relationship-bearing opaque subtree, content type와 ZIP compression을 보존하도록 codec-owned materializer에 연결; embedded/chart-sheet copy, `ChartObject.Duplicate`, `Chart.Move`, 양방향 `Chart.Location`, 저장 전 연속 host 전환과 unsaved delete에서 chart ID별 graph/style-color source 상태를 함께 전달하고 dangling target은 target mutation 전에 거절하며 direct codec save, prefixed relationship merge, recursive image, save-twice/reopen 회귀를 고정
  - `Step 7.192 DONE` external chart style and color relationship lifecycle
  - 범위: `chartStyle`/`chartColorStyle` 지원 관계 소스를 internal package part와 external URI target으로 구분하고, external 관계는 존재하지 않는 ZIP part를 조회하거나 새 style/color part를 할당하지 않은 채 원 URI와 대소문자를 포함한 explicit `TargetMode`를 보존하도록 공통 materializer를 도입; loaded embedded `ChartObject.Duplicate`, embedded-to-chart-sheet `Chart.Move`, chart-sheet `Chart.Copy`와 same/cross-workbook placement 경로가 내부 지원 파트 복제와 외부 지원 관계 복사를 동일하게 처리하고 반복 save/reopen에서도 안정적으로 유지되는 회귀를 고정
  - `Step 7.193 DONE` ownership-aware chart relationship graph deletion
  - 범위: persisted chart 삭제 전에 chart-owned opaque internal relationship closure를 수집하고, 삭제 대상 chart/worksheet/drawing owner 밖의 package `.rels`에서 후보 파트로 들어오는 참조를 root로 삼아 shared descendant closure는 보존하고 나머지 part, child `.rels`, content type override와 preservation inventory만 제거하도록 구현; embedded `ChartObject.Delete`, host `Worksheet.Delete`, promoted chart-sheet `Chart.Delete`, package-root shared `userShapes → image` 보존과 dangling internal target의 mutation 전 원자적 거절 회귀를 고정
  - `Step 7.194 DONE` ownership-aware drawing relationship graph deletion
  - 범위: worksheet 또는 chart-sheet 삭제 전에 opaque drawing sibling이 소유한 internal relationship closure를 chart-owned graph와 함께 공통 package ownership 분석에 넣고, 삭제 대상 owner 밖의 incoming relationship이 있는 shared root와 descendant는 보존하면서 전용 image/OLE 계열 part, recursive child `.rels`와 content type override를 제거하도록 구현; worksheet/chart-sheet exclusive graph, package-root shared image, recursive child part 및 dangling target의 mutation 전 원자적 거절 회귀를 고정
- 목표
  - 실제 Excel desktop을 oracle로 쓰는 differential validation 경로를 만든다.
  - pinned OM dataset과 runtime facade를 corpus로 검증한다.
- 산출물
  - oracle harness
  - corpus manifest/import path
  - differential regression report
- 선행 의존성
  - 최소 Step 3
  - facade behavior 검증은 Step 5 이후가 더 효율적이다.
- 병렬화 가능
  - corpus ingestion
  - oracle capture harness
  - diff/report generator

### Step 8. Formula And Pivot Completion

- 진행
  - `Step 8.1 IN PROGRESS` Formula2 dynamic-array spill foundation
  - 범위: array-producing formula result를 scalar top-left로 축약하지 않고 spill anchor/extent와 child value로 materialize하며 obstruction `#SPILL!`, recalculation replacement, formula overwrite/clear 및 save/reopen을 TDD로 고정
  - `Step 8.2 PENDING` reference-returning formula and coercion completion
  - 범위: `INDIRECT`, `OFFSET`, `TRIMRANGE`, `INDEX`와 named/multi-area/3D reference를 scalar, aggregate, array context별 공통 coercion 규칙으로 연결
  - `Step 8.3 IN PROGRESS` dynamic-array function semantics
  - 범위: `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `TAKE`, `DROP`, `EXPAND`, stack/wrap/row-column projection 함수의 full 2D 결과와 error/empty semantics 구현
  - 완료: `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `TRANSPOSE`, `SEQUENCE`, `EXPAND`, `HSTACK`, `VSTACK`, `TOCOL`, `TOROW`, `WRAPROWS`, `WRAPCOLS`의 `Formula2`/`Formula2Local` 2D spill과 공통 obstruction/recalculation 처리
  - `Step 8.4 DONE` higher-order array and grouped aggregation semantics
  - 완료: 고차 배열 함수와 `GROUPBY`/`PIVOTBY`의 표 전체(머리글, 합계·부분합, 정렬, 여러 함수, 비율), 함수 이름 인수와 그 파일 형식 `_xleta.`(`docs/interfaces/excel_runtime_calculation.md#groupings`)
  - 범위: `MAP`, `BYROW`, `BYCOL`, `MAKEARRAY`, `REDUCE`, `SCAN`, `GROUPBY`, `PIVOTBY`의 전체 shape, lambda binding, grouped result materialization 구현
  - `Step 8.5 DONE` pivot OOXML lossless inventory
  - 범위: pivot table definition, pivot cache definition/records, workbook/sheet relationships와 content types를 raw graph로 읽고 clean/dirty unrelated save에서 보존
  - `Step 8.6 DONE` typed pivot model and cache lifecycle
  - 범위: pivot fields/items, row/column/page/data axes, cache source, refresh metadata와 range/name source를 model에 올리고 copy/move/delete policy를 정의
  - `Step 8.7 DONE` PivotTable object model and calculation integration
  - 완료: 객체 읽기, 캐시에서 표 계산, `GETPIVOTDATA`, 통합 문서 안의 범위·표·이름에서 새로 고침, 필드 배치·항목·필터·정렬·옵션 변경, 새 캐시와 피벗 테이블 만들기·캐시 교체·삭제(`docs/interfaces/pivot_tables.md`)
  - 범위: `PivotTables`, `PivotTable`, `PivotFields`, `PivotItems`, `PivotCache`, refresh와 `GETPIVOTDATA`를 실제 typed pivot/cache data에 연결
  - `Step 8.8 DONE` PivotChart source integration
  - 완료: 새로 고침·배치 변경 뒤 계열, 범주, 캐시된 점을 표에서 다시 만들고 기존 계열·점의 서식을 항목에 따라 유지(`docs/interfaces/pivot_tables.md#charts`)
  - 범위: typed pivot table/cache가 준비된 뒤 chart source binding과 refresh lifecycle을 연결하며 chart 구조 확장은 `ARCH-019` 범위로 제한
- 원칙
  - 각 단계는 실패 회귀를 먼저 추가하고 구현 후 focused test, crate test, workspace locked test 순서로 검증한다.
  - scalar fallback을 함수 구현 완료로 간주하지 않고 shape, reference, error, mutation 및 save/reopen semantics까지 완료 기준에 포함한다.
  - 실제 Excel과 불확실한 동작은 `TEST-002` oracle case로 기록하고 임의 근사 대신 명시적 제한을 유지한다.
- 우선순위
  - `Step 8.1 -> 8.2 -> 8.3 -> 8.4 -> 8.5 -> 8.6 -> 8.7 -> 8.8`
  - chart 신규 기능은 `Step 8.8` 전까지 보류한다.

## Parallelization Notes

1. 절대적인 크리티컬 패스는 `Step 1 -> Step 2 -> Step 3 -> Step 4 -> Step 5`다.
2. `Step 6`은 OM facade 작업과 별개라 write scope만 분리하면 병렬 진행 가능하다.
3. `Step 7`은 capture/harness 자체는 `Step 3` 이후 시작할 수 있지만, facade behavior diff의 가치는 `Step 5` 이후에 커진다.
4. 서브에이전트는 `Step 6`의 fidelity slice들과 `Step 4`의 metadata table 분할 작업에 가장 효율적이다.

## Current Scope Reached

현재 트리는 아래 범위를 실제로 구현했다.

1. `office-idl`과 `office-codegen`의 build-time contract 최소 경로
2. `office-common`의 shared primitive/model 정의
3. `office-opc`의 ZIP package preserve/load/save 경로
4. `excel-model`의 workbook/sheet/cell state와 range read/write
5. `excel-xlsx`의 minimal sniff/load/save 경로, metadata extraction, worksheet cell IO
6. `excel-runtime`의 open/save/session lookup/range get-set, object-handle dispatch 경로
7. numeric-first formula evaluation과 `Application.Calculate`/`Evaluate`, `Worksheet.Evaluate`
8. no-op 및 dirty `.xlsx` save 경로와 package preservation 테스트

별도 `excel-calc` crate, `excel-render`, `office-wasm`, 실제 Excel oracle runner는 아직 이번 트리에 없다.

## Acceptance Criteria

- `cargo test`가 통과한다.
- `excel-xlsx`가 ZIP 기반 `.xlsx`를 식별할 수 있다.
- workbook metadata와 worksheet 이름을 추출할 수 있다.
- worksheet cell 값과 shared string을 model로 읽을 수 있다.
- save 시 unknown/opaque part를 그대로 다시 내보내고 dirty worksheet value 변경을 반영할 수 있다.
- `excel-runtime`에서 open/save/session lookup/range get-set 경로가 동작한다.
- 현재 지원하는 수식 subset에 대해 `Application.Calculate`, `Application.Evaluate`, `Worksheet.Evaluate`가 동작한다.

## Deferred Work

- broader formula parity beyond the current deterministic subset and shared coercion/reference model
- Formula2 lifecycle completion: mutation invariants, `@`/`#`, dependency order, and XLSX save/reopen metadata
- general style/theme typed mutation beyond the current preserve-first summaries
- macro-preserving `.xlsm` specifics
- behavioral Excel Oracle execution and pinned corpus
- PivotTable/cache preserve-only inventory followed by typed mutation and PivotChart integration
- WASM/TS binding

## Notes

현재 문서 번들은 “office-idl / codegen 먼저, 그 다음 lossless xlsx” 순서를 권장한다. 따라서 첫 구현도 이 순서를 유지하되, 실제로 사용 가능한 결과물을 빨리 얻기 위해 `excel-runtime`까지 얇게 연결하는 세로 슬라이스로 진행한다.
