# XLSX Codec Option Contract

`XlsxCodec::load` and `XlsxCodec::save` accept only option combinations that have an implemented
policy. Unsupported profiles and lossy/skip modes fail before package parsing or serialization.

## LoadOptions

| Field | Supported value | Current behavior for other values |
|---|---|---|
| `profile` | `Excel365` | `Excel2016` and `Excel2021` return `Unsupported` |
| `preserve_unknown_parts` | `true` | `false` returns `Unsupported`; OOTD has no reviewed destructive-part filter |
| `read_calc_chain` | `true` | `false` returns `Unsupported`; calc-chain inventory remains required for coherent save invalidation |

## SaveOptions

| Field | Supported value | Current behavior for other values |
|---|---|---|
| `profile` | `Excel365` | `Excel2016` and `Excel2021` return `Unsupported` |
| `lossless` | `true` | `false` returns `Unsupported`; no canonical/lossy writer contract exists |

The profile restriction is a capability statement, not a claim that Excel 2016 or Excel 2021
files are categorically unreadable. OOTD has not yet defined profile-dependent namespaces,
features, or Oracle gates, so accepting those enum values would currently be a silent no-op.

Regression coverage verifies each unsupported field/profile produces a stable error before invalid
input reaches OPC parsing and before a loaded workbook reaches serialization. Default options
continue through the existing lossless package-preservation path.

## Detect and load once

Use `XlsxCodec.probe(bytes, options)?` to inspect the workbook format before deciding
whether to load it. The returned `XlsxProbe` owns the decompressed, preflighted package and
its resolved workbook part. Read `probe.format()`, then call `probe.load()?` to transfer
that package to the decoder. The input bytes may be released after probing. Decoding can
still fail on invalid workbook or worksheet content.

`sniff` discards the package after returning a boolean. Calling `load` directly also uses
one probe. Neither path streams worksheet rows from the original archive.

## Writing output

`save_to_writer` accepts a fresh, empty `Write + Seek` destination positioned at zero
and returns the active-content audit. Use a temporary destination when failure must leave
existing bytes intact. A writer can fail after a partial write, and the Strip policy still
reopens an intermediate archive. The codec does not commit session state.

`prepare_save_owned` consumes a detached workbook snapshot and verifies the serialized
output by reopening it. Use `prepare_save` to preserve the caller's copy. Runtime file
saves retain their separate durable replacement and baseline commit steps.
