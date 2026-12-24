# OPC Digital Signature Policy

OOTD can read an OOXML workbook that carries OPC digital-signature artifacts, and it takes the
signatures away where a program says so. It does not validate, replace, or create signatures. Until
the signatures are gone, every package rewrite is fail-closed, so a caller cannot silently leave an
invalid signature attached to modified workbook content, or lose one without knowing.

## Detection Boundary

On load, the XLSX codec builds a `DigitalSignatureInventory` from:

- parts whose first path segment is `_xmlsignatures`, compared case-insensitively;
- the OPC digital-signature origin, XML-signature, and certificate content types; and
- relationship parts containing the OPC digital-signature `origin`, `signature`, or `certificate`
  relationship type.

The standard `schemas.openxmlformats.org` relationship URIs and the legacy
`schemas.microsoft.com` package URI spellings are recognized. The relationship types are the
package-wide identifiers documented by
[Microsoft's `Package.GetRelationshipsByType` reference](https://learn.microsoft.com/en-us/dotnet/api/system.io.packaging.package.getrelationshipsbytype).

The public inventory exposes sorted part URIs and relationship-part URIs. It reports artifacts,
not cryptographic validity: OOTD does not currently parse `SignedInfo`, validate digests or
certificates, evaluate trust, or distinguish a valid signature from a malformed/orphan artifact.
Content-type-only orphan artifacts are therefore still inventoried and protected.

## Rewrite Policy

`XlsxCodec::save`, direct runtime serialization, host-writer save, `Workbook.Save`,
`Workbook.SaveAs`, `Workbook.SaveCopyAs`, and `Workbook.Close(SaveChanges=true)` return:

```text
code: SignedPackageMutationUnsupported
message: XlsxCodec::save refuses to rewrite packages containing OPC digital-signature artifacts
```

The error occurs during package preparation, before any writer or filesystem target is touched.
The source bytes, open workbook, and dirty domains remain unchanged. This applies to clean saves as
well as semantic edits because OOTD does not yet have a verification step that can prove a rewrite
preserved the signed package contract.

The source inventory is retained separately and the current package is scanned again before every
save. Replacing or removing public package parts manually therefore cannot bypass the source
signature policy. Closing with an explicit discard does not rewrite the package and remains
allowed.

## Removing Signatures

A signature vouches for the file as it was, so a changed workbook can only be saved without it. A
program asks for that in one of these ways:

- `Workbook.Signatures(1).Delete`, for each signature. `Workbook.Signatures` has `Count` and `Item`;
  the signatures come by the numbers of their parts.
- `ExcelRuntime::remove_digital_signatures`, for all of them. It also takes away what is left over
  when no signature is there anymore.
- `LoadedXlsxWorkbook::remove_digital_signature` and `remove_digital_signatures` of the codec.

The Rust functions return a `DigitalSignatureInventory` with the parts that went and those with
relationships that did.

- With a signature go its relationships, its certificates, its content type, and the relationship
  that names it. The last one takes along everything that signatures use: the origin with its
  relationship, and the content types of signatures.
- Nothing else changes in the package. A signature line that a sheet shows stays, as a line that is
  not signed. The signature of a VBA project belongs to the project and stays too.
- A part of a signature that something else in the workbook also refers to is not removed: the call
  fails, and nothing changes.
- After that `Saved` is `False`, and the next save writes the workbook without signatures. The file on
  disk keeps them until then. While one signature is left, saving is refused as before.
- A workbook that is open read-only refuses this like any other change.

What a signature says is not read. `IsValid`, `Signer`, and the other properties of `Signature`,
and `SignatureSet.Add`, `AddSignatureLine`, and `Commit` return `Unsupported`.

A signed `.xlsb` is treated in the same way, although it is translated when it is opened. The
signatures of a `.xls` stand beside the workbook and are listed as left out
([Binary workbooks](binary_workbooks.md)).

## Evidence

`crates/excel-runtime/src/tests/signatures.rs` has synthetic workbooks with one and three signatures,
with certificates, leftovers, and a signature that another part needs. The `removeSignatures` stage of
the [sweep](../test-protocols/real_file_corpus_sweep.md) passes for the two signed workbooks of the
corpus: nothing of the signatures is left, no other part changes, and the workbook can be edited and
saved after that. openpyxl opens both. No Excel has opened them yet.

## Remaining Scope

Signature validation needs digest/reference transforms,
certificate-chain and trust policy, timestamp handling, and pinned real-Excel signed fixtures.
Re-signing requires a separate key-provider boundary. None of those capabilities is currently
claimed.
