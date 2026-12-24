//! Signed workbooks, whose signatures only go where a program says so.

use super::*;
use excel_xlsx::DigitalSignatureInventory;
use office_common::OmResult;
use office_opc::{CompressionMethod, OpcPackage, OpcPart};
use tempfile::TempDir;

const XML_SIGNATURE: &str =
    "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";
const CERTIFICATE: &str = "application/vnd.openxmlformats-package.digital-signature-certificate";
const RELATIONSHIPS: &str = "application/vnd.openxmlformats-package.relationships+xml";
const SIGNATURE_TYPES: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature";

fn t(text: impl Into<String>) -> OmValue {
    OmValue::Text(text.into())
}

fn part(name: &str, content_type: &str, text: &str) -> OpcPart {
    OpcPart {
        name: name.to_string(),
        content_type: Some(content_type.to_string()),
        compression: CompressionMethod::Deflated,
        bytes: text.as_bytes().to_vec().into(),
    }
}

/// A part of the package as text.
fn text(package: &OpcPackage, name: &str) -> String {
    let part = package.part(name).unwrap_or_else(|| panic!("{name}"));
    String::from_utf8(part.bytes.to_vec()).expect("text")
}

fn put(package: &mut OpcPackage, name: &str, from: &str, to: &str) {
    let changed = text(package, name).replacen(from, to, 1);
    package
        .replace_part_bytes(name, changed.into_bytes())
        .expect("changed part");
}

/// The synthetic workbook with one signature.
fn signed() -> OpcPackage {
    let bytes =
        signed_ooxml_fixture::package_with_fake_digital_signature(&synthetic_workbook_bytes());
    OpcPackage::from_bytes(&bytes).expect("signed workbook")
}

/// The same with the signatures 2 and 10, which have certificates of their own.
fn signed_three_times() -> OpcPackage {
    let mut package = signed();
    put(
        &mut package,
        "[Content_Types].xml",
        "</Types>",
        &format!(r#"<Default Extension="cer" ContentType="{CERTIFICATE}"/></Types>"#),
    );
    for number in [10, 2] {
        let signature = format!("_xmlsignatures/sig{number}.xml");
        let certificate = format!("package/services/digital-signature/certificate/{number}.cer");
        let of_signature = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{SIGNATURE_TYPES}/certificate" Target="/{certificate}"/></Relationships>"#
        );
        for part in [
            part(&signature, XML_SIGNATURE, "<Signature/>"),
            part(&certificate, CERTIFICATE, "certificate"),
            part(
                &format!("_xmlsignatures/_rels/sig{number}.xml.rels"),
                RELATIONSHIPS,
                &of_signature,
            ),
        ] {
            package.add_part(part).expect("new part");
        }
        put(
            &mut package,
            "_xmlsignatures/_rels/origin.sigs.rels",
            "</Relationships>",
            &format!(
                r#"<Relationship Id="rId{number}" Type="{SIGNATURE_TYPES}/signature" Target="sig{number}.xml"/></Relationships>"#
            ),
        );
        put(
            &mut package,
            "[Content_Types].xml",
            "</Types>",
            &format!(
                r#"<Override PartName="/{signature}" ContentType="{XML_SIGNATURE}"/></Types>"#
            ),
        );
    }
    package
}

struct Book {
    folder: TempDir,
    runtime: ExcelRuntime,
    workbook: ObjectHandle,
}

impl Book {
    fn of(package: &OpcPackage) -> Self {
        let folder = TempDir::new().expect("folder");
        let path = folder.path().join("signed.xlsx");
        fs::write(&path, package.to_bytes().expect("package")).expect("write");
        let mut runtime = ExcelRuntime::new();
        let application = runtime.root_application();
        let workbooks = runtime.dispatch_get(application, "Workbooks", &[]);
        let workbooks = expect_object_handle(workbooks.expect("Workbooks"));
        let workbook = runtime.dispatch_invoke(workbooks, "Open", &[t(path.to_string_lossy())]);
        Self {
            folder,
            runtime,
            workbook: expect_object_handle(workbook.expect("Open")),
        }
    }

    fn get(&mut self, member: &str, args: &[OmValue]) -> ObjectHandle {
        let value = self.runtime.dispatch_get(self.workbook, member, args);
        expect_object_handle(value.expect(member))
    }

    fn count(&mut self) -> f64 {
        let signatures = self.get("Signatures", &[]);
        let count = self.runtime.dispatch_get(signatures, "Count", &[]);
        expect_number(count.expect("Count"))
    }

    fn is_saved(&mut self) -> bool {
        let saved = self.runtime.dispatch_get(self.workbook, "Saved", &[]);
        saved.expect("Saved") == OmValue::Bool(true)
    }

    fn save(&mut self) -> OmResult<OpcPackage> {
        self.runtime.dispatch_invoke(self.workbook, "Save", &[])?;
        let bytes = fs::read(self.folder.path().join("signed.xlsx")).expect("read");
        OpcPackage::from_bytes(&bytes)
    }

    fn delete(&mut self, index: f64) -> OmResult<OmValue> {
        let signature = self.get("Signatures", &[OmValue::Number(index)]);
        self.runtime.dispatch_invoke(signature, "Delete", &[])
    }
}

fn names(inventory: &DigitalSignatureInventory) -> [Vec<&str>; 2] {
    [inventory.part_uris(), inventory.relationship_part_uris()]
        .map(|names| names.iter().map(String::as_str).collect())
}

/// Nothing in the package has to do with signatures.
fn assert_unsigned(package: &OpcPackage) {
    for part in package.parts() {
        assert!(!part.name.contains("ignature"), "{}", part.name);
        let text = String::from_utf8_lossy(&part.bytes);
        assert!(!text.contains("signature"), "{}", part.name);
    }
}

#[test]
fn a_signed_workbook_is_saved_once_its_signature_is_deleted() {
    let mut book = Book::of(&signed());
    assert_eq!(book.count(), 1.0);
    assert!(book.is_saved());
    let error = book.save().expect_err("signed");
    assert_eq!(error.code, OmErrorCode::SignedPackageMutationUnsupported);

    book.delete(1.0).expect("Delete");
    assert_eq!(book.count(), 0.0);
    assert!(!book.is_saved());
    let saved = book.save().expect("saved");
    assert!(book.is_saved());
    assert_unsigned(&saved);

    // All else is as it was.
    let unsigned = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    let part_names = |package: &OpcPackage| {
        let names = package.parts().iter().map(|part| part.name.clone());
        names.collect::<std::collections::BTreeSet<_>>()
    };
    assert_eq!(part_names(&saved), part_names(&unsigned));
    assert_eq!(
        text(&saved, "_rels/.rels")
            .matches("<Relationship ")
            .count(),
        text(&unsigned, "_rels/.rels")
            .matches("<Relationship ")
            .count()
    );
}

#[test]
fn a_program_takes_all_signatures_away_and_learns_what_went() {
    let mut book = Book::of(&signed_three_times());
    assert_eq!(book.count(), 3.0);
    let workbook = WorkbookHandle(book.workbook);
    let removed = book
        .runtime
        .remove_digital_signatures(workbook)
        .expect("removed");
    assert_eq!(
        names(&removed),
        [
            vec![
                "_xmlsignatures/_rels/origin.sigs.rels",
                "_xmlsignatures/_rels/sig10.xml.rels",
                "_xmlsignatures/_rels/sig2.xml.rels",
                "_xmlsignatures/origin.sigs",
                "_xmlsignatures/sig1.xml",
                "_xmlsignatures/sig10.xml",
                "_xmlsignatures/sig2.xml",
                "package/services/digital-signature/certificate/10.cer",
                "package/services/digital-signature/certificate/2.cer",
            ],
            vec![
                "_rels/.rels",
                "_xmlsignatures/_rels/origin.sigs.rels",
                "_xmlsignatures/_rels/sig10.xml.rels",
                "_xmlsignatures/_rels/sig2.xml.rels",
            ],
        ]
    );
    assert!(!book.is_saved());
    assert_unsigned(&book.save().expect("saved"));

    // There is nothing left to take away.
    let again = book.runtime.remove_digital_signatures(workbook);
    assert_eq!(
        again.expect("nothing"),
        DigitalSignatureInventory::default()
    );
    assert!(book.is_saved());
}

#[test]
fn signatures_are_deleted_one_at_a_time_and_the_last_one_allows_saving() {
    let mut book = Book::of(&signed_three_times());
    let second = book.get("Signatures", &[OmValue::Number(2.0)]);
    let third = book.get("Signatures", &[OmValue::Number(3.0)]);
    book.runtime
        .dispatch_invoke(second, "Delete", &[])
        .expect("Delete");
    let package = |book: &Book| {
        let workbook = book.runtime.runtime_workbook(WorkbookHandle(book.workbook));
        workbook.expect("workbook").loaded.package.clone()
    };
    let left = package(&book);
    // The second is `sig2.xml`, although `sig10.xml` comes first in the package.
    assert!(!left.contains("_xmlsignatures/sig2.xml"));
    assert!(!left.contains("_xmlsignatures/_rels/sig2.xml.rels"));
    assert!(!left.contains("package/services/digital-signature/certificate/2.cer"));
    assert!(left.contains("package/services/digital-signature/certificate/10.cer"));
    let relationships = text(&left, "_xmlsignatures/_rels/origin.sigs.rels");
    assert!(!relationships.contains("sig2.xml") && relationships.contains("sig10.xml"));
    let content_types = text(&left, "[Content_Types].xml");
    assert!(!content_types.contains("sig2.xml") && content_types.contains("sig10.xml"));

    // An object stands for its signature, and not for a place in the list.
    let error = book.runtime.dispatch_invoke(second, "Delete", &[]);
    let error = error.expect_err("deleted before");
    assert_eq!(error.code, OmErrorCode::InvalidArgument);
    assert_eq!(book.count(), 2.0);
    book.runtime
        .dispatch_invoke(third, "Delete", &[])
        .expect("Delete");
    assert!(!package(&book).contains("_xmlsignatures/sig10.xml"));

    let error = book.save().expect_err("one signature is left");
    assert_eq!(error.code, OmErrorCode::SignedPackageMutationUnsupported);
    book.delete(1.0).expect("Delete");
    assert_unsigned(&book.save().expect("saved"));
}

#[test]
fn signatures_that_nothing_names_are_taken_away_too() {
    let bytes =
        signed_ooxml_fixture::package_with_orphan_signature_part(&synthetic_workbook_bytes());
    let mut book = Book::of(&OpcPackage::from_bytes(&bytes).expect("package"));
    assert_eq!(book.count(), 1.0);
    book.delete(1.0).expect("Delete");
    assert!(
        !book
            .save()
            .expect("saved")
            .contains("custom/orphan-signature.xml")
    );

    // A signature with the content type of any XML, and leftovers without a signature.
    let mut package = signed();
    put(
        &mut package,
        "[Content_Types].xml",
        XML_SIGNATURE,
        "application/xml",
    );
    let mut book = Book::of(&package);
    assert_eq!(book.count(), 1.0);
    book.delete(1.0).expect("Delete");
    book.save().expect("saved");

    let mut package = signed();
    package.remove_part("_xmlsignatures/sig1.xml");
    let mut book = Book::of(&package);
    assert_eq!(book.count(), 0.0);
    book.save().expect_err("something of signatures is left");
    let workbook = WorkbookHandle(book.workbook);
    let removed = book.runtime.remove_digital_signatures(workbook);
    assert_eq!(removed.expect("removed").part_uris().len(), 2);
    assert_unsigned(&book.save().expect("saved"));
}

#[test]
fn a_part_that_the_workbook_needs_does_not_go_with_a_signature() {
    let mut package = signed();
    put(
        &mut package,
        "_rels/.rels",
        "</Relationships>",
        r#"<Relationship Id="rIdOther" Type="urn:other" Target="_xmlsignatures/sig1.xml"/></Relationships>"#,
    );
    let mut book = Book::of(&package);
    let error = book.delete(1.0).expect_err("needed");
    assert_eq!(error.code, OmErrorCode::InvalidState);
    assert_eq!(
        error.message,
        "the part _xmlsignatures/sig1.xml of a signature also belongs to the package"
    );
    // Nothing changed.
    assert_eq!(book.count(), 1.0);
    assert!(book.is_saved());
}

#[test]
fn signature_objects_have_few_members() {
    let mut book = Book::of(&signed());
    let set = book.get("Signatures", &[]);
    let signature = book
        .runtime
        .dispatch_invoke(set, "Item", &[OmValue::Number(1.0)]);
    let signature = expect_object_handle(signature.expect("Item"));
    let runtime = &mut book.runtime;
    let parent = runtime.dispatch_get(set, "Parent", &[]).expect("Parent");
    let name = runtime.dispatch_get(expect_object_handle(parent), "Name", &[]);
    assert_eq!(name.expect("Name"), t("signed.xlsx"));
    let parent = runtime.dispatch_get(signature, "Parent", &[]);
    let parent = expect_object_handle(parent.expect("Parent"));
    let count = runtime.dispatch_get(parent, "Count", &[]).expect("Count");
    assert_eq!(count, OmValue::Number(1.0));
    for index in [0.0, 2.0] {
        let error = runtime.dispatch_get(set, "Item", &[OmValue::Number(index)]);
        let error = error.expect_err("no such signature");
        assert_eq!(error.message, "Signatures.Item Index is out of range");
    }
    // Reading a property deletes nothing, and nothing claims that a signature is valid.
    for (object, member) in [
        (signature, "Delete"),
        (signature, "IsValid"),
        (signature, "Signer"),
        (set, "Commit"),
        (set, "AddSignatureLine"),
    ] {
        let error = runtime.dispatch_get(object, member, &[]);
        assert_eq!(
            error.expect_err(member).code,
            OmErrorCode::Unsupported,
            "{member}"
        );
    }
    let error = runtime.dispatch_set(signature, "IsValid", OmValue::Bool(true), &[]);
    assert_eq!(error.expect_err("read-only").code, OmErrorCode::Unsupported);
    assert_eq!(book.count(), 1.0);
}
