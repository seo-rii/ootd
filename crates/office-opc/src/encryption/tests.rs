//! The packages here were encrypted by another implementation, a script in Python, so that a mistake
//! in this one shows.

use super::*;

const PASSWORD: &str = "Pass wörd";

const STANDARD_INFO: &str = concat!(
    "04000200240000008c00000024000000000000000e6600000480000080000000180000000000000000000000",
    "4d006900630072006f0073006f0066007400200045006e00680061006e006300650064002000520053004100",
    "200061006e00640020004100450053002000430072007900700074006f006700720061007000680069006300",
    "2000500072006f00760069006400650072000000100000004d713b2b90babfe13190eddb20e0e97e70cfbaf7",
    "055dfb743ae70c34b99284e814000000d54c7b39816c11cae588a0f5e1814f86e066412b0305581749cacae8",
    "304ac733",
);
const STANDARD_PACKAGE: &str = concat!(
    "6400000000000000942c249cb38d4c99ffceb34d5ca00b9a68eedd24e0d83c590a6ac13775a8a4262cc6cacb",
    "8ea3be0604d5217c56b555a7d5fb355093538c7451d4ac52f07210c1f052b13d7fea400215d5a642d1fcafb7",
    "ffe03c29993ad0b533b07efdca586a63f0719013edcaa1571a865ad60e5bae47",
);
const AGILE_XML: &str = concat!(
    r#"<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password">"#,
    r#"<keyData saltSize="16" blockSize="16""#,
    r#" keyBits="128" hashSize="20" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA1""#,
    r#" saltValue="TXE7K5C6v+ExkO3bIODpfg=="/>"#,
    r#"<dataIntegrity"#,
    r#" encryptedHmacKey="sen3bUfbXi6Jyu/i/slwOXajjqYjAVIMKOaC4TM6/3c=""#,
    r#" encryptedHmacValue="5M+6R3iNbKoSPkiMOW3bCNbxZQTDHngQGDMlgcDkjnQ="/>"#,
    r#"<keyEncryptors>"#,
    r#"<keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><p:encryptedKey spinCount="1000" saltSize="16" blockSize="16""#,
    r#" keyBits="192" hashSize="32" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA256""#,
    r#" saltValue="LjSdZB34gyvPXaczrbwXYw==""#,
    r#" encryptedVerifierHashInput="Gyo/Q8S9GKuf2xWeQmRGsQ==""#,
    r#" encryptedVerifierHashValue="PcPCLW8n/+kEGj2FgKjzWldtRqH/9ADpVHOfTYJz6GA=""#,
    r#" encryptedKeyValue="o26pBpPUcWS26IGFV71TRA=="/>"#,
    r#"</keyEncryptor>"#,
    r#"</keyEncryptors></encryption>"#,
);
const AGILE_PACKAGE: &str = concat!(
    "640000000000000034a72f069cb6cc00ba9a211299b81e56d4cc4946b2fab82dd8a1d74ec4a9e4af747b2a17",
    "d1f4f8e0a261cbbee50e60a834730beb0295b61676bfa07ea64a39115366a30c8fd4f12f0d3dbe5e5b882ffb",
    "7aab9df6cd122e135627aea3df07cb9ecc0a301636a0a5fc5d6f038fd329009a",
);

fn bytes(hex: &str) -> Vec<u8> {
    let digits = (0..hex.len()).step_by(2);
    let bytes = digits.map(|place| u8::from_str_radix(&hex[place..place + 2], 16));
    bytes.collect::<Result<_, _>>().expect("digits")
}

fn package(length: usize) -> Vec<u8> {
    (0..length).map(|index| (index * 7) as u8).collect()
}

fn container(info: Vec<u8>, package: Vec<u8>) -> Vec<u8> {
    let stream = |name: &str, content| (name.to_string(), CompoundItem::Stream(content));
    write_compound_file(vec![
        stream(INFO_STREAM, info),
        stream(PACKAGE_STREAM, package),
    ])
    .expect("compound file")
}

fn agile_info(xml: &str) -> Vec<u8> {
    let mut info = vec![4, 0, 4, 0, 0x40, 0, 0, 0];
    info.extend_from_slice(xml.as_bytes());
    info
}

fn decrypted(file: &[u8], password: &str) -> OmResult<Option<Vec<u8>>> {
    assert!(is_encrypted_package(file));
    let package = EncryptedPackage::read(file)?.expect("an encrypted package");
    package.decrypt(password)
}

#[test]
fn packages_of_another_implementation_are_decrypted() {
    for file in [
        container(bytes(STANDARD_INFO), bytes(STANDARD_PACKAGE)),
        container(agile_info(AGILE_XML), bytes(AGILE_PACKAGE)),
    ] {
        assert_eq!(decrypted(&file, PASSWORD), Ok(Some(package(100))));
        for wrong in ["", "pass w\u{f6}rd", "Pass word", DEFAULT_PASSWORD] {
            assert_eq!(decrypted(&file, wrong), Ok(None), "{wrong}");
        }
    }
}

#[test]
fn encrypted_packages_are_decrypted_with_their_password_alone() {
    for length in [0, 1, 15, 16, 4_095, 4_096, 4_097, 12_345] {
        let file = encrypt_with(&package(length), PASSWORD, 10).expect("encrypted");
        assert_eq!(decrypted(&file, PASSWORD), Ok(Some(package(length))));
        assert_eq!(decrypted(&file, "another"), Ok(None));
    }
    let first = encrypt_with(b"the same", PASSWORD, 10).expect("encrypted");
    let second = encrypt_with(b"the same", PASSWORD, 10).expect("encrypted");
    assert_ne!(first, second, "salts and keys must be new each time");
    for password in ["", &"x".repeat(256)] {
        let error = encrypt_package(b"", password).expect_err("no such password");
        assert_eq!(error.code, office_common::OmErrorCode::InvalidArgument);
    }
}

#[test]
fn changed_packages_are_refused() {
    let agile = |xml: &str, package: Vec<u8>| container(agile_info(xml), package);
    let message = |file: Vec<u8>| {
        let error = decrypted(&file, PASSWORD).expect_err("must be refused");
        error.message
    };
    let mut changed = bytes(AGILE_PACKAGE);
    changed[50] ^= 1;
    let found = message(agile(AGILE_XML, changed.clone()));
    assert!(
        found.ends_with("it was changed after it was encrypted"),
        "{found}"
    );
    // The size is a part of what is checked.
    let mut longer = bytes(AGILE_PACKAGE);
    longer[0] += 1;
    let found = message(agile(AGILE_XML, longer));
    assert!(
        found.ends_with("it was changed after it was encrypted"),
        "{found}"
    );
    let mut missing = bytes(STANDARD_PACKAGE);
    missing.truncate(80);
    let found = message(container(bytes(STANDARD_INFO), missing));
    assert!(
        found.ends_with("a part of the package is missing"),
        "{found}"
    );
    // Without the check, which a file may leave out, nothing tells of a change.
    let start = AGILE_XML.find("<dataIntegrity").expect("check");
    let end = AGILE_XML.find("<keyEncryptors").expect("keys");
    let unchecked = format!("{}{}", &AGILE_XML[..start], &AGILE_XML[end..]);
    let found = decrypted(&agile(&unchecked, changed), PASSWORD);
    assert_eq!(found.expect("decrypted").expect("password").len(), 100);
}

#[test]
fn unknown_methods_are_told_apart_from_damage() {
    use office_common::OmErrorCode::{EncryptedWorkbookUnsupported, Parse};
    let xml = |from: &str, to: &str| {
        assert!(AGILE_XML.contains(from), "{from}");
        agile_info(&AGILE_XML.replace(from, to))
    };
    let mut rc4 = bytes(STANDARD_INFO);
    rc4[12] = 0x04;
    for (info, code) in [
        (xml("\"SHA1\"", "\"MD5\""), EncryptedWorkbookUnsupported),
        (xml("\"AES\"", "\"3DES\""), EncryptedWorkbookUnsupported),
        (xml("ModeCBC", "ModeCFB"), EncryptedWorkbookUnsupported),
        (
            xml("keyEncryptor/password", "x"),
            EncryptedWorkbookUnsupported,
        ),
        (vec![4, 0, 3, 0, 0, 0, 0, 0], EncryptedWorkbookUnsupported),
        (rc4, EncryptedWorkbookUnsupported),
        (xml("hashSize=\"20\"", "hashSize=\"32\""), Parse),
        (xml("spinCount=\"1000\"", "spinCount=\"10000001\""), Parse),
        (xml("<keyData", "<other"), Parse),
        (xml("saltSize=\"16\"", "saltSize=\"-1\""), Parse),
        (bytes(STANDARD_INFO)[..200].to_vec(), Parse),
        (vec![9, 0, 9, 0], Parse),
        (vec![4], Parse),
    ] {
        let file = container(info, bytes(AGILE_PACKAGE));
        let error = decrypted(&file, PASSWORD).expect_err("must be refused");
        assert_eq!(error.code, code, "{}", error.message);
    }
}

#[test]
fn other_files_are_no_encrypted_packages() {
    let stream = |name: &str| (name.to_string(), CompoundItem::Stream(b"content".to_vec()));
    let storage = |items: Vec<_>| ("Inner".to_string(), CompoundItem::Storage(items.into()));
    for items in [
        vec![stream("Workbook")],
        vec![stream(INFO_STREAM)],
        vec![stream(PACKAGE_STREAM)],
        vec![storage(vec![stream(INFO_STREAM), stream(PACKAGE_STREAM)])],
    ] {
        let file = write_compound_file(items).expect("file");
        assert!(!is_encrypted_package(&file));
        assert!(EncryptedPackage::read(&file).expect("other file").is_none());
    }
    assert!(EncryptedPackage::read(b"PK").expect("other file").is_none());
}

#[test]
fn base64_is_read_and_written() {
    for (bytes, text) in [
        (&b""[..], ""),
        (b"f", "Zg=="),
        (b"fo", "Zm8="),
        (b"foo", "Zm9v"),
        (b"\xff\xfe\xfd\xfc", "//79/A=="),
    ] {
        assert_eq!(encode_base64(bytes), text);
        assert_eq!(decode_base64(text).as_deref(), Some(bytes));
    }
    assert_eq!(decode_base64(" Zm\r\n9v ").as_deref(), Some(&b"foo"[..]));
    for wrong in ["Zg", "Zg=", "Z===", "Zg=a", "Zm9*"] {
        assert_eq!(decode_base64(wrong), None, "{wrong}");
    }
}
