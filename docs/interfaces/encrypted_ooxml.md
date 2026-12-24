# Encrypted Workbook Contract

A workbook that asks for a password when it is opened is not a ZIP file. It is a compound file
with the encrypted package in the stream `EncryptedPackage` and the way to decrypt it in
`EncryptionInfo`. OOTD opens such a workbook with its password and saves it encrypted again with
the same password. The format follows
[MS-OFFCRYPTO](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/3c34d72a-1a61-4b52-a893-196f9157f083).

## Reading

| Encryption | Written by | State |
|---|---|---|
| Agile: AES in CBC mode with 128, 192, or 256 bits, and SHA-1, SHA-256, SHA-384, or SHA-512 | Excel 2010 and later | read |
| Standard: AES with 128, 192, or 256 bits, and SHA-1 | Excel 2007 | read |
| Agile with another cipher, with cipher feedback, or for certificates alone; Standard with RC4; extensible | configured by an administrator, or by other programs | refused: `EncryptedWorkbookUnsupported` |
| A `.xls` file with a password: RC4, RC4 of the CryptoAPI, or XOR | Excel 97 to 2003, and later versions in that format | read; see [Binary workbooks](binary_workbooks.md) |

- A wrong password is told apart from a damaged file by the verifier that the file holds. A wrong
  or missing password gives `PasswordRequired`, damage gives `Parse`.
- The checksum of the encrypted package (`dataIntegrity`) is verified. A file without one opens,
  since the specification lets it be left out. Standard encryption has none.
- The key data of a file can name another hash than its password part. Each is used for its own part.
- Reading is bounded: at most 10,000,000 rounds of hashing, and no allocation that the size of the
  file does not cover.

## The Object Model

| Member | Behavior |
|---|---|
| `Workbooks.Open`, `Password` | The password of the file. It does not matter for a file that is not encrypted. Excel asks when it is missing; OOTD fails with `PasswordRequired` |
| `Workbook.SaveAs`, `Password` | Omitted, the workbook keeps the password that it has. A text becomes the new password, and an empty one takes the password away. A save that fails changes nothing |
| `Workbook.Save`, `SaveCopyAs`, `Close` | The file is encrypted with the password of the workbook |
| `Workbook.Password` | Setting it gives, changes, or takes away the password at the next save, and marks the workbook as not saved. Reading it gives `********`, whether there is a password or not |
| `Workbook.HasPassword` | Whether a password is needed to open the file. Read-only |

- A password distinguishes upper and lower case and has up to 255 characters. Microsoft names a
  limit of 15 characters for `SaveAs` and none for the dialog of Excel; longer ones are accepted.
- Worksheets that are copied or moved to a new workbook leave the password behind.
- Hosts that work with bytes open them with `ExcelRuntime::open_workbook_with_password`. Every save
  of such a workbook, `save_workbook` and `save_workbook_to_writer` included, gives an encrypted
  file. A host that needs the plain package sets `Password` to an empty text first.
- `XlsxCodec` works with packages alone. It refuses an encrypted file with
  `EncryptedWorkbookUnsupported`. `office_opc::EncryptedPackage` and `office_opc::encrypt_package`
  are for programs that use the codec without the runtime.

**The password that needs no password.** Office encrypts a workbook with a password of its own,
`VelvetSweatshop`, when it must be encrypted and nobody chose a password. Excel opens such a file
without asking. So does OOTD, keeps it encrypted the same way, and reports `HasPassword` as false.

## Writing

Every encrypted save uses agile encryption with AES-256 in CBC mode, SHA-512, and 100,000 rounds,
whatever the file had before. AES-256, CBC, SHA-2, and the rounds are the
[defaults of Office 2016](https://learn.microsoft.com/en-us/deployoffice/security/cryptography-and-encryption-in-office). Keys and salts are new for each save. The
compound file has the `DataSpaces` storage that Office writes. Other streams of the source, such as
unencrypted document properties, are not kept.

## Not Covered

- The password to modify (`WriteResPassword`) and the recommendation to open read-only. These do
  not encrypt anything.
- `SetPasswordEncryptionOptions`, `PasswordEncryptionAlgorithm`, and its relatives.
- Files protected by rights management (IRM), and sensitivity labels with encryption.
- Passwords stay in the memory of the process while their workbook is open. They appear in no
  message and in no debug output.

## Assumptions

Microsoft does not document what `HasPassword` says about a file with the password of Office itself,
nor what an omitted `Password` of `SaveAs` does to a workbook that has one. A
[Microsoft example](https://devblogs.microsoft.com/scripting/?p=65093) sets `Password` to an empty
text before it saves under the same name to take the password away, which would not be necessary if
omission did so. That `Password` always reads as `********` is
[documented by O'Reilly](https://www.oreilly.com/library/view/programming-excel-with/0596007663/re1694.html).

## Evidence

Fixed files from a separate implementation in Python, for both kinds of encryption and mixed hash
algorithms, are decrypted in the unit tests, and that implementation reads what OOTD writes. All
seven encrypted workbooks of the corpus open, among them one from Excel with two hash algorithms that
LibreOffice cannot open. LibreOffice opens the seven files that OOTD saved from them with the right
password and refuses them with a wrong one, except for the two with the password of Office, which it
knows as well.
