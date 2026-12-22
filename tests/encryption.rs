//! Workbooks with a password to open. The fixtures are `sample.xlsx`
//! encrypted by msoffcrypto-tool, which writes the agile encryption Excel
//! 2010 and later write: one with the password `пароль`, one with the
//! password Excel uses for a workbook encrypted only to be opened read-only.
//! `encrypted-rc4.xls` is `sample.xls` under the RC4 of Excel 97 and 2000
//! with the password `пароль`; msoffcrypto-tool decrypts it back to the
//! stream it was made from.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use excelerate::Error;
use excelerate::model::Spreadsheet;
use excelerate::progress::Options;
use excelerate::reader::detect::{read, read_bytes, read_bytes_limited_with};
use excelerate::reader::encryption::is_encrypted;

const LIMIT: u64 = 1 << 29;

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(format!("tests/fixtures/{name}")).unwrap()
}

/// What a workbook holds, sheet by sheet, cell by cell.
fn cells(book: &Spreadsheet) -> Vec<Vec<String>> {
    book.sheets()
        .iter()
        .map(|ws| {
            ws.iter()
                .map(|(at, cell)| format!("{at}={:?}", cell.value))
                .collect()
        })
        .collect()
}

#[test]
fn the_password_opens_what_was_encrypted() {
    let bytes = fixture("encrypted.xlsx");
    assert!(is_encrypted(&bytes));
    let book = read_bytes_limited_with(
        &bytes,
        Some("encrypted.xlsx"),
        LIMIT,
        &Options::new().password("пароль"),
    )
    .unwrap();
    let plain = read("tests/fixtures/sample.xlsx").unwrap();
    assert_eq!(cells(&book), cells(&plain));
}

#[test]
fn a_missing_or_wrong_password_is_said_so() {
    let bytes = fixture("encrypted.xlsx");
    assert_eq!(read_bytes(&bytes, None).unwrap_err(), Error::WrongPassword);
    let wrong = Options::new().password("Пароль");
    assert_eq!(
        read_bytes_limited_with(&bytes, None, LIMIT, &wrong).unwrap_err(),
        Error::WrongPassword
    );
    // The path reader sees a compound file, as an xls is, and still finds
    // the package inside.
    assert_eq!(
        read("tests/fixtures/encrypted.xlsx").unwrap_err(),
        Error::WrongPassword
    );
}

#[test]
fn a_workbook_encrypted_only_to_be_opened_read_only_needs_no_password() {
    let book = read("tests/fixtures/encrypted-readonly.xlsx").unwrap();
    let plain = read("tests/fixtures/sample.xlsx").unwrap();
    assert_eq!(cells(&book), cells(&plain));
}

#[test]
fn an_ordinary_xls_is_not_taken_for_encrypted() {
    assert!(!is_encrypted(&fixture("formulas.xls")));
    assert!(!is_encrypted(&fixture("sample.xlsx")));
}

/// Files from the tests of msoffcrypto-tool, beside the plain files it
/// decrypts them to. The corpus is not in git; without it these pass
/// having checked nothing.
fn msoffcrypto(name: &str) -> Option<Vec<u8>> {
    std::fs::read(format!(
        "{}/tests/corpus/foreign/msoffcrypto/{name}",
        env!("CARGO_MANIFEST_DIR")
    ))
    .ok()
}

#[test]
fn the_standard_encryption_of_excel_2007_decrypts_byte_for_byte() {
    let (Some(encrypted), Some(plain)) = (
        msoffcrypto("ecma376standard_password.docx"),
        msoffcrypto("ecma376standard_password_plain.docx"),
    ) else {
        return;
    };
    let ours = excelerate::reader::encryption::decrypt(&encrypted, "Password1234_").unwrap();
    assert_eq!(ours, plain);
    assert!(matches!(
        excelerate::reader::encryption::decrypt(&encrypted, "wrong"),
        Err(Error::WrongPassword)
    ));
}

#[test]
fn an_xls_encrypted_with_rc4_cryptoapi_reads_as_its_plain_copy() {
    let (Some(encrypted), Some(plain)) = (
        msoffcrypto("rc4cryptoapi_password.xls"),
        msoffcrypto("rc4cryptoapi_password_plain.xls"),
    ) else {
        return;
    };
    let options = Options::default().password("Password1234_");
    let ours = read_bytes_limited_with(&encrypted, Some("a.xls"), u64::MAX, &options).unwrap();
    let theirs = read_bytes(&plain, Some("a.xls")).unwrap();
    assert_ne!(cells(&theirs).concat().len(), 0);
    assert_eq!(cells(&ours), cells(&theirs));
    let wrong = Options::default().password("wrong");
    assert!(matches!(
        read_bytes_limited_with(&encrypted, Some("a.xls"), u64::MAX, &wrong),
        Err(Error::WrongPassword)
    ));
    // Without a password it is not the read-only one either.
    assert!(matches!(
        read_bytes(&encrypted, Some("a.xls")),
        Err(Error::WrongPassword)
    ));
}

#[test]
fn an_xls_encrypted_with_the_rc4_of_excel_97_reads_as_its_plain_copy() {
    let encrypted = fixture("encrypted-rc4.xls");
    let options = Options::default().password("пароль");
    let ours = read_bytes_limited_with(&encrypted, Some("a.xls"), LIMIT, &options).unwrap();
    let theirs = read_bytes(&fixture("sample.xls"), Some("a.xls")).unwrap();
    assert_ne!(cells(&theirs).concat().len(), 0);
    assert_eq!(cells(&ours), cells(&theirs));
    let wrong = Options::default().password("парол");
    assert!(matches!(
        read_bytes_limited_with(&encrypted, Some("a.xls"), LIMIT, &wrong),
        Err(Error::WrongPassword)
    ));
    assert!(matches!(
        read_bytes(&encrypted, Some("a.xls")),
        Err(Error::WrongPassword)
    ));
}

/// An empty workbook Excel encrypted with RC4 only to be opened read-only
/// (calamine's `issue_385.xls`): it opens without a password, and its
/// stream decrypts byte for byte as msoffcrypto-tool decrypts it.
#[test]
fn an_excel_97_workbook_encrypted_only_to_be_opened_read_only_opens() {
    let Ok(encrypted) = std::fs::read(format!(
        "{}/tests/corpus/foreign/issue_385.xls",
        env!("CARGO_MANIFEST_DIR")
    )) else {
        return;
    };
    let book = read_bytes(&encrypted, Some("a.xls")).unwrap();
    let titles: Vec<_> = book.sheets().iter().map(|s| s.title().to_owned()).collect();
    assert_eq!(titles, ["Sheet1"]);
    assert_eq!(cells(&book), [Vec::<String>::new()]);
}

#[test]
fn the_xor_obfuscation_is_refused_rather_than_misread() {
    let Some(encrypted) = msoffcrypto("xor_password_123456789012345.xls") else {
        return;
    };
    let options = Options::default().password("123456789012345");
    assert!(matches!(
        read_bytes_limited_with(&encrypted, Some("a.xls"), u64::MAX, &options),
        Err(Error::Encrypted(_))
    ));
}

#[test]
fn a_workbook_saved_with_a_password_opens_only_with_it() {
    let book = read_bytes(&fixture("sample.xlsx"), None).unwrap();
    let mut zip = std::io::Cursor::new(Vec::new());
    excelerate::writer::xlsx::write_xlsx_to(&book, &mut zip).unwrap();
    let locked = excelerate::writer::encryption::encrypt(zip.get_ref(), "пароль").unwrap();
    assert!(is_encrypted(&locked));
    assert!(matches!(
        read_bytes(&locked, None),
        Err(Error::WrongPassword)
    ));
    let options = Options::default().password("пароль");
    let back = read_bytes_limited_with(&locked, None, u64::MAX, &options).unwrap();
    assert_eq!(cells(&back), cells(&book));
    // Two saves of the same book differ: the salts and the key are random.
    let again = excelerate::writer::encryption::encrypt(zip.get_ref(), "пароль").unwrap();
    assert_ne!(again, locked);
}
