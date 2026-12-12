//! Any bytes as a workbook, through format detection, then written back and
//! recalculated. The first byte picks the file name the bytes arrive under,
//! since detection falls back on the extension where the signature is silent,
//! and the password an encrypted package is opened with.

#![no_main]

use excelerate::formula::eval::recalculate;
use excelerate::progress::Options;
use libfuzzer_sys::fuzz_target;
use std::io::Cursor;

const NAMES: [Option<&str>; 9] = [
    None,
    Some("a.xlsx"),
    Some("a.xlsb"),
    Some("a.xls"),
    Some("a.csv"),
    Some("a.html"),
    Some("a.slk"),
    Some("a.xml"),
    Some("a.ods"),
];

/// Without the right password a mutated package stops at the verifier, and
/// the decryption behind it is never reached. These open the seeds: none
/// (Excel's read-only password), the msoffcrypto samples, the fixtures.
const PASSWORDS: [Option<&str>; 3] = [None, Some("Password1234_"), Some("пароль")];

fuzz_target!(|data: &[u8]| {
    let Some((&pick, bytes)) = data.split_first() else {
        return;
    };
    let name = NAMES[usize::from(pick) % NAMES.len()];
    let password = PASSWORDS[usize::from(pick) / NAMES.len() % PASSWORDS.len()];
    let options = match password {
        Some(password) => Options::default().password(password),
        None => Options::default(),
    };
    // A package may expand to far more than the fuzzer's memory limit; a
    // real caller picks the cap, and this one picks a small one.
    let Ok(mut book) = excelerate::reader::read_bytes_limited_with(bytes, name, 64 << 20, &options)
    else {
        return;
    };
    let cells: usize = book.sheets().iter().map(excelerate::model::Worksheet::len).sum();
    if cells > 20_000 {
        return;
    }
    // Two cells far apart are a sheet whose CSV is every field between them:
    // A1 and a cell at row 414938, column 14938 write six billion commas,
    // as Excel would. That is the format, not a bug, so the area is capped too.
    let area: u64 = book
        .sheets()
        .iter()
        .filter_map(excelerate::model::Worksheet::dimension)
        .map(|r| u64::from(r.width()) * u64::from(r.height()))
        .sum();
    if area > 4_000_000 {
        return;
    }
    recalculate(&mut book, None, &Options::default());
    let _ = excelerate::writer::xlsx::write_xlsx_to(&book, Cursor::new(Vec::new()));
    let _ = excelerate::writer::xls::write_xls_to(&book, Vec::new());
    let _ = excelerate::writer::csv::write_csv_to(&book, 0, Vec::new(), ',');
});
