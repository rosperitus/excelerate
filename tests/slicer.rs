//! Slicers: the frames on a sheet, the caches behind them, and that a
//! rewrite keeps both pointing at the right parts.
//!
//! `chart1.xlsx` is a dashboard saved by Excel with fourteen slicers over two
//! caches, `Slicer_Month` and `Slicer_Year`, both filtering pivot tables on
//! the sheet `Control`.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use excelerate::model::Spreadsheet;
use excelerate::reader::xlsx::read_xlsx_from;
use excelerate::writer::xlsx::write_xlsx_to;
use std::collections::HashMap;
use std::io::{Cursor, Read};

fn open(name: &str) -> Spreadsheet {
    let path = format!("{}/tests/{name}", env!("CARGO_MANIFEST_DIR"));
    read_xlsx_from(Cursor::new(std::fs::read(path).unwrap())).unwrap()
}

fn write(book: &Spreadsheet) -> Vec<u8> {
    let mut bytes = Vec::new();
    write_xlsx_to(book, Cursor::new(&mut bytes)).unwrap();
    bytes
}

/// Every part of a package, as text.
fn parts(bytes: &[u8]) -> HashMap<String, String> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    (0..zip.len())
        .map(|i| {
            let mut file = zip.by_index(i).unwrap();
            let mut text = String::new();
            let _ = file.read_to_string(&mut text);
            (file.name().to_owned(), text)
        })
        .collect()
}

/// The target of relationship `id` in a `.rels` part.
fn target<'a>(rels: &'a str, id: &str) -> Option<&'a str> {
    let at = rels.find(&format!(r#"Id="{id}""#))?;
    let tag = &rels[at..at + rels[at..].find("/>")?];
    let from = tag.find(r#"Target=""#)? + 8;
    Some(&tag[from..from + tag[from..].find('"')?])
}

/// The `r:id` values in the `<extLst>` of a part.
fn extension_ids(xml: &str) -> Vec<String> {
    let ext = &xml[xml.find("<extLst").unwrap_or(xml.len())..];
    ext.match_indices(r#" r:id=""#)
        .map(|(at, k)| {
            let rest = &ext[at + k.len()..];
            rest[..rest.find('"').unwrap()].to_owned()
        })
        .collect()
}

#[test]
fn a_rewrite_keeps_the_extension_ids_on_their_parts() {
    let files = parts(&write(&open("chart1.xlsx")));
    let book_rels = &files["xl/_rels/workbook.xml.rels"];
    let caches = extension_ids(&files["xl/workbook.xml"]);
    assert_eq!(caches.len(), 2);
    for id in caches {
        let to = target(book_rels, &id).unwrap_or_default();
        assert!(to.starts_with("slicerCaches/"), "{id} points at {to}");
    }
    let mut slicers = 0;
    for (name, xml) in &files {
        let Some(file) = name.strip_prefix("xl/worksheets/") else {
            continue;
        };
        if file.contains('/') {
            continue;
        }
        let rels = &files[&format!("xl/worksheets/_rels/{file}.rels")];
        for id in extension_ids(xml) {
            let to = target(rels, &id).unwrap_or_default();
            assert!(to.starts_with("../slicers/"), "{name}: {id} points at {to}");
            slicers += 1;
        }
    }
    assert_eq!(slicers, 14);
}
