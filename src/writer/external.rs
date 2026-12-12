//! Links to other workbooks, written from the model when the book did not
//! bring their parts.
//!
//! A workbook read from xlsx carries its `externalLink` parts byte for byte,
//! and they say what the model says. One read from xls (or built by hand)
//! has only the model, so each link becomes the part Excel writes: the
//! linked book's path as an external relationship, its sheet names, and the
//! values it last held, which formulas such as `[1]Sheet1!A1` read.

use std::borrow::Cow;
use std::fmt::Write as _;

use super::xlsx::number;
use super::xmlesc::escape;
use crate::coordinate::CellRef;
use crate::model::{Attachment, CellValue, ExternalBook, OpaquePart, Spreadsheet};

const LINK_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink";
const PATH_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";
const LINK_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";

/// Adds a part per link when the book holds links and no parts for them;
/// otherwise the book passes through without a copy.
pub(super) fn prepare(book: Cow<'_, Spreadsheet>) -> Cow<'_, Spreadsheet> {
    let carried = book.attachments.iter().any(|a| a.role() == "externalLink");
    if book.external.is_empty() || carried {
        return book;
    }
    let mut book = book.into_owned();
    for (i, link) in book.external.clone().iter().enumerate() {
        let path = format!("xl/externalLinks/externalLink{}.xml", i + 1);
        if let Some(target) = &link.path {
            book.parts.push(OpaquePart {
                path: format!("xl/externalLinks/_rels/externalLink{}.xml.rels", i + 1),
                content_type: None,
                data: rels_xml(target).into_bytes(),
            });
        }
        book.parts.push(OpaquePart {
            path: path.clone(),
            content_type: Some(LINK_TYPE.to_owned()),
            data: link_xml(link).into_bytes(),
        });
        book.attachments.push(Attachment {
            kind: LINK_REL.to_owned(),
            target: path,
        });
    }
    Cow::Owned(book)
}

fn rels_xml(target: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{PATH_REL}" Target="{}" TargetMode="External"/></Relationships>"#,
        escape(target)
    )
}

/// The part: sheet names, then the cached cells of each sheet by its
/// position among them.
fn link_xml(link: &ExternalBook) -> String {
    let mut s = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook"#,
    );
    if link.path.is_some() {
        s.push_str(r#" r:id="rId1""#);
    }
    s.push('>');
    if !link.sheets.is_empty() {
        s.push_str("<sheetNames>");
        for sheet in &link.sheets {
            let _ = write!(s, r#"<sheetName val="{}"/>"#, escape(&sheet.name));
        }
        s.push_str("</sheetNames><sheetDataSet>");
        for (id, sheet) in link.sheets.iter().enumerate() {
            let _ = write!(s, r#"<sheetData sheetId="{id}">"#);
            let mut row = None;
            for (&(r, c), value) in &sheet.cells {
                let Some(cell) = cell_xml(CellRef::new(c, r), value) else {
                    continue;
                };
                if row != Some(r) {
                    if row.is_some() {
                        s.push_str("</row>");
                    }
                    let _ = write!(s, r#"<row r="{}">"#, r.one_based());
                    row = Some(r);
                }
                s.push_str(&cell);
            }
            if row.is_some() {
                s.push_str("</row>");
            }
            s.push_str("</sheetData>");
        }
        s.push_str("</sheetDataSet>");
    }
    s.push_str("</externalBook></externalLink>");
    s
}

fn cell_xml(at: CellRef, value: &CellValue) -> Option<String> {
    let (kind, text) = match value {
        CellValue::Number(n) => ("", number(*n)),
        CellValue::Bool(b) => (r#" t="b""#, if *b { "1" } else { "0" }.to_owned()),
        CellValue::Error(e) => (r#" t="e""#, e.to_string()),
        other => (r#" t="str""#, escape(&other.plain_text()?)),
    };
    Some(format!(r#"<cell r="{at}"{kind}><v>{text}</v></cell>"#))
}
