//! `xl/metadata.xml`, the part that tells Excel which formulas are dynamic
//! arrays.
//!
//! A dynamic array is written as an array formula with `cm` on its cell, an
//! index into the part's cell metadata. Without the mark Excel 365 opens the
//! formula as a Ctrl+Shift+Enter one: fixed to the area written, in braces.

use std::borrow::Cow;

use super::chart::set_part;
use crate::model::{Attachment, Spreadsheet};
use crate::reader::xlsx::dynamic_array_marks;

const REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata";
const TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml";
const PATH: &str = "xl/metadata.xml";

/// The part as Excel 365 writes it for a book whose only cell metadata is
/// the dynamic array mark, which it then refers to as `cm="1"`.
const PART: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
    r#"<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" "#,
    r#"xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">"#,
    r#"<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" "#,
    r#"copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" "#,
    r#"clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>"#,
    r#"<futureMetadata name="XLDAPR" count="1"><bk><extLst>"#,
    r#"<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">"#,
    r#"<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>"#,
    r#"<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>"#
);

/// Makes sure the package carries a dynamic array mark when some sheet has
/// a dynamic array, and returns the `cm` that names it. A book without one
/// passes through untouched.
pub(super) fn prepare(book: Cow<'_, Spreadsheet>) -> (Cow<'_, Spreadsheet>, Option<u32>) {
    if book.sheets().iter().all(|s| s.dynamic_arrays.is_empty()) {
        return (book, None);
    }
    let carried = book
        .attachments
        .iter()
        .find(|a| a.kind.ends_with("/sheetMetadata"))
        .map(|a| a.target.clone());
    let existing = carried.as_deref().and_then(|path| {
        let part = book.parts.iter().find(|p| p.path == path)?;
        let xml = std::str::from_utf8(&part.data).ok()?;
        dynamic_array_marks(xml).first().copied()
    });
    if let Some(mark) = existing {
        return (book, Some(mark));
    }
    // A part without the mark is replaced, not extended: its other entries
    // are for `vm` on cells, which the reader does not keep, so nothing in
    // the sheets would point at them any more.
    let mut book = book.into_owned();
    let path = carried.unwrap_or_else(|| PATH.to_owned());
    set_part(&mut book, &path, Some(TYPE), PART.to_owned());
    if !book.attachments.iter().any(|a| a.target == path) {
        book.attachments.push(Attachment {
            kind: REL.to_owned(),
            target: path,
        });
    }
    (Cow::Owned(book), Some(1))
}

#[cfg(test)]
mod tests {
    use super::PART;
    use crate::reader::xlsx::dynamic_array_marks;

    #[test]
    fn the_written_part_marks_cm_one() {
        assert_eq!(dynamic_array_marks(PART), [1]);
    }
}
