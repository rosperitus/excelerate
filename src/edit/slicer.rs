//! Slicers as Excel works them: which buttons are down, pressing them, and
//! deleting a slicer. See [`crate::model::slicer`].
//!
//! The filter is the source of truth. A pivot slicer's buttons are what the
//! first of its reports hides; a table slicer's are what the table's auto
//! filter keeps. Pressing them sets that filter, lays the reports out again
//! and records the selection in the cache, so the file says the same thing
//! in both places, as Excel's do.

use super::filter::filter_table;
use super::pivot::{PivotCaptions, refresh_pivot};
use crate::coordinate::{CellRef, Col, Row};
use crate::error::{Error, Result};
use crate::model::Spreadsheet;
use crate::model::autofilter::ColumnFilter;
use crate::model::pivot::PivotAxis;
use crate::model::slicer::{SlicerCache, SlicerSource};
use crate::reader::chart::{Node, children};

/// The buttons of the slicer cache at `cache` in
/// [`Spreadsheet::slicer_caches`]: each item's label and whether it is
/// selected, in the order the slicer shows them.
///
/// A pivot slicer's labels are the shared items of the cache field it
/// filters, and an item is selected unless the first report the cache
/// lists hides it - or, on a page filter showing one item, unless it is
/// another. With no report to be found the cache's own record answers. A
/// table slicer's labels are the distinct values of its column as shown,
/// an empty cell as `""`, each selected when the column's auto filter keeps
/// it; a criterion other than a list of values selects them all.
///
/// # Errors
/// [`Error::InvalidRange`] for a cache the book does not have, or a table
/// slicer whose table or column is gone.
pub fn slicer_items(book: &Spreadsheet, cache: usize) -> Result<Vec<(String, bool)>> {
    let found = book
        .slicer_caches
        .get(cache)
        .ok_or_else(|| bad(format!("no slicer cache {cache}")))?;
    match &found.source {
        SlicerSource::Pivot { items, .. } => {
            let labels = pivot_labels(book, found);
            let report = reports(book, found).into_iter().next();
            let field = report.and_then(|(sheet, table, field)| {
                book.sheet(sheet)?
                    .pivot_tables
                    .get(table)?
                    .fields
                    .get(field)
            });
            Ok(items
                .iter()
                .map(|item| {
                    let label = usize::try_from(item.index)
                        .ok()
                        .and_then(|i| labels.get(i))
                        .cloned()
                        .unwrap_or_default();
                    let selected = match field {
                        Some(f) => match (&f.axis, &f.page_item) {
                            (PivotAxis::Page, Some(only)) => *only == label,
                            _ => !f.hidden_items.contains(&label),
                        },
                        None => item.selected,
                    };
                    (label, selected)
                })
                .collect())
        }
        SlicerSource::Table { table, column } => {
            let (sheet, index, offset) = table_column(book, *table, *column)?;
            let labels = column_labels(book, sheet, index, offset);
            let filter = book.sheet(sheet).and_then(|ws| {
                let auto = ws.tables.get(index)?.auto_filter.as_ref()?;
                let found = auto.columns.iter().find(|c| c.col_id == offset)?;
                found.filter.clone()
            });
            Ok(labels
                .into_iter()
                .map(|label| {
                    let selected = match &filter {
                        Some(ColumnFilter::Values { blank, values, .. }) => {
                            if label.is_empty() {
                                *blank
                            } else {
                                values
                                    .iter()
                                    .any(|v| v.to_lowercase() == label.to_lowercase())
                            }
                        }
                        _ => true,
                    };
                    (label, selected)
                })
                .collect())
        }
    }
}

/// Presses the buttons of the slicer cache at `cache`: the items labelled
/// in `selected` (as [`slicer_items`] labels them) are selected and the rest
/// are not, as clicking them in Excel with Ctrl held leaves them. An empty
/// `selected` clears the filter - every item selected - as Excel's Clear
/// Filter does; a slicer cannot have none.
///
/// A pivot slicer sets the hidden items of its field in every report the
/// cache lists (a page filter showing one item turns into a multiple
/// selection) and lays each out again with [`refresh_pivot`], `captions`
/// naming the totals. A table slicer sets the table's auto filter on its
/// column, hiding the rows it rejects, as [`filter_table`] does.
///
/// # Errors
/// What [`slicer_items`] fails with, and what [`refresh_pivot`] fails with
/// for a report; that report keeps its old filter, the reports before it
/// keep the new one.
pub fn select_slicer_items(
    book: &mut Spreadsheet,
    cache: usize,
    selected: &[&str],
    captions: &PivotCaptions,
) -> Result<()> {
    let current = slicer_items(book, cache)?;
    let pick = |label: &str| selected.is_empty() || selected.contains(&label);
    let Some(found) = book.slicer_caches.get(cache).cloned() else {
        return Err(bad(format!("no slicer cache {cache}")));
    };
    match &found.source {
        SlicerSource::Pivot { .. } => {
            let hidden: Vec<String> = current
                .iter()
                .filter(|(label, _)| !pick(label))
                .map(|(label, _)| label.clone())
                .collect();
            if let Some(SlicerSource::Pivot { items, .. }) =
                book.slicer_caches.get_mut(cache).map(|c| &mut c.source)
            {
                for (item, (label, _)) in items.iter_mut().zip(&current) {
                    item.selected = pick(label);
                }
            }
            for (sheet, table, field) in reports(book, &found) {
                let Some(slot) = book
                    .sheet_mut(sheet)
                    .and_then(|ws| ws.pivot_tables.get_mut(table))
                    .and_then(|t| t.fields.get_mut(field))
                else {
                    continue;
                };
                let before = slot.clone();
                slot.page_item = None;
                slot.hidden_items.clone_from(&hidden);
                if let Err(e) = refresh_pivot(book, sheet, table, captions) {
                    if let Some(slot) = book
                        .sheet_mut(sheet)
                        .and_then(|ws| ws.pivot_tables.get_mut(table))
                        .and_then(|t| t.fields.get_mut(field))
                    {
                        *slot = before;
                    }
                    return Err(e);
                }
            }
            Ok(())
        }
        SlicerSource::Table { table, column } => {
            let (sheet, index, offset) = table_column(book, *table, *column)?;
            let all = current.iter().all(|(label, _)| pick(label));
            let filter = (!all).then(|| ColumnFilter::Values {
                blank: current.iter().any(|(l, _)| l.is_empty() && pick(l)),
                values: current
                    .iter()
                    .filter(|(l, _)| !l.is_empty() && pick(l))
                    .map(|(l, _)| l.clone())
                    .collect(),
                date_groups: Vec::new(),
            });
            let name = book
                .sheet(sheet)
                .and_then(|ws| ws.tables.get(index))
                .map(|t| t.name.clone())
                .unwrap_or_default();
            filter_table(book, &name, offset, filter)
        }
    }
}

/// Deletes the slicer at `slicer` on the sheet at `sheet`: its entry in the
/// slicers part and its frame in the drawing, the part and the sheet's link
/// to it when it was the last, and its cache - part, link and the defined
/// name Excel keeps beside it - when no slicer shows the cache any more.
/// The filter it set stays, as in Excel.
///
/// # Errors
/// [`Error::SheetIndexOutOfRange`] for a sheet the book does not have, and
/// [`Error::InvalidRange`] for a slicer the sheet does not have.
pub fn remove_slicer(book: &mut Spreadsheet, sheet: usize, slicer: usize) -> Result<()> {
    let ws = book
        .sheet_mut(sheet)
        .ok_or(Error::SheetIndexOutOfRange(sheet))?;
    if slicer >= ws.slicers.len() {
        return Err(bad(format!("sheet {} has no slicer {slicer}", ws.title())));
    }
    let gone = ws.slicers.remove(slicer);
    let drawings: Vec<String> = ws
        .attachments
        .iter()
        .filter(|a| a.role() == "drawing")
        .map(|a| a.target.clone())
        .collect();
    for path in drawings {
        edit_part(book, &path, |xml| without_frame(xml, &gone.name));
    }
    if let Some(origin) = &gone.origin {
        let part = origin.part.clone();
        let name = origin.read.name.clone();
        edit_part(book, &part, |xml| without_slicer(xml, &name));
        let still_used = book.sheets().iter().any(|s| {
            s.slicers
                .iter()
                .any(|o| o.origin.as_ref().is_some_and(|o| o.part == part))
        });
        if !still_used && let Some(ws) = book.sheet_mut(sheet) {
            ws.attachments.retain(|a| a.target != part);
            ws.extensions = ws
                .extensions
                .take()
                .and_then(|ext| without_link(&ext, &ws.extension_links, &part));
            book.parts.retain(|p| p.path != part);
        }
    }
    let shown = book
        .sheets()
        .iter()
        .flat_map(|s| &s.slicers)
        .any(|s| s.cache == gone.cache);
    if !shown && let Some(at) = book.slicer_caches.iter().position(|c| c.name == gone.cache) {
        let cache = book.slicer_caches.remove(at);
        book.defined_names
            .retain(|n| !(n.sheet.is_none() && n.name.eq_ignore_ascii_case(&cache.name)));
        if let Some(origin) = &cache.origin {
            book.attachments.retain(|a| a.target != origin.part);
            book.workbook_extensions = book
                .workbook_extensions
                .take()
                .and_then(|ext| without_link(&ext, &book.extension_links, &origin.part));
            book.parts.retain(|p| p.path != origin.part);
        }
    }
    Ok(())
}

fn bad(message: String) -> Error {
    Error::InvalidRange(message)
}

/// The reports a pivot slicer filters that the book has: sheet, index in
/// its pivot tables, and the index of the field the slicer is on.
fn reports(book: &Spreadsheet, cache: &SlicerCache) -> Vec<(usize, usize, usize)> {
    let SlicerSource::Pivot { tables, .. } = &cache.source else {
        return Vec::new();
    };
    tables
        .iter()
        .filter_map(|t| {
            let sheet = book.sheets().iter().position(|s| s.title() == t.sheet)?;
            let ws = book.sheet(sheet)?;
            let table = ws.pivot_tables.iter().position(|p| p.name == t.name)?;
            let id = ws.pivot_tables.get(table)?.cache_id;
            let fields = &book.pivot_caches.iter().find(|c| c.id == id)?.fields;
            let field = fields.iter().position(|f| f.name == cache.source_name)?;
            Some((sheet, table, field))
        })
        .collect()
}

/// The shared items of the cache field a pivot slicer is on, from the
/// first report the book has.
fn pivot_labels(book: &Spreadsheet, cache: &SlicerCache) -> Vec<String> {
    reports(book, cache)
        .into_iter()
        .find_map(|(sheet, table, field)| {
            let id = book.sheet(sheet)?.pivot_tables.get(table)?.cache_id;
            let cache = book.pivot_caches.iter().find(|c| c.id == id)?;
            Some(cache.fields.get(field)?.shared_items.clone())
        })
        .unwrap_or_default()
}

/// The sheet, the index and the column offset of a table column by the
/// ids a table slicer names them by.
fn table_column(book: &Spreadsheet, table: u32, column: u32) -> Result<(usize, usize, u32)> {
    for (sheet, ws) in book.sheets().iter().enumerate() {
        if let Some(index) = ws.tables.iter().position(|t| t.id == table) {
            let offset = ws.tables[index]
                .columns
                .iter()
                .position(|c| c.id == column)
                .and_then(|i| u32::try_from(i).ok())
                .ok_or_else(|| bad(format!("table {table} has no column {column}")))?;
            return Ok((sheet, index, offset));
        }
    }
    Err(bad(format!("no table with id {table}")))
}

/// The distinct values of a table column's body as shown, in the order
/// they first appear, an empty cell as `""` and last.
fn column_labels(book: &Spreadsheet, sheet: usize, table: usize, offset: u32) -> Vec<String> {
    let Some(ws) = book.sheet(sheet) else {
        return Vec::new();
    };
    let Some(body) = ws
        .tables
        .get(table)
        .and_then(crate::model::table::Table::body)
    else {
        return Vec::new();
    };
    let Some(col) = Col::new(body.start.col.index() + offset) else {
        return Vec::new();
    };
    let mut out: Vec<String> = Vec::new();
    let mut blank = false;
    let rows = (body.start.row.index()..=body.end.row.index()).filter_map(Row::new);
    for row in rows {
        let at = CellRef::new(col, row);
        let text = book.formatted(sheet, at);
        if text.is_empty() {
            blank = true;
        } else if !out.iter().any(|l| l.to_lowercase() == text.to_lowercase()) {
            out.push(text);
        }
    }
    if blank {
        out.push(String::new());
    }
    out
}

/// Replaces a carried part's text through `f`; a part that is not text, or
/// that `f` leaves alone, is not touched.
fn edit_part(book: &mut Spreadsheet, path: &str, f: impl Fn(&str) -> Option<String>) {
    if let Some(part) = book.parts.iter_mut().find(|p| p.path == path)
        && let Ok(text) = core::str::from_utf8(&part.data)
        && let Some(out) = f(text)
    {
        part.data = out.into_bytes();
    }
}

/// `text` without the bytes `span` covers.
fn cut(text: &str, span: core::ops::Range<usize>) -> Option<String> {
    Some(format!(
        "{}{}",
        text.get(..span.start)?,
        text.get(span.end..)?
    ))
}

/// A drawing without the object holding the frame of the slicer `name`.
fn without_frame(xml: &str, name: &str) -> Option<String> {
    let root = children(xml).into_iter().find(|n| n.name == "wsDr")?;
    let object = root.children().into_iter().find(|o| {
        o.inner.contains("/drawing/2010/slicer")
            && crate::reader::slicer::frames(&format!("<wsDr>{}</wsDr>", o.outer))
                .iter()
                .any(|(n, _)| n == name)
    })?;
    let start = root.inner_start + object.span.start;
    cut(xml, start..start + object.outer.len())
}

/// A slicers part without the slicer `name`.
fn without_slicer(xml: &str, name: &str) -> Option<String> {
    let root = children(xml).into_iter().find(|n| n.name == "slicers")?;
    let node = root
        .children()
        .into_iter()
        .find(|n| n.name == "slicer" && n.attr_text("name").as_deref() == Some(name))?;
    let start = root.inner_start + node.span.start;
    cut(xml, start..start + node.outer.len())
}

/// An `<extLst>` without the entry linking to `target`, and without its
/// `<ext>` once that held nothing else; `None` when no `<ext>` is left.
fn without_link(ext: &str, links: &[(String, String)], target: &str) -> Option<String> {
    let ids: Vec<&str> = links
        .iter()
        .filter(|(_, t)| t == target)
        .map(|(id, _)| id.as_str())
        .collect();
    let Some(root) = children(ext).into_iter().find(|n| n.name == "extLst") else {
        return Some(ext.to_owned());
    };
    let mut out = ext.to_owned();
    // Back to front, so the spans found stay right as text is cut.
    let entries = root.children();
    for entry in entries.iter().rev() {
        let base = root.inner_start + entry.inner_start;
        let mut cuts: Vec<core::ops::Range<usize>> = Vec::new();
        let lists = entry.children();
        let mut left = 0;
        for list in &lists {
            let items: Vec<Node<'_>> = list.children();
            for item in &items {
                if item.attr("id").is_some_and(|id| ids.contains(&id)) {
                    let start = base + list.inner_start + item.span.start;
                    cuts.push(start..start + item.outer.len());
                } else {
                    left += 1;
                }
            }
        }
        if cuts.is_empty() {
            continue;
        }
        let whole = root.inner_start + entry.span.start;
        if left == 0 {
            out = cut(&out, whole..whole + entry.outer.len())?;
        } else {
            for span in cuts.into_iter().rev() {
                out = cut(&out, span)?;
            }
        }
    }
    let left = children(&out)
        .into_iter()
        .find(|n| n.name == "extLst")
        .is_some_and(|r| !r.children().is_empty());
    left.then_some(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_link_leaves_its_list_and_an_empty_entry_goes() {
        let links = [("rId3".to_owned(), "xl/slicers/slicer1.xml".to_owned())];
        let ext = concat!(
            r#"<extLst><ext uri="a"><x14:slicerList><x14:slicer r:id="rId3"/>"#,
            r#"</x14:slicerList></ext><ext uri="b"><x14:other/></ext></extLst>"#
        );
        assert_eq!(
            without_link(ext, &links, "xl/slicers/slicer1.xml").as_deref(),
            Some(r#"<extLst><ext uri="b"><x14:other/></ext></extLst>"#)
        );
        let two = concat!(
            r#"<extLst><ext uri="a"><x14:slicerList><x14:slicer r:id="rId3"/>"#,
            r#"<x14:slicer r:id="rId4"/></x14:slicerList></ext></extLst>"#
        );
        assert_eq!(
            without_link(two, &links, "xl/slicers/slicer1.xml").as_deref(),
            Some(
                r#"<extLst><ext uri="a"><x14:slicerList><x14:slicer r:id="rId4"/></x14:slicerList></ext></extLst>"#
            )
        );
        let only = r#"<extLst><ext uri="a"><x14:slicerList><x14:slicer r:id="rId3"/></x14:slicerList></ext></extLst>"#;
        assert_eq!(without_link(only, &links, "xl/slicers/slicer1.xml"), None);
    }
}
