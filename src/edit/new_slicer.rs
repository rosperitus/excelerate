//! Making a slicer, as Excel's Insert Slicer does: everything a file needs
//! for Excel to open it with the slicer working. See
//! [`crate::model::slicer`].
//!
//! A slicer is spread over the package. Its cache is a part of its own,
//! linked from the workbook and listed in the workbook's `<extLst>`
//! (`x14:slicerCaches` for a pivot slicer, `x15:slicerCaches` for a table
//! one), with a defined name of the cache's spelling standing for `#N/A`. A
//! pivot slicer's cache names its pivot cache by `pivotCacheId`, which the
//! pivot cache carries in its own `<extLst>`. The slicer itself is an entry
//! in a slicers part of the sheet, linked and listed the same way
//! (`x14:slicerList`, in an `x14` or an `x15` extension), and a frame in the
//! sheet's drawing: a graphic frame naming the slicer, inside
//! `mc:AlternateContent` with a shape for applications without slicers.
//!
//! The parts are made here, the way the reader leaves those of a file: the
//! new slicer and cache come out as if read, so the writer treats them as
//! it treats any other.
//!
//! ponytail: the buttons are listed in the order of the pivot cache's
//! items, which is Excel's default ascending only where the source was
//! sorted; Excel sorts them again on open. No slicer style is added to the
//! stylesheet - the built-in default is used.

use super::pivot::list_items;
use crate::error::{Error, Result};
use crate::model::chart::{Anchor, Marker};
use crate::model::pivot::PivotAxis;
use crate::model::slicer::{
    Slicer, SlicerCache, SlicerCacheOrigin, SlicerItem, SlicerOrigin, SlicerPivot, SlicerSource,
};
use crate::model::{Attachment, DefinedName, OpaquePart, Spreadsheet};
use crate::reader::chart::{Node, children};
use std::fmt::Write as _;

const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const X15: &str = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const REL_2007: &str = "http://schemas.microsoft.com/office/2007/relationships";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DRAWING_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const DRAWINGML: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const DRAWING_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const SLICER_URI: &str = "http://schemas.microsoft.com/office/drawing/2010/slicer";
const DECL: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
/// The `<ext>` of a workbook listing its pivot slicer caches.
const BOOK_PIVOT_URI: &str = "{BBE1A952-AA13-448e-AADC-164F8A28A991}";
/// The same for table slicer caches.
const BOOK_TABLE_URI: &str = "{46BE6895-7355-4a93-B00E-2C351335B9C9}";
/// The `<ext>` of a sheet listing its pivot slicers parts.
const SHEET_PIVOT_URI: &str = "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}";
/// The same for table slicers.
const SHEET_TABLE_URI: &str = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}";
/// The `<ext>` of a slicer cache naming its table.
const TABLE_CACHE_URI: &str = "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}";
/// The height Excel gives a new slicer's buttons, in EMU.
const ROW_HEIGHT: u64 = 241_300;

/// Puts a slicer on the field `field` of the pivot table `pivot` (its
/// sheet's title and its name) onto the sheet at `sheet`, at `anchor`, as
/// Excel's Insert Slicer does, and returns its index in that sheet's
/// [`slicers`](crate::model::Worksheet::slicers). Its cache is the last of
/// [`Spreadsheet::slicer_caches`].
///
/// The field is the pivot cache field of that name, without regard to case.
/// Its items are listed from the source as a refresh lists them, so a field
/// Excel's cache keeps none for gets its buttons; a button is pressed
/// unless the report hides its item. The cache is named `Slicer_` and the
/// field's name, with `_` for what a name cannot hold and a number after a
/// name taken, the slicer by the field's name, `Year 1` after `Year`, and
/// captioned by it. A pivot cache without an id for slicers is given one.
///
/// # Errors
/// [`Error::SheetIndexOutOfRange`] for a sheet the book does not have;
/// [`Error::InvalidRange`] for a report or a field the book does not have,
/// a calculated field, or a source that cannot be read.
pub fn add_pivot_slicer(
    book: &mut Spreadsheet,
    sheet: usize,
    pivot: &SlicerPivot,
    field: &str,
    anchor: Anchor,
) -> Result<usize> {
    book.sheet(sheet)
        .ok_or(Error::SheetIndexOutOfRange(sheet))?;
    let (report_sheet, table) = book
        .sheets()
        .iter()
        .enumerate()
        .find_map(|(i, s)| {
            let at = s.pivot_tables.iter().position(|t| t.name == pivot.name);
            (s.title() == pivot.sheet).then_some((i, at?))
        })
        .ok_or_else(|| {
            bad(format!(
                "no pivot table {:?} on {:?}",
                pivot.name, pivot.sheet
            ))
        })?;
    let report = &book.sheets()[report_sheet].pivot_tables[table];
    let cache_id = report.cache_id;
    let cache_at = book
        .pivot_caches
        .iter()
        .position(|c| c.id == cache_id)
        .ok_or_else(|| bad(format!("pivot table {:?} has no cache", pivot.name)))?;
    let index = book.pivot_caches[cache_at]
        .fields
        .iter()
        .position(|f| f.name.to_lowercase() == field.to_lowercase())
        .ok_or_else(|| {
            bad(format!(
                "pivot table {:?} has no field {field:?}",
                pivot.name
            ))
        })?;
    if book.pivot_caches[cache_at].fields[index].formula.is_some() {
        return Err(bad(format!("{field:?} is a calculated field")));
    }
    list_items(book, cache_at, report_sheet, index)?;

    let used = book.pivot_caches.iter().filter_map(|c| c.slicer_id).max();
    let slicer_id = if let Some(id) = book.pivot_caches[cache_at].slicer_id {
        id
    } else {
        let id = used.map_or(1, |u| u.saturating_add(1));
        book.pivot_caches[cache_at].slicer_id = Some(id);
        id
    };
    let cache_field = &book.pivot_caches[cache_at].fields[index];
    let source_name = cache_field.name.clone();
    let model = book.sheets()[report_sheet].pivot_tables[table]
        .fields
        .get(index);
    let items: Vec<SlicerItem> = cache_field
        .shared_items
        .iter()
        .zip(0u32..)
        .map(|(label, x)| SlicerItem {
            index: x,
            selected: model.is_none_or(|f| match (&f.axis, &f.page_item) {
                (PivotAxis::Page, Some(only)) => only == label,
                _ => !f.hidden_items.iter().any(|h| h.eq_ignore_ascii_case(label)),
            }),
            no_data: cache_field
                .missing_items
                .iter()
                .any(|m| m.eq_ignore_ascii_case(label)),
        })
        .collect();
    let name = cache_name(book, &source_name);
    let tab = u32::try_from(report_sheet + 1).unwrap_or(u32::MAX);
    let mut xml = cache_head(&name, &source_name, "x");
    let _ = write!(
        xml,
        r#"<pivotTables><pivotTable tabId="{tab}" name="{}"/></pivotTables><data><tabular pivotCacheId="{slicer_id}"><items count="{}">"#,
        escape(&pivot.name),
        items.len()
    );
    for item in &items {
        let _ = write!(xml, r#"<i x="{}""#, item.index);
        if item.selected {
            xml.push_str(r#" s="1""#);
        }
        if item.no_data {
            xml.push_str(r#" nd="1""#);
        }
        xml.push_str("/>");
    }
    xml.push_str("</items></tabular></data></slicerCacheDefinition>");
    let cache = SlicerCache {
        name,
        source_name,
        source: SlicerSource::Pivot {
            tables: vec![pivot.clone()],
            items,
        },
        origin: None,
    };
    add(book, sheet, cache, xml, vec![tab], anchor, false)
}

/// Puts a slicer on the column `column` of the table `table` (both by
/// name, without regard to case) onto the sheet at `sheet`, at `anchor`,
/// and returns its index in that sheet's
/// [`slicers`](crate::model::Worksheet::slicers), as
/// [`add_pivot_slicer`] does. Its buttons are the column's values, pressed
/// as its auto filter keeps them ([`crate::edit::slicer_items`]).
///
/// # Errors
/// [`Error::SheetIndexOutOfRange`] for a sheet the book does not have;
/// [`Error::InvalidRange`] for a table or a column the book does not have.
pub fn add_table_slicer(
    book: &mut Spreadsheet,
    sheet: usize,
    table: &str,
    column: &str,
    anchor: Anchor,
) -> Result<usize> {
    book.sheet(sheet)
        .ok_or(Error::SheetIndexOutOfRange(sheet))?;
    let found = book
        .sheets()
        .iter()
        .flat_map(|s| &s.tables)
        .find(|t| t.name.eq_ignore_ascii_case(table) || t.display_name.eq_ignore_ascii_case(table))
        .ok_or_else(|| bad(format!("no table {table:?}")))?;
    let col = found
        .columns
        .iter()
        .find(|c| c.name.to_lowercase() == column.to_lowercase())
        .ok_or_else(|| bad(format!("table {table:?} has no column {column:?}")))?;
    let (table_id, column_id, source_name) = (found.id, col.id, col.name.clone());
    let name = cache_name(book, &source_name);
    let mut xml = cache_head(&name, &source_name, "x x15");
    let _ = write!(
        xml,
        concat!(
            r#"<extLst><x:ext uri="{}">"#,
            r#"<x15:tableSlicerCache tableId="{}" column="{}"/></x:ext></extLst>"#,
            "</slicerCacheDefinition>"
        ),
        TABLE_CACHE_URI, table_id, column_id
    );
    let cache = SlicerCache {
        name,
        source_name,
        source: SlicerSource::Table {
            table: table_id,
            column: column_id,
        },
        origin: None,
    };
    add(book, sheet, cache, xml, Vec::new(), anchor, true)
}

fn bad(message: String) -> Error {
    Error::InvalidRange(message)
}

/// Text for an attribute value or element content.
fn escape(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

/// The start of a slicer cache part, up to the end of its root's tag.
fn cache_head(name: &str, source: &str, ignorable: &str) -> String {
    let x15 = if ignorable.contains("x15") {
        format!(r#" xmlns:x15="{X15}""#)
    } else {
        String::new()
    };
    format!(
        concat!(
            r#"{}<slicerCacheDefinition xmlns="{}" xmlns:mc="{}" mc:Ignorable="{}" "#,
            r#"xmlns:x="{}"{} name="{}" sourceName="{}">"#
        ),
        DECL,
        X14,
        MC,
        ignorable,
        MAIN,
        x15,
        escape(name),
        escape(source)
    )
}

/// `Slicer_` and the field's name as a defined name can spell it, with a
/// number after it when the book has the name already.
fn cache_name(book: &Spreadsheet, field: &str) -> String {
    let spelled: String = field
        .chars()
        .map(|c| {
            if c.is_alphanumeric() || c == '.' {
                c
            } else {
                '_'
            }
        })
        .collect();
    let base = format!("Slicer_{spelled}");
    let taken = |n: &str| {
        book.defined_names
            .iter()
            .any(|d| d.name.eq_ignore_ascii_case(n))
            || book
                .slicer_caches
                .iter()
                .any(|c| c.name.eq_ignore_ascii_case(n))
    };
    if !taken(&base) {
        return base;
    }
    (1..=u32::MAX)
        .map(|n| format!("{base}{n}"))
        .find(|n| !taken(n))
        .unwrap_or(base)
}

/// The field's name for a slicer, `Year 1` after `Year`: a slicer's name is
/// unique in the book.
fn slicer_name(book: &Spreadsheet, field: &str) -> String {
    let taken = |n: &str| {
        book.sheets()
            .iter()
            .flat_map(|s| &s.slicers)
            .any(|s| s.name.eq_ignore_ascii_case(n))
    };
    if !taken(field) {
        return field.to_owned();
    }
    (1..=u32::MAX)
        .map(|n| format!("{field} {n}"))
        .find(|n| !taken(n))
        .unwrap_or_else(|| field.to_owned())
}

/// The cache's part, link, listing and name; the slicer's entry, link,
/// listing and frame; and the two in the model, as read.
fn add(
    book: &mut Spreadsheet,
    sheet: usize,
    mut cache: SlicerCache,
    xml: String,
    tab_ids: Vec<u32>,
    anchor: Anchor,
    table: bool,
) -> Result<usize> {
    let cache_part = free_path(book, "xl/slicerCaches/slicerCache");
    book.parts.push(OpaquePart {
        path: cache_part.clone(),
        content_type: Some("application/vnd.ms-excel.slicerCache+xml".into()),
        data: xml.into_bytes(),
    });
    book.attachments.push(Attachment {
        kind: format!("{REL_2007}/slicerCache"),
        target: cache_part.clone(),
    });
    let id = free_id(&book.extension_links);
    let (uri, list_ns) = if table {
        (BOOK_TABLE_URI, ("x15", X15))
    } else {
        (BOOK_PIVOT_URI, ("x14", X14))
    };
    book.workbook_extensions = Some(listed(
        book.workbook_extensions.as_deref(),
        uri,
        list_ns,
        "slicerCaches",
        "slicerCache",
        &id,
    ));
    book.extension_links.push((id, cache_part.clone()));
    book.defined_names.push(DefinedName {
        name: cache.name.clone(),
        sheet: None,
        formula: "#N/A".into(),
        hidden: false,
        comment: None,
    });
    cache.origin = Some(SlicerCacheOrigin {
        part: cache_part,
        read: Box::new(cache.clone()),
        tab_ids,
    });

    let name = slicer_name(book, &cache.source_name);
    let mut slicer = Slicer {
        name: name.clone(),
        cache: cache.name.clone(),
        caption: Some(cache.source_name.clone()),
        row_height: Some(ROW_HEIGHT),
        anchor: Some(anchor),
        ..Slicer::default()
    };
    let entry = format!(
        r#"<slicer name="{}" cache="{}" caption="{}" rowHeight="{ROW_HEIGHT}"/>"#,
        escape(&name),
        escape(&cache.name),
        escape(&cache.source_name)
    );
    book.slicer_caches.push(cache);
    let part = slicers_part(book, sheet, table, &entry)?;
    slicer.origin = Some(SlicerOrigin {
        part,
        read: Box::new(slicer.clone()),
    });
    frame(book, sheet, &name, anchor)?;
    let ws = book
        .sheet_mut(sheet)
        .ok_or(Error::SheetIndexOutOfRange(sheet))?;
    ws.slicers.push(slicer);
    Ok(ws.slicers.len() - 1)
}

/// The sheet's slicers part of the kind, `entry` appended to it, or a new
/// one holding it, linked and listed; its path.
fn slicers_part(book: &mut Spreadsheet, sheet: usize, table: bool, entry: &str) -> Result<String> {
    let uri = if table {
        SHEET_TABLE_URI
    } else {
        SHEET_PIVOT_URI
    };
    let ws = book
        .sheet(sheet)
        .ok_or(Error::SheetIndexOutOfRange(sheet))?;
    let existing = ws.extensions.as_deref().and_then(|ext| {
        ids_in(ext, uri).into_iter().find_map(|id| {
            let (_, target) = ws.extension_links.iter().find(|(i, _)| *i == id)?;
            let attached = ws
                .attachments
                .iter()
                .any(|a| a.target == *target && a.role() == "slicer");
            attached.then(|| target.clone())
        })
    });
    if let Some(path) = existing
        && let Some(part) = book.parts.iter_mut().find(|p| p.path == path)
        && let Ok(text) = core::str::from_utf8(&part.data)
        && let Some(close) = text.rfind("</")
    {
        let text = format!("{}{entry}{}", &text[..close], &text[close..]);
        part.data = text.into_bytes();
        return Ok(path);
    }
    let path = free_path(book, "xl/slicers/slicer");
    let xml = format!(
        r#"{DECL}<slicers xmlns="{X14}" xmlns:mc="{MC}" mc:Ignorable="x" xmlns:x="{MAIN}">{entry}</slicers>"#
    );
    book.parts.push(OpaquePart {
        path: path.clone(),
        content_type: Some("application/vnd.ms-excel.slicer+xml".into()),
        data: xml.into_bytes(),
    });
    let ws = book
        .sheet_mut(sheet)
        .ok_or(Error::SheetIndexOutOfRange(sheet))?;
    ws.attachments.push(Attachment {
        kind: format!("{REL_2007}/slicer"),
        target: path.clone(),
    });
    let id = free_id(&ws.extension_links);
    // A sheet lists both kinds in an `x14:slicerList`, in an `x14` or an
    // `x15` extension.
    ws.extensions = Some(listed(
        ws.extensions.as_deref(),
        uri,
        ("x14", X14),
        "slicerList",
        "slicer",
        &id,
    ));
    ws.extension_links.push((id, path.clone()));
    Ok(path)
}

/// The slicer's frame at the end of the sheet's first drawing, or of a new
/// one.
fn frame(book: &mut Spreadsheet, sheet: usize, name: &str, anchor: Anchor) -> Result<()> {
    let ws = book
        .sheet(sheet)
        .ok_or(Error::SheetIndexOutOfRange(sheet))?;
    let drawing = ws
        .attachments
        .iter()
        .find(|a| a.role() == "drawing")
        .map(|a| a.target.clone());
    let path = if let Some(path) = drawing {
        path
    } else {
        let path = free_path(book, "xl/drawings/drawing");
        book.parts.push(OpaquePart {
            path: path.clone(),
            content_type: Some(DRAWING_TYPE.into()),
            data: format!(
                r#"{DECL}<xdr:wsDr xmlns:xdr="{DRAWING_NS}" xmlns:a="{DRAWINGML}"></xdr:wsDr>"#
            )
            .into_bytes(),
        });
        let ws = book
            .sheet_mut(sheet)
            .ok_or(Error::SheetIndexOutOfRange(sheet))?;
        ws.attachments.push(Attachment {
            kind: format!("{REL}/drawing"),
            target: path.clone(),
        });
        path
    };
    let Some(part) = book.parts.iter_mut().find(|p| p.path == path) else {
        return Err(bad(format!("the drawing {path} is not in the book")));
    };
    let text = core::str::from_utf8(&part.data)
        .map_err(|_| bad(format!("the drawing {path} is not text")))?;
    let close = text
        .rfind("</")
        .ok_or_else(|| bad(format!("the drawing {path} has no root")))?;
    let id = max_object_id(text).saturating_add(1);
    let object = anchored(anchor, &frame_markup(id, name));
    let text = format!("{}{object}{}", &text[..close], &text[close..]);
    part.data = text.into_bytes();
    Ok(())
}

/// A slicer's frame as Excel writes it: the graphic frame for applications
/// with slicers, a shape saying so for the rest.
fn frame_markup(id: u32, name: &str) -> String {
    let name = escape(name);
    format!(
        concat!(
            r#"<mc:AlternateContent xmlns:mc="{mc}" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">"#,
            r#"<mc:Choice Requires="a14"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>"#,
            r#"<xdr:cNvPr id="{id}" name="{name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"#,
            r#"<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic>"#,
            r#"<a:graphicData uri="{uri}"><sle:slicer xmlns:sle="{uri}" name="{name}"/>"#,
            r#"</a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice>"#,
            r#"<mc:Fallback xmlns=""><xdr:sp macro="" textlink=""><xdr:nvSpPr>"#,
            r#"<xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr>"#,
            r#"</xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="2524125"/>"#,
            r#"</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill>"#,
            r#"<a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill>"#,
            r#"<a:prstClr val="green"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody>"#,
            r#"<a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r>"#,
            r#"<a:rPr lang="en-US" sz="1100"/><a:t>This shape represents a slicer. Slicers are "#,
            r#"supported in Excel 2010 or later.&#10;&#10;If the shape was modified in an earlier "#,
            r#"version of Excel, or if the workbook was saved in Excel 2003 or earlier, the slicer "#,
            r#"cannot be used.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback>"#,
            r#"</mc:AlternateContent><xdr:clientData/>"#
        ),
        mc = MC,
        uri = SLICER_URI,
        id = id,
        name = name
    )
}

/// An anchor element around `object`, declaring the namespaces its markup
/// uses, so it goes into any drawing.
fn anchored(anchor: Anchor, object: &str) -> String {
    let ns = format!(r#" xmlns:xdr="{DRAWING_NS}" xmlns:a="{DRAWINGML}""#);
    let marker = |tag: &str, m: Marker| {
        format!(
            concat!(
                "<xdr:{tag}><xdr:col>{}</xdr:col><xdr:colOff>{}</xdr:colOff>",
                "<xdr:row>{}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:{tag}>"
            ),
            m.col.index(),
            m.col_offset,
            m.row.index(),
            m.row_offset,
            tag = tag
        )
    };
    match anchor {
        Anchor::TwoCell { from, to, edit_as } => {
            let edit = edit_as.map_or(String::new(), |e| format!(r#" editAs="{}""#, e.as_str()));
            format!(
                "<xdr:twoCellAnchor{ns}{edit}>{}{}{object}</xdr:twoCellAnchor>",
                marker("from", from),
                marker("to", to)
            )
        }
        Anchor::OneCell {
            from,
            width,
            height,
        } => format!(
            r#"<xdr:oneCellAnchor{ns}>{}<xdr:ext cx="{width}" cy="{height}"/>{object}</xdr:oneCellAnchor>"#,
            marker("from", from)
        ),
        Anchor::Absolute {
            x,
            y,
            width,
            height,
        } => format!(
            r#"<xdr:absoluteAnchor{ns}><xdr:pos x="{x}" y="{y}"/><xdr:ext cx="{width}" cy="{height}"/>{object}</xdr:absoluteAnchor>"#
        ),
    }
}

/// The highest drawing object id in use.
fn max_object_id(xml: &str) -> u32 {
    xml.match_indices("cNvPr ")
        .filter_map(|(i, _)| {
            let tag = &xml[i..];
            let tag = &tag[..tag.find('>')?];
            let value = tag.split(" id=\"").nth(1)?;
            value.split('"').next()?.parse().ok()
        })
        .max()
        .unwrap_or(0)
}

/// The first `stemN.xml` the book has no part at.
fn free_path(book: &Spreadsheet, stem: &str) -> String {
    (1..=u32::MAX)
        .map(|n| format!("{stem}{n}.xml"))
        .find(|p| !book.parts.iter().any(|part| &part.path == p))
        .unwrap_or_default()
}

/// A relationship id no entry of `links` has; the writer numbers it again.
fn free_id(links: &[(String, String)]) -> String {
    (1..=u32::MAX)
        .map(|n| format!("rIdNew{n}"))
        .find(|id| !links.iter().any(|(i, _)| i == id))
        .unwrap_or_default()
}

/// The `r:id`s the `<ext>` of `uri` lists.
fn ids_in(ext: &str, uri: &str) -> Vec<String> {
    let Some(root) = children(ext).into_iter().find(|n| n.name == "extLst") else {
        return Vec::new();
    };
    let Some(entry) = root
        .children()
        .into_iter()
        .find(|e| e.attr("uri") == Some(uri))
    else {
        return Vec::new();
    };
    entry
        .children()
        .iter()
        .flat_map(Node::children)
        .filter_map(|item| item.attr_text("id"))
        .collect()
}

/// An `<extLst>` with `id` listed in the `<ext>` of `uri`: appended to its
/// list, or in a new `<ext>` (with a new `<extLst>` when there is none).
/// The list is `list` in the namespace `ns` (prefix and URI); its items are
/// `x14:` `item`s.
fn listed(
    ext: Option<&str>,
    uri: &str,
    (prefix, ns): (&str, &str),
    list: &str,
    item: &str,
    id: &str,
) -> String {
    let x14 = if prefix == "x14" {
        String::new()
    } else {
        format!(r#" xmlns:x14="{X14}""#)
    };
    let entry = format!(r#"<x14:{item}{x14} r:id="{id}"/>"#);
    if let Some(text) = ext
        && let Some(root) = children(text).into_iter().find(|n| n.name == "extLst")
    {
        let found = root
            .children()
            .into_iter()
            .find(|e| e.attr("uri") == Some(uri))
            .and_then(|e| {
                let node = e.children().into_iter().find(|n| n.name == list)?;
                let start = root.inner_start + e.inner_start + node.span.start;
                Some((start, node.outer.len(), node.tag.len() == node.outer.len()))
            });
        if let Some((start, len, empty)) = found {
            let at = if empty {
                start + len
            } else {
                // Before the list's end tag.
                start + text[start..start + len].rfind("</").unwrap_or(len)
            };
            if empty {
                // `<x14:slicerList/>`: opened, filled and closed.
                let tag = &text[start..start + len];
                let open = format!("{}>", tag.trim_end_matches("/>"));
                let close = format!("</{}>", tag[1..].split([' ', '/']).next().unwrap_or(list));
                return format!("{}{open}{entry}{close}{}", &text[..start], &text[at..]);
            }
            return format!("{}{entry}{}", &text[..at], &text[at..]);
        }
        let fresh = format!(
            r#"<ext uri="{uri}" xmlns:{prefix}="{ns}"><{prefix}:{list}>{entry}</{prefix}:{list}></ext>"#
        );
        let close = root.inner_start + root.inner.len();
        return format!("{}{fresh}{}", &text[..close], &text[close..]);
    }
    format!(
        r#"<extLst><ext uri="{uri}" xmlns:{prefix}="{ns}"><{prefix}:{list}>{entry}</{prefix}:{list}></ext></extLst>"#
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn an_entry_joins_its_list_or_a_new_ext() {
        let x14 = ("x14", X14);
        assert_eq!(
            listed(None, "{U}", x14, "slicerList", "slicer", "rIdNew1"),
            format!(
                r#"<extLst><ext uri="{{U}}" xmlns:x14="{X14}"><x14:slicerList><x14:slicer r:id="rIdNew1"/></x14:slicerList></ext></extLst>"#
            )
        );
        let one = r#"<extLst><ext uri="{U}"><x14:slicerList><x14:slicer r:id="rId3"/></x14:slicerList></ext></extLst>"#;
        assert_eq!(
            listed(Some(one), "{U}", x14, "slicerList", "slicer", "rIdNew1"),
            r#"<extLst><ext uri="{U}"><x14:slicerList><x14:slicer r:id="rId3"/><x14:slicer r:id="rIdNew1"/></x14:slicerList></ext></extLst>"#
        );
        assert_eq!(ids_in(one, "{U}"), ["rId3"]);
        let empty = r#"<extLst><ext uri="{U}"><x14:slicerList/></ext></extLst>"#;
        assert_eq!(
            listed(Some(empty), "{U}", x14, "slicerList", "slicer", "a"),
            r#"<extLst><ext uri="{U}"><x14:slicerList><x14:slicer r:id="a"/></x14:slicerList></ext></extLst>"#
        );
        let other = r#"<extLst><ext uri="{V}"><x:y/></ext></extLst>"#;
        assert_eq!(
            listed(
                Some(other),
                "{U}",
                ("x15", X15),
                "slicerCaches",
                "slicerCache",
                "a"
            ),
            format!(
                r#"<extLst><ext uri="{{V}}"><x:y/></ext><ext uri="{{U}}" xmlns:x15="{X15}"><x15:slicerCaches><x14:slicerCache xmlns:x14="{X14}" r:id="a"/></x15:slicerCaches></ext></extLst>"#
            )
        );
    }
}
