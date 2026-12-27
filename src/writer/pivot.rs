//! Writing pivot tables and their caches: untouched ones as the bytes they
//! came in, changed or new ones from the model.
//!
//! A report written from the model is what excelize writes for a new one: the
//! fields on their axes, the values area, a placeholder for the laid-out
//! rows, and a cache without records marked `refreshOnLoad`, so the
//! application that opens the file builds the report from the source range.
//! See [`crate::model::pivot`].

use super::chart::{REL_NS, XML_DECL, part_text, relationships, rels_path, set_part};
use super::image::{free_path, set_attribute};
use super::xlsx::relative_target;
use super::xmlesc::escape;
use crate::edit::pivot::{group_labels, iso_serial, list_items};
use crate::error::{Error, Result};
use crate::model::pivot::{
    CacheField, Grouping, PivotCache, PivotField, PivotForm, PivotSort, PivotTable,
};
use crate::model::{Attachment, Spreadsheet};
use crate::shared::date::{self, Epoch};
use std::borrow::Cow;
use std::fmt::Write as _;

const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const TABLE_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";
const CACHE_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";

/// The workbook as the writer should see it, pivots applied.
///
/// # Errors
/// [`Error::Xlsx`] for a report that cannot be written: one pointing at a
/// cache the workbook does not have, or without a location.
pub(super) fn prepare(book: Cow<'_, Spreadsheet>) -> Result<Cow<'_, Spreadsheet>> {
    let dirty = book.pivot_caches.iter().any(|c| !c.is_unchanged())
        || book.sheets().iter().any(|sheet| {
            sheet.pivot_tables.iter().any(|t| !t.is_unchanged())
                || sheet
                    .attachments
                    .iter()
                    .filter(|a| a.role() == "pivotTable")
                    .any(|a| !claimed(&sheet.pivot_tables, &a.target))
        });
    if !dirty {
        return Ok(book);
    }
    for sheet in book.sheets() {
        for table in sheet.pivot_tables.iter().filter(|t| !t.is_unchanged()) {
            if !book.pivot_caches.iter().any(|c| c.id == table.cache_id) {
                return Err(Error::Xlsx(format!(
                    "pivot table {:?} reads cache {}, which the workbook does not have",
                    table.name, table.cache_id
                )));
            }
            if table.location.is_none() {
                return Err(Error::Xlsx(format!(
                    "pivot table {:?} has no location",
                    table.name
                )));
            }
        }
    }
    let mut book = list_grouped(book, |cache| !cache.is_unchanged()).into_owned();
    write_caches(&mut book);
    for index in 0..book.sheets().len() {
        write_tables(&mut book, index);
    }
    Ok(Cow::Owned(book))
}

/// The workbook with the items of every field grouped by dates or spans
/// listed: their bounds go into the file, and a report nobody refreshed has
/// none. A field whose source cannot be read stays as it is.
pub(super) fn list_grouped(
    book: Cow<'_, Spreadsheet>,
    wanted: impl Fn(&PivotCache) -> bool,
) -> Cow<'_, Spreadsheet> {
    let mut empty = Vec::new();
    for (at, cache) in book.pivot_caches.iter().enumerate() {
        if !wanted(cache) {
            continue;
        }
        let own = book
            .sheets()
            .iter()
            .position(|s| s.pivot_tables.iter().any(|t| t.cache_id == cache.id));
        for (i, field) in cache.fields.iter().enumerate() {
            let Some(grouping) = field.grouping.as_ref().filter(|g| g.discrete.is_empty()) else {
                continue;
            };
            let base = grouping
                .parent
                .and_then(|p| usize::try_from(p).ok())
                .unwrap_or(i);
            let unlisted = |f: &CacheField| f.shared_items.is_empty();
            if cache.fields.get(base).is_some_and(unlisted) {
                empty.push((at, own.unwrap_or(0), base));
            }
        }
    }
    if empty.is_empty() {
        return book;
    }
    let mut book = book.into_owned();
    for (cache, own, field) in empty {
        let _ = list_items(&mut book, cache, own, field);
    }
    Cow::Owned(book)
}

fn claimed(tables: &[PivotTable], part: &str) -> bool {
    tables
        .iter()
        .any(|t| t.origin.as_ref().is_some_and(|o| o.part == part))
}

fn write_caches(book: &mut Spreadsheet) {
    for index in 0..book.pivot_caches.len() {
        let cache = &book.pivot_caches[index];
        if cache.is_unchanged() {
            continue;
        }
        // Given an id for slicers and nothing else, the cache keeps its
        // part and its records, the id added to its `<extLst>`.
        if let (Some(read), Some(id)) = (cache.origin.as_deref(), cache.slicer_id)
            && read.slicer_id.is_none()
            && (read.id, &read.source, &read.fields, &read.definition_part)
                == (
                    cache.id,
                    &cache.source,
                    &cache.fields,
                    &cache.definition_part,
                )
            && let Some(text) =
                part_text(book, &cache.definition_part).map(|t| with_slicer_id(t, id))
        {
            let path = cache.definition_part.clone();
            set_part(book, &path, Some(CACHE_TYPE), text);
            continue;
        }
        // A source that only moved, or whose sheet was renamed, is the same
        // cache with another address: its records still hold.
        if let Some(read) = cache.origin.as_deref()
            && let Some(range) = cache.source.range
            && (
                read.id,
                &read.source.name,
                &read.fields,
                &read.definition_part,
                read.slicer_id,
            ) == (
                cache.id,
                &cache.source.name,
                &cache.fields,
                &cache.definition_part,
                cache.slicer_id,
            )
        {
            let mut attributes = vec![("ref", range.to_string())];
            if let Some(sheet) = &cache.source.sheet {
                attributes.push(("sheet", sheet.clone()));
            }
            let text = part_text(book, &cache.definition_part)
                .and_then(|t| with_attributes(t, "worksheetSource", &attributes));
            if let Some(text) = text {
                let path = cache.definition_part.clone();
                set_part(book, &path, Some(CACHE_TYPE), text);
                continue;
            }
        }
        let mut path = cache.definition_part.clone();
        if path.is_empty() {
            path = free_path(book, "xl/pivotCache/pivotCacheDefinition", "xml");
            book.attachments.push(Attachment {
                kind: format!("{REL_NS}/pivotCacheDefinition"),
                target: path.clone(),
            });
            book.pivot_caches[index].definition_part.clone_from(&path);
        } else {
            // The records went with the old definition.
            remove_with_relationships(book, &path);
        }
        let text = render_cache(&book.pivot_caches[index], book.epoch);
        set_part(book, &path, Some(CACHE_TYPE), text);
    }
}

/// Drops a part's relationship part and every part it points at, keeping the
/// part itself.
fn remove_with_relationships(book: &mut Spreadsheet, part: &str) {
    let targets: Vec<String> = relationships(book, part)
        .into_iter()
        .map(|r| r.target)
        .collect();
    let rels = rels_path(part);
    book.parts
        .retain(|p| p.path != rels && !targets.contains(&p.path));
}

fn write_tables(book: &mut Spreadsheet, index: usize) {
    let Some(sheet) = book.sheet(index) else {
        return;
    };
    let tables = sheet.pivot_tables.clone();
    let lost: Vec<String> = sheet
        .attachments
        .iter()
        .filter(|a| a.role() == "pivotTable" && !claimed(&tables, &a.target))
        .map(|a| a.target.clone())
        .collect();
    for part in &lost {
        let rels = rels_path(part);
        book.parts.retain(|p| p.path != *part && p.path != rels);
    }
    if let Some(sheet) = book.sheet_mut(index) {
        sheet.attachments.retain(|a| !lost.contains(&a.target));
    }

    for table in tables.iter().filter(|t| !t.is_unchanged()) {
        let Some(cache) = book
            .pivot_caches
            .iter()
            .find(|c| c.id == table.cache_id)
            .cloned()
        else {
            continue;
        };
        // A report that only moved keeps its part, the laid-out rows with it.
        if let Some(origin) = &table.origin
            && let Some(location) = table.location
            && {
                let mut read = (*origin.read).clone();
                read.origin.clone_from(&table.origin);
                read.location = table.location;
                read == *table
            }
            && let Some(text) = part_text(book, &origin.part)
                .and_then(|t| with_attributes(t, "location", &[("ref", location.to_string())]))
        {
            set_part(book, &origin.part, Some(TABLE_TYPE), text);
            continue;
        }
        let path = if let Some(origin) = &table.origin {
            origin.part.clone()
        } else {
            let path = free_path(book, "xl/pivotTables/pivotTable", "xml");
            if let Some(sheet) = book.sheet_mut(index) {
                sheet.attachments.push(Attachment {
                    kind: format!("{REL_NS}/pivotTable"),
                    target: path.clone(),
                });
            }
            path
        };
        set_part(
            book,
            &path,
            Some(TABLE_TYPE),
            render_table(table, &cache, book.epoch),
        );
        let base = path.rsplit_once('/').map_or("", |(dir, _)| dir);
        let rels = format!(
            concat!(
                r#"{}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
                r#"<Relationship Id="rId1" Type="{}/pivotCacheDefinition" Target="{}"/></Relationships>"#
            ),
            XML_DECL,
            REL_NS,
            escape(&relative_target(base, &cache.definition_part))
        );
        set_part(book, &rels_path(&path), None, rels);
        refresh_on_load(book, &cache.definition_part);
    }
}

/// Marks a cache to be rebuilt when the file is opened: a report written from
/// the model has no laid-out rows, and this is what makes them appear.
fn refresh_on_load(book: &mut Spreadsheet, path: &str) {
    let Some(xml) = part_text(book, path) else {
        return;
    };
    let Some(start) = xml.find("pivotCacheDefinition") else {
        return;
    };
    let Some(open) = xml[..start].rfind('<') else {
        return;
    };
    let Some(end) = xml[start..].find('>').map(|e| start + e) else {
        return;
    };
    let tag = &xml[open..end];
    if tag.contains(r#"refreshOnLoad="1""#) {
        return;
    }
    let text = format!(
        "{}{}{}",
        &xml[..open],
        set_attribute(tag, "refreshOnLoad", "1"),
        &xml[end..]
    );
    set_part(book, path, Some(CACHE_TYPE), text);
}

fn render_cache(cache: &PivotCache, epoch: Epoch) -> String {
    let fields = expand_fields(cache, epoch);
    let mut s = format!(
        concat!(
            r#"{}<pivotCacheDefinition xmlns="{}" xmlns:r="{}" saveData="0" refreshOnLoad="1" "#,
            r#"createdVersion="6" refreshedVersion="6" minRefreshableVersion="3">"#,
            r#"<cacheSource type="worksheet"><worksheetSource"#
        ),
        XML_DECL, MAIN_NS, REL_NS
    );
    if let Some(range) = cache.source.range {
        let _ = write!(s, r#" ref="{range}""#);
    }
    if let Some(sheet) = &cache.source.sheet {
        let _ = write!(s, r#" sheet="{}""#, escape(sheet));
    }
    if let Some(name) = &cache.source.name {
        let _ = write!(s, r#" name="{}""#, escape(name));
    }
    let _ = write!(
        s,
        r#"/></cacheSource><cacheFields count="{}">"#,
        fields.fields.len()
    );
    for (i, field) in fields.fields.iter().enumerate() {
        let _ = write!(s, r#"<cacheField name="{}""#, escape(&field.name));
        if let Some(format) = field.number_format {
            let _ = write!(s, r#" numFmtId="{format}""#);
        }
        if let Some(formula) = &field.formula {
            let _ = write!(s, r#" formula="{}""#, escape(formula));
        }
        // A level field, generated here or read from a file, has no column
        // in the source.
        if fields.is_level(i) {
            let _ = write!(s, r#" databaseField="0""#);
        }
        s.push('>');
        // A level field of another field's grouping has no values of its
        // own; Excel writes neither values nor a `sharedItems` for it.
        if field.grouping.as_ref().is_none_or(|g| g.parent.is_none()) {
            if field.shared_items.is_empty() {
                // What excelize writes: one blank item, no values.
                s.push_str(r#"<sharedItems containsBlank="1"><m/></sharedItems>"#);
            } else {
                s.push_str("<sharedItems");
                let blank = field.shared_items.iter().any(String::is_empty);
                let values = &fields.values[i];
                if let Some(values) = values {
                    value_flags(&mut s, values, blank, epoch);
                } else if blank {
                    s.push_str(r#" containsBlank="1""#);
                }
                let _ = write!(s, r#" count="{}">"#, field.shared_items.len());
                for (x, item) in field.shared_items.iter().enumerate() {
                    // A blank goes back as the `<m/>` it was read from.
                    if item.is_empty() {
                        s.push_str("<m");
                    } else if let Some(value) = values
                        .as_ref()
                        .and_then(|v| Some((v.dates, v.items.get(x).copied()??)))
                    {
                        let _ = match value {
                            (true, serial) => write!(s, r#"<d v="{}""#, iso(serial, epoch)),
                            (false, number) => write!(s, r#"<n v="{number}""#),
                        };
                    } else {
                        let _ = write!(s, r#"<s v="{}""#, escape(item));
                    }
                    if is_missing(field, item) {
                        s.push_str(r#" u="1""#);
                    }
                    s.push_str("/>");
                }
                s.push_str("</sharedItems>");
            }
        }
        if let Some(grouping) = &field.grouping {
            field_group(&mut s, &fields, i, (grouping, epoch));
        } else if let Some(par) = fields.par_of(i) {
            // Every part of the grouping is a level field; this one is only
            // where they take their values.
            let _ = write!(s, r#"<fieldGroup par="{par}"/>"#);
        }
        s.push_str("</cacheField>");
    }
    s.push_str("</cacheFields>");
    if let Some(id) = cache.slicer_id {
        let _ = write!(s, "<extLst>{}</extLst>", slicer_id_ext(id));
    }
    s.push_str("</pivotCacheDefinition>");
    s
}

/// A cache definition's text with `pivotCacheId` added in its `<extLst>`.
fn with_slicer_id(text: &str, id: u32) -> String {
    let ext = slicer_id_ext(id);
    let close = text.rfind("</").unwrap_or(text.len());
    match text[..close].rfind("</extLst>") {
        Some(at) => format!("{}{ext}{}", &text[..at], &text[at..]),
        None => format!("{}<extLst>{ext}</extLst>{}", &text[..close], &text[close..]),
    }
}

/// A part's text with these attributes on its first `name` element; `None`
/// when it has no such element under that name.
fn with_attributes(text: &str, name: &str, attributes: &[(&str, String)]) -> Option<String> {
    let start = text.find(&format!("<{name} "))?;
    let end = start + text[start..].find('>')?;
    let mut tag = text[start..end].to_owned();
    for (key, value) in attributes {
        tag = set_attribute(&tag, key, value);
    }
    Some(format!("{}{tag}{}", &text[..start], &text[end..]))
}

/// The `<ext>` naming a cache's id for slicers.
fn slicer_id_ext(id: u32) -> String {
    format!(
        concat!(
            r#"<ext uri="{{725AE2AE-9491-48be-B2B4-4EB974FC3084}}" "#,
            r#"xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">"#,
            r#"<x14:pivotCacheDefinition pivotCacheId="{}"/></ext>"#
        ),
        id
    )
}

/// Whether a shared item is one the source no longer has.
fn is_missing(field: &CacheField, item: &str) -> bool {
    field
        .missing_items
        .iter()
        .any(|m| m.eq_ignore_ascii_case(item))
}

/// The cache's fields as the file spells them. A date grouping with several
/// parts needs one `groupBy` per part, and a part that is not the finest
/// travels as its own cache field, the way Excel lays a grouping out: the
/// base field carries the finest part itself, one `databaseField="0"` field
/// per coarser part follows the fields of the model, coarsest first, and
/// the base points at the senior-most of them with `par`.
pub(super) struct CacheFields<'a> {
    pub(super) fields: Vec<Cow<'a, CacheField>>,
    /// Whether the field was generated for a level of another field's
    /// grouping.
    pub(super) generated: Vec<bool>,
    /// For each field of the model, the fields the file lists for it: the
    /// level fields senior first, then the field itself.
    slots: Vec<Vec<i32>>,
    /// For each field grouped by dates or spans, by itself or through its
    /// levels, its items as the numbers they are.
    pub(super) values: Vec<Option<Values>>,
    /// The `groupItems` of each field grouped that way, and what a report's
    /// items point at then in place of the shared ones.
    labels: Vec<Vec<String>>,
}

/// The items of a grouped field, a blank as `None`. Excel takes the bounds of
/// a grouping from them and repairs a file where they are text.
pub(super) struct Values {
    /// Whether the numbers are dates.
    pub(super) dates: bool,
    pub(super) items: Vec<Option<f64>>,
}

impl Values {
    /// The items as numbers, unless one of them is neither that nor blank.
    fn of(field: &CacheField, dates: bool, epoch: Epoch) -> Option<Self> {
        let items = field.shared_items.iter().map(|text| {
            if text.is_empty() {
                return Some(None);
            }
            let number = text.parse::<f64>().ok().filter(|n| n.is_finite());
            Some(Some(number.or_else(|| iso_serial(text, epoch))?))
        });
        let items = items.collect::<Option<Vec<_>>>()?;
        Some(Self { dates, items })
    }

    /// The least and the greatest item.
    fn extent(&self) -> Option<(f64, f64)> {
        self.items.iter().flatten().fold(None, |found, &n| {
            let (min, max) = found.unwrap_or((n, n));
            Some((n.min(min), n.max(max)))
        })
    }

    /// The bounds the file gives: of dates, the first day and the day after
    /// the last one.
    pub(super) fn bounds(&self) -> (f64, f64) {
        let (min, max) = self.extent().unwrap_or((1.0, 1.0));
        if self.dates {
            (min.floor(), max.floor() + 1.0)
        } else {
            (min, max)
        }
    }

    pub(super) fn whole(&self) -> bool {
        self.items.iter().flatten().all(|n| n.fract() == 0.0)
    }
}

/// A date as a cache spells it.
fn iso(serial: f64, epoch: Epoch) -> String {
    let d = date::from_serial(serial, epoch).unwrap_or(date::DateTime::date(1900, 1, 1));
    format!(
        "{:04}-{:02}-{:02}T{:02}:{:02}:{:02}",
        d.year,
        d.month,
        d.day,
        d.hour,
        d.minute,
        d.second.floor()
    )
}

/// What `<sharedItems>` says of dates or numbers.
fn value_flags(s: &mut String, values: &Values, blank: bool, epoch: Epoch) {
    // A blank among them counts as a mix, which is what the first says no to.
    if !blank {
        s.push_str(r#" containsSemiMixedTypes="0""#);
    }
    if values.dates {
        s.push_str(r#" containsNonDate="0" containsDate="1""#);
    }
    s.push_str(r#" containsString="0""#);
    if blank {
        s.push_str(r#" containsBlank="1""#);
    }
    let (min, max) = values.bounds();
    let _ = if values.dates {
        let (min, max) = (iso(min, epoch), iso(max, epoch));
        write!(s, r#" minDate="{min}" maxDate="{max}""#)
    } else {
        let whole = if values.whole() {
            r#" containsInteger="1""#
        } else {
            ""
        };
        write!(
            s,
            r#" containsNumber="1"{whole} minValue="{min}" maxValue="{max}""#
        )
    };
}

pub(super) fn expand_fields(cache: &PivotCache, epoch: Epoch) -> CacheFields<'_> {
    let mut fields: Vec<Cow<'_, CacheField>> = cache.fields.iter().map(Cow::Borrowed).collect();
    let mut slots: Vec<Vec<i32>> = (0..cache.fields.len())
        .map(|i| i32::try_from(i).map(|i| vec![i]).unwrap_or_default())
        .collect();
    let mut generated = vec![false; cache.fields.len()];
    for (i, field) in cache.fields.iter().enumerate() {
        let Some(grouping) = &field.grouping else {
            continue;
        };
        if grouping.parent.is_some() || grouping.parts.len() < 2 {
            continue;
        }
        let Ok(base) = i32::try_from(i) else {
            continue;
        };
        // Senior first, so the file gets them coarsest first and `par`
        // names the last.
        let mut parts = grouping.parts.clone();
        parts.sort();
        let mut level_fields = vec![base];
        for part in parts[..parts.len() - 1].iter().rev() {
            let Some(parent) = u32::try_from(i).ok() else {
                break;
            };
            let index = i32::try_from(fields.len()).unwrap_or(i32::MAX);
            level_fields.insert(0, index);
            // A second grouped field has a "Years2": no two fields share a
            // name.
            let mut name = part.field_name().to_owned();
            let mut n = 2;
            while fields.iter().any(|f| f.name.eq_ignore_ascii_case(&name)) {
                name = format!("{}{n}", part.field_name());
                n += 1;
            }
            fields.push(Cow::Owned(CacheField {
                name,
                number_format: Some(0),
                shared_items: Vec::new(),
                missing_items: Vec::new(),
                formula: None,
                grouping: Some(Grouping {
                    parts: vec![*part],
                    range: None,
                    parent: Some(parent),
                    discrete: Vec::new(),
                }),
            }));
            generated.push(true);
        }
        slots[i] = level_fields;
    }
    let mut out = CacheFields {
        values: fields.iter().map(|_| None).collect(),
        labels: vec![Vec::new(); fields.len()],
        fields,
        generated,
        slots,
    };
    for at in 0..out.fields.len() {
        let field = &out.fields[at];
        let Some(grouping) = field.grouping.as_ref().filter(|g| g.discrete.is_empty()) else {
            continue;
        };
        let base = grouping
            .parent
            .and_then(|p| usize::try_from(p).ok())
            .unwrap_or(at);
        let Some(source) = out.fields.get(base) else {
            continue;
        };
        let values = Values::of(source, !grouping.parts.is_empty(), epoch);
        let bounds = values.as_ref().map_or((1.0, 2.0), Values::bounds);
        out.labels[at] = group_labels(grouping, bounds, epoch);
        out.values[base] = values;
    }
    out
}

impl CacheFields<'_> {
    /// The items a report's field counts: the groups of a grouped field, the
    /// shared items of any other.
    pub(super) fn items_of(&self, at: usize) -> &[String] {
        match self.labels.get(at) {
            Some(labels) if !labels.is_empty() => labels,
            _ => self.fields.get(at).map_or(&[], |f| &f.shared_items),
        }
    }

    /// The bounds a date grouping at `at` gives its base's items.
    pub(super) fn bounds_of(&self, at: usize, grouping: &Grouping) -> (f64, f64) {
        let base = grouping
            .parent
            .and_then(|p| usize::try_from(p).ok())
            .unwrap_or(at);
        let values = self.values.get(base).and_then(Option::as_ref);
        values.map_or((1.0, 2.0), Values::bounds)
    }

    /// Which item the page filter on the model's field `field` shows, among
    /// those of the field it is written on, a grouping's senior-most level.
    pub(super) fn page_item(&self, table: &PivotTable, field: i32) -> Option<usize> {
        let model = table.fields.get(usize::try_from(field).ok()?)?;
        let wanted = model.page_item.as_deref()?;
        let written = self.slots_of(field).first().copied().unwrap_or(field);
        let items = self.items_of(usize::try_from(written).ok()?);
        item_order(Some(model), items)
            .iter()
            .position(|&x| items[x] == wanted)
    }

    /// The fields the file lists for one field of the model; an index that
    /// is not a field, such as the values field's `-2`, stands for itself.
    pub(super) fn slots_of(&self, x: i32) -> Cow<'_, [i32]> {
        match usize::try_from(x).ok().and_then(|f| self.slots.get(f)) {
            Some(slots) => Cow::Borrowed(slots.as_slice()),
            None => Cow::Owned(vec![x]),
        }
    }

    /// The senior-most level field of the grouping at `at`, when it has
    /// level fields of its own: the last of them, as Excel appends the
    /// senior ones last. A level field itself points at none.
    pub(super) fn par_of(&self, at: usize) -> Option<i32> {
        let own = u32::try_from(at).ok()?;
        let grouping = self.fields.get(at)?.grouping.as_ref();
        if grouping.is_some_and(|g| g.parent.is_some()) {
            return None;
        }
        (0..self.fields.len())
            .filter(|&j| j != at)
            .filter(|&j| self.fields[j].grouping.as_ref().and_then(|g| g.parent) == Some(own))
            .max()
            .and_then(|j| i32::try_from(j).ok())
    }

    /// Whether the field at `at` is a level of another field's grouping,
    /// generated here or read from a file: it has no column in the source
    /// and no values of its own.
    pub(super) fn is_level(&self, at: usize) -> bool {
        self.generated.get(at).copied().unwrap_or(false)
            || self
                .fields
                .get(at)
                .and_then(|f| f.grouping.as_ref())
                .is_some_and(|g| g.parent.is_some())
    }
}

/// The `<fieldGroup>` of one field: `base` names the field whose values the
/// levels come from - the field itself when the grouping rides it - and
/// `par`, on a base field, the senior-most level field of its grouping.
fn field_group(
    s: &mut String,
    fields: &CacheFields<'_>,
    at: usize,
    (grouping, epoch): (&Grouping, Epoch),
) {
    let base = grouping
        .parent
        .unwrap_or_else(|| u32::try_from(at).unwrap_or(u32::MAX));
    let par = fields.par_of(at);
    let _ = write!(s, r#"<fieldGroup base="{base}""#);
    if let Some(par) = par {
        let _ = write!(s, r#" par="{par}""#);
    }
    s.push('>');
    if let Some(range) = &grouping.range {
        let _ = write!(
            s,
            concat!(
                r#"<rangePr autoStart="0" autoEnd="0" startNum="{}" endNum="{}" "#,
                r#"groupInterval="{}"/>"#
            ),
            range.start, range.end, range.interval
        );
    } else if let Some(finest) = grouping.parts.iter().copied().max() {
        let (start, end) = fields.bounds_of(at, grouping);
        let _ = write!(
            s,
            r#"<rangePr groupBy="{}" startDate="{}" endDate="{}"/>"#,
            finest.as_str(),
            iso(start, epoch),
            iso(end, epoch)
        );
    } else if !grouping.discrete.is_empty() {
        discrete_groups(s, fields, grouping);
    }
    let labels = &fields.labels[at];
    if !labels.is_empty() {
        let _ = write!(s, r#"<groupItems count="{}">"#, labels.len());
        for label in labels {
            let _ = write!(s, r#"<s v="{}"/>"#, escape(label));
        }
        s.push_str("</groupItems>");
    }
    s.push_str("</fieldGroup>");
}

/// A grouping of chosen items: for each shared item of the base, the index
/// of its group among the `groupItems`, which list each group once, in the
/// order the base's items first reach it. An item in no group is a group
/// of its own, labelled with itself.
fn discrete_groups(s: &mut String, fields: &CacheFields<'_>, grouping: &Grouping) {
    let (index, labels) = discrete_layout(fields, grouping);
    let _ = write!(s, r#"<discretePr count="{}">"#, index.len());
    for x in index {
        let _ = write!(s, r#"<x v="{x}"/>"#);
    }
    let _ = write!(s, r#"</discretePr><groupItems count="{}">"#, labels.len());
    for label in labels {
        let _ = write!(s, r#"<s v="{}"/>"#, escape(label));
    }
    s.push_str("</groupItems>");
}

/// For each shared item of a discrete grouping's base, the index of its
/// group, and the groups' labels in the order the items first reach them.
pub(super) fn discrete_layout<'a>(
    fields: &'a CacheFields<'_>,
    grouping: &'a Grouping,
) -> (Vec<usize>, Vec<&'a str>) {
    let base = grouping
        .parent
        .and_then(|p| usize::try_from(p).ok())
        .and_then(|p| fields.fields.get(p))
        .map_or(&[][..], |f| f.shared_items.as_slice());
    let mut labels: Vec<&str> = Vec::new();
    let mut index = Vec::with_capacity(base.len());
    for item in base {
        let label = grouping
            .discrete
            .iter()
            .find(|(value, _)| value.eq_ignore_ascii_case(item))
            .map_or(item.as_str(), |(_, label)| label.as_str());
        let at = labels.iter().position(|l| *l == label).unwrap_or_else(|| {
            labels.push(label);
            labels.len() - 1
        });
        index.push(at);
    }
    (index, labels)
}

#[expect(clippy::too_many_lines, reason = "the part in schema order")]
fn render_table(table: &PivotTable, cache: &PivotCache, epoch: Epoch) -> String {
    let fields = expand_fields(cache, epoch);
    let mut s = format!(
        r#"{}<pivotTableDefinition xmlns="{}" name="{}" cacheId="{}" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" createdVersion="6""#,
        XML_DECL,
        MAIN_NS,
        escape(&table.name),
        table.cache_id
    );
    if !table.row_grand_totals {
        s.push_str(r#" rowGrandTotals="0""#);
    }
    if !table.column_grand_totals {
        s.push_str(r#" colGrandTotals="0""#);
    }
    if table.field_headers {
        s.push_str(r#" compact="0""#);
    }
    let location = table.location.map_or(String::new(), |r| r.to_string());
    let _ = write!(
        s,
        r#"><location ref="{location}" firstHeaderRow="1" firstDataRow="{}" firstDataCol="{}"/>"#,
        table.first_data_row.max(1),
        table.first_data_col.max(1)
    );
    if !table.page_fields.is_empty() {
        // The page filters, a row each in one column, as Excel lays them.
        s.truncate(s.len() - 2);
        let _ = write!(
            s,
            r#" rowPageCount="{}" colPageCount="1"/>"#,
            table.page_fields.len()
        );
    }

    render_fields(&mut s, table, &fields);

    for (list, tag, items) in [
        (&table.row_fields, "rowFields", "rowItems"),
        (&table.column_fields, "colFields", "colItems"),
    ] {
        let listed: Vec<i32> = list
            .iter()
            .flat_map(|&x| fields.slots_of(x).into_owned())
            .collect();
        if listed.is_empty() {
            continue;
        }
        let _ = write!(s, r#"<{tag} count="{}">"#, listed.len());
        for x in listed {
            let _ = write!(s, r#"<field x="{x}"/>"#);
        }
        // A placeholder for the laid-out rows, rebuilt on open.
        let _ = write!(s, r#"</{tag}><{items} count="1"><i/></{items}>"#);
    }
    if !table.page_fields.is_empty() {
        let _ = write!(s, r#"<pageFields count="{}">"#, table.page_fields.len());
        for &fld in &table.page_fields {
            // A grouped field's filter sits on its senior-most level.
            let written = fields.slots_of(fld).first().copied().unwrap_or(fld);
            let _ = write!(s, r#"<pageField fld="{written}""#);
            // The item's index is its place among the field's items, in the
            // order `render_fields` lists them.
            if let Some(at) = fields.page_item(table, fld) {
                let _ = write!(s, r#" item="{at}""#);
            }
            s.push_str(r#" hier="-1"/>"#);
        }
        s.push_str("</pageFields>");
    }
    if !table.data_fields.is_empty() {
        let _ = write!(s, r#"<dataFields count="{}">"#, table.data_fields.len());
        for data in &table.data_fields {
            s.push_str("<dataField");
            if let Some(name) = &data.name {
                let _ = write!(s, r#" name="{}""#, escape(name));
            }
            let _ = write!(
                s,
                r#" fld="{}" subtotal="{}" baseField="0" baseItem="0""#,
                data.field,
                data.subtotal.as_str()
            );
            if let Some(format) = data.number_format {
                let _ = write!(s, r#" numFmtId="{format}""#);
            }
            s.push_str("/>");
        }
        s.push_str("</dataFields>");
    }
    let style = &table.style;
    s.push_str("<pivotTableStyleInfo");
    if let Some(name) = &style.name {
        let _ = write!(s, r#" name="{}""#, escape(name));
    }
    let flag = |on: bool| if on { "1" } else { "0" };
    let _ = write!(
        s,
        r#" showRowHeaders="{}" showColHeaders="{}" showRowStripes="{}" showColStripes="{}" showLastColumn="1"/>"#,
        flag(style.show_row_headers),
        flag(style.show_column_headers),
        flag(style.show_row_stripes),
        flag(style.show_column_stripes)
    );
    if table.hide_values_row {
        s.push_str(concat!(
            r#"<extLst><ext uri="{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}" "#,
            r#"xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">"#,
            r#"<x14:pivotTableDefinition hideValuesRow="1"/></ext></extLst>"#
        ));
    }
    s.push_str("</pivotTableDefinition>");
    s
}

/// `<pivotFields>`: one per cache field as the file spells them, placed on
/// the axis the report's lists put it on.
/// The indexes of `shared` in the order the report shows them: the field's
/// own order first, then any item it does not name, in the cache's order.
pub(super) fn item_order(model: Option<&PivotField>, shared: &[String]) -> Vec<usize> {
    let mut index = std::collections::HashMap::new();
    for (x, item) in shared.iter().enumerate().rev() {
        index.insert(item.to_ascii_lowercase(), x);
    }
    let mut order: Vec<usize> = model
        .map_or(&[][..], |f| f.items.as_slice())
        .iter()
        .filter_map(|item| index.get(&item.to_ascii_lowercase()).copied())
        .collect();
    let mut seen = vec![false; shared.len()];
    order.retain(|&x| !std::mem::replace(&mut seen[x], true));
    order.extend((0..shared.len()).filter(|&x| !seen[x]));
    order
}

fn render_fields(s: &mut String, table: &PivotTable, fields: &CacheFields<'_>) {
    let count = fields.fields.len().max(table.fields.len());
    let mut axis_of: Vec<Option<&'static str>> = vec![None; count];
    for (list, axis) in [
        (&table.row_fields, "axisRow"),
        (&table.column_fields, "axisCol"),
        (&table.page_fields, "axisPage"),
    ] {
        for &x in list {
            for slot in fields.slots_of(x).iter() {
                if let Some(at) = usize::try_from(*slot).ok().filter(|&at| at < count) {
                    axis_of[at] = Some(axis);
                }
            }
        }
    }
    let _ = write!(s, r#"<pivotFields count="{count}">"#);
    for i in 0..count {
        let generated =
            i < fields.fields.len() && fields.generated.get(i).copied().unwrap_or(false);
        let field = fields.fields.get(i).cloned().unwrap_or_default();
        let model = if generated { None } else { table.fields.get(i) };
        let axis = axis_of.get(i).copied().flatten();
        s.push_str("<pivotField");
        if let Some(name) = model.and_then(|f| f.name.as_deref()) {
            let _ = write!(s, r#" name="{}""#, escape(name));
        }
        if let Some(axis) = axis {
            let _ = write!(s, r#" axis="{axis}""#);
        }
        let data = model.is_some_and(|f| f.data_field)
            || !generated
                && table
                    .data_fields
                    .iter()
                    .any(|d| usize::try_from(d.field).is_ok_and(|f| f == i));
        if data {
            s.push_str(r#" dataField="1""#);
        }
        s.push_str(if model.is_some_and(|f| f.show_all) {
            r#" showAll="1""#
        } else {
            r#" showAll="0""#
        });
        if model.is_some_and(|f| !f.default_subtotal) {
            s.push_str(r#" defaultSubtotal="0""#);
        }
        let form = model.map_or(PivotForm::Compact, |f| f.form);
        if form != PivotForm::Compact {
            s.push_str(r#" compact="0""#);
        }
        if form == PivotForm::Tabular {
            s.push_str(r#" outline="0""#);
        }
        if model.is_some_and(|f| f.subtotals_below) {
            s.push_str(r#" subtotalTop="0""#);
        }
        if let Some(sort) = model.map(|f| f.sort).filter(|&s| s != PivotSort::Manual) {
            let _ = write!(s, r#" sortType="{}""#, sort.as_str());
        }
        let listed = fields.items_of(i);
        let shared = listed.len();
        // Without `defaultSubtotal="0"` the field has a subtotal, and Excel
        // wants the item that stands for it.
        let items = shared + usize::from(model.is_none_or(|f| f.default_subtotal));
        let hidden = model.map_or(&[][..], |f| f.hidden_items.as_slice());
        // A field off the report lists its items when some are unticked, as
        // Excel writes the field a slicer filters.
        if (axis.is_some() || !hidden.is_empty()) && items > 0 {
            let _ = write!(s, r#"><items count="{items}">"#);
            for x in item_order(model, listed) {
                let item = &listed[x];
                s.push_str("<item");
                if hidden.iter().any(|h| h.eq_ignore_ascii_case(item)) {
                    s.push_str(r#" h="1""#);
                }
                if is_missing(&field, item) {
                    s.push_str(r#" m="1""#);
                }
                let _ = write!(s, r#" x="{x}"/>"#);
            }
            if items > shared {
                s.push_str(r#"<item t="default"/>"#);
            }
            s.push_str("</items></pivotField>");
        } else {
            s.push_str("/>");
        }
    }
    s.push_str("</pivotFields>");
}
