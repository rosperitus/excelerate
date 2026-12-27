//! Pivot tables in xlsb: the cache definition and the report, read from
//! their binary parts into the same model the xlsx reader fills.
//!
//! A cache field's grouping reads as the xlsx reader reads `<fieldGroup>`:
//! a date part or spans from `BrtBeginPCDFGRange`, chosen items from the
//! group indexes and the groups' labels, which the report's items count.
//!
//! ponytail: a calculated field's formula is not read, nor written: its
//! tokens name cache fields in a way no file at hand shows. Records of the
//! cache are not read either: the model has no place for them.

use super::{f64_at, part, records, rfx, u16_at, u32_at, wide_string};
use crate::model::pivot::{
    CacheField, CacheSource, DataField, DatePart, Grouping, PivotAxis, PivotCache, PivotField,
    PivotForm, PivotSort, PivotStyleInfo, PivotTable, RangeGroup, Subtotal,
};
use crate::reader::xlsx::{ReadPivot, Relationship, discrete_groupings, lone_blanks, resolve};
use std::collections::HashMap;
use std::io::{Read, Seek};

/// A cache as read, beside its items as the reports count them.
type Cache = (PivotCache, Vec<Vec<Option<String>>>);

/// The caches `workbook.bin` declares, by id and relationship, in its order.
/// One whose part is missing is left out, and so are the reports on it.
pub(super) fn caches<R: Read + Seek>(
    zip: &mut zip::ZipArchive<R>,
    declared: &[(u32, String)],
    rels: &HashMap<String, Relationship>,
    base: &str,
) -> Vec<Cache> {
    let mut out = Vec::new();
    for (id, rel_id) in declared {
        if let Some(rel) = rels.get(rel_id).filter(|r| !r.external)
            && let Ok(data) = part(zip, &resolve(base, &rel.target))
        {
            let (mut cache, raw) = cache_part(&data);
            cache.id = *id;
            out.push((cache, raw));
        }
    }
    out
}

/// A sheet's reports, by name. They carry no origin and no part travels
/// with them: writing lays them out from the model, in either format.
pub(super) fn reports<R: Read + Seek>(
    zip: &mut zip::ZipArchive<R>,
    links: &HashMap<String, Relationship>,
    folder: &str,
    caches: &[Cache],
) -> Vec<PivotTable> {
    let mut out: Vec<PivotTable> = links
        .values()
        .filter(|r| !r.external && r.kind.ends_with("/pivotTable"))
        .filter_map(|r| part(zip, &resolve(folder, &r.target)).ok())
        .map(|data| table_part(&data).resolve(caches))
        .filter(|t| caches.iter().any(|(c, _)| c.id == t.cache_id))
        .collect();
    out.sort_by(|a, b| a.name.cmp(&b.name));
    out
}

mod id {
    pub const BEGIN_PCD_FIELD: u16 = 183;
    pub const BEGIN_PCD_SRANGE: u16 = 187;
    pub const BEGIN_PCD_FATBL: u16 = 189;
    pub const END_PCD_FATBL: u16 = 190;
    pub const PCDI_MISSING: u16 = 20;
    pub const PCDI_NUMBER: u16 = 21;
    pub const PCDI_BOOLEAN: u16 = 22;
    pub const PCDI_ERROR: u16 = 23;
    pub const PCDI_STRING: u16 = 24;
    pub const PCDI_DATETIME: u16 = 25;
    pub const PCDI_INDEX: u16 = 26;
    pub const BEGIN_PCDI_RUN: u16 = 191;
    pub const BEGIN_PCD_FGROUP: u16 = 219;
    pub const BEGIN_PCD_FG_ITEMS: u16 = 221;
    pub const END_PCD_FG_ITEMS: u16 = 222;
    pub const BEGIN_PCD_FG_RANGE: u16 = 223;
    pub const BEGIN_PCD_FG_DISCRETE: u16 = 225;
    pub const END_PCD_FG_DISCRETE: u16 = 226;
    pub const BEGIN_SX_VIEW: u16 = 280;
    pub const BEGIN_SX_VI: u16 = 282;
    pub const BEGIN_SX_VD: u16 = 285;
    pub const BEGIN_SX_PI: u16 = 289;
    pub const BEGIN_SX_DI: u16 = 293;
    pub const BEGIN_ISXVD_RWS: u16 = 309;
    pub const BEGIN_ISXVD_COLS: u16 = 311;
    pub const BEGIN_SX_LOCATION: u16 = 314;
    pub const TABLE_STYLE_CLIENT: u16 = 513;
}

/// The aggregate functions by the number `BrtBeginSXDI` gives them.
const SUBTOTALS: [Subtotal; 11] = [
    Subtotal::Sum,
    Subtotal::Count,
    Subtotal::Average,
    Subtotal::Max,
    Subtotal::Min,
    Subtotal::Product,
    Subtotal::CountNums,
    Subtotal::StdDev,
    Subtotal::StdDevP,
    Subtotal::Var,
    Subtotal::VarP,
];

/// A cache definition part: the source and the fields, and beside them each
/// field's items as the report's indexes count them, a blank as `None`.
/// The id is the workbook's, filled in by the caller.
#[expect(clippy::too_many_lines, reason = "one arm per record")]
fn cache_part(data: &[u8]) -> Cache {
    let mut cache = PivotCache::default();
    let mut raw: Vec<Vec<Option<String>>> = Vec::new();
    // Items count only inside a field's table of items: a grouping lists
    // its own after it, and those are what the report's indexes count.
    let mut in_items = false;
    let mut in_group = false;
    // The base of the grouping being read, and per field grouped by chosen
    // items, its base and the group of each of the base's items.
    let mut group_base = None;
    let mut in_discrete = false;
    let mut discrete: Vec<(usize, usize, Vec<usize>)> = Vec::new();
    for (record, body) in records(data) {
        match record {
            id::BEGIN_PCD_SRANGE => cache.source = source(body).unwrap_or_default(),
            id::BEGIN_PCD_FIELD => {
                group_base = None;
                raw.push(Vec::new());
                cache.fields.push(CacheField {
                    name: wide_string(body, 20).map(|(n, _)| n).unwrap_or_default(),
                    number_format: u32_at(body, 2),
                    shared_items: Vec::new(),
                    missing_items: Vec::new(),
                    formula: None,
                    grouping: None,
                });
            }
            id::BEGIN_PCD_FATBL => in_items = true,
            id::END_PCD_FATBL => in_items = false,
            id::BEGIN_PCD_FGROUP => {
                group_base = u32_at(body, 4).and_then(|b| usize::try_from(b).ok());
            }
            id::BEGIN_PCD_FG_RANGE => {
                let own = cache.fields.len().saturating_sub(1);
                if let Some(field) = cache.fields.last_mut() {
                    field.grouping = range_group(body, group_base, own);
                }
            }
            id::BEGIN_PCD_FG_DISCRETE => {
                in_discrete = true;
                if let (Some(base), Some(own)) = (group_base, cache.fields.len().checked_sub(1)) {
                    discrete.push((own, base, Vec::new()));
                }
            }
            id::END_PCD_FG_DISCRETE => in_discrete = false,
            id::PCDI_INDEX if in_discrete => {
                if let (Some((_, _, groups)), Some(x)) = (
                    discrete.last_mut(),
                    u32_at(body, 0).and_then(|x| usize::try_from(x).ok()),
                ) {
                    groups.push(x);
                }
            }
            id::BEGIN_PCD_FG_ITEMS => {
                in_group = true;
                if let Some(list) = raw.last_mut() {
                    list.clear();
                }
            }
            id::END_PCD_FG_ITEMS => in_group = false,
            id::PCDI_MISSING
            | id::PCDI_NUMBER
            | id::PCDI_BOOLEAN
            | id::PCDI_ERROR
            | id::PCDI_STRING
            | id::PCDI_DATETIME
                if in_group =>
            {
                if let Some(list) = raw.last_mut() {
                    list.push(item(record, body));
                }
            }
            id::PCDI_MISSING
            | id::PCDI_NUMBER
            | id::PCDI_BOOLEAN
            | id::PCDI_ERROR
            | id::PCDI_STRING
            | id::PCDI_DATETIME
                if in_items =>
            {
                // A blank is an empty item: indexes into the list count it.
                let value =
                    item(record, body).or_else(|| (record == id::PCDI_MISSING).then(String::new));
                if let (Some(field), Some(value)) = (cache.fields.last_mut(), &value) {
                    field.shared_items.push(value.clone());
                }
                if let Some(list) = raw.last_mut() {
                    list.push(value);
                }
            }
            // Items of one type in a row, which is how Excel writes them.
            id::BEGIN_PCDI_RUN if in_group || in_items => {
                for value in run(body) {
                    if let (Some(field), Some(value), false) =
                        (cache.fields.last_mut(), &value, in_group)
                    {
                        field.shared_items.push(value.clone());
                    }
                    if let Some(list) = raw.last_mut() {
                        list.push(value);
                    }
                }
            }
            _ => {}
        }
    }
    lone_blanks(&mut cache, &mut raw);
    discrete_groupings(&mut cache, &raw, discrete);
    (cache, raw)
}

/// The grouping a `BrtBeginPCDFGRange` spells, as `range_group` of the xlsx
/// reader reads `<rangePr>`: a part of a date by `iByType` (4 days, 5
/// months, 6 quarters, 7 years), or spans of numbers (0). Seconds, minutes
/// and hours, and days in steps above one, read as no grouping.
fn range_group(body: &[u8], base: Option<usize>, own: usize) -> Option<Grouping> {
    let parent = base
        .filter(|&b| b != own)
        .and_then(|b| u32::try_from(b).ok());
    let (start, end, interval) = (f64_at(body, 2)?, f64_at(body, 10)?, f64_at(body, 18)?);
    let part = |p| {
        Some(Grouping {
            parts: vec![p],
            range: None,
            parent,
            discrete: Vec::new(),
        })
    };
    match body.first()? {
        4 if (interval - 1.0).abs() < f64::EPSILON => part(DatePart::Days),
        5 => part(DatePart::Months),
        6 => part(DatePart::Quarters),
        7 => part(DatePart::Years),
        0 => (interval.is_finite()
            && interval > 0.0
            && start.is_finite()
            && end.is_finite()
            && start <= end)
            .then_some(Grouping {
                parts: Vec::new(),
                range: Some(RangeGroup {
                    start,
                    end,
                    interval,
                }),
                parent,
                discrete: Vec::new(),
            }),
        _ => None,
    }
}

/// A `BrtBeginPCDSRange`: a range on a sheet, or a defined name.
fn source(body: &[u8]) -> Option<CacheSource> {
    let named = body.first()? & 0x01 != 0;
    let flags = *body.get(2)?;
    // A source in another workbook names it by a relationship; that source
    // is not modelled.
    if flags & 0x01 != 0 {
        return None;
    }
    let mut at = 3;
    let mut out = CacheSource::default();
    if flags & 0x02 != 0 {
        let (sheet, end) = wide_string(body, at)?;
        out.sheet = Some(sheet);
        at = end;
    }
    if named {
        out.name = Some(wide_string(body, at)?.0);
    } else {
        out.range = rfx(body, at);
    }
    Some(out)
}

/// The items of a `BrtBeginPCDIRun`: their type, their number, and the values
/// one after another. A type no file at hand shows ends the list.
fn run(body: &[u8]) -> Vec<Option<String>> {
    let (Some(kind), Some(count)) = (u16_at(body, 0), u32_at(body, 2)) else {
        return Vec::new();
    };
    let mut at = 6;
    let mut out = Vec::new();
    for _ in 0..count {
        let Some(rest) = body.get(at..).filter(|r| !r.is_empty()) else {
            break;
        };
        let (record, size) = match kind {
            0x01 => (id::PCDI_NUMBER, 8),
            0x02 => match wide_string(rest, 0) {
                Some((_, end)) => (id::PCDI_STRING, end),
                None => break,
            },
            0x20 => (id::PCDI_DATETIME, 8),
            _ => break,
        };
        out.push(item(record, rest));
        at += size;
    }
    out
}

/// A shared item as the xlsx file spells its `v`: text, a number, `1` or
/// `0`, a date as `YYYY-MM-DDTHH:MM:SS`; a blank and an error have none.
fn item(record: u16, body: &[u8]) -> Option<String> {
    match record {
        id::PCDI_STRING => wide_string(body, 0).map(|(t, _)| t),
        id::PCDI_NUMBER => f64_at(body, 0).map(|n| n.to_string()),
        id::PCDI_BOOLEAN => body.first().map(|&b| u8::from(b != 0).to_string()),
        id::PCDI_DATETIME => {
            let (year, month) = (u16_at(body, 0)?, u16_at(body, 2)?);
            let [day, hour, minute, second] = body.get(4..8)?.try_into().ok()?;
            Some(format!(
                "{year:04}-{month:02}-{day:02}T{hour:02}:{minute:02}:{second:02}"
            ))
        }
        _ => None,
    }
}

/// A report part: its shape, with the items by index for the caller to put
/// into words against the cache.
fn table_part(data: &[u8]) -> ReadPivot {
    let mut table = PivotTable::default();
    let mut items: Vec<Vec<(Option<usize>, bool, bool)>> = Vec::new();
    let mut pages = Vec::new();
    for (record, body) in records(data) {
        match record {
            id::BEGIN_SX_VIEW => view(&mut table, body),
            id::BEGIN_SX_LOCATION => {
                table.location = rfx(body, 0);
                if let Some(location) = table.location {
                    let offset = |at, from: u32| u32_at(body, at).map(|v| v.saturating_sub(from));
                    table.first_data_row = offset(20, location.start.row.index()).unwrap_or(1);
                    table.first_data_col = offset(24, location.start.col.index()).unwrap_or(1);
                }
            }
            id::BEGIN_SX_VD => {
                items.push(Vec::new());
                table.fields.push(field(body));
            }
            // A field's items: a data item points at a cache item, the rest
            // are subtotals.
            id::BEGIN_SX_VI => {
                if let (Some(list), Some(&kind), Some(flags), Some(cache)) = (
                    items.last_mut(),
                    body.first(),
                    u16_at(body, 1),
                    u32_at(body, 3),
                ) {
                    let x = (kind == 0).then(|| usize::try_from(cache).ok()).flatten();
                    list.push((x, flags & 1 != 0, flags & 8 != 0));
                }
            }
            id::BEGIN_ISXVD_RWS => table.row_fields = indexes(body),
            id::BEGIN_ISXVD_COLS => table.column_fields = indexes(body),
            id::BEGIN_SX_PI => page(&mut table, &mut pages, body),
            id::BEGIN_SX_DI => table.data_fields.push(data_field(body)),
            id::TABLE_STYLE_CLIENT => {
                let flags = u16_at(body, 0).unwrap_or(0);
                table.style = PivotStyleInfo {
                    name: wide_string(body, 2).map(|(n, _)| n),
                    show_row_headers: flags & 0x10 != 0,
                    show_column_headers: flags & 0x20 != 0,
                    show_row_stripes: flags & 0x04 != 0,
                    show_column_stripes: flags & 0x08 != 0,
                };
            }
            _ => {}
        }
    }
    ReadPivot {
        table,
        items,
        pages,
    }
}

/// A `BrtBeginSXView`: the grand totals, the compact layout, the cache and
/// the name.
fn view(table: &mut PivotTable, body: &[u8]) {
    let grand = u32_at(body, 4).unwrap_or(0);
    table.row_grand_totals = grand & (1 << 13) != 0;
    table.column_grand_totals = grand & (1 << 14) != 0;
    table.field_headers = u32_at(body, 8).is_some_and(|layout| layout & 1 == 0);
    table.cache_id = u32_at(body, 28).unwrap_or(0);
    table.name = wide_string(body, 32).map(|(n, _)| n).unwrap_or_default();
}

/// A `BrtBeginSXPI`: a page filter's field and, unless it shows every
/// item, the one it shows.
fn page(table: &mut PivotTable, pages: &mut Vec<(usize, usize)>, body: &[u8]) {
    let (Some(field), Some(item)) = (u32_at(body, 0), u32_at(body, 4)) else {
        return;
    };
    #[expect(clippy::cast_possible_wrap, reason = "the field is a signed index")]
    table.page_fields.push(field as i32);
    if item < 0x0010_0000
        && let (Ok(field), Ok(item)) = (usize::try_from(field), usize::try_from(item))
    {
        pages.push((field, item));
    }
}

/// A `BrtBeginSXDI`: the field summarised, how, its format and its name.
fn data_field(body: &[u8]) -> DataField {
    let name = (body.get(24) == Some(&1))
        .then(|| wide_string(body, 25).map(|(n, _)| n))
        .flatten();
    DataField {
        name,
        field: u32_at(body, 0).unwrap_or(0),
        subtotal: u32_at(body, 4)
            .and_then(|i| SUBTOTALS.get(usize::try_from(i).ok()?).copied())
            .unwrap_or_default(),
        // Zero is General, which is what no format means.
        number_format: u32_at(body, 20).filter(|&f| f != 0),
    }
}

/// A `BrtBeginSXVD`: where the field sits and how it is laid out.
fn field(body: &[u8]) -> PivotField {
    let flags = u32_at(body, 0).unwrap_or(0);
    let more = u32_at(body, 8).unwrap_or(0);
    let on = |bit: u32| flags & (1 << bit) != 0;
    let axis = if on(0) {
        PivotAxis::Row
    } else if on(1) {
        PivotAxis::Column
    } else if on(2) {
        PivotAxis::Page
    } else {
        PivotAxis::Unused
    };
    PivotField {
        axis,
        data_field: on(3),
        default_subtotal: on(8),
        show_all: more & (1 << 5) != 0,
        page_item: None,
        hidden_items: Vec::new(),
        form: if more & (1 << 6) == 0 {
            PivotForm::Tabular
        } else if on(28) {
            PivotForm::Compact
        } else {
            PivotForm::Outline
        },
        subtotals_below: more & (1 << 8) == 0,
        // `irstName` follows `citmAutoShow` and `isxdiAutoShow` when
        // `fDisplayName` is set.
        name: on(29)
            .then(|| wide_string(body, 20).map(|(n, _)| n))
            .flatten(),
        // `fAutoSort`, and `fAscendSort` for its direction. The items'
        // order comes with the hidden ones.
        sort: match (more & (1 << 12) != 0, more & (1 << 13) != 0) {
            (false, _) => PivotSort::Manual,
            (true, true) => PivotSort::Ascending,
            (true, false) => PivotSort::Descending,
        },
        ..PivotField::default()
    }
}

/// A count and that many signed field indexes; `-2` is the values field.
fn indexes(body: &[u8]) -> Vec<i32> {
    let count = u32_at(body, 0).map_or(0, |c| usize::try_from(c).unwrap_or(0));
    body.get(4..)
        .unwrap_or_default()
        .as_chunks::<4>()
        .0
        .iter()
        .take(count)
        .map(|b| i32::from_le_bytes(*b))
        .collect()
}

#[cfg(test)]
mod tests {
    use super::run;

    /// The runs of a cache Excel 2024 wrote: two dates, then two texts.
    #[test]
    fn a_run_lists_items_of_one_type() {
        let dates = [
            0x20, 0, 2, 0, 0, 0, 0xE8, 7, 1, 0, 15, 0, 0, 0, 0xE8, 7, 4, 0, 2, 0, 0, 0,
        ];
        let read: Vec<_> = run(&dates).into_iter().flatten().collect();
        assert_eq!(read, ["2024-01-15T00:00:00", "2024-04-02T00:00:00"]);
        let texts = [
            2, 0, 2, 0, 0, 0, 1, 0, 0, 0, b'a', 0, 2, 0, 0, 0, b'b', 0, b'c', 0,
        ];
        let read: Vec<_> = run(&texts).into_iter().flatten().collect();
        assert_eq!(read, ["a", "bc"]);
        // A count the record does not hold up.
        assert_eq!(run(&[1, 0, 0xFF, 0xFF, 0xFF, 0xFF]).len(), 0);
    }
}
