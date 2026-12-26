//! Slicers in xlsb: unlike the drawing that places their frames, which is
//! the same XML as in xlsx, the caches (`slicerCacheN.bin`) and the slicers
//! parts (`slicerN.bin`) are binary. They are read into the same model the
//! xlsx reader fills, as a view only: no part is carried, so the slicers
//! have no origin and the xlsb writer lists them among its losses.
//!
//! The layouts follow ONLYOFFICE's `XlsbFormat/Biff12_records`; Excel's
//! `excel_objects.xlsb` (a table slicer) agrees with them.
//!
//! ponytail: caches and slicers parts are taken in the order of their part
//! numbers, not of `BrtSlicerCacheID`/`BrtSlicerEx`, whose layout no file
//! at hand settles; an OLAP cache reads as a pivot cache without tables.

use super::{part, records, u32_at, wide_string};
use crate::model::chart::Anchor;
use crate::model::slicer::{Slicer, SlicerCache, SlicerItem, SlicerPivot, SlicerSource};
use crate::reader::xlsx::{Relationship, resolve};
use std::collections::HashMap;
use std::io::{Read, Seek};

mod id {
    pub const BEGIN_SLICER_CACHE_DEF: u16 = 1077;
    pub const BEGIN_SLICER: u16 = 1083;
    pub const SLICER_CACHE_PIVOT_TABLES: u16 = 1085;
    pub const SLICER_CACHE_NATIVE_ITEM: u16 = 1102;
    pub const SLICER_CACHE_BOOK_PIVOT_TABLES: u16 = 2054;
    pub const BEGIN_TABLE_SLICER_CACHE: u16 = 2077;
}

/// Excel's height of a button, in EMU, which xlsx leaves unsaid.
const ROW_HEIGHT: u64 = 241_300;

/// The package paths of the parts `rels` points at with a relationship
/// of `role`, in the order of their numbers.
fn targets(rels: &HashMap<String, Relationship>, base: &str, role: &str) -> Vec<String> {
    let mut out: Vec<String> = rels
        .values()
        .filter(|r| !r.external && r.kind.rsplit('/').next() == Some(role))
        .map(|r| resolve(base, &r.target))
        .collect();
    let number = |p: &str| {
        let stem = p.trim_end_matches(".bin");
        let digits = stem.len() - stem.trim_end_matches(|c: char| c.is_ascii_digit()).len();
        stem[stem.len() - digits..].parse::<u64>().unwrap_or(0)
    };
    out.sort_by(|a, b| number(a).cmp(&number(b)).then_with(|| a.cmp(b)));
    out.dedup();
    out
}

/// The slicer caches the workbook points at; `sheets` name the sheet a
/// pivot table's `iTabId` stands for.
pub(super) fn caches<R: Read + Seek>(
    zip: &mut zip::ZipArchive<R>,
    rels: &HashMap<String, Relationship>,
    base: &str,
    sheets: &[super::SheetEntry],
) -> Vec<SlicerCache> {
    let sheet_of = |tab: u32| {
        sheets
            .iter()
            .find(|s| s.tab_id == Some(tab))
            .map(|s| s.name.clone())
            .unwrap_or_default()
    };
    targets(rels, base, "slicerCache")
        .iter()
        .filter_map(|path| part(zip, path).ok())
        .filter_map(|data| cache_part(&data, &sheet_of))
        .collect()
}

/// The slicers a sheet points at, each with the anchor of the frame that
/// names it in `drawings` (the sheet's drawing parts with their text).
pub(super) fn slicers<R: Read + Seek>(
    zip: &mut zip::ZipArchive<R>,
    rels: &HashMap<String, Relationship>,
    folder: &str,
    drawings: &[(String, String)],
) -> Vec<Slicer> {
    let frames: Vec<(String, Anchor)> = drawings
        .iter()
        .flat_map(|(_, xml)| crate::reader::slicer::frames(xml))
        .collect();
    let mut out: Vec<Slicer> = targets(rels, folder, "slicer")
        .iter()
        .filter_map(|path| part(zip, path).ok())
        .flat_map(|data| slicers_part(&data))
        .collect();
    for slicer in &mut out {
        slicer.anchor = frames
            .iter()
            .find(|(name, _)| *name == slicer.name)
            .map(|(_, anchor)| *anchor);
    }
    out
}

/// The pivot tables of `BrtSlicerCachePivotTables` or, after its
/// `FrtHeader`, `BrtSlicerCacheBookPivotTables`: a count, then a sheet's
/// `iTabId` and a name each.
fn pivot_tables(body: &[u8], at: usize, sheet_of: &impl Fn(u32) -> String) -> Vec<SlicerPivot> {
    let mut out = Vec::new();
    let count = u32_at(body, at).unwrap_or(0);
    let mut at = at + 4;
    for _ in 0..count {
        let Some(tab) = u32_at(body, at) else { break };
        let Some((name, end)) = wide_string(body, at + 4) else {
            break;
        };
        out.push(SlicerPivot {
            sheet: sheet_of(tab),
            name,
        });
        at = end;
    }
    out
}

/// A slicer cache part.
fn cache_part(data: &[u8], sheet_of: &impl Fn(u32) -> String) -> Option<SlicerCache> {
    let mut head = None;
    let mut tables = Vec::new();
    let mut items = Vec::new();
    let mut table = None;
    for (record, body) in records(data) {
        match record {
            id::BEGIN_SLICER_CACHE_DEF => {
                let (name, at) = wide_string(body, 0)?;
                let source = wide_string(body, at).map(|(s, _)| s).unwrap_or_default();
                head = Some((name, source));
            }
            id::SLICER_CACHE_PIVOT_TABLES => tables.extend(pivot_tables(body, 0, sheet_of)),
            id::SLICER_CACHE_BOOK_PIVOT_TABLES => {
                tables.extend(pivot_tables(body, 4, sheet_of));
            }
            // A count, then the shared item's index and its flags each:
            // selected, no data.
            id::SLICER_CACHE_NATIVE_ITEM => {
                let count = u32_at(body, 0).unwrap_or(0);
                for i in 0..count {
                    let at = usize::try_from(i).ok().and_then(|i| i.checked_mul(5))?;
                    let (Some(index), Some(&flags)) = (u32_at(body, 4 + at), body.get(8 + at))
                    else {
                        break;
                    };
                    items.push(SlicerItem {
                        index,
                        selected: flags & 1 != 0,
                        no_data: flags & 2 != 0,
                    });
                }
            }
            // `FrtHeader`, the column's id, the table's id.
            id::BEGIN_TABLE_SLICER_CACHE => {
                if let (Some(column), Some(id)) = (u32_at(body, 4), u32_at(body, 8)) {
                    table = Some(SlicerSource::Table { table: id, column });
                }
            }
            _ => {}
        }
    }
    let (name, source_name) = head?;
    Some(SlicerCache {
        name,
        source_name,
        source: table.unwrap_or(SlicerSource::Pivot { tables, items }),
        origin: None,
    })
}

/// The slicers of one slicers part, from `BrtBeginSlicer`: flags (caption
/// shown, caption given, style given), the first item shown, the columns,
/// the level, the button height, then the name, the cache, and the caption
/// and the style when given. What xlsx would leave unsaid reads as `None`.
fn slicers_part(data: &[u8]) -> Vec<Slicer> {
    records(data)
        .filter(|(record, _)| *record == id::BEGIN_SLICER)
        .filter_map(|(_, body)| {
            let flags = *body.first()?;
            let columns = u32_at(body, 5)?;
            let height = u64::from(u32_at(body, 13)?);
            let (name, at) = wide_string(body, 17)?;
            let (cache, mut at) = wide_string(body, at)?;
            let mut optional = |given: bool| {
                let (text, end) = given.then(|| wide_string(body, at)).flatten()?;
                at = end;
                Some(text)
            };
            let caption = optional(flags & 2 != 0);
            let style = optional(flags & 4 != 0);
            Some(Slicer {
                name,
                cache,
                caption,
                show_caption: (flags & 1 == 0).then_some(false),
                column_count: (columns != 1).then_some(columns),
                row_height: (height != ROW_HEIGHT).then_some(height),
                style,
                anchor: None,
                origin: None,
            })
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn hex(text: &str) -> Vec<u8> {
        (0..text.len())
            .step_by(2)
            .filter_map(|i| u8::from_str_radix(text.get(i..i + 2)?, 16).ok())
            .collect()
    }

    /// One record: a one- or two-byte id and a one-byte size.
    fn record(id: u16, body: &[u8]) -> Vec<u8> {
        let mut out = Vec::new();
        if id < 0x80 {
            out.push(u8::try_from(id).unwrap_or(0));
        } else {
            out.push(u8::try_from(id & 0x7f).unwrap_or(0) | 0x80);
            out.push(u8::try_from(id >> 7).unwrap_or(0));
        }
        out.push(u8::try_from(body.len()).unwrap_or(0));
        out.extend_from_slice(body);
        out
    }

    fn wide(text: &str) -> Vec<u8> {
        let units: Vec<u16> = text.encode_utf16().collect();
        let mut out = u32::try_from(units.len())
            .unwrap_or(0)
            .to_le_bytes()
            .to_vec();
        for unit in units {
            out.extend(unit.to_le_bytes());
        }
        out
    }

    /// The records of Excel's `excel_objects.xlsb`: a slicer on column 1 of
    /// table 1.
    #[test]
    fn excels_table_slicer_reads() {
        let mut slicer = record(
            id::BEGIN_SLICER,
            &hex(concat!(
                "0300000000010000000000000094ae030002000000690074000900000053006c00",
                "69006300650072005f00690074000200000069007400"
            )),
        );
        slicer.extend(record(id::BEGIN_SLICER + 1, &[]));
        let read = slicers_part(&slicer);
        assert_eq!(
            read,
            [Slicer {
                name: "it".into(),
                cache: "Slicer_it".into(),
                caption: Some("it".into()),
                ..Slicer::default()
            }]
        );

        let mut cache = record(
            id::BEGIN_SLICER_CACHE_DEF,
            &hex("0900000053006c0069006300650072005f00690074000200000069007400"),
        );
        cache.extend(record(id::SLICER_CACHE_PIVOT_TABLES, &[0; 4]));
        cache.extend(record(
            id::BEGIN_TABLE_SLICER_CACHE,
            &hex("00000000010000000100000015"),
        ));
        let read = cache_part(&cache, &|_| String::new()).unwrap();
        assert_eq!(read.name, "Slicer_it");
        assert_eq!(read.source_name, "it");
        assert_eq!(
            read.source,
            SlicerSource::Table {
                table: 1,
                column: 1
            }
        );
    }

    #[test]
    fn a_pivot_cache_reads_its_tables_and_items() {
        let mut def = wide("Slicer_Year");
        def.extend(wide("Year"));
        let mut cache = record(id::BEGIN_SLICER_CACHE_DEF, &def);
        let mut tables = 1u32.to_le_bytes().to_vec();
        tables.extend(3u32.to_le_bytes());
        tables.extend(wide("P1"));
        cache.extend(record(id::SLICER_CACHE_PIVOT_TABLES, &tables));
        let mut items = 3u32.to_le_bytes().to_vec();
        for (x, flags) in [(0u32, 0u8), (1, 1), (2, 3)] {
            items.extend(x.to_le_bytes());
            items.push(flags);
        }
        cache.extend(record(id::SLICER_CACHE_NATIVE_ITEM, &items));
        let sheet_of = |tab| {
            if tab == 3 {
                "Control".into()
            } else {
                String::new()
            }
        };
        let read = cache_part(&cache, &sheet_of).unwrap();
        let item = |index, selected, no_data| SlicerItem {
            index,
            selected,
            no_data,
        };
        assert_eq!(
            read.source,
            SlicerSource::Pivot {
                tables: vec![SlicerPivot {
                    sheet: "Control".into(),
                    name: "P1".into()
                }],
                items: vec![
                    item(0, false, false),
                    item(1, true, false),
                    item(2, true, true)
                ],
            }
        );
    }
}
