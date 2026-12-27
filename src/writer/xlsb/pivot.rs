//! Pivot tables in xlsb: the cache definition and the report, written from
//! the model as binary parts.
//!
//! What goes out is what the xlsx writer makes of a new report, the way
//! excelize writes one: the cache with its fields and their items but no
//! records, marked to be refreshed on load, and the report with its fields
//! on their axes, its values area and one placeholder line per axis. The
//! application that opens the file lays the report out from the source.
//! The fixed parts of the records follow a report Excel itself wrote.
//!
//! A grouped field is laid out over the same cache fields as in xlsx
//! (`writer::pivot::expand_fields`): a date grouping of several parts gets
//! a level field per coarser part, and the report's axes list the levels.
//!
//! ponytail: a calculated field's formula and the `hideValuesRow` of Excel
//! 2010 are not written. The formula's tokens name cache fields in a way no
//! file at hand shows, and ONLYOFFICE writes none; the report still opens,
//! with the field's values blank.

use super::{REL, XML_DECL, record, rfx, u32_of, wide};
use crate::model::pivot::{
    CacheField, DatePart, Grouping, PivotCache, PivotField, PivotForm, PivotSort, PivotTable,
};
use crate::model::{Spreadsheet, Worksheet};
use crate::shared::date::{self, Epoch};
use crate::writer::pivot::{CacheFields, Values, discrete_layout, expand_fields, item_order};

mod id {
    pub const BEGIN_PIVOT_CACHE_DEF: u16 = 179;
    pub const END_PIVOT_CACHE_DEF: u16 = 180;
    pub const BEGIN_PCD_FIELDS: u16 = 181;
    pub const END_PCD_FIELDS: u16 = 182;
    pub const BEGIN_PCD_FIELD: u16 = 183;
    pub const END_PCD_FIELD: u16 = 184;
    pub const BEGIN_PCD_SOURCE: u16 = 185;
    pub const END_PCD_SOURCE: u16 = 186;
    pub const BEGIN_PCD_SRANGE: u16 = 187;
    pub const END_PCD_SRANGE: u16 = 188;
    pub const BEGIN_PCD_FATBL: u16 = 189;
    pub const END_PCD_FATBL: u16 = 190;
    pub const BEGIN_PCD_FGROUP: u16 = 219;
    pub const END_PCD_FGROUP: u16 = 220;
    pub const BEGIN_PCD_FG_ITEMS: u16 = 221;
    pub const END_PCD_FG_ITEMS: u16 = 222;
    pub const BEGIN_PCD_FG_RANGE: u16 = 223;
    pub const END_PCD_FG_RANGE: u16 = 224;
    pub const BEGIN_PCD_FG_DISCRETE: u16 = 225;
    pub const END_PCD_FG_DISCRETE: u16 = 226;
    pub const PCDI_MISSING: u16 = 20;
    pub const PCDI_NUMBER: u16 = 21;
    pub const PCDI_STRING: u16 = 24;
    pub const PCDI_DATETIME: u16 = 25;
    pub const PCDI_INDEX: u16 = 26;
    pub const BEGIN_SX_VIEW: u16 = 280;
    pub const END_SX_VI: u16 = 281;
    pub const BEGIN_SX_VI: u16 = 282;
    pub const BEGIN_SX_VIS: u16 = 283;
    pub const END_SX_VIS: u16 = 284;
    pub const BEGIN_SX_VD: u16 = 285;
    pub const END_SX_VD: u16 = 286;
    pub const BEGIN_SX_VDS: u16 = 287;
    pub const END_SX_VDS: u16 = 288;
    pub const BEGIN_SX_PI: u16 = 289;
    pub const END_SX_PI: u16 = 290;
    pub const BEGIN_SX_PIS: u16 = 291;
    pub const END_SX_PIS: u16 = 292;
    pub const BEGIN_SX_DI: u16 = 293;
    pub const END_SX_DI: u16 = 294;
    pub const BEGIN_SX_DIS: u16 = 295;
    pub const END_SX_DIS: u16 = 296;
    pub const BEGIN_SX_LI: u16 = 297;
    pub const END_SX_LI: u16 = 298;
    pub const BEGIN_SX_LI_RWS: u16 = 299;
    pub const END_SX_LI_RWS: u16 = 300;
    pub const BEGIN_SX_LI_COLS: u16 = 301;
    pub const END_SX_LI_COLS: u16 = 302;
    pub const BEGIN_ISXVD_RWS: u16 = 309;
    pub const END_ISXVD_RWS: u16 = 310;
    pub const BEGIN_ISXVD_COLS: u16 = 311;
    pub const END_ISXVD_COLS: u16 = 312;
    pub const END_SX_LOCATION: u16 = 313;
    pub const BEGIN_SX_LOCATION: u16 = 314;
    pub const END_SX_VIEW: u16 = 315;
    pub const TABLE_STYLE_CLIENT: u16 = 513;
}

/// The parts of a sheet's pivot tables, numbered from `first`: each report
/// and the relationship that points it at its cache.
pub(super) fn sheet_parts(
    book: &Spreadsheet,
    sheet: &Worksheet,
    first: usize,
) -> Vec<(String, Vec<u8>)> {
    let mut parts = Vec::new();
    for (i, table) in sheet.pivot_tables.iter().enumerate() {
        // `check_pivots` saw to it that the cache and the location are
        // there.
        let Some(at) = book
            .pivot_caches
            .iter()
            .position(|c| c.id == table.cache_id)
        else {
            continue;
        };
        let Some(part) = table_part(table, &book.pivot_caches[at], book.epoch) else {
            continue;
        };
        let number = first + i;
        parts.push((format!("xl/pivotTables/pivotTable{number}.bin"), part));
        parts.push((
            format!("xl/pivotTables/_rels/pivotTable{number}.bin.rels"),
            format!(
                concat!(
                    "{}",
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
                    r#"<Relationship Id="rId1" Type="{}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition{}.bin"/>"#,
                    "</Relationships>"
                ),
                XML_DECL,
                REL,
                at + 1
            )
            .into_bytes(),
        ));
    }
    parts
}

/// A `pivotCacheDefinitionN.bin`: where the data comes from and the fields
/// with their items, no records, refreshed when the file opens.
pub(super) fn cache_part(cache: &PivotCache, epoch: Epoch) -> Vec<u8> {
    let mut out = Vec::new();
    // Created at level 6, refreshable from 3, as the xlsx writer says it.
    let mut body = vec![6, 3, 6];
    // fRefreshOnLoad and fEnableRefresh; fSaveData off, so no records.
    body.push(0x04 | 0x10);
    body.extend_from_slice(&(-1i32).to_le_bytes());
    body.extend_from_slice(&0f64.to_le_bytes());
    // Neither the refreshing user nor a records part.
    body.push(0);
    body.extend_from_slice(&0u32.to_le_bytes());
    // `unused`, there because the user's name is not.
    body.extend_from_slice(&0u32.to_le_bytes());
    record(&mut out, id::BEGIN_PIVOT_CACHE_DEF, &body);

    // A worksheet source: a range on a sheet, or a name.
    record(&mut out, id::BEGIN_PCD_SOURCE, &[0; 8]);
    let source = &cache.source;
    // fName, then fLoadSheet: the sheet comes first, then the name or the
    // range.
    let mut body = vec![
        u8::from(source.name.is_some()),
        0,
        u8::from(source.sheet.is_some()) << 1,
    ];
    if let Some(sheet) = &source.sheet {
        wide(&mut body, sheet);
    }
    match (&source.name, source.range) {
        (Some(name), _) => wide(&mut body, name),
        (None, Some(range)) => rfx(&mut body, range),
        (None, None) => body.extend_from_slice(&[0; 16]),
    }
    record(&mut out, id::BEGIN_PCD_SRANGE, &body);
    record(&mut out, id::END_PCD_SRANGE, &[]);
    record(&mut out, id::END_PCD_SOURCE, &[]);

    let fields = expand_fields(cache, epoch);
    record(&mut out, id::BEGIN_PCD_FIELDS, &u32_of(fields.fields.len()));
    for (at, field) in fields.fields.iter().enumerate() {
        // fSrcField: a column of the source, which a level field is not.
        let level = fields.is_level(at);
        let mut body = if level { 0u16 } else { 0x0004 }.to_le_bytes().to_vec();
        body.extend_from_slice(&field.number_format.unwrap_or(0).to_le_bytes());
        // wTypeSql, ihdb, isxtl, cIsxtmps.
        body.extend_from_slice(&[0; 14]);
        wide(&mut body, &field.name);
        record(&mut out, id::BEGIN_PCD_FIELD, &body);
        // A level field has no values of its own, so no table of items,
        // as Excel writes no `sharedItems` for it in xlsx.
        if !level {
            match &fields.values[at] {
                Some(values) => value_items(&mut out, values, epoch),
                None => items(&mut out, field),
            }
        }
        if let Some(grouping) = &field.grouping {
            group(&mut out, &fields, at, grouping);
        } else if let Some(par) = fields.par_of(at) {
            // Only where the level fields take their values.
            let mut body = par.to_le_bytes().to_vec();
            body.extend_from_slice(&(-1i32).to_le_bytes());
            record(&mut out, id::BEGIN_PCD_FGROUP, &body);
            record(&mut out, id::END_PCD_FGROUP, &[]);
        }
        record(&mut out, id::END_PCD_FIELD, &[]);
    }
    record(&mut out, id::END_PCD_FIELDS, &[]);
    record(&mut out, id::END_PIVOT_CACHE_DEF, &[]);
    out
}

/// A field's table of items: its shared items as text.
fn items(out: &mut Vec<u8>, field: &CacheField) {
    // No items is written as one blank, the way excelize does.
    let blank = if field.shared_items.iter().any(String::is_empty) {
        0x10
    } else {
        0
    };
    let (flags, count): (u16, usize) = if field.shared_items.is_empty() {
        (0x01 | 0x10, 1)
    } else {
        (0x01 | 0x08 | blank, field.shared_items.len())
    };
    let mut body = flags.to_le_bytes().to_vec();
    body.extend_from_slice(&u32_of(count));
    record(out, id::BEGIN_PCD_FATBL, &body);
    if field.shared_items.is_empty() {
        record(out, id::PCDI_MISSING, &[]);
    }
    for item in &field.shared_items {
        // A blank goes back as the `PCDIMissing` it was read from.
        if item.is_empty() {
            record(out, id::PCDI_MISSING, &[]);
            continue;
        }
        let mut body = Vec::new();
        wide(&mut body, item);
        record(out, id::PCDI_STRING, &body);
    }
    record(out, id::END_PCD_FATBL, &[]);
}

/// The items of a field grouped by dates or spans, as the numbers they are:
/// Excel repairs a file where a grouping stands over text. The flags are
/// those of a cache Excel wrote.
fn value_items(out: &mut Vec<u8>, values: &Values, epoch: Epoch) {
    // fNumMinMaxValid, then a date column, or fNonDates and fNumField.
    let mut flags = 0x0100 | if values.dates { 0x04u16 } else { 0x02 | 0x40 };
    if !values.dates && values.whole() {
        flags |= 0x80;
    }
    if values.items.contains(&None) {
        // fTextEtcField and fHasBlankItem.
        flags |= 0x01 | 0x10;
    }
    let mut body = flags.to_le_bytes().to_vec();
    body.extend_from_slice(&u32_of(values.items.len()));
    let (min, max) = values.bounds();
    body.extend_from_slice(&min.to_le_bytes());
    body.extend_from_slice(&max.to_le_bytes());
    record(out, id::BEGIN_PCD_FATBL, &body);
    for item in &values.items {
        match item {
            None => record(out, id::PCDI_MISSING, &[]),
            Some(serial) if values.dates => {
                let d =
                    date::from_serial(*serial, epoch).unwrap_or(date::DateTime::date(1900, 1, 1));
                let mut body = u16::try_from(d.year).unwrap_or(1900).to_le_bytes().to_vec();
                body.extend_from_slice(&u16::try_from(d.month).unwrap_or(1).to_le_bytes());
                #[expect(
                    clippy::cast_possible_truncation,
                    clippy::cast_sign_loss,
                    reason = "a second is below sixty"
                )]
                let second = d.second as u8;
                let byte = |n: u32| u8::try_from(n).unwrap_or(0);
                body.extend_from_slice(&[byte(d.day), byte(d.hour), byte(d.minute), second]);
                record(out, id::PCDI_DATETIME, &body);
            }
            Some(number) => record(out, id::PCDI_NUMBER, &number.to_le_bytes()),
        }
    }
    record(out, id::END_PCD_FATBL, &[]);
}

/// A field's grouping, as the xlsx writer spells it in `<fieldGroup>`:
/// `BrtBeginPCDFGroup` with the senior-most level field and the base, then
/// the date part or the spans (`BrtBeginPCDFGRange`), or for a grouping of
/// chosen items the group of each of the base's items and the groups'
/// labels. The layout follows ONLYOFFICE's `CFieldGroupProperties::toBin`.
fn group(out: &mut Vec<u8>, fields: &CacheFields<'_>, at: usize, grouping: &Grouping) {
    let base = grouping.parent.map_or_else(
        || i32::try_from(at).unwrap_or(-1),
        |p| i32::try_from(p).unwrap_or(-1),
    );
    let mut body = fields.par_of(at).unwrap_or(-1).to_le_bytes().to_vec();
    body.extend_from_slice(&base.to_le_bytes());
    record(out, id::BEGIN_PCD_FGROUP, &body);
    let range = |by: u8, flags: u8, (start, end, step): (f64, f64, f64)| {
        let mut body = vec![by, flags];
        for n in [start, end, step] {
            body.extend_from_slice(&n.to_le_bytes());
        }
        body
    };
    if let Some(spans) = &grouping.range {
        let body = range(0, 0, (spans.start, spans.end, spans.interval));
        record(out, id::BEGIN_PCD_FG_RANGE, &body);
        record(out, id::END_PCD_FG_RANGE, &[]);
    } else if let Some(finest) = grouping.parts.iter().copied().max() {
        let by = match finest {
            DatePart::Days => 4,
            DatePart::Months => 5,
            DatePart::Quarters => 6,
            DatePart::Years => 7,
        };
        // fAutoStart, fAutoEnd and fDates: the bounds are the data's.
        let (start, end) = fields.bounds_of(at, grouping);
        record(
            out,
            id::BEGIN_PCD_FG_RANGE,
            &range(by, 0x07, (start, end, 1.0)),
        );
        record(out, id::END_PCD_FG_RANGE, &[]);
    } else if !grouping.discrete.is_empty() {
        let (index, labels) = discrete_layout(fields, grouping);
        record(out, id::BEGIN_PCD_FG_DISCRETE, &u32_of(index.len()));
        for x in index {
            record(out, id::PCDI_INDEX, &u32_of(x));
        }
        record(out, id::END_PCD_FG_DISCRETE, &[]);
        group_items(out, &labels);
    }
    if grouping.discrete.is_empty() {
        group_items(out, fields.items_of(at));
    }
    record(out, id::END_PCD_FGROUP, &[]);
}

/// The groups' labels.
fn group_items(out: &mut Vec<u8>, labels: &[impl AsRef<str>]) {
    record(out, id::BEGIN_PCD_FG_ITEMS, &u32_of(labels.len()));
    for label in labels {
        let mut body = Vec::new();
        wide(&mut body, label.as_ref());
        record(out, id::PCDI_STRING, &body);
    }
    record(out, id::END_PCD_FG_ITEMS, &[]);
}

/// A `pivotTableN.bin`: the report's flags and names, where it sits, its
/// fields, its axes, its filters, its values and its style.
///
/// `None` for a report with no place on its sheet, which `check_pivots`
/// refuses before anything is written.
pub(super) fn table_part(table: &PivotTable, cache: &PivotCache, epoch: Epoch) -> Option<Vec<u8>> {
    let location = table.location?;
    let mut out = Vec::new();
    record(&mut out, id::BEGIN_SX_VIEW, &view(table));

    let (row, col) = (location.start.row.index(), location.start.col.index());
    let mut body = Vec::with_capacity(36);
    rfx(&mut body, location);
    for value in [
        row + 1,
        row + table.first_data_row.max(1),
        col + table.first_data_col.max(1),
    ] {
        body.extend_from_slice(&value.to_le_bytes());
    }
    // The page filters sit a row each in one column.
    body.extend_from_slice(&u32_of(table.page_fields.len()));
    body.extend_from_slice(&u32::from(!table.page_fields.is_empty()).to_le_bytes());
    record(&mut out, id::BEGIN_SX_LOCATION, &body);
    record(&mut out, id::END_SX_LOCATION, &[]);

    let expanded = expand_fields(cache, epoch);
    fields(&mut out, table, &expanded);

    for (list, begin, end, lines) in [
        (
            &table.row_fields,
            id::BEGIN_ISXVD_RWS,
            id::END_ISXVD_RWS,
            [id::BEGIN_SX_LI_RWS, id::END_SX_LI_RWS],
        ),
        (
            &table.column_fields,
            id::BEGIN_ISXVD_COLS,
            id::END_ISXVD_COLS,
            [id::BEGIN_SX_LI_COLS, id::END_SX_LI_COLS],
        ),
    ] {
        // A grouped field stands as its levels, senior first.
        let list: Vec<i32> = list
            .iter()
            .flat_map(|&x| expanded.slots_of(x).into_owned())
            .collect();
        if list.is_empty() {
            continue;
        }
        let mut body = u32_of(list.len()).to_vec();
        for x in &list {
            body.extend_from_slice(&x.to_le_bytes());
        }
        record(&mut out, begin, &body);
        record(&mut out, end, &[]);
        // A placeholder line, rebuilt on open.
        record(&mut out, lines[0], &u32_of(1));
        record(&mut out, id::BEGIN_SX_LI, &[0; 12]);
        record(&mut out, id::END_SX_LI, &[]);
        record(&mut out, lines[1], &[]);
    }

    filters_and_values(&mut out, table, &expanded);

    let style = &table.style;
    let mut flags = 0x02u16; // fLastColumn, as the xlsx writer has it.
    for (on, bit) in [
        (style.show_row_stripes, 0x04),
        (style.show_column_stripes, 0x08),
        (style.show_row_headers, 0x10),
        (style.show_column_headers, 0x20),
    ] {
        if on {
            flags |= bit;
        }
    }
    let mut body = flags.to_le_bytes().to_vec();
    match &style.name {
        Some(name) => wide(&mut body, name),
        None => body.extend_from_slice(&u32::MAX.to_le_bytes()),
    }
    record(&mut out, id::TABLE_STYLE_CLIENT, &body);
    record(&mut out, id::END_SX_VIEW, &[]);
    Some(out)
}

/// The page filters, each with its chosen item, then the values area.
fn filters_and_values(out: &mut Vec<u8>, table: &PivotTable, expanded: &CacheFields<'_>) {
    if !table.page_fields.is_empty() {
        record(out, id::BEGIN_SX_PIS, &u32_of(table.page_fields.len()));
        for &field in &table.page_fields {
            // The chosen item by its place among the field's items, or all
            // of them.
            let item = expanded
                .page_item(table, field)
                .and_then(|at| u32::try_from(at).ok())
                .unwrap_or(0x0010_00FE);
            // A grouped field's filter sits on its senior-most level.
            let written = expanded.slots_of(field).first().copied().unwrap_or(field);
            let mut body = written.to_le_bytes().to_vec();
            body.extend_from_slice(&item.to_le_bytes());
            body.extend_from_slice(&(-1i32).to_le_bytes());
            body.push(0);
            record(out, id::BEGIN_SX_PI, &body);
            record(out, id::END_SX_PI, &[]);
        }
        record(out, id::END_SX_PIS, &[]);
    }

    if !table.data_fields.is_empty() {
        record(out, id::BEGIN_SX_DIS, &u32_of(table.data_fields.len()));
        for data in &table.data_fields {
            let mut body = data.field.to_le_bytes().to_vec();
            body.extend_from_slice(&u32_of(data.subtotal as usize));
            // Shown as is, so the base field and item mean nothing.
            body.extend_from_slice(&[0; 12]);
            body.extend_from_slice(&data.number_format.unwrap_or(0).to_le_bytes());
            body.push(u8::from(data.name.is_some()));
            if let Some(name) = &data.name {
                wide(&mut body, name);
            }
            record(out, id::BEGIN_SX_DI, &body);
            record(out, id::END_SX_DI, &[]);
        }
        record(out, id::END_SX_DIS, &[]);
    }
}

/// A `BrtBeginSXView`: the flags of a report Excel wrote, with the grand
/// totals and the compact layout as the model says, then the cache, the
/// name and the caption of the values.
fn view(table: &PivotTable) -> Vec<u8> {
    let mut grand = 0x200A_05F0u32;
    if table.row_grand_totals {
        grand |= 1 << 13;
    }
    if table.column_grand_totals {
        grand |= 1 << 14;
    }
    let mut layout = 0x0000_02DEu32;
    if !table.field_headers {
        layout |= 0x01;
    }
    let mut body = 0x0040_4106u32.to_le_bytes().to_vec();
    body.extend_from_slice(&grand.to_le_bytes());
    body.extend_from_slice(&layout.to_le_bytes());
    // Values across the top, no page wrap, updated at level 6 and from 3.
    body.extend_from_slice(&[2, 0, 6, 3]);
    body.extend_from_slice(&(-1i32).to_le_bytes());
    // The autoformat, a reserved word, the next chart id.
    body.extend_from_slice(&[1, 0, 0, 0, 0, 0, 0, 0]);
    body.extend_from_slice(&table.cache_id.to_le_bytes());
    wide(&mut body, &table.name);
    wide(&mut body, "Values");
    body
}

/// The pivot fields, one per cache field: the axis, the subtotal, the
/// layout, and on an axis the items with the hidden ones marked.
fn fields(out: &mut Vec<u8>, table: &PivotTable, expanded: &CacheFields<'_>) {
    let count = expanded.fields.len().max(table.fields.len());
    if count == 0 {
        return;
    }
    let on = |list: &[i32], at: usize| {
        list.iter().any(|&x| {
            expanded
                .slots_of(x)
                .iter()
                .any(|&s| usize::try_from(s).ok() == Some(at))
        })
    };
    record(out, id::BEGIN_SX_VDS, &u32_of(count));
    for at in 0..count {
        let generated = expanded.generated.get(at).copied().unwrap_or(false);
        // A level field the writer made has no field in the model: it
        // takes the defaults of `<pivotField>`, a subtotal among them.
        let model = if generated {
            PivotField {
                default_subtotal: true,
                ..PivotField::default()
            }
        } else {
            table.fields.get(at).cloned().unwrap_or_default()
        };
        let data = model.data_field
            || !generated
                && table
                    .data_fields
                    .iter()
                    .any(|d| usize::try_from(d.field).is_ok_and(|f| f == at));
        let axis = [
            on(&table.row_fields, at),
            on(&table.column_fields, at),
            on(&table.page_fields, at),
            data,
        ];
        let mut flags = 0u32;
        for (i, set) in axis.iter().enumerate() {
            if *set {
                flags |= 1 << i;
            }
        }
        if model.default_subtotal {
            flags |= 1 << 8;
        }
        if model.form == PivotForm::Compact {
            flags |= 1 << 28;
        }
        if model.name.is_some() {
            // fDisplayName: `irstName` follows the fixed part.
            flags |= 1 << 29;
        }
        let mut body = flags.to_le_bytes().to_vec();
        body.extend_from_slice(&0u32.to_le_bytes());
        body.extend_from_slice(&layout_flags(&model).to_le_bytes());
        body.extend_from_slice(&10i32.to_le_bytes());
        body.extend_from_slice(&(-1i32).to_le_bytes());
        if let Some(name) = &model.name {
            wide(&mut body, name);
        }
        record(out, id::BEGIN_SX_VD, &body);

        let shared = expanded.items_of(at);
        let placed = axis[..3].iter().any(|a| *a);
        let items = shared.len() + usize::from(model.default_subtotal);
        if placed && items > 0 {
            record(out, id::BEGIN_SX_VIS, &u32_of(items));
            for x in item_order(Some(&model), shared) {
                let item = &shared[x];
                let hidden = model
                    .hidden_items
                    .iter()
                    .any(|h| h.eq_ignore_ascii_case(item));
                // `fHidden`, and `fMissing` for an item the source lost.
                let missing = expanded
                    .fields
                    .get(at)
                    .is_some_and(|f| f.missing_items.iter().any(|m| m.eq_ignore_ascii_case(item)));
                let flags = u16::from(hidden) | u16::from(missing) << 3;
                let mut body = vec![0u8];
                body.extend_from_slice(&flags.to_le_bytes());
                body.extend_from_slice(&u32_of(x));
                record(out, id::BEGIN_SX_VI, &body);
                record(out, id::END_SX_VI, &[]);
            }
            if model.default_subtotal {
                // PITDEFAULT, pointing at no cache item.
                let mut body = vec![1u8, 0, 0];
                body.extend_from_slice(&(-1i32).to_le_bytes());
                record(out, id::BEGIN_SX_VI, &body);
                record(out, id::END_SX_VI, &[]);
            }
            record(out, id::END_SX_VIS, &[]);
        }
        record(out, id::END_SX_VD, &[]);
    }
    record(out, id::END_SX_VDS, &[]);
}

/// The second set of flags of a field's `BrtBeginSXVD`.
fn layout_flags(model: &PivotField) -> u32 {
    // The five drags, then the layout and the order Excel's own field
    // has; `fShowAllItems`, `fSubtotalAtTop` and the sort as the model
    // says.
    let mut more = 0x0004_801Fu32;
    if model.show_all {
        more |= 1 << 5;
    }
    if model.form != PivotForm::Tabular {
        more |= 1 << 6;
    }
    if !model.subtotals_below {
        more |= 1 << 8;
    }
    // `fAutoSort`, and `fAscendSort` for its direction.
    match model.sort {
        PivotSort::Manual => {}
        PivotSort::Ascending => more |= 1 << 12 | 1 << 13,
        PivotSort::Descending => more |= 1 << 12,
    }
    more
}
