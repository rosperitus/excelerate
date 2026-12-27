//! An estimate of the heap memory a workbook holds, to the order of
//! magnitude: what an editor keeping copies of the book for undo budgets by.
//!
//! The cells, the image files and the parts carried as bytes - what a large
//! book is mostly made of - are counted by their allocations. Everything
//! else - charts, shapes, tables, pivot tables, rules, carried XML - is
//! counted by the length of its `Debug` text, measured without building it.
//!
//! ponytail: the `Debug` length is within a few times of the allocations,
//! over for structs of small numbers (field names), near for text; exact
//! counts need a size per type, worth it only if a budget needs better.

use super::{CellValue, Line, RowMap, Spreadsheet, Worksheet};
use core::fmt::{self, Debug, Write as _};
use core::mem::size_of;
use std::collections::BTreeMap;
use std::sync::Arc;

/// Heap bytes held by a workbook or a sheet, split by whether a clone
/// shares them.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct HeapSize {
    /// What a clone copies: everything but the cells.
    pub owned: usize,
    /// The cells. They are kept in blocks of rows that a clone shares, each
    /// copied on its first change; [`Worksheet::unshared_cell_bytes`] tells
    /// how much of them two copies no longer share.
    pub cells: usize,
}

impl HeapSize {
    /// Both together.
    #[must_use]
    pub const fn total(self) -> usize {
        self.owned.saturating_add(self.cells)
    }
}

impl core::ops::Add for HeapSize {
    type Output = Self;
    fn add(self, other: Self) -> Self {
        Self {
            owned: self.owned.saturating_add(other.owned),
            cells: self.cells.saturating_add(other.cells),
        }
    }
}

/// Counts what is written to it.
struct Count(usize);

impl fmt::Write for Count {
    fn write_str(&mut self, s: &str) -> fmt::Result {
        self.0 = self.0.saturating_add(s.len());
        Ok(())
    }
}

/// The length of a value's `Debug` text, which stands in for its heap.
fn debug_len(value: &impl Debug) -> usize {
    let mut count = Count(0);
    let _ = write!(count, "{value:?}");
    count.0
}

fn text_len(text: Option<&String>) -> usize {
    text.map_or(0, String::capacity)
}

/// A string several cells point at is counted as a share of it each.
fn shared_text(text: &Arc<str>) -> usize {
    (text.len().saturating_add(2 * size_of::<usize>())) / Arc::strong_count(text).max(1)
}

fn value_bytes(value: &CellValue) -> usize {
    match value {
        CellValue::Text(text) => shared_text(text),
        CellValue::RichText(runs) => debug_len(runs),
        CellValue::Formula { formula, cached } => formula.capacity().saturating_add(
            cached
                .as_deref()
                .map_or(0, |v| size_of::<CellValue>().saturating_add(value_bytes(v))),
        ),
        _ => 0,
    }
}

/// One block of rows: the tree's entries with half again for its slack,
/// each row's cells and what they point at.
fn block_bytes(block: &BTreeMap<super::Row, Line>) -> usize {
    let entry = size_of::<(super::Row, Line)>() * 3 / 2;
    block.values().fold(0, |sum, line| {
        let cells = line
            .capacity()
            .saturating_mul(size_of::<(super::Col, super::Cell)>());
        line.iter().fold(
            sum.saturating_add(entry).saturating_add(cells),
            |sum, (_, cell)| sum.saturating_add(value_bytes(&cell.value)),
        )
    })
}

impl RowMap {
    fn heap(&self) -> usize {
        self.0
            .values()
            .fold(0, |sum, block| sum.saturating_add(block_bytes(block)))
    }

    /// The bytes of the blocks `other` does not hold the same copy of.
    fn unshared_with(&self, other: &Self) -> usize {
        if Arc::ptr_eq(&self.0, &other.0) {
            return 0;
        }
        self.0
            .iter()
            .filter(|(key, block)| other.0.get(key).is_none_or(|b| !Arc::ptr_eq(b, block)))
            .fold(0, |sum, (_, block)| sum.saturating_add(block_bytes(block)))
    }
}

impl Worksheet {
    /// An estimate of the heap the sheet holds: its cells, and the rest -
    /// pictures by their bytes, charts, shapes, tables, pivot tables, rules
    /// and carried XML by a measure within a few times of theirs.
    #[must_use]
    pub fn heap_size(&self) -> HeapSize {
        let images = self.images.iter().fold(0, |sum: usize, image| {
            sum.saturating_add(size_of::<super::image::Image>())
                .saturating_add(image.data.capacity())
                .saturating_add(image.name.capacity())
                .saturating_add(image.description.capacity())
        });
        let background = self.background.as_ref().map_or(0, |b| b.data.capacity());
        let rest = [
            debug_len(&self.merges),
            debug_len(&self.array_formulas),
            debug_len(&self.dynamic_arrays),
            debug_len(&self.columns),
            debug_len(&self.rows),
            debug_len(&self.view),
            debug_len(&self.data_validations),
            debug_len(&self.properties),
            debug_len(&self.page_setup),
            debug_len(&self.header_footer),
            debug_len(&self.row_breaks),
            debug_len(&self.col_breaks),
            debug_len(&self.hyperlinks),
            debug_len(&self.conditional_formats),
            debug_len(&self.protection),
            debug_len(&self.protected_ranges),
            debug_len(&self.scenarios),
            debug_len(&self.auto_filter),
            debug_len(&self.sort_state),
            debug_len(&self.comments),
            debug_len(&self.pivot_tables),
            debug_len(&self.tables),
            debug_len(&self.charts),
            debug_len(&self.extended_charts),
            debug_len(&self.drawing_order),
            debug_len(&self.shapes),
            debug_len(&self.groups),
            debug_len(&self.sparklines),
            debug_len(&self.controls),
            debug_len(&self.slicers),
            debug_len(&self.attachments),
            debug_len(&self.extension_links),
            text_len(self.extensions.as_ref()),
            self.title.capacity(),
            images,
            background,
        ];
        HeapSize {
            owned: rest.iter().fold(0, |sum, n| sum.saturating_add(*n)),
            cells: self.cells.heap(),
        }
    }

    /// The bytes of the sheet's cells held in blocks `other` - an earlier
    /// or a later copy of it - does not share: what keeping both costs over
    /// keeping one.
    #[must_use]
    pub fn unshared_cell_bytes(&self, other: &Self) -> usize {
        self.cells.unshared_with(&other.cells)
    }
}

impl Spreadsheet {
    /// An estimate of the heap the workbook holds: its sheets'
    /// ([`Worksheet::heap_size`]), its carried parts by their bytes, and the
    /// rest - styles, names, pivot caches, carried XML - as the sheets'
    /// charts are measured.
    #[must_use]
    pub fn heap_size(&self) -> HeapSize {
        let parts = self.parts.iter().fold(0, |sum: usize, part| {
            sum.saturating_add(size_of::<super::OpaquePart>())
                .saturating_add(part.data.capacity())
                .saturating_add(part.path.capacity())
                .saturating_add(text_len(part.content_type.as_ref()))
        });
        let rest = [
            debug_len(&self.styles),
            debug_len(&self.defined_names),
            debug_len(&self.workbook_properties),
            debug_len(&self.calculation_properties),
            debug_len(&self.workbook_view),
            debug_len(&self.protection),
            debug_len(&self.attachments),
            debug_len(&self.doc_props),
            debug_len(&self.properties),
            debug_len(&self.external),
            debug_len(&self.pivot_caches),
            debug_len(&self.slicer_caches),
            text_len(self.theme.as_ref()),
            text_len(self.workbook_extensions.as_ref()),
            debug_len(&self.extension_links),
            text_len(self.style_extensions.as_ref()),
            text_len(self.table_styles.as_ref()),
            text_len(self.palette.as_ref()),
            parts,
            self.sheets
                .capacity()
                .saturating_mul(size_of::<Worksheet>()),
        ];
        let own = HeapSize {
            owned: rest.iter().fold(0, |sum, n| sum.saturating_add(*n)),
            cells: 0,
        };
        self.sheets
            .iter()
            .fold(own, |sum, sheet| sum + sheet.heap_size())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A clone shares every block of cells; an edit unshares the one it
    /// lands in, and nothing else.
    #[test]
    fn an_edit_unshares_one_block() {
        let mut sheet = Worksheet::new("S").unwrap();
        for row in 1..=3000 {
            sheet.set_at(row, 1, "some text here").unwrap();
        }
        let copy = sheet.clone();
        assert_eq!(sheet.unshared_cell_bytes(&copy), 0);
        let whole = sheet.heap_size().cells;
        assert!(whole > 3000 * size_of::<super::super::Cell>(), "{whole}");
        sheet.set_at(1, 2, 1.0).unwrap();
        let unshared = sheet.unshared_cell_bytes(&copy);
        assert!(
            unshared > 0 && unshared < whole / 2,
            "{unshared} of {whole}"
        );
    }
}
