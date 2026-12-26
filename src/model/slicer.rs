//! Slicers: the buttons Excel draws over a sheet to filter a pivot table or
//! a table by one field.
//!
//! A slicer is two things. The frame on the sheet ([`Slicer`], in
//! [`crate::model::Worksheet::slicers`]) has a caption, a style and a place;
//! several frames may show one cache. The cache ([`SlicerCache`], in
//! [`crate::model::Spreadsheet::slicer_caches`]) is what is filtered: a field
//! of a pivot cache, shared by the pivot tables it lists, or a column of a
//! table. Excel keeps the filter itself twice, and the two agree: a pivot
//! field's hidden items and the cache's selected items, a table's auto
//! filter and the buttons it shows.
//!
//! Both are read from the parts (`xl/slicers/`, `xl/slicerCaches/`), which
//! still travel as they came: the writer splices into them only what the
//! model changed, so an untouched slicer goes back byte for byte.
//! [`crate::edit::select_slicer_items`] sets what a slicer shows and filters
//! its source to match.

use crate::model::chart::Anchor;

/// One slicer frame on a sheet (`<slicer>` of `xl/slicers/slicerN.xml`).
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct Slicer {
    /// The slicer's name, unique in the workbook: the frame in the drawing
    /// names it too, and a renamed slicer is written with its frame renamed.
    pub name: String,
    /// The [`SlicerCache::name`] it shows.
    pub cache: String,
    /// The text over the buttons; `None` leaves Excel to show the field's
    /// name.
    pub caption: Option<String>,
    /// Whether the caption is shown; `None` is Excel's default, shown.
    pub show_caption: Option<bool>,
    /// How many columns the buttons are laid out in; `None` is one.
    pub column_count: Option<u32>,
    /// The height of a button, in EMU (914,400 to the inch); `None` is
    /// Excel's default, 241,300.
    pub row_height: Option<u64>,
    /// The slicer style, `SlicerStyleLight1` or one of the book's own;
    /// `None` takes the workbook's default.
    pub style: Option<String>,
    /// Where the frame sits, as the sheet's drawing anchors it; `None` when
    /// no frame names the slicer. A changed anchor moves or sizes the frame
    /// in the drawing; the rest of the frame goes back as it came.
    pub anchor: Option<Anchor>,
    /// Where it was read from; `None` for one made in code or read from
    /// xlsb, which is not written.
    pub origin: Option<SlicerOrigin>,
}

/// Where a slicer was read from, so an untouched one goes back as it was.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SlicerOrigin {
    /// The slicers part holding it.
    pub(crate) part: String,
    /// The slicer as it was read.
    pub(crate) read: Box<Slicer>,
}

/// What one or more slicers filter (`slicerCacheDefinition`).
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct SlicerCache {
    /// The cache's name, `Slicer_Region`; a defined name of the same
    /// spelling stands beside it. A renamed cache is written with that
    /// defined name and the [`Slicer::cache`] of the slicers showing it
    /// renamed too; the model keeps them as they are until read back.
    pub name: String,
    /// The name of the field or column it filters, as the source spells it.
    pub source_name: String,
    /// The pivot tables or the table column it filters.
    pub source: SlicerSource,
    /// Where it was read from; `None` for one made in code or read from
    /// xlsb, which is not written.
    pub origin: Option<SlicerCacheOrigin>,
}

/// Where a slicer cache was read from.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SlicerCacheOrigin {
    /// The cache's part.
    pub(crate) part: String,
    /// The cache as it was read.
    pub(crate) read: Box<SlicerCache>,
    /// The `tabId`s of its pivot tables as the part wrote them, in order:
    /// a sheet's id there is the one the workbook gave it, which a rewrite
    /// numbers again.
    pub(crate) tab_ids: Vec<u32>,
}

impl SlicerCache {
    /// Whether the cache still says what it said when it was read.
    #[must_use]
    pub fn is_unchanged(&self) -> bool {
        self.origin.as_ref().is_some_and(|o| {
            o.read.name == self.name
                && o.read.source_name == self.source_name
                && o.read.source == self.source
        })
    }
}

/// What a slicer cache filters.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum SlicerSource {
    /// A field of a pivot cache (`x14:tabular`), filtering the pivot tables
    /// listed. The field is the cache field named
    /// [`SlicerCache::source_name`].
    Pivot {
        /// The pivot tables it filters, by the title of their sheet and
        /// their name.
        tables: Vec<SlicerPivot>,
        /// The field's items, in the order the buttons show them.
        items: Vec<SlicerItem>,
    },
    /// A column of a table (`x15:tableSlicerCache`). The selection is the
    /// table's auto filter on that column; the cache holds none of it.
    Table {
        /// The table's [`crate::model::table::Table::id`].
        table: u32,
        /// The column's [`crate::model::table::TableColumn::id`].
        column: u32,
    },
}

impl Default for SlicerSource {
    fn default() -> Self {
        Self::Pivot {
            tables: Vec::new(),
            items: Vec::new(),
        }
    }
}

/// A pivot table a slicer filters.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct SlicerPivot {
    /// The title of the sheet it is on.
    pub sheet: String,
    /// Its [`crate::model::pivot::PivotTable::name`].
    pub name: String,
}

/// One button of a pivot slicer (`<i>`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct SlicerItem {
    /// The item, as an index into the shared items of the cache field.
    pub index: u32,
    /// Whether it is selected: its records are in the reports.
    pub selected: bool,
    /// Whether no record of the reports holds it, which Excel greys out.
    pub no_data: bool,
}
