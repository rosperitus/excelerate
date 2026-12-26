//! Pivot tables: what a sheet's pivot says about itself, and where its data
//! came from.
//!
//!
//! **Written by comparison.** A report or cache the program did not touch
//! goes back byte for byte: a pivot is bound to its cache, its records and the
//! versions that wrote them, and nothing rebuilt from this summary is as good
//! as what arrived. One that was changed or made in code is written from the
//! model the way excelize writes a new pivot: the cache without its records
//! and marked `refreshOnLoad`, so the application that opens the file lays
//! the report out again from the source range. A report removed from a sheet
//! takes its part with it; its cache stays for the reports still using it.
//!
//! **Laid out by [`crate::edit::refresh_pivot`]**, which computes the report
//! from the source range and writes it into the cells.

use crate::coordinate::Range;

/// Where a field sits in the report.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum PivotAxis {
    /// Down the left-hand side.
    Row,
    /// Across the top.
    Column,
    /// A filter above the report.
    Page,
    /// The values area, which holds the numbers rather than the labels.
    Values,
    /// In the field list but not in the report.
    #[default]
    Unused,
}

impl PivotAxis {
    /// Reads the `axis` attribute.
    #[must_use]
    pub fn parse(value: &str) -> Self {
        match value {
            "axisRow" => Self::Row,
            "axisCol" => Self::Column,
            "axisPage" => Self::Page,
            "axisValues" => Self::Values,
            _ => Self::Unused,
        }
    }
}

/// How a data field summarises what it covers.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum Subtotal {
    /// Added up.
    #[default]
    Sum,
    /// Counted, blanks and text included.
    Count,
    /// Averaged.
    Average,
    /// The largest.
    Max,
    /// The smallest.
    Min,
    /// Multiplied together.
    Product,
    /// Counted, numbers only.
    CountNums,
    /// Sample standard deviation, and the population form after it.
    StdDev,
    /// Population standard deviation.
    StdDevP,
    /// Sample variance.
    Var,
    /// Population variance.
    VarP,
}

impl Subtotal {
    /// Reads the `subtotal` attribute of a data field.
    #[must_use]
    pub fn parse(value: &str) -> Self {
        match value {
            "count" => Self::Count,
            "average" => Self::Average,
            "max" => Self::Max,
            "min" => Self::Min,
            "product" => Self::Product,
            "countNums" => Self::CountNums,
            "stdDev" => Self::StdDev,
            "stdDevp" => Self::StdDevP,
            "var" => Self::Var,
            "varp" => Self::VarP,
            _ => Self::Sum,
        }
    }

    /// The attribute value, as the file spells it.
    #[must_use]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Sum => "sum",
            Self::Count => "count",
            Self::Average => "average",
            Self::Max => "max",
            Self::Min => "min",
            Self::Product => "product",
            Self::CountNums => "countNums",
            Self::StdDev => "stdDev",
            Self::StdDevP => "stdDevp",
            Self::Var => "var",
            Self::VarP => "varp",
        }
    }
}

/// One field of the report, in the order the cache lists them.
#[expect(
    clippy::struct_excessive_bools,
    reason = "one field per attribute of `<pivotField>`"
)]
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct PivotField {
    /// Where it sits, if it is in the report at all.
    pub axis: PivotAxis,
    /// Whether this is the field the values come from.
    pub data_field: bool,
    /// Whether Excel adds a subtotal row or column for it.
    pub default_subtotal: bool,
    /// Whether items with no data are shown.
    pub show_all: bool,
    /// For a page filter, the one item it shows, as the item's text; `None`
    /// shows them all. An item the source no longer has also shows all.
    pub page_item: Option<String>,
    /// The items unticked in its filter, as text, the way `page_item` names
    /// one: records holding them are left out of the report, totals
    /// included. On a page filter this is Excel's "Select Multiple Items".
    /// A field off the report filters as well: that is how a slicer on it
    /// filters, see [`crate::model::slicer`].
    pub hidden_items: Vec<String>,
    /// How its labels are laid out on the rows: Excel's Report Layout.
    pub form: PivotForm,
    /// Whether its subtotals stand under each group rather than on the
    /// group's own first row. The tabular form always puts them under.
    pub subtotals_below: bool,
    /// The name the field is shown by in the report, as `<pivotField
    /// name>`: Excel's Field Settings, Custom Name. `None` shows the cache
    /// field's name, the source column's heading. A value field's caption
    /// is its own, in [`DataField::name`].
    pub name: Option<String>,
    /// Its items in the order the report shows them, as text, the way
    /// `hidden_items` names them: `<item x>` of `<pivotField>` in the file's
    /// order. Empty for a field that has none yet, which a refresh then
    /// sorts. A refresh of a [`PivotSort::Manual`] field keeps them in their
    /// places and adds new items last, as Excel does.
    pub items: Vec<String>,
    /// How a refresh orders its items: `sortType` of `<pivotField>`.
    pub sort: PivotSort,
}

/// How a field's items are ordered: `sortType` of `<pivotField>`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum PivotSort {
    /// As the user left them; new items go last. A new field's items start
    /// sorted ascending. Excel's default.
    #[default]
    Manual,
    /// A to Z, months and weekdays in the calendar's order.
    Ascending,
    /// Z to A.
    Descending,
}

impl PivotSort {
    /// The value of `sortType`; anything unknown is manual.
    #[must_use]
    pub fn parse(value: &str) -> Self {
        match value {
            "ascending" => Self::Ascending,
            "descending" => Self::Descending,
            _ => Self::Manual,
        }
    }

    /// The value of `sortType`.
    #[must_use]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Manual => "manual",
            Self::Ascending => "ascending",
            Self::Descending => "descending",
        }
    }
}

/// Excel's Report Layout for a row field: the attributes `compact` and
/// `outline` of `<pivotField>`, both true unless the file says otherwise.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum PivotForm {
    /// The labels of the next field share this field's column, under a
    /// "Row Labels" header; each group has a row of its own. What Excel
    /// makes a new report in.
    #[default]
    Compact,
    /// Each field has a column of its own, and each group a row of its own
    /// with the item on it.
    Outline,
    /// Each field has a column of its own, and an item stands on the first
    /// row of its group.
    Tabular,
}

/// A field in the values area: which cache field it reads and how it
/// summarises it.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct DataField {
    /// The caption shown in the report; Excel writes "Sum of Sales" here when
    /// the user has not renamed it.
    pub name: Option<String>,
    /// Index into the cache's fields.
    pub field: u32,
    /// How the numbers are summarised.
    pub subtotal: Subtotal,
    /// Number format applied to the result, as an index into the stylesheet.
    pub number_format: Option<u32>,
}

/// The table style the report is painted with.
///
/// The four flags say which parts of the style are switched on; the format
/// spells them as four attributes, so they are four fields here.
#[expect(
    clippy::struct_excessive_bools,
    reason = "one field per attribute of `<pivotTableStyleInfo>`"
)]
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct PivotStyleInfo {
    /// Name of the built-in style, as `PivotStyleLight16`.
    pub name: Option<String>,
    /// Whether the row headers are emphasised.
    pub show_row_headers: bool,
    /// Whether the column headers are.
    pub show_column_headers: bool,
    /// Whether the rows are banded.
    pub show_row_stripes: bool,
    /// Whether the columns are.
    pub show_column_stripes: bool,
}

/// A pivot table on a sheet.
#[derive(Debug, Clone, PartialEq, Default)]
#[expect(
    clippy::struct_excessive_bools,
    reason = "one field per attribute of the report; each is its own switch in Excel"
)]
pub struct PivotTable {
    /// The name Excel shows in the field list.
    pub name: String,
    /// Which cache it reads, by the id the workbook gives that cache.
    pub cache_id: u32,
    /// The cells the report occupies.
    pub location: Option<Range>,
    /// How many rows of the report are headers, as `<location>` states it.
    /// Zero, as a report built in code has it, is written as one: Excel's
    /// smallest report still has a row of headers.
    pub first_data_row: u32,
    /// How many columns hold the labels of the row fields, and the same about
    /// zero.
    pub first_data_col: u32,
    /// Every field of the cache, in the cache's order.
    pub fields: Vec<PivotField>,
    /// Cache field indexes down the side, in order. `-2` is the values field,
    /// which is how the format says "the data fields go here".
    pub row_fields: Vec<i32>,
    /// The same across the top.
    pub column_fields: Vec<i32>,
    /// Cache field indexes used as filters above the report.
    pub page_fields: Vec<i32>,
    /// The values area.
    pub data_fields: Vec<DataField>,
    /// Whether each row gets a grand total: a column of them on the right.
    /// Excel's "grand totals for rows", `rowGrandTotals` in the file.
    pub row_grand_totals: bool,
    /// Whether each column gets one: a row of them at the bottom.
    pub column_grand_totals: bool,
    /// How it is painted.
    pub style: PivotStyleInfo,
    /// Whether the row that heads the value fields' captions with "Values" is
    /// left out when no other field shares the column axis: Excel's "Show
    /// the Values row" unticked, `hideValuesRow` in `<extLst>`.
    pub hide_values_row: bool,
    /// Whether the first column of row labels is headed by its field's name
    /// rather than "Row Labels": the report's own `compact="0"`, apart from
    /// each field's. Excel 2019 heads an outline or tabular report with
    /// "Row Labels" while this is unset.
    pub field_headers: bool,
    /// Where it was read from; `None` for a report made in code.
    pub origin: Option<PivotOrigin>,
}

impl PivotTable {
    /// Whether the report still says what it said when it was read.
    #[must_use]
    pub fn is_unchanged(&self) -> bool {
        self.origin.as_ref().is_some_and(|o| {
            let mut read = (*o.read).clone();
            read.origin.clone_from(&self.origin);
            read == *self
        })
    }
}

/// Where a report was read from, so an untouched one goes back as it was.
///
/// Opaque on purpose: nothing in it is a property of the report.
#[derive(Debug, Clone, PartialEq)]
pub struct PivotOrigin {
    /// The report's part.
    pub(crate) part: String,
    /// The report as it was read.
    pub(crate) read: Box<PivotTable>,
}

impl PivotOrigin {
    /// The part the report was read from.
    #[must_use]
    pub fn part(&self) -> &str {
        &self.part
    }
}

/// Where a cache took its data from.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct CacheSource {
    /// The sheet the range is on, when the source is a range of cells.
    pub sheet: Option<String>,
    /// The range itself.
    pub range: Option<Range>,
    /// A defined name or table name, when the source is named rather than
    /// addressed.
    pub name: Option<String>,
}

/// One part of a date a field's grouping derives its levels from. The order
/// of the variants is the order the report puts them in: senior levels
/// first.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum DatePart {
    /// The year of the date.
    Years,
    /// The quarter, one to four.
    Quarters,
    /// The month within the year.
    Months,
    /// The day within the month.
    Days,
}

impl DatePart {
    /// Reads the `groupBy` attribute of a `<rangePr>`.
    #[must_use]
    pub fn parse(value: &str) -> Option<Self> {
        match value {
            "years" => Some(Self::Years),
            "quarters" => Some(Self::Quarters),
            "months" => Some(Self::Months),
            "days" => Some(Self::Days),
            _ => None,
        }
    }

    /// The attribute value, as the file spells it.
    #[must_use]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Years => "years",
            Self::Quarters => "quarters",
            Self::Months => "months",
            Self::Days => "days",
        }
    }

    /// The name Excel gives the extra cache field that carries this level.
    #[must_use]
    pub const fn field_name(self) -> &'static str {
        match self {
            Self::Years => "Years",
            Self::Quarters => "Quarters",
            Self::Months => "Months",
            Self::Days => "Days",
        }
    }
}

/// The span grouping of numbers: from `start` to `end` in steps of
/// `interval`. Values outside the range fall into the rest group.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct RangeGroup {
    /// The first span opens here.
    pub start: f64,
    /// The last span closes here.
    pub end: f64,
    /// The width of one span.
    pub interval: f64,
}

/// How a cache field's values are grouped for the report: Excel's date and
/// number grouping, the parts the report asks for, or groups of chosen
/// items.
///
/// A grouped field keeps its own values; the report derives a level per
/// date part from them, senior parts first, or folds numbers into spans of
/// `range`, values outside falling into the rest group. `parent` is the
/// field whose values the levels come from, which is how a foreign file
/// spells the extra fields it adds per level: the base field carries the
/// finest part itself, and one field per coarser part points at it through
/// `parent`. A calculated field cannot be grouped.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Grouping {
    /// The parts of a date grouped over, senior first. Empty for a span
    /// grouping of numbers.
    pub parts: Vec<DatePart>,
    /// The span grouping of numbers, when this is one.
    pub range: Option<RangeGroup>,
    /// The field whose values the parts or spans are taken from; `None`
    /// groups this field's own values.
    pub parent: Option<u32>,
    /// A grouping of chosen items, Excel's Group Selection: each value of
    /// `parent`, as text, beside the group it falls in. A value not listed
    /// stands in a group of its own. Without parts or a range.
    pub discrete: Vec<(String, String)>,
}

/// One column of the source data, as the cache describes it.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct CacheField {
    /// The heading it took its name from.
    pub name: String,
    /// Number format of its values, as an index into the stylesheet.
    pub number_format: Option<u32>,
    /// The distinct values the cache remembers for it, when it lists them.
    /// A cache written with `saveData="false"` lists none. A blank (`<m/>`)
    /// is an empty string in its place, since the indexes of reports and
    /// slicers count it; a field whose only item is a blank lists none.
    pub shared_items: Vec<String>,
    /// The shared items the source no longer has, as text: a refresh keeps
    /// them in their places, so a slicer's buttons and a report's items,
    /// which point at shared items by index, still mean the same ones. The
    /// report does not show them. The file marks them `u="1"`, and the
    /// report's items `m="1"`, as Excel does while the cache's
    /// `missingItemsLimit` is unset.
    pub missing_items: Vec<String>,
    /// A calculated field's formula, without the leading `=`: arithmetic -
    /// `+`, `-`, `*`, `/`, parentheses, numbers - over the other fields'
    /// values of the same row, named as the cache names them. A name with a
    /// space or a quote stands in apostrophes, `''` inside for the quote
    /// itself. Worksheet functions and comparisons, as Excel allows them
    /// (`IF(Sales>100, Sales*0.1, 0)`), are computed by the formula engine:
    /// without the `formulas` feature a report that shows such a field is
    /// refused.
    pub formula: Option<String>,
    /// How the field's values are grouped for the report, when they are.
    pub grouping: Option<Grouping>,
}

/// The data behind one or more pivot tables.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct PivotCache {
    /// The id the workbook gives it, which is what a report points at.
    pub id: u32,
    /// Where the data came from.
    pub source: CacheSource,
    /// The columns of that data.
    pub fields: Vec<CacheField>,
    /// Package path of the definition part this was read from; empty for a
    /// cache made in code.
    ///
    /// The workbook has to name its caches in `<pivotCaches>`, and each entry
    /// points at a part, so the path is what ties the two together when the
    /// workbook is written again.
    pub definition_part: String,
    /// The id slicers know the cache by: `pivotCacheId` of
    /// `x14:pivotCacheDefinition`, which a slicer cache's `x14:tabular`
    /// names. `None` for a cache no slicer has been made on.
    pub slicer_id: Option<u32>,
    /// The cache as it was read, to compare with; `None` for one made in code.
    pub origin: Option<Box<Self>>,
}

impl PivotCache {
    /// Whether the cache still says what it said when it was read.
    #[must_use]
    pub fn is_unchanged(&self) -> bool {
        self.origin.as_deref().is_some_and(|read| {
            read.id == self.id
                && read.source == self.source
                && read.fields == self.fields
                && read.definition_part == self.definition_part
                && read.slicer_id == self.slicer_id
        })
    }
}
