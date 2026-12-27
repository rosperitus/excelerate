//! Laying a pivot table's report out in the cells: what Excel's Refresh does.
//!
//! The report is built from its definition ([`PivotTable`]) and the source
//! range its cache names, and written as plain values - labels and numbers,
//! no formulas - in the form each row field asks for ([`PivotForm`], compact
//! by default, as Excel creates it). In the **tabular** form:
//!
//! - each row field has a label column of its own, its name over it; an
//!   item's label stands on the first row of its group only;
//! - an outer row field with `default_subtotal` gets a subtotal row under
//!   each of its groups, labelled "North Total" in that field's column;
//! - column fields go the same way across: their names in the top row, their
//!   items one header row per field under it;
//! - with two or more value fields the values field (`-2`) goes on the
//!   columns, as Excel puts it, unless the definition already places it;
//! - a grand total row when `column_grand_totals`, a grand total column when
//!   `row_grand_totals`, which is how Excel reads the two flags.
//!
//! A field keeps the order of its items ([`PivotField::items`]) and new ones
//! go last, as Excel's refresh does; a field with none yet, or one sorted
//! by [`PivotSort`], sorts them ascending the way Excel's pivot does:
//! numbers, then text without regard to case - months and weekdays first,
//! in the calendar's order, as Excel's built-in custom lists put them -
//! then `FALSE`/`TRUE`, then errors, blanks last. Text items that differ
//! only in case are one item, spelled as first seen. The cache's shared
//! items keep their places too, as a slicer's items point at them by index:
//! one the source no longer has stays where it was, listed in
//! [`CacheField::missing_items`] and left out of the report.
//!
//! A **calculated field** works on any axis: in the values area its
//! formula is applied to the sums of the fields it names, as Excel does, on
//! the other axes it groups by its distinct computed
//! values. The formula over the other fields of the same row is
//! [`CacheField::formula`], and [`eval_pivot_formula`] evaluates one for the
//! application: arithmetic directly, functions and comparisons through the
//! formula engine (feature `formulas`).
//!
//! A **grouped** field spreads over the axis: a date grouping ([`Grouping`])
//! contributes one level per part, senior parts first, a number grouping
//! one span level, values outside the range falling into the rest group.
//! The labels of the levels come from [`PivotCaptions`], which carries the
//! words an English Excel writes.
//!
//! The compact and outline forms ([`PivotForm`]) give each group a row of
//! its own, with its subtotal on it unless `subtotals_below`; a compact
//! field hands its label column on to the next field.
//!
//! A **grouping of chosen items** ([`Grouping::discrete`](crate::model::pivot::Grouping::discrete)) gives its field a
//! column of the groups' labels, an item in no group standing as itself; it
//! goes on an axis or into the values like any field. Items **unticked** in
//! a field's filter ([`PivotField::hidden_items`]) leave their records out,
//! totals included, as a page filter's one item does; a field off the
//! report filters too, which is how a slicer on it filters in Excel. The **page filters**
//! stand above the report, a row each and a blank row under them, and a
//! report too near the top moves down to make room.
//!
//! ponytail: a calculated field summarised by anything but a sum is
//! computed row by row; `show_all`, number formats on the values, sorting by value, grouping over
//! seconds, minutes or hours and a day grouping with a step above one day
//! are not laid out; items unticked in a grouped field's own items are
//! lost on write, as the writer lists its items from shared ones. Excel
//! lays the report out again on open anyway, as the writer marks the cache
//! `refreshOnLoad`.

use super::series::LISTS;
use crate::coordinate::{CellRef, Col, Range, Row};
use crate::error::{CellError, Error, Result};
use crate::model::chart::{ChartText, DataSource};
use crate::model::pivot::{
    CacheField, DatePart, PivotAxis, PivotField, PivotForm, PivotSort, PivotTable, RangeGroup,
    Subtotal,
};
use crate::model::{CellValue, Spreadsheet, Worksheet};
use crate::shared::date::{self, Epoch};
use std::cmp::Ordering;

/// The index the format gives the values field on an axis.
const VALUES: i32 = -2;

/// Most source cells a refresh reads: Excel's own limit is a million rows,
/// and this leaves room for a few dozen fields of them.
const MAX_SOURCE_CELLS: usize = 50_000_000;

/// The words a report is laid out with. `{}` in a template stands for the
/// field or item name. [`Default`] is what an English Excel writes; the
/// caller passes another language, which this crate does not know.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PivotCaptions {
    /// The grand total's label: "Grand Total".
    pub grand_total: String,
    /// The header over a compact form's labels: "Row Labels".
    pub row_labels: String,
    /// The header over the column labels when the first column field is in
    /// compact form: "Column Labels".
    pub column_labels: String,
    /// A subtotal's label: "{} Total", the item in place of `{}`.
    pub total: String,
    /// A grand total of one value field, when the values field shares the
    /// axis: "Total {}", the value field's caption in place of `{}`.
    pub total_of: String,
    /// What an empty source cell is shown as: "(blank)".
    pub blank: String,
    /// The values field's name, over the value fields' captions: "Values".
    pub values: String,
    /// The caption of a value field nobody named, per function, the source
    /// field's name in place of `{}`: "Sum of {}".
    pub sum: String,
    /// "Count of {}".
    pub count: String,
    /// "Average of {}".
    pub average: String,
    /// "Max of {}".
    pub max: String,
    /// "Min of {}".
    pub min: String,
    /// "Product of {}".
    pub product: String,
    /// "Count of {}", as Excel names a count of numbers too.
    pub count_nums: String,
    /// `"StdDev of {}"`.
    pub std_dev: String,
    /// `"StdDevp of {}"`.
    pub std_dev_p: String,
    /// "Var of {}".
    pub var: String,
    /// "Varp of {}".
    pub var_p: String,
    /// The header over a year level's labels: "Years".
    pub years: String,
    /// The header over a quarter level's labels: "Quarters".
    pub quarters: String,
    /// The header over a month level's labels: "Months".
    pub months: String,
    /// The header over a day level's labels: "Days".
    pub days: String,
    /// A quarter item's label, the number in place of `{}`: "Qtr1".
    pub quarter: String,
    /// What a value outside a span grouping's range is shown as: "(other)".
    pub other: String,
    /// A month item's label, January first: "Jan", "Feb", ...
    pub month_names: Vec<String>,
    /// What a page filter showing every item shows: "(All)".
    pub all: String,
    /// What a page filter showing several items shows: "(Multiple Items)".
    pub multiple_items: String,
}

/// The English month labels, for a caller that passed fewer than twelve.
const MONTH_NAMES: [&str; 12] = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
];

impl Default for PivotCaptions {
    fn default() -> Self {
        Self {
            grand_total: "Grand Total".into(),
            row_labels: "Row Labels".into(),
            column_labels: "Column Labels".into(),
            total: "{} Total".into(),
            total_of: "Total {}".into(),
            blank: "(blank)".into(),
            values: "Values".into(),
            sum: "Sum of {}".into(),
            count: "Count of {}".into(),
            average: "Average of {}".into(),
            max: "Max of {}".into(),
            min: "Min of {}".into(),
            product: "Product of {}".into(),
            count_nums: "Count of {}".into(),
            std_dev: "StdDev of {}".into(),
            std_dev_p: "StdDevp of {}".into(),
            var: "Var of {}".into(),
            var_p: "Varp of {}".into(),
            years: "Years".into(),
            quarters: "Quarters".into(),
            months: "Months".into(),
            days: "Days".into(),
            quarter: "Qtr{}".into(),
            other: "(other)".into(),
            month_names: MONTH_NAMES.iter().map(|m| (*m).into()).collect(),
            all: "(All)".into(),
            multiple_items: "(Multiple Items)".into(),
        }
    }
}

impl PivotCaptions {
    /// A month item's label, January first.
    fn month_name(&self, month: u32) -> &str {
        let at = month.saturating_sub(1).min(11) as usize;
        self.month_names
            .get(at)
            .map_or(MONTH_NAMES[at], String::as_str)
    }

    /// The header over a date part's labels: "Years" for the years.
    fn part_name(&self, part: DatePart) -> &String {
        match part {
            DatePart::Years => &self.years,
            DatePart::Quarters => &self.quarters,
            DatePart::Months => &self.months,
            DatePart::Days => &self.days,
        }
    }

    const fn function(&self, f: Subtotal) -> &String {
        match f {
            Subtotal::Sum => &self.sum,
            Subtotal::Count => &self.count,
            Subtotal::Average => &self.average,
            Subtotal::Max => &self.max,
            Subtotal::Min => &self.min,
            Subtotal::Product => &self.product,
            Subtotal::CountNums => &self.count_nums,
            Subtotal::StdDev => &self.std_dev,
            Subtotal::StdDevP => &self.std_dev_p,
            Subtotal::Var => &self.var,
            Subtotal::VarP => &self.var_p,
        }
    }
}

fn fill(template: &str, name: &str) -> String {
    template.replacen("{}", name, 1)
}

/// Lays out pivot table `table` of sheet `sheet` from its source data, and
/// returns the cells the report now covers.
///
/// The old report's cells are cleared and the new one written from the same
/// top-left corner. The definition is brought up to date the way Excel's
/// Refresh does it: `location`, `first_data_row`, `first_data_col`, a caption
/// for each value field without one, the values field placed or dropped, each
/// field's axis; and its cache takes the source's headings as field names and
/// the items of the fields on an axis as shared items.
///
/// The fields of the report that sit on an axis, and the source columns the
/// report reads: everything the definition names, except the fields with no
/// column of their own - a calculated field computes one, a level of a
/// grouping derives one from its parent's values. A formula's inputs are
/// read even when no axis asks for them, and so are the values a grouping's
/// levels derive from.
fn columns_to_read(
    def: &PivotTable,
    cache_fields: &[CacheField],
    count: usize,
) -> Result<(Vec<usize>, Vec<usize>)> {
    let on_axis: Vec<usize> = def
        .row_fields
        .iter()
        .chain(&def.column_fields)
        .chain(&def.page_fields)
        .filter_map(|&x| usize::try_from(x).ok())
        .collect();
    // A field off the report with items unticked filters too, so its
    // column is read.
    let filtering = def
        .fields
        .iter()
        .enumerate()
        .filter(|(_, f)| !f.hidden_items.is_empty())
        .map(|(i, _)| i);
    let used: Vec<usize> = on_axis
        .iter()
        .copied()
        .chain(
            def.data_fields
                .iter()
                .filter_map(|d| usize::try_from(d.field).ok()),
        )
        .chain(filtering)
        .collect();
    // A field the cache lists items for keeps them up to date even off
    // this report: another report or a slicer may show them.
    let listed = cache_fields
        .iter()
        .enumerate()
        .filter(|(i, f)| *i < count && !f.shared_items.is_empty() && !used.contains(i))
        .map(|(i, _)| i);
    let mut read: Vec<usize> = used
        .iter()
        .copied()
        .chain(listed)
        .filter(|&f| !cache_fields.get(f).is_some_and(is_computed))
        .collect();
    // A formula's inputs are read even when no axis asks for them.
    for (i, field) in cache_fields.iter().enumerate() {
        let Some(text) = field.formula.as_deref() else {
            continue;
        };
        // A formula that does not parse (or has functions, without the
        // formula engine) is refused by a report that shows its field; a
        // field that only feeds a shown one comes out blank.
        let Some(terms) = Terms::parse(text) else {
            if used.contains(&i) {
                return Err(bad(formula_error(field)));
            }
            continue;
        };
        for name in terms.names() {
            if let Some(at) = column_of(name, cache_fields)
                && at < count
                && !read.contains(&at)
            {
                read.push(at);
            }
        }
    }
    // The values a grouping's levels are derived from.
    for grouping in cache_fields.iter().filter_map(|f| f.grouping.as_ref()) {
        if let Some(parent) = grouping
            .parent
            .and_then(|p| usize::try_from(p).ok())
            .filter(|&p| p < count && !read.contains(&p))
        {
            read.push(parent);
        }
    }
    Ok((on_axis, read))
}

/// The source is the cache's sheet and range (the report's own sheet when the
/// cache names none), or its name: a table or a defined name. Its first row
/// names the fields.
///
/// ```
/// use excelerate::edit::{PivotCaptions, refresh_pivot};
/// use excelerate::model::pivot::{CacheField, CacheSource, DataField, PivotCache, PivotTable};
/// use excelerate::model::{Spreadsheet, Worksheet};
/// use excelerate::{CellRef, Range};
///
/// let mut book = Spreadsheet::empty();
/// let mut sheet = Worksheet::new("Data")?;
/// for (row, (region, sales)) in [("Region", 0.0), ("North", 10.0), ("South", 5.0), ("North", 1.0)]
///     .into_iter()
///     .enumerate()
/// {
///     let row = u32::try_from(row).unwrap() + 1;
///     sheet.set_at(row, 1, region)?;
///     if row > 1 {
///         sheet.set_at(row, 2, sales)?;
///     } else {
///         sheet.set_at(row, 2, "Sales")?;
///     }
/// }
/// sheet.pivot_tables.push(PivotTable {
///     name: "Pivot".into(),
///     cache_id: 1,
///     location: Some(Range::parse("D1")?),
///     row_fields: vec![0],
///     data_fields: vec![DataField { field: 1, ..DataField::default() }],
///     row_grand_totals: true,
///     column_grand_totals: true,
///     ..PivotTable::default()
/// });
/// book.add_sheet(sheet)?;
/// book.pivot_caches.push(PivotCache {
///     id: 1,
///     source: CacheSource { range: Some(Range::parse("A1:B4")?), ..CacheSource::default() },
///     ..PivotCache::default()
/// });
///
/// let area = refresh_pivot(&mut book, 0, 0, &PivotCaptions::default())?;
/// assert_eq!(area.to_string(), "D1:E4");
/// let sheet = book.sheet(0).unwrap();
/// let text = |a: &str| sheet.get(CellRef::parse(a).unwrap()).map(|c| c.value.clone());
/// assert_eq!(text("E1"), Some("Sum of Sales".into()));
/// assert_eq!(text("D2"), Some("North".into()));
/// assert_eq!(text("E2"), Some(11.0.into()));
/// assert_eq!(text("D4"), Some("Grand Total".into()));
/// # Ok::<(), excelerate::Error>(())
/// ```
///
/// # Errors
/// [`Error::SheetIndexOutOfRange`] for a sheet the book does not have;
/// [`Error::InvalidRange`] for a report that does not exist, has no location
/// or no cache, a source that cannot be found or has an empty heading, a
/// field index past the cache's fields, a formula that does not compute, a
/// grouping this crate does not lay out, or a report that would leave the
/// sheet or overlap its source. Nothing is changed then.
pub fn refresh_pivot(
    book: &mut Spreadsheet,
    sheet: usize,
    table: usize,
    captions: &PivotCaptions,
) -> Result<Range> {
    let epoch = book.epoch;
    let ws = book
        .sheet(sheet)
        .ok_or(Error::SheetIndexOutOfRange(sheet))?;
    let mut def = ws
        .pivot_tables
        .get(table)
        .ok_or_else(|| bad(format!("sheet {} has no pivot table {table}", ws.title())))?
        .clone();
    let old = def
        .location
        .ok_or_else(|| bad(format!("pivot table {:?} has no location", def.name)))?;
    let cache_at = book
        .pivot_caches
        .iter()
        .position(|c| c.id == def.cache_id)
        .ok_or_else(|| {
            bad(format!(
                "pivot table {:?} reads cache {}, which the workbook does not have",
                def.name, def.cache_id
            ))
        })?;
    let (source_sheet, source) = source_of(book, cache_at, sheet)?;
    let src = book
        .sheet(source_sheet)
        .ok_or(Error::SheetIndexOutOfRange(source_sheet))?;
    let names = headings(src, source)?;
    let count = names.len();
    let mut cache_fields = book.pivot_caches[cache_at].fields.clone();
    let width = count.max(cache_fields.len());

    check_fields(&def, count, cache_fields.len())?;
    check_grouping(&cache_fields, count)?;
    // A foreign file spreads a multi-part grouping over several cache
    // fields: the base carries the finest part, one field per coarser part
    // points at it. For the layout they fold back into the base, which
    // lays every level out as one multi-part grouping; the axis then lists
    // the base once.
    let folded = fold_groupings(&mut def, &mut cache_fields);
    normalise(&mut def, &names, &cache_fields, captions);
    let (on_axis, read) = columns_to_read(&def, &cache_fields, count)?;
    let mut data = records(src, source, width, &read)?;
    let height = data.iter().map(Vec::len).max().unwrap_or(0);
    calculated_columns(&mut data, &cache_fields, height);
    discrete_columns(&mut data, &cache_fields, epoch);

    // The axes as the report lays them out: a grouped field contributes one
    // level per part, senior first, or one span level; the columns they
    // need grow onto `data`.
    let mut plans = Plans::build(&def, &cache_fields, &names, captions, epoch, &mut data);
    plans.order(&mut def, &cache_fields, &data, epoch);

    // The page filters, and the cache's items for every field on an axis.
    let shared = shared_items(&on_axis, &cache_fields, &data, count, epoch);
    let kept = filter(&mut def, &plans, &data, height, epoch);

    let layout = Layout::new(&def, &plans, &data, &kept);
    let rows = layout.header_rows + layout.rows.len();
    let cols = layout.label_cols + layout.cols.len();
    // The page filters stand above the report, a row each and a blank row
    // under them; a report too near the top moves down to make room.
    let pages = page_cells(&def, &plans, &data, &names, &cache_fields, captions);
    let (page_start, area) = place(old, pages.len(), rows, cols)
        .ok_or_else(|| bad(format!("pivot table {:?} would leave the sheet", def.name)))?;
    let start = area.start;
    let whole = Range::new(page_start, area.end);
    if source_sheet == sheet && whole.intersects(&source) {
        return Err(bad(format!(
            "pivot table {:?} would overlap its source {source}",
            def.name
        )));
    }
    let cells = layout.cells(&def, &data, captions, &plans, &formulas_of(&cache_fields));
    let feed = ChartFeed::new(&layout, &def, captions);

    def.location = Some(area);
    def.first_data_row = u32::try_from(layout.header_rows).unwrap_or(u32::MAX);
    def.first_data_col = u32::try_from(layout.label_cols).unwrap_or(u32::MAX);
    let cache = &mut book.pivot_caches[cache_at];
    let old_fields = std::mem::take(&mut cache.fields);
    let fields = cache_fields_after(old_fields, names, shared, &data, epoch);
    // A page filter's label is the field's own name when it has one.
    let field_names: Vec<String> = fields
        .iter()
        .map(|f| f.name.clone())
        .chain(def.fields.iter().filter_map(|f| f.name.clone()))
        .collect();
    cache.fields = fields;

    let ws = book
        .sheet_mut(sheet)
        .ok_or(Error::SheetIndexOutOfRange(sheet))?;
    for row in old.start.row.index()..=old.end.row.index() {
        for col in old.start.col.index()..=old.end.col.index() {
            if let (Some(row), Some(col)) = (Row::new(row), Col::new(col)) {
                ws.remove(CellRef::new(col, row));
            }
        }
    }
    clear_old_pages(ws, old, &field_names);
    let pages = pages
        .into_iter()
        .enumerate()
        .flat_map(|(i, (label, shown))| {
            [(i, 0, label), (i, 1, shown)].map(|(r, c, v)| (offset(page_start, r, c), v))
        });
    let report = cells.into_iter().map(|(r, c, v)| (offset(start, r, c), v));
    for (at, value) in pages.chain(report) {
        if let Some(at) = at {
            ws.set(at, value);
        }
    }
    unfold(&mut def, &folded);
    ws.pivot_tables[table] = def;
    feed.apply(book, sheet, table, area);
    Ok(area)
}

/// What a pivot chart shows of a laid out report, as Excel draws it: a
/// category per leaf row and a series per leaf column, no subtotal or grand
/// total among them.
struct ChartFeed {
    /// Each leaf row: its line in the report and its labels, senior first.
    rows: Vec<(usize, Vec<String>)>,
    /// Each leaf column: its place in the report and its labels joined.
    cols: Vec<(usize, String)>,
    /// How many rows head the report; a series name references them all,
    /// as Excel's do.
    header_rows: usize,
    /// How many rows follow the headers. Excel references them all, totals
    /// included, and caches the leaves only.
    body_rows: usize,
    /// How many columns hold the row labels.
    label_cols: usize,
}

impl ChartFeed {
    fn new(layout: &Layout, def: &PivotTable, captions: &PivotCaptions) -> Self {
        let label = |step: &Step| match step {
            Step::Item(item) => item.name(captions),
            Step::Data(i) => def
                .data_fields
                .get(*i)
                .and_then(|d| d.name.clone())
                .unwrap_or_default(),
        };
        // An axis with no field has one leaf, which Excel calls "Total".
        let total = fill(&captions.total, "").trim().to_owned();
        let labels = |e: &Entry| -> Vec<String> {
            if e.path.is_empty() {
                vec![total.clone()]
            } else {
                e.path.iter().map(label).collect()
            }
        };
        let leaves = |entries: &[Entry]| -> Vec<(usize, Vec<String>)> {
            entries
                .iter()
                .enumerate()
                .filter(|(_, e)| e.kind == Kind::Leaf)
                .map(|(i, e)| (i, labels(e)))
                .collect()
        };
        Self {
            rows: leaves(&layout.rows)
                .into_iter()
                .map(|(i, l)| (layout.header_rows + i, l))
                .collect(),
            cols: leaves(&layout.cols)
                .into_iter()
                .map(|(i, l)| (layout.label_cols + i, l.join(" - ")))
                .collect(),
            header_rows: layout.header_rows,
            body_rows: layout.rows.len(),
            label_cols: layout.label_cols,
        }
    }

    /// Lays the series of every chart showing report `table` of `sheet`
    /// out again from the report now at `area`. Each series keeps the look
    /// of the one that stood in its place; one past those gets the defaults.
    fn apply(&self, book: &mut Spreadsheet, sheet: usize, table: usize, area: Range) {
        let mut charts = Vec::new();
        for (s, ws) in book.sheets().iter().enumerate() {
            for (c, chart) in ws.charts.iter().enumerate() {
                let source = chart.pivot_source.as_ref();
                if source.and_then(|p| p.locate(book)) == Some((sheet, table)) {
                    let prefix = chart.origin.as_ref().map_or("c", |o| o.prefix.as_str());
                    charts.push((s, c, self.series(book, sheet, area, prefix)));
                }
            }
        }
        for (s, c, series) in charts {
            let Some(chart) = book.sheet_mut(s).and_then(|ws| ws.charts.get_mut(c)) else {
                continue;
            };
            if chart.plots.is_empty() {
                continue;
            }
            // Each series goes back to the plot its place was in, so a
            // combination chart stays one; the rest join the last plot.
            let mut homes = Vec::new();
            let mut old = Vec::new();
            for (p, plot) in chart.plots.iter_mut().enumerate() {
                homes.extend(std::iter::repeat_n(p, plot.series.len()));
                old.append(&mut plot.series);
            }
            let last = chart.plots.len() - 1;
            for (k, (name, categories, values)) in series.into_iter().enumerate() {
                let mut one = old.get(k).cloned().unwrap_or_default();
                let format_code = match &one.values {
                    Some(DataSource::Numbers { format_code, .. }) => format_code.clone(),
                    _ => None,
                };
                let index = u32::try_from(k).unwrap_or(u32::MAX);
                one.index = index;
                one.order = index;
                one.name = Some(name);
                one.categories = Some(categories);
                one.values = Some(match values {
                    DataSource::Numbers {
                        formula,
                        count,
                        points,
                        ..
                    } => DataSource::Numbers {
                        formula,
                        format_code,
                        count,
                        points,
                    },
                    other => other,
                });
                let home = homes.get(k).copied().unwrap_or(last);
                chart.plots[home].series.push(one);
            }
        }
    }

    /// The series the report at `area` gives: name, categories and values.
    fn series(
        &self,
        book: &Spreadsheet,
        sheet: usize,
        area: Range,
        prefix: &str,
    ) -> Vec<(ChartText, DataSource, DataSource)> {
        // A report with nothing to show draws no series.
        let Some(ws) = book.sheet(sheet).filter(|_| !self.rows.is_empty()) else {
            return Vec::new();
        };
        let at = |r: usize, c: usize| offset(area.start, r, c);
        let quoted = super::quote_sheet_name(ws.title());
        let reference = |from: Option<CellRef>, to: Option<CellRef>| {
            let cell = |c: CellRef| format!("${}${}", c.col.to_letters(), c.row.one_based());
            match (from, to) {
                (Some(a), Some(b)) if a == b => format!("{quoted}!{}", cell(a)),
                (Some(a), Some(b)) => format!("{quoted}!{}:{}", cell(a), cell(b)),
                _ => String::new(),
            }
        };
        let (top, bottom) = (
            self.header_rows,
            self.header_rows + self.body_rows.saturating_sub(1),
        );
        let count = u32::try_from(self.rows.len()).unwrap_or(u32::MAX);
        let depth = self.rows.iter().map(|r| r.1.len()).max().unwrap_or(1);
        let cat_formula = reference(at(top, 0), at(bottom, self.label_cols.saturating_sub(1)));
        let categories = if depth > 1 {
            DataSource::Levels {
                markup: levels_markup(prefix, &cat_formula, &self.rows, depth),
                formula: Some(cat_formula),
            }
        } else {
            DataSource::Strings {
                formula: Some(cat_formula),
                count: Some(count),
                points: (0u32..)
                    .zip(&self.rows)
                    .map(|(i, r)| (i, r.1.first().cloned().unwrap_or_default()))
                    .collect(),
            }
        };
        self.cols
            .iter()
            .map(|(col, name)| {
                let points = (0u32..)
                    .zip(&self.rows)
                    .filter_map(|(i, (row, _))| match ws.get(at(*row, *col)?)?.value {
                        CellValue::Number(n) => Some((i, n)),
                        _ => None,
                    })
                    .collect();
                (
                    ChartText::Reference {
                        formula: reference(
                            at(0, *col),
                            at(self.header_rows.saturating_sub(1), *col),
                        ),
                        cache: Some(name.clone()),
                    },
                    categories.clone(),
                    DataSource::Numbers {
                        formula: Some(reference(at(top, *col), at(bottom, *col))),
                        format_code: None,
                        count: Some(count),
                        points,
                    },
                )
            })
            .collect()
    }
}

/// Categories of several levels as Excel caches them: the innermost level
/// first with a label per point, each outer one with a label where its
/// group starts.
fn levels_markup(p: &str, formula: &str, rows: &[(usize, Vec<String>)], depth: usize) -> String {
    use core::fmt::Write as _;
    use quick_xml::escape::escape;
    let p = if p.is_empty() {
        String::new()
    } else {
        format!("{p}:")
    };
    let mut out = format!(
        "<{p}multiLvlStrRef><{p}f>{}</{p}f><{p}multiLvlStrCache><{p}ptCount val=\"{}\"/>",
        escape(formula),
        rows.len()
    );
    for level in (0..depth).rev() {
        let _ = write!(out, "<{p}lvl>");
        for (i, (_, labels)) in rows.iter().enumerate() {
            let starts =
                i == 0 || level + 1 == depth || rows[i - 1].1.get(..=level) != labels.get(..=level);
            if let (true, Some(label)) = (starts, labels.get(level)) {
                let _ = write!(
                    out,
                    "<{p}pt idx=\"{i}\"><{p}v>{}</{p}v></{p}pt>",
                    escape(label.as_str())
                );
            }
        }
        let _ = write!(out, "</{p}lvl>");
    }
    let _ = write!(out, "</{p}multiLvlStrCache></{p}multiLvlStrRef>");
    out
}

/// One level a field on an axis contributes: the column its labels come
/// from and the header over them.
struct Slot {
    /// The field it lays out; `usize::MAX` for the values field.
    field: usize,
    /// The place of the column in the data.
    column: usize,
    /// The header the labels sit under.
    header: String,
    /// The field's Report Layout; the values field takes its axis's.
    form: PivotForm,
    /// Whether the field's subtotals go under its groups.
    below: bool,
}

/// The axes as the report lays them out. A field with a grouping
/// contributes one entry per level - date parts senior first, or one span
/// level - and the entries carry the columns the levels were derived into.
struct Plans {
    rows: Vec<Slot>,
    /// `-2` where the values field sits, a level's column elsewhere.
    row_list: Vec<i32>,
    /// Whether each entry gets a subtotal when a deeper level follows.
    row_subtotals: Vec<bool>,
    cols: Vec<Slot>,
    col_list: Vec<i32>,
    col_subtotals: Vec<bool>,
    /// Each page field's own level column, in the order the definition
    /// lists the fields.
    pages: Vec<usize>,
    /// Per column of the data, each record's place in the order its field
    /// shows its items; empty for a column sorted as items compare.
    ranks: Vec<Vec<u32>>,
}

impl Plans {
    fn build(
        def: &PivotTable,
        cache_fields: &[CacheField],
        names: &[String],
        captions: &PivotCaptions,
        epoch: Epoch,
        data: &mut Vec<Vec<Item>>,
    ) -> Self {
        let (rows, row_list, row_subtotals) = expand_axis(
            &def.row_fields,
            def,
            cache_fields,
            names,
            captions,
            epoch,
            data,
        );
        let (cols, col_list, col_subtotals) = expand_axis(
            &def.column_fields,
            def,
            cache_fields,
            names,
            captions,
            epoch,
            data,
        );
        let (page_slots, _, _) = expand_axis(
            &def.page_fields,
            def,
            cache_fields,
            names,
            captions,
            epoch,
            data,
        );
        let pages = page_slots.iter().map(|slot| slot.column).collect();
        Self {
            rows,
            row_list,
            row_subtotals,
            cols,
            col_list,
            col_subtotals,
            pages,
            ranks: Vec::new(),
        }
    }

    /// Orders the items of each plain field on the rows or the columns as
    /// its definition says (see [`PivotField::items`]), and records the
    /// order in the definition.
    fn order(
        &mut self,
        def: &mut PivotTable,
        cache_fields: &[CacheField],
        data: &[Vec<Item>],
        epoch: Epoch,
    ) {
        self.ranks = vec![Vec::new(); data.len()];
        // A page filter's items are listed too, for its drop-down.
        let pages = def
            .page_fields
            .iter()
            .zip(&self.pages)
            .filter_map(|(&f, &column)| Some((usize::try_from(f).ok()?, column)));
        let slots: Vec<(usize, usize)> = self
            .rows
            .iter()
            .chain(&self.cols)
            .map(|slot| (slot.field, slot.column))
            .chain(pages)
            .collect();
        for (f, at) in slots {
            let (Some(field), Some(column)) = (def.fields.get_mut(f), data.get(f)) else {
                continue;
            };
            // A grouping's levels keep their own order, which the file
            // writes from the grouping.
            if at != f || cache_fields.get(f).is_some_and(|c| c.grouping.is_some()) {
                field.items.clear();
                continue;
            }
            let shown = match field.sort {
                PivotSort::Manual => arranged(column, &field.items, epoch),
                PivotSort::Ascending => arranged(column, &[], epoch),
                PivotSort::Descending => {
                    let mut items = arranged(column, &[], epoch);
                    items.reverse();
                    items
                }
            };
            let mut sorted: Vec<(&Item, u32)> = shown.iter().zip(0..).collect();
            sorted.sort_by(|a, b| a.0.cmp(b.0));
            self.ranks[f] = column
                .iter()
                .map(|item| {
                    sorted
                        .binary_search_by(|(other, _)| other.cmp(item))
                        .map_or(u32::MAX, |at| sorted[at].1)
                })
                .collect();
            field.items = shown.iter().map(Item::text).collect();
        }
    }
}

/// Expands one axis's fields into their entries: a field with a grouping
/// becomes one entry per level, any other field stands for its own column
/// (a grouping of chosen items included: its column is made beforehand),
/// and the values field's `-2` rides along as it is. The derived columns
/// the levels need grow onto `data`.
fn expand_axis(
    list: &[i32],
    def: &PivotTable,
    cache_fields: &[CacheField],
    names: &[String],
    captions: &PivotCaptions,
    epoch: Epoch,
    data: &mut Vec<Vec<Item>>,
) -> (Vec<Slot>, Vec<i32>, Vec<bool>) {
    let mut slots = Vec::new();
    let mut entries = Vec::new();
    let mut subtotals = Vec::new();
    for &x in list {
        let Ok(f) = usize::try_from(x) else {
            // The values field: its header is the word for it, and the
            // axis's entries know `-2` on their own.
            slots.push(Slot {
                field: usize::MAX,
                column: usize::MAX,
                header: captions.values.clone(),
                // Its axis's form, or the rows' when it stands alone.
                form: list
                    .iter()
                    .chain(&def.row_fields)
                    .find_map(|&x| def.fields.get(usize::try_from(x).ok()?))
                    .map_or(PivotForm::Compact, |field| field.form),
                below: false,
            });
            entries.push(x);
            subtotals.push(false);
            continue;
        };
        let subtotal = def
            .fields
            .get(f)
            .is_some_and(|field| field.default_subtotal);
        let form = def
            .fields
            .get(f)
            .map_or(PivotForm::Compact, |field| field.form);
        let below = def.fields.get(f).is_some_and(|field| field.subtotals_below);
        // The field's own name, as Field Settings set it, else its heading.
        let own_header = || {
            def.fields
                .get(f)
                .and_then(|field| field.name.clone())
                .or_else(|| names.get(f).cloned())
                .unwrap_or_else(|| captions.values.clone())
        };
        let slot = |column, header| Slot {
            field: f,
            column,
            header,
            form,
            below,
        };
        let Some(grouping) = cache_fields
            .get(f)
            .and_then(|field| field.grouping.as_ref())
            .filter(|g| g.discrete.is_empty())
        else {
            slots.push(slot(f, own_header()));
            entries.push(x);
            subtotals.push(subtotal);
            continue;
        };
        // The values the levels are derived from: another field's, when the
        // field is a level of a foreign file's grouping, else its own.
        let source = grouping
            .parent
            .and_then(|p| usize::try_from(p).ok())
            .unwrap_or(f);
        let values = data.get(source).cloned().unwrap_or_default();
        // The parts of a grouping made in this crate carry every level, and
        // their headers are the words for the parts; a field of a foreign
        // file carries one level, under the field's own name, as Excel
        // spells it.
        let multi = grouping.parent.is_none() && grouping.parts.len() > 1;
        if let Some(range) = &grouping.range {
            let column = data.len();
            data.push(span_column(&values, range, &captions.other));
            slots.push(slot(column, own_header()));
            entries.push(level_index(column));
            subtotals.push(subtotal);
        }
        let mut parts = grouping.parts.clone();
        parts.sort();
        for part in parts {
            // A foreign file's level field keeps its own subtotal flag.
            let level_field = cache_fields.iter().position(|c| {
                c.grouping.as_ref().is_some_and(|g| {
                    g.parent.and_then(|p| usize::try_from(p).ok()) == Some(f)
                        && g.parts.contains(&part)
                })
            });
            let subtotal = level_field
                .and_then(|i| def.fields.get(i))
                .map_or(subtotal, |field| field.default_subtotal);
            let column = data.len();
            data.push(part_column(&values, part, epoch, captions));
            let header = if multi {
                captions.part_name(part).clone()
            } else {
                own_header()
            };
            slots.push(slot(column, header));
            entries.push(level_index(column));
            subtotals.push(subtotal);
        }
    }
    (slots, entries, subtotals)
}

/// The place of a derived column on an axis. The columns a report derives
/// are counted in tens, far below what `i32` holds.
fn level_index(column: usize) -> i32 {
    i32::try_from(column).unwrap_or(i32::MAX)
}

/// The records the filters let through: a page filter's one item, and the
/// items unticked in any field, on the report or off it. A page filter whose item the
/// source no longer has shows everything again, as in Excel. A grouped
/// field filters on its finest level, and its page filter on its
/// senior-most. What is kept is spelled again as the layout spells the
/// items, so the cache's shared items, written from the same, find them.
fn filter(
    def: &mut PivotTable,
    plans: &Plans,
    data: &[Vec<Item>],
    height: usize,
    epoch: Epoch,
) -> Vec<usize> {
    let item = |column: usize, r: usize| data.get(column).and_then(|c| c.get(r));
    let mut kept: Vec<usize> = (0..height).collect();
    for (i, &p) in def.page_fields.iter().enumerate() {
        let Ok(p) = usize::try_from(p) else {
            continue;
        };
        let Some(&column) = plans.pages.get(i) else {
            continue;
        };
        let field = &mut def.fields[p];
        if let Some(wanted) = field.page_item.take() {
            let shown = |r: usize| item(column, r).is_some_and(|it| same_item(it, &wanted, epoch));
            if let Some(first) = (0..height).find(|&r| shown(r)) {
                field.page_item = item(column, first).map(Item::text);
                kept.retain(|&r| shown(r));
            }
        }
    }
    // Each field's finest level: the last slot it has on an axis.
    let mut columns: Vec<(usize, usize)> = Vec::new();
    for slot in plans.rows.iter().chain(&plans.cols) {
        match columns.iter_mut().find(|(f, _)| *f == slot.field) {
            Some(entry) => entry.1 = slot.column,
            None => columns.push((slot.field, slot.column)),
        }
    }
    for (&p, &column) in def.page_fields.iter().zip(&plans.pages) {
        if let Ok(p) = usize::try_from(p) {
            columns.push((p, column));
        }
    }
    // A field off the report filters by its own column, as a slicer on it
    // does in Excel.
    for (f, field) in def.fields.iter().enumerate() {
        if !field.hidden_items.is_empty() && f < data.len() && !columns.iter().any(|(c, _)| *c == f)
        {
            columns.push((f, f));
        }
    }
    for (f, column) in columns {
        let Some(field) = def.fields.get_mut(f) else {
            continue;
        };
        if field.hidden_items.is_empty() {
            continue;
        }
        let hidden = |r: usize| {
            item(column, r)
                .is_some_and(|it| field.hidden_items.iter().any(|h| same_item(it, h, epoch)))
        };
        kept.retain(|&r| !hidden(r));
        // The hidden items the source still has, spelled as its items; one
        // it no longer has stays hidden, as its item stays in the cache.
        let mut held = vec![false; field.hidden_items.len()];
        let mut spelled: Vec<String> = Vec::new();
        for it in (0..height).filter_map(|r| item(column, r)) {
            let at = field
                .hidden_items
                .iter()
                .position(|h| same_item(it, h, epoch));
            if let Some(at) = at {
                held[at] = true;
                spelled.push(it.text());
            }
        }
        spelled.sort();
        spelled.dedup();
        let gone = field.hidden_items.iter().zip(&held).filter(|(_, h)| !**h);
        spelled.extend(gone.map(|(text, _)| text.clone()));
        field.hidden_items = spelled;
    }
    kept
}

/// The cache's fields after a refresh: the source's headings, each with the
/// items the report found and what the field had before (format, formula,
/// grouping). The fields past the source's columns - calculated fields, and
/// the level fields a foreign file adds per level of a grouping - keep their
/// places, and so do the indexes that point at them.
fn cache_fields_after(
    old: Vec<CacheField>,
    names: Vec<String>,
    shared: Vec<(Vec<String>, Vec<String>)>,
    data: &[Vec<Item>],
    epoch: Epoch,
) -> Vec<CacheField> {
    let count = names.len();
    let mut fields: Vec<CacheField> = names
        .into_iter()
        .zip(shared)
        .enumerate()
        .map(|(i, (name, (shared_items, missing_items)))| CacheField {
            name,
            number_format: old.get(i).and_then(|f| f.number_format),
            shared_items,
            missing_items,
            formula: old.get(i).and_then(|f| f.formula.clone()),
            grouping: old.get(i).and_then(|f| f.grouping.clone()),
        })
        .collect();
    fields.extend(old.into_iter().skip(count));
    respell_discrete(&mut fields, data, epoch);
    fields
}

/// Where a report of `rows` by `cols` cells goes, with `pages` page
/// filters: the filters' first cell and the report's area. The filters
/// stand above the report, a row each and a blank row under them; a report
/// too near the top moves down to make room. `None` past the sheet's edge.
fn place(old: Range, pages: usize, rows: usize, cols: usize) -> Option<(CellRef, Range)> {
    let above = if pages == 0 { 0 } else { pages + 1 };
    let top = old
        .start
        .row
        .index()
        .saturating_sub(u32::try_from(above).unwrap_or(u32::MAX));
    let page_start = CellRef::new(old.start.col, Row::new(top)?);
    let start = offset(page_start, above, 0)?;
    let end = offset(start, rows - 1, cols - 1)?;
    Some((page_start, Range::new(start, end)))
}

/// The page filters' cells, a pair per filter: the field's name, and the
/// item it shows, or "(All)", or "(Multiple Items)" when it hides some.
///
/// ponytail: a filter left with one item ticked shows "(Multiple Items)",
/// where Excel names the item; counting what is left is a pass over the
/// records per filter.
fn page_cells(
    def: &PivotTable,
    plans: &Plans,
    data: &[Vec<Item>],
    names: &[String],
    cache_fields: &[CacheField],
    captions: &PivotCaptions,
) -> Vec<(CellValue, CellValue)> {
    def.page_fields
        .iter()
        .zip(&plans.pages)
        .filter_map(|(&p, &column)| {
            let p = usize::try_from(p).ok()?;
            let field = def.fields.get(p);
            let name = field
                .and_then(|f| f.name.as_ref())
                .or_else(|| names.get(p))
                .or_else(|| cache_fields.get(p).map(|f| &f.name))?;
            let shown = match field.and_then(|f| f.page_item.as_deref()) {
                Some(wanted) => data
                    .get(column)
                    .and_then(|c| c.iter().find(|it| it.text() == wanted))
                    .map_or_else(|| CellValue::text(wanted), |it| it.cell(captions)),
                None if field.is_some_and(|f| !f.hidden_items.is_empty()) => {
                    CellValue::text(captions.multiple_items.as_str())
                }
                None => CellValue::text(captions.all.as_str()),
            };
            Some((CellValue::text(name.as_str()), shown))
        })
        .collect()
}

/// Clears the page filters a report laid out last time: the rows above it,
/// past a blank one, whose first cell names a field of the cache.
///
/// ponytail: found by the field names, as the model keeps no count of them;
/// a cell above the report that happens to hold a field's name goes too.
fn clear_old_pages(ws: &mut Worksheet, old: Range, names: &[String]) {
    let col = old.start.col;
    let mut row = old.start.row.index().checked_sub(2);
    while let Some(r) = row.and_then(Row::new) {
        let at = CellRef::new(col, r);
        let names_a_field = ws
            .get(at)
            .and_then(|c| c.value.plain_text())
            .is_some_and(|t| names.iter().any(|n| n.eq_ignore_ascii_case(&t)));
        if !names_a_field {
            break;
        }
        ws.remove(at);
        if let Some(next) = col.index().checked_add(1).and_then(Col::new) {
            ws.remove(CellRef::new(next, r));
        }
        row = r.index().checked_sub(1);
    }
}

/// Whether an item is the one a cache's text names: the same text without
/// regard to case, or the same number, a date included, which the cache
/// spells `2024-01-31T00:00:00` where the source holds its serial number.
fn same_item(item: &Item, text: &str, epoch: Epoch) -> bool {
    match item {
        Item::Number(n) => text.parse::<f64>().ok().or_else(|| iso_serial(text, epoch)) == Some(*n),
        _ => item.text().to_lowercase() == text.to_lowercase(),
    }
}

/// The serial number of a date as a cache spells it, `2024-01-31T00:00:00`.
pub(crate) fn iso_serial(text: &str, epoch: Epoch) -> Option<f64> {
    let (day, time) = text.split_once('T')?;
    let mut ymd = day.splitn(3, '-');
    let mut hms = time.splitn(3, ':');
    let dt = date::DateTime {
        year: ymd.next()?.parse().ok()?,
        month: ymd.next()?.parse().ok()?,
        day: ymd.next()?.parse().ok()?,
        hour: hms.next()?.parse().ok()?,
        minute: hms.next()?.parse().ok()?,
        second: hms.next()?.parse().ok()?,
    };
    date::to_serial(dt, epoch).ok()
}

/// The values a grouping of chosen items lists, spelled as the source's
/// items are, which is how the cache's shared items are written: a date the
/// file spelled `2024-01-31T00:00:00` becomes its serial number. A value the
/// source no longer has keeps its spelling.
fn respell_discrete(fields: &mut [CacheField], data: &[Vec<Item>], epoch: Epoch) {
    for field in fields {
        let Some(grouping) = field.grouping.as_mut() else {
            continue;
        };
        let Some(values) = grouping
            .parent
            .and_then(|p| usize::try_from(p).ok())
            .and_then(|p| data.get(p))
        else {
            continue;
        };
        for (value, _) in &mut grouping.discrete {
            if let Some(item) = values.iter().find(|item| same_item(item, value, epoch)) {
                *value = item.text();
            }
        }
    }
}

/// The columns of the groupings of chosen items: each value of the parent
/// field in the label of its group, or as itself where it is in none.
fn discrete_columns(data: &mut [Vec<Item>], fields: &[CacheField], epoch: Epoch) {
    for (f, field) in fields.iter().enumerate() {
        let Some(grouping) = field.grouping.as_ref().filter(|g| !g.discrete.is_empty()) else {
            continue;
        };
        let Some(parent) = grouping.parent.and_then(|p| usize::try_from(p).ok()) else {
            continue;
        };
        let Some(values) = data.get(parent) else {
            continue;
        };
        let column = values
            .iter()
            .map(|item| {
                grouping
                    .discrete
                    .iter()
                    .find(|(value, _)| same_item(item, value, epoch))
                    // A group of one keeps its item, a number among numbers.
                    .filter(|(value, label)| value != label)
                    .map_or_else(|| item.clone(), |(_, label)| Item::Text(label.clone()))
            })
            .collect();
        if let Some(slot) = data.get_mut(f) {
            *slot = column;
        }
    }
}

/// The cache's shared items for every field on an axis, for the base of
/// each grouping of chosen items (it lists the base's items by place, so the
/// base keeps them even off the report) and for every field that listed
/// some, beside the items among them the source no longer has. The items
/// the cache had keep their places, those gone included, which is what a
/// slicer's items point at; new ones follow.
fn shared_items(
    on_axis: &[usize],
    fields: &[CacheField],
    data: &[Vec<Item>],
    count: usize,
    epoch: Epoch,
) -> Vec<(Vec<String>, Vec<String>)> {
    let mut shared = vec![(Vec::new(), Vec::new()); count];
    let listed = fields
        .iter()
        .take(count)
        .enumerate()
        .filter(|(_, f)| !f.shared_items.is_empty() && !is_computed(f))
        .map(|(i, _)| i);
    let bases = fields
        .iter()
        .filter_map(|f| {
            f.grouping
                .as_ref()
                .filter(|g| !g.discrete.is_empty())?
                .parent
        })
        .filter_map(|p| usize::try_from(p).ok());
    for f in on_axis.iter().copied().chain(bases).chain(listed) {
        if let (Some(slot), Some(column)) = (shared.get_mut(f), data.get(f)) {
            let before = fields.get(f).map_or(&[][..], |c| c.shared_items.as_slice());
            *slot = in_place(column, before, epoch);
        }
    }
    shared
}

/// Lists the shared items of field `field` of the cache at `cache` from
/// its source, as a refresh does for a field on an axis: those it had keep
/// their places, new ones follow. `own` is the sheet of a report that reads
/// the cache, where a source without a sheet is. A field past the source's
/// columns is left alone.
pub(crate) fn list_items(
    book: &mut Spreadsheet,
    cache: usize,
    own: usize,
    field: usize,
) -> Result<()> {
    let epoch = book.epoch;
    let (sheet, source) = source_of(book, cache, own)?;
    let src = book
        .sheet(sheet)
        .ok_or(Error::SheetIndexOutOfRange(sheet))?;
    let count = headings(src, source)?.len();
    if field >= count {
        return Ok(());
    }
    let data = records(src, source, count, &[field])?;
    let Some(slot) = book.pivot_caches[cache].fields.get_mut(field) else {
        return Ok(());
    };
    (slot.shared_items, slot.missing_items) = in_place(&data[field], &slot.shared_items, epoch);
    Ok(())
}

/// A column's items with those `before` names in their places, the ones
/// the column no longer has among them, and the rest after them as
/// [`arranged`] orders them; beside it, the items kept that the column no
/// longer has.
fn in_place(column: &[Item], before: &[String], epoch: Epoch) -> (Vec<String>, Vec<String>) {
    let place = places(before, epoch);
    let mut kept: Vec<Option<String>> = vec![None; before.len()];
    let mut new = Vec::new();
    for item in arranged(column, before, epoch) {
        match place(&item).and_then(|at| kept.get_mut(at)) {
            Some(slot) if slot.is_none() => *slot = Some(item.text()),
            _ => new.push(item.text()),
        }
    }
    // `arranged` leaves blanks out; a blank the cache had stays found while
    // the column has one.
    if column.iter().any(Item::is_blank)
        && let Some(slot) = before
            .iter()
            .position(String::is_empty)
            .and_then(|at| kept.get_mut(at))
    {
        slot.get_or_insert_with(String::new);
    }
    let mut missing = Vec::new();
    let mut out: Vec<String> = kept
        .into_iter()
        .zip(before)
        .map(|(found, was)| {
            found.unwrap_or_else(|| {
                missing.push(was.clone());
                was.clone()
            })
        })
        .collect();
    out.extend(new);
    (out, missing)
}

/// Where an item stands in `before`, looked up as `same_item` compares:
/// text without regard to case, numbers by value, dates spelled the
/// cache's way included. The first of equal entries answers.
fn places(before: &[String], epoch: Epoch) -> impl Fn(&Item) -> Option<usize> {
    let mut texts = std::collections::HashMap::new();
    let mut numbers = std::collections::HashMap::new();
    for (at, text) in before.iter().enumerate().rev() {
        texts.insert(text.to_lowercase(), at);
        if let Some(n) = text.parse::<f64>().ok().or_else(|| iso_serial(text, epoch)) {
            numbers.insert(n.to_bits(), at);
        }
    }
    move |item: &Item| {
        match item {
            Item::Number(n) => numbers.get(&n.to_bits()),
            _ => texts.get(&item.text().to_lowercase()),
        }
        .copied()
    }
}

/// A column's distinct items, blanks left out: those `before` names first,
/// in its order, and the rest after them ascending, as Excel lists a new
/// field's items - months and weekdays in the calendar's order, ahead of
/// other text. An item `before` names that the column no longer has is
/// dropped.
fn arranged(column: &[Item], before: &[String], epoch: Epoch) -> Vec<Item> {
    let mut items: Vec<&Item> = column.iter().filter(|i| !i.is_blank()).collect();
    items.sort_by(|a, b| a.cmp(b));
    items.dedup_by(|a, b| a.cmp(b) == Ordering::Equal);
    items.sort_by_key(|i| (i.rank(), listed(i)));
    if !before.is_empty() {
        let place = places(before, epoch);
        items.sort_by_key(|i| place(i).unwrap_or(before.len()));
    }
    items.into_iter().cloned().collect()
}

/// An item's place in the lists Excel sorts by before the alphabet (its
/// built-in custom lists), `usize::MAX` for one in none.
fn listed(item: &Item) -> usize {
    let Item::Text(text) = item else {
        return usize::MAX;
    };
    let text = text.to_lowercase();
    LISTS
        .iter()
        .find_map(|list| {
            let at = list.iter().position(|l| l.to_lowercase() == text)?;
            // Excel's English weekday lists start on Sunday, the Russian
            // ones on Monday, as `LISTS` does. Months come before days.
            Some(match list.len() {
                12 => at,
                _ if list[0].starts_with("Mon") => 12 + (at + 1) % list.len(),
                _ => 12 + at,
            })
        })
        .unwrap_or(usize::MAX)
}

fn bad(message: String) -> Error {
    Error::InvalidRange(message)
}

fn offset(start: CellRef, rows: usize, cols: usize) -> Option<CellRef> {
    let row = start.row.index().checked_add(u32::try_from(rows).ok()?)?;
    let col = start.col.index().checked_add(u32::try_from(cols).ok()?)?;
    Some(CellRef::new(Col::new(col)?, Row::new(row)?))
}

/// Every field the definition names is a column of the source, or a field
/// of the cache that has no column of its own: a calculated field, or a
/// level of another field's grouping.
fn check_fields(def: &PivotTable, count: usize, cache_len: usize) -> Result<()> {
    let listed = def
        .row_fields
        .iter()
        .chain(&def.column_fields)
        .chain(&def.page_fields)
        .copied()
        .filter(|&x| x != VALUES);
    let data_listed = def.data_fields.iter().map(|d| i32::try_from(d.field));
    let in_source = |x: i32| usize::try_from(x).is_ok_and(|x| x < count);
    let in_cache = |x: i32| usize::try_from(x).is_ok_and(|x| x < cache_len);
    for x in listed.map(Ok).chain(data_listed) {
        if !x.is_ok_and(|x| in_source(x) || in_cache(x)) {
            return Err(bad(format!(
                "pivot table {:?} uses field {}, and the source has {count} columns",
                def.name,
                x.map_or_else(|_| "past i32".to_owned(), |x| x.to_string())
            )));
        }
    }
    Ok(())
}

/// A grouping a refresh can lay out: a calculated field cannot be grouped,
/// a level field's parent must be a plain column of the source, a span
/// grouping needs a positive interval, and a grouping needs something to
/// group over.
fn check_grouping(fields: &[CacheField], count: usize) -> Result<()> {
    for (i, field) in fields.iter().enumerate() {
        if field.formula.is_some() && field.grouping.is_some() {
            return Err(bad(format!(
                "cache field {:?} has both a formula and a grouping",
                field.name
            )));
        }
        let Some(grouping) = &field.grouping else {
            continue;
        };
        if let Some(range) = &grouping.range {
            let spans = range.interval.is_finite()
                && range.interval > 0.0
                && range.start.is_finite()
                && range.end.is_finite();
            if !spans {
                return Err(bad(format!(
                    "cache field {:?} groups numbers over a range that is not a range",
                    field.name
                )));
            }
            if !grouping.parts.is_empty() {
                return Err(bad(format!(
                    "cache field {:?} groups numbers and dates at once",
                    field.name
                )));
            }
        }
        let discrete = !grouping.discrete.is_empty();
        if discrete && (!grouping.parts.is_empty() || grouping.range.is_some()) {
            return Err(bad(format!(
                "cache field {:?} groups chosen items and dates or numbers at once",
                field.name
            )));
        }
        if discrete && grouping.parent.is_none() {
            return Err(bad(format!(
                "cache field {:?} groups chosen items of no field",
                field.name
            )));
        }
        if grouping.parts.is_empty() && grouping.range.is_none() && !discrete {
            return Err(bad(format!("cache field {:?} groups nothing", field.name)));
        }
        match grouping.parent {
            Some(parent) => {
                // The parent must be a column of the source with values of
                // its own: not a calculated field, and not a level field of
                // yet another grouping.
                let plain = usize::try_from(parent).is_ok_and(|p| {
                    p < count
                        && fields.get(p).is_some_and(|f| {
                            f.formula.is_none()
                                && f.grouping.as_ref().and_then(|g| g.parent).is_none()
                        })
                });
                if !plain {
                    return Err(bad(format!(
                        "cache field {:?} groups field {parent}, which is not a plain column of the source",
                        field.name
                    )));
                }
            }
            // A grouping without a parent derives its levels from the
            // field's own values, which only a column of the source has.
            None if i >= count => {
                return Err(bad(format!(
                    "cache field {:?} has no column in the source to group",
                    field.name
                )));
            }
            None => {}
        }
    }
    Ok(())
}

/// Whether the field has no column of its own: its values are computed from
/// the other fields of the row, or derived from another field's values.
fn is_computed(field: &CacheField) -> bool {
    field.formula.is_some() || field.grouping.as_ref().is_some_and(|g| g.parent.is_some())
}

/// The column of the field a formula names, without regard to case.
fn column_of(name: &str, fields: &[CacheField]) -> Option<usize> {
    let name = name.to_lowercase();
    fields.iter().position(|f| f.name.to_lowercase() == name)
}

fn formula_error(field: &CacheField) -> String {
    format!(
        "cache field {:?} has a formula that does not compute: {:?}",
        field.name,
        field.formula.as_deref().unwrap_or_default()
    )
}

/// Each field's formula, parsed and bound to the columns it names.
fn formulas_of(fields: &[CacheField]) -> Vec<Option<Terms>> {
    fields
        .iter()
        .map(|field| Terms::parse(field.formula.as_deref()?)?.bind(&|name| column_of(name, fields)))
        .collect()
}

/// The columns of the calculated fields: one per field with a formula,
/// computed row by row from the other fields' values of that row. A formula
/// that names another calculated field waits for that one's column; a
/// formula that cannot compute is an error, which
/// [`refresh_pivot`](crate::edit::refresh_pivot) refuses before anything is
/// laid out.
fn calculated_columns(data: &mut [Vec<Item>], fields: &[CacheField], height: usize) {
    let formulas: Vec<(usize, Terms)> = fields
        .iter()
        .enumerate()
        .filter_map(|(i, field)| {
            field
                .formula
                .as_deref()
                .and_then(Terms::parse)
                .and_then(|t| t.bind(&|name| column_of(name, fields)).map(|t| (i, t)))
        })
        .collect();
    // A column is known when it was read or its field's formula is done;
    // a formula over nothing but known columns can compute.
    let mut done = vec![false; fields.len()];
    for _ in 0..=formulas.len() {
        let mut progressed = false;
        for (i, terms) in &formulas {
            if done[*i] {
                continue;
            }
            let ready = terms.named().iter().all(|&j| {
                data.get(j).is_some_and(|c| !c.is_empty()) || done.get(j).copied().unwrap_or(false)
            });
            if !ready {
                continue;
            }
            let mut column = Vec::with_capacity(height);
            for row in 0..height {
                let value = |at: usize| {
                    data.get(at)
                        .and_then(|c| c.get(row))
                        .and_then(|item| match item {
                            Item::Number(n) => Some(*n),
                            _ => None,
                        })
                };
                column.push(match terms.eval(&value) {
                    Some(n) => Item::Number(n),
                    None => Item::Blank,
                });
            }
            if let Some(slot) = data.get_mut(*i) {
                *slot = column;
            }
            done[*i] = true;
            progressed = true;
        }
        if !progressed {
            break;
        }
    }
}

/// The sheet and range a cache reads.
fn source_of(book: &Spreadsheet, cache: usize, own: usize) -> Result<(usize, Range)> {
    let source = &book.pivot_caches[cache].source;
    if let Some(range) = source.range {
        let sheet = match &source.sheet {
            Some(name) => book
                .sheet_index_by_name(name)
                .ok_or_else(|| bad(format!("pivot source sheet {name:?} does not exist")))?,
            None => own,
        };
        return Ok((sheet, range));
    }
    let Some(name) = source.name.as_deref() else {
        return Err(bad("pivot cache names no source".into()));
    };
    // Excel writes a defined name with its `=` sometimes.
    let name = name.trim_start_matches('=');
    for (index, ws) in book.sheets().iter().enumerate() {
        if let Some(t) = ws.tables.iter().find(|t| {
            t.name.eq_ignore_ascii_case(name) || t.display_name.eq_ignore_ascii_case(name)
        }) {
            let totals = t.totals_row_count.unwrap_or(0);
            let end = t.range.end.row.index().saturating_sub(totals);
            let end = Row::new(end.max(t.range.start.row.index())).unwrap_or(t.range.end.row);
            return Ok((
                index,
                Range::new(t.range.start, CellRef::new(t.range.end.col, end)),
            ));
        }
    }
    let defined = book
        .defined_names
        .iter()
        .filter(|d| d.name.eq_ignore_ascii_case(name))
        .min_by_key(|d| d.sheet.is_some_and(|s| s != own))
        .ok_or_else(|| bad(format!("pivot source {name:?} is not a table or a name")))?;
    let formula = defined.formula.trim_start_matches('=');
    let (sheet, range) = match formula.rsplit_once('!') {
        Some((sheet, range)) => {
            let sheet = sheet
                .strip_prefix('\'')
                .and_then(|s| s.strip_suffix('\''))
                .map_or_else(|| sheet.to_owned(), |s| s.replace("''", "'"));
            let index = book
                .sheet_index_by_name(&sheet)
                .ok_or_else(|| bad(format!("pivot source sheet {sheet:?} does not exist")))?;
            (index, range)
        }
        None => (defined.sheet.unwrap_or(own), formula),
    };
    Ok((sheet, Range::parse(range)?))
}

/// The field names: the source's first row. Excel refuses an empty one and
/// tells two alike apart with a number, "Sales2".
fn headings(sheet: &Worksheet, source: Range) -> Result<Vec<String>> {
    let mut names: Vec<String> = Vec::new();
    for col in source.start.col.index()..=source.end.col.index() {
        let Some(col) = Col::new(col) else { break };
        let at = CellRef::new(col, source.start.row);
        let name = sheet
            .get(at)
            .map(|c| Item::of(&c.value))
            .filter(|i| !i.is_blank())
            .map(|i| i.text())
            .ok_or_else(|| bad(format!("pivot source heading {at} is empty")))?;
        let mut unique = name.clone();
        let mut n = 2;
        while names.iter().any(|x| x.eq_ignore_ascii_case(&unique)) {
            unique = format!("{name}{n}");
            n += 1;
        }
        names.push(unique);
    }
    Ok(names)
}

/// The source's records, a column per field; only the `used` fields are
/// read, the rest left empty. Rows past the sheet's last cell are not read.
fn records(
    sheet: &Worksheet,
    source: Range,
    count: usize,
    used: &[usize],
) -> Result<Vec<Vec<Item>>> {
    let first = source.start.row.index() + 1;
    let last = sheet
        .dimension()
        .map_or(0, |d| d.end.row.index())
        .min(source.end.row.index());
    let height = usize::try_from(last.saturating_add(1).saturating_sub(first)).unwrap_or(0);
    let mut fields: Vec<usize> = used.to_vec();
    fields.sort_unstable();
    fields.dedup();
    if height.saturating_mul(fields.len()) > MAX_SOURCE_CELLS {
        return Err(bad(format!(
            "pivot source {source} is past {MAX_SOURCE_CELLS} cells"
        )));
    }
    let mut out = vec![Vec::new(); count];
    for f in fields {
        let col = u32::try_from(f)
            .ok()
            .and_then(|f| source.start.col.index().checked_add(f))
            .and_then(Col::new);
        let Some(col) = col else { continue };
        out[f] = (first..=last)
            .filter_map(Row::new)
            .map(|row| {
                sheet
                    .get(CellRef::new(col, row))
                    .map_or(Item::Blank, |c| Item::of(&c.value))
            })
            .collect();
    }
    Ok(out)
}

/// Folds the level fields of a foreign grouping back into their base.
///
/// A file written by Excel (or by this crate) spells a grouping over
/// several date parts as one field per coarser part beside the base, whose
/// grouping keeps the finest part alone. The layout derives every level
/// from a multi-part grouping on the base, so the coarser parts move into
/// it and every reference to a level field - on the axes, and the field a
/// page filter sits on - comes back to the base. The level fields stay in
/// the cache: the file spells them back out on write.
///
/// Returns what [`unfold`] needs: the rows, columns and page filters as they
/// were, and the level fields it folded, each with its base.
fn fold_groupings(def: &mut PivotTable, fields: &mut [CacheField]) -> Folded {
    let original = [
        def.row_fields.clone(),
        def.column_fields.clone(),
        def.page_fields.clone(),
    ];
    // The part each level field carries, by the base field it points at.
    let levels: Vec<(usize, usize, DatePart)> = fields
        .iter()
        .enumerate()
        .filter_map(|(i, field)| {
            let grouping = field.grouping.as_ref()?;
            let parent = usize::try_from(grouping.parent?).ok()?;
            let part = (*grouping.parts.first()?).max(*grouping.parts.last()?);
            Some((i, parent, part))
        })
        .collect();
    if levels.is_empty() {
        return (original, Vec::new());
    }
    for (_, base, part) in &levels {
        let Some(grouping) = fields
            .get_mut(*base)
            .and_then(|field| field.grouping.as_mut())
        else {
            continue;
        };
        if !grouping.parts.contains(part) {
            grouping.parts.push(*part);
        }
        grouping.parts.sort();
    }
    let base_of = |x: &mut i32| {
        let Ok(at) = usize::try_from(*x) else {
            return;
        };
        if let Some(&(_, base, _)) = levels.iter().find(|(i, _, _)| *i == at) {
            *x = i32::try_from(base).unwrap_or(*x);
        }
    };
    for list in [
        &mut def.row_fields,
        &mut def.column_fields,
        &mut def.page_fields,
    ] {
        for x in list.iter_mut() {
            base_of(x);
        }
        // A senior level and the base the file listed beside it fold into
        // one entry.
        let mut seen: Vec<i32> = Vec::new();
        list.retain(|&x| {
            x == VALUES
                || !seen.contains(&x) && {
                    seen.push(x);
                    true
                }
        });
    }
    // The item a page filter shows was read off the level field's own
    // `<pivotField>`; it travels with the base now.
    for (_, base_index, _) in &levels {
        if def
            .fields
            .get(*base_index)
            .and_then(|f| f.page_item.as_ref())
            .is_some()
        {
            continue;
        }
        let Some((i, _, _)) = levels.iter().find(|(_, b, _)| *b == *base_index) else {
            continue;
        };
        let item = def.fields.get(*i).and_then(|f| f.page_item.clone());
        if let Some(slot) = def.fields.get_mut(*base_index) {
            slot.page_item = item;
        }
    }
    let folded = levels.into_iter().map(|(i, base, _)| (i, base)).collect();
    (original, folded)
}

/// The axes before [`fold_groupings`] and the level fields it folded.
type Folded = ([Vec<i32>; 3], Vec<(usize, usize)>);

/// Undoes [`fold_groupings`] on the axes of the definition that is kept: the
/// cache still spells the grouping as a level field per coarser part, so
/// every base the fold left on a list stands again for the entries of that
/// list it came from, in their order.
fn unfold(def: &mut PivotTable, (original, folded): &Folded) {
    if folded.is_empty() {
        return;
    }
    let base_of = |x: i32| {
        usize::try_from(x)
            .ok()
            .and_then(|at| folded.iter().find(|(level, _)| *level == at))
            .and_then(|&(_, base)| i32::try_from(base).ok())
            .unwrap_or(x)
    };
    let lists = [
        (&mut def.row_fields, PivotAxis::Row),
        (&mut def.column_fields, PivotAxis::Column),
        (&mut def.page_fields, PivotAxis::Page),
    ];
    for ((list, axis), original) in lists.into_iter().zip(original) {
        let mut out = Vec::with_capacity(original.len());
        for &x in list.iter() {
            let from: Vec<i32> = original
                .iter()
                .copied()
                .filter(|&o| o != VALUES && base_of(o) == x)
                .collect();
            if from.is_empty() {
                out.push(x);
            } else {
                out.extend(from);
            }
        }
        for &x in &out {
            if let Some(field) = usize::try_from(x).ok().and_then(|f| def.fields.get_mut(f)) {
                field.axis = axis;
            }
        }
        *list = out;
    }
}

/// Brings the definition in line with its source, as Excel does on refresh.
fn normalise(
    def: &mut PivotTable,
    names: &[String],
    cache_fields: &[CacheField],
    captions: &PivotCaptions,
) {
    let count = names.len();
    def.fields.resize(
        count.max(cache_fields.len()),
        PivotField {
            default_subtotal: true,
            ..PivotField::default()
        },
    );
    // Two value fields or more need the values field somewhere; fewer have
    // no use for it.
    let placed = def.row_fields.contains(&VALUES) || def.column_fields.contains(&VALUES);
    if def.data_fields.len() >= 2 {
        if !placed {
            def.column_fields.push(VALUES);
        }
    } else {
        def.row_fields.retain(|&x| x != VALUES);
        def.column_fields.retain(|&x| x != VALUES);
    }
    for (i, field) in def.fields.iter_mut().enumerate() {
        let index = i32::try_from(i).unwrap_or(i32::MAX);
        field.axis = if def.row_fields.contains(&index) {
            PivotAxis::Row
        } else if def.column_fields.contains(&index) {
            PivotAxis::Column
        } else if def.page_fields.contains(&index) {
            PivotAxis::Page
        } else {
            PivotAxis::Unused
        };
        field.data_field = def
            .data_fields
            .iter()
            .any(|d| usize::try_from(d.field).is_ok_and(|f| f == i));
    }
    for i in 0..def.data_fields.len() {
        if def.data_fields[i].name.is_some() {
            continue;
        }
        let data = &def.data_fields[i];
        // A calculated field sits past the source's columns: its caption
        // names the cache field, not a heading.
        let source = usize::try_from(data.field)
            .ok()
            .and_then(|f| names.get(f))
            .or_else(|| {
                cache_fields
                    .get(usize::try_from(data.field).unwrap_or(usize::MAX))
                    .map(|f| &f.name)
            })
            .map_or("", String::as_str);
        let name = fill(captions.function(data.subtotal), source);
        let mut unique = name.clone();
        let mut n = 2;
        while def
            .data_fields
            .iter()
            .any(|d| d.name.as_deref() == Some(unique.as_str()))
        {
            unique = format!("{name}{n}");
            n += 1;
        }
        def.data_fields[i].name = Some(unique);
    }
}

/// One source value, as an item of a field or a value to summarise.
#[derive(Debug, Clone)]
enum Item {
    Number(f64),
    Text(String),
    /// A grouping level's label, with the place it takes among the column's
    /// labels: calendar order for the parts of a date, span order for a
    /// number grouping, which is why the labels do not sort as text.
    Level {
        label: String,
        order: u32,
    },
    Bool(bool),
    Error(CellError),
    Blank,
}

impl Item {
    fn of(value: &CellValue) -> Self {
        match value {
            CellValue::Number(n) => Self::Number(*n),
            CellValue::Text(t) => Self::Text(t.to_string()),
            CellValue::RichText(_) => Self::Text(value.plain_text().unwrap_or_default()),
            CellValue::Bool(b) => Self::Bool(*b),
            CellValue::Error(e) => Self::Error(*e),
            CellValue::Formula {
                cached: Some(cached),
                ..
            } => Self::of(cached),
            CellValue::Empty | CellValue::Formula { .. } => Self::Blank,
        }
    }

    const fn is_blank(&self) -> bool {
        matches!(self, Self::Blank)
    }

    const fn rank(&self) -> u8 {
        match self {
            Self::Number(_) => 0,
            Self::Text(_) | Self::Level { .. } => 1,
            Self::Bool(_) => 2,
            Self::Error(_) => 3,
            Self::Blank => 4,
        }
    }

    /// Excel's pivot order, which is also its notion of the same item.
    fn cmp(&self, other: &Self) -> Ordering {
        match (self, other) {
            (Self::Number(a), Self::Number(b)) => a.partial_cmp(b).unwrap_or(Ordering::Equal),
            (
                Self::Level {
                    order: a,
                    label: la,
                },
                Self::Level {
                    order: b,
                    label: lb,
                },
            ) => a.cmp(b).then_with(|| la.cmp(lb)),
            (Self::Text(a), Self::Text(b)) => {
                if a.is_ascii() && b.is_ascii() {
                    a.bytes()
                        .map(|c| c.to_ascii_uppercase())
                        .cmp(b.bytes().map(|c| c.to_ascii_uppercase()))
                } else {
                    a.chars()
                        .flat_map(char::to_uppercase)
                        .cmp(b.chars().flat_map(char::to_uppercase))
                }
            }
            (Self::Bool(a), Self::Bool(b)) => a.cmp(b),
            (Self::Error(a), Self::Error(b)) => a.as_str().cmp(b.as_str()),
            _ => self.rank().cmp(&other.rank()),
        }
    }

    /// The item as text: a cache's shared item, a page filter's choice, the
    /// name in a subtotal's label.
    fn text(&self) -> String {
        match self {
            Self::Number(n) => crate::style::format::format(
                crate::style::format::Value::Number(*n),
                crate::style::format::GENERAL,
                crate::shared::date::Epoch::Windows1900,
            ),
            Self::Text(t) => t.clone(),
            Self::Level { label, .. } => label.clone(),
            Self::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_owned(),
            Self::Error(e) => e.as_str().to_owned(),
            Self::Blank => String::new(),
        }
    }

    /// The item as a label cell shows it.
    fn cell(&self, captions: &PivotCaptions) -> CellValue {
        match self {
            Self::Number(n) => CellValue::Number(*n),
            Self::Text(t) => CellValue::text(t.as_str()),
            Self::Level { label, .. } => CellValue::text(label.as_str()),
            Self::Bool(b) => CellValue::Bool(*b),
            Self::Error(e) => CellValue::Error(*e),
            Self::Blank => CellValue::text(captions.blank.as_str()),
        }
    }

    /// The label "North Total" takes the item from.
    fn name(&self, captions: &PivotCaptions) -> String {
        if self.is_blank() {
            captions.blank.clone()
        } else {
            self.text()
        }
    }
}

/// A number the way Excel's General format shows it, which is how a span
/// grouping's labels spell their bounds.
fn general_number(n: f64) -> String {
    crate::style::format::format(
        crate::style::format::Value::Number(n),
        crate::style::format::GENERAL,
        Epoch::Windows1900,
    )
}

/// One calculated field's formula, as a tree of arithmetic: numbers, field
/// names, `+`, `-`, `*`, `/`, parentheses and a unary minus. Anything else
/// the file's `formula` attribute allows, functions and comparisons, goes to
/// the formula engine, without which (feature `formulas` off) such a
/// formula does not parse.
#[derive(Debug, Clone)]
enum Terms {
    /// A formula past the arithmetic, as written, before its names are bound.
    #[cfg(feature = "formulas")]
    Text(String),
    /// The same with its names bound: the engine's tree, each field in it a
    /// name [`field_name`] spells, and the columns it reads.
    #[cfg(feature = "formulas")]
    Formula(Box<crate::formula::parser::Expr>, Vec<usize>),
    Number(f64),
    /// A field, named as the cache names it, apostrophes around a name with
    /// a space or a quote of its own.
    Name(String),
    /// A `Name` that found its column, as [`Terms::bind`] leaves it.
    Field(usize),
    Sum(Box<Self>, Box<Self>),
    Difference(Box<Self>, Box<Self>),
    Product(Box<Self>, Box<Self>),
    Quotient(Box<Self>, Box<Self>),
    Negated(Box<Self>),
}

impl Terms {
    /// Parses the text of a formula, without the leading `=`. Everything
    /// after the last term must be spaces.
    fn parse(text: &str) -> Option<Self> {
        let bytes = text.as_bytes();
        let mut at = 0;
        let terms = Self::sum(bytes, &mut at).filter(|_| {
            skip_spaces(bytes, &mut at);
            at == bytes.len()
        });
        #[cfg(feature = "formulas")]
        let terms = terms.or_else(|| {
            // Every name as some field, to see that the rest parses.
            let probe = with_fields(text, &|_| Some(0))?;
            crate::formula::parser::parse(&probe)
                .ok()
                .map(|_| Self::Text(text.to_owned()))
        });
        terms
    }

    fn sum(bytes: &[u8], at: &mut usize) -> Option<Self> {
        let mut left = Self::product(bytes, at)?;
        loop {
            let before = *at;
            skip_spaces(bytes, at);
            let plus = matches!(bytes.get(*at), Some(b'+'));
            let minus = matches!(bytes.get(*at), Some(b'-'));
            if !plus && !minus {
                *at = before;
                return Some(left);
            }
            *at += 1;
            skip_spaces(bytes, at);
            let right = Self::product(bytes, at)?;
            left = if plus {
                Self::Sum(Box::new(left), Box::new(right))
            } else {
                Self::Difference(Box::new(left), Box::new(right))
            };
        }
    }

    fn product(bytes: &[u8], at: &mut usize) -> Option<Self> {
        let mut left = Self::unary(bytes, at)?;
        loop {
            let before = *at;
            skip_spaces(bytes, at);
            let times = matches!(bytes.get(*at), Some(b'*'));
            let by = matches!(bytes.get(*at), Some(b'/'));
            if !times && !by {
                *at = before;
                return Some(left);
            }
            *at += 1;
            skip_spaces(bytes, at);
            let right = Self::unary(bytes, at)?;
            left = if times {
                Self::Product(Box::new(left), Box::new(right))
            } else {
                Self::Quotient(Box::new(left), Box::new(right))
            };
        }
    }

    fn unary(bytes: &[u8], at: &mut usize) -> Option<Self> {
        skip_spaces(bytes, at);
        if bytes.get(*at) == Some(&b'-') {
            *at += 1;
            return Some(Self::Negated(Box::new(Self::unary(bytes, at)?)));
        }
        Self::primary(bytes, at)
    }

    fn primary(bytes: &[u8], at: &mut usize) -> Option<Self> {
        skip_spaces(bytes, at);
        match bytes.get(*at)? {
            b'(' => {
                *at += 1;
                let inner = Self::sum(bytes, at)?;
                skip_spaces(bytes, at);
                if bytes.get(*at) == Some(&b')') {
                    *at += 1;
                } else {
                    return None;
                }
                Some(inner)
            }
            b'\'' => quoted_name(bytes, at).map(Self::Name),
            b'+' => {
                *at += 1;
                Self::unary(bytes, at)
            }
            byte if byte.is_ascii_digit() || *byte == b'.' => Self::number(bytes, at),
            _ => Some(Self::Name(bare_name(bytes, at)?)),
        }
    }

    fn number(bytes: &[u8], at: &mut usize) -> Option<Self> {
        let start = *at;
        while bytes
            .get(*at)
            .is_some_and(|b| b.is_ascii_digit() || *b == b'.')
        {
            *at += 1;
        }
        // The scan stopped on ASCII digits and dots, so the slice is a
        // string.
        let text = std::str::from_utf8(bytes.get(start..*at)?).ok()?;
        text.parse().ok().map(Self::Number)
    }

    /// Every field name the terms mention, in no particular order.
    fn names(&self) -> Vec<&str> {
        match self {
            Self::Name(name) => vec![name.as_str()],
            #[cfg(feature = "formulas")]
            Self::Text(text) => field_tokens(text)
                .into_iter()
                .map(|(_, _, name)| name)
                .collect(),
            #[cfg(feature = "formulas")]
            Self::Formula(..) => Vec::new(),
            Self::Number(_) | Self::Field(_) => Vec::new(),
            Self::Sum(a, b)
            | Self::Difference(a, b)
            | Self::Product(a, b)
            | Self::Quotient(a, b) => {
                let mut out = a.names();
                out.extend(b.names());
                out
            }
            Self::Negated(a) => a.names(),
        }
    }

    /// Turns every `Name` into the column of the cache field it names;
    /// `None` when a name names nothing.
    fn bind(&self, columns: &dyn Fn(&str) -> Option<usize>) -> Option<Self> {
        match self {
            Self::Name(name) => Some(Self::Field(columns(name)?)),
            #[cfg(feature = "formulas")]
            Self::Text(text) => {
                let bound = with_fields(text, columns)?;
                let expr = crate::formula::parser::parse(&bound).ok()?;
                let mut read: Vec<usize> = field_tokens(text)
                    .into_iter()
                    .filter_map(|(_, _, name)| columns(&name.replace("''", "'")))
                    .collect();
                read.sort_unstable();
                read.dedup();
                Some(Self::Formula(Box::new(expr), read))
            }
            #[cfg(feature = "formulas")]
            Self::Formula(..) => Some(self.clone()),
            Self::Number(_) | Self::Field(_) => Some(self.clone()),
            Self::Sum(a, b) => Some(Self::Sum(
                Box::new(a.bind(columns)?),
                Box::new(b.bind(columns)?),
            )),
            Self::Difference(a, b) => Some(Self::Difference(
                Box::new(a.bind(columns)?),
                Box::new(b.bind(columns)?),
            )),
            Self::Product(a, b) => Some(Self::Product(
                Box::new(a.bind(columns)?),
                Box::new(b.bind(columns)?),
            )),
            Self::Quotient(a, b) => Some(Self::Quotient(
                Box::new(a.bind(columns)?),
                Box::new(b.bind(columns)?),
            )),
            Self::Negated(a) => Some(Self::Negated(Box::new(a.bind(columns)?))),
        }
    }

    /// The columns the terms read.
    fn named(&self) -> Vec<usize> {
        match self {
            Self::Field(f) => vec![*f],
            #[cfg(feature = "formulas")]
            Self::Formula(_, read) => read.clone(),
            #[cfg(feature = "formulas")]
            Self::Text(_) => Vec::new(),
            Self::Number(_) | Self::Name(_) => Vec::new(),
            Self::Sum(a, b)
            | Self::Difference(a, b)
            | Self::Product(a, b)
            | Self::Quotient(a, b) => {
                let mut out = a.named();
                out.extend(b.named());
                out
            }
            Self::Negated(a) => a.named(),
        }
    }

    /// The value of the terms over a row's fields. A field without a
    /// number, a division by zero and a result that is not a finite number
    /// all give `None`, which is the empty value a calculated field shows.
    fn eval(&self, values: &dyn Fn(usize) -> Option<f64>) -> Option<f64> {
        let value = match self {
            Self::Number(n) => Some(*n),
            Self::Field(f) => values(*f),
            #[cfg(feature = "formulas")]
            Self::Formula(expr, read) => eval_formula(expr, read, values),
            #[cfg(feature = "formulas")]
            Self::Text(_) => None,
            Self::Name(_) => None,
            Self::Negated(a) => Some(-a.eval(values)?),
            Self::Sum(a, b) => Some(a.eval(values)? + b.eval(values)?),
            Self::Difference(a, b) => Some(a.eval(values)? - b.eval(values)?),
            Self::Product(a, b) => Some(a.eval(values)? * b.eval(values)?),
            Self::Quotient(a, b) => {
                let by = b.eval(values)?;
                if by == 0.0 {
                    None
                } else {
                    Some(a.eval(values)? / by)
                }
            }
        };
        value.filter(|v| v.is_finite())
    }
}

/// How a field stands in a formula handed to the engine: a name no field of
/// the cache and no function has.
#[cfg(feature = "formulas")]
fn field_name(column: usize) -> String {
    format!("_xlpf_{column}")
}

/// The fields a formula names, with where each is written: a name in
/// apostrophes, or a bare one not followed by `(`, which is a function.
/// Text in quotes is skipped.
#[cfg(feature = "formulas")]
fn field_tokens(text: &str) -> Vec<(usize, usize, &str)> {
    let bytes = text.as_bytes();
    let mut out = Vec::new();
    let mut at = 0;
    while let Some(&b) = bytes.get(at) {
        let start = at;
        match b {
            b'"' => {
                at += 1;
                while let Some(&c) = bytes.get(at) {
                    at += 1;
                    if c == b'"' && bytes.get(at) != Some(&b'"') {
                        break;
                    }
                    if c == b'"' {
                        at += 1;
                    }
                }
            }
            b'\'' => {
                if quoted_name(bytes, &mut at).is_none() {
                    break;
                }
                if let Some(name) = text.get(start + 1..at - 1) {
                    out.push((start, at, name));
                }
            }
            b if b.is_ascii_alphabetic() || b == b'_' || b >= 0x80 => {
                while bytes.get(at).is_some_and(|&c| {
                    c.is_ascii_alphanumeric() || c == b'_' || c == b'.' || c >= 0x80
                }) {
                    at += 1;
                }
                let mut next = at;
                skip_spaces(bytes, &mut next);
                if bytes.get(next) != Some(&b'(')
                    && let Some(name) = text.get(start..at)
                {
                    out.push((start, at, name));
                }
            }
            b if b.is_ascii_digit() || b == b'.' => {
                while bytes
                    .get(at)
                    .is_some_and(|c| c.is_ascii_alphanumeric() || *c == b'.')
                {
                    at += 1;
                }
            }
            _ => at += 1,
        }
    }
    out
}

/// The formula with each field it names spelled as [`field_name`] of the
/// column `columns` gives. A bare name that is no field stays (`TRUE`);
/// one in apostrophes is `None`. A quoted name keeps its doubled
/// apostrophes here, as the cache's names do not have them.
#[cfg(feature = "formulas")]
fn with_fields(text: &str, columns: &dyn Fn(&str) -> Option<usize>) -> Option<String> {
    let mut out = String::with_capacity(text.len());
    let mut done = 0;
    for (start, end, name) in field_tokens(text) {
        let quoted = text.as_bytes().get(start) == Some(&b'\'');
        let name = name.replace("''", "'");
        match columns(&name) {
            Some(at) => {
                out.push_str(text.get(done..start)?);
                out.push_str(&field_name(at));
                done = end;
            }
            None if quoted => return None,
            None => {}
        }
    }
    out.push_str(text.get(done..)?);
    Some(out)
}

/// A formula past the arithmetic over a row's fields, or their sums: the
/// engine computes it with each field bound to its number, a field without
/// one bound to an empty value. A result that is not a number is `None`.
#[cfg(feature = "formulas")]
fn eval_formula(
    expr: &crate::formula::parser::Expr,
    read: &[usize],
    values: &dyn Fn(usize) -> Option<f64>,
) -> Option<f64> {
    use crate::formula::eval::{Engine, Origin};
    use crate::formula::value::Value;
    let book = Spreadsheet::empty();
    let mut engine = Engine::new(&book);
    let names = read
        .iter()
        .map(|&f| (field_name(f), values(f).map_or(Value::Blank, Value::Number)))
        .collect();
    let at = CellRef::new(Col::new(0)?, Row::new(0)?);
    match engine.scoped(names, |e| e.eval_tree(Origin::new(0, at), expr)) {
        Value::Number(n) => Some(n),
        _ => None,
    }
}

fn skip_spaces(bytes: &[u8], at: &mut usize) {
    while bytes.get(*at).is_some_and(u8::is_ascii_whitespace) {
        *at += 1;
    }
}

/// A name in apostrophes, `''` inside standing for the apostrophe itself.
fn quoted_name(bytes: &[u8], at: &mut usize) -> Option<String> {
    *at += 1;
    let start = *at;
    let mut cursor = *at;
    loop {
        match bytes.get(cursor)? {
            b'\'' if bytes.get(cursor + 1) == Some(&b'\'') => cursor += 2,
            b'\'' => break,
            _ => cursor += 1,
        }
    }
    // The scan stopped on ASCII apostrophes, so the slice is a string.
    let raw = std::str::from_utf8(bytes.get(start..cursor)?).ok()?;
    *at = cursor + 1;
    Some(raw.replace("''", "'"))
}

/// A name that stands bare: everything until a space or one of the signs
/// the arithmetic is written with.
fn bare_name(bytes: &[u8], at: &mut usize) -> Option<String> {
    let start = *at;
    while bytes
        .get(*at)
        .is_some_and(|b| !b.is_ascii_whitespace() && !b"+-*/()'".contains(b))
    {
        *at += 1;
    }
    if *at == start {
        return None;
    }
    // The scan stopped on ASCII signs and spaces, so the slice is a string.
    std::str::from_utf8(bytes.get(start..*at)?)
        .ok()
        .map(str::to_owned)
}

/// Evaluates one calculated field's formula - the text without the leading
/// `=` - over a row's values, as `("Sales", 100.0)` pairs named the way the
/// cache names its fields. Names match without regard to case; a missing
/// name, a division by zero and a result that is not a finite number give
/// `None`, which is the empty value [`refresh_pivot`] writes for them.
///
/// ```
/// use excelerate::edit::eval_pivot_formula;
///
/// let row = [("Sales".to_owned(), 100.0), ("Rate".to_owned(), 0.2)];
/// assert_eq!(eval_pivot_formula("Sales * Rate", &row), Some(20.0));
/// assert_eq!(eval_pivot_formula("'Sales' / 0", &row), None);
/// assert_eq!(eval_pivot_formula("-Sales + 1", &row), Some(-99.0));
/// assert_eq!(eval_pivot_formula("IF(Sales>50, Sales*Rate, 0)", &row), Some(20.0));
/// ```
///
/// An empty value is what the app can show before a refresh recomputes the
/// field from the source.
#[must_use]
pub fn eval_pivot_formula(formula: &str, fields: &[(String, f64)]) -> Option<f64> {
    let terms = Terms::parse(formula)?;
    let columns = |name: &str| {
        fields
            .iter()
            .position(|(field, _)| field.to_lowercase() == name.to_lowercase())
    };
    let bound = terms.bind(&columns)?;
    bound.eval(&|at| fields.get(at).map(|(_, value)| *value))
}

/// The years, quarters, months or days of a column of dates, as level
/// items. A date that is not a number leaves a blank, and so does a serial
/// that names no date.
fn part_column(
    source: &[Item],
    part: DatePart,
    epoch: Epoch,
    captions: &PivotCaptions,
) -> Vec<Item> {
    source
        .iter()
        .map(|item| {
            let Item::Number(serial) = item else {
                return Item::Blank;
            };
            let Ok(date) = date::from_serial(*serial, epoch) else {
                return Item::Blank;
            };
            let year = u32::try_from(date.year.max(0)).unwrap_or(u32::MAX);
            let (label, order) = match part {
                DatePart::Years => (year.to_string(), year),
                DatePart::Quarters => {
                    let quarter = date.month.saturating_sub(1) / 3 + 1;
                    (fill(&captions.quarter, &quarter.to_string()), quarter)
                }
                DatePart::Months => (captions.month_name(date.month).to_owned(), date.month),
                DatePart::Days => (
                    format!("{:02}-{}", date.day, captions.month_name(date.month)),
                    date.day,
                ),
            };
            Item::Level { label, order }
        })
        .collect()
}

/// A column of numbers folded into spans of `interval` between `start` and
/// `end`, labelled "10-20" after their bounds; values outside fall into the
/// rest group, which sorts last.
fn span_column(source: &[Item], range: &RangeGroup, other: &str) -> Vec<Item> {
    source
        .iter()
        .map(|item| {
            let Item::Number(value) = item else {
                return Item::Blank;
            };
            if !value.is_finite() || *value < range.start || *value > range.end {
                return Item::Level {
                    label: other.to_owned(),
                    order: u32::MAX,
                };
            }
            let last = span_count(range) - 1.0;
            let at = ((*value - range.start) / range.interval).floor().min(last);
            #[expect(
                clippy::cast_possible_truncation,
                clippy::cast_sign_loss,
                reason = "the floor is taken above and a negative span index cannot happen"
            )]
            let order = u32::try_from(at as u64).unwrap_or(u32::MAX - 1);
            let label = span_label(range, at);
            Item::Level { label, order }
        })
        .collect()
}

/// How many spans a grouping has: at least one, and no more than a pivot
/// field has room for.
fn span_count(range: &RangeGroup) -> f64 {
    ((range.end - range.start) / range.interval)
        .ceil()
        .clamp(1.0, 1_048_576.0)
}

/// The label of span `at`, counted from zero.
fn span_label(range: &RangeGroup, at: f64) -> String {
    let lo = range.start + at * range.interval;
    let next = lo + range.interval;
    // Whole numbers end a span one short of the next, as Excel labels them:
    // 32674-47673, 47674-62673. The last one takes the end of the range in
    // when it closes there: 0-19, 20-39, 40-60.
    // ponytail: a fractional start or step keeps the next span's start as
    // the end; no Excel file with one was at hand.
    let whole = range.start.fract() == 0.0 && range.interval.fract() == 0.0;
    let hi = if whole && (next - range.end).abs() > f64::EPSILON {
        next - 1.0
    } else {
        next
    };
    format!("{}-{}", general_number(lo), general_number(hi))
}

/// The items of a grouped field as a cache lists them: what falls below the
/// `bounds`, each part of a date or span of numbers in turn, what falls
/// above. In English, like every caption by default; Excel spells them its
/// own way when it refreshes. Empty for a grouping of chosen items.
#[cfg(feature = "write")]
pub(crate) fn group_labels(
    grouping: &crate::model::pivot::Grouping,
    (start, end): (f64, f64),
    epoch: Epoch,
) -> Vec<String> {
    if let Some(range) = &grouping.range {
        let mut out = vec![format!("<{}", general_number(range.start))];
        let mut at = 0.0;
        while at < span_count(range) {
            out.push(span_label(range, at));
            at += 1.0;
        }
        out.push(format!(">{}", general_number(range.end)));
        return out;
    }
    let Some(part) = grouping.parts.iter().max() else {
        return Vec::new();
    };
    let day =
        |serial: f64| date::from_serial(serial, epoch).unwrap_or(date::DateTime::date(1900, 1, 1));
    let edge = |serial| {
        let d = day(serial);
        format!("{}/{}/{}", d.month, d.day, d.year)
    };
    let captions = PivotCaptions::default();
    let mut out = vec![format!("<{}", edge(start))];
    match part {
        // The end is the day after the last one.
        DatePart::Years => {
            out.extend((day(start).year..=day(end - 1.0).year).map(|y| y.to_string()));
        }
        DatePart::Quarters => {
            out.extend((1..=4).map(|q| fill(&captions.quarter, &q.to_string())));
        }
        DatePart::Months => out.extend(captions.month_names),
        DatePart::Days => {
            for (month, days) in (1..).zip([31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]) {
                let name = captions.month_name(month);
                out.extend((1..=days).map(|d| format!("{d:02}-{name}")));
            }
        }
    }
    out.push(format!(">{}", edge(end)));
    out
}

/// What `function` makes of `values`. An error among them is the answer, as
/// in Excel; a function with nothing to work on gives what Excel shows.
///
/// `values` come in the report's cells, each tagged with its cell: a sum adds
/// up each cell's numbers and then the cells' sums.
fn summarise<'a, K: PartialEq>(
    function: Subtotal,
    values: impl Iterator<Item = (K, &'a Item)>,
) -> CellValue {
    let mut numbers = Vec::new();
    let mut filled = 0_u32;
    let mut sum = 0.0;
    let mut partial = 0.0;
    let mut cell = None;
    for (key, value) in values {
        if cell.as_ref() != Some(&key) {
            sum += partial;
            partial = 0.0;
            cell = Some(key);
        }
        match value {
            Item::Error(e) => return CellValue::Error(*e),
            Item::Number(n) => {
                numbers.push(*n);
                partial += n;
                filled += 1;
            }
            Item::Blank => {}
            Item::Text(_) | Item::Bool(_) | Item::Level { .. } => filled += 1,
        }
    }
    let n = f64::from(u32::try_from(numbers.len()).unwrap_or(u32::MAX));
    let sum = sum + partial;
    let deviations = || {
        let mean = sum / n;
        numbers.iter().map(|x| (x - mean).powi(2)).sum::<f64>()
    };
    let spread = |minimum: f64, by: f64, root: bool| {
        if n < minimum {
            return CellValue::Error(CellError::Div0);
        }
        let v = deviations() / by;
        CellValue::Number(if root { v.sqrt() } else { v })
    };
    match function {
        Subtotal::Sum => CellValue::Number(sum),
        Subtotal::Count => CellValue::Number(f64::from(filled)),
        Subtotal::CountNums => CellValue::Number(n),
        Subtotal::Average if numbers.is_empty() => CellValue::Error(CellError::Div0),
        Subtotal::Average => CellValue::Number(sum / n),
        Subtotal::Max => CellValue::Number(numbers.iter().copied().reduce(f64::max).unwrap_or(0.0)),
        Subtotal::Min => CellValue::Number(numbers.iter().copied().reduce(f64::min).unwrap_or(0.0)),
        Subtotal::Product if numbers.is_empty() => CellValue::Number(0.0),
        Subtotal::Product => CellValue::Number(numbers.iter().product()),
        Subtotal::StdDev => spread(2.0, n - 1.0, true),
        Subtotal::StdDevP => spread(1.0, n, true),
        Subtotal::Var => spread(2.0, n - 1.0, false),
        Subtotal::VarP => spread(1.0, n, false),
    }
}

/// One level of an entry's path: an item of a field, or one value field.
#[derive(Debug, Clone)]
enum Step {
    Item(Item),
    Data(usize),
}

impl Step {
    fn same(&self, other: &Self) -> bool {
        match (self, other) {
            (Self::Item(a), Self::Item(b)) => a.cmp(b) == Ordering::Equal,
            (Self::Data(a), Self::Data(b)) => a == b,
            _ => false,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Kind {
    Leaf,
    /// The subtotal of the field at this level.
    Subtotal(usize),
    /// The row a group of the field at this level opens with, in outline
    /// and compact forms; with its subtotal on it when the flag says so.
    Head(usize, bool),
    Grand,
}

/// A row or a column of the report.
#[derive(Debug, Clone)]
struct Entry {
    kind: Kind,
    path: Vec<Step>,
    /// The value field a total stands for, when the values field shares its
    /// axis and so each value field has a total of its own.
    data: Option<usize>,
    /// The records it summarises, in source order.
    records: Vec<usize>,
}

impl Entry {
    fn data(&self) -> Option<usize> {
        self.data.or_else(|| {
            self.path.iter().find_map(|s| match s {
                Step::Data(i) => Some(*i),
                Step::Item(_) => None,
            })
        })
    }

    /// Whether the label at `level` is the one the entry before already
    /// showed: a group's label stands on its first line only.
    fn continues(&self, before: Option<&Self>, level: usize) -> bool {
        before.is_some_and(|b| {
            b.path.len() > level
                && self.path.len() > level
                && (0..=level).all(|l| b.path[l].same(&self.path[l]))
        })
    }
}

/// The rows or the columns of the report.
struct Axis<'a> {
    fields: &'a [i32],
    data: &'a [Vec<Item>],
    /// [`Plans::ranks`].
    ranks: &'a [Vec<u32>],
    subtotals: Vec<bool>,
    /// Per level, whether a group opens with a row of its own and, if so,
    /// whether its subtotal stands there rather than under it.
    heads: &'a [Option<bool>],
    values: usize,
    out: Vec<Entry>,
}

impl Axis<'_> {
    fn entries(
        fields: &[i32],
        subtotals: &[bool],
        heads: &[Option<bool>],
        values: usize,
        (data, ranks): (&[Vec<Item>], &[Vec<u32>]),
        records: &[usize],
        grand: bool,
    ) -> Vec<Entry> {
        let real = |x: &i32| *x != VALUES;
        let subtotals = fields
            .iter()
            .enumerate()
            .map(|(level, _)| {
                subtotals.get(level).copied().unwrap_or(false)
                    && fields[level + 1..].iter().any(real)
            })
            .collect();
        let mut axis = Axis {
            fields,
            data,
            ranks,
            subtotals,
            heads,
            values,
            out: Vec::new(),
        };
        axis.level(0, records.to_vec(), Vec::new());
        if grand && fields.iter().any(real) {
            let entry = |data| Entry {
                kind: Kind::Grand,
                path: Vec::new(),
                data,
                records: records.to_vec(),
            };
            if fields.contains(&VALUES) {
                axis.out.extend((0..axis.values).map(|i| entry(Some(i))));
            } else {
                axis.out.push(entry(None));
            }
        }
        axis.out
    }

    fn level(&mut self, level: usize, records: Vec<usize>, path: Vec<Step>) {
        let Some(&field) = self.fields.get(level) else {
            self.out.push(Entry {
                kind: Kind::Leaf,
                path,
                data: None,
                records,
            });
            return;
        };
        let Ok(field) = usize::try_from(field) else {
            for i in 0..self.values {
                let mut path = path.clone();
                path.push(Step::Data(i));
                self.level(level + 1, records.clone(), path);
            }
            return;
        };
        let column = &self.data[field];
        let rank = |r: usize| self.ranks.get(field).and_then(|k| k.get(r)).copied();
        let mut sorted = records;
        // Stable, so each group's first record is its first in the source.
        sorted.sort_by(|&a, &b| {
            rank(a)
                .cmp(&rank(b))
                .then_with(|| column[a].cmp(&column[b]))
        });
        let groups: Vec<Vec<usize>> = sorted
            .chunk_by(|&a, &b| column[a].cmp(&column[b]) == Ordering::Equal)
            .map(<[usize]>::to_vec)
            .collect();
        let values_below = self.fields[level + 1..].contains(&VALUES);
        // A head row only where something deeper follows; its subtotal
        // stands on it unless each value field needs a total of its own.
        let head = self
            .heads
            .get(level)
            .copied()
            .flatten()
            .filter(|_| level + 1 < self.fields.len())
            .map(|top| top && self.subtotals[level] && !values_below);
        for group in groups {
            let mut path = path.clone();
            path.push(Step::Item(column[group[0]].clone()));
            if let Some(with_total) = head {
                self.out.push(Entry {
                    kind: Kind::Head(level, with_total),
                    path: path.clone(),
                    data: None,
                    records: group.clone(),
                });
            }
            self.level(level + 1, group.clone(), path.clone());
            if self.subtotals[level] && head != Some(true) {
                let entry = |data| Entry {
                    kind: Kind::Subtotal(level),
                    path: path.clone(),
                    data,
                    records: group.clone(),
                };
                if values_below {
                    let totals: Vec<Entry> = (0..self.values).map(|i| entry(Some(i))).collect();
                    self.out.extend(totals);
                } else {
                    self.out.push(entry(None));
                }
            }
        }
    }
}

/// Where everything in the report goes.
struct Layout {
    header_rows: usize,
    /// Whether the top header row is there: it is left out when the report
    /// hides the values row.
    values_row: bool,
    label_cols: usize,
    /// The label column of each row level: a compact field hands its
    /// column on to the next.
    row_col: Vec<usize>,
    rows: Vec<Entry>,
    cols: Vec<Entry>,
    /// Each record's place among the column leaves, which is what a value
    /// cell collects its records by.
    leaf_of: Vec<usize>,
    /// The same for the row leaves.
    row_leaf_of: Vec<usize>,
    /// The leaves each column covers, as a range of `leaf_of` values.
    spans: Vec<(usize, usize)>,
}

impl Layout {
    fn new(def: &PivotTable, plans: &Plans, data: &[Vec<Item>], kept: &[usize]) -> Self {
        let height = data.iter().map(Vec::len).max().unwrap_or(0);
        let values = def.data_fields.len();
        let heads: Vec<Option<bool>> = plans
            .rows
            .iter()
            .map(|slot| (slot.form != PivotForm::Tabular).then_some(!slot.below))
            .collect();
        let rows = Axis::entries(
            &plans.row_list,
            &plans.row_subtotals,
            &heads,
            values,
            (data, &plans.ranks),
            kept,
            def.column_grand_totals,
        );
        let mut cols = Axis::entries(
            &plans.col_list,
            &plans.col_subtotals,
            &[],
            values,
            (data, &plans.ranks),
            kept,
            def.row_grand_totals,
        );
        if values == 0 && plans.col_list.is_empty() {
            cols.clear();
        }
        let leaf_of = leaves(&plans.col_list, (data, &plans.ranks), kept, height);
        let row_leaf_of = leaves(&plans.row_list, (data, &plans.ranks), kept, height);
        let spans = cols
            .iter()
            .map(|c| {
                let lo = c.records.iter().map(|&r| leaf_of[r]).min().unwrap_or(0);
                let hi = c
                    .records
                    .iter()
                    .map(|&r| leaf_of[r])
                    .max()
                    .map_or(0, |h| h + 1);
                (lo, hi)
            })
            .collect();
        // The values field alone on the columns heads its captions with a
        // row of its own, unless the report hides it.
        let values_row = !(def.hide_values_row && plans.col_list == [VALUES]);
        let header_rows = usize::from(values_row) + plans.col_list.len();
        let mut row_col = Vec::with_capacity(plans.rows.len());
        for level in 0..plans.rows.len() {
            let col = match level.checked_sub(1).map(|b| (&plans.rows[b], row_col[b])) {
                None => 0,
                Some((before, col)) if before.form == PivotForm::Compact => col,
                Some((_, col)) => col + 1,
            };
            row_col.push(col);
        }
        let label_cols = row_col.last().map_or(1, |c| c + 1);
        Self {
            header_rows,
            values_row,
            label_cols,
            row_col,
            rows,
            cols,
            leaf_of,
            row_leaf_of,
            spans,
        }
    }

    /// Every cell of the report, as (row, column, value) from its top-left.
    #[expect(
        clippy::too_many_lines,
        reason = "headers, labels and values in one pass"
    )]
    fn cells(
        &self,
        def: &PivotTable,
        data: &[Vec<Item>],
        captions: &PivotCaptions,
        plans: &Plans,
        formulas: &[Option<Terms>],
    ) -> Vec<(usize, usize, CellValue)> {
        let caption = |i: usize| {
            def.data_fields
                .get(i)
                .and_then(|d| d.name.clone())
                .unwrap_or_default()
        };
        let single = def.data_fields.len() == 1;
        let mut out = Vec::new();
        let last_header = self.header_rows - 1;

        // The headers.
        if !plans.cols.is_empty() && single && !plans.rows.is_empty() {
            out.push((0, 0, CellValue::text(caption(0))));
        }
        // A compact column field heads the columns with one caption; the
        // values field alone keeps its own word, as Excel shows it.
        let compact_cols = plans
            .cols
            .first()
            .is_some_and(|s| s.form == PivotForm::Compact && s.column != usize::MAX);
        if !self.values_row {
        } else if compact_cols {
            out.push((
                0,
                self.label_cols,
                CellValue::text(captions.column_labels.as_str()),
            ));
        } else {
            for (j, slot) in plans.cols.iter().enumerate() {
                out.push((
                    0,
                    self.label_cols + j,
                    CellValue::text(slot.header.as_str()),
                ));
            }
        }
        // Each label column is headed by the first level in it.
        for (i, slot) in plans.rows.iter().enumerate() {
            if i > 0 && self.row_col[i] == self.row_col[i - 1] {
                continue;
            }
            let header = if slot.form == PivotForm::Compact || i == 0 && !def.field_headers {
                captions.row_labels.as_str()
            } else {
                slot.header.as_str()
            };
            out.push((last_header, self.row_col[i], CellValue::text(header)));
        }
        if plans.cols.is_empty() && single {
            out.push((last_header, self.label_cols, CellValue::text(caption(0))));
        }
        for (k, col) in self.cols.iter().enumerate() {
            let before = k.checked_sub(1).and_then(|b| self.cols.get(b));
            for (level, label) in labels(col, before, &caption, captions) {
                out.push((
                    usize::from(self.values_row) + level,
                    self.label_cols + k,
                    label,
                ));
            }
        }
        let leaves = self.spans.iter().map(|s| s.1).max().unwrap_or(0);
        for (k, row) in self.rows.iter().enumerate() {
            let before = k.checked_sub(1).and_then(|b| self.rows.get(b));
            let r = self.header_rows + k;
            if plans.rows.is_empty() {
                if single {
                    out.push((r, 0, CellValue::text(caption(0))));
                }
            } else {
                for (level, label) in labels(row, before, &caption, captions) {
                    let col = self.row_col.get(level).copied().unwrap_or(level);
                    out.push((r, col, label));
                }
            }
            // The values: the row's records, bucketed by column leaf.
            if self.cols.is_empty() || matches!(row.kind, Kind::Head(_, false)) {
                continue;
            }
            let mut buckets: Vec<Vec<usize>> = vec![Vec::new(); leaves];
            for &rec in &row.records {
                if let Some(b) = buckets.get_mut(self.leaf_of[rec]) {
                    b.push(rec);
                }
            }
            for (c, col) in self.cols.iter().enumerate() {
                let field = row.data().or_else(|| col.data()).unwrap_or(0);
                let Some(data_field) = def.data_fields.get(field) else {
                    continue;
                };
                let (lo, hi) = self.spans[c];
                let members = buckets.get(lo..hi).unwrap_or_default();
                if members.iter().all(Vec::is_empty) {
                    continue;
                }
                let Some(column) = usize::try_from(data_field.field)
                    .ok()
                    .and_then(|f| data.get(f))
                else {
                    continue;
                };
                // A total adds up the sums of the cells it covers, in the
                // order they are shown, as Excel does; that order only shows
                // in the last bits of a sum.
                let mut members: Vec<usize> = members.iter().flatten().copied().collect();
                members.sort_by_key(|&r| (self.row_leaf_of[r], self.leaf_of[r], r));
                // A calculated field's formula works on the sums of the
                // fields it names, not row by row: `=Sales*1.2` is the
                // sum of sales times 1.2, as Excel documents it.
                let calculated = usize::try_from(data_field.field)
                    .ok()
                    .and_then(|f| formulas.get(f)?.as_ref());
                if let Some(terms) = calculated
                    && data_field.subtotal == Subtotal::Sum
                {
                    let value = of_sums(terms, formulas, data, &members, 0)
                        .map_or(CellValue::Error(CellError::Div0), CellValue::Number);
                    out.push((r, self.label_cols + c, value));
                    continue;
                }
                let values = members.iter().filter_map(|&r| {
                    Some(((self.row_leaf_of[r], self.leaf_of[r]), column.get(r)?))
                });
                out.push((
                    r,
                    self.label_cols + c,
                    summarise(data_field.subtotal, values),
                ));
            }
        }
        out
    }
}

/// A calculated field's formula over the sums, across `records`, of the
/// fields it names; a field that is calculated itself is its formula over
/// the sums again. `None` for a division by zero.
fn of_sums(
    terms: &Terms,
    formulas: &[Option<Terms>],
    data: &[Vec<Item>],
    records: &[usize],
    depth: u8,
) -> Option<f64> {
    terms.eval(
        &|field| match formulas.get(field).and_then(Option::as_ref) {
            Some(inner) if depth < 8 => of_sums(inner, formulas, data, records, depth + 1),
            Some(_) => None,
            None => Some(
                records
                    .iter()
                    .filter_map(|&r| match data.get(field)?.get(r)? {
                        Item::Number(n) => Some(*n),
                        _ => None,
                    })
                    .sum(),
            ),
        },
    )
}

/// Each record's place among an axis's leaves without the values field:
/// records grouped by the items of the real fields, in the order the report
/// shows them. `usize::MAX` for a record no leaf holds.
fn leaves(
    fields: &[i32],
    (data, ranks): (&[Vec<Item>], &[Vec<u32>]),
    kept: &[usize],
    height: usize,
) -> Vec<usize> {
    let real: Vec<i32> = fields.iter().copied().filter(|&x| x != VALUES).collect();
    let mut axis = Axis {
        fields: &real,
        data,
        ranks,
        subtotals: vec![false; real.len()],
        heads: &[],
        values: 0,
        out: Vec::new(),
    };
    axis.level(0, kept.to_vec(), Vec::new());
    let mut out = vec![usize::MAX; height];
    for (i, leaf) in axis.out.iter().enumerate() {
        for &r in &leaf.records {
            out[r] = i;
        }
    }
    out
}

/// The labels an entry shows, by level: a leaf's items where its group
/// starts, a total's word at its own level.
fn labels(
    entry: &Entry,
    before: Option<&Entry>,
    caption: &dyn Fn(usize) -> String,
    captions: &PivotCaptions,
) -> Vec<(usize, CellValue)> {
    match entry.kind {
        Kind::Leaf => entry
            .path
            .iter()
            .enumerate()
            .filter(|(level, _)| !entry.continues(before, *level))
            .map(|(level, step)| {
                let label = match step {
                    Step::Item(item) => item.cell(captions),
                    Step::Data(i) => CellValue::text(caption(*i)),
                };
                (level, label)
            })
            .collect(),
        Kind::Subtotal(level) => {
            let name = match entry.path.get(level) {
                Some(Step::Item(item)) => item.name(captions),
                Some(Step::Data(i)) => caption(*i),
                None => String::new(),
            };
            let label = match entry.data {
                Some(i) => format!("{name} {}", caption(i)),
                None => fill(&captions.total, &name),
            };
            vec![(level, CellValue::text(label))]
        }
        Kind::Head(level, _) => match entry.path.get(level) {
            Some(Step::Item(item)) => vec![(level, item.cell(captions))],
            _ => Vec::new(),
        },
        Kind::Grand => {
            let label = match entry.data {
                Some(i) => fill(&captions.total_of, &caption(i)),
                None => captions.grand_total.clone(),
            };
            vec![(0, CellValue::text(label))]
        }
    }
}

/// Refreshes every pivot table of the workbook, as Excel's Refresh All does,
/// and returns how many were laid out.
///
/// # Errors
/// The first error of [`refresh_pivot`]; the reports before it stay
/// refreshed.
pub fn refresh_all_pivots(book: &mut Spreadsheet, captions: &PivotCaptions) -> Result<usize> {
    let mut done = 0;
    for sheet in 0..book.sheets().len() {
        let count = book.sheet(sheet).map_or(0, |ws| ws.pivot_tables.len());
        for table in 0..count {
            refresh_pivot(book, sheet, table, captions)?;
            done += 1;
        }
    }
    Ok(done)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn run(function: Subtotal, values: &[Item]) -> CellValue {
        summarise(function, values.iter().map(|v| ((), v)))
    }

    #[test]
    fn each_function_summarises_as_excel_does() {
        let values = [
            Item::Number(2.0),
            Item::Number(4.0),
            Item::Text("x".into()),
            Item::Blank,
            Item::Number(6.0),
        ];
        let number = |f| match run(f, &values) {
            CellValue::Number(n) => n,
            other => panic!("{f:?}: {other:?}"),
        };
        assert_eq!(number(Subtotal::Sum), 12.0);
        assert_eq!(
            number(Subtotal::Count),
            4.0,
            "text counts, a blank does not"
        );
        assert_eq!(number(Subtotal::CountNums), 3.0);
        assert_eq!(number(Subtotal::Average), 4.0);
        assert_eq!(number(Subtotal::Max), 6.0);
        assert_eq!(number(Subtotal::Min), 2.0);
        assert_eq!(number(Subtotal::Product), 48.0);
        assert_eq!(number(Subtotal::Var), 4.0);
        assert_eq!(number(Subtotal::StdDev), 2.0);
        assert!((number(Subtotal::VarP) - 8.0 / 3.0).abs() < 1e-12);
        assert!((number(Subtotal::StdDevP) - (8.0_f64 / 3.0).sqrt()).abs() < 1e-12);

        let one = [Item::Number(5.0)];
        assert_eq!(
            run(Subtotal::StdDev, &one),
            CellValue::Error(CellError::Div0)
        );
        assert_eq!(run(Subtotal::VarP, &one), CellValue::Number(0.0));
        let text = [Item::Text("x".into())];
        assert_eq!(
            run(Subtotal::Average, &text),
            CellValue::Error(CellError::Div0)
        );
        assert_eq!(run(Subtotal::Max, &text), CellValue::Number(0.0));
        let error = [Item::Number(1.0), Item::Error(CellError::Ref)];
        assert_eq!(
            run(Subtotal::Count, &error),
            CellValue::Error(CellError::Ref)
        );
    }

    #[test]
    fn items_sort_numbers_text_logicals_errors_blanks() {
        let mut items = [
            Item::Blank,
            Item::Error(CellError::Na),
            Item::Bool(true),
            Item::Text("b".into()),
            Item::Bool(false),
            Item::Text("A".into()),
            Item::Number(10.0),
            Item::Number(-1.0),
        ];
        items.sort_by(Item::cmp);
        let shown: Vec<String> = items.iter().map(Item::text).collect();
        assert_eq!(shown, ["-1", "10", "A", "b", "FALSE", "TRUE", "#N/A", ""]);
        assert_eq!(
            Item::Text("Ёж".into()).cmp(&Item::Text("ёж".into())),
            Ordering::Equal
        );
    }
}
