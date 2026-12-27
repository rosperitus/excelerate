# The workbook model

Three types carry almost everything: `Spreadsheet`, `Worksheet`, `Cell`.

```text
Spreadsheet
├── sheets: Vec<Worksheet>
│   ├── cells        (sparse, row-major)
│   ├── merges, columns, rows
│   ├── view, properties, margins, page setup
│   ├── data_validations, conditional_formats
│   ├── protection, protected_ranges, auto_filter
│   └── attachments  (drawings, comments - carried, not modelled)
├── styles: StyleTable          shared by every sheet
├── defined_names               named ranges and Excel's own `_xlnm.*`
├── external: Vec<ExternalBook> cached values of linked workbooks
├── epoch                       1900 or the Mac 1904 base date
├── properties                  title, author, dates, the user's own fields
└── parts, attachments, theme   everything carried through untouched
```

## Addresses

`CellRef` is a column plus a row, both kept from zero and both checked
against the sheet's 16,384 columns and 1,048,576 rows:

```rust
use excelerate::{CellRef, Col, Range, Row, at};

let a1 = at!("A1");
let same = at!("$A$1");      // `$` is accepted and dropped
assert_eq!(a1, same);

// `new` takes 0-based indexes; `from_one_based` takes the numbers a user sees.
let b4 = CellRef::new(Col::from_one_based(2)?, Row::from_one_based(4)?);
assert_eq!(b4.to_string(), "B4");
// The same by row and column, in the order ROW() and COLUMN() give them.
assert_eq!(CellRef::from_row_col(4, 2)?, b4);
// Text known only at run time.
assert_eq!(CellRef::parse("b4")?, b4);

// Ranges normalise their corners, so a backwards one still means what you
// meant: D9:B4 is B4:D9.
let range = Range::parse("D9:B4")?;
assert_eq!(range.to_string(), "B4:D9");
# Ok::<(), excelerate::Error>(())
```

`A0` is an error, not a shrug - row 0 does not exist, and letting it slide only
moves the bug downstream. Inside `at!` it is a compile error:
`at!` runs the same parse as `CellRef::parse` in a `const` block.

## Cell values

```text
pub enum CellValue {
    Empty,
    Number(f64),          // dates live here too; the format makes them dates
    Text(Arc<str>),      // shared: one allocation per distinct string
    Bool(bool),
    Error(CellError),     // #DIV/0!, #N/A, ...
    RichText(Vec<TextRun>),   // formatting that changes mid-string
    Formula { formula: String, cached: Option<Box<CellValue>> },
}
```

Two things worth internalising:

- **Dates are numbers.** `45000` is a date only because the cell's number
  format says so. Convert with `shared::date`.
- **A formula carries its last result.** That is what lets you read a workbook
  without evaluating a thing - and why [formulas.md](formulas.md) has a section
  on when that cache is worth trusting.

Setting values is `impl Into<CellValue>`, so the common cases are short:

```rust
# use excelerate::at;
# use excelerate::model::{CellValue, Worksheet};
# let mut sheet = Worksheet::new("S")?;
sheet.set(at!("A1"), 42);           // number: i32, u32, i64 and f64 all go in
sheet.set(at!("A2"), "hello");      // text
sheet.set(at!("A3"), true);         // bool
sheet.set(at!("A4"), CellValue::formula("SUM(A1:A3)"));   // no result yet
# Ok::<(), excelerate::Error>(())
```

`set` keeps the cell's existing style. To touch the style as well, grab the
whole cell with `entry`:

```rust
use excelerate::at;
# use excelerate::model::Worksheet;
# use excelerate::style::{Style, StyleTable};
# let mut sheet = Worksheet::new("S")?;
# let mut styles = StyleTable::default();
# let mut style = Style::default();
# style.font.bold = true;
let bold = styles.intern(style);
sheet.entry(at!("A1")).style = bold;
# Ok::<(), excelerate::Error>(())
```

## Sheets

```rust
# use excelerate::model::{Spreadsheet, Worksheet};
# let mut book = Spreadsheet::empty();
let index = book.add_sheet(Worksheet::new("Data")?)?;

book.sheet(index);                  // &Worksheet
book.sheet_mut(index);              // &mut Worksheet
book.sheet_by_name("Data");         // case-insensitive, like Excel
book.active_sheet();                // the tab the file was saved on
book.set_active(index)?;
# Ok::<(), excelerate::Error>(())
```

Cells are stored sparsely in a `BTreeMap`, so an empty sheet costs nothing and
`iter()` hands you only what exists, in the row-major order xlsx wants when it
is written back. `dimension()` gives the used range, or `None` for an empty
sheet, without a walk: the sheet keeps its column span as cells arrive. Only
after a cell in the leftmost or rightmost column is removed does it walk the
rows to narrow the span. `dimension_hint()` never walks: same rows, columns as
an upper bound.

`Worksheet::kind` tells a worksheet from a chart sheet (`SheetKind::Chart`,
`xl/chartsheets/`): one chart filling the window, the sheet's first entry of
`charts`, and no cells. `Worksheet::chart_sheet(title, chart)` makes one,
anchoring the chart as Excel does. The xlsx reader and writer keep chart
sheets as such, in their place among the sheets; xlsb reads them and writes
them as worksheets holding the chart (`writer::xlsb::losses` says so), and
a chart sheet with no chart is written as a worksheet.

`Spreadsheet::heap_size()` and `Worksheet::heap_size()` estimate the heap a
book or a sheet holds, to the order of magnitude, as a `HeapSize`: `cells`,
and `owned` - the rest, which a clone copies. The cells live in blocks of
rows a clone shares until one of them changes, and
`sheet.unshared_cell_bytes(&copy)` tells what of them two copies of a sheet
no longer share: what an undo history keeping both pays over one. Pictures
and carried parts count by their bytes; charts, shapes and the rest of the
model by the length of their `Debug` text, which is within a few times of
their allocations.

```rust
# use excelerate::model::Spreadsheet;
let mut book = Spreadsheet::new();
let before = book.clone();
if let Some(sheet) = book.sheet_mut(0) {
    sheet.set_at(1, 1, "edited")?;
}
let (now, then) = (book.sheet(0), before.sheet(0));
let extra = now.zip(then).map_or(0, |(a, b)| a.unshared_cell_bytes(b));
assert!(extra > 0 && extra <= book.heap_size().cells);
# Ok::<(), excelerate::Error>(())
```

## Column and row properties

Columns are stored as *runs*, the way the file writes them (`<col min="1"
max="16384" width="9.5"/>`), not expanded into 16k entries:

```rust
# use excelerate::{Col, Row};
# use excelerate::model::Worksheet;
# let sheet = Worksheet::new("S")?;
let width = sheet.column_width(Col::from_one_based(3)?);   // None -> sheet default
let height = sheet.row_height(Row::from_one_based(7)?);
# Ok::<(), excelerate::Error>(())
```

Later runs win over earlier ones covering the same column - that is how Excel
reads them, and reproducing it matters more than tidiness.

Writing one is a setter, not a push:

```rust
# use excelerate::{Col, Row};
# use excelerate::model::Worksheet;
# let mut sheet = Worksheet::new("S")?;
sheet.set_column_width(Col::from_one_based(3)?, Some(32.0));   // None: back to the default
sheet.set_column_hidden(Col::from_one_based(4)?, true);
sheet.set_row_height(Row::from_one_based(1)?, Some(28.0));
sheet.set_row_hidden(Row::from_one_based(2)?, true);
# Ok::<(), excelerate::Error>(())
```

`set_column_width` and `set_column_hidden` go through `column_entry`, which
splits a run covering several columns around the one being written, so its
neighbours keep the width they had and the file gets no overlapping `<col>`
elements.

## Everything else on the sheet

`merges`, `hyperlinks`, `data_validations`, `conditional_formats`,
`protection`, `protected_ranges`, `auto_filter`, `view`, `margins`,
`page_setup`, `header_footer`, `row_breaks`, `col_breaks` are all plain public fields. Read
them, mutate them, write the book back - no builders, no setters that only
assign.

## Charts

`Worksheet::charts` holds one `Chart` per chart frame in the sheet's drawing:
its name, anchor, title, plots with their series, axes and legend. A series
reads its cells through a formula (`DataSource::formula`) and keeps the values
Excel cached next to it; categories of several levels (`DataSource::Levels`)
stay markup, and `DataSource::levels` parses their cache, innermost level
first. Series fill and line (`ShapeFormat`: none, solid,
gradient or pattern), markers, data points, data labels, and a stock chart's
high-low lines and up/down bars, and the box of the chart, the plot area, the
title and the legend (`format` on each) are fields of the model, and so are
an axis's major and minor gridlines (`ChartAxis::major_gridlines`,
`minor_gridlines`: present or not, and their line) and the fonts - size,
bold, italic, typeface, colour, as `ChartFont`, bold and italic `None`
when inherited - of the whole chart
(`Chart::text`), of an axis, a title, the legend and data labels (`font` on
each, the element's `c:txPr`). Each keeps the element it was read from, so
pictures, effects, the rotation of labels and extensions the model does not
name survive an edit. A title typed into the chart carries its font in its
rich text, not in `Title::font`. A series' trend lines
(`Series::trendlines`: kind, name, line, forward and backward reach, pinned
intercept, whether the label shows the equation and R squared) are fields
too, and `Trendline::fit` works one out for drawing: the coefficients, the
points of the line, and the label's text (`TrendFit::equation`,
`TrendFit::r_squared_text`). So is the data table under the plot area
(`Chart::data_table`: which borders and whether the legend keys show), and
the error bars of a series (`Series::error_bars`: direction, which way, how
long, custom amounts as data sources), with `ErrorBars::ends` saying where
each bar ends. The rest stays in the `markup` fields as the
XML it was written in.

The cached values are what a program drawing the chart reads, and they go
stale when the cells change. `formula::chart::refresh_caches` reads them again
the way Excel does - numbers with gaps left out, labels as the cells show
them, hidden cells skipped when the chart plots visible cells only - either
for every chart or only for the references that cover the cells an edit
touched. A cache that comes out the same is left alone, so the chart still
goes back byte for byte.
`formula::chart::source_numbers` reads a source's cells as numbers with the
format code of its first cell, for categories Excel cached as text: the file
keeps no format for those, and a program formatting dates in its own locale
needs one.

The writer compares each chart with the copy taken when it was read. An
unchanged chart goes back as its original bytes. A changed one is rendered from
the model and its markup, and a chart built in code gets the elements Excel
writes for a new chart.

```rust
# use excelerate::model::Spreadsheet;
# use excelerate::model::chart::{
#     BarDirection, Chart, ChartAxis, ChartText, DataSource, Grouping, Plot, PlotKind, Series,
# };
let mut book = Spreadsheet::new();
let mut plot = Plot::new(PlotKind::Bar {
    direction: BarDirection::Column,
    grouping: Grouping::Clustered,
    three_d: false,
});
plot.series.push(Series {
    name: Some(ChartText::text("Revenue")),
    categories: Some(DataSource::strings("Worksheet!$A$2:$A$5")),
    values: Some(DataSource::numbers("Worksheet!$B$2:$B$5")),
    ..Series::default()
});
plot.axis_ids = vec![1, 2];
if let Some(sheet) = book.sheet_mut(0) {
    let mut chart = Chart::default();
    chart.name = "Revenue".into();
    chart.plots = vec![plot];
    chart.axes = vec![ChartAxis::category(1, 2), ChartAxis::value(2, 1)];
    sheet.charts.push(chart);
}
// Fill in the caches from the cells: one chart changed.
assert_eq!(excelerate::formula::chart::refresh_caches(&mut book, None), 1);
```

Two limits. A chart inside a group of shapes is positioned by the group, so
changing its anchor is not written; removing it is. A plot that needs axes and
names fewer than two existing ones makes the write fail instead of producing a
file Excel repairs.

### 2016 charts

Waterfall, funnel, treemap, sunburst, histogram, box and whisker and region map
are a different schema, read into `Worksheet::extended_charts` as `ChartEx`:
name, anchor, title and series, each series with its layout, name, visibility
and the data it reads (`Dimension`, one per role). Excel writes a hidden
defined name such as `_xlchart.v1.0` in place of the range;
`Dimension::reference` looks through it.

These are written by comparison too, but a changed one is edited inside its
part rather than rendered, because the part is mostly formatting the model does
not name: a colour per data point, label styles, subtotal bars. The title, each
series' layout, name, visibility and data are rewritten; the rest stays. A
removed chart is cut from the drawing, and one built in code gets Excel's
defaults for its kind.

```rust
# use excelerate::model::Spreadsheet;
# use excelerate::model::chart::{Anchor, ChartEx, ChartText, Dimension, DimensionRole, Marker, SeriesLayout};
let mut book = Spreadsheet::new();
let dimension = |role, numeric, formula: &str| Dimension {
    role,
    numeric,
    formula: Some(formula.into()),
    levels: Vec::new(),
};
let data = vec![
    dimension(DimensionRole::Categories, false, "Worksheet!$A$2:$A$5"),
    dimension(DimensionRole::Values, true, "Worksheet!$B$2:$B$5"),
];
let anchor = Anchor::OneCell { from: Marker::default(), width: 4_572_000, height: 2_743_200 };
let mut funnel = ChartEx::new(SeriesLayout::Funnel, data, anchor);
funnel.title = Some(ChartText::text("Pipeline"));
if let Some(sheet) = book.sheet_mut(0) {
    sheet.extended_charts.push(funnel);
}
```

A removed 2016 chart inside a group keeps its frame. What Excel draws for one
built in code has not been checked against Excel itself: no other program on
hand reads these charts.

## Pictures

`Worksheet::images` holds one `Image` per picture in the sheet's drawing: its
bytes, format, anchor, name and alt text. Cropping, borders, effects and the SVG
a modern Excel keeps beside a PNG fallback stay in the drawing as written.
`hidden` is the selection pane's eye, on pictures, shapes and charts alike:
the object stays in the file and the list, and a program drawing the sheet
skips it (`Worksheet::is_drawing_hidden`, `Worksheet::set_drawing_hidden`).

The writer compares each picture with what was read. An untouched one goes back
byte for byte. A moved one keeps its element and gets a new anchor, a renamed
one gets two attributes rewritten, and new bytes go into a media part of their
own (the SVG beside the old bytes is dropped, or it would be drawn instead). A
picture removed from the list is removed from the drawing; one built in code is
added to it, and a sheet with no drawing gets one.

```rust
# use excelerate::model::Spreadsheet;
# use excelerate::model::chart::{Anchor, Marker};
# use excelerate::model::image::Image;
# let png: Vec<u8> = b"\x89PNG\r\n\x1a\n".to_vec();
let mut book = Spreadsheet::new();
let from = Marker {
    col: excelerate::Col::new(1).unwrap_or_default(),
    row: excelerate::Row::new(2).unwrap_or_default(),
    ..Marker::default()
};
// 914 400 EMU to the inch: a picture one inch square at B3.
let anchor = Anchor::OneCell { from, width: 914_400, height: 914_400 };
if let (Some(mut logo), Some(sheet)) = (Image::new(png, anchor), book.sheet_mut(0)) {
    logo.description = "Company logo".into();
    sheet.images.push(logo);
}
```

`Image::new` tells the format from the bytes and returns `None` for a file Excel
would not show. A picture inside a group is placed where the group puts it
(see [Groups](#groups)). A picture
linked to a file outside the package has no bytes and is not in the list; it
stays in the drawing as written.

## Shapes

`Worksheet::shapes` holds one `Shape` per `<xdr:sp>` in the sheet's drawing -
boxes, arrows, callouts, text boxes: its name, alt text, anchor, turn
(`rotation` in 60 000ths of a degree clockwise, `flip_h`, `flip_v`), preset
outline (`geometry`, such as `rect` or `rightArrow`; `None` for a freeform one),
fill and outline (`format`, the chart's `ShapeFormat`), the text inside, a line
per paragraph, and the font of its first run (`font`, a `DiffFont`). Effects
and the formatting of later runs stay in the drawing as written.

A shape Excel draws usually states no colours of its own and takes them from
its style: `format.fill` is `None` and the shape is filled with the theme's
first accent. `effective_fill`, `effective_line` and `effective_font` give what
Excel shows, the style applied; `Fill::None` is "not filled", and a theme colour
becomes RGB through `ChartColor::resolve(book.theme.as_deref())`. A shape turned
between 45 and 135 or 225 and 315 degrees is anchored by its frame turned a
quarter: swap the anchor's width and height about its centre to get the frame.

Writing works as it does for pictures. An untouched shape goes back byte for
byte; a moved one gets a new anchor around the same element; a new outline or
turn is attributes; a new fill or line replaces those children of `xdr:spPr`
and keeps the rest; new text or a new font replaces the paragraphs and keeps
the first run's other formatting, so it looks like the old. A shape removed
from the list is removed from the drawing, and one built in code is added with
Excel's default look and whatever `format`, `font` and turn it was given.

```rust
# use excelerate::model::Spreadsheet;
# use excelerate::model::chart::{Anchor, Marker};
# use excelerate::model::shape::Shape;
let mut book = Spreadsheet::new();
let marker = |col, row| Marker {
    col: excelerate::Col::new(col).unwrap_or_default(),
    row: excelerate::Row::new(row).unwrap_or_default(),
    ..Marker::default()
};
let anchor = Anchor::TwoCell { from: marker(1, 1), to: marker(4, 4), edit_as: None };
let mut note = Shape::new("wedgeRectCallout", anchor);
note.text = "Check the totals\nbefore sending".into();
if let Some(sheet) = book.sheet_mut(0) {
    sheet.shapes.push(note);
}
```

Connectors (`<xdr:cxnSp>`) are not shapes here and stay in the drawing. A shape
inside a group is placed where the group puts it (see [Groups](#groups)).

### Stacking order

Charts, 2016 charts, pictures and shapes are four lists, and
`Worksheet::drawing_order` says how they stack, back to front, as
`DrawingRef::Chart(i)`, `ChartEx(i)`, `Image(i)` or `Shape(i)`: the order of
the anchors in the drawing, which the reader fills. The writer stacks the
anchors in `Worksheet::drawings_in_order()`: the objects the order names,
then the rest on top, each list in its order - which is where a new object
goes unless the order names it. An object inside a group stands with its
group, at the place of its frontmost member, and an element the model does
not hold stays above the object it followed. `Worksheet::remove_drawing(r)` takes an object out of its list and
out of the order, shifting the indexes after it; removing it from the list
by hand leaves the order pointing at the next one.

```rust
# use excelerate::model::{DrawingRef, Worksheet};
# let mut sheet = Worksheet::new("Sheet1")?;
// Send the first picture to the back.
sheet.drawing_order.retain(|r| *r != DrawingRef::Image(0));
sheet.drawing_order.insert(0, DrawingRef::Image(0));
# Ok::<(), excelerate::Error>(())
```

### Groups

`Worksheet::groups` holds Excel's groups (`<xdr:grpSp>`): a `DrawingGroup`
has a `name` and `members`, which are objects and other groups
(`DrawingRef::Group(i)`). Every member keeps an anchor of its own: one read
from a file is placed between the cells its group puts it on, so a program
draws members like any object and moves a group by moving each of
`group_objects(g)`. `group_anchor(g)` is the frame around them, and
`group_of(r)` the group that holds an object or group directly.

```rust
# use excelerate::model::{DrawingRef, Worksheet};
# use excelerate::model::chart::Anchor;
# use excelerate::model::shape::Shape;
# let mut sheet = Worksheet::new("Sheet1")?;
# sheet.shapes.push(Shape::new("rect", Anchor::default()));
# sheet.shapes.push(Shape::new("ellipse", Anchor::default()));
let pair = sheet.group(&[DrawingRef::Shape(0), DrawingRef::Shape(1)]);
assert_eq!(pair, Some(0));
assert_eq!(sheet.group_of(DrawingRef::Shape(1)), Some(0));
assert!(sheet.ungroup(0));
# Ok::<(), excelerate::Error>(())
```

`group` refuses fewer than two members, a member already in a group and a
2016 chart. `ungroup` hands the members to the group around, if any.
`remove_drawing(DrawingRef::Group(g))` removes the group with everything in
it; removing a member takes a group left with one member apart. A group
read and left alone is written back as it came, a renamed one gets its name;
any other is built anew around its members in xlsx and xlsb. xls drops
groups and writes the pictures in them on their own. Cells are measured at
the 7-pixel digit of Calibri 11, so a member read from a group on a sheet
with a wider default font lands a few pixels off, and a group turned or
flipped as a whole places its members as if it were not.

## Pivot tables

`Worksheet::pivot_tables` holds the reports on a sheet (`PivotTable`: name,
location, the fields on each axis, the values area with its functions, style,
grand totals), and `Spreadsheet::pivot_caches` the data they read
(`PivotCache`: source sheet and range, or a name, and the columns).

A cache field may compute its values (`CacheField::formula`: arithmetic over
the other fields, and worksheet functions as Excel allows them, such as
`IF(Sales>100, Sales*0.1, 0)`; functions need the `formulas` feature)
and may group them (`CacheField::grouping`): date parts - years, quarters,
months, days, senior levels first - or spans of numbers, values past the
range falling into the rest group. A file spells a multi-part grouping the
way Excel does: the base field carries the finest part, and a field per
coarser part points at it through `Grouping::parent`.

An untouched report or cache goes back byte for byte. One changed or built in
code is written the way excelize writes a new pivot: fields on their axes, the
values area and a placeholder for the laid-out rows, with the cache marked
`refreshOnLoad` so the application that opens the file lays the report out
from the source range. A changed cache is written without its records. A
report removed from the sheet takes its part with it.

`edit::refresh_pivot(&mut book, sheet, table, &PivotCaptions::default())`
lays a report out in the cells, as Excel's Refresh does, and lays out again
the series of every pivot chart whose `Chart::pivot_source` names it
(`PivotSource::locate` finds the report): a category per leaf row, a series
per leaf column, no totals. It reads the source,
writes labels and numbers in Excel's tabular form from the report's top-left
corner, clears the old report and brings the definition and its cache up to
date. `PivotCaptions` carries the words ("Grand Total", "Sum of {}",
"Years", "Qtr{}", "(other)"), English by default. Items unticked in a
field's filter (`PivotField::hidden_items`, a page filter's "Select Multiple
Items" too) leave their records out, and a grouping of chosen items
(`Grouping::discrete`, Excel's Group Selection) puts each value of its base
field under its group's label. Page filters stand above the report, a row
each with the field's name and the item it shows ("(All)", "(Multiple
Items)", or the item), and a blank row under them; a report too near the
top of the sheet moves down to make room, as in Excel. A field with a name
of its own (`PivotField::name`, Excel's Custom Name) shows it over its labels
and on its page filter row; a value field's caption is `DataField::name`.

```rust
# use excelerate::Range;
# use excelerate::model::Spreadsheet;
# use excelerate::model::pivot::{CacheField, CacheSource, DataField, PivotCache, PivotTable, Subtotal};
# fn main() -> Result<(), excelerate::Error> {
let mut book = Spreadsheet::new();
book.pivot_caches.push(PivotCache {
    id: 1,
    source: CacheSource {
        sheet: Some("Worksheet".into()),
        range: Some(Range::parse("A1:C100")?),
        name: None,
    },
    fields: ["Region", "Product", "Sales"]
        .iter()
        .map(|name| CacheField { name: (*name).into(), ..CacheField::default() })
        .collect(),
    ..PivotCache::default()
});
if let Some(sheet) = book.sheet_mut(0) {
    sheet.pivot_tables.push(PivotTable {
        name: "Sales by region".into(),
        cache_id: 1,
        location: Some(Range::parse("E1:G20")?),
        row_fields: vec![0],
        data_fields: vec![DataField { field: 2, subtotal: Subtotal::Sum, ..DataField::default() }],
        row_grand_totals: true,
        column_grand_totals: true,
        ..PivotTable::default()
    });
}
# Ok(())
# }
```

A report pointing at a cache the workbook does not have, or without a
location, makes the write fail. The fields' items are written from the
cache's shared items, so a hidden or reordered item of a changed report is
shown again in cache order.

## Slicers

`Worksheet::slicers` holds the slicer frames on a sheet (`Slicer`: name,
caption, columns, button height, style, the cache it shows and its anchor
in the drawing), and `Spreadsheet::slicer_caches` what they filter
(`SlicerCache`): a field of a pivot cache across the reports it lists
(`SlicerSource::Pivot`, with the items and which are selected), or a column
of a table (`SlicerSource::Table`, by the table's and the column's ids).
They are read from xlsx, and from xlsb as a view that is not written back
(`writer::xlsb::losses` lists them); the other formats leave them behind.

The filter is the source of truth, as in Excel: `edit::slicer_items(&book,
cache)` answers each button's label and whether it is down from the first
report's hidden items or the table's auto filter, and
`edit::select_slicer_items(&mut book, cache, &["North"], &captions)` sets
that filter - hidden items in every report the cache lists, each laid out
again with `refresh_pivot`, or the table's auto filter with its hidden rows
- and the cache's own record of it. An empty list clears the filter.
`edit::remove_slicer(&mut book, sheet, index)` deletes a slicer, and its
cache once no slicer shows it; the filter stays.

The parts travel as they came, with the model's changes spliced in: a
changed selection, caption, column count, style or button height, and the
sheet ids a cache names its reports' sheets by, which a rewrite numbers
again, and a changed anchor, which moves or sizes the frame in the drawing.
A renamed slicer renames its frame; a renamed cache renames its defined
name and the `cache` of the slicers showing it.

`edit::add_pivot_slicer(&mut book, sheet, &pivot, "Region", anchor)` and
`edit::add_table_slicer(&mut book, sheet, "Sales", "Region", anchor)` make a
slicer as Excel's Insert Slicer does - its cache with the defined name
beside it, its entry in the sheet's slicers part, its frame in the drawing,
the links and `<extLst>` entries - and return its index in the sheet's
`slicers`. A `Slicer` or `SlicerCache` pushed into the model by hand is not
written.

A refresh keeps a shared item the source no longer has in its place
(`CacheField::missing_items`), as Excel does, so a slicer's buttons, which
point at shared items by index, keep their values.

## Document properties

`Spreadsheet::properties` is what Excel shows under File > Info: title,
subject, author, keywords, comments, last editor, category, status, dates,
company, manager, and the fields a user adds under Custom. Text fields are
`Option<String>`, dates are ISO 8601 text as xlsx stores them, and nothing
sets `modified` on its own: whether a rewrite is a modification is the
caller's call.

```rust
use excelerate::model::{PropertyValue, Spreadsheet, Worksheet};

let mut book = Spreadsheet::empty();
book.add_sheet(Worksheet::new("Sheet1")?)?;
let props = &mut book.properties;
props.title = Some("Q3 sales".into());
props.creator = Some("Ann".into());
props.created = Some("2026-09-27T10:00:00Z".into());
props.set_custom("Department", "Sales");     // text
props.set_custom("Pages", 12_i64);           // a whole number
props.set_custom("Checked", true);
props.set_custom("Due", PropertyValue::Date("2026-12-31T00:00:00Z".into()));

// Names compare without regard to case, in any script.
assert_eq!(props.custom("department"), Some(&PropertyValue::Text("Sales".into())));
# Ok::<(), excelerate::Error>(())
```

In xlsx they are written by comparison, like charts: a part the model still
states goes back as its bytes. A changed `core.xml` or `custom.xml` is written
from the model; `app.xml` also holds Excel's own list of sheets and the
version that saved the file, so only `Company` and `Manager` change inside
it. What each other format keeps is in [File formats](formats.md).

## Carried parts

`OpaquePart` and `Attachment` are the escape hatch. Anything the crate does not
model, such as shapes, comments and their VML, is carried as raw bytes plus the relationship pointing at it, recursively. Chart
parts, drawings and media are carried as well, which is what lets an untouched
chart or picture go back byte for byte.

One part is deliberately *not* carried: `calcChain.xml`. It records the order
formulas were computed in, and after a rewrite it would be a lie.
