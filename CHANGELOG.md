# Changelog

## Unreleased

### Added

- Four functions Excel does not have: `ALLOCATE` (a total split by weights,
  the rounded shares adding up to it), `DATEPARSE` (a date read by a stated
  format), `UNPIVOT` (a wide table as a long one) and `AMOUNTINWORDS` (a sum
  of money in words, English or Russian, seven currencies). Excel shows
  `#NAME?` for them once it recalculates. A workbook that registered a custom
  function under one of these names now gets the built-in one.
- Trend lines of chart series (`c:trendline`): `Series::trendlines`
  (`Trendline`: `kind` as `TrendlineKind` - linear, exponential,
  logarithmic, polynomial of order 2 to 6, power, moving average with its
  period - `name`, `format`, `forward`, `backward`, `intercept`,
  `display_equation`, `display_r_squared`). Read and written in xlsx and
  xlsb; a changed one keeps its label and whatever else the model does not
  name. `Trendline::fit(&[(x, y)]) -> Option<TrendFit>` works the line out
  for drawing as Excel does: least squares (over the logarithms for
  exponential and power curves, so R squared matches `LOGEST`), a pinned
  intercept, the reach forward and back; `TrendFit` has the
  `coefficients`, `r_squared`, the `points` of the line, `value_at(x)`,
  and the label's text, `equation()` as `EquationRun`s with the powers
  raised and `r_squared_text()`, numbers squeezed as Excel's label shows
  them (`17.871`, `3E-05`).
- The data table under a chart's plot area (`c:dTable`): `Chart::data_table`
  (`DataTable`: `show_horizontal_border`, `show_vertical_border`,
  `show_outline`, `show_keys`), read and written in xlsx and xlsb; a changed
  one keeps its outline and font.
- Error bars of chart series (`c:errBars`): `Series::error_bars`
  (`ErrorBars`: `direction` as `ErrorBarDirection`, `bar_type` as
  `ErrorBarType` - both, minus, plus - `value_type` as `ErrorValueType` -
  custom, fixed value, percentage, standard deviation, standard error -
  `value`, the custom `plus` and `minus` as `DataSource`s, `no_end_cap`,
  `format`). Read and written in xlsx and xlsb; custom amounts the model did
  not change go back as read, `#N/A` and all; their formulas move with
  inserted rows and columns and `refresh_caches` reads their cells again.
  `ErrorBars::ends(&[(index, value)]) -> Vec<ErrorBarEnds>` says where each
  bar starts and stops as Excel draws it: standard deviation bars stand at
  the series' mean, standard error bars at each point, one custom value
  serves every point.
- Groups of drawn objects (`model::group`, `<xdr:grpSp>`):
  `Worksheet::groups` (`DrawingGroup`: name and members, a nested group as
  `DrawingRef::Group`), `Worksheet::group(&[DrawingRef]) -> Option<usize>`,
  `ungroup`, `group_of`, `group_objects` and `group_anchor` (the frame
  around the members). Read and written in xlsx and xlsb, nested to any
  depth: a group left alone goes back as its bytes, a renamed one gets its
  name, any other is rebuilt around its members in sheet coordinates,
  keeping the connectors and unmodelled groups it held. Members stack
  together in `drawings_in_order`, where the frontmost one was;
  `remove_drawing(DrawingRef::Group(g))` removes a group with its contents,
  and removing a member takes a group left with one member apart. xls
  writes the pictures of a group on their own.
- `formula::eval::steps(book, sheet, at) -> Vec<Step>`: Excel's Evaluate
  Formula. Each `Step` is the formula text with the parts already worked out
  replaced by their values, the `span` of the part worked out next, and its
  `value`; the last step's value is the result. Left to right, innermost
  first; a one-cell reference is a step, a range stays for its function;
  `IF` takes one branch, `IFERROR`/`IFNA` their fallback only when caught;
  `LET`, `LAMBDA` and the other functions that evaluate their own arguments
  are one step. The text is printed from the parse tree (no spaces,
  upper-case names).
- `formula::eval::steps_with(book, sheet, at, &Options)`: the same steps
  with the caller's functions (`Options::with_functions`); `steps` is it
  with `Options::default()`.
- Custom views (`model::custom_view`): `Spreadsheet::custom_views`
  (`CustomWorkbookView`, `<customWorkbookViews>`: name, GUID, the active
  sheet as a tab index, the other attributes as written) and
  `Worksheet::custom_views` (`CustomSheetView`, `<customSheetViews>`: GUID,
  zoom, mode, top left cell, state, panes, selection, the switches, and the
  print settings and filter carried as `markup`). Read and written in xlsx;
  `edit::move_sheet` and `edit::remove_sheet` keep a view's active sheet on
  its tab. xlsb does not write them (`XlsbLoss::CustomViews`), xls neither.

- `Worksheet::ignored_errors`: Excel's Ignore Error (`<ignoredErrors>`), an
  `IgnoredError` per `<ignoredError>` with its cells and a flag for each
  error-checking rule (`evalError`, `twoDigitTextYear`,
  `numberStoredAsText`, `formula`, `formulaRange`, `unlockedFormula`,
  `emptyCellReference`, `listDataValidation`, `calculatedColumn`). Read and
  written in xlsx; inserted and removed rows and columns move the cells.
  xlsb does not write it (`XlsbLoss::IgnoredErrors`), xls neither.
- `hidden` on `Image`, `Shape`, `Chart` and `ChartEx`: the object is hidden
  from the sheet (`cNvPr hidden`), as the selection pane's eye hides it.
  Read and written in xlsx and xlsb, alone or inside a group; a picture
  carries it in xls (`fHidden` of the group shape booleans).
  `Worksheet::is_drawing_hidden` and `Worksheet::set_drawing_hidden` answer
  and set it by `DrawingRef`, for a program that draws the sheet in
  `drawings_in_order` and skips the hidden ones.
- `PivotField::items` (the order the report shows a field's items in,
  `<item x>` of `<pivotField>`) and `PivotField::sort` (`PivotSort`,
  `sortType`), read and written in xlsx; xlsb reads and writes the order
  and the sort (`fAutoSort` and `fAscendSort` of `BrtBeginSXVD`), and an
  item's `fMissing`.
- Slicers as a model (`model::slicer`): `Worksheet::slicers` holds the
  frames on a sheet (`Slicer`: name, caption, `show_caption`,
  `column_count`, `row_height`, `style`, the cache shown, the anchor read
  from the drawing) and `Spreadsheet::slicer_caches` what they filter
  (`SlicerCache` with `SlicerSource::Pivot`, the reports by sheet title and
  name and the items with their selection, or `SlicerSource::Table`, by
  table and column id). Read from xlsx; the parts still travel as they
  came, with a changed selection or slicer spliced into them, so an
  untouched slicer goes back byte for byte.
  `edit::slicer_items` answers each button's label and state from the
  filter it drives, `edit::select_slicer_items` presses them - hidden items
  in every report of a pivot slicer, each refreshed, or the auto filter of
  a table slicer's column - and `edit::remove_slicer` deletes a slicer, its
  part entry and frame, and its cache with the defined name once no slicer
  shows it. `edit::rename_sheet` renames the sheets a cache names.
  `Slicer::anchor` changed moves or sizes the frame: the drawing takes the
  new anchor around the frame as it came, and an untouched drawing goes
  back byte for byte.
- `edit::add_pivot_slicer` and `edit::add_table_slicer` make a slicer as
  Excel's Insert Slicer does, on a field of a pivot table or a column of a
  table, and return its index in the sheet's `slicers`: the cache part
  (`x14:tabular` with the pivot cache's `pivotCacheId` and the items,
  pressed as the report filters them, or `x15:tableSlicerCache`), its
  relationship, its entry in the workbook's `x14`/`x15:slicerCaches`, the
  defined name `Slicer_<field>` standing for `#N/A`, the sheet's slicers
  part (new or added to) with its relationship and `x14:slicerList` entry,
  the frame in the drawing (new or added to) - a graphic frame in
  `mc:AlternateContent` with the fallback shape - and the content types.
  A pivot field the cache lists no items for gets them from the source; a
  pivot cache without an id for slicers is given one, added to its part's
  `<extLst>` when nothing else about it changed.
- Charts: `DataSource::levels` parses the cache of categories of several
  levels (`DataSource::Levels`, carried as markup): each level innermost
  first, as `(point index, label)`, an outer level labelled where its group
  starts. Points at or past `ptCount` are dropped; malformed markup gives
  what was read before it broke.
- `edit::refresh_pivot` (and so `refresh_all_pivots`) lays out again the
  series of every chart whose `pivot_source` names the refreshed report, as
  Excel's pivot chart follows its report: a category per leaf row, a series
  per leaf column, subtotals and grand totals left out. Two row fields or
  more make categories of several levels (`DataSource::Levels`); a series
  is named by its column labels joined with " - ", or by the total word of
  `PivotCaptions::total` when no field is across. As in Excel's files, the
  references span the report's headers and body, totals included, and the
  caches hold the leaves only; each series keeps the look of the one that
  stood in its place.
- Charts: `Chart::pivot_source`, the pivot table a pivot chart shows
  (`c:pivotSource`) as `PivotSource`: the report's name as the file writes
  it, `[Book1.xlsx]Sheet1!PivotTable1`, and `fmt_id`. Written after the
  style and colour mapping and before the chart, so xlsx and xlsb keep it
  through a rewrite; before, it stayed in `ChartMarkup::before_chart`.
  `PivotSource::locate` finds the report in a workbook as a sheet and an
  index into `Worksheet::pivot_tables`, ignoring the book part and case.
  The field buttons (`c:pivotFmts`, `c14:pivotOptions`) stay carried
  markup. A struct literal naming every field of `Chart` needs the new
  field, or `..Default::default()`.
- Charts: `Chart::view_3d`, the 3-D view (`c:view3D`) as `View3D`: tilt,
  turn, depth, height, right-angle axes and perspective, each `None` when
  the file leaves it out. Read clamped into the schema's ranges, written
  between pivot field buttons and the floor, so xlsx and xlsb keep it
  through a rewrite. Before, the element stayed in
  `ChartMarkup::before_plot_area`.
- `progress::Options::threads(n)` caps the threads an operation uses:
  reading xlsx, writing, and recalculating. `1` keeps the work on the
  calling thread; the default is unchanged, the cores up to sixteen.
  `writer::xlsb::write_xlsb_to_with`, `writer::ods::write_ods_to_with` and
  `formula::eval::Dependencies::of_with` take the options for that.
- `style::format::color` answers the colour the section a value is shown
  through names: `SectionColor::Red` and the seven other names, in any
  case, or `SectionColor::Index(n)` for `[ColorN]`, 1 to 56. It chooses the
  section as `format` does.
- `writer::xlsb::losses` lists what `write_xlsb` would leave out of a
  workbook, as `XlsbLoss`: a sheet's form controls, sparklines and
  scenarios, a cell formula written as its value, a validation or
  conditional format rule no record holds (one calling `LAMBDA`), a
  calculated column formula and a defined name written as `#REF!`. It
  compiles the formulas by the code that writes them.
- Charts: `Title::format` and `Legend::format`, the fill and outline of
  their box (`c:spPr`), read and written like a series' format. Before, the
  element stayed in `markup` and a program could not see or change it.
  A struct literal naming every field of `Title` or `Legend` needs the new
  field, or `..Default::default()`.
- Chart sheets: `Worksheet::kind`, `SheetKind::Worksheet` or
  `SheetKind::Chart`, and `Worksheet::chart_sheet(title, chart)`. The xlsx
  reader marks a sheet read from `xl/chartsheets/` (xlsb's too), and the
  xlsx writer writes a chart sheet as `xl/chartsheets/sheetN.xml`: its code
  name, tab colour, zoom, margins, header and footer and the drawing with
  its chart, in its place among the sheets. Before, a chart sheet was read
  as a worksheet holding its chart and written as one, the original part
  carried beside it unused. `writer::xlsb::losses` lists a chart sheet as
  `XlsbLoss::ChartSheet`: xlsb writes it as a worksheet.
- `Spreadsheet::heap_size` and `Worksheet::heap_size` estimate the heap a
  book or a sheet holds, to the order of magnitude, as `model::HeapSize`:
  the cells, and the rest a clone copies. Pictures and carried parts count
  by their bytes, the rest of the model by the length of its `Debug` text.
  `Worksheet::unshared_cell_bytes` tells what of the cells two copies of a
  sheet no longer share, block by block, as an undo history needs.
- Charts: `ChartAxis::major_gridlines` and `minor_gridlines`, whether an
  axis has them and their line, as `ShapeFormat`; and `font`, a
  `ChartFont`, on `ChartAxis`, `Title`, `Legend` and `DataLabels`, read
  from and written to their `c:txPr`. A font changed on an element read
  from a file is set into its `a:defRPr`, so the rest of the element - the
  rotation of axis labels among it - stays; that goes for `Chart::text`
  too, which before was rebuilt whole. Before, all of it stayed in the
  markup. `AxisMarkup::gridlines` is no longer filled by the reader, and
  is written only when both gridline fields are `None`. `ChartFont` is now
  `Eq`, and the reader keeps only a finite size. A struct literal naming
  every field of `ChartAxis`, `Title`, `Legend` or `DataLabels` needs the
  new ones, or `..Default::default()` where the type has it.
- `Worksheet::background`, the picture tiled behind a sheet's cells, as
  `image::Background` (the bytes and the format), read from and written to
  xlsx (`<picture r:id>`) and xlsb (`BrtBkHim`). Before, xlsx carried the
  media part but dropped `<picture>`, so Excel showed no background, and
  xlsb lost it whole.
- `Worksheet::drawing_order`, how the sheet's charts, 2016 charts,
  pictures and shapes stack, back to front, as `DrawingRef`s into their
  four lists. The readers of xlsx and xlsb fill it from the order of the
  anchors in the drawing, and the writers stack the anchors by
  `Worksheet::drawings_in_order()`: the objects it names first, the rest
  on top in list order, so a new object can go under the ones read.
  `Worksheet::remove_drawing` removes an object from its list and from the
  order. A drawing already in order is written as before.
- Pivot tables: `PivotField::name`, the name a field is shown by (Excel's
  Field Settings, Custom Name), read from and written to `<pivotField name>`
  and xlsb's `irstName` of `BrtBeginSXVD`. `edit::refresh_pivot` puts it
  over the field's labels and on its page filter row in place of the
  source column's heading; a value field keeps its own caption. A struct
  literal naming every field of `PivotField` needs the new one, or
  `..Default::default()`.

- `shared::set_utc_offset_minutes` sets how far local time is from UTC, for
  the process: `TODAY` and `NOW`, and the year a date written without one
  is given, read the clock moved by it. It is 0, UTC as before, until set;
  the crate knows no time zones, so the application finds the offset.
- xlsb slicers are read: the binary caches (`BrtBeginSlicerCacheDef`, the
  pivot tables and items of a pivot slicer, `BrtBeginTableSlicerCache` of
  a table slicer) and slicers parts (`BrtBeginSlicer`) fill
  `Spreadsheet::slicer_caches` and `Worksheet::slicers`, anchored by their
  frames in the drawing, as a view without an origin: they are not written
  back. `writer::xlsb::losses` lists a sheet's slicers as the new
  `XlsbLoss::Slicers`, from xlsb or xlsx alike.

### Fixed

- xls: a written file has every record MS-XLS makes obligatory - Excel 2024
  offered to repair each one of ours. The calculation, window and code page
  settings, headers, footers, margins and the page setup are there, `EXTSST`
  too; font names are always wide, a column points at a cell format, a row
  carries its height and its columns, merges follow the window, only the
  sheets the view selects are selected, and the references of a defined name
  are of the reference class. A hidden sheet is written hidden. **Not yet
  opened in Excel after the change.**
- xls: a chart on a sheet no longer ends the reading of the sheet and no
  longer leaves the cache of its series in the cells; what followed it -
  merges, panes, drawings - was lost. A chart sheet reads as an empty one.
  `Worksheet::visibility` is read.
- xlsb: functions newer than Excel 2007 no longer open as `#NAME?`: they are
  called through a name of the workbook, as Excel does, and `FILTER` and
  `SORT` carry their `_xlfn._xlws.` prefix.
- A pivot field grouped by dates or by spans of numbers is written, in xlsx
  and xlsb, with its items as dates and numbers, the bounds of the grouping
  and the list of its groups; Excel repaired an xlsb file without them. A
  field nobody refreshed gets its items from the source. A second grouped
  date field names its levels "Years2" and so on.
- xlsb: the items Excel writes in runs (`BrtBeginPCDIRun`) are read into
  `CacheField::shared_items`; a cache written by Excel read as having none.
- The last span of a number grouping takes the end of the range in, as in
  Excel: 0 to 60 by 20 gives 0-19, 20-39, 40-60, and 60 is no longer in a
  span of its own.
- Inserting and removing rows or columns moves the source range of pivot
  caches and the place of the reports, and `rename_sheet` renames the source
  sheet. A cache or report that only moved keeps its part.
- xls, xlsb, ods: a circular formula without a stored result is written with
  a number - iterated when the workbook iterates - and not with `#REF!`,
  which went round the cycle in Excel for good.
- ods: a formula without a stored result is written with its value; Excel
  showed the cell empty.
- html: a cell has one class, `styleN`, and no `columnN` beside it, and a
  `<br>` stays in its cell in Excel. Excel ignored the styles and number
  formats of cells with two classes.
- xlsx: the panes, selection, margins, page setup, page breaks and filter of
  a custom view are no longer read as the sheet's own, which replaced them.

- A renamed slicer or slicer cache is written consistently: a changed
  `Slicer::name` renames the frame in the drawing (`sle:slicer` and the
  shape's `cNvPr`), which kept the old name and lost the slicer its frame;
  a changed `SlicerCache::name` renames the cache part's root, the
  workbook's `Slicer_...` defined name and the `cache` of every slicer
  showing it. A changed attribute of `<slicer>` is now replaced where it
  stands instead of moving to the end of the tag.
- A blank among a pivot cache field's shared items (`<m/>`, xlsb
  `PCDIMissing`) is read into `CacheField::shared_items` as an empty string
  in its place instead of being skipped: the indexes of the reports' items
  and of a slicer's count it, so the labels after it were shifted and a
  rewritten report pointed at the wrong items. It is written back as `<m/>`
  (`u="1"` once the source has no blank) with `containsBlank="1"`, and a
  refresh keeps it while the source has a blank. A field whose only item
  is a blank still lists none.
- `edit::refresh_pivot` keeps a shared item the source no longer has in
  its place, as Excel does while `missingItemsLimit` is unset, instead of
  dropping it and shifting the indexes after it: a slicer's buttons, which
  point at shared items by index, named the wrong values after such a
  refresh. The item is listed in the new `CacheField::missing_items`, left
  out of the report, written `u="1"` in the cache and `m="1"` among the
  report's items, and read back from both; a hidden item stays hidden. A
  field the cache lists items for is refreshed even off the report, where
  before its items were emptied. The cache's `pivotCacheId`
  (`x14:pivotCacheDefinition`, the id a slicer cache names it by) is read
  into the new `PivotCache::slicer_id` and written with a cache written
  from the model, where before a refresh lost it and the slicers pointed
  at nothing.
- `edit::refresh_pivot` keeps the order of a field's items, as Excel's
  refresh does: the report shows them where they were, new items go last,
  and the cache's shared items keep their places -
  so a slicer's buttons (which point at them by index) no longer reorder
  after a refresh or `edit::select_slicer_items`. Before, every refresh
  sorted them, putting `JAN`…`DEC` in alphabetical order. A field with no
  items yet, or one sorted ascending or descending, is sorted; months and
  weekdays (English and Russian, full and short) sort in the calendar's
  order, as Excel's built-in custom lists put them.
- Pivot tables: items unticked in a field off the report
  (`PivotField::hidden_items`, as a slicer on the field leaves them) filter
  the report in `edit::refresh_pivot`, and a changed report writes them
  (`<item h="1">` under the field), as Excel does. Before, they were
  ignored by the layout and dropped on write.
- xlsx: a slicer cache's `tabId`s are written as the sheet ids the writer
  gives, which number the sheets from 1 in tab order. Before, a workbook
  whose sheet ids were not in tab order kept the old ids, and its slicers
  named the wrong sheet's reports.
- xlsx: the relationship ids a carried `<extLst>` names - the slicer
  caches of the workbook, the slicers of a sheet - follow their parts when
  the writer numbers relationships afresh. Before, a rewritten workbook's
  `x14:slicerCache r:id` could name the shared strings or the theme, and a
  sheet's slicer list whatever part took its old id.
- `edit::rename_sheet` renames the sheet in the `PivotSource::name` of
  every pivot chart, as Excel does; before, `PivotSource::locate` found no
  report after a rename. The book part stays, and a bare sheet stays bare
  as Excel writes it, a quoted one quoted again.
- Charts: a changed 3-D chart whose plot lists `<c:axId val="0"/>`, as
  Excel saves a 3-D column, line or area chart with no series axis, is
  written again. The check before writing took `0` for an axis the chart
  lacks and refused it; it now names no axis and is written back as read.
- xls: the sheet background (`Worksheet::background`) is written as a
  `BITMAP` record, a 24-bit bitmap continued over `CONTINUE` records, and
  read back as a BMP. A BMP of 24 or 32 bits and a PNG are turned into the
  bitmap, transparency over white; a JPEG, GIF, TIFF or metafile
  background, an interlaced PNG, a palette BMP and a picture over 16 M
  pixels are left out, as before.
- xls: pictures are written back to front in `Worksheet::drawings_in_order`
  order, and the reader fills `drawing_order`, so the stacking order
  survives an xls file. Before, they went out in list order.
- A number format whose first or second section states a condition, as
  `[>100]0;[<=0]0;0`, picks the section by it, not by the sign: 50 went to
  the first section with 150. The first section takes the values its
  condition holds for, then the second; the rest go to the third when both
  state one, else to the section without one. A section that holds only
  negatives, as `[<0]`, drops the minus as the negative section does.

### Changed

- A chart, picture or shape inside a group is read with an anchor of its
  own, where the group places it, instead of the group's anchor, and moving
  it is written (the group is rebuilt).
- Breaking: `ChartFont::bold` and `ChartFont::italic` are `Option<bool>`,
  not `bool`. `None` is a `c:txPr` without the `b` or `i` attribute, which
  inherits from the level above; `Some(false)` is `b="0"`, which switches
  off bold the chart font (`Chart::text`) turns on. The xlsx reader reads
  the attribute as it is and the writer writes it only when it is `Some`.
  Before, an absent attribute and `b="0"` both read as `false`, and a font
  built in code could not say "not bold" over a bold chart font.
- Reading a shared string table past 8 MB parses it on several threads,
  cut where an `<si>` begins, the way the rows of a large sheet are. A
  70 MB, million-row workbook whose strings take 257 MB of XML reads in
  0.66 s instead of 1.08, another with 53 MB of strings in 0.48 s instead
  of 0.63; the peak memory is the same. Smaller tables, and every table
  under wasm, are read as before.
- A workbook with two or more sheet parts of a megabyte or more reads its
  sheets on several threads, each through its own view of the package,
  which is read into memory whole for that (its compressed size). The
  threads are shared out: sheets read side by side cut their rows into
  pieces only with the cores left over. Progress is reported in sheet
  order as before, and the first sheet in order that fails is the error.
  The 650 000-formula workbook of 23 sheets reads in 0.17 s instead of
  0.64, its peak memory 15 MB higher. Streamed reads (`row_sink`) and wasm
  read one sheet at a time.

## 0.23.0

### Added

- xlsb: an auto filter (a sheet's or a table's) keeps every kind of column
  criteria: a list of values and dates, top ten, dynamic, colour and icon,
  and a hidden button. Before, only custom conditions were written, and
  every other filtered column came back unfiltered.
- xlsb: the saved sort (`sort_state`) of a sheet, an auto filter and a
  table is written and read back, its keys by value, custom list, cell or
  font colour and icon. An East Asian sort method reads back as `stroke`:
  the record keeps one bit for it.
- xlsb: dynamic arrays are written and read back as dynamic. Before, the
  writer had no metadata part and the reader ignored it, so a spilling
  formula came back as a Ctrl+Shift+Enter array fixed to its last size.

- xlsb: margins, the page setup and the print options are read back; they
  were written and then lost on reading, in Excel's own files too. The
  printer settings part travels with them. An unset number of the page
  setup is written as the schema's default (Letter, 600 dpi) rather than
  A4 at 300 dpi, so that it means the same as in xlsx.

- xlsb: a pivot cache field's grouping is written and read back: a date
  grouping by days, months, quarters and years (several parts get a level
  field each, as in xlsx), spans of numbers and groups of chosen items.
  Before, a grouped field went out and came back ungrouped. A calculated
  field's formula is still left out.

- xlsb: threaded comments and the list of their authors travel through
  an xlsb, written and read as the XML parts they are in xlsx. Before,
  only the legacy note beside each thread survived.

- xlsb: the calculation settings are written and read back: manual mode,
  iteration with its limits, recalculation on opening, R1C1 references,
  precision as displayed, the thread count. Before, the writer always
  wrote Excel's defaults and the reader ignored the record, so an
  iterating workbook stopped iterating on the way through xlsb.

- xls: a sheet keeps every picture and form control it draws, up to the
  65 535 the object id allows. Before, the writer gave a drawing one cluster
  of shape ids and dropped every object past the 1022nd without a word.

- xls: a workbook encrypted with the plain RC4 of Excel 97 and 2000 is read,
  with the password given or, without one, the one Excel uses for a workbook
  encrypted only to be opened read-only. Before, it was refused with
  `Error::Encrypted`.

- xlsb: hyperlinks, sheet protection (the old verifier and the ISO hash),
  headers and footers, page breaks, the tab colour and the outline and
  fit-to-page flags are written and read back.
- xlsb: data validations are written and read back, those whose formula
  reaches another sheet or calls a function newer than the format in the
  record Excel 2010 added for them. A formula with LAMBDA in it is still
  left out.
- xlsb: conditional formats (every rule kind, colour scales, data bars,
  icon sets) and the differential styles they point at are written and read
  back. A rule whose formula reaches another sheet or calls a function newer
  than the format goes in the records Excel 2010 added for it, as does a
  scale whose stop needs them, an icon set of 2010 (`3Stars`, `3Triangles`,
  `5Boxes`) and a data bar with the 2010 look (negative colours, axis,
  solid fill, border).
- xlsb: notes are written and read back, with the VML boxes behind them;
  charts, pictures and shapes travel as the drawing XML they are in both
  formats, and are read into the model as from xlsx.
- xlsb: the reader keeps the workbook's theme. Before, a theme colour read
  from an xlsb was written back against the default theme.
- xlsb: tables are written and read back with their filter, columns,
  totals and style, and a calculated column whose formula has no
  structured reference.
- xlsb: protected ranges are written and read back with either kind of
  password; their Windows security descriptor is not carried.
- xlsb: structured references (`Sales[Amount]`, `Sales[[#Totals],[Tax]]`,
  `[@Price]` in a calculated column) are written and read back. Before, a
  cell formula with one was written as its value and read as its cached
  value, and such a calculated column was dropped.
- xlsb: pivot tables and their caches are written and read back: fields on
  their axes, hidden items, page filters, values with their function and
  format, grand totals, style. The cache goes without records and refreshes
  on load; a field's grouping is neither written nor read.

### Changed

- A full recalculation uses up to sixteen threads instead of eight: with the
  chains no longer computed twice, the extra threads pay (the waves of a
  650 000-formula workbook in 0.96 s instead of 1.4). What the threads shared
  is freed on a thread of its own, and storing the results finds an array
  formula's area by its cell instead of looking through the sheet's list for
  every result. That workbook recalculates in 2.3 s instead of 3.5.
- Recalculation holds much less memory, and is no slower for it. A rectangle
  read by one formula alone is kept only while that formula is computed,
  not to the end of the pass; each formula's references are kept sorted and
  once each; the graph of what reads what packs its lists into one vector
  each. On the 650 000-formula workbook the heap peaks at 460 MB instead of
  968 (the book itself is 144), the process at 0.6 GB instead of 1.43, and
  a full recalculation takes 2.1 s instead of 2.3. A `Dependencies` kept for
  edits holds 98 MB instead of 195, and the graph it keeps 140 MB instead of
  226; an edit takes 2.3 s instead of 3.5, its process 0.72 GB instead of
  1.35.

- Writing is faster with the same contents. A package part past 4 MB is
  compressed in 1 MB pieces on several threads, each piece starting from
  the 32 KB before it, so the file is as small as before to within 0.03 %;
  smaller parts, and everything under wasm, are written as before, byte for
  byte. Cells are written straight onto the sheet's text, and xlsb parses
  its formulas on several threads. On a 70 MB, million-row workbook xlsx
  writing takes 2.7 s instead of 7.0 and xlsb 4.2 s instead of 6.2; on the
  650 000-formula workbook xlsx 0.84 s instead of 1.53 and xlsb 3.0 s
  instead of 3.9. The pieces take about 80 MB more at the peak of writing
  that workbook.
- Reading a sheet part past 8 MB parses its rows on several threads. The
  part is still inflated as a stream, on the calling thread, and cut where
  a row begins into 1 MB pieces, no more than a few dozen megabytes of them
  at a time; everything outside the rows, and the sheet's last rows, are
  read as before, and so is every sheet under wasm and every streamed read
  (`row_sink`). A 70 MB, million-row workbook reads in 1.0 s instead of
  3.9, a 39 MB one in 0.37 s instead of 2.2, the 650 000-formula workbook
  in 0.56 s instead of 0.76; the peak memory of the read grows by 30 to
  110 MB, about half of it the allocator's per-thread arenas.

### Fixed

- Writing the same workbook twice gives the same bytes again. Parts carried
  unparsed came in the order of a hash map, which changes from run to run,
  so a workbook with a chart or a picture pointing at several parts wrote
  them, and its `[Content_Types].xml`, in a different order each time.
- Recalculation orders the formulas behind `INDIRECT` of a text put together
  from pieces, `INDIRECT("data."&B1)`, working the text out on stored values,
  and a defined name scoped to one sheet no longer hides the workbook's name
  of the same spelling from the dependency index on other sheets. Either gap
  let every thread of a parallel pass compute the same chain for itself: a
  full recalculation of a 650 000-formula workbook went from 6.9 to 3.7 s, an
  edit from 6.5 to 3.7 s, with the same values. `precedents` follows such an
  `INDIRECT` too.

## 0.22.0

### Added

- `edit::copy_sheet(book, sheet, title)`, and `copySheet` in JS: Excel's Move
  or Copy with "Create a copy". The copy gets its own drawing, chart, picture,
  comment and pivot parts; its formulas, chart series, validations,
  conditional formats and names that named the original read the copy; its
  tables take the next free name. Slicers, timelines and threaded comments
  stay behind.
- `edit::paste_special` with `PasteSpecial`, `Paste` and `PasteOperation`,
  and `pasteSpecial` in JS: paste values, formulas, formats, or either with
  number formats; add, subtract, multiply or divide into the cells under;
  skip blanks; transpose. Values pasted over their own block turn formulas
  into results.
- `progress::Options::codepage(page)`, and the same as the sixth argument of
  `Book.read` and `Workbook.read` in JS: the code page in which to read the
  text of an Excel 5 or 95 workbook that has no `CODEPAGE` record. Excel
  reads such a file in the code page of its system; without the option the
  reader assumes 1252, and Russian comes back as `Ðàñ÷åò`. A workbook that
  names its page is still read in it, unlike `read_xls_from_in`, which
  overrides the record.
- `Book.forEachRow` and `Workbook.forEachRow` take `maxExpanded` and
  `codepage` after `formatted`, as `Book.read` does.
- `progress::Options::streaming_every_sheet(sink)`, and `null` for the sheet
  of `forEachRow`: every sheet goes to the sink one after another and no
  grid is kept. `streaming(sheet, sink)` still reads every other sheet
  whole, so a workbook whose sheets do not fit in memory together could not
  be read at all; an export of 1.29 GB and 43 sheets now reads in Node at a
  2.7 GB peak. `RowBatch::index` says which sheet a row is from, and the JS
  callback gets it as its third argument.
- `Book.readRows(bytes, options, callback)` and `Workbook.readRows`: the
  stream of `forEachRow` handed over as `RowBlock`s of about 64K cells,
  values in typed arrays and all text in one string, instead of a JS array
  per row. `getRowsAt(sheet, first, count, formatted?)` packs rows of a read
  workbook the same way. A full pass over a 70 MB xlsx with numbers shown:
  8.7 s against 15.4 s for `forEachRow`.
- `formatted: "numbers"` in `getRowAt`, `forEachRow` and the row blocks:
  displayed text for number cells only, `""` for the rest.
- Python: `open`, `load`, `Book.open` and `Book.from_bytes` take `codepage`
  and `max_expanded` by name.
- `reader::ods::read_ods_from_limited`, the ods reader with the expansion cap
  given, as xlsx and xlsb have it.

### Changed

- `Book.read`, `forEachRow` and `readRows` grow wasm memory once before
  reading a file of 1 MB or more, by eight times its size up to 1 GiB.
  V8 ran a full garbage collection on every 64 KB step of growth, about
  3,700 of them on a 70 MB xlsx; `Book.read` of it takes 6.8 s, not 8.9 s.

### Fixed

- Renaming or removing a sheet rewrites the formulas of data validation
  lists, conditional formats, form control links and table column formulas,
  as it does cell formulas: a drop-down reading `Lists!$A$1:$A$5` used to
  keep the old name after `Lists` was renamed. Inserting and removing rows
  and columns moves the references in those formulas too; before, only the
  cells the rules cover moved.
- An ods read through `read_bytes_limited` and `Book.read` kept the default
  512 MB expansion cap whatever cap was given, and refused a package past it
  however it compressed. It now takes the cap given and the same rule as
  xlsx: past the cap, only a package that expands more than a hundred times
  its size is refused.

## 0.21.0

### Added

- `Dependencies::keep_graph`: a kept index now keeps, beside it, the graph
  of what reads what that every edit walks, built by the first edit. On the
  largest workbook in the corpus (651,614 formulas) a repeated edit went
  from 8.1 s to 6.9 s, for 250 MB more while the index lives;
  `keep_graph(false)` turns it off, in JS `setKeepGraph(false)`. The free
  `recalculate_from` does not keep one.

- `formula::eval::missing_files` (in JS `missingFiles`): the files formulas
  name by file - `[prices.xlsx]Sheet1!A1` - that no link holds, what Excel
  would ask for, `INDIRECT` included: a cell calling it is computed to see
  the reference it builds. A link whose `path` is that file answers those
  formulas.
- Solver: the Evolutionary method (`SolverMethod::Evolutionary`) for models
  that are not smooth, a seeded genetic search inside the variables' bounds.
  A model saved by Excel with it (`solver_eng` 3) now reads as Evolutionary
  instead of GRG Nonlinear.
- Solver: `Solved::sensitivity`, Excel's Sensitivity report as data for an
  optimum Simplex LP finds without integer constraints - reduced costs and
  objective coefficient ranges of the variable cells, shadow prices and
  right-side ranges of the constraints, read off the final tableau. Checked
  against the textbook Wyndor Glass model and by solving again.
- Trace Precedents and Trace Dependents: `formula::eval::precedents` lists
  what a formula reads, one rectangle per reference, a defined name followed
  to its ranges; in JS `precedents`/`precedentsAt` and
  `dependents`/`dependentsAt` (the latter over `Dependencies::readers`).
- HTML from Excel and LibreOffice reads as values, not as the text they
  show: `x:num`, `x:str`, `x:bool`, `x:err` and `mso-number-format` (Excel's
  clipboard and Save as Web Page, and the "xls" exports that are really
  HTML), `sdval` and `sdnum` (LibreOffice). A number shown as
  `1 234,50 ₽` or a date shown as `12.12.2026` used to arrive as text.
- The HTML writer writes the same attributes next to its own `data-` ones,
  and the number format as `mso-number-format`, so a table copied into Excel
  or opened by it gets numbers and formats; text cells are marked `x:str`,
  so `00123` stays text.

- Pictures and form controls in xls, both ways. The xls reader now reads the
  workbook's picture store (`MSODRAWINGGROUP`) and the pictures placed on
  each sheet (PNG, JPEG, BMP, TIFF, with their names and alternative text);
  the xls writer writes them back, one store entry per distinct picture, and
  writes form controls with their captions, linked cells, source ranges,
  check state and scroll values. A button's macro is not written; GIF, SVG
  and metafile pictures are left out of the xls file.

### Changed

- `Expr::Structured` holds a `Box<Structured>`, so a match on it binds a box.
  The structured reference was the largest variant and set the size of
  every node: `Expr` went from 80 to 56 bytes, and the parsed trees of the
  largest workbook in the corpus (651,614 formulas, 12 million nodes) from
  1.30 GB to 0.92 GB.
- A recalculation parses each formula just before computing it and lets
  the tree go, instead of holding the trees of every formula for the whole
  pass. With the change above, the heap peak of a full recalculation of the
  largest workbook in the corpus fell from 2.26 GB to 0.94 GB. A full pass
  is no slower (0.2 to 0.5 s faster) and an edit there is 0.7 to 0.9 s
  faster: holding 12 million parsed nodes cost fresh pages and 0.4 s to
  free them, more than parsing each formula a second time.
- The maps a recalculation keys by cell, range or formula hash with a
  multiply-and-add hash instead of SipHash. On the largest workbook in the
  corpus a full pass went from about 8.0 s to 6.9 s and an edit from 6.2 s
  to 5.7 s; in Node from 24.6 s to 22.8 s and 15.1 s to 13.8 s.
- A formula reading a cell no longer copies the whole cell, formula text
  included, to look at it: on the same workbook a full pass went from 6.65 s
  to 6.2 s and an edit from 5.5 s to 5.2 s.
- A formula reading one another thread has already computed takes the
  answer without looking the cell up in the sheet first: 6.45 s to 6.2 s
  for a full pass of the same workbook, 5.2 s to 5.0 s for an edit.
- Reading xlsx is faster: a `<row>` is read in one walk over its attributes
  instead of eight, the check for repeated attributes is off on cells, and
  text no longer walks every character to enforce the length limit. A
  39 MB sheet reads in 2.45 s instead of 3.14 s, in Node 4.8 s instead of
  6.0 s; a 70 MB one 4.06 s instead of 4.76 s.
- The `zip` dependency is built with Deflate only, the one method xlsx,
  xlsb and ods packages use: 27 fewer crates, and the wasm of the npm
  packages went from 1.61 MB to 1.36 MB (reader) and from 4.43 MB to
  3.50 MB (full). A zip entry packed with bzip2, zstd, LZMA or AES is no
  longer read; the Open Packaging Conventions allow only Deflate and
  Stored.

### Fixed

- npm packages: a Node process that read one small file took 0.60 s and
  235 MB (the reader package; the full one 0.44 s and 190 MB), though
  `Book.read` itself took a millisecond. wasm-opt folded every reader into
  one 359 KB function, V8 sent it to its optimizing compiler on the first
  read, and Node waited for that on exit. With the inlining capped, such a
  process takes 0.05 s and 68 MB; the wasm keeps its size and its speed.

- A link to another workbook spelled by its file without quotes,
  `[prices.xlsx]Sheet1!A1`, parses as a link instead of a table column
  (`#NAME?`). Without a link of that path it is `#REF!`, what Excel shows
  when the file it asks for is not given.
- xls: links to other workbooks are read - the `SUPBOOK` path and sheets
  and the values cached in `XCT`/`CRN` go into `Spreadsheet::external`, and
  formulas name the link as `[1]Sheet!A1` instead of `[file.xls]Sheet!A1`.
  They recalculate from the cache (they gave `#REF!`), and writing the book
  as xlsx writes an `externalLink` part per link.
- Number formats: `#` and `?` after the decimal point are optional digits,
  so `0.##` shows 1.5 as `1.5` and `0.??` as `1.5 ` (both gave `1.50`), and
  `?` before the point pads with spaces. The minus of a one-section format
  leads the text (`"$"0.00` shows -1 as `-$1.00`, not `$-1.00`).
- Scientific formats, checked against the 248 results Excel cached in Apache
  POI's `NumberFormatApproxTests.xlsx`: a lowercase `e` stays lowercase, `E-`
  shows no sign on a positive exponent, the exponent is a multiple of the
  number of integer placeholders (not of three), `?` and `#` in the exponent
  pad with spaces or not at all, literals between the mantissa, the `E` and
  the exponent stay where they are, and `%` or a trailing comma does not
  scale the mantissa.
- xls: the arrows of an auto filter (and of validation lists and pivot
  fields, drop-downs Excel draws for itself) were read as form controls and
  would have been written into xlsx as real drop-downs.
- xls: a text box (object type 6) was read as a label control; the label is
  type 14.
- xls: the cell link of a check box or an option button was looked for in
  the notes subrecord (0x0D) instead of the one MS-XLS gives it (0x14).

## 0.20.0

### Added

- A Python package in `python/` (its own Cargo workspace, PyO3 and
  maturin, abi3 wheels from Python 3.9): `excelerate.open`/`load`,
  `Workbook`, `Sheet`, `Cell`, `ws["B2"]` and `ws["A1:C9"]` in one call,
  formulas as `"=..."`, dates as `datetime`, errors as `CellError` values,
  `recalculate`, `save` by extension into xlsx, xlsb, xls, ods, csv and
  html, `to_pandas`. Reading, writing and recalculating release the GIL.
  Published to PyPI as `excelerate-rs` (`.github/workflows/python.yml`:
  wheels for Linux x86_64 and aarch64, Windows x64, macOS Intel and Apple
  silicon, plus the sdist, on the same `vX.Y.Z` tag as the crate).
- An xlsb writer, `writer::write_xlsb` and `write_xlsb_to`: values, shared
  strings with their runs, formulas as tokens with cached results (array
  formulas included), defined names, the whole cell style, column widths,
  row heights and outline, merges, the sheet view, the auto filter's custom
  conditions, print options, margins and page setup, sheet visibility, the
  active tab, the epoch, the theme and the document properties. Hyperlinks,
  notes, tables, drawings, conditional formatting, validation, protection
  and pivot tables are not written yet. The `convert` example writes
  `.xlsb`.
- The xlsb reader takes the sheet zoom and the row's own style.

- `GROUPBY` and `PIVOTBY` follow Microsoft's description further: left
  out, the total depth subtotals every level of fields (it used to stop at
  the grand total), `PIVOTBY` subtotals rows and columns at depth 2 and
  more (it read them as 1), `sort_order` takes a vector of field columns,
  `field_relationship` 1 sorts whole keys without subtotals, `relative_to`
  chooses the total a two-argument function such as `PERCENTOF` gets
  second, several functions side by side (`HSTACK(SUM,AVERAGE)`) give a
  column each under their names, and headers found in the data are shown
  when there are several levels of fields. A column of functions
  (`VSTACK`) is `#VALUE!`. `examples/probe_groupby.rs` writes the cases
  for Excel to answer; none is checked against Excel yet.
- `PivotTable::field_headers`, the report's own `compact="0"`, read and
  written. Without it refresh heads the first column of row labels "Row
  Labels" in every form, as Excel 2019 did on a probe; before, an outline
  or tabular report got its field's name there. Reports built in code
  that want the field's name set it.
- Pivot refresh honours unticked items: `PivotField::hidden_items`, read
  from `h="1"` and written back, leaves out the records holding them, on a
  field of the report and on a page filter showing several items. A
  grouping of chosen items (`Grouping::discrete`, `discretePr` in the file,
  Excel's Group Selection) is read, laid out on an axis or as a value, and
  written. All five reports of a foreign test workbook now lay out as Excel
  did, and the tabular report of `tests/pivot.xlsx` matches in full where
  it used to need its filter replaced.
- Pivot refresh writes the page filters above the report, as Excel does: a
  row per filter with the field's name and "(All)", "(Multiple Items)" or
  the item (`PivotCaptions::all`, `multiple_items`), then a blank row. A
  report at the top of the sheet moves down to make room; a filter taken
  off the report takes its cells with it. `rowPageCount` and
  `colPageCount` are written, and `GETPIVOTDATA` finds a report from a
  cell of its filters.
- Functions and comparisons in a calculated field's formula are computed
  through the formula engine (`IF(Sales>100, Sales*0.1, 0)`), per record
  and, in a total, over the sums. A report that shows such a field used to
  be refused; it still is without the `formulas` feature.

### Fixed

- The xls writer wrote `$C$5:$C5` as the single cell `$C$5`: an area whose
  corners meet but whose `$` signs differ is an area, and grows when the
  formula is copied down. The same compiler now writes xlsb.
- An xlsb theme tint is rounded both ways, so -0.25 written by xlsx reads
  the same from xlsb; it lost its last digit and could overflow.

- A new 2016 chart gets the style and colour parts Excel writes beside
  it. Without them Excel 2019 removed the whole drawing, shapes included.
- Implicit intersection reaches `INDEX` with computed positions and `LET`:
  `=INDEX(A1:B9,0,Z1)` and `=LET(r,A1:A9,r+1)` in row 5 read row 5, as in
  Excel, where they used to read the first row. A `LET` name bound to a
  range is a reference, so `r:B9` and `OFFSET(r,1,0)` work on it.
- `move_range` to another sheet rewrites the formulas elsewhere in the
  workbook that read the moved cells: `=A1` on the old sheet becomes
  `=Other!B2`, and `Data!A1` on a third sheet follows too. They used to keep
  pointing at the emptied cells. A moved formula qualifies a range once
  (`Data!A1:A3`, not `Data!A1:Data!A3`), and a qualified range read from
  another sheet moves as one: the second half of `Data!A1:A3` lost its
  qualifier and stayed put when Data's cells moved within Data.

### Changed

- Every part of a zip package we write (xlsx, xlsb, ods) carries the zip
  epoch, 1980-01-01, as its time, as Excel writes it, instead of the clock:
  the same book writes the same bytes, and the file no longer records when
  it was written.
- The crate package lists what it ships (`include`): the source, the docs,
  the readme, the license and the changelog. Tests, examples and fixtures
  are no longer in it.

## 0.19.0

### Added

- The xlsx writer stores formulas the way Excel does: functions newer than
  2007 under `_xlfn.` (`FILTER` and `SORT` under `_xlfn._xlws.`), parameters
  of `LET` and `LAMBDA` under `_xlpm.`, `@x` as `_xlfn.SINGLE(x)` and `A1#`
  as `_xlfn.ANCHORARRAY(A1)`. A formula typed as `XLOOKUP(...)` used to open
  in Excel as `#NAME?`. Text that already has the prefixes is left as it is.
  The parser reads `_xlpm.x` as `x`.
- A workbook can be saved with a password to open:
  `writer::encryption::encrypt` encrypts an xlsx, xlsm or xlsb package the
  way Excel 2010 and later do (agile: AES-256, SHA-512, HMAC over the
  package), and `toEncryptedXlsx(password)` does it in JS.
  msoffcrypto-tool decrypts our file back to the same bytes and accepts the
  HMAC. `writer::ole::compound` writes storages and the mini stream.
- Encrypted workbooks of two more kinds are read: the standard encryption
  of Excel 2007 (AES in ECB mode) and an xls encrypted with RC4 the way
  Excel 2002 and later do it. `reader::xls::read_xls_from_with_password`
  takes the password; `read_bytes_limited_with` passes the one in
  `Options`. Checked against the sample files of msoffcrypto-tool and the
  plain copies it decrypts them to. The XOR obfuscation and plain RC4 of
  Excel 95 and 97 are still refused.
- A calculated field in a pivot's values area applies its formula to the
  sums of the fields it names, as Excel does: `=A*B` over two records is
  `SUM(A)*SUM(B)`, not the sum of the products. Summarised by another
  function, it is still computed row by row.
- Pivot refresh lays out the compact and outline forms, not only tabular:
  `PivotField::form` (`PivotForm`, compact by default, as Excel makes a
  report) and `subtotals_below` are read from and written to `<pivotField>`;
  `PivotTable::hide_values_row` reads and writes `hideValuesRow`;
  `PivotCaptions` gains `row_labels` and `column_labels`. A field of a
  foreign date grouping keeps its own subtotal flag, and a whole-number span
  is labelled as Excel does (`0-9`, not `0-10`). Checked against reports
  Excel laid out in `tests/pivot.xlsx`. Breaking: a `PivotField` built with
  `Default` is now laid out compact; set `form: PivotForm::Tabular` for the
  old layout.
- A reference a function returns can end a range: `SUM(A1:INDEX(A:A,n))`,
  `INDEX(...):INDEX(...)`, `A1:CHOOSE(...)`, `A1:OFFSET(...)` and
  `XLOOKUP(...):A9` read the rectangle between the two, where they answered
  `#VALUE!`; `ROWS`, `COLUMNS` and `OFFSET` measure and move such a
  reference too. `XLOOKUP` over a range of several columns gives back that
  row as cells, so `SUM(XLOOKUP(...))` adds it up.
- The xlsx reader shows formulas as Excel's formula bar does:
  `UNIQUE(B2:B8)`, `LET(x,2,x+1)`, `@C2:C8`, `A1#` instead of the stored
  `_xlfn.`, `_xlpm.`, `_xlfn.SINGLE` and `_xlfn.ANCHORARRAY` forms, in cells,
  defined names, conditional formats and data validations. Only where the
  writer puts the stored text back exactly; otherwise the text stays as
  stored.
- Dynamic arrays (Excel 365) survive a rewrite: `Worksheet::dynamic_arrays`
  names the array formulas that spill, read from `cm` on the cell and the
  `XLDAPR` entry of `xl/metadata.xml`, and written back the same way, with
  the part added when the book had none. Before, the mark was dropped and
  Excel opened the formulas as Ctrl+Shift+Enter arrays in braces.

- Dynamic arrays spill when recalculated: the area grows or shrinks to the
  size of the answer, the cells it leaves are emptied, and an answer that
  would cover a cell holding something, a merged cell or the sheet's edge is
  `#SPILL!`. Formulas reading the cells a spill reached or left are computed
  again. `recalculate_cell` now lays an array formula's answer over its
  area too.
- `CellError::Spill` (`#SPILL!`; `ERROR.TYPE` 9). xls has no code for it and
  writes `#N/A`. In xlsx a formula whose answer is `#SPILL!` or `#CALC!` goes
  out with no stored value and a value cell holding one as `#VALUE!`: Excel
  keeps these errors in `xl/richData`, and a cell that says `#SPILL!` makes it
  repair the sheet. The reader follows the cell's `vm` there and reads such a
  cell as `#SPILL!` or `#CALC!` rather than the `#VALUE!` it says.
- `Worksheet::set_dynamic_array(at, formula)` writes a formula that spills;
  in JS `setDynamicArray(sheet, address, formula)`, and `dynamicArrays(sheet)`
  lists them (in both packages). Documented in `docs/formulas.md`
  ("Dynamic arrays") and a recipe.
- A value written into a dynamic array's spill with `Worksheet::set`,
  `set_styled` or `set_row` (and `set` in JS) takes the spill away, as typing
  there does in Excel: the other cells of the spill empty and the formula
  shows `#SPILL!` when next computed. A value over the formula itself removes
  the array; writing an empty value into the spill changes nothing.
- `A1#` in a formula: the spill of the dynamic array at A1, the call
  `_xlfn.ANCHORARRAY(A1)` Excel stores for it.
- `@` in a formula: `@A1:A9` is implicit intersection, the call
  `_xlfn.SINGLE(A1:A9)` Excel 365 stores for it.

### Fixed

- `FILTER` takes a single value for `include` (every row or none, as Excel
  365 answers) and a row as wide as the array, which picks columns. Both
  used to give `#VALUE!`.
- Removing the row or column that holds an array formula's top-left cell
  removes the array; its area used to stay behind with no formula in it.

### Changed

- `CellValue`, `formula::value::Value`, `ControlKind`, `SeriesLayout`,
  `DimensionRole`, `SolverMethod` and `SolverStatus` are `#[non_exhaustive]`.
  A `match` on them outside the crate needs a `_` arm. These are the enums
  whose set Excel or the crate still grows: `Value::Lambda` arrived in an
  earlier release and broke every exhaustive `match` downstream.

### Fixed

- `cargo doc` builds without warnings in both feature sets: links to private
  items and two unresolved links no longer leave dead links on docs.rs. CI
  now fails on a rustdoc warning.

## 0.18.0

### Added

- Iterative calculation: a workbook whose `<calcPr>` has `iterate="1"` gets
  its circular references stepped as in Excel (`iterateCount` rounds at most,
  until no value moves by more than `iterateDelta`, starting from the stored
  results) by `recalculate` and `recalculate_from`, instead of `#REF!`.
  `eval::iteration` and `eval::set_iteration` read and set it; in JS,
  `iteration()` and `setIteration({ maxIterations, tolerance } | null)`.
- `Dependencies::circular`: the formula cells on a circular reference, as
  Excel's Error Checking lists them; in JS, `circularReferences()`.
- xls and ODS read and write the iteration setting (`ITERATION`,
  `CALCCOUNT`, `DELTA`; `<table:iteration>`), so it survives a conversion
  between any two of xlsx, xls and ODS.
- `Options::keeping_circular_values`: with iteration off, the formulas on a
  cycle keep the value they hold (0 when none), as Excel leaves them, rather
  than computing `#REF!`. Off by default.
- With iteration on, a cycle through a reference built at evaluation time
  (`INDIRECT` of a text put together from pieces) is stepped too, instead of
  leaving `#REF!` in what reads it.

## 0.17.0

### Fixed

- Pivot refresh of a report read from a file with a multi-part date
  grouping no longer drops the level fields (years, quarters) from its axes
  on the next write; level fields read from a file are written with
  `databaseField="0"`.
- A calculated field whose formula calls a function stops only the reports
  that show it, not every report on the cache.
- The pivot cache reader no longer takes a `<fieldGroup>`'s `groupItems` for
  shared items after an empty `<sharedItems/>`; the items of a grouped field's
  page filter are read off its `groupItems`.

### Added

- Pivot caches: calculated fields (`CacheField::formula`, arithmetic over
  the row's other fields, aggregated by the values area and grouped by
  distinct values on an axis) and grouping (`CacheField::grouping`): date
  parts laid out as senior-first levels with subtotals, or spans of numbers
  with the rest group; read from and written to xlsx. `edit::eval_pivot_formula`
  computes one formula against a row of field values. `PivotCaptions` grew
  the level captions (`years`, `quarters`, `months`, `days`, `quarter`,
  `other`).

- Public `Engine::on_stored_results()` for renderers and other consumers that
  evaluate expressions against displayed cell values without recalculating
  their formula dependencies. Cells without stored results are still evaluated.
- Defined names keep the name manager's note: `DefinedName::comment`, the
  `comment` attribute in xlsx.
- Charts: the number format of data labels (`DataLabels::number_format`,
  `DataLabel::number_format`, `c:numFmt`) and the font of all the chart's
  text (`Chart::text`, a `ChartFont` from `c:chartSpace/c:txPr`), read,
  written and compared with what was read.

### Changed

- New public fields on `DefinedName`, `DataLabels`, `DataLabel`, `Chart`,
  `ChartMarkup` and `CacheField`: struct literals of them need the new
  fields. `CacheField` is no longer `Eq` (number grouping bounds are `f64`).

## 0.16.0

### Added

- Form controls: `Worksheet::controls`, a `model::control::FormControl` per
  button, check box, option button, combo box, list box, spinner, scroll bar,
  group box or label - its kind, two-cell anchor, caption, linked cell, input
  range, check state, spinner/scroll bar numbers and macro. Read from xls
  (`OBJ`, `MSODRAWING` anchors, `TXO` captions) and from the VML part of xlsx.
  Written to xlsx when the sheet's VML holds no controls yet (read from xls,
  or made in code): a VML shape, a `ctrlProp` part and the sheet's
  `<controls>` behind `mc:AlternateContent`, as Excel 2010 writes them. An
  xlsx's own VML and `ctrlProp` parts still travel as bytes; the xls writer
  writes no drawings, so controls are dropped there.
- `FormControl::font`: the caption's font - the `TXO` run's font in xls,
  the `<font>` of the VML text box in xlsx.
- xls: the sheet zoom (`SCL`) is read into `view.zoom_scale` and written back.
- xls: `DEFCOLWIDTH` and `DEFAULTROWHEIGHT` are read into
  `default_column_width` (rounded up to a multiple of eight pixels, as Excel
  draws it) and `default_row_height`; control anchors measure against them.
- 2016 charts: `ExSeries::points` (`cx:dataPt` fills), `labels` (`ExLabels`:
  position and what `cx:dataLabels` shows), `binning` (`Binning`: closed
  side, underflow and overflow, bin width or count) and `subtotals` (a
  waterfall's total bars); `ChartEx::legend` (`ExLegend`). Read, written for
  a new chart, and spliced into the part of a changed one. `ExSeries::new`.
- `Dimension::strings(&book, sheet)` and
  `formula::chart::dimension_strings`: what the cells a 2016 chart dimension
  reads show now, by point index, through the hidden `_xlchart` name.
- `formula::eval::resolve_table(book, origin, &Structured)`: the sheet index
  and rectangle a structured reference means (`Table[Column]`, `[#Headers]`,
  `[#Totals]`, `[@Column]` and their combinations); `Engine::resolve_table`
  (sheet by name) and `Engine::area_of` are public.
- `Engine::reference_of(origin, &expr)`: the sheet and range any reference
  expression means, single cells included (ranges, tables, names, `INDEX`,
  `OFFSET`, `INDIRECT`, `IF`/`CHOOSE`), and `Engine::offset_area(origin,
  &args)` for `OFFSET` alone, negative height and width growing up and left.

- Refreshing a pivot table: `edit::refresh_pivot(book, sheet, table,
  &PivotCaptions)` reads the source range its cache names (a sheet and
  range, a table or a defined name), lays the report out in the cells from
  the old top-left corner in Excel's tabular form, clears the old report and
  returns the new range. Several row and column fields, several value fields
  (the values field `-2` goes on the columns when there are two or more), all
  eleven functions, subtotals of outer fields, both grand totals and a page
  filter's item. Items sort as Excel's pivot does, numbers first and blanks
  last; an error among the values is the cell's value. The definition and
  its cache are brought up to date: location, header sizes, captions of value
  fields, field names and the shared items of the fields on an axis.
  `PivotCaptions` holds the words, English by default.
- `PivotField::page_item`: the item a page filter shows, read from
  `<pageField item>` and written back.
- `style::format::format_with_fill(value, code, epoch) -> (String,
  Option<Repeat>)`: the repeat code `*x` is left out of the text and answered
  apart - the character and the byte offset where it repeats to the width of
  the cell, so `_($* #,##0_)` puts `$` at the left edge and the number at the
  right. `format` still renders it as one space.
- `SparklineGroup::color(name)`, `attribute(name)`, `custom_min()`,
  `custom_max()`: a group's colours (`colorSeries` to `colorLow`), its other
  attributes (`displayEmptyCellsAs`, axis types) and its fixed axis bounds,
  read out of what the file wrote.
- `Style::checkbox`: the check box cell of Excel 365, read from the
  `xfpb:xfComplement` of its `<xf>` and written back when the book carries
  its feature property bag.
- `CfScale::DataBar` gains the 2010 look kept in the sheet's `<extLst>`:
  `gradient`, `border_color`, `negative_fill_color`,
  `negative_border_color`, `axis_position` (`DataBarAxis`) and
  `axis_color`. Read through the rule's `x14:id`; a changed look rewrites
  only that `x14:dataBar`, and a bar made in code with a non-default look
  gets both halves.
- `Dependencies::readers(sheet, at)`: the formulas that read a cell, by name
  or through a range holding it, from the index without parsing again.
- Data tools:
  - `edit::remove_duplicates`: Excel's Remove Duplicates. Rows of a range are
    compared by the text their cells show, without regard to case, on all
    columns or the ones given; the first is kept, the rest close up inside
    the range, and moved formulas are rewritten as a sort rewrites them.
    Returns `Deduplicated { removed, remaining }`.
  - `edit::text_to_columns` with `SplitBy`: Text to Columns, by delimiters
    (with a text qualifier and consecutive delimiters as one) or by fixed
    widths. Pieces are typed as CSV fields are; a split that would run past
    the last column writes nothing and is `Error::WouldPushOffSheet`.
  - `formula::what_if::goal_seek` and `goal_seek_with`: Goal Seek, secant
    steps with bisection inside a sign change, stepping back out of inputs
    where the model errors. Limits come from the workbook's `iterateCount`
    and `iterateDelta` (`SeekLimits::of`), or are given. The best value is
    left in the input cell and what reads it is recomputed. The new
    `Error::GoalSeek` reports a set cell without a formula or an input cell
    with one.
  - `formula::validation`: `check` a value against the data validation rule
    of a cell, `invalid_cells` of a sheet (Circle Invalid Data), `rule_at` and
    `list_items` for drop-downs. Every rule type is applied, and a rule's
    formulas move from the first cell of its range to the cell checked.
- In JS: `removeDuplicates`, `textToColumns`, `goalSeek`, `checkValidation`,
  `invalidCells` and `validationList` on `Book` and `Sheet`, with their option
  and result types. `addDataValidation` adds a rule from JS, which could
  only read them before; a type or operator it does not know is an error
  rather than a silent default.
- More of Excel's Data tab:
  - The outline: `edit::group_rows`, `ungroup_rows`, `group_columns`,
    `ungroup_columns`, `collapse_rows`, `expand_rows` (and for columns),
    `show_outline_level` for the level buttons, `row_groups` and
    `column_groups`. `edit::subtotal` is Data - Subtotal: a `SUBTOTAL` row
    under each group of a sorted list, a grand total, and the outline.
  - `formula::conditional::ConditionalFormatting` applies a sheet's
    conditional formatting: what each cell gets from the matching rules, by
    priority with stop-if-true, and its colour scale, data bar and icon.
    `write_html` now shows it. A percent or percentile threshold may be a
    formula; an empty cell equals `FALSE`; a 2010 data bar (one with an
    `x14:id`) runs 0 to 100 % of the cell and draws negative values from
    its axis leftwards in their own colour (`DataBarLook::start`). Duplicate
    Values tells the number 1 from the text "1". `CfLook::dxfs` (it was
    `rules`) lists the differential styles of the matching rules.
  - `edit::flash_fill` and `FlashFill::learn`: Flash Fill from examples, with
    several source columns, cuts inside a word and a header stepped over.
  - `edit::refresh_pivot` and `refresh_all_pivots` lay a pivot table's
    report out in its cells from its source, in tabular form, for readers
    without a pivot engine; the file still asks Excel to rebuild it.
  - `formula::what_if::add_scenario`, `show_scenario`, `scenario_summary`,
    and `data_table` for one- and two-input data tables (filled with
    values: `TABLE()` is not modelled). `edit::advanced_filter` applies a
    criteria range as Excel reads it, in place or copied, unique records
    only if asked; `edit::consolidate` combines ranges by label or position.
  - `formula::solver`: Solver with Simplex LP (branch and bound for int and
    bin) and GRG Nonlinear. `save_model` and `saved_model` keep the model in
    the hidden `solver_*` names Excel's add-in uses. The Evolutionary method
    is not included. Trials or subproblems running out is
    `SolverStatus::Limit`, not `Infeasible`; when nothing is found the
    variable cells get back what they held, text and empty cells included.
    A model that cannot be solved as given is `Error::Solver`. `saved_model`
    answers `None` for a model naming another sheet or with a right side it
    cannot read, rather than reading a different model. Simplex LP reads
    the model inside the variables' bounds, calls an error value in it
    `SolverStatus::ErrorValue` rather than `NotLinear`, and its relaxations
    share one work budget across branch and bound.

### Changed

- `Dependencies` indexes a structured reference as the cells its table
  covers: `readers` finds formulas reading a table, and such a formula is no
  longer recomputed on every edit. After resizing, adding or removing a table
  build the index again.
- `ExSeries` is no longer `Eq` (bin edges are `f64`).
- `Style` and `CfScale::DataBar` have new fields, so code building them
  field by field must add them (`..Style::default()` covers `Style`).

### Fixed

- `Engine::reference_of` resolves a single cell reached through a defined
  name, `INDEX`, `IF` or `CHOOSE` (it returned `None`), and computes
  `INDEX` positions instead of taking literals only. `area_of` is unchanged.
- xls: a control's anchor took a column run's width, which already holds the
  padding, plus five more pixels.
- A pivot table saved by Excel 2010 or later read with an empty name, cache
  id 0 and no grand totals: the `<x14:pivotTableDefinition>` in its
  `<extLst>` overwrote the root's attributes.
- `GETPIVOTDATA` took the grand total row from `row_grand_totals`; in the
  file that flag is the column of row totals, and the row is
  `column_grand_totals`. The model's documentation of the two said the same
  wrong thing.
- A sheet's scenarios (`<scenarios>`, What-If Analysis - Scenario Manager)
  were dropped on read, so a workbook lost them on a round trip. They are now
  `Worksheet::scenarios` (`model::scenario`) and written back in the
  schema's place.
- A grouped sheet was written without `outlineLevelRow` and
  `outlineLevelCol` in `<sheetFormatPr>`, which Excel draws the outline's
  level buttons from: it opened with nothing to collapse the groups by.
- xlsx: a formula whose stored result is empty text (`t="str"` with an
  empty `<v/>`, what `IFERROR(..., "")` leaves) was read as having no
  result, so every reader of the sheet computed it again. On COIN, 80 000
  such cells: HTML of its `Scores` sheet took 6.2 s and takes 0.47 s, and
  the cache check now covers all 651 614 formulas (651 605 agree).
- Conditional formatting reads the cells it looks at as they are stored,
  rather than recomputing their formulas and all they depend on: 1.7 s to
  18 ms for every cell of COIN's `Heatmap`.

### Changed

- A copy of a workbook shares the cells of its sheets in chunks of 1024
  rows, and a change after the copy copies the chunk it lands in rather than
  the whole sheet. An editor keeping a copy of the book per undo step paid
  for every cell of the sheet on each step: on two million cells, ten steps
  of a copy and one changed cell took 0.6 s and 1.1 GB, and now take 3 ms
  and 6 MB. Reading and walking a sheet cost what they did.

## 0.15.0

### Added

- Workbooks saved with a password to open: the agile encryption of Excel 2010
  and later, for xlsx, xlsm and xlsb, is decrypted by `read_bytes` and
  `read`. The password goes in `Options::password`; without one the reader
  tries the password Excel uses for a workbook encrypted only to be opened
  read-only. A password that does not open it is the new
  `Error::WrongPassword`, an encryption this does not read (Excel 2007's
  standard one, RC4 in xls) the new `Error::Encrypted`. In JS, the fifth
  argument of `Book.read`. `reader::encryption` has `decrypt` and
  `is_encrypted` on their own.
- Rows and columns inserted or removed at many places in one pass:
  `edit::{insert_rows_many, remove_rows_many, insert_columns_many,
  remove_columns_many}`. Places are given as the sheet is before the call,
  in any order, and the result is that of the single edits made from the
  far end; removed blocks that overlap are merged. Insertions take a
  `CopyOrigin` for each block. Every pass of an edit walked the whole
  workbook, so subtotals over 40 000 rows and 4 000 groups took 75 seconds
  one row at a time; the batch does it in 30 ms. The single edits are now
  a batch of one. In JS: `insertRowsMany`, `removeRowsMany`,
  `insertColumnsMany` and `removeColumnsMany`, places as `[at, count]`
  pairs, 1-based.
- In JS, `shapes` gives each shape's `rotation` (degrees), `flipH`, `flipV`
  and the `fill`, `line` and `font` Excel shows, and `charts` the
  `format` and `plotFormat` of the chart and plot area. Drawing colours come
  resolved through the workbook theme as `#AARRGGBB`.
- In JS, `setShapeFormat` and `setChartFormat` change that look with a patch
  in the same shape: a field left out stays, `null` gives a fill or outline
  back to the style, and a colour is `#RRGGBB`, `#AARRGGBB` or a theme name
  such as `accent1`.
- Ten functions from the 2026 specification (`docs/Excel_2026.md`):
  `FLATTEN`, `HAS`, `HASANY` and `HASALL` for nested arrays, from
  Microsoft's Beta Channel announcement, and six the specification proposes
  and Excel does not have: `FILLDOWN`, `PARSEJSON`, `ROLLING`, `BINS`,
  `TABLEJOIN`, `FUZZYLOOKUP`. A workbook that registered a custom function
  under one of these names now gets the built-in one.
- A sheet read row by row without building its grid:
  `progress::Options::streaming(sheet, sink)` hands each row of an xlsx sheet
  to the sink as a `RowBatch` (the row, the sheet so far, styles, epoch) and
  drops its cells; the workbook comes back with everything but that sheet's
  cells. In JS, `Book.forEachRow(bytes, name, sheet, callback, formatted?)`,
  in both packages; a callback that throws stops the calls and its error
  comes out of `forEachRow`. Other formats are read whole and their rows
  then handed over the same way.
- Shapes carry their look: `Shape::format` (fill and outline from
  `xdr:spPr`, the chart's `ShapeFormat`), `Shape::font` (the first run's
  family, size, bold, italic and colour as a `DiffFont`) and the turn of
  `a:xfrm` (`rotation` in 60 000ths of a degree clockwise, `flip_h`,
  `flip_v`). `effective_fill`, `effective_line` and `effective_font` answer
  with what Excel shows, the shape's style (`xdr:style`) filling in what the
  element leaves out. A changed fill or line rewrites only those children of
  `xdr:spPr`, a changed turn the attributes of `a:xfrm`, a changed font the
  runs of the new text; an untouched shape still goes back byte for byte, and
  a new one is written with what it was given.
- Charts carry the look of their chart area and plot area:
  `Chart::format` (`c:chartSpace/c:spPr`) and `Chart::plot_format`
  (`c:plotArea/c:spPr`), read out of the carried markup and rewritten the
  way a series' `spPr` is.
- A chart title or legend put by hand keeps its place: `Title::layout` and
  `Legend::layout` (`ManualLayout`, the corner of a `c:manualLayout` in edge
  mode as a share of the chart area, and its size when set). A layout in
  factor mode stays in the markup.

- Filtering a table: `edit::filter_table` sets a column's criterion and hides
  the data rows the table's criteria reject, as Excel does; in JS,
  `setTableFilter(name, column, { values } | { custom } | { top } |
  { bottom })`.
- In JS, objects over `Book` whose changing calls chain: `Workbook`, `Sheet`,
  `Table`, `SheetRange` - `new Workbook().addSheet("Sales")
  .addTableFromData(...).set(1, "Amount", 125).addFilter("Region", ...)
  .records({ visible: true })`. Every `Book` method that takes the sheet
  first is a `Sheet` method without it, every other a `Workbook` method;
  what `Book` answers with nothing returns the object, so it chains. The
  package's entry point is now `index.js`, which is the generated module
  plus these four.
- Both npm packages carry the browser build next to the Node one, under
  `web/`, and `exports` hands it to everything but Node, so
  `import init, { Book } from "@rosperitus/excelerate"` works in a browser
  and in a bundler after `await init()`. `…/web` names it explicitly. The
  published package used to be the Node build alone, which a browser cannot
  load.
- `formula::functions::arity(name)`: the fewest and most arguments of a
  built-in function, from Excel's function table, for an editor hinting a
  call now that `shared::biff_functions` is internal.

### Changed

- The crate declares `rust-version = "1.92"` and builds on it. It did not
  before: `if let` guards in the formula engine need a newer compiler.
- An insertion of rows or columns that would push a stored cell or a merged
  area past the last row or column is refused with the new
  `Error::WouldPushOffSheet`, and the workbook is left as it was, the way
  Excel refuses it. Those cells used to vanish without a word. Row heights,
  styles and column widths at the edge are still cut off silently, as Excel
  does. `edit::insert_cells` reports the same error instead of
  `Error::Xlsx`, and counts a merged area at the edge too.
- `Shape` gains `rotation`, `flip_h`, `flip_v`, `format` and `font`: a
  `Shape { .. }` literal needs them (or `Shape::new`).
- `Title` and `Legend` gain `layout`: a literal needs it (or
  `..Default::default()`).
- `Chart` gains `format` and `plot_format`; `ChartMarkup::after_chart` and
  `after_axes` no longer hold those `c:spPr` elements.
- `Spreadsheet`, `Worksheet`, `Chart` and `Table` are `#[non_exhaustive]`,
  so a field added later no longer breaks code outside the crate. They can
  no longer be written as literals there: start from `Spreadsheet::new`,
  `Worksheet::new`, `Chart::default()` or the new `Table::new(id, name,
  range, columns)` and set fields.
- `shared::{biff_functions, date_parse, odf_formula, palette, special}` and
  `shared::unix_seconds` are no longer public; they were internals. `shared::date`
  and `shared::codepage` stay.

### Fixed

- Outside an array formula, a reference that `IF`, `CHOOSE`, `OFFSET` or
  `INDIRECT` hands back now narrows to the cell in the formula's row or
  column, as Excel does: `=IF(TRUE,A1:A3,0)` in row 2 is A2, not A1.
- Recalculation left the rest of an array formula's area (`{=...}` entered
  over several cells) holding the old answer, and formulas reading those
  cells read it too. The area now gets the new array, laid out as Excel lays
  it: a single row or column repeats, a cell past the array is `#N/A`.
  `recalculate_from` follows an edit through the area.
- A number format written the Russian way, `# ##0,00` (a space between
  placeholders groups, a comma before the decimals), rendered its comma as
  thousands and its spaces as text. It now prints `1 234,50` with the
  non-breaking space a Russian Windows uses. This is what `TEXT` gets in a
  workbook typed in a Russian Excel. `0,000` still reads as English grouping.
- `edit::insert_cells` refused to push cells down when the column just right
  of the area (or the row just below, pushing right) had something at the
  edge of the sheet: the edge it checked was one line too wide.
- xlsx: an inline string (`t="inlineStr"`) written as `<r>` runs read as
  plain text, so its fonts were lost on a rewrite. It now reads as
  `CellValue::RichText`, the same as a rich string in the shared pool.

## 0.14.0

### Changed

- `DiffFont` gains `family`: a literal needs it (or `..Default::default()`).
- `AutoFilter` gains `sort_state`, `Table` gains `sort_state`, `Worksheet`
  gains `sort_state` and `sparklines`, `Comment` gains `visible` and `size`
  and no longer derives `Eq`: literals need the new fields (or
  `..Default::default()` where there is one).

- `SeriesMarkup::before_data` no longer holds `c:spPr`, `c:marker`, `c:dPt`
  and `c:dLbls` (now fields of `Series`), and `invertIfNegative`,
  `pictureOptions` and `explosion` moved to the new
  `SeriesMarkup::after_format`; `Plot::markup` no longer holds `c:dLbls`.
- `Plot` gains `drop_lines`, `high_low_lines` and `up_down_bars`, so a
  `Plot { .. }` literal needs them (or `Plot::new`); `Plot::markup` no longer
  holds `c:dropLines`, `c:hiLowLines` and `c:upDownBars`.
- `SeriesMarker` gains `format` and `DataLabels` gains `points`: literals of
  either need them (or `..Default::default()`).
- `Plot` gains `show_markers`; `Plot::markup` no longer holds the
  `c:marker` switch of `c:lineChart`.
- `DataPoint` gains `marker`: a literal needs it (or `..Default::default()`).
- `Fill` gains `Gradient` and `Pattern`: an exhaustive `match` needs arms
  for them, and a gradient or pattern that read as `Fill::Other` now reads as
  one of them.
- `Table::auto_filter` is an `AutoFilter` instead of a bare `Range`: a
  table's filter now keeps its hidden buttons (`hiddenButton`, which Excel's
  templates set on every column) and its criteria, both of which a rewrite
  used to drop. `Table` gains `extensions` and `CfRule` gains `extensions`:
  literals need them.

- `Error`, `CellError`, `Format`, `Fill`, `ColumnFilter`, `PlotKind`, `Expr`,
  `CfScale`, `ChartText`, `DataSource`, `ImageFormat`, `PasswordHash`,
  `LinkTarget`, `Stage`, `Color` and `NumberFormat` are `#[non_exhaustive]`:
  a `match` on one needs a `_` arm, once. They are the enums whose
  vocabulary grows with the formats; this release alone added variants to
  `Fill`, and each such addition broke every exhaustive `match` downstream.
  Enums fixed by the OOXML schema, `CellValue` and the formula `Value` stay
  exhaustive.

### Fixed

- A name bound by `LET` or held by a defined name calls the lambda it
  stands for: `LET(f,LAMBDA(x,x*2),f(3))` is 6 and a Name Manager
  `LAMBDA` (recursive ones too) works as a function; both were `#NAME?`.
- `COUNT` counts only numbers inside an array constant, as inside a
  reference: `COUNT({1,"2",TRUE})` is 1, not 3.
- `SORT` honours its fourth argument and sorts columns.
- Expressions nest at most 128 deep (was 256): a formula nested past about
  245 levels overflowed a 2 MB stack in a debug build before the parser
  refused it. Excel allows 64.
- A grid edit left the newer rules in the sheet's `<extLst>` where they were:
  the `x14` half of a data bar kept its old range while the rule beside it
  moved, and a validation list on another sheet kept its old rows and name.
  `<xm:sqref>` now moves with the sheet's cells, `<xm:f>` is rewritten like
  any formula, and a rule left with no cells goes.

- ODS and HTML wrote theme and indexed colours as nothing; they are now the
  RGB they show, through the workbook's theme with the tint.
- HTML reading lost the space between `a <b>b</b>`: each text node was trimmed
  on its own. Whitespace now collapses across elements, as a browser does.
- ODS writing let a reader collapse a leading space or a run of spaces;
  they go out as `<text:s/>`, and reading honours `text:c`.
- An xlsb whose `workbook.bin` holds the book twice (one converter writes it
  so) failed with a duplicate sheet name; reading stops at `BrtEndBook`.

- A grid edit on one sheet moved the second half of a range on another:
  removing a row of `Shown` turned `Data!B3:B10` into `Data!B3:B9`, because
  `B10` was read without the qualifier of `B3`.
- A carried `<extLst>`, `<tableStyles>` or `<colors>` that used a prefix
  declared only on the part's root (`xr2:uid` on a sparkline group, `xr9:uid`
  on a table style, as Excel 365 writes them) was written with the prefix
  undeclared. It now declares what it borrowed.

- Writing xls hung forever on a workbook whose theme had ` val="` in text
  outside a tag: the theme scan resumed before its own match. It also read
  the theme once per colour of every style; now once. Found by the fuzzer.
- `LCM` multiplied past `u64` (a wrong answer in release, a panic with
  overflow checks) and `GCD` took arguments an f64 no longer holds exactly.
  Both answer `#NUM!` at 2^53, as Microsoft documents. Found by the fuzzer.

- A table part with an `<extLst>` (Excel keeps a table's alt text there as
  `<x14:table>`) read as a table with id 0 and no name: the extension shares
  the root's local name and overwrote it. Written back, such a table had
  `name=""`.
- The `<extLst>` of a table and of a conditional formatting rule is carried
  whole. A data bar keeps its `x14:id` there, which ties it to its negative
  colours and axis in the sheet's extensions; without it Excel drew the bar
  the 2007 way.

### Added

- `at!("A1")`: a cell address checked while compiling, so a literal address
  needs no `?` and a wrong one (`at!("A0")`) does not build. Behind it,
  `CellRef::from_a1` is a `const fn`, and `CellRef::parse` now goes through
  it; `$$A1` is no longer accepted.
- `Worksheet::set_at(row, column, value)` and `get_at(row, column)`, counted
  from one; `CellRef::from_row_col(row, column)`.
- `From<i32>` and `From<u32>` for `CellValue`: `sheet.set(at, 123)` no longer
  needs `123_i64`.

- Formatted text in every format that holds it: xls reads and writes the runs
  of the string table and reads `RSTRING` (BIFF5), xlsb reads `RichStr`, ODS
  reads and writes `text:span` with text styles, HTML reads `<b>`, `<i>`,
  `<u>`, `<s>`, `<sup>`, `<sub>`, `<font>` and `<span style>` inside a cell and
  writes every part of a run's font. In wasm: `getRichText`, `setRichText` and
  their `…At` twins.
- `Font::with(&DiffFont)` and `From<&Font> for DiffFont`. `DiffFont` gains
  `family`, which a rewrite of xlsx used to drop from `<rPr>`.

- Sparklines are modelled: `Worksheet::sparklines` (`model::sparkline`) reads
  the groups out of the sheet's `<extLst>`, the writer puts back only their
  `<ext>` when they changed, and grid and sheet edits move them.
- `SortState` on a sheet, an auto filter and a table (`<sortState>`), and the
  `Color` and `Icon` kinds of `ColumnFilter` (`<colorFilter>`,
  `<iconFilter>`). All three were dropped by a rewrite; COIN's sheet 7 had one.
- `SheetView` gains `show_formulas`, `show_outline_symbols`, `show_ruler`,
  `show_white_space`, `window_protection` and `grid_color`, read and written in
  xlsx and, where the format has them, xls and xlsb.
- `Comment::visible` and `Comment::size`, read from the VML frame and written
  back into it, anchor included.
- `Spreadsheet::workbook_view`: `firstSheet`, `tabRatio` and the other
  attributes of `<workbookView>` that a rewrite used to drop.

- Document properties: `Spreadsheet::properties` (`DocumentProperties`) holds
  title, subject, author, keywords, comments, last editor, category, status,
  language, identifier, revision, version, the three dates, company, manager
  and the user's own fields (`CustomProperty`, `PropertyValue`: text, integer,
  number, boolean, date), with `set_custom` and `custom` by name. Read and
  written in xlsx (`docProps/core.xml`, `app.xml`, `custom.xml`, written by
  comparison so an untouched part keeps its bytes), xls (the two MS-OLEPS
  property set streams) and ODS (`meta.xml`); read from xlsb. In JS,
  `documentProperties()` and `setDocumentProperties(patch)`.
- The xls writer puts several streams in the compound file, not one:
  `writer::ole::streams` replaces the internal `container`.

- `Spreadsheet::template`: the book is a template. The xlsx writer gives the
  main part the template content type (`spreadsheetml.template.main+xml`, or
  `ms-excel.template.macroEnabled.main+xml` with a VBA project) - Excel will
  not open an `.xltx` written as a plain workbook - and the xlsx reader sets
  the flag from that type, so a template opened and saved stays one.
- Charts: series formatting and data labels are modelled. `Series` gains
  `format` (`c:spPr` as `ShapeFormat`: `Fill` - none, solid `ChartColor`,
  other - and `LineFormat` with colour and width), `marker` (`SeriesMarker`:
  `MarkerSymbol` and size), `data_points` (`c:dPt` as `DataPoint`: index and
  its own fill, so pie slices keep their colours) and `labels`; `Plot` gains
  `labels` (`DataLabels`: `deleted`, `position` as `LabelPosition`, the five
  `show_*` flags). `ChartColor` keeps a theme colour by name with its
  `lumMod`/`lumOff`/`tint`/`shade`/`alpha` transforms, and
  `ChartColor::resolve` turns it into rgb through the workbook's theme. Each
  element keeps its `source`: while the model still says what it says it is
  written back as read, otherwise the model's fields are written into it and
  gradients, dashes, effects and extensions stay.
- Charts: the lines and bars of a stock chart are modelled. `Plot` gains
  `high_low_lines` and `drop_lines` (`ChartLines`, with their `ShapeFormat`)
  and `up_down_bars` (`UpDownBars`: `gap_width`, and the fill and outline of
  the `up` and `down` bars), written back as read while unchanged.
- Charts: a marker's own fill and outline (`SeriesMarker::format`, the
  `c:spPr` inside `c:marker`) and labels of single points
  (`DataLabels::points`: `DataLabel` with the point index, `deleted`,
  `position` and the five `show_*` flags) are modelled. A point label keeps
  its text, layout and extensions from `source`, and a cell it shows moves
  with inserted rows like the rest of the chart.
- Charts: the marker switch of a line plot (`c:lineChart/c:marker`) is
  `Plot::show_markers`. With it on, a series with no marker of its own draws
  automatic ones, as Excel's "line with markers" does.
- Charts: the marker of a single point (`c:dPt/c:marker`) is
  `DataPoint::marker`, a `SeriesMarker` like the series' own; a changed one is
  written into the point, which keeps the rest of what it said.
- Charts: gradient and pattern fills are described.
  `Fill::Gradient { stops, angle, path }` holds the stops (`GradientStop`:
  position and `ChartColor`), the angle of a linear gradient and the shape of
  a radial one (`GradientPath`); `Fill::Pattern` the preset name and the
  foreground and background colours. A changed gradient that was read keeps
  its flip, rotation, tile and focus. Picture fills stay `Fill::Other`.
- `formula::chart::source_numbers(book, sheet, chart, source)`: the cells a
  chart source reads as `DataSource::Numbers`, with the format code of its
  first cell and points numbered as the cache numbers them (text cells are
  gaps). A text cache (`c:strCache`) has no format code in the file, so a
  program drawing dates or numbers of text categories in its own locale reads
  them here.
- `formula::chart::refresh_caches(book, changed)`: reads the caches of chart
  series names, categories, values, bubble sizes and titles again from their
  cells, for every chart (`None`) or only for references covering the cells
  an edit touched, and returns how many charts changed. A reference may be a
  range, a union or a defined name (`[0]!Name` included). The caches come out
  as Excel writes them - numbers with gaps left out, labels as the cells show
  them (numbers through their format, text as is), hidden rows and columns
  skipped under `plotVisOnly` - so on the 133 charts of the test files Excel
  saved nothing changes, and an untouched chart still goes back byte for
  byte.

### Fixed

- `SUBTOTAL` counted a nested `SUBTOTAL` or `AGGREGATE` in its references
  again, so a grand total over group totals came out doubled. Cells whose
  formula calls either are now left out, as Excel does; `AGGREGATE` does the
  same with options 0 to 3 and counts them with 4 to 7.

## 0.13.0

### Fixed

- xlsx: a cell with `t="inlineStr"` read as empty - its text sits in
  `<is><t>`, and the sheet reader only looked in `<v>`. 1C exports write every
  text cell this way, so whole columns came back `null`. Runs of a rich
  inline string are joined as plain text; `<rPh>` phonetics are skipped.

### Changed

- JS bindings: `src/wasm.rs` (3200 lines) is split by topic into
  `src/wasm/` - cells, sheet, style, objects, formulas, edit, output. The
  string and numeric twins of each call share one body, sheet lookups and
  the progress callback go through one helper each, and painting a cell and
  painting a grid of styles are the same code.
- `setRangeStyle` and `setCellStyle` work out every style before writing
  any, as `setRangeStyles` already did: a bad patch leaves the sheet as it
  was instead of half painted.
- `set` and `setRange` both tell the dependency index when a formula is
  overwritten by a value; `setRange` used to notice only new formulas.

- npm docs: the README, `docs/wasm.md` and the reader's README list
  `cellStyle`, `cellStyleAt`, `getRangeStylesAt`, `setRangeStylesAt`,
  `recalculateCell`, the progress callback and `registerFunction`, which the
  package had and the docs did not. The reader's README linked to an
  unrelated unscoped `excelerate` package.
- New TypeScript example `npm/typescript/long-operations.ts`: progress over
  read, recalculation and write, and a function of your own.

### Removed (breaking)

- `Book.fromXlsx` - `Book.read` reads xlsx and every other format.
- `toCsvWith(sheet, options)` - `toCsv(sheet, options?)` takes the options.
- `unfreezePanes(sheet)` - `freezePanes(sheet, 0, 0)` does the same.

## 0.12.3

### Changed

- `Worksheet::dimension` (JS `usedRange`) answers from the column span the
  sheet keeps instead of walking every row: 23 ms to 2 us on a million rows.
  It walks only after a cell in an edge column has been removed.

### Fixed

- xlsx writer: a row with a height or hidden but no cells is written in its
  place among the others. Before, such rows came after every row with cells,
  out of the ascending order the format requires, and each one searched every
  cell of the sheet: a sheet of 4 million cells and 330 000 row records took
  17 minutes to write and now takes 3 seconds. Array formulas and
  external hyperlinks are no longer searched for each cell or link either.

## 0.12.2

### Changed

- xls reader: 2.4 times faster on large files and a quarter less memory.
  The shared string table no longer searches for `CONTINUE` breaks on
  every byte, and cells share the table's text instead of copying it.

### Added

- `edit::fill_series_back` - the fill handle dragged up or left: the seed is
  the last cells of each line and the series runs back from them (`1, 2`
  above goes `0, -1`, a single `Кв3` goes `Кв2`). JS: `fillSeries` with
  `"up"` or `"left"`.
- HTML reader: column widths from `col.x` rules and row heights from `tr.x`
  rules of a `<style>` block, the way PhpSpreadsheet sizes its export.

### Fixed

- xlsx reader: a six-digit `rgb="D8D8D8"` in `styles.xml` is read as an
  opaque colour, as Excel reads it. Before, it was dropped and the fill came
  out blank. The JS style patch takes `#RRGGBB` for the same reason.
- xls: row and column outline levels, collapsed groups and where summaries
  sit (`WSBOOL`) are read and written back, with the `GUTS` record Excel needs
  to show the outline bar. Before, a sheet with summaries above its groups
  came back with them below, and column levels were lost.

- xls reader: style 0 is the workbook's Normal style from the default cell
  format (XF 15), not the Calibri 11 default. Column widths are counted in
  digits of its font, so an Arial 8 book written back to xls or xlsx opened
  in Excel with every column wider.
- xls: frozen and split panes are read from `WINDOW2` and `PANE` and written
  back, the selection of each pane from `SELECTION`, along with the scroll position and the gridline, heading, zero and
  right-to-left switches of the window. Before, a frozen sheet read from xls
  opened unfrozen.
- xls writer: turning gridlines off cleared the default-gridline-colour bit
  instead of the gridline bit, so the grid stayed on.

## 0.12.1

### Added

- `edit::insert_rows_with` and `edit::insert_columns_with` take a
  `CopyOrigin` - `Blank`, `Before` or `After`, Excel's `CopyOrigin` on
  `Range.Insert` - and give the new lines the cell styles, own style and
  height or width of that neighbour. In JS it is the optional last argument
  of `insertRows` / `insertColumns` / `insertCells`: `"before"` (the
  default, as in Excel), `"after"` or `"none"`. `edit::insert_cells_with`
  does the same for Insert Cells.
- Sorting: `edit::sort_range`, `sort_range_with` and `sort_table`. Rows sort
  in Excel's order (numbers, text without case, `FALSE`, `TRUE`, errors;
  empty cells last both ways) and formulas are rewritten as if copied to
  their new row. A `SortKey` names a sheet column or row, or a header
  (`SortKey::header("Amount").descending()`); `SortOptions` keeps a header
  row on top or sorts columns left to right; `sort_table` takes a table's
  name and its column names. JS: `sortRange(sheet, range, [2, "-Amount"],
  { header, byColumns })` and `sortTable(name, keys)`.
- `edit::fill` - Ctrl+D and Ctrl+R: the first row or column of a range copied
  over the rest, references moving as in a copy. JS: `fillDown`, `fillRight`.
- `edit::fill_series` - the fill handle: numbers follow their trend, a date
  steps a day, `Кв1` counts on to `Кв2`, month and weekday names (English and
  Russian) go round their list, anything else repeats. JS: `fillSeries`.
- JS: `getRangeStyles` / `setRangeStyles` (and `...At`) read and write a
  rectangle's formatting in one call, as `{ styles, grid }` with each distinct
  style once; what `get` returns, `set` takes back.
- HTML round trip, checked on a 1C export (416 cells, 110 merges): a merged
  block's `<td>` now carries the right and bottom borders of the cells on
  that edge, so the page draws the whole frame; the reader spreads
  `data-format` over the merge, reads `white-space` as wrapping, and text
  with runs of spaces keeps them through `data-value`.
- Docs: sorting, filling and formatting inserted rows in `docs/editing.md`,
  three new recipes, the JS API table and the npm readme brought up to date
  (the scoped package name, 518 functions, `toXls` writes formulas).
- The HTML reader applies the page's `<style>` rules (`.x`, `td.x`) to cells
  by class, under any inline `style`; the HTML writer marks a non-General
  number format with `data-format`, and every value that would not read back
  as itself with `data-type`/`data-value` (a formula with `data-formula`),
  so a page we wrote reads back with its numbers, formulas and styles.

## 0.12.0

### Added

- `Worksheet::dimension_hint()`: the used range without walking the rows.
  Rows are exact, columns are an upper bound kept as cells are written, and a
  removed cell never narrows it. `dimension()` walks every row of the sheet -
  some twenty milliseconds on a sheet of seven hundred thousand rows, paid
  again for every sheet a viewer switches to - and a scrollbar or a clipped
  viewport does not need that precision.
- The npm packages caught up with the crate. `Book` now edits the grid
  (`insertRows`, `removeRows`, `insertColumns`, `removeColumns`,
  `removeSheet`, `merge`, `unmerge` - all under the `write` feature, so the
  reader package stays a reader), answers the cheap geometry questions
  (`usedRangeHint`, `columnWidth`, `rowHeight`), and lists what a sheet holds
  besides cells: `comments`, `hyperlinks`, `tables`, `charts`, `images` with
  `imageData` for the bytes, and `shapes`. Each object reports its anchor as
  `{ kind, row, column }` in the numbers a user sees.
- `Worksheet::set_column_width`, `set_column_hidden`, `set_row_height` and
  `set_row_hidden`, with `column_entry` under them: setting one column splits
  the run that covered it, so its neighbours keep the width they had. Until
  now a caller pushed a `ColumnRun` by hand and overlapping runs were their
  problem. The npm package gets them as `setColumnWidth`, `setRowHeight`,
  `setColumnHidden`, `setRowHidden`, along with `setSheetVisibility`.
- The rest of the wrapper's gaps, the ones a JS caller hits first: writing a
  style (`setCellStyle`, `setCellStyleAt`, `setRangeStyle` - a patch over what
  the cell had, equal styles sharing one table entry), notes, links and tables
  (`setComment`, `setHyperlink`, `addTable` and their removals), the saved view
  (`sheetView`, `freezePanes`, `setZoom`, `setShowGridLines`), defined names
  (`definedNames`, `setDefinedName`, `removeDefinedName`), the locks
  (`protectSheet`, `protectWorkbook`, `verifySheetPassword` and friends), and
  the rules a file states on the reading side (`dataValidations`,
  `conditionalFormats`, `autoFilter`, `pivotTables`, `arrayFormulas`,
  `externalBooks`). CSV gained `toCsvWith` and `Book.readCsv` for a file whose
  shape is known rather than guessed.
- `edit::copy_range` and `edit::move_range`: a rectangle of cells, values,
  styles and the merges inside it. A copy rewrites the formulas it carries the
  way Excel rewrites a copied formula; a move keeps them pointing where they
  pointed and rewrites the formulas elsewhere that read the moved cells.
  Limits, both stated in `docs/editing.md`: a cross-sheet move spells the old
  sheet's name out per reference, and leaves the references from other cells
  alone.
- `edit::insert_cells` and `edit::remove_cells`: Excel's "Insert Cells", where
  only the columns or rows the block spans move and the rest of the sheet
  stays put. A reference travels only when the whole of it does.
- `edit::move_sheet`: a sheet's place in the tab bar. Formulas name sheets
  rather than numbering them, so they do not change; the active tab and the
  sheet a defined name belongs to are renumbered.
- `Range::contains_range` and `Range::intersects`, which those needed.
- The npm packages get the five as `copyRange`, `moveRange`, `insertCells`,
  `removeCells` and `moveSheet`.
- `reader::csv::read_csv_bytes`: CSV from bytes in memory, decoding them the
  way `read_csv_with` does for a path.
- `PlotKind::element()`: the chart element a plot is drawn as, `barChart` and
  the rest. It was inside the xlsx writer, which the read-only build leaves
  out.

## 0.11.0

### Fixed

- Text in a cell whose number format has one section showed the format code
  itself: `-` in a cell formatted `#,##0` read `#,##0`. A single section
  applies to text only when it spells out `@`, which is what Excel does. 1364
  cells of one test workbook were wrong this way.
- Number format ids 5 to 8 and 41 to 43 were read as General; they are the
  currency and accounting formats the spec spells out. Ids 50 to 58, the
  second block of locale-dependent slots, now read as a short date or time
  rather than General, so a cell carrying one shows a date instead of 693597.
- Serial 0 under a date format showed 31 December 1899. Excel shows the zeroth
  of January 1900, and now so does this.

### Added

- `CellValue::formula(text)` builds a formula with no result yet, the way
  `CellValue::text` builds text. `cached: None` was written out 26 times in
  this repository alone.
- `CellValue::result()` looks through a formula to the value last computed for
  it, and `as_number`, `as_str`, `as_bool` and `as_error` look through it to
  one type. An uncomputed formula reads as `Empty` rather than as an error.
  A boolean is not a number, as Excel keeps the two apart.
- `Worksheet::set_styled(at, value, style)` writes both in one lookup of the
  cell, and `Worksheet::set_row(from, values)` writes a run along a row. The
  run stops at the last column rather than wrapping round to column A.
- `Spreadsheet::formatted_at(sheet, row, column)` is `formatted` by 1-based
  numbers, for callers that count rows rather than parse addresses.
- `CellValue::display(code, epoch)` renders a value through a number format,
  and `Spreadsheet::formatted(sheet, at)` does it with the cell's own format
  and the workbook's epoch already looked up. The second was previously
  reachable only from JavaScript, as `getFormatted`; in Rust it took twenty
  lines. The wasm wrapper and the HTML writer now call the same code.

## 0.10.0

### Added

- **BIFF5 is read**: the xls Excel 5 and 95 wrote, which was refused outright
  before. It packs the same records more narrowly - one byte per character in
  the workbook's code page, one byte per column, the relative flags of a
  reference on its row, sixteen-byte `XF` records - and names the sheet of a
  3D reference inside the token rather than through an `EXTERNSHEET` entry.
  Values, sheets, formulas, defined names and the cell format all come across.

- BIFF5 text is read in the code page the workbook's `CODEPAGE` record names.
  `shared::codepage` holds Windows 1252 and 1251, Mac Roman and DOS 866, and
  reads anything else as 1252 - three of the four BIFF5 workbooks tested say
  Mac Roman, so 1252 alone would have been wrong. `read_xls_in(path, page)`
  and `read_xls_from_in(bytes, page)` name the page for a workbook that has no
  record or whose record lies; the page named there wins.

### Fixed

- A workbook stream named in another case is found: `WorkBook` beside a stale
  BIFF5 `Book`, or `BOOK` on its own. Files like these exist and LibreOffice
  opens them; before this the reader took the first name it knew and refused
  the file as BIFF5.
- Part names written with a Windows separator (`xl\workbook.xml`) resolve. The
  format says forward slash, but packages spelled this way exist and Excel
  opens them.
- ODS: a cell covered by a merge keeps the value of its own, both read and
  written. The merge hides it rather than deletes it, and dropping it lost
  what the file said.
- ODS: a repeat count no longer expands without bound. `999999999` rows of
  `999999999` cells is thirteen hundred bytes to write, and the grid's own
  bounds still leave seventeen billion cells; copies made by repeat counts are
  now capped at four million per sheet, which leaves a sheet that really holds
  that many cells untouched.

## 0.9.0

### Breaking changes

- `ChartEx`, `PivotTable` and `PivotCache` have an `origin` field, which a
  struct literal has to fill (`..Default::default()` does).
- `CellValue::Text` holds `Arc<str>` instead of `String`. Cells read from the
  same shared string share one allocation. `CellValue::text` still builds one
  from any string; `CellValue::shared_text` takes an `Arc<str>` as it is.
- A zip package larger than the expansion cap is read when it expands no more
  than 100 times its compressed size. The cap alone refused a 70 MB export
  that expands to 634 MB and that Excel opens; the ratio is what tells such a
  workbook from a zip bomb.

### Added

- **xlsb (BIFF12) is read.** `reader::read` picks it up by the parts inside
  the package, not by the extension, so a renamed file still opens; the wasm
  `Book.read` gets it for free. Values, shared strings, formulas (shared and
  array ones expanded), defined names, merges, sheet visibility, the full cell
  style (number format, font, fill, borders, alignment, protection), row
  heights and hidden rows, column widths, the saved view with its frozen panes
  and selection, and the auto filter all come across. Checked against the
  same workbook saved as xlsx: 3769 cells, every cell style, every row and
  every sheet view agree, and so does every formula.

- Number formats read the Cyrillic date codes a Russian Excel is typed in:
  `ТЕКСТ(A1;"ДД.ММ.ГГГГ")` is a date, as it is in Excel, rather than the
  letters `ДД` beside the serial number. Month and weekday names now match
  what Excel 2019 shows for a Russian locale tag: `Январь`, `янв`, `среда`,
  `Ср`, `Я`.
- An array formula keeps the area it fills in every format that can say it:
  an `ARRAY` record in xls and a matrix span in `OpenDocument`, which are also
  read back. Before, only xlsx carried it, and a workbook that went through
  xls or ODS came back with an ordinary formula in its place - which the
  implicit intersection then read as one cell.
- `PasswordHash::new`, `iso`, `legacy` and `verify`: set a sheet or workbook
  password from its text the way Excel does (SHA-512, random 16-byte salt,
  100,000 spins), and check a password against a hash a file carries.
  Verified against hashes `excelize` wrote, and Excel 2019 unprotected a sheet
  this crate locked, with the password it was locked with.
- `Worksheet::shapes`: boxes, arrows, callouts and text boxes are read into
  `Shape` (name, alt text, anchor, preset outline, text) and written back. An
  untouched shape keeps its bytes; a rename, new outline, new text or move is
  spliced into the drawing; a removed shape is cut and a new one added.
  Inserting rows and columns moves shapes with the grid.
- 2016 charts (`ChartEx`: waterfall, funnel, treemap and the rest) are
  written back. An untouched one keeps its bytes; a change to the title or a
  series' layout, name, visibility or data is spliced into the part, which
  keeps every colour and label style; a removed one is cut from the drawing,
  and `ChartEx::new` builds one with Excel's defaults. Inserting rows moves
  them and what they read.
- Pivot tables and caches are written back. An untouched one keeps its
  bytes; a changed or new report is written from the model the way excelize
  writes one, with the cache marked `refreshOnLoad`; a removed report takes
  its part with it. excelize reads the changed and the new report with the
  same fields.
- Number formats render fractions (`# ?/?`, `?/???`, `# ??/100`) and the
  symbol in a locale tag (`[$₽-419]`); a Russian locale tag names months and
  weekdays in Russian. Before, all three were dropped from the output.
- `GETPIVOTDATA` reads a value out of a pivot report: the labels down its
  side, the headers across its top and the value where they meet, as they
  were laid out in the cells. Asking for one field of several leaves that
  field's subtotal, and asking for none leaves the grand total, as in Excel.
  `PivotTable` gained `first_data_row` and `first_data_col`, which say where
  the report's headers end.
- Ten more functions: `GROUPBY` and `PIVOTBY` (the summarising function a
  lambda or a bare name such as `SUM`, stored in files as `_xleta.SUM`),
  `PERCENTOF`, `TRIMRANGE`, `REGEXTEST`, `REGEXEXTRACT`, `REGEXREPLACE`,
  `INFO`, `EUROCONVERT` and `PHONETIC`. The regular expressions run on the
  `regex` crate, a new dependency of the `formulas` feature: no lookaround or
  backreferences, and 550 KB more wasm.
- A comment added to a sheet gets the VML box Excel draws it in, and a sheet
  with no VML part gets one; the box of a removed comment is cut out. Before,
  a new comment was written without a box and Excel did not show it.

### Fixed

- Excel 2019 crashed on an xls holding an array formula: the cells the array
  covers were written as values, where BIFF wants a formula record pointing at
  the cell the array starts in. Each of them now carries that pointer, and the
  expression is said once, in the `ARRAY` record.
- A 2016 chart written from the model declares every namespace it uses on the
  element that uses it and carries the `mc:Fallback` Excel writes. Excel
  dropped the whole drawing of such a file, and this is the difference against
  the ones it writes itself.
- A rewrite dropped `<tableStyles>` and `<colors>` from the stylesheet. Slicers
  are painted with a style named there, so Excel removed all fourteen slicers
  of a dashboard this crate had rewritten; the palette an `indexed` colour
  counts into went the same way. Both are carried now.
- An array formula was written into every cell of its area rather than only
  into the cell that holds it. Excel called that a damaged file and stripped
  the sheet's cells; the xls form of it made Excel 2019 fall over.
- `OpenDocument` stated every number of a cell with no format of its own as a
  date: `is_date_format` took the `e` of `General` for the Japanese era code,
  so `10` was written as the tenth of January 1900. Found by asking Excel to
  read one of our files.
- A title typed into a 2016 chart is written as formatted text rather than as
  the form that carries a cell's formula, which has no formula to carry.
- Building the dependency graph of a pass halved: what sits inside each
  rectangle is worked out on several threads, and the edges live in vectors
  rather than hash maps (COIN: 1.53 s to 0.60 s). An engine that wants a
  formula another is already computing now waits briefly for the answer
  instead of computing the same chain beside it. A full pass over COIN takes
  6.9 s, against 13.5 s on one thread and 16.9 s before any of this.
- `recalculate_from` did not finish on a large workbook. Finding what an edit
  reaches asked every formula, on every round, whether any dirty cell was
  inside what it read; one edit in a book of 651,614 formulas ran for over ten
  minutes. It now walks the dependency graph once, computes the formulas it
  found in waves on several threads, and takes the results already stored
  beside the other cells rather than computing them again: the same edit is
  9.3 s, of which 1.1 s is building the index.
- A formula reading a defined name is recomputed when the cells that name
  stands for change, rather than on every edit anywhere. A name built at
  evaluation time, and a volatile function, still mean every pass.
- A full recalculation computed most formulas twice. The pass computed them
  in dependency order but did not keep what each one worked out, so the next
  formula reading that cell computed it again from scratch. COIN's 651,614
  formulas went from 16.9 s to 14.6 s on one thread with this alone.
- A recalculation of more than twenty thousand formulas now parses them and
  computes them on up to eight threads, in waves of formulas that read
  nothing of each other: COIN takes 8.2 s instead of 16.9 s, cell for cell
  the same values. A caller's own functions, a smaller workbook and
  WebAssembly keep the single-threaded pass.
- Writing a workbook with a changed chart, picture, shape, comment or pivot
  copied every cell of it first. The cells of a sheet are now shared by a
  clone until one of them changes: saving a million-cell export with one new
  shape peaks at 1.18 GB instead of 1.68 GB.
- A chain of formulas longer than 500 links, reached from one cell rather
  than in dependency order (`recalculate_cell`, a reference built by
  `INDIRECT`), was `#VALUE!` past the 500th link. The engine now sets the
  deepest link aside, computes it from the top and resumes, so any length
  adds up in bounded stack; a cycle longer than that still ends as a cycle.
- Array formulas keep their flag through an xlsx round trip:
  `<f t="array" ref="…">` is read into `Worksheet::array_formulas` and
  written back. Before, `{=…}` came back as a plain formula.
- Implicit intersection: a formula stored in a cell that answers with a range
  shows the cell of that range in its own row or column (`=A1:A9` in B5 is
  A5; `INDEX(A1:D6,2,0)` in column C is C2), and `#VALUE!` when its row
  misses the range. The same holds for a range met by an operator or passed
  to a value parameter (`=A1:A9*2`, `ABS(A1:A9)`, a defined name standing for
  a range); array parameters (`SUMPRODUCT`) and array formulas keep the range
  whole. A reference returned at run time by `IF`, `CHOOSE` or `OFFSET` is not
  narrowed.
- The `ARRAY` record of an xls file marks its formula as an array formula.

### Performance

- Reading a 70 MB xlsx of nine million cells takes 5.4 s and 770 MB (Excel
  2016: 7 s and 900 MB). Before, it was refused, and with the cap raised took
  7.3 s and 2.7 GB. Shared strings are no longer copied into each cell; the
  sheet and the shared string table are parsed as they inflate instead of
  being held as text; attributes are looked up in place instead of
  collected; and a sheet stores its cells as a sorted vector per row instead
  of one tree keyed by cell, each new row reserving the width of the one
  before. Walking every cell and computing the used range take a quarter of
  the time.

### Fixed

- The styles reader took the differential formats of slicer styles inside
  `<extLst>` for the book's own, and each save added them again: `chart1.xlsx`
  went from 50 to 98 to 146.

## 0.8.0

### Breaking changes

- `Value::Array` holds `Rc<Vec<Vec<Value>>>` instead of `Vec<Vec<Value>>`, so
  a range read once is shared by every formula that reads it. Build one with
  `Value::array(rows)`; take the rows out with `Rc::unwrap_or_clone`.
- `Expr::Range` has a new field, `anchors`, recording which parts of the
  reference were written with `$`. Patterns that list the fields need `..`.
- A reference to a cell whose formula computed an array reads the cell's
  top-left value, as Excel shows it. `Engine::spilled` (and `A1#` in a
  formula) returns the whole array.
- An error in a function argument is the function's answer, whichever error
  it is. `RANDBETWEEN(#REF!, 1)` is `#REF!`, where it was `#VALUE!`.
- `AVERAGEA`, `MAXA`, `MINA`, `STDEVA`, `STDEVPA`, `VARA` and `VARPA` return
  `#VALUE!` for text written directly as an argument, as Excel 2016 does.
  Text read from cells still counts as zero.
- Approximate `MATCH`, `VLOOKUP`, `HLOOKUP` and `LOOKUP` search by halving,
  among values of the looked-up value's type. On an unsorted list the answer
  is the one Excel gives, which can differ from the first match a linear scan
  found.
- Financial functions that walk a schedule period by period (`DB`, `DDB`,
  `VDB`, `IPMT`, `PPMT`, `CUMIPMT`, `CUMPRINC`, `AMORDEGRC`) return `#NUM!`
  past one million periods.
- Arrays a formula builds are capped at four million cells, the cap a
  reference already had. `EXPAND`, `RANDARRAY`, element-wise operators and
  lifted functions return `#NUM!` beyond it.
- Dates past 31 December 9999 or before the start of the calendar are
  `#NUM!` in every function that reads a date.

### Added

- xls formulas are read as text, beside their cached results: relative and
  absolute references, 3D references, add-in and newer functions, array
  constants, shared formulas expanded per cell, array formulas on their first
  cell, and defined names.
- xls formulas are written as BIFF8 tokens with their results, and defined
  names as `NAME` records. What BIFF8 cannot hold (a structured reference, a
  reference past row 65536 or column IV) is written as its value.
- The whole xls cell format is read and written: fonts, fills, borders,
  alignment and protection. Palette colours resolve to RGB on reading; the
  writer lays out its own palette, and resolves theme colours through the
  workbook's theme.
- Pictures: `Worksheet::images` models each embedded picture of a sheet's
  drawing (bytes, format, anchor, name, alt text). An untouched picture is
  written back byte for byte; a moved, renamed, replaced, removed or new one
  is spliced into the drawing. Inserting rows moves pictures with the grid.
- Functions with a value parameter are lifted over arrays, the way array
  formulas need: `ISNUMBER(A1:A3)` returns three answers. `IF`, `IFERROR` and
  `IFNA` work element by element on arrays.
- `INDIRECT` follows a defined name that stands for a reference.
- `examples/why.rs` follows a formula that disagrees with its cached result
  to the cells it reads, down to the ones whose inputs agree.
- `tests/corpus.rs`, an ignored test over the workbooks in `tests/corpus/`
  (kept out of git), with floors for how many formulas agree with the cache.
- `fuzz/`, three `cargo-fuzz` targets: any bytes through format detection,
  an xls stream, and formula text.

### Fixed

- Functions stored under the `_xlfn.` prefix, which Excel writes for every
  function added after 2007, answered `#NAME?`.
- An `.xlsm` was written with the content type of a plain workbook, which
  Excel refuses to open.
- Conditional formats and validations inside a sheet's `<extLst>` were read
  as the sheet's own, and written back as a rule with `sqref=""`.
- xls files over 7 MB were written without DIFAT sectors, losing everything
  past the first 7 MB.
- A reference to a cell holding an array formula counted the whole array
  again: `COUNTIF` over such a column returned 110 for 49 cells.
- A leading `+` converted text to a number: `=+Sheet!A1` on text was
  `#VALUE!`.
- Aggregates skip text inside computed arrays, as inside references:
  `SUM({1,"2",TRUE})` is 1.
- `NPER` refused a present value of zero.
- `DATEDIF` with `"MD"` counted from the previous month when the day had
  already come.
- `XNPV` and `XIRR` dropped a non-numeric date and paired the rest with the
  wrong cash flows; they return `#VALUE!`.
- `TBILLEQ` returned a negative yield for a discount that makes the bill
  worthless; it returns `#NUM!`.
- `IRR` and `XIRR` stopped at a tolerance of 1e-8; they now agree with
  Excel to the sixteenth digit.
- `COUNTIF` and its family counted nothing, instead of failing, when the
  range itself was an error.
- xls writing took `GETPIVOTDATA` and `RTD` to have at most 2 and 5
  arguments, and wrote a formula calling them with more as its value.
- Crashes and hangs found by fuzzing: a CSV whose first line has a
  multi-byte character in its first four bytes; an xls run of cells starting
  near the last column; a stray `]` in a structured reference, which looped
  forever; `INDEX` with a fractional position below one; `OFFSET` and
  `EDATE` with counts near the integer limits.
- A CSV cell holding an uncached array formula was written as the debug form
  of its value, `Number(1.0)`.

### Performance

- Full recalculation of a workbook with 650,000 formulas takes 16 s and
  1.4 GB. Before, it did not finish, and used 12 GB. The dependency order goes
  through one node per distinct range; ranges read are cached; names are
  indexed and their formulas parsed once; recalculation reuses the trees
  parsed for the index; text compares without allocating.
- Reading a 30 MB xls took 8.7 s and takes 0.4 s: a record break inside a
  shared string is found by binary search.
- CSV writing visits only the cells each row has, instead of looking up every
  field of the used range.
- `CUMIPMT` and `CUMPRINC` walk the schedule once instead of once per period.
- `BINOM.INV` and `CRITBINOM` search for the count, and
  `BINOM.DIST.RANGE` subtracts two distribution values, instead of summing
  millions of terms.

## 0.1.0

First version: reading and writing xlsx, xls, ods, csv and html; reading
SYLK, Gnumeric and SpreadsheetML 2003; the formula engine; styles, charts,
tables, protection, autofilters and comments; pivot tables on read; the
WebAssembly packages.
