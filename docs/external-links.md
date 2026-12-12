# Links to other workbooks

A formula written `=[1]Prices!A1+1` reads a cell out of a *different* file.
Spreadsheet apps do not need that file to be open: they keep the last values
they saw and recalculate from those until the link is refreshed. This crate
does the same.

## How `[1]` resolves

```text
formula "[1]Prices!A1"
  └─ 1 -> the first <externalReference> in workbook.xml   (position, not a name)
        └─ its relationship -> xl/externalLinks/externalLink1.xml
              ├─ <sheetNames>   the linked book's sheets
              └─ <sheetDataSet> the cached values, cell by cell
        └─ that part's own .rels -> file:///C:/work/prices.xlsx  (where it came from)
```

The number in brackets is a *position*, not a filename. The filename lives one
level deeper and is only there to tell you - and a future refresh - where the
numbers came from.

## Reading the cache

```rust
# use excelerate::reader;
# let book = reader::read("tests/fixtures/sample.xlsx")?;
for (i, linked) in book.external.iter().enumerate() {
    println!("[{}] {:?}", i + 1, linked.path);
    for sheet in &linked.sheets {
        println!("  {} - {} cached cells", sheet.name, sheet.cells.len());
    }
}
# Ok::<(), excelerate::Error>(())
```

`Spreadsheet::external` is a `Vec<ExternalBook>` in the order the workbook
lists its references, so `[N]` is index `N - 1`.

## Recalculating against it

Nothing extra to switch on - the engine reads links out of that cache:

```rust
use excelerate::formula::eval::recalculate;
use excelerate::progress::Options;
# use excelerate::reader;

# let mut book = reader::read("tests/fixtures/sample.xlsx")?;
recalculate(&mut book, None, &Options::default());   // formulas using [1]Sheet!A1 get real numbers
# Ok::<(), excelerate::Error>(())
```

Rules of the road:

| Situation | Result |
|---|---|
| cell is in the cache | its value |
| cell is not cached | blank - same as the app shows before a refresh |
| no such sheet, or no such link | `#REF!` |
| link written by file (`[prices.xlsx]Sheet1!A1`) | the link with that path; `#REF!` without one - see below |

The cached parts also ride through a write untouched, so saving a book does not
break its links.

## xls

A BIFF8 workbook keeps the same three things in other clothes: a `SUPBOOK`
record names the linked file and its sheets, and the `XCT` and `CRN` records
after it hold the cached values. The reader puts them into the same
`Spreadsheet::external`, with the path as xlsx would write it
(`file:///C:\work\prices.xls` for a drive, `..\work\prices.xls` relative),
and spells the formulas `[1]Prices!A1`, so they recalculate from the cache
like those of an xlsx file. Written as xlsx, such a book gets an
`externalLink` part per link, built from the model: the links survive the
conversion.

## Plugging in a live file

When you *do* have the other file, fill the same slot from it and recalculate.
The engine does not care where the values came from:

```rust
use excelerate::model::{CellValue, ExternalBook, ExternalSheet, Spreadsheet};

/// Refresh link `[index + 1]` of `book` from an open workbook.
fn link(book: &mut Spreadsheet, index: usize, source: &Spreadsheet) {
    let sheets = source
        .sheets()
        .iter()
        .map(|s| ExternalSheet {
            name: s.title().to_owned(),
            cells: s
                .iter()
                .map(|(at, cell)| {
                    // A link carries values, never formulas.
                    let value = match &cell.value {
                        CellValue::Formula { cached, .. } => {
                            cached.as_deref().cloned().unwrap_or(CellValue::Empty)
                        }
                        other => other.clone(),
                    };
                    ((at.row, at.col), value)
                })
                .collect(),
        })
        .collect();

    match book.external.get_mut(index) {
        Some(slot) => slot.sheets = sheets,
        None => book.external.push(ExternalBook { path: None, sheets }),
    }
}
```

```rust,no_run
# use excelerate::{reader, formula::eval::recalculate, progress::Options};
# fn link(_: &mut excelerate::model::Spreadsheet, _: usize, _: &excelerate::model::Spreadsheet) {}
let mut prices = reader::read("prices.xlsx")?;
recalculate(&mut prices, None, &Options::default());          // source first

let mut report = reader::read("report.xlsx")?;
link(&mut report, 0, &prices);           // [1] is now the real file
recalculate(&mut report, None, &Options::default());
# Ok::<(), excelerate::Error>(())
```

Three things to keep in mind:

- **Ordering is yours.** There is no cross-workbook dependency graph, on
  purpose - a cycle `A -> B -> A` is resolved by iterating, not by topology, in
  every spreadsheet app too.
- **It is a copy.** Later edits to `prices` are invisible to `report` until you
  call `link` again.
- **Memory.** The snippet above copies the whole source. On a 200k-cell book
  that shows up; copy only the sheets the links actually mention if it bites.

## Known limits

- A link spelled by its file - `[prices.xlsx]Sheet1!A1` or
  `'C:\work\[prices.xlsx]Sheet1'!A1` - is `#REF!` until a link with that very
  path is in `book.external`. Excel answers such a formula by reading the file
  itself, asks for it when it is not there and shows `#REF!` when the user
  cancels. `missing_files(&book)` (in JS `missingFiles()`) lists the files
  those formulas ask for, spelled as the link's `path` must be (case aside):
  read the file, push an `ExternalBook` with that path as in the recipe above,
  recalculate. A cell calling `INDIRECT` is computed for the list, on the
  results stored beside the cells it reads, so a reference built from text
  (`INDIRECT("["&B1&"]Sheet1!A1")`) is listed too; on COIN's 651 614
  formulas the whole call takes about a second. The name is not matched against other paths - `[prices.xlsx]`
  does not find a link to `file:///C:/work/prices.xlsx` - and the formula
  keeps its spelling when written.
- xlsb links are not read: a formula reading another workbook keeps its
  cached result and nothing more, and the link is gone once written again.
  Writing xls keeps such a formula as its value.
- Refreshing the cache back into the file on save is not implemented: parts
  an xlsx file brought are written exactly as they arrived. Only a book with
  no such parts (read from xls, or built by hand) has them written from the
  model.
