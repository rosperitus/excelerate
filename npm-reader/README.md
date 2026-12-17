# excelerate-reader

Read spreadsheets in Node or the browser - xlsx, xls, ods, csv, html, SYLK,
Gnumeric and SpreadsheetML 2003 - and read how their cells are painted. Rust
compiled to WebAssembly, no native module to build and nothing to install
alongside it.

This is the reading half of [excelerate](https://www.npmjs.com/package/@rosperitus/excelerate).
The full package also writes files back out and carries a 518-function formula
engine; if you need either, use that one. Here they are not compiled in at all,
which is the point: a reader that cannot write cannot be made to write, and the
binary is the smaller for it.

```js
const { readFileSync } = require("node:fs");
const { Book } = require("excelerate-reader");

// The format is worked out from the bytes; the name only settles what they
// cannot say themselves.
const book = Book.read(readFileSync("report.xlsx"), "report.xlsx");

for (const name of book.sheetNames()) {
  const sheet = book.sheetIndex(name);
  console.log(name, book.usedRange(sheet));
}

// A cell's value, the text Excel shows for it, and the formula behind it.
book.get(0, "B2");           // 1234.5
book.getFormatted(0, "B2");  // "1 234,50 ₽"
book.getFormula(0, "B2");    // "SUM(B3:B9)" - the text, not its answer

// A whole rectangle in one crossing of the wasm boundary.
book.getRange(0, "A1:D20");

// Or a whole row with its styling, which is one crossing instead of a dozen.
book.getRowAt(0, 3);          // { values, formatted, bold, indent, hidden }
book.getRowAt(0, 3, false);   // the same without the displayed text, which is
                              // a string per cell nobody asked for
book.getRowAt(0, 3, "numbers"); // displayed text for numbers and dates only,
                                // "" for every other cell
```

## In the browser

The package carries a second build for browsers and bundlers, and the same
import picks it there. The module has to be started first, which fetches the
`.wasm`; the rest is the same as in Node:

```js
import init, { Book } from "excelerate-reader";

await init();
const book = Book.read(new Uint8Array(await file.arrayBuffer()), file.name);
```

The server should send the `.wasm` as `application/wasm`. Without a bundler,
an import map pointing at `@rosperitus/excelerate-reader/web/excelerate.js` does the same.

## Excel 95 files in Cyrillic

An xls from Excel 5 or 95 stores its text as bytes in a Windows code page and
usually names the page in the file. Some exports leave it out, and Excel then
reads them in the code page of the system it runs on. The bytes do not say
which that was, so the reader assumes 1252 and Russian text comes back as
`Ðàñ÷åò`. Name the page as the sixth argument:

```js
const book = Book.read(bytes, "export.xls", undefined, undefined, undefined, 1251);
```

A file that names its own page is still read in that page, and every other
format ignores the argument, so it is safe to pass on every read.

## Reading a big sheet without holding it

`forEachRow` reads the file and hands one sheet over row by row instead of
building its grid: each row goes to the callback and is then dropped.

```js
const book = Book.forEachRow(bytes, "report.xlsx", 0, (row, data) => {
  // data is what getRowAt returns: values, formatted, bold, indent, hidden
  if (data.bold[0]) console.log(row, data.values[0]);
}, false);   // false: skip the displayed text, a string per cell

book.sheetNames();   // the workbook still comes back - every sheet is in it,
                     // the streamed one with everything except its cells
```

On a million-row file of 70 MB that is 588 MB peak and 13.9 s, against
863 MB and 14.4 s for `read` plus `getRowAt` on every row; on 882 thousand
rows of 39 MB, 344 MB and 7.1 s against 547 MB and 8.4 s. A callback that
throws is not called again, and its error comes out of `forEachRow`. Only
xlsx streams; any other format is read whole first and then handed over the
same way, so the callback sees the same rows but nothing is saved.

After `formatted` come the two read options `Book.read` takes,
`maxExpanded` and `codepage`, in that order:

```js
Book.forEachRow(bytes, "big.xlsx", 0, onRow, false, 4 * 1024 ** 3);
Book.forEachRow(bytes, "export.xls", 0, onRow, false, undefined, 1251);
```

## Rows in packed blocks

A row from `forEachRow` or `getRowAt` is a JS array built one cell at a time
across the wasm boundary. On 12 million cells that building is most of the
time. `readRows` hands rows over in blocks of about 64 thousand cells
instead, each kind of field in one typed array and all text in one string:

```js
Book.readRows(bytes, { name: "report.xlsx", sheet: 0, formatted: "numbers" }, (block) => {
  let cell = 0;
  block.rows.forEach((row, r) => {
    for (; cell < block.rowEnds[r]; cell++) {
      const from = cell ? block.textEnds[cell - 1] : 0;
      switch (block.kinds[cell]) {
        case 1: block.numbers[cell]; break;                          // number
        case 2: block.text.slice(from, block.textEnds[cell]); break; // text
        case 3: block.numbers[cell] === 1; break;                    // boolean
        case 4: block.text.slice(from, block.textEnds[cell]); break; // error, "#N/A"
        // 0: empty
      }
    }
  });
});
```

The displayed text is cut from `block.formatted` by `block.formattedEnds` the
same way; `bold`, `indent` are per cell and `hidden` per row. The options are
`forEachRow`'s arguments by name, and a block holds one sheet, named by
`block.sheet`; leave `sheet` out to stream every sheet. For a workbook
already read, `book.getRowsAt(sheet, first, count, formatted)` packs the
same block.

On the million-row file of 70 MB, with every cell decoded in JS as above,
`readRows` takes 8.7 s against 15.4 s for `forEachRow` with the displayed
text; `Book.read` and then `getRowsAt` in blocks of 4,096 rows take 9.2 s
against 17.2 s for `getRowAt` row by row (17.12.2026, Node 24).

## A workbook too big to hold

`forEachRow` with one sheet still reads every other sheet into memory, and
wasm has 4 GB of it. A workbook whose sheets do not fit together needs
`null` for the sheet: every sheet then goes to the callback one after
another, with its position as the third argument, and no grid is kept.

```js
Book.forEachRow(bytes, "export.xlsx", null, (row, data, sheet) => {
  // sheet is the sheet's position, from 0
}, false);
```

An export of 1.29 GB with 43 sheets, 8.1 GB of XML and 7.9 million rows,
failed both `read` and one-sheet `forEachRow` once memory ran out
(`RuntimeError: unreachable`). With `null` it read in 120 s, the Node
process peaking at 2.7 GB: the file twice, once in JS and once copied into
wasm, and little else (16.12.2026, Node 24). The copy is also the ceiling:
the whole file has to sit in wasm's 4 GB, so a file near that size does not
read at all.

## Reading many small files

Reading a file under 50 KB takes `Book.read` well under a millisecond. Most
of what such a job costs is starting Node, loading the module and compiling
its machine code on the first read, so keep one process for the whole batch:

```js
const { readFileSync } = require("node:fs");
const { Book } = require("excelerate-reader");

for (const path of paths) {
  using book = Book.read(readFileSync(path), path);   // or book.free() after
  // ...
}
```

A Node process that reads one small file and exits takes about 50 ms
(16.12.2026, Node 24). Starting one per file spends those 50 ms on every
file; in a single process the 2,920 reads below took 0.97 s together, a
third of a millisecond each.

Free each book before the next. Its cells live in wasm memory behind a small
JS handle; the garbage collector sees only the handle, so it gets round to the
book late, and wasm memory, once grown, is never given back.

`Book.read` is synchronous and keeps the thread busy. For more throughput,
split the files across `worker_threads`: each worker loads its own copy of
the module, and the copies share nothing. 2,920 reads of 146 files under
50 KB, worker start-up included:

| Workers | Time |
|---|---|
| 1 | 0.97 s |
| 2 | 0.54 s |
| 4 | 0.33 s |
| 8 | 0.26 s |
| 16 | 0.26 s |

Past eight workers on a 16-core machine nothing more came out of it. Every
worker holds its own compiled module, about 10 MB, and pays its own start-up,
so start a handful and hand them files rather than a worker per file.

```js
const { Worker, isMainThread, parentPort } = require("node:worker_threads");

if (isMainThread) {
  const worker = new Worker(__filename);
  worker.on("message", (result) => console.log(result));
  worker.postMessage("report.xlsx");
} else {
  const { readFileSync } = require("node:fs");
  const { Book } = require("excelerate-reader");
  parentPort.on("message", (path) => {
    using book = Book.read(readFileSync(path), path);
    parentPort.postMessage({ path, sheets: book.sheetNames() });
  });
}
```

## Layout

Reading a sheet usually means asking the same few things of every row, so each
has an answer that does not build a whole style to get at one flag:

```js
book.cellBoldAt(0, 3, 1);   // true - the font flag on its own
book.rowHidden(0, 3);       // false
book.mergedRanges(0);       // ["A1:H1", "A2:H2", ...] - what the header spans
book.mergedRangesAt(0);     // the same as numbers: [r1, c1, r2, c2] per area,
                            // one Uint32Array where a big sheet has 300k areas
book.sheetVisibility(0);    // "visible" | "hidden" | "veryHidden"
```

`sheetNames` lists every sheet, hidden ones included: the index every other
call takes is the sheet's position in the workbook, and skipping the hidden
ones would shift it.

`usedRangeHint` answers the same question as `usedRange` without ever walking
the rows (`usedRange` walks them only after a cell in an edge column was
removed, and the hint may then be wider), and `columnWidth`
and `rowHeight` come back `undefined` where the sheet leaves them to the
default.

## What is on a sheet besides cells

```js
book.comments(0);    // [{ address: "B2", author: "Иванов", text: "сверить" }]
book.hyperlinks(0);  // [{ range, target, external, display, tooltip }]
book.tables(0);      // [{ name, displayName, range, columns, ... }]
book.charts(0);      // [{ name, title, kinds: ["barChart"], seriesCount, anchor }]
book.images(0);      // [{ name, format, byteLength, anchor }] - no bytes
book.imageData(0, 0); // Uint8Array, the picture itself
book.shapes(0);      // [{ name, geometry, text, anchor }]
```

An anchor is where the object sits, in the numbers a user sees:
`{ kind: "twoCell", row: 3, column: 2 }`. An absolute anchor is at a point on
the sheet rather than at a cell, so its row and column are `null`.

Beyond the cells, a file states rules and names, and those are here too:
`definedNames()`, `dataValidations(sheet)`, `conditionalFormats(sheet)`,
`autoFilter(sheet)`, `pivotTables(sheet)`, `arrayFormulas(sheet)`,
`dynamicArrays(sheet)` (the formulas among them that spill),
`externalBooks()`, `sheetView(sheet)` (frozen rows and columns, zoom, grid
lines) and `sheetProtection(sheet)` with `verifySheetPassword`. `Book.readCsv`
reads CSV with the delimiter stated rather than guessed.

## Styles

`cellStyle` answers with the number format, font, fill, borders and text
placement, as the file states them. A cell the file says nothing about answers
with Excel's own defaults, which is what Excel shows for it.

```js
const style = book.cellStyle(0, "A1");
style.font.bold;          // true
style.font.size;          // 14 - points, not the hundredths the file stores
style.fill.foreground;    // "#FFFFE699"
style.borders.bottom;     // { style: "thin", color: "#FF000000" }
style.alignment.wrapText; // true
style.numberFormat;       // "#,##0.00"
```

Colours come as text: `#AARRGGBB` when the file names one outright, `null`
where it leaves the choice to the reader, and `indexed:N` or `theme:N` when it
points into the legacy palette or the workbook theme instead. A theme colour
carries its tint as `theme:4@-0.25`. The two indirect forms are not resolved
for you - an indexed colour needs the palette of the file it came from, and a
theme colour needs the workbook theme, which the reader keeps but does not
interpret.

For a block of cells, `getRangeStyles(sheet, "A1:H40")` answers `{ styles,
grid }`: each distinct style once and a grid of indexes into them, which is
one crossing instead of a `cellStyle` per cell. `cellStyleAt` and
`getRangeStylesAt` take 1-based numbers instead of an address.

## Formulas

A formula's **text** is here (`getFormula`), and so is the value the file was
saved with - `get` on a formula cell answers with the cached result. What is
not here is the engine that would recompute it: `evaluate`, `recalculate` and
`recalculateFrom` exist only in the full package.

That cached value is worth exactly what the application that wrote the file is
worth. A package with no `xl/calcChain.xml` was not last saved by Excel, and
its cached values may be stale.

## Reading a package that expands a long way

`Book.read(bytes, name, maxExpanded)` takes a ceiling on how far a zipped
package may unpack, which is what stops a zip bomb. It defaults to 512 MB; a
real workbook can outgrow that - a 100 MB package unpacking to 560 MB is not
unusual - so raise it when you know where the file came from.

A callback as the fourth argument hears about each sheet as it is read:
`{ stage, done, total, what, fraction }`, with `total` `null` until the
workbook part says how many sheets there are.

## What is not here

Writing, in any format - including painting a cell, writing a note, a link or
a table. Recalculation. Editing the grid - inserting and
removing rows, columns and sheets - which only makes sense when the result can
be saved. Everything else the full package can do
with a workbook once it is open - the reading side of it - is.

MIT.
