# Progress, custom functions and big files

Reading a 70 MB package takes two thirds of a second and writing it back takes 2.7. A
recalculation of 651,614 formulas takes 2.3 seconds across sixteen threads.
Anything on that scale wants a progress bar, and some workbooks call functions
this crate does not define. Both arrive through `progress::Options`.

## The `*_with` pairs

Every long operation has a twin that takes `Options`:

| Plain | With options |
|---|---|
| `reader::read_xlsx_from` | `reader::read_xlsx_from_with` |
| `reader::read_bytes_limited` | `reader::read_bytes_limited_with` |
| `writer::xlsx::write_xlsx_to` | `writer::xlsx::write_xlsx_to_with` |
| `formula::eval::recalculate_from` | `recalculate_from_with` |
| `formula::eval::recalculate_cell` | `recalculate_cell_with` |

`recalculate` is the exception: it takes `Options` as its third argument and has
no twin. A full recalculation is the one operation where progress is the normal
case rather than the rare one, so the caller who does not want it writes
`&Options::default()` instead of everybody else having to remember a second
name.

## Drawing a bar

```rust
use excelerate::progress::{Options, Progress, Stage};
use std::cell::Cell;

let done = Cell::new(0usize);
let report = |p: Progress<'_>| {
    done.set(p.done);
    match p.fraction() {
        Some(f) => println!("{:?} {:.0}%: {}", p.stage, f * 100.0, p.what),
        None => println!("{:?} {}: {}", p.stage, p.done, p.what),
    }
};
let options = Options::new().reporting(&report);
# let _ = (options, Stage::Reading, done.get());
```

The callback is `Fn`, not `FnMut`: the engine holds the same `Options` while it
borrows it. Anything you accumulate goes in a `Cell` the closure captures, which
is the usual shape for a progress bar anyway.

The unit differs by stage. Reading counts sheets, writing counts parts of the
package, recalculating counts formulas. `total` is `Option` because reading does
not know it until the workbook part has been read, so `fraction()` returns
`None` early on.

## Lending the engine a function

```rust
use excelerate::formula::custom::CustomFunctions;
use excelerate::formula::value::Value;
use excelerate::progress::Options;

let mut functions = CustomFunctions::new();
functions.register("СНДС", |args| match args.first() {
    Some(Value::Number(n)) => Value::Number(n * 1.2),
    _ => Value::Error(excelerate::error::CellError::Value),
});
let options = Options::new().with_functions(&functions);
# let _ = options;
```

Arguments arrive already computed, and a range arrives as `Value::Array`. Names
are matched without regard to case.

**A built-in name stays with the built-in function.** A workbook where `SUM`
means something private is a workbook nobody else can read, so registering `SUM`
does not take the name. An unregistered name answers `#NAME?`, which is exactly
what Excel shows with macros switched off.

## Circular references, the way Excel leaves them

With iteration off, a formula on a circular reference computes `#REF!`, so the
cycle shows. Excel leaves such cells holding what they held - 0 for a new one -
and computes whatever reads them from that. A caller after Excel's numbers asks
for the same:

```rust
use excelerate::formula::eval::recalculate;
use excelerate::progress::Options;
# let mut book = excelerate::model::Spreadsheet::empty();

recalculate(&mut book, None, &Options::new().keeping_circular_values());
```

It changes nothing for a workbook that iterates its cycles
(`eval::set_iteration`, or `iterate` saved in the file); see
[formulas](formulas.md#circular-references).

## Reading a package that expands past the cap

`MAX_UNCOMPRESSED_SIZE` is 512 MB, and it is there to stop a zip bomb. Real
workbooks outgrow it: a 100 MB package expands to 560 MB. So it is a parameter
rather than a constant in the way:

```rust,no_run
use excelerate::reader::read_bytes_limited;

let bytes = std::fs::read("huge.xlsx")?;
let book = read_bytes_limited(&bytes, Some("huge.xlsx"), 4 << 30)?;
# let _ = book;
# Ok::<(), Box<dyn std::error::Error>>(())
```

A package is also allowed through when it expands no more than a hundred times
its compressed size, whatever the cap says. The ratio is what tells a real
workbook from a bomb: the 70 MB export that expands to 634 MB compresses nine
times, and a bomb compresses thousands.

## What costs what

Measured on a 67 MB workbook of 9,000,602 cells on one sheet, release build:

| Step | Time | Peak RSS |
|---|---|---|
| read | 0.66 s | 800 MB |
| write xlsx | 2.7 s | 1.24 GB |

Around 80 bytes per cell after reading. Both steps use up to sixteen threads
on a sheet this size: the rows of a sheet part past 8 MB and the strings of
a shared string table past 8 MB are parsed in pieces, and a part past 4 MB
is compressed in pieces. A workbook of several sheets of a megabyte or
more reads its sheets side by side instead, the 23-sheet, 650,614-formula
one in 0.17 s. On one thread the read takes
4 s and the write 7; small files take the one-thread path either way.

For formulas, the shape of the call matters more than the size of the book:

| Call | On a 19,811-formula workbook |
|---|---|
| `recalculate` | 70 ms |
| `Dependencies::of` | 16 ms |
| 50 edits in one batch | 13 ms for the 184 formulas they reached |
| the same 50 edits one at a time | 263 ms |

Batch the edits, keep the index. See
[Formulas](formulas.md#recalculating-after-an-edit).

## Threads

A full recalculation runs in waves across `min(cores, 16)` threads, from
20,000 formulas up. It stays single-threaded where the caller registered
custom functions - they are not required to be `Sync` - and under wasm. On a
651,614 formula workbook, on eight cores with two threads each, the waves take
1.4 seconds on eight threads, 1.07 on twelve and 0.96 on sixteen; sixteen is
as far as it was measured.

Reading and writing use the same number of threads when the file is large
enough to pay for them (see the table above). `Options::threads` sets a
ceiling for all three, for a server where something else needs the cores;
`1` keeps everything on the calling thread:

```rust
use excelerate::formula::eval::recalculate;
use excelerate::progress::Options;

let options = Options::new().threads(1);
let mut book = excelerate::reader::xlsx::read_xlsx_from_with(
    std::fs::File::open("tests/fixtures/sample.xlsx").unwrap(),
    excelerate::reader::xlsx::MAX_UNCOMPRESSED_SIZE,
    &options,
)
.unwrap();
recalculate(&mut book, None, &options);
let mut out = std::io::Cursor::new(Vec::new());
excelerate::writer::xlsx::write_xlsx_to_with(&book, &mut out, &options).unwrap();
```

`write_xlsb_to_with`, `write_ods_to_with` and `Dependencies::of_with` take
the same options for the same purpose.
