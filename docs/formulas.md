# Formulas

The engine parses, evaluates and caches - 518 Excel functions across math,
statistics, distributions, regression, text, dates, financial, lookup, logic,
information, database, engineering and web categories, `LAMBDA` and its kin,
`GROUPBY` and `PIVOTBY`, `GETPIVOTDATA`, and the regular expressions (`REGEXTEST`,
`REGEXEXTRACT`, `REGEXREPLACE`, which have no lookaround or backreferences).
Ten more come from a 2026 specification ([Excel_2026.md](Excel_2026.md)):
`FLATTEN`, `HAS`, `HASANY` and `HASALL` from Microsoft's Beta Channel, and
`FILLDOWN`, `PARSEJSON`, `ROLLING`, `BINS`, `TABLEJOIN`, `FUZZYLOOKUP`, which
Excel does not have. Four more are this crate's own, described
[below](#functions-excel-does-not-have).

## Recalculating a workbook

```rust
use excelerate::formula::eval::recalculate;
use excelerate::progress::Options;
# use excelerate::reader;

# let mut book = reader::read("tests/fixtures/sample.xlsx")?;
let computed = recalculate(&mut book, None, &Options::default());        // whole workbook
let one_sheet = recalculate(&mut book, Some(0), &Options::default());    // just this sheet
# let _ = (computed, one_sheet);
# Ok::<(), excelerate::Error>(())
```

The third argument carries a progress callback and any functions of your own
the workbook calls; `&Options::default()` when you want neither. See
[`progress`](https://docs.rs/excelerate/latest/excelerate/progress/) for a
callback that reports formula by formula.

A workbook of more than twenty thousand formulas is parsed and computed on up
to sixteen threads, in waves of formulas that read nothing of each other; the
answers are what one thread gives. Your own functions, a smaller workbook or
WebAssembly keep the single-threaded pass.

Results land in each formula cell's `cached` field, which is exactly where a
file's own saved results live - so writing the book back gives every other
reader the numbers too.

`TODAY` and `NOW` read the clock in UTC. The crate knows no time zones; tell
it the offset in force, in minutes, and they read local time:

```rust
excelerate::shared::set_utc_offset_minutes(180); // UTC+3
# excelerate::shared::set_utc_offset_minutes(0);
```

The setting is the process's, and stays until set again - after a change of
daylight saving, say.

## Recalculating after an edit

Full recalc on a book with 20k formulas costs ~70 ms. When you are editing,
only what depends on the change needs to move:

```rust
use excelerate::at;
use excelerate::formula::eval::recalculate_from;
# use excelerate::reader;

# let mut book = reader::read("tests/fixtures/sample.xlsx")?;
let a1 = at!("A1");
book.sheet_mut(0).unwrap().set(a1, 99.0);
let touched = recalculate_from(&mut book, &[(0, a1)]);
# let _ = touched;
# Ok::<(), excelerate::Error>(())
```

To recompute a single formula instead - the cell itself, not the cells reading
it - use `recalculate_cell`:

```rust
use excelerate::at;
use excelerate::formula::eval::recalculate_cell;
# use excelerate::reader;

# let mut book = reader::read("tests/fixtures/sample.xlsx")?;
let b4 = at!("B4");
let was_a_formula = recalculate_cell(&mut book, 0, b4);
# let _ = was_a_formula;
# Ok::<(), excelerate::Error>(())
```

Whatever that formula reads is computed on the way, but only inside the
engine's own cache: no other cell of the workbook is written.

Dependencies come out of the formulas themselves - every reference they parse -
and the wave runs to a fixed point. An edit anywhere inside a range counts as
reading that range.

Editing in a loop? Build the dependency index once and keep it:

```rust
use excelerate::at;
use excelerate::formula::eval::Dependencies;
# use excelerate::model::CellValue;
# use excelerate::reader;

# let mut book = reader::read("tests/fixtures/sample.xlsx")?;
let mut deps = Dependencies::of(&book);

let a1 = at!("A1");
book.sheet_mut(0).unwrap().set(a1, 1.0);
deps.recalculate_from(&mut book, &[(0, a1)]);

// Changed a *formula*, not a value? The index has to be told.
let b1 = at!("B1");
book.sheet_mut(0).unwrap().set(b1, CellValue::formula("A1*100"));
deps.note(&book, 0, b1);
# Ok::<(), excelerate::Error>(())
```

A kept index also keeps the graph every edit walks, built by the first edit:
on a workbook of 650,000 formulas that is a second saved per edit and about
140 MB held. `deps.keep_graph(false)` trades the second back for the memory.

Numbers from a real book with 19,811 formulas: full recalc 635 ms, building the
index 16 ms, 50 edits in one batch -> 184 formulas in 13 ms. The same 50 edits
one at a time: 263 ms. Batch your edits; the pass is per call, not per cell.

## Evaluating an expression yourself

No cells involved, no book mutated:

```rust
use excelerate::at;
use excelerate::formula::{Value, eval::{Engine, Origin}};
use excelerate::model::Spreadsheet;

let book = Spreadsheet::new();
let mut engine = Engine::new(&book);

let answer = engine.eval(Origin::new(0, excelerate::at!("A1")), "ROUND(2/3, 4)");
assert_eq!(answer, Value::Number(0.6667));
# Ok::<(), excelerate::Error>(())
```

`Origin` says which cell the formula is speaking from - relative references and
`ROW()`/`COLUMN()` need it. `Engine` caches within its lifetime, so evaluating
a thousand expressions against the same book reuses everything it already
computed.

## Working a formula out step by step

`formula::eval::steps` is Excel's Evaluate Formula: the formula of a cell with
the part to be worked out next (`span`, the underline) and that part's value,
then the same formula with the value in its place, until the last step gives
the result.

```rust
use excelerate::at;
use excelerate::formula::{Value, eval::steps};
use excelerate::model::{CellValue, Spreadsheet};

let mut book = Spreadsheet::new();
let sheet = book.sheet_mut(0).unwrap();
sheet.set(at!("A1"), 30.0);
sheet.set(at!("B1"), CellValue::Formula { formula: "IF(A1>50,1,A1*2)".into(), cached: None });

let underlined: Vec<String> = steps(&book, 0, at!("B1"))
    .iter()
    .map(|s| s.text[s.span.clone()].to_owned())
    .collect();
assert_eq!(underlined, ["A1", "30>50", "A1", "30*2", "IF(FALSE,1,60)"]);
# Ok::<(), excelerate::Error>(())
```

The order is Excel's: left to right, innermost first. A reference to one cell
shows its value; a reference to several stays for the function that takes it.
`IF` works out the branch it takes and no other, `IFERROR` and `IFNA` their
fallback only when caught. `LET`, `LAMBDA` and the other functions that choose
what to evaluate for themselves are one step each. Cells read are taken at
their stored results. The text is the formula as the crate prints it from the
parse tree: spaces are gone and function names are upper case.
`steps_with(book, sheet, at, &options)` does the same with the caller's
functions (`Options::with_functions`), which `steps` answers `#NAME?`.

## Parsing without evaluating

```rust
use excelerate::formula::{Expr, parse};

let expr = parse("SUM(Sheet2!A1:A9)*2")?;
match expr {
    Expr::Binary(..) => {}
    _ => unreachable!(),
}
# Ok::<(), excelerate::Error>(())
```

The parser handles literals, references, ranges, calls, array constants and all
three reference operators - intersection (a space), union (`,`) and the span
operator (`:` between areas, so `A1:A2:B1` is `A1:B2`). Useful for linting
formulas, finding every cell a sheet reads, or rewriting references.

## Values

```text
pub enum Value {
    Blank,
    Number(f64),
    Text(String),
    Bool(bool),
    Error(CellError),
    Array(Arc<Vec<Vec<Value>>>),
    Lambda(Arc<Lambda>),
}
```

Excel's own coercion rules apply throughout, including the comparison order
that trips people up: numbers < text < `FALSE` < `TRUE`. An ordinary formula
that returns an array shows its top-left value in its cell; one written as a
dynamic array spills (next section). A reference to the cell reads the value
it shows; `A1#` (`ANCHORARRAY`) reads the whole array behind it.

An array is shared, not owned: a range is read once and handed to every
formula that asks for it, so `INDEX(Data, ROW(), 1)` down forty thousand rows
does not copy `Data` forty thousand times. Make one with `Value::array(rows)`;
take the rows out with `Rc::unwrap_or_clone`.

## Dynamic arrays

Excel 365 lets any formula spill: `=SEQUENCE(3)` in `A1` fills `A1:A3`, and
the area grows or shrinks with the answer. Here a spilling formula is a cell
in `Worksheet::dynamic_arrays`, whose area is kept in `array_formulas` like a
Ctrl+Shift+Enter one. `set_dynamic_array` writes one:

```rust
use excelerate::formula::eval::recalculate;
use excelerate::model::{CellValue, Spreadsheet, Worksheet};
use excelerate::progress::Options;
use excelerate::at;

let mut sheet = Worksheet::new("Sheet1")?;
sheet.set_dynamic_array(at!("A1"), "SEQUENCE(4)");
sheet.set(at!("C1"), CellValue::formula("SUM(A1#)"));
let mut book = Spreadsheet::empty();
book.add_sheet(sheet)?;
recalculate(&mut book, None, &Options::default());
assert_eq!(book.formatted(0, at!("A4")), "4");
assert_eq!(book.formatted(0, at!("C1")), "10");

// A value typed into the spill blocks it, as in Excel.
book.sheet_mut(0).unwrap().set(at!("A3"), "in the way");
recalculate(&mut book, None, &Options::default());
assert_eq!(book.formatted(0, at!("A1")), "#SPILL!");
assert_eq!(book.formatted(0, at!("A2")), "");
# Ok::<(), excelerate::Error>(())
```

What recalculation does with one:

- the area becomes the size of the answer; cells it no longer covers are
  emptied, and formulas reading cells it reached or left are computed again;
- a cell holding something, a merged cell or the sheet's edge in the way
  makes the formula `#SPILL!`, with nothing spilled;
- `recalculate_cell` and `recalculate_from` lay the answer out the same way.

Writing with `Worksheet::set` (or `set_styled`, `set_row`) behaves like
typing in Excel: a value inside somebody's spill takes the spill away, so the
next recalculation shows `#SPILL!`; an empty value there changes nothing; a
value over the formula itself removes the array. `Worksheet::entry` writes
without any of this: it is how the engine lays a spill out.

In formula text, `A1#` is the spill of the array at `A1` and `@A1:A9` asks for
one value of a range, the cell in the formula's own row or column.

**In the file.** Excel stores newer functions under prefixes (`_xlfn.XLOOKUP`,
`_xlfn._xlws.FILTER`), `LET` and `LAMBDA` parameters as `_xlpm.x`, `@x` as
`_xlfn.SINGLE(x)` and `A1#` as `_xlfn.ANCHORARRAY(A1)`, and a file without
them opens with `#NAME?`. The xlsx writer adds them and the reader takes them
off, so a formula reads and is written the way people type it, as Excel's
formula bar shows it, while the file gets back the text it stored, character
for character. A prefix the writer could not restore (a function this crate
does not know, such as `_xlfn.STOCKHISTORY`) stays in the text. A dynamic array is marked by `cm` on its cell and an entry of
`xl/metadata.xml`, which the writer adds when the book has none. `#SPILL!`
and `#CALC!` are kept by Excel in `xl/richData`, not in the cell: they are
read from there, and written as a formula with no stored value, which Excel
computes on opening. All of this was checked by opening the written files in
Excel 365. xlsb keeps the same mark in binary (`BrtCellMeta` and
`xl/metadata.bin`), written and read back; that one has not been opened in
Excel. xls and ODS have no dynamic arrays: there the area is written as an
ordinary array formula of its current size.

## About that cached result

A formula cell carries the result whoever saved the file computed. That cache
is worth exactly as much as the engine that wrote it. A quick tell: if an xlsx
package has no `xl/calcChain.xml`, Excel was not the last thing to save it
(Excel always writes that part for a book with formulas), and the cached values
may be stale or plain wrong.

So: trust it for display, recalculate before you rely on it.

## Named ranges

Defined names resolve during evaluation. A sheet-scoped name beats a
workbook-scoped one of the same name - that is how two sheets can give one name
two meanings - and a name that refers to itself yields `#REF!` instead of
looping. `INDIRECT("Sales")` follows a name that stands for a reference; one
that stands for a constant is `#REF!`, as in Excel.

## Who reads what

Excel's Trace Precedents and Trace Dependents, without the arrows.
`precedents` lists what one formula reads, one rectangle per reference, a
defined name followed to its ranges; `Dependencies::readers` lists the formulas
reading a cell, directly or through a range or name that holds it:

```rust
use excelerate::{CellRef, Range};
use excelerate::formula::eval::{Dependencies, precedents};
use excelerate::model::{CellValue, Spreadsheet, Worksheet};

let mut sheet = Worksheet::new("Sheet1")?;
sheet.set(CellRef::parse("A1")?, 1.0);
sheet.set(CellRef::parse("B1")?, CellValue::Formula { formula: "SUM(A1:A9)*2".into(), cached: None });
let mut book = Spreadsheet::empty();
book.add_sheet(sheet)?;

let a1 = CellRef::parse("A1")?;
assert_eq!(precedents(&book, 0, CellRef::parse("B1")?), [(0, Range::parse("A1:A9")?)]);
assert_eq!(Dependencies::of(&book).readers(0, a1), [(0, CellRef::parse("B1")?)]);
# Ok::<(), excelerate::Error>(())
```

Both see only what the formulas spell out, as Excel's arrows do: a reference
`OFFSET` or `INDIRECT` builds while computing is not there. For every level,
walk them: the precedents of each precedent, the readers of each reader.

## Errors

Errors propagate the way they do in Excel: anything touching `#DIV/0!` becomes
`#DIV/0!`. A formula that fails to parse evaluates to `#NAME?`, which is also
what Excel shows for a function it does not know.

There is no panic path here. A formula 200 levels deep, a circular reference, a
range covering a million cells - each has a defined answer (`#REF!` for a
cycle, `#VALUE!` for an oversized range) rather than a stack overflow. A chain
of formulas reading formulas has no limit of its own: past a hundred links the
engine sets the deepest cell aside, computes it from the top and carries on.

### Circular references

A workbook saved with iterative calculation on (File - Options - Formulas -
Enable iterative calculation, `iterate="1"` on `<calcPr>`) gets its cycles
stepped the way Excel steps them instead of `#REF!`. Each round computes every
formula on a cycle; a cell met again while it is being computed answers what it
held after the round before, and the first round starts from the results
stored in the file. Rounds stop once no value moves by more than Maximum
Change (`iterateDelta`, 0.001 by default) or after Maximum Iterations
(`iterateCount`, 100 by default, at most 32,767). A cycle that never settles,
`=A1+1` in `A1`, therefore moves on by a hundred on every `recalculate`, as it
does on every F9 in Excel. xlsx (`<calcPr>`), xls (`ITERATION`,
`CALCCOUNT`, `DELTA`) and ODS (`<table:iteration>`) carry the setting both
ways;
`eval::set_iteration(&mut book, Some(SeekLimits::default()))` turns it on for
any book, `eval::iteration(&book)` reads it.

With iteration off a cycle computes `#REF!`, so it shows. Excel leaves the
cells of a cycle as they are instead, 0 for a new one, and computes what reads
them from that; `Options::new().keeping_circular_values()` does the same for a
caller that wants Excel's numbers rather than the warning.

`Dependencies::of(&book).circular()` lists the formula cells on a cycle, as
Excel's Formulas - Error Checking - Circular References does: a formula that
only reads a cycle is not on it. A cycle through `INDIRECT` of a text put
together at evaluation time is not in that list, since nothing shows it before
the formula runs; with iteration on it is still stepped, at the price of
stepping every formula of the pass on each round.

## Goal Seek

`what_if::goal_seek` finds the value of an input cell that makes a formula
compute a target: Excel's What-If Analysis - Goal Seek. It stops after the
workbook's Maximum Iterations or within its Maximum Change (100 and 0.001
unless the file says otherwise), leaves the best value in the input cell and
recomputes what reads it.

```rust
use excelerate::at;
use excelerate::formula::what_if::goal_seek;
use excelerate::model::{CellValue, Spreadsheet, Worksheet};

let mut book = Spreadsheet::empty();
let mut sheet = Worksheet::new("Loan")?;
sheet.set(at!("A1"), 0.01);                        // monthly rate
sheet.set(at!("B1"), CellValue::formula("PMT(A1,36,-10000)"));
book.add_sheet(sheet)?;

// Which rate makes the payment 300?
let found = goal_seek(&mut book, (0, at!("B1")), 300.0, (0, at!("A1")))?;
assert!(found.converged);
assert!((found.value - 0.0042).abs() < 0.0001);
# Ok::<(), excelerate::Error>(())
```

## Checking data validation

A sheet's `data_validations` are kept as the file wrote them;
`formula::validation` applies them. `check` says whether a value would be
accepted in a cell and hands back the rule it breaks, with the error title
and message Excel would show; `invalid_cells` is Circle Invalid Data;
`list_items` gives the choices of a drop-down list.

```rust
use excelerate::at;
use excelerate::formula::validation::{check, invalid_cells};
use excelerate::model::{
    CellValue, DataValidation, Spreadsheet, ValidationOperator, ValidationType, Worksheet,
};
use excelerate::Range;

let mut book = Spreadsheet::empty();
let mut sheet = Worksheet::new("Form")?;
sheet.set(at!("A2"), 150.0);
sheet.data_validations.push(DataValidation {
    sqref: vec![Range::parse("A1:A10")?],
    kind: ValidationType::Whole,
    operator: ValidationOperator::Between,
    formula1: "0".into(),
    formula2: "120".into(),
    allow_blank: true,
    ..DataValidation::default()
});
book.add_sheet(sheet)?;

assert!(check(&book, 0, at!("A1"), &CellValue::Number(42.0)).is_none());
assert!(check(&book, 0, at!("A1"), &CellValue::Number(4.5)).is_some());
assert_eq!(invalid_cells(&book, 0), vec![at!("A2")]);
# Ok::<(), excelerate::Error>(())
```

A rule's formulas are written for the first cell of its range and move with
the cell checked, as in Excel, so `$B$1` is a fixed bound and `B1` the cell
beside each one.

## Conditional formatting, applied

A sheet's `conditional_formats` are its rules as the file wrote them;
`ConditionalFormatting` works out what they give each cell: the
differential style of the rules that match, strongest first, and any colour
scale, data bar or icon. `write_html` uses it, so the page shows what Excel
shows.

```rust
use excelerate::at;
use excelerate::formula::conditional::ConditionalFormatting;
use excelerate::model::{CfRule, CfRuleType, ConditionalFormat, Spreadsheet, Worksheet};
use excelerate::Range;

let mut book = Spreadsheet::empty();
let mut sheet = Worksheet::new("S")?;
for (r, n) in (1..).zip([3.0, 8.0, 5.0]) {
    sheet.set_at(r, 1, n)?;
}
sheet.conditional_formats.push(ConditionalFormat {
    sqref: vec![Range::parse("A1:A3")?],
    rules: vec![CfRule {
        kind: CfRuleType::Expression,
        formulas: vec!["A1>4".into()],
        dxf: Some(0),
        priority: 1,
        ..CfRule::default()
    }],
});
book.add_sheet(sheet)?;

let mut cf = ConditionalFormatting::new(&book, 0);
assert!(cf.look(at!("A1")).dxfs.is_empty());
assert_eq!(cf.look(at!("A2")).dxfs, vec![0]);
# Ok::<(), excelerate::Error>(())
```

## Scenarios and data tables

`what_if::add_scenario` records the values of a sheet's input cells under a
name, `show_scenario` puts them back and recomputes, and `scenario_summary`
writes the Scenario Manager's summary report on a new sheet. Scenarios are
kept in the file as Excel keeps them. `data_table` fills a one- or two-input
data table with the values its formula takes for each input; Excel's live
`{=TABLE()}` is not modelled, so fill it again after the model changes.

## Solver

`solver::solve` finds the values of variable cells that maximise, minimise
or hit a value in an objective cell under constraints, with Simplex LP for
linear models (integer and binary constraints included), GRG Nonlinear
for smooth ones, or Evolutionary for models with steps and kinks (`IF`,
`ABS`, lookups). The answer is left in the cells.

```rust
use excelerate::at;
use excelerate::formula::solver::{
    Bound, Relation, SolverConstraint, SolverGoal, SolverMethod, SolverModel, solve,
};
use excelerate::model::{CellValue, Spreadsheet, Worksheet};
use excelerate::Range;

// Profit 3x + 5y with x <= 4, 2y <= 12 and 3x + 2y <= 18.
let mut book = Spreadsheet::empty();
let mut sheet = Worksheet::new("Plan")?;
sheet.set(at!("C1"), CellValue::formula("3*A1+5*B1"));
sheet.set(at!("A2"), CellValue::formula("2*B1"));
sheet.set(at!("A3"), CellValue::formula("3*A1+2*B1"));
book.add_sheet(sheet)?;

let mut model = SolverModel::new(at!("C1"), SolverGoal::Max, vec![Range::parse("A1:B1")?]);
model.method = SolverMethod::SimplexLp;
for (cells, limit) in [("A1", 4.0), ("A2", 12.0), ("A3", 18.0)] {
    model.constraints.push(SolverConstraint {
        cells: Range::parse(cells)?,
        relation: Relation::LessOrEqual,
        bound: Bound::Value(limit),
    });
}
let solved = solve(&mut book, 0, &model)?;
assert!((solved.objective - 36.0).abs() < 1e-9);   // x = 2, y = 6

// Excel's Sensitivity report: one more hour of plant 3 is worth 1.
let report = solved.sensitivity.expect("an LP optimum");
let plant3 = &report.constraints[1];             // A3; A1 <= 4 is a bound on x
assert_eq!(plant3.cell, at!("A3"));
assert!((plant3.shadow_price - 1.0).abs() < 1e-9);
assert!((plant3.allowable_increase - 6.0).abs() < 1e-9);
# Ok::<(), excelerate::Error>(())
```

Evolutionary is a genetic search inside the variables' bounds, so, as in
Excel, every variable cell needs both an upper and a lower bound, and the
solve ends `Feasible` at best: it finds a good point and proves nothing.
It uses Excel's population of 100 and mutation rate of 0.075, meets integer
constraints by rounding, and is seeded the same every time, so a model
gives the same answer on every run and every machine. It stops after 2000
children in a row fail to improve on the best point, or when the trials run
out.

`solved.sensitivity` is Excel's Sensitivity report as data, for an optimum
Simplex LP found on a model that maximises or minimises without integer
constraints (Excel prints none for those either): per variable cell its
reduced cost and how far its objective coefficient may move with the
solution unchanged; per constraint its shadow price and how far its right
side may move with that price holding. A limit that does not exist is
infinite, where Excel prints `1E+30`. A constant bound on a variable cell
(`A1 <= 4`) is not a constraint line: its price is the variable's reduced
cost, as in Excel. When the model has ties (several optimal vertices), the
ranges describe the vertex found, which is what Excel does too. Laying the
report out on a sheet is left to the caller.

`save_model` keeps a model in the hidden `solver_*` names Excel's Solver
add-in uses, and `saved_model` reads one back, so a model set up in Excel
can be solved here and the other way round.

## Functions Excel does not have

| Function | Answer |
|---|---|
| `ALLOCATE(total, weights, [digits])` | `total` split in proportion to `weights`, each share rounded to `digits` places (2 by default), the shares adding up to the rounded total |
| `DATEPARSE(text, format)` | the date or time `text` spells, read by `format` alone |
| `UNPIVOT(table, key_columns, [name_header], [value_header], [keep_blanks])` | a wide table as a long one: a row per value, after the first `key_columns` columns |
| `AMOUNTINWORDS(amount, currency, [language])` | a sum of money written out |

```rust
use excelerate::model::Spreadsheet;
use excelerate::CellRef;
use excelerate::formula::eval::{Engine, Origin};
use excelerate::formula::value::Value;

let book = Spreadsheet::new();
let mut engine = Engine::new(&book);
let at = Origin::new(0, CellRef::parse("A1")?);

// Three rounded thirds of 100 add up to 99.99; these add up to 100.
let shares = engine.eval(at, "ALLOCATE(100,{1,1,1})");
assert_eq!(shares, engine.eval(at, "{33.34,33.33,33.33}"));

let date = engine.eval(at, r#"DATEPARSE("03.04.2026","dd.mm.yyyy")"#);
assert_eq!(date, engine.eval(at, "DATE(2026,4,3)"));

let words = engine.eval(at, r#"AMOUNTINWORDS(2.5,"USD")"#);
assert_eq!(words, Value::Text("Two US dollars and 50 cents".into()));
# Ok::<(), excelerate::Error>(())
```

- `ALLOCATE` gives the units left over by rounding to the shares that lost the
  most, the first of equals winning. A negative weight is `#NUM!`, weights that
  sum to zero are `#DIV/0!`.
- `DATEPARSE` reads `d`, `m`, `h` and `s` as one or two digits, `yy` as two,
  `yyyy` as four, `mmm` as an English or Russian month name and `AM/PM`; the
  Russian codes (`ДД.ММ.ГГГГ`) work too. Text that does not fit is `#VALUE!`. A
  number is read by its digits, so a cell already holding a date is `#VALUE!`
  under `dd.mm.yyyy`: test it with `ISNUMBER` first.
- `UNPIVOT` names its columns `Attribute` and `Value` unless told otherwise, and
  skips empty cells unless `keep_blanks` is `TRUE`.
- `AMOUNTINWORDS` knows RUB, USD, EUR, GBP, BYN, KZT and UAH, in `"en"` (the
  default) and `"ru"`. Ten trillion and up is `#NUM!`.

Excel keeps the cached result of such a formula until it recalculates the cell,
and then shows `#NAME?`. Write the value instead of the formula if the file is
going to be edited there. A function you registered under one of these names is
no longer called: the built-in one wins.
