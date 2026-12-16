# excelize as a third engine

[excelize](https://github.com/xuri/excelize) is an xlsx implementation in Go,
written independently of this crate. Where the two disagree it is a second
opinion; where they agree, that is two independent witnesses.

```
go run . < formulas.txt        # one formula per line, TSV out
cargo run --release --example xcheck < formulas.txt   # the same through our engine
```

No excelize clone is needed: `go.mod` and `go.sum` pull the dependency from
the module cache.

The sheet holds the table excelize's own `calc_test.go` sets up (`main.go`),
so that its expectations and `examples/xcheck.rs` line up cell for cell.

`tables` is the other direction, excelize reading our files:

```
go run ./tables make  out.xlsx    # a workbook with a table, made by excelize
go run ./tables chart out.xlsx    # a workbook with a chart, made by excelize
go run ./tables read  ours.xlsx   # the tables excelize sees in our file
```

## Its own test pairs

`calc_test.go` in an excelize clone holds about 2100 "formula -> expected"
pairs as a map literal. At the last run our functions covered 1811 of them
and 1513 agreed; running them through `examples/xcheck.rs` found bugs that
are now separate tests in `tests/formula.rs`. The clone is gone from this
machine: to repeat the run, clone excelize again.

## Where it is not a judge

It has bugs of its own:

- `SEC(1)` is computed as `COS(1)`;
- `FIXED(5123.591)` does not round;
- `UNICODE("Я")` returns the first UTF-8 byte;
- `"a"="A"` is FALSE, while Excel compares text without regard to case;
- `MINA(1,"x")` gives 1; Excel 2016 gives `#VALUE!` (text written as an
  argument must be a number), and so do we;
- `STDEVA` is not the square root of its own `VARA`;
- `AVEDEV(A1:A3)` over 1, 2, 3 gives 1 instead of 2/3, `HARMEAN` over the
  same gives `#N/A`;
- `FREQUENCY({1,2,3,4,5},{2,4})` bins as `[2,1,2]` instead of `[2,2,1]`;
- the inverse normal is a nine-digit approximation;
- `DURATION`/`MDURATION` on basis 1 (actual/actual): for the bond in
  Microsoft's help, `DURATION(2008-01-01, 2016-01-01, 8%, 9%, 2, 1)`, the
  documented answer is `5.993775` and excelize gives `5.99195`; on basis 0
  it agrees with us to the fifteenth digit;
- `COUPPCD`/`COUPNCD` when the settlement day is itself a coupon date:
  excelize returns the previous date where Excel returns that one, e.g.
  `COUPPCD(2012-02-29, 2015-08-31, 2)`;
- `BESSELY` at large arguments: `BESSELY(10,2)` is `-0.006318989` against
  the correct `-0.005868082`, `BESSELY(20,1)` `-0.166656` against
  `-0.165512`. Small arguments agree, so the fault is in the switch to the
  asymptotic form; our values are checked against tables.

It was right about `PRICE` with one coupon period left: Excel documents
simple interest for that case, not compounding, and we followed.

A disagreement is a reason to look, not a reason to change our code.
