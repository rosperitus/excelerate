# Specification of new Excel 2026 functions

Sep 30, 2026 · @George

## Overview

This document covers lists, arrays in cells and nested arrays in Excel, with the four new functions (`FLATTEN`, `HAS`, `HASANY`, `HASALL`) from Microsoft's announcement of September 24, 2026, plus six functions I propose on top: filling blank cells, rolling windows, joining tables, fuzzy lookup, parsing JSON and binning.

The part on lists, arrays and the four functions is based on [Microsoft's announcement](https://techcommunity.microsoft.com/blog/Microsoft365InsiderBlog/put-multiple-values-in-one-cell-with-lists-and-arrays-in-excel/4559395); it is a preview in the Beta Channel, and the behaviour may change before general availability. `FILLDOWN`, `PARSEJSON`, `ROLLING`, `BINS`, `TABLEJOIN` and `FUZZYLOOKUP` are my proposals and are not in the announcement: their names, syntax and timing are provisional. The functions are designed in the style of dynamic arrays (`LET`, `LAMBDA`, `TEXTSPLIT`, `GROUPBY`).

**Audience:** analysts, finance staff, template authors, add-in developers.

**Goals:**

- replace multi-step formulas and Power Query with one function for common tasks;
- keep one syntax: ranges and arrays in, a spill out;
- keep backward compatibility: older versions show the functions as `_xlfn.NAME` with a `#NAME?` error.

## Summary of functions

Ten functions in four categories: data preparation, analysis, lookup, and membership tests.

| Function | Category | Purpose | Replaces |
| --- | --- | --- | --- |
| `FILLDOWN` | Data preparation | Fills blank cells with the previous non-blank value | Select blanks + `=cell above` + paste values |
| `PARSEJSON` | Data preparation | Parses a JSON string into an array, or a value at a path | Power Query and chains of `MID`/`FIND` |
| `ROLLING` | Analysis | Applies a function to a rolling window of a given width | `OFFSET` + `AVERAGE` copied down row by row |
| `BINS` | Analysis | Counts the values in intervals (a histogram) | `FREQUENCY` with hand-made edges |
| `TABLEJOIN` | Lookup and join | Joins two tables on a key (inner, left, right, full) | A pair of `XLOOKUP`s per column |
| `FUZZYLOOKUP` | Lookup and join | Finds the closest spelling in a list | Cleaning typos by hand, the Fuzzy Lookup add-in |
| `FLATTEN` | Data preparation | Unfolds nested arrays into one column | `TOCOL` in a loop and taking apart `MAP` results by hand |
| `HAS` | Membership test | TRUE if the value is in the list | `ISNUMBER(MATCH(...))` and `COUNTIF(...)>0` |
| `HASANY` | Membership test | TRUE if at least one of the values is there | `OR(COUNTIF(...))` |
| `HASALL` | Membership test | TRUE if all the values are there | `AND(COUNTIF(...))` |

## Detailed specifications

Every function takes ranges or arrays and returns a spilling array. Optional arguments are in square brackets.

### Lists and arrays in cells

According to Microsoft's announcement, a cell can now hold a list or an array rather than one value.

- **List.** Created with Insert > List or Ctrl+J; items are separated by commas or semicolons (by regional settings). Items are edited with a double click or F2. A filter works on individual items. A reference `=B2` to a cell with a list spills all its values into cells.
- **Array in a cell.** The result of any spilling formula can be kept in one cell by wrapping the body of the formula in braces `{ }`: the array is wrapped in a 1×1 array and does not spill. Braces can be nested several layers deep.
- **Nested arrays.** For example `={{1,2,3};{4,5,6}}`. A formula returning an array of arrays used to give a truncated result or `#CALC!`; now the full nested result is returned. Without nested arrays `TEXTSPLIT` returns only the first item of each row; with them, one array per row.
- **Compatibility.** Most calculations with nested arrays need Compatibility Version 3 (Formulas > Calculation Options). Some existing formulas give a different result in it; versions 1 and 2 can be kept.

### FLATTEN

```
FLATTEN(array, [pad_value], [levels])
```

- `array`: an array, nested ones included.
- `pad_value`: what to pad rows with fewer items with. The announcement uses an empty string `""`, so that the remaining columns are blank.
- `levels`: how many levels of nesting to remove (one or more).
- Returns a simplified array that spills into cells.
- Example from the announcement: `FLATTEN` over the nested result of `TEXTSPLIT` with `pad_value` = `""`.

### HAS

```
HAS(array, value)
```

Returns `TRUE` if `value` occurs anywhere in `array`, and `FALSE` otherwise.

### HASANY

```
HASANY(array, values)
```

Returns `TRUE` if at least one value from `values` occurs in `array`, and `FALSE` otherwise.

### HASALL

```
HASALL(array, values)
```

Returns `TRUE` if every value from `values` occurs in `array`, and `FALSE` otherwise.

The announcement does not state: the defaults of `pad_value` and `levels`, case sensitivity and wildcards in `HAS*`, the behaviour with an empty `values`, error codes.

### The author's proposals

The functions below (`FILLDOWN` … `FUZZYLOOKUP`) are not from Microsoft's announcement; they are the document author's design.

### FILLDOWN

```
FILLDOWN(array, [direction], [skip_values])
```

- `array`: a range or array with blank cells.
- `direction`: `1` (down, the default), `2` (up), `3` (right), `4` (left).
- `skip_values`: an array of values that count as blank (for example `""` and `"n/a"`).
- Returns an array of the same size. Blank cells before the first value stay blank.
- Errors: `#VALUE!` if `direction` is outside 1–4.
- Example: `=FILLDOWN(A2:A10)` for a "Region" column with merged groups of rows.

### PARSEJSON

```
PARSEJSON(text, [path], [flatten])
```

- `text`: a JSON string.
- `path`: a path like `$.orders[0].total`; without a path the whole object is returned.
- `flatten`: `TRUE` unfolds an array of objects into a table with the keys as headers; `FALSE` by default.
- Returns a scalar (number, string, logical) or an array. `null` becomes a blank cell.
- Errors: `#VALUE!` for invalid JSON; `#N/A` if the path is not found.
- Example: `=PARSEJSON(B2, "$.customer.name")`.

### ROLLING

```
ROLLING(array, window, function, [min_periods])
```

- `array`: a one- or two-dimensional array (the window runs down the rows).
- `window`: an integer ≥ 1, the window size.
- `function`: the name of an aggregate (`SUM`, `AVERAGE`, `MIN`, `MAX`, `MEDIAN`) or a `LAMBDA` of one argument.
- `min_periods`: the minimum number of values in a window; with fewer the result is `#N/A`. Defaults to `window`.
- Returns an array the size of `array`.
- Errors: `#VALUE!` when `window` ≤ 0 or longer than the array.
- Example: `=ROLLING(C2:C31, 7, AVERAGE)`, a 7-day moving average; the first six values are `#N/A`.

### BINS

```
BINS(values, edges, [right_closed], [include_outside])
```

- `values`: the numbers to bin; `edges`: ascending interval edges, or a single integer (the number of equal intervals).
- `right_closed`: `TRUE` gives intervals of the form (a, b\]; by default `FALSE`, \[a, b).
- `include_outside`: `TRUE` adds "below" and "above" rows.
- Returns a table of three columns: lower edge, upper edge, count. Non-numeric values and blank cells are skipped.
- Errors: `#VALUE!` if `edges` are not ascending.
- Example: `=BINS(D2:D500, {0,18,35,65})`, age groups.

### TABLEJOIN

```
TABLEJOIN(left, right, left_key, right_key, [join_type], [suffix])
```

- `left`, `right`: tables with headers in the first row.
- `left_key`, `right_key`: a column name or number (or an array of names for a compound key).
- `join_type`: `"inner"` (the default), `"left"`, `"right"`, `"full"`.
- `suffix`: the suffix for repeated column names; `"_2"` by default.
- Returns a table: all columns of `left` + the columns of `right` without the key. Missing matches give blank cells; the row order follows `left`.
- Errors: `#N/A` if a key is not found in the header; `#VALUE!` for an unknown `join_type`.
- Example: `=TABLEJOIN(Orders, Customers, "customer_id", "id", "left")`.

### FUZZYLOOKUP

```
FUZZYLOOKUP(lookup_value, lookup_array, [return_array], [threshold], [if_not_found])
```

- `lookup_value`: the text (or array of texts) to look for; `lookup_array`: the list of reference values.
- `return_array`: what to return; if omitted, the matched reference value is returned.
- `threshold`: from 0 to 1 (similarity by Damerau–Levenshtein distance, case-insensitive); `0.8` by default.
- `if_not_found`: the value when nothing passes the threshold.
- On a tie the first match in list order wins.
- Errors: `#N/A` without `if_not_found`; `#VALUE!` when `threshold` is outside \[0, 1\].
- Example: `=FUZZYLOOKUP("Microsfot", A2:A100, B2:B100, 0.8)` finds "Microsoft".

## Non-functional requirements

The targets are proposals for discussion, not measured figures.

| Area | Requirement |
| --- | --- |
| Performance | `ROLLING`, `BINS` and `TABLEJOIN` over 1 million rows take no longer than 2 s on a standard laptop; `TABLEJOIN` builds a hash index instead of comparing pairs (O(n+m)). |
| Compatibility | The functions are written to `.xlsx` with the `_xlfn.` prefix; older versions keep the cell's cached value. |
| Localization | Names are translated by the interface language; the argument separator comes from regional settings. `PARSEJSON` always reads numbers with a dot, as the JSON standard says. |
| Security | No function touches the network or files; `PARSEJSON` limits the nesting depth (64) and the input size (32,767 characters, the cell limit). |
| Precision | Numbers are IEEE 754 doubles, as in every other function. |
| Accessibility | The functions appear in autocomplete and argument tooltips and are read out by screen readers. |
| Compatibility Version 3 | Nested arrays in calculations need Compatibility Version 3; some existing formulas give a different result in it, so version 1 or 2 can be kept. |
| Preview limitations | Conditional formatting does not look inside an array without a formula; data validation does not take a list or array as the items of a drop-down; charts do not unfold an array into points; PivotTables do not read array values; Power Query neither loads nor emits array columns; Find and Replace does not replace list or array items. |
| Availability | Beta Channel: Windows version 2610 (build 20520.20000) and later, Mac version 16.114 (build 26092111) and later. The rollout is gradual; features may be paused, changed or removed. |

## Acceptance criteria and test cases

A function is accepted when all the cases below pass and its spill does not break when nested in `LET`, `LAMBDA`, `MAP` and `BYROW`.

| Function | Input | Expected result |
| --- | --- | --- |
| `FILLDOWN` | `{"A";"";"";"B";""}` | `{"A";"A";"A";"B";"B"}` |
| `FILLDOWN` | `{"";"A"}` | `{"";"A"}` (leading blanks stay) |
| `PARSEJSON` | `'{"a":{"b":[1,2,3]}}'`, `"$.a.b[1]"` | `2` |
| `PARSEJSON` | `'{"a":'` | `#VALUE!` |
| `ROLLING` | `{1;2;3;4}`, `2`, `SUM` | `{#N/A;3;5;7}` |
| `ROLLING` | `{1;2;3}`, `5`, `SUM` | `#VALUE!` |
| `BINS` | `{1;5;9;10}`, `{0,5,10}` | `0 / 5 / 1` and `5 / 10 / 2` (10 is outside the half-open interval) |
| `BINS` | `{1;5;9;10}`, `{0,5,10}`, `TRUE` | `0 / 5 / 2` and `5 / 10 / 2` |
| `TABLEJOIN` | tables with repeated keys in `right` | a row per match, the order of `left` kept |
| `FUZZYLOOKUP` | `"Microsfot"` in a list with "Microsoft", threshold 0.8 | `"Microsoft"` |
| `FUZZYLOOKUP` | `"Apple"` in the same list, without `if_not_found` | `#N/A` |
| `FLATTEN` | `{{1,2,3};{4,5}}`, `pad_value` `""` | two rows: 1,2,3 and 4,5,blank |
| `HAS` | `{"a";"b"}`, `"a"` | `TRUE` |
| `HASANY` | `{"a";"b"}`, `{"x","b"}` | `TRUE` |
| `HASALL` | `{"a";"b"}`, `{"a","x"}` | `FALSE` |

## Open questions and release

A release is possible only once the questions below are settled; dates are not part of this draft until the product owner sets them.

- [ ] The `FUZZYLOOKUP` algorithm: Damerau–Levenshtein or Jaro–Winkler; what to take into account for Cyrillic?
- [ ] `ROLLING`: are centred windows and windows by date ("7 days" rather than "7 rows") needed?
- [ ] The path in `PARSEJSON`: full JSONPath or a subset (keys and indexes)?
- [ ] `FLATTEN`: the defaults of `pad_value` and `levels`, which the announcement does not give.
- [ ] `HAS`, `HASANY`, `HASALL`: case sensitivity, wildcards and the behaviour with an empty `values` are not described in the announcement.

**Proposed steps:**

1. Agree on the set of functions and their names.
2. Implementation and automated tests from the table of cases.
3. A closed beta for analysts and collecting feedback.
4. Documentation and translations, then the release.

## Sources

- [Put multiple values in one cell with lists and arrays in Excel](https://techcommunity.microsoft.com/blog/Microsoft365InsiderBlog/put-multiple-values-in-one-cell-with-lists-and-arrays-in-excel/4559395), Microsoft Tech Community, September 24, 2026. I could not open the link; the user sent the text of the article.
