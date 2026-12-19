const test = require("node:test");
const assert = require("node:assert");
const { readFileSync } = require("node:fs");
const { Book } = require("excelerate-reader");

const bytes = readFileSync(`${__dirname}/../tests/fixtures/styles.xlsx`);

test("reads a workbook and its sheets", () => {
  const book = Book.read(bytes, "styles.xlsx");
  assert.ok(book.sheetNames().length > 0);
  assert.ok(book.cellCount() > 0);
  assert.ok(book.usedRange(0).includes(":"));
});

test("the value, the displayed text and the formula text", () => {
  const book = Book.read(bytes, "styles.xlsx");
  const range = book.getRange(0, "A1:E5");
  assert.strictEqual(range.length, 5);
  // Formula cells answer with the value the file was saved with.
  const grid = book.getRangeAt(0, 1, 1, 20, 10);
  assert.strictEqual(grid.length, 20);
  assert.strictEqual(typeof book.getFormatted(0, "A1"), "string");
});

test("the style of a cell", () => {
  const book = Book.read(bytes, "styles.xlsx");
  const style = book.cellStyle(0, "A1");
  assert.strictEqual(typeof style.numberFormat, "string");
  assert.strictEqual(typeof style.font.name, "string");
  assert.strictEqual(typeof style.font.size, "number");
  assert.strictEqual(typeof style.font.bold, "boolean");
  assert.ok("foreground" in style.fill);
  for (const side of ["left", "right", "top", "bottom"]) {
    assert.strictEqual(typeof style.borders[side].style, "string");
  }
  assert.strictEqual(typeof style.alignment.wrapText, "boolean");
});

test("neither writing nor recalculation is in this build", () => {
  const book = Book.read(bytes, "styles.xlsx");
  for (const gone of [
    "toXlsx",
    "toOds",
    "toXls",
    "toHtml",
    "toCsv",
    "evaluate",
    "recalculate",
    "recalculateFrom",
  ]) {
    assert.strictEqual(book[gone], undefined, `${gone} should be absent`);
  }
});

test("a whole row, boldness and merges in one call", () => {
  const book = Book.read(bytes, "styles.xlsx");
  const row = book.getRowAt(0, 1);
  assert.strictEqual(row.values.length, row.formatted.length);
  assert.strictEqual(row.values.length, row.bold.length);
  assert.strictEqual(row.values.length, row.indent.length);
  assert.strictEqual(typeof row.hidden, "boolean");
  // The batch answer and the single accessor say the same thing.
  for (let i = 0; i < row.bold.length; i += 1) {
    assert.strictEqual(row.bold[i] === 1, book.cellBoldAt(0, 1, i + 1));
    assert.strictEqual(row.indent[i], book.cellIndentAt(0, 1, i + 1));
  }
  // Asked for values alone, the row costs no strings at all.
  const bare = book.getRowAt(0, 1, false);
  assert.strictEqual(bare.formatted, null);
  assert.deepStrictEqual(Array.from(bare.values), Array.from(row.values));
  assert.deepStrictEqual(bare.bold, row.bold);
  // The numeric merges are the string ones, four numbers to an area.
  const flat = book.mergedRangesAt(0);
  assert.strictEqual(flat.length, book.mergedRanges(0).length * 4);
  assert.strictEqual(book.sheetVisibility(0), "visible");
  assert.ok(Array.isArray(book.mergedRanges(0)));
  assert.strictEqual(typeof book.rowHidden(0, 1), "boolean");
});

test("what is on a sheet besides cells", () => {
  const fixture = (name) =>
    readFileSync(`${__dirname}/../tests/fixtures/${name}`);

  const table = Book.read(fixture("table.xlsx"), "table.xlsx");
  assert.ok(table.tables(0)[0].range.includes(":"));
  assert.ok(Array.isArray(table.comments(0)));
  assert.ok(Array.isArray(table.hyperlinks(0)));

  const pictures = Book.read(fixture("pictures.xlsx"), "pictures.xlsx");
  const [image] = pictures.images(0);
  assert.strictEqual(image.byteLength, pictures.imageData(0, 0).length);

  const charts = Book.read(fixture("chart.xlsx"), "chart.xlsx").charts(0);
  assert.ok(charts[0].kinds.length > 0);
  assert.ok(Book.read(fixture("shapes.xlsx"), "shapes.xlsx").shapes(0).length > 0);
});

test("the shape of a sheet without walking it", () => {
  const book = Book.read(bytes, "styles.xlsx");
  assert.strictEqual(book.usedRangeHint(0), book.usedRange(0));
  const width = book.columnWidth(0, 1);
  assert.ok(width == null || width > 0);
});

test("the rules and names a file states", () => {
  const book = Book.read(bytes, "styles.xlsx");
  assert.ok(Array.isArray(book.definedNames()));
  assert.ok(Array.isArray(book.dataValidations(0)));
  assert.ok(Array.isArray(book.conditionalFormats(0)));
  assert.ok(Array.isArray(book.arrayFormulas(0)));
  assert.ok(Array.isArray(book.externalBooks()));

  const view = book.sheetView(0);
  assert.strictEqual(typeof view.frozenRows, "number");
  assert.strictEqual(typeof view.showGridLines, "boolean");
  assert.strictEqual(book.sheetProtection(0).locked, false);
});

test("csv read with the delimiter stated", () => {
  const book = Book.readCsv(Buffer.from("a;1\nb;2\n"), { delimiter: ";" });
  assert.strictEqual(book.get(0, "B2"), 2);
});

test("forEachRow hands over what getRowAt answers, and keeps no grid", () => {
  // Two sheets: the one streamed loses its cells, the other keeps them.
  const bytes = readFileSync(`${__dirname}/../tests/fixtures/sample.xlsx`);
  const whole = Book.read(bytes, "sample.xlsx");
  let rows = 0;
  const book = Book.forEachRow(bytes, "sample.xlsx", 0, (row, data) => {
    rows += 1;
    assert.deepStrictEqual(data, whole.getRowAt(0, row));
  });
  assert.ok(rows > 0);
  assert.deepStrictEqual(book.sheetNames(), whole.sheetNames());
  assert.strictEqual(book.getAt(0, 1, 1), null);
  assert.deepStrictEqual(book.getRowAt(1, 1), whole.getRowAt(1, 1));
});

test("a callback that throws stops forEachRow with its error", () => {
  let calls = 0;
  assert.throws(
    () => Book.forEachRow(bytes, "test1.xlsx", 0, () => {
      calls += 1;
      throw new Error("enough");
    }),
    /enough/,
  );
  assert.strictEqual(calls, 1);
});

test("forEachRow on a format that cannot stream hands over the same rows", () => {
  const csv = new TextEncoder().encode("a,b\n\n1,2,3\n");
  const seen = [];
  const book = Book.forEachRow(csv, "rows.csv", 0, (row, data) => seen.push([row, data.values]));
  assert.deepStrictEqual(seen, [[1, ["a", "b"]], [3, [1, 2, 3]]]);
  assert.strictEqual(book.getAt(0, 1, 1), null);
});

test("a password opens an encrypted workbook", () => {
  const encrypted = readFileSync(`${__dirname}/../tests/fixtures/encrypted.xlsx`);
  assert.throws(() => Book.read(encrypted, "encrypted.xlsx"), /password/);
  const book = Book.read(encrypted, "encrypted.xlsx", undefined, undefined, "пароль");
  assert.deepStrictEqual(book.sheetNames(), ["Data", "Second"]);
});

test("an Excel 95 workbook without its code page reads in the one given", () => {
  // One cell, the byte 0xC0, and no CODEPAGE record: À in 1252, А in 1251.
  const old = readFileSync(`${__dirname}/../tests/fixtures/biff5_no_codepage.xls`);
  assert.strictEqual(Book.read(old, "old.xls").get(0, "A1"), "À");
  const args = [old, "old.xls", undefined, undefined, undefined, 1251];
  assert.strictEqual(Book.read(...args).get(0, "A1"), "А");
});

test("forEachRow takes the expansion cap and the code page", () => {
  const old = readFileSync(`${__dirname}/../tests/fixtures/biff5_no_codepage.xls`);
  const seen = [];
  Book.forEachRow(old, "old.xls", 0, (row, data) => seen.push(data.values[0]), false, undefined, 1251);
  assert.deepStrictEqual(seen, ["А"]);
  // sample.xlsx with 20 MB of zeros beside it: a 1 MB cap stops it.
  const packed = readFileSync(`${__dirname}/../tests/fixtures/highly_compressed.xlsx`);
  assert.throws(() => Book.forEachRow(packed, "p.xlsx", 0, () => {}, false, 1 << 20), /limit/);
  Book.forEachRow(packed, "p.xlsx", 0, () => {}, false, 64 << 20).free();
});

test("forEachRow with no sheet reads every sheet and keeps no grid", () => {
  const sample = readFileSync(`${__dirname}/../tests/fixtures/sample.xlsx`);
  const whole = Book.read(sample, "sample.xlsx");
  const cells = [0, 0];
  const book = Book.forEachRow(sample, "sample.xlsx", null, (row, data, sheet) => {
    cells[sheet] += data.values.filter((v) => v !== null).length;
  }, false);
  assert.deepStrictEqual(cells, [whole.cellCount(0), whole.cellCount(1)]);
  assert.strictEqual(book.cellCount(), 0);
});

test("formatted: \"numbers\" shows number cells and leaves the rest empty", () => {
  // sample.xlsx has text, plain numbers and a number under a format.
  const sample = readFileSync(`${__dirname}/../tests/fixtures/sample.xlsx`);
  const book = Book.read(sample, "sample.xlsx");
  let numbers = 0;
  for (let r = 1; r <= 20; r += 1) {
    const all = book.getRowAt(0, r);
    const some = book.getRowAt(0, r, "numbers");
    all.values.forEach((v, i) => {
      if (typeof v === "number" && all.formatted[i] !== String(v)) numbers += 1;
      assert.strictEqual(some.formatted[i], typeof v === "number" ? all.formatted[i] : "");
    });
  }
  assert.ok(numbers > 0);
  assert.throws(() => book.getRowAt(0, 1, "text"), /formatted/);
});

/** A `RowBlock` taken apart into what `getRowAt` answers, row by row. */
function unpack(block) {
  const rows = [];
  let cell = 0;
  block.rows.forEach((row, r) => {
    const values = [], formatted = [];
    for (; cell < block.rowEnds[r]; cell += 1) {
      const from = cell ? block.textEnds[cell - 1] : 0;
      const kind = block.kinds[cell];
      values.push(
        kind === 1 ? block.numbers[cell]
          : kind === 3 ? block.numbers[cell] === 1
          : kind === 0 ? null
          : block.text.slice(from, block.textEnds[cell]),
      );
      if (block.formatted !== null) {
        const start = cell ? block.formattedEnds[cell - 1] : 0;
        formatted.push(block.formatted.slice(start, block.formattedEnds[cell]));
      }
    }
    const from = r ? block.rowEnds[r - 1] : 0;
    rows.push([row, {
      values,
      formatted: block.formatted === null ? null : formatted,
      bold: block.bold.slice(from, block.rowEnds[r]),
      indent: block.indent.slice(from, block.rowEnds[r]),
      hidden: block.hidden[r] === 1,
    }]);
  });
  return rows;
}

test("readRows and getRowsAt pack what getRowAt answers", () => {
  const sample = readFileSync(`${__dirname}/../tests/fixtures/sample.xlsx`);
  const whole = Book.read(sample, "sample.xlsx");
  for (const formatted of [true, false, "numbers"]) {
    const seen = [0, 0];
    const book = Book.readRows(sample, { name: "sample.xlsx", formatted }, (block) => {
      for (const [row, data] of unpack(block)) {
        seen[block.sheet] += 1;
        assert.deepStrictEqual(data, whole.getRowAt(block.sheet, row, formatted));
      }
    });
    assert.ok(seen[0] > 0 && seen[1] > 0);
    assert.strictEqual(book.cellCount(), 0);
    const block = whole.getRowsAt(0, 1, 5, formatted);
    assert.deepStrictEqual(Array.from(block.rows), [1, 2, 3, 4, 5]);
    for (const [row, data] of unpack(block)) {
      assert.deepStrictEqual(data, whole.getRowAt(0, row, formatted));
    }
  }
});

test("readRows hands a long sheet over in several blocks, every row once", () => {
  const lines = Array.from({ length: 40000 }, (_, i) => `${i},x${i}`);
  const csv = new TextEncoder().encode(lines.join("\n"));
  let blocks = 0, last = 0;
  Book.readRows(csv, { name: "long.csv", sheet: 0, formatted: false }, (block) => {
    blocks += 1;
    for (const [row, data] of unpack(block)) {
      assert.strictEqual(row, last + 1);
      assert.deepStrictEqual(data.values, [row - 1, `x${row - 1}`]);
      last = row;
    }
  }).free();
  assert.ok(blocks > 1);
  assert.strictEqual(last, 40000);
});

test("a callback that throws stops readRows with its error", () => {
  const csv = new TextEncoder().encode("a\nb\n");
  assert.throws(() => Book.readRows(csv, { name: "a.csv" }, () => {
    throw new Error("enough");
  }), /enough/);
});
