const test = require("node:test");
const assert = require("node:assert/strict");
const {plan, runsFor, parseRef, colName} = require("../web/sheet-shift.js");

for (const axis of ["r", "c"]) {
  test("Delete every subset of six " + (axis === "r" ? "rows" : "columns"), () => {
    const cell = i => ({r: 10, c: 10, [axis]: i});
    const original = [0, 1, 2, 3, 4, 5];
    for (let mask = 1; mask < 64; mask++) {
      const deleted = original.filter(i => mask & (1 << i));
      const kept = original.filter(i => !deleted.includes(i));
      const edit = plan(axis, runsFor(deleted), true, "Data");
      for (const i of original) {
        assert.deepEqual(edit.point(cell(i)), deleted.includes(i) ? null : cell(kept.indexOf(i)));
        for (const j of original) {
          const inside = kept.filter(k => k >= Math.min(i, j) && k <= Math.max(i, j));
          if (i > j) inside.reverse();
          const expected = inside.length ? [inside[0], inside.at(-1)].map(k => cell(kept.indexOf(k))) : null;
          assert.deepEqual(edit.range(cell(i), cell(j)), expected);
        }
      }
    }
  });
}

test("References follow the edited sheet, including quoted names and absolute markers", () => {
  const edit = plan("r", runsFor([1, 3, 4]), true, "Bob's data");
  assert.equal(edit.formula('SUM($A$2:B6)+C2+LOG10(D6)&"A2"'), 'SUM($A$2:B3)+#REF!+LOG10(D3)&"A2"');
  assert.equal(edit.formula("SUM($2:$6,B:B)+Sheet2!B6"), "SUM($2:$3,B:B)+Sheet2!B6");
  assert.equal(edit.formula("A6+'Bob''s data'!$B6", false), "A6+'Bob''s data'!$B3");
  assert.equal(edit.formula("IF(B3=2,#REF!,\"B3!D6\")"), 'IF(B2=2,#REF!,"B3!D6")');
  assert.throws(() => edit.formula("SUM(Sheet1:Sheet3!A1)"));
  assert.throws(() => edit.formula("SUM([Data.xlsx]Sheet1!A1)"));
  assert.throws(() => edit.formula('INDIRECT("A2")'));
});
test("Column shifts handle multi-letter columns, boundaries and insertion through a range", () => {
  const edit = plan("c", runsFor([25, 26]), true, "Data");
  assert.equal(edit.formula("SUM(Y:AC)+Z3+$AB$4"), "SUM(Y:AA)+#REF!+$Z$4");
  const insert = plan("c", [{start: 1, count: 2}], false, "Data");
  assert.equal(insert.formula("SUM(A1:B2)+data!B2"), "SUM(A1:D2)+data!D2");
  assert.equal(colName(16383), "XFD");
  assert.deepEqual(parseRef("XFD1048576"), {r: 1048575, c: 16383});
  assert.throws(() => plan("c", [{start: 16383, count: 2}], false, "Data"));
});
