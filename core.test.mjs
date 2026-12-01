import assert from "node:assert/strict";
import fs from "node:fs";
const m = await import(
  "data:text/javascript;base64," +
    Buffer.from(
      fs.readFileSync(new URL("./core.js", import.meta.url)),
    ).toString("base64")
);
const values = [
  ["Name", "Count"],
  [" A\u00a0 B ", 4],
  [" A\u00a0 B ", 4],
  [" Formula ", 8],
];
const formulas = values.map((r) => [...r]);
formulas[3][0] = "=CONCAT(A2)";
const p = m.preview(values, formulas, {
  header: true,
  trim: true,
  nbsp: true,
  spaces: true,
});
assert.equal(p.changes.length, 2);
assert.equal(p.output[1][0], "A B");
assert.equal(p.output[3][0], " Formula ");
assert.equal(p.skipped, 1);
assert.equal(p.duplicates.length, 1);
assert.equal(m.tidy(42, { case: "lower" }), 42);
assert.equal(m.tidy("e\u0301", { normalize: true }), "é");
assert.throws(() =>
  m.verifyUnchanged(
    [["changed"]],
    [{ row: 0, column: 0, before: "original", after: "next" }],
  ),
);
assert.throws(() =>
  m.preview(
    Array.from({ length: 101 }, () => Array(50).fill("x")),
    [],
    {},
  ),
);
console.log(
  "Cell Tidy: formula preservation, numeric preservation, Unicode, duplicates, stale edits and range limits PASS",
);

const { verifyNoFormulas } = await import("./core.js");
assert.throws(
  () =>
    verifyNoFormulas(
      [["plain", "=1+1"]],
      [
        { row: 0, column: 0 },
        { row: 0, column: 1 },
      ],
    ),
  /formula/,
);
assert.equal(verifyNoFormulas([["plain", 2]], [{ row: 0, column: 0 }]), true);
