export function tidy(value, options = {}) {
  if (typeof value !== "string") return value;
  let out = value;
  if (options.normalize) out = out.normalize("NFC");
  if (options.nbsp) out = out.replace(/\u00a0|\u202f/g, " ");
  if (options.trim) out = out.trim();
  if (options.spaces) out = out.replace(/[ \t]+/g, " ");
  if (options.case === "lower") out = out.toLocaleLowerCase("en");
  if (options.case === "upper") out = out.toLocaleUpperCase("en");
  return out;
}
export function preview(values, formulas, options = {}) {
  if (!Array.isArray(values) || !values.length)
    throw Error("Select a non-empty rectangular range.");
  const rows = values.length,
    cols = values[0].length;
  if (rows * cols > 5000)
    throw Error("Select at most 5,000 cells per cleanup.");
  if (!values.every((row) => Array.isArray(row) && row.length === cols))
    throw Error("Selection must be rectangular.");
  const changes = [],
    output = values.map((row) => [...row]);
  let skipped = 0;
  for (let r = options.header ? 1 : 0; r < rows; r++)
    for (let c = 0; c < cols; c++) {
      if (
        typeof formulas?.[r]?.[c] === "string" &&
        formulas[r][c].startsWith("=")
      ) {
        skipped++;
        continue;
      }
      const before = values[r][c],
        after = tidy(before, options);
      if (after !== before) {
        changes.push({ row: r, column: c, before, after });
        output[r][c] = after;
      }
    }
  const seen = new Map(),
    duplicates = [];
  for (let r = options.header ? 1 : 0; r < rows; r++) {
    const key = JSON.stringify(output[r]);
    if (seen.has(key)) duplicates.push({ row: r, duplicateOf: seen.get(key) });
    else seen.set(key, r);
  }
  return { changes, output, duplicates, skipped, rows, columns: cols };
}
export function verifyUnchanged(current, changes, mode = "before") {
  for (const change of changes)
    if (current?.[change.row]?.[change.column] !== change[mode])
      throw Error(
        "The worksheet changed since the preview. Read the selection again before applying or undoing.",
      );
  return true;
}

export function verifyNoFormulas(formulas, changes) {
  for (const c of changes)
    if (
      typeof formulas?.[c.row]?.[c.column] === "string" &&
      formulas[c.row][c.column].startsWith("=")
    )
      throw Error(
        "A changed cell now contains a formula. Read the selection again.",
      );
  return true;
}
