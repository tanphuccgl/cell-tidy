import { preview, verifyUnchanged, verifyNoFormulas } from "./core.js";
const $ = (id) => document.getElementById(id),
  node = (tag, text) => {
    const n = document.createElement(tag);
    n.textContent = text;
    return n;
  };
let state = null,
  undo = null,
  excel = false;
function message(text, error = false) {
  $("status").textContent = text;
  $("status").classList.toggle("error", error);
}
function options() {
  return {
    trim: $("trim").checked,
    nbsp: $("nbsp").checked,
    spaces: $("spaces").checked,
    normalize: $("normalize").checked,
    header: $("header").checked,
    case: $("case").value,
  };
}
function render() {
  const result = state.result;
  $("summary").textContent =
    `${result.rows} rows × ${result.columns} columns · ${result.changes.length} changed cells · ${result.skipped} formula cells skipped`;
  $("changes").replaceChildren();
  const table = document.createElement("table"),
    tr = document.createElement("tr");
  for (const text of ["Cell offset", "Before", "After"])
    tr.append(node("th", text));
  table.append(tr);
  for (const change of result.changes.slice(0, 300)) {
    const r = document.createElement("tr"),
      a = node("td", String(change.before)),
      b = node("td", String(change.after));
    a.className = "before";
    b.className = "after";
    r.append(node("td", `R${change.row + 1} C${change.column + 1}`), a, b);
    table.append(r);
  }
  $("changes").append(table);
  $("duplicates").textContent = result.duplicates.length
    ? `${result.duplicates.length} duplicate row(s) after cleanup; nothing will be deleted.`
    : "No duplicate rows detected after cleanup.";
  $("apply").disabled = !result.changes.length;
  $("export").disabled = false;
}
async function read() {
  if (!excel)
    throw Error("Open this add-in in Excel or choose Try local demo.");
  await Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load(["rowCount", "columnCount"]);
    await context.sync();
    if (range.rowCount * range.columnCount > 5000)
      throw Error("Select at most 5,000 cells per cleanup.");
    range.load(["values", "formulas", "address"]);
    await context.sync();
    state = {
      demo: false,
      address: range.address,
      values: range.values,
      formulas: range.formulas,
      result: preview(range.values, range.formulas, options()),
    };
  });
  render();
  message("Preview ready. Review the proposed changes before applying.");
}
function demo() {
  const values = [
    ["Name", "Team", "Hours"],
    ["  Maya  Chen ", " Product\u00a0 Design ", 36],
    ["Leo   Park", " Engineering ", 40],
    ["  Maya  Chen ", " Product\u00a0 Design ", 36],
    ["NFC: e\u0301", "Research", 30],
    ["Formula result", "Computed", 76],
  ];
  const formulas = values.map((row) => [...row]);
  formulas[5][2] = "=SUM(C2:C3)";
  state = {
    demo: true,
    address: "Demo!A1:C6",
    values,
    formulas,
    result: preview(values, formulas, options()),
  };
  render();
  message(
    "Local demo. Apply and Undo operate only on this sample, never your workbook.",
  );
}
async function apply() {
  if (!state) throw Error("Preview a selection first.");
  if (state.demo) {
    undo = { ...state, changes: state.result.changes.map((c) => ({ ...c })) };
    state.values = state.result.output.map((r) => [...r]);
    state.result = preview(state.values, state.formulas, options());
    render();
  } else {
    await Excel.run(async (context) => {
      const range = context.workbook.worksheets
        .getItem(
          state.address
            .split("!")
            .slice(0, -1)
            .join("!")
            .replace(/^'|'$/g, "")
            .replaceAll("''", "'"),
        )
        .getRange(state.address.split("!").at(-1));
      range.load(["values", "formulas"]);
      await context.sync();
      verifyUnchanged(range.values, state.result.changes, "before");
      const changes = state.result.changes.map((c) => ({ ...c }));
      verifyNoFormulas(range.formulas, changes);
      for (const c of changes) {
        range.getCell(c.row, c.column).values = [
          [/^[=+@-]/.test(c.after) ? "'" + c.after : c.after],
        ];
      }
      await context.sync();
      undo = { address: state.address, changes, demo: false };
    });
    $("apply").disabled = true;
  }
  $("undo").disabled = false;
  message(
    "Reviewed changes applied. You can undo this cleanup while the add-in stays open.",
  );
}
async function revert() {
  if (!undo) throw Error("No cleanup is available to undo.");
  if (undo.demo) {
    verifyUnchanged(state.values, undo.changes, "after");
    for (const c of undo.changes) state.values[c.row][c.column] = c.before;
    state.result = preview(state.values, state.formulas, options());
    render();
  } else {
    await Excel.run(async (context) => {
      const sheetName = undo.address
        .split("!")
        .slice(0, -1)
        .join("!")
        .replace(/^'|'$/g, "")
        .replaceAll("''", "'");
      const range = context.workbook.worksheets
        .getItem(sheetName)
        .getRange(undo.address.split("!").at(-1));
      range.load(["values", "formulas"]);
      await context.sync();
      verifyUnchanged(range.values, undo.changes, "after");
      verifyNoFormulas(range.formulas, undo.changes);
      for (const c of undo.changes) {
        range.getCell(c.row, c.column).values = [
          [/^[=+@-]/.test(c.before) ? "'" + c.before : c.before],
        ];
      }
      await context.sync();
    });
  }
  undo = null;
  $("undo").disabled = true;
  message("Last cleanup restored.");
}
for (const [id, fn] of [
  ["read", read],
  ["demo", demo],
  ["apply", apply],
  ["undo", revert],
])
  $(id).addEventListener("click", async () => {
    try {
      await fn();
    } catch (e) {
      message(e.message, true);
    }
  });
$("export").addEventListener("click", () => {
  if (!state) return;
  const data = {
    range: state.address,
    changes: state.result.changes,
    duplicates: state.result.duplicates,
  };
  const u = URL.createObjectURL(
    new Blob([JSON.stringify(data, null, 2)], { type: "application/json" }),
  );
  const a = document.createElement("a");
  a.href = u;
  a.download = "cell-tidy-review.json";
  a.click();
  setTimeout(() => URL.revokeObjectURL(u), 1000);
  message("Review report exported.");
});
if (globalThis.Office)
  Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
      excel = true;
      $("read").disabled = false;
      message(
        "Connected to Excel. Select a rectangular range and preview cleanup.",
      );
    } else if (!state?.demo)
      message("Use the local demo here, or load Cell Tidy as an Excel add-in.");
  });
else message("Use the local demo here, or load Cell Tidy as an Excel add-in.");
