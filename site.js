const workspace = document.querySelector("#tool");
const form = workspace.querySelector("form");
const status = workspace.querySelector("#status");
const result = workspace.querySelector("#result");
const download = workspace.querySelector("#download");
const toolButtons = [...document.querySelectorAll("[data-tool]")];
const field = name => form.elements.namedItem(name);
const titles = {combine: "Excel Workbook Combiner", reconcile: "Debtor Reconciliation"};
let tool;
let output;

function clearResult() {
  output = null;
  result.replaceChildren();
  download.hidden = true;
  status.textContent = "";
}

function openTool(button) {
  tool = button.dataset.tool;
  clearResult();
  workspace.hidden = false;
  for (const item of toolButtons) item.setAttribute("aria-expanded", String(item === button));
  for (const id of Object.keys(titles)) {
    const group = document.querySelector(`#${id}-inputs`);
    group.hidden = id !== tool;
    for (const input of group.querySelectorAll("input")) input.disabled = group.hidden;
  }
  const heading = workspace.querySelector("h2");
  heading.textContent = titles[tool];
  heading.focus();
}

async function readWorkbook(file) {
  if (!file || !/\.(xlsx|xls)$/i.test(file.name)) throw new Error("Choose an .xlsx or .xls file for each input.");
  return XLSX.read(await file.arrayBuffer(), {cellDates: true});
}

function combine(sources) {
  const workbook = XLSX.utils.book_new();
  const names = new Set();
  for (const {name, book} of sources) {
    for (const sheet of book.SheetNames) {
      const base = `${name}_${sheet}`.replace(/[:\\/?*\[\]]/g, "_").slice(0, 30);
      let label = base;
      for (let suffix = 2; names.has(label.toLowerCase()); suffix++) {
        const ending = `_${suffix}`;
        label = base.slice(0, 30 - ending.length) + ending;
      }
      names.add(label.toLowerCase());
      const values = XLSX.utils.sheet_to_json(book.Sheets[sheet], {header: 1, defval: null});
      XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(values), label);
    }
  }
  if (!workbook.SheetNames.length) throw new Error("No worksheets found.");
  return workbook;
}

function readLedger(book, side) {
  const name = field(`${side}-sheet`).value.trim() || book.SheetNames[0];
  if (!Object.hasOwn(book.Sheets, name)) throw new Error(`Worksheet “${name}” was not found in the ${side} ledger.`);
  const [headers = [], ...rows] = XLSX.utils.sheet_to_json(book.Sheets[name], {header: 1, defval: null, blankrows: true, range: 0});
  const debtor = headers.indexOf(field(`${side}-name`).value.trim());
  const balance = headers.indexOf(field(`${side}-balance`).value.trim());
  if (debtor < 0 || balance < 0 || debtor === balance) throw new Error(`Check the debtor and balance column headers in the ${side} ledger.`);

  const balances = new Map();
  rows.forEach((row, index) => {
    if (row.every(value => value == null || String(value).trim() === "")) return;
    const display = String(row[debtor] ?? "").trim();
    const raw = String(row[balance] ?? "").trim();
    const amount = Number(raw);
    if (!display || !raw || !Number.isFinite(amount)) {
      throw new Error(`Check the debtor name and numeric balance in the ${side} ledger, row ${index + 2}.`);
    }
    const key = display.toLowerCase();
    const previous = balances.get(key);
    balances.set(key, {display: previous?.display ?? display, amount: (previous?.amount ?? 0) + amount});
  });
  return balances;
}

function reconcile(oldBook, newBook, sample) {
  const oldBalances = readLedger(oldBook, "old");
  const newBalances = readLedger(newBook, "new");
  const tolerance = field("tolerance").valueAsNumber;
  if (!Number.isFinite(tolerance) || tolerance < 0) throw new Error("Enter a valid tolerance of zero or more.");
  const keys = new Set([...oldBalances.keys(), ...newBalances.keys()]);
  const rows = [];
  for (const key of keys) {
    const previous = oldBalances.get(key);
    const next = newBalances.get(key);
    const oldAmount = previous?.amount ?? 0;
    const newAmount = next?.amount ?? 0;
    const difference = Number((oldAmount - newAmount).toFixed(10));
    if (!previous || !next || Math.abs(difference) > tolerance) {
      const finding = !previous ? "Only in new ledger" : !next ? "Only in old ledger" : "Balance differs";
      rows.push([previous?.display ?? next.display, oldAmount, newAmount, difference, finding]);
    }
  }
  const headers = ["Debtor", "Old balance", "New balance", "Difference", "Finding"];
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([headers, ...rows]), "Differences");
  if (rows.length) {
    const table = document.createElement("table");
    const heading = table.createTHead().insertRow();
    for (const header of headers) {
      const cell = document.createElement("th");
      cell.scope = "col";
      cell.textContent = header;
      heading.append(cell);
    }
    const body = table.createTBody();
    for (const row of rows.slice(0, 50)) {
      const line = body.insertRow();
      for (const value of row) line.insertCell().textContent = value;
    }
    result.append(table);
  }
  const summary = rows.length ? `${rows.length} debtor differences found.` : "No debtor differences found.";
  status.textContent = `${sample ? "Sample: " : ""}${summary}${rows.length > 50 ? " The download contains all rows." : ""}`;
  return book;
}

function sampleBook(rows) {
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(rows), "Export");
  return book;
}

async function run(sample) {
  clearResult();
  const controls = [...form.querySelectorAll("button")];
  controls.forEach(button => { button.disabled = true; });
  toolButtons.forEach(button => { button.disabled = true; });
  status.textContent = "Processing…";
  try {
    if (!window.XLSX) throw new Error("The spreadsheet library could not load. Reload the page and try again.");
    if (tool === "combine") {
      const files = [...field("workbooks").files];
      if (!sample && !files.length) throw new Error("Select at least one workbook.");
      const sources = sample
        ? ["April", "May"].map((name, index) => ({name, book: sampleBook([["Month", "Total"], [name, 1000 + 500 * index]])}))
        : await Promise.all(files.map(async file => ({name: file.name.replace(/\.[^.]+$/, ""), book: await readWorkbook(file)})));
      output = combine(sources);
      const list = document.createElement("ul");
      for (const name of output.SheetNames) {
        const item = document.createElement("li");
        item.textContent = name;
        list.append(item);
      }
      result.append(list);
      status.textContent = `${sample ? "Sample: " : ""}${output.SheetNames.length} worksheets ready.`;
    } else {
      if (sample) {
        for (const [key, value] of Object.entries({"old-sheet": "", "new-sheet": "", "old-name": "Name", "new-name": "Name", "old-balance": "Net", "new-balance": "Balance", tolerance: "0.01"})) field(key).value = value;
      }
      const books = sample
        ? [sampleBook([["Name", "Net"], ["Acme", 500], ["Bluebird", 90]]), sampleBook([["Name", "Balance"], ["Acme", 480], ["Cedar", 30]])]
        : await Promise.all([readWorkbook(field("old-file").files[0]), readWorkbook(field("new-file").files[0])]);
      output = reconcile(...books, sample);
    }
    download.hidden = false;
  } catch (error) {
    status.textContent = error instanceof Error ? error.message : "The workbook could not be processed.";
  } finally {
    controls.forEach(button => { button.disabled = false; });
    toolButtons.forEach(button => { button.disabled = false; });
  }
}

toolButtons.forEach(button => button.addEventListener("click", () => openTool(button)));
if (location.hash === "#reconciliation") {
  openTool(document.querySelector('[data-tool="reconcile"]'));
}
form.addEventListener("submit", event => {
  event.preventDefault();
  void run(false);
});
form.addEventListener("change", clearResult);
document.querySelector("#sample").addEventListener("click", () => void run(true));
download.addEventListener("click", () => {
  if (output) XLSX.writeFile(output, tool === "combine" ? "Combined_Sheet.xlsx" : "Debtor_Reconciliation_Report.xlsx");
});
