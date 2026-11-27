var __defProp = Object.defineProperty;
var __getOwnPropDesc = Object.getOwnPropertyDescriptor;
var __getOwnPropNames = Object.getOwnPropertyNames;
var __hasOwnProp = Object.prototype.hasOwnProperty;
var __export = (target, all) => {
  for (var name in all)
    __defProp(target, name, { get: all[name], enumerable: true });
};
var __copyProps = (to, from, except, desc) => {
  if (from && typeof from === "object" || typeof from === "function") {
    for (let key of __getOwnPropNames(from))
      if (!__hasOwnProp.call(to, key) && key !== except)
        __defProp(to, key, { get: () => from[key], enumerable: !(desc = __getOwnPropDesc(from, key)) || desc.enumerable });
  }
  return to;
};
var __toCommonJS = (mod) => __copyProps(__defProp({}, "__esModule", { value: true }), mod);

// main.ts
var main_exports = {};
__export(main_exports, {
  default: () => SpreadsheetToTablePlugin
});
module.exports = __toCommonJS(main_exports);
var import_obsidian = require("obsidian");

// src/delimited.ts
var DELIMITERS = ["	", ",", ";"];
function parseDelimited(text, delimiter, quotes = true) {
  const rows = [];
  let row = [];
  let cell = "";
  let i = 0;
  const n = text.length;
  const endCell = () => {
    row.push(cell);
    cell = "";
  };
  const endRow = () => {
    endCell();
    rows.push(row);
    row = [];
  };
  while (i < n) {
    const ch = text[i];
    if (quotes && ch === '"' && cell === "") {
      const start = i;
      i++;
      let closed = false;
      while (i < n) {
        if (text[i] === '"') {
          if (text[i + 1] === '"') {
            cell += '"';
            i += 2;
            continue;
          }
          i++;
          closed = true;
          break;
        }
        cell += text[i++];
      }
      if (!closed) {
        return parseDelimited(text, delimiter, false);
      }
      const next = text[i];
      if (i < n && next !== delimiter && next !== "\r" && next !== "\n") {
        cell = text.slice(start, i);
      }
      continue;
    }
    if (ch === delimiter) {
      endCell();
      i++;
    } else if (ch === "\r" || ch === "\n") {
      endRow();
      i += ch === "\r" && text[i + 1] === "\n" ? 2 : 1;
    } else {
      cell += ch;
      i++;
    }
  }
  if (cell !== "" || row.length > 0)
    endRow();
  return rows;
}
function rectangular(rows, min) {
  if (rows.length === 0)
    return false;
  const width3 = rows[0].length;
  return width3 >= min && rows.every((row) => row.length === width3);
}
function trimTrailingEmptyRows(rows) {
  let end = rows.length;
  while (end > 0 && rows[end - 1].every((cell) => cell.trim() === ""))
    end--;
  return rows.slice(0, end);
}
function readRectangular(text, delimiter, minColumns) {
  for (const quotes of [true, false]) {
    const rows = trimTrailingEmptyRows(parseDelimited(text, delimiter, quotes));
    if (rectangular(rows, minColumns))
      return rows;
  }
  return null;
}
function spreadsheetRows(text) {
  if (!text.includes("	"))
    return null;
  const rows = readRectangular(text, "	", 2);
  if (!rows || rows.length < 2)
    return null;
  if (rows.every((row) => row[0].trim() === ""))
    return null;
  return rows;
}
function readAnyDelimited(text) {
  if (text.trim() === "")
    return null;
  for (const delimiter of DELIMITERS) {
    if (!text.includes(delimiter))
      continue;
    const rows2 = readRectangular(text, delimiter, 2);
    if (rows2)
      return { rows: rows2, delimiter };
  }
  const rows = trimTrailingEmptyRows(parseDelimited(text, "	", false).map((row) => [row.join("	")]));
  return rows.length ? { rows, delimiter: null } : null;
}
function toTsv(rows) {
  return rows.map((row) => row.map((cell) => /[\t\r\n"]/.test(cell) ? `"${cell.replace(/"/g, '""')}"` : cell).join("	")).join("\n");
}
function toCsv(rows, delimiter = ",") {
  const needsQuotes = (cell) => cell.includes(delimiter) || /["\r\n]/.test(cell) || cell !== cell.trim();
  return rows.map((row) => row.map((cell) => needsQuotes(cell) ? `"${cell.replace(/"/g, '""')}"` : cell).join(delimiter)).join("\n") + "\n";
}
function readDelimitedFile(text, extension) {
  var _a, _b;
  const body = text.replace(/^\uFEFF/, "");
  if (extension.toLowerCase() === "tsv") {
    const rows = parseDelimited(body, "	");
    return rows.length ? rows : null;
  }
  return (_b = (_a = readAnyDelimited(body)) == null ? void 0 : _a.rows) != null ? _b : null;
}

// src/html.ts
function escapeHtml(text) {
  return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");
}
var ESCAPABLE = /[\\`*_{}[\]()#+\-.!|~=<>$%^&"']/;
function safeHref(url) {
  const target = url.trim().replace(/^<(.*)>$/, "$1");
  if (/^(https?:|mailto:)/i.test(target))
    return target;
  return null;
}
function findClose(text, marker, from) {
  let i = from;
  while (i < text.length) {
    if (text[i] === "\\") {
      i += 2;
      continue;
    }
    if (text[i] === "`") {
      let run = 1;
      while (text[i + run] === "`")
        run++;
      const end = text.indexOf("`".repeat(run), i + run);
      i = end === -1 ? i + run : end + run;
      continue;
    }
    if (text.startsWith(marker, i)) {
      const single = marker.length === 1;
      if (!single || text[i + 1] !== marker && text[i - 1] !== marker) {
        if (i > from && !/\s/.test(text[i - 1]))
          return i;
      }
    }
    i++;
  }
  return -1;
}
function inline(text, html) {
  var _a, _b;
  const tag = (name, inner) => html ? `<${name}>${inner}</${name}>` : inner;
  const esc = (s) => html ? escapeHtml(s) : s;
  let out = "";
  let i = 0;
  while (i < text.length) {
    const rest = text.slice(i);
    const ch = text[i];
    let m;
    if (ch === "\\" && i + 1 < text.length && ESCAPABLE.test(text[i + 1])) {
      out += esc(text[i + 1]);
      i += 2;
      continue;
    }
    if (ch === "`") {
      let run = 1;
      while (text[i + run] === "`")
        run++;
      const end = text.indexOf("`".repeat(run), i + run);
      if (end !== -1 && text[end + run] !== "`") {
        out += tag("code", esc(text.slice(i + run, end).trim()));
        i = end + run;
        continue;
      }
      out += esc("`".repeat(run));
      i += run;
      continue;
    }
    if (m = /^<br\s*\/?>/i.exec(rest)) {
      out += html ? "<br>" : "\n";
      i += m[0].length;
      continue;
    }
    if (m = /^!?\[\[([^\]|]*)(?:\|([^\]]*))?\]\]/.exec(rest)) {
      out += esc(((_a = m[2]) != null ? _a : m[1]).trim());
      i += m[0].length;
      continue;
    }
    if ((ch === "[" || ch === "!" && text[i + 1] === "[") && (m = /^(!?)\[([^\]]*)\]\(((?:[^()\s]|\([^()\s]*\))*)(?:\s+"[^"]*")?\)/.exec(rest))) {
      const label = inline(m[2], html);
      const href = m[1] ? null : safeHref(m[3]);
      out += href && html ? `<a href="${escapeHtml(href)}">${label}</a>` : label;
      i += m[0].length;
      continue;
    }
    let done = false;
    for (const [marker, name] of [["**", "strong"], ["__", "strong"], ["~~", "del"], ["==", "mark"], ["*", "em"], ["_", "em"]]) {
      if (!text.startsWith(marker, i))
        continue;
      const after = text[i + marker.length];
      if (after === void 0 || /\s/.test(after))
        continue;
      if (marker === "_" || marker === "__") {
        if (i > 0 && /[\p{L}\p{N}]/u.test(text[i - 1]))
          continue;
      }
      const close = findClose(text, marker, i + marker.length);
      if (close === -1)
        continue;
      if ((marker === "_" || marker === "__") && /[\p{L}\p{N}]/u.test((_b = text[close + marker.length]) != null ? _b : ""))
        continue;
      out += tag(name, inline(text.slice(i + marker.length, close), html));
      i = close + marker.length;
      done = true;
      break;
    }
    if (done)
      continue;
    out += esc(ch);
    i++;
  }
  return out;
}
function inlineToHtml(markdown) {
  return inline(markdown, true);
}
function inlineToText(markdown) {
  return inline(markdown, false);
}
var ALIGN_STYLE = { none: "", left: "left", center: "center", right: "right" };
function tableToHtml(table) {
  const border = "border:1px solid #999;padding:4px 8px;border-collapse:collapse;vertical-align:top;";
  const cell = (name, text, c) => {
    var _a;
    const align = ALIGN_STYLE[(_a = table.align[c]) != null ? _a : "none"];
    const style = border + (align ? `text-align:${align};` : "");
    return `<${name} style="${style}">${inlineToHtml(text.replace(/\\\|/g, "|"))}</${name}>`;
  };
  const row = (name, cells) => `<tr>${cells.map((text, c) => cell(name, text, c)).join("")}</tr>`;
  return `<table style="border-collapse:collapse;"><thead>${row("th", table.header)}</thead><tbody>${table.body.map((cells) => row("td", cells)).join("")}</tbody></table>`;
}
function tableToPlainRows(table) {
  return [table.header, ...table.body].map((cells) => cells.map((text) => inlineToText(text.replace(/\\\|/g, "|"))));
}

// src/json.ts
function cellText(value) {
  if (value === null || value === void 0)
    return "";
  if (typeof value === "string")
    return value;
  if (typeof value === "number" || typeof value === "boolean")
    return String(value);
  return JSON.stringify(value);
}
function jsonToRows(text) {
  let data;
  try {
    data = JSON.parse(text);
  } catch (e) {
    return null;
  }
  if (!Array.isArray(data) || data.length === 0)
    return null;
  const isObject = (v) => typeof v === "object" && v !== null && !Array.isArray(v);
  if (data.every(Array.isArray)) {
    return data.map((row) => row.map(cellText));
  }
  if (!data.every(isObject))
    return null;
  const keys = [];
  const seen = /* @__PURE__ */ new Set();
  for (const item of data) {
    for (const key of Object.keys(item)) {
      if (!seen.has(key)) {
        seen.add(key);
        keys.push(key);
      }
    }
  }
  if (keys.length === 0)
    return null;
  return [keys, ...data.map((item) => keys.map((key) => Object.prototype.hasOwnProperty.call(item, key) ? cellText(item[key]) : ""))];
}

// src/markdown.ts
var DEFAULT_TABLE_OPTIONS = {
  firstRowIsHeader: true,
  alignNumbers: true,
  padColumns: true,
  defaultAlign: "none"
};
var NUMBER = /^[(]?[-+\u2212]?[$€£¥₹]?\s?(?:\d{1,3}(?:[,.\u00a0\u202f '’]\d{3})+|\d+)(?:[.,]\d+)?(?:[eE][-+]?\d+)?\s?(?:%|[$€£¥₹])?[)]?$/;
function isNumber(cell) {
  return NUMBER.test(cell.trim());
}
function escapeCell(cell) {
  return escapeLoneBackticks(
    cell.trim().replace(/\|/g, "\\|").replace(/\r\n|\r|\n/g, "<br>")
  );
}
function escapeLoneBackticks(cell) {
  let out = "";
  let i = 0;
  while (i < cell.length) {
    if (cell[i] !== "`") {
      out += cell[i++];
      continue;
    }
    let run = 1;
    while (cell[i + run] === "`")
      run++;
    const close = closingRun(cell, i + run, run);
    if (close === -1) {
      out += "\\`".repeat(run);
      i += run;
    } else {
      out += cell.slice(i, close + run);
      i = close + run;
    }
  }
  return out;
}
function closingRun(text, from, run) {
  const runs = /`+/g;
  runs.lastIndex = from;
  for (let m = runs.exec(text); m; m = runs.exec(text))
    if (m[0].length === run)
      return m.index;
  return -1;
}
function width(text) {
  return Array.from(text).length;
}
function toMarkdownTable(input, options = DEFAULT_TABLE_OPTIONS) {
  var _a;
  const columns = Math.max(1, ...input.map((row) => row.length));
  const rows = input.map((row) => {
    const cells = row.map(escapeCell);
    while (cells.length < columns)
      cells.push("");
    return cells;
  });
  const header = options.firstRowIsHeader && rows.length > 0 ? rows[0] : new Array(columns).fill("");
  const body = options.firstRowIsHeader ? rows.slice(1) : rows;
  const align = [];
  for (let c = 0; c < columns; c++) {
    const filled = body.map((row) => row[c]).filter((cell) => cell !== "");
    const numbers = options.alignNumbers && filled.length > 0 && filled.every(isNumber);
    align.push(numbers ? "right" : (_a = options.defaultAlign) != null ? _a : "none");
  }
  const right = align.map((a) => a === "right");
  const widths = [];
  for (let c = 0; c < columns; c++) {
    widths.push(options.padColumns ? Math.max(3, ...[header, ...body].map((row) => width(row[c]))) : 3);
  }
  const line = (cells) => "| " + cells.map((cell, c) => {
    if (!options.padColumns)
      return cell;
    const pad = " ".repeat(Math.max(0, widths[c] - width(cell)));
    return right[c] ? pad + cell : cell + pad;
  }).join(" | ") + " |";
  const dashes = (w, a) => a === "right" ? "-".repeat(w - 1) + ":" : a === "left" ? ":" + "-".repeat(w - 1) : a === "center" ? ":" + "-".repeat(w - 2) + ":" : "-".repeat(w);
  const delimiter = "| " + widths.map((w, c) => dashes(w, align[c])).join(" | ") + " |";
  return [line(header), delimiter, ...body.map(line)].join("\n");
}
var DELIMITER_ROW = /^\s*\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?\s*$/;
function codeSpanCloses(text, from, run) {
  return closingRun(text, from, run) !== -1;
}
function splitRow(line) {
  let text = line.trim();
  if (text.startsWith("|"))
    text = text.slice(1);
  const cells = [];
  let cell = "";
  let code = 0;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === "\\" && (text[i + 1] === "|" || text[i + 1] === "`" && code === 0)) {
      cell += ch + text[i + 1];
      i++;
    } else if (ch === "`") {
      let run = 1;
      while (text[i + run] === "`")
        run++;
      if (code === 0)
        code = codeSpanCloses(text, i + run, run) ? run : 0;
      else if (run === code)
        code = 0;
      cell += "`".repeat(run);
      i += run - 1;
    } else if (ch === "|" && code === 0) {
      cells.push(cell);
      cell = "";
    } else {
      cell += ch;
    }
  }
  if (cell.trim() !== "" || !/\|\s*$/.test(text))
    cells.push(cell);
  return cells;
}
function unescapeCell(cell) {
  return unescapeBackticks(
    cell.trim().replace(/\\\|/g, "|").replace(/<br\s*\/?>/gi, "\n")
  );
}
function unescapeBackticks(cell) {
  let out = "";
  let i = 0;
  while (i < cell.length) {
    if (cell[i] === "\\" && cell[i + 1] === "`") {
      out += "`";
      i += 2;
    } else if (cell[i] === "`") {
      let run = 1;
      while (cell[i + run] === "`")
        run++;
      const close = closingRun(cell, i + run, run);
      const end = close === -1 ? i + run : close + run;
      out += cell.slice(i, end);
      i = end;
    } else {
      out += cell[i++];
    }
  }
  return out;
}
function findTable(lines, at) {
  const isRow = (i) => i >= 0 && i < lines.length && lines[i].trim() !== "" && lines[i].includes("|");
  if (!isRow(at))
    return null;
  let start = at;
  while (isRow(start - 1))
    start--;
  let end = at;
  while (isRow(end + 1))
    end++;
  for (let h = start; h < end; h++) {
    if (DELIMITER_ROW.test(lines[h + 1]) && splitRow(lines[h]).length > 0) {
      if (at < h)
        return null;
      return { start: h, end };
    }
  }
  return null;
}
function tableRows(lines) {
  return lines.filter((_, i) => i !== 1).map((line) => splitRow(line).map(unescapeCell));
}
function inCodeOrFrontmatter(before) {
  const lines = before.split("\n");
  if (lines.length > 1 && /^---\s*$/.test(lines[0])) {
    const closed = lines.slice(1, -1).some((line) => /^(---|\.\.\.)\s*$/.test(line));
    if (!closed)
      return true;
  }
  let fence = null;
  const depth = (line) => {
    var _a, _b;
    return ((_b = (_a = /^(?:[ \t]*>[ \t]?)*/.exec(line)) == null ? void 0 : _a[0]) != null ? _b : "").split(">").length - 1;
  };
  for (const line of lines.slice(0, -1)) {
    if (fence && depth(line) < fence.depth)
      fence = null;
    const m = /^(?:[ \t]*>[ \t]?)*[ \t]*(?:(?:[-*+]|\d{1,9}[.)])[ \t]+)?(`{3,}|~{3,})/.exec(line);
    if (!m)
      continue;
    const char = m[1][0];
    if (!fence) {
      if (char === "`" && line.slice(m[0].length).includes("`"))
        continue;
      fence = { char, length: m[1].length, depth: depth(line) };
    } else if (char === fence.char && m[1].length >= fence.length && line.slice(m[0].length).trim() === "" && depth(line) === fence.depth) {
      fence = null;
    }
  }
  if (fence && depth(lines[lines.length - 1]) < fence.depth)
    return false;
  return fence !== null;
}
var CONTAINER = /^((?:[ \t]*>[ \t]?)*)([ \t]*)((?:[-*+]|\d{1,9}[.)])(?:[ \t]+|$))?/;
function containerOf(line) {
  var _a;
  const m = CONTAINER.exec(line);
  const marker = (_a = m[3]) != null ? _a : "";
  return { lead: m[0].length, prefix: m[1] + m[2] + " ".repeat(marker.length), listItem: marker !== "" };
}
function unquote(line) {
  return line.replace(/^(?:[ \t]*>[ \t]?)+/, "");
}
function isBlank(line) {
  if (line === null)
    return true;
  return line.replace(/^(?:[ \t]*>)*/, "").trim() === "";
}
function placeBlock(table, before, after, lineAbove, lineBelow) {
  const { lead: markers, prefix, listItem } = containerOf(before);
  const blank = prefix.replace(/[ \t]+$/, "");
  const newLine = "\n" + prefix;
  const text = before.slice(markers);
  let lead = "";
  if (text.trim() !== "")
    lead = "\n" + blank + newLine;
  else if (!listItem && !isBlank(lineAbove))
    lead = newLine;
  let tail = "";
  if (after.trim() !== "")
    tail = "\n" + blank + newLine;
  else if (!isBlank(lineBelow))
    tail = "\n" + blank;
  return lead + table.split("\n").join(newLine) + tail;
}

// src/locales/de.ts
var de = {
  // Commands
  "command.pasteAsTable": "Als Tabelle einf\xFCgen",
  "command.convertSelection": "Auswahl in Tabelle umwandeln",
  "command.copyForSpreadsheet": "Tabelle f\xFCr eine Tabellenkalkulation kopieren",
  "command.insertCsvFile": "CSV-Datei als Tabelle einf\xFCgen",
  "command.copyAsCsv": "Tabelle als CSV kopieren",
  "command.saveAsCsv": "Tabelle als CSV-Datei speichern",
  "command.sortAscending": "Tabelle nach dieser Spalte aufsteigend sortieren",
  "command.sortDescending": "Tabelle nach dieser Spalte absteigend sortieren",
  "command.transpose": "Tabelle transponieren (Zeilen und Spalten tauschen)",
  "command.copyAsRichText": "Tabelle als formatierten Text kopieren",
  "command.convertJson": "JSON-Array in Tabelle umwandeln",
  "command.tableTools": "Tabellenwerkzeuge",
  // Table actions
  "action.insertRowAbove": "Zeile oberhalb einf\xFCgen",
  "action.insertRowBelow": "Zeile unterhalb einf\xFCgen",
  "action.deleteRow": "Zeile l\xF6schen",
  "action.moveRowUp": "Zeile nach oben verschieben",
  "action.moveRowDown": "Zeile nach unten verschieben",
  "action.insertColumnLeft": "Spalte links einf\xFCgen",
  "action.insertColumnRight": "Spalte rechts einf\xFCgen",
  "action.deleteColumn": "Spalte l\xF6schen",
  "action.moveColumnLeft": "Spalte nach links verschieben",
  "action.moveColumnRight": "Spalte nach rechts verschieben",
  "action.alignLeft": "Spalte linksb\xFCndig ausrichten",
  "action.alignCenter": "Spalte zentrieren",
  "action.alignRight": "Spalte rechtsb\xFCndig ausrichten",
  "action.alignNone": "Spaltenausrichtung entfernen",
  "menu.insertRowBelow": "Tabelle: Zeile unterhalb einf\xFCgen",
  "menu.deleteRow": "Tabelle: Zeile l\xF6schen",
  "menu.insertColumnRight": "Tabelle: Spalte rechts einf\xFCgen",
  "menu.deleteColumn": "Tabelle: Spalte l\xF6schen",
  "menu.moreTools": "Tabelle: weitere Werkzeuge\u2026",
  // Counts
  "count.rows.one": "1 Zeile",
  "count.rows.other": "{count} Zeilen",
  "count.columns.one": "1 Spalte",
  "count.columns.other": "{count} Spalten",
  // Notices
  "notice.noDelimitedFiles": "In diesem Vault gibt es keine .csv- oder .tsv-Dateien.",
  "notice.cannotPlaceTable": "Hier kann keine Tabelle stehen: Der Cursor befindet sich in Code, in den Eigenschaften oder in einer anderen Tabelle.",
  "notice.clipboardEmpty": "Die Zwischenablage enth\xE4lt keinen Text, aus dem sich eine Tabelle machen l\xE4sst.",
  "notice.pastedEmpty": "Der eingef\xFCgte Text enth\xE4lt keinen Text, aus dem sich eine Tabelle machen l\xE4sst.",
  "notice.selectionEmpty": "Die Auswahl enth\xE4lt keinen Text, aus dem sich eine Tabelle machen l\xE4sst.",
  "notice.fileEmpty": "{file} enth\xE4lt keine Zeilen, aus denen sich eine Tabelle machen l\xE4sst.",
  "notice.inserted": "{file} eingef\xFCgt: {rows}.",
  "notice.saved": "Gespeichert in {path}: {rows}.",
  "notice.copied": "Kopiert: {rows} mit {columns}. {hint}",
  "notice.copiedRich": "Als Tabelle kopiert: {rows}. In Docs, Word oder eine E-Mail einf\xFCgbar.",
  "notice.sorted": "Sortiert: {rows}.",
  "notice.transposed": "Transponiert: {rows}.",
  "notice.alreadyInOrder": "Die Tabelle hat bereits diese Reihenfolge.",
  "hint.spreadsheet": "In jede Tabellenkalkulation einf\xFCgbar.",
  "hint.csv": "\xDCberall einf\xFCgbar, wo CSV akzeptiert wird.",
  "hint.richFallback": "Formatierter Text ist hier nicht verf\xFCgbar, daher wurde als einfacher Text kopiert.",
  // Why a table action cannot run
  "error.rowAboveHeader": "\xDCber der Kopfzeile kann keine Zeile stehen.",
  "error.deleteHeader": "Die Kopfzeile kann nicht gel\xF6scht werden.",
  "error.deleteLastRow": "Die letzte Zeile einer Tabelle kann nicht gel\xF6scht werden.",
  "error.moveHeader": "Die Kopfzeile kann nicht verschoben werden.",
  "error.rowAlreadyFirst": "Die Zeile ist bereits die erste unter der Kopfzeile.",
  "error.rowAlreadyLast": "Die Zeile ist bereits die letzte.",
  "error.deleteLastColumn": "Die letzte Spalte einer Tabelle kann nicht gel\xF6scht werden.",
  "error.columnAlreadyFirst": "Die Spalte ist bereits die erste.",
  "error.columnAlreadyLast": "Die Spalte ist bereits die letzte.",
  "error.noAlignment": "Die Spalte hat bereits keine Ausrichtung.",
  "error.alreadyAligned.left": "Die Spalte ist bereits linksb\xFCndig.",
  "error.alreadyAligned.center": "Die Spalte ist bereits zentriert.",
  "error.alreadyAligned.right": "Die Spalte ist bereits rechtsb\xFCndig.",
  // Modals and pickers
  "modal.paste.intro": "F\xFCge deine Zellen in das Feld unten ein. Auf einem Smartphone oder Tablet halte das Feld gedr\xFCckt und w\xE4hle Einf\xFCgen.",
  "modal.paste.submit": "Tabelle erstellen",
  "modal.copy.intro": "In die Zwischenablage konnte nicht geschrieben werden. Die Tabelle ist unten ausgew\xE4hlt: Kopiere sie und f\xFCge sie in eine beliebige Tabellenkalkulation ein.",
  "modal.pickFile": "CSV- oder TSV-Datei zum Einf\xFCgen als Tabelle w\xE4hlen",
  "modal.pickAction": "Tabellenaktion w\xE4hlen",
  // Settings
  "setting.convertOnPaste.name": "Beim Einf\xFCgen umwandeln",
  "setting.convertOnPaste.desc": "Wandelt aus einer Tabellenkalkulation kopierte Zellen beim normalen Einf\xFCgen in eine Tabelle um. Ist dies aus, nutze stattdessen den Befehl \u201EAls Tabelle einf\xFCgen\u201C.",
  "setting.firstRowIsHeader.name": "Erste Zeile ist die Kopfzeile",
  "setting.firstRowIsHeader.desc": "Verwendet die erste kopierte Zeile als Kopfzeile der Tabelle. Ist dies aus, bleibt die Kopfzeile leer.",
  "setting.alignNumbers.name": "Zahlen rechtsb\xFCndig ausrichten",
  "setting.alignNumbers.desc": "Richtet eine Spalte rechtsb\xFCndig aus, wenn jede Zelle darin unterhalb der Kopfzeile eine Zahl ist.",
  "setting.padColumns.name": "Spalten ausrichten",
  "setting.padColumns.desc": "F\xFCllt die Zellen mit Leerzeichen auf, damit die Spalten im Editor untereinanderstehen. Ist dies aus, sind Tabellen kompakt.",
  "setting.defaultAlign.name": "Standardausrichtung der Spalten",
  "setting.defaultAlign.desc": "Ausrichtung der Spalten, die keine Zahlen sind, wenn Text in eine Tabelle umgewandelt wird. Zahlenspalten bleiben rechtsb\xFCndig, solange diese Einstellung aktiv ist.",
  "option.alignNone": "Keine",
  "option.alignLeft": "Links",
  "option.alignCenter": "Zentriert",
  "option.alignRight": "Rechts"
};
var de_default = de;

// src/locales/en.ts
var en = {
  // Commands
  "command.pasteAsTable": "Paste as table",
  "command.convertSelection": "Convert selection to table",
  "command.copyForSpreadsheet": "Copy table for a spreadsheet",
  "command.insertCsvFile": "Insert CSV file as table",
  "command.copyAsCsv": "Copy table as CSV",
  "command.saveAsCsv": "Save table as CSV file",
  "command.sortAscending": "Sort table by this column, ascending",
  "command.sortDescending": "Sort table by this column, descending",
  "command.transpose": "Transpose table (swap rows and columns)",
  "command.copyAsRichText": "Copy table as rich text",
  "command.convertJson": "Convert JSON array to table",
  "command.tableTools": "Table tools",
  // Table actions: the command, and the shorter title in the context menu
  "action.insertRowAbove": "Insert row above",
  "action.insertRowBelow": "Insert row below",
  "action.deleteRow": "Delete row",
  "action.moveRowUp": "Move row up",
  "action.moveRowDown": "Move row down",
  "action.insertColumnLeft": "Insert column left",
  "action.insertColumnRight": "Insert column right",
  "action.deleteColumn": "Delete column",
  "action.moveColumnLeft": "Move column left",
  "action.moveColumnRight": "Move column right",
  "action.alignLeft": "Align column left",
  "action.alignCenter": "Align column center",
  "action.alignRight": "Align column right",
  "action.alignNone": "Clear column alignment",
  "menu.insertRowBelow": "Table: insert row below",
  "menu.deleteRow": "Table: delete row",
  "menu.insertColumnRight": "Table: insert column right",
  "menu.deleteColumn": "Table: delete column",
  "menu.moreTools": "Table: more tools...",
  // Counts, used inside the notices below
  "count.rows.one": "1 row",
  "count.rows.other": "{count} rows",
  "count.columns.one": "1 column",
  "count.columns.other": "{count} columns",
  // Notices
  "notice.noDelimitedFiles": "There are no .csv or .tsv files in this vault.",
  "notice.cannotPlaceTable": "A table cannot go here: the caret is in code, the properties or another table.",
  "notice.clipboardEmpty": "The clipboard has no text to make a table from.",
  "notice.pastedEmpty": "The pasted text has no text to make a table from.",
  "notice.selectionEmpty": "The selection has no text to make a table from.",
  "notice.fileEmpty": "{file} has no rows to make a table from.",
  "notice.inserted": "Inserted {file}: {rows}.",
  "notice.saved": "Saved {rows} to {path}.",
  "notice.copied": "Copied {rows} of {columns}. {hint}",
  "notice.copiedRich": "Copied {rows} as a table. Paste it into Docs, Word or an email.",
  "notice.sorted": "Sorted {rows}.",
  "notice.transposed": "Transposed {rows}.",
  "notice.alreadyInOrder": "The table is already in that order.",
  "hint.spreadsheet": "Paste into any spreadsheet.",
  "hint.csv": "Paste it wherever CSV is accepted.",
  "hint.richFallback": "Rich text is not available here, so it was copied as plain text.",
  // Why a table action cannot run
  "error.rowAboveHeader": "A row cannot go above the header.",
  "error.deleteHeader": "The header row cannot be deleted.",
  "error.deleteLastRow": "The last row of a table cannot be deleted.",
  "error.moveHeader": "The header row cannot be moved.",
  "error.rowAlreadyFirst": "The row is already the first one below the header.",
  "error.rowAlreadyLast": "The row is already the last one.",
  "error.deleteLastColumn": "The last column of a table cannot be deleted.",
  "error.columnAlreadyFirst": "The column is already the first one.",
  "error.columnAlreadyLast": "The column is already the last one.",
  "error.noAlignment": "The column has no alignment already.",
  "error.alreadyAligned.left": "The column is already aligned left.",
  "error.alreadyAligned.center": "The column is already aligned center.",
  "error.alreadyAligned.right": "The column is already aligned right.",
  // Modals and pickers
  "modal.paste.intro": "Paste your cells into the box below. On a phone or tablet, press and hold in the box, then choose Paste.",
  "modal.paste.submit": "Make table",
  "modal.copy.intro": "The clipboard could not be written to. The table is selected below: copy it, then paste it into any spreadsheet.",
  "modal.pickFile": "Choose a CSV or TSV file to insert as a table",
  "modal.pickAction": "Choose a table action",
  // Settings
  "setting.convertOnPaste.name": "Convert on paste",
  "setting.convertOnPaste.desc": 'Turn cells copied from a spreadsheet into a table when you paste them normally. When this is off, use the "Paste as table" command instead.',
  "setting.firstRowIsHeader.name": "First row is the header",
  "setting.firstRowIsHeader.desc": "Use the first copied row as the table header. When this is off, the header row is left empty.",
  "setting.alignNumbers.name": "Right-align numbers",
  "setting.alignNumbers.desc": "Right-align a column when every cell in it below the header is a number.",
  "setting.padColumns.name": "Line up columns",
  "setting.padColumns.desc": "Pad the cells with spaces so the columns line up in the editor. When this is off, tables are compact.",
  "setting.defaultAlign.name": "Default column alignment",
  "setting.defaultAlign.desc": "Alignment of columns that are not numbers when text is converted to a table. Number columns stay right-aligned when that setting is on.",
  "option.alignNone": "None",
  "option.alignLeft": "Left",
  "option.alignCenter": "Center",
  "option.alignRight": "Right"
};
var en_default = en;

// src/locales/es.ts
var es = {
  // Commands
  "command.pasteAsTable": "Pegar como tabla",
  "command.convertSelection": "Convertir la selecci\xF3n en tabla",
  "command.copyForSpreadsheet": "Copiar la tabla para una hoja de c\xE1lculo",
  "command.insertCsvFile": "Insertar un archivo CSV como tabla",
  "command.copyAsCsv": "Copiar la tabla como CSV",
  "command.saveAsCsv": "Guardar la tabla como archivo CSV",
  "command.sortAscending": "Ordenar la tabla por esta columna, de forma ascendente",
  "command.sortDescending": "Ordenar la tabla por esta columna, de forma descendente",
  "command.transpose": "Transponer la tabla (intercambiar filas y columnas)",
  "command.copyAsRichText": "Copiar la tabla como texto enriquecido",
  "command.convertJson": "Convertir una matriz JSON en tabla",
  "command.tableTools": "Herramientas de tabla",
  // Table actions
  "action.insertRowAbove": "Insertar fila arriba",
  "action.insertRowBelow": "Insertar fila abajo",
  "action.deleteRow": "Eliminar fila",
  "action.moveRowUp": "Mover fila hacia arriba",
  "action.moveRowDown": "Mover fila hacia abajo",
  "action.insertColumnLeft": "Insertar columna a la izquierda",
  "action.insertColumnRight": "Insertar columna a la derecha",
  "action.deleteColumn": "Eliminar columna",
  "action.moveColumnLeft": "Mover columna a la izquierda",
  "action.moveColumnRight": "Mover columna a la derecha",
  "action.alignLeft": "Alinear columna a la izquierda",
  "action.alignCenter": "Centrar columna",
  "action.alignRight": "Alinear columna a la derecha",
  "action.alignNone": "Quitar la alineaci\xF3n de la columna",
  "menu.insertRowBelow": "Tabla: insertar fila abajo",
  "menu.deleteRow": "Tabla: eliminar fila",
  "menu.insertColumnRight": "Tabla: insertar columna a la derecha",
  "menu.deleteColumn": "Tabla: eliminar columna",
  "menu.moreTools": "Tabla: m\xE1s herramientas\u2026",
  // Counts
  "count.rows.one": "1 fila",
  "count.rows.other": "{count} filas",
  "count.columns.one": "1 columna",
  "count.columns.other": "{count} columnas",
  // Notices
  "notice.noDelimitedFiles": "No hay archivos .csv ni .tsv en esta b\xF3veda.",
  "notice.cannotPlaceTable": "Aqu\xED no se puede poner una tabla: el cursor est\xE1 en c\xF3digo, en las propiedades o en otra tabla.",
  "notice.clipboardEmpty": "El portapapeles no tiene texto con el que hacer una tabla.",
  "notice.pastedEmpty": "El texto pegado no tiene texto con el que hacer una tabla.",
  "notice.selectionEmpty": "La selecci\xF3n no tiene texto con el que hacer una tabla.",
  "notice.fileEmpty": "{file} no tiene filas con las que hacer una tabla.",
  "notice.inserted": "Insertado {file}: {rows}.",
  "notice.saved": "Guardado en {path}: {rows}.",
  "notice.copied": "Copiado: {rows} de {columns}. {hint}",
  "notice.copiedRich": "Copiado como tabla: {rows}. P\xE9gala en Docs, Word o un correo electr\xF3nico.",
  "notice.sorted": "Ordenado: {rows}.",
  "notice.transposed": "Transpuesto: {rows}.",
  "notice.alreadyInOrder": "La tabla ya est\xE1 en ese orden.",
  "hint.spreadsheet": "P\xE9gala en cualquier hoja de c\xE1lculo.",
  "hint.csv": "P\xE9gala donde se acepte CSV.",
  "hint.richFallback": "El texto enriquecido no est\xE1 disponible aqu\xED, as\xED que se copi\xF3 como texto sin formato.",
  // Why a table action cannot run
  "error.rowAboveHeader": "No se puede poner una fila por encima del encabezado.",
  "error.deleteHeader": "No se puede eliminar la fila del encabezado.",
  "error.deleteLastRow": "No se puede eliminar la \xFAltima fila de una tabla.",
  "error.moveHeader": "No se puede mover la fila del encabezado.",
  "error.rowAlreadyFirst": "La fila ya es la primera debajo del encabezado.",
  "error.rowAlreadyLast": "La fila ya es la \xFAltima.",
  "error.deleteLastColumn": "No se puede eliminar la \xFAltima columna de una tabla.",
  "error.columnAlreadyFirst": "La columna ya es la primera.",
  "error.columnAlreadyLast": "La columna ya es la \xFAltima.",
  "error.noAlignment": "La columna ya no tiene alineaci\xF3n.",
  "error.alreadyAligned.left": "La columna ya est\xE1 alineada a la izquierda.",
  "error.alreadyAligned.center": "La columna ya est\xE1 centrada.",
  "error.alreadyAligned.right": "La columna ya est\xE1 alineada a la derecha.",
  // Modals and pickers
  "modal.paste.intro": "Pega tus celdas en el cuadro de abajo. En un tel\xE9fono o una tableta, mant\xE9n pulsado el cuadro y elige Pegar.",
  "modal.paste.submit": "Crear tabla",
  "modal.copy.intro": "No se pudo escribir en el portapapeles. La tabla est\xE1 seleccionada abajo: c\xF3piala y p\xE9gala en cualquier hoja de c\xE1lculo.",
  "modal.pickFile": "Elige un archivo CSV o TSV para insertarlo como tabla",
  "modal.pickAction": "Elige una acci\xF3n de tabla",
  // Settings
  "setting.convertOnPaste.name": "Convertir al pegar",
  "setting.convertOnPaste.desc": 'Convierte en tabla las celdas copiadas de una hoja de c\xE1lculo cuando las pegas de forma normal. Si est\xE1 desactivado, usa el comando "Pegar como tabla".',
  "setting.firstRowIsHeader.name": "La primera fila es el encabezado",
  "setting.firstRowIsHeader.desc": "Usa la primera fila copiada como encabezado de la tabla. Si est\xE1 desactivado, la fila del encabezado queda vac\xEDa.",
  "setting.alignNumbers.name": "Alinear los n\xFAmeros a la derecha",
  "setting.alignNumbers.desc": "Alinea a la derecha una columna cuando todas sus celdas por debajo del encabezado son n\xFAmeros.",
  "setting.padColumns.name": "Alinear las columnas",
  "setting.padColumns.desc": "Rellena las celdas con espacios para que las columnas queden alineadas en el editor. Si est\xE1 desactivado, las tablas son compactas.",
  "setting.defaultAlign.name": "Alineaci\xF3n de columna predeterminada",
  "setting.defaultAlign.desc": "Alineaci\xF3n de las columnas que no son num\xE9ricas cuando se convierte texto en una tabla. Las columnas de n\xFAmeros siguen alineadas a la derecha si ese ajuste est\xE1 activado.",
  "option.alignNone": "Ninguna",
  "option.alignLeft": "Izquierda",
  "option.alignCenter": "Centro",
  "option.alignRight": "Derecha"
};
var es_default = es;

// src/locales/fr.ts
var fr = {
  // Commands
  "command.pasteAsTable": "Coller en tableau",
  "command.convertSelection": "Convertir la s\xE9lection en tableau",
  "command.copyForSpreadsheet": "Copier le tableau pour un tableur",
  "command.insertCsvFile": "Ins\xE9rer un fichier CSV en tableau",
  "command.copyAsCsv": "Copier le tableau en CSV",
  "command.saveAsCsv": "Enregistrer le tableau en fichier CSV",
  "command.sortAscending": "Trier le tableau selon cette colonne, par ordre croissant",
  "command.sortDescending": "Trier le tableau selon cette colonne, par ordre d\xE9croissant",
  "command.transpose": "Transposer le tableau (\xE9changer lignes et colonnes)",
  "command.copyAsRichText": "Copier le tableau en texte enrichi",
  "command.convertJson": "Convertir un tableau JSON en tableau",
  "command.tableTools": "Outils de tableau",
  // Table actions
  "action.insertRowAbove": "Ins\xE9rer une ligne au-dessus",
  "action.insertRowBelow": "Ins\xE9rer une ligne en dessous",
  "action.deleteRow": "Supprimer la ligne",
  "action.moveRowUp": "D\xE9placer la ligne vers le haut",
  "action.moveRowDown": "D\xE9placer la ligne vers le bas",
  "action.insertColumnLeft": "Ins\xE9rer une colonne \xE0 gauche",
  "action.insertColumnRight": "Ins\xE9rer une colonne \xE0 droite",
  "action.deleteColumn": "Supprimer la colonne",
  "action.moveColumnLeft": "D\xE9placer la colonne vers la gauche",
  "action.moveColumnRight": "D\xE9placer la colonne vers la droite",
  "action.alignLeft": "Aligner la colonne \xE0 gauche",
  "action.alignCenter": "Centrer la colonne",
  "action.alignRight": "Aligner la colonne \xE0 droite",
  "action.alignNone": "Supprimer l\u2019alignement de la colonne",
  "menu.insertRowBelow": "Tableau : ins\xE9rer une ligne en dessous",
  "menu.deleteRow": "Tableau : supprimer la ligne",
  "menu.insertColumnRight": "Tableau : ins\xE9rer une colonne \xE0 droite",
  "menu.deleteColumn": "Tableau : supprimer la colonne",
  "menu.moreTools": "Tableau : plus d\u2019outils\u2026",
  // Counts
  "count.rows.one": "1 ligne",
  "count.rows.other": "{count} lignes",
  "count.columns.one": "1 colonne",
  "count.columns.other": "{count} colonnes",
  // Notices
  "notice.noDelimitedFiles": "Il n\u2019y a aucun fichier .csv ou .tsv dans ce coffre.",
  "notice.cannotPlaceTable": "Un tableau ne peut pas aller ici : le curseur est dans du code, dans les propri\xE9t\xE9s ou dans un autre tableau.",
  "notice.clipboardEmpty": "Le presse-papiers ne contient aucun texte dont on puisse faire un tableau.",
  "notice.pastedEmpty": "Le texte coll\xE9 ne contient aucun texte dont on puisse faire un tableau.",
  "notice.selectionEmpty": "La s\xE9lection ne contient aucun texte dont on puisse faire un tableau.",
  "notice.fileEmpty": "{file} ne contient aucune ligne dont on puisse faire un tableau.",
  "notice.inserted": "{file} ins\xE9r\xE9 : {rows}.",
  "notice.saved": "Enregistr\xE9 dans {path} : {rows}.",
  "notice.copied": "Copi\xE9 : {rows} sur {columns}. {hint}",
  "notice.copiedRich": "Copi\xE9 en tableau : {rows}. Collez-le dans Docs, Word ou un e-mail.",
  "notice.sorted": "Tri\xE9 : {rows}.",
  "notice.transposed": "Transpos\xE9 : {rows}.",
  "notice.alreadyInOrder": "Le tableau est d\xE9j\xE0 dans cet ordre.",
  "hint.spreadsheet": "Collez-le dans n\u2019importe quel tableur.",
  "hint.csv": "Collez-le l\xE0 o\xF9 le CSV est accept\xE9.",
  "hint.richFallback": "Le texte enrichi n\u2019est pas disponible ici ; il a donc \xE9t\xE9 copi\xE9 en texte brut.",
  // Why a table action cannot run
  "error.rowAboveHeader": "Une ligne ne peut pas aller au-dessus de l\u2019en-t\xEAte.",
  "error.deleteHeader": "La ligne d\u2019en-t\xEAte ne peut pas \xEAtre supprim\xE9e.",
  "error.deleteLastRow": "La derni\xE8re ligne d\u2019un tableau ne peut pas \xEAtre supprim\xE9e.",
  "error.moveHeader": "La ligne d\u2019en-t\xEAte ne peut pas \xEAtre d\xE9plac\xE9e.",
  "error.rowAlreadyFirst": "La ligne est d\xE9j\xE0 la premi\xE8re sous l\u2019en-t\xEAte.",
  "error.rowAlreadyLast": "La ligne est d\xE9j\xE0 la derni\xE8re.",
  "error.deleteLastColumn": "La derni\xE8re colonne d\u2019un tableau ne peut pas \xEAtre supprim\xE9e.",
  "error.columnAlreadyFirst": "La colonne est d\xE9j\xE0 la premi\xE8re.",
  "error.columnAlreadyLast": "La colonne est d\xE9j\xE0 la derni\xE8re.",
  "error.noAlignment": "La colonne n\u2019a d\xE9j\xE0 aucun alignement.",
  "error.alreadyAligned.left": "La colonne est d\xE9j\xE0 align\xE9e \xE0 gauche.",
  "error.alreadyAligned.center": "La colonne est d\xE9j\xE0 centr\xE9e.",
  "error.alreadyAligned.right": "La colonne est d\xE9j\xE0 align\xE9e \xE0 droite.",
  // Modals and pickers
  "modal.paste.intro": "Collez vos cellules dans la zone ci-dessous. Sur un t\xE9l\xE9phone ou une tablette, appuyez longuement dans la zone, puis choisissez Coller.",
  "modal.paste.submit": "Cr\xE9er le tableau",
  "modal.copy.intro": "Impossible d\u2019\xE9crire dans le presse-papiers. Le tableau est s\xE9lectionn\xE9 ci-dessous : copiez-le, puis collez-le dans n\u2019importe quel tableur.",
  "modal.pickFile": "Choisir un fichier CSV ou TSV \xE0 ins\xE9rer en tableau",
  "modal.pickAction": "Choisir une action sur le tableau",
  // Settings
  "setting.convertOnPaste.name": "Convertir au collage",
  "setting.convertOnPaste.desc": "Transforme en tableau les cellules copi\xE9es depuis un tableur quand vous les collez normalement. Si cette option est d\xE9sactiv\xE9e, utilisez la commande \xAB Coller en tableau \xBB.",
  "setting.firstRowIsHeader.name": "La premi\xE8re ligne est l\u2019en-t\xEAte",
  "setting.firstRowIsHeader.desc": "Utilise la premi\xE8re ligne copi\xE9e comme en-t\xEAte du tableau. Si cette option est d\xE9sactiv\xE9e, la ligne d\u2019en-t\xEAte reste vide.",
  "setting.alignNumbers.name": "Aligner les nombres \xE0 droite",
  "setting.alignNumbers.desc": "Aligne une colonne \xE0 droite lorsque chacune de ses cellules sous l\u2019en-t\xEAte est un nombre.",
  "setting.padColumns.name": "Aligner les colonnes",
  "setting.padColumns.desc": "Compl\xE8te les cellules avec des espaces pour que les colonnes soient align\xE9es dans l\u2019\xE9diteur. Si cette option est d\xE9sactiv\xE9e, les tableaux sont compacts.",
  "setting.defaultAlign.name": "Alignement par d\xE9faut des colonnes",
  "setting.defaultAlign.desc": "Alignement des colonnes qui ne sont pas des nombres lorsque du texte est converti en tableau. Les colonnes de nombres restent align\xE9es \xE0 droite lorsque ce r\xE9glage est activ\xE9.",
  "option.alignNone": "Aucun",
  "option.alignLeft": "Gauche",
  "option.alignCenter": "Centre",
  "option.alignRight": "Droite"
};
var fr_default = fr;

// src/locales/ja.ts
var ja = {
  // Commands
  "command.pasteAsTable": "\u30C6\u30FC\u30D6\u30EB\u3068\u3057\u3066\u8CBC\u308A\u4ED8\u3051",
  "command.convertSelection": "\u9078\u629E\u7BC4\u56F2\u3092\u30C6\u30FC\u30D6\u30EB\u306B\u5909\u63DB",
  "command.copyForSpreadsheet": "\u30B9\u30D7\u30EC\u30C3\u30C9\u30B7\u30FC\u30C8\u7528\u306B\u30C6\u30FC\u30D6\u30EB\u3092\u30B3\u30D4\u30FC",
  "command.insertCsvFile": "CSV \u30D5\u30A1\u30A4\u30EB\u3092\u30C6\u30FC\u30D6\u30EB\u3068\u3057\u3066\u633F\u5165",
  "command.copyAsCsv": "\u30C6\u30FC\u30D6\u30EB\u3092 CSV \u3068\u3057\u3066\u30B3\u30D4\u30FC",
  "command.saveAsCsv": "\u30C6\u30FC\u30D6\u30EB\u3092 CSV \u30D5\u30A1\u30A4\u30EB\u3068\u3057\u3066\u4FDD\u5B58",
  "command.sortAscending": "\u3053\u306E\u5217\u3067\u30C6\u30FC\u30D6\u30EB\u3092\u6607\u9806\u306B\u4E26\u3079\u66FF\u3048",
  "command.sortDescending": "\u3053\u306E\u5217\u3067\u30C6\u30FC\u30D6\u30EB\u3092\u964D\u9806\u306B\u4E26\u3079\u66FF\u3048",
  "command.transpose": "\u30C6\u30FC\u30D6\u30EB\u3092\u8EE2\u7F6E\uFF08\u884C\u3068\u5217\u3092\u5165\u308C\u66FF\u3048\uFF09",
  "command.copyAsRichText": "\u30C6\u30FC\u30D6\u30EB\u3092\u30EA\u30C3\u30C1\u30C6\u30AD\u30B9\u30C8\u3068\u3057\u3066\u30B3\u30D4\u30FC",
  "command.convertJson": "JSON \u914D\u5217\u3092\u30C6\u30FC\u30D6\u30EB\u306B\u5909\u63DB",
  "command.tableTools": "\u30C6\u30FC\u30D6\u30EB\u30C4\u30FC\u30EB",
  // Table actions
  "action.insertRowAbove": "\u884C\u3092\u4E0A\u306B\u633F\u5165",
  "action.insertRowBelow": "\u884C\u3092\u4E0B\u306B\u633F\u5165",
  "action.deleteRow": "\u884C\u3092\u524A\u9664",
  "action.moveRowUp": "\u884C\u3092\u4E0A\u3078\u79FB\u52D5",
  "action.moveRowDown": "\u884C\u3092\u4E0B\u3078\u79FB\u52D5",
  "action.insertColumnLeft": "\u5217\u3092\u5DE6\u306B\u633F\u5165",
  "action.insertColumnRight": "\u5217\u3092\u53F3\u306B\u633F\u5165",
  "action.deleteColumn": "\u5217\u3092\u524A\u9664",
  "action.moveColumnLeft": "\u5217\u3092\u5DE6\u3078\u79FB\u52D5",
  "action.moveColumnRight": "\u5217\u3092\u53F3\u3078\u79FB\u52D5",
  "action.alignLeft": "\u5217\u3092\u5DE6\u63C3\u3048",
  "action.alignCenter": "\u5217\u3092\u4E2D\u592E\u63C3\u3048",
  "action.alignRight": "\u5217\u3092\u53F3\u63C3\u3048",
  "action.alignNone": "\u5217\u306E\u914D\u7F6E\u3092\u30AF\u30EA\u30A2",
  "menu.insertRowBelow": "\u30C6\u30FC\u30D6\u30EB: \u884C\u3092\u4E0B\u306B\u633F\u5165",
  "menu.deleteRow": "\u30C6\u30FC\u30D6\u30EB: \u884C\u3092\u524A\u9664",
  "menu.insertColumnRight": "\u30C6\u30FC\u30D6\u30EB: \u5217\u3092\u53F3\u306B\u633F\u5165",
  "menu.deleteColumn": "\u30C6\u30FC\u30D6\u30EB: \u5217\u3092\u524A\u9664",
  "menu.moreTools": "\u30C6\u30FC\u30D6\u30EB: \u305D\u306E\u4ED6\u306E\u30C4\u30FC\u30EB\u2026",
  // Counts
  "count.rows.one": "1 \u884C",
  "count.rows.other": "{count} \u884C",
  "count.columns.one": "1 \u5217",
  "count.columns.other": "{count} \u5217",
  // Notices
  "notice.noDelimitedFiles": "\u3053\u306E\u4FDD\u7BA1\u5EAB\u306B\u306F .csv \u3084 .tsv \u30D5\u30A1\u30A4\u30EB\u304C\u3042\u308A\u307E\u305B\u3093\u3002",
  "notice.cannotPlaceTable": "\u3053\u3053\u306B\u306F\u30C6\u30FC\u30D6\u30EB\u3092\u7F6E\u3051\u307E\u305B\u3093\u3002\u30AB\u30FC\u30BD\u30EB\u304C\u30B3\u30FC\u30C9\u3001\u30D7\u30ED\u30D1\u30C6\u30A3\u3001\u307E\u305F\u306F\u5225\u306E\u30C6\u30FC\u30D6\u30EB\u306E\u4E2D\u306B\u3042\u308A\u307E\u3059\u3002",
  "notice.clipboardEmpty": "\u30AF\u30EA\u30C3\u30D7\u30DC\u30FC\u30C9\u306B\u3001\u30C6\u30FC\u30D6\u30EB\u306B\u3067\u304D\u308B\u30C6\u30AD\u30B9\u30C8\u304C\u3042\u308A\u307E\u305B\u3093\u3002",
  "notice.pastedEmpty": "\u8CBC\u308A\u4ED8\u3051\u305F\u30C6\u30AD\u30B9\u30C8\u306B\u3001\u30C6\u30FC\u30D6\u30EB\u306B\u3067\u304D\u308B\u30C6\u30AD\u30B9\u30C8\u304C\u3042\u308A\u307E\u305B\u3093\u3002",
  "notice.selectionEmpty": "\u9078\u629E\u7BC4\u56F2\u306B\u3001\u30C6\u30FC\u30D6\u30EB\u306B\u3067\u304D\u308B\u30C6\u30AD\u30B9\u30C8\u304C\u3042\u308A\u307E\u305B\u3093\u3002",
  "notice.fileEmpty": "{file} \u306B\u306F\u3001\u30C6\u30FC\u30D6\u30EB\u306B\u3067\u304D\u308B\u884C\u304C\u3042\u308A\u307E\u305B\u3093\u3002",
  "notice.inserted": "{file} \u3092\u633F\u5165\u3057\u307E\u3057\u305F: {rows}\u3002",
  "notice.saved": "{rows} \u3092 {path} \u306B\u4FDD\u5B58\u3057\u307E\u3057\u305F\u3002",
  "notice.copied": "{rows}\uFF08{columns}\uFF09\u3092\u30B3\u30D4\u30FC\u3057\u307E\u3057\u305F\u3002{hint}",
  "notice.copiedRich": "{rows} \u3092\u30C6\u30FC\u30D6\u30EB\u3068\u3057\u3066\u30B3\u30D4\u30FC\u3057\u307E\u3057\u305F\u3002Docs\u3001Word\u3001\u30E1\u30FC\u30EB\u306B\u8CBC\u308A\u4ED8\u3051\u3089\u308C\u307E\u3059\u3002",
  "notice.sorted": "{rows} \u3092\u4E26\u3079\u66FF\u3048\u307E\u3057\u305F\u3002",
  "notice.transposed": "{rows} \u3092\u8EE2\u7F6E\u3057\u307E\u3057\u305F\u3002",
  "notice.alreadyInOrder": "\u30C6\u30FC\u30D6\u30EB\u306F\u3059\u3067\u306B\u305D\u306E\u9806\u5E8F\u3067\u3059\u3002",
  "hint.spreadsheet": "\u4EFB\u610F\u306E\u30B9\u30D7\u30EC\u30C3\u30C9\u30B7\u30FC\u30C8\u306B\u8CBC\u308A\u4ED8\u3051\u3089\u308C\u307E\u3059\u3002",
  "hint.csv": "CSV \u3092\u53D7\u3051\u4ED8\u3051\u308B\u5834\u6240\u306B\u8CBC\u308A\u4ED8\u3051\u3089\u308C\u307E\u3059\u3002",
  "hint.richFallback": "\u3053\u3053\u3067\u306F\u30EA\u30C3\u30C1\u30C6\u30AD\u30B9\u30C8\u3092\u4F7F\u3048\u306A\u3044\u305F\u3081\u3001\u30D7\u30EC\u30FC\u30F3\u30C6\u30AD\u30B9\u30C8\u3068\u3057\u3066\u30B3\u30D4\u30FC\u3057\u307E\u3057\u305F\u3002",
  // Why a table action cannot run
  "error.rowAboveHeader": "\u30D8\u30C3\u30C0\u30FC\u3088\u308A\u4E0A\u306B\u306F\u884C\u3092\u7F6E\u3051\u307E\u305B\u3093\u3002",
  "error.deleteHeader": "\u30D8\u30C3\u30C0\u30FC\u884C\u306F\u524A\u9664\u3067\u304D\u307E\u305B\u3093\u3002",
  "error.deleteLastRow": "\u30C6\u30FC\u30D6\u30EB\u306E\u6700\u5F8C\u306E\u884C\u306F\u524A\u9664\u3067\u304D\u307E\u305B\u3093\u3002",
  "error.moveHeader": "\u30D8\u30C3\u30C0\u30FC\u884C\u306F\u79FB\u52D5\u3067\u304D\u307E\u305B\u3093\u3002",
  "error.rowAlreadyFirst": "\u3053\u306E\u884C\u306F\u3059\u3067\u306B\u30D8\u30C3\u30C0\u30FC\u306E\u4E0B\u306E\u6700\u521D\u306E\u884C\u3067\u3059\u3002",
  "error.rowAlreadyLast": "\u3053\u306E\u884C\u306F\u3059\u3067\u306B\u6700\u5F8C\u306E\u884C\u3067\u3059\u3002",
  "error.deleteLastColumn": "\u30C6\u30FC\u30D6\u30EB\u306E\u6700\u5F8C\u306E\u5217\u306F\u524A\u9664\u3067\u304D\u307E\u305B\u3093\u3002",
  "error.columnAlreadyFirst": "\u3053\u306E\u5217\u306F\u3059\u3067\u306B\u6700\u521D\u306E\u5217\u3067\u3059\u3002",
  "error.columnAlreadyLast": "\u3053\u306E\u5217\u306F\u3059\u3067\u306B\u6700\u5F8C\u306E\u5217\u3067\u3059\u3002",
  "error.noAlignment": "\u3053\u306E\u5217\u306B\u306F\u3082\u3068\u3082\u3068\u914D\u7F6E\u306E\u6307\u5B9A\u304C\u3042\u308A\u307E\u305B\u3093\u3002",
  "error.alreadyAligned.left": "\u3053\u306E\u5217\u306F\u3059\u3067\u306B\u5DE6\u63C3\u3048\u3067\u3059\u3002",
  "error.alreadyAligned.center": "\u3053\u306E\u5217\u306F\u3059\u3067\u306B\u4E2D\u592E\u63C3\u3048\u3067\u3059\u3002",
  "error.alreadyAligned.right": "\u3053\u306E\u5217\u306F\u3059\u3067\u306B\u53F3\u63C3\u3048\u3067\u3059\u3002",
  // Modals and pickers
  "modal.paste.intro": "\u4E0B\u306E\u30DC\u30C3\u30AF\u30B9\u306B\u30BB\u30EB\u3092\u8CBC\u308A\u4ED8\u3051\u3066\u304F\u3060\u3055\u3044\u3002\u30B9\u30DE\u30FC\u30C8\u30D5\u30A9\u30F3\u3084\u30BF\u30D6\u30EC\u30C3\u30C8\u3067\u306F\u3001\u30DC\u30C3\u30AF\u30B9\u3092\u9577\u62BC\u3057\u3057\u3066\u300C\u30DA\u30FC\u30B9\u30C8\u300D\u3092\u9078\u3073\u307E\u3059\u3002",
  "modal.paste.submit": "\u30C6\u30FC\u30D6\u30EB\u3092\u4F5C\u6210",
  "modal.copy.intro": "\u30AF\u30EA\u30C3\u30D7\u30DC\u30FC\u30C9\u306B\u66F8\u304D\u8FBC\u3081\u307E\u305B\u3093\u3067\u3057\u305F\u3002\u30C6\u30FC\u30D6\u30EB\u306F\u4E0B\u3067\u9078\u629E\u3055\u308C\u3066\u3044\u307E\u3059\u3002\u30B3\u30D4\u30FC\u3057\u3066\u3001\u4EFB\u610F\u306E\u30B9\u30D7\u30EC\u30C3\u30C9\u30B7\u30FC\u30C8\u306B\u8CBC\u308A\u4ED8\u3051\u3066\u304F\u3060\u3055\u3044\u3002",
  "modal.pickFile": "\u30C6\u30FC\u30D6\u30EB\u3068\u3057\u3066\u633F\u5165\u3059\u308B CSV \u307E\u305F\u306F TSV \u30D5\u30A1\u30A4\u30EB\u3092\u9078\u629E",
  "modal.pickAction": "\u30C6\u30FC\u30D6\u30EB\u306E\u64CD\u4F5C\u3092\u9078\u629E",
  // Settings
  "setting.convertOnPaste.name": "\u8CBC\u308A\u4ED8\u3051\u6642\u306B\u5909\u63DB",
  "setting.convertOnPaste.desc": "\u30B9\u30D7\u30EC\u30C3\u30C9\u30B7\u30FC\u30C8\u304B\u3089\u30B3\u30D4\u30FC\u3057\u305F\u30BB\u30EB\u3092\u901A\u5E38\u306E\u8CBC\u308A\u4ED8\u3051\u3067\u30C6\u30FC\u30D6\u30EB\u306B\u5909\u63DB\u3057\u307E\u3059\u3002\u30AA\u30D5\u306E\u5834\u5408\u306F\u3001\u4EE3\u308F\u308A\u306B\u300C\u30C6\u30FC\u30D6\u30EB\u3068\u3057\u3066\u8CBC\u308A\u4ED8\u3051\u300D\u30B3\u30DE\u30F3\u30C9\u3092\u4F7F\u3044\u307E\u3059\u3002",
  "setting.firstRowIsHeader.name": "\u6700\u521D\u306E\u884C\u3092\u30D8\u30C3\u30C0\u30FC\u306B\u3059\u308B",
  "setting.firstRowIsHeader.desc": "\u30B3\u30D4\u30FC\u3057\u305F\u6700\u521D\u306E\u884C\u3092\u30C6\u30FC\u30D6\u30EB\u306E\u30D8\u30C3\u30C0\u30FC\u306B\u3057\u307E\u3059\u3002\u30AA\u30D5\u306E\u5834\u5408\u3001\u30D8\u30C3\u30C0\u30FC\u884C\u306F\u7A7A\u306B\u306A\u308A\u307E\u3059\u3002",
  "setting.alignNumbers.name": "\u6570\u5024\u3092\u53F3\u63C3\u3048",
  "setting.alignNumbers.desc": "\u30D8\u30C3\u30C0\u30FC\u3088\u308A\u4E0B\u306E\u3059\u3079\u3066\u306E\u30BB\u30EB\u304C\u6570\u5024\u306E\u5217\u3092\u53F3\u63C3\u3048\u306B\u3057\u307E\u3059\u3002",
  "setting.padColumns.name": "\u5217\u3092\u63C3\u3048\u308B",
  "setting.padColumns.desc": "\u30A8\u30C7\u30A3\u30BF\u3067\u5217\u304C\u63C3\u3046\u3088\u3046\u306B\u3001\u30BB\u30EB\u3092\u7A7A\u767D\u3067\u57CB\u3081\u307E\u3059\u3002\u30AA\u30D5\u306E\u5834\u5408\u3001\u30C6\u30FC\u30D6\u30EB\u306F\u30B3\u30F3\u30D1\u30AF\u30C8\u306B\u306A\u308A\u307E\u3059\u3002",
  "setting.defaultAlign.name": "\u5217\u306E\u65E2\u5B9A\u306E\u914D\u7F6E",
  "setting.defaultAlign.desc": "\u30C6\u30AD\u30B9\u30C8\u3092\u30C6\u30FC\u30D6\u30EB\u306B\u5909\u63DB\u3059\u308B\u3068\u304D\u306E\u3001\u6570\u5024\u4EE5\u5916\u306E\u5217\u306E\u914D\u7F6E\u3067\u3059\u3002\u4E0A\u306E\u8A2D\u5B9A\u304C\u30AA\u30F3\u306E\u9593\u3001\u6570\u5024\u306E\u5217\u306F\u53F3\u63C3\u3048\u306E\u307E\u307E\u3067\u3059\u3002",
  "option.alignNone": "\u306A\u3057",
  "option.alignLeft": "\u5DE6",
  "option.alignCenter": "\u4E2D\u592E",
  "option.alignRight": "\u53F3"
};
var ja_default = ja;

// src/locales/ko.ts
var ko = {
  // Commands
  "command.pasteAsTable": "\uD45C\uB85C \uBD99\uC5EC\uB123\uAE30",
  "command.convertSelection": "\uC120\uD0DD \uC601\uC5ED\uC744 \uD45C\uB85C \uBCC0\uD658",
  "command.copyForSpreadsheet": "\uC2A4\uD504\uB808\uB4DC\uC2DC\uD2B8\uC6A9\uC73C\uB85C \uD45C \uBCF5\uC0AC",
  "command.insertCsvFile": "CSV \uD30C\uC77C\uC744 \uD45C\uB85C \uC0BD\uC785",
  "command.copyAsCsv": "\uD45C\uB97C CSV\uB85C \uBCF5\uC0AC",
  "command.saveAsCsv": "\uD45C\uB97C CSV \uD30C\uC77C\uB85C \uC800\uC7A5",
  "command.sortAscending": "\uC774 \uC5F4\uC744 \uAE30\uC900\uC73C\uB85C \uD45C \uC624\uB984\uCC28\uC21C \uC815\uB82C",
  "command.sortDescending": "\uC774 \uC5F4\uC744 \uAE30\uC900\uC73C\uB85C \uD45C \uB0B4\uB9BC\uCC28\uC21C \uC815\uB82C",
  "command.transpose": "\uD45C \uD589/\uC5F4 \uBC14\uAFB8\uAE30(\uD589\uACFC \uC5F4 \uAD50\uD658)",
  "command.copyAsRichText": "\uD45C\uB97C \uC11C\uC2DD \uC788\uB294 \uD14D\uC2A4\uD2B8\uB85C \uBCF5\uC0AC",
  "command.convertJson": "JSON \uBC30\uC5F4\uC744 \uD45C\uB85C \uBCC0\uD658",
  "command.tableTools": "\uD45C \uB3C4\uAD6C",
  // Table actions
  "action.insertRowAbove": "\uC704\uC5D0 \uD589 \uC0BD\uC785",
  "action.insertRowBelow": "\uC544\uB798\uC5D0 \uD589 \uC0BD\uC785",
  "action.deleteRow": "\uD589 \uC0AD\uC81C",
  "action.moveRowUp": "\uD589 \uC704\uB85C \uC774\uB3D9",
  "action.moveRowDown": "\uD589 \uC544\uB798\uB85C \uC774\uB3D9",
  "action.insertColumnLeft": "\uC67C\uCABD\uC5D0 \uC5F4 \uC0BD\uC785",
  "action.insertColumnRight": "\uC624\uB978\uCABD\uC5D0 \uC5F4 \uC0BD\uC785",
  "action.deleteColumn": "\uC5F4 \uC0AD\uC81C",
  "action.moveColumnLeft": "\uC5F4 \uC67C\uCABD\uC73C\uB85C \uC774\uB3D9",
  "action.moveColumnRight": "\uC5F4 \uC624\uB978\uCABD\uC73C\uB85C \uC774\uB3D9",
  "action.alignLeft": "\uC5F4 \uC67C\uCABD \uC815\uB82C",
  "action.alignCenter": "\uC5F4 \uAC00\uC6B4\uB370 \uC815\uB82C",
  "action.alignRight": "\uC5F4 \uC624\uB978\uCABD \uC815\uB82C",
  "action.alignNone": "\uC5F4 \uC815\uB82C \uD574\uC81C",
  "menu.insertRowBelow": "\uD45C: \uC544\uB798\uC5D0 \uD589 \uC0BD\uC785",
  "menu.deleteRow": "\uD45C: \uD589 \uC0AD\uC81C",
  "menu.insertColumnRight": "\uD45C: \uC624\uB978\uCABD\uC5D0 \uC5F4 \uC0BD\uC785",
  "menu.deleteColumn": "\uD45C: \uC5F4 \uC0AD\uC81C",
  "menu.moreTools": "\uD45C: \uB354 \uB9CE\uC740 \uB3C4\uAD6C\u2026",
  // Counts
  "count.rows.one": "1\uD589",
  "count.rows.other": "{count}\uD589",
  "count.columns.one": "1\uC5F4",
  "count.columns.other": "{count}\uC5F4",
  // Notices
  "notice.noDelimitedFiles": "\uC774 \uBCF4\uAD00\uD568\uC5D0\uB294 .csv \uB610\uB294 .tsv \uD30C\uC77C\uC774 \uC5C6\uC2B5\uB2C8\uB2E4.",
  "notice.cannotPlaceTable": "\uC5EC\uAE30\uC5D0\uB294 \uD45C\uB97C \uB123\uC744 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4. \uCEE4\uC11C\uAC00 \uCF54\uB4DC, \uC18D\uC131 \uB610\uB294 \uB2E4\uB978 \uD45C \uC548\uC5D0 \uC788\uC2B5\uB2C8\uB2E4.",
  "notice.clipboardEmpty": "\uD074\uB9BD\uBCF4\uB4DC\uC5D0 \uD45C\uB85C \uB9CC\uB4E4 \uD14D\uC2A4\uD2B8\uAC00 \uC5C6\uC2B5\uB2C8\uB2E4.",
  "notice.pastedEmpty": "\uBD99\uC5EC\uB123\uC740 \uB0B4\uC6A9\uC5D0 \uD45C\uB85C \uB9CC\uB4E4 \uD14D\uC2A4\uD2B8\uAC00 \uC5C6\uC2B5\uB2C8\uB2E4.",
  "notice.selectionEmpty": "\uC120\uD0DD \uC601\uC5ED\uC5D0 \uD45C\uB85C \uB9CC\uB4E4 \uD14D\uC2A4\uD2B8\uAC00 \uC5C6\uC2B5\uB2C8\uB2E4.",
  "notice.fileEmpty": "{file}\uC5D0\uB294 \uD45C\uB85C \uB9CC\uB4E4 \uD589\uC774 \uC5C6\uC2B5\uB2C8\uB2E4.",
  "notice.inserted": "\uC0BD\uC785\uD588\uC2B5\uB2C8\uB2E4: {file}, {rows}.",
  "notice.saved": "{path}\uC5D0 \uC800\uC7A5\uD588\uC2B5\uB2C8\uB2E4: {rows}.",
  "notice.copied": "\uBCF5\uC0AC\uD588\uC2B5\uB2C8\uB2E4: {rows}, {columns}. {hint}",
  "notice.copiedRich": "\uD45C\uB85C \uBCF5\uC0AC\uD588\uC2B5\uB2C8\uB2E4: {rows}. Docs, Word \uB610\uB294 \uC774\uBA54\uC77C\uC5D0 \uBD99\uC5EC\uB123\uC744 \uC218 \uC788\uC2B5\uB2C8\uB2E4.",
  "notice.sorted": "\uC815\uB82C\uD588\uC2B5\uB2C8\uB2E4: {rows}.",
  "notice.transposed": "\uD589\uACFC \uC5F4\uC744 \uBC14\uAFE8\uC2B5\uB2C8\uB2E4: {rows}.",
  "notice.alreadyInOrder": "\uD45C\uAC00 \uC774\uBBF8 \uADF8 \uC21C\uC11C\uC785\uB2C8\uB2E4.",
  "hint.spreadsheet": "\uC544\uBB34 \uC2A4\uD504\uB808\uB4DC\uC2DC\uD2B8\uC5D0\uB098 \uBD99\uC5EC\uB123\uC744 \uC218 \uC788\uC2B5\uB2C8\uB2E4.",
  "hint.csv": "CSV\uB97C \uBC1B\uB294 \uACF3\uC774\uBA74 \uC5B4\uB514\uB4E0 \uBD99\uC5EC\uB123\uC744 \uC218 \uC788\uC2B5\uB2C8\uB2E4.",
  "hint.richFallback": "\uC5EC\uAE30\uC11C\uB294 \uC11C\uC2DD \uC788\uB294 \uD14D\uC2A4\uD2B8\uB97C \uC4F8 \uC218 \uC5C6\uC5B4 \uC77C\uBC18 \uD14D\uC2A4\uD2B8\uB85C \uBCF5\uC0AC\uD588\uC2B5\uB2C8\uB2E4.",
  // Why a table action cannot run
  "error.rowAboveHeader": "\uBA38\uB9AC\uAE00 \uC704\uC5D0\uB294 \uD589\uC744 \uB458 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
  "error.deleteHeader": "\uBA38\uB9AC\uAE00 \uD589\uC740 \uC0AD\uC81C\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
  "error.deleteLastRow": "\uD45C\uC758 \uB9C8\uC9C0\uB9C9 \uD589\uC740 \uC0AD\uC81C\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
  "error.moveHeader": "\uBA38\uB9AC\uAE00 \uD589\uC740 \uC774\uB3D9\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
  "error.rowAlreadyFirst": "\uC774 \uD589\uC740 \uC774\uBBF8 \uBA38\uB9AC\uAE00 \uC544\uB798 \uCCAB \uBC88\uC9F8 \uD589\uC785\uB2C8\uB2E4.",
  "error.rowAlreadyLast": "\uC774 \uD589\uC740 \uC774\uBBF8 \uB9C8\uC9C0\uB9C9 \uD589\uC785\uB2C8\uB2E4.",
  "error.deleteLastColumn": "\uD45C\uC758 \uB9C8\uC9C0\uB9C9 \uC5F4\uC740 \uC0AD\uC81C\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
  "error.columnAlreadyFirst": "\uC774 \uC5F4\uC740 \uC774\uBBF8 \uCCAB \uBC88\uC9F8 \uC5F4\uC785\uB2C8\uB2E4.",
  "error.columnAlreadyLast": "\uC774 \uC5F4\uC740 \uC774\uBBF8 \uB9C8\uC9C0\uB9C9 \uC5F4\uC785\uB2C8\uB2E4.",
  "error.noAlignment": "\uC774 \uC5F4\uC5D0\uB294 \uC774\uBBF8 \uC815\uB82C\uC774 \uC9C0\uC815\uB418\uC5B4 \uC788\uC9C0 \uC54A\uC2B5\uB2C8\uB2E4.",
  "error.alreadyAligned.left": "\uC774 \uC5F4\uC740 \uC774\uBBF8 \uC67C\uCABD \uC815\uB82C\uC785\uB2C8\uB2E4.",
  "error.alreadyAligned.center": "\uC774 \uC5F4\uC740 \uC774\uBBF8 \uAC00\uC6B4\uB370 \uC815\uB82C\uC785\uB2C8\uB2E4.",
  "error.alreadyAligned.right": "\uC774 \uC5F4\uC740 \uC774\uBBF8 \uC624\uB978\uCABD \uC815\uB82C\uC785\uB2C8\uB2E4.",
  // Modals and pickers
  "modal.paste.intro": "\uC544\uB798 \uC0C1\uC790\uC5D0 \uC140\uC744 \uBD99\uC5EC\uB123\uC73C\uC138\uC694. \uD734\uB300\uD3F0\uC774\uB098 \uD0DC\uBE14\uB9BF\uC5D0\uC11C\uB294 \uC0C1\uC790\uB97C \uAE38\uAC8C \uB204\uB978 \uB2E4\uC74C \uBD99\uC5EC\uB123\uAE30\uB97C \uC120\uD0DD\uD558\uC138\uC694.",
  "modal.paste.submit": "\uD45C \uB9CC\uB4E4\uAE30",
  "modal.copy.intro": "\uD074\uB9BD\uBCF4\uB4DC\uC5D0 \uC4F8 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4. \uD45C\uAC00 \uC544\uB798\uC5D0 \uC120\uD0DD\uB418\uC5B4 \uC788\uC2B5\uB2C8\uB2E4. \uBCF5\uC0AC\uD55C \uB2E4\uC74C \uC544\uBB34 \uC2A4\uD504\uB808\uB4DC\uC2DC\uD2B8\uC5D0\uB098 \uBD99\uC5EC\uB123\uC73C\uC138\uC694.",
  "modal.pickFile": "\uD45C\uB85C \uC0BD\uC785\uD560 CSV \uB610\uB294 TSV \uD30C\uC77C\uC744 \uACE0\uB974\uC138\uC694",
  "modal.pickAction": "\uD45C \uC791\uC5C5\uC744 \uACE0\uB974\uC138\uC694",
  // Settings
  "setting.convertOnPaste.name": "\uBD99\uC5EC\uB123\uC744 \uB54C \uBCC0\uD658",
  "setting.convertOnPaste.desc": '\uC2A4\uD504\uB808\uB4DC\uC2DC\uD2B8\uC5D0\uC11C \uBCF5\uC0AC\uD55C \uC140\uC744 \uC77C\uBC18 \uBD99\uC5EC\uB123\uAE30\uB85C \uBD99\uC5EC\uB123\uC744 \uB54C \uD45C\uB85C \uBC14\uAFC9\uB2C8\uB2E4. \uB044\uBA74 \uB300\uC2E0 "\uD45C\uB85C \uBD99\uC5EC\uB123\uAE30" \uBA85\uB839\uC744 \uC0AC\uC6A9\uD558\uC138\uC694.',
  "setting.firstRowIsHeader.name": "\uCCAB \uD589\uC744 \uBA38\uB9AC\uAE00\uB85C \uC0AC\uC6A9",
  "setting.firstRowIsHeader.desc": "\uBCF5\uC0AC\uD55C \uCCAB \uD589\uC744 \uD45C\uC758 \uBA38\uB9AC\uAE00\uB85C \uC0AC\uC6A9\uD569\uB2C8\uB2E4. \uB044\uBA74 \uBA38\uB9AC\uAE00 \uD589\uC740 \uBE44\uC5B4 \uC788\uAC8C \uB429\uB2C8\uB2E4.",
  "setting.alignNumbers.name": "\uC22B\uC790 \uC624\uB978\uCABD \uC815\uB82C",
  "setting.alignNumbers.desc": "\uBA38\uB9AC\uAE00 \uC544\uB798\uC758 \uBAA8\uB4E0 \uC140\uC774 \uC22B\uC790\uC778 \uC5F4\uC744 \uC624\uB978\uCABD \uC815\uB82C\uD569\uB2C8\uB2E4.",
  "setting.padColumns.name": "\uC5F4 \uB9DE\uCD94\uAE30",
  "setting.padColumns.desc": "\uD3B8\uC9D1\uAE30\uC5D0\uC11C \uC5F4\uC774 \uB9DE\uB3C4\uB85D \uC140\uC744 \uACF5\uBC31\uC73C\uB85C \uCC44\uC6C1\uB2C8\uB2E4. \uB044\uBA74 \uD45C\uAC00 \uAC04\uACB0\uD558\uAC8C \uB9CC\uB4E4\uC5B4\uC9D1\uB2C8\uB2E4.",
  "setting.defaultAlign.name": "\uAE30\uBCF8 \uC5F4 \uC815\uB82C",
  "setting.defaultAlign.desc": "\uD14D\uC2A4\uD2B8\uB97C \uD45C\uB85C \uBCC0\uD658\uD560 \uB54C \uC22B\uC790\uAC00 \uC544\uB2CC \uC5F4\uC758 \uC815\uB82C\uC785\uB2C8\uB2E4. \uC704 \uC124\uC815\uC774 \uCF1C\uC838 \uC788\uC73C\uBA74 \uC22B\uC790 \uC5F4\uC740 \uACC4\uC18D \uC624\uB978\uCABD \uC815\uB82C\uB429\uB2C8\uB2E4.",
  "option.alignNone": "\uC5C6\uC74C",
  "option.alignLeft": "\uC67C\uCABD",
  "option.alignCenter": "\uAC00\uC6B4\uB370",
  "option.alignRight": "\uC624\uB978\uCABD"
};
var ko_default = ko;

// src/locales/pt-BR.ts
var ptBR = {
  // Commands
  "command.pasteAsTable": "Colar como tabela",
  "command.convertSelection": "Converter a sele\xE7\xE3o em tabela",
  "command.copyForSpreadsheet": "Copiar a tabela para uma planilha",
  "command.insertCsvFile": "Inserir arquivo CSV como tabela",
  "command.copyAsCsv": "Copiar a tabela como CSV",
  "command.saveAsCsv": "Salvar a tabela como arquivo CSV",
  "command.sortAscending": "Ordenar a tabela por esta coluna, em ordem crescente",
  "command.sortDescending": "Ordenar a tabela por esta coluna, em ordem decrescente",
  "command.transpose": "Transpor a tabela (trocar linhas e colunas)",
  "command.copyAsRichText": "Copiar a tabela como texto formatado",
  "command.convertJson": "Converter array JSON em tabela",
  "command.tableTools": "Ferramentas de tabela",
  // Table actions
  "action.insertRowAbove": "Inserir linha acima",
  "action.insertRowBelow": "Inserir linha abaixo",
  "action.deleteRow": "Excluir linha",
  "action.moveRowUp": "Mover linha para cima",
  "action.moveRowDown": "Mover linha para baixo",
  "action.insertColumnLeft": "Inserir coluna \xE0 esquerda",
  "action.insertColumnRight": "Inserir coluna \xE0 direita",
  "action.deleteColumn": "Excluir coluna",
  "action.moveColumnLeft": "Mover coluna para a esquerda",
  "action.moveColumnRight": "Mover coluna para a direita",
  "action.alignLeft": "Alinhar coluna \xE0 esquerda",
  "action.alignCenter": "Centralizar coluna",
  "action.alignRight": "Alinhar coluna \xE0 direita",
  "action.alignNone": "Limpar o alinhamento da coluna",
  "menu.insertRowBelow": "Tabela: inserir linha abaixo",
  "menu.deleteRow": "Tabela: excluir linha",
  "menu.insertColumnRight": "Tabela: inserir coluna \xE0 direita",
  "menu.deleteColumn": "Tabela: excluir coluna",
  "menu.moreTools": "Tabela: mais ferramentas\u2026",
  // Counts
  "count.rows.one": "1 linha",
  "count.rows.other": "{count} linhas",
  "count.columns.one": "1 coluna",
  "count.columns.other": "{count} colunas",
  // Notices
  "notice.noDelimitedFiles": "N\xE3o h\xE1 arquivos .csv nem .tsv neste cofre.",
  "notice.cannotPlaceTable": "N\xE3o \xE9 poss\xEDvel colocar uma tabela aqui: o cursor est\xE1 em c\xF3digo, nas propriedades ou em outra tabela.",
  "notice.clipboardEmpty": "A \xE1rea de transfer\xEAncia n\xE3o tem texto para fazer uma tabela.",
  "notice.pastedEmpty": "O texto colado n\xE3o tem texto para fazer uma tabela.",
  "notice.selectionEmpty": "A sele\xE7\xE3o n\xE3o tem texto para fazer uma tabela.",
  "notice.fileEmpty": "{file} n\xE3o tem linhas para fazer uma tabela.",
  "notice.inserted": "{file} inserido: {rows}.",
  "notice.saved": "Salvo em {path}: {rows}.",
  "notice.copied": "Copiado: {rows} de {columns}. {hint}",
  "notice.copiedRich": "Copiado como tabela: {rows}. Cole no Docs, no Word ou em um e-mail.",
  "notice.sorted": "Ordenado: {rows}.",
  "notice.transposed": "Transposto: {rows}.",
  "notice.alreadyInOrder": "A tabela j\xE1 est\xE1 nessa ordem.",
  "hint.spreadsheet": "Cole em qualquer planilha.",
  "hint.csv": "Cole onde o CSV for aceito.",
  "hint.richFallback": "O texto formatado n\xE3o est\xE1 dispon\xEDvel aqui, ent\xE3o foi copiado como texto simples.",
  // Why a table action cannot run
  "error.rowAboveHeader": "Uma linha n\xE3o pode ficar acima do cabe\xE7alho.",
  "error.deleteHeader": "A linha do cabe\xE7alho n\xE3o pode ser exclu\xEDda.",
  "error.deleteLastRow": "A \xFAltima linha de uma tabela n\xE3o pode ser exclu\xEDda.",
  "error.moveHeader": "A linha do cabe\xE7alho n\xE3o pode ser movida.",
  "error.rowAlreadyFirst": "A linha j\xE1 \xE9 a primeira abaixo do cabe\xE7alho.",
  "error.rowAlreadyLast": "A linha j\xE1 \xE9 a \xFAltima.",
  "error.deleteLastColumn": "A \xFAltima coluna de uma tabela n\xE3o pode ser exclu\xEDda.",
  "error.columnAlreadyFirst": "A coluna j\xE1 \xE9 a primeira.",
  "error.columnAlreadyLast": "A coluna j\xE1 \xE9 a \xFAltima.",
  "error.noAlignment": "A coluna j\xE1 est\xE1 sem alinhamento.",
  "error.alreadyAligned.left": "A coluna j\xE1 est\xE1 alinhada \xE0 esquerda.",
  "error.alreadyAligned.center": "A coluna j\xE1 est\xE1 centralizada.",
  "error.alreadyAligned.right": "A coluna j\xE1 est\xE1 alinhada \xE0 direita.",
  // Modals and pickers
  "modal.paste.intro": "Cole suas c\xE9lulas na caixa abaixo. Em um celular ou tablet, mantenha pressionada a caixa e escolha Colar.",
  "modal.paste.submit": "Criar tabela",
  "modal.copy.intro": "N\xE3o foi poss\xEDvel escrever na \xE1rea de transfer\xEAncia. A tabela est\xE1 selecionada abaixo: copie-a e cole em qualquer planilha.",
  "modal.pickFile": "Escolha um arquivo CSV ou TSV para inserir como tabela",
  "modal.pickAction": "Escolha uma a\xE7\xE3o de tabela",
  // Settings
  "setting.convertOnPaste.name": "Converter ao colar",
  "setting.convertOnPaste.desc": 'Transforma em tabela as c\xE9lulas copiadas de uma planilha quando voc\xEA as cola normalmente. Com isto desativado, use o comando "Colar como tabela".',
  "setting.firstRowIsHeader.name": "A primeira linha \xE9 o cabe\xE7alho",
  "setting.firstRowIsHeader.desc": "Usa a primeira linha copiada como cabe\xE7alho da tabela. Com isto desativado, a linha do cabe\xE7alho fica vazia.",
  "setting.alignNumbers.name": "Alinhar n\xFAmeros \xE0 direita",
  "setting.alignNumbers.desc": "Alinha uma coluna \xE0 direita quando todas as c\xE9lulas dela abaixo do cabe\xE7alho s\xE3o n\xFAmeros.",
  "setting.padColumns.name": "Alinhar colunas",
  "setting.padColumns.desc": "Preenche as c\xE9lulas com espa\xE7os para que as colunas fiquem alinhadas no editor. Com isto desativado, as tabelas ficam compactas.",
  "setting.defaultAlign.name": "Alinhamento padr\xE3o das colunas",
  "setting.defaultAlign.desc": "Alinhamento das colunas que n\xE3o s\xE3o num\xE9ricas quando o texto \xE9 convertido em tabela. As colunas de n\xFAmeros continuam alinhadas \xE0 direita quando essa configura\xE7\xE3o est\xE1 ativada.",
  "option.alignNone": "Nenhum",
  "option.alignLeft": "Esquerda",
  "option.alignCenter": "Centro",
  "option.alignRight": "Direita"
};
var pt_BR_default = ptBR;

// src/locales/ru.ts
var ru = {
  // Commands
  "command.pasteAsTable": "\u0412\u0441\u0442\u0430\u0432\u0438\u0442\u044C \u043A\u0430\u043A \u0442\u0430\u0431\u043B\u0438\u0446\u0443",
  "command.convertSelection": "\u041F\u0440\u0435\u043E\u0431\u0440\u0430\u0437\u043E\u0432\u0430\u0442\u044C \u0432\u044B\u0434\u0435\u043B\u0435\u043D\u043D\u043E\u0435 \u0432 \u0442\u0430\u0431\u043B\u0438\u0446\u0443",
  "command.copyForSpreadsheet": "\u0421\u043A\u043E\u043F\u0438\u0440\u043E\u0432\u0430\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443 \u0434\u043B\u044F \u044D\u043B\u0435\u043A\u0442\u0440\u043E\u043D\u043D\u043E\u0439 \u0442\u0430\u0431\u043B\u0438\u0446\u044B",
  "command.insertCsvFile": "\u0412\u0441\u0442\u0430\u0432\u0438\u0442\u044C CSV-\u0444\u0430\u0439\u043B \u043A\u0430\u043A \u0442\u0430\u0431\u043B\u0438\u0446\u0443",
  "command.copyAsCsv": "\u0421\u043A\u043E\u043F\u0438\u0440\u043E\u0432\u0430\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443 \u043A\u0430\u043A CSV",
  "command.saveAsCsv": "\u0421\u043E\u0445\u0440\u0430\u043D\u0438\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443 \u043A\u0430\u043A CSV-\u0444\u0430\u0439\u043B",
  "command.sortAscending": "\u0421\u043E\u0440\u0442\u0438\u0440\u043E\u0432\u0430\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443 \u043F\u043E \u044D\u0442\u043E\u043C\u0443 \u0441\u0442\u043E\u043B\u0431\u0446\u0443 \u043F\u043E \u0432\u043E\u0437\u0440\u0430\u0441\u0442\u0430\u043D\u0438\u044E",
  "command.sortDescending": "\u0421\u043E\u0440\u0442\u0438\u0440\u043E\u0432\u0430\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443 \u043F\u043E \u044D\u0442\u043E\u043C\u0443 \u0441\u0442\u043E\u043B\u0431\u0446\u0443 \u043F\u043E \u0443\u0431\u044B\u0432\u0430\u043D\u0438\u044E",
  "command.transpose": "\u0422\u0440\u0430\u043D\u0441\u043F\u043E\u043D\u0438\u0440\u043E\u0432\u0430\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443 (\u043F\u043E\u043C\u0435\u043D\u044F\u0442\u044C \u0441\u0442\u0440\u043E\u043A\u0438 \u0438 \u0441\u0442\u043E\u043B\u0431\u0446\u044B)",
  "command.copyAsRichText": "\u0421\u043A\u043E\u043F\u0438\u0440\u043E\u0432\u0430\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443 \u043A\u0430\u043A \u0444\u043E\u0440\u043C\u0430\u0442\u0438\u0440\u043E\u0432\u0430\u043D\u043D\u044B\u0439 \u0442\u0435\u043A\u0441\u0442",
  "command.convertJson": "\u041F\u0440\u0435\u043E\u0431\u0440\u0430\u0437\u043E\u0432\u0430\u0442\u044C \u043C\u0430\u0441\u0441\u0438\u0432 JSON \u0432 \u0442\u0430\u0431\u043B\u0438\u0446\u0443",
  "command.tableTools": "\u0418\u043D\u0441\u0442\u0440\u0443\u043C\u0435\u043D\u0442\u044B \u0442\u0430\u0431\u043B\u0438\u0446\u044B",
  // Table actions
  "action.insertRowAbove": "\u0412\u0441\u0442\u0430\u0432\u0438\u0442\u044C \u0441\u0442\u0440\u043E\u043A\u0443 \u0432\u044B\u0448\u0435",
  "action.insertRowBelow": "\u0412\u0441\u0442\u0430\u0432\u0438\u0442\u044C \u0441\u0442\u0440\u043E\u043A\u0443 \u043D\u0438\u0436\u0435",
  "action.deleteRow": "\u0423\u0434\u0430\u043B\u0438\u0442\u044C \u0441\u0442\u0440\u043E\u043A\u0443",
  "action.moveRowUp": "\u041F\u0435\u0440\u0435\u043C\u0435\u0441\u0442\u0438\u0442\u044C \u0441\u0442\u0440\u043E\u043A\u0443 \u0432\u0432\u0435\u0440\u0445",
  "action.moveRowDown": "\u041F\u0435\u0440\u0435\u043C\u0435\u0441\u0442\u0438\u0442\u044C \u0441\u0442\u0440\u043E\u043A\u0443 \u0432\u043D\u0438\u0437",
  "action.insertColumnLeft": "\u0412\u0441\u0442\u0430\u0432\u0438\u0442\u044C \u0441\u0442\u043E\u043B\u0431\u0435\u0446 \u0441\u043B\u0435\u0432\u0430",
  "action.insertColumnRight": "\u0412\u0441\u0442\u0430\u0432\u0438\u0442\u044C \u0441\u0442\u043E\u043B\u0431\u0435\u0446 \u0441\u043F\u0440\u0430\u0432\u0430",
  "action.deleteColumn": "\u0423\u0434\u0430\u043B\u0438\u0442\u044C \u0441\u0442\u043E\u043B\u0431\u0435\u0446",
  "action.moveColumnLeft": "\u041F\u0435\u0440\u0435\u043C\u0435\u0441\u0442\u0438\u0442\u044C \u0441\u0442\u043E\u043B\u0431\u0435\u0446 \u0432\u043B\u0435\u0432\u043E",
  "action.moveColumnRight": "\u041F\u0435\u0440\u0435\u043C\u0435\u0441\u0442\u0438\u0442\u044C \u0441\u0442\u043E\u043B\u0431\u0435\u0446 \u0432\u043F\u0440\u0430\u0432\u043E",
  "action.alignLeft": "\u0412\u044B\u0440\u043E\u0432\u043D\u044F\u0442\u044C \u0441\u0442\u043E\u043B\u0431\u0435\u0446 \u043F\u043E \u043B\u0435\u0432\u043E\u043C\u0443 \u043A\u0440\u0430\u044E",
  "action.alignCenter": "\u0412\u044B\u0440\u043E\u0432\u043D\u044F\u0442\u044C \u0441\u0442\u043E\u043B\u0431\u0435\u0446 \u043F\u043E \u0446\u0435\u043D\u0442\u0440\u0443",
  "action.alignRight": "\u0412\u044B\u0440\u043E\u0432\u043D\u044F\u0442\u044C \u0441\u0442\u043E\u043B\u0431\u0435\u0446 \u043F\u043E \u043F\u0440\u0430\u0432\u043E\u043C\u0443 \u043A\u0440\u0430\u044E",
  "action.alignNone": "\u0421\u0431\u0440\u043E\u0441\u0438\u0442\u044C \u0432\u044B\u0440\u0430\u0432\u043D\u0438\u0432\u0430\u043D\u0438\u0435 \u0441\u0442\u043E\u043B\u0431\u0446\u0430",
  "menu.insertRowBelow": "\u0422\u0430\u0431\u043B\u0438\u0446\u0430: \u0432\u0441\u0442\u0430\u0432\u0438\u0442\u044C \u0441\u0442\u0440\u043E\u043A\u0443 \u043D\u0438\u0436\u0435",
  "menu.deleteRow": "\u0422\u0430\u0431\u043B\u0438\u0446\u0430: \u0443\u0434\u0430\u043B\u0438\u0442\u044C \u0441\u0442\u0440\u043E\u043A\u0443",
  "menu.insertColumnRight": "\u0422\u0430\u0431\u043B\u0438\u0446\u0430: \u0432\u0441\u0442\u0430\u0432\u0438\u0442\u044C \u0441\u0442\u043E\u043B\u0431\u0435\u0446 \u0441\u043F\u0440\u0430\u0432\u0430",
  "menu.deleteColumn": "\u0422\u0430\u0431\u043B\u0438\u0446\u0430: \u0443\u0434\u0430\u043B\u0438\u0442\u044C \u0441\u0442\u043E\u043B\u0431\u0435\u0446",
  "menu.moreTools": "\u0422\u0430\u0431\u043B\u0438\u0446\u0430: \u0434\u0440\u0443\u0433\u0438\u0435 \u0438\u043D\u0441\u0442\u0440\u0443\u043C\u0435\u043D\u0442\u044B\u2026",
  // Counts
  "count.rows.one": "\u0441\u0442\u0440\u043E\u043A: 1",
  "count.rows.other": "\u0441\u0442\u0440\u043E\u043A: {count}",
  "count.columns.one": "\u0441\u0442\u043E\u043B\u0431\u0446\u043E\u0432: 1",
  "count.columns.other": "\u0441\u0442\u043E\u043B\u0431\u0446\u043E\u0432: {count}",
  // Notices
  "notice.noDelimitedFiles": "\u0412 \u044D\u0442\u043E\u043C \u0445\u0440\u0430\u043D\u0438\u043B\u0438\u0449\u0435 \u043D\u0435\u0442 \u0444\u0430\u0439\u043B\u043E\u0432 .csv \u0438 .tsv.",
  "notice.cannotPlaceTable": "\u0417\u0434\u0435\u0441\u044C \u043D\u0435\u043B\u044C\u0437\u044F \u0440\u0430\u0437\u043C\u0435\u0441\u0442\u0438\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443: \u043A\u0443\u0440\u0441\u043E\u0440 \u043D\u0430\u0445\u043E\u0434\u0438\u0442\u0441\u044F \u0432 \u043A\u043E\u0434\u0435, \u0432 \u0441\u0432\u043E\u0439\u0441\u0442\u0432\u0430\u0445 \u0438\u043B\u0438 \u0432 \u0434\u0440\u0443\u0433\u043E\u0439 \u0442\u0430\u0431\u043B\u0438\u0446\u0435.",
  "notice.clipboardEmpty": "\u0412 \u0431\u0443\u0444\u0435\u0440\u0435 \u043E\u0431\u043C\u0435\u043D\u0430 \u043D\u0435\u0442 \u0442\u0435\u043A\u0441\u0442\u0430, \u0438\u0437 \u043A\u043E\u0442\u043E\u0440\u043E\u0433\u043E \u043C\u043E\u0436\u043D\u043E \u0441\u0434\u0435\u043B\u0430\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443.",
  "notice.pastedEmpty": "\u0412 \u0432\u0441\u0442\u0430\u0432\u043B\u0435\u043D\u043D\u043E\u043C \u0442\u0435\u043A\u0441\u0442\u0435 \u043D\u0435\u0442 \u0442\u0435\u043A\u0441\u0442\u0430, \u0438\u0437 \u043A\u043E\u0442\u043E\u0440\u043E\u0433\u043E \u043C\u043E\u0436\u043D\u043E \u0441\u0434\u0435\u043B\u0430\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443.",
  "notice.selectionEmpty": "\u0412 \u0432\u044B\u0434\u0435\u043B\u0435\u043D\u043D\u043E\u043C \u043D\u0435\u0442 \u0442\u0435\u043A\u0441\u0442\u0430, \u0438\u0437 \u043A\u043E\u0442\u043E\u0440\u043E\u0433\u043E \u043C\u043E\u0436\u043D\u043E \u0441\u0434\u0435\u043B\u0430\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443.",
  "notice.fileEmpty": "\u0412 \u0444\u0430\u0439\u043B\u0435 {file} \u043D\u0435\u0442 \u0441\u0442\u0440\u043E\u043A, \u0438\u0437 \u043A\u043E\u0442\u043E\u0440\u044B\u0445 \u043C\u043E\u0436\u043D\u043E \u0441\u0434\u0435\u043B\u0430\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443.",
  "notice.inserted": "\u0412\u0441\u0442\u0430\u0432\u043B\u0435\u043D \u0444\u0430\u0439\u043B {file}: {rows}.",
  "notice.saved": "\u0421\u043E\u0445\u0440\u0430\u043D\u0435\u043D\u043E \u0432 {path}: {rows}.",
  "notice.copied": "\u0421\u043A\u043E\u043F\u0438\u0440\u043E\u0432\u0430\u043D\u043E: {rows}, {columns}. {hint}",
  "notice.copiedRich": "\u0421\u043A\u043E\u043F\u0438\u0440\u043E\u0432\u0430\u043D\u043E \u043A\u0430\u043A \u0442\u0430\u0431\u043B\u0438\u0446\u0430: {rows}. \u0412\u0441\u0442\u0430\u0432\u044C\u0442\u0435 \u0435\u0451 \u0432 Docs, Word \u0438\u043B\u0438 \u043F\u0438\u0441\u044C\u043C\u043E.",
  "notice.sorted": "\u041E\u0442\u0441\u043E\u0440\u0442\u0438\u0440\u043E\u0432\u0430\u043D\u043E: {rows}.",
  "notice.transposed": "\u0422\u0440\u0430\u043D\u0441\u043F\u043E\u043D\u0438\u0440\u043E\u0432\u0430\u043D\u043E: {rows}.",
  "notice.alreadyInOrder": "\u0422\u0430\u0431\u043B\u0438\u0446\u0430 \u0443\u0436\u0435 \u0432 \u0442\u0430\u043A\u043E\u043C \u043F\u043E\u0440\u044F\u0434\u043A\u0435.",
  "hint.spreadsheet": "\u0412\u0441\u0442\u0430\u0432\u044C\u0442\u0435 \u0432 \u043B\u044E\u0431\u0443\u044E \u044D\u043B\u0435\u043A\u0442\u0440\u043E\u043D\u043D\u0443\u044E \u0442\u0430\u0431\u043B\u0438\u0446\u0443.",
  "hint.csv": "\u0412\u0441\u0442\u0430\u0432\u044C\u0442\u0435 \u0442\u0443\u0434\u0430, \u0433\u0434\u0435 \u043F\u0440\u0438\u043D\u0438\u043C\u0430\u0435\u0442\u0441\u044F CSV.",
  "hint.richFallback": "\u0424\u043E\u0440\u043C\u0430\u0442\u0438\u0440\u043E\u0432\u0430\u043D\u043D\u044B\u0439 \u0442\u0435\u043A\u0441\u0442 \u0437\u0434\u0435\u0441\u044C \u043D\u0435\u0434\u043E\u0441\u0442\u0443\u043F\u0435\u043D, \u043F\u043E\u044D\u0442\u043E\u043C\u0443 \u0441\u043A\u043E\u043F\u0438\u0440\u043E\u0432\u0430\u043D \u043E\u0431\u044B\u0447\u043D\u044B\u0439 \u0442\u0435\u043A\u0441\u0442.",
  // Why a table action cannot run
  "error.rowAboveHeader": "\u0421\u0442\u0440\u043E\u043A\u0443 \u043D\u0435\u043B\u044C\u0437\u044F \u043F\u043E\u0441\u0442\u0430\u0432\u0438\u0442\u044C \u0432\u044B\u0448\u0435 \u0437\u0430\u0433\u043E\u043B\u043E\u0432\u043A\u0430.",
  "error.deleteHeader": "\u0421\u0442\u0440\u043E\u043A\u0443 \u0437\u0430\u0433\u043E\u043B\u043E\u0432\u043A\u0430 \u043D\u0435\u043B\u044C\u0437\u044F \u0443\u0434\u0430\u043B\u0438\u0442\u044C.",
  "error.deleteLastRow": "\u041F\u043E\u0441\u043B\u0435\u0434\u043D\u044E\u044E \u0441\u0442\u0440\u043E\u043A\u0443 \u0442\u0430\u0431\u043B\u0438\u0446\u044B \u043D\u0435\u043B\u044C\u0437\u044F \u0443\u0434\u0430\u043B\u0438\u0442\u044C.",
  "error.moveHeader": "\u0421\u0442\u0440\u043E\u043A\u0443 \u0437\u0430\u0433\u043E\u043B\u043E\u0432\u043A\u0430 \u043D\u0435\u043B\u044C\u0437\u044F \u043F\u0435\u0440\u0435\u043C\u0435\u0441\u0442\u0438\u0442\u044C.",
  "error.rowAlreadyFirst": "\u042D\u0442\u0430 \u0441\u0442\u0440\u043E\u043A\u0430 \u0443\u0436\u0435 \u043F\u0435\u0440\u0432\u0430\u044F \u043F\u043E\u0434 \u0437\u0430\u0433\u043E\u043B\u043E\u0432\u043A\u043E\u043C.",
  "error.rowAlreadyLast": "\u042D\u0442\u0430 \u0441\u0442\u0440\u043E\u043A\u0430 \u0443\u0436\u0435 \u043F\u043E\u0441\u043B\u0435\u0434\u043D\u044F\u044F.",
  "error.deleteLastColumn": "\u041F\u043E\u0441\u043B\u0435\u0434\u043D\u0438\u0439 \u0441\u0442\u043E\u043B\u0431\u0435\u0446 \u0442\u0430\u0431\u043B\u0438\u0446\u044B \u043D\u0435\u043B\u044C\u0437\u044F \u0443\u0434\u0430\u043B\u0438\u0442\u044C.",
  "error.columnAlreadyFirst": "\u042D\u0442\u043E\u0442 \u0441\u0442\u043E\u043B\u0431\u0435\u0446 \u0443\u0436\u0435 \u043F\u0435\u0440\u0432\u044B\u0439.",
  "error.columnAlreadyLast": "\u042D\u0442\u043E\u0442 \u0441\u0442\u043E\u043B\u0431\u0435\u0446 \u0443\u0436\u0435 \u043F\u043E\u0441\u043B\u0435\u0434\u043D\u0438\u0439.",
  "error.noAlignment": "\u0423 \u0441\u0442\u043E\u043B\u0431\u0446\u0430 \u0443\u0436\u0435 \u043D\u0435\u0442 \u0432\u044B\u0440\u0430\u0432\u043D\u0438\u0432\u0430\u043D\u0438\u044F.",
  "error.alreadyAligned.left": "\u0421\u0442\u043E\u043B\u0431\u0435\u0446 \u0443\u0436\u0435 \u0432\u044B\u0440\u043E\u0432\u043D\u0435\u043D \u043F\u043E \u043B\u0435\u0432\u043E\u043C\u0443 \u043A\u0440\u0430\u044E.",
  "error.alreadyAligned.center": "\u0421\u0442\u043E\u043B\u0431\u0435\u0446 \u0443\u0436\u0435 \u0432\u044B\u0440\u043E\u0432\u043D\u0435\u043D \u043F\u043E \u0446\u0435\u043D\u0442\u0440\u0443.",
  "error.alreadyAligned.right": "\u0421\u0442\u043E\u043B\u0431\u0435\u0446 \u0443\u0436\u0435 \u0432\u044B\u0440\u043E\u0432\u043D\u0435\u043D \u043F\u043E \u043F\u0440\u0430\u0432\u043E\u043C\u0443 \u043A\u0440\u0430\u044E.",
  // Modals and pickers
  "modal.paste.intro": "\u0412\u0441\u0442\u0430\u0432\u044C\u0442\u0435 \u044F\u0447\u0435\u0439\u043A\u0438 \u0432 \u043F\u043E\u043B\u0435 \u043D\u0438\u0436\u0435. \u041D\u0430 \u0442\u0435\u043B\u0435\u0444\u043E\u043D\u0435 \u0438\u043B\u0438 \u043F\u043B\u0430\u043D\u0448\u0435\u0442\u0435 \u043D\u0430\u0436\u043C\u0438\u0442\u0435 \u0438 \u0443\u0434\u0435\u0440\u0436\u0438\u0432\u0430\u0439\u0442\u0435 \u043F\u043E\u043B\u0435, \u0437\u0430\u0442\u0435\u043C \u0432\u044B\u0431\u0435\u0440\u0438\u0442\u0435 \xAB\u0412\u0441\u0442\u0430\u0432\u0438\u0442\u044C\xBB.",
  "modal.paste.submit": "\u0421\u043E\u0437\u0434\u0430\u0442\u044C \u0442\u0430\u0431\u043B\u0438\u0446\u0443",
  "modal.copy.intro": "\u041D\u0435 \u0443\u0434\u0430\u043B\u043E\u0441\u044C \u0437\u0430\u043F\u0438\u0441\u0430\u0442\u044C \u0432 \u0431\u0443\u0444\u0435\u0440 \u043E\u0431\u043C\u0435\u043D\u0430. \u0422\u0430\u0431\u043B\u0438\u0446\u0430 \u0432\u044B\u0434\u0435\u043B\u0435\u043D\u0430 \u043D\u0438\u0436\u0435: \u0441\u043A\u043E\u043F\u0438\u0440\u0443\u0439\u0442\u0435 \u0435\u0451 \u0438 \u0432\u0441\u0442\u0430\u0432\u044C\u0442\u0435 \u0432 \u043B\u044E\u0431\u0443\u044E \u044D\u043B\u0435\u043A\u0442\u0440\u043E\u043D\u043D\u0443\u044E \u0442\u0430\u0431\u043B\u0438\u0446\u0443.",
  "modal.pickFile": "\u0412\u044B\u0431\u0435\u0440\u0438\u0442\u0435 CSV- \u0438\u043B\u0438 TSV-\u0444\u0430\u0439\u043B \u0434\u043B\u044F \u0432\u0441\u0442\u0430\u0432\u043A\u0438 \u0432 \u0432\u0438\u0434\u0435 \u0442\u0430\u0431\u043B\u0438\u0446\u044B",
  "modal.pickAction": "\u0412\u044B\u0431\u0435\u0440\u0438\u0442\u0435 \u0434\u0435\u0439\u0441\u0442\u0432\u0438\u0435 \u0441 \u0442\u0430\u0431\u043B\u0438\u0446\u0435\u0439",
  // Settings
  "setting.convertOnPaste.name": "\u041F\u0440\u0435\u043E\u0431\u0440\u0430\u0437\u043E\u0432\u044B\u0432\u0430\u0442\u044C \u043F\u0440\u0438 \u0432\u0441\u0442\u0430\u0432\u043A\u0435",
  "setting.convertOnPaste.desc": "\u041F\u0440\u0435\u0432\u0440\u0430\u0449\u0430\u0435\u0442 \u044F\u0447\u0435\u0439\u043A\u0438, \u0441\u043A\u043E\u043F\u0438\u0440\u043E\u0432\u0430\u043D\u043D\u044B\u0435 \u0438\u0437 \u044D\u043B\u0435\u043A\u0442\u0440\u043E\u043D\u043D\u043E\u0439 \u0442\u0430\u0431\u043B\u0438\u0446\u044B, \u0432 \u0442\u0430\u0431\u043B\u0438\u0446\u0443 \u043F\u0440\u0438 \u043E\u0431\u044B\u0447\u043D\u043E\u0439 \u0432\u0441\u0442\u0430\u0432\u043A\u0435. \u0415\u0441\u043B\u0438 \u0432\u044B\u043A\u043B\u044E\u0447\u0435\u043D\u043E, \u0438\u0441\u043F\u043E\u043B\u044C\u0437\u0443\u0439\u0442\u0435 \u043A\u043E\u043C\u0430\u043D\u0434\u0443 \xAB\u0412\u0441\u0442\u0430\u0432\u0438\u0442\u044C \u043A\u0430\u043A \u0442\u0430\u0431\u043B\u0438\u0446\u0443\xBB.",
  "setting.firstRowIsHeader.name": "\u041F\u0435\u0440\u0432\u0430\u044F \u0441\u0442\u0440\u043E\u043A\u0430 \u2014 \u0437\u0430\u0433\u043E\u043B\u043E\u0432\u043E\u043A",
  "setting.firstRowIsHeader.desc": "\u0418\u0441\u043F\u043E\u043B\u044C\u0437\u0443\u0435\u0442 \u043F\u0435\u0440\u0432\u0443\u044E \u0441\u043A\u043E\u043F\u0438\u0440\u043E\u0432\u0430\u043D\u043D\u0443\u044E \u0441\u0442\u0440\u043E\u043A\u0443 \u043A\u0430\u043A \u0437\u0430\u0433\u043E\u043B\u043E\u0432\u043E\u043A \u0442\u0430\u0431\u043B\u0438\u0446\u044B. \u0415\u0441\u043B\u0438 \u0432\u044B\u043A\u043B\u044E\u0447\u0435\u043D\u043E, \u0441\u0442\u0440\u043E\u043A\u0430 \u0437\u0430\u0433\u043E\u043B\u043E\u0432\u043A\u0430 \u043E\u0441\u0442\u0430\u0451\u0442\u0441\u044F \u043F\u0443\u0441\u0442\u043E\u0439.",
  "setting.alignNumbers.name": "\u0412\u044B\u0440\u0430\u0432\u043D\u0438\u0432\u0430\u0442\u044C \u0447\u0438\u0441\u043B\u0430 \u043F\u043E \u043F\u0440\u0430\u0432\u043E\u043C\u0443 \u043A\u0440\u0430\u044E",
  "setting.alignNumbers.desc": "\u0412\u044B\u0440\u0430\u0432\u043D\u0438\u0432\u0430\u0435\u0442 \u0441\u0442\u043E\u043B\u0431\u0435\u0446 \u043F\u043E \u043F\u0440\u0430\u0432\u043E\u043C\u0443 \u043A\u0440\u0430\u044E, \u0435\u0441\u043B\u0438 \u043A\u0430\u0436\u0434\u0430\u044F \u0435\u0433\u043E \u044F\u0447\u0435\u0439\u043A\u0430 \u043D\u0438\u0436\u0435 \u0437\u0430\u0433\u043E\u043B\u043E\u0432\u043A\u0430 \u2014 \u0447\u0438\u0441\u043B\u043E.",
  "setting.padColumns.name": "\u0412\u044B\u0440\u0430\u0432\u043D\u0438\u0432\u0430\u0442\u044C \u0441\u0442\u043E\u043B\u0431\u0446\u044B",
  "setting.padColumns.desc": "\u0414\u043E\u043F\u043E\u043B\u043D\u044F\u0435\u0442 \u044F\u0447\u0435\u0439\u043A\u0438 \u043F\u0440\u043E\u0431\u0435\u043B\u0430\u043C\u0438, \u0447\u0442\u043E\u0431\u044B \u0441\u0442\u043E\u043B\u0431\u0446\u044B \u0432\u044B\u0441\u0442\u0440\u0430\u0438\u0432\u0430\u043B\u0438\u0441\u044C \u0432 \u0440\u0435\u0434\u0430\u043A\u0442\u043E\u0440\u0435. \u0415\u0441\u043B\u0438 \u0432\u044B\u043A\u043B\u044E\u0447\u0435\u043D\u043E, \u0442\u0430\u0431\u043B\u0438\u0446\u044B \u043A\u043E\u043C\u043F\u0430\u043A\u0442\u043D\u044B\u0435.",
  "setting.defaultAlign.name": "\u0412\u044B\u0440\u0430\u0432\u043D\u0438\u0432\u0430\u043D\u0438\u0435 \u0441\u0442\u043E\u043B\u0431\u0446\u043E\u0432 \u043F\u043E \u0443\u043C\u043E\u043B\u0447\u0430\u043D\u0438\u044E",
  "setting.defaultAlign.desc": "\u0412\u044B\u0440\u0430\u0432\u043D\u0438\u0432\u0430\u043D\u0438\u0435 \u0441\u0442\u043E\u043B\u0431\u0446\u043E\u0432, \u043D\u0435 \u0441\u043E\u0434\u0435\u0440\u0436\u0430\u0449\u0438\u0445 \u0447\u0438\u0441\u043B\u0430, \u043F\u0440\u0438 \u043F\u0440\u0435\u043E\u0431\u0440\u0430\u0437\u043E\u0432\u0430\u043D\u0438\u0438 \u0442\u0435\u043A\u0441\u0442\u0430 \u0432 \u0442\u0430\u0431\u043B\u0438\u0446\u0443. \u0421\u0442\u043E\u043B\u0431\u0446\u044B \u0441 \u0447\u0438\u0441\u043B\u0430\u043C\u0438 \u043E\u0441\u0442\u0430\u044E\u0442\u0441\u044F \u0432\u044B\u0440\u043E\u0432\u043D\u0435\u043D\u043D\u044B\u043C\u0438 \u043F\u043E \u043F\u0440\u0430\u0432\u043E\u043C\u0443 \u043A\u0440\u0430\u044E, \u043F\u043E\u043A\u0430 \u0432\u043A\u043B\u044E\u0447\u0435\u043D\u0430 \u0441\u043E\u043E\u0442\u0432\u0435\u0442\u0441\u0442\u0432\u0443\u044E\u0449\u0430\u044F \u043D\u0430\u0441\u0442\u0440\u043E\u0439\u043A\u0430.",
  "option.alignNone": "\u041D\u0435\u0442",
  "option.alignLeft": "\u041F\u043E \u043B\u0435\u0432\u043E\u043C\u0443 \u043A\u0440\u0430\u044E",
  "option.alignCenter": "\u041F\u043E \u0446\u0435\u043D\u0442\u0440\u0443",
  "option.alignRight": "\u041F\u043E \u043F\u0440\u0430\u0432\u043E\u043C\u0443 \u043A\u0440\u0430\u044E"
};
var ru_default = ru;

// src/locales/zh.ts
var zh = {
  // Commands
  "command.pasteAsTable": "\u7C98\u8D34\u4E3A\u8868\u683C",
  "command.convertSelection": "\u5C06\u6240\u9009\u5185\u5BB9\u8F6C\u6362\u4E3A\u8868\u683C",
  "command.copyForSpreadsheet": "\u590D\u5236\u8868\u683C\u4EE5\u4FBF\u7C98\u8D34\u5230\u7535\u5B50\u8868\u683C",
  "command.insertCsvFile": "\u5C06 CSV \u6587\u4EF6\u63D2\u5165\u4E3A\u8868\u683C",
  "command.copyAsCsv": "\u5C06\u8868\u683C\u590D\u5236\u4E3A CSV",
  "command.saveAsCsv": "\u5C06\u8868\u683C\u4FDD\u5B58\u4E3A CSV \u6587\u4EF6",
  "command.sortAscending": "\u6309\u6B64\u5217\u5347\u5E8F\u6392\u5E8F\u8868\u683C",
  "command.sortDescending": "\u6309\u6B64\u5217\u964D\u5E8F\u6392\u5E8F\u8868\u683C",
  "command.transpose": "\u8F6C\u7F6E\u8868\u683C\uFF08\u884C\u5217\u4E92\u6362\uFF09",
  "command.copyAsRichText": "\u5C06\u8868\u683C\u590D\u5236\u4E3A\u5BCC\u6587\u672C",
  "command.convertJson": "\u5C06 JSON \u6570\u7EC4\u8F6C\u6362\u4E3A\u8868\u683C",
  "command.tableTools": "\u8868\u683C\u5DE5\u5177",
  // Table actions
  "action.insertRowAbove": "\u5728\u4E0A\u65B9\u63D2\u5165\u884C",
  "action.insertRowBelow": "\u5728\u4E0B\u65B9\u63D2\u5165\u884C",
  "action.deleteRow": "\u5220\u9664\u884C",
  "action.moveRowUp": "\u4E0A\u79FB\u884C",
  "action.moveRowDown": "\u4E0B\u79FB\u884C",
  "action.insertColumnLeft": "\u5728\u5DE6\u4FA7\u63D2\u5165\u5217",
  "action.insertColumnRight": "\u5728\u53F3\u4FA7\u63D2\u5165\u5217",
  "action.deleteColumn": "\u5220\u9664\u5217",
  "action.moveColumnLeft": "\u5DE6\u79FB\u5217",
  "action.moveColumnRight": "\u53F3\u79FB\u5217",
  "action.alignLeft": "\u5217\u5DE6\u5BF9\u9F50",
  "action.alignCenter": "\u5217\u5C45\u4E2D\u5BF9\u9F50",
  "action.alignRight": "\u5217\u53F3\u5BF9\u9F50",
  "action.alignNone": "\u6E05\u9664\u5217\u5BF9\u9F50",
  "menu.insertRowBelow": "\u8868\u683C\uFF1A\u5728\u4E0B\u65B9\u63D2\u5165\u884C",
  "menu.deleteRow": "\u8868\u683C\uFF1A\u5220\u9664\u884C",
  "menu.insertColumnRight": "\u8868\u683C\uFF1A\u5728\u53F3\u4FA7\u63D2\u5165\u5217",
  "menu.deleteColumn": "\u8868\u683C\uFF1A\u5220\u9664\u5217",
  "menu.moreTools": "\u8868\u683C\uFF1A\u66F4\u591A\u5DE5\u5177\u2026",
  // Counts
  "count.rows.one": "1 \u884C",
  "count.rows.other": "{count} \u884C",
  "count.columns.one": "1 \u5217",
  "count.columns.other": "{count} \u5217",
  // Notices
  "notice.noDelimitedFiles": "\u6B64\u4ED3\u5E93\u4E2D\u6CA1\u6709 .csv \u6216 .tsv \u6587\u4EF6\u3002",
  "notice.cannotPlaceTable": "\u6B64\u5904\u65E0\u6CD5\u653E\u7F6E\u8868\u683C\uFF1A\u5149\u6807\u4F4D\u4E8E\u4EE3\u7801\u3001\u5C5E\u6027\u6216\u53E6\u4E00\u4E2A\u8868\u683C\u4E2D\u3002",
  "notice.clipboardEmpty": "\u526A\u8D34\u677F\u4E2D\u6CA1\u6709\u53EF\u7528\u6765\u751F\u6210\u8868\u683C\u7684\u6587\u672C\u3002",
  "notice.pastedEmpty": "\u7C98\u8D34\u7684\u5185\u5BB9\u4E2D\u6CA1\u6709\u53EF\u7528\u6765\u751F\u6210\u8868\u683C\u7684\u6587\u672C\u3002",
  "notice.selectionEmpty": "\u6240\u9009\u5185\u5BB9\u4E2D\u6CA1\u6709\u53EF\u7528\u6765\u751F\u6210\u8868\u683C\u7684\u6587\u672C\u3002",
  "notice.fileEmpty": "{file} \u4E2D\u6CA1\u6709\u53EF\u7528\u6765\u751F\u6210\u8868\u683C\u7684\u884C\u3002",
  "notice.inserted": "\u5DF2\u63D2\u5165 {file}\uFF1A{rows}\u3002",
  "notice.saved": "\u5DF2\u5C06 {rows} \u4FDD\u5B58\u5230 {path}\u3002",
  "notice.copied": "\u5DF2\u590D\u5236 {rows}\uFF08\u5171 {columns}\uFF09\u3002{hint}",
  "notice.copiedRich": "\u5DF2\u5C06 {rows} \u590D\u5236\u4E3A\u8868\u683C\u3002\u53EF\u7C98\u8D34\u5230 Docs\u3001Word \u6216\u7535\u5B50\u90AE\u4EF6\u4E2D\u3002",
  "notice.sorted": "\u5DF2\u6392\u5E8F {rows}\u3002",
  "notice.transposed": "\u5DF2\u8F6C\u7F6E {rows}\u3002",
  "notice.alreadyInOrder": "\u8868\u683C\u5DF2\u662F\u8BE5\u987A\u5E8F\u3002",
  "hint.spreadsheet": "\u53EF\u7C98\u8D34\u5230\u4EFB\u4F55\u7535\u5B50\u8868\u683C\u4E2D\u3002",
  "hint.csv": "\u53EF\u7C98\u8D34\u5230\u4EFB\u4F55\u63A5\u53D7 CSV \u7684\u5730\u65B9\u3002",
  "hint.richFallback": "\u6B64\u5904\u65E0\u6CD5\u4F7F\u7528\u5BCC\u6587\u672C\uFF0C\u56E0\u6B64\u5DF2\u590D\u5236\u4E3A\u7EAF\u6587\u672C\u3002",
  // Why a table action cannot run
  "error.rowAboveHeader": "\u884C\u4E0D\u80FD\u653E\u5728\u8868\u5934\u4E0A\u65B9\u3002",
  "error.deleteHeader": "\u8868\u5934\u884C\u4E0D\u80FD\u5220\u9664\u3002",
  "error.deleteLastRow": "\u8868\u683C\u7684\u6700\u540E\u4E00\u884C\u4E0D\u80FD\u5220\u9664\u3002",
  "error.moveHeader": "\u8868\u5934\u884C\u4E0D\u80FD\u79FB\u52A8\u3002",
  "error.rowAlreadyFirst": "\u8BE5\u884C\u5DF2\u662F\u8868\u5934\u4E0B\u65B9\u7684\u7B2C\u4E00\u884C\u3002",
  "error.rowAlreadyLast": "\u8BE5\u884C\u5DF2\u662F\u6700\u540E\u4E00\u884C\u3002",
  "error.deleteLastColumn": "\u8868\u683C\u7684\u6700\u540E\u4E00\u5217\u4E0D\u80FD\u5220\u9664\u3002",
  "error.columnAlreadyFirst": "\u8BE5\u5217\u5DF2\u662F\u7B2C\u4E00\u5217\u3002",
  "error.columnAlreadyLast": "\u8BE5\u5217\u5DF2\u662F\u6700\u540E\u4E00\u5217\u3002",
  "error.noAlignment": "\u8BE5\u5217\u672C\u6765\u5C31\u6CA1\u6709\u5BF9\u9F50\u65B9\u5F0F\u3002",
  "error.alreadyAligned.left": "\u8BE5\u5217\u5DF2\u662F\u5DE6\u5BF9\u9F50\u3002",
  "error.alreadyAligned.center": "\u8BE5\u5217\u5DF2\u662F\u5C45\u4E2D\u5BF9\u9F50\u3002",
  "error.alreadyAligned.right": "\u8BE5\u5217\u5DF2\u662F\u53F3\u5BF9\u9F50\u3002",
  // Modals and pickers
  "modal.paste.intro": "\u8BF7\u5C06\u5355\u5143\u683C\u7C98\u8D34\u5230\u4E0B\u65B9\u7684\u6846\u4E2D\u3002\u5728\u624B\u673A\u6216\u5E73\u677F\u4E0A\uFF0C\u8BF7\u5728\u6846\u4E2D\u957F\u6309\uFF0C\u7136\u540E\u9009\u62E9\u201C\u7C98\u8D34\u201D\u3002",
  "modal.paste.submit": "\u751F\u6210\u8868\u683C",
  "modal.copy.intro": "\u65E0\u6CD5\u5199\u5165\u526A\u8D34\u677F\u3002\u8868\u683C\u5DF2\u5728\u4E0B\u65B9\u9009\u4E2D\uFF1A\u8BF7\u590D\u5236\u5B83\uFF0C\u7136\u540E\u7C98\u8D34\u5230\u4EFB\u4F55\u7535\u5B50\u8868\u683C\u4E2D\u3002",
  "modal.pickFile": "\u9009\u62E9\u8981\u63D2\u5165\u4E3A\u8868\u683C\u7684 CSV \u6216 TSV \u6587\u4EF6",
  "modal.pickAction": "\u9009\u62E9\u8868\u683C\u64CD\u4F5C",
  // Settings
  "setting.convertOnPaste.name": "\u7C98\u8D34\u65F6\u8F6C\u6362",
  "setting.convertOnPaste.desc": "\u6B63\u5E38\u7C98\u8D34\u4ECE\u7535\u5B50\u8868\u683C\u590D\u5236\u7684\u5355\u5143\u683C\u65F6\uFF0C\u5C06\u5176\u8F6C\u6362\u4E3A\u8868\u683C\u3002\u5173\u95ED\u540E\uFF0C\u8BF7\u6539\u7528\u201C\u7C98\u8D34\u4E3A\u8868\u683C\u201D\u547D\u4EE4\u3002",
  "setting.firstRowIsHeader.name": "\u7B2C\u4E00\u884C\u4E3A\u8868\u5934",
  "setting.firstRowIsHeader.desc": "\u5C06\u590D\u5236\u7684\u7B2C\u4E00\u884C\u7528\u4F5C\u8868\u5934\u3002\u5173\u95ED\u540E\uFF0C\u8868\u5934\u884C\u7559\u7A7A\u3002",
  "setting.alignNumbers.name": "\u6570\u5B57\u53F3\u5BF9\u9F50",
  "setting.alignNumbers.desc": "\u5F53\u67D0\u5217\u5728\u8868\u5934\u4EE5\u4E0B\u7684\u6BCF\u4E2A\u5355\u5143\u683C\u90FD\u662F\u6570\u5B57\u65F6\uFF0C\u5C06\u8BE5\u5217\u53F3\u5BF9\u9F50\u3002",
  "setting.padColumns.name": "\u5BF9\u9F50\u5404\u5217",
  "setting.padColumns.desc": "\u7528\u7A7A\u683C\u586B\u5145\u5355\u5143\u683C\uFF0C\u4F7F\u5404\u5217\u5728\u7F16\u8F91\u5668\u4E2D\u5BF9\u9F50\u3002\u5173\u95ED\u540E\uFF0C\u8868\u683C\u4E3A\u7D27\u51D1\u683C\u5F0F\u3002",
  "setting.defaultAlign.name": "\u9ED8\u8BA4\u5217\u5BF9\u9F50\u65B9\u5F0F",
  "setting.defaultAlign.desc": "\u5C06\u6587\u672C\u8F6C\u6362\u4E3A\u8868\u683C\u65F6\uFF0C\u975E\u6570\u5B57\u5217\u7684\u5BF9\u9F50\u65B9\u5F0F\u3002\u542F\u7528\u4E0A\u9762\u7684\u8BBE\u7F6E\u65F6\uFF0C\u6570\u5B57\u5217\u4ECD\u4FDD\u6301\u53F3\u5BF9\u9F50\u3002",
  "option.alignNone": "\u65E0",
  "option.alignLeft": "\u5DE6",
  "option.alignCenter": "\u5C45\u4E2D",
  "option.alignRight": "\u53F3"
};
var zh_default = zh;

// src/i18n.ts
var LOCALES = ["en", "zh", "ja", "ko", "es", "de", "fr", "pt-BR", "ru"];
var CATALOGS = { en: en_default, zh: zh_default, ja: ja_default, ko: ko_default, es: es_default, de: de_default, fr: fr_default, "pt-BR": pt_BR_default, ru: ru_default };
function resolveLocale(code) {
  var _a;
  const wanted = code == null ? void 0 : code.trim().toLowerCase();
  return (_a = LOCALES.find((l) => l.toLowerCase() === wanted)) != null ? _a : null;
}
var LANGUAGE_KEY = "language";
function detectLocale(getLanguage) {
  var _a;
  try {
    const code = getLanguage ? getLanguage() : typeof window === "undefined" ? null : window.localStorage.getItem(LANGUAGE_KEY);
    return (_a = resolveLocale(code)) != null ? _a : "en";
  } catch (e) {
    return "en";
  }
}
var current = detectLocale();
function getLocale() {
  return current;
}
function format(text, vars) {
  if (!vars)
    return text;
  return text.replace(/\{(\w+)\}/g, (whole, name) => name in vars ? String(vars[name]) : whole);
}
function t(key, ...args) {
  const vars = args[0];
  return format(CATALOGS[current][key] || en_default[key], vars);
}

// src/tabletools.ts
function isError(outcome) {
  return "error" in outcome;
}
var blankRow = (columns) => new Array(columns).fill("");
var columnsOf = (table) => table.header.length;
var bodyIndex = (row) => row - 2;
function insertRow(table, row, where) {
  const at = bodyIndex(row);
  if (at < 0 && where === "above")
    return { error: t("error.rowAboveHeader") };
  const index = at < 0 ? 0 : where === "above" ? at : at + 1;
  const body = [...table.body];
  body.splice(index, 0, blankRow(columnsOf(table)));
  return { table: { ...table, body }, row: index + 2, column: 0 };
}
function deleteRow(table, row, column) {
  const at = bodyIndex(row);
  if (at < 0)
    return { error: t("error.deleteHeader") };
  if (table.body.length <= 1)
    return { error: t("error.deleteLastRow") };
  const body = table.body.filter((_, i) => i !== at);
  return { table: { ...table, body }, row: Math.min(at, body.length - 1) + 2, column };
}
function moveRow(table, row, direction, column) {
  const at = bodyIndex(row);
  if (at < 0)
    return { error: t("error.moveHeader") };
  const to = direction === "up" ? at - 1 : at + 1;
  if (to < 0)
    return { error: t("error.rowAlreadyFirst") };
  if (to >= table.body.length)
    return { error: t("error.rowAlreadyLast") };
  const body = [...table.body];
  [body[at], body[to]] = [body[to], body[at]];
  return { table: { ...table, body }, row: to + 2, column };
}
function mapColumns(table, change) {
  return {
    header: change(table.header, ""),
    align: change(table.align, "none"),
    body: table.body.map((cells) => change(cells, ""))
  };
}
function insertColumn(table, column, where, row = 0) {
  const index = where === "left" ? column : column + 1;
  const changed = mapColumns(table, (cells, blank) => {
    const copy = [...cells];
    copy.splice(index, 0, blank);
    return copy;
  });
  return { table: changed, row, column: index };
}
function deleteColumn(table, column, row) {
  if (columnsOf(table) <= 1)
    return { error: t("error.deleteLastColumn") };
  const changed = mapColumns(table, (cells) => cells.filter((_, i) => i !== column));
  return { table: changed, row: Math.max(row, 0), column: Math.min(column, columnsOf(changed) - 1) };
}
function moveColumn(table, column, direction, row) {
  const to = direction === "left" ? column - 1 : column + 1;
  if (to < 0)
    return { error: t("error.columnAlreadyFirst") };
  if (to >= columnsOf(table))
    return { error: t("error.columnAlreadyLast") };
  const changed = mapColumns(table, (cells) => {
    const copy = [...cells];
    [copy[column], copy[to]] = [copy[to], copy[column]];
    return copy;
  });
  return { table: changed, row, column: to };
}
function setAlignment(table, column, align, row) {
  if (table.align[column] === align) {
    return { error: align === "none" ? t("error.noAlignment") : t(`error.alreadyAligned.${align}`) };
  }
  const alignment = [...table.align];
  alignment[column] = align;
  return { table: { ...table, align: alignment }, row, column };
}
function cellStart(line, column) {
  let pipes = 0;
  let code = 0;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === "\\" && (line[i + 1] === "|" || line[i + 1] === "`" && code === 0)) {
      i++;
    } else if (ch === "`") {
      let run = 1;
      while (line[i + run] === "`")
        run++;
      if (code === 0)
        code = codeSpanCloses(line, i + run, run) ? run : 0;
      else if (code === run)
        code = 0;
      i += run - 1;
    } else if (ch === "|" && code === 0) {
      if (pipes === column)
        return Math.min(line.length, line[i + 1] === " " ? i + 2 : i + 1);
      pipes++;
    }
  }
  return line.length;
}

// src/transform.ts
function readTable(lines) {
  const cells = (line) => splitRow(line).map((cell) => cell.trim());
  const header = cells(lines[0]);
  const align = cells(lines[1]).map((cell) => {
    const left = cell.startsWith(":");
    const right = cell.endsWith(":");
    return left && right ? "center" : right ? "right" : left ? "left" : "none";
  });
  const body = lines.slice(2).map(cells);
  const columns = Math.max(header.length, ...body.map((row) => row.length));
  const fill = (row) => [...row, ...new Array(Math.max(0, columns - row.length)).fill("")];
  return {
    header: fill(header),
    align: [...align, ...new Array(Math.max(0, columns - align.length)).fill("none")].slice(0, columns),
    body: body.map(fill)
  };
}
function width2(text) {
  return Array.from(text).length;
}
function writeTable(table, pad = true) {
  const rows = [table.header, ...table.body];
  const widths = table.header.map((_, c) => pad ? Math.max(3, ...rows.map((row) => {
    var _a;
    return width2((_a = row[c]) != null ? _a : "");
  })) : 3);
  const line = (row) => "| " + row.map((cell, c) => {
    if (!pad)
      return cell;
    const space = " ".repeat(Math.max(0, widths[c] - width2(cell)));
    return table.align[c] === "right" ? space + cell : cell + space;
  }).join(" | ") + " |";
  const delimiter = "| " + widths.map((w, c) => {
    switch (table.align[c]) {
      case "left":
        return ":" + "-".repeat(w - 1);
      case "right":
        return "-".repeat(w - 1) + ":";
      case "center":
        return ":" + "-".repeat(Math.max(1, w - 2)) + ":";
      default:
        return "-".repeat(w);
    }
  }).join(" | ") + " |";
  return [line(table.header), delimiter, ...table.body.map(line)];
}
function numberValue(cell) {
  let text = cell.trim().replace(/[\s\u00a0\u202f'’$€£¥₹%]/g, "").replace(/\u2212/g, "-");
  let sign = 1;
  if (/^\(.*\)$/.test(text)) {
    sign = -1;
    text = text.slice(1, -1);
  }
  if (!/^[-+]?[\d.,]*\d(?:[eE][-+]?\d+)?$/.test(text))
    return null;
  const lastDot = text.lastIndexOf(".");
  const lastComma = text.lastIndexOf(",");
  const decimal = lastComma > lastDot ? "," : ".";
  const group = decimal === "," ? "." : ",";
  const at = Math.max(lastDot, lastComma);
  const tail = at >= 0 ? text.slice(at + 1).replace(/[eE].*$/, "") : "";
  const once = text.split(decimal).length === 2;
  const isGroup = at >= 0 && tail.length === 3 && once && !text.includes(group);
  text = isGroup ? text.split(decimal).join("") : text.split(group).join("").replace(decimal, ".");
  const n = Number(text);
  return Number.isFinite(n) ? sign * n : null;
}
var collator = new Intl.Collator(void 0, { numeric: true, sensitivity: "base" });
function sortBody(body, column, descending) {
  const filled = body.map((row) => {
    var _a;
    return (_a = row[column]) != null ? _a : "";
  }).filter((cell) => cell.trim() !== "");
  const numeric = filled.length > 0 && filled.every((cell) => numberValue(cell) !== null);
  const direction = descending ? -1 : 1;
  return body.map((row, index) => ({ row, index })).sort((a, b) => {
    var _a, _b;
    const x = ((_a = a.row[column]) != null ? _a : "").trim();
    const y = ((_b = b.row[column]) != null ? _b : "").trim();
    if (x === "" || y === "")
      return x === y ? a.index - b.index : x === "" ? 1 : -1;
    const order = numeric ? numberValue(x) - numberValue(y) : collator.compare(x.replace(/[*_`~]/g, ""), y.replace(/[*_`~]/g, ""));
    return order !== 0 ? order * direction : a.index - b.index;
  }).map(({ row }) => row);
}
function transpose(table) {
  const rows = [table.header, ...table.body];
  const columns = rows[0].length;
  const swapped = [];
  for (let c = 0; c < columns; c++)
    swapped.push(rows.map((row) => {
      var _a;
      return (_a = row[c]) != null ? _a : "";
    }));
  return {
    header: swapped[0],
    align: swapped[0].map(() => "none"),
    body: swapped.slice(1)
  };
}
function columnAt(line, ch) {
  const before = line.slice(0, ch);
  const cells = splitRow(before + "x");
  return Math.max(0, cells.length - 1);
}

// src/more-link.ts
var MORE_URL = "https://perezamadorluisenrique-gif.github.io/pro/";
var TEXT = {
  en: { name: "More plugins and Pro", desc: "Other plugins by Siulved54, the optional Pro versions and template vaults. Opens a web page.", button: "Open" },
  zh: { name: "\u66F4\u591A\u63D2\u4EF6\u548C Pro \u7248", desc: "Siulved54 \u7684\u5176\u4ED6\u63D2\u4EF6\u3001\u53EF\u9009\u7684 Pro \u7248\u672C\u548C\u6A21\u677F\u5E93\u3002\u5C06\u6253\u5F00\u4E00\u4E2A\u7F51\u9875\u3002", button: "\u6253\u5F00" },
  ja: { name: "\u305D\u306E\u4ED6\u306E\u30D7\u30E9\u30B0\u30A4\u30F3\u3068 Pro", desc: "Siulved54 \u306E\u4ED6\u306E\u30D7\u30E9\u30B0\u30A4\u30F3\u3001\u4EFB\u610F\u306E Pro \u7248\u3001\u30C6\u30F3\u30D7\u30EC\u30FC\u30C8 Vault\u3002Web \u30DA\u30FC\u30B8\u3092\u958B\u304D\u307E\u3059\u3002", button: "\u958B\u304F" },
  ko: { name: "\uB354 \uB9CE\uC740 \uD50C\uB7EC\uADF8\uC778\uACFC Pro", desc: "Siulved54\uC758 \uB2E4\uB978 \uD50C\uB7EC\uADF8\uC778, \uC120\uD0DD\uD615 Pro \uBC84\uC804\uACFC \uD15C\uD50C\uB9BF \uBCF4\uAD00\uD568\uC785\uB2C8\uB2E4. \uC6F9 \uD398\uC774\uC9C0\uAC00 \uC5F4\uB9BD\uB2C8\uB2E4.", button: "\uC5F4\uAE30" },
  es: { name: "M\xE1s plugins y Pro", desc: "Otros plugins de Siulved54, las versiones Pro opcionales y los vaults de plantillas. Abre una p\xE1gina web.", button: "Abrir" },
  de: { name: "Weitere Plugins und Pro", desc: "Weitere Plugins von Siulved54, die optionalen Pro-Versionen und Vorlagen-Vaults. \xD6ffnet eine Webseite.", button: "\xD6ffnen" },
  fr: { name: "Plus de plugins et Pro", desc: "Les autres plugins de Siulved54, les versions Pro facultatives et les coffres de mod\xE8les. Ouvre une page web.", button: "Ouvrir" },
  "pt-BR": { name: "Mais plugins e Pro", desc: "Outros plugins do Siulved54, as vers\xF5es Pro opcionais e os vaults de modelos. Abre uma p\xE1gina da web.", button: "Abrir" },
  ru: { name: "\u0414\u0440\u0443\u0433\u0438\u0435 \u043F\u043B\u0430\u0433\u0438\u043D\u044B \u0438 Pro", desc: "\u0414\u0440\u0443\u0433\u0438\u0435 \u043F\u043B\u0430\u0433\u0438\u043D\u044B Siulved54, \u0434\u043E\u043F\u043E\u043B\u043D\u0438\u0442\u0435\u043B\u044C\u043D\u044B\u0435 \u0432\u0435\u0440\u0441\u0438\u0438 Pro \u0438 \u043D\u0430\u0431\u043E\u0440\u044B \u0448\u0430\u0431\u043B\u043E\u043D\u043E\u0432. \u041E\u0442\u043A\u0440\u044B\u0432\u0430\u0435\u0442 \u0432\u0435\u0431-\u0441\u0442\u0440\u0430\u043D\u0438\u0446\u0443.", button: "\u041E\u0442\u043A\u0440\u044B\u0442\u044C" }
};
function moreText(locale = getLocale()) {
  var _a;
  return (_a = TEXT[locale]) != null ? _a : TEXT.en;
}
function openMore() {
  window.open(MORE_URL, "_blank", "noopener");
}

// main.ts
var OLDER_ICONS = {
  "arrow-down-az": "sort-asc",
  "arrow-up-za": "sort-desc",
  "arrow-down-up": "rotate-cw",
  "between-horizontal-start": "list-plus",
  "between-horizontal-end": "list-plus",
  "between-vertical-start": "columns",
  "between-vertical-end": "columns",
  braces: "curly-braces",
  "clipboard-paste": "clipboard",
  "remove-formatting": "eraser",
  "table-properties": "table"
};
function lucide(name) {
  const older = OLDER_ICONS[name];
  return older && !(0, import_obsidian.getIcon)(name) ? older : name;
}
var ALIGNMENTS = ["none", "left", "center", "right"];
var TABLE_ACTIONS = [
  { id: "insert-row-above", name: t("action.insertRowAbove"), icon: lucide("between-horizontal-start"), run: (t2, r) => insertRow(t2, r, "above") },
  { id: "insert-row-below", name: t("action.insertRowBelow"), icon: lucide("between-horizontal-end"), menu: t("menu.insertRowBelow"), run: (t2, r) => insertRow(t2, r, "below") },
  { id: "delete-row", name: t("action.deleteRow"), icon: lucide("trash-2"), menu: t("menu.deleteRow"), run: (t2, r, c) => deleteRow(t2, r, c) },
  { id: "move-row-up", name: t("action.moveRowUp"), icon: lucide("arrow-up"), run: (t2, r, c) => moveRow(t2, r, "up", c) },
  { id: "move-row-down", name: t("action.moveRowDown"), icon: lucide("arrow-down"), run: (t2, r, c) => moveRow(t2, r, "down", c) },
  { id: "insert-column-left", name: t("action.insertColumnLeft"), icon: lucide("between-vertical-start"), run: (t2, r, c) => insertColumn(t2, c, "left", r) },
  { id: "insert-column-right", name: t("action.insertColumnRight"), icon: lucide("between-vertical-end"), menu: t("menu.insertColumnRight"), run: (t2, r, c) => insertColumn(t2, c, "right", r) },
  { id: "delete-column", name: t("action.deleteColumn"), icon: lucide("trash"), menu: t("menu.deleteColumn"), run: (t2, r, c) => deleteColumn(t2, c, r) },
  { id: "move-column-left", name: t("action.moveColumnLeft"), icon: lucide("arrow-left"), run: (t2, r, c) => moveColumn(t2, c, "left", r) },
  { id: "move-column-right", name: t("action.moveColumnRight"), icon: lucide("arrow-right"), run: (t2, r, c) => moveColumn(t2, c, "right", r) },
  { id: "align-column-left", name: t("action.alignLeft"), icon: lucide("align-left"), run: (t2, r, c) => setAlignment(t2, c, "left", r) },
  { id: "align-column-center", name: t("action.alignCenter"), icon: lucide("align-center"), run: (t2, r, c) => setAlignment(t2, c, "center", r) },
  { id: "align-column-right", name: t("action.alignRight"), icon: lucide("align-right"), run: (t2, r, c) => setAlignment(t2, c, "right", r) },
  { id: "align-column-none", name: t("action.alignNone"), icon: lucide("remove-formatting"), run: (t2, r, c) => setAlignment(t2, c, "none", r) }
];
var DEFAULT_SETTINGS = { convertOnPaste: true, ...DEFAULT_TABLE_OPTIONS };
var SpreadsheetToTablePlugin = class extends import_obsidian.Plugin {
  constructor() {
    super(...arguments);
    this.settings = { ...DEFAULT_SETTINGS };
    /**
     * Until when a paste counts as "paste as plain text". Ctrl/Cmd+Shift+V
     * fires the same paste event as Ctrl/Cmd+V, so the keydown just before it
     * is the only way to tell them apart.
     */
    this.plainPasteUntil = 0;
  }
  async onload() {
    await this.loadSettings();
    this.registerEvent(this.app.workspace.on("editor-paste", (evt, editor) => this.onPaste(evt, editor)));
    this.watchPlainPaste(window);
    this.registerEvent(this.app.workspace.on("window-open", (_popout, win) => this.watchPlainPaste(win)));
    this.addCommand({
      id: "paste-as-table",
      name: t("command.pasteAsTable"),
      icon: lucide("clipboard-paste"),
      editorCallback: (editor) => {
        void this.pasteAsTable(editor);
      }
    });
    this.addCommand({
      id: "convert-selection-to-table",
      name: t("command.convertSelection"),
      icon: lucide("table"),
      editorCheckCallback: (checking, editor) => {
        if (!editor.somethingSelected())
          return false;
        if (!checking)
          this.convertSelection(editor);
        return true;
      }
    });
    this.addCommand({
      id: "copy-table-for-spreadsheet",
      name: t("command.copyForSpreadsheet"),
      icon: lucide("clipboard-copy"),
      editorCheckCallback: (checking, editor) => {
        const rows = this.tableAtCursor(editor);
        if (!rows)
          return false;
        if (!checking)
          void this.copyForSpreadsheet(rows);
        return true;
      }
    });
    this.addCommand({
      id: "insert-csv-file",
      name: t("command.insertCsvFile"),
      icon: lucide("file-spreadsheet"),
      editorCallback: (editor) => {
        const files = this.app.vault.getFiles().filter((file) => /^(csv|tsv)$/i.test(file.extension));
        if (files.length === 0) {
          new import_obsidian.Notice(t("notice.noDelimitedFiles"));
          return;
        }
        if (!this.canPlaceTable(editor)) {
          new import_obsidian.Notice(t("notice.cannotPlaceTable"));
          return;
        }
        new DelimitedFilePicker(this.app, files, (file) => void this.insertFile(editor, file)).open();
      }
    });
    this.addCommand({
      id: "copy-table-as-csv",
      name: t("command.copyAsCsv"),
      icon: lucide("clipboard-list"),
      editorCheckCallback: (checking, editor) => {
        const rows = this.tableAtCursor(editor);
        if (!rows)
          return false;
        if (!checking)
          void this.copyText(toCsv(rows), rows, t("hint.csv"));
        return true;
      }
    });
    this.addCommand({
      id: "save-table-as-csv",
      name: t("command.saveAsCsv"),
      icon: lucide("file-down"),
      editorCheckCallback: (checking, editor, ctx) => {
        const rows = this.tableAtCursor(editor);
        if (!rows || !ctx.file)
          return false;
        if (!checking)
          void this.saveCsv(rows, ctx.file);
        return true;
      }
    });
    this.addCommand({
      id: "sort-table-ascending",
      name: t("command.sortAscending"),
      icon: lucide("arrow-down-az"),
      editorCheckCallback: (checking, editor) => this.reshape(checking, editor, (table, column) => ({ ...table, body: sortBody(table.body, column, false) }), "sorted")
    });
    this.addCommand({
      id: "sort-table-descending",
      name: t("command.sortDescending"),
      icon: lucide("arrow-up-za"),
      editorCheckCallback: (checking, editor) => this.reshape(checking, editor, (table, column) => ({ ...table, body: sortBody(table.body, column, true) }), "sorted")
    });
    this.addCommand({
      id: "transpose-table",
      name: t("command.transpose"),
      icon: lucide("arrow-down-up"),
      editorCheckCallback: (checking, editor) => this.reshape(checking, editor, (table) => transpose(table), "transposed")
    });
    this.addCommand({
      id: "copy-table-as-rich-text",
      name: t("command.copyAsRichText"),
      icon: lucide("clipboard-type"),
      editorCheckCallback: (checking, editor) => {
        const table = this.tableToCopy(editor);
        if (!table)
          return false;
        if (!checking)
          void this.copyRich(table);
        return true;
      }
    });
    this.addCommand({
      id: "convert-json-to-table",
      name: t("command.convertJson"),
      icon: lucide("braces"),
      editorCheckCallback: (checking, editor) => {
        if (!editor.somethingSelected())
          return false;
        const rows = jsonToRows(editor.getSelection());
        if (!rows)
          return false;
        if (!checking)
          this.insertTable(editor, rows);
        return true;
      }
    });
    for (const action of TABLE_ACTIONS) {
      this.addCommand({
        id: action.id,
        name: action.name,
        icon: action.icon,
        editorCheckCallback: (checking, editor) => this.editTable(checking, editor, action)
      });
    }
    this.addCommand({
      id: "table-tools",
      name: t("command.tableTools"),
      icon: lucide("table-properties"),
      editorCheckCallback: (checking, editor) => {
        if (!this.hasTable(editor))
          return false;
        if (!checking)
          this.openTableTools(editor);
        return true;
      }
    });
    this.registerEvent(
      this.app.workspace.on("editor-menu", (menu, editor) => this.addTableMenu(menu, editor))
    );
    this.addSettingTab(new SpreadsheetToTableSettingTab(this.app, this));
  }
  /** The context menu: a few quick table actions and a way to the rest. */
  addTableMenu(menu, editor) {
    if (!this.hasTable(editor))
      return;
    menu.addSeparator();
    for (const action of TABLE_ACTIONS.filter((a) => a.menu !== void 0)) {
      menu.addItem(
        (item) => {
          var _a;
          return item.setSection("table-tools").setTitle((_a = action.menu) != null ? _a : action.name).setIcon(action.icon).onClick(() => this.editTable(false, editor, action));
        }
      );
    }
    menu.addItem(
      (item) => item.setSection("table-tools").setTitle(t("menu.moreTools")).setIcon("table-properties").onClick(() => this.openTableTools(editor))
    );
  }
  openTableTools(editor) {
    new TableToolPicker(this.app, (action) => this.editTable(false, editor, action)).open();
  }
  hasTable(editor) {
    const lines = this.lines(editor);
    const found = findTable(lines, editor.getCursor().line);
    return found !== null && !inCodeOrFrontmatter(lines.slice(0, found.start + 1).join("\n"));
  }
  /**
   * Applies a row or column action to the table under the cursor, as one
   * edit, so one undo puts it back. The table keeps its quote or callout
   * markers and indentation, and the cursor lands in a sensible cell.
   */
  editTable(checking, editor, action) {
    var _a, _b;
    const cursor = editor.getCursor();
    const raw = editor.getValue().split("\n");
    const lines = raw.map(unquote);
    const found = findTable(lines, cursor.line);
    if (!found || inCodeOrFrontmatter(lines.slice(0, found.start + 1).join("\n")))
      return false;
    if (checking)
      return true;
    const markers = raw[found.start].slice(0, raw[found.start].length - lines[found.start].length);
    const indent = (_b = (_a = /^[ \t]*/.exec(lines[found.start])) == null ? void 0 : _a[0]) != null ? _b : "";
    const cursorLine = lines[cursor.line];
    const column = columnAt(cursorLine, cursor.ch - (raw[cursor.line].length - cursorLine.length));
    const table = readTable(lines.slice(found.start, found.end + 1));
    const row = cursor.line - found.start;
    const outcome = action.run(table, row, Math.min(column, table.header.length - 1));
    if (isError(outcome)) {
      new import_obsidian.Notice(outcome.error);
      return true;
    }
    const written = writeTable(outcome.table, this.settings.padColumns);
    const text = written.map((line2) => markers + indent + line2).join("\n");
    const line = found.start + Math.min(Math.max(outcome.row, 0), written.length - 1);
    const ch = markers.length + indent.length + cellStart(written[Math.min(Math.max(outcome.row, 0), written.length - 1)], outcome.column);
    editor.transaction({
      changes: [{ from: { line: found.start, ch: 0 }, to: { line: found.end, ch: raw[found.end].length }, text }],
      selection: { from: { line, ch } }
    });
    return true;
  }
  /**
   * The table to copy: the one the selection holds, or else the one the
   * cursor is in.
   */
  tableToCopy(editor) {
    if (editor.somethingSelected()) {
      const selected = editor.getSelection().split("\n").map(unquote);
      const found2 = findTable(selected, 0);
      if (found2 && found2.start === 0)
        return readTable(selected.slice(0, found2.end + 1));
    }
    const lines = this.lines(editor);
    const found = findTable(lines, editor.getCursor().line);
    if (!found || inCodeOrFrontmatter(lines.slice(0, found.start + 1).join("\n")))
      return null;
    return readTable(lines.slice(found.start, found.end + 1));
  }
  /**
   * Puts the table on the clipboard as HTML, so Docs, Word or an email
   * pastes a real table, with tab-separated text beside it for anything
   * that only takes text.
   */
  async copyRich(table) {
    const rows = tableToPlainRows(table);
    const plain = toTsv(rows);
    try {
      if (typeof ClipboardItem === "undefined")
        throw new Error("no ClipboardItem");
      await navigator.clipboard.write([
        new ClipboardItem({
          "text/html": new Blob([tableToHtml(table)], { type: "text/html" }),
          "text/plain": new Blob([plain], { type: "text/plain" })
        })
      ]);
    } catch (e) {
      await this.copyText(plain, rows, t("hint.richFallback"));
      return;
    }
    new import_obsidian.Notice(t("notice.copiedRich", { rows: rowsLabel(rows.length) }));
  }
  /**
   * Rewrites the table under the cursor in one edit, so one undo puts it
   * back. Its quote or callout markers and its indentation are kept.
   */
  reshape(checking, editor, change, verb) {
    var _a, _b;
    const cursor = editor.getCursor();
    const raw = editor.getValue().split("\n");
    const lines = raw.map(unquote);
    const found = findTable(lines, cursor.line);
    if (!found || inCodeOrFrontmatter(lines.slice(0, found.start + 1).join("\n")))
      return false;
    if (checking)
      return true;
    const markers = raw[found.start].slice(0, raw[found.start].length - lines[found.start].length);
    const indent = (_b = (_a = /^[ \t]*/.exec(lines[found.start])) == null ? void 0 : _a[0]) != null ? _b : "";
    const cursorLine = lines[cursor.line];
    const column = columnAt(cursorLine, cursor.ch - (raw[cursor.line].length - cursorLine.length));
    const table = readTable(lines.slice(found.start, found.end + 1));
    const text = writeTable(change(table, column), this.settings.padColumns).map((line) => markers + indent + line).join("\n");
    const from = { line: found.start, ch: 0 };
    const to = { line: found.end, ch: raw[found.end].length };
    if (editor.getRange(from, to) === text) {
      new import_obsidian.Notice(t("notice.alreadyInOrder"));
      return true;
    }
    editor.transaction({ changes: [{ from, to, text }] });
    new import_obsidian.Notice(t(`notice.${verb}`, { rows: rowsLabel(table.body.length) }));
    return true;
  }
  async insertFile(editor, file) {
    const rows = readDelimitedFile(await this.app.vault.read(file), file.extension);
    if (!rows) {
      new import_obsidian.Notice(t("notice.fileEmpty", { file: file.name }));
      return;
    }
    this.insertTable(editor, rows);
    new import_obsidian.Notice(t("notice.inserted", { file: file.name, rows: rowsLabel(rows.length) }));
  }
  /**
   * Writes the table to a `.csv` next to the note, named after it, without
   * overwriting anything already there.
   */
  async saveCsv(rows, note) {
    const folder = note.parent && !note.parent.isRoot() ? note.parent.path + "/" : "";
    let path = (0, import_obsidian.normalizePath)(`${folder}${note.basename}.csv`);
    for (let n = 2; this.app.vault.getAbstractFileByPath(path); n++) {
      path = (0, import_obsidian.normalizePath)(`${folder}${note.basename} ${n}.csv`);
    }
    await this.app.vault.create(path, toCsv(rows));
    new import_obsidian.Notice(t("notice.saved", { rows: rowsLabel(rows.length), path }));
  }
  async loadSettings() {
    const stored = await this.loadData();
    this.settings = { ...DEFAULT_SETTINGS, ...stored };
    if (!ALIGNMENTS.includes(this.settings.defaultAlign))
      this.settings.defaultAlign = "none";
  }
  async saveSettings() {
    await this.saveData(this.settings);
  }
  /** Notes a Ctrl/Cmd+Shift+V in this window, before the paste it starts. */
  watchPlainPaste(win) {
    this.registerDomEvent(
      win,
      "keydown",
      (evt) => {
        if ((evt.ctrlKey || evt.metaKey) && evt.shiftKey && evt.key.toLowerCase() === "v") {
          this.plainPasteUntil = Date.now() + 1e3;
        }
      },
      { capture: true }
    );
  }
  /**
   * An ordinary paste. Only cells copied from a spreadsheet are taken over;
   * anything else, and anything pasted into code or the frontmatter, is left
   * to Obsidian exactly as before.
   */
  onPaste(evt, editor) {
    var _a, _b;
    if (!this.settings.convertOnPaste || evt.defaultPrevented)
      return;
    if (Date.now() < this.plainPasteUntil) {
      this.plainPasteUntil = 0;
      return;
    }
    if (editor.listSelections().length !== 1)
      return;
    const rows = spreadsheetRows((_b = (_a = evt.clipboardData) == null ? void 0 : _a.getData("text/plain")) != null ? _b : "");
    if (!rows || !this.canPlaceTable(editor))
      return;
    evt.preventDefault();
    this.insertTable(editor, rows);
  }
  /**
   * Reads the clipboard and inserts it as a table whatever it holds: tabs,
   * commas or semicolons between cells, or one cell per line.
   */
  async pasteAsTable(editor) {
    let text = "";
    try {
      text = await navigator.clipboard.readText();
    } catch (e) {
    }
    if (text === "") {
      new PasteBox(this.app, (pasted) => this.insertDelimited(editor, pasted, "pasted")).open();
      return;
    }
    this.insertDelimited(editor, text, "clipboard");
  }
  insertDelimited(editor, text, source) {
    const read = readAnyDelimited(text);
    if (!read) {
      new import_obsidian.Notice(source === "pasted" ? t("notice.pastedEmpty") : t("notice.clipboardEmpty"));
      return;
    }
    this.insertTable(editor, read.rows);
  }
  convertSelection(editor) {
    const read = readAnyDelimited(editor.getSelection());
    if (!read) {
      new import_obsidian.Notice(t("notice.selectionEmpty"));
      return;
    }
    this.insertTable(editor, read.rows);
  }
  /** Whether the cursor is somewhere a table can go. */
  canPlaceTable(editor) {
    const from = editor.getCursor("from");
    if (inCodeOrFrontmatter(editor.getRange({ line: 0, ch: 0 }, from)))
      return false;
    return findTable(this.lines(editor), from.line) === null;
  }
  /**
   * Replaces the selection with the table, as one edit, so one undo takes it
   * out again.
   */
  insertTable(editor, rows) {
    const from = editor.getCursor("from");
    const to = editor.getCursor("to");
    const lastLine = editor.lastLine();
    const text = placeBlock(
      toMarkdownTable(rows, this.settings),
      editor.getLine(from.line).slice(0, from.ch),
      editor.getLine(to.line).slice(to.ch),
      from.line > 0 ? editor.getLine(from.line - 1) : null,
      to.line < lastLine ? editor.getLine(to.line + 1) : null
    );
    editor.replaceSelection(text);
  }
  /** The note's lines, with quote and callout markers set aside, so a table in a callout is found too. */
  lines(editor) {
    return editor.getValue().split("\n").map(unquote);
  }
  tableAtCursor(editor) {
    const cursor = editor.getCursor();
    const lines = this.lines(editor);
    const table = findTable(lines, cursor.line);
    if (!table)
      return null;
    if (inCodeOrFrontmatter(lines.slice(0, table.start + 1).join("\n")))
      return null;
    return tableRows(lines.slice(table.start, table.end + 1));
  }
  async copyForSpreadsheet(rows) {
    await this.copyText(toTsv(rows), rows, t("hint.spreadsheet"));
  }
  async copyText(text, rows, hint) {
    try {
      await navigator.clipboard.writeText(text);
    } catch (e) {
      new CopyBox(this.app, text).open();
      return;
    }
    const columns = Math.max(...rows.map((row) => row.length));
    new import_obsidian.Notice(t("notice.copied", { rows: rowsLabel(rows.length), columns: columnsLabel(columns), hint }));
  }
};
var PasteBox = class extends import_obsidian.Modal {
  constructor(app, onText) {
    super(app);
    this.onText = onText;
  }
  onOpen() {
    this.titleEl.setText(t("command.pasteAsTable"));
    this.contentEl.createEl("p", {
      text: t("modal.paste.intro")
    });
    const box = this.contentEl.createEl("textarea");
    box.rows = 6;
    box.addEventListener("paste", (evt) => {
      var _a, _b;
      const text = (_b = (_a = evt.clipboardData) == null ? void 0 : _a.getData("text/plain")) != null ? _b : "";
      if (text === "")
        return;
      evt.preventDefault();
      this.finish(text);
    });
    new import_obsidian.Setting(this.contentEl).addButton(
      (button) => button.setButtonText(t("modal.paste.submit")).setCta().onClick(() => this.finish(box.value))
    );
    box.focus();
  }
  finish(text) {
    this.close();
    this.onText(text);
  }
  onClose() {
    this.contentEl.empty();
  }
};
var DelimitedFilePicker = class extends import_obsidian.FuzzySuggestModal {
  constructor(app, files, onPick) {
    super(app);
    this.files = files;
    this.onPick = onPick;
    this.setPlaceholder(t("modal.pickFile"));
  }
  getItems() {
    return [...this.files].sort((a, b) => b.stat.mtime - a.stat.mtime);
  }
  getItemText(file) {
    return file.path;
  }
  onChooseItem(file) {
    this.onPick(file);
  }
};
var TableToolPicker = class extends import_obsidian.FuzzySuggestModal {
  constructor(app, onPick) {
    super(app);
    this.onPick = onPick;
    this.setPlaceholder(t("modal.pickAction"));
  }
  getItems() {
    return TABLE_ACTIONS;
  }
  getItemText(action) {
    return action.name;
  }
  onChooseItem(action) {
    this.onPick(action);
  }
};
var CopyBox = class extends import_obsidian.Modal {
  constructor(app, text) {
    super(app);
    this.text = text;
  }
  onOpen() {
    this.titleEl.setText(t("command.copyForSpreadsheet"));
    this.contentEl.createEl("p", {
      text: t("modal.copy.intro")
    });
    const box = this.contentEl.createEl("textarea");
    box.rows = 6;
    box.readOnly = true;
    box.value = this.text;
    box.focus();
    box.select();
  }
  onClose() {
    this.contentEl.empty();
  }
};
var rowsLabel = (n) => n === 1 ? t("count.rows.one") : t("count.rows.other", { count: n });
var columnsLabel = (n) => n === 1 ? t("count.columns.one") : t("count.columns.other", { count: n });
var SETTINGS = [
  { key: "convertOnPaste", name: t("setting.convertOnPaste.name"), desc: t("setting.convertOnPaste.desc") },
  { key: "firstRowIsHeader", name: t("setting.firstRowIsHeader.name"), desc: t("setting.firstRowIsHeader.desc") },
  { key: "alignNumbers", name: t("setting.alignNumbers.name"), desc: t("setting.alignNumbers.desc") },
  { key: "padColumns", name: t("setting.padColumns.name"), desc: t("setting.padColumns.desc") }
];
var ALIGN_SETTING = {
  name: t("setting.defaultAlign.name"),
  desc: t("setting.defaultAlign.desc"),
  options: {
    none: t("option.alignNone"),
    left: t("option.alignLeft"),
    center: t("option.alignCenter"),
    right: t("option.alignRight")
  }
};
var SpreadsheetToTableSettingTab = class extends import_obsidian.PluginSettingTab {
  constructor(app, plugin) {
    super(app, plugin);
    this.plugin = plugin;
  }
  /**
   * The settings, described rather than drawn, so Obsidian 1.13 and later
   * renders them itself and finds them in the settings search. Older
   * versions do not know this method and call `display()` instead.
   */
  getSettingDefinitions() {
    return [
      ...SETTINGS.map((row) => ({
        name: row.name,
        desc: row.desc,
        control: { type: "toggle", key: row.key, defaultValue: DEFAULT_SETTINGS[row.key] }
      })),
      {
        name: ALIGN_SETTING.name,
        desc: ALIGN_SETTING.desc,
        control: {
          type: "dropdown",
          key: "defaultAlign",
          defaultValue: DEFAULT_SETTINGS.defaultAlign,
          options: ALIGN_SETTING.options
        }
      },
      { name: moreText().name, desc: moreText().desc, action: () => openMore() }
    ];
  }
  getControlValue(key) {
    return this.plugin.settings[key];
  }
  async setControlValue(key, value) {
    if (key === "defaultAlign") {
      this.plugin.settings.defaultAlign = ALIGNMENTS.includes(value) ? value : "none";
    } else {
      Object.assign(this.plugin.settings, { [key]: value === true });
    }
    await this.plugin.saveSettings();
  }
  /** The pre-1.13 rendering; a current Obsidian never calls it. */
  display() {
    const { containerEl } = this;
    containerEl.empty();
    for (const row of SETTINGS) {
      new import_obsidian.Setting(containerEl).setName(row.name).setDesc(row.desc).addToggle((toggle) => {
        toggle.setValue(this.plugin.settings[row.key]).onChange((value) => this.setControlValue(row.key, value));
      });
    }
    new import_obsidian.Setting(containerEl).setName(ALIGN_SETTING.name).setDesc(ALIGN_SETTING.desc).addDropdown((dropdown) => {
      dropdown.addOptions(ALIGN_SETTING.options).setValue(this.plugin.settings.defaultAlign).onChange((value) => this.setControlValue("defaultAlign", value));
    });
    new import_obsidian.Setting(containerEl).setName(moreText().name).setDesc(moreText().desc).addButton((b) => b.setButtonText(moreText().button).onClick(() => openMore()));
  }
};

/* nosourcemap */