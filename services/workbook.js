"use strict";
const XLSX = require("xlsx");
const CFB = require("cfb");
const fs = require("node:fs");
const path = require("node:path");

function cellText(cell) {
  if (!cell) return "";
  let v = cell.w != null ? cell.w : cell.v;
  if (v == null) return "";
  if (typeof v === "boolean") v = v ? "TRUE" : "FALSE";
  return String(v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").trim();
}

function parseWorkbook(wb, fileName) {
  const sheets = [];
  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    if (!ws || !ws["!ref"]) {
      sheets.push({ name, ref: "", merges: [], cells: [] });
      continue;
    }
    const range = XLSX.utils.decode_range(ws["!ref"]);
    const merges = (ws["!merges"] || []).map((m) => XLSX.utils.encode_range(m));
    const cells = [];
    for (let r = range.s.r; r <= range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const t = cellText(ws[addr]);
        if (t) cells.push({ addr, text: t });
      }
    }
    sheets.push({ name, ref: ws["!ref"], merges, cells });
  }
  return { fileName, sheets };
}

function readWorkbookFile(filePath) {
  const wb = XLSX.readFile(filePath, { cellDates: false, cellFormula: false, cellText: true });
  return parseWorkbook(wb, path.basename(filePath));
}

function cellMap(sheet) {
  if (sheet._map) return sheet._map;
  const map = new Map();
  for (const c of sheet.cells) map.set(c.addr, c.text);
  sheet._map = map;
  return map;
}

// 将坐标映射到合并区左上角
function anchorAddr(sheet, addr) {
  for (const range of sheet.merges || []) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(range);
    if (!m) continue;
    const s = XLSX.utils.decode_cell(m[1] + m[2]);
    const e = XLSX.utils.decode_cell(m[3] + m[4]);
    const cur = XLSX.utils.decode_cell(addr);
    if (cur.r >= s.r && cur.r <= e.r && cur.c >= s.c && cur.c <= e.c) {
      return m[1] + m[2];
    }
  }
  return addr;
}

function getCellText(sheet, addr) {
  const map = cellMap(sheet);
  const a = (addr || "").toUpperCase();
  const anchor = anchorAddr(sheet, a);
  return map.get(anchor) || map.get(a) || "";
}

// 用用户在应用内修改后的文本覆盖工作表内容，返回新的 sheet 对象（不改原文件、不复用缓存 map）
function applyOverrides(sheet, overrides) {
  if (!overrides || typeof overrides !== "object") return sheet;
  const entries = Object.entries(overrides).filter(([k]) => /^[A-Z]{1,3}\d{1,5}$/.test(String(k).toUpperCase()));
  if (!entries.length) return sheet;
  const map = new Map();
  for (const c of sheet.cells || []) map.set(String(c.addr).toUpperCase(), c.text == null ? "" : String(c.text));
  let changed = false;
  for (const [k, raw] of entries) {
    const addr = String(k).toUpperCase();
    const val = String(raw == null ? "" : raw).replace(/\r\n?/g, "\n").trim();
    if (!val) {
      if (map.has(addr)) {
        map.delete(addr);
        changed = true;
      }
    } else if (map.get(addr) !== val) {
      map.set(addr, val);
      changed = true;
    }
  }
  if (!changed) return sheet;
  const cells = [...map.entries()]
    .map(([addr, text]) => ({ addr, text }))
    .sort((a, b) => {
      const x = XLSX.utils.decode_cell(a.addr);
      const y = XLSX.utils.decode_cell(b.addr);
      return x.r - y.r || x.c - y.c;
    });
  const { _map, ...rest } = sheet;
  return { ...rest, cells };
}

function xmlUnesc(s) {
  return String(s)
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
    .replace(/&amp;/g, "&");
}

function xmlEsc(s) {
  return String(s)
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function tagAttrs(tag) {
  const out = {};
  const body = String(tag).replace(/^<\/?[^\s/>]+/, "").replace(/\/?>$/, "");
  const re = /([A-Za-z_][\w:.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m;
  while ((m = re.exec(body))) out[m[1]] = xmlUnesc(m[2] != null ? m[2] : m[3]);
  return out;
}

function resolveSheetPath(workbookXml, relsXml, sheetName) {
  const sheetTags = workbookXml.match(/<sheet\b[^>]*\/?>/g) || [];
  let rid = "";
  for (const tag of sheetTags) {
    const a = tagAttrs(tag);
    if ((a.name || "") === sheetName) {
      rid = a["r:id"] || a.id || "";
      break;
    }
  }
  if (!rid) throw new Error(`原 Excel 中找不到工作表「${sheetName}」`);
  const relTags = relsXml.match(/<Relationship\b[^>]*\/?>/g) || [];
  let target = "";
  for (const tag of relTags) {
    const a = tagAttrs(tag);
    if ((a.Id || a.id) === rid) {
      target = a.Target || "";
      break;
    }
  }
  if (!target) throw new Error(`原 Excel 中无法解析工作表「${sheetName}」的位置`);
  if (target.startsWith("/")) return target.slice(1);
  return path.posix.normalize(path.posix.join("xl", target));
}

function buildCellXml(origOpenTag, addr, value) {
  const attrs = [];
  if (origOpenTag) {
    const body = String(origOpenTag).replace(/^<c\b/, "").replace(/\/?>$/, "");
    const re = /([A-Za-z_][\w:.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
    let m;
    while ((m = re.exec(body))) attrs.push([m[1], m[2] != null ? m[2] : m[3]]);
  }
  let s = `<c r="${addr}"`;
  for (const [k, v] of attrs) {
    if (k === "r" || k === "t") continue;
    s += ` ${k}="${v}"`;
  }
  if (value) s += ` t="inlineStr"><is><t xml:space="preserve">${xmlEsc(value)}</t></is></c>`;
  else s += "/>";
  return s;
}

function patchRowXml(rowXml, edits) {
  let openTag = "";
  let inner = "";
  if (/\/>\s*$/.test(rowXml)) {
    openTag = rowXml.replace(/\/>\s*$/, ">");
  } else {
    const om = /^<row\b[^>]*>/.exec(rowXml);
    openTag = om[0];
    inner = rowXml.slice(openTag.length, rowXml.lastIndexOf("</row>"));
  }
  const cellRe = /<c\b[^>]*\/>|<c\b[^>]*>[\s\S]*?<\/c>/g;
  const cells = [];
  let m;
  while ((m = cellRe.exec(inner))) {
    const cellXml = m[0];
    const open = /^<c\b[^>]*?\/?>/.exec(cellXml)[0];
    const addr = String(tagAttrs(open).r || "").toUpperCase();
    cells.push({ addr, xml: cellXml });
  }
  const rest = inner.replace(cellRe, "");
  const done = new Set();
  const out = cells.map((c) => {
    if (c.addr && edits.has(c.addr)) {
      done.add(c.addr);
      return buildCellXml(/^<c\b[^>]*?\/?>/.exec(c.xml)[0], c.addr, edits.get(c.addr).val);
    }
    return c.xml;
  });
  let added = false;
  for (const [addr, e] of edits) {
    if (done.has(addr)) continue;
    added = true;
    out.push(buildCellXml("", addr, e.val));
  }
  if (added) {
    out.sort((a, b) => {
      const ax = XLSX.utils.decode_cell(String(tagAttrs(/^<c\b[^>]*?\/?>/.exec(a)[0]).r || "A1").toUpperCase());
      const bx = XLSX.utils.decode_cell(String(tagAttrs(/^<c\b[^>]*?\/?>/.exec(b)[0]).r || "A1").toUpperCase());
      return ax.r - bx.r || ax.c - bx.c;
    });
  }
  return `${openTag}${out.join("")}${rest}</row>`;
}

// 在 xlsx 内嵌 XML 中就地替换被修改的单元格（保留样式、合并区、图片、其它工作表等全部原样）
function applyOverridesToSheetXml(xml, overrides) {
  const byRow = new Map();
  for (const [rawAddr, rawVal] of Object.entries(overrides || {})) {
    const addr = String(rawAddr).toUpperCase();
    const am = /^([A-Z]{1,3})(\d{1,5})$/.exec(addr);
    if (!am) continue;
    const val = String(rawVal == null ? "" : rawVal).replace(/\r\n?/g, "\n").trim();
    const rowNum = Number(am[2]);
    const col = XLSX.utils.decode_col(am[1]);
    if (!byRow.has(rowNum)) byRow.set(rowNum, new Map());
    byRow.get(rowNum).set(addr, { val, c: col });
  }
  if (!byRow.size) return xml;

  const dimRe = /<dimension\b[^>]*\bref="([^"]+)"[^>]*\/>/;
  const dm = dimRe.exec(xml);
  if (dm) {
    let range = null;
    try {
      range = XLSX.utils.decode_range(dm[1]);
    } catch {}
    if (range) {
      let grow = false;
      for (const rowMap of byRow.values()) {
        for (const addr of rowMap.keys()) {
          const p = XLSX.utils.decode_cell(addr);
          if (p.r < range.s.r) { range.s.r = p.r; grow = true; }
          if (p.c < range.s.c) { range.s.c = p.c; grow = true; }
          if (p.r > range.e.r) { range.e.r = p.r; grow = true; }
          if (p.c > range.e.c) { range.e.c = p.c; grow = true; }
        }
      }
      if (grow) {
        const fixed = dm[0].replace(`ref="${dm[1]}"`, `ref="${XLSX.utils.encode_range(range)}"`);
        xml = xml.slice(0, dm.index) + fixed + xml.slice(dm.index + dm[0].length);
      }
    }
  }

  const selfSd = /<sheetData\b[^>]*\/>/.exec(xml);
  if (selfSd) {
    xml = xml.slice(0, selfSd.index) + "<sheetData></sheetData>" + xml.slice(selfSd.index + selfSd[0].length);
  }
  const om = /<sheetData\b[^>]*>/.exec(xml);
  if (!om) throw new Error("工作表内容结构异常，无法写入");
  const innerStart = om.index + om[0].length;
  const innerEnd = xml.indexOf("</sheetData>", innerStart);
  if (innerEnd < 0) throw new Error("工作表内容结构异常，无法写入");
  const inner = xml.slice(innerStart, innerEnd);

  const rowRe = /<row\b[^>]*\/>|<row\b[^>]*>[\s\S]*?<\/row>/g;
  const rows = [];
  let m;
  while ((m = rowRe.exec(inner))) {
    const num = Number(tagAttrs(/^<row\b[^>]*?\/?>/.exec(m[0])[0]).r || 0);
    rows.push({ start: m.index, end: m.index + m[0].length, xml: m[0], num });
  }
  const existing = new Set(rows.map((r) => r.num));
  const newRows = [...byRow.keys()].filter((r) => !existing.has(r)).sort((a, b) => a - b);
  const buildNewRow = (num) => {
    const edits = byRow.get(num);
    const cells = [...edits.entries()]
      .sort((a, b) => a[1].c - b[1].c)
      .map(([addr, e]) => buildCellXml("", addr, e.val));
    return `<row r="${num}">${cells.join("")}</row>`;
  };
  let out = "";
  let cursor = 0;
  let ni = 0;
  for (const row of rows) {
    while (ni < newRows.length && newRows[ni] < row.num) {
      out += buildNewRow(newRows[ni]);
      ni++;
    }
    out += inner.slice(cursor, row.start);
    out += byRow.has(row.num) ? patchRowXml(row.xml, byRow.get(row.num)) : row.xml;
    cursor = row.end;
  }
  while (ni < newRows.length) {
    out += buildNewRow(newRows[ni]);
    ni++;
  }
  out += inner.slice(cursor);
  return xml.slice(0, innerStart) + out + xml.slice(innerEnd);
}

function exportModifiedFallback(srcPath, sheetName, overrides, outPath) {
  const wb = XLSX.readFile(srcPath, { cellStyles: true });
  const ws = wb.Sheets[sheetName];
  if (!ws) throw new Error(`原 Excel 中找不到工作表「${sheetName}」`);
  let range = ws["!ref"] ? XLSX.utils.decode_range(ws["!ref"]) : null;
  let grew = false;
  for (const [addr, raw] of Object.entries(overrides)) {
    const val = String(raw == null ? "" : raw).replace(/\r\n?/g, "\n").trim();
    if (val) ws[addr] = { t: "s", v: val };
    else delete ws[addr];
    const p = XLSX.utils.decode_cell(addr);
    if (!range) {
      range = { s: { r: p.r, c: p.c }, e: { r: p.r, c: p.c } };
      grew = true;
    } else {
      if (p.r < range.s.r) { range.s.r = p.r; grew = true; }
      if (p.c < range.s.c) { range.s.c = p.c; grew = true; }
      if (p.r > range.e.r) { range.e.r = p.r; grew = true; }
      if (p.c > range.e.c) { range.e.c = p.c; grew = true; }
    }
  }
  if (grew && range) ws["!ref"] = XLSX.utils.encode_range(range);
  XLSX.writeFile(wb, outPath, { bookType: "xlsx" });
  return outPath;
}

// 把应用内修改导出为一份新的 Excel（原文件不动）
function exportModifiedWorkbook(srcPath, sheetName, overrides, outPath) {
  if (!srcPath || !fs.existsSync(srcPath)) throw new Error("原 Excel 文件不存在，无法导出");
  if (!outPath) throw new Error("缺少导出路径");
  if (path.resolve(srcPath).toLowerCase() === path.resolve(outPath).toLowerCase()) {
    throw new Error("不能覆盖原 Excel 文件，请另存为新的文件名");
  }
  const valid = {};
  for (const [k, v] of Object.entries(overrides || {})) {
    const a = String(k).toUpperCase();
    if (/^[A-Z]{1,3}\d{1,5}$/.test(a)) valid[a] = String(v == null ? "" : v);
  }
  if (!Object.keys(valid).length) throw new Error("当前没有修改可导出");
  const buf = fs.readFileSync(srcPath);
  const isZip = buf.length > 4 && buf[0] === 0x50 && buf[1] === 0x4b;
  if (!isZip) return exportModifiedFallback(srcPath, sheetName, valid, outPath);

  const cfb = CFB.read(buf, { type: "buffer" });
  const entryAt = (want) => cfb.FullPaths.findIndex((p) => String(p).replace(/^Root Entry\//, "") === want);
  const wbIdx = entryAt("xl/workbook.xml");
  const relIdx = entryAt("xl/_rels/workbook.xml.rels");
  if (wbIdx < 0 || relIdx < 0) throw new Error("该 Excel 文件结构不受支持，无法写入修改");
  const wbXml = Buffer.from(cfb.FileIndex[wbIdx].content).toString("utf8");
  const relXml = Buffer.from(cfb.FileIndex[relIdx].content).toString("utf8");
  const target = resolveSheetPath(wbXml, relXml, sheetName);
  const sIdx = entryAt(target);
  if (sIdx < 0) throw new Error(`找不到工作表「${sheetName}」的内容文件`);
  const oldXml = Buffer.from(cfb.FileIndex[sIdx].content).toString("utf8");
  const newXml = applyOverridesToSheetXml(oldXml, valid);
  const newBuf = Buffer.from(newXml, "utf8");
  cfb.FileIndex[sIdx].content = newBuf;
  cfb.FileIndex[sIdx].size = newBuf.length;
  const zipped = CFB.write(cfb, { type: "buffer", fileType: "zip", compression: true });
  fs.writeFileSync(outPath, Buffer.from(zipped));
  return outPath;
}

function sheetToText(sheet) {
  const lines = [`### 工作表：${sheet.name}`];
  if (sheet.merges && sheet.merges.length) lines.push(`合并区：${sheet.merges.join(", ")}`);
  for (const c of sheet.cells) {
    const text = c.text.replace(/\r?\n/g, " ⏎ ");
    lines.push(`${c.addr}: ${text}`);
  }
  return lines.join("\n");
}

function isHeaderRow(sheet, row) {
  // “活动次序”表头所在行
  return sheet.cells.some((c) => c.addr === `A${row}` && c.text.replace(/\s+/g, "") === "活动次序");
}

function countActivityRows(sheet) {
  const map = cellMap(sheet);
  // 找到活动次序表头
  let headerRow = 0;
  for (const c of sheet.cells) {
    if (/^A\d+$/.test(c.addr) && c.text.replace(/\s+/g, "") === "活动次序") {
      headerRow = Number(c.addr.slice(1));
      break;
    }
  }
  if (!headerRow) return { headerRow: 0, rows: 0 };
  let rows = 0;
  for (let r = headerRow + 1; r <= headerRow + 200; r++) {
    const a = (map.get(`A${r}`) || "").replace(/\s+/g, "");
    if (!a) continue;
    if (/^4\)?时刻遵守/.test(a) || a.includes("时刻遵守") || a.includes("是否涉及高风险作业")) break;
    if (a === "活动次序") continue;
    rows++;
  }
  return { headerRow, rows };
}

// 识别待审正文工作表
function detectTargetSheet(workbook) {
  const sheets = workbook.sheets;
  const candidates = [];
  for (const s of sheets) {
    if (/风险措施库|变更记录/.test(s.name)) continue;
    const { headerRow, rows } = countActivityRows(s);
    if (headerRow) {
      const isSample = /空白|填写模板/.test(s.name);
      candidates.push({ sheet: s, headerRow, rows, isSample });
    }
  }
  if (!candidates.length) {
    const fallback = sheets.find((s) => s.cells.some((c) => c.text.includes("风险分析")));
    if (fallback) return { sheet: fallback, headerRow: 0, rows: 0, fallback: true };
    throw new Error("未找到包含“活动次序”表头的工作表，无法识别待审正文");
  }
  candidates.sort((a, b) => {
    if (b.rows !== a.rows) return b.rows - a.rows;
    return Number(a.isSample) - Number(b.isSample);
  });
  const best = candidates[0];
  return { sheet: best.sheet, headerRow: best.headerRow, rows: best.rows };
}

// 供前端渲染原文网格：带总行列数与活动行统计（限制最大行列，避免格式空区过大）
function sheetGrid(sheet, opts) {
  const maxRows = (opts && opts.maxRows) || 500;
  const maxCols = (opts && opts.maxCols) || 32;
  const cnt = countActivityRows(sheet);
  let maxR = -1;
  let maxC = -1;
  for (const c of sheet.cells) {
    const rc = XLSX.utils.decode_cell(c.addr);
    if (rc.r > maxR) maxR = rc.r;
    if (rc.c > maxC) maxC = rc.c;
  }
  for (const range of sheet.merges || []) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(range);
    if (!m) continue;
    const s = XLSX.utils.decode_cell(m[1] + m[2]);
    const e = XLSX.utils.decode_cell(m[3] + m[4]);
    if (e.r > maxR) maxR = e.r;
    if (e.c > maxC) maxC = e.c;
  }
  const fullRows = maxR + 1;
  const fullCols = maxC + 1;
  return {
    name: sheet.name,
    ref: sheet.ref || "",
    merges: sheet.merges || [],
    cells: sheet.cells || [],
    rows: Math.min(fullRows, maxRows),
    cols: Math.min(fullCols, maxCols),
    fullRows,
    fullCols,
    truncated: fullRows > maxRows || fullCols > maxCols,
    headerRow: cnt.headerRow,
    activityRows: cnt.rows
  };
}

function buildReferenceText(workbook) {
  const blank = workbook.sheets.find((s) => /空白/.test(s.name) && /工作方法说明书|说明书/.test(s.name)) ||
    workbook.sheets.find((s) => /空白/.test(s.name));
  const library = workbook.sheets.find((s) => /风险措施库/.test(s.name));
  if (!blank) throw new Error("参考基准缺少“工作方法说明书模板（空白）”工作表");
  if (!library) throw new Error("参考基准缺少“承包商施工作业风险措施库”工作表");
  return {
    templateText: sheetToText(blank),
    libraryText: sheetToText(library),
    templateSheet: blank.name,
    librarySheet: library.name
  };
}

module.exports = {
  readWorkbookFile,
  parseWorkbook,
  applyOverrides,
  exportModifiedWorkbook,
  applyOverridesToSheetXml,
  sheetToText,
  getCellText,
  anchorAddr,
  countActivityRows,
  detectTargetSheet,
  sheetGrid,
  buildReferenceText
};
