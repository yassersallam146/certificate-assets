/* Forecast → Excel, in the company's forecast layout:
 *   one sheet per representative  (sn | Customer | devices… | Total)
 *   "All Employees" – one row per account with the employee beside it, Total row
 *   "Statistics" – summary tiles, data bars, heat map and real Excel charts
 * Needs lib/exceljs.min.js (loaded on demand) and window.JSZip (for the charts). */

const C = {
  title: "FFD0CECE",       // grey title block
  head: "FFB4C6E7",        // light blue device headers
  total: "FF5B9BD5",       // blue "Total" cell
  navy: "FF1F3A5F", white: "FFFFFFFF", line: "FF000000",
};
const thin = { style: "thin", color: { argb: C.line } }, med = { style: "medium", color: { argb: C.line } };
const font = (sz = 16, extra = {}) => ({ name: "Calibri", size: sz, bold: true, ...extra });
const fill = argb => ({ type: "pattern", pattern: "solid", fgColor: { argb } });
const col = n => { let s = ""; n++; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };   // 0 → A
const esc = s => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

export async function loadExcelJS() {
  if (window.ExcelJS) return window.ExcelJS;
  await new Promise((ok, bad) => { const s = document.createElement("script"); s.src = "lib/exceljs.min.js"; s.onload = ok; s.onerror = () => bad(new Error("Could not load the Excel tool – check the internet.")); document.head.appendChild(s); });
  return window.ExcelJS;
}

/* title block like the original file: B2 / B3 / B4 */
function titleBlock(ws, a, b, c) {
  const rows = [[2, a, 16, "center"], [3, b, 12, "center"], [4, c, 12, "left"]];
  for (const [r, text, sz, h] of rows) {
    const cell = ws.getCell(`B${r}`);
    cell.value = text; cell.font = font(sz); cell.fill = fill(C.title);
    cell.alignment = { horizontal: h, vertical: "middle" };
    cell.border = { top: thin, left: thin, bottom: thin, right: thin };
  }
  ws.getRow(2).height = 21;
}

/* the main table: sn | name | devices | Total [| Value]  + Total row; returns the last row */
function matrix(ws, top, labels, rows, devs, withValue) {
  // labels: name columns before the devices, e.g. [{ head: "Account Name", key: "name" }, { head: "Employee", key: "rep" }]
  if (typeof labels === "string") labels = [{ head: labels, key: "name" }];
  const L = labels.length;
  const d0 = 1 + L;                                  // first device column (0-based)
  const nC = d0 + devs.length;                       // Total column (0-based)
  const last = withValue ? nC + 1 : nC;
  const head = ["sn", ...labels.map(l => l.head), ...devs.map(d => d.label), "Total", ...(withValue ? ["Value (SAR)"] : [])];
  head.forEach((h, i) => {
    const c = ws.getCell(top, i + 1); c.value = h; c.font = font(); c.alignment = { horizontal: "center", vertical: "middle" };
    if (i >= d0) c.fill = fill(C.head);
    c.border = { top: med, bottom: thin, left: i === 0 ? med : thin, right: i === last ? med : thin };
  });
  ws.getRow(top).height = 21.6;
  rows.forEach((r, k) => {
    const rr = top + 1 + k;
    const vals = [k + 1, ...labels.map(l => r[l.key] ?? ""), ...devs.map(d => r.qty[d.id] || null)];
    vals.forEach((v, i) => { ws.getCell(rr, i + 1).value = v; });
    ws.getCell(rr, nC + 1).value = devs.length ? { formula: `SUM(${col(d0)}${rr}:${col(nC - 1)}${rr})`, result: devs.reduce((s, d) => s + (r.qty[d.id] || 0), 0) } : 0;
    if (withValue) { ws.getCell(rr, nC + 2).value = r.value || null; ws.getCell(rr, nC + 2).numFmt = "#,##0"; }
    for (let i = 0; i <= last; i++) {
      const c = ws.getCell(rr, i + 1); c.font = font(); c.alignment = { horizontal: "center", vertical: "middle" };
      c.border = { top: thin, bottom: thin, left: i === 0 ? med : thin, right: i === last ? med : thin };
    }
    ws.getRow(rr).height = 21;
  });
  const tr = top + 1 + rows.length;
  ws.getCell(tr, 1).value = rows.length + 1;
  ws.getCell(tr, 2).value = "Total";
  if (L > 1) ws.mergeCells(tr, 2, tr, 1 + L);
  for (let i = d0; i <= nC; i++) {
    const Lc = col(i);
    const sum = i < nC ? rows.reduce((s, r) => s + (r.qty[devs[i - d0].id] || 0), 0) : rows.reduce((s, r) => s + devs.reduce((x, d) => x + (r.qty[d.id] || 0), 0), 0);
    ws.getCell(tr, i + 1).value = rows.length ? { formula: `SUM(${Lc}${top + 1}:${Lc}${tr - 1})`, result: sum } : 0;
  }
  if (withValue) { const Lc = col(nC + 1); ws.getCell(tr, nC + 2).value = rows.length ? { formula: `SUM(${Lc}${top + 1}:${Lc}${tr - 1})`, result: rows.reduce((s, r) => s + (r.value || 0), 0) } : 0; ws.getCell(tr, nC + 2).numFmt = "#,##0"; }
  for (let i = 0; i <= last; i++) {
    const c = ws.getCell(tr, i + 1); c.font = font(); c.alignment = { horizontal: "center", vertical: "middle" };
    c.border = { top: thin, bottom: med, left: i === 0 ? med : thin, right: i === last ? med : thin };
  }
  const tc = ws.getCell(tr, 2); tc.fill = fill(C.total); tc.font = font(16, { color: { argb: "FF000000" } });
  ws.getRow(tr).height = 21;
  return tr;
}

/* column widths for Calibri 16 bold (≈1.6 width units per letter) */
function widths(ws, devs, nameW, withValue, titles = []) {
  const nw = Array.isArray(nameW) ? nameW : [nameW];          // one width per name column
  ws.getColumn(1).width = 5;
  nw.forEach((w, i) => { ws.getColumn(2 + i).width = Math.min(60, i ? w : Math.max(w, ...titles.map(t => t.length * 1.15 + 2))); });
  const d0 = 2 + nw.length;
  devs.forEach((d, i) => { ws.getColumn(d0 + i).width = Math.max(8, Math.min(26, d.label.length * 1.6 + 3)); });
  ws.getColumn(d0 + devs.length).width = 10;
  if (withValue) ws.getColumn(d0 + 1 + devs.length).width = 19;
}
const nameWidth = names => Math.max(20, ...names.map(n => n.length * 1.6 + 3));
function printSetup(ws) { ws.pageSetup = { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9,
  margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 } }; }

/**
 * sel: newest forecast of each chosen employee  { by, empCode, accounts:[{name, items:[{id,label,qty,price}]}], createdAt, versions }
 * order: [{id,label}] device order of the app;  period: "Q2 2026 (April · May · June)";  key: "2026-Q2"
 */
export async function forecastWorkbook(sel, order, period, key, dt) {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  wb.creator = "AME"; wb.created = new Date();
  const year = key.slice(0, 4);
  const used = order.filter(d => sel.some(f => f.accounts.some(a => a.items.some(i => i.id === d.id && i.qty))));
  const withValue = sel.some(f => f.accounts.some(a => a.items.some(i => i.price)));
  const repRow = f => {
    const qty = {}; let value = 0;
    f.accounts.forEach(a => a.items.forEach(i => { qty[i.id] = (qty[i.id] || 0) + i.qty; value += (i.price || 0) * i.qty; }));
    return { name: f.by, qty, value };
  };
  const custRows = f => f.accounts.map(a => {
    const qty = {}; let value = 0;
    a.items.forEach(i => { qty[i.id] = (qty[i.id] || 0) + i.qty; value += (i.price || 0) * i.qty; });
    return { name: a.name, qty, value, rep: f.by };
  });
  const reps = sel.map(repRow);
  const totalQty = reps.reduce((s, r) => s + Object.values(r.qty).reduce((x, y) => x + y, 0), 0);
  const totalVal = reps.reduce((s, r) => s + r.value, 0);
  const allCust = sel.flatMap(custRows);

  /* ── All Employees: one row per account, the employee written beside it ── */
  const ws1 = wb.addWorksheet("All Employees", { views: [{ state: "frozen", xSplit: 3, ySplit: 5, showGridLines: false }] });
  titleBlock(ws1, "DEKA", `Forecast ${period}`, `All employees (${sel.length})`);
  const accRows = allCust.map(c => ({ ...c, rep: c.rep }));
  const lastCol = 3 + used.length + 1 + (withValue ? 1 : 0);
  matrix(ws1, 5, [{ head: "Account Name", key: "name" }, { head: "Employee", key: "rep" }], accRows, used, withValue);
  ws1.autoFilter = { from: { row: 5, column: 1 }, to: { row: 5, column: lastCol } };
  widths(ws1, used, [nameWidth(accRows.map(r => r.name).concat(["Account Name"])), nameWidth(accRows.map(r => r.rep).concat(["Employee"]))], withValue,
    [`Forecast ${period}`, `All employees (${sel.length})`]);
  printSetup(ws1);

  /* ── Statistics ── */
  const ws2 = wb.addWorksheet("Statistics", { views: [{ showGridLines: false }] });
  titleBlock(ws2, "DEKA", `Forecast statistics – ${period}`, `Employees: ${sel.length}`);
  ws2.getColumn(1).width = 3; ws2.getColumn(2).width = Math.max(30, `Forecast statistics – ${period}`.length * 1.15 + 2);
  [3, 4, 5, 6].forEach(c => (ws2.getColumn(c).width = 16));
  printSetup(ws2);
  // tiles
  const tiles = [["Employees", sel.length, "FF1F3A5F"], ["Accounts", new Set(allCust.map(c => c.name.trim().toLowerCase())).size, "FF0F766E"],
    ["Devices", totalQty, "FFB45309"], ["Value (SAR)", totalVal || "–", "FF6A1B9A"]];
  tiles.forEach(([t, v, color], i) => {
    const cl = 2 + i;
    const a = ws2.getCell(6, cl), b = ws2.getCell(7, cl);
    a.value = t; b.value = v;
    a.font = { name: "Calibri", size: 11, bold: true, color: { argb: C.white } }; b.font = { name: "Calibri", size: 20, bold: true, color: { argb: C.white } };
    [a, b].forEach(c => { c.fill = fill(color); c.alignment = { horizontal: "center", vertical: "middle" }; });
    if (typeof v === "number" && v > 999) b.numFmt = "#,##0";
  });
  ws2.getRow(7).height = 34;
  // devices table
  const devStats = used.map(d => {
    const q = reps.reduce((s, r) => s + (r.qty[d.id] || 0), 0);
    const v = sel.reduce((s, f) => s + f.accounts.reduce((x, a) => x + a.items.filter(i => i.id === d.id).reduce((y, i) => y + (i.price || 0) * i.qty, 0), 0), 0);
    return { label: d.label, q, v };
  }).sort((a, b) => b.q - a.q);
  const hdr = (r, cols) => cols.forEach((t, i) => { const c = ws2.getCell(r, 2 + i); c.value = t; c.font = font(12, { color: { argb: C.white } });
    c.fill = fill(C.navy); c.alignment = { horizontal: i ? "center" : "left", vertical: "middle" }; c.border = { top: thin, bottom: thin, left: thin, right: thin }; });
  const body = (c, i, fmt) => { c.font = { name: "Calibri", size: 12, bold: i === 0 }; c.alignment = { horizontal: i ? "center" : "left", vertical: "middle" };
    c.border = { top: thin, bottom: thin, left: thin, right: thin }; if (fmt) c.numFmt = fmt; };
  const D0 = 10;
  ws2.getCell(D0 - 1, 2).value = "Devices"; ws2.getCell(D0 - 1, 2).font = font(14);
  hdr(D0, ["Device", "Qty", "Share", "Value (SAR)"]);
  devStats.forEach((d, k) => {
    const r = D0 + 1 + k;
    [d.label, d.q, totalQty ? d.q / totalQty : 0, d.v || null].forEach((v, i) => { const c = ws2.getCell(r, 2 + i); c.value = v; body(c, i, i === 2 ? "0.0%" : i === 3 ? "#,##0" : null); });
  });
  const D1 = D0 + devStats.length;
  // employees table
  const R0 = D1 + 4;
  ws2.getCell(R0 - 1, 2).value = "Employees"; ws2.getCell(R0 - 1, 2).font = font(14);
  hdr(R0, ["Employee", "Accounts", "Devices", "Share", "Value (SAR)"]);
  const repStats = sel.map((f, i) => ({ name: f.by, cust: f.accounts.length, q: Object.values(reps[i].qty).reduce((x, y) => x + y, 0), v: reps[i].value }))
    .sort((a, b) => b.q - a.q);
  repStats.forEach((p, k) => {
    const r = R0 + 1 + k;
    [p.name, p.cust, p.q, totalQty ? p.q / totalQty : 0, p.v || null].forEach((v, i) => { const c = ws2.getCell(r, 2 + i); c.value = v; body(c, i, i === 3 ? "0.0%" : i === 4 ? "#,##0" : null); });
  });
  const R1 = R0 + repStats.length;
  // heat map  representative × device
  const H0 = R1 + 4;
  ws2.getCell(H0 - 1, 2).value = "Employee × Device"; ws2.getCell(H0 - 1, 2).font = font(14);
  hdr(H0, ["Employee", ...devStats.map(d => d.label)]);
  const devById = Object.fromEntries(used.map(d => [d.label, d.id]));
  sel.forEach((f, k) => {
    const r = H0 + 1 + k;
    const c0 = ws2.getCell(r, 2); c0.value = f.by; body(c0, 0);
    devStats.forEach((d, i) => { const c = ws2.getCell(r, 3 + i); c.value = reps[k].qty[devById[d.label]] || 0; body(c, 1); });
  });
  for (let i = 0; i < devStats.length; i++) ws2.getColumn(3 + i).width = Math.max(ws2.getColumn(3 + i).width || 0, devStats[i].label.length * 1.2 + 3, 13);
  const chartCol = Math.max(7, 3 + devStats.length + 1);          // charts start right of the widest table
  const H1 = H0 + sel.length;
  // conditional formats: data bars + heat map
  if (devStats.length) ws2.addConditionalFormatting({ ref: `C${D0 + 1}:C${D1}`, rules: [{ type: "dataBar", minLength: 0, maxLength: 100, gradient: false, cfvo: [{ type: "num", value: 0 }, { type: "max" }], color: { argb: "FF5B9BD5" } }] });
  if (repStats.length) ws2.addConditionalFormatting({ ref: `D${R0 + 1}:D${R1}`, rules: [{ type: "dataBar", minLength: 0, maxLength: 100, gradient: false, cfvo: [{ type: "num", value: 0 }, { type: "max" }], color: { argb: "FFF59E0B" } }] });
  if (devStats.length && sel.length) ws2.addConditionalFormatting({ ref: `C${H0 + 1}:${col(1 + devStats.length)}${H1}`, rules: [{ type: "colorScale",
    cfvo: [{ type: "num", value: 0 }, { type: "max" }], color: [{ argb: "FFFFFFFF" }, { argb: "FF5B9BD5" }] }] });

  /* ── one sheet per representative ── */
  const names = new Set(["All Employees", "Statistics"]);
  sel.forEach(f => {
    let n = (f.by || "Rep").replace(/[\[\]:*?/\\]/g, " ").slice(0, 28).trim() || "Rep", k = n, i = 2;
    while (names.has(k)) k = `${n.slice(0, 25)} ${i++}`;
    names.add(k);
    const ws = wb.addWorksheet(k, { views: [{ showGridLines: false }] });
    titleBlock(ws, "DEKA", `Forecast ${period}`, `Rep Name: ${f.by}`);
    const rows = custRows(f);
    const e = matrix(ws, 5, "Customer", rows, used, withValue);
    const note = ws.getCell(e + 2, 2);
    note.value = `Last update: ${dt(f.createdAt)}${f.versions > 1 ? `  (${f.versions} versions)` : ""}`;
    note.font = { name: "Calibri", size: 11, italic: true, color: { argb: "FF64748B" } };
    widths(ws, used, nameWidth(rows.map(r => r.name)), withValue, [`Forecast ${period}`, `Rep Name: ${f.by}`]);
    printSetup(ws);
  });

  let buf = await wb.xlsx.writeBuffer();
  if (devStats.length && window.JSZip) {
    try { buf = await addCharts(buf, "Statistics", { D0, D1, R0, R1, devStats, repStats, period, chartCol }); }
    catch (e) { console.warn("charts skipped", e); }
  }
  return new File([buf], `DEKA_Forecast_${key}.xlsx`, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

/* ───────── real Excel charts (DrawingML), added to the Statistics sheet ───────── */
function chartXml({ kind, title, sheet, catRef, valRef, cats, vals, color }) {
  const cache = `<c:strCache><c:ptCount val="${cats.length}"/>${cats.map((c, i) => `<c:pt idx="${i}"><c:v>${esc(c)}</c:v></c:pt>`).join("")}</c:strCache>`;
  const ncache = `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join("")}</c:numCache>`;
  const ref = r => `'${sheet.replace(/'/g, "''")}'!${r}`;
  const ser = extra => `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>${esc(title)}</c:v></c:tx>${extra}
    <c:cat><c:strRef><c:f>${ref(catRef)}</c:f>${cache}</c:strRef></c:cat><c:val><c:numRef><c:f>${ref(valRef)}</c:f>${ncache}</c:numRef></c:val></c:ser>`;
  const titleX = `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1300" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="1300" b="1"/><a:t>${esc(title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
  let plot;
  if (kind === "pie") {
    const palette = ["1F3A5F", "5B9BD5", "F59E0B", "0F766E", "6A1B9A", "C62828", "78909C", "B45309", "2E7D32", "AD1457", "00838F", "5D4037"];
    const pts = vals.map((_, i) => `<c:dPt><c:idx val="${i}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${palette[i % palette.length]}"/></a:solidFill></c:spPr></c:dPt>`).join("");
    plot = `<c:pieChart><c:varyColors val="1"/>${ser(pts + `<c:dLbls><c:numFmt formatCode="0%" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:showLeaderLines val="0"/></c:dLbls>`)}<c:firstSliceAng val="0"/></c:pieChart>`;
  } else {
    plot = `<c:barChart><c:barDir val="${kind === "hbar" ? "bar" : "col"}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser(`<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/><c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000" b="1"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>`)}
      <c:gapWidth val="55"/><c:axId val="5001"/><c:axId val="5002"/></c:barChart>
      <c:catAx><c:axId val="5001"/><c:scaling><c:orientation val="${kind === "hbar" ? "maxMin" : "minMax"}"/></c:scaling><c:delete val="0"/><c:axPos val="${kind === "hbar" ? "l" : "b"}"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:crossAx val="5002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>
      <c:valAx><c:axId val="5002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${kind === "hbar" ? "t" : "l"}"/><c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E2E8F0"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="0" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="5001"/><c:crosses val="${kind === "hbar" ? "max" : "autoZero"}"/><c:crossBetween val="between"/><c:majorUnit val="1"/></c:valAx>`;
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<c:roundedCorners val="0"/><c:chart>${titleX}<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>${plot}</c:plotArea>
${kind === "pie" ? `<c:legend><c:legendPos val="r"/><c:overlay val="0"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:legend>` : ""}
<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>
<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:chartSpace>`;
}
function anchor(i, c0, r0, c1, r1) {
  return `<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>${c0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r0}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
<xdr:to><xdr:col>${c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="Chart ${i + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
}
async function addCharts(buf, sheetName, s) {
  const zip = await window.JSZip.loadAsync(buf);
  // find the sheet's file
  const wbXml = await zip.file("xl/workbook.xml").async("string");
  const rid = new RegExp(`<sheet [^>]*name="${sheetName}"[^>]*r:id="(rId\\d+)"`).exec(wbXml)[1];
  const wbRels = await zip.file("xl/_rels/workbook.xml.rels").async("string");
  const target = new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${rid}"`).exec(wbRels);
  const sheetPath = "xl/" + (target[1] || target[2]).replace(/^\/?xl\//, "");
  const sheetFile = sheetPath.split("/").pop();
  const charts = [
    { kind: "col", title: "Devices – total quantity", catRef: `$B$${s.D0 + 1}:$B$${s.D1}`, valRef: `$C$${s.D0 + 1}:$C$${s.D1}`, cats: s.devStats.map(d => d.label), vals: s.devStats.map(d => d.q), color: "1F3A5F" },
    { kind: "pie", title: "Share of each device", catRef: `$B$${s.D0 + 1}:$B$${s.D1}`, valRef: `$C$${s.D0 + 1}:$C$${s.D1}`, cats: s.devStats.map(d => d.label), vals: s.devStats.map(d => d.q) },
    { kind: "hbar", title: "Devices per employee", catRef: `$B$${s.R0 + 1}:$B$${s.R1}`, valRef: `$D$${s.R0 + 1}:$D$${s.R1}`, cats: s.repStats.map(r => r.name), vals: s.repStats.map(r => r.q), color: "F59E0B" },
  ];
  charts.forEach((c, i) => zip.file(`xl/charts/chart${i + 1}.xml`, chartXml({ ...c, sheet: sheetName })));
  // three charts to the right of the tables (columns H → P)
  const h = Math.max(16, s.repStats.length + 6);
  const c0 = s.chartCol, c1 = s.chartCol + 9;
  const places = [[c0, 4, c1, 22], [c0, 23, c1, 41], [c0, 42, c1, 42 + h]];
  zip.file("xl/drawings/drawing1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
${places.map((p, i) => anchor(i, ...p)).join("")}</xdr:wsDr>`);
  zip.file("xl/drawings/_rels/drawing1.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${charts.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${i + 1}.xml"/>`).join("")}</Relationships>`);
  // sheet → drawing
  const relsPath = sheetPath.replace(sheetFile, `_rels/${sheetFile}.rels`);
  let rels = zip.file(relsPath) ? await zip.file(relsPath).async("string")
    : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
  rels = rels.replace("</Relationships>", `<Relationship Id="rIdDraw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>`);
  zip.file(relsPath, rels);
  let xml = await zip.file(sheetPath).async("string");
  if (!/xmlns:r=/.test(xml.slice(0, 600))) xml = xml.replace("<worksheet ", `<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" `);
  const tag = `<drawing r:id="rIdDraw1"/>`;
  // <drawing> belongs right after pageMargins / pageSetup / headerFooter (and before the sheet's own extLst)
  let pos = -1;
  for (const m of xml.matchAll(/<pageMargins[^>]*\/>|<pageSetup[^>]*\/>|<headerFooter[^>]*\/>|<\/headerFooter>|<rowBreaks[\s\S]*?<\/rowBreaks>|<colBreaks[\s\S]*?<\/colBreaks>/g)) pos = m.index + m[0].length;
  if (pos < 0) {                                      // no page settings: before the last (top-level) extLst, or at the end
    const ext = xml.lastIndexOf("<extLst"), close = xml.lastIndexOf("</worksheet>");
    pos = ext > xml.lastIndexOf("</sheetData>") && !/<\/cfRule>|<\/conditionalFormatting>/.test(xml.slice(ext)) ? ext : close;
  }
  xml = xml.slice(0, pos) + tag + xml.slice(pos);
  zip.file(sheetPath, xml);
  let ct = await zip.file("[Content_Types].xml").async("string");
  ct = ct.replace("</Types>", `<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>` +
    charts.map((_, i) => `<Override PartName="/xl/charts/chart${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`).join("") + "</Types>");
  zip.file("[Content_Types].xml", ct);
  return await zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
}
