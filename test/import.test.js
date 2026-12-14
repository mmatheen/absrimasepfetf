import XLSX from "xlsx";
import { readFileSync } from "fs";
import { detectHeaderRow, headersAt, guessMapping, extractRows } from "../src/importer.js";
import { calcLine, DEFAULT_SETTINGS } from "../src/core.js";
const files = process.argv.slice(2);
if (!files.length) { console.log("usage: npm test -- sheet1.xlsx sheet2.xlsx"); }
for (const f of files) {
  const wb = XLSX.read(readFileSync(f));
  for (const sn of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: "" });
    if (!rows.length) continue;
    const h = detectHeaderRow(rows); const hd = headersAt(rows, h);
    const m = guessMapping(rows, h, hd);
    const recs = extractRows(rows, h, m);
    console.log(`\n### ${f.split("/").pop().slice(9, 40)} / ${sn}: header row ${h + 1}, ${recs.length} people`);
    console.log("  map:", hd.map((x, i) => m[i] ? `${x.slice(0, 28)}→${m[i]}` : null).filter(Boolean).join(" | "));
    let bad = 0;
    for (const r of recs) {
      const L = calcLine({ days: r.days ?? "", rate: r.rate ?? 1730, basicOverride: r.basic ?? "", allowances: r.allowances || 0, ot: r.ot || 0, advance: 0, otherDed: r.otherDed || 0, profitOverride: r.profit ?? "", vatRate: 18 }, DEFAULT_SETTINGS);
      const diffs = [];
      if (r.srcEpfEmp !== undefined && Math.abs(r.srcEpfEmp - L.epfEmp) > 1) diffs.push(`epf8 ${r.srcEpfEmp}/${L.epfEmp}`);
      if (r.srcEpfEr !== undefined && Math.abs(r.srcEpfEr - L.epfEr) > 1) diffs.push(`epf12 ${r.srcEpfEr}/${L.epfEr}`);
      if (r.srcNet !== undefined && Math.abs(r.srcNet - L.net) > 1) diffs.push(`net ${r.srcNet}/${L.net}`);
      if (r.srcReceivable !== undefined && Math.abs(r.srcReceivable - L.receivable) > 1) diffs.push(`total ${r.srcReceivable}/${L.receivable}`);
      if (diffs.length) { bad++; if (bad <= 2) console.log("  MISMATCH", r.name, diffs.join(", ")); }
    }
    console.log("  sample:", JSON.stringify(recs[0] || {}).slice(0, 300), ` mismatched rows: ${bad}`);
  }
}
