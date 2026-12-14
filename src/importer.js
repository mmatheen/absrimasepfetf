// Excel import: header detection, column mapping guesses, row extraction, employee matching.
import { num, normNic, normName } from "./core.js";

// Target fields a source column can map to. "sum" fields add up when several columns map to them.
export const FIELDS = [
  { key: "", label: "— Ignore this column —" },
  { key: "code", label: "Employee code / No", group: "Employee" },
  { key: "name", label: "Employee name", group: "Employee" },
  { key: "nic", label: "NIC number", group: "Employee" },
  { key: "epfNo", label: "EPF number", group: "Employee" },
  { key: "designation", label: "Designation / Trade", group: "Employee" },
  { key: "phone", label: "Phone", group: "Employee" },
  { key: "days", label: "Days worked", group: "Pay", numeric: true },
  { key: "rate", label: "Daily rate / Monthly salary", group: "Pay", numeric: true },
  { key: "basic", label: "Basic salary (amount)", group: "Pay", numeric: true, sum: true },
  { key: "allowances", label: "Allowance (adds up)", group: "Pay", numeric: true, sum: true },
  { key: "ot", label: "Overtime amount (adds up)", group: "Pay", numeric: true, sum: true },
  { key: "bonus", label: "Bonus / Incentive (adds up)", group: "Pay", numeric: true, sum: true },
  { key: "otherEarn", label: "Other earnings (adds up)", group: "Pay", numeric: true, sum: true },
  { key: "profit", label: "Profit factor amount", group: "Billing", numeric: true, sum: true },
  { key: "advance", label: "Salary advance (deduction)", group: "Deductions", numeric: true, sum: true },
  { key: "otherDed", label: "Other deduction / adjustment (adds up)", group: "Deductions", numeric: true, sum: true },
  { key: "bank", label: "Bank name", group: "Bank" },
  { key: "bankCode", label: "Bank code", group: "Bank" },
  { key: "branchCode", label: "Branch code", group: "Bank" },
  { key: "branch", label: "Bank branch", group: "Bank" },
  { key: "accountNo", label: "Account number", group: "Bank" },
  { key: "srcEpfEmp", label: "Their EPF 8% (to cross-check)", group: "Cross-check", numeric: true },
  { key: "srcEpfEr", label: "Their EPF 12% (to cross-check)", group: "Cross-check", numeric: true },
  { key: "srcEtf", label: "Their ETF 3% (to cross-check)", group: "Cross-check", numeric: true },
  { key: "srcNet", label: "Their net pay (to cross-check)", group: "Cross-check", numeric: true },
  { key: "srcVat", label: "Their VAT (to cross-check)", group: "Cross-check", numeric: true },
  { key: "srcReceivable", label: "Their total amount incl. VAT (to cross-check)", group: "Cross-check", numeric: true },
];
export const fieldByKey = Object.fromEntries(FIELDS.map(f => [f.key, f]));

// [field, pattern]. Field "" means "recognised, but deliberately ignored". First match wins, so order matters.
const RULES = [
  ["", /for\s*hour|per\s*hour|gross|over\s*time\s*h|o\.?t\.?\s*hours|hrs\b|hours|net\s*amount|paid\s*amount|total\s*payment|balance\s*need|b\s*card|agreement|sheet\s*no|^date$|^(si|se|s)\.?\s*no\.?$|^no\.?$|^#$|daily\s*payment|with\s*\d+%\s*profit|cost\s*of\s*living/i],
  ["profit", /profit|for\s*days/i],
  ["srcVat", /\bvat\b/i],
  ["srcEpfEmp", /deduct\w*\s*epf|epf.*(8|emp(loyee)?\b|labour)|\b8\s*%/i],
  ["srcEpfEr", /add\s*amount|epf.*(12|employer|company|co\.?\b)|\b12\s*%/i],
  ["epfNo", /(epf|epe).*(no\b|reg)|register\s*no|member\s*no|mem\.?\s*no|^re\.?\s*no/i],
  ["srcEtf", /etf|\b3\s*%/i],
  ["srcNet", /with\s*o\.?t/i],
  ["srcReceivable", /total\s*amount$|total\s*amount\s*(?!with)|contract\s*payment/i],
  ["otherDed", /adjust(ment)?\b(?!.*deposit)|deduct|fine|welfare|stamp|union/i],
  ["srcNet", /net\s*sal|net\s*pay|take\s*home|deposit|after\s*adjust/i],
  ["bankCode", /bank\s*code/i],
  ["branchCode", /branch\s*code/i],
  ["nic", /\bnic\b|n\.i\.c|\bid\s*(no|num|card)|identity|ජා\.හැ/i],
  ["accountNo", /\ba\/c\b|\bacc(ount|\.)?\b|ගිනුම්/i],
  ["branch", /branch|ශාඛාව/i],
  ["bank", /^bank(\s*name)?$|බැංකුව/i],
  ["designation", /skill\s*\/|desig|trade|position|category|job/i],
  ["name", /name|labou?r(er)?$|employee$|worker|නම/i],
  ["code", /emp(loyee)?\s*(code|no|id)/i],
  ["phone", /phone|mobile|tel\b/i],
  ["days", /days?\b|attend|work(ed|ing|s)?\s*d|dates|දින/i],
  ["rate", /rate|per\s*day|daily|wage|unskill|skilled|rs\.\s*\d/i],
  ["ot", /\bo\.?t\.?\b|over\s*time/i],
  ["basic", /basic|salary/i],
  ["bonus", /bonus|incentive/i],
  ["allowances", /allow|\bbra\b|budget|cola|travel|transport|food|meal|lodg/i],
  ["advance", /advance|loan/i],
];
export function guessField(header) {
  const h = String(header || "").replace(/\s+/g, " ").trim();
  if (!h || /^column [A-Z]+$/i.test(h) || /^\d+$/.test(h)) return "";
  for (const [k, re] of RULES) if (re.test(h)) return k;
  return "";
}

/** Finds the header row: the first row in the top 25 with 3+ text cells, one of which looks like a name/NIC column. */
export function detectHeaderRow(rows) {
  let best = 0, bestScore = -1;
  for (let i = 0; i < Math.min(25, rows.length); i++) {
    const r = rows[i] || [];
    const texts = r.filter(c => typeof c === "string" && c.trim() && isNaN(num(c) || NaN));
    let score = texts.length + r.filter(c => guessField(c)).length * 2;
    if (r.some(c => /name|nic|labou?r/i.test(String(c || "")))) score += 5;
    if (score > bestScore) { bestScore = score; best = i; }
  }
  return best;
}

export const headerSignature = headers => headers.map(h => String(h || "").trim().toLowerCase()).filter(Boolean).join("|");

// Rows right under the title row that hold sub-titles ("Company Contribution", "EPF 12%"), not people.
const isSubHeader = r => (r || []).every(c => typeof c !== "number" || Math.abs(c) < 100) && !(r || []).some(c => typeof c === "string" && /^\s*\d{9}[vVxX]?\s*$|^\s*\d{12}\s*$/.test(c));
export function subHeaderCount(rows, hRow) { let n = 0; for (let i = hRow + 1; i <= hRow + 3 && i < rows.length && isSubHeader(rows[i]); i++) n++; return n; }
export function headersAt(rows, hRow) {
  const r = rows[hRow] || [];
  const width = Math.max(...rows.slice(hRow, hRow + 50).map(x => (x || []).length), r.length);
  const subs = [];
  for (let i = hRow + 1; i <= hRow + 3 && i < rows.length && isSubHeader(rows[i]); i++) subs.push(rows[i]);
  const out = [];
  for (let c = 0; c < width; c++) {
    const parts = [String(r[c] ?? "").replace(/\s+/g, " ").trim()];
    for (const sr of subs) { const v = sr[c]; if (typeof v === "string" && v.trim()) parts.push(v.replace(/\s+/g, " ").trim()); }
    let h = parts.filter(Boolean).join(" ");
    if (!h && hRow > 0) h = String((rows[hRow - 1] || [])[c] ?? "").trim();
    out.push(h || "Column " + colLetter(c));
  }
  return out;
}
export const colLetter = c => { let s = ""; c++; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };

/** Turn sheet rows into payroll-import records using a mapping {colIndex: fieldKey} */
export function extractRows(rows, hRow, mapping) {
  const out = [];
  for (let i = hRow + 1 + subHeaderCount(rows, hRow); i < rows.length; i++) {
    const r = rows[i] || [];
    if (r.every(c => c === null || c === undefined || String(c).trim() === "")) continue;
    const rec = { _row: i + 1 };
    for (const [ci, key] of Object.entries(mapping)) {
      if (!key) continue;
      const f = fieldByKey[key]; const v = r[+ci];
      if (f.numeric) {
        if (f.sum) rec[key] = (rec[key] || 0) + num(v);
        else if (v !== undefined && v !== null && String(v).trim() !== "") rec[key] = num(v);
      } else if (v !== undefined && v !== null && String(v).trim() !== "") {
        rec[key] = rec[key] ? rec[key] + " " + String(v).trim() : String(v).trim();
      }
    }
    // skip totals / blank-name rows
    const nm = String(rec.name || "");
    if (!nm && !/^\d{9}[VX]?$|^\d{12}$/.test(String(rec.nic || "").toUpperCase())) continue;
    if (!/[A-Za-z\u0D80-\u0DFF]/.test(nm) && !rec.nic) continue;
    if (/^(total|grand\s*total|sub\s*total|prepared|checked|approved|signature)/i.test(nm)) continue;
    if (rec.nic) rec.nic = String(rec.nic).replace(/\s/g, "").toUpperCase();
    out.push(rec);
  }
  return out;
}

/** Match an imported record to an existing employee. Returns {emp, by} */
export function matchEmployee(rec, employees, companyId) {
  const nic = normNic(rec.nic);
  if (nic.length >= 9) { const e = employees.find(x => normNic(x.nic) === nic); if (e) return { emp: e, by: "NIC" }; }
  if (rec.epfNo) { const n = String(rec.epfNo).trim(); const e = employees.find(x => String((x.epfNos || {})[companyId] || (x.companyId === companyId ? x.epfNo : "") || "").trim() === n); if (e) return { emp: e, by: "EPF no" }; }
  if (rec.code) { const e = employees.find(x => x.code && x.code.toLowerCase() === String(rec.code).toLowerCase()); if (e) return { emp: e, by: "Code" }; }
  const nm = normName(rec.name);
  if (nm.length >= 4) { const c = employees.filter(x => normName(x.name) === nm || normName(x.fullName) === nm); if (c.length === 1) return { emp: c[0], by: "Name" }; }
  return { emp: null, by: "" };
}

/** Guess a mapping for every column, then sanity-check numeric guesses against the actual values below the header. */
export function guessMapping(rows, hRow, headers) {
  const start = hRow + 1 + subHeaderCount(rows, hRow);
  const sample = c => rows.slice(start, start + 15).map(r => (r || [])[c]).filter(v => v !== "" && v !== null && v !== undefined);
  const used = new Set(); const m = {};
  headers.forEach((h, i) => {
    let g = guessField(h);
    if (g && fieldByKey[g].numeric) {
      const vals = sample(i);
      const textual = vals.filter(v => typeof v === "string" && /[A-Za-z()]|\d-\d/.test(v)).length;
      const huge = vals.filter(v => typeof v === "number" && Math.abs(v) > 5e6).length;
      const bankish = vals.filter(v => typeof v === "string" && /bank|^boc$|people|hnb|sampath|nsb|commercial|seylan|rdb/i.test(v)).length;
      if (vals.length && bankish / vals.length > 0.5) g = used.has("bank") ? "" : "bank";
      else if (vals.length && (textual + huge) / vals.length > 0.4) g = /\d/.test(String(vals[0])) && !used.has("accountNo") ? "accountNo" : "";
    }
    if (g && !fieldByKey[g].sum && used.has(g)) g = "";
    if (g) used.add(g);
    m[i] = g;
  });
  // A "basic" column holding small numbers is really the daily rate (e.g. KSTC sheet); then use the gross column as the amount.
  const basicCol = Object.keys(m).find(i => m[i] === "basic");
  if (basicCol !== undefined) {
    const v = sample(+basicCol).filter(x => typeof x === "number");
    if (v.length && v.every(x => x < 5000) && !used.has("rate")) { m[basicCol] = "rate"; used.add("rate"); used.delete("basic"); }
  }
  if (!used.has("basic")) {
    const g = headers.findIndex((h, i) => /gross/i.test(h) && !m[i]);
    if (g >= 0 && used.has("days") === true && sample(g).some(x => typeof x === "number" && x > 5000)) m[g] = "basic";
  }
  return m;
}
