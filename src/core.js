// Core data model, storage, and payroll calculation for ABS Group Payroll.

export const PROVINCES = {
  "Western": ["Colombo", "Gampaha", "Kalutara"],
  "Central": ["Kandy", "Matale", "Nuwara Eliya"],
  "Southern": ["Galle", "Matara", "Hambantota"],
  "Northern": ["Jaffna", "Kilinochchi", "Mannar", "Vavuniya", "Mullaitivu"],
  "Eastern": ["Ampara", "Batticaloa", "Trincomalee"],
  "North Western": ["Kurunegala", "Puttalam"],
  "North Central": ["Anuradhapura", "Polonnaruwa"],
  "Uva": ["Badulla", "Monaragala"],
  "Sabaragamuwa": ["Ratnapura", "Kegalle"],
};
export const DISTRICTS = Object.values(PROVINCES).flat().sort();
export const provinceOf = d => Object.keys(PROVINCES).find(p => PROVINCES[p].includes(d)) || "";

export const BANKS = ["Bank of Ceylon", "People's Bank", "National Savings Bank", "Commercial Bank", "Hatton National Bank", "Sampath Bank", "Seylan Bank", "DFCC Bank", "Nations Trust Bank", "NDB Bank", "Pan Asia Bank", "Union Bank", "Amana Bank", "Cargills Bank", "Regional Development Bank (RDB)", "Sanasa Development Bank", "HDFC Bank"];
// Sri Lankan bank codes (CBSL / SLIPS) for the banks most used by the group's labourers.
export const BANK_CODES = { "7010": "Bank of Ceylon", "7135": "People's Bank", "7719": "National Savings Bank", "7056": "Commercial Bank", "7083": "Hatton National Bank", "7278": "Sampath Bank", "7287": "Seylan Bank", "7454": "DFCC Bank", "7162": "Nations Trust Bank", "7214": "NDB Bank", "7311": "Pan Asia Bank", "7302": "Union Bank", "7463": "Amana Bank", "7481": "Cargills Bank", "7755": "Regional Development Bank (RDB)", "7728": "Sanasa Development Bank" };
const BANK_ALIASES = [[/^b\.?o\.?c\.?$|bank\s*of\s*ceylon|ලංකා\s*බැංකුව/i, "Bank of Ceylon"], [/people|මහජන/i, "People's Bank"], [/^n\.?s\.?b\.?$|savings/i, "National Savings Bank"], [/^h\.?n\.?b\.?$|hatton/i, "Hatton National Bank"], [/commercial|^combank$/i, "Commercial Bank"], [/sampath/i, "Sampath Bank"], [/seylan/i, "Seylan Bank"], [/dfcc/i, "DFCC Bank"], [/^ntb$|nations\s*trust/i, "Nations Trust Bank"], [/^ndb|national\s*development/i, "NDB Bank"], [/pan\s*asia/i, "Pan Asia Bank"], [/^rdb$|regional\s*dev|pradeshiya/i, "Regional Development Bank (RDB)"], [/sanasa/i, "Sanasa Development Bank"], [/amana/i, "Amana Bank"], [/cargills/i, "Cargills Bank"]];
export const normBank = (name, code) => { const n = String(name || "").trim(); for (const [re, v] of BANK_ALIASES) if (re.test(n)) return v; if (!n && code && BANK_CODES[String(code).trim()]) return BANK_CODES[String(code).trim()]; return n; };
export const DOC_TYPES = ["NIC copy", "Photo", "Birth certificate", "Bank passbook", "Employment agreement", "Police report", "GN certificate", "Medical", "Other"];

// Salary components. epf = counts towards EPF/ETF "total earnings" by default (editable in Settings).
export const EARNINGS = [
  { key: "basic", label: "Basic salary", epf: true },
  { key: "allowances", label: "Allowances", epf: true },
  { key: "ot", label: "Overtime", epf: false },
  { key: "bonus", label: "Bonus", epf: false },
  { key: "otherEarn", label: "Other earnings", epf: false },
];
export const DEDUCTIONS = [
  { key: "advance", label: "Salary advance" },
  { key: "otherDed", label: "Other deductions" },
];

export const uid = (p = "") => p + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
export const r2 = n => Math.round((+n || 0) * 100) / 100;
export const num = v => {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return isFinite(v) ? v : 0;
  const s = String(v).replace(/rs\.?|lkr|,|\s/gi, "").replace(/^\((.*)\)$/, "-$1");
  const n = parseFloat(s);
  return isFinite(n) ? n : 0;
};
export const LKR = n => (+n || 0).toLocaleString("en-LK", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
export const normNic = s => String(s || "").toUpperCase().replace(/[^0-9VX]/g, "");
export const normName = s => String(s || "").toUpperCase().replace(/[^A-Z]/g, "");
export const thisMonth = () => { const d = new Date(); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0"); };
export const today = () => { const d = new Date(); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); };

export const DEFAULT_SETTINGS = {
  epfEmp: 8, epfEr: 12, etf: 3,
  epfLiable: Object.fromEntries(EARNINGS.map(e => [e.key, e.epf])),
  defaultDailyRate: 1730, profitPerDay: 50, vatRate: 18, otRate: 100,
};
export const daysInMonth = m => { const [y, mm] = String(m).split("-").map(Number); return new Date(y, mm, 0).getDate(); };

/** Calculate one payroll line. Inputs: days, rate, basic (optional override), allowances, ot, bonus, otherEarn, advance, otherDed, epfApplies */
export function calcLine(l, settings) {
  const s = settings || DEFAULT_SETTINGS;
  const days = num(l.days), rate = num(l.rate);
  const basic = l.basicOverride !== undefined && l.basicOverride !== "" && l.basicOverride !== null ? num(l.basicOverride) : r2(days * rate);
  const e = { basic, allowances: num(l.allowances), ot: num(l.ot), bonus: num(l.bonus), otherEarn: num(l.otherEarn) };
  const gross = r2(Object.values(e).reduce((a, b) => a + b, 0));
  const epfBase = l.epfApplies === false ? 0 : r2(EARNINGS.reduce((a, c) => a + (s.epfLiable[c.key] ? e[c.key] : 0), 0));
  const epfEmp = r2(epfBase * s.epfEmp / 100), epfEr = r2(epfBase * s.epfEr / 100), etf = r2(epfBase * s.etf / 100);
  const advance = num(l.advance), otherDed = num(l.otherDed);
  const totalDed = r2(epfEmp + advance + otherDed);
  // What the department pays the group company for this labourer: gross + employer EPF/ETF + profit factor, then VAT.
  const profit = l.profitOverride !== undefined && l.profitOverride !== "" && l.profitOverride !== null ? num(l.profitOverride) : r2(days * num(l.profitPerDay ?? s.profitPerDay));
  const billed = r2(gross + epfEr + etf + profit);
  const vat = r2(billed * num(l.vatRate ?? s.vatRate) / 100);
  return { ...l, basic, ...e, gross, epfBase, epfEmp, epfEr, etf, totalDed, net: r2(gross - totalDed), cost: r2(gross + epfEr + etf), profit, billed, vat, receivable: r2(billed + vat) };
}

/* ---------- Seed: the group's companies and the projects seen in the April 2026 department sheets ---------- */
export function seed(withDemo) {
  const companies = [
    { id: "ABS", name: "Athambawa & Sons (ABS Construction)", short: "ABS", color: "#0B4F2F", regNo: "", epfRegNo: "", etfRegNo: "", address: "No. 502, South Road, Nintavur 18", phone: "" },
    { id: "PEARL", name: "Pearl Company", short: "Pearl", color: "#1E3A8A", regNo: "", epfRegNo: "", etfRegNo: "", address: "", phone: "" },
  ];
  const P = (id, code, name, client, province, district, location, dailyRate, profitPerDay) => ({ id, companyId: "ABS", code, name, client, province, district, location, dailyRate, profitPerDay, vatRate: 18, epfApplies: true, active: true });
  const projects = [
    P("DPD", "DPD", "Umaoya Downstream Development - DPD Office", "Umaoya Downstream Development Project", "Uva", "Badulla", "", 1730, 50),
    P("ALK", "ALK", "Umaoya D/S - RE's Office Alikota Ara", "Umaoya Downstream Development Project", "Uva", "Monaragala", "Alikota Ara", 1730, 50),
    P("KSTC", "KSTC", "KSTC Office", "Irrigation Engineer (KSTC)", "Southern", "Hambantota", "Kahakurullanpelessa", 1730, 50),
    P("KDO", "KDO", "Kuda Oya Sinhalayagama", "Umaoya D/S Development - Kuda Oya", "Uva", "Monaragala", "Kuda Oya", 1730, 50),
    P("TSM", "TSM", "Divisional Irrigation Engineer Office - Tissamaharama", "Irrigation Department", "Southern", "Hambantota", "Tissamaharama", 1833.70, 91.30),
  ];
  const d = { companies, projects, employees: [], lines: [], templates: [], settings: { ...DEFAULT_SETTINGS } };
  if (!withDemo) return d;
  const demo = [
    ["ABS", "DPD", "A.B. Silva", "880112345V", "101", "Labourer", "Bank of Ceylon", "Badulla", "70011223"],
    ["ABS", "KSTC", "K.M. Perera", "199204567812", "102", "Labourer", "People's Bank", "Tissamaharama", "105200180011223"],
    ["PEARL", "", "S.T. Dissanayake", "870345678V", "P01", "Supervisor", "Commercial Bank", "Colombo 03", "8001234567"],
  ];
  d.employees = demo.map((x, i) => ({
    id: "E" + (i + 1), code: (x[0] === "ABS" ? "ABS-" : "PRL-") + String(i + 1).padStart(4, "0"), companyId: x[0], projectId: x[1],
    name: x[2], fullName: "", nic: x[3], epfNo: x[4], epfNos: { [x[0]]: x[4] }, designation: x[5], payType: "daily", rate: 1730, epfEligible: true, status: "active",
    joinDate: "2025-01-15", dob: "", gender: "", phone: "", address: "", emergency: "", notes: "Demo employee",
    banks: [{ id: "B" + i, bank: x[6], bankCode: "", branch: x[7], branchCode: "", accountNo: x[8], accountName: x[2], primary: true }], docs: [],
  }));
  d.demo = true;
  return d;
}

/* ---------- Storage: JSON in localStorage, document files in IndexedDB ---------- */
const KEY = "absGroupPayroll.v1";
export function loadLocal() {
  try {
    const raw = localStorage.getItem(KEY);
    if (raw) {
      const d = JSON.parse(raw);
      d.settings = { ...DEFAULT_SETTINGS, ...(d.settings || {}), epfLiable: { ...DEFAULT_SETTINGS.epfLiable, ...((d.settings || {}).epfLiable || {}) } };
      for (const k of ["companies", "projects", "employees", "lines", "templates"]) d[k] = d[k] || [];
      return d;
    }
  } catch (e) { console.warn("load failed", e); }
  return seed(true);
}
export function saveLocal(d) {
  try { localStorage.setItem(KEY, JSON.stringify(d)); return true; } catch (e) { console.warn("save failed", e); return false; }
}

function idb() {
  return new Promise((res, rej) => {
    const r = indexedDB.open("absGroupPayrollDocs", 1);
    r.onupgradeneeded = () => r.result.createObjectStore("docs");
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  });
}
export async function putDocLocal(id, blob) { const db = await idb(); return new Promise((res, rej) => { const t = db.transaction("docs", "readwrite"); t.objectStore("docs").put(blob, id); t.oncomplete = res; t.onerror = () => rej(t.error); }); }
export async function getDocLocal(id) { const db = await idb(); return new Promise((res, rej) => { const q = db.transaction("docs").objectStore("docs").get(id); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); }); }
export async function delDocLocal(id) { const db = await idb(); return new Promise(res => { const t = db.transaction("docs", "readwrite"); t.objectStore("docs").delete(id); t.oncomplete = res; }); }
export const blobToDataUrl = b => new Promise(res => { const f = new FileReader(); f.onload = () => res(f.result); f.readAsDataURL(b); });
export const dataUrlToBlob = async u => (await fetch(u)).blob();
