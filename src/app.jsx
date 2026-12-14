import React, { useState, useEffect, useMemo, useRef } from "react";
import { createRoot } from "react-dom/client";
import * as XLSX from "xlsx";
import {
  PROVINCES, DISTRICTS, provinceOf, BANKS, DOC_TYPES, EARNINGS, DEDUCTIONS, DEFAULT_SETTINGS,
  uid, r2, num, LKR, thisMonth, today, calcLine, seed, daysInMonth, normNic, normBank, BANK_CODES,
} from "./core.js";
import { FIELDS, fieldByKey, guessMapping, detectHeaderRow, headersAt, headerSignature, extractRows, matchEmployee, colLetter } from "./importer.js";
import { cloud, sb, loadAll, persist, uploadDoc, docUrl, removeDoc, me, listUsers, setUserAccess, adminUsers, changeMyPassword } from "./db.js";

/* ---------------- small UI helpers ---------------- */
const NAV = [
  ["dashboard", "Dashboard"], ["companies", "Companies"], ["projects", "Projects / sites"], ["employees", "Employees"],
  ["payroll", "Monthly payroll"], ["import", "Import Excel"], ["billing", "Department billing"], ["epf", "EPF / ETF"], ["bank", "Bank deposits"], ["payslips", "Payslips"], ["settings", "Settings & users"],
];
const monthLabel = m => { if (!m) return ""; const [y, mm] = m.split("-"); return new Date(+y, +mm - 1, 1).toLocaleString("en", { month: "long", year: "numeric" }); };
function Modal({ title, onClose, children, wide, footer }) {
  useEffect(() => { const k = e => e.key === "Escape" && onClose(); addEventListener("keydown", k); return () => removeEventListener("keydown", k); }, []);
  return <div className="backdrop" onMouseDown={e => e.target === e.currentTarget && onClose()}>
    <div className={"modal" + (wide ? " wide" : "")} role="dialog" aria-label={title}>
      <div className="modal-h"><h2>{title}</h2><button className="x" onClick={onClose} aria-label="Close">×</button></div>
      <div className="modal-b">{children}</div>
      {footer && <div className="modal-f">{footer}</div>}
    </div></div>;
}
function F({ label, children, span }) { return <label className={"f" + (span ? " span" : "")}><span>{label}</span>{children}</label>; }
function Confirm({ text, onYes, onClose }) {
  return <Modal title="Please confirm" onClose={onClose} footer={<><button className="btn sec" onClick={onClose}>Cancel</button><button className="btn danger" onClick={() => { onYes(); onClose(); }}>Yes, continue</button></>}><p>{text}</p></Modal>;
}
function Stat({ label, value, sub, accent }) { return <div className={"stat" + (accent ? " accent" : "")}><div className="sl">{label}</div><div className="sv">{value}</div>{sub && <div className="ss">{sub}</div>}</div>; }
function Empty({ children }) { return <div className="empty">{children}</div>; }
const CoTag = ({ co }) => co ? <span className="tag" style={{ background: co.color + "1a", color: co.color }}>{co.short}</span> : null;
function exportXlsx(name, sheets) {
  const wb = XLSX.utils.book_new();
  for (const [sn, aoa] of sheets) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), sn.replace(/[\\/?*[\]:]/g, " ").slice(0, 31));
  XLSX.writeFile(wb, name);
}
const epfNoFor = (e, cid) => (e?.epfNos || {})[cid] || (e?.companyId === cid ? e?.epfNo : "") || "";
const primaryBank = e => (e?.banks || []).find(x => x.primary) || (e?.banks || [])[0];

/* ---------------- Sign in ---------------- */
function Login({ onIn }) {
  const [email, setEmail] = useState(""); const [pw, setPw] = useState(""); const [msg, setMsg] = useState(""); const [busy, setBusy] = useState(false);
  const submit = async e => {
    e.preventDefault(); setBusy(true); setMsg("");
    try { const { error } = await sb.auth.signInWithPassword({ email: email.trim(), password: pw }); if (error) throw error; onIn(); }
    catch (err) { setMsg(/invalid/i.test(err.message) ? "Wrong email or password." : /not confirmed/i.test(err.message) ? "Your account is waiting for admin approval." : err.message); }
    setBusy(false);
  };
  return <div className="login"><form className="card" onSubmit={submit}>
    <div className="brand dark"><div className="logo">ABS</div><div><b>ABS Group Payroll</b><small>Athambawa & Sons · Pearl · group companies</small></div></div>
    <h2>Sign in</h2>
    <F label="Email"><input type="email" autoComplete="email" value={email} onChange={e => setEmail(e.target.value)} required autoFocus /></F>
    <F label="Password"><input type="password" autoComplete="current-password" value={pw} onChange={e => setPw(e.target.value)} required /></F>
    {msg && <p className="note">{msg}</p>}
    <button className="btn wide" disabled={busy}>{busy ? "Signing in…" : "Sign in"}</button>
    <p className="muted small">Accounts are created by the admin in Settings & users. Forgot your password? Ask the admin to set a new one.</p>
  </form></div>;
}

/* ---------------- App ---------------- */
function Root() {
  const [auth, setAuth] = useState(cloud ? null : { local: true });
  const [checking, setChecking] = useState(cloud);
  const [recovery, setRecovery] = useState(false);
  const check = async () => { setChecking(true); try { setAuth(await me()); } catch { setAuth(null); } setChecking(false); };
  useEffect(() => {
    if (!cloud) return;
    check();
    const { data } = sb.auth.onAuthStateChange((ev) => { if (ev === "PASSWORD_RECOVERY") setRecovery(true); if (ev === "SIGNED_OUT") setAuth(null); });
    return () => data.subscription.unsubscribe();
  }, []);
  if (checking) return <div className="splash">Loading…</div>;
  if (recovery) return <NewPassword done={() => { setRecovery(false); check(); }} />;
  if (!auth) return <Login onIn={check} />;
  if (cloud && !auth.profile?.approved) return <div className="login"><div className="card"><h2>Waiting for approval</h2><p>Your account ({auth.user.email}) is created. The admin needs to approve it in Settings → Users before you can see payroll data.</p><button className="btn sec" onClick={() => sb.auth.signOut()}>Sign out</button></div></div>;
  return <App auth={auth} />;
}
function NewPassword({ done }) {
  const [pw, setPw] = useState(""); const [msg, setMsg] = useState("");
  return <div className="login"><form className="card" onSubmit={async e => { e.preventDefault(); const { error } = await sb.auth.updateUser({ password: pw }); if (error) setMsg(error.message); else done(); }}>
    <h2>Choose a new password</h2><F label="New password"><input type="password" minLength={8} value={pw} onChange={e => setPw(e.target.value)} required /></F>{msg && <p className="note">{msg}</p>}<button className="btn wide">Save password</button></form></div>;
}

function App({ auth }) {
  const [data, setDataRaw] = useState(null);
  const [loadErr, setLoadErr] = useState("");
  const [page, setPage] = useState(() => (location.hash.slice(1) || "dashboard"));
  const [coFilter, setCoFilter] = useState("all");
  const [toast, setToast] = useState("");
  const [status, setStatus] = useState("saved"); // saved | pending | saving | error
  const saved = useRef(null); const timer = useRef(null); const latest = useRef(null);
  const role = cloud ? auth.profile.role : "admin";
  const readOnly = role === "viewer";

  const load = async () => {
    setLoadErr("");
    try {
      let d = await loadAll();
      if (cloud && !d.companies.length && role !== "viewer") { const s = seed(false); await persist({}, s); d = s; }
      saved.current = d; latest.current = d; setDataRaw(d);
    } catch (e) { setLoadErr(e.message || String(e)); }
  };
  useEffect(() => { load(); }, []);
  const flush = async () => {
    clearTimeout(timer.current);
    const next = latest.current; if (next === saved.current) return;
    setStatus("saving");
    try { await persist(saved.current, next); saved.current = next; setStatus(latest.current === next ? "saved" : "pending"); if (latest.current !== next) timer.current = setTimeout(flush, 300); }
    catch (e) { setStatus("error"); setToast("Could not save: " + (e.message || e)); }
  };
  const setData = fn => {
    if (readOnly) { say("You have view-only access"); return; }
    setDataRaw(d => { const n = typeof fn === "function" ? fn(d) : fn; latest.current = n; return n; });
    setStatus("pending"); clearTimeout(timer.current); timer.current = setTimeout(flush, 800);
  };
  useEffect(() => { const b = e => { if (latest.current !== saved.current) { flush(); e.preventDefault(); e.returnValue = ""; } }; addEventListener("beforeunload", b); return () => removeEventListener("beforeunload", b); }, []);
  useEffect(() => { const h = () => setPage(location.hash.slice(1) || "dashboard"); addEventListener("hashchange", h); return () => removeEventListener("hashchange", h); }, []);
  const go = p => { location.hash = p; setPage(p); window.scrollTo(0, 0); };
  const say = t => { setToast(t); clearTimeout(window.__t); window.__t = setTimeout(() => setToast(""), 4000); };
  if (loadErr) return <div className="login"><div className="card"><h2>Could not load data</h2><p className="warn">{loadErr}</p><button className="btn" onClick={load}>Try again</button></div></div>;
  if (!data) return <div className="splash">Loading payroll data…</div>;
  const ctx = { data, setData, coFilter, setCoFilter, go, say, role, auth };
  const co = id => data.companies.find(c => c.id === id);
  const P = { dashboard: Dashboard, companies: Companies, projects: Projects, employees: Employees, payroll: Payroll, import: ImportPage, billing: BillingPage, epf: EpfPage, bank: BankPage, payslips: Payslips, settings: Settings }[page] || Dashboard;
  const statusText = { saved: cloud ? "All changes saved" : "Saved in this browser", pending: "Unsaved changes…", saving: "Saving…", error: "Not saved. Retry" }[status];
  return <div className="shell">
    <aside className="side">
      <div className="brand"><div className="logo">ABS</div><div><b>ABS Group Payroll</b><small>Labour supply · EPF/ETF</small></div></div>
      <select className="cosel" value={coFilter} onChange={e => setCoFilter(e.target.value)} aria-label="Company filter">
        <option value="all">All companies in group</option>
        {data.companies.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
      </select>
      <nav>{NAV.map(([k, l]) => <a key={k} href={"#" + k} className={page === k ? "on" : ""} onClick={e => { e.preventDefault(); go(k); }}>{l}</a>)}</nav>
      <div className="sidefoot">
        <button className={"savestate " + status} onClick={flush}>{statusText}</button>
        {cloud ? <div>{auth.profile.name || auth.user.email}<br /><small>{role}{readOnly ? " (view only)" : ""}</small> · <button className="link light" onClick={async () => { await flush(); sb.auth.signOut(); }}>Sign out</button></div> : <div className="demo">Local demo mode: data stays in this browser.</div>}
      </div>
    </aside>
    <main className="main"><P {...ctx} co={co} /></main>
    {toast && <div className="toast" role="status">{toast}</div>}
  </div>;
}

/* ---------------- Dashboard ---------------- */
function Dashboard({ data, coFilter, go, co }) {
  const inCo = x => coFilter === "all" || x.companyId === coFilter;
  const emps = data.employees.filter(inCo), active = emps.filter(e => e.status === "active");
  const months = [...new Set(data.lines.map(l => l.month))].sort().reverse();
  const m = months[0] || thisMonth();
  const lines = data.lines.filter(l => l.month === m && inCo(l)).map(l => calcLine(l, data.settings));
  const sum = k => lines.reduce((a, l) => a + l[k], 0);
  const projs = data.projects.filter(inCo);
  const byProv = Object.keys(PROVINCES).map(p => [p, projs.filter(x => x.province === p).length]).filter(x => x[1]);
  const byCo = data.companies.filter(c => coFilter === "all" || c.id === coFilter).map(c => {
    const ls = lines.filter(l => l.companyId === c.id);
    return { c, n: new Set(ls.map(l => l.employeeId)).size, gross: ls.reduce((a, l) => a + l.gross, 0), epf: ls.reduce((a, l) => a + l.epfEmp + l.epfEr, 0), etf: ls.reduce((a, l) => a + l.etf, 0), rec: ls.reduce((a, l) => a + l.receivable, 0) };
  });
  return <>
    <header className="ph"><div><h1>Payroll for {monthLabel(m)}</h1><p className="muted">{lines.length ? `${lines.length} pay lines across ${new Set(lines.map(l => l.projectId)).size} projects` : "No payroll entered for this month yet. Import a department's Excel sheet or add lines manually."}</p></div>
      <div className="row"><button className="btn sec" onClick={() => go("import")}>Import Excel</button><button className="btn" onClick={() => go("payroll")}>Open payroll</button></div></header>
    <div className="stats">
      <Stat accent label="Total net pay" value={"Rs " + LKR(sum("net"))} sub={"Gross Rs " + LKR(sum("gross"))} />
      <Stat label="EPF due (8% + 12%)" value={"Rs " + LKR(sum("epfEmp") + sum("epfEr"))} sub={"Employee Rs " + LKR(sum("epfEmp")) + " · Employer Rs " + LKR(sum("epfEr"))} />
      <Stat label="ETF due (3%)" value={"Rs " + LKR(sum("etf"))} />
      <Stat label="Due from departments" value={"Rs " + LKR(sum("receivable"))} sub={"incl. VAT Rs " + LKR(sum("vat")) + " · profit Rs " + LKR(sum("profit"))} />
    </div>
    <div className="grid2">
      <section className="card"><h3>By company</h3>
        <div className="scroll"><table><thead><tr><th>Company</th><th>Paid staff</th><th className="n">Gross</th><th className="n">EPF</th><th className="n">ETF</th><th className="n">Due from depts</th></tr></thead>
          <tbody>{byCo.map(x => <tr key={x.c.id}><td><CoTag co={x.c} /> {x.c.name}</td><td>{x.n}</td><td className="n">{LKR(x.gross)}</td><td className="n">{LKR(x.epf)}</td><td className="n">{LKR(x.etf)}</td><td className="n">{LKR(x.rec)}</td></tr>)}</tbody></table></div>
      </section>
      <section className="card"><h3>Projects by province</h3>
        {byProv.length ? byProv.map(([p, n]) => <div className="bar" key={p}><span>{p}</span><div><i style={{ width: (n / Math.max(...byProv.map(x => x[1]))) * 100 + "%" }} /></div><b>{n}</b></div>) : <Empty>No projects yet.</Empty>}
      </section>
    </div>
  </>;
}

/* ---------------- Companies ---------------- */
function Companies({ data, setData, say }) {
  const [edit, setEdit] = useState(null); const [del, setDel] = useState(null);
  const blank = { name: "", short: "", color: "#0B4F2F", regNo: "", epfRegNo: "", etfRegNo: "", address: "", phone: "" };
  const save = c => { setData(d => ({ ...d, companies: c.id ? d.companies.map(x => x.id === c.id ? c : x) : [...d.companies, { ...c, id: uid("C") }] })); setEdit(null); say("Company saved"); };
  return <>
    <header className="ph"><div><h1>Companies in the group</h1><p className="muted">Each company keeps its own EPF/ETF registration and employees.</p></div><button className="btn" onClick={() => setEdit(blank)}>Add company</button></header>
    <div className="cards">{data.companies.map(c => {
      const np = data.projects.filter(p => p.companyId === c.id).length, ne = data.employees.filter(e => e.companyId === c.id).length;
      return <div className="card co" key={c.id} style={{ borderTop: "4px solid " + c.color }}>
        <h3>{c.name}</h3><p className="muted">{c.address || "No address"}</p>
        <dl><dt>EPF reg. no</dt><dd>{c.epfRegNo || "—"}</dd><dt>ETF reg. no</dt><dd>{c.etfRegNo || "—"}</dd><dt>Business reg.</dt><dd>{c.regNo || "—"}</dd></dl>
        <p>{np} projects · {ne} employees</p>
        <div className="row"><button className="btn sec sm" onClick={() => setEdit(c)}>Edit</button><button className="btn ghost sm" onClick={() => ne || np ? say("Move or delete its employees and projects first") : setDel(c)}>Delete</button></div>
      </div>;
    })}</div>
    {edit && <CompanyForm c={edit} onSave={save} onClose={() => setEdit(null)} />}
    {del && <Confirm text={`Delete ${del.name}?`} onYes={() => setData(d => ({ ...d, companies: d.companies.filter(x => x.id !== del.id) }))} onClose={() => setDel(null)} />}
  </>;
}
function CompanyForm({ c, onSave, onClose }) {
  const [f, setF] = useState(c); const s = k => e => setF({ ...f, [k]: e.target.value });
  return <Modal title={c.id ? "Edit company" : "Add company"} onClose={onClose} footer={<><button className="btn sec" onClick={onClose}>Cancel</button><button className="btn" disabled={!f.name} onClick={() => onSave({ ...f, short: f.short || f.name.split(" ")[0] })}>Save</button></>}>
    <div className="form">
      <F label="Company name" span><input value={f.name} onChange={s("name")} autoFocus /></F>
      <F label="Short name"><input value={f.short} onChange={s("short")} /></F>
      <F label="Colour"><input type="color" value={f.color} onChange={s("color")} /></F>
      <F label="EPF registration no"><input value={f.epfRegNo} onChange={s("epfRegNo")} /></F>
      <F label="ETF registration no"><input value={f.etfRegNo || ""} onChange={s("etfRegNo")} /></F>
      <F label="Business registration no"><input value={f.regNo} onChange={s("regNo")} /></F>
      <F label="Phone"><input value={f.phone} onChange={s("phone")} /></F>
      <F label="Address" span><input value={f.address} onChange={s("address")} /></F>
    </div></Modal>;
}

/* ---------------- Projects ---------------- */
function Projects({ data, setData, coFilter, co, say }) {
  const [edit, setEdit] = useState(null); const [prov, setProv] = useState(""); const [del, setDel] = useState(null);
  const list = data.projects.filter(p => (coFilter === "all" || p.companyId === coFilter) && (!prov || p.province === prov));
  const lastM = [...new Set(data.lines.map(l => l.month))].sort().pop();
  const lastCount = pid => new Set(data.lines.filter(l => l.month === lastM && l.projectId === pid).map(l => l.employeeId)).size || "";
  const blank = { companyId: coFilter !== "all" ? coFilter : data.companies[0]?.id, code: "", name: "", client: "", province: "", district: "", location: "", dailyRate: data.settings.defaultDailyRate, profitPerDay: data.settings.profitPerDay, vatRate: data.settings.vatRate, epfApplies: true, active: true };
  const save = p => { setData(d => ({ ...d, projects: p.id ? d.projects.map(x => x.id === p.id ? p : x) : [...d.projects, { ...p, id: uid("P") }] })); setEdit(null); say("Project saved"); };
  return <>
    <header className="ph"><div><h1>Projects</h1><p className="muted">Sites across districts and provinces. Employees are posted to a project.</p></div>
      <div className="row"><select value={prov} onChange={e => setProv(e.target.value)}><option value="">All provinces</option>{Object.keys(PROVINCES).map(p => <option key={p}>{p}</option>)}</select><button className="btn" onClick={() => setEdit(blank)} disabled={!data.companies.length}>Add project</button></div></header>
    <section className="card flush"><div className="scroll"><table className="stack"><thead><tr><th>Code</th><th>Project</th><th>Company</th><th>District</th><th>Province</th><th className="n">Daily rate</th><th className="n">Profit/day</th><th>EPF</th><th>Paid last month</th><th></th></tr></thead>
      <tbody>{list.map(p => <tr key={p.id} className={p.active ? "" : "dim"}><td>{p.code}</td><td><b>{p.name}</b><div className="muted small">{[p.location, p.client].filter(Boolean).join(" · ")}</div></td><td><CoTag co={co(p.companyId)} /></td><td>{p.district}</td><td>{p.province}</td><td className="n">{LKR(p.dailyRate)}</td><td className="n">{LKR(p.profitPerDay ?? data.settings.profitPerDay)}</td><td>{p.epfApplies ? "Yes" : "No"}</td><td>{lastCount(p.id)}</td>
        <td className="row nowrap"><button className="btn sec sm" onClick={() => setEdit(p)}>Edit</button><button className="btn ghost sm" onClick={() => setDel(p)}>Delete</button></td></tr>)}</tbody></table></div>
      {!list.length && <Empty>No projects match.</Empty>}</section>
    {edit && <ProjectForm p={edit} companies={data.companies} onSave={save} onClose={() => setEdit(null)} />}
    {del && <Confirm text={`Delete project ${del.name}? Employees posted here will be left without a project; their payroll history stays.`} onYes={() => setData(d => ({ ...d, projects: d.projects.filter(x => x.id !== del.id), employees: d.employees.map(e => e.projectId === del.id ? { ...e, projectId: "" } : e) }))} onClose={() => setDel(null)} />}
  </>;
}
function ProjectForm({ p, companies, onSave, onClose }) {
  const [f, setF] = useState(p); const s = k => e => setF({ ...f, [k]: e.target.type === "checkbox" ? e.target.checked : e.target.value });
  const dists = f.province ? PROVINCES[f.province] : DISTRICTS;
  return <Modal title={p.id ? "Edit project" : "Add project"} onClose={onClose} footer={<><button className="btn sec" onClick={onClose}>Cancel</button><button className="btn" disabled={!f.name || !f.companyId} onClick={() => onSave({ ...f, dailyRate: num(f.dailyRate), profitPerDay: num(f.profitPerDay ?? 50), vatRate: num(f.vatRate ?? 18) })}>Save</button></>}>
    <div className="form">
      <F label="Company" span><select value={f.companyId} onChange={s("companyId")}>{companies.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}</select></F>
      <F label="Project name" span><input value={f.name} onChange={s("name")} autoFocus /></F>
      <F label="Code"><input value={f.code} onChange={s("code")} /></F>
      <F label="Client / department"><input value={f.client} onChange={s("client")} /></F>
      <F label="Province"><select value={f.province} onChange={e => setF({ ...f, province: e.target.value, district: PROVINCES[e.target.value]?.includes(f.district) ? f.district : "" })}><option value="">Select…</option>{Object.keys(PROVINCES).map(x => <option key={x}>{x}</option>)}</select></F>
      <F label="District"><select value={f.district} onChange={e => setF({ ...f, district: e.target.value, province: provinceOf(e.target.value) })}><option value="">Select…</option>{dists.map(x => <option key={x}>{x}</option>)}</select></F>
      <F label="Site / town"><input value={f.location} onChange={s("location")} /></F>
      <F label="Default daily rate (Rs)"><input inputMode="decimal" value={f.dailyRate} onChange={s("dailyRate")} /></F>
      <F label="Profit factor per day (Rs)"><input inputMode="decimal" value={f.profitPerDay ?? 50} onChange={s("profitPerDay")} /></F>
      <F label="VAT %"><input inputMode="decimal" value={f.vatRate ?? 18} onChange={s("vatRate")} /></F>
      <label className="chk"><input type="checkbox" checked={f.epfApplies} onChange={s("epfApplies")} /> EPF/ETF applies to this project's labour</label>
      <label className="chk"><input type="checkbox" checked={f.active} onChange={s("active")} /> Project is active</label>
    </div></Modal>;
}

/* ---------------- Employees ---------------- */
function Employees({ data, setData, coFilter, co, say }) {
  const [q, setQ] = useState(""); const [proj, setProj] = useState(""); const [st, setSt] = useState("active"); const [open, setOpen] = useState(null); const [limit, setLimit] = useState(200);
  const worksFor = useMemo(() => { const m = {}; for (const l of data.lines) { (m[l.employeeId] = m[l.employeeId] || new Set()).add(l.companyId); (m[l.employeeId + "|p"] = m[l.employeeId + "|p"] || new Set()).add(l.projectId); } return m; }, [data.lines]);
  const list = data.employees.filter(e => (coFilter === "all" || e.companyId === coFilter || worksFor[e.id]?.has(coFilter)) && (!proj || e.projectId === proj || worksFor[e.id + "|p"]?.has(proj)) && (!st || e.status === st) &&
    (!q || [e.name, e.fullName, e.nic, e.epfNo, ...Object.values(e.epfNos || {}), e.code, e.designation].join(" ").toLowerCase().includes(q.toLowerCase())));
  const projName = id => data.projects.find(p => p.id === id)?.name || "—";
  const nextCode = cid => { const c = co(cid); const pre = (c?.short || "EMP").toUpperCase().slice(0, 4) + "-"; const n = data.employees.filter(e => e.companyId === cid).length + 1; return pre + String(n).padStart(4, "0"); };
  const blank = () => { const cid = coFilter !== "all" ? coFilter : data.companies[0]?.id; const pr = data.projects.find(p => p.companyId === cid); return { companyId: cid, projectId: pr?.id || "", code: nextCode(cid), name: "", fullName: "", nic: "", epfNo: "", epfNos: {}, designation: "", payType: "daily", rate: pr?.dailyRate || data.settings.defaultDailyRate, epfEligible: true, status: "active", joinDate: today(), dob: "", gender: "", phone: "", address: "", emergency: "", notes: "", banks: [], docs: [] }; };
  const exportList = () => exportXlsx("Employees.xlsx", [["Employees", [["Code", "Name", "Full name", "NIC", "Home company", "EPF numbers", "Default site", "Designation", "Pay type", "Rate", "Status", "Phone", "Salary bank", "Bank code", "Branch", "Branch code", "Account no", "Other accounts"],
    ...list.map(e => { const b = primaryBank(e) || {}; return [e.code, e.name, e.fullName, e.nic, co(e.companyId)?.short, data.companies.map(c => epfNoFor(e, c.id) && `${c.short}: ${epfNoFor(e, c.id)}`).filter(Boolean).join(", "), projName(e.projectId), e.designation, e.payType, e.rate, e.status, e.phone, b.bank, b.bankCode, b.branch, b.branchCode, b.accountNo, e.banks.filter(x => x !== b).map(x => `${x.bank} ${x.accountNo}`).join("; ")]; })]]]);
  return <>
    <header className="ph"><div><h1>Employees</h1><p className="muted">{list.length} shown · one profile per person (matched by NIC), even when they work for several companies or sites</p></div>
      <div className="row"><button className="btn sec" onClick={exportList}>Export to Excel</button><button className="btn" onClick={() => setOpen(blank())} disabled={!data.companies.length}>Add employee</button></div></header>
    <div className="filters">
      <input type="search" placeholder="Search name, NIC, EPF no, code…" value={q} onChange={e => setQ(e.target.value)} />
      <select value={proj} onChange={e => setProj(e.target.value)}><option value="">All sites</option>{data.projects.filter(p => coFilter === "all" || p.companyId === coFilter).map(p => <option key={p.id} value={p.id}>{p.name}</option>)}</select>
      <select value={st} onChange={e => setSt(e.target.value)}><option value="">Any status</option><option value="active">Active</option><option value="left">Left</option><option value="suspended">Suspended</option></select>
    </div>
    <section className="card flush"><div className="scroll"><table className="stack"><thead><tr><th>Code</th><th>Name</th><th>NIC</th><th>EPF no</th><th>Companies</th><th>Sites worked</th><th className="n">Rate</th><th>Salary account</th><th>Docs</th></tr></thead>
      <tbody>{list.slice(0, limit).map(e => { const b = primaryBank(e); const cos = [...new Set([e.companyId, ...(worksFor[e.id] || [])])].filter(Boolean); const sites = [...(worksFor[e.id + "|p"] || [])];
        return <tr key={e.id} className="click" onClick={() => setOpen(e)} tabIndex={0} onKeyDown={k => k.key === "Enter" && setOpen(e)}>
        <td>{e.code}</td><td><b>{e.name}</b><div className="muted small">{e.designation}</div></td><td>{e.nic}</td><td>{cos.map(c => epfNoFor(e, c)).filter(Boolean).join(", ") || <span className="muted">—</span>}</td><td>{cos.map(c => <CoTag key={c} co={co(c)} />)}</td>
        <td className="small">{sites.length ? sites.map(p => data.projects.find(x => x.id === p)?.code || "?").join(", ") : projName(e.projectId)}</td>
        <td className="n">{LKR(e.rate)}<div className="muted small">{e.payType === "daily" ? "per day" : "per month"}</div></td><td>{b ? <>{b.accountNo}<div className="muted small">{b.bank}{e.banks.length > 1 ? ` +${e.banks.length - 1} more` : ""}</div></> : <span className="warn">No bank</span>}</td><td>{e.docs.length || ""}</td></tr>; })}</tbody></table></div>
      {list.length > limit && <div className="row center"><button className="btn sec" onClick={() => setLimit(limit + 500)}>Show more ({list.length - limit} more)</button></div>}
      {!list.length && <Empty>No employees match.</Empty>}</section>
    {open && <EmployeeProfile e={open} data={data} co={co} say={say} onClose={() => setOpen(null)}
      onSave={x => { setData(d => ({ ...d, employees: d.employees.some(y => y.id === x.id) ? d.employees.map(y => y.id === x.id ? x : y) : [...d.employees, x] })); say("Employee saved"); setOpen(null); }}
      onDelete={x => { x.docs.forEach(dc => removeDoc(dc).catch(() => { })); setData(d => ({ ...d, employees: d.employees.filter(y => y.id !== x.id) })); setOpen(null); say("Employee deleted"); }} />}
  </>;
}

function EmployeeProfile({ e, data, co, say, onClose, onSave, onDelete }) {
  const [f, setF] = useState(() => ({ ...e, id: e.id || uid("E"), epfNos: { ...(e.epfNos || {}), ...(e.epfNo && e.companyId && !(e.epfNos || {})[e.companyId] ? { [e.companyId]: e.epfNo } : {}) } }));
  const isNew = !e.id;
  const [tab, setTab] = useState(isNew ? "profile" : "earnings"); const [del, setDel] = useState(false);
  const s = k => ev => setF({ ...f, [k]: ev.target.type === "checkbox" ? ev.target.checked : ev.target.value });
  const projs = data.projects.filter(p => p.companyId === f.companyId);
  const history = isNew ? [] : data.lines.filter(l => l.employeeId === e.id).map(l => calcLine(l, data.settings)).sort((a, b) => b.month.localeCompare(a.month));
  const dupNic = f.nic && data.employees.find(x => x.id !== f.id && normNic(x.nic) && normNic(x.nic) === normNic(f.nic));
  const save = () => onSave({ ...f, rate: num(f.rate), epfNo: f.epfNos[f.companyId] || f.epfNo || "" });
  // earnings grouped by company and site
  const groups = {}; for (const l of history) { const k = l.companyId + "|" + l.projectId; (groups[k] = groups[k] || { c: co(l.companyId), p: data.projects.find(x => x.id === l.projectId), ls: [] }).ls.push(l); }
  const T = ls => totals(ls);
  const all = T(history);
  return <Modal wide title={isNew ? "New employee" : f.name || "Employee"} onClose={onClose}
    footer={<>{!isNew && <button className="btn ghost" onClick={() => setDel(true)}>Delete employee</button>}<span className="grow" /><button className="btn sec" onClick={onClose}>Cancel</button><button className="btn" disabled={!f.name || !f.companyId} onClick={save}>Save employee</button></>}>
    <div className="tabs">{[...(isNew ? [] : [["earnings", "Earnings by site"]]), ["profile", "Profile"], ["banks", `Bank accounts (${f.banks.length})`], ["docs", `Documents (${f.docs.length})`]].map(([k, l]) => <button key={k} className={tab === k ? "on" : ""} onClick={() => setTab(k)}>{l}</button>)}</div>
    {tab === "earnings" && (history.length ? <>
      <div className="stats"><Stat accent label="Net paid to employee" value={"Rs " + LKR(all.net)} sub={`${all.days} days · ${history.length} pay lines`} /><Stat label="EPF (8% + 12%)" value={"Rs " + LKR(all.epfEmp + all.epfEr)} sub={"Employee Rs " + LKR(all.epfEmp) + " · Employer Rs " + LKR(all.epfEr)} /><Stat label="ETF 3%" value={"Rs " + LKR(all.etf)} /><Stat label="Received from departments" value={"Rs " + LKR(all.receivable)} sub={"Gross wages Rs " + LKR(all.gross)} /></div>
      {Object.values(groups).map(g => { const t = T(g.ls); return <div className="site" key={(g.c?.id || "") + (g.p?.id || "")}>
        <h3><CoTag co={g.c} /> {g.p?.name || "Unknown site"} <span className="muted small">{g.p ? `${g.p.district || ""} ${g.p.province ? "· " + g.p.province : ""}` : ""}</span></h3>
        <div className="scroll"><table><thead><tr><th>Month</th><th className="n">Days</th><th className="n">Rate</th><th className="n">Basic</th><th className="n">Other earn.</th><th className="n">EPF 8%</th><th className="n">Deductions</th><th className="n">Net paid</th><th className="n">EPF 12%</th><th className="n">ETF 3%</th><th className="n">Profit</th><th className="n">VAT</th><th className="n">From dept.</th></tr></thead>
          <tbody>{g.ls.map(l => <tr key={l.id}><td>{monthLabel(l.month)}</td><td className="n">{l.days}</td><td className="n">{LKR(l.rate)}</td><td className="n">{LKR(l.basic)}</td><td className="n">{LKR(l.gross - l.basic)}</td><td className="n">{LKR(l.epfEmp)}</td><td className="n">{LKR(l.totalDed - l.epfEmp)}</td><td className="n"><b>{LKR(l.net)}</b></td><td className="n">{LKR(l.epfEr)}</td><td className="n">{LKR(l.etf)}</td><td className="n">{LKR(l.profit)}</td><td className="n">{LKR(l.vat)}</td><td className="n">{LKR(l.receivable)}</td></tr>)}</tbody>
          <tfoot><tr><td>Total</td><td className="n">{t.days}</td><td></td><td className="n">{LKR(t.basic)}</td><td className="n">{LKR(t.gross - t.basic)}</td><td className="n">{LKR(t.epfEmp)}</td><td className="n">{LKR(t.totalDed - t.epfEmp)}</td><td className="n">{LKR(t.net)}</td><td className="n">{LKR(t.epfEr)}</td><td className="n">{LKR(t.etf)}</td><td className="n">{LKR(t.profit)}</td><td className="n">{LKR(t.vat)}</td><td className="n">{LKR(t.receivable)}</td></tr></tfoot></table></div></div>; })}
    </> : <Empty>No payroll lines yet for this employee.</Empty>)}
    {tab === "profile" && <div className="form">
      <F label="Name with initials"><input value={f.name} onChange={s("name")} autoFocus /></F>
      <F label="Full name"><input value={f.fullName} onChange={s("fullName")} /></F>
      <F label="NIC number"><input value={f.nic} onChange={s("nic")} />{dupNic && <small className="warn">Same NIC as {dupNic.name} ({dupNic.code}). One person should have one profile.</small>}</F>
      <F label="Employee code"><input value={f.code} onChange={s("code")} /></F>
      <F label="Home company"><select value={f.companyId} onChange={ev => setF({ ...f, companyId: ev.target.value, projectId: "" })}>{data.companies.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}</select></F>
      <F label="Default site"><select value={f.projectId} onChange={s("projectId")}><option value="">— Not posted —</option>{projs.map(p => <option key={p.id} value={p.id}>{p.name} ({p.district})</option>)}</select></F>
      {data.companies.map(c => <F key={c.id} label={`EPF member no at ${c.short}`}><input value={f.epfNos[c.id] || ""} onChange={ev => setF({ ...f, epfNos: { ...f.epfNos, [c.id]: ev.target.value } })} placeholder="Leave blank if not registered" /></F>)}
      <F label="Designation / skill"><input value={f.designation} onChange={s("designation")} placeholder="Unskilled, Skilled, Sanitary…" /></F>
      <F label="Pay type"><select value={f.payType} onChange={s("payType")}><option value="daily">Daily rate</option><option value="monthly">Monthly salary</option></select></F>
      <F label={f.payType === "daily" ? "Daily rate (Rs)" : "Monthly basic (Rs)"}><input inputMode="decimal" value={f.rate} onChange={s("rate")} /></F>
      <F label="Status"><select value={f.status} onChange={s("status")}><option value="active">Active</option><option value="suspended">Suspended</option><option value="left">Left</option></select></F>
      <F label="Join date"><input type="date" value={f.joinDate} onChange={s("joinDate")} /></F>
      <F label="Date of birth"><input type="date" value={f.dob} onChange={s("dob")} /></F>
      <F label="Gender"><select value={f.gender} onChange={s("gender")}><option value=""></option><option>Male</option><option>Female</option></select></F>
      <F label="Phone"><input value={f.phone} onChange={s("phone")} /></F>
      <F label="Emergency contact"><input value={f.emergency} onChange={s("emergency")} /></F>
      <F label="Address" span><input value={f.address} onChange={s("address")} /></F>
      <label className="chk span"><input type="checkbox" checked={f.epfEligible} onChange={s("epfEligible")} /> EPF/ETF is deducted for this employee</label>
      <F label="Notes" span><textarea rows={2} value={f.notes} onChange={s("notes")} /></F>
    </div>}
    {tab === "banks" && <Banks f={f} setF={setF} />}
    {tab === "docs" && <Docs f={f} setF={setF} say={say} />}
    {del && <Confirm text={`Delete ${f.name}? Their documents are deleted too. Past payroll lines are kept.`} onYes={() => onDelete(e)} onClose={() => setDel(false)} />}
  </Modal>;
}
function Banks({ f, setF }) {
  const upd = (i, k, v) => setF({ ...f, banks: f.banks.map((b, j) => j === i ? { ...b, [k]: v } : (k === "primary" && v ? { ...b, primary: false } : b)) });
  return <div>
    {f.banks.map((b, i) => <div className="bankrow" key={b.id}>
      <F label="Bank"><input list="banks" value={b.bank} onChange={e => upd(i, "bank", e.target.value)} /></F>
      <F label="Bank code"><input value={b.bankCode || ""} onChange={e => upd(i, "bankCode", e.target.value)} placeholder="e.g. 7010" /></F>
      <F label="Branch"><input value={b.branch} onChange={e => upd(i, "branch", e.target.value)} /></F>
      <F label="Branch code"><input value={b.branchCode || ""} onChange={e => upd(i, "branchCode", e.target.value)} /></F>
      <F label="Account no"><input value={b.accountNo} onChange={e => upd(i, "accountNo", e.target.value)} /></F>
      <F label="Account holder"><input value={b.accountName} onChange={e => upd(i, "accountName", e.target.value)} /></F>
      <label className="chk"><input type="radio" name="prim" checked={!!b.primary} onChange={() => upd(i, "primary", true)} /> Salary goes here</label>
      <button className="btn ghost sm" onClick={() => { const banks = f.banks.filter((_, j) => j !== i); if (banks.length && !banks.some(x => x.primary)) banks[0] = { ...banks[0], primary: true }; setF({ ...f, banks }); }}>Remove</button>
    </div>)}
    <datalist id="banks">{BANKS.map(b => <option key={b} value={b} />)}</datalist>
    {!f.banks.length && <Empty>No bank account yet.</Empty>}
    <button className="btn sec" onClick={() => setF({ ...f, banks: [...f.banks, { id: uid("B"), bank: "", bankCode: "", branch: "", branchCode: "", accountNo: "", accountName: f.name, primary: !f.banks.length }] })}>Add bank account</button>
  </div>;
}
function Docs({ f, setF, say }) {
  const [type, setType] = useState(DOC_TYPES[0]); const [busy, setBusy] = useState(false); const [preview, setPreview] = useState(null); const ref = useRef();
  const add = async files => {
    setBusy(true); const docs = [...f.docs];
    try {
      for (const file of files) {
        if (file.size > 10 * 1024 * 1024) { say(`${file.name} is over 10 MB`); continue; }
        const id = uid("D"); const path = await uploadDoc(f.id, id, file);
        docs.push({ id, path, type, name: file.name, mime: file.type, size: file.size, date: today() });
      }
    } catch (e) { say("Upload failed: " + (e.message || e)); }
    setF({ ...f, docs }); setBusy(false); ref.current.value = "";
    say("Uploaded. Remember to press Save employee.");
  };
  const open = async d => { try { const url = await docUrl(d); if (!url) return say("File not found"); setPreview({ d, url }); } catch (e) { say("Could not open: " + e.message); } };
  return <div>
    <div className="row upl"><select value={type} onChange={e => setType(e.target.value)}>{DOC_TYPES.map(t => <option key={t}>{t}</option>)}</select>
      <input ref={ref} type="file" multiple accept="image/*,application/pdf,.doc,.docx,.xlsx" onChange={e => add([...e.target.files])} disabled={busy} />{busy && <span className="muted">Uploading…</span>}</div>
    {f.docs.length ? <table><thead><tr><th>Type</th><th>File</th><th>Added</th><th className="n">Size</th><th></th></tr></thead>
      <tbody>{f.docs.map(d => <tr key={d.id}><td>{d.type}</td><td><button className="link" onClick={() => open(d)}>{d.name}</button></td><td>{d.date}</td><td className="n">{Math.round(d.size / 1024)} KB</td>
        <td><button className="btn ghost sm" onClick={() => { removeDoc(d).catch(() => { }); setF({ ...f, docs: f.docs.filter(x => x.id !== d.id) }); }}>Remove</button></td></tr>)}</tbody></table> : <Empty>No documents. Add NIC copy, photo, bank passbook and so on.</Empty>}
    {preview && <Modal wide title={preview.d.name} onClose={() => setPreview(null)} footer={<a className="btn" href={preview.url} download={preview.d.name} target="_blank" rel="noreferrer">Download</a>}>
      {(preview.d.mime || "").startsWith("image/") ? <img src={preview.url} alt={preview.d.type} style={{ maxWidth: "100%" }} /> : preview.d.mime === "application/pdf" ? <iframe title="pdf" src={preview.url} style={{ width: "100%", height: "70vh", border: 0 }} /> : <p>Preview not available. Use Download.</p>}
    </Modal>}
  </div>;
}

/* ---------------- Monthly payroll ---------------- */
function usePeriod(data, coFilter) {
  const months = [...new Set([thisMonth(), ...data.lines.map(l => l.month)])].sort().reverse();
  const [month, setMonth] = useState(() => [...new Set(data.lines.map(l => l.month))].sort().reverse()[0] || thisMonth());
  const [proj, setProj] = useState("");
  const projects = data.projects.filter(p => coFilter === "all" || p.companyId === coFilter);
  const lines = data.lines.filter(l => l.month === month && (coFilter === "all" || l.companyId === coFilter) && (!proj || l.projectId === proj)).map(l => calcLine(l, data.settings));
  const ui = <div className="filters">
    <F label="Month"><input type="month" value={month} onChange={e => setMonth(e.target.value || thisMonth())} list="months" /></F>
    <datalist id="months">{months.map(m => <option key={m} value={m} />)}</datalist>
    <F label="Project"><select value={proj} onChange={e => setProj(e.target.value)}><option value="">All projects</option>{projects.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}</select></F>
  </div>;
  return { month, setMonth, proj, setProj, lines, ui, projects };
}
const totals = ls => ["days", "basic", "allowances", "ot", "bonus", "otherEarn", "gross", "epfBase", "epfEmp", "epfEr", "etf", "advance", "otherDed", "totalDed", "net", "cost", "profit", "billed", "vat", "receivable"].reduce((o, k) => (o[k] = r2(ls.reduce((a, l) => a + (+l[k] || 0), 0)), o), {});

function newLine(month, p, e, extra) {
  return { id: uid("L"), month, companyId: p.companyId, projectId: p.id, employeeId: e.id, name: e.name, days: e.payType === "monthly" ? "" : 0, rate: e.payType === "monthly" ? e.rate : (e.rate || p.dailyRate), basicOverride: e.payType === "monthly" ? e.rate : "", allowances: 0, ot: 0, bonus: 0, otherEarn: 0, advance: 0, otherDed: 0, profitPerDay: p.profitPerDay ?? 50, vatRate: p.vatRate ?? 18, profitOverride: "", epfApplies: e.epfEligible !== false && p.epfApplies, source: "Manual", ...(extra || {}) };
}
function AddLine({ data, month, projects, defProj, onClose, onAdd }) {
  const [q, setQ] = useState(""); const [eid, setEid] = useState(""); const [pid, setPid] = useState(defProj || projects[0]?.id || ""); const [days, setDays] = useState("");
  const hits = q.length < 2 ? [] : data.employees.filter(e => [e.name, e.nic, e.code].join(" ").toLowerCase().includes(q.toLowerCase())).slice(0, 8);
  const e = data.employees.find(x => x.id === eid); const p = data.projects.find(x => x.id === pid);
  const dup = e && data.lines.some(l => l.month === month && l.employeeId === e.id && l.projectId === pid);
  return <Modal title={`Add one person to ${monthLabel(month)}`} onClose={onClose} footer={<><button className="btn sec" onClick={onClose}>Cancel</button><button className="btn" disabled={!e || !p} onClick={() => onAdd(newLine(month, p, e, { days: num(days) || 0 }))}>Add line</button></>}>
    <p className="muted small">The same person can have lines at several sites and companies in one month. Each company pays its own EPF/ETF on its own lines.</p>
    <div className="form">
      <F label="Find employee (name, NIC or code)" span><input value={q} onChange={x => { setQ(x.target.value); setEid(""); }} autoFocus />
        {hits.length > 0 && !e && <div className="hits">{hits.map(h => <button key={h.id} className="hit" onClick={() => { setEid(h.id); setQ(h.name + " · " + h.nic); }}>{h.name} <span className="muted">{h.nic} · {h.code}</span></button>)}</div>}</F>
      <F label="Site"><select value={pid} onChange={x => setPid(x.target.value)}>{projects.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}</select></F>
      <F label="Days worked"><input inputMode="decimal" value={days} onChange={x => setDays(x.target.value)} /></F>
    </div>
    {dup && <p className="warn">This person already has a line at this site for {monthLabel(month)}.</p>}
  </Modal>;
}
function Payroll({ data, setData, coFilter, co, say, go }) {
  const { month, proj, lines, ui, projects } = usePeriod(data, coFilter);
  const [q, setQ] = useState(""); const [del, setDel] = useState(null); const [adding, setAdding] = useState(false);
  const empMap = useMemo(() => new Map(data.employees.map(e => [e.id, e])), [data.employees]);
  const emp = id => empMap.get(id);
  // days worked by each person this month across ALL companies and sites (multi-site check)
  const daysAll = useMemo(() => { const m = {}; for (const l of data.lines) if (l.month === month) m[l.employeeId] = (m[l.employeeId] || 0) + num(l.days); return m; }, [data.lines, month]);
  const sitesAll = useMemo(() => { const m = {}; for (const l of data.lines) if (l.month === month) (m[l.employeeId] = m[l.employeeId] || new Set()).add(l.projectId); return m; }, [data.lines, month]);
  const dim = daysInMonth(month);
  const shown = lines.filter(l => !q || (l.name + " " + (emp(l.employeeId)?.nic || "")).toLowerCase().includes(q.toLowerCase()));
  const t = totals(shown);
  const upd = (id, k, v) => setData(d => ({ ...d, lines: d.lines.map(l => l.id === id ? { ...l, [k]: v } : l) }));
  const generate = () => {
    const targets = (proj ? projects.filter(p => p.id === proj) : projects).filter(p => p.active);
    let n = 0;
    setData(d => {
      const add = [];
      for (const p of targets) for (const e of d.employees.filter(e => e.projectId === p.id && e.status === "active")) {
        if (d.lines.some(l => l.month === month && l.employeeId === e.id && l.projectId === p.id)) continue;
        add.push(newLine(month, p, e));
      }
      n = add.length; return { ...d, lines: [...d.lines, ...add] };
    });
    setTimeout(() => say(n ? `Added ${n} employees to ${monthLabel(month)}. Enter their days.` : "Everyone posted to these projects already has a line this month"), 0);
  };
  const raw = useMemo(() => new Map(data.lines.map(l => [l.id, l])), [data.lines]);
  const numCell = (l, k) => { const v = raw.get(l.id)?.[k]; const ph = k === "basicOverride" ? LKR(l.basic) : k === "profitOverride" ? LKR(l.profit) : ""; return <td className="n"><input className="cell" inputMode="decimal" value={v === undefined || v === null ? "" : v} placeholder={ph} onChange={e => upd(l.id, k, e.target.value)} aria-label={k} /></td>; };
  return <>
    <header className="ph"><div><h1>Monthly payroll · {monthLabel(month)}</h1><p className="muted">Basic = days × rate unless you type a basic amount. EPF/ETF are calculated on {EARNINGS.filter(e => data.settings.epfLiable[e.key]).map(e => e.label.toLowerCase()).join(" + ")}.</p></div>
      <div className="row"><button className="btn sec" onClick={() => go("import")}>Import Excel</button><button className="btn sec" onClick={() => setAdding(true)} disabled={!projects.length}>Add one person</button><button className="btn" onClick={generate} disabled={!projects.length}>Add everyone posted to {proj ? "this site" : "these sites"}</button></div></header>
    <div className="row wrap">{ui}<F label="Search"><input type="search" value={q} onChange={e => setQ(e.target.value)} placeholder="Name or NIC" /></F></div>
    <div className="stats">
      <Stat accent label="Net pay" value={"Rs " + LKR(t.net)} sub={shown.length + " employees"} />
      <Stat label="Gross earnings" value={"Rs " + LKR(t.gross)} />
      <Stat label="EPF 8% + 12%" value={"Rs " + LKR(t.epfEmp + t.epfEr)} />
      <Stat label="ETF 3%" value={"Rs " + LKR(t.etf)} />
      <Stat label="Due from departments" value={"Rs " + LKR(t.receivable)} sub={"Profit Rs " + LKR(t.profit) + " · VAT Rs " + LKR(t.vat)} />
    </div>
    <section className="card flush"><div className="scroll"><table className="pay"><thead><tr><th>Employee</th><th>Project</th><th className="n">Days</th><th className="n">Rate</th><th className="n">Basic</th><th className="n">Allow.</th><th className="n">OT</th><th className="n">Bonus</th><th className="n">Other</th><th className="n">Gross</th><th className="n">EPF 8%</th><th className="n">Advance</th><th className="n">Other ded.</th><th className="n">Net pay</th><th className="n">EPF 12%</th><th className="n">ETF 3%</th><th className="n">Profit</th><th className="n">From dept.</th><th>EPF</th><th></th></tr></thead>
      <tbody>{shown.slice(0, 400).map(l => { const e = emp(l.employeeId); const flag = l.check && l.check.length; const over = daysAll[l.employeeId] > dim; const multi = sitesAll[l.employeeId]?.size > 1;
        return <tr key={l.id} className={over ? "flag" : ""}><td><b>{l.name}</b><div className="muted small">{e?.nic || "not linked"} {l.source && l.source !== "Manual" ? "· " + l.source : ""}</div>
          {multi && <div className="small info">Works at {sitesAll[l.employeeId].size} sites this month · {daysAll[l.employeeId]} days in total</div>}
          {over && <div className="warn small">⚠ {daysAll[l.employeeId]} days across all sites, more than the {dim} days in the month</div>}
          {flag ? <div className="warn small" title={l.check.join("\n")}>⚠ {l.check[0]}{l.check.length > 1 ? ` (+${l.check.length - 1})` : ""}</div> : null}</td>
          <td className="small">{data.projects.find(p => p.id === l.projectId)?.code}</td>
          {numCell(l, "days")}{numCell(l, "rate")}{numCell(l, "basicOverride")}{numCell(l, "allowances")}{numCell(l, "ot")}{numCell(l, "bonus")}{numCell(l, "otherEarn")}
          <td className="n">{LKR(l.gross)}</td><td className="n">{LKR(l.epfEmp)}</td>{numCell(l, "advance")}{numCell(l, "otherDed")}<td className="n"><b>{LKR(l.net)}</b></td><td className="n">{LKR(l.epfEr)}</td><td className="n">{LKR(l.etf)}</td>{numCell(l, "profitOverride")}<td className="n">{LKR(l.receivable)}</td>
          <td><input type="checkbox" checked={l.epfApplies !== false} onChange={ev => upd(l.id, "epfApplies", ev.target.checked)} aria-label="EPF applies" /></td>
          <td><button className="btn ghost sm" onClick={() => setData(d => ({ ...d, lines: d.lines.filter(x => x.id !== l.id) }))} aria-label="Remove line">×</button></td></tr>; })}</tbody>
      {shown.length > 0 && <tfoot><tr><td>Total</td><td></td><td className="n">{t.days}</td><td></td><td className="n">{LKR(t.basic)}</td><td className="n">{LKR(t.allowances)}</td><td className="n">{LKR(t.ot)}</td><td className="n">{LKR(t.bonus)}</td><td className="n">{LKR(t.otherEarn)}</td><td className="n">{LKR(t.gross)}</td><td className="n">{LKR(t.epfEmp)}</td><td className="n">{LKR(t.advance)}</td><td className="n">{LKR(t.otherDed)}</td><td className="n">{LKR(t.net)}</td><td className="n">{LKR(t.epfEr)}</td><td className="n">{LKR(t.etf)}</td><td className="n">{LKR(t.profit)}</td><td className="n">{LKR(t.receivable)}</td><td></td><td></td></tr></tfoot>}
    </table></div>
      {shown.length > 400 && <p className="muted center">Showing the first 400 of {shown.length} lines. Pick a site or search to narrow down.</p>}
      {!shown.length && <Empty>No payroll lines for {monthLabel(month)}. Use “Add posted employees” to start from the employee list, or import a department's Excel sheet.</Empty>}</section>
    {shown.length > 0 && <div className="row end"><button className="btn sec" onClick={() => exportXlsx(`Payroll_${month}.xlsx`, [["Payroll", [["Month", "Company", "Site", "Code", "Name", "NIC", "EPF no", "Days", "Rate", "Basic", "Allowances", "OT", "Bonus", "Other earnings", "Gross", "EPF 8%", "Advance", "Other deductions / adjustments", "Total deductions", "Net pay", "EPF 12%", "ETF 3%", "Profit factor", "Total before VAT", "VAT", "Due from department"],
      ...shown.map(l => { const e = emp(l.employeeId) || {}; return [l.month, co(l.companyId)?.short, data.projects.find(p => p.id === l.projectId)?.name, e.code, l.name, e.nic, epfNoFor(e, l.companyId), num(l.days), num(l.rate), l.basic, l.allowances, l.ot, l.bonus, l.otherEarn, l.gross, l.epfEmp, l.advance, l.otherDed, l.totalDed, l.net, l.epfEr, l.etf, l.profit, l.billed, l.vat, l.receivable]; })]]])}>Export payroll to Excel</button>
      <button className="btn ghost" onClick={() => setDel(true)}>Delete these {shown.length} lines</button></div>}
    {adding && <AddLine data={data} month={month} projects={projects} defProj={proj} onClose={() => setAdding(false)} onAdd={l => { setData(d => ({ ...d, lines: [...d.lines, l] })); setAdding(false); say(`Added ${l.name}`); }} />}
    {del && <Confirm text={`Delete ${shown.length} payroll lines for ${monthLabel(month)}?`} onYes={() => { const ids = new Set(shown.map(l => l.id)); setData(d => ({ ...d, lines: d.lines.filter(l => !ids.has(l.id)) })); }} onClose={() => setDel(false)} />}
  </>;
}

/* ---------------- Excel import with column mapping ---------------- */
function ImportPage({ data, setData, coFilter, co, say, go }) {
  const [file, setFile] = useState(null); const [wb, setWb] = useState(null); const [sheet, setSheet] = useState("");
  const [hRow, setHRow] = useState(0); const [mapping, setMapping] = useState({}); const [tplName, setTplName] = useState(""); const [tplUsed, setTplUsed] = useState(null);
  const [companyId, setCompanyId] = useState(coFilter !== "all" ? coFilter : data.companies[0]?.id || "");
  const [projectId, setProjectId] = useState(""); const [month, setMonth] = useState(thisMonth());
  const [createNew, setCreateNew] = useState(true); const [replace, setReplace] = useState(true); const [addBanks, setAddBanks] = useState(true);
  const rows = useMemo(() => wb && sheet ? XLSX.utils.sheet_to_json(wb.Sheets[sheet], { header: 1, raw: true, defval: "" }) : [], [wb, sheet]);
  const headers = useMemo(() => rows.length ? headersAt(rows, hRow) : [], [rows, hRow]);
  const projects = data.projects.filter(p => p.companyId === companyId);
  useEffect(() => { if (!projects.find(p => p.id === projectId)) setProjectId(projects[0]?.id || ""); }, [companyId]);

  const applyMapping = (hdrs, rs, h) => {
    const sig = headerSignature(hdrs);
    const t = data.templates.find(t => t.signature === sig) || data.templates.find(t => hdrs.filter(h => t.byHeader[h.toLowerCase()] !== undefined).length >= Math.max(3, hdrs.filter(Boolean).length * 0.8));
    if (t) { setMapping(Object.fromEntries(hdrs.map((h, i) => [i, t.byHeader[h.toLowerCase()] ?? ""]))); setTplUsed(t); setTplName(t.name); if (t.companyId) setCompanyId(t.companyId); if (t.projectId) setTimeout(() => setProjectId(t.projectId), 0); return; }
    setTplUsed(null); setTplName("");
    setMapping(guessMapping(rs, h, hdrs));
  };
  const onFile = async f => {
    if (!f) return; setFile(f);
    const w = XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: false });
    setWb(w);
    // pick the sheet that looks most like a salary sheet (has days + pay columns and the most people)
    let sn = w.SheetNames[0], best = -1;
    const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
    const fileMonth = (() => { const n = f.name.toLowerCase(); const i = MONTHS.findIndex(m => new RegExp("\\b" + m).test(n) || n.includes(m + "il") ); const d = n.match(/20\d\d[.\-_ ]?(0[1-9]|1[0-2])/); return i >= 0 ? i : d ? +d[1] - 1 : -1; })();
    for (const name of w.SheetNames) {
      const r = XLSX.utils.sheet_to_json(w.Sheets[name], { header: 1, raw: true, defval: "" }); if (!r.length) continue;
      const hh = detectHeaderRow(r); const mp = guessMapping(r, hh, headersAt(r, hh)); const v = Object.values(mp);
      const recs = extractRows(r, hh, mp); const people = recs.length;
      // sheets whose own figures don't agree with the standard calculation (e.g. old rate charts) rank lower
      const chk = recs.filter(x => x.srcEpfEmp !== undefined || x.srcNet !== undefined).slice(0, 40);
      const bad = chk.filter(x => { const L = calcLine({ days: x.days ?? "", rate: x.rate ?? 0, basicOverride: x.basic ?? "", allowances: x.allowances || 0, ot: x.ot || 0, otherDed: x.otherDed || 0 }, data.settings); return (x.srcEpfEmp !== undefined && Math.abs(x.srcEpfEmp - L.epfEmp) > 1) || (x.srcNet !== undefined && Math.abs(x.srcNet - L.net) > 1); }).length;
      const score = (v.includes("days") ? 30 : 0) + (v.includes("basic") || v.includes("rate") ? 30 : 0) + (v.includes("srcEpfEr") ? 10 : 0) + v.filter(Boolean).length + Math.min(people, 300) / 10 - (chk.length ? 50 * bad / chk.length : 0);
      const named = MONTHS.findIndex(m => name.toLowerCase().includes(m));
      const bonus = fileMonth < 0 || named < 0 ? 0 : named === fileMonth ? 25 : -25;
      if (score + bonus >= best) { best = score + bonus; sn = name; }
    }
    setSheet(sn);
    const rs = XLSX.utils.sheet_to_json(w.Sheets[sn], { header: 1, raw: true, defval: "" }); const h = detectHeaderRow(rs); setHRow(h); applyMapping(headersAt(rs, h), rs, h);
    const mm = f.name.match(/(20\d\d)[-_. ]?(0[1-9]|1[0-2])/); const yy = f.name.match(/20\d\d/);
    if (mm) setMonth(mm[1] + "-" + mm[2]); else if (fileMonth >= 0) setMonth((yy ? yy[0] : new Date().getFullYear()) + "-" + String(fileMonth + 1).padStart(2, "0"));
  };
  const changeSheet = sn => { setSheet(sn); const rs = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: "" }); const h = detectHeaderRow(rs); setHRow(h); applyMapping(headersAt(rs, h), rs, h); };
  const changeHRow = h => { setHRow(h); applyMapping(headersAt(rows, h), rows, h); };

  const mapped = Object.values(mapping).filter(Boolean);
  const hasId = ["name", "nic", "epfNo", "code"].some(k => mapped.includes(k));
  const hasPay = ["days", "basic", "rate"].some(k => mapped.includes(k)) || mapped.includes("srcNet");
  const recs = useMemo(() => hasId ? extractRows(rows, hRow, mapping) : [], [rows, hRow, mapping]);
  const proj = data.projects.find(p => p.id === projectId);
  const preview = useMemo(() => recs.map(r => {
    const { emp, by } = matchEmployee(r, data.employees, companyId);
    const rate = r.rate !== undefined ? r.rate : (emp?.rate ?? proj?.dailyRate ?? 0);
    const monthly = emp?.payType === "monthly";
    let basicOverride = r.basic !== undefined ? r.basic : (r.days === undefined && monthly ? rate : "");
    if (basicOverride === "" && r.days === undefined && r.rate !== undefined) basicOverride = r.rate; // only a salary column
    const line = calcLine({ days: r.days ?? "", rate, basicOverride, allowances: r.allowances || 0, ot: r.ot || 0, bonus: r.bonus || 0, otherEarn: r.otherEarn || 0, advance: r.advance || 0, otherDed: r.otherDed || 0, profitOverride: r.profit !== undefined ? r.profit : "", profitPerDay: proj?.profitPerDay ?? data.settings.profitPerDay, vatRate: proj?.vatRate ?? data.settings.vatRate, epfApplies: (emp ? emp.epfEligible !== false : true) && (proj ? proj.epfApplies : true) }, data.settings);
    const check = [];
    const near = (a, b) => Math.abs(a - b) <= 1;
    if (r.srcEpfEmp !== undefined && !near(r.srcEpfEmp, line.epfEmp)) check.push(`Sheet EPF 8% ${LKR(r.srcEpfEmp)} vs calculated ${LKR(line.epfEmp)}`);
    if (r.srcEpfEr !== undefined && !near(r.srcEpfEr, line.epfEr)) check.push(`Sheet EPF 12% ${LKR(r.srcEpfEr)} vs calculated ${LKR(line.epfEr)}`);
    if (r.srcEtf !== undefined && !near(r.srcEtf, line.etf)) check.push(`Sheet ETF ${LKR(r.srcEtf)} vs calculated ${LKR(line.etf)}`);
    if (r.srcNet !== undefined && !near(r.srcNet, line.net)) check.push(`Sheet net ${LKR(r.srcNet)} vs calculated ${LKR(line.net)}`);
    if (r.srcVat !== undefined && !near(r.srcVat, line.vat)) check.push(`Sheet VAT ${LKR(r.srcVat)} vs calculated ${LKR(line.vat)}`);
    if (r.srcReceivable !== undefined && !near(r.srcReceivable, line.receivable)) check.push(`Sheet total ${LKR(r.srcReceivable)} vs calculated ${LKR(line.receivable)}`);
    return { r, emp, by, line, check };
  }), [recs, data.employees, companyId, projectId, data.settings, data.projects]);
  const nNew = preview.filter(p => !p.emp).length, nCheck = preview.filter(p => p.check.length).length;
  const paid = preview.filter(p => p.line.gross > 0), nZero = preview.length - paid.length;

  const saveTemplate = () => {
    if (!tplName.trim()) return say("Give the format a name first, e.g. “KSTC monthly sheet”");
    const byHeader = Object.fromEntries(headers.map((h, i) => [h.toLowerCase(), mapping[i] || ""]));
    const t = { id: tplUsed?.id || uid("T"), name: tplName.trim(), signature: headerSignature(headers), byHeader, companyId, projectId, headerRow: hRow };
    setData(d => ({ ...d, templates: [...d.templates.filter(x => x.id !== t.id), t] })); setTplUsed(t); say("Format saved. Next time a sheet with these columns is opened, this mapping is applied automatically.");
  };
  const doImport = () => {
    let created = 0, linesN = 0;
    setData(d => {
      let employees = [...d.employees]; let lines = d.lines;
      if (replace) { const ids = new Set(preview.filter(p => p.emp && p.line.gross > 0).map(p => p.emp.id)); lines = lines.filter(l => !(l.month === month && l.projectId === projectId && ids.has(l.employeeId))); }
      const add = [];
      for (const p of preview) {
        let e = p.emp && employees.find(x => x.id === p.emp.id);
        if (!e) {
          if (!createNew) continue;
          const c = co(companyId); const n = employees.filter(x => x.companyId === companyId).length + 1;
          e = { id: uid("E"), code: p.r.code || ((c?.short || "EMP").toUpperCase().slice(0, 4) + "-" + String(n).padStart(4, "0")), companyId, projectId, name: p.r.name || "(no name)", fullName: "", nic: p.r.nic || "", epfNo: p.r.epfNo || "", epfNos: p.r.epfNo ? { [companyId]: String(p.r.epfNo) } : {}, designation: p.r.designation || "", payType: "daily", rate: num(p.line.rate) || proj?.dailyRate || 0, epfEligible: proj ? proj.epfApplies : true, status: "active", joinDate: "", dob: "", gender: "", phone: p.r.phone || "", address: "", emergency: "", notes: `Created from import: ${file.name}`, banks: [], docs: [] };
          employees.push(e); created++;
        } else {
          const patch = {};
          if (!e.nic && p.r.nic) patch.nic = p.r.nic; if (!e.designation && p.r.designation) patch.designation = p.r.designation;
          if (p.r.epfNo && !(e.epfNos || {})[companyId]) { patch.epfNos = { ...(e.epfNos || {}), [companyId]: String(p.r.epfNo) }; if (!e.epfNo && e.companyId === companyId) patch.epfNo = String(p.r.epfNo); }
          if (Object.keys(patch).length) { e = { ...e, ...patch }; employees = employees.map(x => x.id === e.id ? e : x); }
        }
        if (addBanks && p.r.accountNo && !e.banks.some(b => String(b.accountNo).replace(/\D/g, "") === String(p.r.accountNo).replace(/\D/g, ""))) {
          e = { ...e, banks: [...e.banks.map(b => ({ ...b, primary: false })), { id: uid("B"), bank: normBank(p.r.bank, p.r.bankCode), bankCode: p.r.bankCode || "", branch: p.r.branch || "", branchCode: p.r.branchCode || "", accountNo: String(p.r.accountNo), accountName: e.name, primary: true }] };
          employees = employees.map(x => x.id === e.id ? e : x);
        }
        const L = p.line;
        if (!(L.gross > 0)) continue; // on the roster but no days this month: keep the profile, no pay line
        add.push({ id: uid("L"), month, companyId, projectId, employeeId: e.id, name: e.name, days: L.days, rate: L.rate, basicOverride: L.basicOverride, allowances: L.allowances, ot: L.ot, bonus: L.bonus, otherEarn: L.otherEarn, advance: L.advance, otherDed: L.otherDed, profitOverride: L.profitOverride, profitPerDay: L.profitPerDay, vatRate: L.vatRate, epfApplies: L.epfApplies, source: file.name, check: p.check });
      }
      linesN = add.length;
      return { ...d, employees, lines: [...lines, ...add], demo: d.demo };
    });
    setTimeout(() => { say(`Imported ${linesN} pay lines${created ? `, created ${created} new employees` : ""}`); go("payroll"); }, 0);
  };

  return <>
    <header className="ph"><div><h1>Import a department's Excel sheet</h1><p className="muted">Every department's layout is different. Tell the app once which column is which, save it as a format, and the next sheet in that layout maps itself.</p></div></header>
    <section className="card">
      <div className="steps"><b className={file ? "done" : "now"}>1. Choose file</b><b className={file ? (hasId && hasPay ? "done" : "now") : ""}>2. Match columns</b><b className={hasId && hasPay ? "now" : ""}>3. Check and import</b></div>
      <label className="drop" onDragOver={e => e.preventDefault()} onDrop={e => { e.preventDefault(); onFile(e.dataTransfer.files[0]); }}>
        <input type="file" accept=".xlsx,.xls,.csv,.ods" onChange={e => onFile(e.target.files[0])} />
        {file ? <span><b>{file.name}</b> · {rows.length} rows · click to choose another file</span> : <span><b>Drop an Excel or CSV file here</b> or click to choose</span>}
      </label>
      {wb && <div className="form four">
        <F label="Sheet"><select value={sheet} onChange={e => changeSheet(e.target.value)}>{wb.SheetNames.map(s => <option key={s}>{s}</option>)}</select></F>
        <F label="Header row (column titles)"><select value={hRow} onChange={e => changeHRow(+e.target.value)}>{rows.slice(0, 30).map((r, i) => <option key={i} value={i}>Row {i + 1}: {r.filter(Boolean).slice(0, 4).join(" | ").slice(0, 50)}</option>)}</select></F>
        <F label="Company"><select value={companyId} onChange={e => setCompanyId(e.target.value)}>{data.companies.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}</select></F>
        <F label="Project"><select value={projectId} onChange={e => setProjectId(e.target.value)}>{projects.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}</select></F>
        <F label="Pay month"><input type="month" value={month} onChange={e => setMonth(e.target.value)} /></F>
      </div>}
    </section>
    {wb && <section className="card">
      <div className="ph"><div><h3>Match the columns</h3><p className="muted small">{tplUsed ? <>Using saved format <b>{tplUsed.name}</b>. Change anything below and save again.</> : "Guessed from the column titles. Check each one. Several allowance columns can all map to Allowance; they are added together."}</p></div>
        <div className="row"><input placeholder="Format name, e.g. KSTC monthly" value={tplName} onChange={e => setTplName(e.target.value)} style={{ width: 220 }} /><button className="btn sec" onClick={saveTemplate}>Save format</button></div></div>
      <div className="scroll"><table className="map"><thead><tr><th>Column</th><th>Title in sheet</th><th>Sample values</th><th>Means</th></tr></thead>
        <tbody>{headers.map((h, i) => <tr key={i} className={mapping[i] ? "" : "dim"}><td>{colLetter(i)}</td><td><b>{h}</b></td><td className="small muted">{rows.slice(hRow + 1, hRow + 4).map(r => r[i]).filter(v => v !== "").join(" · ").slice(0, 60)}</td>
          <td><select value={mapping[i] || ""} onChange={e => setMapping({ ...mapping, [i]: e.target.value })}>
            {["", "Employee", "Pay", "Billing", "Deductions", "Bank", "Cross-check"].map(g => g ? <optgroup key={g} label={g}>{FIELDS.filter(f => f.group === g).map(f => <option key={f.key} value={f.key}>{f.label}</option>)}</optgroup> : <option key="ig" value="">— Ignore this column —</option>)}
          </select></td></tr>)}</tbody></table></div>
      {!hasId && <p className="warn">Map at least one column to Employee name, NIC, EPF number or Employee code.</p>}
      {hasId && !hasPay && <p className="warn">Map Days worked + Daily rate, or a Basic salary column.</p>}
    </section>}
    {wb && hasId && hasPay && <section className="card">
      <div className="ph"><div><h3>Check before importing · {preview.length} rows</h3><p className="muted small">{paid.length} people paid this month{nZero ? ` · ${nZero} on the list with no days (their profiles are created/updated, no pay line)` : ""} · {preview.length - nNew} already in the system · {nNew} new · <span className={nCheck ? "warn" : ""}>{nCheck} need a look</span> (our EPF/ETF, net or VAT differs from the sheet by more than Rs 1)</p></div></div>
      <div className="scroll tall"><table><thead><tr><th>Row</th><th>Name</th><th>NIC</th><th>Match</th><th className="n">Days</th><th className="n">Basic</th><th className="n">Allow.</th><th className="n">Gross</th><th className="n">EPF 8%</th><th className="n">EPF 12%</th><th className="n">ETF 3%</th><th className="n">Net</th><th className="n">From dept.</th><th>Notes</th></tr></thead>
        <tbody>{[...preview].sort((a, b) => (b.check.length > 0) - (a.check.length > 0) || (b.line.gross > 0) - (a.line.gross > 0)).map((p, i) => <tr key={i} className={p.check.length ? "flag" : p.line.gross > 0 ? "" : "dim"}><td>{p.r._row}</td><td>{p.r.name || p.emp?.name}</td><td>{p.r.nic || p.emp?.nic}</td><td>{p.emp ? <span className="ok">✓ {p.by}</span> : <span className="new">New</span>}</td>
          <td className="n">{p.line.days}</td><td className="n">{LKR(p.line.basic)}</td><td className="n">{LKR(p.line.allowances)}</td><td className="n">{LKR(p.line.gross)}</td><td className="n">{LKR(p.line.epfEmp)}</td><td className="n">{LKR(p.line.epfEr)}</td><td className="n">{LKR(p.line.etf)}</td><td className="n"><b>{LKR(p.line.net)}</b></td><td className="n">{LKR(p.line.receivable)}</td><td className="small warn">{p.check.join("; ")}</td></tr>)}</tbody></table></div>
      <div className="opts">
        <label className="chk"><input type="checkbox" checked={createNew} onChange={e => setCreateNew(e.target.checked)} /> Create the {nNew} new employees (otherwise their rows are skipped)</label>
        <label className="chk"><input type="checkbox" checked={addBanks} onChange={e => setAddBanks(e.target.checked)} /> Add bank accounts from the sheet when the employee doesn't have that account yet</label>
        <label className="chk"><input type="checkbox" checked={replace} onChange={e => setReplace(e.target.checked)} /> Replace these employees' existing {month} lines for this project (avoids double pay when re-importing)</label>
      </div>
      <div className="row end"><button className="btn" disabled={!projectId || !preview.length} onClick={doImport}>Import {paid.length} pay lines into {monthLabel(month)}</button></div>
      {!projectId && <p className="warn">Create a project for this company first.</p>}
    </section>}
    {!wb && data.templates.length > 0 && <section className="card"><h3>Saved formats</h3><ul className="tpl">{data.templates.map(t => <li key={t.id}><b>{t.name}</b> <span className="muted small">{Object.values(t.byHeader).filter(Boolean).length} mapped columns · {co(t.companyId)?.short} {data.projects.find(p => p.id === t.projectId)?.name || ""}</span></li>)}</ul></section>}
  </>;
}

/* ---------------- EPF / ETF ---------------- */
function EpfPage({ data, coFilter, co }) {
  const { month, lines, ui } = usePeriod(data, coFilter);
  const empMap = useMemo(() => new Map(data.employees.map(e => [e.id, e])), [data.employees]);
  const emp = id => empMap.get(id) || {};
  const comps = data.companies.filter(c => coFilter === "all" || c.id === coFilter);
  const byEmp = cid => { const m = {}; for (const l of lines.filter(l => l.companyId === cid && l.epfBase > 0)) { const k = l.employeeId; m[k] = m[k] || { e: emp(k), name: l.name, base: 0, epfEmp: 0, epfEr: 0, etf: 0 }; m[k].base += l.epfBase; m[k].epfEmp += l.epfEmp; m[k].epfEr += l.epfEr; m[k].etf += l.etf; } return Object.values(m).map(x => ({ ...x, epfNo: epfNoFor(x.e, cid) })).sort((a, b) => String(a.epfNo).localeCompare(String(b.epfNo), undefined, { numeric: true })); };
  const exp = c => { const rs = byEmp(c.id); exportXlsx(`EPF_ETF_${c.short}_${month}.xlsx`, [
    ["EPF", [[c.name], ["EPF registration no", c.epfRegNo], ["Contribution period", monthLabel(month)], [], ["EPF no", "Name", "NIC", "Total earnings", "Employee 8%", "Employer 12%", "Total 20%"], ...rs.map(x => [x.epfNo, x.name, x.e.nic, r2(x.base), r2(x.epfEmp), r2(x.epfEr), r2(x.epfEmp + x.epfEr)]), [], ["Total", "", "", r2(rs.reduce((a, x) => a + x.base, 0)), r2(rs.reduce((a, x) => a + x.epfEmp, 0)), r2(rs.reduce((a, x) => a + x.epfEr, 0)), r2(rs.reduce((a, x) => a + x.epfEmp + x.epfEr, 0))]]],
    ["ETF", [[c.name], ["ETF registration no", c.etfRegNo || ""], ["Contribution period", monthLabel(month)], [], ["EPF no", "Name", "NIC", "Total earnings", "ETF 3%"], ...rs.map(x => [x.epfNo, x.name, x.e.nic, r2(x.base), r2(x.etf)]), [], ["Total", "", "", r2(rs.reduce((a, x) => a + x.base, 0)), r2(rs.reduce((a, x) => a + x.etf, 0))]]]]); };
  return <>
    <header className="ph"><div><h1>EPF and ETF · {monthLabel(month)}</h1><p className="muted">Employee {data.settings.epfEmp}% and employer {data.settings.epfEr}% EPF, employer {data.settings.etf}% ETF, by company, from the monthly payroll.</p></div></header>
    {ui}
    {comps.map(c => { const rs = byEmp(c.id); const t = k => rs.reduce((a, x) => a + x[k], 0); const missing = rs.filter(x => !x.epfNo).length;
      return <section className="card" key={c.id}>
        <div className="ph"><div><h3><CoTag co={c} /> {c.name}</h3><p className="muted small">EPF reg. {c.epfRegNo || "not set"} · {rs.length} members{missing ? <span className="warn"> · {missing} without an EPF number</span> : ""}</p></div>{rs.length > 0 && <button className="btn sec" onClick={() => exp(c)}>Export EPF & ETF sheets</button>}</div>
        {rs.length ? <><div className="stats"><Stat label="Employee 8%" value={"Rs " + LKR(t("epfEmp"))} /><Stat label="Employer 12%" value={"Rs " + LKR(t("epfEr"))} /><Stat accent label="EPF payable" value={"Rs " + LKR(t("epfEmp") + t("epfEr"))} /><Stat label="ETF payable 3%" value={"Rs " + LKR(t("etf"))} /></div>
          <div className="scroll"><table className="stack"><thead><tr><th>EPF no</th><th>Name</th><th>NIC</th><th className="n">Earnings</th><th className="n">8%</th><th className="n">12%</th><th className="n">Total EPF</th><th className="n">ETF 3%</th></tr></thead>
            <tbody>{rs.map((x, i) => <tr key={i}><td>{x.epfNo || <span className="warn">missing</span>}</td><td>{x.name}</td><td>{x.e.nic}</td><td className="n">{LKR(x.base)}</td><td className="n">{LKR(x.epfEmp)}</td><td className="n">{LKR(x.epfEr)}</td><td className="n"><b>{LKR(x.epfEmp + x.epfEr)}</b></td><td className="n">{LKR(x.etf)}</td></tr>)}</tbody></table></div></> : <Empty>No EPF contributions for this month.</Empty>}
      </section>; })}
  </>;
}

/* ---------------- Bank deposits ---------------- */
function BankPage({ data, coFilter, co }) {
  const { month, lines, ui } = usePeriod(data, coFilter);
  const [bankF, setBankF] = useState("");
  const empMap = useMemo(() => new Map(data.employees.map(e => [e.id, e])), [data.employees]);
  // one deposit per employee per company (a company pays its own labour, even if they worked at several of its sites)
  const agg = {};
  for (const l of lines) { const k = l.companyId + "|" + l.employeeId; agg[k] = agg[k] || { l, net: 0, days: 0, sites: new Set() }; agg[k].net += l.net; agg[k].days += num(l.days); agg[k].sites.add(l.projectId); }
  const rows = Object.values(agg).map(({ l, net, days, sites }) => { const e = empMap.get(l.employeeId) || { banks: [] }; const b = primaryBank(e); return { e, name: e.name || l.name, co: co(l.companyId), b, net: r2(net), days, sites: [...sites].map(p => data.projects.find(x => x.id === p)?.code).join(", ") }; }).filter(r => r.net > 0);
  const bankName = r => normBank(r.b?.bank, r.b?.bankCode) || "No bank account";
  const banks = [...new Set(rows.map(bankName))].sort();
  const shown = rows.filter(r => !bankF || bankName(r) === bankF);
  const groups = {}; for (const r of shown) { const k = (r.co?.short || "") + " · " + bankName(r); (groups[k] = groups[k] || []).push(r); }
  const head = ["Company", "Code", "Name", "NIC", "Bank", "Bank code", "Branch", "Branch code", "Account no", "Account name", "Days", "Sites", "Amount"];
  const toRow = r => [r.co?.short, r.e.code, r.name, r.e.nic, bankName(r), r.b?.bankCode || Object.keys(BANK_CODES).find(k => BANK_CODES[k] === bankName(r)) || "", r.b?.branch, r.b?.branchCode, r.b?.accountNo, r.b?.accountName || r.name, r.days, r.sites, r.net];
  const exp = () => exportXlsx(`Bank_deposits_${bankF ? bankF.replace(/\W+/g, "_") + "_" : ""}${month}.xlsx`, Object.entries(groups).map(([k, rs]) => [k, [[`Salary deposits for ${monthLabel(month)} · ${k}`], [], head, ...rs.map(toRow), [], ["", "", "Total", "", "", "", "", "", "", "", r2(rs.reduce((a, r) => a + r.days, 0)), "", r2(rs.reduce((a, r) => a + r.net, 0))]]]));
  return <>
    <header className="ph"><div><h1>Bank deposits · {monthLabel(month)}</h1><p className="muted">Net salary to each employee's salary account, by company and bank. Pick a bank to produce that bank's list. EPF/ETF is on its own report.</p></div>{shown.length > 0 && <button className="btn" onClick={exp}>Export {bankF || "all banks"}</button>}</header>
    <div className="row wrap">{ui}<F label="Bank"><select value={bankF} onChange={e => setBankF(e.target.value)}><option value="">All banks</option>{banks.map(b => <option key={b}>{b}</option>)}</select></F></div>
    <div className="chips">{banks.map(b => { const rs = rows.filter(r => bankName(r) === b); return <button key={b} className={"chip" + (bankF === b ? " on" : "")} onClick={() => setBankF(bankF === b ? "" : b)}>{b} <b>{rs.length}</b> · Rs {LKR(rs.reduce((a, r) => a + r.net, 0))}</button>; })}</div>
    {Object.entries(groups).map(([k, rs]) => <section className="card" key={k}><div className="ph"><h3 className={/No bank/.test(k) ? "warn" : ""}>{k}</h3><b>Rs {LKR(rs.reduce((a, r) => a + r.net, 0))} · {rs.length} people</b></div>
      <div className="scroll"><table className="stack"><thead><tr><th>Name</th><th>NIC</th><th>Branch</th><th>Account no</th><th>Sites</th><th className="n">Amount</th></tr></thead>
        <tbody>{rs.map((r, i) => <tr key={i}><td>{r.name}</td><td>{r.e.nic}</td><td>{r.b?.branch}{r.b?.branchCode ? ` (${r.b.branchCode})` : ""}</td><td>{r.b?.accountNo || <span className="warn">add in employee profile</span>}</td><td className="small">{r.sites}</td><td className="n">{LKR(r.net)}</td></tr>)}</tbody></table></div></section>)}
    {!rows.length && <Empty>No payroll for this month.</Empty>}
    <p className="muted small">Bank upload file layouts (People's Bank, BOC and others) will be added when the formats are provided. Until then the Excel export above has every field a bank list needs.</p>
  </>;
}

/* ---------------- Department billing ---------------- */
function BillingPage({ data, coFilter, co }) {
  const { month, lines, ui } = usePeriod(data, coFilter);
  const bySite = {}; for (const l of lines) (bySite[l.projectId] = bySite[l.projectId] || []).push(l);
  const sites = Object.entries(bySite).map(([pid, ls]) => ({ p: data.projects.find(x => x.id === pid) || { name: "Unknown" }, ls, t: totals(ls) }));
  const all = totals(lines);
  const exp = () => exportXlsx(`Department_billing_${month}.xlsx`, [["Summary", [["Department billing", monthLabel(month)], [], ["Company", "Site", "Client / department", "Labourers", "Days", "Gross wages", "EPF 8% (deducted)", "Net to labourers", "EPF 12%", "ETF 3%", "Profit factor", "Total before VAT", "VAT", "Total due"],
    ...sites.map(x => [co(x.p.companyId)?.short, x.p.name, x.p.client, new Set(x.ls.map(l => l.employeeId)).size, x.t.days, x.t.gross, x.t.epfEmp, x.t.net, x.t.epfEr, x.t.etf, x.t.profit, x.t.billed, x.t.vat, x.t.receivable]),
    [], ["Total", "", "", new Set(lines.map(l => l.employeeId)).size, all.days, all.gross, all.epfEmp, all.net, all.epfEr, all.etf, all.profit, all.billed, all.vat, all.receivable]]],
    ...sites.map(x => [x.p.code || x.p.name, [[x.p.name, monthLabel(month)], [], ["Name", "NIC", "Days", "Rate", "Gross", "EPF 8%", "Net", "EPF 12%", "ETF 3%", "Profit", "Total before VAT", "VAT", "Total"], ...x.ls.map(l => [l.name, data.employees.find(e => e.id === l.employeeId)?.nic, num(l.days), num(l.rate), l.gross, l.epfEmp, l.net, l.epfEr, l.etf, l.profit, l.billed, l.vat, l.receivable]), [], ["Total", "", x.t.days, "", x.t.gross, x.t.epfEmp, x.t.net, x.t.epfEr, x.t.etf, x.t.profit, x.t.billed, x.t.vat, x.t.receivable]]])]);
  return <>
    <header className="ph"><div><h1>Department billing · {monthLabel(month)}</h1><p className="muted">What each department owes the company for the labour it supplied: wages + EPF 12% + ETF 3% + profit factor, plus VAT.</p></div>{lines.length > 0 && <button className="btn" onClick={exp}>Export billing</button>}</header>
    {ui}
    <div className="stats"><Stat accent label="Total due from departments" value={"Rs " + LKR(all.receivable)} /><Stat label="Wages (gross)" value={"Rs " + LKR(all.gross)} /><Stat label="EPF 12% + ETF 3%" value={"Rs " + LKR(all.epfEr + all.etf)} /><Stat label="Profit factor + VAT" value={"Rs " + LKR(all.profit + all.vat)} sub={"Profit Rs " + LKR(all.profit) + " · VAT Rs " + LKR(all.vat)} /></div>
    <section className="card flush"><div className="scroll"><table><thead><tr><th>Site</th><th>Company</th><th className="n">People</th><th className="n">Days</th><th className="n">Gross</th><th className="n">EPF 12%</th><th className="n">ETF 3%</th><th className="n">Profit</th><th className="n">Before VAT</th><th className="n">VAT</th><th className="n">Total due</th></tr></thead>
      <tbody>{sites.map(x => <tr key={x.p.id || x.p.name}><td><b>{x.p.name}</b><div className="muted small">{x.p.client}</div></td><td><CoTag co={co(x.p.companyId)} /></td><td className="n">{new Set(x.ls.map(l => l.employeeId)).size}</td><td className="n">{x.t.days}</td><td className="n">{LKR(x.t.gross)}</td><td className="n">{LKR(x.t.epfEr)}</td><td className="n">{LKR(x.t.etf)}</td><td className="n">{LKR(x.t.profit)}</td><td className="n">{LKR(x.t.billed)}</td><td className="n">{LKR(x.t.vat)}</td><td className="n"><b>{LKR(x.t.receivable)}</b></td></tr>)}</tbody></table></div>
      {!lines.length && <Empty>No payroll for this month.</Empty>}</section>
  </>;
}

/* ---------------- Payslips ---------------- */
function Payslips({ data, coFilter, co }) {
  const { month, lines, ui } = usePeriod(data, coFilter);
  return <>
    <header className="ph noprint"><div><h1>Payslips · {monthLabel(month)}</h1><p className="muted">{lines.length} payslips. Print or save as PDF; two fit on each A4 page.</p></div>{lines.length > 0 && <button className="btn" onClick={() => window.print()}>Print payslips</button>}</header>
    <div className="noprint">{ui}</div>
    <div className="slips">{lines.map(l => { const e = data.employees.find(x => x.id === l.employeeId) || {}; const c = co(l.companyId) || {}; const p = data.projects.find(x => x.id === l.projectId) || {}; const b = primaryBank(e);
      return <div className="slip" key={l.id}><div className="slip-h" style={{ borderColor: c.color }}><b>{c.name}</b><span>Payslip · {monthLabel(month)}</span></div>
        <div className="slip-i"><div><small>Employee</small>{l.name}</div><div><small>Code / EPF no</small>{e.code} / {epfNoFor(e, l.companyId) || "—"}</div><div><small>NIC</small>{e.nic}</div><div><small>Site</small>{p.name}</div></div>
        <div className="slip-t"><table><tbody>
          <tr><td>Basic ({l.days || "–"} days × {LKR(l.rate)})</td><td className="n">{LKR(l.basic)}</td></tr>
          {EARNINGS.slice(1).filter(x => l[x.key]).map(x => <tr key={x.key}><td>{x.label}</td><td className="n">{LKR(l[x.key])}</td></tr>)}
          <tr className="sub"><td>Gross earnings</td><td className="n">{LKR(l.gross)}</td></tr></tbody></table>
          <table><tbody><tr><td>EPF employee {data.settings.epfEmp}%</td><td className="n">{LKR(l.epfEmp)}</td></tr>
            {DEDUCTIONS.filter(x => num(l[x.key])).map(x => <tr key={x.key}><td>{x.label}</td><td className="n">{LKR(l[x.key])}</td></tr>)}
            <tr className="sub"><td>Total deductions</td><td className="n">{LKR(l.totalDed)}</td></tr></tbody></table></div>
        <div className="slip-f"><span>Employer EPF {data.settings.epfEr}%: {LKR(l.epfEr)} · ETF {data.settings.etf}%: {LKR(l.etf)}</span><b>Net pay Rs {LKR(l.net)}</b></div>
        {b && <div className="small muted">Paid to {b.bank} {b.branch} · {b.accountNo}</div>}
      </div>; })}</div>
    {!lines.length && <Empty>No payroll for this month.</Empty>}
  </>;
}

/* ---------------- Settings ---------------- */
function Settings({ data, setData, say, role, auth }) {
  const s = data.settings; const [conf, setConf] = useState(null); const ref = useRef();
  const set = (k, v) => setData(d => ({ ...d, settings: { ...d.settings, [k]: v } }));
  const backup = () => {
    const blob = new Blob([JSON.stringify({ app: "ABS Group Payroll", version: 2, savedAt: new Date().toISOString(), data })], { type: "application/json" });
    const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = `ABS_payroll_backup_${today()}.json`; a.click();
  };
  const restore = async f => {
    try { const j = JSON.parse(await f.text()); if (!j.data?.employees) throw 0; setData(d => ({ ...j.data, settings: { ...DEFAULT_SETTINGS, ...j.data.settings } })); say("Backup restored. Saving…"); }
    catch { say("That file is not a payroll backup"); } ref.current.value = "";
  };
  return <>
    <header className="ph"><div><h1>Settings and users</h1></div></header>
    {cloud && role === "admin" && <Users me={auth.user.id} say={say} />}
    {cloud && <MyPassword say={say} />}
    <section className="card"><h3>Rates</h3>
      <div className="form four">
        <F label="EPF employee %"><input inputMode="decimal" value={s.epfEmp} onChange={e => set("epfEmp", num(e.target.value))} /></F>
        <F label="EPF employer %"><input inputMode="decimal" value={s.epfEr} onChange={e => set("epfEr", num(e.target.value))} /></F>
        <F label="ETF employer %"><input inputMode="decimal" value={s.etf} onChange={e => set("etf", num(e.target.value))} /></F>
        <F label="Default daily rate (Rs)"><input inputMode="decimal" value={s.defaultDailyRate} onChange={e => set("defaultDailyRate", num(e.target.value))} /></F>
        <F label="Default profit factor per day (Rs)"><input inputMode="decimal" value={s.profitPerDay} onChange={e => set("profitPerDay", num(e.target.value))} /></F>
        <F label="Default VAT %"><input inputMode="decimal" value={s.vatRate} onChange={e => set("vatRate", num(e.target.value))} /></F>
      </div>
      <p className="muted small">Each site can override the daily rate, profit factor and VAT in Projects / sites.</p>
      <h3>Which earnings count for EPF/ETF</h3><p className="muted small">Tick the components that form “total earnings” for EPF and ETF. Please confirm these with your accountant.</p>
      <div className="row wrap">{EARNINGS.map(e => <label className="chk" key={e.key}><input type="checkbox" checked={!!s.epfLiable[e.key]} onChange={ev => set("epfLiable", { ...s.epfLiable, [e.key]: ev.target.checked })} /> {e.label}</label>)}</div>
    </section>
    <section className="card"><h3>Saved Excel formats</h3>
      {data.templates.length ? <table><tbody>{data.templates.map(t => <tr key={t.id}><td><b>{t.name}</b></td><td className="muted small">{Object.values(t.byHeader).filter(Boolean).length} columns mapped</td><td><button className="btn ghost sm" onClick={() => setData(d => ({ ...d, templates: d.templates.filter(x => x.id !== t.id) }))}>Delete</button></td></tr>)}</tbody></table> : <Empty>None yet. Save one from the Import page.</Empty>}
    </section>
    <section className="card"><h3>Backup</h3>
      <p className="muted small">{cloud ? "Data is stored in the cloud database and is shared by everyone you approve. You can also download a full copy (documents stay in cloud storage)." : "Local demo mode: data is stored in this browser only."}</p>
      <div className="row wrap"><button className="btn" onClick={backup}>Download backup</button>
        {role === "admin" && <label className="btn sec">Restore from backup<input ref={ref} type="file" accept=".json" hidden onChange={e => e.target.files[0] && restore(e.target.files[0])} /></label>}
        {role === "admin" && <button className="btn ghost" onClick={() => setConf({ t: "Delete ALL payroll lines (every month)? Employees, sites and companies are kept. Download a backup first.", f: () => setData(d => ({ ...d, lines: [] })) })}>Delete all payroll lines</button>}
      </div>
    </section>
    {conf && <Confirm text={conf.t} onYes={conf.f} onClose={() => setConf(null)} />}
  </>;
}
function Users({ me, say }) {
  const [users, setUsers] = useState(null); const [f, setF] = useState({ name: "", email: "", password: "", role: "staff" }); const [busy, setBusy] = useState(false); const [pwFor, setPwFor] = useState(null); const [npw, setNpw] = useState("");
  const load = () => listUsers().then(setUsers).catch(e => say(e.message));
  useEffect(() => { load(); }, []);
  const change = async (u, role, approved) => { try { await setUserAccess(u.user_id, role, approved); load(); say("Access updated"); } catch (e) { say(e.message); } };
  const create = async e => { e.preventDefault(); setBusy(true); try { await adminUsers({ action: "create", ...f }); say(`Account created for ${f.email}. Give them the password; they can change it in Settings.`); setF({ name: "", email: "", password: "", role: "staff" }); load(); } catch (err) { say(err.message); } setBusy(false); };
  const setPw = async () => { try { await adminUsers({ action: "password", user_id: pwFor.user_id, password: npw }); say(`New password set for ${pwFor.email}`); setPwFor(null); setNpw(""); } catch (e) { say(e.message); } };
  return <section className="card"><h3>Users</h3><p className="muted small">Add each staff member here and tell them their password. Admin and staff can edit; viewers can only look.</p>
    <form className="form" onSubmit={create}>
      <F label="Name"><input value={f.name} onChange={e => setF({ ...f, name: e.target.value })} required /></F>
      <F label="Email"><input type="email" value={f.email} onChange={e => setF({ ...f, email: e.target.value })} required /></F>
      <F label="Password (8+ characters)"><input value={f.password} minLength={8} onChange={e => setF({ ...f, password: e.target.value })} required /></F>
      <F label="Role"><select value={f.role} onChange={e => setF({ ...f, role: e.target.value })}><option value="staff">Staff</option><option value="viewer">Viewer</option><option value="admin">Admin</option></select></F>
      <div className="f"><span>&nbsp;</span><button className="btn" disabled={busy}>{busy ? "Adding…" : "Add user"}</button></div>
    </form>
    {users ? <div className="scroll" style={{ marginTop: 14 }}><table className="stack"><thead><tr><th>Name</th><th>Email</th><th>Role</th><th>Access</th><th></th></tr></thead>
      <tbody>{users.map(u => <tr key={u.user_id}><td>{u.name || "—"}</td><td>{u.email}</td>
        <td>{u.user_id === me ? u.role : <select value={u.role} onChange={e => change(u, e.target.value, u.approved)}><option value="admin">Admin</option><option value="staff">Staff</option><option value="viewer">Viewer</option></select>}</td>
        <td>{u.user_id === me ? "You" : u.approved ? <button className="btn ghost sm" onClick={() => change(u, u.role, false)}>Remove access</button> : <button className="btn sm" onClick={() => change(u, u.role, true)}>Approve</button>}</td>
        <td>{u.user_id !== me && <button className="btn sec sm" onClick={() => { setPwFor(u); setNpw(""); }}>Set password</button>}</td></tr>)}</tbody></table></div> : <p className="muted">Loading…</p>}
    {pwFor && <Modal title={`New password for ${pwFor.email}`} onClose={() => setPwFor(null)} footer={<><button className="btn sec" onClick={() => setPwFor(null)}>Cancel</button><button className="btn" disabled={npw.length < 8} onClick={setPw}>Save password</button></>}><F label="New password (8+ characters)"><input value={npw} onChange={e => setNpw(e.target.value)} autoFocus /></F></Modal>}
  </section>;
}
function MyPassword({ say }) {
  const [a, setA] = useState(""); const [b, setB] = useState("");
  return <section className="card"><h3>My password</h3>
    <form className="form" onSubmit={async e => { e.preventDefault(); if (a !== b) return say("The two passwords don't match"); try { await changeMyPassword(a); setA(""); setB(""); say("Password changed"); } catch (err) { say(err.message); } }}>
      <F label="New password"><input type="password" autoComplete="new-password" minLength={8} value={a} onChange={e => setA(e.target.value)} required /></F>
      <F label="Repeat new password"><input type="password" autoComplete="new-password" minLength={8} value={b} onChange={e => setB(e.target.value)} required /></F>
      <div className="f"><span>&nbsp;</span><button className="btn">Change password</button></div>
    </form></section>;
}

createRoot(document.getElementById("root")).render(<Root />);
