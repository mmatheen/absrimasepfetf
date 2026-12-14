// Persistence: Supabase (cloud) when configured, otherwise this browser (local mode, used for offline/demo/testing).
import { createClient } from "@supabase/supabase-js";
import { SUPABASE_URL, SUPABASE_KEY } from "./config.js";
import { DEFAULT_SETTINGS, loadLocal, saveLocal, putDocLocal, getDocLocal, delDocLocal } from "./core.js";

const forceLocal = typeof location !== "undefined" && /[?&]local\b/.test(location.search);
export const cloud = !!(SUPABASE_URL && SUPABASE_KEY) && !forceLocal;
export const sb = cloud ? createClient(SUPABASE_URL, SUPABASE_KEY, { auth: { persistSession: true, autoRefreshToken: true } }) : null;

// collection key in app state -> table and typed columns
const TABLES = {
  companies: { table: "companies", cols: () => ({}) },
  projects: { table: "projects", cols: d => ({ company_id: d.companyId || null }) },
  employees: { table: "employees", cols: d => ({ company_id: d.companyId || null, project_id: d.projectId || null, nic: d.nic || null, name: d.name || null }) },
  lines: { table: "payroll_lines", cols: d => ({ month: d.month, company_id: d.companyId || null, project_id: d.projectId || null, employee_id: d.employeeId || null }) },
  templates: { table: "import_templates", cols: () => ({}) },
};

async function fetchAll(table) {
  const out = []; const size = 1000;
  for (let from = 0; ; from += size) {
    const { data, error } = await sb.from(table).select("id,doc").order("id").range(from, from + size - 1);
    if (error) throw error;
    out.push(...data.map(r => ({ ...r.doc, id: r.id })));
    if (data.length < size) break;
  }
  return out;
}

export async function loadAll() {
  if (!cloud) return loadLocal();
  const d = {};
  const keys = Object.keys(TABLES);
  const res = await Promise.all(keys.map(k => fetchAll(TABLES[k].table)));
  keys.forEach((k, i) => d[k] = res[i]);
  const { data: s, error } = await sb.from("app_settings").select("doc").eq("id", "main").maybeSingle();
  if (error) throw error;
  d.settings = { ...DEFAULT_SETTINGS, ...(s?.doc || {}), epfLiable: { ...DEFAULT_SETTINGS.epfLiable, ...(s?.doc?.epfLiable || {}) } };
  return d;
}

const chunk = (a, n) => { const o = []; for (let i = 0; i < a.length; i += n) o.push(a.slice(i, i + n)); return o; };

/** Write only what changed between two snapshots of app state. */
export async function persist(prev, next) {
  if (!cloud) { if (!saveLocal(next)) throw new Error("This browser's storage is full"); return; }
  for (const [k, { table, cols }] of Object.entries(TABLES)) {
    const a = prev?.[k] || [], b = next[k] || [];
    if (a === b) continue;
    const old = new Map(a.map(x => [x.id, x]));
    const ids = new Set(b.map(x => x.id));
    const up = b.filter(x => old.get(x.id) !== x && JSON.stringify(old.get(x.id)) !== JSON.stringify(x));
    const del = a.filter(x => !ids.has(x.id)).map(x => x.id);
    for (const c of chunk(up, 500)) { const { error } = await sb.from(table).upsert(c.map(x => ({ id: x.id, doc: x, ...cols(x) }))); if (error) throw error; }
    for (const c of chunk(del, 200)) { const { error } = await sb.from(table).delete().in("id", c); if (error) throw error; }
  }
  if (prev?.settings !== next.settings) {
    const { error } = await sb.from("app_settings").upsert({ id: "main", doc: next.settings }); if (error) throw error;
  }
}

/* ---- employee documents ---- */
const safe = s => String(s).replace(/[^\w.\-]+/g, "_").slice(-80);
export async function uploadDoc(empId, docId, file) {
  if (!cloud) { await putDocLocal(docId, file); return docId; }
  const path = `${empId || "new"}/${docId}-${safe(file.name)}`;
  const { error } = await sb.storage.from("employee-docs").upload(path, file, { contentType: file.type || "application/octet-stream", upsert: true });
  if (error) throw error;
  return path;
}
export async function docUrl(d) {
  if (!cloud) { const b = await getDocLocal(d.id); return b ? URL.createObjectURL(b) : null; }
  const { data, error } = await sb.storage.from("employee-docs").createSignedUrl(d.path, 600);
  if (error) throw error;
  return data.signedUrl;
}
export async function removeDoc(d) {
  if (!cloud) return delDocLocal(d.id);
  await sb.storage.from("employee-docs").remove([d.path]);
}

/* ---- users ---- */
export async function me() {
  const { data: { user } } = await sb.auth.getUser();
  if (!user) return null;
  const { data } = await sb.from("app_users").select("*").eq("user_id", user.id).maybeSingle();
  return { user, profile: data };
}
export async function listUsers() { const { data, error } = await sb.from("app_users").select("*").order("created_at"); if (error) throw error; return data; }
export async function setUserAccess(uid, role, approved) { const { error } = await sb.rpc("set_user_access", { target: uid, new_role: role, is_approved: approved }); if (error) throw error; }
export async function adminUsers(body) {
  const { data, error } = await sb.functions.invoke("admin-users", { body });
  if (error) { let m = error.message; try { m = (await error.context.json()).error || m; } catch { } throw new Error(m); }
  if (data?.error) throw new Error(data.error);
  return data;
}
export async function changeMyPassword(pw) { const { error } = await sb.auth.updateUser({ password: pw }); if (error) throw error; }
