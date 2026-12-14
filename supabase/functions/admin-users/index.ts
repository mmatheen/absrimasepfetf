// Admin-only user management for ABS Group Payroll: create staff accounts and reset passwords.
// The caller's session token is checked here, and they must be an approved admin in app_users.
import { createClient } from "npm:@supabase/supabase-js@2";

const cors = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { ...cors, "Content-Type": "application/json" } });

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response("ok", { headers: cors });
  if (req.method !== "POST") return json({ error: "POST only" }, 405);
  const admin = createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!, { auth: { persistSession: false } });
  const token = (req.headers.get("Authorization") || "").replace(/^Bearer\s+/i, "");
  const { data: who, error: whoErr } = await admin.auth.getUser(token);
  if (whoErr || !who?.user) return json({ error: "Please sign in again" }, 401);
  const { data: me } = await admin.from("app_users").select("role, approved").eq("user_id", who.user.id).maybeSingle();
  if (!me || !me.approved || me.role !== "admin") return json({ error: "Only an admin can manage users" }, 403);

  let body: any; try { body = await req.json(); } catch { return json({ error: "Bad request" }, 400); }
  const { action } = body || {};
  if (action === "create") {
    const email = String(body.email || "").trim().toLowerCase();
    const password = String(body.password || "");
    const role = ["admin", "staff", "viewer"].includes(body.role) ? body.role : "staff";
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return json({ error: "Enter a valid email" }, 400);
    if (password.length < 8) return json({ error: "Password must be at least 8 characters" }, 400);
    const { data, error } = await admin.auth.admin.createUser({ email, password, email_confirm: true, user_metadata: { name: body.name || "" } });
    if (error) return json({ error: error.message }, 400);
    await admin.from("app_users").update({ role, approved: true, name: body.name || "" }).eq("user_id", data.user!.id);
    return json({ ok: true, id: data.user!.id });
  }
  if (action === "password") {
    const password = String(body.password || "");
    if (password.length < 8) return json({ error: "Password must be at least 8 characters" }, 400);
    if (!body.user_id) return json({ error: "Missing user" }, 400);
    const { error } = await admin.auth.admin.updateUserById(body.user_id, { password, email_confirm: true });
    if (error) return json({ error: error.message }, 400);
    return json({ ok: true });
  }
  return json({ error: "Unknown action" }, 400);
});
