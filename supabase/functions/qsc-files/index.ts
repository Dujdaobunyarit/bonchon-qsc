// Edge function qsc-files: short-lived signed URLs for the private bucket
// qsc-files, for users signed in to the Q.S.C. dashboard (token from qsc_login).
// Deployed with verify_jwt off: it checks the dashboard session token itself.
//
// POST { token, action: "download", path }               -> { url }
// POST { token, action: "upload", type, kind }            -> { path, url }  kind: merged | original
// POST { token, action: "upload", kind: "template", name } -> { path, url }  admins only
// POST { token, action: "remove", path }                  -> { ok }  an unused datasets/ file
import { createClient } from "jsr:@supabase/supabase-js@2";

const BUCKET = "qsc-files";
const TYPES = ["report", "om", "comment", "organization"];
const TEMPLATES = ["qsc-template.pptx", "score-audit-template.xlsx", "qsc-report-template.xlsx"];
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const PATH = /^(datasets|uploads|templates)\/[A-Za-z0-9._-]+(\/[A-Za-z0-9._-]+)*$/;

const cors = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const json = (body: unknown, status = 200) =>
  new Response(JSON.stringify(body), { status, headers: { ...cors, "Content-Type": "application/json" } });

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response("ok", { headers: cors });
  if (req.method !== "POST") return json({ error: "method_not_allowed" }, 405);

  let body: Record<string, unknown>;
  try {
    body = await req.json();
  } catch {
    return json({ error: "bad_request" }, 400);
  }
  const token = String(body.token ?? "");
  if (!UUID.test(token)) return json({ error: "not_logged_in" }, 401);

  const admin = createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!, {
    auth: { persistSession: false },
  });
  const { data: who, error: whoError } = await admin.rpc("qsc_whoami", { p_token: token });
  if (whoError) return json({ error: "server_error" }, 500);
  if (!who?.ok) return json({ error: "not_logged_in" }, 401);

  const files = admin.storage.from(BUCKET);
  const action = String(body.action ?? "");

  if (action === "download") {
    const path = String(body.path ?? "");
    if (!PATH.test(path) || path.includes("..")) return json({ error: "bad_path" }, 400);
    const { data, error } = await files.createSignedUrl(path, 300);
    if (error || !data) return json({ error: "not_found" }, 404);
    return json({ url: data.signedUrl });
  }

  if (action === "upload") {
    const kind = String(body.kind ?? "");
    let path: string;
    if (kind === "template") {
      if (!who.admin) return json({ error: "admin_only" }, 403);
      const name = String(body.name ?? "");
      if (!TEMPLATES.includes(name)) return json({ error: "bad_name" }, 400);
      path = `templates/${name}`;
    } else {
      const type = String(body.type ?? "");
      if (!TYPES.includes(type) || !["merged", "original"].includes(kind)) return json({ error: "bad_request" }, 400);
      const stamp = new Date().toISOString().replace(/\D/g, "").slice(0, 14);
      path = `${kind === "merged" ? "datasets" : "uploads"}/${type}/${stamp}-${crypto.randomUUID().slice(0, 8)}.xlsx`;
    }
    const { data, error } = await files.createSignedUploadUrl(path, { upsert: kind === "template" });
    if (error || !data) return json({ error: "server_error" }, 500);
    return json({ path, url: data.signedUrl });
  }

  if (action === "remove") {
    const path = String(body.path ?? "");
    if (!path.startsWith("datasets/") || !PATH.test(path) || path.includes("..")) return json({ error: "bad_path" }, 400);
    const { data: inUse, error } = await admin.from("qsc_datasets").select("type").eq("path", path);
    if (error) return json({ error: "server_error" }, 500);
    if (inUse?.length) return json({ error: "in_use" }, 409);
    await files.remove([path]);
    return json({ ok: true });
  }

  return json({ error: "bad_action" }, 400);
});
