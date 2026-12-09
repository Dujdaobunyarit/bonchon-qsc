// GitHub Pages + Supabase version of app/qsc-platform.ts (same exports).
// Sign-in, saved datasets and the upload log are Postgres functions
// (supabase/schema.sql); workbooks and templates live in the private bucket
// qsc-files and are read and written through signed URLs from the edge
// function qsc-files (supabase/functions/qsc-files).
import { mergeHistory } from "../app/qsc-history.js";
import type { DatasetInfo, DatasetType } from "../app/qsc-platform";
import { SUPABASE_KEY, SUPABASE_URL } from "./config";

export type { DatasetInfo, DatasetType };

export const usesBuiltInLogin = true;

const TOKEN_KEY = "qsc_token",
  SESSION_ENDED = "เซสชันหมดอายุ กรุณาเข้าสู่ระบบอีกครั้ง",
  XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

let token: string | null = null;
try {
  token = localStorage.getItem(TOKEN_KEY);
} catch {}

const keepToken = (value: string | null) => {
  token = value;
  try {
    if (value) localStorage.setItem(TOKEN_KEY, value);
    else localStorage.removeItem(TOKEN_KEY);
  } catch {}
};

/** The page (app/page.tsx) shows the sign-in form again on this event. */
const sessionEnded = () => {
  keepToken(null);
  if (typeof window !== "undefined") window.dispatchEvent(new Event("qsc-signed-out"));
  return Error(SESSION_ENDED);
};

const headers = { apikey: SUPABASE_KEY, "Content-Type": "application/json" };

async function rpc<T>(fn: string, args: Record<string, unknown>): Promise<T> {
  const response = await fetch(`${SUPABASE_URL}/rest/v1/rpc/${fn}`, {
      method: "POST",
      headers,
      body: JSON.stringify(args),
    }),
    text = await response.text();
  if (!response.ok) {
    if (text.includes("not_logged_in")) throw sessionEnded();
    throw Error(`เชื่อมต่อฐานข้อมูลไม่สำเร็จ (${response.status})`);
  }
  return (text ? JSON.parse(text) : null) as T;
}

async function files<T>(body: Record<string, unknown>): Promise<T> {
  const response = await fetch(`${SUPABASE_URL}/functions/v1/qsc-files`, {
      method: "POST",
      headers,
      body: JSON.stringify({ token, ...body }),
    }),
    result = await response.json().catch(() => ({}));
  if (response.status === 401) throw sessionEnded();
  if (!response.ok) throw Error(`เชื่อมต่อที่เก็บไฟล์ไม่สำเร็จ (${result.error || response.status})`);
  return result as T;
}

async function download(path: string): Promise<ArrayBuffer> {
  const { url } = await files<{ url: string }>({ action: "download", path }),
    response = await fetch(url, { cache: "no-store" });
  if (!response.ok) throw Error("โหลดไฟล์จากที่เก็บไม่สำเร็จ");
  return response.arrayBuffer();
}

async function upload(buffer: ArrayBuffer, request: Record<string, unknown>): Promise<string> {
  const { path, url } = await files<{ path: string; url: string }>({ action: "upload", ...request }),
    response = await fetch(url, {
      method: "PUT",
      headers: { "Content-Type": XLSX_TYPE, "x-upsert": request.kind === "template" ? "true" : "false" },
      body: new Blob([buffer], { type: XLSX_TYPE }),
    });
  if (!response.ok)
    throw Error(
      response.status === 413 ? "ไฟล์ใหญ่เกินไป (เกิน 50 MB)" : `บันทึกไฟล์ไม่สำเร็จ (${response.status})`,
    );
  return path;
}

/** Whether a saved sign-in is still valid. */
export async function checkSignedIn(): Promise<boolean> {
  if (!token) return false;
  const result = await rpc<{ ok: boolean }>("qsc_whoami", { p_token: token });
  if (!result.ok) keepToken(null);
  return result.ok;
}

/** Sign in. Resolves "" on success, otherwise the message to show. */
export async function signIn(user: string, password: string): Promise<string> {
  const result = await rpc<{ ok: boolean; token?: string; set_password?: boolean }>("qsc_login", {
    p_user: user,
    p_pw: password,
  });
  if (result.ok && result.token) {
    keepToken(result.token);
    return "";
  }
  if (result.set_password) {
    // A new account has no password yet: the first one typed becomes it.
    const first = await rpc<{ ok: boolean; token?: string; error?: string }>("qsc_set_first_password", {
      p_user: user,
      p_pw: password,
    });
    if (first.ok && first.token) {
      keepToken(first.token);
      return "";
    }
    return first.error === "short"
      ? "เข้าใช้ครั้งแรก: ตั้งรหัสผ่านอย่างน้อย 6 ตัวอักษร"
      : "ตั้งรหัสผ่านไม่สำเร็จ";
  }
  return "ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง";
}

export async function signOut(): Promise<void> {
  const ending = token;
  keepToken(null);
  if (ending) await rpc("qsc_logout", { p_token: ending }).catch(() => undefined);
}

/** The Excel and PowerPoint templates (company data) are kept in storage. */
export const loadSiteFile = (name: string) => download(`templates/${name}`);

export async function saveFile(filename: string, data: Blob): Promise<boolean> {
  const url = URL.createObjectURL(data),
    a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
  return true;
}

type Pointer = { type: DatasetType; path: string; filename: string; size: number; updatedAt: string };

const pointers = async () =>
  new Map((await rpc<Pointer[]>("qsc_datasets_list", { p_token: token })).map((p) => [p.type, p] as const));

let lastList: Map<DatasetType, Pointer> | null = null;

export async function listDatasets(): Promise<Partial<Record<DatasetType, DatasetInfo | null>>> {
  lastList = await pointers();
  return Object.fromEntries(
    [...lastList].map(([type, p]) => [type, { filename: p.filename, updatedAt: p.updatedAt, size: p.size }]),
  );
}

export async function loadDataset(type: DatasetType): Promise<ArrayBuffer | null> {
  const pointer = (lastList ?? (lastList = await pointers())).get(type);
  return pointer ? download(pointer.path) : null;
}

export async function saveDataset(
  type: DatasetType,
  source: ArrayBuffer,
  filename: string,
): Promise<ArrayBuffer> {
  const previous = (await pointers()).get(type) ?? null,
    previousSource = previous ? await download(previous.path) : null,
    output: ArrayBuffer =
      type === "organization"
        ? source
        : mergeHistory(previousSource, source, type === "report" || type === "om"),
    // The Organization file is not merged: its original upload is the working file.
    sameFile = output === source,
    original = await upload(source, { type, kind: "original" }),
    merged = sameFile ? original : await upload(output, { type, kind: "merged" }),
    result = await rpc<{ ok: boolean; conflict?: boolean; old_path?: string | null }>("qsc_dataset_set", {
      p_token: token,
      p_type: type,
      p_prev_path: previous?.path ?? null,
      p_path: merged,
      p_filename: filename,
      p_size: output.byteLength,
      p_keep: sameFile,
      p_original_path: original,
      p_original_size: source.byteLength,
    });
  if (!result.ok) {
    if (!sameFile) files({ action: "remove", path: merged }).catch(() => undefined);
    throw Error("มีผู้อัปโหลดพร้อมกัน กรุณาอัปโหลดอีกครั้งเพื่อรวมกับข้อมูลล่าสุด");
  }
  lastList = null;
  // The previous merged file is replaced; every original upload is kept.
  if (result.old_path) files({ action: "remove", path: result.old_path }).catch(() => undefined);
  return output;
}

/** Replace a template in storage (admins only). */
export async function saveTemplate(name: string, data: ArrayBuffer): Promise<void> {
  await upload(data, { kind: "template", name });
}
