// Claude artifact version of app/qsc-platform.ts (same exports).
// Uploaded workbooks are kept as `assets` (base64 text, since assets take
// text but not .xlsx), with a pointer per dataset in the `db` store.
// Exports go through the `downloads` capability.
import { mergeHistory } from "../app/qsc-history.js";
import type { DatasetInfo, DatasetType } from "../app/qsc-platform";

export type { DatasetInfo, DatasetType };

export const usesBuiltInLogin = false;

// Access is controlled by who the artifact is shared with on claude.ai.
export const checkSignedIn = async () => true;
export const signIn = async (_user: string, _password: string) => "";
export const signOut = async () => undefined;

type Use = (name: string) => Promise<any>;

const claudeUse = async (name: string): Promise<any> => {
  // The runtime adds window.claude around page start; give it a moment.
  for (let i = 0; i < 50; i++) {
    const use = (window as any).claude?.use as Use | undefined;
    if (use) return use(name);
    await new Promise((resolve) => setTimeout(resolve, 100));
  }
  return null;
};

const withTimeout = <T,>(promise: Promise<T>, ms: number, message: string) =>
  new Promise<T>((resolve, reject) => {
    const timer = setTimeout(() => reject(Error(message)), ms);
    promise.then(
      (value) => { clearTimeout(timer); resolve(value); },
      (error) => { clearTimeout(timer); reject(error); },
    );
  });

const store = () =>
  withTimeout(
    claudeUse("db"),
    30000,
    "เชื่อมต่อที่เก็บข้อมูลของ Claude ไม่ได้ กรุณาเปิดหน้านี้ใหม่อีกครั้ง",
  );

const pointer = async (type: DatasetType) => {
  const db = await store();
  if (!db) throw Error("ต้องเข้าสู่ระบบ Claude เพื่อโหลดข้อมูลที่บันทึกไว้");
  return db.doc(`datasets/${type}`);
};

const toBase64 = (buffer: ArrayBuffer) => {
  const bytes = new Uint8Array(buffer),
    parts: string[] = [];
  for (let i = 0; i < bytes.length; i += 0x8000)
    parts.push(String.fromCharCode(...bytes.subarray(i, i + 0x8000)));
  return btoa(parts.join(""));
};

const fromBase64 = (text: string) => {
  const binary = atob(text.trim()),
    bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes.buffer;
};

/** Templates ship as base64 text (.b64.txt): artifacts do not serve .xlsx/.pptx. */
export async function loadSiteFile(name: string): Promise<ArrayBuffer> {
  const response = await fetch(`${name}.b64.txt`);
  if (!response.ok) throw Error(`โหลดไฟล์ ${name} ไม่สำเร็จ`);
  return fromBase64(await response.text());
}

const errorText = (e: unknown) =>
  e && typeof e === "object" && "code" in e ? String((e as any).code) : "";

export async function saveFile(filename: string, data: Blob): Promise<boolean> {
  const downloads = await claudeUse("downloads");
  if (!downloads)
    throw Error("หน้านี้ดาวน์โหลดไฟล์ไม่ได้ในมุมมองนี้ กรุณาเปิดหน้าเว็บนี้บน claude.ai ด้วยคอมพิวเตอร์");
  try {
    await downloads.save({ filename, data });
    return true;
  } catch (e) {
    const code = errorText(e);
    if (code === "declined") return false;
    if (code === "rate_limited") throw Error("มีหน้าต่างดาวน์โหลดเปิดอยู่แล้ว กรุณากดยืนยันหรือปิดก่อน แล้วลองอีกครั้ง");
    if (code === "host_unavailable") throw Error("แอปนี้บันทึกไฟล์ไม่ได้ กรุณาเปิดหน้าเว็บนี้บนเบราว์เซอร์หรือคอมพิวเตอร์");
    throw Error(`ดาวน์โหลดไม่สำเร็จ (${code || "unknown"})`);
  }
}

export async function listDatasets(): Promise<Partial<Record<DatasetType, DatasetInfo | null>>> {
  const types: DatasetType[] = ["report", "om", "comment", "organization"],
    entries = await Promise.all(
      types.map(async (type) => {
        const snap = await (await pointer(type)).get(),
          body = snap.exists ? (snap.data() as any) : null;
        return [type, body?.assetId ? { filename: String(body.filename || `${type}.xlsx`), updatedAt: String(body.updatedAt || ""), size: Number(body.size || 0) } : null] as const;
      }),
    );
  return Object.fromEntries(entries);
}

const readAsset = async (assetId: string) => {
  if (!/^[A-Za-z0-9_-]+$/.test(assetId)) throw Error("ข้อมูลที่บันทึกไว้เสียหาย");
  const response = await fetch(`/_blob/${assetId}`, { cache: "no-store" });
  if (!response.ok) return null;
  return fromBase64(await response.text());
};

export async function loadDataset(type: DatasetType): Promise<ArrayBuffer | null> {
  const snap = await (await pointer(type)).get(),
    body = snap.exists ? (snap.data() as any) : null;
  return body?.assetId ? readAsset(String(body.assetId)) : null;
}

export async function saveDataset(
  type: DatasetType,
  source: ArrayBuffer,
  filename: string,
): Promise<ArrayBuffer> {
  const assets = await claudeUse("assets");
  if (!assets)
    throw Error("บัญชีนี้อัปโหลดไฟล์ไม่ได้ ต้องได้รับสิทธิ์ Editor ของหน้านี้ก่อน (ขอจากเจ้าของหน้า)");
  const db = await store();
  if (!db) throw Error("ต้องเข้าสู่ระบบ Claude เพื่อบันทึกไฟล์");
  const ref = db.doc(`datasets/${type}`),
    before = await ref.get(),
    previous = before.exists ? (before.data() as any) : null,
    previousSource = previous?.assetId ? await readAsset(String(previous.assetId)) : null,
    output: ArrayBuffer =
      type === "organization"
        ? source
        : mergeHistory(previousSource, source, type === "report" || type === "om"),
    updatedAt = new Date().toISOString(),
    upload = async (buffer: ArrayBuffer) => {
      try {
        return await assets.upload(new Blob([toBase64(buffer)], { type: "text/plain" }), { type: "text/plain" });
      } catch (e) {
        const code = errorText(e);
        if (code === "quota_or_state") throw Error("พื้นที่เก็บไฟล์ของหน้านี้เต็ม กรุณาแจ้งเจ้าของหน้า");
        if (code === "too_large") throw Error("ไฟล์ใหญ่เกินไป (เกิน 24 MB หลังรวมประวัติ)");
        throw Error(`บันทึกไฟล์ไม่สำเร็จ (${code || "unknown"})`);
      }
    };
  // Keep the uploaded original before replacing the merged working file.
  // The Organization file is not merged, so one stored copy serves as both;
  // it is then kept (keep: true) when the next one replaces it.
  const sameFile = output === source,
    merged = await upload(output),
    original = sameFile ? merged : await upload(source);
  await db.collection("uploads").add({
    type,
    filename,
    updatedAt,
    assetId: original.id,
    size: source.byteLength,
  });
  const latest = await ref.get(),
    latestBody = latest.exists ? (latest.data() as any) : null;
  if ((latestBody?.assetId || null) !== (previous?.assetId || null))
    throw Error("มีผู้อัปโหลดพร้อมกัน กรุณาอัปโหลดอีกครั้งเพื่อรวมกับข้อมูลล่าสุด");
  await ref.set({ assetId: merged.id, filename, updatedAt, size: output.byteLength, keep: sameFile });
  // The previous merged file is no longer needed (its originals are kept).
  if (previous?.assetId && !previous.keep)
    assets.delete(String(previous.assetId)).catch(() => undefined);
  return output;
}
