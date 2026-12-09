// Where the dashboard keeps uploaded files, how users sign in and how it hands
// exports to the viewer. This file is the ChatGPT-hosted version (Next API
// routes + R2). Other builds swap it for a file with the same exports:
// site/qsc-platform.supabase.ts (GitHub Pages + Supabase) and
// artifact/qsc-platform.claude.ts (Claude artifact).

export type DatasetType = "report" | "om" | "comment" | "organization";
export type DatasetInfo = { filename: string; updatedAt: string; size?: number };

/** True when the page shows its own e-mail/password sign-in. */
export const usesBuiltInLogin = true;

/** Whether a saved sign-in is still valid. */
export async function checkSignedIn(): Promise<boolean> {
  const response = await fetch("/api/login", { cache: "no-store" });
  return Boolean((await response.json()).signedIn);
}

/** Sign in. Resolves "" on success, otherwise the message to show. */
export async function signIn(user: string, password: string): Promise<string> {
  const response = await fetch("/api/login", {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ email: user, password }),
    }),
    result = await response.json().catch(() => ({}));
  return response.ok ? "" : result.message || "เข้าสู่ระบบไม่สำเร็จ";
}

export async function signOut(): Promise<void> {
  await fetch("/api/login", { method: "DELETE" });
}

/** Read a file that ships with the site (the Excel and PowerPoint templates). */
export async function loadSiteFile(name: string): Promise<ArrayBuffer> {
  const response = await fetch(`/${name}`, { cache: "no-store" });
  if (!response.ok) throw Error(`โหลดไฟล์ ${name} ไม่สำเร็จ`);
  return response.arrayBuffer();
}

/** Offer a generated file to the viewer. Resolves false if they decline. */
export async function saveFile(filename: string, data: Blob): Promise<boolean> {
  const url = URL.createObjectURL(data),
    a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
  return true;
}

export async function listDatasets(): Promise<Partial<Record<DatasetType, DatasetInfo | null>>> {
  const response = await fetch("/api/datasets", { cache: "no-store" });
  if (!response.ok) throw Error("โหลดข้อมูลที่บันทึกไว้ไม่สำเร็จ");
  const metadata = await response.json();
  return metadata.datasets || {};
}

export async function loadDataset(type: DatasetType): Promise<ArrayBuffer | null> {
  const response = await fetch(`/api/datasets?type=${type}`, { cache: "no-store" });
  return response.ok ? response.arrayBuffer() : null;
}

/** Save an uploaded file, merge it into the stored history, and return the merged file. */
export async function saveDataset(
  type: DatasetType,
  source: ArrayBuffer,
  filename: string,
): Promise<ArrayBuffer> {
  const response = await fetch(`/api/datasets?type=${type}`, {
      method: "PUT",
      headers: {
        "content-type": "application/octet-stream",
        "x-file-name": encodeURIComponent(filename),
      },
      body: source,
    }),
    result = await response.json().catch(() => ({}));
  if (!response.ok) throw Error(result.message || "บันทึกไฟล์ไม่สำเร็จ");
  const combined = await loadDataset(type);
  if (!combined) throw Error("บันทึกแล้ว แต่โหลดประวัติไม่สำเร็จ กรุณารีเฟรช");
  return combined;
}
