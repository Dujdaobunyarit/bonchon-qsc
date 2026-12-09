// Where the dashboard keeps uploaded files and how it hands exports to the
// viewer. This file is the ChatGPT-hosted version (Next API routes + R2).
// The Claude artifact build swaps it for artifact/qsc-platform.claude.ts,
// which exports the same names.

export type DatasetType = "report" | "om" | "comment" | "organization";
export type DatasetInfo = { filename: string; updatedAt: string; size?: number };

/** True when the page shows its own e-mail/password sign-in. */
export const usesBuiltInLogin = true;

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
