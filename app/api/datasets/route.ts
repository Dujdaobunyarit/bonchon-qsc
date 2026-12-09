import { mergeHistory } from "@/app/qsc-history.js";
import { env } from "cloudflare:workers";
import { NextRequest, NextResponse } from "next/server";
import { isQscSignedIn } from "@/app/qsc-session";

export const runtime = "edge";

const DATASETS = {
  report: "qsc/latest-report.xlsx",
  om: "qsc/latest-om-report.xlsx",
  comment: "qsc/latest-comment.xlsx",
  organization: "qsc/latest-organization.xlsx",
} as const;
type DatasetType = keyof typeof DATASETS;

function datasetType(request: NextRequest): DatasetType | null {
  const value = request.nextUrl.searchParams.get("type") || "";
  return value in DATASETS ? (value as DatasetType) : null;
}

function bucket() {
  if (!env.BUCKET) throw new Error("QSC file storage is unavailable");
  return env.BUCKET;
}

export async function GET(request: NextRequest) {
  if (!isQscSignedIn(request))
    return NextResponse.json({ message: "กรุณาเข้าสู่ระบบ" }, { status: 401 });
  try {
    const type = datasetType(request);
    if (request.nextUrl.searchParams.has("type")) {
      if (!type)
        return NextResponse.json({ message: "ประเภทไฟล์ไม่ถูกต้อง" }, { status: 400 });
      const object = await bucket().get(DATASETS[type]);
      if (!object)
        return NextResponse.json({ message: "ยังไม่มีไฟล์ที่บันทึกไว้" }, { status: 404 });
      return new Response(object.body, {
        headers: {
          "content-type":
            object.httpMetadata?.contentType ||
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          "x-file-name": encodeURIComponent(object.customMetadata?.filename || `${type}.xlsx`),
          "x-updated-at": object.customMetadata?.updatedAt || object.uploaded.toISOString(),
          "cache-control": "no-store",
        },
      });
    }
    const entries = await Promise.all(
      (Object.keys(DATASETS) as DatasetType[]).map(async (name) => {
        const object = await bucket().head(DATASETS[name]);
        return [name, object ? {
          filename: object.customMetadata?.filename || `${name}.xlsx`,
          updatedAt: object.customMetadata?.updatedAt || object.uploaded.toISOString(),
          size: object.size,
        } : null] as const;
      }),
    );
    return NextResponse.json({ datasets: Object.fromEntries(entries) });
  } catch (error) {
    console.error("Unable to load QSC datasets", error);
    return NextResponse.json({ message: "ไม่สามารถโหลดข้อมูลที่บันทึกไว้ได้" }, { status: 503 });
  }
}

export async function PUT(request: NextRequest) {
  if (!isQscSignedIn(request))
    return NextResponse.json({ message: "กรุณาเข้าสู่ระบบ" }, { status: 401 });
  const type = datasetType(request);
  if (!type)
    return NextResponse.json({ message: "ประเภทไฟล์ไม่ถูกต้อง" }, { status: 400 });
  try {
    const source = await request.arrayBuffer();
    if (!source.byteLength || source.byteLength > 20 * 1024 * 1024)
      return NextResponse.json({ message: "ไฟล์ต้องมีขนาดไม่เกิน 20 MB" }, { status: 413 });
    const filename = decodeURIComponent(request.headers.get("x-file-name") || `${type}.xlsx`),
      updatedAt = new Date().toISOString();
    const previous = await bucket().get(DATASETS[type]);
    const previousSource = previous ? await previous.arrayBuffer() : null;
    const output = type === "organization" ? source : mergeHistory(previousSource, source, type === "report" || type === "om");
    // Keep immutable originals before updating the combined working dataset.
    const backup = `qsc/history/${type}/${updatedAt.replace(/:/g, "-")}-${crypto.randomUUID()}.xlsx`;
    await bucket().put(backup, source, { customMetadata: { filename, updatedAt } });
    if (previous) await bucket().put(`${backup}.previous`, previousSource!);
    const saved = await bucket().put(DATASETS[type], output, {
      onlyIf: previous ? { etagMatches: previous.etag } : { etagDoesNotMatch: "*" },
      httpMetadata: {
        contentType:
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      },
      customMetadata: { filename, updatedAt },
    });
    if (!saved) return NextResponse.json({ message: "มีผู้อัปโหลดพร้อมกัน กรุณาอัปโหลดอีกครั้งเพื่อรวมกับข้อมูลล่าสุด" }, { status: 409 });
    return NextResponse.json({ ok: true, type, filename, updatedAt, size: output.byteLength });
  } catch (error) {
    console.error("Unable to save QSC dataset", error);
    return NextResponse.json({ message: error instanceof Error ? error.message : "บันทึกไฟล์ไม่สำเร็จ กรุณาลองอีกครั้ง" }, { status: 503 });
  }
}
