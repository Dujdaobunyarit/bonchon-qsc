import { NextRequest, NextResponse } from "next/server";
import {
  isQscSignedIn,
  QSC_COOKIE_NAME,
  QSC_SESSION_TOKEN,
} from "@/app/qsc-session";
import { ACCOUNT_EMAILS as ACCOUNT_LIST, ACCOUNT_PASSWORD } from "@/app/qsc-accounts.local";

export const runtime = "edge";

const ACCOUNT_EMAILS = new Set(ACCOUNT_LIST.map((email) => email.toLowerCase()));
export async function GET(request: NextRequest) {
  return NextResponse.json({ signedIn: isQscSignedIn(request) });
}

export async function POST(request: NextRequest) {
  const body = (await request.json().catch(() => null)) as {
    email?: string;
    password?: string;
  } | null;
  const email = body?.email?.trim().toLowerCase();

  if (!email || !ACCOUNT_EMAILS.has(email) || body?.password !== ACCOUNT_PASSWORD) {
    return NextResponse.json(
      { ok: false, message: "อีเมลหรือรหัสผ่านไม่ถูกต้อง" },
      { status: 401 },
    );
  }

  const response = NextResponse.json({ ok: true });
  response.cookies.set(QSC_COOKIE_NAME, QSC_SESSION_TOKEN, {
    httpOnly: true,
    secure: true,
    sameSite: "lax",
    path: "/",
    maxAge: 60 * 60 * 12,
  });
  return response;
}

export async function DELETE() {
  const response = NextResponse.json({ ok: true });
  response.cookies.set(QSC_COOKIE_NAME, "", {
    httpOnly: true,
    secure: true,
    sameSite: "lax",
    path: "/",
    maxAge: 0,
  });
  return response;
}
