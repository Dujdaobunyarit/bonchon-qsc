import { NextRequest } from "next/server";
import { QSC_SESSION_TOKEN } from "./qsc-accounts.local";

export { QSC_SESSION_TOKEN };

export const QSC_COOKIE_NAME = "qsc-dashboard-session";

export function isQscSignedIn(request: NextRequest) {
  return request.cookies.get(QSC_COOKIE_NAME)?.value === QSC_SESSION_TOKEN;
}
