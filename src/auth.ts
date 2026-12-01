// Microsoft sign-in, through the desktop app (system browser + loopback redirect, like HDS).
// In a plain browser (npm run dev) there's no sign-in: the UI runs with sample data.
import { isDesktop, authIO } from "./desktop";
import { DesktopAuth } from "./desktop-auth";
import { setTokenProvider } from "./graph";
import type { Config } from "./config";
import type { Account } from "./types";

let desk: DesktopAuth | null = null;

export const canSignIn = isDesktop;

/** Restore the saved sign-in (if any) and connect Microsoft Graph to it. */
export function initAuth(cfg: Config): Account | null {
  if (!isDesktop) return null;
  desk = new DesktopAuth(cfg, authIO);
  const d = desk;
  setTokenProvider(() => d.getToken());
  return desk.account();
}

export async function signIn(): Promise<Account | null> {
  if (!desk) throw new Error("Sign-in works in the installed OneHive app");
  return desk.signIn();
}

export function signOut(): void {
  desk?.signOut();
  location.reload();
}
