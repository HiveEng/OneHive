// Per-PC settings the user can change in the app (Settings dialog). Defaults come from config.ts.
import { config, type Config } from "./config";

export interface UserSettings {
  /** How far back to read email. 0 = all mail. */
  emailLookbackDays: number;
  /** Also list files attached to emails. */
  includeEmailAttachments: boolean;
  scanTeamsChats: boolean;
  /** How many of the most recent Teams chats to check. */
  maxChats: number;
  /** List layout: "comfortable" (details under each file) or "compact" (one line per file). */
  density: "comfortable" | "compact";
}

const KEY = "onehive.settings";

export const EMAIL_HISTORY_OPTIONS: [number, string][] = [
  [90, "Last 3 months"],
  [180, "Last 6 months"],
  [365, "Last year"],
  [730, "Last 2 years"],
  [0, "All mail"],
];
export const CHAT_OPTIONS: [number, string][] = [
  [60, "60 most recent chats"],
  [150, "150 most recent chats"],
  [500, "All chats (up to 500)"],
];

export function defaults(): UserSettings {
  return { emailLookbackDays: config.emailLookbackDays, includeEmailAttachments: config.includeEmailAttachments, scanTeamsChats: config.scanTeamsChats, maxChats: config.maxChats, density: "comfortable" };
}

export function loadSettings(storage: Pick<Storage, "getItem"> | null = globalThis.localStorage ?? null): UserSettings {
  const d = defaults();
  try {
    const s = JSON.parse(storage?.getItem(KEY) ?? "null") as Partial<UserSettings> | null;
    if (!s) return d;
    return {
      emailLookbackDays: typeof s.emailLookbackDays === "number" && s.emailLookbackDays >= 0 ? s.emailLookbackDays : d.emailLookbackDays,
      includeEmailAttachments: typeof s.includeEmailAttachments === "boolean" ? s.includeEmailAttachments : d.includeEmailAttachments,
      scanTeamsChats: typeof s.scanTeamsChats === "boolean" ? s.scanTeamsChats : d.scanTeamsChats,
      maxChats: typeof s.maxChats === "number" && s.maxChats > 0 ? s.maxChats : d.maxChats,
      density: s.density === "compact" ? "compact" : "comfortable",
    };
  } catch {
    return d;
  }
}

export function saveSettings(s: UserSettings, storage: Pick<Storage, "setItem"> | null = globalThis.localStorage ?? null): void {
  storage?.setItem(KEY, JSON.stringify(s));
}

/** config.ts with the user's choices applied: what the collectors actually use. */
export function effectiveConfig(s: UserSettings = loadSettings()): Config {
  return { ...config, emailLookbackDays: s.emailLookbackDays, includeEmailAttachments: s.includeEmailAttachments, scanTeamsChats: s.scanTeamsChats, maxChats: s.maxChats };
}

/** Plain-words description of the email setting. */
export function emailHistoryLabel(days: number): string {
  return EMAIL_HISTORY_OPTIONS.find(([d]) => d === days)?.[1] ?? `Last ${days} days`;
}
