// OneHive settings. Changes here ship with the next build.

export interface Config {
  appName: string;
  tagline: string;
  searchPlaceholder: string;
  /** Entra app registration (Overview page). Not secrets: they only say which app and organization. */
  clientId: string;
  tenantId: string;
  /** How far back to look in Outlook for file links and attachments. 0 = all mail. (Users can change this in Settings.) */
  emailLookbackDays: number;
  /** Safety cap on messages read in the first full scan (later scans only read new mail). */
  maxEmails: number;
  /** Also list files attached to emails (opening one opens the email). Off: only real OneDrive/SharePoint files. */
  includeEmailAttachments: boolean;
  /** Look for files and links shared in Teams chats. (Users can change this in Settings.) */
  scanTeamsChats: boolean;
  /** Most recent chats to scan. (Users can change this in Settings.) */
  maxChats: number;
  /** Shared files whose access list is fetched per refresh. */
  maxSharedByMePermissionChecks: number;
  /** Email/chat links matched to real files per refresh. */
  resolveLinksLimit: number;
}

export const config: Config = {
  appName: "OneHive",
  tagline: "Hive & Seek for everything shared with you, and by you.",
  searchPlaceholder: "Play Hive & Seek…",
  clientId: "501e41c8-f538-4fbe-aa95-71273ae42823",
  tenantId: "2cc319ea-c91f-4964-92a2-807a20ffe7b6",
  emailLookbackDays: 0,
  maxEmails: 25000,
  includeEmailAttachments: false,
  scanTeamsChats: true,
  maxChats: 60,
  maxSharedByMePermissionChecks: 400,
  resolveLinksLimit: 250,
};

export function isConfigured(cfg: Config): boolean {
  return !!cfg.clientId && !cfg.clientId.startsWith("PASTE") && !!cfg.tenantId && !cfg.tenantId.startsWith("PASTE");
}
