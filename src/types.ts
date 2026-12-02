// Shared data shapes for OneHive.

export type Source =
  | "Shared with me"
  | "Shared from my OneDrive"
  | "Email link"
  | "Email attachment"
  | "Teams chat";

export type Direction = "in" | "out" | "both";
export type Kind =
  | "word" | "excel" | "powerpoint" | "pdf" | "onenote" | "loop" | "image"
  | "video" | "archive" | "text" | "folder" | "other";
export type Risk = "high" | "medium" | "low";

export interface Person { name: string; email: string }

/** Who can open a file you shared, in plain words. */
export interface Access { label: string; risk: Risk; inherited?: boolean; people?: string[] }

/** Where a file was mentioned: an email, a Teams chat, or a sharing notice. */
export interface Context {
  type: "email" | "chat" | "share";
  title: string;
  url?: string;
  date?: string | null;
  who?: string | null;
}

/** One sighting of a file, as a collector found it (before merging). */
export interface RawRecord {
  driveId?: string | null;
  itemId?: string | null;
  attachmentKey?: string;
  url: string;
  name?: string;
  direction: "in" | "out";
  people?: Person[];
  date?: string | null;
  source?: Source;
  context?: Context | null;
  location?: string;
  isFolder?: boolean;
  access?: Access[];
  /** Which message (and link/attachment within it) this came from, so incremental scans don't double-count. */
  sourceId?: string;
}

/** One file after merging every sighting of it. */
export interface FileRecord {
  key: string;
  driveId: string;
  itemId: string;
  url: string;
  name: string;
  direction: Direction;
  people: Person[];
  date: string | null;
  sources: Source[];
  contexts: Context[];
  location: string;
  isFolder: boolean;
  access: Access[];
  kind: Kind;
  gone?: boolean;
  goneSince?: string;
}

export interface Snapshot {
  records: FileRecord[];
  warnings: string[];
  refreshedAt: string;
  me: { name: string; email: string };
  demo?: boolean;
  /** True while a refresh is still running and only some sources have reported in. */
  partial?: boolean;
}

export interface Account { homeAccountId: string; name: string; username: string }
