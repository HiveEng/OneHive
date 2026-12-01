// Lucide icons, the same set and stroke as HDS.
import {
  createElement, type IconNode,
  ArrowUpDown, Calendar, CircleAlert, Copy, Download, EyeOff, FileText, FolderOpen, Inbox, Layers, Link,
  LogIn, LogOut, Mail, MessageSquare, Moon, Pencil, RefreshCw, Search, Send, Share2, Sparkles, Star, Sun,
  User, X,
} from "lucide";

const ICONS = {
  "arrow-up-down": ArrowUpDown, calendar: Calendar, "circle-alert": CircleAlert, copy: Copy, download: Download,
  "eye-off": EyeOff, "file-text": FileText, "folder-open": FolderOpen, inbox: Inbox, layers: Layers, link: Link,
  "log-in": LogIn, "log-out": LogOut, mail: Mail, "message-square": MessageSquare, moon: Moon, pencil: Pencil,
  "refresh-cw": RefreshCw, search: Search, send: Send, "share-2": Share2, sparkles: Sparkles, star: Star, sun: Sun,
  user: User, x: X,
} satisfies Record<string, IconNode>;

export type IconName = keyof typeof ICONS;

export function isIconName(name: string): name is IconName {
  return name in ICONS;
}

/** SVG markup for an icon, for use inside HTML templates. */
export function icon(name: IconName, size = 18): string {
  return createElement(ICONS[name], { width: size, height: size, "stroke-width": 1.75, "aria-hidden": "true" }).outerHTML;
}
