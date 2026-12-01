// OneHive configuration — the only file you need to edit.
// See README.md for how to get these values from Microsoft Entra.
window.ONEHIVE_CONFIG = {
  appName: "OneHive",
  tagline: "Hive & Seek for everything shared with you, and by you.",
  searchPlaceholder: "Play Hive & Seek… file, person, email subject, chat",

  // From Entra admin center > App registrations > OneHive > Overview
  clientId: "501e41c8-f538-4fbe-aa95-71273ae42823",
  tenantId: "2cc319ea-c91f-4964-92a2-807a20ffe7b6",

  // Must match the SPA redirect URI registered in Entra (origin + this path)
  redirectPath: "/redirect.html",

  // What to scan
  emailLookbackDays: 120,   // how far back to look for file links/attachments in Outlook
  maxEmails: 800,           // safety cap on messages scanned per refresh
  scanTeamsChats: true,     // look for files/links shared in Teams chats
  maxChats: 60,             // most recent chats to scan
  maxSharedByMePermissionChecks: 400, // items whose access list is fetched per refresh
  resolveLinksLimit: 250,   // email/chat links resolved to real file names per refresh
};
