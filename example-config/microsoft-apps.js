// ~/.finicky.js  —  Microsoft web links -> Microsoft desktop apps
// Written for Finicky v4. Edit the three settings below, nothing else.

// ── Your settings ────────────────────────────────────────────────
const EVERYDAY_BROWSER = "Safari";                   // non-Microsoft links go here
const WORK_BROWSER = "Safari";                       // Microsoft pages that must stay on the web
//   to keep work sign-ins separate, use Edge instead: { name: "Microsoft Edge", profile: "Work" }

// ── App names (as they appear in /Applications) ──────────────────
const APPS = {
  word:       { name: "Microsoft Word",       id: "com.microsoft.Word" },
  excel:      { name: "Microsoft Excel",      id: "com.microsoft.Excel" },
  powerpoint: { name: "Microsoft PowerPoint", id: "com.microsoft.Powerpoint" },
  onenote:    { name: "Microsoft OneNote",    id: "com.microsoft.onenote.mac" },
  teams:      { name: "Microsoft Teams",      id: "com.microsoft.teams2" },
  outlook:    { name: "Microsoft Outlook",    id: "com.microsoft.Outlook" },
  copilot:    { name: "Copilot",              id: "com.microsoft.m365copilot" },
};

// File type -> desktop app + Office link prefix
const FILE_TYPES = {
  doc: "word", docx: "word", docm: "word", rtf: "word",
  xls: "excel", xlsx: "excel", xlsm: "excel", xlsb: "excel", csv: "excel",
  ppt: "powerpoint", pptx: "powerpoint", pptm: "powerpoint",
  one: "onenote",
};
const SHARE_LETTER = { w: "word", x: "excel", p: "powerpoint", o: "onenote" };

// ── Helpers ──────────────────────────────────────────────────────
const isSharePoint = (url) => /(^|\.)sharepoint\.com$/i.test(url.hostname);
const openerIs = (opts, app) => !!opts.opener && opts.opener.bundleId === APPS[app].id;
const fromMicrosoftApp = (opts) =>
  !!opts.opener && Object.values(APPS).some((a) => a.id === opts.opener.bundleId);
// Hold Shift while clicking any link to skip all of this and use the browser.
const bypass = () => finicky.getModifierKeys().shift;

// Outlook web link to an existing email or saved draft -> its item ID, or null.
// Forms: /owa/?ItemID=<id>, /mail/<folder>/id/<id>, /mail/deeplink/read/<id>
const OUTLOOK_HOST = /^outlook\.(office|office365|live)\.com$|^outlook\.cloud\.microsoft$/i;
function outlookItemId(url) {
  if (!OUTLOOK_HOST.test(url.hostname)) return null;
  let id = url.searchParams.get("ItemID") || url.searchParams.get("itemid");
  if (!id) {
    const m = url.pathname.match(/\/mail\/(?:.*\/)?(?:id|read)\/([^/]+)\/?$/i);
    if (m) id = decodeURIComponent(m[1]);
  }
  if (!id) return null;
  // Normalise to standard base64 (the form tested on Tyler's Mac):
  // query "+" can arrive as a space; Outlook's URL-safe IDs use "-" for "/" and
  // "_" for "+" (checked against both forms of the same draft); restore padding.
  id = id.replace(/ /g, "+").replace(/[-_]/g, (c) => (c === "-" ? "/" : "+"));
  while (id.length % 4) id += "=";
  return id;
}

// Work out which Office app a SharePoint/OneDrive link belongs to, and the
// plain file address the desktop app needs. Returns null if it can't tell.
function officeTarget(url) {
  if (!isSharePoint(url)) return null;

  // Share links that still contain the path:  /:w:/r/sites/Team/Doc.docx
  let path = url.pathname;
  const share = path.match(/^\/:([a-z]):\/r(\/.*)$/i);
  if (share) path = share[2];

  const ext = (decodeURIComponent(path).split(".").pop() || "").toLowerCase();
  if (FILE_TYPES[ext] && !/\/_layouts\//i.test(path)) {
    return { app: FILE_TYPES[ext], fileUrl: `${url.protocol}//${url.host}${path}` };
  }

  // Short share links with a token only:  /:x:/g/personal/...  (no file path).
  // Word/Excel/PowerPoint resolve these themselves (tested on Tyler's Mac).
  const token = url.pathname.match(/^\/:([wxp]):\/[gs]\//i);
  if (token) {
    return { app: SHARE_LETTER[token[1].toLowerCase()], fileUrl: url.href };
  }
  // Doc.aspx?sourcedoc=... links (what Copilot gives) can't be opened by the
  // desktop apps (tested): leave them in the browser ("Open in Desktop App").
  return null;
}

export default {
  defaultBrowser: EVERYDAY_BROWSER,
  defaultMailApp: "com.apple.mail",   // personal email stays in Apple Mail
  options: { checkForUpdates: true, logRequests: true },   // log lets us see where each link went

  rewrite: [
    // 1. Teams meeting / chat / channel links -> Teams app's own link type
    {
      match: (url) =>
        !bypass() &&
        /^teams\.(microsoft|live)\.com$/i.test(url.hostname) &&
        /^\/(l|meet)\//i.test(url.pathname),
      url: (url) => `msteams://${url.host}${url.pathname}${url.search}${url.hash}`,
    },

    // 2. SharePoint/OneDrive file links with a path: drop the "/:x:/r" wrapper and
    //    "?web=1" so the desktop app gets the plain file address
    {
      match: (url) => {
        const t = !bypass() && officeTarget(url);
        return !!t && t.app !== "onenote" && t.fileUrl !== url.href;
      },
      url: (url) => officeTarget(url).fileUrl,
    },

    // 2b. OneNote notebooks on SharePoint / OneDrive -> OneNote app
    {
      match: (url, opts) => {
        const t = !bypass() && officeTarget(url);
        return !!t && t.app === "onenote" && !openerIs(opts, "onenote");
      },
      url: (url) => `onenote:${officeTarget(url).fileUrl}`,
    },

    // 3. Outlook web link to an existing email or saved draft -> open that exact item
    //    in the Outlook app (Outlook's own internal link, found inside the app; tested)
    {
      match: (url, opts) => !bypass() && !openerIs(opts, "outlook") && !!outlookItemId(url),
      url: (url) =>
        `ms-outlook://emails/message/open?immutableID=${encodeURIComponent(outlookItemId(url))}`,
    },

    // 4. Outlook web "new email"/draft links (from Copilot, Teams, websites) -> new draft in the Outlook app
    {
      match: (url) =>
        !bypass() &&
        /^outlook\.(office|office365|live)\.com$|^outlook\.cloud\.microsoft$/i.test(url.hostname) &&
        (/\/deeplink\/compose/i.test(url.pathname) ||                      // new Outlook web
          /\/mail\/action\/compose/i.test(url.searchParams.get("path") || "")), // older /owa/?path=... links
      url: (url) => {
        const p = url.searchParams;
        const q = new URLSearchParams();
        for (const k of ["subject", "body", "cc", "bcc"]) if (p.get(k)) q.set(k, p.get(k));
        const qs = q.toString().replace(/\+/g, "%20");
        return `mailto:${(p.get("to") || "").replace(/;/g, ",")}${qs ? "?" + qs : ""}`;
      },
    },
  ],

  handlers: [
    // Word / Excel / PowerPoint files on SharePoint or OneDrive -> the desktop app,
    // handed the web link as-is (the app signs in and opens it for editing).
    // Never sent back to the app the click came from, so no loops.
    {
      match: (url, opts) => {
        const t = !bypass() && officeTarget(url);
        return !!t && t.app !== "onenote" && !openerIs(opts, t.app);
      },
      browser: (url) => APPS[officeTarget(url).app].name,
    },

    // Rewritten links go to the matching desktop app
    { match: (url) => url.protocol === "msteams:", browser: APPS.teams.name },
    { match: (url) => url.protocol === "onenote:", browser: APPS.onenote.name },
    { match: (url) => url.protocol === "ms-outlook:", browser: APPS.outlook.name },
    // Email links: Outlook when they come from a Microsoft app or an Outlook web
    // draft link; everything else falls through to Apple Mail (needs the custom
    // Finicky build set as the default email app; harmless otherwise)
    {
      match: (url, opts) =>
        url.protocol === "mailto:" &&
        (fromMicrosoftApp(opts) ||
          (!!opts.originalUrl && opts.originalUrl.protocol.startsWith("http"))),
      browser: APPS.outlook.name,
    },

    // Other Outlook web mail / calendar pages -> bring the Outlook app forward
    {
      match: (url, opts) =>
        !bypass() &&
        !openerIs(opts, "outlook") &&
        /^outlook\.(office|office365|live)\.com$|^outlook\.cloud\.microsoft$/i.test(url.hostname) &&
        /^\/(mail|calendar|owa)(\/|$)/i.test(url.pathname),
      browser: { name: APPS.outlook.name, args: ["--args"] }, // "--args" = open the app without the web link
    },

    // Everything else Microsoft (sign-in pages, SharePoint sites, Office web) stays in the work browser
    {
      match: [
        "*.microsoftonline.com/*",
        "*.sharepoint.com/*",
        "*.office.com/*",
        "office.com/*",
        "*.cloud.microsoft/*",
        "*.microsoft365.com/*",
        "teams.microsoft.com/*",
        "*.live.com/*",
      ],
      browser: WORK_BROWSER,
    },
  ],
};
