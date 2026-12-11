import { describe, it, expect } from "vitest";
import { openUrl } from "./index";
import { ProcessInfo } from "./configSchema";

const teams: ProcessInfo = {
  name: "Microsoft Teams",
  bundleId: "com.microsoft.teams2",
  path: "/Applications/Microsoft Teams.app",
};
const notes: ProcessInfo = {
  name: "Notes",
  bundleId: "com.apple.Notes",
  path: "/System/Applications/Notes.app",
};
const microsoftApps = ["com.microsoft.teams2", "com.microsoft.Word"];

describe("mailto links", () => {
  it("fall back to Apple Mail, not the default browser", () => {
    const result = openUrl("mailto:a@b.com", notes, null, {
      defaultBrowser: "Safari",
    });
    expect(result.browser).toMatchObject({
      name: "com.apple.mail",
      appType: "bundleId",
      url: "mailto:a@b.com",
    });
  });

  it("use defaultMailApp when set", () => {
    const result = openUrl("mailto:a@b.com", notes, null, {
      defaultBrowser: "Safari",
      defaultMailApp: "Microsoft Outlook",
    });
    expect(result.browser).toMatchObject({ name: "Microsoft Outlook" });
  });

  it("can be routed by the app they were clicked in", () => {
    const config = {
      defaultBrowser: "Safari",
      handlers: [
        {
          match: (url: URL, { opener }: { opener: ProcessInfo | null }) =>
            url.protocol === "mailto:" &&
            !!opener &&
            microsoftApps.includes(opener.bundleId),
          browser: "Microsoft Outlook",
        },
      ],
    };
    expect(openUrl("mailto:a@b.com", teams, null, config).browser).toMatchObject({
      name: "Microsoft Outlook",
    });
    expect(openUrl("mailto:a@b.com", notes, null, config).browser).toMatchObject({
      name: "com.apple.mail",
    });
  });

  it("are never sent back to Finicky", () => {
    for (const spec of ["Finicky", "se.johnste.finicky", "/Applications/Finicky.app"]) {
      const result = openUrl("mailto:a@b.com", notes, null, {
        defaultBrowser: "Safari",
        handlers: [{ match: "mailto:*", browser: spec }],
      });
      expect(result.browser).toMatchObject({ name: "com.apple.mail" });
    }
  });

  it("leave web links on the default browser", () => {
    const result = openUrl("https://example.com", notes, null, {
      defaultBrowser: "Safari",
      defaultMailApp: "Microsoft Outlook",
    });
    expect(result.browser).toMatchObject({ name: "Safari" });
  });
});
