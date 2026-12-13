import { describe, expect, it } from "vitest";
import { createRequire } from "node:module";

/** Loads the CommonJS manifest helpers from this ES module. */
const require = createRequire(import.meta.url);
/** The manifest helpers and constants under test. */
const {
  transformManifest,
  HUB_BASE_URL,
  MODULE_BASE_URL,
  PRODUCTION_ADDIN_ID,
} = require("./addinManifest.cjs");

/** A minimal manifest naming every kind of URL the transform rewrites. */
const manifest = [
  "<Id>b821964a-4f1e-4939-83c8-0ddba48f3dff</Id>",
  "<Version>1.0.0.0</Version>",
  '<SupportUrl DefaultValue="https://localhost:3000"/>',
  '<SourceLocation DefaultValue="https://localhost:3000/taskpane.html"/>',
  '<bt:Url id="Commands.Url" DefaultValue="https://localhost:3000/commands.html"/>',
].join("\n");

describe("transformManifest", () => {
  it("writes the package version as the four-part manifest version", () => {
    const result = transformManifest(manifest, { version: "1.4.2" });

    expect(result).toContain("<Version>1.4.2.0</Version>");
    expect(result).toContain('DefaultValue="https://localhost:3000/taskpane.html"');
    expect(result).toContain("<Id>b821964a-4f1e-4939-83c8-0ddba48f3dff</Id>");
  });

  it("points a module build under /m/stylistic-word-addin/ with the production id", () => {
    const result = transformManifest(manifest, {
      version: "1.0.0",
      baseUrl: MODULE_BASE_URL,
      id: PRODUCTION_ADDIN_ID,
    });

    expect(MODULE_BASE_URL).toBe("https://localhost:41730/m/stylistic-word-addin/");
    expect(result).toContain(
      'DefaultValue="https://localhost:41730/m/stylistic-word-addin/taskpane.html"'
    );
    expect(result).toContain(
      'DefaultValue="https://localhost:41730/m/stylistic-word-addin/commands.html"'
    );
    expect(result).not.toContain("localhost:3000");
    expect(result).toContain("<Id>5d0c6b1e-7f2a-4c3e-9b8d-1a2f3e4c5d6e</Id>");
  });

  it("points a hub build at the hub's origin, off the dev server's port", () => {
    const result = transformManifest(manifest, { version: "1.0.0", baseUrl: HUB_BASE_URL });

    expect(HUB_BASE_URL).toBe("https://localhost:41730/");
    expect(result).toContain('<SupportUrl DefaultValue="https://localhost:41730"/>');
    expect(result).toContain('DefaultValue="https://localhost:41730/taskpane.html"');
    expect(result).not.toContain("localhost:3000");
  });

  it("versions every icon URL, so Office drops the ribbon icons it cached for an older release", () => {
    const icons = [
      '<IconUrl DefaultValue="https://localhost:3000/assets/icon-32.png"/>',
      '<HighResolutionIconUrl DefaultValue="https://localhost:3000/assets/icon-64.png"/>',
      '<bt:Image id="Icon.16x16" DefaultValue="https://localhost:3000/assets/icon-16.png"/>',
    ].join("\n");

    const result = transformManifest(icons, {
      version: "1.4.1-beta.2",
      baseUrl: MODULE_BASE_URL,
    });

    expect(result).toContain(
      '<IconUrl DefaultValue="https://localhost:41730/m/stylistic-word-addin/assets/icon-32.png?v=1.4.1.2"/>'
    );
    expect(result).toContain("assets/icon-64.png?v=1.4.1.2");
    expect(result).toContain("assets/icon-16.png?v=1.4.1.2");
    expect(result).not.toMatch(/\.png"/);
  });

  it("writes a beta version x.y.z-beta.N as the manifest version x.y.z.N", () => {
    expect(transformManifest(manifest, { version: "1.3.1-beta.1" })).toContain(
      "<Version>1.3.1.1</Version>"
    );
    expect(transformManifest(manifest, { version: "1.4.0-beta.12" })).toContain(
      "<Version>1.4.0.12</Version>"
    );
  });

  it("rejects beta.0, which would collide with the stable x.y.z.0", () => {
    expect(() => transformManifest(manifest, { version: "1.3.1-beta.0" })).toThrow(
      'package.json version "1.3.1-beta.0" must be major.minor.patch or major.minor.patch-beta.N with N >= 1'
    );
  });

  it("rejects any other version shape", () => {
    for (const version of ["1.0.0-rc.1", "1.0", "1.0.0.0", "1.0.0-beta", "1.0.0-beta.01"]) {
      expect(() => transformManifest(manifest, { version })).toThrow(
        `package.json version "${version}" must be major.minor.patch or major.minor.patch-beta.N with N >= 1`
      );
    }
  });
});
