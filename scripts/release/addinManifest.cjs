/**
 * Manifest rewrites shared by every webpack build and the release workflow.
 *
 * `package.json` is the only version source: each build writes it into the
 * manifest as the four-part `<Version>` Office expects (see `toManifestVersion`). A module build points
 * every URL under the path Stylistic Hub serves the module from and carries
 * the hub's production add-in id (stylistic-hub docs/addin-contract.md).
 */

/** Origin the manifest source names: the add-in's own dev server. */
const LOCAL_BASE_URL = "https://localhost:3000/";
/**
 * Origin Stylistic Hub serves from (stylistic-hub `HUB_PORT`), off the ports
 * development servers use by default.
 */
const HUB_BASE_URL = "https://localhost:41730/";
/** Component id of the signed add-in module. */
const MODULE_ID = "stylistic-word-addin";
/** Where Stylistic Hub serves the add-in module. */
const MODULE_BASE_URL = `${HUB_BASE_URL}m/${MODULE_ID}/`;
/** Add-in id Word knows the installed hub's add-in by; `Stylistic.docx` is built for it. */
const PRODUCTION_ADDIN_ID = "5d0c6b1e-7f2a-4c3e-9b8d-1a2f3e4c5d6e";

/** Stable `x.y.z` or beta `x.y.z-beta.N` (N >= 1, no leading zero). */
const PACKAGE_VERSION = /^(\d+\.\d+\.\d+)(?:-beta\.([1-9]\d*))?$/;

/**
 * Maps the package version to the four-part `<Version>` Office requires:
 * stable `x.y.z` → `x.y.z.0`, beta `x.y.z-beta.N` → `x.y.z.N`. The hub orders
 * releases by the semver in `component.json`, not by this value; it only needs
 * four numeric parts that differ per build. `beta.0` is refused because it
 * would collide with the stable `x.y.z.0`.
 */
function toManifestVersion(version) {
  const match = PACKAGE_VERSION.exec(version);
  if (!match) {
    throw new Error(
      `package.json version "${version}" must be major.minor.patch or major.minor.patch-beta.N with N >= 1`
    );
  }
  return `${match[1]}.${match[2] ?? "0"}`;
}

/** Returns the manifest with the package version, and optionally another base URL and id. */
function transformManifest(content, { version, baseUrl = LOCAL_BASE_URL, id }) {
  const manifestVersion = toManifestVersion(version);

  let manifest = content
    .toString()
    .replace(/<Version>[^<]*<\/Version>/, `<Version>${manifestVersion}</Version>`);

  if (baseUrl !== LOCAL_BASE_URL) {
    // Full URLs move under the base URL; a bare origin (SupportUrl, AppDomain) takes its origin.
    manifest = manifest
      .split(LOCAL_BASE_URL)
      .join(baseUrl)
      .split(new URL(LOCAL_BASE_URL).origin)
      .join(new URL(baseUrl).origin);
  }

  if (id) {
    manifest = manifest.replace(/<Id>[^<]*<\/Id>/, `<Id>${id}</Id>`);
  }

  // Office caches ribbon icons by URL and keeps them across releases, so each version gets its own URL.
  manifest = manifest.replace(/(\/assets\/icon-\d+\.png)"/g, `$1?v=${manifestVersion}"`);

  return manifest;
}

module.exports = {
  LOCAL_BASE_URL,
  HUB_BASE_URL,
  MODULE_BASE_URL,
  MODULE_ID,
  PRODUCTION_ADDIN_ID,
  toManifestVersion,
  transformManifest,
};
