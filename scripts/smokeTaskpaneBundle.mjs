/**
 * Bundle smoke test: loads the built task pane from `dist/` in headless Chrome
 * and fails unless the React shell mounts and bootstraps without an uncaught error.
 *
 * Unit tests run the TypeScript sources, so they cannot see a broken bundle.
 * Release 1.3.1 shipped one: webpack resolved `./taskpane` to `taskpane.html` and
 * the pane stayed blank with `bootstrapTaskpane is not a function`. This check
 * runs the exact files the release packs, before they are signed.
 *
 * Office is replaced with a stub that reports a Word host and has no document:
 * `Word.run` rejects, so every Word read takes its error path, as in a host
 * that cannot answer. The pane must survive that without an uncaught error.
 *
 * Usage: node scripts/smokeTaskpaneBundle.mjs [distDir]
 * Env: SMOKE_BROWSER_CHANNEL (default "chrome"), SMOKE_SETTLE_MS (default 3000).
 */

import { readFile } from "node:fs/promises";
import path from "node:path";
import { chromium } from "playwright-core";

/* global process, console */

/** Built pane directory under test: the CLI argument, or `dist/`. */
const DIST_DIR = path.resolve(process.argv[2] ?? "dist");
/** Origin the hub serves modules from, so the pane runs where it runs in production. */
const ORIGIN = "https://localhost:41730";
/** Base URL of the add-in module, as in the manifest `SourceLocation`. */
const PANE_BASE = `${ORIGIN}/m/stylistic-word-addin/`;
/** The Office.js CDN script `taskpane.html` loads; answered with `OFFICE_STUB`. */
const OFFICE_JS_URL = "https://appsforoffice.microsoft.com/lib/1/hosted/office.js";
/** Installed browser Playwright drives; no browser is downloaded. */
const BROWSER_CHANNEL = process.env.SMOKE_BROWSER_CHANNEL ?? "chrome";
/** Time left for `onMount` bootstrap promises to settle, so a late crash is caught. */
const SETTLE_MS = Number(process.env.SMOKE_SETTLE_MS ?? 3000);
/** Longest wait for the React shell to render into `#container`. */
const MOUNT_TIMEOUT_MS = 15000;

/** Content types for the files a built pane serves. */
const CONTENT_TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".xml": "application/xml",
};

/** Office host stub: reports Word, accepts event handlers, and rejects every `Word.run`. */
const OFFICE_STUB = `
(() => {
  const succeeded = { status: "succeeded", value: undefined };
  window.Office = {
    HostType: { Word: "Word" },
    PlatformType: { PC: "PC" },
    EventType: { DocumentSelectionChanged: "documentSelectionChanged" },
    AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
    onReady(callback) {
      const info = { host: "Word", platform: "PC" };
      if (callback) setTimeout(() => callback(info), 0);
      return Promise.resolve(info);
    },
    context: {
      host: "Word",
      displayLanguage: "es-ES",
      requirements: { isSetSupported: () => true },
      document: {
        url: "Smoke Test.docx",
        addHandlerAsync(_type, _handler, _options, callback) {
          const done = typeof _options === "function" ? _options : callback;
          if (done) done(succeeded);
        },
        removeHandlerAsync(_type, _options, callback) {
          const done = typeof _options === "function" ? _options : callback;
          if (done) done(succeeded);
        },
      },
    },
  };
  window.OfficeExtension = { Error: class OfficeExtensionError extends Error {} };
  window.Word = {
    run: () => Promise.reject(new Error("Word is not available in the bundle smoke test.")),
  };
})();
`;

/**
 * Picks the response content type from a file extension.
 * @param {string} filePath
 * @returns {string}
 */
function contentTypeFor(filePath) {
  return CONTENT_TYPES[path.extname(filePath)] ?? "application/octet-stream";
}

/**
 * Fulfills a pane request from the built directory, refusing paths outside it.
 * @param {import("playwright-core").Route} route
 * @param {string} url
 */
async function servePaneFile(route, url) {
  const relative = decodeURIComponent(
    new URL(url).pathname.slice(new URL(PANE_BASE).pathname.length)
  );
  const filePath = path.resolve(DIST_DIR, relative || "taskpane.html");
  if (!filePath.startsWith(DIST_DIR)) {
    await route.fulfill({ status: 403, body: "outside dist" });
    return;
  }
  try {
    const body = await readFile(filePath);
    await route.fulfill({ status: 200, body, contentType: contentTypeFor(filePath) });
  } catch {
    await route.fulfill({ status: 404, body: "not found" });
  }
}

/**
 * Routes every browser request: the Office stub, the built pane, or a refused connection.
 * @param {import("playwright-core").Route} route
 */
async function routeRequest(route) {
  const url = route.request().url();
  if (url === OFFICE_JS_URL) {
    await route.fulfill({ status: 200, body: OFFICE_STUB, contentType: CONTENT_TYPES[".js"] });
    return;
  }
  if (url.startsWith(PANE_BASE)) {
    await servePaneFile(route, url);
    return;
  }
  // The hub API and any other network: unreachable, as in a pane with no hub.
  await route.abort("connectionrefused");
}

/**
 * Loads the pane in headless Chrome and collects every failure it shows.
 * @returns {Promise<string[]>} the failures; empty when the pane mounted cleanly
 */
async function runSmoke() {
  const browser = await chromium.launch({ channel: BROWSER_CHANNEL, headless: true });
  const failures = [];
  try {
    const page = await browser.newPage();
    page.on("pageerror", (error) => failures.push(`uncaught error: ${error.message}`));
    page.on("console", (message) => {
      if (message.type() === "error") console.log(`[pane console.error] ${message.text()}`);
    });
    await page.route("**/*", routeRequest);

    await page.goto(`${PANE_BASE}taskpane.html`, { waitUntil: "load" });
    try {
      await page.waitForSelector("#container [data-testid]", { timeout: MOUNT_TIMEOUT_MS });
    } catch {
      failures.push(`the React shell did not mount into #container within ${MOUNT_TIMEOUT_MS} ms`);
    }
    // Let onMount's bootstrap promises settle, so a late crash is caught too.
    await page.waitForTimeout(SETTLE_MS);
    const mounted = await page.locator("#container [data-testid]").count();
    if (mounted === 0 && failures.length === 0) {
      failures.push("the React shell unmounted after bootstrap");
    }
  } finally {
    await browser.close();
  }
  return failures;
}

/**
 * Runs the smoke test and sets a failing exit code when the pane is broken.
 */
async function main() {
  const failures = await runSmoke();
  if (failures.length > 0) {
    console.error(`Task pane bundle smoke test FAILED for ${DIST_DIR}:`);
    for (const failure of failures) console.error(`  - ${failure}`);
    process.exitCode = 1;
    return;
  }
  console.log(`Task pane bundle smoke test passed for ${DIST_DIR}.`);
}

await main();
