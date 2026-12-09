/* global Word, OfficeExtension, performance, setTimeout, clearTimeout, console */

/**
 * Diagnostic-only probe (branch `diag/resolve-sync-timing`, never released).
 *
 * Times every `context.sync()` issued while a card action runs, plus the
 * navigation that follows it, so a slow click can be attributed to one host
 * round-trip. It patches `OfficeExtension.ClientRequestContext.prototype.sync`
 * once and records only inside an open measurement window.
 */

import {
  SYNC_TIMING_DETAILS_MAX as DETAILS_MAX,
  SYNC_TIMING_FRAMES_KEPT as FRAMES_KEPT,
  SYNC_TIMING_MESSAGE_MAX as MESSAGE_MAX,
  SYNC_TIMING_SETTLE_MS as SETTLE_MS,
} from "./SyncTimingObserver.constants";
import type {
  SyncFunction,
  SyncTimingEntry,
  SyncTimingReport,
  SyncTimingWindow,
} from "./SyncTimingObserver.types";

/** Shortens one V8 stack frame to `bundle:line:col`. */
function shortenFrame(frame: string): string {
  const match = /([^/\s()]+?)(?:\.[0-9a-f]+)?\.js:(\d+):(\d+)/.exec(frame);
  if (!match) {
    return frame.trim().slice(0, 40);
  }
  const asyncMark = frame.includes("at async") ? "~" : "";
  return `${asyncMark}${match[1]}:${match[2]}:${match[3]}`;
}

/** Reads the call site of the patched sync without the probe's own frames. */
function readCallSite(): string {
  const lines = (new Error().stack ?? "").split("\n").slice(1, 1 + FRAMES_KEPT);
  return lines.map(shortenFrame).join("<");
}

/** Frames every call site starts with (the probe's own); stripped from each row. */
function sharedFramePrefix(sites: string[]): string[] {
  const split = sites.map((site) => site.replace(/^!/, "").split("<"));
  if (split.length < 2) {
    return [];
  }
  const prefix: string[] = [];
  for (let index = 0; index < split[0].length - 1; index += 1) {
    const frame = split[0][index];
    if (!split.every((frames) => frames[index] === frame)) {
      break;
    }
    prefix.push(frame);
  }
  return prefix;
}

/** Records host round-trips per card action and hands a compact report to `publish`. */
export class SyncTimingObserver {
  private window: SyncTimingWindow | null = null;
  private flushTimer: ReturnType<typeof setTimeout> | undefined;
  private installed = false;

  constructor(private readonly publish: (report: SyncTimingReport) => void) {}

  /** Patches the shared sync once; reports whether the patch is in place. */
  install(): boolean {
    if (this.installed) {
      return true;
    }
    if (typeof OfficeExtension === "undefined") {
      return false;
    }
    const prototype = OfficeExtension.ClientRequestContext.prototype as unknown as {
      sync: SyncFunction;
    };
    if (typeof prototype.sync !== "function") {
      console.warn("[SyncTimingObserver] ClientRequestContext.prototype.sync not found");
      return false;
    }
    const original = prototype.sync;
    const probe = this;
    prototype.sync = function patchedSync(this: unknown, ...args: unknown[]) {
      return probe.timeSync(() => original.apply(this, args));
    };
    this.installed = true;
    return true;
  }

  /** Measures one card action: a baseline empty round-trip, then the action itself. */
  async measure<T>(action: string, suggestionId: string, run: () => Promise<T>): Promise<T> {
    this.flushPending();
    const window = this.openWindow(action, suggestionId);
    window.baselineMs = await this.timeBaseline();
    const start = performance.now();
    try {
      const result = await run();
      window.outcome = "ok";
      return result;
    } catch (error) {
      window.outcome = "threw";
      throw error;
    } finally {
      window.actionMs = Math.round(performance.now() - start);
      window.actionEndAt = Math.round(performance.now() - window.startedAt);
      this.scheduleFlush();
    }
  }

  private timeSync(sync: () => PromiseLike<unknown>): PromiseLike<unknown> {
    const window = this.window;
    if (!window) {
      return sync();
    }
    const site = readCallSite();
    const start = performance.now();
    return Promise.resolve(sync()).then(
      (value) => {
        this.record(window, start, site, false);
        return value;
      },
      (error: unknown) => {
        this.record(window, start, site, true);
        throw error;
      }
    );
  }

  private record(window: SyncTimingWindow, start: number, site: string, failed: boolean): void {
    const entry: SyncTimingEntry = {
      at: Math.round(start - window.startedAt),
      ms: Math.round(performance.now() - start),
      site: failed ? `!${site}` : site,
    };
    window.entries.push(entry);
    if (window.actionEndAt !== undefined) {
      this.scheduleFlush();
    }
  }

  private openWindow(action: string, suggestionId: string): SyncTimingWindow {
    this.window = { action, suggestionId, startedAt: performance.now(), entries: [] };
    return this.window;
  }

  private async timeBaseline(): Promise<number> {
    const start = performance.now();
    try {
      await Word.run(async (context) => {
        await context.sync();
      });
    } catch {
      return -1;
    }
    return Math.round(performance.now() - start);
  }

  private scheduleFlush(): void {
    if (this.flushTimer !== undefined) {
      clearTimeout(this.flushTimer);
    }
    this.flushTimer = setTimeout(() => this.flushPending(), SETTLE_MS);
  }

  private flushPending(): void {
    if (this.flushTimer !== undefined) {
      clearTimeout(this.flushTimer);
      this.flushTimer = undefined;
    }
    const window = this.window;
    this.window = null;
    if (window) {
      void this.publishWindow(window);
    }
  }

  private async publishWindow(window: SyncTimingWindow): Promise<void> {
    const counts = await this.readCounts();
    try {
      this.publish({
        suggestionId: window.suggestionId,
        message: this.buildMessage(window, counts).slice(0, MESSAGE_MAX),
        details: this.buildDetails(window, counts),
      });
    } catch (error) {
      console.warn("[SyncTimingObserver] publish failed", error);
    }
  }

  private buildMessage(window: SyncTimingWindow, counts: string): string {
    const slowest = window.entries.reduce<SyncTimingEntry | null>(
      (max, entry) => (max === null || entry.ms > max.ms ? entry : max),
      null
    );
    const syncTotal = window.entries.reduce((sum, entry) => sum + entry.ms, 0);
    return [
      `[diag-sync] ${window.action} ${window.outcome ?? "?"}`,
      `action=${window.actionMs ?? "?"}ms baseline=${window.baselineMs ?? "?"}ms`,
      `syncs=${window.entries.length} syncTotal=${syncTotal}ms`,
      `slowest=${slowest ? `${slowest.ms}ms@${slowest.at}ms ${slowest.site}` : "none"}`,
      counts,
    ].join(" | ");
  }

  private buildDetails(window: SyncTimingWindow, counts: string): string {
    const shared = sharedFramePrefix(window.entries.map((entry) => entry.site));
    const rows = window.entries.map(
      (entry) => `${entry.at}+${entry.ms} ${entry.site.split("<").slice(shared.length).join("<")}`
    );
    const header = `end=${window.actionEndAt ?? "?"} ${counts}\nshared=${shared.join("<")}`;
    let details = [header, ...rows].join("\n");
    while (details.length > DETAILS_MAX && rows.length > 2) {
      rows.splice(Math.floor(rows.length / 2), 1);
      details = [header, "(trimmed)", ...rows].join("\n");
    }
    return details.slice(0, DETAILS_MAX);
  }

  /** Document size at the end of the window; timed, because a slow read is evidence too. */
  private async readCounts(): Promise<string> {
    const start = performance.now();
    try {
      return await Word.run(async (context) => {
        const body = context.document.body;
        const controls = body.contentControls.load("items/id");
        const comments = body.getComments().load("items/id");
        const tracked = body.getTrackedChanges().load("items/type");
        context.document.load("changeTrackingMode");
        await context.sync();
        const ms = Math.round(performance.now() - start);
        return `cc=${controls.items.length} cm=${comments.items.length} tc=${tracked.items.length} mode=${context.document.changeTrackingMode} countsMs=${ms}`;
      });
    } catch (error) {
      return `counts=failed(${error instanceof Error ? error.message : String(error)})`;
    }
  }
}
