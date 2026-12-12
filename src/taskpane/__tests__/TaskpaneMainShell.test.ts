import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

/** Doubles of the React root and of the taskpane handlers the shell wires into the App. */
const doubles = vi.hoisted(() => ({
  createRoot: vi.fn(),
  render: vi.fn(),
  bootstrapTaskpane: vi.fn(),
}));

vi.mock("react-dom/client", () => ({ createRoot: doubles.createRoot }));
vi.mock("../components/App", () => ({ App: () => null }));
vi.mock("../taskpane", () => ({
  bootstrapTaskpane: doubles.bootstrapTaskpane,
  handleAnalyze: vi.fn(),
  handleCancelAnalysis: vi.fn(),
  handleCleanup: vi.fn(),
  handleClearReviewMemory: vi.fn(),
  handleDisableTrackChanges: vi.fn(),
  handleLoadPreferences: vi.fn(),
  handleReviewMemoryHasPending: vi.fn(),
  handleRetryAnalysisQuery: vi.fn(),
  handleSavePreferences: vi.fn(),
}));

import { renderTaskpaneShell } from "../main.helpers";

/** Installs an Office double and returns a trigger for the callback the shell registers with onReady. */
function installOffice(hostType?: { Word: string }) {
  const onReady = vi.fn();
  (globalThis as { Office?: unknown }).Office = { onReady, HostType: hostType };
  return (info: { host: string }) => onReady.mock.calls[0][0](info);
}

describe("renderTaskpaneShell", () => {
  beforeEach(() => {
    doubles.createRoot.mockReset().mockReturnValue({ render: doubles.render });
    doubles.render.mockReset();
    (globalThis as { document?: unknown }).document = {
      getElementById: vi.fn().mockReturnValue({}),
    };
  });

  afterEach(() => {
    delete (globalThis as { Office?: unknown }).Office;
    delete (globalThis as { document?: unknown }).document;
  });

  it("does nothing outside Office", () => {
    renderTaskpaneShell();

    expect(doubles.createRoot).not.toHaveBeenCalled();
  });

  it("renders nothing when the container is missing, even for Word", () => {
    (globalThis as { document?: unknown }).document = {
      getElementById: vi.fn().mockReturnValue(null),
    };
    const onReady = installOffice();
    renderTaskpaneShell();

    onReady({ host: "Word" });

    expect(doubles.createRoot).not.toHaveBeenCalled();
    expect(doubles.render).not.toHaveBeenCalled();
  });

  it("renders the App with the taskpane handlers for the host Office reports as Word", () => {
    const onReady = installOffice({ Word: "Word" });
    renderTaskpaneShell();

    onReady({ host: "Excel" });
    expect(doubles.render).not.toHaveBeenCalled();

    onReady({ host: "Word" });
    expect(doubles.render).toHaveBeenCalledOnce();
  });

  it("recognizes Word through the host type constant when Office provides one", () => {
    const onReady = installOffice({ Word: "WordHost" });
    renderTaskpaneShell();

    onReady({ host: "Word" });
    expect(doubles.render).not.toHaveBeenCalled();

    onReady({ host: "WordHost" });
    expect(doubles.render).toHaveBeenCalledOnce();
  });
});
