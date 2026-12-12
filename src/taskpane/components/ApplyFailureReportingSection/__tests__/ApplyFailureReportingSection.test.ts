import { describe, expect, it, vi } from "vitest";

vi.mock("../../SwitchSection", () => ({ SwitchSection: () => null }));

import { SwitchSection } from "../../SwitchSection";
import { ApplyFailureReportingSection } from "../ApplyFailureReportingSection";
import { APPLY_FAILURE_REPORTING_SWITCH } from "../ApplyFailureReportingSection.constants";

describe("ApplyFailureReportingSection", () => {
  it("renders the shared switch with the reporting copy and the given draft state", () => {
    const onChange = vi.fn();

    const view = ApplyFailureReportingSection({ checked: true, isDisabled: true, onChange });

    expect(view.type).toBe(SwitchSection);
    expect(view.props).toEqual({
      ...APPLY_FAILURE_REPORTING_SWITCH,
      checked: true,
      isDisabled: true,
      onChange,
    });
  });
});
