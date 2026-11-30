import { describe, expect, it } from "vitest";
import {
  APPLY_FAILURE_REPORTING_DESCRIPTION,
  APPLY_FAILURE_REPORTING_LABEL,
} from "../ApplyFailureReportingSection.constants";

describe("apply-failure reporting copy", () => {
  it("says plainly that document excerpts are kept in the hub's log, and where they can go", () => {
    expect(APPLY_FAILURE_REPORTING_LABEL).toBe(
      "Enviar al hub las sugerencias que no se pudieron aplicar"
    );
    expect(APPLY_FAILURE_REPORTING_DESCRIPTION).toBe(
      "Cuando Word no puede aplicar una sugerencia, Stylistic envía al hub de este equipo " +
        "la sugerencia y fragmentos de tu documento cercanos a donde falló, y el hub los " +
        "guarda en su registro para poder corregir el fallo. El registro se queda en este " +
        "equipo y solo sale de él si lo exportas desde el hub."
    );
  });
});
