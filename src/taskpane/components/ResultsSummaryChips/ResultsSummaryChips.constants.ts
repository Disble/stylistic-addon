import type { ResultsSummaryChipSpec } from "./ResultsSummaryChips.types";

/** Chips in display order. "all" is always shown; the others only when their bucket is not empty. */
export const RESULTS_SUMMARY_CHIP_SPECS: readonly ResultsSummaryChipSpec[] = [
  { filter: "all", label: "Todas", tone: "neutral", ariaPrefix: "Mostrar todas las sugerencias" },
  {
    filter: "high",
    label: "Alta",
    tone: "danger",
    ariaPrefix: "Mostrar sugerencias de severidad alta",
  },
  {
    filter: "medium",
    label: "Media",
    tone: "warning",
    ariaPrefix: "Mostrar sugerencias de severidad media",
  },
  {
    filter: "low",
    label: "Baja",
    tone: "brand",
    ariaPrefix: "Mostrar sugerencias de severidad baja",
  },
  {
    filter: "accepted",
    label: "Aceptadas",
    tone: "success",
    ariaPrefix: "Mostrar sugerencias aceptadas",
  },
  {
    filter: "rejected",
    label: "Rechazadas",
    tone: "neutral",
    ariaPrefix: "Mostrar sugerencias rechazadas",
  },
  {
    filter: "failed",
    label: "No aplicadas",
    tone: "warning",
    ariaPrefix: "Mostrar sugerencias no aplicadas",
  },
];
