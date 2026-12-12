import type { ReviewMemorySectionState } from "./ReviewMemorySection.types";

/** Section title. */
export const REVIEW_MEMORY_TITLE = "Memoria de revisión";

/** Short explanation of what the review memory is. */
export const REVIEW_MEMORY_DESCRIPTION =
  "Este documento guarda las sugerencias de tus análisis para que puedas retomar la revisión donde la dejaste.";

/** Label of the button that starts the clearing flow. */
export const REVIEW_MEMORY_CLEAR_LABEL = "Borrar la memoria de revisión";

/** Label of the button while the pending-suggestions check is running. */
export const REVIEW_MEMORY_CHECKING_LABEL = "Comprobando...";

/** Question shown in every confirmation. */
export const REVIEW_MEMORY_CONFIRM_QUESTION = "¿Borrar la memoria de revisión de este documento?";

/** Extra warning shown when suggestions are still pending. */
export const REVIEW_MEMORY_PENDING_WARNING =
  "Quedan sugerencias pendientes: sus tarjetas no volverán al abrir el panel. " +
  "Sus cambios seguirán en Word y podrás resolverlos desde Revisar.";

/** Label of the confirm button. */
export const REVIEW_MEMORY_CONFIRM_LABEL = "Borrar";

/** Label of the confirm button while the memory is being removed. */
export const REVIEW_MEMORY_CLEARING_LABEL = "Borrando...";

/** Label of the cancel button. */
export const REVIEW_MEMORY_CANCEL_LABEL = "Cancelar";

/** Message shown after the memory was removed. */
export const REVIEW_MEMORY_SUCCESS_MESSAGE = "Memoria borrada.";

/** Message shown when the memory could not be removed. */
export const REVIEW_MEMORY_FAILURE_MESSAGE = "No se pudo borrar la memoria. Inténtalo de nuevo.";

/** State the section starts from, and returns to after cancelling. */
export const REVIEW_MEMORY_INITIAL_STATE: ReviewMemorySectionState = {
  step: "idle",
  hasPending: false,
  outcome: "none",
};
