import * as React from "react";
import { REVIEW_MEMORY_INITIAL_STATE } from "./ReviewMemorySection.constants";
import {
  confirmReviewMemoryClear,
  requestReviewMemoryClear,
  reviewMemoryReducer,
} from "./ReviewMemorySection.helpers";
import { useReviewMemorySectionStyles } from "./ReviewMemorySection.styles";
import type {
  ReviewMemoryFlowDeps,
  ReviewMemorySectionViewModel,
} from "./ReviewMemorySection.types";

/** Aggregates the clearing flow state and its handlers for the section. */
export function useReviewMemorySection(deps: ReviewMemoryFlowDeps): ReviewMemorySectionViewModel {
  const styles = useReviewMemorySectionStyles();
  const [state, dispatch] = React.useReducer(reviewMemoryReducer, REVIEW_MEMORY_INITIAL_STATE);
  const { onHasPending, onClear } = deps;

  const onRequestClear = React.useCallback(() => {
    void requestReviewMemoryClear({ onHasPending, onClear }, dispatch);
  }, [onHasPending, onClear]);

  const onConfirm = React.useCallback(() => {
    void confirmReviewMemoryClear({ onHasPending, onClear }, dispatch);
  }, [onHasPending, onClear]);

  const onCancel = React.useCallback(() => {
    dispatch({ type: "cancelled" });
  }, []);

  return {
    classes: {
      root: styles.root,
      title: styles.title,
      description: styles.description,
      button: styles.button,
      confirmation: styles.confirmation,
      warning: styles.warning,
      actions: styles.actions,
      message: styles.message,
    },
    state,
    onRequestClear,
    onConfirm,
    onCancel,
  };
}
