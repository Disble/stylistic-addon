import * as React from "react";
import {
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  DialogTrigger,
} from "@fluentui/react-components";
import {
  CLOSE_REVIEW_CANCEL_LABEL,
  CLOSE_REVIEW_ERASES_TEXT,
  CLOSE_REVIEW_KEEPS_TEXT,
  CLOSE_REVIEW_LABEL,
  CLOSE_REVIEW_TITLE,
} from "./CloseReviewDialog.constants";
import type { CloseReviewDialogProps } from "./CloseReviewDialog.types";

/** Renders the primary "Cerrar revisión" button and the modal that asks before closing. */
export function CloseReviewDialog({ onConfirm }: CloseReviewDialogProps): React.JSX.Element {
  return (
    <Dialog modalType="modal">
      <DialogTrigger disableButtonEnhancement>
        <Button appearance="primary" data-testid="close-review-button" size="small" type="button">
          {CLOSE_REVIEW_LABEL}
        </Button>
      </DialogTrigger>
      <DialogSurface data-testid="close-review-dialog">
        <DialogBody>
          <DialogTitle>{CLOSE_REVIEW_TITLE}</DialogTitle>
          <DialogContent>
            <p>{CLOSE_REVIEW_ERASES_TEXT}</p>
            <p>{CLOSE_REVIEW_KEEPS_TEXT}</p>
          </DialogContent>
          <DialogActions>
            <DialogTrigger action="close" disableButtonEnhancement>
              <Button appearance="secondary" data-testid="close-review-cancel" type="button">
                {CLOSE_REVIEW_CANCEL_LABEL}
              </Button>
            </DialogTrigger>
            <DialogTrigger action="close" disableButtonEnhancement>
              <Button
                appearance="primary"
                data-testid="close-review-confirm"
                onClick={onConfirm}
                type="button"
              >
                {CLOSE_REVIEW_LABEL}
              </Button>
            </DialogTrigger>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
