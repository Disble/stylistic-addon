/** Props required to render the close-review button and its confirmation dialog. */
export type CloseReviewDialogProps = Readonly<{
  /** Runs once the author confirms; the dialog closes by itself. */
  onConfirm: () => void;
}>;
