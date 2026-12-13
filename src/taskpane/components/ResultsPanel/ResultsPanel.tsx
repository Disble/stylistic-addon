import * as React from "react";
import { Button, Caption1, Spinner } from "@fluentui/react-components";
import { ResultSuggestionCard } from "../ResultSuggestionCard";
import { ResultsSummaryChips } from "../ResultsSummaryChips";
import { ResultsSummaryStrip } from "../ResultsSummaryStrip";
import { ReviewToast } from "../ReviewToast";
import { useResultsPanel } from "./ResultsPanel.hooks";

/** Renders the chips toolbar and the filtered suggestion list. */
export function ResultsPanel(): React.JSX.Element | null {
  const {
    acceptSuggestion,
    activeFilter,
    cards,
    classes,
    counts,
    discardFailures,
    discardSuggestion,
    isWordSlow,
    navigateToSuggestion,
    rejectSuggestion,
    sections,
    setFeedbackComment,
    setFilter,
    strip,
    summaryText,
    toast,
    toggleFeedback,
    visible,
    visibleCards,
  } = useResultsPanel();

  if (!visible) {
    return null;
  }

  const hasCards = cards.length > 0;
  const filterMatches = visibleCards.length > 0;

  return (
    <div className={classes.root} data-testid="results-panel">
      {strip ? (
        <ResultsSummaryStrip
          isFolding={strip.isFolding}
          key={strip.id}
          markedCount={strip.markedCount}
          profile={strip.profile}
        />
      ) : null}

      {hasCards ? (
        <ResultsSummaryChips
          activeFilter={activeFilter}
          counts={counts}
          onFilterChange={setFilter}
          summaryText={summaryText}
        />
      ) : null}

      {isWordSlow ? (
        <Spinner
          className={classes.wordSlow}
          data-testid="results-word-slow"
          label="Word sigue trabajando; las siguientes acciones esperan su turno."
          labelPosition="after"
          size="extra-tiny"
        />
      ) : null}

      {filterMatches ? (
        sections.map((section) => (
          <section data-testid={`results-section-${section.id}`} key={section.id}>
            <div className={classes.sectionHeader}>
              <h3
                className={classes.sectionTitle}
                data-testid={`results-section-title-${section.id}`}
              >
                {section.title}
                <span
                  className={classes.sectionCount}
                  data-testid={`results-section-count-${section.id}`}
                >
                  {section.count}
                </span>
              </h3>
              {section.id === "failed" ? (
                <Button
                  appearance="subtle"
                  data-testid="results-discard-all"
                  onClick={discardFailures}
                  size="small"
                  type="button"
                >
                  Descartar todas
                </Button>
              ) : null}
            </div>
            <ul className={classes.list} data-testid={`results-list-${section.id}`}>
              {section.cards.map((card) => (
                <ResultSuggestionCard
                  card={card}
                  key={card.suggestion.id}
                  onAccept={acceptSuggestion}
                  onDiscard={discardSuggestion}
                  onFeedbackCommentChange={setFeedbackComment}
                  onNavigate={navigateToSuggestion}
                  onReject={rejectSuggestion}
                  onToggleFeedback={toggleFeedback}
                />
              ))}
            </ul>
          </section>
        ))
      ) : (
        <Caption1 className={classes.empty} data-testid="results-empty">
          {hasCards ? "Sin sugerencias en este filtro." : "No hay sugerencias para mostrar."}
        </Caption1>
      )}

      {toast ? (
        <ReviewToast
          actionLabel={toast.action?.label}
          key={toast.id}
          message={toast.message}
          onAction={toast.action?.run}
        />
      ) : null}
    </div>
  );
}
