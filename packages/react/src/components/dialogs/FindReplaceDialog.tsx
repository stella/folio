/**
 * Find and Replace Dialog Component
 *
 * Modal dialog for searching and replacing text in the document.
 * Supports find, find next/previous, replace, and replace all operations.
 *
 * Logic and utilities are in separate files:
 * - findReplaceUtils.ts — Pure search/replace functions and types
 * - useFindReplace.ts   — React hook for dialog state management
 */

import React, {
  useCallback,
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
} from "react";
import type { ChangeEvent, CSSProperties, KeyboardEvent } from "react";

import { useTranslations } from "use-intl";

import { replaceEligibility } from "@stll/folio-core/utils/findReplace";
import type { ReplaceAllSummary } from "@stll/folio-core/utils/findReplace";
import { createFindQueryKey } from "@stll/folio-core/utils/findSearchKey";

import { useFolioUI } from "../../ui/folio-ui";
import {
  ChevronDownIcon,
  ChevronUpIcon,
  SearchIcon,
  XIcon,
} from "../editorIcons";
import { getFindReplaceOverlayStyle } from "./findReplaceDialogLayout";
import { getFindEnterAction } from "./findReplaceInteraction";
import type { FindMatch, FindOptions, FindResult } from "./findReplaceUtils";

// Re-export types and utilities so existing imports still work
export type {
  FindMatch,
  FindOptions,
  FindResult,
  HighlightOptions,
} from "./findReplaceUtils";
export {
  createDefaultFindOptions,
  findAllMatches,
  escapeRegexString,
  createSearchPattern,
  replaceAllInContent,
  replaceFirstInContent,
  getMatchCountText,
  isEmptySearch,
  getDefaultHighlightOptions,
  findInDocument,
  findInParagraph,
  scrollToMatch,
} from "./findReplaceUtils";

export type {
  FindReplaceOptions,
  FindReplaceState,
  UseFindReplaceReturn,
} from "./useFindReplace";
export { useFindReplace } from "./useFindReplace";

// ============================================================================
// PROPS
// ============================================================================

/**
 * Props for the FindReplaceDialog component
 */
export type FindReplaceDialogProps = {
  /** Whether the dialog is open */
  isOpen: boolean;
  /** Callback when dialog is closed */
  onClose: () => void;
  /** Callback when searching for text */
  onFind: (searchText: string, options: FindOptions) => FindResult | null;
  /** Publish edits immediately, before the delayed search. */
  onQueryChange?: (searchText: string, options: FindOptions) => void;
  /** Callback when navigating to next match */
  onFindNext: () => FindMatch | null;
  /** Callback when navigating to previous match */
  onFindPrevious: () => FindMatch | null;
  /** Callback when replacing current match */
  onReplace: (replaceText: string) => boolean;
  /** Callback when replacing all matches */
  onReplaceAll: (
    searchText: string,
    replaceText: string,
    options: FindOptions,
  ) => ReplaceAllSummary;
  readOnly?: boolean;
  /** Callback to highlight matches in document */
  onHighlightMatches?: (matches: FindMatch[]) => void;
  /** Callback to clear highlights */
  onClearHighlights?: () => void;
  /** Initial search text (e.g., from selected text) */
  initialSearchText?: string;
  /** New selection text from the most recent openFind/openReplace, if any. */
  selectedSearchText?: string | undefined;
  /** Whether to start in replace mode */
  replaceMode?: boolean;
  /** External result paired with the query that produced it. */
  currentSearch?: { queryKey: string; result: FindResult } | null;
  /** Monotonic token bumped on each open/re-open to refocus and select the search input. */
  focusRequest?: number | undefined;
  /** Additional CSS class */
  className?: string;
  /** Additional inline styles */
  style?: CSSProperties;
};

// ============================================================================
// MAIN COMPONENT
// ============================================================================

/**
 * FindReplaceDialog component - Modal for finding and replacing text
 */
export function FindReplaceDialog(
  props: FindReplaceDialogProps,
): React.ReactElement | null {
  // Search preferences survive closing; each opening starts a fresh query.
  const [matchCase, setMatchCase] = useState(false);
  const [matchWholeWord, setMatchWholeWord] = useState(false);
  const { isOpen, onClearHighlights } = props;
  useEffect(() => {
    if (!isOpen) {
      onClearHighlights?.();
    }
  }, [isOpen, onClearHighlights]);
  if (!isOpen) {
    return null;
  }
  return (
    <FindReplaceDialogForm
      key={props.initialSearchText}
      {...props}
      matchCase={matchCase}
      matchWholeWord={matchWholeWord}
      onMatchCaseChange={setMatchCase}
      onMatchWholeWordChange={setMatchWholeWord}
    />
  );
}

type FindReplaceDialogFormProps = FindReplaceDialogProps & {
  matchCase: boolean;
  matchWholeWord: boolean;
  onMatchCaseChange: (value: boolean) => void;
  onMatchWholeWordChange: (value: boolean) => void;
};

type FindDialogResultState =
  | { status: "cleared" }
  | { status: "ready"; queryKey: string; result: FindResult };

const getQueryResult = (
  state: FindDialogResultState,
  queryKey: string,
): FindResult | null => {
  switch (state.status) {
    case "cleared":
      return null;
    case "ready":
      return state.queryKey === queryKey ? state.result : null;
    default: {
      const exhaustive: never = state;
      return exhaustive;
    }
  }
};

function FindReplaceDialogForm({
  isOpen,
  onClose,
  onFind,
  onQueryChange,
  onFindNext,
  onFindPrevious,
  onReplace,
  onReplaceAll,
  replaceMode = false,
  readOnly = false,
  onHighlightMatches,
  onClearHighlights,
  initialSearchText = "",
  selectedSearchText,
  currentSearch,
  focusRequest,
  className,
  style,
  matchCase,
  matchWholeWord,
  onMatchCaseChange,
  onMatchWholeWordChange,
}: FindReplaceDialogFormProps): React.ReactElement | null {
  const id = React.useId();
  const t = useTranslations("folio");
  const { Button, Input, Checkbox } = useFolioUI();
  // State
  const [searchText, setSearchText] = useState(initialSearchText);
  const [replaceText, setReplaceText] = useState("");
  const [replacementSummary, setReplacementSummary] =
    useState<ReplaceAllSummary | null>(null);
  const currentResult = currentSearch === null ? null : currentSearch?.result;
  const currentQueryKey = currentSearch?.queryKey;
  const queryKey = createFindQueryKey(searchText, {
    matchCase,
    matchWholeWord,
  });
  const [findResult, setFindResult] = useState<FindDialogResultState>({
    status: "cleared",
  });
  const [previousCurrentResult, setPreviousCurrentResult] =
    useState(currentResult);
  if (currentResult !== previousCurrentResult) {
    setPreviousCurrentResult(currentResult);
    // Host cursor updates belong to the last completed query. They cannot
    // revive a result invalidated by a pending query/options edit.
    if (
      findResult.status === "ready" &&
      findResult.queryKey === queryKey &&
      currentQueryKey === queryKey &&
      currentResult !== undefined
    ) {
      setFindResult(
        currentResult
          ? { status: "ready", queryKey, result: currentResult }
          : { status: "cleared" },
      );
    }
  }
  const result =
    currentResult !== undefined && currentQueryKey !== queryKey
      ? null
      : getQueryResult(findResult, queryKey);

  useLayoutEffect(() => {
    onQueryChange?.(searchText, { matchCase, matchWholeWord });
  }, [onQueryChange, searchText, matchCase, matchWholeWord]);

  // Refs
  const searchInputRef = useRef<HTMLInputElement>(null);
  const lastFocusRequestRef = useRef(focusRequest);
  useLayoutEffect(() => {
    if (focusRequest !== lastFocusRequestRef.current && selectedSearchText) {
      setSearchText(selectedSearchText);
    }
    lastFocusRequestRef.current = focusRequest;
    searchInputRef.current?.focus();
    searchInputRef.current?.select();
  }, [focusRequest, selectedSearchText]);

  const performSearch = useCallback(
    (text = searchText, options = { matchCase, matchWholeWord }) => {
      if (!text.trim()) {
        setFindResult({ status: "cleared" });
        onClearHighlights?.();
        return;
      }
      const searchResult = onFind(text, options);
      setFindResult(
        searchResult
          ? {
              status: "ready",
              queryKey: createFindQueryKey(text, options),
              result: searchResult,
            }
          : { status: "cleared" },
      );
      if (searchResult?.matches && onHighlightMatches) {
        onHighlightMatches(searchResult.matches);
      } else {
        onClearHighlights?.();
      }
    },
    [
      searchText,
      matchCase,
      matchWholeWord,
      onFind,
      onHighlightMatches,
      onClearHighlights,
      setFindResult,
    ],
  );

  // Keep callback updates out of the query schedule. A search can update the
  // host's callbacks without scheduling another search for the same query.
  const performSearchRef = useRef(performSearch);
  const clearHighlightsRef = useRef(onClearHighlights);
  useLayoutEffect(() => {
    performSearchRef.current = performSearch;
    clearHighlightsRef.current = onClearHighlights;
  }, [performSearch, onClearHighlights]);

  useEffect(() => {
    if (!searchText.trim()) {
      clearHighlightsRef.current?.();
      return;
    }
    const timeout = setTimeout(
      () => performSearchRef.current(searchText, { matchCase, matchWholeWord }),
      120,
    );
    return () => clearTimeout(timeout);
  }, [searchText, matchCase, matchWholeWord]);

  const handleMatchCaseChange = useCallback(
    (value: boolean) => {
      setReplacementSummary(null);
      setFindResult({ status: "cleared" });
      onQueryChange?.(searchText, { matchCase: value, matchWholeWord });
      onMatchCaseChange(value);
    },
    [
      onMatchCaseChange,
      onQueryChange,
      searchText,
      matchWholeWord,
      setFindResult,
    ],
  );
  const handleMatchWholeWordChange = useCallback(
    (value: boolean) => {
      setReplacementSummary(null);
      setFindResult({ status: "cleared" });
      onQueryChange?.(searchText, { matchCase, matchWholeWord: value });
      onMatchWholeWordChange(value);
    },
    [
      onMatchWholeWordChange,
      onQueryChange,
      searchText,
      matchCase,
      setFindResult,
    ],
  );

  const handleSearchChange = useCallback(
    (e: ChangeEvent<HTMLInputElement>) => {
      const text = e.target.value;
      setReplacementSummary(null);
      setSearchText(text);
      setFindResult({ status: "cleared" });
      onQueryChange?.(text, { matchCase, matchWholeWord });
      if (!text.trim()) {
        onFind(text, { matchCase, matchWholeWord });
        onClearHighlights?.();
      }
    },
    [
      onFind,
      onQueryChange,
      matchCase,
      matchWholeWord,
      onClearHighlights,
      setFindResult,
    ],
  );

  const handleFindNext = useCallback(() => {
    if (!searchText.trim()) {
      performSearch();
      return;
    }

    if (!result || result.totalCount === 0) {
      performSearch();
      return;
    }

    const match = onFindNext();
    if (match) {
      const newIndex = (result.currentIndex + 1) % result.totalCount;
      setFindResult({
        status: "ready",
        queryKey,
        result: {
          ...result,
          currentIndex: newIndex,
        },
      });
    }
  }, [searchText, result, queryKey, performSearch, onFindNext, setFindResult]);

  const handleFindPrevious = useCallback(() => {
    if (!searchText.trim()) {
      performSearch();
      return;
    }

    if (!result || result.totalCount === 0) {
      performSearch();
      return;
    }

    const match = onFindPrevious();
    if (match) {
      const newIndex =
        result.currentIndex === 0
          ? result.totalCount - 1
          : result.currentIndex - 1;
      setFindResult({
        status: "ready",
        queryKey,
        result: {
          ...result,
          currentIndex: newIndex,
        },
      });
    }
  }, [
    searchText,
    result,
    queryKey,
    performSearch,
    onFindPrevious,
    setFindResult,
  ]);

  const handleSearchKeyDown = useCallback(
    (e: KeyboardEvent<HTMLInputElement>) => {
      if (e.key === "Enter") {
        e.preventDefault();
        const action = getFindEnterAction({
          searchText,
          result,
          shiftKey: e.shiftKey,
        });
        if (action === "search") {
          performSearch();
          return;
        }
        if (action === "previous") {
          handleFindPrevious();
          return;
        }
        handleFindNext();
      } else if (e.key === "Escape") {
        onClose();
      }
    },
    [
      searchText,
      result,
      performSearch,
      handleFindPrevious,
      handleFindNext,
      onClose,
    ],
  );

  const handleSearchBlur = useCallback(() => {
    if (searchText.trim() && !result) {
      performSearch();
    }
  }, [performSearch, result, searchText]);

  const handleOverlayClick = useCallback((e: React.MouseEvent) => {
    if (e.target === e.currentTarget) {
      // Don't close on overlay click - this is a non-modal dialog
    }
  }, []);

  const handleReplacementChange = useCallback(
    (event: ChangeEvent<HTMLInputElement>) => {
      setReplaceText(event.target.value);
      setReplacementSummary(null);
    },
    [],
  );
  const handleReplaceCurrent = useCallback(() => {
    setReplacementSummary(null);
    if (onReplace(replaceText)) performSearch();
  }, [onReplace, replaceText, performSearch]);
  const handleReplaceAll = useCallback(() => {
    const summary = onReplaceAll(searchText, replaceText, {
      matchCase,
      matchWholeWord,
    });
    performSearch();
    setReplacementSummary(summary);
  }, [
    onReplaceAll,
    searchText,
    replaceText,
    matchCase,
    matchWholeWord,
    performSearch,
  ]);

  const handleDialogKeyDown = useCallback(
    (e: KeyboardEvent<HTMLDivElement>) => {
      if (e.key === "Escape") {
        onClose();
      }
    },
    [onClose],
  );

  if (!isOpen) {
    return null;
  }

  const hasMatches = result && result.totalCount > 0;
  const noMatches = result && result.totalCount === 0 && searchText.trim();
  const currentMatch = result?.matches.at(result.currentIndex);
  const canReplaceCurrent =
    !readOnly &&
    currentMatch !== undefined &&
    replaceEligibility(currentMatch).status === "allowed";
  const overlayStyle = getFindReplaceOverlayStyle(style);
  const titleId = `${id}-find-replace-dialog-title`;
  const findTextId = `${id}-find-text`;

  return (
    <div
      role="presentation"
      className={`docx-find-replace-dialog-overlay pointer-events-none fixed end-0 bottom-0 z-[10002] flex items-start justify-end bg-transparent ${className || ""}`}
      style={overlayStyle}
      data-slot="folio-find-replace-overlay"
      onClick={handleOverlayClick}
      onKeyDown={handleDialogKeyDown}
    >
      <div
        className="docx-find-replace-dialog bg-popover text-popover-foreground pointer-events-auto me-4 mt-3 w-[min(440px,calc(100vw-var(--folio-find-replace-left,5.5rem)-2rem))] rounded-lg border shadow-xl"
        data-testid="find-replace-dialog"
        role="dialog"
        aria-modal="false"
        aria-labelledby={titleId}
      >
        <div className="bg-muted/30 flex items-center justify-between gap-3 border-b px-3 py-2">
          <h2
            className="flex min-w-0 items-center gap-2 text-sm font-medium"
            id={titleId}
          >
            <SearchIcon className="text-muted-foreground size-4 shrink-0" />
            <span className="truncate">{t("findReplace.find")}</span>
          </h2>
          <Button
            onClick={onClose}
            aria-label={t("findReplace.close")}
            size="icon-xs"
            title={t("findReplace.close")}
            variant="ghost"
          >
            <XIcon />
          </Button>
        </div>

        <div className="space-y-2 p-3">
          <div className="grid grid-cols-[4.5rem_minmax(0,1fr)_auto] items-center gap-2">
            <label
              className="text-muted-foreground text-xs font-medium"
              htmlFor={findTextId}
            >
              {t("findReplace.find")}
            </label>
            <Input
              ref={searchInputRef}
              id={findTextId}
              nativeInput
              type="text"
              className="h-8"
              size="sm"
              value={searchText}
              onChange={handleSearchChange}
              onKeyDown={handleSearchKeyDown}
              onBlur={handleSearchBlur}
              placeholder={t("findReplace.findPlaceholder")}
              aria-label={t("findReplace.findText")}
            />
            <div className="flex items-center gap-0.5">
              <Button
                onClick={handleFindPrevious}
                disabled={!hasMatches}
                aria-label={t("findReplace.previous")}
                title={t("findReplace.previousShortcut")}
                size="icon-xs"
                variant="ghost"
              >
                <ChevronUpIcon />
              </Button>
              <Button
                onClick={handleFindNext}
                disabled={!hasMatches}
                aria-label={t("findReplace.next")}
                title={t("findReplace.nextShortcut")}
                size="icon-xs"
                variant="ghost"
              >
                <ChevronDownIcon />
              </Button>
            </div>
          </div>

          {hasMatches && (
            <div className="text-muted-foreground ms-20 text-xs tabular-nums">
              {t("findReplace.matchCounter", {
                current: String(result.currentIndex + 1),
                total: String(result.totalCount),
              })}
            </div>
          )}
          {noMatches && (
            <div className="text-destructive ms-20 text-xs">
              {t("findReplace.noResults")}
            </div>
          )}

          {replaceMode && (
            <div className="ms-20 flex flex-col gap-2">
              <Input
                value={replaceText}
                onChange={handleReplacementChange}
                aria-label={t("findReplace.replaceText")}
                placeholder={t("findReplace.replacePlaceholder")}
                disabled={readOnly}
              />
              <div className="flex gap-2">
                <Button
                  disabled={!canReplaceCurrent}
                  onClick={handleReplaceCurrent}
                >
                  {t("findReplace.replaceCurrent")}
                </Button>
                <Button
                  disabled={readOnly || !hasMatches}
                  onClick={handleReplaceAll}
                >
                  {t("findReplace.replaceAll")}
                </Button>
              </div>
              {replacementSummary && (
                <div
                  role="status"
                  aria-live="polite"
                  className="text-muted-foreground text-xs"
                >
                  {t("findReplace.replaceAllSummary", {
                    replacedCount: String(replacementSummary.replacedCount),
                    skippedCount: String(replacementSummary.skippedCount),
                  })}
                </div>
              )}
            </div>
          )}

          <div className="ms-20 flex flex-wrap items-center gap-x-4 gap-y-2">
            <label className="text-muted-foreground flex items-center gap-2 text-xs">
              <Checkbox
                checked={matchCase}
                onCheckedChange={handleMatchCaseChange}
              />
              {t("findReplace.matchCase")}
            </label>
            <label className="text-muted-foreground flex items-center gap-2 text-xs">
              <Checkbox
                checked={matchWholeWord}
                onCheckedChange={handleMatchWholeWordChange}
              />
              {t("findReplace.wholeWords")}
            </label>
          </div>
        </div>
      </div>
    </div>
  );
}
