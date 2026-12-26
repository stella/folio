import { useCallback, useMemo } from "react";
import type { MouseEvent, ReactNode } from "react";

import { useTranslations } from "use-intl";

import type { ToolbarReadOnly } from "@stll/folio-core/managers/EditorModeManager";

import { type DEFAULT_COMPONENTS, useFolioUI } from "../ui/folio-ui";
import type { EditorState } from "./DocxEditor.props";
import {
  CheckIcon,
  ChevronLeftIcon,
  ChevronRightIcon,
  EyeIcon,
  PenLineIcon,
  StickyNoteIcon,
  XIcon,
} from "./editorIcons";
import { FormattingBar, type FormattingBarProps } from "./FormattingBar";
import type { DisplayMode } from "./hooks/useEditorMode";
import { type OutlineToggleState, PanelToggles } from "./PanelToggles";
import { ToolbarButton, ToolbarSeparator } from "./Toolbar";
import { readOnlyButtonProps, useReadOnlyGate } from "./toolbarReadOnly";

const preventMouseDownDefault = (event: MouseEvent) => event.preventDefault();

type MenuCheckboxItemComponent = typeof DEFAULT_COMPONENTS.Menu.CheckboxItem;

type CommentAuthorVisibilityItemProps = {
  author: string;
  checked: boolean;
  label: string;
  MenuCheckboxItem: MenuCheckboxItemComponent;
  onVisibilityChange: (author: string, visible: boolean) => void;
};

function CommentAuthorVisibilityItem({
  author,
  checked,
  label,
  MenuCheckboxItem,
  onVisibilityChange,
}: CommentAuthorVisibilityItemProps) {
  const handleCheckedChange = useCallback(
    (visible: boolean) => onVisibilityChange(author, visible),
    [author, onVisibilityChange],
  );

  return (
    <MenuCheckboxItem checked={checked} onCheckedChange={handleCheckedChange}>
      {label}
    </MenuCheckboxItem>
  );
}

export type DocxEditorToolbarProps = Omit<
  FormattingBarProps,
  "priorityExtra" | "inlineExtra" | "panelToggles"
> & {
  showReviewControls: boolean;
  readOnly: ToolbarReadOnly | null;
  trackChangesOn: boolean;
  toggleTrackChanges: () => void;
  displayMode: DisplayMode;
  displayModeItems: readonly { value: DisplayMode; label: string }[];
  handleDisplayModeChange: (value: string | null) => void;
  commentsCount: number;
  showCommentsSidebar: boolean;
  visibleCommentAuthorCount: number;
  commentVisibilityLabel: string;
  allCommentAuthorsVisible: boolean;
  handleAllCommentAuthorsCheckedChange: (checked: boolean) => void;
  hideAllCommentAuthors: () => void;
  commentAuthors: readonly string[];
  visibleCommentAuthorSet: ReadonlySet<string>;
  setCommentAuthorVisible: (author: string, visible: boolean) => void;
  activeTrackedChange: EditorState["activeTrackedChange"];
  /** Changes are reviewed in the main text, not in headers, footers or notes. */
  isInMainText: boolean;
  handleAcceptActiveChange: () => void;
  handleRejectActiveChange: () => void;
  handlePreviousChange: () => void;
  handleNextChange: () => void;
  outlineToggle: OutlineToggleState;
  onToggleOutline: () => void;
  commentsShown: boolean;
  commentCount: number;
  onToggleComments: () => void;
  children?: ReactNode;
};

export function DocxEditorToolbar({
  showReviewControls,
  readOnly,
  trackChangesOn,
  toggleTrackChanges,
  displayMode,
  displayModeItems,
  handleDisplayModeChange,
  commentsCount,
  showCommentsSidebar,
  visibleCommentAuthorCount,
  commentVisibilityLabel,
  allCommentAuthorsVisible,
  handleAllCommentAuthorsCheckedChange,
  hideAllCommentAuthors,
  commentAuthors,
  visibleCommentAuthorSet,
  setCommentAuthorVisible,
  activeTrackedChange,
  isInMainText,
  handleAcceptActiveChange,
  handleRejectActiveChange,
  handlePreviousChange,
  handleNextChange,
  outlineToggle,
  onToggleOutline,
  commentsShown,
  commentCount,
  onToggleComments,
  children,
  ...formattingBarProps
}: DocxEditorToolbarProps) {
  const t = useTranslations("folio");
  const readOnlyGate = useReadOnlyGate(readOnly);
  const heldByLock = t("trackedChanges.heldByLock");
  const elsewhere = isInMainText ? undefined : t("trackedChanges.mainTextOnly");
  const {
    Button,
    Menu: {
      Root: Menu,
      Trigger: MenuTrigger,
      Popup: MenuPopup,
      Item: MenuItem,
      CheckboxItem: MenuCheckboxItem,
      Group: MenuGroup,
      GroupLabel: MenuGroupLabel,
      Separator: MenuSeparator,
    },
    Select: {
      Root: StSelect,
      Trigger: StSelectTrigger,
      Value: StSelectValue,
      Popup: StSelectPopup,
      Item: StSelectItem,
    },
  } = useFolioUI();

  const priorityExtra = useMemo(() => {
    if (!showReviewControls) {
      return null;
    }
    return (
      <div className="flex shrink-0 items-center gap-1">
        <Button
          onMouseDown={preventMouseDownDefault}
          aria-pressed={trackChangesOn}
          aria-label={t("toggleTrackChanges")}
          {...(readOnlyGate
            ? readOnlyButtonProps(readOnlyGate)
            : {
                onClick: toggleTrackChanges,
                title: t("toggleTrackChanges"),
              })}
          className={`h-8 min-w-[140px] justify-start gap-1.5 rounded-md px-2 text-xs text-[var(--doc-text-muted)] shadow-none aria-disabled:cursor-not-allowed aria-disabled:text-[var(--doc-text-subtle)] aria-disabled:opacity-[0.35] ${
            trackChangesOn
              ? "border-[var(--doc-primary)] bg-[var(--doc-primary-light)] text-[var(--doc-text)] shadow-[0_0_0_1px_var(--doc-primary)]"
              : "border-transparent text-[var(--doc-text-muted)] hover:border-[var(--doc-border)] hover:bg-[var(--doc-primary-light)] hover:text-[var(--doc-text)]"
          }`}
          size="xs"
          variant="ghost"
        >
          <PenLineIcon className="size-3.5" />
          <span className="truncate whitespace-nowrap">
            {trackChangesOn ? t("trackingOn") : t("trackingOff")}
          </span>
        </Button>
        <StSelect
          value={displayMode}
          onValueChange={handleDisplayModeChange}
          items={displayModeItems}
        >
          <StSelectTrigger
            size="sm"
            className="h-8 min-h-0 w-[132px] min-w-0 shrink-0 border-transparent bg-transparent text-xs text-[var(--doc-text-muted)] shadow-none hover:bg-[var(--doc-primary-light)] hover:text-[var(--doc-text)] data-[pressed]:bg-[var(--doc-primary-light)]"
          >
            <EyeIcon size={14} className="shrink-0" />
            <StSelectValue />
          </StSelectTrigger>
          <StSelectPopup>
            {displayModeItems.map((item) => (
              <StSelectItem key={item.value} value={item.value}>
                {item.label}
              </StSelectItem>
            ))}
          </StSelectPopup>
        </StSelect>
      </div>
    );
  }, [
    Button,
    StSelect,
    StSelectItem,
    StSelectPopup,
    StSelectTrigger,
    StSelectValue,
    displayMode,
    displayModeItems,
    handleDisplayModeChange,
    readOnlyGate,
    showReviewControls,
    t,
    toggleTrackChanges,
    trackChangesOn,
  ]);

  const inlineExtra = useMemo(
    () => (
      <>
        <Menu>
          <MenuTrigger
            type="button"
            disabled={commentsCount === 0}
            aria-label={t("comments.visibility")}
            onMouseDown={preventMouseDownDefault}
            className={`flex h-8 min-w-0 items-center gap-1.5 rounded-md border px-2.5 text-xs transition-colors duration-100 disabled:cursor-not-allowed disabled:border-transparent disabled:text-[var(--doc-text-subtle)] disabled:opacity-[0.16] disabled:hover:bg-transparent disabled:hover:text-[var(--doc-text-subtle)] ${
              showCommentsSidebar && visibleCommentAuthorCount > 0
                ? "border-[var(--doc-primary)] bg-[var(--doc-primary-light)] text-[var(--doc-text)]"
                : "border-transparent text-[var(--doc-text-muted)] hover:border-[var(--doc-border)] hover:bg-[var(--doc-primary-light)] hover:text-[var(--doc-text)]"
            }`}
          >
            <StickyNoteIcon size={14} className="shrink-0" />
            <span className="max-w-24 truncate">{commentVisibilityLabel}</span>
          </MenuTrigger>
          <MenuPopup align="start" className="min-w-52">
            <MenuGroup>
              <MenuGroupLabel>{t("comments.visibility")}</MenuGroupLabel>
              <MenuCheckboxItem
                checked={allCommentAuthorsVisible}
                onCheckedChange={handleAllCommentAuthorsCheckedChange}
              >
                {t("comments.showAll")}
              </MenuCheckboxItem>
              <MenuItem onClick={hideAllCommentAuthors}>
                {t("comments.hideAll")}
              </MenuItem>
            </MenuGroup>
            {commentAuthors.length > 0 && (
              <>
                <MenuSeparator />
                <MenuGroup>
                  {commentAuthors.map((commentAuthor) => (
                    <CommentAuthorVisibilityItem
                      key={commentAuthor}
                      author={commentAuthor}
                      checked={
                        showCommentsSidebar &&
                        visibleCommentAuthorSet.has(commentAuthor)
                      }
                      label={
                        commentAuthor === "Unknown"
                          ? t("comments.unknownAuthor")
                          : commentAuthor
                      }
                      MenuCheckboxItem={MenuCheckboxItem}
                      onVisibilityChange={setCommentAuthorVisible}
                    />
                  ))}
                </MenuGroup>
              </>
            )}
          </MenuPopup>
        </Menu>
        <ToolbarSeparator />
        {activeTrackedChange && (
          <span
            className="flex items-center gap-1 px-2 text-xs text-[var(--doc-text-muted)]"
            style={{ maxWidth: 260 }}
          >
            <span className="truncate">
              <span className="font-medium text-[var(--doc-text)]">
                {activeTrackedChange.author}
              </span>
              {activeTrackedChange.date && (
                <>
                  {" · "}
                  {new Date(activeTrackedChange.date).toLocaleDateString()}
                </>
              )}
              {" · "}
              {activeTrackedChange.type === "insertion"
                ? t("inserted")
                : t("deleted")}
            </span>
          </span>
        )}
        <ToolbarButton
          onClick={handleAcceptActiveChange}
          disabled={isInMainText && !activeTrackedChange}
          disabledReason={
            elsewhere ??
            (activeTrackedChange?.heldByLock.accept ? heldByLock : undefined)
          }
          readOnlyGate={readOnlyGate}
          title={t("acceptChange")}
          ariaLabel={t("acceptChange")}
        >
          <CheckIcon size={16} />
        </ToolbarButton>
        <ToolbarButton
          onClick={handleRejectActiveChange}
          disabled={isInMainText && !activeTrackedChange}
          disabledReason={
            elsewhere ??
            (activeTrackedChange?.heldByLock.reject ? heldByLock : undefined)
          }
          readOnlyGate={readOnlyGate}
          title={t("rejectChange")}
          ariaLabel={t("rejectChange")}
        >
          <XIcon size={16} />
        </ToolbarButton>
        <ToolbarButton
          onClick={handlePreviousChange}
          disabledReason={elsewhere}
          readOnlyGate={readOnlyGate}
          title={t("previousChange")}
          ariaLabel={t("previousChange")}
        >
          <ChevronLeftIcon size={16} />
        </ToolbarButton>
        <ToolbarButton
          onClick={handleNextChange}
          disabledReason={elsewhere}
          readOnlyGate={readOnlyGate}
          title={t("nextChange")}
          ariaLabel={t("nextChange")}
        >
          <ChevronRightIcon size={16} />
        </ToolbarButton>
      </>
    ),
    [
      Menu,
      MenuCheckboxItem,
      MenuGroup,
      MenuGroupLabel,
      MenuItem,
      MenuPopup,
      MenuSeparator,
      MenuTrigger,
      activeTrackedChange,
      allCommentAuthorsVisible,
      elsewhere,
      heldByLock,
      isInMainText,
      commentAuthors,
      commentVisibilityLabel,
      commentsCount,
      handleAcceptActiveChange,
      handleAllCommentAuthorsCheckedChange,
      handleNextChange,
      handlePreviousChange,
      handleRejectActiveChange,
      hideAllCommentAuthors,
      readOnlyGate,
      setCommentAuthorVisible,
      showCommentsSidebar,
      t,
      visibleCommentAuthorCount,
      visibleCommentAuthorSet,
    ],
  );

  const panelToggles = useMemo(
    () => (
      <PanelToggles
        outline={outlineToggle}
        onToggleOutline={onToggleOutline}
        commentsShown={commentsShown}
        commentCount={commentCount}
        onToggleComments={onToggleComments}
      />
    ),
    [
      commentCount,
      commentsShown,
      onToggleComments,
      onToggleOutline,
      outlineToggle,
    ],
  );

  return (
    <FormattingBar
      {...formattingBarProps}
      readOnly={readOnly}
      priorityExtra={priorityExtra}
      inlineExtra={inlineExtra}
      panelToggles={panelToggles}
    >
      {children}
    </FormattingBar>
  );
}
