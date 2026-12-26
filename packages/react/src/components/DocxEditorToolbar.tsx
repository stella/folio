import { useCallback, useMemo } from "react";
import type { MouseEvent } from "react";

import { useFormatter, useTranslations } from "use-intl";

import type { ToolbarReadOnly } from "@stll/folio-core/managers/EditorModeManager";

import { type DEFAULT_COMPONENTS, useFolioUI } from "../ui/folio-ui";
import type { EditorState } from "./DocxEditor.props";
import { EditorBar, type ExtraToolbarTools } from "./EditorBar";
import {
  CheckIcon,
  ChevronLeftIcon,
  ChevronRightIcon,
  EyeIcon,
  FileDiffIcon,
  ListTreeIcon,
  MessageSquareTextIcon,
  StickyNoteIcon,
  XIcon,
} from "./editorIcons";
import type { FormattingBarProps } from "./FormattingBar";
import type { DisplayMode } from "./hooks/useEditorMode";
import { useReadOnlyGate } from "./toolbarReadOnly";

/** The outline's button: absent unless the outline opens as a drawer. */
export type OutlineToggleState = "absent" | "closed" | "open";

const ICON_SIZE = 16;
/** Counts above this read as "99+". */
const MAX_BADGE_COUNT = 99;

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

type ReviewToolsOptions = {
  showReviewControls: boolean;
  readOnly: ToolbarReadOnly | null;
  displayMode: DisplayMode;
  displayModeItems: readonly { value: DisplayMode; label: string }[];
  handleDisplayModeChange: (value: string | null) => void;
  commentsCount: number;
  showCommentsSidebar: boolean;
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
};

/** The tools for reading and reviewing a document, beside the ones that
 *  change it. */
const useReviewTools = ({
  showReviewControls,
  readOnly,
  displayMode,
  displayModeItems,
  handleDisplayModeChange,
  commentsCount,
  showCommentsSidebar,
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
}: ReviewToolsOptions): ExtraToolbarTools => {
  const t = useTranslations("folio");
  const format = useFormatter();
  const readOnlyGate = useReadOnlyGate(readOnly);
  const {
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

  const commentsLabel = t("comments.visibility");
  const commentBadge =
    commentCount > MAX_BADGE_COUNT
      ? `${format.number(MAX_BADGE_COUNT)}+`
      : format.number(commentCount);
  const heldByLock = t("trackedChanges.heldByLock");
  const elsewhere = isInMainText ? undefined : t("trackedChanges.mainTextOnly");
  return {
    changes: {
      label: activeTrackedChange
        ? format.list(
            [
              activeTrackedChange.author,
              ...(activeTrackedChange.date
                ? [new Date(activeTrackedChange.date).toLocaleDateString()]
                : []),
              activeTrackedChange.type === "insertion"
                ? t("inserted")
                : t("deleted"),
            ],
            { type: "unit" },
          )
        : t("changesGroup"),
      icon: <FileDiffIcon size={ICON_SIZE} />,
      content: {
        type: "actions",
        actions: [
          {
            label: t("previousChange"),
            icon: (
              <ChevronLeftIcon className="rtl:rotate-180" size={ICON_SIZE} />
            ),
            onSelect: handlePreviousChange,
            disabledReason: elsewhere,
            readOnlyGate,
            after: "stay",
          },
          {
            label: t("nextChange"),
            icon: (
              <ChevronRightIcon className="rtl:rotate-180" size={ICON_SIZE} />
            ),
            onSelect: handleNextChange,
            disabledReason: elsewhere,
            readOnlyGate,
            after: "stay",
          },
          {
            label: t("acceptChange"),
            icon: <CheckIcon size={ICON_SIZE} />,
            onSelect: handleAcceptActiveChange,
            disabled: isInMainText && !activeTrackedChange,
            disabledReason:
              elsewhere ??
              (activeTrackedChange?.heldByLock.accept ? heldByLock : undefined),
            readOnlyGate,
            testId: "toolbar-accept-change",
            after: "stay",
          },
          {
            label: t("rejectChange"),
            icon: <XIcon size={ICON_SIZE} />,
            onSelect: handleRejectActiveChange,
            disabled: isInMainText && !activeTrackedChange,
            disabledReason:
              elsewhere ??
              (activeTrackedChange?.heldByLock.reject ? heldByLock : undefined),
            readOnlyGate,
            testId: "toolbar-reject-change",
            after: "stay",
          },
        ],
      },
    },
    ...(showReviewControls && {
      markup: {
        label: t("markupView.label"),
        icon: <EyeIcon size={ICON_SIZE} />,
        content: {
          type: "control",
          isFlexible: true,
          control: (
            <StSelect
              value={displayMode}
              onValueChange={handleDisplayModeChange}
              items={displayModeItems}
            >
              <StSelectTrigger
                aria-label={t("markupView.label")}
                size="sm"
                className="folio-toolbar-picker h-8 min-h-0 w-[132px] min-w-0 shrink-0 border-transparent bg-transparent text-sm text-[var(--doc-text)] shadow-none hover:bg-[var(--doc-primary-light)] data-[pressed]:bg-[var(--doc-primary-light)]"
              >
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
          ),
        },
      },
    }),
    ...(outlineToggle !== "absent" && {
      outline: {
        label: t("editor.showDocumentOutline"),
        icon: <ListTreeIcon size={ICON_SIZE} />,
        content: {
          type: "actions",
          actions: [
            {
              label: t("editor.showDocumentOutline"),
              icon: <ListTreeIcon size={ICON_SIZE} />,
              onSelect: onToggleOutline,
              active: outlineToggle === "open",
              testId: "toolbar-outline-toggle",
              after: "elsewhere",
            },
          ],
        },
      },
    }),
    comments: {
      label: commentsLabel,
      icon: <MessageSquareTextIcon size={ICON_SIZE} />,
      content: {
        type: "actions",
        actions: [
          {
            label: commentsLabel,
            ariaLabel:
              commentCount > 0
                ? `${commentsLabel} ${commentBadge}`
                : commentsLabel,
            icon: <MessageSquareTextIcon size={ICON_SIZE} />,
            onSelect: onToggleComments,
            active: commentsShown,
            testId: "toolbar-comments-toggle",
            badge:
              commentCount > 0 ? (
                <span
                  className="min-w-4 rounded-full bg-[var(--doc-primary)] px-1 text-center text-[10px] leading-4 font-semibold text-[var(--primary-foreground,var(--doc-page))] tabular-nums"
                  data-testid="toolbar-comments-count"
                >
                  {commentBadge}
                </span>
              ) : undefined,
            after: "elsewhere",
          },
        ],
      },
    },
    // Without comments there is nobody to show or hide.
    ...(commentsCount > 0 && {
      commentAuthors: {
        label: t("comments.authors"),
        icon: <StickyNoteIcon size={ICON_SIZE} />,
        content: {
          type: "control",
          control: (
            <Menu>
              <MenuTrigger
                type="button"
                aria-label={t("comments.authors")}
                onMouseDown={preventMouseDownDefault}
                className="flex h-8 min-w-0 items-center gap-1.5 rounded-md px-2 text-sm text-[var(--doc-text)] transition-colors duration-100 hover:bg-[var(--doc-primary-light)]"
              >
                <span className="max-w-24 truncate">
                  {commentVisibilityLabel}
                </span>
              </MenuTrigger>
              <MenuPopup align="start" className="min-w-52">
                <MenuGroup>
                  <MenuGroupLabel>{t("comments.authors")}</MenuGroupLabel>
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
          ),
        },
      },
    }),
  };
};

export type DocxEditorToolbarProps = Omit<
  FormattingBarProps,
  "trackingMode" | "readOnly"
> &
  ReviewToolsOptions & {
    hasTrackedChanges: boolean;
    trackChangesOn: boolean;
    /** Null where the mode is the host's alone: the bar only names it. */
    toggleTrackChanges: (() => void) | null;
  };

export function DocxEditorToolbar(props: DocxEditorToolbarProps) {
  const {
    hasTrackedChanges,
    showReviewControls,
    readOnly,
    trackChangesOn,
    toggleTrackChanges,
    children,
    ...formattingBarProps
  } = props;
  const extraTools = useReviewTools(props);

  // The switch stands only where a press changes something.
  const trackingMode = useMemo(
    () =>
      showReviewControls && readOnly === null
        ? {
            isSuggesting: trackChangesOn,
            onSuggestingChange:
              toggleTrackChanges === null
                ? null
                : (isSuggesting: boolean) => {
                    if (isSuggesting !== trackChangesOn) toggleTrackChanges();
                  },
          }
        : undefined,
    [readOnly, showReviewControls, toggleTrackChanges, trackChangesOn],
  );

  return (
    <EditorBar
      {...formattingBarProps}
      extraTools={extraTools}
      hasTrackedChanges={hasTrackedChanges}
      readOnly={readOnly}
      trackingMode={trackingMode}
    >
      {children}
    </EditorBar>
  );
}
