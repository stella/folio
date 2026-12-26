/**
 * How typing changes the document: directly, or as tracked changes. It stands
 * at the end of the bar at every width; without room for its words only its
 * icon shows.
 */

import { type JSX, type RefObject, useCallback, useMemo } from "react";

import { useTranslations } from "use-intl";

import { cn } from "../lib/utils";
import { useFolioUI } from "../ui/folio-ui";
import { PenLineIcon } from "./editorIcons";

const MODES = ["editing", "suggesting"] as const;
type TrackingMode = (typeof MODES)[number];

const MODE_NAMES = {
  editing: "editor.editing",
  suggesting: "trackingMode.suggesting",
} as const satisfies Record<TrackingMode, string>;

export type TrackingModeControl = {
  isSuggesting: boolean;
  onSuggestingChange: (isSuggesting: boolean) => void;
};

type TrackingModePickerProps = {
  control: TrackingModeControl;
  isLabelled: boolean;
  labelRef: RefObject<HTMLSpanElement | null>;
};

/** Keeps the words in the document, where assistive technology and the bar's
 *  measurement find them. */
const CLIPPED = { width: 0, overflow: "hidden" } as const;

export const TrackingModePicker = ({
  control: { isSuggesting, onSuggestingChange },
  isLabelled,
  labelRef,
}: TrackingModePickerProps): JSX.Element => {
  const t = useTranslations("folio");
  const { Root, Trigger, Popup, Item } = useFolioUI().Select;
  const mode: TrackingMode = isSuggesting ? "suggesting" : "editing";
  const items = useMemo(
    () => MODES.map((value) => ({ value, label: t(MODE_NAMES[value]) })),
    [t],
  );
  const handleValueChange = useCallback(
    (value: string | null) => {
      if (value !== null && value !== mode) {
        onSuggestingChange(value === "suggesting");
      }
    },
    [mode, onSuggestingChange],
  );
  return (
    <Root items={items} onValueChange={handleValueChange} value={mode}>
      <Trigger
        aria-label={`${t("trackingMode.label")}: ${t(MODE_NAMES[mode])}`}
        className={cn(
          "folio-tracking-mode h-8 min-h-0 w-auto min-w-0 shrink-0 rounded-md border-transparent px-2 text-sm shadow-none",
          isSuggesting
            ? "folio-suggesting-mode bg-[var(--doc-suggesting-surface)] text-[var(--doc-suggesting-text)]"
            : "bg-transparent text-[var(--doc-text)] hover:bg-[var(--doc-primary-light)]",
        )}
        size="sm"
      >
        <PenLineIcon className="shrink-0" size={16} />
        <span className="shrink-0" style={isLabelled ? undefined : CLIPPED}>
          {/* Both names take their room, so a switch moves nothing. */}
          <span className="inline-grid whitespace-nowrap" ref={labelRef}>
            {MODES.map((value) => (
              <span
                className={cn(
                  "col-start-1 row-start-1 text-start",
                  value !== mode && "invisible",
                )}
                key={value}
              >
                {t(MODE_NAMES[value])}
              </span>
            ))}
          </span>
        </span>
      </Trigger>
      <Popup>
        {items.map(({ label, value }) => (
          <Item key={value} value={value}>
            {label}
          </Item>
        ))}
      </Popup>
    </Root>
  );
};
