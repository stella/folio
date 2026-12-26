/**
 * Font Size Picker — uses Stella's Select component.
 * Values are points; internally the editor stores half-points (OOXML w:sz).
 */

import { type JSX, useCallback, useMemo } from "react";

import { useFolioUI } from "../../ui/folio-ui";
import { ReadOnlyPicker } from "../toolbarPrimitives";
import type { ReadOnlyGate } from "../toolbarReadOnly";

// ============================================================================
// TYPES
// ============================================================================

export type FontSizePickerProps = {
  /** Current size in points. */
  value?: number | undefined;
  /** Called with the new size in points. */
  onChange?: ((sizePt: number) => void) | undefined;
  /** Override the default size list. Values in points. */
  sizes?: number[] | undefined;
  readOnlyGate?: ReadOnlyGate | null | undefined;
  /**
   * Text shown only while no size is selected. Keep this short (or empty):
   * the trigger is narrow and a long localized word truncates to a
   * near-illegible ellipsis. Prefer `ariaLabel` for the descriptive name.
   */
  placeholder?: string | undefined;
  /** Accessible name for the trigger (does not affect the visible label). */
  ariaLabel: string;
  width?: number | string | undefined;
};

// Word's standard size ladder, in points.
const DEFAULT_SIZES = [
  8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72,
] as const;

const NUMERIC_FORMATTER = new Intl.NumberFormat("en-US", {
  maximumFractionDigits: 1,
  useGrouping: false,
});

function formatSize(pt: number): string {
  return NUMERIC_FORMATTER.format(pt);
}

export function FontSizePicker({
  value,
  onChange,
  sizes,
  readOnlyGate,
  placeholder = "",
  ariaLabel,
  width = 56,
}: FontSizePickerProps): JSX.Element {
  const {
    Root: Select,
    Trigger: SelectTrigger,
    Value: SelectValue,
    Popup: SelectPopup,
    Item: SelectItem,
  } = useFolioUI().Select;
  const sizeOptions = sizes ?? Array.from(DEFAULT_SIZES);
  const selectedLabel = value === undefined ? undefined : formatSize(value);
  const handleValueChange = useCallback(
    (label: string | null) => {
      if (typeof label !== "string") {
        return;
      }
      const parsed = Number.parseFloat(label);
      if (!Number.isFinite(parsed) || parsed <= 0) {
        return;
      }
      onChange?.(parsed);
    },
    [onChange],
  );
  const triggerStyle = useMemo(
    () => ({
      width: typeof width === "number" ? `${width}px` : width,
      height: 28,
    }),
    [width],
  );

  if (readOnlyGate) {
    return (
      <ReadOnlyPicker
        gate={readOnlyGate}
        ariaLabel={ariaLabel}
        width={triggerStyle.width}
        className="px-0 tabular-nums [&_svg]:hidden"
      >
        {selectedLabel ?? placeholder}
      </ReadOnlyPicker>
    );
  }

  return (
    <Select // `null` is "none chosen"; `undefined` would leave the first value for good.
      value={selectedLabel ?? null}
      onValueChange={handleValueChange}
    >
      <SelectTrigger
        aria-label={ariaLabel}
        size="sm"
        className="folio-font-size-picker min-h-0 min-w-0 justify-center border-transparent px-0 text-center bg-transparent text-sm text-[var(--doc-text)] tabular-nums shadow-none hover:bg-[var(--doc-primary-light)] data-[pressed]:bg-[var(--doc-primary-light)] [&_svg]:hidden"
        style={triggerStyle}
      >
        <SelectValue placeholder={placeholder} />
      </SelectTrigger>
      <SelectPopup>
        {sizeOptions.map((size) => {
          const label = formatSize(size);
          return (
            <SelectItem key={label} value={label}>
              {label}
            </SelectItem>
          );
        })}
      </SelectPopup>
    </Select>
  );
}
