type HostItem = {
  id: string;
  requiresSelection?: boolean;
  allowInReadOnly?: boolean;
};

type MenuContext = {
  isOpen: boolean;
  hasSelection: boolean;
  readOnly: boolean;
  selectionRange: { from: number; to: number };
};

/** Only these entries may dispatch a host action in a read-only editor. */
export function visibleCustomContextMenuItems<T extends HostItem>(
  items: readonly T[] | undefined,
  { isOpen, hasSelection, readOnly, selectionRange }: MenuContext,
): T[] {
  if (!items || !isOpen) return [];
  if (!readOnly) {
    return items.filter((item) => !item.requiresSelection || hasSelection);
  }
  // A page may report a selection even when the editor has no usable range.
  if (!hasSelection || selectionRange.from >= selectionRange.to) return [];
  // The host receives only the id. Never authorize an ambiguous action.
  const seen = new Set<string>();
  const ambiguous = new Set<string>();
  for (const { id } of items) {
    if (seen.has(id)) ambiguous.add(id);
    seen.add(id);
  }
  return items.filter(
    (item) =>
      item.requiresSelection === true &&
      item.allowInReadOnly === true &&
      !ambiguous.has(item.id),
  );
}
