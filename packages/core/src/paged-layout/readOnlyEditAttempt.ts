type ReadOnlyEditKeyEvent = Pick<
  KeyboardEvent,
  "altKey" | "ctrlKey" | "key" | "metaKey"
>;

const MODIFIED_EDIT_KEYS = new Set(["b", "i", "u", "v", "x", "y", "z"]);
const PLAIN_EDIT_KEYS = new Set(["Backspace", "Delete", "Enter"]);

export const isReadOnlyEditKey = (event: ReadOnlyEditKeyEvent): boolean => {
  if (event.metaKey || event.ctrlKey) {
    return MODIFIED_EDIT_KEYS.has(event.key.toLowerCase());
  }

  if (event.altKey) {
    return false;
  }

  return event.key.length === 1 || PLAIN_EDIT_KEYS.has(event.key);
};

type RefusedKeyEvent = Pick<KeyboardEvent, "repeat" | "preventDefault">;

/**
 * Refuses a keydown on a read-only surface: cancels its default action and
 * reports one edit attempt per press. A held key auto-repeats; its repeats
 * are the same attempt, so they are cancelled without reporting. Every
 * read-only key path (editor surface, pages container, toolbar shortcuts,
 * gated controls) refuses through here.
 */
export const refuseReadOnlyKey = (
  event: RefusedKeyEvent,
  onEditAttempt: () => void,
): void => {
  event.preventDefault();
  if (!event.repeat) onEditAttempt();
};

/** Enter and Space activate a focused button. */
export const isButtonActivationKey = (
  event: Pick<KeyboardEvent, "key">,
): boolean => event.key === "Enter" || event.key === " ";
