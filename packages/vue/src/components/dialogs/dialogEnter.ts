/**
 * Elements whose Enter is their own: a button, link or activatable role runs
 * its native activation (a click), and a multi-line field inserts a newline.
 */
const OWNS_ENTER = [
  "button",
  "a[href]",
  "textarea",
  "[contenteditable]:not([contenteditable='false'])",
  'input[type="button"]',
  'input[type="submit"]',
  'input[type="reset"]',
  'input[type="image"]',
  '[role="button"]',
  '[role="link"]',
  '[role="menuitem"]',
  '[role="option"]',
  '[role="tab"]',
].join(", ");

/**
 * Submits a dialog on Enter, as a default button does, unless the focused
 * element owns Enter: Enter on Cancel or on a choice in the dialog must not
 * submit. Bound to the dialog root, so it sees Enter from every descendant.
 */
export const submitOnEnter = (event: KeyboardEvent, submit: () => void) => {
  if (event.key !== "Enter" || event.defaultPrevented || event.isComposing)
    return;
  const { target } = event;
  if (target instanceof Element && target.closest(OWNS_ENTER) !== null) return;
  event.preventDefault();
  submit();
};
