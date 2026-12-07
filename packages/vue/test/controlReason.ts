import { panic } from "better-result";

/**
 * What a gated control says about why it cannot act, for component tests:
 * its accessible description and the hint it renders right after itself.
 */

/** The text of the elements `aria-describedby` names. */
export const accessibleDescription = (control: HTMLElement): string =>
  (control.getAttribute("aria-describedby") ?? "")
    .split(" ")
    .filter((id) => id !== "")
    .map(
      (id) =>
        control.ownerDocument.getElementById(id)?.textContent?.trim() ?? "",
    )
    .join(" ");

/** The hint a gated control renders right after itself. */
export const reasonHint = (control: HTMLElement): HTMLElement => {
  const hint = control.nextElementSibling;
  return hint instanceof HTMLElement &&
    hint.classList.contains("folio-control-reason")
    ? hint
    : panic(`Expected a reason hint after ${control.outerHTML}`);
};
