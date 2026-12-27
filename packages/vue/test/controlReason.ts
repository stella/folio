import { panic } from "better-result";

/**
 * What a gated control says about why it cannot act, for component tests:
 * its accessible description and the hint that shows it.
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

/** Moves the focus to `control` the way the keyboard does. */
export const tabTo = (control: HTMLElement): void => {
  control.ownerDocument.dispatchEvent(
    new KeyboardEvent("keydown", { key: "Tab", bubbles: true }),
  );
  control.focus();
};

/** The hint whose reason describes `control`, wherever it is teleported. */
export const reasonHint = (control: HTMLElement): HTMLElement => {
  const hint = (control.getAttribute("aria-describedby") ?? "")
    .split(" ")
    .map((id) =>
      control.ownerDocument
        .getElementById(id)
        ?.closest(".folio-control-reason"),
    )
    .find((element) => element instanceof HTMLElement);
  return hint instanceof HTMLElement
    ? hint
    : panic(`Expected a reason hint for ${control.outerHTML}`);
};
