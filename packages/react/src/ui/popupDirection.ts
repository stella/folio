import { createContext, useContext } from "react";

/** Reading direction of the control a popup belongs to. A popup is drawn at
 *  the end of the page's body, out of reach of a host's `dir` attribute. */
export type PopupDirection = "ltr" | "rtl";

const PopupDirectionContext = createContext<PopupDirection | undefined>(
  undefined,
);

export const PopupDirectionProvider = PopupDirectionContext.Provider;

/** The `dir` of a popup, or `undefined` to take the page's. */
export const usePopupDirection = (): PopupDirection | undefined =>
  useContext(PopupDirectionContext);
