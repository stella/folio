import { createContext, useContext } from "react";

import type { FolioSelect, FolioSelectRootProps } from "./folio-ui";

/** A host's select whose options are plain buttons: this DOM has no layout,
 *  which the default one needs to open. */
const PlainSelectContext =
  createContext<FolioSelectRootProps["onValueChange"]>(undefined);
export const PLAIN_SELECT: FolioSelect = {
  Root: ({ children, onValueChange }) => (
    <PlainSelectContext value={onValueChange}>{children}</PlainSelectContext>
  ),
  Trigger: ({ children, size: _size, ...props }) => (
    <button type="button" {...props}>
      {children}
    </button>
  ),
  Value: () => null,
  Popup: ({ children }) => children,
  Item: ({ children, value }) => {
    const onValueChange = useContext(PlainSelectContext);
    return (
      <button
        data-option={value}
        onClick={() => onValueChange?.(value)}
        type="button"
      >
        {children}
      </button>
    );
  },
};
