import { createContext, useContext } from "react";
import type { JSX, ReactNode } from "react";

import { DefaultButton } from "./defaults/button";
import { DefaultOutlineRail } from "./defaults/outline-rail";
import type {
  FolioButtonProps,
  FolioOutlineRailProps,
  FolioUIComponents,
} from "./folio-ui";

export const FolioUIOverridesContext = createContext<
  Partial<FolioUIComponents> | undefined
>(undefined);

/**
 * Lightweight provider that forwards consumer UI overrides without pulling in
 * the full `@base-ui/react` default primitive suite on startup.
 */
export function FolioUIOverridesProvider({
  components,
  children,
}: {
  components?: Partial<FolioUIComponents> | undefined;
  children: ReactNode;
}): JSX.Element {
  return (
    <FolioUIOverridesContext.Provider value={components}>
      {children}
    </FolioUIOverridesContext.Provider>
  );
}

/**
 * Lightweight button wrapper that honors `FolioUIOverridesProvider` without
 * pulling in `@base-ui/react` default primitives.
 */
export function FolioButton(props: FolioButtonProps): JSX.Element {
  const overrides = useContext(FolioUIOverridesContext);
  const Resolved = overrides?.Button ?? DefaultButton;
  return <Resolved {...props} />;
}

/**
 * Lightweight OutlineRail wrapper that honors `FolioUIOverridesProvider`
 * without pulling in `@base-ui/react` default primitives.
 */
export function FolioOutlineRail(
  props: FolioOutlineRailProps,
): JSX.Element | null {
  const overrides = useContext(FolioUIOverridesContext);
  const Resolved = overrides?.OutlineRail ?? DefaultOutlineRail;
  return <Resolved {...props} />;
}
