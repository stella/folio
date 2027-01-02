/** Host props a parity spec changes while the document stays open. */
export type PlaygroundHostProps = {
  setToolbarPlacement: (placement: "row" | "overlay") => void;
  setReadOnly: (readOnly: boolean) => void;
};

declare global {
  // Both playgrounds install it; a spec drives either adapter through it.
  // oxlint-disable-next-line no-var -- a global declaration must be a var
  var __folioHostProps: PlaygroundHostProps | undefined;
}
