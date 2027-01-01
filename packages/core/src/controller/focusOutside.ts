// By node type: an editor in a frame has the classes of that frame.
const isDocument = (node: Node): node is Document =>
  node.nodeType === Node.DOCUMENT_NODE;
const isShadowRoot = (node: Node): node is ShadowRoot =>
  node.nodeType === Node.DOCUMENT_FRAGMENT_NODE && "host" in node;

/**
 * Whether an element outside `container` holds the focus, such as a search
 * field the host opened while it handled a key press. False while the focus
 * is inside the container or nowhere.
 */
export const isFocusOutside = (container: HTMLElement): boolean => {
  let inner: Element = container;
  for (;;) {
    const root = inner.getRootNode();
    if (isDocument(root)) {
      const active = root.activeElement;
      if (active === null || active === root.body) return false;
      return inner === container ? !inner.contains(active) : active !== inner;
    }
    if (!isShadowRoot(root)) return false;
    // A shadow root names only what is focused inside it.
    if (root.activeElement !== null) {
      return inner === container
        ? !inner.contains(root.activeElement)
        : root.activeElement !== inner;
    }
    inner = root.host;
  }
};

/**
 * Whether a host answered this press and took the focus to a place of its own.
 * A press the document itself answered leaves the focus in one of `roots`.
 */
export const isPressTakenByHost = (
  event: Pick<KeyboardEvent, "defaultPrevented">,
  roots: readonly (HTMLElement | null | undefined)[],
): boolean =>
  event.defaultPrevented &&
  roots.every((root) => !root || isFocusOutside(root));
