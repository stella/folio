/** A host decides which list paragraphs are actionable and supplies localized labels. */
export type ListMarkerAction = {
  label: string;
  pressed?: boolean;
  activate: (paraId: string) => void;
};

const selector = ".layout-list-marker";

/**
 * Bind to the painted root for one story. Rebind when the host changes its
 * action policy. Markers without a stable paragraph identity stay inert.
 * Supply a visible controls container for visual-only, aria-hidden pages.
 */
export function bindListMarkerActions(
  root: HTMLElement,
  resolve: (paraId: string) => ListMarkerAction | undefined,
  controls?: HTMLElement,
): () => void {
  const view = root.ownerDocument.defaultView;
  if (!view) return () => {};
  const active = new Map<Element, () => void>();
  function bind(marker: Element) {
    if (active.has(marker)) return;
    const owner = marker.closest("[data-para-id]");
    const id = owner?.getAttribute("data-para-id");
    if (!id || !owner || !root.contains(owner)) return;
    const action = resolve(id);
    if (!action) return;
    const hidden = marker.closest('[aria-hidden="true"]');
    if (hidden && (!controls || controls.closest('[aria-hidden="true"]')))
      return;
    const button = hidden
      ? root.ownerDocument.createElement("button")
      : undefined;
    if (button) {
      button.type = "button";
      controls?.append(button);
    } else {
      marker.setAttribute("role", "button");
      marker.setAttribute("tabindex", "0");
    }
    const control = button ?? marker;
    const update = (next: ListMarkerAction) => {
      if (button) button.textContent = next.label;
      control.setAttribute("aria-label", next.label);
      if (next.pressed === undefined) control.removeAttribute("aria-pressed");
      else control.setAttribute("aria-pressed", String(next.pressed));
    };
    update(action);
    const stop = (event: Event) => {
      event.preventDefault();
      event.stopPropagation();
    };
    const activate = (event: Event) => {
      if ("key" in event && event.key !== "Enter" && event.key !== " ") return;
      stop(event);
      if (
        ("repeat" in event && event.repeat === true) ||
        !root.contains(marker) ||
        owner.getAttribute("data-para-id") !== id
      )
        return;
      resolve(id)?.activate(id);
      const next = resolve(id);
      if (next) update(next);
      else active.get(marker)?.();
    };
    marker.addEventListener("mousedown", stop);
    marker.addEventListener("click", activate);
    if (button) button.addEventListener("click", activate);
    else marker.addEventListener("keydown", activate);
    active.set(marker, () => {
      marker.removeEventListener("mousedown", stop);
      marker.removeEventListener("click", activate);
      if (button) {
        button.removeEventListener("click", activate);
        button.remove();
        active.delete(marker);
        return;
      }
      marker.removeEventListener("keydown", activate);
      for (const name of ["role", "tabindex", "aria-label", "aria-pressed"])
        marker.removeAttribute(name);
      active.delete(marker);
    });
  }
  const observer = new view.MutationObserver((records) => {
    for (const record of records) {
      if (
        record.type === "attributes" &&
        record.target instanceof view.Element
      ) {
        for (const marker of record.target.querySelectorAll(selector)) {
          active.get(marker)?.();
          bind(marker);
        }
      }
      for (const node of record.removedNodes) {
        if (!(node instanceof view.Element)) continue;
        active.get(node)?.();
        for (const marker of node.querySelectorAll(selector))
          active.get(marker)?.();
      }
      for (const node of record.addedNodes) {
        if (!(node instanceof view.Element) || !root.contains(node)) continue;
        if (node.matches(selector)) bind(node);
        for (const marker of node.querySelectorAll(selector)) bind(marker);
      }
    }
  });
  for (const marker of root.querySelectorAll(selector)) bind(marker);
  observer.observe(root, {
    childList: true,
    subtree: true,
    attributeFilter: ["data-para-id"],
  });
  return () => {
    observer.disconnect();
    for (const remove of active.values()) remove();
  };
}
