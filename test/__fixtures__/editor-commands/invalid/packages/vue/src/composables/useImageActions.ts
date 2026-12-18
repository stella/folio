export function handleImageTransform() {
  const tr = view.state.tr.setNodeMarkup(position, undefined, {
    ...node.attrs,
    transform,
  });
  view.dispatch(tr);
}

export function handleImageAlt() {
  view.dispatch(view.state.tr.setNodeAttribute(position, "alt", alt));
}
