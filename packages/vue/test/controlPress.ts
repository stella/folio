/**
 * How a user presses a control, for component tests. Vue loads on first use,
 * after the test has installed its DOM.
 */
const settle = async (): Promise<void> => {
  const { nextTick } = await import("vue");
  await nextTick();
};

const pointer = (type: string) =>
  new PointerEvent(type, { bubbles: true, button: 0, pointerType: "mouse" });

export const mouse = (type: string, detail = 1): MouseEvent =>
  new MouseEvent(type, { bubbles: true, cancelable: true, button: 0, detail });

/** A primary-button pointer press and release over `control`. */
export const pointerPress = async (control: HTMLElement): Promise<void> => {
  control.dispatchEvent(pointer("pointerdown"));
  control.dispatchEvent(mouse("mousedown"));
  control.dispatchEvent(pointer("pointerup"));
  control.dispatchEvent(mouse("mouseup"));
  control.dispatchEvent(mouse("click"));
  await settle();
};

/**
 * Enter or Space on a focused native button: a click without a pointer
 * (`detail` 0) and no mousedown. Assistive technology's click is the same.
 */
export const keyboardPress = async (control: HTMLElement): Promise<void> => {
  control.focus();
  await settle();
  control.dispatchEvent(mouse("click", 0));
  await settle();
};
