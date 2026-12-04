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

type ActivationKey = "Enter" | " ";

const key = (type: string, name: ActivationKey) =>
  new KeyboardEvent(type, {
    key: name,
    code: name === "Enter" ? "Enter" : "Space",
    bubbles: true,
    cancelable: true,
  });

/**
 * A key press on a focused native button, as a browser runs it: Enter clicks
 * on keydown, Space on keyup, unless a handler cancelled a key event. The
 * click has no pointer (`detail` 0) and follows no mousedown.
 */
export const keyboardPress = async (
  control: HTMLElement,
  name: ActivationKey = "Enter",
): Promise<void> => {
  control.focus();
  await settle();
  const down = key("keydown", name);
  control.dispatchEvent(down);
  if (name === "Enter" && !down.defaultPrevented) {
    control.dispatchEvent(mouse("click", 0));
  }
  const up = key("keyup", name);
  control.dispatchEvent(up);
  if (name === " " && !down.defaultPrevented && !up.defaultPrevented) {
    control.dispatchEvent(mouse("click", 0));
  }
  await settle();
};

/** Space on a focused native button; see {@link keyboardPress}. */
export const spacePress = (control: HTMLElement): Promise<void> =>
  keyboardPress(control, " ");
