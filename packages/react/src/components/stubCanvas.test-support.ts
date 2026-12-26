import { resetCanvasContext } from "@stll/folio-core/layout-engine/measure/measureContainer";

/**
 * HappyDOM has no canvas, and pages are not painted until their text is
 * measured: measure it with a fixed width per character. Returns the restore.
 */
export const stubCanvas = (): (() => void) => {
  const descriptor = Object.getOwnPropertyDescriptor(
    HTMLCanvasElement.prototype,
    "getContext",
  );
  Object.defineProperty(HTMLCanvasElement.prototype, "getContext", {
    configurable: true,
    value: () => ({
      font: "",
      measureText: (text: string) => ({
        width: text.length * 7,
        actualBoundingBoxAscent: 12,
        actualBoundingBoxDescent: 4,
        fontBoundingBoxAscent: 12,
        fontBoundingBoxDescent: 4,
      }),
    }),
  });
  resetCanvasContext();
  return () => {
    if (descriptor)
      Object.defineProperty(
        HTMLCanvasElement.prototype,
        "getContext",
        descriptor,
      );
    resetCanvasContext();
  };
};
