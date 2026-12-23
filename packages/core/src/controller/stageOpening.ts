import type { FirstPaintStage } from "./afterFirstPaint";
import type { runLayoutPipelineWithPainter } from "./layoutPipelineExecution";

const PREVIEW_TIMEOUT_MS = 100;

// Keep the optional painter out of the default editor entry. The host mounts
// this separate inert element outside the editor's page and overlay trees.
export function stageOpening(options: {
  show: (preview: HTMLDivElement) => void;
  run: (compute: typeof runLayoutPipelineWithPainter) => void;
  finish: (stage: FirstPaintStage) => void;
  error: (error: Error) => void;
}) {
  let done = false;
  let preview: HTMLDivElement | null = null;
  let frame = 0;
  let timeout = 0;
  const clear = () => {
    done = true;
    preview?.remove();
    preview = null;
    window.cancelAnimationFrame(frame);
    window.clearTimeout(timeout);
  };
  const finish = (stage: FirstPaintStage) => {
    if (done) return;
    clear();
    options.finish(stage);
  };
  const fail = (cause: unknown) => {
    if (done) return;
    finish("firstPaint");
    options.error(cause instanceof Error ? cause : new Error(String(cause)));
  };
  const loading = import("./openingPreview");
  // A slow chunk or throttled frame must never block the real editor.
  timeout = window.setTimeout(() => finish("firstPaint"), PREVIEW_TIMEOUT_MS);
  void loading
    .then(({ paintOpening }) => {
      if (done) return undefined;
      const node = paintOpening(options.run);
      if (!node) {
        finish("firstPaint");
        return undefined;
      }
      preview = node;
      options.show(node);
      if (!node.isConnected) {
        finish("firstPaint");
        return undefined;
      }
      frame = window.requestAnimationFrame(() => {
        frame = window.requestAnimationFrame(() => finish("previewPainted"));
      });
      return undefined;
    })
    .catch(fail);
  return clear;
}
