import { EditorState } from "prosemirror-state";

import { LayoutSelectionGate } from "../paged-layout/LayoutSelectionGate";
import { templatePreviewValuesKey } from "../prosemirror/plugins/templatePreviewValues";
import { runLayoutPipelineWithPainter } from "./layoutPipelineExecution";
import { createLayoutSession } from "./layoutSession";

const MAX_PREFIX_PARAGRAPHS = 128;
const MAX_PREFIX_SIZE = 16384;

// Stop at a forced boundary. Tables, inline objects, fields, revisions and
// section transitions need context the clipped document does not have.
export function openingPrefix(doc: EditorState["doc"]) {
  let end = 0;
  for (let i = 0; i < Math.min(doc.childCount, MAX_PREFIX_PARAGRAPHS); i++) {
    const paragraph = doc.child(i);
    if (paragraph.type.name !== "paragraph") return null;
    if (i > 0 && paragraph.attrs["pageBreakBefore"] === true)
      return doc.copy(doc.content.cut(0, end));
    end += paragraph.nodeSize;
    if (
      end > MAX_PREFIX_SIZE ||
      paragraph.attrs["keepNext"] === true ||
      paragraph.attrs["_sectionProperties"] != null ||
      paragraph.attrs["numPr"] != null
    )
      return null;
    for (const child of paragraph.content.content) {
      if (
        !child.isText ||
        child.marks.some(
          (mark) =>
            mark.type.name !== "fontSize" && mark.type.name !== "fontFamily",
        )
      )
        return null;
    }
  }
  return null;
}

export function paintOpening(
  run: (compute: typeof runLayoutPipelineWithPainter) => void,
) {
  const target = document.createElement("div");
  const paint = { ready: false, waiting: false };
  run((deps, state) => {
    const pkg = deps.document?.package;
    const template = templatePreviewValuesKey.getState(state);
    if (
      !pkg ||
      deps.layout ||
      !deps.painter ||
      deps.displayListPagePainter ||
      deps.columns ||
      (pkg.headers?.size ?? 0) > 0 ||
      (pkg.footers?.size ?? 0) > 0 ||
      (pkg.document.sections?.length ?? 0) > 1 ||
      (template?.entries.length ?? 0) > 0 ||
      (template?.hidden.length ?? 0) > 0
    )
      return {};
    const doc = openingPrefix(state.doc);
    if (!doc) return {};

    const session = createLayoutSession();
    if (deps.session.embeddedFontFamilyMap)
      session.embeddedFontFamilyMap = deps.session.embeddedFontFamilyMap;
    const result = runLayoutPipelineWithPainter(
      {
        ...deps,
        session,
        syncCoordinator: new LayoutSelectionGate(),
        pagesContainer: target,
        hyphenationReadiness: {
          track(missing) {
            paint.waiting = missing.size > 0;
          },
          cancel() {},
        },
      },
      EditorState.create({ doc }),
    );
    paint.ready =
      !paint.waiting &&
      result.layout?.pages.length === 1 &&
      target.childElementCount === 1;
    return {};
  });
  if (!paint.ready) return null;
  target.inert = true;
  target.style.pointerEvents = "none";
  target.style.userSelect = "none";
  target.setAttribute("aria-hidden", "true");
  return target;
}
