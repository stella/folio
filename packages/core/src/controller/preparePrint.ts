/**
 * A print in another view than the one on screen.
 *
 * The layout pipeline lays the document out a second time with a memory of its
 * own, into pages that exist only until they are copied into the print frame.
 * The editor's pages, selection, scroll position and document stay untouched.
 */

import type { EditorState } from "prosemirror-state";

import type { Layout } from "../layout-engine/types";
import {
  capturePrintPages,
  openPrintFrame,
  type PrintFrame,
  type PrintOutcome,
} from "../layout-painter/printPages";
import { releasePages } from "../layout-painter/renderPage";
import type { DisplayMode } from "../managers/EditorModeManager";
import { LayoutSelectionGate } from "../paged-layout/LayoutSelectionGate";
import type { ReadonlyDocument } from "../types/documentModel";
import {
  readFontSetSignature,
  waitForInitialLayoutFonts,
} from "./fontReadiness";
import { runLayoutPipelineWithPainter } from "./layoutPipelineExecution";
import { createLayoutSession } from "./layoutSession";

export type PrintChoice = {
  view: DisplayMode;
  /** Whether the passages with comments stand out, as on screen. */
  comments: boolean;
};

export type PreparedPrint = {
  /**
   * Opens the browser's print, at once unless the document changed since. One not
   * seen to open can be tried again. Pressing again while it works prints once.
   */
  print: () => Promise<PrintOutcome>;
  /** Call when the print is no longer wanted. */
  dispose: () => void;
};

/** The editor's `preparePrint`; null when the pages could not be made ready. */
export type PreparePrint = (
  choice: PrintChoice,
) => Promise<PreparedPrint | null>;

type RunLayout = (compute: typeof runLayoutPipelineWithPainter) => void;

/** What the host lays out now: another layout or text makes a print stale. */
type PrintSource = {
  document: ReadonlyDocument | null;
  layout: Layout | null;
  state: EditorState;
  /** Lay the same document out into `pages`, with a memory of its own. */
  layOut: (pages: HTMLDivElement, choice: PrintChoice) => Layout | undefined;
};

const readSource = (run: RunLayout): PrintSource | null => {
  const read: { source: PrintSource | null } = { source: null };
  run((deps, state) => {
    const layOut: PrintSource["layOut"] = (pages, { view, comments }) => {
      const session = createLayoutSession();
      if (deps.session.embeddedFontFamilyMap)
        session.embeddedFontFamilyMap = deps.session.embeddedFontFamilyMap;
      // A hyphenation dictionary missing here stays the editor's to follow up:
      // once loaded it lays out anew, which makes this print stale.
      return runLayoutPipelineWithPainter(
        {
          ...deps,
          session,
          syncCoordinator: new LayoutSelectionGate(),
          pagesContainer: pages,
          markupView: view,
          showCommentHighlights: comments,
        },
        state,
      ).layout;
    };
    read.source = {
      document: deps.document,
      layout: deps.layout,
      state,
      layOut,
    };
    return {};
  });
  return read.source;
};

const layOutForPrint = async (source: PrintSource, choice: PrintChoice) => {
  // In the document only to be measured: never seen, read aloud or reached.
  const holder = document.createElement("div");
  holder.inert = true;
  holder.setAttribute("aria-hidden", "true");
  holder.style.cssText = "position:fixed;top:0;left:0;visibility:hidden";
  const pages = document.createElement("div");
  pages.className = "paged-editor__pages";
  holder.append(pages);
  document.body.append(holder);
  try {
    const layout = source.layOut(pages, choice);
    const measuredFontSet = readFontSetSignature();
    const snapshot = layout && (await capturePrintPages(pages, layout.pages));
    holder.remove();
    const frame = snapshot && (await openPrintFrame(snapshot));
    return frame ? { frame, measuredFontSet } : null;
  } finally {
    holder.remove();
    // Only now: the frame loads pictures these pages own.
    releasePages(pages);
  }
};

type BuiltPrint = { frame: PrintFrame; source: PrintSource };

const build = async (
  choice: PrintChoice,
  run: RunLayout,
): Promise<BuiltPrint | null> => {
  const opened = readSource(run);
  if (!opened?.layout) return null;
  await waitForInitialLayoutFonts(opened.document, opened.state.doc);
  const layOut = async () => {
    const source = readSource(run);
    const laidOut = source && (await layOutForPrint(source, choice));
    return laidOut && { ...laidOut, source };
  };
  const first = await layOut();
  if (!first || first.measuredFontSet === readFontSetSignature()) return first;
  // The frame waited for a face these lines were broken without.
  first.frame.close();
  return layOut();
};

export const preparePrint = async (
  choice: PrintChoice,
  run: RunLayout,
): Promise<PreparedPrint | null> => {
  let built = await build(choice, run);
  if (!built) return null;
  let isDisposed = false;
  let printing: Promise<PrintOutcome> | undefined;
  const printNow = async (): Promise<PrintOutcome> => {
    const now = readSource(run);
    if (
      !built?.frame.isOpen() ||
      built.source.layout !== now?.layout ||
      built.source.state.doc !== now.state.doc
    ) {
      built?.frame.close();
      built = await build(choice, run);
      if (isDisposed) built?.frame.close();
    }
    return !isDisposed && built ? built.frame.print() : "not-seen-to-open";
  };
  return {
    print: () => {
      if (isDisposed) return Promise.resolve("not-seen-to-open");
      printing ??= printNow().finally(() => {
        printing = undefined;
      });
      return printing;
    },
    dispose: () => {
      isDisposed = true;
      built?.frame.close();
    },
  };
};
