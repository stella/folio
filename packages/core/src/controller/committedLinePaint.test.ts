import { expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { writePaintedRange } from "../utils/paintedPositions";
import { clearCommittedLine, paintCommittedLine } from "./committedLinePaint";

const source = "Plain text";

const stage = (text: string) => {
  const session = createCanonicalSession({
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "00000001",
            content: [
              { type: "run", content: [{ type: "text", text: source }] },
            ],
          },
        ],
      },
    },
  }).unwrap();
  const state = EditorState.create({ doc: session.projection.doc });
  const commit = session
    .prepareReplace(state, { from: 3, to: 3, text, semantic: "typing" })
    .unwrap();
  return { state, session, commit };
};

const page = () => {
  const pages = document.createElement("div");
  const body = document.createElement("div");
  body.className = "layout-page-content";
  const box = document.createElement("div");
  box.className = "layout-paragraph";
  box.style.textAlign = "left";
  box.style.width = "400px";
  writePaintedRange(box, 0, source.length + 2);
  const line = document.createElement("div");
  line.className = "layout-line";
  line.dataset["measuredWidth"] = "120";
  const run = document.createElement("span");
  run.className = "layout-run-text";
  run.style.fontSize = "14px";
  run.textContent = source;
  writePaintedRange(run, 1, 1 + source.length);
  pages.append(body);
  body.append(box);
  box.append(line);
  line.append(run);
  return { pages, box, run, line };
};

test("a staged insertion paints only after publication and restores the measured run", () => {
  const release = acquireHarnessDom();
  try {
    const input = stage("x");
    const { pages, run, line } = page();
    const before = pages.innerHTML;
    const node = run.firstChild;
    const staged = {
      transactions: [input.commit.transaction],
      newState: input.state.apply(input.commit.transaction),
      docChanged: true,
    };
    expect(paintCommittedLine(pages, staged)).toBeUndefined();
    const published = publishCanonicalProjection(input).unwrap();
    const clear = paintCommittedLine(pages, {
      transactions: published.transactions,
      newState: published.state,
      docChanged: true,
    });
    expect(clear).toBeDefined();
    expect(line.lastElementChild?.textContent).toBe("Plxain text");
    expect(run.firstChild).toBe(node);
    clearCommittedLine(pages);
    expect(pages.innerHTML).toBe(before);
    const later = paintCommittedLine(pages, {
      transactions: published.transactions,
      newState: published.state,
      docChanged: true,
    });
    clear?.();
    expect(run.textContent).toBe("Plxain text");
    later?.();
    expect(pages.innerHTML).toBe(before);

    // A warm edit keeps line and selection on the same layout frame.
    run.textContent = published.state.doc.textContent;
    writePaintedRange(run, 1, 1 + run.textContent.length);
    const commit = input.session
      .prepareReplace(published.state, {
        from: 4,
        to: 4,
        text: "y",
        semantic: "typing",
      })
      .unwrap();
    const warm = publishCanonicalProjection({
      state: published.state,
      session: input.session,
      commit,
    }).unwrap();
    expect(
      paintCommittedLine(pages, {
        transactions: warm.transactions,
        newState: warm.state,
        docChanged: true,
      }),
    ).toBeUndefined();
  } finally {
    release();
  }
});

test("stale, wrapped, crowded and multi-character edits keep the normal paint", () => {
  const release = acquireHarnessDom();
  try {
    for (const text of ["x", "word", "字"]) {
      const published = publishCanonicalProjection(stage(text)).unwrap();
      const update = {
        transactions: published.transactions,
        newState: published.state,
        docChanged: true,
      };
      const { pages, run, line } = page();
      if (text !== "x")
        expect(paintCommittedLine(pages, update)).toBeUndefined();
      line.dataset["measuredWidth"] = "398";
      expect(paintCommittedLine(pages, update)).toBeUndefined();
      line.dataset["measuredWidth"] = "120";
      run.textContent = "Stale";
      expect(paintCommittedLine(pages, update)).toBeUndefined();
      run.textContent = source;
      line.append(document.createElement("span"));
      expect(paintCommittedLine(pages, update)).toBeUndefined();
      expect(run.textContent).toBe(source);
    }
  } finally {
    release();
  }
});

test("line constraints keep paragraph width out of the early paint decision", () => {
  const release = acquireHarnessDom();
  try {
    const published = publishCanonicalProjection(stage("x")).unwrap();
    const update = {
      transactions: published.transactions,
      newState: published.state,
      docChanged: true,
    };
    for (const [target, property] of [
      ["box", "paddingLeft"],
      ["box", "paddingRight"],
      ["line", "paddingLeft"],
      ["line", "paddingRight"],
      ["line", "marginLeft"],
      ["line", "marginRight"],
      ["line", "marginTop"],
      ["line", "width"],
    ] as const) {
      const fixture = page();
      fixture[target].style[property] = "120px";
      expect(paintCommittedLine(fixture.pages, update)).toBeUndefined();
      expect(fixture.run.textContent).toBe(source);
      fixture[target].style[property] = "";
      const clear = paintCommittedLine(fixture.pages, update);
      expect(clear).toBeDefined();
      clear?.();
    }
  } finally {
    release();
  }
});
