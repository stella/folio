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

const stage = (text: string, from = 3, initial = source) => {
  const session = createCanonicalSession({
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "00000001",
            content: [
              { type: "run", content: [{ type: "text", text: initial }] },
            ],
          },
        ],
      },
    },
  }).unwrap();
  const state = EditorState.create({ doc: session.projection.doc });
  const commit = session
    .prepareReplace(state, { from, to: from, text, semantic: "typing" })
    .unwrap();
  return { state, session, commit };
};

const page = (initial = source) => {
  const pages = document.createElement("div");
  const body = document.createElement("div");
  body.className = "layout-page-content";
  const box = document.createElement("div");
  box.className = "layout-paragraph";
  box.style.textAlign = "left";
  box.style.width = "400px";
  writePaintedRange(box, 0, initial.length + 2);
  const line = document.createElement("div");
  line.className = "layout-line";
  line.dataset["measuredWidth"] = "120";
  const run = document.createElement("span");
  run.className = "layout-run-text";
  run.style.fontSize = "14px";
  run.textContent = initial;
  writePaintedRange(run, 1, 1 + initial.length);
  pages.append(body);
  body.append(box);
  box.append(line);
  line.append(run);
  return { pages, box, run, line };
};

test.each([source, "§ 1 „Příliš“", "L’accord — été", "Łódź – Straße"])(
  "early paint agrees with the published caret at every run boundary in %s",
  (initial) => {
    const release = acquireHarnessDom();
    try {
      for (let offset = 0; offset <= initial.length; offset++) {
        const { pages, run } = page(initial);
        const before = pages.innerHTML;
        const node = run.firstChild;
        const published = publishCanonicalProjection(
          stage("W", 1 + offset, initial),
        ).unwrap();
        const clear = paintCommittedLine(pages, {
          transactions: published.transactions,
          newState: published.state,
          docChanged: true,
        });
        expect(clear).toBeDefined();
        const expected = initial.slice(0, offset) + "W" + initial.slice(offset);
        expect(run.firstChild).toBe(node);
        expect(run.textContent).toBe(expected);
        expect(published.state.doc.textContent).toBe(expected);
        expect(published.state.selection.empty).toBe(true);
        expect(published.state.selection.$head.parentOffset).toBe(offset + 1);
        clear?.();
        expect(pages.innerHTML).toBe(before);
      }
    } finally {
      release();
    }
  },
);

test.each(["Cafe\u0301", "abc אב", "日本語", "a👩‍⚖️b", "a\u200fb"])(
  "complex runs wait for normal painting in %s",
  (initial) => {
    const release = acquireHarnessDom();
    try {
      const published = publishCanonicalProjection(
        stage("x", 1, initial),
      ).unwrap();
      const { pages, run } = page(initial);
      expect(
        paintCommittedLine(pages, {
          transactions: published.transactions,
          newState: published.state,
          docChanged: true,
        }),
      ).toBeUndefined();
      expect(run.textContent).toBe(initial);
    } finally {
      release();
    }
  },
);

test("case expansion waits for the full painter", () => {
  const release = acquireHarnessDom();
  try {
    const initial = "Straße";
    const published = publishCanonicalProjection(
      stage("x", 5, initial),
    ).unwrap();
    const { pages, run } = page(initial);
    run.style.textTransform = "uppercase";
    expect(
      paintCommittedLine(pages, {
        transactions: published.transactions,
        newState: published.state,
        docChanged: true,
      }),
    ).toBeUndefined();
    expect(run.textContent).toBe(initial);
  } finally {
    release();
  }
});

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
    const resumed = {
      transactions: warm.transactions,
      newState: warm.state,
      docChanged: true,
    };
    expect(paintCommittedLine(pages, resumed)).toBeUndefined();
    expect(paintCommittedLine(pages, resumed, () => false)).toBeUndefined();
    expect(run.textContent).toBe("Plxain text");
    const restore = paintCommittedLine(pages, resumed, (text, offset) => {
      expect(run.firstChild).toBe(text);
      expect(text.data.slice(0, offset)).toBe("Plxy");
      return true;
    });
    expect(restore).toBeDefined();
    expect(run.textContent).toBe("Plxyain text");
    restore?.();
    expect(run.textContent).toBe("Plxain text");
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
