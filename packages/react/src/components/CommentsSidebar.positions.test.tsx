import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act } from "react";
import { createRoot } from "react-dom/client";

import { afterAll, expect, spyOn, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import {
  commentAnchorSelector,
  writeCommentAnchorIds,
} from "@stll/folio-core/render-dom/commentAnchorAttributes";
import type { Comment } from "@stll/folio-core/types/content";

import { CommentsSidebar } from "./CommentsSidebar";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

// Existing panel geometry tests did not vary DOM and layout anchor coordinates.
const comment = {
  id: 1,
  author: "Reviewer",
  date: "2026-01-01T00:00:00Z",
  content: [],
} satisfies Comment;
const comments = [comment];

const ignoreCommentClick = () => {};

const setRect = (element: HTMLElement, top: number) => {
  element.getBoundingClientRect = () => new DOMRect(0, top, 800, 100);
};

/** A page laid out 1000 px high, painted at `scale`: the layout's places scale with it. */
const paintedPage = (scale: number): HTMLElement => {
  const page = document.createElement("div");
  page.className = "layout-page";
  page.style.height = "1000px";
  page.getBoundingClientRect = () =>
    new DOMRect(0, 100, 816 * scale, 1000 * scale);
  return page;
};

type RenderDrawerOptions = {
  scrollElement: HTMLDivElement;
  anchorPositions: Map<string, number>;
  activeCommentId?: number;
  surface?: "column" | "drawer";
  threadComments?: Comment[];
  /** Where the sidebar's offset parent starts on screen; the scroll content's top by default. */
  parentTop?: number;
};

const renderDrawer = async ({
  scrollElement,
  anchorPositions,
  activeCommentId,
  surface = "drawer",
  threadComments = comments,
  parentTop = scrollElement.getBoundingClientRect().top -
    scrollElement.scrollTop,
}: RenderDrawerOptions) => {
  scrollElement.setAttribute("data-folio-scroll", "");
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  let selectedCommentId = activeCommentId ?? null;
  let zoom = 1;
  // oxlint-disable-next-line react-perf/jsx-no-new-function-as-prop -- created once per mounted test root and reused across every render
  const activateComment = (commentId: number | null) => {
    selectedCommentId = commentId;
    render();
  };
  const render = () => {
    root.render(
      <IntlProvider
        locale="en"
        timeZone="UTC"
        messages={getFolioMessages("en")}
      >
        <CommentsSidebar
          comments={threadComments}
          scrollContainer={scrollElement}
          anchorPositions={anchorPositions}
          activeCommentId={selectedCommentId}
          onCommentClick={activateComment}
          surface={surface}
          zoom={zoom}
        />
      </IntlProvider>,
    );
  };
  await act(async () => render());
  // happy-dom places nothing: the sidebar stands at the top of its offset
  // parent, which starts at `parentTop`.
  const sidebar = host.querySelector<HTMLElement>(".docx-comments-sidebar");
  if (!sidebar) throw new TypeError("The sidebar is not rendered.");
  setRect(sidebar, parentTop);
  const zoomTo = async (next: number) => {
    zoom = next;
    await act(async () => render());
  };
  return { host, root, activateComment, zoomTo };
};

const measurePositions = async () => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 60));
  });
};

test("reactivating a thread after an outside click removes the reply preview clamp", async () => {
  const replyText =
    "Preview line one\nPreview line two\nSearch match beyond the preview";
  const reply = {
    id: 2,
    parentId: comment.id,
    author: "Reviewer",
    date: "2026-01-01T00:00:00Z",
    content: [
      {
        type: "paragraph",
        formatting: {},
        content: [
          {
            type: "run",
            formatting: {},
            content: [{ type: "text", text: replyText }],
          },
        ],
      },
    ],
  } satisfies Comment;
  const scrollElement = document.createElement("div");
  const pages = document.createElement("div");
  pages.className = "paged-editor__pages";
  scrollElement.append(pages);
  const { host, root, activateComment } = await renderDrawer({
    scrollElement,
    anchorPositions: new Map(),
    activeCommentId: comment.id,
    threadComments: [comment, reply],
  });
  try {
    const replyBody = Array.from(
      host.querySelectorAll<HTMLDivElement>("div"),
    ).find(
      (element) =>
        element.textContent === replyText &&
        element.style.lineHeight === "17px",
    );
    expect(replyBody).toBeDefined();
    expect(replyBody?.style.overflow).not.toBe("hidden");

    // Previous fixtures never collapsed an active thread outside the sidebar.
    await act(async () => pages.click());
    expect(replyBody?.style.overflow).toBe("hidden");

    await act(async () => activateComment(comment.id));
    expect(replyBody?.style.overflow).not.toBe("hidden");
    expect(
      host.querySelector(".docx-comment-card input[readonly]"),
    ).not.toBeNull();
  } finally {
    await act(async () => root.unmount());
    host.remove();
    scrollElement.remove();
  }
});

test("drawer expansion prefers the rendered comment anchor over layout positions", async () => {
  const scrollElement = document.createElement("div");
  Object.defineProperty(scrollElement, "clientHeight", {
    configurable: true,
    value: 300,
  });
  scrollElement.scrollTop = 300;
  setRect(scrollElement, 100);
  const pages = document.createElement("div");
  pages.className = "paged-editor__pages";
  const anchor = document.createElement("span");
  writeCommentAnchorIds(anchor, [comment.id]);
  setRect(anchor, 700);
  pages.append(anchor);
  scrollElement.append(pages);
  expect(pages.querySelector(commentAnchorSelector(comment.id))).toBe(anchor);

  const { host, root } = await renderDrawer({
    scrollElement,
    anchorPositions: new Map([["comment-1", 120]]),
  });
  try {
    await measurePositions();
    await act(async () => {
      host.querySelector<HTMLElement>(".docx-comment-card")?.click();
    });
    expect(scrollElement.scrollTop).toBe(800);
  } finally {
    await act(async () => root.unmount());
    host.remove();
    scrollElement.remove();
  }
});

test("first positioned cards fade in before subsequent geometry moves animate", async () => {
  const scrollElement = document.createElement("div");
  const pages = document.createElement("div");
  pages.className = "paged-editor__pages";
  pages.append(paintedPage(1));
  scrollElement.append(pages);
  const anchorPositions = new Map([["comment-1", 120]]);
  const { host, root } = await renderDrawer({
    scrollElement,
    anchorPositions,
    surface: "column",
  });
  try {
    await measurePositions();
    const card = host.querySelector<HTMLElement>(".docx-comment-card");
    expect(card?.style.top).toBe("120px");
    expect(card?.style.transition).not.toContain("top");

    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 410));
    });
    anchorPositions.set("comment-1", 240);
    await act(async () => scrollElement.dispatchEvent(new Event("scroll")));
    await measurePositions();
    expect(card?.style.top).toBe("240px");
    expect(card?.style.transition).toContain("top 0.15s ease");
  } finally {
    await act(async () => root.unmount());
    host.remove();
    scrollElement.remove();
  }
});

test.each([
  { source: "its painted text", painted: true, top: "170px" },
  // The layout's positions are already places in the sidebar's offset parent.
  { source: "the layout", painted: false, top: "120px" },
])(
  "a card placed from $source stands level with it when the sidebar starts below the scroll content's top",
  async ({ painted, top }) => {
    const scrollElement = document.createElement("div");
    setRect(scrollElement, 100);
    const pages = document.createElement("div");
    pages.className = "paged-editor__pages";
    pages.append(paintedPage(1));
    if (painted) {
      const anchor = document.createElement("span");
      writeCommentAnchorIds(anchor, [comment.id]);
      setRect(anchor, 300);
      pages.append(anchor);
    }
    scrollElement.append(pages);
    // The ruler takes the top of the scroll content; the sidebar starts below.
    const { host, root } = await renderDrawer({
      scrollElement,
      anchorPositions: new Map([["comment-1", 120]]),
      surface: "column",
      parentTop: 130,
    });
    try {
      await measurePositions();
      const card = host.querySelector<HTMLElement>(".docx-comment-card");
      expect(card?.style.top).toBe(top);
    } finally {
      await act(async () => root.unmount());
      host.remove();
      scrollElement.remove();
    }
  },
);

test("cards follow their anchors through a zoom", async () => {
  const scrollElement = document.createElement("div");
  setRect(scrollElement, 100);
  const pages = document.createElement("div");
  pages.className = "paged-editor__pages";
  const anchor = document.createElement("span");
  writeCommentAnchorIds(anchor, [comment.id]);
  setRect(anchor, 300);
  pages.append(anchor);
  scrollElement.append(pages);
  const { host, root, zoomTo } = await renderDrawer({
    scrollElement,
    anchorPositions: new Map(),
    surface: "column",
  });
  try {
    // Past the measurements a mount schedules.
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 410));
    });
    const card = host.querySelector<HTMLElement>(".docx-comment-card");
    expect(card?.style.top).toBe("200px");

    // A zoom moves the anchor without a scroll or a resize.
    setRect(anchor, 150);
    await zoomTo(0.5);
    await measurePositions();
    expect(card?.style.top).toBe("50px");
  } finally {
    await act(async () => root.unmount());
    host.remove();
    scrollElement.remove();
  }
});

test("cards placed from painted text and from the layout stand level with their text at 50%", async () => {
  const scrollElement = document.createElement("div");
  setRect(scrollElement, 100);
  const pages = document.createElement("div");
  pages.className = "paged-editor__pages";
  const page = paintedPage(0.5);
  const anchor = document.createElement("span");
  writeCommentAnchorIds(anchor, [comment.id]);
  setRect(anchor, 300);
  page.append(anchor);
  pages.append(page);
  scrollElement.append(pages);
  const unpainted = { ...comment, id: 2 } satisfies Comment;
  const { host, root } = await renderDrawer({
    scrollElement,
    // The second comment's page is not painted; the layout has its place.
    anchorPositions: new Map([["comment-2", 800]]),
    surface: "column",
    threadComments: [comment, unpainted],
  });
  try {
    await measurePositions();
    const top = (id: number) =>
      host.querySelector<HTMLElement>(
        `.docx-comment-card[data-comment-id="${id}"]`,
      )?.style.top;
    expect(top(comment.id)).toBe("200px");
    expect(top(unpainted.id)).toBe("400px");
  } finally {
    await act(async () => root.unmount());
    host.remove();
    scrollElement.remove();
  }
});

test("drawer expansion uses layout positions when the comment anchor is not rendered", async () => {
  const scrollElement = document.createElement("div");
  Object.defineProperty(scrollElement, "clientHeight", {
    configurable: true,
    value: 300,
  });
  setRect(scrollElement, 100);
  const pages = document.createElement("div");
  pages.className = "paged-editor__pages";
  pages.append(paintedPage(1));
  scrollElement.append(pages);
  expect(pages.querySelector(commentAnchorSelector(comment.id))).toBeNull();

  const { host, root } = await renderDrawer({
    scrollElement,
    anchorPositions: new Map([["comment-1", 420]]),
  });
  try {
    await measurePositions();
    await act(async () => {
      host.querySelector<HTMLElement>(".docx-comment-card")?.click();
    });
    expect(scrollElement.scrollTop).toBe(320);
  } finally {
    await act(async () => root.unmount());
    host.remove();
    scrollElement.remove();
  }
});

test("mounting with an active comment expands its reply input and permits collapsing it", async () => {
  const scrollElement = document.createElement("div");
  const { host, root } = await renderDrawer({
    scrollElement,
    anchorPositions: new Map(),
    activeCommentId: comment.id,
  });
  try {
    // Earlier fixtures only mounted inactive cards and then clicked to expand.
    const card = host.querySelector<HTMLElement>(".docx-comment-card");
    expect(card).not.toBeNull();
    expect(card?.querySelector("input[readonly]")).not.toBeNull();

    await act(async () => card?.click());
    expect(card?.querySelector("input[readonly]")).toBeNull();

    await act(async () => card?.click());
    expect(card?.querySelector("input[readonly]")).not.toBeNull();
  } finally {
    await act(async () => root.unmount());
    host.remove();
    scrollElement.remove();
  }
});

test("the comments column watches the scroll container once it mounts", async () => {
  // The column can mount before the scroll container it measures against.
  const observed: Element[] = [];
  const NativeResizeObserver = globalThis.ResizeObserver;
  globalThis.ResizeObserver = class {
    observe(target: Element) {
      observed.push(target);
    }
    unobserve() {}
    disconnect() {}
  };
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  const render = (scrollContainer: HTMLDivElement | null) =>
    root.render(
      <IntlProvider
        locale="en"
        timeZone="UTC"
        messages={getFolioMessages("en")}
      >
        <CommentsSidebar
          comments={comments}
          scrollContainer={scrollContainer}
          anchorPositions={new Map()}
          activeCommentId={null}
          onCommentClick={ignoreCommentClick}
          surface="column"
          zoom={1}
        />
      </IntlProvider>,
    );
  try {
    await act(async () => render(null));
    const scrollElement = document.createElement("div");
    scrollElement.setAttribute("data-folio-scroll", "");
    document.body.append(scrollElement);
    expect(observed).not.toContain(scrollElement);
    await act(async () => render(scrollElement));
    // Its size moves the anchors, so the cards measure again when it changes.
    expect(observed).toContain(scrollElement);
    scrollElement.remove();
  } finally {
    await act(async () => root.unmount());
    host.remove();
    globalThis.ResizeObserver = NativeResizeObserver;
  }
});

test("indexes painted comment anchors in one DOM pass across 500 comments including overlapping ranges", async () => {
  const scrollElement = document.createElement("div");
  scrollElement.setAttribute("data-folio-scroll", "");
  setRect(scrollElement, 0);
  const pages = document.createElement("div");
  pages.className = "paged-editor__pages";
  const page = paintedPage(1);

  // Comment 1 starts on runA (which also overlaps comment 2); a second run for
  // comment 2 sits much lower (400px), verifying the first painted run wins.
  const runA = document.createElement("span");
  writeCommentAnchorIds(runA, [1, 2]);
  setRect(runA, 140);
  const runB = document.createElement("span");
  writeCommentAnchorIds(runB, [2]);
  setRect(runB, 400);
  page.append(runA, runB);
  pages.append(page);
  scrollElement.append(pages);
  document.body.append(scrollElement);

  const manyComments: Comment[] = Array.from({ length: 500 }, (_, i) => ({
    id: i + 1,
    author: "Reviewer",
    date: "2026-01-01T00:00:00Z",
    content: [],
  }));
  const anchorPositions = new Map<string, number>();
  for (let i = 1; i <= 500; i++) {
    anchorPositions.set(`comment-${i}`, 600 + i * 20);
  }

  const querySelectorSpy = spyOn(pages, "querySelector");
  const querySelectorAllSpy = spyOn(pages, "querySelectorAll");

  const host = document.createElement("div");
  setRect(host, 0);
  document.body.append(host);
  const root = createRoot(host);
  try {
    await act(async () => {
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <CommentsSidebar
            comments={manyComments}
            scrollContainer={scrollElement}
            anchorPositions={anchorPositions}
            activeCommentId={null}
            onCommentClick={ignoreCommentClick}
            surface="column"
            zoom={1}
          />
        </IntlProvider>,
      );
    });
    // One querySelectorAll per recompute instead of 500 comment-anchor
    // querySelector calls (paintedScale still queries ".layout-page").
    const commentQueries = querySelectorSpy.mock.calls.filter(([selector]) =>
      selector.includes("data-comment-id"),
    );
    expect(commentQueries).toHaveLength(0);
    expect(querySelectorAllSpy.mock.calls.length).toBeGreaterThanOrEqual(1);
    expect(querySelectorAllSpy.mock.calls.length).toBeLessThanOrEqual(4);
    // Both comment 1 and overlapping comment 2 anchor to runA (140px), so
    // comment 2 stacks right below comment 1 (< 350px) rather than at runB (400px).
    const card1 = host.querySelector<HTMLElement>(
      '.docx-comment-card[data-comment-id="1"]',
    );
    const card2 = host.querySelector<HTMLElement>(
      '.docx-comment-card[data-comment-id="2"]',
    );
    expect(card1?.style.top).toBe("140px");
    expect(Number.parseFloat(card2?.style.top ?? "999")).toBeLessThan(350);
  } finally {
    querySelectorSpy.mockRestore();
    querySelectorAllSpy.mockRestore();
    await act(async () => root.unmount());
    host.remove();
    scrollElement.remove();
  }
});
