import { GlobalRegistrator } from "@happy-dom/global-registrator";
import {
  afterAll,
  afterEach,
  beforeAll,
  describe,
  expect,
  test,
} from "bun:test";
import { EditorState } from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import {
  DRAWING_RAW_XML_MODES,
  type DrawingRawXmlMode,
} from "@stll/docx-core/model";

import { CANONICAL_CONDITION } from "../types/canonicalCapabilities";
import { DOCUMENT_EDIT_KIND } from "../types/documentEditKind";
import { expectImageAttrs } from "./attrs";
import * as imageCommands from "./commands/image";
import * as imageCommits from "./imageCommit";
import { commitImageResize } from "./imageCommit";
import { schema } from "./schema";
import type { ImageAttrs } from "./schema/nodes";

const views: EditorView[] = [];

const GROUP_RAW_XML = "<w:drawing><wp:inline/></w:drawing>";

/** A document whose single paragraph holds one image at position 1, then text. */
const mountImage = (attrs: ImageAttrs): EditorView => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [
      schema.node("image", attrs),
      schema.text("ab"),
    ]),
  ]);
  const mount = document.createElement("div");
  document.body.append(mount);
  const view = new EditorView(mount, { state: EditorState.create({ doc }) });
  views.push(view);
  return view;
};

beforeAll(() => GlobalRegistrator.register());

afterEach(() => {
  for (const view of views.splice(0)) {
    const mount = view.dom.parentElement;
    view.destroy();
    mount?.remove();
  }
  document.body.replaceChildren();
});

afterAll(() => GlobalRegistrator.unregister());

describe("image commits on classified drawings", () => {
  test("resizes an ordinary editable image", () => {
    const view = mountImage({
      src: "data:image/png;base64,AA==",
      width: 40,
      height: 40,
    });

    expect(commitImageResize(view, 1, 80, 80)).toEqual({
      type: "applied",
      select: 1,
    });

    const node = view.state.doc.nodeAt(1);
    if (!node) {
      throw new Error("Expected the image node to survive the resize");
    }
    expect(expectImageAttrs(node).width).toBe(80);
  });

  const classifiedModes: DrawingRawXmlMode[] = [
    DRAWING_RAW_XML_MODES.PRESERVE_ONLY,
    DRAWING_RAW_XML_MODES.PREVIEW_ONLY,
  ];

  test.each(classifiedModes)("declines to resize a %s drawing", (mode) => {
    const view = mountImage({
      src: "data:image/svg+xml,%3Csvg%2F%3E",
      width: 40,
      height: 40,
      _docxRawXml: GROUP_RAW_XML,
      _docxRawXmlMode: mode,
    });

    expect(commitImageResize(view, 1, 80, 80)).toEqual({
      type: "refused",
      edit: DOCUMENT_EDIT_KIND.pictureLayout,
      reason: { condition: CANONICAL_CONDITION.stale },
    });

    const node = view.state.doc.nodeAt(1);
    if (!node) {
      throw new Error("Expected the image node to be left in place");
    }
    const attrs = expectImageAttrs(node);
    expect(attrs.width).toBe(40);
    expect(attrs._docxRawXml).toBe(GROUP_RAW_XML);
  });
});

type ImageEditName =
  | Extract<keyof typeof imageCommits, `commit${string}`>
  | Extract<keyof typeof imageCommands, `apply${string}` | `replace${string}`>;

/**
 * Every edit core offers an adapter for the image at position 1, by export
 * name: a new one does not compile until it is listed here.
 */
const IMAGE_EDITS = {
  commitImageAttrs: (view) =>
    imageCommits.commitImageAttrs(view, 1, { alt: "edited" }),
  commitImageResize: (view) => imageCommits.commitImageResize(view, 1, 80, 80),
  commitImageRotation: (view) => imageCommits.commitImageRotation(view, 1, 45),
  commitImageFloatMove: (view) =>
    imageCommits.commitImageFloatMove(view, 1, 914_400, 914_400),
  commitImageInlineMove: (view) =>
    imageCommits.commitImageInlineMove(view, 1, 4),
  applyImageWrapType: (view) =>
    imageCommands.applyImageWrapType(view, 1, "square"),
  applyImageTransform: (view) =>
    imageCommands.applyImageTransform(view, 1, "flipH"),
  applyImagePosition: (view) =>
    imageCommands.applyImagePosition(view, 1, {
      horizontal: { relativeTo: "margin", posOffset: 914_400 },
    }),
  applyImageProperties: (view) =>
    imageCommands.applyImageProperties(view, 1, { alt: "edited" }),
  replaceImageFromFile: (view) =>
    imageCommands.replaceImageFromFile(
      view,
      1,
      new File([new Uint8Array([0x89, 0x50, 0x4e, 0x47])], "picture.png", {
        type: "image/png",
      }),
    ),
} satisfies Record<ImageEditName, (view: EditorView) => unknown>;

describe("every core image edit", () => {
  for (const [name, edit] of Object.entries(IMAGE_EDITS))
    for (const mode of Object.values(DRAWING_RAW_XML_MODES))
      test(`${name} leaves a ${mode} drawing as it was`, async () => {
        const view = mountImage({
          src: "data:image/svg+xml,%3Csvg%2F%3E",
          width: 40,
          height: 40,
          _docxRawXml: GROUP_RAW_XML,
          _docxRawXmlMode: mode,
          _docxRawImageFingerprint: "{}",
        });
        const before = view.state.doc;
        await edit(view);
        expect(view.state.doc.eq(before)).toBe(true);
      });

  // Reading a file back needs an image decoder this DOM does not have.
  const { replaceImageFromFile: _decodes, ...synchronous } = IMAGE_EDITS;
  for (const [name, edit] of Object.entries(synchronous))
    test(`${name} edits an ordinary image`, () => {
      const view = mountImage({
        src: "data:image/png;base64,AA==",
        width: 40,
        height: 40,
        _docxRawXml: GROUP_RAW_XML,
      });
      const before = view.state.doc;
      edit(view);
      expect(view.state.doc.eq(before)).toBe(false);
    });
});

describe("a picked image file the editor cannot take", () => {
  const notAPicture = () =>
    new File([new TextEncoder().encode("plain text")], "notes.png", {
      type: "image/png",
    });

  test.each([
    [
      "inserting",
      (view: EditorView) =>
        imageCommands.insertImageFromFile(view, notAPicture(), () => {}),
    ],
    [
      "replacing",
      (view: EditorView) =>
        imageCommands.replaceImageFromFile(view, 1, notAPicture()),
    ],
  ])("is the error of %s, and changes nothing", async (_, pick) => {
    const view = mountImage({
      src: "data:image/png;base64,AA==",
      width: 40,
      height: 40,
    });
    const before = view.state.doc;
    const outcome = await pick(view);
    expect(outcome.isErr() && outcome.error).toBeInstanceOf(
      imageCommands.ImageFileError,
    );
    expect(view.state.doc.eq(before)).toBe(true);
  });
});
