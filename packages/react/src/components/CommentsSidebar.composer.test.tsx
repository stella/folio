import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, type ComponentProps, type KeyboardEvent, useState } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, describe, expect, mock, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import type { Comment } from "@stll/folio-core/types/content";

import {
  type FolioCommentComposerInputProps,
  type FolioUIComponents,
  FolioUIProvider,
} from "../ui/folio-ui";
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

const messages = getFolioMessages("en");
const comment = {
  id: 1,
  author: "Reviewer",
  date: "2026-01-01T00:00:00Z",
  content: [],
} satisfies Comment;
const comments = [comment];
const SURFACES = ["column", "drawer"] as const;

/** A host field whose picker opens on a trailing "@" and offers one person. */
const suggestedName = "Ada";
const MentionInput = ({
  kind,
  value,
  onChange,
  inputRef,
  onKeyDown,
  ...fieldProps
}: FolioCommentComposerInputProps) => {
  const [dismissedText, setDismissedText] = useState<string | null>(null);
  const isOpen = value.endsWith("@") && dismissedText !== value;
  const select = () => onChange(`${value}${suggestedName} `);
  const handleKeyDown = (
    event: KeyboardEvent<HTMLInputElement | HTMLTextAreaElement>,
  ) => {
    if (isOpen && event.key === "Enter") {
      event.preventDefault();
      select();
    }
    if (isOpen && event.key === "Escape") {
      event.preventDefault();
      setDismissedText(value);
    }
    onKeyDown(event);
  };
  return (
    <>
      {/* Happy DOM drives React's onInput, not onChange, for a set value. */}
      {kind === "comment" ? (
        <textarea
          {...fieldProps}
          ref={inputRef}
          data-composer={kind}
          value={value}
          onInput={(event) => onChange(event.currentTarget.value)}
          onKeyDown={handleKeyDown}
        />
      ) : (
        <input
          {...fieldProps}
          ref={inputRef}
          data-composer={kind}
          value={value}
          onInput={(event) => onChange(event.currentTarget.value)}
          onKeyDown={handleKeyDown}
        />
      )}
      {isOpen && (
        <button type="button" data-suggestion="" onClick={select}>
          {suggestedName}
        </button>
      )}
    </>
  );
};

const hostComponents = {
  CommentComposerInput: MentionInput,
} satisfies Partial<FolioUIComponents>;

type SidebarProps = ComponentProps<typeof CommentsSidebar>;

type MountOptions = {
  props: Partial<SidebarProps>;
  components?: Partial<FolioUIComponents>;
};

const mountSidebar = async ({ props, components }: MountOptions) => {
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  const onCommentClick = mock((_commentId: number | null) => {});
  const render = (next: Partial<SidebarProps> = {}) =>
    act(async () =>
      root.render(
        <IntlProvider locale="en" timeZone="UTC" messages={messages}>
          <FolioUIProvider components={components}>
            <CommentsSidebar
              comments={comments}
              activeCommentId={null}
              onCommentClick={onCommentClick}
              zoom={1}
              {...props}
              {...next}
            />
          </FolioUIProvider>
        </IntlProvider>,
      ),
    );
  await render();
  return {
    host,
    onCommentClick,
    render,
    unmount: async () => {
      await act(async () => root.unmount());
      host.remove();
    },
  };
};

const composer = (
  host: HTMLElement,
  kind: FolioCommentComposerInputProps["kind"],
) =>
  host.querySelector<HTMLInputElement | HTMLTextAreaElement>(
    `[data-composer="${kind}"]`,
  ) ?? panic(`No ${kind} composer is rendered`);

const type = (field: HTMLInputElement | HTMLTextAreaElement, text: string) =>
  act(async () => {
    field.value = text;
    field.dispatchEvent(new Event("input", { bubbles: true }));
  });

const press = (
  field: HTMLElement,
  key: string,
  init: Pick<KeyboardEventInit, "shiftKey" | "isComposing"> = {},
) =>
  act(async () => {
    field.dispatchEvent(
      new window.KeyboardEvent("keydown", {
        ...init,
        key,
        bubbles: true,
        cancelable: true,
      }),
    );
  });

const click = (element: HTMLElement | null | undefined) =>
  act(async () => (element ?? panic("Nothing to click")).click());

const buttonNamed = (host: HTMLElement, name: string) =>
  [...host.querySelectorAll("button")].find(
    ({ textContent }) => textContent === name,
  );

const openReply = (host: HTMLElement) =>
  click(host.querySelector<HTMLInputElement>("input[readonly]"));

describe.each(SURFACES)("a host composer input in the %s", (surface) => {
  test("a selected suggestion joins the new comment, and Enter then submits it", async () => {
    const onAddComment = mock((_text: string) => true);
    const { host, unmount } = await mountSidebar({
      components: hostComponents,
      props: {
        surface,
        isAddingComment: true,
        onAddComment,
        onDismiss: () => {},
      },
    });
    try {
      const field = composer(host, "comment");
      // The drawer takes focus as it opens; the field has it in the end.
      expect(document.activeElement).toBe(field);
      expect(field.getAttribute("aria-label")).toBe("Add a comment...");
      expect(field.getAttribute("placeholder")).toBe("Add a comment...");

      await type(field, "Ask @");
      await press(field, "Enter");
      expect(field.value).toBe("Ask @Ada ");
      expect(onAddComment).not.toHaveBeenCalled();
      expect(document.activeElement).toBe(field);

      await press(field, "Enter", { shiftKey: true });
      expect(onAddComment).not.toHaveBeenCalled();

      await press(field, "Enter", { isComposing: true });
      expect(onAddComment).not.toHaveBeenCalled();
      await press(field, "Enter");
      expect(onAddComment.mock.calls).toEqual([["Ask @Ada"]]);
      expect(field.value).toBe("");
    } finally {
      await unmount();
    }
  });

  test("Escape closes the picker, then cancels the comment, and never reaches the drawer", async () => {
    const onCancelAddComment = mock(() => {});
    const onDismiss = mock(() => {});
    const { host, unmount } = await mountSidebar({
      components: hostComponents,
      props: {
        surface,
        isAddingComment: true,
        onCancelAddComment,
        onDismiss,
      },
    });
    try {
      const field = composer(host, "comment");
      await type(field, "@");
      expect(host.querySelector("[data-suggestion]")).not.toBeNull();

      await press(field, "Escape");
      expect(host.querySelector("[data-suggestion]")).toBeNull();
      expect(field.value).toBe("@");
      expect(onCancelAddComment).not.toHaveBeenCalled();

      await press(field, "Escape");
      expect(onCancelAddComment).toHaveBeenCalledTimes(1);
      expect(field.value).toBe("");
      expect(onDismiss).not.toHaveBeenCalled();
    } finally {
      await unmount();
    }
  });

  test("a reply takes a suggestion and submits to its thread", async () => {
    const onCommentReply = mock((_id: number, _text: string) => true);
    const onDismiss = mock(() => {});
    const { host, onCommentClick, unmount } = await mountSidebar({
      components: hostComponents,
      props: {
        surface,
        activeCommentId: comment.id,
        onCommentReply,
        onDismiss,
      },
    });
    try {
      await openReply(host);
      const field = composer(host, "reply");
      expect(document.activeElement).toBe(field);
      expect(field.getAttribute("aria-label")).toBe(
        "Reply or add others with @",
      );

      await type(field, "@");
      await press(field, "Enter");
      expect(field.value).toBe("@Ada ");
      expect(onCommentReply).not.toHaveBeenCalled();

      await press(field, "Enter", { isComposing: true });
      expect(onCommentReply).not.toHaveBeenCalled();
      await press(field, "Enter");
      expect(onCommentReply.mock.calls).toEqual([[comment.id, "@Ada"]]);
      expect(host.querySelector("[data-composer]")).toBeNull();

      // Picked with the pointer and sent with the button.
      await openReply(host);
      await type(composer(host, "reply"), "Thanks @");
      await click(host.querySelector<HTMLElement>("[data-suggestion]"));
      await click(buttonNamed(host, "Reply"));
      expect(onCommentReply.mock.calls.at(1)).toEqual([
        comment.id,
        "Thanks @Ada",
      ]);

      // Escape drops the reply, not the thread or the drawer around it.
      await openReply(host);
      await type(composer(host, "reply"), "Draft");
      await press(composer(host, "reply"), "Escape");
      expect(host.querySelector("[data-composer]")).toBeNull();
      expect(onCommentReply).toHaveBeenCalledTimes(2);
      expect(onCommentClick).not.toHaveBeenCalled();
      expect(onDismiss).not.toHaveBeenCalled();
    } finally {
      await unmount();
    }
  });
});

test("a comment the editor refuses keeps its text in the host input", async () => {
  const onAddComment = mock((_text: string) => false);
  const { host, unmount } = await mountSidebar({
    components: hostComponents,
    props: { isAddingComment: true, onAddComment },
  });
  try {
    const field = composer(host, "comment");
    await type(field, "Keep me");
    await click(buttonNamed(host, "Comment"));
    expect(onAddComment.mock.calls).toEqual([["Keep me"]]);
    expect(field.value).toBe("Keep me");
  } finally {
    await unmount();
  }
});

test("a later render leaves focus in the host's picker; a move into the drawer returns it to the field", async () => {
  const { host, render, unmount } = await mountSidebar({
    components: hostComponents,
    props: { isAddingComment: true, onDismiss: () => {} },
  });
  try {
    const field = composer(host, "comment");
    await type(field, "@");
    const suggestion =
      host.querySelector<HTMLElement>("[data-suggestion]") ??
      panic("The picker is closed");
    await act(async () => suggestion.focus());
    await render({ zoom: 2 });
    expect(document.activeElement).toBe(suggestion);

    await render({ surface: "drawer" });
    expect(document.activeElement).toBe(field);
    expect(field.value).toBe("@");
  } finally {
    await unmount();
  }
});

test("without a host input the composers keep their native fields", async () => {
  const onCancelAddComment = mock(() => {});
  const { host, unmount } = await mountSidebar({
    props: {
      activeCommentId: comment.id,
      isAddingComment: true,
      onCancelAddComment,
    },
  });
  try {
    const textarea = host.querySelector("textarea") ?? panic("No textarea");
    expect(document.activeElement).toBe(textarea);
    expect(textarea.placeholder).toBe("Add a comment...");
    await press(textarea, "Escape");
    expect(onCancelAddComment).toHaveBeenCalledTimes(1);

    await openReply(host);
    const reply =
      host.querySelector<HTMLInputElement>('input[type="text"]') ??
      panic("No reply input");
    expect(document.activeElement).toBe(reply);
    await press(reply, "Escape");
    expect(host.querySelector('input[type="text"]')).toBeNull();
  } finally {
    await unmount();
  }
});

test("a refused reply keeps its draft and closing the retry leaves the comment focusable", async () => {
  const { host, render, unmount } = await mountSidebar({
    components: hostComponents,
    props: {
      activeCommentId: comment.id,
      isAddingComment: true,
      onDismiss: () => {},
      onCommentReply: () => false,
    },
  });
  try {
    const field = composer(host, "comment");
    await openReply(host);
    const reply = composer(host, "reply");
    await type(reply, "Keep this draft");
    await press(reply, "Enter");
    expect(composer(host, "reply").value).toBe("Keep this draft");
    const accept = mock((_id: number, _text: string) => true);
    await render({ onCommentReply: accept });
    await click(buttonNamed(host, "Reply"));
    expect(accept.mock.calls).toEqual([[comment.id, "Keep this draft"]]);
    expect(reply.isConnected).toBe(false);
    await render({ surface: "drawer" });
    expect(document.activeElement).toBe(field);
  } finally {
    await unmount();
  }
});
