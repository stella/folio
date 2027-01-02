# @stll/folio-vue

Vue 3 adapter for the folio document editor.

## Install

```sh
bun add @stll/folio-vue vue@^3.3.0 \
  prosemirror-commands@^1.7.1 prosemirror-dropcursor@^1.8.2 prosemirror-gapcursor@^1.4.1 prosemirror-history@^1.5.0 \
  prosemirror-keymap@^1.2.3 prosemirror-model@^1.25.9 prosemirror-state@^1.4.4 \
  prosemirror-tables@^1.8.5 prosemirror-transform@^1.12.0 prosemirror-view@^1.42.6
```

Install one copy of each ProseMirror peer in the host so schemas, plugins, and
editor states share the same runtime. Only hosts using
`@stll/folio-core/controller/canonicalYjsRoom` need the collaboration peers.
Install them together and share the host's document and awareness instances.

```sh
bun add y-protocols@^1.0.6 yjs@^13.6.33
```

Import `DocxEditor` from `@stll/folio-vue` and load
`@stll/folio-vue/editor.css` once in your application.

Every edit is a typed operation on the OOXML document model, the same one the
headless engine and the agent tools apply. An edit the engine cannot make yet is
refused with a notice instead of being applied partly.

Keyboard shortcuts default to the editor root. Set `keyboardShortcuts="document"`
only when this editor should own shortcuts across the host page.

## Password-protected documents

Supply `requestPassword` to prompt for an Agile-encrypted DOCX in Vue.
Without a callback, Vue reports the typed error through `onError`.

`requestPassword({ reason, signal })` receives `"required"`, `"incorrect"` or
`"timeout"`. Return the password or `null` to cancel, directly or in a promise.
After `"incorrect"` or `"timeout"`, return `null` to stop instead of returning
the same stored password again; folio stops after 5 repeated attempts with the
same password and reports the error. A different password resets the count.
Use the abort signal to dismiss your prompt when the source changes or the
editor unmounts. Supplying a new password while the prompt is open aborts
the prompt and retries with the new value. Clearing the `password` prop to
`undefined` leaves the prompt or current attempt intact. Late answers are ignored.

```ts
function requestPassword({
  reason,
  signal,
}: {
  reason: string;
  signal: AbortSignal;
}) {
  return new Promise<string | null>((resolve) => {
    const dialog = document.createElement("dialog");
    dialog.setAttribute("aria-label", "Password required");
    dialog.innerHTML =
      `<form method="dialog">` +
      `<p>${reason === "incorrect" ? "Incorrect password. Try again." : "Enter password to open."}</p>` +
      `<label>Password <input type="password" autocomplete="off" /></label>` +
      `<div><button type="button" data-cancel>Cancel</button><button type="submit" value="open">Open</button></div>` +
      `</form>`;
    document.body.append(dialog);
    const input = dialog.querySelector("input")!;
    const finish = (value: string | null) => {
      signal.removeEventListener("abort", onAbort);
      dialog.close();
      dialog.remove();
      resolve(value);
    };
    const onAbort = () => finish(null);
    signal.addEventListener("abort", onAbort, { once: true });
    dialog
      .querySelector("[data-cancel]")
      ?.addEventListener("click", () => finish(null), { once: true });
    dialog.addEventListener("cancel", () => finish(null), { once: true });
    dialog.addEventListener(
      "close",
      () => finish(dialog.returnValue === "open" ? input.value : null),
      { once: true },
    );
    dialog.showModal();
    input.focus();
  });
}
```

The editor allows **copy, search and print**. It disables editing, autosave
and collaboration even in editing mode. Both `save()` and `getDocx()` return
`null` because exporting a new DOCX would remove the original protection.
The runtime `Document.editorProtection` field travels with model copies.
Markdown and ProseMirror projections remain readable, just like copied text.
The editor lock leaves displayed text unencrypted, so a host can rebuild a file from it.
A plain DOCX keeps its usual editing and saving behavior.

You can also supply the initial `password` prop. Clear it after opening.
Supplying a new value retries a missing or incorrect password and leaves an
already open document and its edits intact. In `onError`, use
`isDocxEncryptionError(error)` from `@stll/folio-core/docx` to distinguish
`DOCX_PASSWORD_REQUIRED`, `DOCX_PASSWORD_INVALID` and retryable
`DOCX_ENCRYPTION_TIME_LIMIT` from unsupported formats or resource limits.
Keep the password in memory only. Do not store it in a URL or log.
