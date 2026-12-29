---
"@stll/folio-core": minor
"@stll/docx-core": patch
---

Hosts that switch on room errors can keep serving after `submissionFailed` and should restore the Yjs authority from its journal after `authorityStopped`. A client receives the existing `invalidOperation` refusal if a submission cannot be prepared.

A Yjs room now returns its handle even if the host’s error callback throws while starting, and a plain room continues after a callback throws on an invalid request. In those cases and when reporting submission or authority failures, the host’s exception goes to `globalThis.reportError` or, where unavailable, `console.error`.
