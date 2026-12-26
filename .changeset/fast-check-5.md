---
"@stll/utf8-boundaries": minor
---

The `./testing` entry needs fast-check 5. Its generators are unchanged; tests that run them await `fc.assert`, which now returns a promise.
