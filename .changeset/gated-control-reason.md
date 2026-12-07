---
"@stll/folio-core": minor
"@stll/folio-react": minor
"@stll/folio-vue": patch
---

Give a gated toolbar control its reason as an accessible description and a hint on hover and focus instead of a `title`. The injected `Button` contract gains `disabledReason`: while it is set the Button is `aria-disabled`, keeps its presses, and must show the reason as its tooltip and `aria-describedby`. A tracked change held by a locked content control now explains itself the same way on the toolbar's accept and reject buttons.
