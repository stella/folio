---
"@stll/folio-core": minor
"@stll/folio-react": minor
"@stll/folio-vue": patch
---

Give a gated toolbar control its reason as an accessible description and a hint on hover, focus and touch instead of a `title`. The hint stays while the pointer rests on it, Escape dismisses it, and it stays inside the viewport. The injected `Button` contract gains `disabledReason` (see `FolioButtonGatedProps`): while it is set the Button is `aria-disabled`, keeps its presses, and must show the reason as its tooltip and `aria-describedby`. A tracked change held by a locked content control now explains itself the same way on the toolbar's and the Vue sidebar card's accept and reject buttons.
