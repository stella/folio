<!--
  Keeps keyboard focus when a read-only stand-in gives way to the real picker
  (or back): the focused element unmounts in the swap, which would drop focus
  to `<body>` right when a host unlocks editing from that control. Mirrors
  React's `KeepFocusAcrossSwap`. The pre-flush watcher runs after the new
  `swapped` prop lands and before this subtree re-renders, so it still sees
  where focus was. The move is a restore, so a control that opens a popup on
  focus stays closed.
-->
<template>
  <span ref="scopeRef" class="folio-keep-focus-across-swap"><slot /></span>
</template>

<script setup lang="ts">
import { ref, watch } from "vue";

import { restoreFocus } from "./toolbarReadOnly";

const props = defineProps<{
  /** Flips when the subtree swaps one control for another in the same place. */
  swapped: boolean;
}>();

const FOCUSABLE_CONTROL = 'button, select, input, [role="combobox"]';

const scopeRef = ref<HTMLElement | null>(null);
let hadFocus = false;

watch(
  () => props.swapped,
  () => {
    hadFocus = scopeRef.value?.contains(document.activeElement) ?? false;
  },
  { flush: "pre" },
);

watch(
  () => props.swapped,
  () => {
    if (!hadFocus) return;
    hadFocus = false;
    const control =
      scopeRef.value?.querySelector<HTMLElement>(FOCUSABLE_CONTROL);
    if (control) restoreFocus(control);
  },
  { flush: "post" },
);
</script>

<style scoped>
.folio-keep-focus-across-swap {
  display: contents;
}
</style>
