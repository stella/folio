<!--
  An edit button of the formatting rails (Toolbar, FormattingBar). A pointer
  press acts on mousedown, keeping the editor's selection, like the rest of
  the rail; a keyboard press (Enter, Space) acts on its click. While
  `gate` is set it stays focusable (`aria-disabled`, not `disabled`), its
  tooltip adds the read-only reason, and a press reports the attempt instead
  of acting. `disabled` (nothing to act on, such as nothing to undo) wins over
  the gate: editing would not make the control usable either.
-->
<template>
  <button
    type="button"
    v-bind="gatedButtonAttrs(activeGate, title)"
    :disabled="disabled"
    @mousedown.prevent="onMouseDown"
    @click="onClick"
  >
    <slot />
  </button>
</template>

<script setup lang="ts">
import { computed } from "vue";

import {
  gatedButtonAttrs,
  type ReadOnlyGate,
  reportGatedPress,
} from "./toolbarReadOnly";

const props = withDefaults(
  defineProps<{
    gate: ReadOnlyGate | null;
    title?: string;
    disabled?: boolean;
  }>(),
  { disabled: false },
);

const emit = defineEmits<{
  (e: "activate"): void;
}>();

const activeGate = computed(() => (props.disabled ? null : props.gate));

function onMouseDown(): void {
  if (activeGate.value === null) emit("activate");
}

function onClick(event: MouseEvent): void {
  if (activeGate.value !== null) {
    reportGatedPress(activeGate.value, event);
    return;
  }
  // A pointer press already acted on mousedown; a click without a pointer
  // (`detail` 0: Enter, Space, assistive technology) acts here.
  if (event.detail === 0) emit("activate");
}
</script>
