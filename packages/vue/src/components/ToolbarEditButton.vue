<!--
  An edit button of the formatting rails (Toolbar, FormattingBar). Every
  press acts on its click (pointer, Enter, Space, assistive technology);
  mousedown is cancelled so the editor keeps its selection. While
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
    @mousedown.prevent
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

function onClick(event: MouseEvent): void {
  if (activeGate.value !== null) {
    reportGatedPress(activeGate.value, event);
    return;
  }
  emit("activate");
}
</script>
