<!--
  Vue port of packages/react/src/components/ui/ListButtons.tsx.
  Bullet / numbered toggles + indent / outdent buttons. Same emit
  contract; the caller dispatches the actual prosemirror commands.
-->
<template>
  <span class="docx-list-btns">
    <button
      type="button"
      class="docx-list-btns__btn"
      :class="{
        'docx-list-btns__btn--active': listState?.type === 'bullet',
      }"
      v-bind="gatedButtonAttrs(readOnlyGate, t('bulletList'))"
      :aria-label="t('bulletList')"
      :aria-pressed="listState?.type === 'bullet'"
      @click.prevent="press($event, 'bullet-list')"
    >
      <MaterialSymbol name="format_list_bulleted" :size="20" />
      <ControlReasonHint
        v-if="readOnlyGate"
        :reason="readOnlyGate.description"
        :label="t('bulletList')"
      />
    </button>
    <button
      type="button"
      class="docx-list-btns__btn"
      :class="{
        'docx-list-btns__btn--active': listState?.type === 'numbered',
      }"
      v-bind="gatedButtonAttrs(readOnlyGate, t('numberedList'))"
      :aria-label="t('numberedList')"
      :aria-pressed="listState?.type === 'numbered'"
      @click.prevent="press($event, 'numbered-list')"
    >
      <MaterialSymbol name="format_list_numbered" :size="20" />
      <ControlReasonHint
        v-if="readOnlyGate"
        :reason="readOnlyGate.description"
        :label="t('numberedList')"
      />
    </button>
    <template v-if="showIndentButtons">
      <!-- With nothing to outdent the control stays natively disabled,
           editable or not. -->
      <button
        type="button"
        class="docx-list-btns__btn"
        :disabled="!canOutdent"
        v-bind="
          gatedButtonAttrs(
            canOutdent ? readOnlyGate : null,
            t('decreaseIndent'),
          )
        "
        :aria-label="t('decreaseIndent')"
        @click.prevent="press($event, 'outdent')"
      >
        <MaterialSymbol name="format_indent_decrease" :size="20" />
        <ControlReasonHint
          v-if="canOutdent && readOnlyGate"
          :reason="readOnlyGate.description"
          :label="t('decreaseIndent')"
        />
      </button>
      <button
        type="button"
        class="docx-list-btns__btn"
        v-bind="gatedButtonAttrs(readOnlyGate, t('increaseIndent'))"
        :aria-label="t('increaseIndent')"
        @click.prevent="press($event, 'indent')"
      >
        <MaterialSymbol name="format_indent_increase" :size="20" />
        <ControlReasonHint
          v-if="readOnlyGate"
          :reason="readOnlyGate.description"
          :label="t('increaseIndent')"
        />
      </button>
    </template>
  </span>
</template>

<script lang="ts">
// Re-exported for parity with React's ListButtons — consumers wiring list
// state pull these from the same module as the component. `<script setup>`
// can't carry re-exports, so they live in a plain block.
export type { ListState } from "../../utils/listState";
export { createDefaultListState } from "../../utils/listState";
</script>

<script setup lang="ts">
import { useTranslation } from "../../i18n";
import type { ListState } from "../../utils/listState";
import ControlReasonHint from "../ControlReasonHint.vue";
import {
  gatedButtonAttrs,
  type ReadOnlyGate,
  reportGatedPress,
} from "../toolbarReadOnly";
import MaterialSymbol from "./MaterialSymbol.vue";

const props = withDefaults(
  defineProps<{
    listState?: ListState;
    /** While set, each button reports the attempt instead of emitting. */
    readOnlyGate?: ReadOnlyGate | null;
    showIndentButtons?: boolean;
    canOutdent?: boolean;
  }>(),
  { readOnlyGate: null, showIndentButtons: true, canOutdent: true },
);

const emit = defineEmits<{
  (e: "bullet-list"): void;
  (e: "numbered-list"): void;
  (e: "indent"): void;
  (e: "outdent"): void;
}>();

const { t } = useTranslation();

type ListAction = "bullet-list" | "numbered-list" | "indent" | "outdent";

function press(event: MouseEvent, action: ListAction): void {
  if (props.readOnlyGate) {
    reportGatedPress(props.readOnlyGate, event);
    return;
  }
  switch (action) {
    case "bullet-list":
      emit("bullet-list");
      return;
    case "numbered-list":
      emit("numbered-list");
      return;
    case "indent":
      emit("indent");
      return;
    case "outdent":
      emit("outdent");
      return;
    default:
      action satisfies never;
  }
}
</script>

<style scoped>
.docx-list-btns {
  display: inline-flex;
  gap: 1px;
}
.docx-list-btns__btn {
  width: 28px;
  height: 28px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  border: none;
  border-radius: 6px;
  background: transparent;
  color: var(--doc-text-muted);
  cursor: pointer;
}
.docx-list-btns__btn:hover:not(:disabled):not([aria-disabled="true"]) {
  background: var(--doc-bg-hover);
  color: var(--doc-text);
}
.docx-list-btns__btn--active {
  background: var(--doc-text);
  color: var(--doc-on-primary);
}
.docx-list-btns__btn--active:hover {
  background: var(--doc-text);
}
/* Dark mode: --doc-text flips light, so the active list button would be a
   near-white slab. Use Word's accent toggle, matching Toolbar/AlignmentButtons
   and the React ListButtons. */
.ep-root.dark .docx-list-btns__btn--active,
.ep-root.dark .docx-list-btns__btn--active:hover {
  background: var(--doc-primary-light);
  color: var(--doc-primary);
}
.docx-list-btns__btn:disabled,
.docx-list-btns__btn[aria-disabled="true"] {
  opacity: 0.3;
  cursor: not-allowed;
}
</style>
