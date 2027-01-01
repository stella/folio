<!--
  Vue port of packages/react/src/components/ui/TableBorderWidthPicker.tsx —
  toolbar button + small list panel for border thickness in eighths
  of a point. Close behaviour via shared Popover.
  While `readOnlyGate` is set the trigger stays focusable and reports the
  attempt instead of opening the panel.
-->
<template>
  <Popover
    :open="isOpen"
    @update:open="(v: boolean) => (isOpen = v)"
    @close="isOpen = false"
  >
    <template #trigger="{ toggle }">
      <button
        type="button"
        class="docx-tbwidth__btn"
        v-bind="gatedButtonAttrs(readOnlyGate, t('table.borderWidth'))"
        :aria-haspopup="readOnlyGate ? undefined : 'true'"
        @mousedown.prevent
        @click.prevent="
          readOnlyGate ? reportGatedPress(readOnlyGate, $event) : toggle()
        "
      >
        <MaterialSymbol name="line_weight" :size="20" />
        <ControlReasonHint
          v-if="readOnlyGate"
          :reason="readOnlyGate.description"
          :label="t('table.borderWidth')"
        />
      </button>
    </template>
    <template #panel>
      <div class="docx-tbwidth__panel">
        <button
          v-for="w in WIDTHS"
          :key="w.eighths"
          type="button"
          class="docx-tbwidth__option"
          @click.prevent="pick(w.eighths)"
        >
          <span
            class="docx-tbwidth__preview"
            :style="{ borderTopWidth: w.previewPx + 'px' }"
          />
          <span class="docx-tbwidth__label">{{ w.label }}</span>
        </button>
      </div>
    </template>
  </Popover>
</template>

<script setup lang="ts">
import { useTranslation } from "../../i18n";
import { useFolioUI } from "../../ui/folio-ui";
import ControlReasonHint from "../ControlReasonHint.vue";
import {
  gatedButtonAttrs,
  type ReadOnlyGate,
  reportGatedPress,
  useGatedOpen,
} from "../toolbarReadOnly";
import MaterialSymbol from "./MaterialSymbol.vue";

// Resolve Popover from the FolioUI injection provider so a host override
// takes effect here too (previously a static import).
const { Popover } = useFolioUI();
const { t } = useTranslation();

const props = withDefaults(
  defineProps<{ readOnlyGate?: ReadOnlyGate | null }>(),
  { readOnlyGate: null },
);

const emit = defineEmits<{
  // OOXML w:sz value: eighths of a point.
  (e: "change", eighths: number): void;
}>();

const isOpen = useGatedOpen(() => props.readOnlyGate);

const WIDTHS = [
  { label: "0.5pt", eighths: 4, previewPx: 1 },
  { label: "0.75pt", eighths: 6, previewPx: 1 },
  { label: "1pt", eighths: 8, previewPx: 2 },
  { label: "1.5pt", eighths: 12, previewPx: 2 },
  { label: "2.25pt", eighths: 18, previewPx: 3 },
  { label: "3pt", eighths: 24, previewPx: 4 },
  { label: "4.5pt", eighths: 36, previewPx: 6 },
  { label: "6pt", eighths: 48, previewPx: 8 },
];

function pick(eighths: number) {
  emit("change", eighths);
  isOpen.value = false;
}
</script>

<style scoped>
.docx-tbwidth__btn {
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
.docx-tbwidth__btn:hover:not([aria-disabled="true"]) {
  background: var(--doc-bg-hover);
}
.docx-tbwidth__btn[aria-disabled="true"] {
  opacity: 0.3;
  cursor: not-allowed;
}
.docx-tbwidth__panel {
  padding: 4px 0;
  min-width: 120px;
}
.docx-tbwidth__option {
  display: flex;
  align-items: center;
  gap: 12px;
  width: 100%;
  padding: 6px 12px;
  border: none;
  background: transparent;
  cursor: pointer;
  text-align: left;
}
.docx-tbwidth__option:hover {
  background: var(--doc-bg-hover);
}
.docx-tbwidth__preview {
  flex-shrink: 0;
  display: inline-block;
  width: 40px;
  border-top: 1px solid var(--doc-text);
}
.docx-tbwidth__label {
  font-size: 13px;
  color: var(--doc-text);
}
</style>
