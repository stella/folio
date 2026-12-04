<!--
  Vue port of packages/react/src/components/ui/TableCellFillPicker.tsx —
  a thin wrapper around the advanced <ColorPicker> (mode="highlight",
  fill icon + "No fill" label) that translates its output to the hex
  string the table toolbar expects (empty string = clear fill).
-->
<template>
  <ReadOnlyPicker
    v-if="readOnlyGate"
    :gate="readOnlyGate"
    :label="t('table.cellFillColor')"
  >
    <MaterialSymbol name="format_color_fill" :size="18" />
  </ReadOnlyPicker>
  <ColorPicker
    v-else
    mode="highlight"
    :value="value"
    :theme="theme ?? null"
    :title="t('table.cellFillColor')"
    icon="format_color_fill"
    :auto-label="t('colorPicker.noColor')"
    @change="onChange"
  />
</template>

<script setup lang="ts">
import type { ColorValue, Theme } from "@stll/folio-core/types/document";
import type { DeepReadonly } from "@stll/folio-core/types/documentModel";

import { useTranslation } from "../../i18n";
import ReadOnlyPicker from "../ReadOnlyPicker.vue";
import type { ReadOnlyGate } from "../toolbarReadOnly";
import ColorPicker from "./ColorPicker.vue";
import MaterialSymbol from "./MaterialSymbol.vue";

defineProps<{
  /** While set, a read-only stand-in replaces the picker. */
  readOnlyGate?: ReadOnlyGate | null;
  theme?: DeepReadonly<Theme> | null;
  /** Current fill color (RGB hex without #). */
  value?: string;
}>();

const emit = defineEmits<{
  (e: "change", hex: string): void;
}>();

const { t } = useTranslation();

function onChange(color: ColorValue | string) {
  // Highlight mode emits a string: 'none' (clear fill) or a hex.
  if (typeof color !== "string") return;
  emit("change", color === "none" ? "" : color.replace(/^#/, ""));
}
</script>
