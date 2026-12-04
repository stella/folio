<!--
  Vue port of packages/react/src/components/ui/TableBorderColorPicker.tsx —
  a thin wrapper around the advanced <ColorPicker> (mode="border") that
  translates its ColorValue output to the hex string the table toolbar
  expects. Same theme-color matrix as the text/highlight pickers.
-->
<template>
  <ReadOnlyPicker
    v-if="readOnlyGate"
    :gate="readOnlyGate"
    :label="t('table.borderColor')"
  >
    <MaterialSymbol name="border_color" :size="18" />
  </ReadOnlyPicker>
  <ColorPicker
    v-else
    mode="border"
    :value="value"
    :theme="theme ?? null"
    :title="t('table.borderColor')"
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
  /** Current border color (RGB hex without #). */
  value?: string;
}>();

const emit = defineEmits<{
  (e: "change", hex: string): void;
}>();

const { t } = useTranslation();

function onChange(color: ColorValue | string) {
  if (typeof color === "string") emit("change", color.replace(/^#/, ""));
  else if (color.rgb) emit("change", color.rgb.replace(/^#/, ""));
  else if (color.auto) emit("change", "000000");
}
</script>
