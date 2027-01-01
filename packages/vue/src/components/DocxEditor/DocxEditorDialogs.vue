<!--
  Modal-dialog cluster for DocxEditor — collects the dialogs the editor surfaces
  (find/replace, hyperlink, insert symbol, image properties, page setup, table
  properties, watermark) so the host template does not carry the dialog markup just to
  wire show-flags and close handlers. (Image insertion has no dialog — Insert >
  Image opens the OS file picker directly.)

  Visibility is passed via `v-model:show-*` so the host owns the boolean refs and
  dialogs close themselves through the standard `update:` emit pattern. Action
  emits (`hyperlink-submit`, `page-setup-apply`, `table-properties-apply`,
  `watermark-apply`) bubble up so the host's feature composables keep
  ownership of the document mutations. Inserting a symbol is a callback prop
  instead: the dialog reads what became of the insert.
-->
<template>
  <FindReplaceDialog
    v-if="showFindReplace"
    :is-open="showFindReplace"
    :focus-request="findFocusRequest"
    :search="search"
    @close="emit('update:showFindReplace', false)"
  />

  <HyperlinkDialog
    v-if="showHyperlink"
    :is-open="showHyperlink"
    :view="view"
    :bookmarks="bookmarks"
    @close="emit('update:showHyperlink', false)"
    @submit="(data) => emit('hyperlink-submit', data)"
    @remove="emit('hyperlink-remove')"
  />

  <InsertSymbolDialog
    v-if="showInsertSymbol"
    :is-open="showInsertSymbol"
    @close="emit('update:showInsertSymbol', false)"
    :on-insert="onInsertSymbol"
  />

  <ImagePropertiesDialog
    v-if="showImageProperties"
    :is-open="showImageProperties"
    :view="view"
    :pm-pos="selectedImagePmPos"
    @close="emit('update:showImageProperties', false)"
  />

  <PageSetupDialog
    v-if="showPageSetup"
    :is-open="showPageSetup"
    :section-properties="sectionProperties"
    @close="emit('update:showPageSetup', false)"
    @apply="(props) => emit('page-setup-apply', props)"
  />

  <TablePropertiesDialog
    v-if="showTableProperties"
    :is-open="showTableProperties"
    :current-props="tableProperties"
    @close="emit('update:showTableProperties', false)"
    @apply="(props) => emit('table-properties-apply', props)"
  />

  <SetNumberingValueDialog
    v-if="showNumberingValue"
    :is-open="showNumberingValue"
    @close="emit('update:showNumberingValue', false)"
    @apply="(value) => emit('numbering-value-apply', value)"
  />

  <WatermarkDialog
    v-if="showWatermark"
    :is-open="showWatermark"
    :current-watermark="currentWatermark"
    @close="emit('update:showWatermark', false)"
    @apply="(watermark) => emit('watermark-apply', watermark)"
  />
</template>

<script setup lang="ts">
import type { EditorView } from "prosemirror-view";
import { defineAsyncComponent } from "vue";

import type { DocumentEditOutcome } from "@stll/folio-core/prosemirror/documentEdit";
import type { SectionProperties } from "@stll/folio-core/types/document";
import type { DeepReadonly } from "@stll/folio-core/types/documentModel";
import type { TablePropertiesCommand } from "@stll/folio-core/utils/tableOperations";
import type { Watermark } from "@stll/folio-core/watermark";

import type { UseFindReplaceReturn } from "../../composables/useFindReplace";
import type { HyperlinkSubmitData } from "../../composables/useHyperlinkManagement";

// Each dialog loads the first time it opens and mounts only while open, as
// the React editor's dialogs do: opening a document does not pay for them.
const FindReplaceDialog = defineAsyncComponent(
  () => import("../dialogs/FindReplaceDialog.vue"),
);
const HyperlinkDialog = defineAsyncComponent(
  () => import("../dialogs/HyperlinkDialog.vue"),
);
const ImagePropertiesDialog = defineAsyncComponent(
  () => import("../dialogs/ImagePropertiesDialog.vue"),
);
const InsertSymbolDialog = defineAsyncComponent(
  () => import("../dialogs/InsertSymbolDialog.vue"),
);
const PageSetupDialog = defineAsyncComponent(
  () => import("../dialogs/PageSetupDialog.vue"),
);
const SetNumberingValueDialog = defineAsyncComponent(
  () => import("../dialogs/SetNumberingValueDialog.vue"),
);
const TablePropertiesDialog = defineAsyncComponent(
  () => import("../dialogs/TablePropertiesDialog.vue"),
);
const WatermarkDialog = defineAsyncComponent(
  () => import("../dialogs/WatermarkDialog.vue"),
);

type BookmarkOption = {
  name: string;
  label?: string;
};

defineProps<{
  search: UseFindReplaceReturn;
  view: EditorView | null;
  bookmarks: BookmarkOption[];
  selectedImagePmPos: number | null;
  sectionProperties: DeepReadonly<SectionProperties> | null;
  showFindReplace: boolean;
  findFocusRequest?: number | undefined;
  showHyperlink: boolean;
  showInsertSymbol: boolean;
  showImageProperties: boolean;
  showPageSetup: boolean;
  showTableProperties: boolean;
  showWatermark: boolean;
  showNumberingValue: boolean;
  currentWatermark: DeepReadonly<Watermark> | undefined;
  tableProperties: TablePropertiesCommand;
  onInsertSymbol: (symbol: string) => DocumentEditOutcome;
}>();

const emit = defineEmits<{
  (e: "update:showFindReplace", value: boolean): void;
  (e: "update:showHyperlink", value: boolean): void;
  (e: "update:showInsertSymbol", value: boolean): void;
  (e: "update:showImageProperties", value: boolean): void;
  (e: "update:showPageSetup", value: boolean): void;
  (e: "update:showTableProperties", value: boolean): void;
  (e: "update:showWatermark", value: boolean): void;
  (e: "update:showNumberingValue", value: boolean): void;
  (e: "numbering-value-apply", value: number): void;
  (e: "hyperlink-submit", data: HyperlinkSubmitData): void;
  (e: "hyperlink-remove"): void;
  (e: "page-setup-apply", props: Partial<SectionProperties>): void;
  (e: "table-properties-apply", props: TablePropertiesCommand): void;
  (e: "watermark-apply", watermark: Watermark | undefined): void;
}>();
</script>
