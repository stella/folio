<!--
  Passage Highlight Overlay (Vue)

  Paints a single persistent, translucent highlight over a text passage a
  consumer opened the document at (a citation chip's quoted passage, a
  find-in-document hit, an agent tool). The highlighted range is resolved in the
  hidden ProseMirror editor and pushed in imperatively via the ref API; this
  overlay projects it onto container-relative rectangles (via core's
  `projectPassage`) and stacks one span per box.

  Port of the React `PassageHighlightOverlay`. The projection returns page-space
  rects, and this overlay sits inside the scaled wrapper of the pages.

  Pointer events stay disabled so the caret, selection, and the editor's own
  handlers keep working through the overlay. The highlight is ephemeral view
  state: the parent (DocxEditor.vue) clears the range on any doc-changing
  transaction and via the explicit clear method, so this overlay never has to
  reason about the document itself.
-->
<template>
  <div
    class="folio-passage-highlight-overlay"
    data-folio-passage-highlight-overlay=""
  >
    <span
      v-for="(rect, idx) in rects"
      :key="`${idx}:${rect.left}:${rect.top}`"
      class="folio-passage-highlight"
      :style="{
        position: 'absolute',
        left: `${rect.left}px`,
        top: `${rect.top}px`,
        width: `${rect.width}px`,
        height: `${rect.height}px`,
      }"
    />
  </div>
</template>

<script setup lang="ts">
import type { Node as PMNode } from "prosemirror-model";
import { onBeforeUnmount, ref, watch } from "vue";

import { createLatestRequestGate } from "@stll/folio-core/controller/latestRequestGate";
import type {
  FlowBlock,
  Layout,
  Measure,
} from "@stll/folio-core/layout-engine/types";
import { onPaintedLayoutChange } from "@stll/folio-core/paged-layout/blockGeometry";
import { projectPassage } from "@stll/folio-core/paged-layout/passageBoxes";

/** Projected rectangle in page space. */
type OverlayRect = { left: number; top: number; width: number; height: number };

const props = defineProps<{
  /** PM range to highlight, or null to paint nothing. */
  range: { from: number; to: number } | null;
  getPagesContainer: () => HTMLElement | null;
  getDoc: () => PMNode | null;
  zoom: number;
  layout: Layout | null;
  blocks: FlowBlock[];
  measures: Measure[];
}>();

const rects = ref<OverlayRect[]>([]);

const requestGate = createLatestRequestGate();
let rafId: number | null = null;

function scheduleProject(): void {
  if (rafId !== null) {
    cancelAnimationFrame(rafId);
  }
  rafId = requestAnimationFrame(() => {
    rafId = null;
    void project();
  });
}

// Until a page far from the view is drawn, the places on it are estimated.
let followed: { container: HTMLElement; stop: () => void } | null = null;
function followPages(container: HTMLElement): void {
  if (followed?.container === container) {
    return;
  }
  followed?.stop();
  followed = {
    container,
    stop: onPaintedLayoutChange(container, () => {
      if (props.range !== null) {
        scheduleProject();
      }
    }),
  };
}

async function project(): Promise<void> {
  const isCurrentRequest = requestGate.begin();
  const range = props.range;
  const pagesContainer = props.getPagesContainer();
  if (range === null || !pagesContainer) {
    rects.value = [];
    return;
  }
  followPages(pagesContainer);
  const boxes = await projectPassage(props.getDoc(), range, {
    pagesContainer,
    layout: props.layout,
    blocks: props.blocks,
    measures: props.measures,
  });
  if (!isCurrentRequest()) {
    return;
  }
  rects.value = boxes.map((rect) => ({
    left: rect.x,
    top: rect.y,
    width: rect.width,
    height: rect.height,
  }));
}

watch(
  () => [props.range, props.zoom, props.layout, props.blocks, props.measures],
  () => scheduleProject(),
  { immediate: true },
);

onBeforeUnmount(() => {
  followed?.stop();
  requestGate.invalidate();
  if (rafId !== null) {
    cancelAnimationFrame(rafId);
    rafId = null;
  }
});
</script>

<style scoped>
.folio-passage-highlight-overlay {
  position: absolute;
  inset: 0;
  pointer-events: none;
}

/* Persistent translucent wash over the highlighted passage. Distinct from the
   yellow paragraph flash and the blue anonymization underline; a soft accent
   fill so the quoted span stays visible while the text underneath stays
   legible. Mirrors React editor.css. */
.folio-passage-highlight {
  --folio-passage-highlight-color: rgba(64, 158, 255, 0.28);
  background-color: var(--folio-passage-highlight-color);
  border-radius: 2px;
  box-shadow: inset 0 0 0 1px
    color-mix(in oklch, var(--folio-passage-highlight-color) 55%, transparent);
}
</style>
