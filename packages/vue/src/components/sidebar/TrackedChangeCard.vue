<!--
  Mirror of packages/react/src/components/sidebar/TrackedChangeCard.tsx.
  Same chrome (collapsed/expanded), same author/date layout,
  insertion/deletion/replacement formatting, accept/reject icon
  buttons in expanded state.

  Some labels remap to existing flat catalog keys: common.accept ->
  acceptChange, common.reject -> rejectChange, trackedChanges.added ->
  inserted, trackedChanges.deleted -> deleted.
-->
<template>
  <div
    class="tc-card"
    :class="{ 'tc-card--expanded': expanded }"
    @click="$emit('click')"
    @mousedown.stop
  >
    <div class="tc-card__head">
      <Avatar :name="authorName" :size="32" />
      <div class="tc-card__author-block">
        <div class="tc-card__author">{{ authorName }}</div>
        <div v-if="change.date" class="tc-card__date">
          {{ formatDate(change.date) }}
        </div>
      </div>
      <div v-if="expanded" class="tc-card__actions">
        <button
          class="tc-card__icon-btn"
          :aria-label="t('acceptChange')"
          v-bind="
            change.heldByLock?.accept
              ? { 'aria-disabled': 'true' }
              : { title: t('acceptChange') }
          "
          @click.stop="onAccept"
        >
          <MaterialSymbol name="check" :size="20" />
          <ControlReasonHint
            v-if="change.heldByLock?.accept"
            :reason="t('trackedChanges.heldByLock')"
          />
        </button>
        <button
          class="tc-card__icon-btn"
          :aria-label="t('rejectChange')"
          v-bind="
            change.heldByLock?.reject
              ? { 'aria-disabled': 'true' }
              : { title: t('rejectChange') }
          "
          @click.stop="onReject"
        >
          <MaterialSymbol name="close" :size="20" />
          <ControlReasonHint
            v-if="change.heldByLock?.reject"
            :reason="t('trackedChanges.heldByLock')"
          />
        </button>
      </div>
    </div>

    <div class="tc-card__body">
      <template v-if="change.type === 'replacement'">
        {{ t("trackedChanges.replaced") }}
        <span class="tc-card__deleted"
          >&quot;{{ truncateText(change.deletedText || "") }}&quot;</span
        >
        {{ t("trackedChanges.with") }}
        <span class="tc-card__inserted"
          >&quot;{{ truncateText(change.text) }}&quot;</span
        >
      </template>
      <template v-else-if="change.type === 'paragraphMarkInsertion'">
        {{ t("revisions.paragraphMarkInserted")
        }}<template v-if="change.text"
          >:
          <span class="tc-card__inserted"
            >&quot;{{ truncateText(change.text) }}&quot;</span
          ></template
        >
      </template>
      <template v-else-if="change.type === 'paragraphMarkDeletion'">
        {{ t("revisions.paragraphMarkDeleted")
        }}<template v-if="change.text"
          >:
          <span class="tc-card__deleted"
            >&quot;{{ truncateText(change.text) }}&quot;</span
          ></template
        >
      </template>
      <template v-else-if="propertyRevision">
        <span
          v-if="propertyRevision.shape === 'label-only'"
          class="tc-card__changed"
          >{{ propertyRevision.label }}</span
        >
        <template v-else
          >{{ propertyRevision.label
          }}<template v-if="change.text"
            >:
            <span class="tc-card__changed"
              >&quot;{{ truncateText(change.text) }}&quot;</span
            ></template
          ></template
        >
      </template>
      <template v-else-if="change.type === 'runPropertiesChanged'">
        {{ t("revisions.runPropertiesChanged")
        }}<template v-if="change.text"
          >:
          <span class="tc-card__changed"
            >&quot;{{ truncateText(change.text) }}&quot;</span
          ></template
        >
      </template>
      <template v-else-if="change.type === 'rowInserted'">
        <span class="tc-card__inserted">{{ t("revisions.rowInserted") }}</span>
      </template>
      <template v-else-if="change.type === 'rowDeleted'">
        <span class="tc-card__deleted">{{ t("revisions.rowDeleted") }}</span>
      </template>
      <template v-else-if="change.type === 'cellInserted'">
        <span class="tc-card__inserted">{{ t("revisions.cellInserted") }}</span>
      </template>
      <template v-else-if="change.type === 'cellDeleted'">
        <span class="tc-card__deleted">{{ t("revisions.cellDeleted") }}</span>
      </template>
      <template v-else-if="change.type === 'cellMerged'">
        <span class="tc-card__changed">{{ t("revisions.cellMerged") }}</span>
      </template>
      <template v-else-if="change.type === 'tableInserted'">
        <span class="tc-card__inserted">{{
          t("revisions.tableInserted")
        }}</span>
      </template>
      <template v-else-if="change.type === 'tableDeleted'">
        <span class="tc-card__deleted">{{ t("revisions.tableDeleted") }}</span>
      </template>
      <template v-else>
        {{ added ? t("inserted") : t("deleted") }}
        <span :class="added ? 'tc-card__inserted' : 'tc-card__deleted'">
          &quot;{{ truncateText(change.text) }}&quot;
        </span>
      </template>
    </div>

    <!-- Threaded replies + reply input — mirrors React
         TrackedChangeCard.tsx. Replies are child comments keyed by
         parentId === revisionId. -->
    <ReplyThread :replies="replies" :is-expanded="expanded" />

    <ReplyInput
      v-if="expanded"
      @submit="(text: string) => $emit('reply', change.revisionId, text)"
    />
  </div>
</template>

<script setup lang="ts">
import { computed } from "vue";

import type { PropertyRevisionCarrier } from "@stll/folio-core/prosemirror/revisionCarriers";
import type { Comment } from "@stll/folio-core/types/content";

import { useTranslation } from "../../i18n";
import ControlReasonHint from "../ControlReasonHint.vue";
import MaterialSymbol from "../ui/MaterialSymbol.vue";
import Avatar from "./Avatar.vue";
import ReplyInput from "./ReplyInput.vue";
import ReplyThread from "./ReplyThread.vue";
import type { TrackedChangeEntry } from "./sidebarUtils";
import { formatDate, truncateText } from "./sidebarUtils";

const { t } = useTranslation();

// `replies` is always supplied by UnifiedSidebar (`item.replies ?? []`),
// matching the sibling CommentCard. Required, like React's TrackedChangeCard.
const props = defineProps<{
  change: TrackedChangeEntry;
  expanded: boolean;
  replies: readonly Comment[];
}>();

const emit = defineEmits<{
  (e: "click"): void;
  (e: "accept-by-id", revisionId: number): void;
  (e: "reject-by-id", revisionId: number): void;
  (e: "reply", revisionId: number, text: string): void;
}>();

// A custom XML element's own tags read as the content they wrap does.
const added = computed(
  () =>
    props.change.type === "insertion" ||
    props.change.type === "customXmlInserted",
);

const authorName = computed(
  () => props.change.author || t("trackedChanges.unknown"),
);

/**
 * How each tracked property revision reads on a card: a paragraph's quotes the
 * text it changed, a table's names the element alone. Total over the carriers
 * the core site table defines, so a revision the model gains gets a label here
 * rather than falling through to the inserted/deleted branch.
 */
const PROPERTY_REVISION_CARDS = {
  paragraphPropertiesChanged: {
    shape: "with-text",
    key: "revisions.paragraphPropertiesChanged",
  },
  sectionPropertiesChanged: {
    shape: "with-text",
    key: "revisions.sectionPropertiesChanged",
  },
  tablePropertiesChanged: {
    shape: "label-only",
    key: "revisions.tablePropertiesChanged",
  },
  tablePropertyExceptionsChanged: {
    shape: "label-only",
    key: "revisions.tablePropertyExceptionsChanged",
  },
  rowPropertiesChanged: {
    shape: "label-only",
    key: "revisions.rowPropertiesChanged",
  },
  cellPropertiesChanged: {
    shape: "label-only",
    key: "revisions.cellPropertiesChanged",
  },
} as const satisfies Record<
  PropertyRevisionCarrier,
  { shape: "with-text" | "label-only"; key: string }
>;

const propertyRevision = computed(() => {
  const cards: Record<
    string,
    (typeof PROPERTY_REVISION_CARDS)[PropertyRevisionCarrier] | undefined
  > = PROPERTY_REVISION_CARDS;
  const card = cards[props.change.type];
  return card ? { shape: card.shape, label: t(card.key) } : null;
});

// Dispatch by `revisionId` whenever the host wired the by-id channel.
// Walks every id the card represents: the primary, the replacement's
// distinct insertion id, plus any ids the extractor merged in via
// (author, date) coalescing.
function allRevisionIds(): number[] {
  const ids = new Set<number>([props.change.revisionId]);
  if (
    props.change.type === "replacement" &&
    props.change.insertionRevisionId != null
  ) {
    ids.add(props.change.insertionRevisionId);
  }
  for (const id of props.change.coalescedRevisionIds ?? []) ids.add(id);
  return [...ids];
}

function onAccept() {
  if (props.change.heldByLock?.accept) return;
  for (const id of allRevisionIds()) emit("accept-by-id", id);
}

function onReject() {
  if (props.change.heldByLock?.reject) return;
  for (const id of allRevisionIds()) emit("reject-by-id", id);
}
</script>

<style scoped>
.tc-card {
  padding: 8px 10px;
  border-radius: 8px;
  background: var(--doc-card);
  cursor: pointer;
  box-shadow: var(--doc-card-shadow);
  margin-bottom: 6px;
  transition:
    box-shadow 0.15s ease,
    background-color 0.15s ease,
    padding 0.15s ease;
}
.tc-card--expanded {
  padding: 10px 12px;
  background: var(--doc-surface);
  box-shadow: var(--doc-card-shadow-strong);
}
.tc-card__head {
  display: flex;
  align-items: flex-start;
  gap: 10px;
}
.tc-card__author-block {
  flex: 1;
  min-width: 0;
}
.tc-card__author {
  font-size: 13px;
  font-weight: 600;
  color: var(--doc-text);
}
.tc-card__date {
  font-size: 11px;
  color: var(--doc-text-muted);
}
.tc-card__actions {
  display: flex;
  gap: 4px;
  margin-top: 2px;
}
.tc-card__icon-btn {
  background: none;
  border: none;
  cursor: pointer;
  padding: 4px;
  color: var(--doc-text-muted);
  display: flex;
  border-radius: 50%;
}
.tc-card__icon-btn:hover:not(:disabled):not([aria-disabled="true"]) {
  background: var(--doc-shadow-subtle);
}
.tc-card__icon-btn:disabled,
.tc-card__icon-btn[aria-disabled="true"] {
  cursor: not-allowed;
  opacity: 0.4;
}
.tc-card__body {
  font-size: 13px;
  line-height: 20px;
  color: var(--doc-text);
  margin-top: 6px;
}
.tc-card__deleted {
  color: var(--doc-error);
  font-weight: 500;
}
.tc-card__inserted {
  color: var(--doc-success);
  font-weight: 500;
}
.tc-card__changed {
  color: var(--doc-text-muted);
  font-weight: 500;
}
</style>
