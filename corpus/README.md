# Public DOCX corpus gate

Property tests cover the inputs someone thought to describe. This gate covers
the ones nobody did: thousands of real `.docx` packages from public test
suites, run through folio's entry points and checked against invariants rather
than expected output. A file needs no oracle to be useful, so any package that
opens is evidence.

## Running it

```sh
bun run corpus:fetch          # download the pinned corpus into the cache, relock
bun run corpus:gate           # run every invariant, then ratchet against the baseline
bun run corpus:check          # verify the cached corpus against corpus/sources.lock.json
```

`corpus:gate` takes `--concurrency N` (default 4), `--timeout MS` (per file,
default 300000), `--tiers 1,2` (default 1, see below), `--invariant-budget MS`,
`--file-budget MS`, `--shard k/n`, `--only ID[,ID...]`, `--per-file` and
`--out FILE`.
`report <census.json...>` prints a census without ratcheting it. CI shards four
ways and merges the censuses before the ratchet, because each shard sees only a
subset:

```sh
bun scripts/corpus-gate.ts run --shard 1/4 --out census-1.json
bun scripts/corpus-gate.ts check census-1.json census-2.json census-3.json census-4.json
```

`--only` narrows a run to named files, matching a `<source-id>/<path>` file id
in full or in part, so working on one signature costs seconds rather than the
hour a census takes:

```sh
bun scripts/corpus-gate.ts run --only apache-poi/test-data/document/55733.docx --concurrency 2
```

A pattern that matches no file is an error, not an empty run. A subset census
carries neither the rest of the corpus's signatures nor a baseline entry's file
counts, so `--only` refuses `--check` and `--shard`, and a baseline is never
written from one: measure the subset before and after a fix, then shrink the
affected family's baseline by the difference.

The full invariant proof is manual (`.github/workflows/corpus-proofs.yml`).
It is not part of PR CI: it downloads a hundred megabytes and takes the better
part of an hour. Tier 1 is what the baseline ratchet runs; tier 2 runs in a job
of its own that keeps its census in the job. The nightly
`nightly-corpus-gate.yml` runs edit fuzz instead.

For an editor-only census, select `scope: editor-round-trip` in the Corpus
proofs workflow, or run one complete shard from a clean tracked checkout:

```sh
gh workflow run corpus-proofs.yml --ref BRANCH -f scope=editor-round-trip
bun scripts/corpus-editor-round-trip.ts --shard 1/1 --out editor-census.json
```

The scoped artifact records the measured HEAD, corpus and report-only digests,
and per-file signatures usable by `corpus-diff.ts`. `baseline.files` follows
the family census's count of all checked results; `editorEvaluatedFiles`
counts those that reached the editor. Parser refusals are recorded separately,
and a budget stop or unexplained missing check makes the artifact incomplete.
After merging every complete shard, refresh
`baselines/editor-round-trip.json` and derive the aggregate baseline's
`editor-round-trip` rows from those same entries (without `producers`). Keep
other families' rows and the aggregate `failedFiles` total from the last full
census: a scoped run cannot recompute the union of files failing all families.
The consistency check binds shared row counts across the two files. Scoped
artifacts cannot certify other families and must not be passed to the full
gate's `check` or `write-baseline`.

The 2026-10-23 editor-only measurement used the same pinned corpus and
report-only list on both sides:

| Editor source                                                                        | Files with findings | Checked results | Signatures |
| ------------------------------------------------------------------------------------ | ------------------: | --------------: | ---------: |
| Main `bfb7f2da` ([census](https://github.com/stella/folio/actions/runs/39996748496)) |                 377 |           1,946 |        256 |
| Fix `17e006c6` ([census](https://github.com/stella/folio/actions/runs/39996754047))  |                 318 |           1,946 |        224 |

Both censuses completed all four shards. Of the 1,946 checked results, 1,942
reached the editor and four were parser refusals, identical on both sides.
Per-file comparison found 59 files whose editor findings cleared and no newly
failing files. Two deeper underline-property signatures became visible in a
file that already failed; they remain recorded. These are model differences,
not a count of unusable documents. The aggregate `failedFiles: 646` remains
the older all-family measurement; this editor-only refresh did not remeasure it.

## Edit fuzz corpus run

The nightly edit-fuzz job runs
`bun scripts/corpus-edit-fuzz.ts run --out edit-fuzz.json` over the fetched
tier-1 corpus. It tries three seeded public edits in direct and tracked modes
per parsable document, then checks the consumer requested-outcome oracle,
save/reopen, reject-all, package-part locality and Open XML SDK validity against
the original. A child process has a two-minute document deadline. Findings are
reduced to replay cases.

`edit-fuzz-baseline.json` names each finding by pinned document SHA-256 and
signature, with its cause, a readable diagnostic and a verdict: `defect` in
folio, `check` when the check is wrong, or `unjudged` when no one has said yet.
A new finding fails the run, and so does a recorded one that is gone or a worker
that crashes. Two things are counted instead, and the run fails when a count
rises: what the check cannot model, by kind, and the documents past the
deadline. Those are listed in the summary, and nothing they were recorded for
counts as gone. `bun scripts/corpus-edit-fuzz.ts baseline <reports>` keeps the
causes already written; the check refuses a finding that has none. The workflow
publishes a summary and JSON artifact. Replay a case with
`bun scripts/corpus-edit-fuzz.ts replay --report edit-fuzz.json --case 0`.
For a local sample, add `--sample 12`; `--skip-sdk` is available when .NET 8 is
not installed.

## PDF export audit

The nightly `nightly-corpus-pdf.yml` exports every tier-1 file and fails when an
item of the document is missing from the PDF without a report.
`expected-pdf-drops.json` names the drops that follow from the document itself,
each with its reason, by file hash, page, kind and item. A listed drop the audit
no longer finds fails the run until its entry is removed.

## The invariants

| Invariant           | What must hold                                                                                                                                                          |
| ------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `parse`             | A package a reader can open parses.                                                                                                                                     |
| `fixed-point`       | parse → ProseMirror → repack → parse preserves the visible text and the text-block count. Same equality as `packages/core/src/docx/__tests__/corpusFixedPoint.test.ts`. |
| `repack-validates`  | The package folio just wrote satisfies folio's own package validator.                                                                                                   |
| `style-set-rebuild` | Extracting a document's style set and building a package from it does not panic.                                                                                        |
| `completes`         | The worker answered for the file: it did not die, and it did not answer out of order.                                                                                   |

Each file runs in a child process with a deadline, so an abort is a recorded
finding rather than a lost run. The deadline expiring is recorded under
`performance` instead: a watchdog cannot tell a hung worker from a slow
machine.

`corpus/baseline.json` aggregates gating signatures, including those five.
The remaining gating families also own one baseline file each under
`corpus/baselines/`; re-measuring one updates its own rows in both files.
`performance`, `editor-projection` and `tracked-structure` are measured and
reported but not ratcheted:

| Invariant             | What must hold                                                                                                                                                                                                                                                                                                                                                                                                                        |
| --------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `reserialize`         | With every rebuildable capture removed, so the real serializers run for every block, the saved package parses back to the same model. A difference here is a serializer defect verbatim replay hides.                                                                                                                                                                                                                                 |
| `editor-round-trip`   | Document → `toProseDoc` → `fromProseDoc` → save → parse preserves the whole normalised model, not only the visible text and block count `fixed-point` checks.                                                                                                                                                                                                                                                                         |
| `editor-projection`   | The same pipeline with reuse declined (`fromProseDoc(pm, base, { stylesheetSource: { type: "package" }, reuse: "none" })`), so every record is rebuilt from ProseMirror. Report-only until its first full-corpus baseline. See [Why `editor-projection` exists](#why-editor-projection-exists).                                                                                                                                       |
| `op-inverse`          | Seeded operation sequences and their captured inverses restore exact model records and serialized package parts. Fixed-zero gate.                                                                                                                                                                                                                                                                                                     |
| `op-locality`         | Generated operations leave undeclared paragraphs, containers, and unrelated serialized package parts unchanged. Fixed-zero gate.                                                                                                                                                                                                                                                                                                      |
| `edit-locality`       | One character inserted in the first non-empty body paragraph changes that paragraph and nothing else: no other block's model, no part outside the body.                                                                                                                                                                                                                                                                               |
| `save-idempotence`    | Saving is a fixed point after the first normalising save. Every part is byte-stable from the second save on.                                                                                                                                                                                                                                                                                                                          |
| `schema-validity`     | A part folio rebuilds gains no schema violation it did not arrive with, against `specifications/generated/docx-transitional-schema.gen.json`.                                                                                                                                                                                                                                                                                         |
| `pipeline-totality`   | Layout, display list, markdown, the agents snapshot and the comparison engine as self-diff each run without throwing, and `compare(x, x)` reports no changes.                                                                                                                                                                                                                                                                         |
| `pdf-export`          | The PDF export completes, and every picture, shape and text run the layout places is drawn in the display list and in the PDF's content streams, or a reported failure (`unsupported`) of a construct that can drop it names that item. A layout with no pages, a fragment without a block, or a page of content no item covers fails. Fixed-zero gate; runs nightly on its own (`nightly-corpus-pdf.yml`).                           |
| `kernel-differential` | The Rust kernel (`crates/docx-kernel` through `@stll/docx-core/projection`) and the TypeScript parser agree on the facts they both produce.                                                                                                                                                                                                                                                                                           |
| `tracked-structure`   | For a package with tracked changes, accepting and rejecting every one keeps the structure the raw XML has in that view: tables and nesting, rows, the cell grid, which paragraph sits in which cell, section breaks, fields, content controls, text boxes, notes and range anchors. Read by `test/consumer-scenarios/support/structure-signature.ts`, independent of folio's model. Report-only until its first full-corpus baseline. |
| `performance`         | Report-only. Records which files cost more than ten times what the corpus costs at their size, in parse time or in peak resident set, and which stages overran their per-file budget. See [The cost baseline](#the-cost-baseline).                                                                                                                                                                                                    |

### Gating and report-only families

Every family is classified `gating`, `zero`, or `report-only` in `CORPUS_FAMILY_GATING`
(`scripts/lib/corpus-invariants/contract.ts`), a total map over the family
union, so a family added later cannot arrive without that decision.

`performance` is report-only. Its verdicts are still wall-clock comparisons,
and the ratchet is exact in both directions, so a baseline measured on a loaded
machine would fail a quiet run and a baseline measured idle would fail a busy
one. Its findings are measured, written to the census and printed in the report
with the slowest files per stage; they own no baseline file and are never
compared. The per-file watchdog reports under `performance` for the same
reason: its expiry cannot tell a hung worker from a slow machine.

What the family no longer does is compare against a constant. It prices each
file against the corpus and against a reading of the machine taken beside it;
see [The cost baseline](#the-cost-baseline). Timing is recorded, not ratcheted.
Deterministic performance guards are separate work.

`editor-projection` is report-only for a different and temporary reason. A
family's first baseline has to be measured over the whole tier-1 corpus, and
only the nightly runs that; one written from a `--only` run would record counts
that are low because of the selection, which the next full run reads as a
regression. Baking it is two steps: dispatch the nightly on the branch, then in
one pull request flip `CORPUS_FAMILY_GATING` to `gating` and run
`write-baseline` over that night's censuses, which is the order the code
requires — `write-baseline` writes a file only for a gating family. Until then
the family's findings are in the census and in the report and in no baseline,
so a nightly on this branch moves no committed number.

### Truncated files

A per-file budget can stop a file's run part-way, and which invariants got to
run then depends on how busy the machine was. Such a file is `truncated`: it
contributes **no** gating findings at all, including the ones it produced
before the budget ran out, because a slower run would have stopped sooner and
reported fewer. Its timing findings are kept, it is counted, and it is listed
in the report under its own heading with the stage it stopped at.

The rule is structural rather than remembered: `CensusBuilder.add` takes a
`CorpusFileResult` (`complete` | `truncated` | `report-only` | `not-a-docx`)
and reads it with an exhaustive switch, so a result kind added later has to
state whether its findings gate.

Whether a file truncates depends on how loaded the machine was, so truncation
may not decide what is compared. Any file that stops at a budget without being
named in `corpus/report-only-files.json` makes the whole run degraded: it is
not compared, `write-baseline` refuses it, and the message names the file and
the stage. There is no tolerated share.

### Report-only files

`corpus/report-only-files.json` names the files whose findings are measured and
never gated, each with the sha256 the corpus lock records and a reason. A listed
file is still fetched, run and timed — its cost stays in the `performance`
family and in the report — but it contributes no gating finding whether it
finished or stopped at a budget. That is the only way out of the gating set, so
the set of files the ratchet compares is committed data rather than a function
of the clock.

An entry must name a file the lock still carries, with those bytes, or the gate
fails: an exemption is granted for a file, not for a path, and a repin that
replaces the content is reviewed again. Both the core baseline and each family
baseline record the digest of the list they were measured under; while it
differs, a signature that shrank or vanished is reported as kept rather than
ratcheted down, since a listing can only remove evidence. Growth still fails.

The nightly raises the budgets far above what the corpus needs (120s per
invariant, 600s per file, a 900s worker deadline) so that on CI the only files
that can reach a budget are the listed ones.

### The cost baseline

Milliseconds per megabyte assumes parse cost passes through the origin, and it
does not: opening a package, reading its styles and its theme, and building an
empty document cost the same tens of milliseconds whether the body is one
paragraph or ten thousand. Dividing that fixed cost by a small file's
megabytes produces an enormous rate, so a single median over the corpus mixes
two populations — small files priced mostly by overhead, large files priced
mostly by content — and settles between them, too high to catch a quadratic
path in a large file and too low to leave a small one alone.

The baseline is therefore affine, `parseMs ≈ intercept + slope · bytes`, fitted
by the median of pairwise slopes so the outliers being hunted cannot drag it
towards themselves. A file's verdict is how many times its own prediction it
cost, which no longer depends on its size. Peak resident set is fitted and
judged the same way but separately, because memory amplification and slowness
are different defects: a package that parses at corpus speed while leaving the
worker holding a gigabyte is a finding the time rule would never report.

#### The load guard

Pricing a file against the corpus takes its size out of the verdict. It does
not take the machine out. A run takes minutes, a shared machine does not stay
still for minutes, and the fit is one line through the whole census: a file
parsed during a spike is compared against a baseline set mostly by files parsed
while things were quiet. The same file then passes on one run and fails on the
next with nothing changed, which is the flap that kept this family
report-only.

Load that is _uniform_ is already handled, because a machine twice as slow
moves every file and the baseline together and the ratio does not move. Load
that _drifts_ is what needs a reading, so each file carries one:
`scripts/lib/corpus-reference.ts` parses a fixed synthetic package in the
worker process immediately before the file, and that timing is the machine at
that moment. `normalizeForLoad` scales each file's parse by how far its
reference sat from the run's median reference, which removes the drift and
leaves the number in milliseconds. Peak resident set is left alone: it is a
quantity of memory, not a rate, and another process being busy does not inflate
it.

Past some point a machine is too loaded for any of this to mean anything.
When the run's median reference exceeds `MAX_REFERENCE_MS`, the family reports
`degraded` and produces no verdicts at all, naming the reason. A degraded run
is neither a pass nor a failure: it is the family declining to report, which is
the only honest answer when the timings priced the box rather than the code.
A file with no reference reading — one that failed before the reference was
taken — is declined individually for the same reason.

### Why `reserialize` exists

folio replays captured bytes rather than re-serializing what nobody edited: a
paragraph's `w:pPr`, a table's properties, a header's whole part, a drawing, a
content control's properties. Each has its own capture slot and its own
fingerprint gate. So a round trip over an untouched document exercises the
capture machinery, not the serializers, and a serializer that writes `left`
where the source said `start` passes every other invariant here. Every edited
document takes the serializer path, so those defects are live for users and
invisible to a gate that only round-trips.

Only slots the model can rebuild are stripped. A `preserveOnly` drawing and a
shape's fill or outline markup have no model behind them: their captured XML is
the content, and removing it would test deletion.

### Why `editor-projection` exists

`editor-round-trip` runs `parse → toProseDoc → fromProseDoc(pm, base, { stylesheetSource: { type: "package" } }) → save →
parse` and compares against the parse. `fromProseDoc` rebuilds every record out
of ProseMirror today, so that pipeline measures the projection. It will stop.
Once a record the editor did not change may come back from the base document by
reference, a round trip over an untouched package returns blocks that are `===`
their base, and what is left is a plain repack — the leg `reserialize` already
measures separately. The number would collapse and read as a fix while a field
`toProseDoc` cannot carry was still lost for every edited paragraph.

So `editor-projection` runs the same pipeline with the reuse declined, the way
`reserialize` strips the capture slots so the serializers must run. Once reuse
lands, `editor-round-trip` measures the merge; `editor-projection` measures the
projection. Until it lands the two legs are the same measurement, which is why
the family is added now: an instrument has to be in place before the thing it
measures can be taken away.

`fromProseDoc`'s `reuse` option is what the leg forces. It is a total union,
`"none" | "matched"`, and `"matched"` panics until it is implemented rather than
falling back to a rebuild: a caller that asked for a merge and silently got a
rebuild would be told the projection is lossless when it is the merge that is.

### A duplication to remove

The model projection the new invariants compare against
(`scripts/lib/corpus-invariants/model-equality.ts`) restates the one
`packages/core/src/docx/saveEquivalence.property.test.ts` defines, because that
one is test-local and not importable. Two hand-maintained copies of an equality
are a drift hazard: a normalisation added to one and not the other turns into a
census of phantom defects. The projection wants a single owner in
`packages/core` that both the property test and the gate import. That is a
change to a published package, so it is named here rather than smuggled in.

### Operation invariants

`op-inverse` applies deterministic generated operation sequences and verifies that
replaying their inverses restores the original document and serialization.
`op-locality` checks that serialized blocks outside each operation’s touched set
remain unchanged. Both run in the nightly invariant shards and gate at zero:
findings cannot be admitted by baseline updates, dispositions, or report-only
file entries. A skipped run remains degraded under the corpus budget rules.

### Budgets

`--invariant-budget MS` (default 30000) and `--file-budget MS` (default 120000)
are advisory. Nothing can interrupt a synchronous serializer mid-call, so an
overrun is recorded as a `performance` finding after the fact and the file's
remaining invariants are skipped rather than silently passing. The worker
deadline (`--timeout`) is still the only hard stop, and its expiry truncates
the file for the same reason a budget does: it cannot tell a hung worker from
a slow machine.

### Producers

Every failure signature reports which producers trigger it, read from the
extended-properties part's `Application` and `AppVersion` plus two structural
tells: Word Online names the main part `word/document2.xml`, and a package
without that part at all was built by a library from nothing. Nothing else in
`docProps` is read; the core properties carry author names and the gate has no
business looking at them. A signature confined to one producer names that
producer's quirk; one spread across Word, LibreOffice and a generator names
something folio gets wrong about the format.

## What counts as a `.docx`

Public suites carry files that are `.docx` only by name. The gate classifies
those out before any invariant runs, and it does so independently of folio: it
reads the container, finds the main part through the package relationship (not
by the conventional `word/document.xml` path — Word Online writes
`word/document2.xml`), and requires a well-formed `w:document` root in a
Transitional or Strict WordprocessingML namespace. Reasons are reported
separately (`encrypted-package`, `unreadable-archive`, `not-an-opc-package`,
`not-a-wordprocessing-package`, `malformed-document-xml`, `not-a-zip`,
`ole-compound-file`) with up to three example files each, so a misclassification
is visible in the census instead of quietly shrinking the corpus.

Everything else is in scope, including packages a strict validator would
reject. Word accepts those, so folio must too.

## Signatures and the baseline

A failure's signature is the invariant, the failure message with every per-file
particular erased (paths, identifiers, counts), and the innermost folio stack
frame. Two files with the same signature are the same defect.

A compared value reaches a message only as a token the format itself defines;
everything else is reported by shape (`"<path>"`, `"<id>"`, `"<string>"`, with
the sides labelled `A` and `B` when both reduce to the same shape). The token
vocabulary is derived, not written down: every enumeration member of
`specifications/generated/docx-transitional-schema.gen.json`, plus every string
value of the `as const` records `@stll/docx-core/model` exports. That is what
keeps a corpus document's text, its authors and its file names out of a
committed baseline, and what keeps a row from moving when a fixture's wording
does.

A model path names the kind it steps into at every array segment, so
`content[paragraph].content[run].preservedAttributes` says which element held
the loss rather than only which field it was. `type` is an ordinary key and a
package folio did not write can carry any string under it, so a segment names a
kind only when the model declares it and leaves the segment bare otherwise; the
closed set is derived from `packages/docx-core/src/model` by
`scripts/corpus-model-discriminators.test.ts`. A `Section` has no
discriminator, so `sections[]` stays bare, and so does the row for an array
whose length changed: a length belongs to the array, not to any one element.

A message is capped. Naming the carriers made paths long enough to hit that cap
often, and nesting is unbounded — a table inside a cell inside a table — so no
cap makes a long path go away. What a cap decides is which end survives, and
the end that names the defect is the carrier and the field, which sit at the
leaf. A path too long for the cap therefore keeps its head and its leaf and
drops the middle, spelled `…`, which reads as the `**` a disposition pattern
already writes.

The three invariants that compare packages report **every** distinct difference
a file exhibits, not the first. Reporting only the first made the ratchet punish
fixes: removing one loss revealed the next, which the baseline had never seen
and the gate failed as a new defect. A file reports at most 64 distinct
differences per invariant and then says how many it dropped, so one pathological
package cannot become the census. Since a file can now report several signatures
per invariant, `corpus:minimize` takes `--signature <text>` to choose which one
to shrink towards.

`corpus/baseline.json` records how many files each known signature affects, and
may only shrink. The gate fails on a new signature, on a signature that gained
files, on a signature that lost files without the baseline being rewritten, and
on a baseline entry nothing reproduces any more. It is bound to the lock digest
of the corpus it was measured over, so repinning a source forces an explicit
refresh:

```sh
bun scripts/corpus-gate.ts write-baseline census.json
```

The ratchet needs the corpus, so it runs nightly and no pull request compares
the numbers. Pull-request CI runs the cheap question instead, over committed
files alone:

```sh
bun run check:corpus-baselines
```

It fails on a row whose `signature` disagrees with its own fields, a duplicate
or unsorted row, a row recording no files, a row whose family does not own the
file it sits in, a family row and the aggregate disagreeing about a count, a
signature that is both a defect and an expected refusal, a disposition entry
missing a reason, a contract citation or a removal condition or claiming a
signature the refusal list already claims, a baseline measured
over a lock or a report-only list the repository no longer carries, and a
report-only exemption naming a file the lock dropped or repinned. It downloads
nothing and answers in milliseconds, so a corpus-only change is no longer a
change nothing reads.

## Expected refusals

Not every failing file is a defect. Some are packages folio deliberately
declines, as typed errors with a stated reason: a part nested past the depth
bound, markup the resource preflight cannot scan safely. Those signatures live
in `corpus/expected-refusals.json`, each with the reason folio refuses it, and
the baseline is then a list of defects alone.

The list is hand-written, because a reason is a decision a person makes.
`write-baseline` refreshes the counts and touches nothing else, and those
counts ratchet the way the baseline does: a refusal that spreads to more files
is a finding, and one that stops reproducing must be removed. Promoting a
signature means adding its `signature` and `reason` to the file and rerunning
`write-baseline`.

Caveat: a `panic()` in tail position has no folio frame in the stack — the
engine eliminates the call — so those signatures carry `-` and are identified by
their message alone.

## Known dispositions

A refusal is a package folio declines. A **disposition** is the opposite case:
folio parsed the file, built the model, and lost a field on a leg
`docs/container-contract.md` already decided has no carrier yet. Those rows are
not unexamined defects, and reading them as such makes the defect list longer
than it is and buries a regression among rows nobody intends to fix.

`corpus/expected-dispositions.json` names them. Each entry states what it
claims, in a reviewer's own words why, where the contract says so, and what
would retire it:

| Field              | What it holds                                                           |
| ------------------ | ----------------------------------------------------------------------- |
| `id`               | A stable handle, so a report and a review name the same decision        |
| `match`            | An exact `signature`, or a `path` pattern plus the invariants it binds  |
| `reason`           | Why this loss is the contract working                                   |
| `contract`         | Where `docs/` states it                                                 |
| `removalCondition` | What has to exist before the entry is deleted rather than carried       |
| `fileHits`         | Machine-refreshed by `write-baseline`; everything above is hand-written |

A `path` pattern reads the model path a difference message carries, with `**`
standing for any run of segments, so one entry claims an owner rather than the
rows one wave of the corpus happened to produce. An array segment names the
kind it steps into, and a pattern says which kind it means:

| Segment        | What it claims                                        |
| -------------- | ----------------------------------------------------- |
| `content[run]` | Only runs                                             |
| `content[*]`   | Any element of a `content` array                      |
| `content[]`    | Only elements the model gives no `type` discriminator |

Naming the owner is what makes a claim exact:
`package.**.content[run].preservedAttributes` claims a run's attribute
remainder and leaves a paragraph's, which is a live defect, alone at every
depth. A kind the model does not declare is refused where the file is read,
because a pattern that names none claims nothing and would only surface a
nightly later as an entry to delete.

The check reports matched rows under their own heading with counts, never
silently, and ratchets them: growth fails, because growth means the class
widened past the decision; a shrink has to be written down; and an entry
nothing matches any more fails until it is deleted. Both sides of every
comparison drop the matched rows at once, so entries can land before the
baselines are re-measured — the rows stay in the committed baselines, nothing
reads them as resolved, and the next `write-baseline` drops them because the
census it writes from no longer carries them.

## Attributing a change to files

The census keeps three example files per signature, which is the right size for
a report and useless for a differential: when a row grows by a hundred files
between two commits, an example names none of them. `--per-file` adds the whole
mapping to the census, one row per file per family, and `corpus-diff.ts` reads
two of them:

```sh
bun scripts/corpus-gate.ts run --shard 1/4 --per-file --out before-1.json
bun scripts/corpus-diff.ts --before before-1.json --after after-1.json
```

Both sides need `--per-file`; a census without it is refused rather than read
as an empty side. The report is per family: `INTRODUCED` for a signature only
the later run has, `FIXED` for one only the earlier run has, and `REACHED-NOW`
for one whose file set moved, each naming the files that arrived and left. The
nightly passes `--per-file`, so its census artifacts are already comparable
against a later run's. The rows add roughly 1.5 MB across tier 1, spread over
four shard artifacts, and nothing ratchets against them.

## Turning a failure into a synthetic seed

The corpus finds defects; it does not own regressions. A corpus file is
third-party content and cannot be committed, so the workflow is:

1. Minimise the file. Delta debugging over package parts, then over XML
   elements, keeping only what still fails with the same signature:

   ```sh
   bun run corpus:minimize apache-poi/test-data/document/55733.docx \
     --invariant style-set-rebuild
   ```

   A file that fails one invariant in several ways needs `--signature <text>`
   as well; without it the search shrinks towards the first failure, which is a
   choice nobody made. Any text the wanted signature contains will do, and an
   ambiguous selector is refused with the candidates named.

   Output goes to the cache (`minimized.docx`, `document.xml`, `summary.json`),
   never the repository.

2. Read `document.xml` and `summary.json` and name the construct: a reserved
   value, an element Word accepts that folio rejects, a part that had to be
   absent.

3. Write a **synthetic** `fast-check` property in the owning package that
   generates that construct, and a synthetic fixture if the property cannot
   express it. `packages/core/src/docx/styleNumberingReferences.property.test.ts`
   is the shape to copy.

4. Fix the defect, rerun the gate, and rewrite the baseline down.

## Licensing and the never-commit rule

**No corpus content is ever committed.** Files are fetched into
`~/.cache/folio-corpus` (override with `FOLIO_CORPUS_CACHE`), which must resolve
outside the repository or the tooling refuses to run. Minimised reproductions
are still third-party content and go to the cache too.

`corpus/sources.json` pins each source to a repository, a commit, a tree, the
`*.docx` sub-paths to take, and an SPDX licence that was read and confirmed.
Every source declares `redistribution: "cache-only"`; a source whose
`auditStatus` is not `reviewed` is refused at load. `corpus/sources.lock.json`
is committed and carries relative paths, SHA-256 digests and byte counts only —
no content — which is what makes a run reproducible and what CI keys its cache
on.

### Tiers

A tier records where a source runs. Nothing is redistributed from any tier.

`--tiers 1` is the default and the only selection pull-request CI runs.
`--tiers 1,2` runs locally and in the nightly workflow. The tier selection is
part of the digest a baseline is bound to, so a tier-2 run can never be compared
against the tier-1 baseline by accident, and adding a tier-2 source leaves the
tier-1 baseline valid.

**Tier 1.** Pull-request CI and the nightly run.

| Source                              | Licence             |
| ----------------------------------- | ------------------- |
| `apache/poi`                        | Apache-2.0          |
| `apache/tika`                       | Apache-2.0          |
| `sergey-tihon/Clippit`              | MIT                 |
| `VolodymyrBaydalka/docxjs`          | Apache-2.0          |
| `guigrpa/docx-templates`            | MIT                 |
| `ShayHill/docx2python`              | MIT                 |
| `plutext/docx4j`                    | Apache-2.0          |
| `open-xml-templating/docxtemplater` | MIT OR GPL-3.0-only |
| `dolanmiu/docx`                     | MIT                 |
| `mwilliamson/mammoth.js`            | BSD-2-Clause        |
| `nolze/msoffcrypto-tool`            | MIT                 |
| `nissl-lab/NPOI`                    | Apache-2.0          |
| `harshankur/officeParser`           | MIT                 |
| `OfficeDev/Open-Xml-PowerTools`     | MIT                 |
| `dotnet/Open-XML-SDK`               | MIT                 |
| `python-openxml/python-docx`        | MIT                 |

**Tier 2.** The nightly run only.

| Source                          | Licence          |
| ------------------------------- | ---------------- |
| `LibreOffice/core`              | MPL-2.0          |
| `jgm/pandoc`                    | GPL-2.0-or-later |
| `elapouya/python-docx-template` | LGPL-2.1-only    |

`LibreOffice/core` is by a wide margin the richest set of real-world quirk
reproductions that exists, and the most producer-diverse: it more than doubles
the corpus on its own.

**Tier 3, large crawl-derived, local sampling only.** Nothing qualifies. The
Apache Tika regression corpus (`corpora.tika.apache.org`, the documented
Common Crawl and govdocs1-derived set) no longer resolves: the DNS record is
gone, confirmed against a public resolver and over DNS-over-HTTPS with working
controls alongside. It is not a fetch worth retrying, and no other
crawl-derived set was scraped.

Not included: ONLYOFFICE (four `.docx` between its repositories),
`CollaboraOnline/online` (no `.docx`; the mirror that has them is a LibreOffice
copy and so redundant), `apache/openoffice` (no `.docx`; it predates OOXML test
corpora), and the Aspose and GroupDocs sample repositories.

## Adding a source

1. Read the SPDX identifier from the repository's own licence file rather than
   from GitHub's detected label, which disagreed with the file in four of the
   repositories surveyed for this corpus.
2. Add an entry to `corpus/sources.json`, sorted by id, with the commit and tree
   object IDs, `*.docx` sub-path patterns, a `tier` and a `tierReason` in your
   own words.
3. `bun run corpus:fetch`, then rerun the gate and
   `write-baseline`: new files change the lock digest, so the baseline must be
   re-measured.

Operation sequences start from the public operations seed contract: unique paragraph ids and normalized empty inline records. Byte checks compare uncompressed parts of a control save of that seeded model; ZIP metadata and pre-existing save normalization are outside the operation being measured. Each file runs three byte-seeded sequences of twelve candidate edits, mixing direct and tracked modes. Unsupported candidates may refuse; accepted edits and their inverse primitives are checked. The generator role map requires a decision for every operation schema member.
