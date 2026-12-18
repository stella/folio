# Cross-language parse benchmark

Compare folio with python-docx on demand. The in-process JS suite in the
parent directory tracks folio regressions separately.

## Run

```sh
# Optional Python comparison
pip install python-docx
bun benchmarks/cross-language/run.ts
```

Each parser times 20 parses of each fixture from `tests/visual/fixtures`.
The runner reports the median time per parse in milliseconds. If Python
or python-docx is unavailable, the runner prints a warning and continues
with folio.

The libraries do different amounts of work. Folio builds an editable
document model. Python-docx loads a lazy `lxml` element tree.

## Historical measurements

These Apple silicon measurements include the retired docx-rs benchmark.
The current runner produces only the folio and python-docx columns.
Times are median milliseconds per parse.

| fixture | folio · JS | python-docx | docx-rs · Rust |
| ------- | ---------- | ----------- | -------------- |
| small   | ~9         | ~1.3        | ~1.6           |
| medium  | ~31        | ~3.8        | ~7.6           |
| large   | ~105       | ~12         | ~28            |

In that run, docx-rs parsed the large fixture about four times faster
than folio. Its round-trip check failed on all three fixtures during
`read_docx → build → pack`. The reader produced `RunChild::InstrTextString`
for `w:instrText` field instructions, which the writer treated as unreachable
(`run.rs:370`).
