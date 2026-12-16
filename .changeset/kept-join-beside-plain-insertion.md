---
"@stll/docx-core": patch
---

Stop kept-join handover from recursing into a pending insertion without `resolutionJoins`, preventing a panic when rejecting a deletion beside a `merge-plain-runs` insertion and a plain OOXML insertion.
