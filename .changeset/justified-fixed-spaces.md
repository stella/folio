---
"@stll/folio-core": patch
---

The display-list DOM, HTML and PNG output no longer widens a no-break space (or another fixed word separator) by a justified line's word spacing. Only ordinary spaces stretch, as the line was measured, so a run that holds a no-break space no longer overlaps the run after it on a stretched line or leaves a gap before it on a shrunk one.
