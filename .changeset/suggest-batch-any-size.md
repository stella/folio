---
"@stll/folio-agents": minor
"@stll/folio-cli": minor
---

`maxOperations: UNBOUNDED_OPERATIONS` lets a host take a `suggest_changes` batch of any size; a numeric `maxOperations` is no longer capped at 200. `findAllText` returns every match `find_text` would cap. `folio suggest` and the MCP server apply a batch of any size, a `replaceAll` of any match count included, in one parse and one write.
