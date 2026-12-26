---
"@stll/folio-cli": patch
---

Move the MCP server to `@modelcontextprotocol/server` 2.6.0 and argument reading to `@stll/agent-input` 0.8.0. A request whose parameters do not match the protocol is answered with `-32602` (invalid params) instead of `-32603`.
