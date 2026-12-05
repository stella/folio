---
"@stll/folio-core": minor
---

A canonical room can be served over any message socket. `serveCanonicalRoom` (`@stll/folio-core/controller/canonicalRoomHost`) takes a room over from a term-fenced store, rebuilds its authority from the stored records, appends each request's records before it answers or broadcasts, steps down when the store refuses an append, and serves the peers a host attaches; its `admit` option lets the host accept or refuse each submission, lease call and presence state per peer, and `listBatchAuthors` lists the author names a batch writes, those in markup it carries verbatim included, or reports the listing `opaque` when that markup does not read. `leadCanonicalRoom` is the same host over frames, which the tab room now runs on. `createCanonicalSocketTransport` (`@stll/folio-core/controller/canonicalSocketTransport`) is a client's room transport over a message socket, presence included.
