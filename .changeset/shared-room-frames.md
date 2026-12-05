---
"@stll/folio-core": minor
---

The frames a canonical room's contexts exchange are shared: `CanonicalRoomFrame`, `encodeRoomFrame` and `decodeRoomFrame` (`@stll/folio-core/controller/canonicalRoomWire`) read and write every message of the room's protocol, and the tab room speaks them.
