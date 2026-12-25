import { GlobalRegistrator } from "@happy-dom/global-registrator";

import { registerVueSfcLoader } from "./vueSfcLoader";

// Vue keeps the document it finds at module initialization and creates every
// element in it. The whole suite therefore shares this one: `acquireHarnessDom`
// borrows it, and no file replaces or removes it.
GlobalRegistrator.register();
await import("vue");

// A `.vue` file imported before its loader exists stays a plain asset path in
// the module cache, for every later file of the suite.
registerVueSfcLoader();
