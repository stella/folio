import { registerViewOwners } from "../../../../../../../../packages/core/src/prosemirror/viewOwners";

declare const registration: Parameters<typeof registerViewOwners>;
registerViewOwners(...registration);
