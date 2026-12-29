/** A host callback cannot take a room handle or an outstanding answer with it. */
export const reportRoomError = (report: () => void): void => {
  try {
    report();
  } catch (error) {
    if (typeof globalThis.reportError === "function")
      return globalThis.reportError(error);
    // oxlint-disable-next-line no-console -- A server without reportError needs a nonfatal sink for the host's own exception.
    console.error(error);
  }
};
