const decoder = new TextDecoder();
// expected: violation
for (const chunk of chunks) decoder.decode(chunk);
while (reader.read()) decoder.decode(chunk);
for (const chunk of chunks) new TextDecoder().decode(chunk);
stream.on("data", (chunk) => decoder.decode(chunk));

// expected: allowed
for (const chunk of chunks) decoder.decode(chunk, { stream: true });

// Declared last: the rule's test asserts the line numbers above.
declare const chunks: readonly Uint8Array[];
declare const chunk: Uint8Array;
declare const reader: ReadableStreamDefaultReader<Uint8Array>;
declare const stream: {
  on(event: "data", listener: (data: Uint8Array) => void): void;
};
export {};
