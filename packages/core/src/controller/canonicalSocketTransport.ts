import type { CanonicalPresenceChannel } from "./canonicalPresence";
import { createCanonicalRoomClient } from "./canonicalRoomClient";
import type { CanonicalRoomTransport } from "./canonicalRoomTransport";
import {
  type CanonicalRoomFrame,
  decodeRoomFrame,
  encodeRoomFrame,
} from "./canonicalRoomWire";

/*
 * A client's transport to a room a server serves (`serveCanonicalRoom`),
 * over one message socket. The socket may reconnect: each time it opens,
 * the server attaches it and announces the room's authority, and the
 * transport asks again (a socket handed over open may have carried the
 * announcement before anyone listened); it is connected once it heard one. Each time it
 * closes, every call left unanswered is lost and the subscriptions end; the
 * collaboration controller subscribes again and submits a lost batch again,
 * under the same operation id, once connected. A lease call waits for a
 * connection. Presence travels over the same socket.
 */

/** A message socket, as a WebSocket carries text; nothing here needs the WebSocket global. */
export type CanonicalMessageSocket = {
  /** Whether the socket is open now. */
  readonly open: boolean;
  /** Send a message; dropped while the socket is not open. */
  send(text: string): void;
  /** Each returns the unsubscribe. */
  onMessage(listener: (text: string) => void): () => void;
  onOpen(listener: () => void): () => void;
  onClose(listener: () => void): () => void;
};

export type CanonicalSocketTransportOptions = {
  socket: CanonicalMessageSocket;
  /** `canonicalSnapshotId` of the DOCX the room was seeded from. */
  snapshot: string;
  /** A message from the server was malformed and was ignored. */
  onError?: (message: string, cause?: unknown) => void;
};

export type CanonicalSocketTransport = CanonicalRoomTransport & {
  readonly presence: CanonicalPresenceChannel;
  /** Stop using the socket: answer nothing more, withdraw presence. */
  close(): void;
};

/** Reach a served room's authority over `socket`. */
export const createCanonicalSocketTransport = ({
  socket,
  snapshot,
  onError = () => {},
}: CanonicalSocketTransportOptions): CanonicalSocketTransport => {
  // The server names its peers; the name a client sends is not read.
  const self = crypto.randomUUID();
  const post = (frame: CanonicalRoomFrame): void => {
    if (socket.open) socket.send(encodeRoomFrame(frame));
  };
  const client = createCanonicalRoomClient({
    snapshot,
    self,
    post,
    // Whatever the server sends on this socket is for this client.
    addressed: () => true,
    presenceRefreshMs: 0,
    onInvalid: onError,
  });

  const opened = (): void => {
    post({ type: "discover", from: self });
    client.queryPresence();
  };
  const offOpen = socket.onOpen(opened);
  const offClose = socket.onClose(() => {
    // The next connection may reach the same authority, at the same term.
    client.unfollow({ forgetTerm: true });
  });
  const offMessage = socket.onMessage((text) => {
    const frame = decodeRoomFrame(text);
    if (frame === undefined) {
      onError("A message from the room's server is malformed.");
      return;
    }
    client.receive(frame);
  });
  if (socket.open) opened();

  const { transport } = client;
  return {
    snapshot: transport.snapshot,
    get headRev() {
      return transport.headRev;
    },
    get connected() {
      return transport.connected;
    },
    submit: transport.submit,
    subscribe: transport.subscribe,
    onConnection: transport.onConnection,
    grantIdLease: transport.grantIdLease,
    renewIdLease: transport.renewIdLease,
    presence: transport.presence,
    close: () => {
      try {
        client.withdrawPresence();
      } finally {
        offOpen();
        offClose();
        offMessage();
        client.close();
      }
    },
  };
};
