import {
  defaultPrunePolicy,
  IndexedDBStorage,
  RelayService,
  selfChannel,
} from "@formstr/local-relay";
import {
  KIND_SHEET,
  KIND_SHEET_GRANT,
  KIND_SHEET_INDEX,
} from "../lib/constants";
import { answerRelayFlush, BridgeStorage, RELAY_DESKTOP_DEBOUNCE_MS, RELAY_WORKER_DESKTOP_NAME } from "../lib/storage/relayStorage";

// The desktop app keeps the cache in its own files (SQLite), never in the web view's IndexedDB.
const desktop = (self as unknown as { name?: string }).name === RELAY_WORKER_DESKTOP_NAME;

const channel = selfChannel(
  self as unknown as {
    postMessage: (message: unknown) => void;
    onmessage: ((event: MessageEvent) => void) | null;
  },
);

const prunePolicy = defaultPrunePolicy();
prunePolicy.protectedKinds.add(KIND_SHEET);
prunePolicy.protectedKinds.add(KIND_SHEET_GRANT);
prunePolicy.protectedKinds.add(KIND_SHEET_INDEX);

const service = new RelayService({
  channel,
  storage: desktop ? new BridgeStorage() : new IndexedDBStorage("formstr-sheets"),
  // Desktop: writes reach the app's files within 150 ms (SQLite takes each batch in one transaction); the
  // default holds them 1 s. Unsent publishes (the outbox) are written at once either way.
  persistence: desktop ? { prunePolicy, debounceMs: RELAY_DESKTOP_DEBOUNCE_MS } : { prunePolicy },
});

// Desktop: when the window closes, the page asks for everything still held back; stopping the relay writes it.
if (desktop) answerRelayFlush(() => service.stop());

void service.start().then(() => {
  channel.post({ kind: "hydrated" });
});

export {};
