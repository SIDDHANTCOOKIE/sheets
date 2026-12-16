import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { MemoryStorage } from "@formstr/local-relay";

// The desktop app's commands, recorded instead of run.
const calls: Array<{ command: string; args: unknown }> = [];
const docsOnDisk = new Map<string, string>();
let desktop = false;
let failNextApply = false;

vi.mock("./desktop", () => ({
  isDesktopApp: () => desktop,
  listenNative: async () => () => {},
  invokeNative: async (command: string, args?: Record<string, unknown>) => {
    calls.push({ command, args });
    // Let other work interleave, as a real IPC round trip would.
    await new Promise((resolve) => setTimeout(resolve, 1));
    switch (command) {
      case "storage_load":
        return { kv: { "formstr-sheets:theme": "dark" }, secrets: { "formstr-sheets:signer:accounts": "[1]" } };
      case "storage_apply":
        if (failNextApply) {
          failNextApply = false;
          throw new Error("disk full");
        }
        return null;
      case "doc_write":
        docsOnDisk.set(args!.coordinate as string, args!.json as string);
        return null;
      case "doc_remove":
        docsOnDisk.delete(args!.coordinate as string);
        return null;
      case "doc_read":
        return docsOnDisk.get(args!.coordinate as string) ?? null;
      default:
        throw new Error(`unexpected ${command}`);
    }
  },
}));

const kv = await import("./kv");
const docs = await import("./docs");
const { answerRelayFlush, BridgeStorage, flushRelayStorage, serveRelayStorage } = await import("./relayStorage");

function memoryStorage(): Storage {
  const map = new Map<string, string>();
  return {
    get length() {
      return map.size;
    },
    key: (i) => [...map.keys()][i] ?? null,
    getItem: (k) => map.get(k) ?? null,
    setItem: (k, v) => void map.set(k, String(v)),
    removeItem: (k) => void map.delete(k),
    clear: () => map.clear(),
  };
}

beforeEach(() => {
  calls.length = 0;
  docsOnDisk.clear();
  desktop = false;
  failNextApply = false;
  kv.__setMemoryForTests(null);
  docs.__resetDocsForTests();
  globalThis.localStorage = memoryStorage();
});

afterEach(() => {
  delete (globalThis as { localStorage?: Storage }).localStorage;
});

describe("kv on the website", () => {
  it("reads and writes localStorage under the same keys as before", () => {
    expect(kv.kvSetJson("formstr-sheets:sizes", { a: 1 })).toBe(true);
    expect(localStorage.getItem("formstr-sheets:sizes")).toBe('{"a":1}');
    expect(kv.kvGetJson("formstr-sheets:sizes")).toEqual({ a: 1 });
    kv.kvRemove("formstr-sheets:sizes");
    expect(kv.kvGet("formstr-sheets:sizes")).toBeNull();
    expect(calls).toEqual([]);
  });

  it("returns false when storage refuses the write", () => {
    localStorage.setItem = () => {
      throw new Error("QuotaExceededError");
    };
    expect(kv.kvSet("k", "v")).toBe(false);
  });
});

describe("kv in the desktop app", () => {
  beforeEach(() => {
    desktop = true;
    kv.__setMemoryForTests(new Map());
  });

  it("sends secrets and other keys to their own files, in one batch per store", async () => {
    kv.kvSet("formstr-sheets:theme", "dark");
    kv.kvSet("formstr-sheets:signer:accounts", "[]");
    kv.kvSet("formstr-sheets:library:abc", "[]");
    kv.kvSet("formstr-sheets:writers", "{}");
    kv.kvSet("formstr-sheets:invitations:abc", "{}");
    kv.kvRemove("formstr-sheets:theme");
    // Reads come from memory at once, before anything is on disk.
    expect(kv.kvGet("formstr-sheets:library:abc")).toBe("[]");
    expect(calls).toEqual([]);
    await kv.flushStorage();
    expect(calls).toEqual([
      { command: "storage_apply", args: { store: "kv", set: {}, remove: ["formstr-sheets:theme"] } },
      {
        command: "storage_apply",
        args: {
          store: "secrets",
          set: {
            "formstr-sheets:signer:accounts": "[]",
            "formstr-sheets:library:abc": "[]",
            "formstr-sheets:writers": "{}",
            "formstr-sheets:invitations:abc": "{}",
          },
          remove: [],
        },
      },
    ]);
    // Never the web view's own storage.
    expect(localStorage.length).toBe(0);
  });

  it("retries a failed write with the next flush, unless the key changed since", async () => {
    failNextApply = true;
    kv.kvSet("formstr-sheets:profiles", "old");
    kv.kvSet("formstr-sheets:hidden:x", "[]");
    await kv.flushStorage();
    kv.kvSet("formstr-sheets:profiles", "new");
    await kv.flushStorage();
    expect(calls.at(-1)).toEqual({
      command: "storage_apply",
      args: { store: "kv", set: { "formstr-sheets:profiles": "new", "formstr-sheets:hidden:x": "[]" }, remove: [] },
    });
  });

  it("a failed older write never lands after a newer one (both already taken from the queue)", async () => {
    failNextApply = true;
    kv.kvSet("formstr-sheets:theme", "dark");
    const first = kv.flushStorage(); // will fail
    kv.kvSet("formstr-sheets:theme", "light");
    const second = kv.flushStorage(); // queued behind the first
    await Promise.all([first, second]);
    await kv.flushStorage();
    const writes = calls.filter((call) => call.command === "storage_apply").map((call) => (call.args as { set: Record<string, string> }).set);
    expect(writes.at(-1)).toEqual({ "formstr-sheets:theme": "light" });
    expect(writes.filter((set) => set["formstr-sheets:theme"] === "dark")).toHaveLength(1); // only the failed attempt
    expect(kv.kvGet("formstr-sheets:theme")).toBe("light");
  });

  it("initStorage loads both files into memory", async () => {
    kv.__setMemoryForTests(null);
    vi.stubGlobal("window", globalThis);
    try {
      await kv.initStorage();
      expect(kv.kvGet("formstr-sheets:theme")).toBe("dark");
      expect(kv.kvGet("formstr-sheets:signer:accounts")).toBe("[1]");
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it("only listed prefixes count as secrets", () => {
    expect(kv.isSecretKey("formstr-sheets:signer:active-pubkey")).toBe(true);
    expect(kv.isSecretKey("formstr-sheets:writers")).toBe(true);
    expect(kv.isSecretKey("formstr-sheets:writers-extra")).toBe(false);
    expect(kv.isSecretKey("formstr-sheets:profiles")).toBe(false);
    expect(kv.isSecretKey("formstr-sheets:upload-prefs:abc")).toBe(false);
  });
});

describe("sheet copies", () => {
  it("website: localStorage, and a copy over the quota is refused", async () => {
    expect(docs.writeDocCopy("33460:a:b", { doc: 1 })).toBe(true);
    expect(localStorage.getItem("formstr-sheets:doc:33460:a:b")).toBe('{"doc":1}');
    expect(await docs.readDocCopy("33460:a:b")).toEqual({ doc: 1 });
    localStorage.setItem = () => {
      throw new Error("QuotaExceededError");
    };
    expect(docs.writeDocCopy("33460:a:b", { doc: 2 })).toBe(false);
  });

  it("desktop: files, written in order, readable before they reach the disk", async () => {
    desktop = true;
    expect(docs.writeDocCopy("c", { v: 1 })).toBe(true);
    expect(docs.writeDocCopy("c", { v: 2 })).toBe(true);
    expect(await docs.readDocCopy("c")).toEqual({ v: 2 });
    docs.removeDocCopy("c");
    expect(await docs.readDocCopy("c")).toBeNull();
    docs.writeDocCopy("c", { v: 3 });
    await docs.flushDocs();
    expect(calls.map((call) => call.command)).toEqual(["doc_write", "doc_write", "doc_remove", "doc_write"]);
    expect(docsOnDisk.get("c")).toBe('{"v":3}');
    expect(localStorage.length).toBe(0);
  });

  it("desktop: reads a copy from disk when it is not in memory", async () => {
    desktop = true;
    docsOnDisk.set("d", '{"v":9}');
    expect(await docs.readDocCopy("d")).toEqual({ v: 9 });
    expect(await docs.readDocCopy("missing")).toBeNull();
  });
});

describe("relay cache bridge", () => {
  /** Two linked ports, like two ends of a BroadcastChannel (async delivery, never to the sender). */
  function linkedPorts() {
    type Port = { postMessage(message: unknown): void; onmessage: ((event: MessageEvent) => void) | null };
    const a: Port = { onmessage: null, postMessage: (m) => setTimeout(() => b.onmessage?.({ data: structuredClone(m) } as MessageEvent)) };
    const b: Port = { onmessage: null, postMessage: (m) => setTimeout(() => a.onmessage?.({ data: structuredClone(m) } as MessageEvent)) };
    return [a, b] as const;
  }

  it("round-trips every StorageAdapter call through the page", async () => {
    const [workerPort, pagePort] = linkedPorts();
    const backing = new MemoryStorage();
    serveRelayStorage(pagePort, {
      loadAll: () => backing.loadAll(),
      batchPut: (events: never) => backing.batchPut(events),
      batchDelete: (ids: never) => backing.batchDelete(ids),
      clear: () => backing.clear(),
      loadOutbox: () => backing.loadOutbox(),
      putOutbox: (records: never) => backing.putOutbox(records),
      deleteOutbox: (ids: never) => backing.deleteOutbox(ids),
    });
    const bridge = new BridgeStorage(workerPort);
    const event = { id: "e1", pubkey: "p", created_at: 1, kind: 1, tags: [], content: "hi", sig: "s" };
    await bridge.batchPut([event, { ...event, id: "e2" }]);
    await bridge.batchDelete(["e2"]);
    expect(await bridge.loadAll()).toEqual([event]);
    await bridge.putOutbox([{ eventId: "e1", pending: ["wss://r"], attempts: 1, nextAttemptAt: 5, failed: false }]);
    expect(await bridge.loadOutbox()).toEqual([{ eventId: "e1", pending: ["wss://r"], attempts: 1, nextAttemptAt: 5, failed: false }]);
    await bridge.deleteOutbox(["e1"]);
    expect(await bridge.loadOutbox()).toEqual([]);
    await bridge.clear();
    expect(await bridge.loadAll()).toEqual([]);
  });

  it("never throws: a failing page answer reads as nothing stored", async () => {
    const [workerPort, pagePort] = linkedPorts();
    const fail = async () => {
      throw new Error("disk gone");
    };
    serveRelayStorage(pagePort, {
      loadAll: fail,
      batchPut: fail,
      batchDelete: fail,
      clear: fail,
      loadOutbox: fail,
      putOutbox: fail,
      deleteOutbox: fail,
    });
    const errors = vi.spyOn(console, "error").mockImplementation(() => {});
    const bridge = new BridgeStorage(workerPort);
    await expect(bridge.loadAll()).resolves.toEqual([]);
    await expect(bridge.batchPut([{ id: "x" } as never])).resolves.toBeUndefined();
    errors.mockRestore();
  });

  it("closing waits for the worker's held-back writes to be stored", async () => {
    const [workerPort, pagePort] = linkedPorts();
    const [workerFlushPort, pageFlushPort] = linkedPorts();
    const backing = new MemoryStorage();
    serveRelayStorage(pagePort, {
      loadAll: () => backing.loadAll(),
      batchPut: (events: never) => new Promise<void>((resolve) => setTimeout(() => void backing.batchPut(events).then(resolve), 30)),
      batchDelete: (ids: never) => backing.batchDelete(ids),
      clear: () => backing.clear(),
      loadOutbox: () => backing.loadOutbox(),
      putOutbox: (records: never) => backing.putOutbox(records),
      deleteOutbox: (ids: never) => backing.deleteOutbox(ids),
    });
    const bridge = new BridgeStorage(workerPort);
    const event = { id: "late", pubkey: "p", created_at: 1, kind: 1, tags: [], content: "", sig: "s" };
    // The worker's relay still holds this write back; it only goes when the relay is stopped.
    answerRelayFlush(() => bridge.batchPut([event]), workerFlushPort);
    await flushRelayStorage(3000, pageFlushPort);
    expect(await backing.loadAll()).toEqual([event]);
  });

  it("closing stops waiting for a worker that never answers", async () => {
    const [, pageFlushPort] = linkedPorts();
    const started = Date.now();
    await flushRelayStorage(50, pageFlushPort);
    expect(Date.now() - started).toBeLessThan(1000);
  });
});
