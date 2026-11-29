import { afterEach, describe, expect, it, vi } from "vitest";
import type { Event } from "nostr-tools";
import { buildSheetEvent, decodeSheetEvent, generateDocKeys } from "../crypto";
import { confirmStored } from "../nostr";
import { createEmptyWorkbook } from "../workbook";
import { deleteBlobs, editKeySigner, uploadFrames } from "./blossom";
import { BlobJanitor, type BlobHold } from "./cleanup";
import { BlobUnavailableError, NoStorageServerError } from "./root";
import { fakeBlossom, localSigner } from "./testUtils";

const SERVER = "https://storage.example";
const quick = { sleep: async () => {} };

describe("every save goes to Blossom, signed with the sheet's own edit key", () => {
  it("a small sheet is uploaded and signed by the edit key, with no other signer", async () => {
    const net = fakeBlossom();
    const keys = generateDocKeys();
    const event = await buildSheetEvent({
      sheetId: "s",
      document: createEmptyWorkbook("Tiny"),
      viewKey: keys.viewKey,
      editKey: keys.editKey,
      blossom: { servers: [SERVER], env: { fetch: net.fetch, ...quick } },
    });
    expect(event.tags).toContainEqual(["storage", "blossom"]);
    expect(net.uploads).toHaveLength(1);
    expect(net.owners.get(net.uploads[0].hash)).toBe(keys.editPubkey);
    const loaded = await decodeSheetEvent(event, keys.viewKey, undefined, { servers: [], env: { fetch: net.fetch } });
    expect(loaded.title).toBe("Tiny");
  });

  it("with no storage server there is nothing to save to", async () => {
    const keys = generateDocKeys();
    await expect(
      buildSheetEvent({ sheetId: "s", document: createEmptyWorkbook("Tiny"), viewKey: keys.viewKey, editKey: keys.editKey, blossom: { servers: [] } }),
    ).rejects.toThrow(NoStorageServerError);
  });

  it("a server that only knows the user's account refuses the edit key; the user's signer is then used once", async () => {
    const net = fakeBlossom();
    const user = localSigner();
    net.onlyKeys.set(SERVER, new Set([user.pubkey]));
    const keys = generateDocKeys();
    const params = { sheetId: "s", document: createEmptyWorkbook("Tiny"), viewKey: keys.viewKey, editKey: keys.editKey };
    const env = { fetch: net.fetch, ...quick };

    const refused = await buildSheetEvent({ ...params, blossom: { servers: [SERVER], env } }).catch((error: unknown) => error);
    expect(refused).toBeInstanceOf(BlobUnavailableError);
    expect((refused as BlobUnavailableError).statuses).toContain(403);
    expect(net.uploads).toHaveLength(0);

    const event = await buildSheetEvent({ ...params, blossom: { servers: [SERVER], fallbackSigner: user, env } });
    expect(event.pubkey).toBe(keys.editPubkey); // the event itself is still signed with the edit key
    expect(net.uploads).toHaveLength(1);
    expect(net.owners.get(net.uploads[0].hash)).toBe(user.pubkey);
  });

  it("the user's signer is not asked when the edit key is accepted", async () => {
    const net = fakeBlossom();
    const user = localSigner();
    const asked = vi.fn(user.signEvent);
    const keys = generateDocKeys();
    await buildSheetEvent({
      sheetId: "s",
      document: createEmptyWorkbook("Tiny"),
      viewKey: keys.viewKey,
      editKey: keys.editKey,
      blossom: { servers: [SERVER], fallbackSigner: { ...user, signEvent: asked }, env: { fetch: net.fetch, ...quick } },
    });
    expect(asked).not.toHaveBeenCalled();
  });
});

describe("deleting files a save replaced", () => {
  async function stored(signer = localSigner()) {
    const net = fakeBlossom();
    const [blob] = await uploadFrames([new TextEncoder().encode("hello chunk")], { servers: [SERVER], signer, fetch: net.fetch, ...quick });
    return { net, hold: { x: blob.ref.x, servers: [SERVER] } };
  }

  it("removes the file from the server when the same key signs the delete", async () => {
    const signer = localSigner();
    const { net, hold } = await stored(signer);
    expect(net.stores.get(SERVER)!.has(hold.x)).toBe(true);
    const result = await deleteBlobs([hold], { signer, fetch: net.fetch });
    expect(result).toEqual({ deleted: 1, failed: 0 });
    expect(net.stores.get(SERVER)!.has(hold.x)).toBe(false);
  });

  it("leaves a file alone when it was uploaded with another key (no error, no prompt)", async () => {
    const { net, hold } = await stored(localSigner());
    const result = await deleteBlobs([hold], { signer: editKeySigner(generateDocKeys().editKey), fetch: net.fetch });
    expect(result.deleted).toBe(0);
    expect(result.failed).toBe(1);
    expect(net.stores.get(SERVER)!.has(hold.x)).toBe(true);
  });

  it("does nothing, and does not fail, for a file that is already gone", async () => {
    const net = fakeBlossom();
    const result = await deleteBlobs([{ x: "ab".repeat(32), servers: [SERVER] }], { signer: localSigner(), fetch: net.fetch });
    expect(result.failed).toBe(0);
  });
});

describe("which replaced files may be deleted (one save later, never one still in use)", () => {
  const hold = (x: string): BlobHold => ({ x, servers: [SERVER] });
  const names = (holds: BlobHold[]) => holds.map((item) => item.x).sort();

  it("a file replaced by a save is deleted after the NEXT save", () => {
    const janitor = new BlobJanitor();
    janitor.seed([hold("a"), hold("b")]);
    expect(janitor.published([hold("a"), hold("c")])).toEqual([]); // b was replaced by c: not yet
    expect(names(janitor.published([hold("a"), hold("c")]))).toEqual(["b"]); // one save later it goes
    expect(janitor.published([hold("a"), hold("c")])).toEqual([]); // and only once
  });

  it("a file that comes back into use before its turn is never deleted", () => {
    const janitor = new BlobJanitor();
    janitor.seed([hold("a"), hold("b")]);
    janitor.published([hold("a"), hold("c")]);
    expect(janitor.published([hold("a"), hold("b")])).toEqual([]); // b is used again (for example after an undo)
    expect(names(janitor.published([hold("a"), hold("b")]))).toEqual(["c"]);
  });

  it("unchanged files are never deleted", () => {
    const janitor = new BlobJanitor();
    janitor.seed([hold("a"), hold("b")]);
    for (let i = 0; i < 4; i++) expect(janitor.published([hold("a"), hold("b")])).toEqual([]);
  });

  it("a file replaced by the last save of an earlier visit is deleted after this visit's first save", () => {
    const first = new BlobJanitor();
    first.seed([hold("a"), hold("b")]);
    first.published([hold("a"), hold("c")]); // b replaced; the page is then closed before another save
    const later = new BlobJanitor();
    later.restore(first.pending());
    later.seed([hold("a"), hold("c")]);
    expect(names(later.published([hold("a"), hold("c")]))).toEqual(["b"]);
  });

  it("a restored file that the new version uses again is kept", () => {
    const later = new BlobJanitor();
    later.restore([hold("b")]);
    later.seed([hold("a"), hold("b")]);
    expect(later.published([hold("a"), hold("b")])).toEqual([]);
  });

  it("only the first seed counts", () => {
    const janitor = new BlobJanitor();
    janitor.seed([hold("a")]);
    janitor.seed([hold("z")]);
    janitor.published([hold("b")]);
    expect(names(janitor.published([hold("b")]))).toEqual(["a"]);
  });
});

describe("a save counts as stored only when a relay is asked and has it", () => {
  class FakeSocket {
    static answer: (id: string) => unknown[] | null = () => null;
    onopen: (() => void) | null = null;
    onmessage: ((message: { data: string }) => void) | null = null;
    onerror: (() => void) | null = null;
    onclose: (() => void) | null = null;
    constructor() {
      setTimeout(() => this.onopen?.(), 0);
    }
    send(data: string) {
      const request = JSON.parse(data) as [string, string, { ids: string[] }];
      const reply = FakeSocket.answer(request[2].ids[0]);
      if (reply) setTimeout(() => this.onmessage?.({ data: JSON.stringify(reply) }), 0);
    }
    close() {}
  }
  const event = { id: "e".repeat(64) } as Event;

  afterEach(() => vi.unstubAllGlobals());

  it("found: the relay returns the event", async () => {
    vi.stubGlobal("WebSocket", FakeSocket);
    FakeSocket.answer = (id) => ["EVENT", "formstr-check", { id }];
    expect(await confirmStored(event, ["wss://relay.example"])).toBe("found");
  });

  it("missing: the relay finished the search without it, so the save did not stick", async () => {
    vi.stubGlobal("WebSocket", FakeSocket);
    FakeSocket.answer = () => ["EOSE", "formstr-check"];
    expect(await confirmStored(event, ["wss://relay.example"])).toBe("missing");
  });

  it("unknown: a relay that wants sign-in cannot be asked, which is not a failure", async () => {
    vi.stubGlobal("WebSocket", FakeSocket);
    FakeSocket.answer = () => ["CLOSED", "formstr-check", "auth-required: sign in"];
    expect(await confirmStored(event, ["wss://relay.example"])).toBe("unknown");
  });

  it("found on one relay is enough even if another says it is missing", async () => {
    vi.stubGlobal("WebSocket", FakeSocket);
    let calls = 0;
    FakeSocket.answer = (id) => (calls++ === 0 ? ["EOSE", "formstr-check"] : ["EVENT", "formstr-check", { id }]);
    expect(await confirmStored(event, ["wss://a.example", "wss://b.example"])).toBe("found");
  });
});
