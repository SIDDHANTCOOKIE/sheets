import { describe, expect, it } from "vitest";
import { normalizeWorkbook, WORKBOOK_SCHEMA } from "../workbook";
import { BigSheetStore } from "./bigSheet";
import { importXlsxToBlossom } from "./streamImport";
import { fakeBlossom, localSigner } from "./testUtils";
import { buildLargeXlsx } from "../xlsxStream/testFixtures";
import { createWorkerHandler } from "../xlsxStream/workerCore";
import type { WorkerLike } from "../xlsxStream/client";
import type { MainToWorker } from "../xlsxStream/protocol";

/** What autosave relies on: the store knows exactly when something was really edited. */
async function open(): Promise<BigSheetStore> {
  const store = BigSheetStore.fromDocument(
    normalizeWorkbook({
      schema: WORKBOOK_SCHEMA,
      version: 1,
      title: "Small",
      activeSheetId: "s1",
      createdAt: 1,
      updatedAt: 1,
      sheets: [
        { id: "s1", name: "First", order: 0, rowCount: 50, colCount: 8, cells: { "0:0": { value: "Item", type: "text" } }, columnWidths: { 1: 180 }, frozen: { rows: 1, columns: 0 } },
        { id: "s2", name: "Second", order: 1, rowCount: 20, colCount: 5, cells: {} },
      ],
    }),
  );
  await store.open();
  await store.load(0, 0);
  return store;
}

describe("what counts as a change (autosave only saves real edits)", () => {
  it("a freshly opened sheet has no changes", async () => {
    const store = await open();
    expect(store.hasChanges).toBe(false);
    expect(store.dirtyCount).toBe(0);
  });

  it("looking around changes nothing: loading, switching tab, scrolling past chunks", async () => {
    const store = await open();
    const before = store.changeCount;
    await store.load(1, 0);
    store.setActiveTab(1);
    store.setActiveTab(0);
    expect(store.changeCount).toBe(before);
    expect(store.hasChanges).toBe(false);
  });

  it("typing the value a cell already holds is not an edit", async () => {
    const store = await open();
    await store.setCell(0, 0, 0, "Item");
    expect(store.hasChanges).toBe(false);
    await store.setCell(0, 7, 7, ""); // clearing an empty cell
    expect(store.hasChanges).toBe(false);
  });

  it("a real cell edit is a change, and saving clears it", async () => {
    const store = await open();
    const before = store.changeCount;
    await store.setCell(0, 1, 1, "42");
    expect(store.hasChanges).toBe(true);
    expect(store.changeCount).toBeGreaterThan(before);
    expect(store.markSaved(store.changeCount)).toBe(true);
    expect(store.hasChanges).toBe(false);
  });

  it("setting the zoom, a column width or a frozen pane to what it already is is not a change", async () => {
    const store = await open();
    await store.setLayout(0, { columnWidths: { 1: 180 } });
    await store.setLayout(0, { frozen: { rows: 1, columns: 0 } });
    await store.setLayout(0, { zoom: undefined });
    await store.setLayout(0, {});
    expect(store.hasChanges).toBe(false);
    await store.setLayout(0, { columnWidths: { 1: 200 } });
    expect(store.hasChanges).toBe(true);
  });

  it("a change to the tabs alone (rename, colour, hide) counts, though no chunk is edited", async () => {
    const store = await open();
    store.renameTab(1, "Renamed");
    expect(store.dirtyCount).toBe(0);
    expect(store.hasChanges).toBe(true);
    store.markSaved();
    store.setTabColor(0, "#00ff00");
    expect(store.hasChanges).toBe(true);
  });

  it("undoing an edit is a change too (the sheet differs from the last save in the other direction)", async () => {
    const store = await open();
    await store.setCell(0, 1, 1, "42");
    store.markSaved();
    const before = store.changeCount;
    store.undo();
    expect(store.changeCount).toBeGreaterThan(before);
    expect(store.hasChanges).toBe(true);
  });

  it("an edit made while a save runs is not marked as saved", async () => {
    const store = await open();
    await store.setCell(0, 1, 1, "1");
    const stamp = store.changeCount; // the save starts here and writes the sheet as it is now
    await store.setCell(0, 2, 2, "2"); // typed while the upload is running
    expect(store.markSaved(stamp)).toBe(false);
    expect(store.hasChanges).toBe(true);
    // The next save starts after that edit and does clear it.
    expect(store.markSaved(store.changeCount)).toBe(true);
    expect(store.hasChanges).toBe(false);
  });

  it("a tab change made while a save runs is not marked as saved either", async () => {
    const store = await open();
    store.renameTab(1, "A");
    const stamp = store.changeCount;
    store.renameTab(1, "B");
    expect(store.markSaved(stamp)).toBe(false);
    expect(store.hasChanges).toBe(true);
  });
});

// --- saving only what changed ---------------------------------------------------------------


function inProcessWorker(): WorkerLike {
  const worker: WorkerLike = {
    onmessage: null,
    onerror: null,
    onmessageerror: null,
    postMessage(message: MainToWorker) {
      queueMicrotask(() => handle(message));
    },
    terminate() {
      handle({ t: "cancel" });
    },
  };
  const handle = createWorkerHandler((message) => setTimeout(() => worker.onmessage?.({ data: message }), 0));
  return worker;
}

describe("a save writes only the chunks that were edited", () => {
  async function bigStore() {
    const bytes = await buildLargeXlsx({ tabs: 1, rows: 3000, cols: 8, sharedStrings: false });
    const fake = fakeBlossom();
    const signer = localSigner();
    const servers = ["https://autosave.test"];
    let uploads = 0;
    let onUpload: (() => Promise<void>) | undefined;
    const doFetch: typeof fetch = async (input, init) => {
      if ((init?.method ?? "GET") === "PUT") {
        uploads++;
        const hook = onUpload;
        onUpload = undefined;
        if (hook) await hook();
      }
      return fake.fetch(input as RequestInfo, init);
    };
    const env = { fetch: doFetch, sleep: async () => {} };
    const { root } = await importXlsxToBlossom(new Blob([bytes as BlobPart]), {
      title: "autosave", servers, signer, env: { fetch: fake.fetch, sleep: async () => {} }, createWorker: inProcessWorker,
      start: { maxChunkBytes: 64 * 1024, headRawBytes: 100_000, rawCap: 1_000_000 },
    });
    const store = new BigSheetStore(root, servers, env);
    await store.open();
    return {
      store,
      save: () => store.save({ servers, signer, ...env }),
      uploaded: () => uploads,
      resetUploads: () => (uploads = 0),
      duringNextUpload: (fn: () => Promise<void>) => (onUpload = fn),
    };
  }

  it("an edit in one chunk uploads one chunk", async () => {
    const t = await bigStore();
    expect(t.store.tabs[0].chunks.length).toBeGreaterThan(2);
    await t.store.load(0, 1);
    await t.store.setCell(0, t.store.tabs[0].chunks[1].rowStart, 0, "edited");
    expect(t.store.dirtyCount).toBe(1);
    t.resetUploads();
    await t.save();
    expect(t.store.hasChanges).toBe(false);
    expect(t.uploaded()).toBe(1);
  });

  it("an edit made during the upload is saved by the next save, which uploads only that chunk", async () => {
    const t = await bigStore();
    const last = t.store.tabs[0].chunks.length - 1;
    await t.store.load(0, 1);
    await t.store.load(0, last);
    await t.store.setCell(0, t.store.tabs[0].chunks[1].rowStart, 0, "first");
    // While chunk 1 is being uploaded the user edits the last chunk.
    t.duringNextUpload(() => t.store.setCell(0, t.store.tabs[0].chunks[last].rowStart, 0, "second"));
    t.resetUploads();
    await t.save();
    expect(t.uploaded()).toBe(1);
    expect(t.store.hasChanges).toBe(true);
    expect(t.store.dirtyCount).toBe(1); // chunk 1 is saved; only the last chunk is waiting
    t.resetUploads();
    await t.save();
    expect(t.uploaded()).toBe(1); // not chunk 1 again
    expect(t.store.hasChanges).toBe(false);
  });

  it("an edit to the chunk that is being uploaded keeps that chunk unsaved", async () => {
    const t = await bigStore();
    await t.store.load(0, 1);
    const row = t.store.tabs[0].chunks[1].rowStart;
    await t.store.setCell(0, row, 0, "one");
    t.duringNextUpload(() => t.store.setCell(0, row, 1, "two"));
    await t.save();
    expect(t.store.dirtyCount).toBe(1);
    await t.save();
    expect(t.store.hasChanges).toBe(false);
  });

  it("a chunk a save replaced is offered for deletion after the next save, and nothing else is", async () => {
    const t = await bigStore();
    await t.store.load(0, 1);
    const row = t.store.tabs[0].chunks[1].rowStart;
    const original = t.store.tabs[0].chunks[1].ref.x;
    await t.store.setCell(0, row, 0, "one");
    await t.save();
    const afterFirst = t.store.tabs[0].chunks[1].ref.x;
    expect(t.store.publishedBlobs()).toEqual([]); // the first save only marks the old chunk as replaced
    await t.store.setCell(0, row, 0, "two");
    await t.save();
    expect(t.store.publishedBlobs().map((hold) => hold.x)).toEqual([original]); // one save later it can go; no other chunk
    await t.save(); // nothing changed, but the chunk the second save replaced is now one save old
    expect(t.store.publishedBlobs().map((hold) => hold.x)).toEqual([afterFirst]);
    await t.save();
    expect(t.store.publishedBlobs()).toEqual([]); // and then there is nothing left to delete
  });

  it("tells when rows are downloading (for the Loading… label) and when that is over", async () => {
    const t = await bigStore();
    const last = t.store.tabs[0].chunks.length - 1;
    let calls = 0;
    const seen: number[] = [];
    t.store.subscribe(() => {
      calls++;
      seen.push(t.store.loadingCount);
    });
    expect(t.store.loadingCount).toBe(0);
    const pending = t.store.load(0, last);
    expect(t.store.loadingCount).toBe(1); // known as soon as the download starts
    expect(seen[0]).toBe(1);
    await pending;
    expect(t.store.loadingCount).toBe(0);
    expect(seen[seen.length - 1]).toBe(0); // and announced when it ends
    expect(calls).toBeGreaterThanOrEqual(2);
    expect(t.store.hasChanges).toBe(false); // looking is not editing
  });
});
