// Big spreadsheet files edited in place on desktop: read from "disk" a range at a time, kept as chunks in the
// app's chunk store, edited, stored again (old chunks swept) and written back out as .xlsx or .csv, with the
// output read back by an independent reader (ExcelJS) or compared byte for byte.
import { beforeEach, describe, expect, it, vi } from "vitest";
import { createHash } from "node:crypto";
import ExcelJS from "exceljs";

/** The native side: the chunk store (blobs.rs) and the per-sheet document store (docs.rs), in memory. */
const blobs = new Map<string, Map<string, Uint8Array>>();
const docs = new Map<string, string>();
const calls: string[] = [];

vi.mock("./desktop", () => ({
  isDesktopApp: () => true,
  listenNative: async () => () => {},
  invokeNative: async (command: string, args?: Record<string, unknown> | Uint8Array, headers?: Record<string, string>) => {
    calls.push(command);
    const a = (args ?? {}) as Record<string, unknown>;
    const ns = (name: string) => {
      let store = blobs.get(name);
      if (!store) blobs.set(name, (store = new Map()));
      return store;
    };
    switch (command) {
      case "blob_put": {
        const bytes = args as Uint8Array;
        const hash = createHash("sha256").update(bytes).digest("hex");
        if (hash !== headers?.["x-hash"]) throw new Error("The chunk doesn't match its hash.");
        ns(headers["x-ns"]).set(hash, bytes.slice());
        return null;
      }
      case "blob_get": {
        const bytes = blobs.get(a.ns as string)?.get(a.hash as string);
        if (!bytes) throw new Error("not found");
        return bytes.slice().buffer;
      }
      case "blob_has":
        return !!blobs.get(a.ns as string)?.has(a.hash as string);
      case "blob_delete":
        for (const hash of a.hashes as string[]) blobs.get(a.ns as string)?.delete(hash);
        return null;
      case "blob_sweep": {
        const keep = new Set(a.keep as string[]);
        let removed = 0;
        for (const hash of [...(blobs.get(a.ns as string)?.keys() ?? [])]) {
          if (!keep.has(hash)) {
            blobs.get(a.ns as string)?.delete(hash);
            removed++;
          }
        }
        return removed;
      }
      case "blob_drop_ns":
        blobs.delete(a.ns as string);
        return null;
      case "doc_write":
        docs.set(a.coordinate as string, a.json as string);
        return null;
      case "doc_read":
        return docs.get(a.coordinate as string) ?? null;
      case "doc_remove":
        docs.delete(a.coordinate as string);
        return null;
      default:
        throw new Error(`unexpected command ${command}`);
    }
  },
}));

import { LOCAL_ENV, localBlobFetch, localServer, isLocalRoot } from "./localBlobs";
import { loadBigLocal, localHolds, saveBigLocal } from "./bigLocal";
import { __resetDocsForTests } from "./docs";
import { importXlsxToBlossom } from "../v2/streamImport";
import { BigSheetStore } from "../v2/bigSheet";
import type { SheetRootV2 } from "../v2/root";
import { editKeySigner } from "../v2/blossom";
import { ExportLimitError, writeBigCsv, writeBigSheet } from "../v2/bigExport";
import { buildLargeXlsx } from "../xlsxStream/testFixtures";
import { createWorkerHandler } from "../xlsxStream/workerCore";
import type { WorkerLike } from "../xlsxStream/client";
import type { ByteSource, MainToWorker } from "../xlsxStream/protocol";
import { CsvParser, csvValue, detectSeparator } from "../xlsxStream/csvStream";
import { generateDocKeys } from "../crypto";
import { cellDisplay } from "../workbook/format";
import type { WorkbookCell } from "../workbook";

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

/** A file on "disk": only ever read a range at a time, and every read is counted. */
function diskFile(bytes: Uint8Array, name: string): ByteSource & { reads: number; biggestRead: number } {
  const file = {
    size: bytes.byteLength,
    name,
    reads: 0,
    biggestRead: 0,
    async read(start: number, end: number) {
      file.reads++;
      file.biggestRead = Math.max(file.biggestRead, end - start);
      return bytes.slice(start, end).buffer;
    },
  };
  return file;
}

const START = { maxChunkBytes: 64 * 1024, headRawBytes: 50_000, rawCap: 400_000 };

async function openLocal(source: ByteSource, format: "xlsx" | "csv", id = "sheet1") {
  const keys = generateDocKeys();
  const { root, summary } = await importXlsxToBlossom(source, {
    title: source.name.replace(/\.[^.]+$/, ""),
    servers: [localServer(id)],
    replicas: 1,
    signer: editKeySigner(keys.editKey),
    env: LOCAL_ENV,
    uploadEach: true,
    localFile: source.name,
    format,
    createWorker: inProcessWorker,
    start: START,
  });
  return { root, summary, keys, id };
}

async function collect(write: (sink: (data: Uint8Array) => void) => Promise<void>): Promise<Uint8Array> {
  const parts: Uint8Array[] = [];
  await write((data) => void parts.push(data.slice()));
  const out = new Uint8Array(parts.reduce((sum, part) => sum + part.byteLength, 0));
  let at = 0;
  for (const part of parts) {
    out.set(part, at);
    at += part.byteLength;
  }
  return out;
}

/** A cell anywhere in the sheet: its chunk is read first. */
async function cellAt(store: BigSheetStore, tab: number, row: number, col: number) {
  const chunks = store.tabs[tab].chunks;
  const at = chunks.findIndex((chunk) => row >= chunk.rowStart && row < chunk.rowStart + chunk.rowCount);
  await store.load(tab, at < 0 ? chunks.length - 1 : at);
  return store.cell(tab, row, col);
}

const csvField = (cell: WorkbookCell) =>
  !cell.display && typeof cell.value === "number" && !cell.style?.numberFormat ? String(cell.value) : cellDisplay(cell);

beforeEach(() => {
  blobs.clear();
  docs.clear();
  calls.length = 0;
  __resetDocsForTests();
});

describe("localBlobFetch", () => {
  it("answers Blossom requests from the chunk store and nothing else", async () => {
    const bytes = new TextEncoder().encode("hello chunk");
    const hash = createHash("sha256").update(bytes).digest("hex");
    const server = localServer("abc");
    expect((await localBlobFetch(`${server}/upload`, { method: "HEAD" })).status).toBe(200);
    expect((await localBlobFetch(`${server}/upload`, { method: "PUT", body: bytes, headers: { "X-SHA-256": hash } })).ok).toBe(true);
    expect((await localBlobFetch(`${server}/${hash}`, { method: "HEAD" })).status).toBe(200);
    const got = await localBlobFetch(`${server}/${hash}`);
    expect(new Uint8Array(await got.arrayBuffer())).toEqual(bytes);
    // A wrong hash is refused, a missing chunk is a 404, and no other host is ever answered.
    expect((await localBlobFetch(`${server}/upload`, { method: "PUT", body: bytes, headers: { "X-SHA-256": "0".repeat(64) } })).ok).toBe(false);
    expect((await localBlobFetch(`${server}/${"1".repeat(64)}`)).status).toBe(404);
    expect((await localBlobFetch(`https://blossom.example/${hash}`)).status).toBe(404);
    expect((await localBlobFetch(`${server}/${hash}`, { method: "DELETE" })).ok).toBe(true);
    expect((await localBlobFetch(`${server}/${hash}`, { method: "HEAD" })).status).toBe(404);
  });
});

describe("csv parsing", () => {
  it("follows RFC 4180, wherever the pieces of text are cut", () => {
    const text = 'a,"b,1","say ""hi""",d\r\n"line\nbreak",,"",x\r\n\r\nlast,"q"\r';
    const expected = [["a", "b,1", 'say "hi"', "d"], ["line\nbreak", "", "", "x"], [""], ["last", "q"]];
    for (let cut = 0; cut <= text.length; cut++) {
      const rows: string[][] = [];
      const parser = new CsvParser(",", (fields) => rows.push(fields));
      parser.push(text.slice(0, cut));
      parser.push(text.slice(cut));
      parser.end();
      expect(rows, `cut at ${cut}`).toEqual(expected);
    }
  });

  it("keeps every value exactly as written", () => {
    expect(csvValue("42")).toBe(42);
    expect(csvValue("-3.5")).toBe(-3.5);
    for (const text of ["007", "1.50", "12345678901234567890", "1e3", "+5", "=SUM(A1)", "3,5", "TRUE", ""]) expect(csvValue(text)).toBe(text);
  });

  it("finds the separator", () => {
    expect(detectSeparator("a;b;c")).toBe(";");
    expect(detectSeparator("a\tb\tc")).toBe("\t");
    expect(detectSeparator('"x;y",b,c')).toBe(",");
  });
});

describe("big files edited in place", () => {
  it("opens an .xlsx a range at a time, stores edits, sweeps old chunks and writes a file Excel's format reads back", async () => {
    const bytes = await buildLargeXlsx({ tabs: 2, rows: 4000, cols: 6, sharedStrings: true });
    const source = diskFile(bytes, "Report.xlsx");
    const { root, summary, keys, id } = await openLocal(source, "xlsx");

    // Read from disk in pieces, never whole; nothing went anywhere but the chunk store.
    expect(source.biggestRead).toBeLessThan(bytes.byteLength);
    expect(calls).not.toContain("fetch");
    expect(isLocalRoot(root)).toBe(true);
    const chunks = summary.tabs.reduce((sum, tab) => sum + tab.chunks, 0);
    expect(chunks).toBeGreaterThan(4);

    const coordinate = `30001:pub:${id}`;
    await saveBigLocal(id, coordinate, { root, fileDirty: false, savedAt: 1, gen: 1 });
    expect(blobs.get(id)?.size).toBe((await localHolds(root)).length);

    // Edit: a value far down the second tab and a formula on the first.
    const store = new BigSheetStore(root, [], LOCAL_ENV);
    await store.open();
    const lastRow = store.tabs[1].rows - 1;
    await cellAt(store, 1, lastRow, 2);
    await store.setCell(1, lastRow, 2, "edited at the bottom");
    await store.edit(0, 0, 7, 0, 7, () => ({ formula: "=1+1", value: 2 }));
    const before = new Set(blobs.get(id)?.keys());
    const next = await store.save({ servers: store.root.servers, replicas: 1, signer: editKeySigner(keys.editKey), ...LOCAL_ENV });
    await saveBigLocal(id, coordinate, { root: next, fileDirty: true, savedAt: 2, gen: 2 }, store.blobHolds().map((hold) => hold.x));
    const after = new Set(blobs.get(id)?.keys());
    // Changed chunks were replaced, and what nothing uses any more is gone.
    expect([...after].some((hash) => !before.has(hash))).toBe(true);
    expect(after.size).toBe(store.blobHolds().length);
    expect((await loadBigLocal(coordinate))?.fileDirty).toBe(true);

    // A fresh store over the stored root sees the edits (what the app finds after a restart).
    const reopened = new BigSheetStore((await loadBigLocal(coordinate))!.root, [], LOCAL_ENV);
    await reopened.open();
    expect((await cellAt(reopened, 1, lastRow, 2))?.value).toBe("edited at the bottom");

    // Written out streaming, then read by ExcelJS.
    const xlsx = await collect((sink) => writeBigSheet(reopened, sink, { title: "Report" }));
    const book = new ExcelJS.Workbook();
    await book.xlsx.load(xlsx as unknown as ArrayBuffer);
    expect(book.worksheets.map((sheet) => sheet.name)).toEqual(["Tab 1", "Tab 2"]);
    expect(book.worksheets[1].getCell(lastRow + 1, 3).value).toBe("edited at the bottom");
    expect((book.worksheets[0].getCell(1, 8).value as { formula: string }).formula).toBe("1+1");
    // Every original cell survived: count them.
    let cellsOut = 0;
    for (const sheet of book.worksheets) sheet.eachRow((row) => row.eachCell(() => cellsOut++));
    expect(cellsOut).toBe(summary.cells + 1);
  }, 60_000);

  it("round-trips a .csv byte for byte, past Excel's row limit, and refuses an .xlsx that Excel couldn't open", async () => {
    const header = 'id,name,amount,code,note\r\n';
    const lines = [header];
    for (let i = 0; i < 3000; i++) {
      lines.push(`${i},"Name, ${i}",${(i * 1.25).toString()},007${i},"said ""ok""\nthen left"\r\n`);
    }
    lines.push("12345678901234567890,1.50,,=SUM(A1),\r\n");
    const text = lines.join("");
    const bytes = new TextEncoder().encode(text);
    const { root } = await openLocal(diskFile(bytes, "data.csv"), "csv");
    const store = new BigSheetStore(root, [], LOCAL_ENV);
    await store.open();
    const out = new TextDecoder().decode(await collect((sink) => writeBigCsv(store, 0, sink, { display: csvField })));
    // Trailing empty fields are not written (as Excel does), so the last line differs only there.
    expect(out).toBe(text.replace(",=SUM(A1),\r\n", ",=SUM(A1)\r\n"));

    // 1,048,577 rows: more than an .xlsx can hold. The .csv keeps them all; the .xlsx is refused before writing.
    const tall = new TextEncoder().encode(`first\n${"\n".repeat(1_048_575)}beyond excel\n`);
    const opened = await openLocal(diskFile(tall, "tall.csv"), "csv", "sheet2");
    const tallStore = new BigSheetStore(opened.root, [], LOCAL_ENV);
    await tallStore.open();
    expect(tallStore.tabs[0].rows).toBeGreaterThanOrEqual(1_048_577);
    expect((await cellAt(tallStore, 0, 1_048_576, 0))?.value).toBe("beyond excel");
    await expect(collect((sink) => writeBigSheet(tallStore, sink))).rejects.toBeInstanceOf(ExportLimitError);
  }, 60_000);

  it("writes a .csv back in its own encoding, byte-order mark and separator", async () => {
    // Windows-1252 with its first non-ASCII byte past 64 KB (a guess from the start of the file would miss it).
    const filler = Array.from({ length: 4000 }, (_, i) => `${i};plain text`).join("\r\n");
    const latin = `${filler}\r\nCaf\u00e9;cr\u00e8me \u20ac5\r\n`;
    const bytes1252 = new Uint8Array([...latin].map((char) => (char === "\u20ac" ? 0x80 : char.charCodeAt(0))));
    const opened = await openLocal(diskFile(bytes1252, "latin.csv"), "csv", "latin");
    expect(opened.summary.csv).toEqual({ encoding: "windows-1252", bom: false, separator: ";", newline: "\r\n" });
    const store = new BigSheetStore(opened.root, [], LOCAL_ENV);
    await store.open();
    const out = await collect((sink) => writeBigCsv(store, 0, sink, { display: csvField, dialect: opened.summary.csv }));
    expect([...out]).toEqual([...bytes1252]);

    // UTF-8 with a byte-order mark, tab-separated.
    const withBom = new Uint8Array([0xef, 0xbb, 0xbf, ...new TextEncoder().encode("a\tb\r\n\u00fc\t\u65e5\u672c\r\n")]);
    const bom = await openLocal(diskFile(withBom, "bom.csv"), "csv", "bom");
    expect(bom.summary.csv).toEqual({ encoding: "utf-8", bom: true, separator: "\t", newline: "\r\n" });
    const bomStore = new BigSheetStore(bom.root, [], LOCAL_ENV);
    await bomStore.open();
    expect([...(await collect((sink) => writeBigCsv(bomStore, 0, sink, { display: csvField, dialect: bom.summary.csv })))]).toEqual([...withBom]);

    // A tiny file (every CSV opened in place takes this path, not just big ones): Windows-1252, semicolons.
    const tiny = new Uint8Array([...`Nom;Prix\r\nCafé;1,50\r\n`].map((char) => char.charCodeAt(0)));
    const small = await openLocal(diskFile(tiny, "tiny.csv"), "csv", "tiny");
    expect(small.summary.csv).toEqual({ encoding: "windows-1252", bom: false, separator: ";", newline: "\r\n" });
    const smallStore = new BigSheetStore(small.root, [], LOCAL_ENV);
    await smallStore.open();
    expect([...(await collect((sink) => writeBigCsv(smallStore, 0, sink, { display: csvField, dialect: small.summary.csv })))]).toEqual([...tiny]);
  }, 60_000);

  it("opens and writes back an empty .csv", async () => {
    const empty = await openLocal(diskFile(new Uint8Array(0), "empty.csv"), "csv", "empty");
    const store = new BigSheetStore(empty.root, [], LOCAL_ENV);
    await store.open();
    const out = await collect((sink) => writeBigCsv(store, 0, sink, { display: csvField, dialect: empty.summary.csv }));
    expect(out.length).toBe(0);
  });

  it("never writes or sweeps for a sheet that hasn't opened", async () => {
    const bytes = new TextEncoder().encode("a,b\r\n1,2\r\n");
    const { root, id } = await openLocal(diskFile(bytes, "small.csv"), "csv", "unopened");
    const unopened = new BigSheetStore(root, [], LOCAL_ENV);
    await expect(collect((sink) => writeBigSheet(unopened, sink))).rejects.toThrow(/finished opening/);
    const coordinate = `30001:pub:${id}`;
    await saveBigLocal(id, coordinate, { root, fileDirty: false, savedAt: 1, gen: 1 });
    const kept = blobs.get(id)?.size;
    await saveBigLocal(id, coordinate, { root, fileDirty: false, savedAt: 2, gen: 2 }, []);
    expect(blobs.get(id)?.size).toBe(kept);
  });

  it("refuses a quote that never closes instead of reading the rest of the file into one field", () => {
    const parser = new CsvParser(",", () => {});
    parser.push('a,"never closed');
    expect(() => parser.push("x".repeat(33 * 1024 * 1024))).toThrow(/never ends/);
  });

  it("keeps LF line endings and refuses a row of a million fields", async () => {
    const lf = new TextEncoder().encode("a,b\n1,2\n3,4\n");
    const opened = await openLocal(diskFile(lf, "lf.csv"), "csv", "lf");
    expect(opened.summary.csv?.newline).toBe("\n");
    const store = new BigSheetStore(opened.root, [], LOCAL_ENV);
    await store.open();
    expect([...(await collect((sink) => writeBigCsv(store, 0, sink, { display: csvField, dialect: opened.summary.csv })))]).toEqual([...lf]);
    const parser = new CsvParser(",", () => {});
    expect(() => parser.push(",".repeat(1_000_001))).toThrow(/million fields/);
  });

  it("shows the first rows before the file is read, and grows into exactly the finished sheet", async () => {
    const bytes = await buildLargeXlsx({ tabs: 2, rows: 4000, cols: 6, sharedStrings: true });
    const keys = generateDocKeys();
    const partials: SheetRootV2[] = [];
    let bytesAtFirst = -1;
    let bytesRead = 0;
    const { root } = await importXlsxToBlossom(diskFile(bytes, "Grow.xlsx"), {
      title: "Grow",
      servers: [localServer("grow")],
      replicas: 1,
      signer: editKeySigner(keys.editKey),
      env: LOCAL_ENV,
      uploadEach: true,
      localFile: "Grow.xlsx",
      createWorker: inProcessWorker,
      start: START,
      partialEveryMs: 0,
      onProgress: (progress) => (bytesRead = progress.bytesDone),
      onPartial: (partial) => {
        if (partials.length === 0) bytesAtFirst = bytesRead;
        partials.push(partial);
      },
    });
    expect(partials.length).toBeGreaterThan(2);
    // The first rows came while most of the file was still unread.
    expect(bytesAtFirst).toBeLessThan(bytes.length / 2);
    // Every partial root keeps the tabs' ids in place; the final root has the same ids.
    for (const partial of partials) partial.tabs.forEach((tab, i) => expect(tab.id).toBe(root.tabs[i].id));

    // A store opened on the first partial root, grown through every later one and the final root, reads like a fresh one.
    const grown = new BigSheetStore(partials[0], [], LOCAL_ENV);
    await grown.open();
    expect(grown.tabs[0].rows).toBeGreaterThan(0);
    const firstCell = grown.cell(0, 0, 0);
    expect(firstCell === undefined ? (await grown.load(0, 0), grown.cell(0, 0, 0)) : firstCell).toBeTruthy();
    for (const partial of partials.slice(1)) await grown.grow(partial);
    await grown.grow(root, true);
    const fresh = new BigSheetStore(root, [], LOCAL_ENV);
    await fresh.open();
    expect(grown.root).toBe(root);
    expect(grown.tabs.map((tab) => [tab.name, tab.rows, tab.cols, tab.chunks.map((chunk) => chunk.ref.x)])).toEqual(
      fresh.tabs.map((tab) => [tab.name, tab.rows, tab.cols, tab.chunks.map((chunk) => chunk.ref.x)]),
    );
    for (const [tab, row] of [[0, 0], [0, 2500], [0, 3999], [1, 10], [1, 3999]] as const) {
      await grown.load(tab, grown.chunkFor(tab, row));
      await fresh.load(tab, fresh.chunkFor(tab, row));
      for (let col = 0; col < 6; col++) expect(grown.cell(tab, row, col)).toEqual(fresh.cell(tab, row, col));
    }
    // And it can be edited and saved like any other.
    await grown.setCell(0, 3999, 0, "edited");
    const saved = await grown.save({ servers: root.servers, replicas: 1, signer: editKeySigner(keys.editKey), ...LOCAL_ENV });
    const reopened = new BigSheetStore(saved, [], LOCAL_ENV);
    await reopened.open();
    await reopened.load(0, reopened.chunkFor(0, 3999));
    expect(reopened.cell(0, 3999, 0)?.value).toBe("edited");
  }, 120_000);
});
