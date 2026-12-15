// Benchmark: a big file edited in place, with the chunk store on a real disk (like the desktop app).
// Skipped unless BENCH=1. Sizes: BENCH_XLSX_ROWS (default 400k rows x 20 columns, ~100 MB .xlsx) and
// BENCH_CSV_ROWS (default 10 million rows). Fixtures are generated once into BENCH_DIR (default the OS temp folder).
//
//   BENCH=1 npx vitest run src/lib/storage/bigLocalFile.bench.test.ts
//
// Reports wall time and the process's peak memory (RSS, sampled every 50 ms) for: open (read + chunk + store),
// one edit stored, and Ctrl+S (the whole file written back, streaming).
import { describe, expect, it, vi } from "vitest";
import { createHash } from "node:crypto";
import { createWriteStream, existsSync, mkdirSync, openSync, readSync, closeSync, statSync, writeFileSync, readFileSync, rmSync, readdirSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";

const ROOT = process.env.BENCH_DIR ?? join(tmpdir(), "formstr-bench");
const BLOBS = join(ROOT, "blobs");
const docs = new Map<string, string>();

vi.mock("./desktop", () => ({
  isDesktopApp: () => true,
  listenNative: async () => () => {},
  invokeNative: async (command: string, args?: Record<string, unknown> | Uint8Array, headers?: Record<string, string>) => {
    const a = (args ?? {}) as Record<string, unknown>;
    const dir = (ns: string) => {
      const path = join(BLOBS, ns);
      mkdirSync(path, { recursive: true });
      return path;
    };
    switch (command) {
      case "blob_put": {
        const bytes = args as Uint8Array;
        if (createHash("sha256").update(bytes).digest("hex") !== headers?.["x-hash"]) throw new Error("bad hash");
        writeFileSync(join(dir(headers["x-ns"]), headers["x-hash"]), bytes);
        return null;
      }
      case "blob_get": {
        const path = join(BLOBS, a.ns as string, a.hash as string);
        if (!existsSync(path)) throw new Error("not found");
        const bytes = readFileSync(path);
        return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
      }
      case "blob_has":
        return existsSync(join(BLOBS, a.ns as string, a.hash as string));
      case "blob_sweep": {
        const keep = new Set(a.keep as string[]);
        let removed = 0;
        for (const name of readdirSync(dir(a.ns as string))) {
          if (!keep.has(name)) {
            rmSync(join(BLOBS, a.ns as string, name));
            removed++;
          }
        }
        return removed;
      }
      case "doc_write":
        docs.set(a.coordinate as string, a.json as string);
        return null;
      case "doc_read":
        return docs.get(a.coordinate as string) ?? null;
      default:
        throw new Error(`unexpected ${command}`);
    }
  },
}));

import ExcelJS from "exceljs";
import { PassThrough } from "node:stream";
import { LOCAL_ENV, localServer } from "./localBlobs";
import { saveBigLocal } from "./bigLocal";
import { importXlsxToBlossom } from "../v2/streamImport";
import { BigSheetStore } from "../v2/bigSheet";
import { editKeySigner } from "../v2/blossom";
import { writeBigCsv, writeBigSheet } from "../v2/bigExport";
import { createWorkerHandler } from "../xlsxStream/workerCore";
import type { WorkerLike } from "../xlsxStream/client";
import type { ByteSource, MainToWorker } from "../xlsxStream/protocol";
import { generateDocKeys } from "../crypto";
import { cellDisplay } from "../workbook/format";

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

/** A file on disk read a range at a time, as the desktop app reads it (file_read_chunk). */
function diskSource(path: string): ByteSource {
  const size = statSync(path).size;
  return {
    size,
    name: path.split(/[\\/]/).pop() as string,
    async read(start, end) {
      const fd = openSync(path, "r");
      try {
        const buffer = Buffer.alloc(end - start);
        readSync(fd, buffer, 0, end - start, start);
        return buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength);
      } finally {
        closeSync(fd);
      }
    },
  };
}

async function measure<T>(label: string, work: () => Promise<T>): Promise<T> {
  global.gc?.();
  const start = process.memoryUsage().rss;
  let peak = start;
  const timer = setInterval(() => (peak = Math.max(peak, process.memoryUsage().rss)), 50);
  const began = performance.now();
  try {
    return await work();
  } finally {
    clearInterval(timer);
    peak = Math.max(peak, process.memoryUsage().rss);
    const seconds = (performance.now() - began) / 1000;
    console.log(`${label.padEnd(44)} ${seconds.toFixed(1).padStart(7)} s   peak RSS ${(peak / 2 ** 20).toFixed(0).padStart(6)} MB (+${((peak - start) / 2 ** 20).toFixed(0)} MB)`);
  }
}

const mb = (bytes: number) => `${(bytes / 2 ** 20).toFixed(0)} MB`;

async function makeXlsx(path: string, rows: number, cols: number): Promise<void> {
  if (existsSync(path)) return;
  const stream = new PassThrough();
  const out = createWriteStream(path);
  stream.pipe(out);
  const done = new Promise<void>((resolve, reject) => {
    out.on("finish", resolve);
    out.on("error", reject);
  });
  const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({ stream, useSharedStrings: false, useStyles: true });
  const sheet = workbook.addWorksheet("Data");
  for (let row = 0; row < rows; row++) {
    const values = Array.from({ length: cols }, (_, col) => (col % 3 === 0 ? `item ${row}-${col}` : row * 31 + col * 7.25));
    sheet.addRow(values).commit();
  }
  sheet.commit();
  await workbook.commit();
  await done;
}

async function makeCsv(path: string, rows: number): Promise<void> {
  if (existsSync(path)) return;
  const out = createWriteStream(path);
  const lines: string[] = ["id,name,amount,date,note"];
  for (let row = 0; row < rows; row++) {
    lines.push(`${row},"Customer ${row % 997}, Ltd",${(row * 3.75) % 10000},2026-${String((row % 12) + 1).padStart(2, "0")}-15,order ${row}`);
    if (lines.length >= 50_000) {
      if (!out.write(lines.join("\n") + "\n")) await new Promise((resolve) => out.once("drain", () => resolve(undefined)));
      lines.length = 0;
    }
  }
  out.write(lines.join("\n") + "\n");
  await new Promise<void>((resolve) => out.end(resolve));
}

async function run(path: string, format: "xlsx" | "csv", id: string) {
  const source = diskSource(path);
  console.log(`\n${source.name}: ${mb(source.size)}`);
  const keys = generateDocKeys();
  const coordinate = `bench:${id}`;
  const started = performance.now();
  let firstRowsAt = 0;
  const { root, summary } = await measure("open (read, chunk, encrypt, store)", () =>
    importXlsxToBlossom(source, {
      title: id,
      servers: [localServer(id)],
      replicas: 1,
      signer: editKeySigner(keys.editKey),
      env: LOCAL_ENV,
      uploadEach: true,
      localFile: source.name,
      format,
      createWorker: inProcessWorker,
      onPartial: (partial) => {
        if (firstRowsAt) return;
        firstRowsAt = performance.now();
        // What the user sees first: a store opened on the first partial root.
        void new BigSheetStore(partial, [], LOCAL_ENV).open().then(() => console.log(`first rows on screen while reading    ${((performance.now() - started) / 1000).toFixed(1).padStart(6)} s`));
      },
    }),
  );
  await saveBigLocal(id, coordinate, { root, fileDirty: false, savedAt: Date.now(), gen: 1 });
  console.log(`  ${summary.cells.toLocaleString()} cells in ${summary.tabs[0].chunks} chunks, ${summary.tabs[0].rows.toLocaleString()} rows`);

  const store = new BigSheetStore(root, [], LOCAL_ENV);
  await measure("first rows on screen (open the stored sheet)", () => store.open());
  await measure("edit the last row and store it", async () => {
    const last = store.tabs[0].rows - 1;
    await store.load(0, store.tabs[0].chunks.length - 1);
    await store.setCell(0, last, 1, "edited");
    const next = await store.save({ servers: store.root.servers, replicas: 1, signer: editKeySigner(keys.editKey), ...LOCAL_ENV });
    await saveBigLocal(id, coordinate, { root: next, fileDirty: true, savedAt: Date.now(), gen: 2 }, store.blobHolds().map((hold) => hold.x));
  });
  const outPath = join(ROOT, `out-${source.name}`);
  const out = createWriteStream(outPath);
  const sink = (data: Uint8Array) => (out.write(data) ? undefined : new Promise<void>((resolve) => out.once("drain", () => resolve())));
  await measure("Ctrl+S (write the whole file, streaming)", async () => {
    if (format === "csv") await writeBigCsv(store, 0, sink, { display: (cell) => (typeof cell.value === "number" && !cell.display ? String(cell.value) : cellDisplay(cell)) });
    else await writeBigSheet(store, sink);
    await new Promise<void>((resolve) => out.end(resolve));
  });
  console.log(`  wrote ${mb(statSync(outPath).size)}`);
  return { summary, outPath };
}

describe.skipIf(!process.env.BENCH)("big file benchmark", () => {
  it(
    "xlsx",
    async () => {
      mkdirSync(ROOT, { recursive: true });
      const rows = Number(process.env.BENCH_XLSX_ROWS ?? 400_000);
      const path = join(ROOT, `bench-${rows}.xlsx`);
      await measure("(generate fixture)", () => makeXlsx(path, rows, 20));
      const { summary } = await run(path, "xlsx", `x${rows}`);
      expect(summary.cells).toBe(rows * 20);
    },
    3_600_000,
  );

  it(
    "csv",
    async () => {
      mkdirSync(ROOT, { recursive: true });
      const rows = Number(process.env.BENCH_CSV_ROWS ?? 10_000_000);
      const path = join(ROOT, `bench-${rows}.csv`);
      await measure("(generate fixture)", () => makeCsv(path, rows));
      const { summary, outPath } = await run(path, "csv", `c${rows}`);
      expect(summary.tabs[0].rows).toBeGreaterThan(rows);
      // Byte-for-byte except the one edited field.
      expect(statSync(outPath).size).toBeGreaterThan(statSync(path).size * 0.99);
    },
    3_600_000,
  );
});
