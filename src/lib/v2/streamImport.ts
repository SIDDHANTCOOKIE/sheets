// Big xlsx import straight to Blossom, without ever holding the workbook in memory.
//
//   1. The worker (xlsxStream) reads the file and cuts each worksheet into chunks.
//   2. Each chunk is encrypted here as it arrives and its ciphertext staged in a Blob; the
//      plaintext is dropped. The worker waits (credits) while we are busy, so memory stays flat.
//   3. When the whole file is read every hash is known, so the upload is signed ONCE (BUD-11
//      multi-x; split only if a server cannot take a header that big) and the blobs are sent.
//   4. The root is built from the chunk lists, exactly as an editor save would build it.
//
// Nothing is uploaded until the file has been read completely: a file that fails to parse costs
// no signer prompt and leaves nothing behind on the servers.
import type { FileSigner } from "@formstr/drive-sdk";
import { finishBlossomRoot, type TabMemory } from "../crypto";
import { WORKBOOK_SCHEMA, type WorkbookDocument, type WorkbookSheet } from "../workbook";
import { randomId } from "../utils";
import { importXlsxStreaming, type ImportClientOptions } from "../xlsxStream/client";
import type { ByteSource, StartOptions } from "../xlsxStream/protocol";
import type { EmittedChunk, ImportSummary } from "../xlsxStream/runImport";
import {
  MAX_REPLICAS,
  PayloadTooLargeError,
  chunkLimitFor,
  encryptFrame,
  learnServerLimit,
  preflightChunkSize,
  sanitizeServers,
  uploadStaged,
  type BlossomEnv,
  type StagedBlob,
  type UploadedBlob,
} from "./blossom";
import { MAX_CHUNK_BYTES } from "./chunks";
import type { UploadProgress, UploadTabProgress } from "./progress";
import { buildBlossomRoot, NoStorageServerError, type ChunkEntry, type SheetRootV2 } from "./root";

/** xlsx files above this size use the streaming import; smaller ones keep the full-fidelity in-memory importer. */
export const STREAM_IMPORT_MIN_BYTES = 8 * 1024 * 1024;

export interface StreamImportOptions {
  title: string;
  servers: string[];
  replicas?: number;
  signer?: FileSigner;
  /** The user's own signer, used once if the servers refuse `signer` (the new sheet's edit key). */
  fallbackSigner?: FileSigner;
  env?: BlossomEnv;
  onProgress?: (progress: UploadProgress) => void;
  signal?: AbortSignal;
  /** Test hook passed to the worker client. */
  createWorker?: ImportClientOptions["createWorker"];
  /** Test hook: chunk writer knobs (a smaller max gives several chunks from a small file). */
  start?: Partial<StartOptions>;
  /**
   * Store each chunk as soon as it is cut, instead of staging the whole file and uploading it under one signature.
   * Memory stays flat however big the file is. Used for the chunk store on this computer, where signing is free.
   */
  uploadEach?: boolean;
  /** A file on this computer: progress speaks of opening it, not of uploading. */
  localFile?: string;
  /** What the file is (default xlsx). */
  format?: "xlsx" | "csv";
  /**
   * With uploadEach: called with a root over what is read so far (the first rows within a moment, then more), so the
   * sheet can be shown while the rest is read. Every chunk it names is already stored. The tabs of every partial root
   * and of the final one have the same ids, in the same places; only the last tab shown grows, and new tabs are added
   * after it. Nothing should be edited before the import finishes.
   */
  onPartial?: (root: SheetRootV2) => void;
  /** Least time between partial roots after the first (default 1000 ms; tests use 0). */
  partialEveryMs?: number;
}

export interface StreamImportResult {
  root: SheetRootV2;
  summary: ImportSummary;
  /** Hashes of the preview blobs stored for onPartial: a sheet shown on a partial root may still read them. */
  previews: string[];
}

const mb = (bytes: number) => `${(bytes / 1024 / 1024).toFixed(bytes < 10 * 1024 * 1024 ? 1 : 0)} MB`;

export async function importXlsxToBlossom(file: Blob | ByteSource, options: StreamImportOptions): Promise<StreamImportResult> {
  const servers = sanitizeServers(options.servers);
  if (!options.signer || servers.length === 0) throw new NoStorageServerError();
  const signer = options.signer;
  const fallbackSigner = options.fallbackSigner;
  const replicas = Math.max(1, options.replicas ?? MAX_REPLICAS);

  const progress: UploadProgress = {
    phase: "preparing",
    message: options.localFile ? "Reading the file…" : "Checking your storage servers…",
    tabs: [],
    bytesDone: 0,
    bytesTotal: 0,
    blobsDone: 0,
    blobsTotal: 0,
    servers,
    local: options.localFile ? { file: options.localFile, action: "opening" } : undefined,
  };
  const publish = (patch: Partial<UploadProgress>) => options.onProgress?.({ ...Object.assign(progress, patch) });
  const fail = (error: unknown): never => {
    publish({ phase: "error", message: options.localFile ? "The file could not be opened." : "The import did not finish. Nothing was added to your library.", error: error instanceof Error ? error.message : String(error) });
    throw error;
  };

  try {
    options.signal?.throwIfAborted();
    publish({});
    // Learn upload limits before reading anything, so chunks are cut to fit the first time.
    await preflightChunkSize(servers, MAX_CHUNK_BYTES, options.env);

    // 1-2. Read and stage.
    const staged = new Map<string, StagedBlob>();
    const storedEach = new Map<string, UploadedBlob>();
    let storedCount = 0;
    const tabs: UploadTabProgress[] = [];

    // What can be shown while reading (onPartial): per tab, the head preview and the chunks after it, or, once the
    // tab is read, its real chunk list.
    const startedAt = Date.now();
    const tabIds: string[] = [];
    const tabId = (tab: number) => (tabIds[tab] ??= randomId(8));
    const shown: { name: string; hidden?: boolean; cols: number; preview?: ChunkEntry; tail: ChunkEntry[]; done?: ChunkEntry[] }[] = [];
    const shownTab = (tab: number, name?: string) => (shown[tab] ??= { name: name ?? `Sheet ${tab + 1}`, cols: 0, tail: [] });
    let partialTimer: ReturnType<typeof setTimeout> | null = null;
    let partialAt = 0;
    let finished = false;
    const sendPartial = () => {
      partialTimer = null;
      if (finished || !options.onPartial) return;
      const lists: ChunkEntry[][] = [];
      const sheets: WorkbookSheet[] = [];
      for (let tab = 0; tab < shown.length; tab++) {
        const info = shown[tab];
        let chunks = info?.done ?? null;
        if (!chunks && info?.preview) {
          // Chunks may finish storing out of order: only the unbroken run after the preview is shown.
          chunks = [info.preview];
          info.tail.sort((a, b) => a.rowStart - b.rowStart);
          for (const chunk of info.tail) {
            const last = chunks[chunks.length - 1];
            if (chunk.rowStart !== last.rowStart + last.rowCount) break;
            chunks.push(chunk);
          }
        }
        // Tabs are read in order: the first one with nothing to show yet ends what is shown.
        if (!info || !chunks) break;
        const last = chunks[chunks.length - 1];
        lists.push(chunks);
        sheets.push({
          id: tabId(tab),
          name: info.name,
          order: tab,
          hidden: info.hidden || undefined,
          rowCount: last ? last.rowStart + last.rowCount : 0,
          colCount: info.cols,
          cells: {},
        });
      }
      if (sheets.length === 0) return;
      partialAt = Date.now();
      const doc: WorkbookDocument = {
        schema: WORKBOOK_SCHEMA,
        version: 1,
        title: options.title,
        activeSheetId: (sheets.find((sheet) => !sheet.hidden) ?? sheets[0]).id,
        createdAt: startedAt,
        updatedAt: startedAt,
        sheets,
      };
      options.onPartial(buildBlossomRoot(doc, lists, servers));
    };
    /** The first rows go out at once; after that, at most about once a second. */
    const partialSoon = () => {
      if (!options.onPartial || !options.uploadEach || partialTimer) return;
      partialTimer = setTimeout(sendPartial, partialAt === 0 ? 0 : Math.max(0, (options.partialEveryMs ?? 1000) - (Date.now() - partialAt)));
    };

    const chunkWork = new Set<Promise<void>>();
    const previews: string[] = [];
    const storeChunk = async (chunk: EmittedChunk): Promise<void> => {
      const item = await encryptFrame(chunk.frame);
      if (!options.uploadEach) {
        staged.set(`${chunk.tab}:${chunk.id}`, item);
        return;
      }
      const [stored] = await uploadStaged([item], { servers, signer, fallbackSigner, replicas, ...options.env });
      if (chunk.preview) {
        // Shown until the tab is read; never part of the sheet (the store on this computer sweeps it later).
        const info = shownTab(chunk.tab);
        info.preview = { id: chunk.id, ref: stored.ref, rowStart: 0, rowCount: chunk.rowCount, cells: chunk.cells };
        previews.push(stored.ref.x);
        info.cols = Math.max(info.cols, chunk.cols ?? 0);
        partialSoon();
        return;
      }
      storedEach.set(`${chunk.tab}:${chunk.id}`, stored);
      storedCount += 1;
      if (!chunk.isHead) {
        shownTab(chunk.tab).tail.push({ id: chunk.id, ref: stored.ref, rowStart: chunk.rowStart, rowCount: chunk.rowCount, cells: chunk.cells });
        partialSoon();
      }
      publish({ phase: "uploading", blobsDone: storedCount });
    };

    const handle = importXlsxStreaming(
      file,
      {
        onChunk: (chunk) => {
          const work = storeChunk(chunk);
          chunkWork.add(work);
          void work.finally(() => chunkWork.delete(work)).catch(() => {});
          return work;
        },
        onTabDone: (summary) => {
          tabs[summary.tab] = { name: summary.name, chunks: summary.chunks, stored: 0 };
          if (options.onPartial && options.uploadEach) {
            // The tab's last chunks may still be being stored: its real list is shown once they are.
            void Promise.all([...chunkWork])
              .then(() => {
                const info = shownTab(summary.tab, summary.name);
                info.name = summary.name;
                info.hidden = summary.hidden;
                info.cols = summary.cols;
                const done: ChunkEntry[] = [];
                for (const entry of summary.entries) {
                  const blob = storedEach.get(`${summary.tab}:${entry.id}`);
                  if (!blob) return; // failed: the import itself reports it
                  done.push({ id: entry.id, ref: blob.ref, rowStart: entry.rowStart, rowCount: entry.rowCount, cells: entry.cells });
                }
                info.done = done;
                info.preview = undefined;
                info.tail = [];
                partialSoon();
              })
              .catch(() => {});
          }
          publish({ tabs: [...tabs] });
        },
        onProgress: (read) => {
          if (options.onPartial) shownTab(read.tab, read.tabName).name = read.tabName;
          publish({
            message: `Reading '${read.tabName}' (${read.tab + 1} of ${read.tabCount}): ${mb(read.bytesRead)} of ${mb(read.bytesTotal)}, ${read.cells.toLocaleString()} cells`,
            ...(options.localFile ? { bytesDone: read.bytesRead, bytesTotal: read.bytesTotal } : {}),
          });
        },
      },
      {
        ...options.start,
        preview: !!(options.onPartial && options.uploadEach),
        format: options.format,
        maxChunkBytes: Math.min(options.start?.maxChunkBytes ?? Infinity, chunkLimitFor(servers)),
        createWorker: options.createWorker,
      },
    );
    const abort = () => handle.cancel();
    options.signal?.addEventListener("abort", abort, { once: true });
    let summary: ImportSummary;
    try {
      summary = await handle.promise;
    } catch (error) {
      // Cancelled or failed: chunks still being stored land before this rejects, so the caller's clean-up
      // (which deletes what this import stored) can't run ahead of a chunk and leave it behind on disk.
      await Promise.allSettled([...chunkWork]);
      throw error;
    } finally {
      options.signal?.removeEventListener("abort", abort);
      finished = true;
      if (partialTimer) clearTimeout(partialTimer);
    }
    options.signal?.throwIfAborted();

    // 3. One authorization over every hash, then upload in manifest order.
    const order = summary.tabs.flatMap((tab) => tab.entries.map((entry) => ({ tab: tab.tab, entry })));
    const storedInOrder = options.uploadEach
      ? order.map(({ tab, entry }) => {
          const blob = storedEach.get(`${tab}:${entry.id}`);
          if (!blob) throw new Error(`Chunk ${entry.id} of tab ${tab + 1} was never stored.`);
          return blob;
        })
      : null;
    storedEach.clear();
    const items = storedInOrder ? [] : order.map(({ tab, entry }) => {
      const item = staged.get(`${tab}:${entry.id}`);
      if (!item) throw new Error(`Chunk ${entry.id} of tab ${tab + 1} was never received.`);
      return item;
    });
    staged.clear();
    const tabNames = summary.tabs.map((tab) => ({ name: tab.name, chunks: tab.chunks, stored: 0 }));
    if (!storedInOrder) publish({
      message: `Sending ${items.length} encrypted file${items.length === 1 ? "" : "s"} (${summary.cells.toLocaleString()} cells)…`,
      tabs: tabNames,
      blobsTotal: items.length,
      blobsDone: 0,
    });
    const tabOfIndex = order.map(({ tab }) => tab);
    const upload = (list: StagedBlob[], trackTabs: boolean) =>
      uploadStaged(list, {
        servers,
        signer,
        fallbackSigner,
        replicas,
        ...options.env,
        onProgress: (event) => {
          const patch: Partial<UploadProgress> = { phase: "uploading", bytesDone: event.bytesDone, bytesTotal: event.bytesTotal };
          if (trackTabs) {
            const stored = tabNames.map(() => 0);
            tabOfIndex.slice(0, event.blobsDone).forEach((tab) => (stored[tab] += 1));
            patch.blobsDone = event.blobsDone;
            patch.tabs = tabNames.map((tab, i) => ({ ...tab, stored: stored[i] }));
          }
          publish(patch);
        },
      });
    let uploaded: UploadedBlob[];
    try {
      uploaded = storedInOrder ?? (await upload(items, true));
    } catch (error) {
      if (error instanceof PayloadTooLargeError) {
        learnServerLimit(error.server, error.size);
        throw new Error(
          `${error.server} refused a ${mb(error.size)} piece of this file. Its limit is now known: import the file again and the pieces will be cut smaller.`,
        );
      }
      throw error;
    }

    // 4. Root.
    const now = Date.now();
    const sheets = summary.tabs.map(
      (tab, order): WorkbookSheet => ({
        id: tabId(order),
        name: tab.name,
        order,
        hidden: tab.hidden || undefined,
        rowCount: tab.rows,
        colCount: tab.cols,
        cells: {},
      }),
    );
    const doc: WorkbookDocument = {
      schema: WORKBOOK_SCHEMA,
      version: 1,
      title: options.title,
      activeSheetId: (sheets.find((sheet) => !sheet.hidden) ?? sheets[0]).id,
      createdAt: now,
      updatedAt: now,
      sheets,
    };
    let next = 0;
    const memory: TabMemory[] = summary.tabs.map((tab) =>
      tab.entries.map((entry) => {
        const blob = uploaded[next++];
        return { id: entry.id, ref: blob.ref, rowStart: entry.rowStart, rowCount: entry.rowCount, cells: entry.cells, servers: blob.servers };
      }),
    );
    const root = await finishBlossomRoot(doc, memory, (frames) =>
      Promise.all(frames.map(encryptFrame)).then((list) => upload(list, false)),
    );
    publish({
      phase: "done",
      message: options.localFile
        ? `${summary.cells.toLocaleString()} cells ready. Nothing left this computer.`
        : `Imported ${summary.cells.toLocaleString()} cells. All files are stored and encrypted.`,
      blobsDone: order.length,
    });
    return { root, summary, previews };
  } catch (error) {
    return fail(error);
  }
}
