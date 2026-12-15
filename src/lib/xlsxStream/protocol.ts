// Messages between the main thread and the import worker.
//
// Back-pressure is credit based: the worker starts with CREDIT_WINDOW credits, every chunk message
// spends one, and the main thread returns a credit once it has finished with the chunk (encrypted
// and staged). With no credit the worker stops reading the file.
import type { ImportErrorCode } from "./errors";
import type { EmittedChunk, ImportSummary, ReadProgress, TabSummary } from "./runImport";

/** Chunks the worker may have in flight before it must wait for the main thread. */
export const CREDIT_WINDOW = 4;

export interface StartOptions {
  maxChunkBytes: number;
  /** What the file is (default xlsx). */
  format?: "xlsx" | "csv";
  stringBudgetBytes?: number;
  headRawBytes?: number;
  rawCap?: number;
  /** Send head previews, so the first rows can be shown before the file is read. */
  preview?: boolean;
}

/**
 * A file read in pieces on request instead of handed over whole: the desktop app's files on disk, which can be far
 * bigger than memory. The worker asks for byte ranges ("read"); the main thread answers ("range").
 */
export interface ByteSource {
  size: number;
  name: string;
  read(start: number, end: number): Promise<ArrayBuffer>;
}

export type MainToWorker =
  | { t: "start"; file: Blob | { remote: { size: number; name: string } }; options: StartOptions }
  | { t: "range"; id: number; bytes: ArrayBuffer }
  | { t: "rangeError"; id: number; message: string }
  | { t: "credit"; n: number }
  /** A smaller upload limit was learned; later cuts use it. */
  | { t: "limit"; maxChunkBytes: number }
  | { t: "cancel" };

/** A chunk as it crosses the thread boundary: the frame is a transferred ArrayBuffer. */
export type WireChunk = Omit<EmittedChunk, "frame"> & { frame: ArrayBuffer };

export type WorkerToMain =
  | { t: "read"; id: number; start: number; end: number }
  | { t: "chunk"; chunk: WireChunk }
  | { t: "tabDone"; summary: TabSummary }
  | { t: "progress"; progress: ReadProgress }
  | { t: "done"; summary: ImportSummary }
  | { t: "error"; code: ImportErrorCode; message: string; detail?: string };
