// Desktop: the state of a big spreadsheet file edited in place.
//
// Its rows live in chunks in the app's data folder (localBlobs.ts); the root, which lists those chunks, lives
// here, next to whether the file on disk is behind it (edits made since the last Ctrl+S). The root is written to
// disk before any chunk it no longer uses is deleted, so a crash at any moment leaves a complete sheet: the last
// root written, whose chunks are all still there.

import { downloadTabBody } from "../v2/blossom";
import { resolveChunks, type SheetRootV2 } from "../v2/root";
import { readDocCopy, removeDocCopy, writeDocCopyNow } from "./docs";
import { LOCAL_ENV, sweepLocalBlobs } from "./localBlobs";
import type { CsvDialect } from "../xlsxStream/csvStream";

export interface BigLocalState {
  root: SheetRootV2;
  /** Edits were made since the file was last written (they are in the chunks, not in the file yet). */
  fileDirty: boolean;
  savedAt: number;
  /**
   * Goes up with every store. Whoever stores must have read the one before: an open sheet working on an older
   * state (the file was read again, or another view stored meanwhile) is refused instead of storing over it.
   */
  gen: number;
  /** A .csv file: how it was written (encoding, byte-order mark, separator), so saving writes it the same way. */
  csv?: CsvDialect;
}

/** Work under way on a big file's state (a sheet storing its edits), by coordinate. */
const working = new Map<string, Promise<unknown>>();

/** Records work on a big file's state; reading the state waits for it (see bigWorkSettled). */
export function trackBigWork<T>(coordinate: string, work: Promise<T>): Promise<T> {
  const all = Promise.all([working.get(coordinate), work.catch(() => {})]);
  working.set(coordinate, all);
  void all.then(() => {
    if (working.get(coordinate) === all) working.delete(coordinate);
  });
  return work;
}

/** Resolves once nothing is storing the big file's state (a sheet just closed may still be storing its edits). */
export async function bigWorkSettled(coordinate: string): Promise<void> {
  while (working.has(coordinate)) await working.get(coordinate);
}

const keyOf = (coordinate: string) => `${coordinate}#local-root`;

export function loadBigLocal(coordinate: string): Promise<BigLocalState | null> {
  return readDocCopy<BigLocalState>(keyOf(coordinate));
}

export function removeBigLocal(coordinate: string): void {
  removeDocCopy(keyOf(coordinate));
}

/** Every chunk a root uses (its chunk lists, index files and whole-tab blobs). */
export async function localHolds(root: SheetRootV2): Promise<string[]> {
  const holds = new Set<string>();
  for (const tab of root.tabs) {
    if (tab.blob) holds.add(tab.blob.x);
    if (tab.chunks && !Array.isArray(tab.chunks)) holds.add(tab.chunks.index.x);
    const chunks = await resolveChunks(tab, root.servers, (ref, servers, type) => downloadTabBody(ref, servers, LOCAL_ENV, type));
    for (const chunk of chunks ?? []) holds.add(chunk.ref.x);
  }
  return [...holds];
}

/**
 * Stores the sheet's state, then deletes the chunks nothing uses any more. `holds` (when known, e.g. from the open
 * store) saves reading the chunk index again.
 */
export async function saveBigLocal(sheetId: string, coordinate: string, state: BigLocalState, holds?: string[]): Promise<void> {
  await writeDocCopyNow(keyOf(coordinate), state);
  const keep = holds ?? (await localHolds(state.root));
  // Every sheet has chunks: an empty list means something is wrong, and nothing is deleted on its word.
  if (keep.length === 0) return;
  await sweepLocalBlobs(sheetId, keep).catch((error) => console.warn("Old chunks of this file were not cleaned up yet.", error));
}

/**
 * A big file being read. The sheet opens on its first rows (a partial root, streamImport's onPartial) and fills in
 * while the rest is read; it is read-only until `final` is set, which happens once the state is stored on disk.
 */
export class OpeningFile {
  /** The latest root: partial while reading, then the final one. */
  root: SheetRootV2 | null = null;
  final: SheetRootV2 | null = null;
  error: string | null = null;
  /** Bytes read of the file, for the sheet's own progress line. */
  read = { done: 0, total: 0 };
  readonly controller = new AbortController();
  /** Settles when the read has finished, failed or been cancelled (and its clean-up is done). */
  settled: Promise<void> = Promise.resolve();
  private readonly partials = new WeakSet<SheetRootV2>();
  private readonly listeners = new Set<() => void>();

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private emit(): void {
    for (const listener of this.listeners) listener();
  }

  /** Was this root handed out by this read (a partial one, or the final one)? */
  owns(root: SheetRootV2 | null | undefined): boolean {
    return !!root && this.partials.has(root);
  }

  partial(root: SheetRootV2): void {
    if (this.final || this.error) return;
    this.partials.add(root);
    this.root = root;
    this.emit();
  }

  progress(done: number, total: number): void {
    if (this.final || this.error) return;
    this.read = { done, total };
    this.emit();
  }

  finish(root: SheetRootV2): void {
    this.partials.add(root);
    this.root = this.final = root;
    this.emit();
  }

  fail(message: string): void {
    if (this.final) return;
    this.error = message;
    this.emit();
  }
}

/** Big files being read (or read lately), by coordinate. */
const opening = new Map<string, OpeningFile>();

export function openingFile(coordinate: string): OpeningFile | undefined {
  return opening.get(coordinate);
}

export function setOpeningFile(coordinate: string, file: OpeningFile | null): void {
  if (file) opening.set(coordinate, file);
  else opening.delete(coordinate);
}
