// This device's copy of each sheet (drafts never saved, and edits not yet saved), by sheet coordinate.
//
// Website: one localStorage key per sheet, as before; a sheet over the quota is not kept (save returns false).
// Desktop app: one file per sheet in the app's data folder, with no size limit. Saving returns at once (the copy
// is held in memory and written right after, in order per sheet); loading waits for any write still under way,
// and flushDocs() waits for all of them (run before the window closes).

import { invokeNative, isDesktopApp } from "./desktop";
import { kvGet, kvRemove, kvSet } from "./kv";

const KEY_PREFIX = "formstr-sheets:doc:";
/** Desktop: the latest copies written or read, as JSON text (so later changes to the objects don't leak in). */
const recent = new Map<string, string | null>();
const RECENT_LIMIT = 4;
/** Desktop: the last disk operation per sheet, so writes and removals land in the order they were made. */
const chains = new Map<string, Promise<void>>();
/** Desktop: how many times each sheet's copy was changed, so a retry never writes over a newer change. */
const versions = new Map<string, number>();
const RETRY_DELAYS_MS = [1000, 5000, 15000];

function remember(coordinate: string, json: string | null): void {
  recent.delete(coordinate);
  recent.set(coordinate, json);
  while (recent.size > RECENT_LIMIT) recent.delete(recent.keys().next().value as string);
}

function enqueue(coordinate: string, operation: () => Promise<void>): void {
  const next = (chains.get(coordinate) ?? Promise.resolve())
    .then(operation)
    .catch((error) => console.error("Could not update this sheet's copy on disk.", error));
  chains.set(coordinate, next);
  void next.then(() => {
    if (chains.get(coordinate) === next) chains.delete(coordinate);
  });
}

function bump(coordinate: string): number {
  const version = (versions.get(coordinate) ?? 0) + 1;
  versions.set(coordinate, version);
  return version;
}

/**
 * Runs a disk operation, retrying a few times while it is still the latest change to that sheet (a file
 * briefly locked by an antivirus or indexer on Windows). Later operations on the sheet wait for it.
 */
async function withRetry(coordinate: string, version: number, operation: () => Promise<unknown>): Promise<void> {
  for (let attempt = 0; ; attempt++) {
    try {
      await operation();
      return;
    } catch (error) {
      if (attempt >= RETRY_DELAYS_MS.length || versions.get(coordinate) !== version) throw error;
      await new Promise((resolve) => setTimeout(resolve, RETRY_DELAYS_MS[attempt]));
    }
  }
}

export function writeDocCopy(coordinate: string, value: unknown): boolean {
  let json: string;
  try {
    json = JSON.stringify(value);
  } catch {
    return false;
  }
  if (!isDesktopApp()) return kvSet(KEY_PREFIX + coordinate, json);
  remember(coordinate, json);
  const version = bump(coordinate);
  enqueue(coordinate, () => withRetry(coordinate, version, () => invokeNative("doc_write", { coordinate, json })));
  return true;
}

/**
 * Like writeDocCopy, but resolves only once the copy is on disk, and throws if it could not be written.
 * For state that other cleanup depends on (a big file's chunk list must be stored before old chunks go).
 */
export async function writeDocCopyNow(coordinate: string, value: unknown): Promise<void> {
  const json = JSON.stringify(value);
  if (!isDesktopApp()) {
    if (!kvSet(KEY_PREFIX + coordinate, json)) throw new Error("This device's storage is full.");
    return;
  }
  remember(coordinate, json);
  const version = bump(coordinate);
  const run = (chains.get(coordinate) ?? Promise.resolve()).then(() =>
    withRetry(coordinate, version, () => invokeNative("doc_write", { coordinate, json })),
  );
  const settled = run.catch(() => {});
  chains.set(coordinate, settled);
  void settled.then(() => {
    if (chains.get(coordinate) === settled) chains.delete(coordinate);
  });
  await run;
}

export function removeDocCopy(coordinate: string): void {
  if (!isDesktopApp()) {
    kvRemove(KEY_PREFIX + coordinate);
    return;
  }
  remember(coordinate, null);
  const version = bump(coordinate);
  enqueue(coordinate, () => withRetry(coordinate, version, () => invokeNative("doc_remove", { coordinate })));
}

export async function readDocCopy<T>(coordinate: string): Promise<T | null> {
  let json: string | null;
  if (!isDesktopApp()) {
    json = kvGet(KEY_PREFIX + coordinate);
  } else if (recent.has(coordinate)) {
    json = recent.get(coordinate) ?? null;
  } else {
    await chains.get(coordinate);
    json = await invokeNative<string | null>("doc_read", { coordinate }).catch(() => null);
    remember(coordinate, json);
  }
  if (json == null) return null;
  try {
    return JSON.parse(json) as T;
  } catch {
    return null;
  }
}

/** Desktop: resolves once every copy is on disk. */
export async function flushDocs(): Promise<void> {
  await Promise.all([...chains.values()]);
}

/** Tests only. */
export function __resetDocsForTests(): void {
  recent.clear();
  chains.clear();
  versions.clear();
}
