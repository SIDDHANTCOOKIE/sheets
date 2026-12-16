// Desktop: files that are also kept on the user's storage servers (LocalFile.cloud).
//
// The file on disk stays the sheet being edited. After it is opened, and after every save, LibraryProvider uploads
// the same sheet as a cloud sheet (syncFileToCloud). This module holds what the screens show about that upload
// (uploading, uploaded at, failed and why), whether an upload is still owed (kept across restarts, so a failed one
// is retried the next time the sheet opens or saves), and the "also upload" choice offered when opening files.

import { kvGet, kvRemove, kvSet } from "./kv";
import type { LibraryEntry } from "../types";

export type CloudSyncStatus =
  | { state: "uploading"; done?: number; total?: number }
  | { state: "uploaded"; at: number }
  | { state: "failed"; error: string };

const statuses = new Map<string, CloudSyncStatus>();
const listeners = new Set<() => void>();

export function cloudSyncStatus(coordinate: string): CloudSyncStatus | undefined {
  return statuses.get(coordinate);
}

export function setCloudSyncStatus(coordinate: string, status: CloudSyncStatus | undefined): void {
  if (status) statuses.set(coordinate, status);
  else statuses.delete(coordinate);
  for (const listener of listeners) listener();
}

/** Calls `listener` whenever any sheet's upload status changes. Returns the unsubscribe function. */
export function onCloudSyncStatus(listener: () => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

const PENDING_PREFIX = "formstr-sheets:cloud-pending:";

/** An upload is owed: set before one starts, cleared once it has landed. */
export function cloudUploadOwed(coordinate: string): boolean {
  return kvGet(PENDING_PREFIX + coordinate) === "1";
}

export function setCloudUploadOwed(coordinate: string, owed: boolean): void {
  if (owed) kvSet(PENDING_PREFIX + coordinate, "1");
  else kvRemove(PENDING_PREFIX + coordinate);
}

const OPEN_UPLOAD_KEY = "formstr-sheets:open-upload";

/** The "also upload to my storage servers" choice offered when opening a file, remembered on this device. */
export function openUploadChoice(): boolean {
  return kvGet(OPEN_UPLOAD_KEY) === "1";
}

export function setOpenUploadChoice(on: boolean): void {
  kvSet(OPEN_UPLOAD_KEY, on ? "1" : "0");
}

/**
 * How a file also kept on the user's servers is listed on the relays: as the cloud sheet it is there. Its path and
 * file details stay on this device.
 */
export function listedEntry(entry: LibraryEntry): LibraryEntry {
  if (!entry.file) return entry;
  const { file: _file, draft: _draft, ...shared } = entry;
  return { ...shared, template: entry.template === "file" ? "import" : entry.template };
}

/** The relays list a synced file as its cloud sheet; on this device it stays the file (path, title, saves to it). */
export function keepLocalFiles(listed: LibraryEntry[], local: LibraryEntry[]): LibraryEntry[] {
  const files = new Map(local.filter((entry) => entry.file).map((entry) => [entry.coordinate, entry]));
  return listed.map((entry) => {
    const mine = files.get(entry.coordinate);
    return mine ? { ...entry, file: mine.file, draft: mine.draft, title: mine.title, template: mine.template } : entry;
  });
}

const LISTED_PREFIX = "formstr-sheets:cloud-listed:";

/** The name a file kept on the servers too was last listed under on the relays (null: not listed yet). */
export function cloudListedAs(coordinate: string): string | null {
  return kvGet(LISTED_PREFIX + coordinate);
}

export function setCloudListedAs(coordinate: string, title: string | null): void {
  if (title === null) kvRemove(LISTED_PREFIX + coordinate);
  else kvSet(LISTED_PREFIX + coordinate, title);
}
