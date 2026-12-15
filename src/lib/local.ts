import type { DocCache, LibraryEntry, SheetDocument } from "./types";
import { kvGet, kvGetJson, kvRemove, kvSet, kvSetJson } from "./storage/kv";
import { readDocCopy, removeDocCopy, writeDocCopy } from "./storage/docs";

// localStorage on the website, files in the desktop app (see storage/kv.ts and storage/docs.ts).
const PREFIX = "formstr-sheets:";

function read<T>(key: string): T | null {
  return kvGetJson<T>(PREFIX + key);
}

function write(key: string, value: unknown): boolean {
  return kvSetJson(PREFIX + key, value);
}

function remove(key: string): void {
  kvRemove(PREFIX + key);
}

export function loadLibraryCache(pubkey: string): LibraryEntry[] {
  return read<LibraryEntry[]>(`library:${pubkey}`) ?? [];
}

export function saveLibraryCache(pubkey: string, entries: LibraryEntry[]): void {
  write(`library:${pubkey}`, entries);
}

/** This device's copy of a sheet. Async: in the desktop app it is read from a file. */
export function loadDocCache(entry: LibraryEntry): Promise<DocCache | null> {
  return readDocCopy<DocCache>(entry.coordinate);
}

/**
 * Stores the device copy of a sheet. Returns false when it could not be stored
 * (on the website, usually because a large sheet exceeds the localStorage quota). In that case
 * any older copy is removed: left in place, an older copy marked pending would
 * be preferred on the next load over the newer version.
 */
export function saveDocCache(
  entry: LibraryEntry,
  doc: SheetDocument,
  meta: { savedAt?: number; eventCreatedAt?: number; eventId?: string; pending?: boolean } = {},
): boolean {
  const stored = writeDocCopy(entry.coordinate, {
    doc,
    savedAt: meta.savedAt ?? Date.now(),
    eventCreatedAt: meta.eventCreatedAt,
    eventId: meta.eventId,
    pending: meta.pending,
  } satisfies DocCache);
  if (!stored) removeDocCopy(entry.coordinate);
  return stored;
}

export function removeDocCache(entry: LibraryEntry): void {
  removeDocCopy(entry.coordinate);
}

export function clearLibraryCache(pubkey: string): void {
  remove(`library:${pubkey}`);
}

export function loadHiddenCoordinates(pubkey: string): string[] {
  return read<string[]>(`hidden:${pubkey}`) ?? [];
}

export function saveHiddenCoordinates(pubkey: string, coordinates: string[]): void {
  write(`hidden:${pubkey}`, coordinates);
}

export function loadProfileCache(): Record<string, unknown> {
  return read<Record<string, unknown>>("profiles") ?? {};
}

export function saveProfileCache(profiles: Record<string, unknown>): void {
  write("profiles", profiles);
}

export function getTheme(): "light" | "dark" {
  const theme = kvGet(`${PREFIX}theme`) ?? kvGet("formstr-sheets-theme");
  if (theme === "light" || theme === "dark") return theme;
  return typeof window !== "undefined" &&
    window.matchMedia?.("(prefers-color-scheme: dark)").matches
    ? "dark"
    : "light";
}

export function setTheme(theme: "light" | "dark"): void {
  kvSet(`${PREFIX}theme`, theme);
  kvRemove("formstr-sheets-theme");
  document.documentElement.dataset.theme = theme;
  document
    .querySelector('meta[name="theme-color"]')
    ?.setAttribute("content", theme === "dark" ? "#141414" : "#ffffff");
}

/**
 * Which of the user's Blossom servers uploads go to. Every ticked server gets a copy of every
 * blob, so ticking N servers means N-fold upload bandwidth and storage.
 */
export interface UploadPrefs {
  /** Servers the user unticked: still used to read sheets, never uploaded to. */
  off: string[];
  /** When the choice was made (unix seconds); the newer of the device copy and the account copy wins. 0 = never set. */
  at?: number;
}

export function loadUploadPrefs(pubkey: string): UploadPrefs {
  const stored = read<Partial<UploadPrefs>>(`upload-prefs:${pubkey}`);
  return {
    off: Array.isArray(stored?.off) ? stored.off.filter((url) => typeof url === "string") : [],
    at: typeof stored?.at === "number" ? stored.at : 0,
  };
}

export function saveUploadPrefs(pubkey: string, prefs: UploadPrefs): void {
  write(`upload-prefs:${pubkey}`, prefs);
}
