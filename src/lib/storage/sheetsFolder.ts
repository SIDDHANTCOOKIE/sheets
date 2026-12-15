// Desktop: every cloud sheet keeps a real .xlsx copy in Documents/Formstr Sheets, like a synced folder.
//
// The copy is written after the sheet is saved or opened on this device (it is a copy: the sheet itself lives on
// the user's relays and storage servers). Renaming the sheet renames the file; deleting the sheet deletes it.
// Opening a copy from Explorer or Finder opens its sheet, and a copy changed outside the app (edited in Excel,
// say) is noticed when its sheet is opened, so those changes can be taken in.

import type { SheetDocument } from "../types";
import { fileStat, isDesktopApp, removeFromSheetsFolder, sheetsFolder, writeFileAt, type FileStat } from "../platform";
import { kvGetJson, kvSetJson } from "./kv";

/** A cloud sheet's copy in the folder, as last written by the app. */
export interface FolderCopy extends FileStat {
  path: string;
}

const INDEX_KEY = "formstr-sheets:folder-copies";

type Index = Record<string, FolderCopy>;

function readIndex(): Index {
  return kvGetJson<Index>(INDEX_KEY) ?? {};
}

let folderPath: Promise<string> | null = null;
function folder(): Promise<string> {
  folderPath ??= sheetsFolder().catch((error) => {
    folderPath = null;
    throw error;
  });
  return folderPath;
}

/** A sheet title as a file name that works on Windows, macOS and Linux. */
export function fileNameFor(title: string): string {
  const cleaned = title
    // eslint-disable-next-line no-control-regex
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[. ]+$/, "")
    .slice(0, 80)
    .trim();
  // Names Windows keeps for devices.
  const reserved = /^(con|prn|aux|nul|com\d|lpt\d)$/i.test(cleaned);
  return cleaned && !reserved ? cleaned : "Untitled";
}

function samePath(a: string, b: string): boolean {
  // Windows and macOS treat names case-insensitively, the usual setup on both.
  return a.localeCompare(b, undefined, { sensitivity: "accent" }) === 0;
}

function joinPath(dir: string, name: string): string {
  const separator = dir.includes("\\") ? "\\" : "/";
  return dir.endsWith(separator) ? dir + name : dir + separator + name;
}

// One write at a time: two sheets renamed to the same title must not pick the same file.
let queue: Promise<unknown> = Promise.resolve();
function serial<T>(task: () => Promise<T>): Promise<T> {
  const run = queue.then(task, task);
  queue = run.catch(() => {});
  return run;
}

/**
 * Writes (or rewrites) a cloud sheet's copy. Never overwrites a file in the folder that isn't this sheet's, nor this
 * sheet's copy while it holds changes made outside the app that the user hasn't loaded or set aside yet (the
 * editor offers them: changedFolderCopy). Resolves null when nothing was written.
 */
export function writeFolderCopy(coordinate: string, doc: SheetDocument): Promise<FolderCopy | null> {
  if (!isDesktopApp()) return Promise.resolve(null);
  return serial(async () => {
    const dir = await folder();
    const index = readIndex();
    const current = index[coordinate];
    if (current) {
      const now = await fileStat(current.path).catch(() => null);
      if (now && (now.size !== current.size || now.modified !== current.modified)) return null;
    }
    const taken = Object.entries(index)
      .filter(([other]) => other !== coordinate)
      .map(([, copy]) => copy.path);
    const base = fileNameFor(doc.title);
    let path = "";
    for (let n = 1; n < 1000; n++) {
      const candidate = joinPath(dir, n === 1 ? `${base}.xlsx` : `${base} (${n}).xlsx`);
      if (taken.some((other) => samePath(other, candidate))) continue;
      if (current && samePath(current.path, candidate)) {
        path = current.path;
        break;
      }
      // A file the user put there themselves stays theirs.
      if (await fileStat(candidate).catch(() => null)) continue;
      path = candidate;
      break;
    }
    if (!path) return null;
    const { xlsxBlob } = await import("../xlsx");
    const stat = await writeFileAt(path, await xlsxBlob(doc));
    if (current && !samePath(current.path, path)) await removeFromSheetsFolder(current.path).catch(() => {});
    const copy: FolderCopy = { path, ...stat };
    kvSetJson(INDEX_KEY, { ...readIndex(), [coordinate]: copy });
    return copy;
  });
}

/** Deletes a sheet's copy (the sheet was deleted, or left this device's library). */
export function removeFolderCopy(coordinate: string): Promise<void> {
  if (!isDesktopApp()) return Promise.resolve();
  return serial(async () => {
    const index = readIndex();
    const current = index[coordinate];
    if (!current) return;
    await folder();
    await removeFromSheetsFolder(current.path).catch(() => {});
    delete index[coordinate];
    kvSetJson(INDEX_KEY, index);
  });
}

/** The sheet whose copy is at `path`, if any (a copy opened from Explorer or Finder). */
export function sheetOfFolderPath(path: string): string | null {
  for (const [coordinate, copy] of Object.entries(readIndex())) {
    if (samePath(copy.path, path)) return coordinate;
  }
  return null;
}

/**
 * The sheet's copy, when it was changed outside the app since the app last wrote it (edited in Excel, say).
 * null when it is unchanged, missing, or this sheet has none.
 */
export async function changedFolderCopy(coordinate: string): Promise<FolderCopy | null> {
  if (!isDesktopApp()) return null;
  const copy = readIndex()[coordinate];
  if (!copy) return null;
  await folder();
  const stat = await fileStat(copy.path).catch(() => null);
  if (!stat || (stat.size === copy.size && stat.modified === copy.modified)) return null;
  return { path: copy.path, ...stat };
}

/** Marks the copy as seen as it is now (its outside changes were taken in, or turned down). */
export function acceptFolderCopy(coordinate: string, stat: FileStat): void {
  const index = readIndex();
  const copy = index[coordinate];
  if (!copy) return;
  index[coordinate] = { ...copy, size: stat.size, modified: stat.modified };
  kvSetJson(INDEX_KEY, index);
}

/** The folder's path, for "Show in folder". */
export function sheetsFolderPath(): Promise<string> {
  return folder();
}

/** The sheet's copy in the folder, as last written (for "Show in folder"). */
export function folderCopyOf(coordinate: string): FolderCopy | null {
  return readIndex()[coordinate] ?? null;
}
