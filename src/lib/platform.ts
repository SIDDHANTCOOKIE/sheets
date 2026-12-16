// What differs between the website, the phone app (Capacitor) and the desktop app (Tauri).
//
// Both apps serve the same build from a local origin, so anything that leaves the device (share
// links, the signer's app URL) must name the public site instead. A download link does nothing in
// either: the phone app hands files to the share sheet, the desktop app to a native Save dialog.
// The desktop app also opens spreadsheet files from the system (Open with, double-click, drop on
// the window) and formstr-sheets:// links.

import { Capacitor } from "@capacitor/core";
import { APP_URL } from "./constants";
import { invokeNative, isDesktopApp, listenNative } from "./storage/desktop";
import type { ByteSource } from "./xlsxStream/protocol";
import { flushStorage } from "./storage/kv";
import { flushDocs } from "./storage/docs";
import { flushRelayStorage } from "./storage/relayStorage";

export { isDesktopApp };

export function isNativeApp(): boolean {
  return Capacitor.isNativePlatform();
}

/** Browser extensions (NIP-07) only exist on the website; the apps' web views never have one. */
export function extensionLoginAvailable(): boolean {
  return !isNativeApp() && !isDesktopApp();
}

/** The origin links are built on: the page's own on the web, the public site in the apps. */
export function publicOrigin(): string {
  if (typeof window === "undefined" || isNativeApp() || isDesktopApp()) return APP_URL;
  return window.location.origin;
}

async function blobToBase64(blob: Blob): Promise<string> {
  const bytes = new Uint8Array(await blob.arrayBuffer());
  let binary = "";
  for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(binary);
}

/** Bytes per IPC call when the desktop app reads or writes a file. */
const FILE_CHUNK_BYTES = 8 * 1024 * 1024;

/** A file's size and last-modified time (ms), as the desktop app reports them. */
export interface FileStat {
  size: number;
  modified: number;
}

/**
 * Desktop: writes `blob` to a path the user chose (or one in the sheets folder), in chunks so a big file is
 * never copied whole. The file is replaced only once everything is written. Returns its new size and time.
 */
export async function writeFileAt(path: string, blob: Blob): Promise<FileStat> {
  const writer = await openFileWriter(path);
  try {
    for (let offset = 0; offset < blob.size; offset += FILE_CHUNK_BYTES) {
      await writer.write(new Uint8Array(await blob.slice(offset, offset + FILE_CHUNK_BYTES).arrayBuffer()));
    }
  } catch (error) {
    await writer.abort();
    throw error;
  }
  return writer.commit();
}

export interface FileWriter {
  write(bytes: Uint8Array): Promise<void>;
  /** Puts the new file in place of the old one (all at once) and returns its size and time. */
  commit(): Promise<FileStat>;
  /** Drops what was written; the file stays as it was. */
  abort(): Promise<void>;
}

/**
 * Desktop: writes a file a piece at a time, for content made as it goes (a big sheet's .xlsx). Everything goes
 * to a temporary file next to it, which replaces the file only on commit: a failure or crash halfway leaves the
 * file as it was.
 */
export async function openFileWriter(path: string): Promise<FileWriter> {
  const handle = await invokeNative<number>("file_write_begin", { path });
  let pending: Uint8Array[] = [];
  let pendingBytes = 0;
  const send = async () => {
    if (pendingBytes === 0) return;
    const joined = pending.length === 1 ? pending[0] : new Uint8Array(pendingBytes);
    if (pending.length > 1) {
      let at = 0;
      for (const part of pending) {
        joined.set(part, at);
        at += part.byteLength;
      }
    }
    pending = [];
    pendingBytes = 0;
    await invokeNative("file_write_chunk", joined, { "x-handle": String(handle) });
  };
  return {
    async write(bytes) {
      // Small pieces are joined into calls of a few MB each.
      pending.push(bytes);
      pendingBytes += bytes.byteLength;
      if (pendingBytes >= FILE_CHUNK_BYTES) await send();
    },
    async commit() {
      await send();
      return invokeNative<FileStat>("file_write_end", { handle, commit: true });
    },
    async abort() {
      pending = [];
      pendingBytes = 0;
      await invokeNative("file_write_end", { handle, commit: false }).catch(() => {});
    },
  };
}

/** Desktop: a native Save dialog. Resolves the chosen path, or null if it was closed. */
export function pickSavePath(filename: string): Promise<string | null> {
  const extension = /\.([a-z0-9]+)$/i.exec(filename)?.[1]?.toLowerCase();
  return invokeNative<string | null>("pick_save_path", { name: filename, extensions: extension ? [extension] : [] });
}

/** Desktop: size and modified time of a file the app may use, or null when it no longer exists. */
export function fileStat(path: string): Promise<FileStat | null> {
  return invokeNative<FileStat | null>("file_stat", { path });
}

/** Desktop: Documents/Formstr Sheets (created if missing), where every cloud sheet keeps an .xlsx copy. */
export function sheetsFolder(): Promise<string> {
  return invokeNative<string>("sheets_folder");
}

/** Desktop: deletes a spreadsheet in the sheets folder (never anywhere else). */
export function removeFromSheetsFolder(path: string): Promise<void> {
  return invokeNative("sheets_folder_remove", { path });
}

/** Desktop: shows the file in Explorer / Finder. */
export function revealFile(path: string): Promise<void> {
  return invokeNative("reveal_file", { path });
}

/** Desktop: a native Save dialog, then the file is written in chunks (a big export is never copied whole). */
async function saveFileOnDesktop(filename: string, blob: Blob): Promise<void> {
  const path = await pickSavePath(filename);
  if (!path) return; // The user closed the dialog.
  await writeFileAt(path, blob);
}

/** Saves a file the user asked for: a browser download, a Save dialog on desktop, or the share sheet on phones. */
export async function saveFile(filename: string, blob: Blob): Promise<void> {
  if (isDesktopApp()) return saveFileOnDesktop(filename, blob);
  if (!isNativeApp()) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    return;
  }
  const [{ Filesystem, Directory }, { Share }] = await Promise.all([import("@capacitor/filesystem"), import("@capacitor/share")]);
  const written = await Filesystem.writeFile({ path: filename, data: await blobToBase64(blob), directory: Directory.Cache });
  try {
    await Share.share({ title: filename, files: [written.uri] });
  } catch (error) {
    // Closing the share sheet without picking anything is not an error.
    if (!/cancel/i.test(error instanceof Error ? error.message : String(error))) throw error;
  }
}

// ---- Desktop: files and links from the system --------------------------------------------------

/** A file the user chose (dialog, drop, Open with), as the desktop app describes it. */
interface NativeFile {
  path: string;
  name: string;
  size: number;
  modified: number;
}

/**
 * A spreadsheet opened from the system or a dialog. On desktop it carries its path, to be edited in place.
 * A file up to EAGER_READ_BYTES is read whole (`file`); a bigger one is only ever read in pieces (`source`), so
 * opening a 5 GB file costs no more memory than opening a 5 MB one.
 */
export interface OpenedFile {
  name: string;
  size: number;
  source: ByteSource;
  file?: File;
  path?: string;
  stat?: FileStat;
}

/** Files up to this size are read into memory when opened; bigger ones stream from disk. */
export const EAGER_READ_BYTES = 25 * 1024 * 1024;

/** Reads a range of a file the user opened, straight from disk. */
function nativeSource(native: NativeFile): ByteSource {
  return {
    size: native.size,
    name: native.name,
    async read(start, end) {
      const parts: ArrayBuffer[] = [];
      let total = 0;
      for (let offset = start; offset < end; ) {
        const length = Math.min(FILE_CHUNK_BYTES, end - offset);
        const chunk = await invokeNative<ArrayBuffer>("file_read_chunk", { path: native.path, offset, length });
        if (chunk.byteLength === 0) break;
        parts.push(chunk);
        total += chunk.byteLength;
        offset += chunk.byteLength;
      }
      if (parts.length === 1) return parts[0];
      const joined = new Uint8Array(total);
      let at = 0;
      for (const part of parts) {
        joined.set(new Uint8Array(part), at);
        at += part.byteLength;
      }
      return joined.buffer;
    },
  };
}

/** A ByteSource over a File already in memory (the website's file input). */
export function blobSource(file: File): ByteSource {
  return { size: file.size, name: file.name, read: (start, end) => file.slice(start, end).arrayBuffer() };
}

/** The whole file in memory: for the importers that need it (small files, or ones that can't stream). */
export async function wholeFile(opened: OpenedFile): Promise<File> {
  if (opened.file) return opened.file;
  const extension = opened.name.split(".").pop()?.toLowerCase() ?? "";
  const bytes = await opened.source.read(0, opened.size);
  return new File([bytes], opened.name, { type: MIME_BY_EXTENSION[extension] ?? "" });
}

type OpenRequest = ({ type: "file" } & NativeFile) | { type: "url"; url: string };

const MIME_BY_EXTENSION: Record<string, string> = {
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  xls: "application/vnd.ms-excel",
  csv: "text/csv",
};

/** Reads a file the user chose into a File, in chunks (the importers take a File, as on the website). */
async function readNativeFile(file: NativeFile): Promise<File> {
  const parts: ArrayBuffer[] = [];
  for (let offset = 0; offset < file.size || (offset === 0 && file.size === 0); offset += FILE_CHUNK_BYTES) {
    const chunk = await invokeNative<ArrayBuffer>("file_read_chunk", { path: file.path, offset, length: FILE_CHUNK_BYTES });
    parts.push(chunk);
    if (chunk.byteLength < FILE_CHUNK_BYTES) break;
  }
  const extension = file.name.split(".").pop()?.toLowerCase() ?? "";
  return new File(parts, file.name, { type: MIME_BY_EXTENSION[extension] ?? "" });
}

/**
 * Asks for a spreadsheet to import. Desktop: a native Open dialog (resolves null if closed).
 * Elsewhere returns undefined: use the page's own file input.
 */
export async function pickSpreadsheetFile(): Promise<OpenedFile | null | undefined> {
  if (!isDesktopApp()) return undefined;
  const picked = await invokeNative<NativeFile | null>("pick_open_file");
  return picked ? openedFromNative(picked) : null;
}

async function openedFromNative(native: NativeFile): Promise<OpenedFile> {
  return {
    name: native.name,
    size: native.size,
    source: nativeSource(native),
    file: native.size <= EAGER_READ_BYTES ? await readNativeFile(native) : undefined,
    path: native.path,
    stat: { size: native.size, modified: native.modified },
  };
}

/** Desktop: reads a file opened before (Recent files) again. null when it is gone. */
export async function reopenFile(path: string): Promise<OpenedFile | null> {
  const stat = await fileStat(path);
  if (!stat) return null;
  const name = path.split(/[\\/]/).pop() ?? path;
  return openedFromNative({ path, name, ...stat });
}

/** Files opened from outside the app, waiting for the library to open them. */
const openedFiles: OpenedFile[] = [];
const fileListeners = new Set<(opened: OpenedFile) => void>();

/**
 * Calls `handler` for each spreadsheet opened from the system (double-click, Open with, drop on the window),
 * including any that arrived before it subscribed. Returns the unsubscribe function.
 */
export function onOpenedFile(handler: (opened: OpenedFile) => void): () => void {
  fileListeners.add(handler);
  for (const file of openedFiles.splice(0)) handler(file);
  return () => fileListeners.delete(handler);
}

function deliverFile(opened: OpenedFile): void {
  const [first] = fileListeners;
  if (first) first(opened);
  else openedFiles.push(opened);
}

/** The route inside the app for a link to a sheet: formstr-sheets://s/<naddr>#nkeys=… or https://sheets.formstr.app/s/… */
export function routeOfAppLink(link: string): string | null {
  try {
    const url = new URL(link);
    if (url.protocol === "formstr-sheets:") return `/${url.host}${url.pathname === "/" ? "" : url.pathname}${url.search}${url.hash}`;
    if (url.origin === new URL(APP_URL).origin) return `${url.pathname}${url.search}${url.hash}`;
  } catch {
    // Not a link we handle.
  }
  return null;
}

function openOutside(url: string): void {
  void invokeNative("open_external", { url }).catch((error) => console.error("Could not open link", error));
}

/** Closing the window waits at most this long for open sheets to store their edits... */
const CLOSE_HANDLERS_MS = 30_000;
/** ...and then this long for everything to reach the disk. */
const CLOSE_FLUSH_MS = 5_000;

/** Work that must finish before the desktop window closes (edits held in memory, stored on disk). */
const closeHandlers = new Set<() => Promise<unknown>>();

/** Desktop: runs `handler` (and waits for it) before the window closes. Returns the unsubscribe function. */
export function beforeAppClose(handler: () => Promise<unknown>): () => void {
  closeHandlers.add(handler);
  return () => closeHandlers.delete(handler);
}

async function initDesktopApp(navigate: (path: string) => void): Promise<void> {
  // Whatever is still only in memory is written before the window closes.
  const { getCurrentWindow } = await import("@tauri-apps/api/window");
  void getCurrentWindow().onCloseRequested(async () => {
    // Each step has a time limit: something stuck (a hung write) must never leave a window that won't close.
    const step = (label: string, work: Promise<unknown>, ms: number) =>
      Promise.race([
        work.catch((error) => console.error(`Closing: ${label} failed`, error)),
        new Promise((resolve) => setTimeout(resolve, ms)).then(() => console.error(`Closing: ${label} took over ${ms} ms; closing anyway`)),
      ]);
    await step("storing open sheets", Promise.allSettled([...closeHandlers].map((handler) => handler())), CLOSE_HANDLERS_MS);
    // The relay worker hands over what it is still holding back, then everything is written to disk.
    await step("writing to disk", Promise.all([flushRelayStorage(), flushStorage(), flushDocs()]), CLOSE_FLUSH_MS);
  });

  // Links leave the app for the browser (a sheet's own link stays here).
  document.addEventListener(
    "click",
    (event) => {
      const anchor = (event.target as Element | null)?.closest?.("a[href]") as HTMLAnchorElement | null;
      if (!anchor || event.defaultPrevented) return;
      const route = routeOfAppLink(anchor.href);
      if (route) {
        event.preventDefault();
        navigate(route);
      } else if (anchor.origin !== window.location.origin || anchor.target === "_blank") {
        event.preventDefault();
        openOutside(anchor.href);
      }
    },
    true,
  );
  window.open = ((url?: string | URL) => {
    if (url) {
      const route = routeOfAppLink(String(url));
      if (route) navigate(route);
      else openOutside(String(url));
    }
    return null;
  }) as typeof window.open;

  const collect = async () => {
    const requests = await invokeNative<OpenRequest[]>("take_open_requests").catch(() => []);
    for (const request of requests) {
      if (request.type === "url") {
        const route = routeOfAppLink(request.url);
        if (route) navigate(route);
        continue;
      }
      try {
        const opened = await openedFromNative(request);
        if (window.location.pathname !== "/") navigate("/");
        deliverFile(opened);
      } catch (error) {
        console.error(`Could not read ${request.name}`, error);
      }
    }
  };
  await listenNative("native-open", () => void collect());
  await collect();
}

/**
 * Native-only start-up: status bar colours follow the theme, and links to the public site
 * (https://sheets.formstr.app/s/…#nkeys=…) opened from other apps land on the same route here.
 */
export async function initNativeApp(navigate: (path: string) => void): Promise<void> {
  if (isDesktopApp()) return initDesktopApp(navigate);
  if (!isNativeApp()) return;
  const [{ App }, { StatusBar, Style }, { SplashScreen }] = await Promise.all([
    import("@capacitor/app"),
    import("@capacitor/status-bar"),
    import("@capacitor/splash-screen"),
  ]);

  const paintStatusBar = () => {
    const dark = document.documentElement.dataset.theme === "dark";
    void StatusBar.setStyle({ style: dark ? Style.Dark : Style.Light }).catch(() => {});
    if (Capacitor.getPlatform() === "android") {
      const color = getComputedStyle(document.body).getPropertyValue("--surface").trim() || (dark ? "#000000" : "#ffffff");
      void StatusBar.setBackgroundColor({ color }).catch(() => {});
    }
  };
  paintStatusBar();
  new MutationObserver(paintStatusBar).observe(document.documentElement, { attributes: true, attributeFilter: ["data-theme"] });

  const open = (url: string) => {
    try {
      const target = new URL(url);
      if (target.origin !== new URL(APP_URL).origin) return;
      navigate(`${target.pathname}${target.search}${target.hash}`);
    } catch {
      // Not a URL we handle.
    }
  };
  void App.addListener("appUrlOpen", ({ url }) => open(url));
  const launch = await App.getLaunchUrl().catch(() => undefined);
  if (launch?.url) open(launch.url);

  // Android's back button walks the app's history, and leaves the app from the library.
  void App.addListener("backButton", ({ canGoBack }) => {
    if (canGoBack && window.location.pathname !== "/") window.history.back();
    else void App.minimizeApp();
  });

  await SplashScreen.hide().catch(() => {});
}
