// Small key-value data kept on this device: the one place the app reads and writes it.
//
// Website: localStorage, as before (same keys, so nothing moves for existing users).
// Desktop app: files in the app's data folder, through the Rust side. Everything is loaded into memory once at
// start-up (initStorage), so reads stay synchronous; writes are applied in memory at once and written to disk
// shortly after (flushStorage, also run before the window closes). Keys holding secrets (accounts, sheet keys,
// writer keys, invitations) go to an encrypted file whose key is in the OS keychain; the rest to kv.json.
//
// Big per-sheet copies (drafts) are not kept here; see docs.ts.

import { invokeNative, isDesktopApp } from "./desktop";

/** Keys whose values hold secrets: accounts (ncryptsec, NIP-46 client key), sheet keys, writer keys, invitations. */
const SECRET_KEY = /^formstr-sheets:(signer:|writers$|library:|invitations:)/;

export function isSecretKey(key: string): boolean {
  return SECRET_KEY.test(key);
}

type StoreName = "kv" | "secrets";

/** Desktop only: every key, loaded at start-up. Null on the website. */
let memory: Map<string, string> | null = null;
/** Desktop only: changes not yet on disk (null = removed). */
const dirty: Record<StoreName, Map<string, string | null>> = { kv: new Map(), secrets: new Map() };
/** Desktop only: how many times each key was changed, so a failed write never puts back an older value. */
const versions = new Map<string, number>();
let flushTimer: ReturnType<typeof setTimeout> | null = null;
let writing: Promise<void> = Promise.resolve();
const FLUSH_DELAY_MS = 150;
const RETRY_DELAY_MS = 2000;

function webStorage(): Storage | null {
  try {
    return typeof localStorage === "undefined" ? null : localStorage;
  } catch {
    return null;
  }
}

export function kvGet(key: string): string | null {
  if (memory) return memory.get(key) ?? null;
  try {
    return webStorage()?.getItem(key) ?? null;
  } catch {
    return null;
  }
}

/** Returns false when the value could not be kept (on the website: storage full or blocked). */
export function kvSet(key: string, value: string): boolean {
  if (memory) {
    memory.set(key, value);
    markDirty(key, value);
    return true;
  }
  try {
    const storage = webStorage();
    if (!storage) return false;
    storage.setItem(key, value);
    return true;
  } catch {
    return false;
  }
}

export function kvRemove(key: string): void {
  if (memory) {
    if (memory.delete(key)) markDirty(key, null);
    return;
  }
  try {
    webStorage()?.removeItem(key);
  } catch {
    // ignore
  }
}

/** Reads a JSON value; null when missing or unreadable. */
export function kvGetJson<T>(key: string): T | null {
  const raw = kvGet(key);
  if (raw == null) return null;
  try {
    return JSON.parse(raw) as T;
  } catch {
    return null;
  }
}

export function kvSetJson(key: string, value: unknown): boolean {
  let text: string;
  try {
    text = JSON.stringify(value);
  } catch {
    return false;
  }
  return kvSet(key, text);
}

function markDirty(key: string, value: string | null): void {
  versions.set(key, (versions.get(key) ?? 0) + 1);
  dirty[isSecretKey(key) ? "secrets" : "kv"].set(key, value);
  scheduleFlush(FLUSH_DELAY_MS);
}

function scheduleFlush(delay: number): void {
  if (flushTimer == null) flushTimer = setTimeout(() => void flushStorage(), delay);
}

/** Desktop: writes every pending change to disk, in order. Resolves at once on the website. */
export function flushStorage(): Promise<void> {
  if (flushTimer != null) {
    clearTimeout(flushTimer);
    flushTimer = null;
  }
  const batches = (Object.keys(dirty) as StoreName[])
    .filter((store) => dirty[store].size > 0)
    .map((store) => {
      const changes = dirty[store];
      dirty[store] = new Map();
      const taken = new Map([...changes.keys()].map((key) => [key, versions.get(key) ?? 0]));
      return { store, changes, taken };
    });
  if (batches.length === 0) return writing;
  writing = writing.then(async () => {
    for (const { store, changes, taken } of batches) {
      const set: Record<string, string> = {};
      const remove: string[] = [];
      for (const [key, value] of changes) {
        if (value == null) remove.push(key);
        else set[key] = value;
      }
      try {
        await invokeNative("storage_apply", { store, set, remove });
      } catch (error) {
        console.error(`Could not save ${store} to disk; trying again shortly.`, error);
        // Put back only values nothing has changed since: a newer value is already queued or written.
        let retry = false;
        for (const [key, value] of changes) {
          if (versions.get(key) === taken.get(key) && !dirty[store].has(key)) {
            dirty[store].set(key, value);
            retry = true;
          }
        }
        if (retry) scheduleFlush(RETRY_DELAY_MS);
      }
    }
  });
  return writing;
}

/**
 * Desktop: loads every key from disk and makes sure nothing falls back to the web view's own storage. Must
 * finish before any module that reads storage at import time (the signer) is loaded; see main.tsx. If it
 * throws in the desktop app, the app must not start (it would otherwise keep data in the web view).
 */
export async function initStorage(): Promise<void> {
  if (!isDesktopApp() || memory) return;
  const loaded = await invokeNative<{ kv: Record<string, string>; secrets: Record<string, string> }>("storage_load");
  memory = new Map([...Object.entries(loaded.kv), ...Object.entries(loaded.secrets)]);
  replaceWebStorage();
}

/**
 * The web view's localStorage and IndexedDB would keep data where this app doesn't look (and outside its data
 * folder). The app never uses them; anything a library still tries is sent to the files above, or finds no
 * IndexedDB at all.
 */
function replaceWebStorage(): void {
  const warned = new Set<string>();
  const warn = (key: string) => {
    if (import.meta.env.DEV && !warned.has(key)) {
      warned.add(key);
      console.warn(`localStorage used directly for "${key}"; stored in the app's files instead. Use src/lib/storage/kv.ts.`);
    }
  };
  const shim: Storage = {
    get length() {
      return memory?.size ?? 0;
    },
    key: (index: number) => [...(memory?.keys() ?? [])][index] ?? null,
    getItem: (key: string) => {
      warn(key);
      return kvGet(key);
    },
    setItem: (key: string, value: string) => {
      warn(key);
      kvSet(key, String(value));
    },
    removeItem: (key: string) => {
      warn(key);
      kvRemove(key);
    },
    // Never wipes the app's files: a library clearing "its" storage would take the accounts with it.
    clear: () => console.warn("localStorage.clear() ignored in the desktop app."),
  };
  for (const [name, value] of [
    ["localStorage", shim],
    // Per session by definition: kept in memory only, never on disk.
    ["sessionStorage", memorySessionStorage()],
    ["indexedDB", undefined],
  ] as const) {
    try {
      Object.defineProperty(window, name, { configurable: true, get: () => value });
    } catch {
      // Not replaceable in this engine: nothing in the app uses it anyway.
    }
  }
}

function memorySessionStorage(): Storage {
  const map = new Map<string, string>();
  return {
    get length() {
      return map.size;
    },
    key: (index: number) => [...map.keys()][index] ?? null,
    getItem: (key: string) => map.get(key) ?? null,
    setItem: (key: string, value: string) => void map.set(key, String(value)),
    removeItem: (key: string) => void map.delete(key),
    clear: () => map.clear(),
  };
}

/** Tests only: switches between the website behaviour (null) and a desktop-like memory store. */
export function __setMemoryForTests(entries: Map<string, string> | null): void {
  memory = entries;
  versions.clear();
  dirty.kv.clear();
  dirty.secrets.clear();
  if (flushTimer != null) clearTimeout(flushTimer);
  flushTimer = null;
  writing = Promise.resolve();
}
