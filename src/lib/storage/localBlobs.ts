// Desktop: a Blossom server on this computer, for big spreadsheet files edited in place.
//
// A big sheet's rows live in encrypted chunks (lib/v2): a cloud sheet keeps them on the user's Blossom servers.
// A big file on disk keeps the very same chunks in the app's data folder instead, so the same code imports, opens,
// edits and saves both. That code reaches servers through a fetch it is given (BlossomEnv.fetch); `localBlobFetch`
// answers the Blossom requests (BUD-01/02/06) from native storage.
//
// A local sheet's server is `https://local.invalid/<sheet id>`. `.invalid` never resolves (RFC 2606): a request
// that misses this fetch fails instead of reaching a real host, and this fetch never sends anything anywhere.

import type { BlossomEnv } from "../v2/blossom";
import type { SheetRootV2 } from "../v2/root";
import { invokeNative } from "./desktop";

export const LOCAL_BLOB_ORIGIN = "https://local.invalid";

/** The server name a big local file's chunks are stored under. */
export function localServer(sheetId: string): string {
  return `${LOCAL_BLOB_ORIGIN}/${sheetId}`;
}

export function isLocalServer(server: string): boolean {
  return server === LOCAL_BLOB_ORIGIN || server.startsWith(`${LOCAL_BLOB_ORIGIN}/`);
}

/** Is this the root of a big file kept on this computer (whose chunks must never be asked of real servers)? */
export function isLocalRoot(root: Pick<SheetRootV2, "servers"> | null | undefined): boolean {
  return !!root?.servers?.length && root.servers.every(isLocalServer);
}

const HASH = /^[0-9a-f]{64}$/;

function notFound(): Response {
  return new Response(null, { status: 404 });
}

async function bodyBytes(body: BodyInit | null | undefined): Promise<Uint8Array> {
  if (!body) return new Uint8Array();
  if (body instanceof Uint8Array) return body;
  return new Uint8Array(await new Response(body).arrayBuffer());
}

/** Answers Blossom requests for `https://local.invalid/<sheet id>/…` from the app's chunk store. */
export const localBlobFetch: typeof fetch = async (input, init) => {
  const url = new URL(typeof input === "string" ? input : input instanceof URL ? input.href : input.url);
  if (url.origin !== LOCAL_BLOB_ORIGIN) return notFound();
  const [ns, name] = url.pathname.split("/").filter(Boolean);
  if (!ns || !name) return notFound();
  const method = (init?.method ?? "GET").toUpperCase();
  const headers = new Headers(init?.headers);
  try {
    if (name === "upload") {
      // HEAD /upload: whether a chunk would be taken (yes, any size).
      if (method === "HEAD") return new Response(null, { status: 200 });
      if (method !== "PUT") return new Response(null, { status: 405 });
      const hash = headers.get("X-SHA-256") ?? "";
      if (!HASH.test(hash)) return new Response(null, { status: 400 });
      await invokeNative("blob_put", await bodyBytes(init?.body), { "x-ns": ns, "x-hash": hash });
      return new Response(null, { status: 200 });
    }
    if (!HASH.test(name)) return notFound();
    if (method === "DELETE") {
      await invokeNative("blob_delete", { ns, hashes: [name] });
      return new Response(null, { status: 200 });
    }
    if (method === "HEAD") {
      const has = await invokeNative<boolean>("blob_has", { ns, hash: name });
      return new Response(null, { status: has ? 200 : 404 });
    }
    const bytes = await invokeNative<ArrayBuffer>("blob_get", { ns, hash: name });
    return new Response(bytes, { status: 200, headers: { "Content-Length": String(bytes.byteLength) } });
  } catch (error) {
    if (/not found/i.test(error instanceof Error ? error.message : String(error))) return notFound();
    return new Response(null, { status: 500, statusText: error instanceof Error ? error.message : String(error) });
  }
};

/** The env every big-sheet call gets for a local file. */
export const LOCAL_ENV: BlossomEnv = { fetch: localBlobFetch };

/** Deletes every chunk of the sheet except those its current version uses. */
export function sweepLocalBlobs(sheetId: string, keep: readonly string[]): Promise<number> {
  return invokeNative<number>("blob_sweep", { ns: sheetId, keep: [...keep] });
}

/** Deletes all of a sheet's chunks (the sheet left this computer, or its file was read again). */
export function dropLocalBlobs(sheetId: string): Promise<void> {
  return invokeNative("blob_drop_ns", { ns: sheetId });
}

/** A chunk's encrypted bytes (to copy it to real servers when the file moves to the cloud). */
export function readLocalBlob(sheetId: string, hash: string): Promise<ArrayBuffer> {
  return invokeNative<ArrayBuffer>("blob_get", { ns: sheetId, hash });
}
