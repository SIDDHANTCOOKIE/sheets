// FSB2 framing for v2 sheet payloads.
//
//   magic "FSB2" (4) | type (1) | codec (1) | payload
//
// The payload is deflate-raw compressed JSON. Compression happens before
// encryption, because ciphertext does not compress.

export const FSB2_MAGIC = [0x46, 0x53, 0x42, 0x32] as const; // "FSB2"
export const FSB2_HEADER_BYTES = 6;

export const FSB2_TYPE_CHUNK = 0x01;

export const FSB2_CODEC_RAW = 0x00;
export const FSB2_CODEC_DEFLATE_RAW = 0x01;

async function pipe(bytes: Uint8Array, stream: CompressionStream | DecompressionStream): Promise<Uint8Array> {
  const writer = stream.writable.getWriter();
  // Do not await the write: the readable side must be drained at the same time.
  void writer.write(bytes as BufferSource).catch(() => {});
  void writer.close().catch(() => {});
  return new Uint8Array(await new Response(stream.readable).arrayBuffer());
}

export function deflate(bytes: Uint8Array): Promise<Uint8Array> {
  return pipe(bytes, new CompressionStream("deflate-raw"));
}

export function inflate(bytes: Uint8Array): Promise<Uint8Array> {
  return pipe(bytes, new DecompressionStream("deflate-raw"));
}

/**
 * JSON with object keys sorted, so equal content always produces equal bytes
 * regardless of the order properties were inserted in. The frame's hash is how we
 * tell an unchanged tab from a changed one, so it must follow content, not key order.
 */
/** Is this key an array index, which JSON.stringify writes first, in numeric order, whatever the insertion order? */
const isIndex = (key: string) => /^(0|[1-9]\d{0,9})$/.test(key) && Number(key) < 4294967295;

/** Appends `value` as canonical JSON to `out`; returns false (appending nothing) for what JSON leaves out. */
function canonical(value: unknown, out: string[], key = ""): boolean {
  switch (typeof value) {
    case "string":
      out.push(JSON.stringify(value));
      return true;
    case "number":
      out.push(Number.isFinite(value) ? String(value) : "null");
      return true;
    case "boolean":
      out.push(value ? "true" : "false");
      return true;
    case "object": {
      if (value === null) {
        out.push("null");
        return true;
      }
      const toJson = (value as { toJSON?: () => unknown }).toJSON;
      if (typeof toJson === "function") return canonical((toJson as (key: string) => unknown).call(value, key), out, key);
      if (Array.isArray(value)) {
        out.push("[");
        for (let i = 0; i < value.length; i++) {
          if (i) out.push(",");
          if (!canonical(value[i], out, String(i))) out.push("null");
        }
        out.push("]");
        return true;
      }
      const source = value as Record<string, unknown>;
      let keys = Object.keys(source);
      let sorted = true;
      for (let i = 1; i < keys.length; i++) {
        if (keys[i - 1] > keys[i]) {
          sorted = false;
          break;
        }
      }
      if (!sorted) {
        // Sorted, with array-index keys first in numeric order (as JSON.stringify writes any object).
        const indexes: string[] = [];
        const names: string[] = [];
        for (const key of keys) (isIndex(key) ? indexes : names).push(key);
        indexes.sort((a, b) => Number(a) - Number(b));
        keys = indexes.concat(names.sort());
      }
      out.push("{");
      let first = true;
      for (const key of keys) {
        const mark = out.length;
        out.push(first ? "" : ",", JSON.stringify(key), ":");
        if (canonical(source[key], out, key)) first = false;
        else out.length = mark;
      }
      out.push("}");
      return true;
    }
    default:
      // undefined, functions and symbols are left out, as JSON.stringify leaves them out.
      if (typeof value === "bigint") throw new TypeError("Do not know how to serialize a BigInt");
      return false;
  }
}

/** JSON with every object's keys sorted, so equal content always gives equal bytes (and equal hashes). */
export function canonicalJson(value: unknown): string {
  const out: string[] = [];
  return canonical(value, out) ? out.join("") : (undefined as unknown as string);
}

export async function frame(json: unknown, type = FSB2_TYPE_CHUNK): Promise<Uint8Array> {
  const body = await deflate(new TextEncoder().encode(canonicalJson(json)));
  const out = new Uint8Array(FSB2_HEADER_BYTES + body.length);
  out.set(FSB2_MAGIC, 0);
  out[4] = type;
  out[5] = FSB2_CODEC_DEFLATE_RAW;
  out.set(body, FSB2_HEADER_BYTES);
  return out;
}

export async function unframe(bytes: Uint8Array, expectedType = FSB2_TYPE_CHUNK): Promise<unknown> {
  if (bytes.length < FSB2_HEADER_BYTES || FSB2_MAGIC.some((byte, i) => bytes[i] !== byte)) {
    throw new Error("Not an FSB2 payload.");
  }
  if (bytes[4] !== expectedType) throw new Error("Unexpected FSB2 payload type.");
  const body = bytes.subarray(FSB2_HEADER_BYTES);
  const codec = bytes[5];
  let raw: Uint8Array;
  if (codec === FSB2_CODEC_RAW) raw = body;
  else if (codec === FSB2_CODEC_DEFLATE_RAW) raw = await inflate(body);
  else throw new Error(`Unsupported FSB2 codec ${codec}.`);
  return JSON.parse(new TextDecoder().decode(raw));
}

export function bytesToBase64(bytes: Uint8Array): string {
  let binary = "";
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) {
    binary += String.fromCharCode(...bytes.subarray(i, i + step));
  }
  return btoa(binary);
}

export function base64ToBytes(value: string): Uint8Array {
  const binary = atob(value);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i);
  return out;
}
