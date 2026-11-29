import { dataLayer, type ObserveHandle } from "@formstr/local-relay";
import type { Event, Filter } from "nostr-tools";
import { KIND_APP_DATA, KIND_BLOSSOM_SERVERS, KIND_SHEET, UPLOAD_PREFS_D } from "./constants";
import { mergeRelays } from "./utils";

export type { Event, Filter } from "nostr-tools";

export function coordinateFor(editPubkey: string, sheetId: string): string {
  return `${KIND_SHEET}:${editPubkey}:${sheetId}`;
}

export function parseCoordinate(coordinate: string): {
  kind: number;
  pubkey: string;
  id: string;
} | null {
  const [kindText, pubkey, ...rest] = coordinate.split(":");
  const kind = Number(kindText);
  const id = rest.join(":");
  if (!Number.isFinite(kind) || !pubkey || !id) return null;
  return { kind, pubkey, id };
}

function collectEvents(
  relays: string[],
  filters: Filter[],
  timeoutMs: number,
): Promise<Event[]> {
  return new Promise((resolve) => {
    const found = new Map<string, Event>();
    let settled = false;
    let handle: ObserveHandle | null = null;
    let quietTimer: ReturnType<typeof setTimeout> | null = null;
    let repollTimer: ReturnType<typeof setTimeout> | null = null;
    let deadline: ReturnType<typeof setTimeout> | null = null;

    const clearTimers = () => {
      if (quietTimer) clearTimeout(quietTimer);
      if (repollTimer) clearTimeout(repollTimer);
      if (deadline) clearTimeout(deadline);
      quietTimer = null;
      repollTimer = null;
      deadline = null;
    };

    const settle = () => {
      if (settled) return;
      settled = true;
      clearTimers();
      handle?.unobserve();
      resolve(Array.from(found.values()));
    };

    const bumpQuiet = () => {
      if (quietTimer) clearTimeout(quietTimer);
      quietTimer = setTimeout(settle, 900);
    };

    const scheduleRepoll = () => {
      if (settled || repollTimer || found.size > 0) return;
      repollTimer = setTimeout(() => {
        repollTimer = null;
        if (settled || found.size > 0) return;
        handle?.update(filters);
        scheduleRepoll();
      }, 500);
    };

    handle = dataLayer.observe(
      filters,
      {
        onEvent(event) {
          found.set(event.id, event as Event);
          if (repollTimer) {
            clearTimeout(repollTimer);
            repollTimer = null;
          }
          bumpQuiet();
        },
        onEose() {
          if (found.size > 0) bumpQuiet();
          else scheduleRepoll();
        },
      },
      { relays },
    );

    deadline = setTimeout(settle, timeoutMs);
  });
}

export function fetchEvents(
  relays: string[],
  filter: Filter,
  timeoutMs = 7000,
): Promise<Event[]> {
  return collectEvents(relays, [filter], timeoutMs);
}

export async function fetchLatestEvent(
  relays: string[],
  filter: Filter,
  timeoutMs = 7000,
): Promise<Event | null> {
  const events = await fetchEvents(relays, filter, timeoutMs);
  events.sort((a, b) => b.created_at - a.created_at);
  return events[0] ?? null;
}

export async function publishEvent(
  event: Event,
  relays: string[],
  _timeoutMs = 10_000,
): Promise<{ accepted: number; relays: string[] }> {
  const send = async () => {
    const result = await dataLayer.publishEvent(event, { relays: mergeRelays(relays) });
    return result.relayResults.filter((relay) => relay.status === "accepted").map((relay) => relay.relay);
  };
  let accepted = await send();
  // Relay connections that sat idle can fail the first try while they reconnect: try once more before giving up.
  if (accepted.length === 0) {
    await new Promise((resolve) => setTimeout(resolve, 1500));
    accepted = await send();
  }

  if (accepted.length === 0) {
    throw new Error("Couldn't reach any relay. Your work is saved on this device.");
  }

  return { accepted: accepted.length, relays: Array.from(new Set(accepted)) };
}

/** Asks one relay directly (not the local cache) for an event by id: found, definitely not there, or no answer. */
export function relayHasEvent(url: string, id: string, timeoutMs = 5000): Promise<"found" | "missing" | "unknown"> {
  return new Promise((resolve) => {
    let done = false;
    let socket: WebSocket | undefined;
    const finish = (verdict: "found" | "missing" | "unknown") => {
      if (done) return;
      done = true;
      clearTimeout(timer);
      try {
        socket?.close();
      } catch {
        // Already closed.
      }
      resolve(verdict);
    };
    const timer = setTimeout(() => finish("unknown"), timeoutMs);
    try {
      socket = new WebSocket(url);
    } catch {
      finish("unknown");
      return;
    }
    socket.onopen = () => socket?.send(JSON.stringify(["REQ", "formstr-check", { ids: [id], limit: 1 }]));
    socket.onmessage = (message) => {
      try {
        const data = JSON.parse(String(message.data)) as unknown[];
        if (data[0] === "EVENT" && (data[2] as { id?: string } | undefined)?.id === id) finish("found");
        else if (data[0] === "EOSE") finish("missing");
        else if (data[0] === "CLOSED" || data[0] === "AUTH") finish("unknown"); // a relay that wants sign-in cannot be asked
      } catch {
        // Not a message we understand.
      }
    };
    socket.onerror = () => finish("unknown");
    socket.onclose = () => finish("unknown");
  });
}

/**
 * After a relay said it accepted an event: asks those relays directly whether they hold it.
 * "missing" only when at least one relay answered that it does not have the event and none has it;
 * relays that cannot be asked (offline, sign-in required) leave the answer "unknown", which is not a failure.
 */
export async function confirmStored(event: Event, acceptedRelays: string[]): Promise<"found" | "missing" | "unknown"> {
  const verdicts = await Promise.all(acceptedRelays.slice(0, 3).map((url) => relayHasEvent(url, event.id)));
  if (verdicts.includes("found")) return "found";
  return verdicts.includes("missing") ? "missing" : "unknown";
}

export function subscribeSheet(
  relays: string[],
  editPubkey: string,
  sheetId: string,
  onEvent: (event: Event) => void,
): () => void {
  const handle = dataLayer.observe(
    [{ kinds: [KIND_SHEET], authors: [editPubkey], "#d": [sheetId] }],
    { onEvent: (event) => onEvent(event as Event) },
    { relays },
  );
  return () => handle.unobserve();
}

/** The user's Blossom servers (BUD-03 kind 10063). Empty when they have not set any. */
export async function fetchBlossomServers(relays: string[], pubkey: string): Promise<string[]> {
  const event = await fetchLatestEvent(
    relays,
    { kinds: [KIND_BLOSSOM_SERVERS], authors: [pubkey], limit: 1 },
    4500,
  );
  if (!event) return [];
  return event.tags.filter((tag) => tag[0] === "server" && !!tag[1]).map((tag) => tag[1]);
}

/** The servers the user unticked, as saved to their account (NIP-78). null when none was ever saved. */
export async function fetchUploadPrefs(
  relays: string[],
  pubkey: string,
): Promise<{ off: string[]; at: number } | null> {
  const event = await fetchLatestEvent(
    relays,
    { kinds: [KIND_APP_DATA], authors: [pubkey], "#d": [UPLOAD_PREFS_D], limit: 1 },
    4500,
  );
  if (!event) return null;
  return {
    off: event.tags.filter((tag) => tag[0] === "off" && !!tag[1]).map((tag) => tag[1]),
    at: event.created_at,
  };
}

export async function fetchUserRelays(
  relays: string[],
  pubkey: string,
): Promise<string[]> {
  const event = await fetchLatestEvent(
    relays,
    { kinds: [10002], authors: [pubkey], limit: 1 },
    4500,
  );
  if (!event) return [];
  return event.tags
    .filter((tag) => tag[0] === "r" && tag[1]?.startsWith("wss://"))
    .map((tag) => tag[1]);
}
