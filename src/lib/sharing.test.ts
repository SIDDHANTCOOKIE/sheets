import { describe, expect, it } from "vitest";
import { finalizeEvent, generateSecretKey, getPublicKey, type Event } from "nostr-tools";
import { bytesToHex } from "nostr-tools/utils";
import { KIND_SHEET, KIND_SHEET_ROSTER } from "./constants";
import { encryptWithSecret } from "./crypto";
import { collabRoom } from "./collab/sessionKeys";
import {
  authorSet,
  canWrite,
  copiesFilter,
  decodeRoster,
  readableCopies,
  removeMember,
  rosterTemplate,
  selectTip,
  upsertMember,
  type SheetRoster,
} from "./sharing";

const viewKey = bytesToHex(generateSecretKey());
const owner = getPublicKey(generateSecretKey());
const editor = getPublicKey(generateSecretKey());
const stranger = getPublicKey(generateSecretKey());

describe("multi-writer sharing (Formstr Pages model)", () => {
  it("the roster round-trips through its encrypted event and drops malformed members", () => {
    const secret = generateSecretKey();
    const roster: SheetRoster = { v: 2, mode: "restricted", title: "Plan", members: [{ pubkey: editor, role: "editor" }] };
    const template = rosterTemplate(getPublicKey(secret), "d1", roster, viewKey, 100);
    expect(template.kind).toBe(KIND_SHEET_ROSTER);
    expect(template.tags).toEqual([["d", `${KIND_SHEET}:${getPublicKey(secret)}:d1`]]);
    expect(decodeRoster(template, viewKey)).toEqual(roster);
    const junk = { content: encryptWithSecret(JSON.stringify({ mode: "x", members: [{ pubkey: "no", role: "editor" }, { pubkey: editor, role: "boss" }] }), viewKey) };
    expect(decodeRoster(junk, viewKey)).toEqual({ v: 2, mode: "restricted", members: [] });
    expect(decodeRoster(template, bytesToHex(generateSecretKey()))).toBeNull();
  });

  it("who may write: the owner always, listed editors in restricted mode, anyone with the link in open mode", () => {
    const restricted: SheetRoster = { v: 2, mode: "restricted", members: [{ pubkey: editor, role: "editor" }, { pubkey: stranger, role: "viewer" }] };
    expect(authorSet(owner, restricted).sort()).toEqual([owner, editor].sort());
    expect(canWrite(owner, restricted, owner)).toBe(true);
    expect(canWrite(owner, restricted, editor)).toBe(true);
    expect(canWrite(owner, restricted, stranger)).toBe(false); // a viewer entry grants nothing
    expect(canWrite(owner, null, editor)).toBe(false); // no roster: only the owner
    expect(canWrite(owner, { ...restricted, mode: "open" }, stranger)).toBe(true);
    expect(canWrite(owner, restricted, null)).toBe(false);
  });

  it("removing an editor takes them out of the writers", () => {
    let members = upsertMember([], editor, "editor");
    members = upsertMember(members, editor, "viewer");
    expect(members).toEqual([{ pubkey: editor, role: "viewer" }]);
    members = removeMember(upsertMember(members, editor, "editor"), editor);
    expect(authorSet(owner, { v: 2, mode: "restricted", members })).toEqual([owner]);
  });

  it("the newest copy wins; future timestamps are clamped; ties go to the lowest id", () => {
    const now = 1_000_000_000_000;
    const at = (id: string, created_at: number) => ({ id, created_at });
    expect(selectTip([at("b", 10), at("a", 20)], now)?.id).toBe("a");
    expect(selectTip([at("b", 20), at("a", 20)], now)?.id).toBe("a");
    const future = Math.floor(now / 1000) + 10_000;
    expect(selectTip([at("z", future), at("y", Math.floor(now / 1000) + 300)], now)?.id).toBe("y");
    expect(selectTip([], now)).toBeNull();
  });

  it("copies are looked up by author when restricted and by room when open", () => {
    const restricted: SheetRoster = { v: 2, mode: "restricted", members: [{ pubkey: editor, role: "editor" }] };
    expect(copiesFilter(owner, "d1", restricted, viewKey)).toEqual({ kinds: [KIND_SHEET], authors: [owner, editor], "#d": ["d1"] });
    expect(copiesFilter(owner, "d1", { ...restricted, mode: "open" }, viewKey)).toEqual({ kinds: [KIND_SHEET], "#a": [collabRoom(viewKey)] });
  });

  it("only copies of this sheet that decrypt with the view key count", () => {
    const copy = (d: string, key: string) =>
      finalizeEvent({ kind: KIND_SHEET, created_at: 1, tags: [["d", d]], content: encryptWithSecret("{}", key) }, generateSecretKey()) as Event;
    const good = copy("d1", viewKey);
    const otherKey = copy("d1", bytesToHex(generateSecretKey()));
    const otherSheet = copy("d2", viewKey);
    expect(readableCopies([good, otherKey, otherSheet], "d1", viewKey)).toEqual([good]);
  });
});
