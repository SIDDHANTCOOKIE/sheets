import { describe, expect, it, onTestFinished, vi } from "vitest";
import type { LibraryEntry } from "../types";
import {
  cloudSyncStatus,
  cloudUploadOwed,
  keepLocalFiles,
  listedEntry,
  onCloudSyncStatus,
  openUploadChoice,
  setCloudSyncStatus,
  setCloudUploadOwed,
  setOpenUploadChoice,
} from "./cloudSync";

function entry(over: Partial<LibraryEntry> = {}): LibraryEntry {
  return {
    id: "sheet-1",
    coordinate: "30001:pub:sheet-1",
    title: "Budget",
    viewKey: "v".repeat(64),
    editKey: "e".repeat(64),
    editPubkey: "p".repeat(64),
    role: "owner",
    source: "index",
    sharedWith: [],
    createdAt: 1,
    updatedAt: 2,
    template: "file",
    color: "#1F7A4D",
    ...over,
  } as LibraryEntry;
}

const FILE = { path: "C:\\Users\\me\\Private\\budget.xlsx", format: "xlsx" as const, size: 10, modified: 5, cloud: true };

describe("files kept on the user's servers too", () => {
  it("are listed on the relays without their path or file details", () => {
    const listed = listedEntry(entry({ file: FILE, draft: true }));
    expect(listed.file).toBeUndefined();
    expect(listed.draft).toBeUndefined();
    expect(listed.template).toBe("import");
    expect(JSON.stringify(listed)).not.toContain("Private");
    // A cloud sheet is listed as it is.
    const cloud = entry({ template: "blank" });
    expect(listedEntry(cloud)).toBe(cloud);
  });

  it("stay the file on this device when the relays list them", () => {
    const local = entry({ file: FILE, draft: true, title: "budget" });
    const fromRelays = listedEntry(local);
    const other = entry({ id: "sheet-2", coordinate: "30001:pub:sheet-2", template: "blank" });
    const [mine, theirs] = keepLocalFiles([{ ...fromRelays, title: "old title" }, other], [local]);
    expect(mine.file).toEqual(FILE);
    expect(mine.draft).toBe(true);
    expect(mine.title).toBe("budget");
    expect(mine.template).toBe("file");
    expect(theirs).toBe(other);
  });

  it("report their upload to whoever listens", () => {
    const seen: string[] = [];
    const stop = onCloudSyncStatus(() => seen.push(cloudSyncStatus("c")?.state ?? "none"));
    setCloudSyncStatus("c", { state: "uploading" });
    setCloudSyncStatus("c", { state: "failed", error: "no server" });
    setCloudSyncStatus("c", { state: "uploaded", at: 1 });
    setCloudSyncStatus("c", undefined);
    stop();
    setCloudSyncStatus("c", { state: "uploading" });
    expect(seen).toEqual(["uploading", "failed", "uploaded", "none"]);
    setCloudSyncStatus("c", undefined);
  });

  it("remember an upload still owed, and the choice made when opening files", () => {
    const values = new Map<string, string>();
    vi.stubGlobal("localStorage", {
      getItem: (key: string) => values.get(key) ?? null,
      setItem: (key: string, value: string) => void values.set(key, value),
      removeItem: (key: string) => void values.delete(key),
    });
    onTestFinished(() => void vi.unstubAllGlobals());
    expect(cloudUploadOwed("c")).toBe(false);
    setCloudUploadOwed("c", true);
    expect(cloudUploadOwed("c")).toBe(true);
    setCloudUploadOwed("c", false);
    expect(cloudUploadOwed("c")).toBe(false);

    expect(openUploadChoice()).toBe(false);
    setOpenUploadChoice(true);
    expect(openUploadChoice()).toBe(true);
    setOpenUploadChoice(false);
    expect(openUploadChoice()).toBe(false);
  });
});
