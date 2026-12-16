import { beforeEach, describe, expect, it, vi } from "vitest";

// A fake disk for the desktop file commands.
const disk = new Map<string, { size: number; modified: number }>();
let clock = 1000;

vi.mock("../platform", () => ({
  isDesktopApp: () => true,
  sheetsFolder: async () => "C:\\Users\\me\\Documents\\Formstr Sheets",
  fileStat: async (path: string) => disk.get(path) ?? null,
  writeFileAt: async (path: string, blob: Blob) => {
    const stat = { size: blob.size, modified: ++clock };
    disk.set(path, stat);
    return stat;
  },
  removeFromSheetsFolder: async (path: string) => {
    disk.delete(path);
  },
}));

vi.mock("../xlsx", () => ({
  xlsxBlob: async (doc: { title: string }) => new Blob([`xlsx:${doc.title}`]),
}));

import { __setMemoryForTests } from "./kv";
import {
  acceptFolderCopy,
  changedFolderCopy,
  fileNameFor,
  folderCopyOf,
  removeFolderCopy,
  sheetOfFolderPath,
  writeFolderCopy,
} from "./sheetsFolder";
import type { SheetDocument } from "../types";

const DIR = "C:\\Users\\me\\Documents\\Formstr Sheets\\";
const doc = (title: string) => ({ title, sheets: [] }) as unknown as SheetDocument;

describe("sheets folder copies", () => {
  beforeEach(() => {
    disk.clear();
    __setMemoryForTests(new Map());
  });

  it("makes titles into file names that work everywhere", () => {
    expect(fileNameFor('Q4: plan / "draft"?')).toBe("Q4 plan draft");
    expect(fileNameFor("  ...  ")).toBe("Untitled");
    expect(fileNameFor("con")).toBe("Untitled");
    expect(fileNameFor("Budget. ")).toBe("Budget");
  });

  it("writes one file per sheet, never over another sheet's or the user's own file", async () => {
    disk.set(`${DIR}Budget.xlsx`, { size: 5, modified: 1 }); // put there by the user
    const first = await writeFolderCopy("a", doc("Budget"));
    const second = await writeFolderCopy("b", doc("Budget"));
    expect(first?.path).toBe(`${DIR}Budget (2).xlsx`);
    expect(second?.path).toBe(`${DIR}Budget (3).xlsx`);
    expect(disk.get(`${DIR}Budget.xlsx`)).toEqual({ size: 5, modified: 1 });
    // Saving again keeps the same file.
    expect((await writeFolderCopy("a", doc("Budget")))?.path).toBe(`${DIR}Budget (2).xlsx`);
    expect(sheetOfFolderPath(`${DIR}budget (3).XLSX`)).toBe("b");
  });

  it("renames the file with the sheet, and deletes it with the sheet", async () => {
    await writeFolderCopy("a", doc("Old name"));
    await writeFolderCopy("a", doc("New name"));
    expect(disk.has(`${DIR}Old name.xlsx`)).toBe(false);
    expect(folderCopyOf("a")?.path).toBe(`${DIR}New name.xlsx`);
    await removeFolderCopy("a");
    expect(disk.has(`${DIR}New name.xlsx`)).toBe(false);
    expect(folderCopyOf("a")).toBeNull();
  });

  it("notices a copy changed outside the app, until its change is accepted", async () => {
    await writeFolderCopy("a", doc("Plan"));
    expect(await changedFolderCopy("a")).toBeNull();
    disk.set(`${DIR}Plan.xlsx`, { size: 99, modified: 5000 }); // edited in Excel
    const changed = await changedFolderCopy("a");
    expect(changed).toMatchObject({ path: `${DIR}Plan.xlsx`, size: 99, modified: 5000 });
    // Saving or opening the sheet meanwhile leaves the outside edit alone.
    expect(await writeFolderCopy("a", doc("Plan renamed"))).toBeNull();
    expect(disk.get(`${DIR}Plan.xlsx`)).toEqual({ size: 99, modified: 5000 });
    acceptFolderCopy("a", { size: 99, modified: 5000 });
    expect(await changedFolderCopy("a")).toBeNull();
    expect((await writeFolderCopy("a", doc("Plan")))?.path).toBe(`${DIR}Plan.xlsx`);
  });
});
