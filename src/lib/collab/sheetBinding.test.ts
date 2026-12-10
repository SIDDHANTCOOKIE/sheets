import { describe, expect, it, vi } from "vitest";
import * as Y from "yjs";
import { BigSheetStore } from "../v2/bigSheet";
import { createEmptyWorkbook } from "../workbook";
import { SheetBinding } from "./sheetBinding";

/** Two people: each has a store and a Yjs doc; the docs pass updates to each other like the relay would. */
async function pair() {
  const doc = createEmptyWorkbook("Live");
  const a = BigSheetStore.fromDocument(doc);
  const b = BigSheetStore.fromDocument(structuredClone(doc));
  await a.open();
  await b.open();
  const ya = new Y.Doc();
  const yb = new Y.Doc();
  ya.on("update", (update: Uint8Array, origin: unknown) => origin !== "net" && Y.applyUpdate(yb, update, "net"));
  yb.on("update", (update: Uint8Array, origin: unknown) => origin !== "net" && Y.applyUpdate(ya, update, "net"));
  const ba = new SheetBinding(ya);
  const bb = new SheetBinding(yb);
  await ba.attach(a);
  await bb.attach(b);
  return { a, b, ba, bb, ya, yb };
}

const flush = () => new Promise((resolve) => setTimeout(resolve, 10));

describe("live collaboration: a sheet store kept in step through Yjs", () => {
  it("a cell typed by one person appears for the other, and is not their own unsaved change", async () => {
    const { a, b } = await pair();
    await a.setCell(0, 2, 1, "hello");
    await flush();
    expect(b.cell(0, 2, 1)?.value).toBe("hello");
    expect(a.hasLocalChanges).toBe(true);
    expect(b.hasLocalChanges).toBe(false); // the other person saves it, not this one
    expect(b.hasChanges).toBe(true); // but it is in their copy, so their own next save keeps it
  });

  it("both directions, many cells, formulas and clearing", async () => {
    const { a, b } = await pair();
    await a.setCell(0, 0, 0, "1");
    await b.setCell(0, 0, 1, "2");
    await b.edit(0, 1, 0, 1, 0, () => ({ formula: "=A1+B1", value: 3 }));
    await flush();
    expect(a.cell(0, 0, 1)?.value).toBe(2);
    expect(a.cell(0, 1, 0)?.formula).toBe("=A1+B1");
    expect(b.cell(0, 0, 0)?.value).toBe(1);
    await a.setCell(0, 0, 1, "");
    await flush();
    expect(b.cell(0, 0, 1)).toBeFalsy();
  });

  it("undo and redo are sent too, and remote changes never go into the other person's undo", async () => {
    const { a, b } = await pair();
    await a.setCell(0, 3, 3, "x");
    await flush();
    expect(b.canUndo).toBe(false);
    a.undo();
    await flush();
    expect(b.cell(0, 3, 3)).toBeFalsy();
    a.redo();
    await flush();
    expect(b.cell(0, 3, 3)?.value).toBe("x");
  });

  it("the same cell typed by both ends the same on both", async () => {
    const { a, b } = await pair();
    await Promise.all([a.setCell(0, 5, 5, "from a"), b.setCell(0, 5, 5, "from b")]);
    await flush();
    expect(a.cell(0, 5, 5)?.value).toBe(b.cell(0, 5, 5)?.value);
  });

  it("someone joining later gets what was typed before they came", async () => {
    const doc = createEmptyWorkbook("Live");
    const a = BigSheetStore.fromDocument(doc);
    await a.open();
    const ya = new Y.Doc();
    const ba = new SheetBinding(ya);
    await ba.attach(a);
    await a.setCell(0, 7, 2, "early");
    const b = BigSheetStore.fromDocument(structuredClone(doc));
    await b.open();
    const yb = new Y.Doc();
    Y.applyUpdate(yb, Y.encodeStateAsUpdate(ya));
    const bb = new SheetBinding(yb);
    const changed = await bb.attach(b);
    expect(b.cell(0, 7, 2)?.value).toBe("early");
    expect(changed).toEqual([{ tab: 0, row: 7, col: 2 }]);
  });

  it("column widths and merges are shared; zoom is not", async () => {
    const { a, b } = await pair();
    await a.setLayout(0, { columnWidths: { 2: 180 }, zoom: 1.5 });
    await flush();
    expect(b.tabs[0].layout.columnWidths).toEqual({ 2: 180 });
    expect(b.tabs[0].layout.zoom).toBeUndefined();
  });

  it("rows, columns or tabs changed: the person who did it is asked to save, the others to reload, older positions stop counting", async () => {
    const { a, ba, bb } = await pair();
    const save = vi.fn();
    const reload = vi.fn();
    ba.onLocalStructure = save;
    bb.onReloadNeeded = reload;
    await a.setCell(0, 1, 1, "before");
    await flush();
    a.addTab("Second");
    await flush();
    expect(save).toHaveBeenCalledTimes(1);
    ba.structureSaved();
    await flush();
    expect(reload).toHaveBeenCalledTimes(1);
    // After the reload the old "row 1, col 1" entry is not written again into the new version.
    const fresh = BigSheetStore.fromDocument(createEmptyWorkbook("Live"));
    await fresh.open();
    await bb.attach(fresh);
    expect(fresh.cell(0, 1, 1)).toBeFalsy();
  });

  it("a viewer's edits never enter the shared document, so they can't reach others later", async () => {
    const { b, bb, ya } = await pair();
    bb.writable = false;
    await b.setCell(0, 4, 4, "viewer typed");
    await flush();
    expect([...ya.getMap("cells").keys()]).toEqual([]);
  });

  it("a roster change made here reaches the others' sessions", async () => {
    const { ba, bb } = await pair();
    const changed = vi.fn();
    bb.onRosterChanged = changed;
    ba.rosterChanged();
    await flush();
    expect(changed).toHaveBeenCalledTimes(1);
  });

  it("an edit made after detaching is not sent", async () => {
    const { a, b, ba } = await pair();
    ba.detach();
    await a.setCell(0, 0, 0, "alone");
    await flush();
    expect(b.cell(0, 0, 0)).toBeFalsy();
  });
});
