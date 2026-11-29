// Chunks are addressed by the hash of their contents, so saving an edited chunk uploads a new file and the
// old one is left on the server. This decides which old files may be deleted after a save has been published.

import type { TabMemory } from "../crypto";

/** A stored file (by its hash) and the servers known to hold it. */
export interface BlobHold {
  x: string;
  servers: string[];
}

/** Every file the remembered chunks point at (the tabs in `onlyTabs`, or all tabs when it is left out). */
export function holdsOfMemory(memory: Map<string, TabMemory>, onlyTabs?: readonly string[]): BlobHold[] {
  const holds = new Map<string, BlobHold>();
  for (const [tab, chunks] of memory) {
    if (onlyTabs && !onlyTabs.includes(tab)) continue;
    for (const chunk of chunks) {
      const known = holds.get(chunk.ref.x);
      holds.set(chunk.ref.x, { x: chunk.ref.x, servers: [...new Set([...(known?.servers ?? []), ...chunk.servers])] });
    }
  }
  return [...holds.values()];
}

/**
 * Tracks which files each published version of a sheet uses and says which can be deleted.
 *
 * A file that a save stopped using is not deleted at once: it is deleted after the NEXT save is published,
 * so a reader still on the previous version (another device, a tab that has not refreshed) has one save of
 * time to finish. A file the new version still uses (an unchanged chunk, a copied tab) is never deleted.
 */
export class BlobJanitor {
  private live = new Map<string, BlobHold>();
  private waiting = new Map<string, BlobHold>();
  private seeded = false;

  /** What the sheet looked like when it was opened or last saved; only the first call counts. */
  seed(holds: BlobHold[]): void {
    if (this.seeded) return;
    this.seeded = true;
    this.live = new Map(holds.map((hold) => [hold.x, hold]));
  }

  /** A version using `holds` was published. Returns the files that can be deleted now. */
  published(holds: BlobHold[]): BlobHold[] {
    this.seeded = true;
    const now = new Map(holds.map((hold) => [hold.x, hold]));
    const due = [...this.waiting.values()].filter((hold) => !now.has(hold.x));
    this.waiting = new Map([...this.live].filter(([x]) => !now.has(x)));
    this.live = now;
    return due;
  }
}
