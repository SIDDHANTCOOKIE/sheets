// Fails when app code uses the browser's storage directly (localStorage, sessionStorage, indexedDB).
//
// The desktop app keeps everything in its own files; that only holds while every read and write goes through
// src/lib/storage/ (kv.ts for small values, docs.ts for sheet copies, relayStorage.ts for the relay cache).
// Tests may use the browser APIs to set up the website case.

import { readdirSync, readFileSync, statSync } from "node:fs";
import { join, relative, sep } from "node:path";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL("..", import.meta.url));
const roots = ["src", "packages"];
const allowed = [join("src", "lib", "storage") + sep];
const pattern = /\b(localStorage|sessionStorage|indexedDB)\b/;

function* files(dir) {
  for (const name of readdirSync(dir)) {
    if (name === "node_modules" || name === "spike") continue;
    const path = join(dir, name);
    if (statSync(path).isDirectory()) yield* files(path);
    else if (/\.(ts|tsx|js|mjs)$/.test(name) && !/\.test\.(ts|tsx)$/.test(name)) yield path;
  }
}

const problems = [];
for (const top of roots) {
  for (const path of files(join(root, top))) {
    const rel = relative(root, path);
    if (allowed.some((prefix) => rel.startsWith(prefix))) continue;
    readFileSync(path, "utf8")
      .split(/\r?\n/)
      .forEach((line, index) => {
        const code = line.trim();
        if (code.startsWith("//") || code.startsWith("*") || code.startsWith("/*")) return;
        if (pattern.test(code.replace(/\/\/.*$/, ""))) problems.push(`${rel}:${index + 1}: ${code}`);
      });
  }
}

if (problems.length) {
  console.error("Browser storage used outside src/lib/storage/ (the desktop app would not keep it in its files):");
  for (const problem of problems) console.error("  " + problem);
  process.exit(1);
}
console.log("check-storage: all device storage goes through src/lib/storage/.");
