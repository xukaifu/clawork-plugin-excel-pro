import { cpSync, existsSync, mkdirSync, renameSync } from "fs";
import { join, dirname } from "path";
import { fileURLToPath } from "url";
import { homedir } from "os";

const __dirname = dirname(fileURLToPath(import.meta.url));
const dist = join(__dirname, "..", "dist");
const target = join(homedir(), ".clawork", "plugins", "excel-pro");

if (!existsSync(target)) {
  mkdirSync(target, { recursive: true });
}

cpSync(dist, target, { recursive: true });

// Rename clawork-manifest.json to manifest.json for Clawork
const claworkManifest = join(target, "clawork-manifest.json");
const manifest = join(target, "manifest.json");
if (existsSync(claworkManifest)) {
  // Back up the Desktop Extension manifest
  renameSync(manifest, join(target, "desktop-manifest.json"));
  renameSync(claworkManifest, manifest);
}

console.log(`Installed to: ${target}`);
