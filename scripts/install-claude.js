import { cpSync, existsSync, mkdirSync } from "fs";
import { join, dirname } from "path";
import { fileURLToPath } from "url";
import { homedir } from "os";

const __dirname = dirname(fileURLToPath(import.meta.url));
const dist = join(__dirname, "..", "dist");
const target = join(
  homedir(),
  "Library",
  "Application Support",
  "Claude",
  "Claude Extensions",
  "com.kaifu.excel-pro"
);

if (!existsSync(target)) {
  mkdirSync(target, { recursive: true });
}

cpSync(dist, target, { recursive: true });
console.log(`Installed to: ${target}`);
