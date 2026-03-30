import { cpSync, existsSync, mkdirSync } from "fs";
import { join, dirname } from "path";
import { fileURLToPath } from "url";

const __dirname = dirname(fileURLToPath(import.meta.url));
const root = join(__dirname, "..");
const dist = join(root, "dist");

// Ensure dist/server exists (tsc creates it)
if (!existsSync(join(dist, "server"))) {
  mkdirSync(join(dist, "server"), { recursive: true });
}

// Copy node_modules for runtime
const sdkSrc = join(root, "node_modules", "@modelcontextprotocol");
const sdkDest = join(dist, "node_modules", "@modelcontextprotocol");
if (existsSync(sdkSrc)) {
  cpSync(sdkSrc, sdkDest, { recursive: true });
}

// Copy zod (SDK dependency)
const zodSrc = join(root, "node_modules", "zod");
const zodDest = join(dist, "node_modules", "zod");
if (existsSync(zodSrc)) {
  cpSync(zodSrc, zodDest, { recursive: true });
}

// Copy content-type (SDK dependency)
const ctSrc = join(root, "node_modules", "content-type");
const ctDest = join(dist, "node_modules", "content-type");
if (existsSync(ctSrc)) {
  cpSync(ctSrc, ctDest, { recursive: true });
}

// Copy raw-body (SDK dependency)
const rbSrc = join(root, "node_modules", "raw-body");
const rbDest = join(dist, "node_modules", "raw-body");
if (existsSync(rbSrc)) {
  cpSync(rbSrc, rbDest, { recursive: true });
}

// Copy bytes, iconv-lite, safer-buffer, unpipe, depd, setprototypeof, http-errors, statuses (transitive deps)
const transitiveDeps = ["bytes", "iconv-lite", "safer-buffer", "unpipe", "depd", "setprototypeof", "http-errors", "statuses", "toidentifier", "inherits"];
for (const dep of transitiveDeps) {
  const src = join(root, "node_modules", dep);
  const dest = join(dist, "node_modules", dep);
  if (existsSync(src)) {
    cpSync(src, dest, { recursive: true });
  }
}

// Copy eventsource-parser and pkce-challenge (SDK deps)
const extraDeps = ["eventsource-parser", "pkce-challenge", "zod-to-json-schema", "cross-spawn", "which", "isexe", "path-key", "shebang-command", "shebang-regex"];
for (const dep of extraDeps) {
  const src = join(root, "node_modules", dep);
  const dest = join(dist, "node_modules", dep);
  if (existsSync(src)) {
    cpSync(src, dest, { recursive: true });
  }
}

console.log("Assets copied to dist/");
