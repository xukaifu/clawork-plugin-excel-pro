import { execFile } from "child_process";
import { promisify } from "util";

const execFileAsync = promisify(execFile);

const DEFAULT_TIMEOUT = 30_000;

// ─── Input Validation ───────────────────────────────────────────────

export function validateString(value: unknown, name: string, required = true): string {
  if (value === undefined || value === null) {
    if (required) throw new Error(`${name} is required`);
    return "";
  }
  if (typeof value !== "string") throw new Error(`${name} must be a string`);
  if (required && value.trim() === "") throw new Error(`${name} cannot be empty`);
  return value;
}

export function validateNumber(value: unknown, name: string, min = -Infinity, max = Infinity): number | undefined {
  if (value === undefined || value === null) return undefined;
  const num = Number(value);
  if (!Number.isFinite(num)) throw new Error(`${name} must be a valid number`);
  if (num < min || num > max) throw new Error(`${name} must be between ${min} and ${max}`);
  return num;
}

export function validateInteger(value: unknown, name: string, min = 0, max = Number.MAX_SAFE_INTEGER): number | undefined {
  if (value === undefined || value === null) return undefined;
  const num = parseInt(String(value), 10);
  if (!Number.isInteger(num)) throw new Error(`${name} must be an integer`);
  if (num < min || num > max) throw new Error(`${name} must be between ${min} and ${max}`);
  return num;
}

export function validateBoolean(value: unknown, name: string, defaultValue = false): boolean {
  if (value === undefined || value === null) return defaultValue;
  if (typeof value !== "boolean") throw new Error(`${name} must be a boolean`);
  return value;
}

export function validateArray(value: unknown, name: string, required = true): unknown[] {
  if (value === undefined || value === null) {
    if (required) throw new Error(`${name} is required`);
    return [];
  }
  if (!Array.isArray(value)) throw new Error(`${name} must be an array`);
  return value;
}

export function validateEnum<T extends string>(value: unknown, name: string, allowed: readonly T[]): T {
  const str = validateString(value, name, true);
  if (!allowed.includes(str as T)) {
    throw new Error(`${name} must be one of: ${allowed.join(", ")}`);
  }
  return str as T;
}

export function validatePath(value: unknown, name: string, required = true): string {
  const p = validateString(value, name, required);
  if (p && p.includes("..")) throw new Error(`${name} must not contain '..'`);
  return p;
}

// ─── AppleScript Escape ─────────────────────────────────────────────

export function esc(value: unknown): string {
  if (typeof value === "number" || typeof value === "boolean") {
    return String(value);
  }
  const str = String(value);
  const escaped = str.replace(/\\/g, "\\\\").replace(/"/g, '\\"');
  return `"${escaped}"`;
}

/**
 * Convert a JS 2D array to AppleScript list literal: {{1,"a"},{2,"b"}}
 */
export function escArray2D(values: unknown[][]): string {
  const rows = values.map((row) => {
    const cells = (row as unknown[]).map((cell) => esc(cell));
    return `{${cells.join(", ")}}`;
  });
  return `{${rows.join(", ")}}`;
}

// ─── AppleScript Execution Engine ───────────────────────────────────

export function getErrorMessage(error: unknown): string {
  if (error instanceof Error) return error.message;
  if (typeof error === "string") return error;
  return String(error);
}

/**
 * Execute raw AppleScript string.
 */
export async function runAppleScript(script: string, timeout = DEFAULT_TIMEOUT): Promise<string> {
  try {
    const { stdout } = await execFileAsync("osascript", ["-e", script], { timeout });
    return stdout.trim();
  } catch (error: unknown) {
    const msg = getErrorMessage(error);
    if (msg.includes("not running")) {
      throw new Error("Microsoft Excel is not running. Please open Excel first.");
    }
    throw new Error(`AppleScript error: ${msg}`);
  }
}

/**
 * Execute AppleScript within a `tell application "Microsoft Excel"` block.
 * Automatically checks that a workbook is open and handles sheet targeting.
 *
 * @param body - The AppleScript body. Use `targetSheet` to reference the resolved sheet.
 * @param sheet - Optional sheet name. If provided, `targetSheet` is set to that sheet.
 *               If omitted, `targetSheet` is set to the active sheet.
 */
export async function excelScript(body: string, sheet?: string, timeout = DEFAULT_TIMEOUT): Promise<string> {
  const sheetSetup = sheet
    ? `set targetSheet to worksheet ${esc(sheet)} of activeWb`
    : `set targetSheet to active sheet of activeWb`;

  const script = `
    tell application "Microsoft Excel"
      if (count of workbooks) = 0 then
        return "ERROR:NO_WORKBOOK:No workbook is open"
      end if
      set activeWb to active workbook
      ${sheetSetup}
      ${body}
    end tell
  `;

  const result = await runAppleScript(script, timeout);

  if (result.startsWith("ERROR:")) {
    const parts = result.split(":");
    throw new Error(parts.slice(2).join(":") || parts[1]);
  }

  return result;
}

/**
 * Execute AppleScript that only needs a workbook (no sheet targeting).
 */
export async function excelWorkbookScript(body: string, timeout = DEFAULT_TIMEOUT): Promise<string> {
  const script = `
    tell application "Microsoft Excel"
      if (count of workbooks) = 0 then
        return "ERROR:NO_WORKBOOK:No workbook is open"
      end if
      set activeWb to active workbook
      ${body}
    end tell
  `;

  const result = await runAppleScript(script, timeout);

  if (result.startsWith("ERROR:")) {
    const parts = result.split(":");
    throw new Error(parts.slice(2).join(":") || parts[1]);
  }

  return result;
}

/**
 * Execute AppleScript at application level (no workbook required).
 */
export async function excelAppScript(body: string, timeout = DEFAULT_TIMEOUT): Promise<string> {
  const script = `
    tell application "Microsoft Excel"
      ${body}
    end tell
  `;
  return runAppleScript(script, timeout);
}

// ─── Tool Definition Types ──────────────────────────────────────────

export interface ToolDef {
  name: string;
  description: string;
  annotations?: Record<string, unknown>;
  inputSchema: {
    type: "object";
    properties: Record<string, unknown>;
    required?: string[];
  };
}

export interface ToolResult {
  [key: string]: unknown;
  content: Array<{ type: "text"; text: string }>;
  isError?: boolean;
}

export type ToolHandler = (args: Record<string, unknown>) => Promise<ToolResult>;

export interface ToolModule {
  definitions: ToolDef[];
  handlers: Record<string, ToolHandler>;
}

// ─── Tool Result Helpers ────────────────────────────────────────────

export function ok(text: string): ToolResult {
  return { content: [{ type: "text", text }] };
}

export function fail(text: string): ToolResult {
  return { content: [{ type: "text", text }], isError: true };
}
