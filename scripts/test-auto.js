/**
 * Automated test for Excel Pro MCP server.
 *
 * Tests the JSON-RPC protocol layer:
 * 1. Initialize handshake
 * 2. tools/list — verify core + meta tools
 * 3. enable_module("advanced") — verify tools/list_changed notification + new tools
 * 4. enable_module("power") — verify tools/list_changed notification + new tools
 * 5. Tool call tests (when Excel is running)
 *
 * Usage:
 *   node scripts/test-auto.js              # protocol-only tests (no Excel needed)
 *   node scripts/test-auto.js --with-excel  # also test AppleScript calls (Excel must be running)
 */

import { spawn } from "child_process";
import { join, dirname } from "path";
import { fileURLToPath } from "url";

const __dirname = dirname(fileURLToPath(import.meta.url));
const serverPath = join(__dirname, "..", "dist", "excel-pro", "server", "index.js");
const withExcel = process.argv.includes("--with-excel");

let passed = 0;
let failed = 0;
let requestId = 0;

function assert(condition, message) {
  if (condition) {
    passed++;
    console.log(`  PASS: ${message}`);
  } else {
    failed++;
    console.log(`  FAIL: ${message}`);
  }
}

function makeRequest(method, params = {}) {
  return JSON.stringify({
    jsonrpc: "2.0",
    id: ++requestId,
    method,
    params,
  }) + "\n";
}

function makeNotification(method, params = {}) {
  return JSON.stringify({
    jsonrpc: "2.0",
    method,
    params,
  }) + "\n";
}

async function runTests() {
  console.log("Starting Excel Pro MCP Server...\n");

  const server = spawn("node", [serverPath], {
    stdio: ["pipe", "pipe", "pipe"],
    env: { ...process.env, HOME: process.env.HOME },
  });

  let buffer = "";
  const responses = [];
  const notifications = [];

  server.stdout.on("data", (data) => {
    buffer += data.toString();
    const lines = buffer.split("\n");
    buffer = lines.pop() || "";
    for (const line of lines) {
      if (!line.trim()) continue;
      try {
        const msg = JSON.parse(line);
        if (msg.id !== undefined) {
          responses.push(msg);
        } else {
          notifications.push(msg);
        }
      } catch {
        // skip non-JSON lines
      }
    }
  });

  server.stderr.on("data", (data) => {
    // Ignore stderr for now
  });

  function waitForResponse(id, timeout = 5000) {
    return new Promise((resolve, reject) => {
      const start = Date.now();
      const check = () => {
        const idx = responses.findIndex((r) => r.id === id);
        if (idx !== -1) {
          resolve(responses.splice(idx, 1)[0]);
          return;
        }
        if (Date.now() - start > timeout) {
          reject(new Error(`Timeout waiting for response id=${id}`));
          return;
        }
        setTimeout(check, 50);
      };
      check();
    });
  }

  function waitForNotification(method, timeout = 5000) {
    return new Promise((resolve, reject) => {
      const start = Date.now();
      const check = () => {
        const idx = notifications.findIndex((n) => n.method === method);
        if (idx !== -1) {
          resolve(notifications.splice(idx, 1)[0]);
          return;
        }
        if (Date.now() - start > timeout) {
          reject(new Error(`Timeout waiting for notification: ${method}`));
          return;
        }
        setTimeout(check, 50);
      };
      check();
    });
  }

  try {
    // ── Test 1: Initialize ──
    console.log("Test 1: Initialize handshake");
    const initId = requestId + 1;
    server.stdin.write(makeRequest("initialize", {
      protocolVersion: "2024-11-05",
      capabilities: {},
      clientInfo: { name: "test-client", version: "1.0.0" },
    }));
    const initResp = await waitForResponse(initId);
    assert(initResp.result !== undefined, "Initialize returns result");
    assert(initResp.result.serverInfo?.name === "Excel-Pro", "Server name is Excel-Pro");
    assert(initResp.result.serverInfo?.version === "1.0.0", "Server version is 1.0.0");
    assert(initResp.result.capabilities?.tools !== undefined, "Server has tools capability");

    // Send initialized notification
    server.stdin.write(makeNotification("notifications/initialized"));
    await new Promise((r) => setTimeout(r, 200));

    // ── Test 2: List tools (core only) ──
    console.log("\nTest 2: List tools (core only)");
    const listId = requestId + 1;
    server.stdin.write(makeRequest("tools/list"));
    const listResp = await waitForResponse(listId);
    const coreTools = listResp.result.tools;
    assert(Array.isArray(coreTools), "tools/list returns array");
    assert(coreTools.length === 18, `Core tool count is 18 (got ${coreTools.length})`);

    const toolNames = coreTools.map((t) => t.name);
    assert(toolNames.includes("list_modules"), "Has list_modules meta tool");
    assert(toolNames.includes("enable_module"), "Has enable_module meta tool");
    assert(toolNames.includes("create_workbook"), "Has create_workbook");
    assert(toolNames.includes("list_workbooks"), "Has list_workbooks");
    assert(toolNames.includes("list_sheets"), "Has list_sheets");
    assert(toolNames.includes("get_cell_value"), "Has get_cell_value");
    assert(toolNames.includes("set_range_values"), "Has set_range_values");
    assert(toolNames.includes("create_chart"), "Has create_chart");
    assert(toolNames.includes("export_pdf"), "Has export_pdf");
    assert(!toolNames.includes("format_range"), "Advanced tools NOT visible yet");
    assert(!toolNames.includes("create_pivot_table"), "Power tools NOT visible yet");

    // ── Test 3: list_modules ──
    console.log("\nTest 3: list_modules");
    const lmId = requestId + 1;
    server.stdin.write(makeRequest("tools/call", { name: "list_modules", arguments: {} }));
    const lmResp = await waitForResponse(lmId);
    const lmText = lmResp.result.content[0].text;
    assert(lmText.includes("[disabled] advanced"), "Advanced module listed as disabled");
    assert(lmText.includes("[disabled] power"), "Power module listed as disabled");

    // ── Test 4: Enable advanced module ──
    console.log("\nTest 4: Enable advanced module");
    notifications.length = 0; // clear
    const enAdvId = requestId + 1;
    server.stdin.write(makeRequest("tools/call", { name: "enable_module", arguments: { module: "advanced" } }));

    const [enAdvResp, toolsChangedNotif] = await Promise.all([
      waitForResponse(enAdvId),
      waitForNotification("notifications/tools/list_changed"),
    ]);
    assert(!enAdvResp.result.isError, "enable_module(advanced) succeeds");
    assert(enAdvResp.result.content[0].text.includes("enabled"), "Response confirms enabled");
    assert(toolsChangedNotif !== undefined, "Received tools/list_changed notification");

    // Re-list tools
    const list2Id = requestId + 1;
    server.stdin.write(makeRequest("tools/list"));
    const list2Resp = await waitForResponse(list2Id);
    const advTools = list2Resp.result.tools;
    assert(advTools.length > 18, `Tool count increased after advanced (got ${advTools.length})`);
    const advNames = advTools.map((t) => t.name);
    assert(advNames.includes("format_range"), "format_range now visible");
    assert(advNames.includes("sort_range"), "sort_range now visible");
    assert(!advNames.includes("create_pivot_table"), "Power tools still NOT visible");

    // ── Test 5: Enable power module ──
    console.log("\nTest 5: Enable power module");
    notifications.length = 0;
    const enPowId = requestId + 1;
    server.stdin.write(makeRequest("tools/call", { name: "enable_module", arguments: { module: "power" } }));

    const [enPowResp, toolsChanged2] = await Promise.all([
      waitForResponse(enPowId),
      waitForNotification("notifications/tools/list_changed"),
    ]);
    assert(!enPowResp.result.isError, "enable_module(power) succeeds");
    assert(toolsChanged2 !== undefined, "Received tools/list_changed notification");

    // Re-list tools
    const list3Id = requestId + 1;
    server.stdin.write(makeRequest("tools/list"));
    const list3Resp = await waitForResponse(list3Id);
    const allTools = list3Resp.result.tools;
    assert(allTools.length > advTools.length, `Tool count increased after power (got ${allTools.length})`);
    const allNames = allTools.map((t) => t.name);
    assert(allNames.includes("create_pivot_table"), "create_pivot_table now visible");
    assert(allNames.includes("run_vba_macro"), "run_vba_macro now visible");
    assert(allNames.includes("batch_operations"), "batch_operations now visible");

    // ── Test 6: Duplicate enable (idempotent) ──
    console.log("\nTest 6: Duplicate enable is idempotent");
    const dupId = requestId + 1;
    server.stdin.write(makeRequest("tools/call", { name: "enable_module", arguments: { module: "advanced" } }));
    const dupResp = await waitForResponse(dupId);
    assert(dupResp.result.content[0].text.includes("already enabled"), "Duplicate enable returns already enabled");

    // ── Test 7: Unknown tool ──
    console.log("\nTest 7: Unknown tool returns error");
    const unkId = requestId + 1;
    server.stdin.write(makeRequest("tools/call", { name: "nonexistent_tool", arguments: {} }));
    const unkResp = await waitForResponse(unkId);
    assert(unkResp.error !== undefined || unkResp.result?.isError, "Unknown tool returns error");

    // ── Test 8: Tool input validation ──
    console.log("\nTest 8: Input validation");
    const valId = requestId + 1;
    server.stdin.write(makeRequest("tools/call", { name: "get_cell_value", arguments: {} }));
    const valResp = await waitForResponse(valId);
    assert(valResp.error !== undefined || valResp.result?.isError, "Missing required param returns error");

    // ── Test 9: Excel integration (optional) ──
    if (withExcel) {
      console.log("\nTest 9: Excel integration (--with-excel)");

      // Create workbook
      const cwId = requestId + 1;
      server.stdin.write(makeRequest("tools/call", { name: "create_workbook", arguments: {} }));
      const cwResp = await waitForResponse(cwId, 10000);
      assert(!cwResp.result?.isError, "create_workbook succeeds");

      // List workbooks
      const lwId = requestId + 1;
      server.stdin.write(makeRequest("tools/call", { name: "list_workbooks", arguments: {} }));
      const lwResp = await waitForResponse(lwId, 10000);
      assert(!lwResp.result?.isError, "list_workbooks succeeds");

      // Set cell value
      const scId = requestId + 1;
      server.stdin.write(makeRequest("tools/call", { name: "set_cell_value", arguments: { cell: "A1", value: "Hello Excel Pro" } }));
      const scResp = await waitForResponse(scId, 10000);
      assert(!scResp.result?.isError, "set_cell_value succeeds");

      // Get cell value
      const gcId = requestId + 1;
      server.stdin.write(makeRequest("tools/call", { name: "get_cell_value", arguments: { cell: "A1" } }));
      const gcResp = await waitForResponse(gcId, 10000);
      assert(gcResp.result?.content[0]?.text?.includes("Hello Excel Pro"), "get_cell_value returns correct value");

      // Insert formula
      const ifId = requestId + 1;
      server.stdin.write(makeRequest("tools/call", { name: "set_cell_value", arguments: { cell: "B1", value: 10 } }));
      await waitForResponse(ifId, 10000);
      const if2Id = requestId + 1;
      server.stdin.write(makeRequest("tools/call", { name: "set_cell_value", arguments: { cell: "B2", value: 20 } }));
      await waitForResponse(if2Id, 10000);
      const if3Id = requestId + 1;
      server.stdin.write(makeRequest("tools/call", { name: "insert_formula", arguments: { cell: "B3", formula: "=SUM(B1:B2)" } }));
      const if3Resp = await waitForResponse(if3Id, 10000);
      assert(!if3Resp.result?.isError, "insert_formula succeeds");

      // List sheets
      const lsId = requestId + 1;
      server.stdin.write(makeRequest("tools/call", { name: "list_sheets", arguments: {} }));
      const lsResp = await waitForResponse(lsId, 10000);
      assert(!lsResp.result?.isError, "list_sheets succeeds");

      // Close workbook without saving
      const clId = requestId + 1;
      server.stdin.write(makeRequest("tools/call", { name: "close_workbook", arguments: { save: false } }));
      const clResp = await waitForResponse(clId, 10000);
      assert(!clResp.result?.isError, "close_workbook succeeds");
    } else {
      console.log("\nTest 9: Excel integration SKIPPED (use --with-excel to run)");
    }

    // ── Summary ──
    console.log("\n" + "=".repeat(50));
    console.log(`Results: ${passed} passed, ${failed} failed`);
    if (failed > 0) {
      console.log("SOME TESTS FAILED");
      process.exitCode = 1;
    } else {
      console.log("ALL TESTS PASSED");
    }
  } catch (err) {
    console.error("\nTest error:", err.message);
    process.exitCode = 1;
  } finally {
    server.kill("SIGTERM");
  }
}

runTests();
