import { randomBytes } from "node:crypto";
import { spawn } from "node:child_process";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { setTimeout as delay } from "node:timers/promises";
import { data, gatewayConfig, home, readSettings, save } from "./config.mjs";
import { startSocket } from "./socket.mjs";
import { setupServer } from "./web.mjs";

await mkdir(data, { recursive: true, mode: 0o700 });
const workspace = join(home, "workspace");
await mkdir(workspace, { recursive: true, mode: 0o700 });
await writeFile(join(workspace, "AGENTS.md"), await readFile(new URL("AGENTS.md", import.meta.url)), { mode: 0o600 });
const tokenPath = join(data, "gateway-token");
try {
  await writeFile(tokenPath, randomBytes(32).toString("hex"), { flag: "wx", mode: 0o600 });
} catch (err) {
  if (err.code !== "EEXIST") throw err;
}
const token = (await readFile(tokenPath, "utf8")).trim();
const configPath = join(home, "openclaw.json");
await save(configPath, gatewayConfig());
const env = { ...process.env, OPENCLAW_CONFIG_PATH: configPath, OPENCLAW_GATEWAY_TOKEN: token };
const validate = process.argv.includes("--validate");
const child = spawn(process.execPath, ["/app/openclaw.mjs", ...(validate ? ["config", "validate"] : ["gateway"])], {
  env, stdio: "inherit",
});
let socket, stopping = false;
if (validate) {
  child.on("close", code => { process.exitCode = code ?? 1; });
} else {
  let startRequested = false;
  const web = await setupServer(update => {
    if (startRequested) return;
    startRequested = true;
    void (async () => {
      while (!stopping) {
        try {
          socket = await startSocket(await readSettings(), token, update);
          if (stopping) await socket.stop();
          break;
        } catch {
          update({ connected: false });
          console.error("Could not connect the Teams socket; retrying");
          await delay(5000);
        }
      }
    })();
  });
  child.on("close", code => { if (!stopping) process.exit(code || 1); });
  for (const signal of ["SIGTERM", "SIGINT"]) process.once(signal, async () => {
    stopping = true;
    web.close();
    child.kill(signal);
    await socket?.stop().catch(() => {});
    process.exit(0);
  });
}
