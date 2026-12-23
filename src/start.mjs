import { randomBytes } from "node:crypto";
import { spawn } from "node:child_process";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { setTimeout as delay } from "node:timers/promises";
import { data, gatewayConfig, home, model, readSettings, save } from "./config.mjs";

try {
  const settings = await readSettings();
  const workspace = join(home, "workspace");
  await mkdir(workspace, { recursive: true, mode: 0o700 });
  const instructions = await readFile(new URL("AGENTS.md", import.meta.url));
  await writeFile(join(workspace, "AGENTS.md"), instructions, { mode: 0o600 });
  const tokenPath = join(data, "gateway-token");
  try {
    await writeFile(tokenPath, randomBytes(32).toString("hex"), { flag: "wx", mode: 0o600 });
  } catch (err) {
    if (err.code !== "EEXIST") throw err;
  }
  const token = (await readFile(tokenPath, "utf8")).trim();
  const configPath = join(home, "openclaw.json");
  await save(configPath, gatewayConfig(settings));
  const env = {
    ...process.env,
    OPENCLAW_CONFIG_PATH: configPath,
    OPENCLAW_GATEWAY_TOKEN: token,
    MSTEAMS_APP_PASSWORD: settings.botClientSecret,
  };
  if (process.argv[2] === "--validate") {
    const child = spawn(process.execPath, ["/app/openclaw.mjs", "config", "validate"], { env, stdio: "inherit" });
    child.on("close", code => { process.exitCode = code ?? 1; });
  } else {
    console.log("Waiting for the local Ollama model");
    let ready = false;
    const deadline = Date.now() + 15 * 60000;
    while (Date.now() < deadline && !ready) {
      try {
        const response = await fetch("http://127.0.0.1:11434/api/show", {
          method: "POST", body: JSON.stringify({ model }), headers: { "Content-Type": "application/json" },
          signal: AbortSignal.timeout(3000),
        });
        ready = response.ok;
        await response.body?.cancel();
      } catch {}
      if (!ready) await delay(2000);
    }
    if (!ready) throw new Error("Local model is not ready; inspect the /model vector");
    const child = spawn(process.execPath, ["/app/openclaw.mjs", "gateway"], { env, stdio: "inherit" });
    for (const signal of ["SIGTERM", "SIGINT"]) process.on(signal, () => child.kill(signal));
    child.on("close", code => { process.exitCode = code ?? 1; });
  }
} catch (err) {
  console.error(err.code === "ENOENT" ? "Office Assistant is not configured. Run the setup command before deploying." : err.message);
  process.exitCode = 1;
}
