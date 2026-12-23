import { randomBytes } from "node:crypto";
import { homedir } from "node:os";
import { join } from "node:path";
import { mkdir, readFile, rename, writeFile } from "node:fs/promises";

export const home = join(homedir(), ".openclaw");
export const data = join(home, "office");
export const model = "qwen3:8b";
export const tools = [
  "office_inbox", "office_mail_search", "office_mail_read", "office_calendar", "office_todos",
  "office_files", "office_prepare_email", "office_prepare_meeting",
];

export async function save(path, value) {
  const temporary = path + "." + randomBytes(8).toString("hex");
  await writeFile(temporary, JSON.stringify(value) + "\n", { mode: 0o600, flag: "wx" });
  await rename(temporary, path);
}

export function validateSettings(value) {
  const settings = {};
  for (const key of ["tenantId", "botClientId", "graphClientId", "ownerObjectId"]) {
    if (typeof value?.[key] !== "string" || !/^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i.test(value[key]))
      throw new Error(key + " must be a Microsoft Entra UUID");
    settings[key] = value[key].toLowerCase();
  }
  if (settings.botClientId === settings.graphClientId)
    throw new Error("Use separate Teams bot and Microsoft Graph app registrations");
  if (typeof value.botClientSecret !== "string" || value.botClientSecret.length < 16)
    throw new Error("Supply the bot client secret value, not its secret ID");
  settings.botClientSecret = value.botClientSecret;
  return settings;
}

const settingsPath = join(data, "settings.json");
export const readSettings = async () => validateSettings(JSON.parse(await readFile(settingsPath, "utf8")));

export async function writeSettings(settings) {
  await mkdir(data, { recursive: true, mode: 0o700 });
  await writeFile(settingsPath, JSON.stringify(validateSettings(settings)) + "\n", { flag: "wx", mode: 0o600 });
}

export function gatewayConfig(settings) {
  return {
    gateway: {
      mode: "local", bind: "lan", port: 18789,
      auth: { mode: "token" }, controlUi: { enabled: false },
    },
    channels: {
      msteams: {
        enabled: true, tenantId: settings.tenantId,
        dmPolicy: "allowlist", allowFrom: [settings.ownerObjectId], groupPolicy: "disabled",
        webhook: { path: "/api/messages" },
        accounts: { default: { appId: settings.botClientId } },
      },
    },
    bindings: [{ agentId: "main", match: { channel: "msteams", accountId: "default" } }],
    session: { dmScope: "per-channel-peer" },
    plugins: {
      allow: ["msteams", "ollama", "office-graph"],
      load: { paths: ["/opt/office/node_modules/@openclaw/msteams", "/opt/office/plugin"] },
      entries: { msteams: { enabled: true }, "office-graph": { enabled: true } },
    },
    agents: {
      defaults: {
        model: { primary: "ollama/" + model }, workspace: join(home, "workspace"),
        thinkingDefault: "off", maxConcurrent: 1,
      },
    },
    models: {
      providers: { ollama: {
        baseUrl: "http://127.0.0.1:11434", api: "ollama", apiKey: "ollama-local",
        timeoutSeconds: 600,
        models: [{ id: model, name: "Qwen3 8B", contextWindow: 16384, maxTokens: 1024 }],
      } },
    },
    tools: { allow: tools, elevated: { enabled: false } },
    commands: { bash: false, config: false, restart: false },
  };
}
