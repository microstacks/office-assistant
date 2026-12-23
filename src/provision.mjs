import { spawn } from "node:child_process";
import { mkdir, mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { parseEnv } from "node:util";
import { data, redirectUri, save, uuid, writeSettings } from "./config.mjs";
import { scopeNames } from "./graph.mjs";

const graphApp = "00000003-0000-0000-c000-000000000000";
const progressPath = join(data, "provisioning.json");
const teams = "/opt/office/node_modules/.bin/teams";

export function deviceChallenge(output) {
  const match = /https:\/\/(?:www\.)?microsoft\.com\/devicelogin\b[\s\S]{0,200}?enter (?:the )?code\s*[:\s]*([A-Z0-9-]{6,16})\b/i.exec(output);
  return match ? { url: "https://microsoft.com/devicelogin", code: match[1] } : null;
}

async function command(file, args, env, onChallenge) {
  return new Promise((resolve, reject) => {
    const child = spawn(file, args, {
      env, stdio: ["ignore", "pipe", "pipe"], signal: AbortSignal.timeout(15 * 60000),
    });
    let stdout = "", notice = "";
    function collect(chunk) {
      notice = (notice + chunk).slice(-4096);
      const challenge = onChallenge && deviceChallenge(notice.replace(/\x1b\[[0-9;]*m/g, ""));
      if (challenge) onChallenge(challenge);
    }
    child.stdout.setEncoding("utf8").on("data", chunk => {
      stdout = (stdout + chunk).slice(-4 * 1024 * 1024);
      collect(chunk);
    });
    child.stderr.setEncoding("utf8").on("data", collect);
    child.once("error", () => reject(new Error("The Microsoft command failed to start or timed out")));
    child.once("close", code => code === 0 ? resolve(stdout) : reject(new Error(
      "Microsoft did not complete this step. Check whether your tenant permits app creation and custom Teams app installation."
    )));
  });
}

export async function provision(report) {
  await mkdir(data, { recursive: true, mode: 0o700 });
  const temporary = await mkdtemp(join(tmpdir(), "office-microsoft-login-"));
  const env = {
    PATH: process.env.PATH, HOME: temporary, AZURE_CONFIG_DIR: join(temporary, "azure"),
    AZURE_CORE_COLLECT_TELEMETRY: "0", DO_NOT_TRACK: "1", NO_COLOR: "1",
  };
  const run = (file, args, stage) => command(file, args, env, stage && (challenge => report(stage, challenge)));
  const az = async args => JSON.parse(await run("az", [...args, "--only-show-errors", "--output", "json"]));
  const record = await readFile(progressPath, "utf8").then(JSON.parse, err => {
    if (err.code !== "ENOENT") throw err;
    return {};
  });

  try {
    report("entra");
    await run("az", ["login", "--allow-no-subscriptions", "--use-device-code", "--only-show-errors"], "entra");
    const { tenantId } = await az(["account", "show"]);
    const { id: ownerObjectId } = await az(["ad", "signed-in-user", "show"]);
    if (!uuid(tenantId) || !uuid(ownerObjectId)) throw new Error("A Microsoft work or school account is required");
    if (record.tenantId && (record.tenantId !== tenantId || record.ownerObjectId !== ownerObjectId))
      throw new Error("Resume setup with the same employee and tenant used to start it");
    Object.assign(record, { tenantId, ownerObjectId });
    report("register");
    if (!record.graphClientId) {
      const [graph] = await az(["ad", "sp", "list", "--filter", "appId eq '" + graphApp + "'"]);
      const resourceAccess = scopeNames.map(value => {
        const item = graph?.oauth2PermissionScopes?.find(scope => scope.value === value && scope.isEnabled);
        if (!uuid(item?.id)) throw new Error("The tenant did not expose Microsoft Graph permission " + value);
        return { id: item.id, type: "Scope" };
      });
      const created = await az(["ad", "app", "create", "--display-name", "Office Assistant (local mailbox)",
        "--sign-in-audience", "AzureADMyOrg", "--public-client-redirect-uris", redirectUri,
        "--is-fallback-public-client", "true", "--required-resource-accesses",
        JSON.stringify([{ resourceAppId: graphApp, resourceAccess }])]);
      if (!uuid(created.appId)) throw new Error("Microsoft did not return an application ID");
      record.graphClientId = created.appId;
      await save(progressPath, record);
    }

    report("teams");
    await run(teams, ["login", "--device-code"], "teams");
    const teamsIdentity = JSON.parse(await run(teams, ["status", "--json"]));
    if (teamsIdentity.tenantId?.toLowerCase() !== tenantId.toLowerCase() ||
        teamsIdentity.userObjectId?.toLowerCase() !== ownerObjectId.toLowerCase())
      throw new Error("Sign in to Teams with the same employee account used for Entra setup");
    report("bot");
    if (!record.teamsAppId) {
      const credentials = join(temporary, "bot.env");
      const result = JSON.parse(await run(teams, ["--yes", "app", "create", "--name", "Office Assistant",
        "--teams-managed", "--sign-in-audience", "myOrg", "--messaging-mode", "socket", "--env", credentials, "--json"]));
      const ids = parseEnv(await readFile(credentials, "utf8"));
      const teamsAppId = result.teamsAppId;
      if (!uuid(teamsAppId) || !uuid(ids.CLIENT_ID) || typeof ids.CLIENT_SECRET !== "string")
        throw new Error("Microsoft did not return the created Teams app and bot credentials");
      if (ids.TENANT_ID?.toLowerCase() !== tenantId.toLowerCase())
        throw new Error("Sign in to Teams with the same Microsoft tenant as the Entra sign-in");
      Object.assign(record, { teamsAppId, botClientId: ids.CLIENT_ID, botClientSecret: ids.CLIENT_SECRET });
      await save(progressPath, record);
    }
    const info = JSON.parse(await run(teams, ["app", "get", record.teamsAppId, "--json"]));
    if (info.socketMode !== true) {
      await run(teams, ["--yes", "app", "update", record.teamsAppId, "--messaging-mode", "socket", "--json"]);
      const retry = JSON.parse(await run(teams, ["app", "get", record.teamsAppId, "--json"]));
      if (retry.socketMode !== true) throw new Error("Microsoft did not enable Teams Socket Mode for this app");
    }
    await run(teams, ["--yes", "app", "update", record.teamsAppId, "--scopes", "personal", "--json"]);
    await writeSettings(record);
    await rm(progressPath, { force: true });
  } finally {
    await rm(temporary, { recursive: true, force: true });
  }
}
