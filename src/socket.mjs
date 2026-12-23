import { App } from "@microsoft/teams.apps";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { data, save } from "./config.mjs";

const statusFile = join(data, "last-connected.json");
export const storedStatus = () => readFile(statusFile, "utf8").then(JSON.parse).catch(() => ({}));

export function authorized(activity, settings) {
  const tenant = activity?.channelData?.tenant?.id ?? activity?.conversation?.tenantId;
  return activity?.conversation?.conversationType === "personal" &&
    tenant?.toLowerCase() === settings.tenantId &&
    activity.from?.aadObjectId?.toLowerCase() === settings.ownerObjectId;
}

const report = timestamp => timestamp
  ? "Last connected to Microsoft Teams: " + timestamp + " (UTC)."
  : "No Teams connection has been recorded yet.";

async function askOpenClaw(text, token, user) {
  const response = await fetch("http://127.0.0.1:18789/v1/chat/completions", {
    method: "POST",
    headers: { Authorization: "Bearer " + token, "Content-Type": "application/json" },
    body: JSON.stringify({ model: "openclaw/main", user, messages: [{ role: "user", content: text }] }),
    signal: AbortSignal.timeout(600000),
  });
  if (!response.ok) throw new Error("Local assistant HTTP " + response.status);
  const result = (await response.json()).choices?.[0]?.message?.content;
  if (typeof result !== "string" || !result.trim()) throw new Error("Local assistant returned no reply");
  return result;
}

export async function startSocket(settings, token, notify) {
  const status = await storedStatus();
  const app = new App({
    clientId: settings.botClientId, clientSecret: settings.botClientSecret,
    tenantId: settings.tenantId, socketMode: true,
  });
  if (!app.socketMode?.events) throw new Error("Installed Microsoft Teams SDK does not support Socket Mode");
  let lastConnected = status.lastConnected;
  let lastReported;
  const seen = new Set();
  let busy = false;
  const geos = new Set();
  const connected = ({ geo }) => {
    geos.add(geo);
    lastConnected = new Date().toISOString();
    notify({ connected: true, lastConnected });
    void save(statusFile, { lastConnected }).catch(() => console.error("Could not persist Teams connection time"));
  };
  app.socketMode.events.on("ready", connected);
  app.socketMode.events.on("reconnected", connected);
  app.socketMode.events.on("disconnected", ({ geo }) => {
    geos.delete(geo);
    notify({ connected: geos.size > 0, lastConnected });
  });
  app.on("message", ({ activity, send }) => {
    if (!authorized(activity, settings) || typeof activity.id !== "string") return;
    const text = activity.text?.trim();
    if (!text || seen.has(activity.id)) return;
    if (seen.size >= 1024) seen.delete(seen.values().next().value);
    seen.add(activity.id);
    if (/^\/?status$/i.test(text) || busy) {
      const reply = busy && !/^\/?status$/i.test(text)
        ? "I'm still working on your previous message. Please try again when it finishes."
        : report(lastConnected);
      setImmediate(() => { void Promise.resolve(send(reply)).catch(() => {}); });
      return;
    }
    busy = true;
    // Return to Microsoft before starting local inference.
    setImmediate(async () => {
      try {
        const reply = await askOpenClaw(text.slice(0, 12000), token, settings.ownerObjectId);
        const timestamp = lastConnected;
        await send(timestamp && timestamp !== lastReported ? reply + "\n\n" + report(timestamp) : reply);
        lastReported = timestamp;
      } catch {
        try { await send("The local assistant is not ready or could not answer. Try again shortly."); } catch {}
      } finally {
        busy = false;
      }
    });
  });
  notify({ connected: false, lastConnected });
  try { await app.start(); }
  catch (err) { await app.stop().catch(() => {}); throw err; }
  return app;
}
