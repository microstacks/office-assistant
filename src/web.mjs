import { randomBytes } from "node:crypto";
import { createServer } from "node:http";
import { access, readFile } from "node:fs/promises";
import { join } from "node:path";
import { data, origin, readSettings } from "./config.mjs";
import { completeGraphAuthorization, graphAuthorization } from "./graph.mjs";
import { provision } from "./provision.mjs";
import { storedStatus } from "./socket.mjs";

const nonce = () => randomBytes(24).toString("base64url");
const assets = new Map([
  ["/", ["index.html", "text/html; charset=utf-8"]],
  ["/app.js", ["app.js", "text/javascript; charset=utf-8"]],
  ["/style.css", ["style.css", "text/css; charset=utf-8"]],
]);
const exists = path => access(path).then(() => true, () => false);

export function allowedHost(host) {
  return host === "localhost" || host === "localhost:80";
}

export async function setupServer(launch, dependencies = {}) {
  const doProvision = dependencies.provision ?? provision;
  const codeURL = dependencies.graphAuthorization ?? graphAuthorization;
  const complete = dependencies.completeGraphAuthorization ?? completeGraphAuthorization;
  const adminCookie = nonce();
  let busy = false, authorization;
  let settings = dependencies.initialSettings ?? await readSettings().catch(err => {
    if (err.code === "ENOENT") return null;
    throw err;
  });
  let connectedGraph = dependencies.connectedGraph ?? await exists(join(data, "token-cache.json"));
  let state = {
    phase: settings ? (connectedGraph ? "ready" : "consent") : "initial",
    lastConnected: (await storedStatus()).lastConnected,
    connected: false,
  };
  const update = patch => { state = { ...state, ...patch }; };
  if (settings && connectedGraph) launch(update);

  const server = createServer(async (req, res) => {
    res.setHeader("Cache-Control", "no-store");
    res.setHeader("Referrer-Policy", "no-referrer");
    res.setHeader("X-Content-Type-Options", "nosniff");
    res.setHeader("Content-Security-Policy", "default-src 'none'; style-src 'self'; script-src 'self'; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'");
    const send = (status, value) => {
      res.writeHead(status, { "Content-Type": "application/json; charset=utf-8" });
      res.end(JSON.stringify(value));
    };
    const redirect = location => {
      res.writeHead(303, { Location: location });
      res.end();
    };
    if (!allowedHost(req.headers.host)) return send(404, { error: "Not found" });
    const url = new URL(req.url, origin);
    const asset = assets.get(url.pathname);
    if (req.method === "GET" && asset) {
      if (url.pathname === "/") res.setHeader("Set-Cookie", "office_setup=" + adminCookie + "; HttpOnly; SameSite=Lax; Path=/");
      const [name, contentType] = asset;
      const body = await readFile(new URL("./ui/" + name, import.meta.url)).catch(() => null);
      if (!body) return send(404, { error: "Not found" });
      res.writeHead(200, { "Content-Type": contentType });
      return res.end(body);
    }
    const session = req.headers.cookie?.split(";").some(part => part.trim() === "office_setup=" + adminCookie);
    if (!session) return send(403, { error: "Open the setup page on this laptop" });
    if (req.method === "POST" && req.headers.origin !== origin) return send(403, { error: "Origin not allowed" });

    if (req.method === "GET" && url.pathname === "/api/setup") {
      const installURL = settings && connectedGraph
        ? "https://teams.microsoft.com/l/app/" + settings.teamsAppId +
          "?installAppPackage=true&appTenantId=" + settings.tenantId
        : undefined;
      return send(200, {
        ...state, configured: Boolean(settings), connectedGraph, installURL,
      });
    }
    if (req.method === "POST" && url.pathname === "/api/provision") {
      if (busy || settings) return send(409, { error: "Setup already running or complete" });
      busy = true;
      update({ phase: "entra", challenge: undefined, error: undefined });
      send(202, { accepted: true });
      void (async () => {
        try {
          await doProvision((phase, challenge) => update({ phase, challenge }));
          settings = await readSettings();
          update({ phase: "consent", challenge: undefined });
        } catch (err) {
          update({ phase: "failed", challenge: undefined, error: err.message });
        } finally { busy = false; }
      })();
      return;
    }
    if (req.method === "POST" && url.pathname === "/api/consent") {
      if (!settings) return send(409, { error: "Finish Microsoft setup first" });
      try {
        const csrf = nonce();
        const result = await codeURL(csrf);
        authorization = { state: csrf, verifier: result.verifier, expires: Date.now() + 10 * 60000 };
        return send(200, { url: result.url });
      } catch {
        return send(503, { error: "Could not start Microsoft 365 sign-in" });
      }
    }
    if (req.method === "GET" && url.pathname === "/auth/callback") {
      const pending = authorization;
      if (!pending || pending.expires < Date.now() || pending.state !== url.searchParams.get("state"))
        return send(400, { error: "Sign-in request expired or did not match. Return to the setup page." });
      authorization = undefined;
      const code = url.searchParams.get("code");
      if (!code) {
        update({ error: "Microsoft 365 consent was not granted. Check tenant policy or retry sign-in." });
        return redirect("/");
      }
      try {
        await complete(code, pending.verifier);
        connectedGraph = true;
        update({ phase: "ready", error: undefined });
        launch(update);
      } catch {
        update({ error: "Microsoft 365 could not be connected. Sign in as the same employee and check tenant consent." });
      }
      return redirect("/");
    }
    return send(404, { error: "Not found" });
  });
  server.requestTimeout = 15000;
  return await new Promise((resolve, reject) => {
    server.once("error", reject);
    server.listen(dependencies.port ?? 8787, dependencies.bind ?? "0.0.0.0", () => resolve(server));
  });
}
