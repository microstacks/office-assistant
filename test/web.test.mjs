import assert from "node:assert/strict";
import { test } from "node:test";
import { request } from "node:http";
import { setupServer } from "../src/web.mjs";

test("setup is loopback-origin only and accepts each PKCE callback once", async t => {
  let savedState, accepted, started = 0;
  const server = await setupServer(() => { started++; }, {
    port: 0, bind: "127.0.0.1", initialSettings: { teamsAppId: "app", tenantId: "tenant" }, connectedGraph: false,
    async graphAuthorization(state) {
      savedState = state;
      return { url: "https://login.microsoftonline.com/test", verifier: "test-verifier" };
    },
    async completeGraphAuthorization(...args) { accepted = args; },
  });
  t.after(() => new Promise(resolve => server.close(resolve)));
  const call = (path, { method = "GET", headers = {} } = {}) => new Promise((resolve, reject) => {
    const input = request({
      hostname: "127.0.0.1", port: server.address().port, method, path,
      headers: { host: "localhost", ...headers },
    }, response => {
      let body = "";
      response.on("data", chunk => { body += chunk; });
      response.on("end", () => resolve({ status: response.statusCode, headers: response.headers, body }));
    });
    input.on("error", reject);
    input.end();
  });
  assert.equal((await call("/", { headers: { host: "remote.example" } })).status, 404);
  assert.equal((await call("/api/setup")).status, 403);
  const home = await call("/");
  const cookie = home.headers["set-cookie"][0].split(";")[0];
  assert.equal(JSON.parse((await call("/api/setup", { headers: { cookie } })).body).installURL, undefined);
  assert.equal((await call("/api/consent", { method: "POST", headers: { cookie, origin: "https://external.example" } })).status, 403);
  const consent = await call("/api/consent", { method: "POST", headers: { cookie, origin: "http://localhost" } });
  assert.equal(consent.status, 200);
  assert.equal((await call("/auth/callback?state=wrong&code=bad", { headers: { cookie } })).status, 400);
  const callback = "/auth/callback?state=" + savedState + "&code=good";
  assert.equal((await call(callback, { headers: { cookie } })).status, 303);
  assert.deepEqual(accepted, ["good", "test-verifier"]);
  assert.equal((await call(callback, { headers: { cookie } })).status, 400);
  const ready = JSON.parse((await call("/api/setup", { headers: { cookie } })).body);
  assert.equal(ready.installURL, "https://teams.microsoft.com/l/app/app?installAppPackage=true&appTenantId=tenant");
  assert.equal(started, 1);
});
