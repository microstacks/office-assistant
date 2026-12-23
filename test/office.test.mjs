import assert from "node:assert/strict";
import { test } from "node:test";
import { readFile } from "node:fs/promises";
import { gatewayConfig, tools, validateSettings } from "../src/config.mjs";
import { proposedAction, readOffice } from "../src/graph.mjs";
import plugin from "../src/plugin/index.mjs";
import { authorized } from "../src/socket.mjs";
import { deviceChallenge } from "../src/provision.mjs";

const example = JSON.parse(await readFile(new URL("../office.example.json", import.meta.url), "utf8"));

test("only the configured employee in a personal chat can use the Teams socket", () => {
  const settings = validateSettings(example);
  const message = {
    conversation: { conversationType: "personal" },
    channelData: { tenant: { id: settings.tenantId } },
    from: { aadObjectId: settings.ownerObjectId },
  };
  assert.equal(authorized(message, settings), true);
  assert.equal(authorized({ ...message, from: {} }, settings), false);
  assert.equal(authorized({ ...message, channelData: {} }, settings), false);
  assert.equal(authorized({ ...message, conversation: { conversationType: "groupChat" } }, settings), false);
  const config = gatewayConfig();
  assert.equal(config.gateway.bind, "loopback");
  assert.equal(config.gateway.controlUi.enabled, false);
  assert.equal(config.tools.elevated.enabled, false);
  assert.equal(JSON.stringify(config).includes(example.botClientSecret), false);
  assert.throws(() => validateSettings({ ...example, graphClientId: example.botClientId }));
});

test("only Microsoft device-login challenges are forwarded to the setup UI", () => {
  assert.deepEqual(deviceChallenge("To sign in, open https://microsoft.com/devicelogin and enter the code WXYZ-1234 to authenticate."),
    { url: "https://microsoft.com/devicelogin", code: "WXYZ-1234" });
  assert.equal(deviceChallenge("https://microsoft.com.example/devicelogin enter the code WXYZ-1234"), null);
});

test("registered tools match the allowlist and do not execute writes", () => {
  const actual = [];
  plugin.register({ registerTool: tool => actual.push(tool.name) });
  assert.deepEqual(actual, tools);
  assert.ok(actual.every(name => !/^(exec|bash|send|approve|web_fetch)$/.test(name)));
});

test("Graph reads use fixed paths and safe query parameters", async () => {
  const get = async (path, options) => ({ value: [path, options.query] });
  assert.deepEqual(await readOffice("office_mail_search", { query: 'proposal" AND "new', limit: 999 }, get), [
    "/messages", { $top: "25", $select: "id,subject,from,toRecipients,receivedDateTime,bodyPreview,webLink", $search: '"proposal  AND  new"' },
  ]);
  await assert.rejects(readOffice("office_mail_read", { id: ".." }, get));
  await assert.rejects(readOffice("office_calendar", { start: "2026-12-24", end: "2026-12-25" }, get), /explicit offset/);
});

test("approval proposals snapshot exact recipients, text, and UTC times", () => {
  const send = proposedAction("office_prepare_email", { to: ["a@example.com"], subject: "Subject", body: "Draft" });
  assert.equal(send.path, "/sendMail");
  assert.equal(send.body.message.toRecipients[0].emailAddress.address, "a@example.com");
  assert.throws(() => proposedAction("office_prepare_email", { to: ["a@example.com\nb@example.com"], subject: "x", body: "y" }));
  const meeting = proposedAction("office_prepare_meeting", { subject: "Meeting", body: "Review",
    start: "2026-12-24T10:00:00-08:00", end: "2026-12-24T11:00:00-08:00" });
  assert.deepEqual(meeting.body.start, { dateTime: "2026-12-24T18:00:00.000", timeZone: "UTC" });
});
