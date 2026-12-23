import assert from "node:assert/strict";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { after, test } from "node:test";

const home = await mkdtemp(join(tmpdir(), "office-outbox-"));
process.env.HOME = home;
const { enqueue, readPending, decide } = await import("../src/outbox.mjs");
after(() => rm(home, { recursive: true, force: true }));

test("a dispatcher can claim the approved request only once", async () => {
  const action = { path: "/sendMail", body: { subject: "Review me" } };
  const { id } = await enqueue(action);
  const expected = await readPending(id);
  const sent = [];
  const submit = async message => sent.push(message);
  const results = await Promise.allSettled([
    decide(id, expected, true, submit), decide(id, expected, true, submit),
  ]);
  assert.equal(results.filter(result => result.status === "fulfilled").length, 1);
  assert.deepEqual(sent, [action]);
  await assert.rejects(readPending(id), { code: "ENOENT" });
});

test("a rejected or changed proposal never sends a request", async () => {
  const submit = async () => assert.fail("an unapproved write reached Graph");
  const first = await enqueue({ path: "/events", body: { subject: "Reject me" } });
  await decide(first.id, await readPending(first.id), false, submit);
  const second = await enqueue({ path: "/events", body: { subject: "Original" } });
  const preview = (await readPending(second.id)).replace("Original", "Replacement");
  await assert.rejects(decide(second.id, preview, true, submit), /contents changed/);
  assert.throws(() => readPending("../settings.json"), /Invalid approval ID/);
});
