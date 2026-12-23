import { randomUUID } from "node:crypto";
import { mkdir, readFile, rename, unlink, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { data } from "./config.mjs";

const pending = join(data, "pending");
const claimed = join(data, "claimed");
const checkID = id => {
  if (typeof id !== "string" || !/^[\da-f-]{36}$/.test(id)) throw new Error("Invalid approval ID");
  return id + ".json";
};

export async function enqueue(action) {
  const id = randomUUID();
  const expires = Date.now() + 3600000;
  await mkdir(pending, { mode: 0o700, recursive: true });
  await writeFile(join(pending, checkID(id)), JSON.stringify({ expires, action }), { flag: "wx", mode: 0o600 });
  return { id, expires: new Date(expires).toISOString(), status: "pending_local_approval" };
}

export function readPending(id) {
  return readFile(join(pending, checkID(id)), "utf8");
}

export async function decide(id, expected, approve, submit) {
  const file = checkID(id);
  await mkdir(claimed, { mode: 0o700, recursive: true });
  const path = join(claimed, file);
  const { expires, action } = JSON.parse(expected);
  if (!Number.isFinite(expires) || Date.now() >= expires) throw new Error("Approval expired");
  // Claim first so a second operator cannot send the same request.
  await rename(join(pending, file), path);
  if (await readFile(path, "utf8") !== expected) throw new Error("Approval contents changed");
  if (approve) await submit(action);
  await unlink(path);
}
