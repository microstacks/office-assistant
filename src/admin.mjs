import { stdin, stdout } from "node:process";
import { createInterface } from "node:readline/promises";
import { writeSettings } from "./config.mjs";
import { login, executeApproved } from "./graph.mjs";
import { readPending, decide } from "./outbox.mjs";

try {
  const [, , command, id] = process.argv;
  if (command === "setup") {
    let input = "";
    for await (const chunk of stdin.setEncoding("utf8")) {
      input += chunk;
      if (input.length > 32768) throw new Error("Setup input is too large");
    }
    await writeSettings(JSON.parse(input));
    console.log("Teams configuration stored in the private volume");
  } else if (command === "login") {
    if (!stdin.isTTY) throw new Error("Run Microsoft sign-in from an interactive local terminal");
    await login(console.log);
    console.log("Microsoft 365 connected for the configured employee");
  } else if (command === "review" || command === "reject") {
    if (!stdin.isTTY) throw new Error("Review requires an interactive local terminal");
    const expected = await readPending(id);
    console.log(JSON.stringify(JSON.parse(expected), null, 2).replace(/[\u007f-\u009f\u202a-\u202e\u2066-\u2069]/g,
      char => "\\u" + char.charCodeAt(0).toString(16).padStart(4, "0")));
    const choice = command === "review" ? "APPROVE" : "REJECT";
    const readline = createInterface({ input: stdin, output: stdout });
    let answer;
    try { answer = await readline.question("Type " + choice + " " + id + " to continue: "); }
    finally { readline.close(); }
    if (answer !== choice + " " + id) throw new Error("Not confirmed; no write was sent");
    await decide(id, expected, command === "review", executeApproved);
    console.log(command === "review" ? "Microsoft Graph accepted the request" : "Request rejected");
  } else {
    throw new Error("Usage: admin.mjs setup | login | review ID | reject ID");
  }
} catch (err) {
  console.error(err instanceof SyntaxError ? "Invalid JSON input" : err.message);
  process.exitCode = 1;
}
