import { readOffice, proposedAction } from "../graph.mjs";
import { enqueue } from "../outbox.mjs";

const string = { type: "string" };
const limit = { type: "integer", minimum: 1, maximum: 25 };
const time = { type: "string", description: "ISO 8601 timestamp with time zone offset" };
const to = { type: "array", items: string, maxItems: 10 };
const definitions = [
  ["office_inbox", "List recent Outlook Inbox messages and previews.", { limit }, []],
  ["office_mail_search", "Search your Outlook messages and return subject, sender, time, link and preview.", { query: string, limit }, ["query"]],
  ["office_mail_read", "Read one Outlook message as plain text from a previously returned ID.", { id: string }, ["id"]],
  ["office_calendar", "List calendar occurrences and busy times in a date range.", { start: time, end: time, limit }, ["start", "end"]],
  ["office_todos", "List Microsoft To Do lists, or read tasks given a list ID.", { listId: string, limit }, []],
  ["office_files", "List OneDrive root items and links without downloading file contents.", { limit }, []],
  ["office_prepare_email", "Queue an email for local review. This does not send mail.", { to, subject: string, body: string }, ["to", "subject", "body"]],
  ["office_prepare_meeting", "Queue a calendar event for local review. This does not send invitations.", { to, subject: string, body: string, start: time, end: time }, ["subject", "body", "start", "end"]],
];

export default {
  id: "office-graph",
  name: "Office Microsoft 365",
  register(api) {
    for (const [name, description, properties, required] of definitions) {
      api.registerTool({
        name, label: name, description,
        parameters: { type: "object", additionalProperties: false, properties, required },
        async execute(_callId, args) {
          const proposal = name.startsWith("office_prepare_");
          let output;
          try {
            output = proposal ? await enqueue(proposedAction(name, args)) : await readOffice(name, args);
          } catch (err) {
            output = { error: err.message };
          }
          return { content: [{ type: "text", text: JSON.stringify(output) }] };
        },
      });
    }
  },
};
