import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { CryptoProvider, PublicClientApplication } from "@azure/msal-node";
import { data, readSettings, redirectUri, save } from "./config.mjs";

const origin = "https://graph.microsoft.com";
export const scopeNames = [
  "User.Read", "Mail.Read", "Mail.Send", "Calendars.ReadWrite", "Tasks.Read", "Files.Read",
];
const scopes = scopeNames.map(scope => origin + "/" + scope);

async function auth({ persist = true } = {}) {
  const settings = await readSettings();
  const path = join(data, "token-cache.json");
  const app = new PublicClientApplication({
    auth: {
      clientId: settings.graphClientId,
      authority: "https://login.microsoftonline.com/" + settings.tenantId,
    },
    cache: { cachePlugin: {
      async beforeCacheAccess({ tokenCache }) {
        try { tokenCache.deserialize(await readFile(path, "utf8")); }
        catch (err) { if (err.code !== "ENOENT") throw err; }
      },
      async afterCacheAccess({ tokenCache, cacheHasChanged }) {
        if (persist && cacheHasChanged) await save(path, JSON.parse(tokenCache.serialize()));
      },
    } },
  });
  return { app, settings, path };
}

async function request(token, path, { query, body, headers = {}, fetcher = fetch } = {}) {
  const url = new URL("/v1.0/me" + path, origin);
  for (const [k, v] of Object.entries(query ?? {})) url.searchParams.set(k, v);
  const response = await fetcher(url, {
    method: body === undefined ? "GET" : "POST", redirect: "error",
    signal: AbortSignal.timeout(20000),
    headers: {
      Authorization: "Bearer " + token, Accept: "application/json",
      ...(body === undefined ? {} : { "Content-Type": "application/json" }), ...headers,
    },
    ...(body === undefined ? {} : { body: JSON.stringify(body) }),
  });
  if (!response.ok) throw new Error("Microsoft Graph HTTP " + response.status);
  return response.status === 202 || response.status === 204 ? {} : response.json();
}

export async function graphAuthorization(state) {
  const { app } = await auth({ persist: false });
  const { verifier, challenge } = await new CryptoProvider().generatePkceCodes();
  const url = await app.getAuthCodeUrl({
    scopes, redirectUri, state, codeChallenge: challenge, codeChallengeMethod: "S256",
  });
  return { url, verifier };
}

export async function completeGraphAuthorization(code, codeVerifier) {
  const { app, settings, path } = await auth({ persist: false });
  const result = await app.acquireTokenByCode({ scopes, redirectUri, code, codeVerifier });
  if (!result?.accessToken) throw new Error("Microsoft sign-in did not return a token");
  const profile = await request(result.accessToken, "", { query: { $select: "id" } });
  if (profile.id?.toLowerCase() !== settings.ownerObjectId || result.tenantId?.toLowerCase() !== settings.tenantId)
    throw new Error("The Microsoft account does not match the configured Teams owner and tenant");
  await save(path, JSON.parse(app.getTokenCache().serialize()));
}

async function accessToken() {
  const { app, settings } = await auth();
  const accounts = await app.getTokenCache().getAllAccounts();
  const account = accounts.find(a => a.localAccountId?.toLowerCase() === settings.ownerObjectId &&
    a.tenantId?.toLowerCase() === settings.tenantId);
  if (!account) throw new Error("Microsoft 365 is not connected. Ask the local operator to run login.");
  try {
    const result = await app.acquireTokenSilent({ account, scopes });
    if (result?.accessToken) return result.accessToken;
  } catch {}
  throw new Error("Microsoft 365 sign-in expired or was revoked. Run login again on the host.");
}

function text(value, max) {
  if (typeof value !== "string" || !value.trim() || value.length > max) throw new Error("Invalid text input");
  return value.trim();
}

const segment = value => {
  const id = text(value, 1024);
  if (id === "." || id === "..") throw new Error("Invalid resource ID");
  return encodeURIComponent(id);
};

const selectedMail = "id,subject,from,toRecipients,receivedDateTime,bodyPreview,webLink";
const limit = value => String(Number.isInteger(value) && value > 0 ? Math.min(value, 25) : 10);
const clip = (value, size = 1000) => typeof value === "string" ? value.slice(0, size) : value;
const date = value => {
  if (typeof value !== "string" || !/^\d{4}-\d\d-\d\dT\d\d:\d\d(?::\d\d)?(?:Z|[+-]\d\d:\d\d)$/.test(value))
    throw new Error("Use an ISO 8601 date and time with an explicit offset");
  const parsed = new Date(value);
  if (!Number.isFinite(parsed.valueOf())) throw new Error("Invalid date and time");
  return parsed;
};

function range(args) {
  const start = date(args.start);
  const end = date(args.end);
  if (end <= start || end - start > 31 * 86400000) throw new Error("Use a positive time range of up to 31 days");
  return [start.toISOString(), end.toISOString()];
}

export async function readOffice(name, args, get = async (path, options) => request(await accessToken(), path, options)) {
  const $top = limit(args.limit);
  switch (name) {
    case "office_inbox":
      return (await get("/mailFolders/inbox/messages", { query: { $top, $select: selectedMail, $orderby: "receivedDateTime desc" } })).value;
    case "office_mail_search": {
      const search = text(args.query, 180).replace(/["\\\r\n]/g, " ");
      return (await get("/messages", { query: { $top, $select: selectedMail, $search: '"' + search + '"' } })).value;
    }
    case "office_mail_read": {
      const email = await get("/messages/" + segment(args.id), {
        query: { $select: selectedMail + ",body" }, headers: { Prefer: 'outlook.body-content-type="text"' },
      });
      return { ...email, body: clip(email.body?.content, 12000) };
    }
    case "office_calendar": {
      const [startDateTime, endDateTime] = range(args);
      return (await get("/calendarView", { query: { $top, startDateTime, endDateTime, $select: "id,subject,start,end,location,isAllDay,showAs,webLink" } })).value;
    }
    case "office_todos":
      return args.listId
        ? (await get("/todo/lists/" + segment(args.listId) + "/tasks", { query: { $top, $select: "id,title,status,dueDateTime,importance" } })).value
        : (await get("/todo/lists", { query: { $top, $select: "id,displayName" } })).value;
    case "office_files":
      return (await get("/drive/root/children", { query: { $top, $select: "id,name,webUrl,lastModifiedDateTime,file,folder" } })).value;
    default: throw new Error("Unknown Microsoft Graph read");
  }
}

function recipients(values, min) {
  if (!Array.isArray(values) || values.length < min || values.length > 10)
    throw new Error("Supply no more than 10 recipients");
  return [...new Set(values.map(value => {
    const email = text(value, 254);
    if (!/^[^\s<>@,;]+@[^\s<>@,;]+\.[^\s<>@,;]+$/.test(email)) throw new Error("Use plain email addresses");
    return email;
  }))];
}

export function proposedAction(name, args) {
  const subject = text(args.subject, 180);
  const content = text(args.body, 10000);
  const body = { contentType: "text", content };
  if (name === "office_prepare_email") {
    return {
      path: "/sendMail",
      body: { message: { subject, body, toRecipients: recipients(args.to, 1).map(address => ({ emailAddress: { address } })) } },
    };
  }
  if (name === "office_prepare_meeting") {
    const [start, end] = range(args);
    const utc = value => ({ dateTime: value.slice(0, -1), timeZone: "UTC" });
    return {
      path: "/events",
      body: { subject, body, start: utc(start), end: utc(end),
        attendees: recipients(args.to ?? [], 0).map(address => ({ type: "required", emailAddress: { address } })),
      },
    };
  }
  throw new Error("Unknown action");
}

export async function executeApproved(action) {
  if (action.path !== "/sendMail" && action.path !== "/events") throw new Error("Action not allowed");
  return request(await accessToken(), action.path, { body: action.body });
}
