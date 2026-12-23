# Office Assistant

A single-employee Microsoft Teams assistant with private Microsoft 365 access
and local inference. No Open WebUI or additional automation service is needed.

```text
Teams -> Azure Bot -> HTTPS tunnel / reverse proxy
  -> Caddy router (POST /api/messages only)
    -> OpenClaw (one allowed employee, Microsoft 365 tools)
      -> /model (Ollama + Qwen3 8B)
      -> Microsoft Graph (delegated as the employee)
```

## Register the Microsoft apps

1. Follow [OpenClaw's Teams setup](https://docs.openclaw.ai/channels/msteams/setup)
   to register a **single-tenant** Teams bot. Enable its Microsoft Teams
   channel and install its Teams app with **personal** scope. Set its Azure Bot
   messaging endpoint to `https://YOUR-HOST/api/messages`. Record the bot
   application ID, secret **value**, tenant ID, and the employee's Entra
   **Object ID**. The bot registration does not need mailbox permissions.
2. In the same Entra tenant, register a **separate single-tenant public client**
   for Microsoft Graph. Enable **Allow public client flows** in Authentication.
   Add these **delegated** Graph permissions: `User.Read`, `Mail.Read`,
   `Mail.Send`, `Calendars.ReadWrite`, `Tasks.Read`, and `Files.Read`.
   No Graph client secret or application permissions are used. The tenant may
   require admin consent or disallow device code sign-in. Follow that policy.
3. Create an `office.local.json` using the fields in `office.example.json`.
   Keep it private (`chmod 600 office.local.json`); it is ignored by Git and
   excluded from the build context. Match the owner Object ID to the account
   that will sign in to Graph and chat with the bot.

## Build and deploy

This preview uses a local image. Run Docker against the **same node and Docker
daemon** that Stack uses; a separate Docker Desktop context cannot share the
image or volumes with a Sandbox or a remote Swarm. Use a single-node deployment.

From the repository root:

```sh
docker build -t office-assistant:dev .

docker run --rm -i -v office-assistant-state:/home/node/.openclaw \
  --entrypoint node office-assistant:dev /opt/office/admin.mjs setup < office.local.json

docker run --rm -it -v office-assistant-state:/home/node/.openclaw \
  --entrypoint node office-assistant:dev /opt/office/admin.mjs login

stack deploy --stack "$PWD" office-assistant office-assistant.microstacks.local
```

Complete device sign-in from the terminal with the configured employee account,
not a shared admin. The first boot downloads Qwen3 8B; subsequent boots reuse
the model volume. Watch `stack logs office-assistant.microstacks.local/model/1`
for download progress. After setup, use the `login` command again to renew a
revoked or expired Graph session. The named state volume contains OAuth
credentials and conversation history: restrict Docker access and protect backups.

Terminate public HTTPS at an existing trusted tunnel or reverse proxy. Forward
only `POST /api/messages` to
`http://office-assistant.microstacks.local/api/messages`, preserving the
Authorization header. Do not expose OpenClaw's Gateway or Ollama directly.
OpenClaw verifies the incoming Teams bot activity. A GET to the public path
should return 404; the live check is a DM from the allowlisted Teams user.

## Try it in Teams

- “Summarize my latest inbox messages and link to the originals.”
- “Find email about the Qualcomm proposal.”
- “What’s on my calendar tomorrow in Pacific time, and what To Do lists do I have?”
- “Draft a reply and queue it for review.”

The assistant can read Outlook, calendar events, To Do lists/tasks, and OneDrive
root metadata. It can propose email sends and calendar events; neither is made
until the local operator approves the exact immutable request. To review, use:

```sh
docker run --rm -it -v office-assistant-state:/home/node/.openclaw \
  --entrypoint node office-assistant:dev /opt/office/admin.mjs review APPROVAL_ID
```

Replace `review` with `reject` to discard it. Requests expire after an hour.
In-chat approval cards, cross-mailbox availability, OneDrive content searching,
and automated briefings are not configured in this preview. There are no
agent tools for shell, arbitrary HTTP, Graph writes, or changing configuration.

## Tests

```sh
npm ci --ignore-scripts
npm test
stack ls -r office-assistant  # run from the repository's parent
```
