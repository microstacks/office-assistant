# Office Assistant

A one-employee Microsoft Teams assistant. The setup page, OpenClaw, Ollama,
Microsoft 365 tokens, and conversation state all run on the laptop.

```text
Teams mobile/desktop -> Microsoft Teams <-> outbound socket from the laptop
                                              |-> OpenClaw -> local Ollama
                                              \-> delegated Microsoft Graph
```

## Deploy

Use a single-node Microstacks runtime on the laptop. The browser login
callback is bound to `http://localhost`, so deploy to loopback, not
`0.0.0.0` or a `.local` name. Free local HTTP port 80 first. The published
preview currently supports Linux ARM64, including Microstacks Sandbox on
Apple Silicon.

```sh
stack deploy github.com/microstacks/office-assistant 127.0.0.1
```

For a local checkout, deploy the same pinned image with:

```sh
stack deploy --stack "$PWD" office-assistant 127.0.0.1
```

## Connect Microsoft 365 and Teams

1. On the laptop, open [Office Assistant](http://localhost/) and select
   **Set up with Microsoft**. Complete the Microsoft sign-in prompts shown
   by the setup page. Azure CLI and Teams Developer CLI handle registration
   behind the scenes; no IDs, secrets, Azure resource, or shell commands
   need to be entered by hand. Use the same work account for both prompts.
2. Select **Connect Microsoft 365** to consent to mailbox, calendar, To Do, and
   OneDrive access. Office Assistant uses authorization code with PKCE and a
   localhost callback. No Graph client secret. The sign-in must match the
   employee whose Entra Object ID was captured in setup.
3. Select **Add to Teams**, then install the app for yourself. Open its
   personal chat on desktop or in Teams mobile signed into the same work
   account. Send `status`, then ask for a summary of your latest emails.

This uses [Microsoft Teams Socket Mode](https://learn.microsoft.com/en-us/microsoftteams/platform/agents-in-teams/agent-connectivity),
currently in preview for new bots and unavailable for Teams Store publication.
Organization policy must permit user app registration, access to Microsoft's
provisioning tools, consent to delegated Graph permissions, and personal
installation of the custom Teams app. Some tenants require admin consent.
The app will not work around these restrictions.

The first startup downloads Qwen3 8B to the model volume. Monitor
`stack ps -r` and the model vector logs while it downloads. The setup page
does not wait for inference and will show when the Teams socket is connected.
Teams mobile can be on cellular. The laptop must be awake and online for
messages to be delivered. No public endpoint, inbound Teams port, or third-party
relay is used. `status` shows the last time the socket connected, not a native
Teams presence badge.

## Data and approvals

The agent reads Outlook email, calendar events, To Do lists/tasks, and OneDrive
root metadata. It only prepares emails and calendar invites; it cannot send
or invite people itself. Approval is still local, not a Teams card:

```sh
docker run --rm -it -v office-assistant-state:/home/node/.openclaw \
  --entrypoint node microstacks/office-assistant@sha256:8109f18b180a56dfa2dbd2aaba507272b39e40d7a84c5081f5f7ca1c7f6a21f9 \
  /opt/office/admin.mjs review APPROVAL_ID
```

Use `reject` instead of `review` to decline. Keep the named state volume and
its backups private. It holds bot credentials, delegated OAuth tokens, and
conversation history. Microsoft CLI provisioning sign-in caches are removed
after setup. Shell, generic HTTP, and arbitrary Microsoft Graph write tools
are not available to the agent.

## Verify

Use Node.js 24, matching the container runtime.

```sh
npm ci --ignore-scripts
npm test
```

The tests exercise the owner allowlist, device prompt extraction, local origin
policy, one-use PKCE callback, delegated reads, and write approval. For a live
test, use a permitted Microsoft 365 test tenant and a phone on cellular.
