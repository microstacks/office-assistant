const $ = id => document.getElementById(id);
const labels = {
  initial: "Not connected",
  entra: "Sign in to your Microsoft organization",
  register: "Creating your local Microsoft 365 connection",
  teams: "Sign in to Microsoft Teams",
  bot: "Creating your personal Teams assistant",
  consent: "Ready to connect Microsoft 365",
  ready: "Microsoft 365 connected",
  failed: "Setup needs attention",
};

function showError(message) {
  $("error").hidden = !message;
  $("error").textContent = message ?? "";
}

async function http(path, method = "GET") {
  const response = await fetch(path, { method });
  const data = await response.json();
  if (!response.ok) throw new Error(data.error);
  return data;
}

async function refresh() {
  try {
    const state = await http("/api/setup");
    $("state").textContent = labels[state.phase] ?? "Connecting";
    $("provision").hidden = state.phase !== "initial" && state.phase !== "failed";
    $("consent").hidden = !state.configured;
    $("consent").textContent = state.connectedGraph ? "Reconnect Microsoft 365" : "Connect Microsoft 365";
    $("challenge").hidden = !state.challenge;
    $("code").textContent = state.challenge?.code ?? "";
    $("socket").hidden = !state.configured;
    $("connected").textContent = state.connected ? "Connected" : "Disconnected";
    $("seen").textContent = state.lastConnected ? new Date(state.lastConnected).toLocaleString() : "Never";
    $("install").hidden = !state.installURL;
    if (state.installURL) $("install").href = state.installURL;
    showError(state.error);
  } catch (err) { showError(err.message); }
}

$("provision").onclick = async () => {
  $("provision").disabled = true;
  try { await http("/api/provision", "POST"); await refresh(); }
  catch (err) { showError(err.message); }
  finally { $("provision").disabled = false; }
};
$("consent").onclick = async () => {
  $("consent").disabled = true;
  try { location.assign((await http("/api/consent", "POST")).url); }
  catch (err) { showError(err.message); $("consent").disabled = false; }
};
await refresh();
setInterval(refresh, 1500);
