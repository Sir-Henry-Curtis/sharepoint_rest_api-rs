# Local Testing Guide — sharepoint-mcp with llm-manager

This guide walks through running the full local stack:
`llm-manager` (LiteLLM proxy → Ollama) + `sharepoint-mcp` (HTTP/SSE transport), so you can verify
the MCP server behaves correctly against a local model before deploying to the cloud.

---

## Architecture

```
┌──────────────────────────────────────────────────────────┐
│  Your machine                                            │
│                                                          │
│   ┌────────────────┐        ┌──────────────────────┐    │
│   │  sharepoint-mcp│        │  LiteLLM proxy       │    │
│   │  HTTP/SSE      │◄───────│  localhost:4000/v1   │    │
│   │  :8080/mcp     │  tool  │  (llm-manager)       │    │
│   └────────────────┘  calls └──────────┬───────────┘    │
│                                        │ model calls     │
│                                        ▼                 │
│                              ┌─────────────────┐        │
│                              │  Ollama          │        │
│                              │  localhost:11434 │        │
│                              └─────────────────┘        │
└──────────────────────────────────────────────────────────┘
```

**How it works:**
1. A client (curl, Open WebUI, a test script) sends a chat request to LiteLLM.
2. LiteLLM routes it to an Ollama model.
3. If the model emits tool-call messages, LiteLLM calls the configured MCP server (`sharepoint-mcp`).
4. `sharepoint-mcp` executes the SharePoint REST operation and returns results.
5. LiteLLM feeds the tool result back to the model to complete the response.

**What this tests before cloud deployment:**
- MCP protocol handshake and tool schema delivery.
- Tool invocation, parameter parsing, and response formatting.
- Authentication flow against your actual SharePoint instance.
- Read-only mode guard behavior.
- Model reasoning quality with your chosen Ollama model.

---

## Prerequisites

| Requirement | Check |
|-------------|-------|
| `llm-manager` set up and models pulled | `llm-manager status` shows running, or `ollama list` shows your models |
| Ollama running with at least one model | `curl http://localhost:11434/api/tags` returns model list |
| `cargo` (Rust toolchain) | `cargo --version` |
| A SharePoint instance to test against | On-prem or SharePoint Online URL, credentials ready |
| `curl` or `jq` for smoke testing | `which curl` |

If llm-manager has not been set up yet:

```bash
llm-manager setup          # downloads uv, installs litellm[proxy] in a venv
llm-manager config init    # writes default config.toml with 4 model entries
```

Pull whichever Ollama model you want to test with (tool-calling models work best):

```bash
ollama pull qwen3-coder:30b   # as configured in llm-manager's default config
# or a smaller model for faster iteration:
ollama pull phi4-mini
```

---

## Step 1 — Build sharepoint-mcp with HTTP transport

The default build enables only the stdio transport. The HTTP/SSE transport (required for LiteLLM integration) is behind the `http` feature flag:

```bash
cd /path/to/office365_rest_api-rs

cargo build --release --features http
```

The binary lands at `target/release/sharepoint-mcp`. The `http` feature adds axum and tower but is otherwise the same binary — the transport is selected at runtime via the `MCP_TRANSPORT` environment variable.

---

## Step 2 — Configure your SharePoint credentials

Copy the example env file and fill in your values:

```bash
cp .env.example .env
```

Edit `.env`:

```bash
# Required
SHAREPOINT_URL=http://your-sharepoint.company.com/sites/yoursite

# Pick one auth method:
SHAREPOINT_USERNAME=DOMAIN\yourusername
SHAREPOINT_PASSWORD=yourpassword

# Safety — start read-only while you test, enable writes once confirmed working
SHAREPOINT_READ_ONLY=true

# TLS — set true if your on-prem SP uses a self-signed certificate
SHAREPOINT_TLS_INSECURE=false

# Transport — must be http for LiteLLM integration
MCP_TRANSPORT=http
MCP_HOST=127.0.0.1
MCP_PORT=8080
```

For SharePoint Online with Azure AD:

```bash
SHAREPOINT_TENANT_ID=your-tenant-guid
SHAREPOINT_CLIENT_ID=your-app-client-id
SHAREPOINT_CLIENT_SECRET=your-client-secret
```

For certificate auth:

```bash
SHAREPOINT_TENANT_ID=your-tenant-guid
SHAREPOINT_CLIENT_ID=your-app-client-id
SHAREPOINT_CERTIFICATE_PEM="-----BEGIN PRIVATE KEY-----\n..."
SHAREPOINT_CERTIFICATE_THUMBPRINT=base64url-sha1-of-der-cert
```

---

## Step 3 — Start sharepoint-mcp

```bash
cd /path/to/office365_rest_api-rs

# Load env and start the server
set -a && source .env && set +a
./target/release/sharepoint-mcp
```

You should see something like:

```
2026-05-26T... INFO sharepoint_mcp: MCP HTTP server listening on 127.0.0.1:8080
```

Verify it is responding:

```bash
curl -s http://localhost:8080/health
# → {"status":"ok"}
```

The MCP endpoint is at `http://localhost:8080/mcp`. Leave this terminal running.

---

## Step 4 — Start LiteLLM via llm-manager

In a new terminal:

```bash
llm-manager start
```

This generates `~/.local/share/llm-manager/litellm_config.yaml` and launches LiteLLM on `localhost:4000`. The generated YAML looks like:

```yaml
model_list:
  - model_name: qwen3-coder
    litellm_params:
      model: ollama/qwen3-coder:30b
      api_base: http://localhost:11434
  # ... other models ...
general_settings:
  master_key: sk-local
```

Verify:

```bash
curl -s http://localhost:4000/health
# → {"status":"healthy","litellm_version":"..."}

curl -s http://localhost:4000/v1/models \
  -H "Authorization: Bearer sk-local" | jq '.data[].id'
# → "qwen3-coder", "devstral", ...
```

---

## Step 5 — Register sharepoint-mcp with llm-manager

Add the MCP server to llm-manager's persistent config:

```bash
llm-manager config add-mcp-server \
  --name sharepoint \
  --url http://localhost:8080/mcp
```

For a stdio-based server the syntax is:

```bash
llm-manager config add-mcp-server \
  --name my-server \
  --command /usr/local/bin/my-mcp-server \
  --args "--root /home/user"
```

The entry is stored in `~/.local/share/llm-manager/config.toml` and is included automatically in every `litellm_config.yaml` regeneration — no manual YAML editing needed. Restart LiteLLM to pick up the change:

```bash
llm-manager restart
```

Verify MCP registration:

```bash
curl -s http://localhost:4000/mcp \
  -H "Authorization: Bearer sk-local" | jq '.tools | length'
# → 275  (all sharepoint-mcp tools registered)
```

To see the full config that was generated:

```bash
llm-manager config show-litellm
```

To list or remove registered MCP servers:

```bash
llm-manager config list-mcp
llm-manager config remove-mcp-server --name sharepoint   # if needed
```

You can also manage MCP servers from the llm-manager GUI — a collapsing "MCP Servers" panel lists all configured servers and provides an add-form with HTTP and stdio transport options.

---

## Step 6 — Run a smoke test

### Basic tool list check

```bash
curl -s http://localhost:4000/mcp \
  -H "Authorization: Bearer sk-local" | jq '[.tools[].name] | sort | .[:5]'
# → ["sp_add_event_receiver", "sp_add_item_attachment", ...]
```

### Ask the model to use a SharePoint tool

Send a chat completion that requires a SharePoint lookup. Replace `qwen3-coder` with whatever model you have pulled:

```bash
curl -s http://localhost:4000/v1/chat/completions \
  -H "Authorization: Bearer sk-local" \
  -H "Content-Type: application/json" \
  -d '{
    "model": "qwen3-coder",
    "messages": [
      {"role": "user", "content": "List the document libraries on the SharePoint site."}
    ],
    "tools": "mcp::sharepoint"
  }' | jq '.choices[0].message.content'
```

If the model emits a tool call for `sp_get_lists`, LiteLLM will forward it to `sharepoint-mcp` and inject the result into the next model turn. A successful run returns a list of libraries with their titles.

### Test read-only guard

With `SHAREPOINT_READ_ONLY=true` in your `.env`, ask the model to create something:

```bash
curl -s http://localhost:4000/v1/chat/completions \
  -H "Authorization: Bearer sk-local" \
  -H "Content-Type: application/json" \
  -d '{
    "model": "qwen3-coder",
    "messages": [
      {"role": "user", "content": "Create a new list called TestList."}
    ],
    "tools": "mcp::sharepoint"
  }' | jq '.choices[0].message.content'
# → Model should report that write operations are blocked.
```

---

## Step 7 — Check logs

### sharepoint-mcp logs

```bash
# Set RUST_LOG in your .env to see request-level detail:
RUST_LOG=sharepoint_mcp=debug

# Logs go to stderr — redirect to a file for easy inspection:
./target/release/sharepoint-mcp 2>sharepoint-mcp.log &
tail -f sharepoint-mcp.log
```

Useful log entries to look for:

| Entry | What it means |
|-------|---------------|
| `MCP HTTP server listening on` | Server started successfully |
| `tool_call sp_get_lists` | A tool was invoked by the model |
| `digest cache miss` | First write op; form digest being fetched |
| `retry attempt` | 429/503 throttling — check SharePoint load |
| `guard_write: read-only mode` | Write attempted in read-only mode |

### LiteLLM logs

LiteLLM logs go to stdout when started directly. Watch for:

- `MCP server registered: sharepoint` — confirms the server was picked up from config.
- `tool_call → sharepoint::sp_get_lists` — tool routing.
- `mcp server error` — sharepoint-mcp returned an error.

---

## Pre-deployment Checklist

Before promoting to the cloud environment:

### Protocol correctness
- [ ] Tools list is returned correctly (275 tools).
- [ ] At least one read tool (`sp_get_web`) succeeds end to end.
- [ ] `SHAREPOINT_READ_ONLY=true` blocks write tools with a clear error message.
- [ ] A batch request (`sp_execute_batch`) with a mix of GET and write ops is blocked in read-only mode.

### Authentication
- [ ] Credentials in `.env` work — no AADSTS errors or 401 responses in logs.
- [ ] If using Azure AD: token is cached and refreshed (check that a second request does not re-fetch the token immediately).
- [ ] If using on-prem Basic auth: form digest is fetched and cached; 403 triggers a refresh.

### Resilience
- [ ] `SHAREPOINT_MAX_RETRIES` is set appropriately (default 3).
- [ ] `SHAREPOINT_TIMEOUT_SECS` matches your SharePoint's typical response time (default 30).
- [ ] If your SharePoint farm is under load, try `SHAREPOINT_MAX_CONCURRENT=4` and confirm no burst 503s.

### TLS
- [ ] If `SHAREPOINT_TLS_INSECURE=true` was needed locally, confirm the cloud SharePoint has a valid certificate and the flag can be removed.

### Connection pool
- [ ] If running on a resource-constrained host, set `SHAREPOINT_MAX_CONNECTIONS` to cap idle connections.
- [ ] `SHAREPOINT_KEEP_ALIVE_SECS=90` is the default; adjust if your SharePoint or network firewall terminates idle connections sooner.

### Cloud-specific considerations

| Topic | What to verify |
|-------|---------------|
| Network routing | The cloud host can reach `SHAREPOINT_URL` — test with `curl -I $SHAREPOINT_URL/_api/web` from the deployment environment. |
| Secret management | Move credentials from `.env` to your secret store (Vault, AWS SSM, Azure Key Vault, etc.). Never bake credentials into a container image. |
| MCP host config | Update the cloud LiteLLM config's `mcp_servers.url` to point to the container's internal address, not `localhost`. If running Docker Compose, use the service name (e.g. `http://sharepoint-mcp:8080/mcp`). |
| Read-only | Decide whether cloud deployments should default to `SHAREPOINT_READ_ONLY=true` and require explicit opt-in for writes. |
| Audit logging | Set `SHAREPOINT_AUDIT_LOG=true` in production so write operations are traceable. |

---

## Quick Restart Script

After the initial setup, a typical dev loop looks like:

```bash
#!/usr/bin/env bash
# local-stack.sh — start both services with a single command
# Prerequisites: llm-manager already has sharepoint registered:
#   llm-manager config add-mcp-server --name sharepoint --url http://localhost:8080/mcp

set -e

REPO="$(cd "$(dirname "$0")" && pwd)"

# Stop any existing instances
pkill -f sharepoint-mcp || true
llm-manager stop || true
sleep 1

# Start sharepoint-mcp
echo "Starting sharepoint-mcp..."
(set -a && source "$REPO/.env" && set +a && "$REPO/target/release/sharepoint-mcp" 2>"$REPO/sharepoint-mcp.log") &
sleep 2

# Start LiteLLM (MCP server config is included automatically from config.toml)
echo "Starting LiteLLM..."
llm-manager start

echo ""
echo "Stack started:"
echo "  sharepoint-mcp : http://localhost:8080/mcp"
echo "  LiteLLM        : http://localhost:4000/v1  (key: sk-local)"
echo ""
echo "Logs: tail -f $REPO/sharepoint-mcp.log"
```

Save it, `chmod +x local-stack.sh`, and run `./local-stack.sh` from the repo root.

---

## Troubleshooting

**`curl http://localhost:8080/health` returns connection refused**

sharepoint-mcp did not start. Check:
- The binary was built with `--features http`.
- `MCP_TRANSPORT=http` is set in the environment.
- No other process is on port 8080 (`ss -tlnp | grep 8080`).

**LiteLLM does not list SharePoint tools**

- Confirm sharepoint-mcp was registered: `llm-manager config list-mcp` should show the `sharepoint` entry.
- If not registered, run `llm-manager config add-mcp-server --name sharepoint --url http://localhost:8080/mcp` then `llm-manager restart`.
- Verify `mcp_servers.sharepoint.url` matches the port sharepoint-mcp is actually on: `llm-manager config show-litellm | grep -A2 mcp_servers`.
- LiteLLM may need a moment to connect — wait 5 seconds after startup and retry.

**401 / AADSTS errors from SharePoint**

- Azure AD: verify tenant ID, client ID, and secret are correct. Check that the app registration has `Sites.Selected` or `Sites.ReadWrite.All` SharePoint application permission with admin consent granted.
- On-prem Basic: verify username format (`DOMAIN\username` or `username@domain`).

**Model produces no tool calls**

Not all Ollama models support structured tool calling. `qwen3-coder:30b` and `devstral:24b` have reliable tool-call support. `phi4-mini` and `deepseek-r1` have variable support — try a more explicit prompt like "Use the sp_get_lists tool to list all SharePoint lists."

**`guard_write` blocks expected read operations**

Verify `SHAREPOINT_READ_ONLY` is `false` or unset for write testing. The guard only blocks the 140 write-category tools; all read tools remain available in read-only mode.
