# sharepoint-mcp

A SharePoint On-Premises and SharePoint Online REST API client for Rust — usable as a **library** in your own application or as a **Model Context Protocol (MCP) server** that exposes 275 tools to any AI assistant.

---

## Contents

- [Quickstart — MCP server (stdio)](#quickstart--mcp-server-stdio)
- [Quickstart — Docker + LiteLLM](#quickstart--docker--litellm)
- [Authentication](#authentication)
- [Environment variables](#environment-variables)
- [Read-only mode](#read-only-mode)
- [Production and security notes](#production-and-security-notes)
- [Tool index](#tool-index)
- [Microsoft SharePoint REST documentation alignment](#microsoft-sharepoint-rest-documentation-alignment)
- [Python client parity status](#python-client-parity-status)
- [Library usage](#library-usage)
- [Building from source](#building-from-source)
- [Troubleshooting](#troubleshooting)

---

## Quickstart — MCP server (stdio)

The stdio transport is the default and works with Claude Desktop, Cursor, and any MCP host that launches processes.

**1. Build the binary:**

```bash
cargo build --release
```

**2. Set environment variables:**

```bash
export SHAREPOINT_URL=http://sharepoint.company.com/sites/mysite
export SHAREPOINT_USERNAME=DOMAIN\\myuser
export SHAREPOINT_PASSWORD=mypassword
```

**3. Configure your MCP host.** For Claude Desktop, add to `claude_desktop_config.json`:

```json
{
  "mcpServers": {
    "sharepoint": {
      "command": "/path/to/sharepoint-mcp",
      "env": {
        "SHAREPOINT_URL": "http://sharepoint.company.com/sites/mysite",
        "SHAREPOINT_USERNAME": "DOMAIN\\myuser",
        "SHAREPOINT_PASSWORD": "mypassword"
      }
    }
  }
}
```

---

## Quickstart — Docker + LiteLLM

For HTTP/SSE transport with LiteLLM:

```bash
cp .env.example .env     # fill in your SharePoint credentials
docker compose up -d
```

The MCP server listens on `http://localhost:8080/mcp`. LiteLLM proxy listens on `http://localhost:4000`.

To build the Docker image with HTTP transport enabled:

```bash
docker build -t sharepoint-mcp .
docker run -p 8080:8080 \
  -e SHAREPOINT_URL=http://sharepoint.company.com/sites/mysite \
  -e SHAREPOINT_USERNAME=DOMAIN\\myuser \
  -e SHAREPOINT_PASSWORD=mypassword \
  sharepoint-mcp
```

---

## Authentication

Set exactly one of the following auth methods. If none are set the server operates anonymously (useful for sites with anonymous access or for testing).

| Method | Variables required |
|--------|--------------------|
| Basic (NTLM/form) | `SHAREPOINT_USERNAME`, `SHAREPOINT_PASSWORD` |
| Bearer token | `SHAREPOINT_TOKEN` |
| Cookie | `SHAREPOINT_COOKIE` (full cookie header value, e.g. `FedAuth=abc123`) |
| Azure AD (client credentials) | `SHAREPOINT_TENANT_ID`, `SHAREPOINT_CLIENT_ID`, `SHAREPOINT_CLIENT_SECRET` |
| Certificate (Azure AD) | `SHAREPOINT_TENANT_ID`, `SHAREPOINT_CLIENT_ID`, `SHAREPOINT_CERTIFICATE_PEM` (or `SHAREPOINT_CERTIFICATE_PATH`), `SHAREPOINT_CERTIFICATE_THUMBPRINT` |
| Anonymous | _(none)_ |

Priority order when multiple are set: Bearer → Cookie → Basic → Azure AD.

**Azure AD setup:** Register an app in Entra ID, grant it `Sites.Selected` (or broader) SharePoint application permission, and obtain admin consent. Set the three required variables and optionally override `SHAREPOINT_AUTHORITY` for national clouds (GCC High/DoD: `https://login.microsoftonline.us`, China: `https://login.chinacloudapi.cn`). Tokens are fetched automatically and cached until 60 seconds before expiry.

**Custom provider (library only):** Pass `AuthMode::Custom(Arc::new(my_provider))` when constructing `Config` directly. Implement the `TokenProvider` trait to integrate MSAL, device-code flow, certificate auth, interactive browser auth, or any other mechanism. Your implementation handles caching and refresh. See `src/device_code.rs` for a built-in device-code flow helper.

---

## Environment variables

| Variable | Required | Default | Description |
|----------|----------|---------|-------------|
| `SHAREPOINT_URL` | **yes** | — | Base URL of the target SharePoint site, e.g. `http://sp.company.com/sites/mysite`. Trailing slash is stripped automatically. |
| `SHAREPOINT_USERNAME` | no | — | Windows/AD username for Basic auth. |
| `SHAREPOINT_PASSWORD` | no | — | Password for Basic auth. |
| `SHAREPOINT_TOKEN` | no | — | Bearer token (takes priority over all other methods). |
| `SHAREPOINT_COOKIE` | no | — | Raw cookie header value (takes priority over Basic and Azure AD). |
| `SHAREPOINT_TENANT_ID` | no | — | Azure AD tenant ID (GUID or primary domain). Triggers Azure AD auth when set. |
| `SHAREPOINT_CLIENT_ID` | no | — | Azure AD app registration client ID. Required when `SHAREPOINT_TENANT_ID` is set. |
| `SHAREPOINT_CLIENT_SECRET` | no | — | Azure AD client secret. Required when `SHAREPOINT_TENANT_ID` is set. |
| `SHAREPOINT_AUTHORITY` | no | `https://login.microsoftonline.com` | Azure AD authority base URL. Override for national clouds. |
| `SHAREPOINT_SCOPE` | no | `{scheme}://{host}/.default` | OAuth2 scope. Override if your SharePoint URL doesn't match the registered app's audience. |
| `SHAREPOINT_TLS_INSECURE` | no | `false` | Set to `true` or `1` to accept self-signed TLS certificates (common on-premises). |
| `SHAREPOINT_TIMEOUT_SECS` | no | `30` | HTTP request timeout in seconds. |
| `SHAREPOINT_READ_ONLY` | no | `false` | See [Read-only mode](#read-only-mode). |
| `SHAREPOINT_MAX_RETRIES` | no | `3` | Retry attempts on 429/502/503/504 and network errors. Set to `0` to disable. |
| `SHAREPOINT_MAX_CONCURRENT` | no | `0` (unlimited) | Maximum simultaneous in-flight HTTP requests. Set to e.g. `4` to protect on-premises farms under bulk workloads. |
| `SHAREPOINT_AUDIT_LOG` | no | `false` | Set to `true` or `1` to log every write operation at INFO level with method, URL, and auth principal. |
| `SHAREPOINT_MAX_CONNECTIONS` | no | `0` (reqwest default) | Maximum idle connections per host in the connection pool. Set to e.g. `10` to cap pool size on constrained hosts. |
| `SHAREPOINT_KEEP_ALIVE_SECS` | no | `90` | TCP keep-alive interval in seconds. Set to `0` to disable keep-alive entirely. |
| `MCP_TRANSPORT` | no | `stdio` | Transport mode: `stdio` or `http`. |
| `MCP_HOST` | no | `0.0.0.0` | Bind host for HTTP transport. |
| `MCP_PORT` | no | `8080` | Bind port for HTTP transport. |
| `RUST_LOG` | no | `warn` | Log level filter, e.g. `sharepoint_mcp=debug,warn`. |

---

## Read-only mode

Set `SHAREPOINT_READ_ONLY=true` (or `=1`) to block all create, update, and delete operations. No HTTP write call is ever made — the tool returns a clear error immediately. This is useful when you want the model to be able to read and search SharePoint content without risk of accidental modification.

```bash
export SHAREPOINT_READ_ONLY=true
```

To re-enable writes: `unset SHAREPOINT_READ_ONLY` or `export SHAREPOINT_READ_ONLY=false`.

The server's own capability description updates dynamically when read-only mode is active, so the model is informed at connection time.

Blocked operations (140 tools): all create/update/delete/recycle/share/admin operations on webs, lists, fields, items, attachments, files, folders, groups, users, permissions, content types, views, taxonomy terms, navigation, alerts, event receivers, hub sites, features, pages, recycle bin, webhooks, custom actions, workflows, audit settings, records management, tenant admin operations, batch write ops, Power Automate flow triggers, and `sp_raw_post`.

---

## Production and security notes

### Concurrency and throttling

SharePoint on-premises farms can be sensitive to burst request rates. If you see `503` responses during bulk operations, set `SHAREPOINT_MAX_CONCURRENT=4` (or similar) to limit simultaneous in-flight requests. The client already retries `429`/`503` with exponential back-off and honours the `Retry-After` header — the concurrency cap adds a proactive guard before throttling starts.

### Audit logging

Set `SHAREPOINT_AUDIT_LOG=true` to emit an INFO-level log line for every write operation. The log entry includes the HTTP method, full URL, and auth principal identity (username for Basic auth, client ID for Azure AD, or a mode label for other methods). Use this in compliance-sensitive environments to maintain an audit trail of what was written and by whom.

```bash
export SHAREPOINT_AUDIT_LOG=true
export RUST_LOG=sharepoint_mcp=info
```

### Credentials and secrets

- Never commit credentials to source control. Use environment variables or a secrets manager.
- The `SHAREPOINT_TLS_INSECURE=true` flag disables certificate verification. Use it only on internal on-premises networks with self-signed certificates, not on internet-facing deployments.
- Azure AD client secrets should be rotated on a schedule. If a secret expires the client will return a clear error on the next token fetch.
- Bearer tokens passed via `SHAREPOINT_TOKEN` are static and never refreshed. Rotate them before they expire and restart the server.
- The `sp_raw_post` tool can call any SharePoint REST endpoint. In production, consider using `SHAREPOINT_READ_ONLY=true` to prevent any writes, or document the use of `sp_raw_post` in your audit trail.

### Read-only mode for agent safety

For agents that should only read and search SharePoint without any risk of modification, set `SHAREPOINT_READ_ONLY=true`. All 140 write tools are blocked at the MCP layer — no HTTP write call is ever made, including write operations inside `sp_execute_batch`. The server updates its own capability description to inform the connecting model that it is operating in read-only mode.

### Migration from v2.x to v3.x

Tool names are unchanged — all `sp_*` tool names from v2.x are present in v3.x. New tools have been added across v2.2–v3.2. See [TOOLS.md](TOOLS.md) for the current 275-tool index.

### Migration from v1.x to v2.x

See [TOOLS.md — Migration Guide](TOOLS.md#migration-guide-v1x--v2x) for the full list of changes. The short summary:

- `SpError` has a new `OData` variant — update exhaustive `match` arms.
- `Config` struct has two new fields — add `max_concurrent: 0, audit_log: false` to any direct struct literals.
- All tool names are unchanged. The v2.x tool names are stable and carried forward into v3.x.

---

## Tool index

The MCP server exposes 275 `sp_*` tools. See [TOOLS.md](TOOLS.md) for the complete index including SharePoint version compatibility and read-only status per tool. Tool names are stable across the v2.x–v3.x series.

The surface is intentionally grouped around SharePoint workflows rather than every raw REST type.

| Area | Examples |
|------|----------|
| Webs and site metadata | `sp_get_web`, `sp_get_webs`, `sp_create_web`, `sp_update_web`, `sp_get_site_properties`, `sp_get_regional_settings` |
| Lists, fields, content types, and views | `sp_get_lists`, `sp_create_list`, `sp_get_list_fields`, `sp_create_field_from_xml`, `sp_get_list_content_types`, `sp_add_list_ct_field_link`, `sp_get_list_views` |
| List items and attachments | `sp_get_items`, `sp_get_all_items`, `sp_get_items_by_caml`, `sp_render_list_data`, `sp_get_item_versions`, `sp_restore_item_version`, `sp_add_item_attachment`, `sp_get_item_attachment_content` |
| ETag-safe and compatibility writes | `sp_update_item_safe` (ETag-checked), `sp_delete_item_safe` (ETag-checked), `sp_update_item_merge` (MERGE override for SP 2010/2013) |
| Files and folders | `sp_get_file`, `sp_get_file_content`, `sp_upload_file`, `sp_upload_file_chunked`, `sp_start_upload_session`, `sp_get_folder_files_recursive`, `sp_publish_file`, `sp_approve_file`, `sp_recycle_file`, `sp_update_file_content`, `sp_download_file_to_path`, `sp_download_folder_to_directory` |
| ResourcePath APIs (special filenames) | `sp_get_file_by_resource_path`, `sp_get_folder_by_resource_path` — for names containing `%` or `#` |
| Users, groups, and profiles | `sp_get_current_user`, `sp_get_site_users`, `sp_ensure_user`, `sp_get_site_groups`, `sp_search_principals`, `sp_get_my_profile`, `sp_get_user_profile` |
| Permissions and sharing | `sp_get_role_definitions`, `sp_create_role_definition`, `sp_get_user_effective_permissions`, `sp_break_item_inheritance`, `sp_create_sharing_link`, `sp_share_object`, `sp_unshare_object` |
| Search and discovery | `sp_search`, `sp_search_post`, `sp_search_people`, `sp_suggest`, `sp_get_query_suggestions`, normalized search results |
| Managed metadata (full term store CRUD) | `sp_get_term_store_groups`, `sp_get_term_sets`, `sp_get_terms`, `sp_create_term`, `sp_delete_term`, `sp_update_term_set`, `sp_create_term_group`, `sp_search_terms`, `sp_get_child_terms` |
| Change tracking and sync | `sp_get_web_changes`, `sp_get_list_changes`, `sp_get_list_items_since_token`, `sp_get_list_subscriptions`, `sp_add_list_subscription`, `sp_get_alerts`, `sp_add_event_receiver` |
| Modern pages, wiki, and document sets | `sp_get_page`, `sp_update_page`, `sp_get_page_canvas_content`, `sp_update_page_canvas_content`, `sp_promote_page_as_news`, `sp_create_wiki_page`, `sp_create_document_set` |
| Tenant administration (SPO) | `sp_create_modern_site`, `sp_list_deleted_sites`, `sp_restore_deleted_site`, `sp_get_tenant_properties`, `sp_list_tenant_apps`, `sp_deploy_tenant_app`, `sp_get_cdn_origins`, `sp_get_external_users` |
| Classic workflows | `sp_get_workflow_templates`, `sp_get_list_workflow_associations`, `sp_start_list_item_workflow`, `sp_terminate_workflow_instance` |
| Custom actions | `sp_get_web_custom_actions`, `sp_add_web_custom_action`, `sp_get_site_custom_actions` |
| Analytics and compliance | `sp_get_site_usage`, `sp_get_audit_settings`, `sp_set_audit_settings`, `sp_declare_item_as_record`, `sp_get_item_record_status` |
| Batch operations | `sp_execute_batch` — multiple ops in one HTTP round-trip (SP 2016+/Online; write ops blocked in read-only mode) |
| Model-assistive tools | `sp_resolve_target`, `sp_get_document_card`, `sp_extract_text`, `sp_get_permission_summary`, `sp_preview_update`, `sp_get_stale_content` |
| Site operations | `sp_get_recycle_bin`, `sp_restore_recycle_bin_items`, `sp_get_web_features`, `sp_activate_site_feature`, `sp_get_site_pages`, `sp_create_site_page`, `sp_get_hub_sites`, `sp_apply_site_design` |
| Navigation and branding | `sp_get_top_nav_nodes`, `sp_add_quick_launch_node`, `sp_update_nav_node`, `sp_apply_web_theme`, `sp_set_site_logo` |
| Raw/debug escape hatches | `sp_get_digest`, `sp_raw_get`, `sp_raw_post` |

The raw tools accept paths relative to `/_api` and are useful for endpoints that are not yet wrapped. In read-only mode, `sp_raw_post` and all write operations are blocked.

---

## Microsoft SharePoint REST Documentation Alignment

The primary Microsoft comparison point is the SharePoint REST service documentation: https://learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins/get-to-know-the-sharepoint-rest-service

This project follows the same REST model: requests target `/_api/site`, `/_api/web`, and related object-model paths; reads use OData query options; writes use SharePoint form digests; and wrapped operations map to the same web, list, item, file, folder, search, permission, and change-tracking resources described by Microsoft.

| Microsoft REST area | Current status |
|---------------------|----------------|
| REST entry points | Strong: site and web entry points are wrapped, and raw `/_api` GET/POST tools are available for endpoints not yet modeled. |
| HTTP CRUD model | Strong for common workflows: create, read, update, delete, recycle, publish, approve, and sharing operations are wrapped and guarded by read-only mode. |
| Form digest writes | Strong: write helpers fetch and cache `/_api/contextinfo` form digests automatically. |
| Lists and list items | Strong: list CRUD, item CRUD, OData filtering/selection/expansion/sorting, CAML queries, item versions, attachments, and RenderListDataAsStream are covered. |
| Files and folders | Strong for standard paths: folder/file metadata, upload, download, checkout/checkin, copy/move, versions, publish/approve, recycle, recursive listing, and chunked upload are covered. |
| Permissions | Strong: role definitions, role assignments, inheritance break/reset, item/list/web permissions, and sharing helpers are covered. |
| Search REST | Strong: GET search, POST search, people search, suggestions, refiners, selected properties, source IDs, and normalized rows are covered. |
| OData query operations | Strong: `$select`, `$filter`, `$expand`, `$orderby`, `$top`, `$skip`, `$skiptoken` (opaque continuation token), and auto-pagination via `__next` links are all supported. |
| Synchronization | Good: `SP.ChangeQuery`-based web/list changes (`sp_get_web_changes`, `sp_get_list_changes`) and Microsoft’s `GetListItemChangesSinceToken` endpoint (`sp_get_list_items_since_token`) are both wrapped. |
| Batch requests | Good: `/_api/$batch` is implemented. GET ops are top-level parts; write ops use a ChangeSet envelope per spec. SP 2016+/Online. |
| ETag and update semantics | Good: unconditional overwrite writes (`IF-MATCH: *`) are the default for agent-friendly workflows; ETag-checked variants (`sp_update_item_safe`, `sp_delete_item_safe`) and MERGE/DELETE HTTP method overrides for on-prem compat (`sp_update_item_merge`, `delete_override`) are also available. |
| ResourcePath special-character support | Good: `sp_get_file_by_resource_path` and `sp_get_folder_by_resource_path` use `GetByServerRelativePath(decodedUrl=’...’)` for file names containing `%` or `#`. Standard URL-encoded wrappers remain for common cases. |
| File and attachment update endpoints | Good: `sp_update_file_content` updates file bytes via `$value` PUT; `sp_get_item_attachment_content` downloads attachment bytes. Attachment `$value` update is deferred. |
| Add-in-specific cross-domain APIs | Out of scope: `SP.AppContextSite`, `SP.RequestExecutor`, add-in manifests, and browser-hosted add-in packaging are not goals for this Rust client/MCP server. |

Practical takeaway: for normal SharePoint automation this crate covers Microsoft’s documented REST workflows closely. The remaining gaps are some advanced auth flows (native NTLM, interactive browser) and obscure Online-only administration domains. These are tracked in the roadmap.

---

## Python client parity status

The reference comparison target is `Office365-REST-Python-Client 2.6.2`, limited to SharePoint functionality. This crate is close for common SharePoint automation, but it is not trying to mirror every generated Microsoft 365 model. See [PARITY.md](PARITY.md) for the full domain-by-domain comparison including coverage levels, SP version notes, and deferred gaps.

| Parity area | Status |
|-------------|--------|
| Daily SharePoint operations | Strong: lists, items, files, folders, search, permissions, sharing, users, groups, views, content types, recycle bin, and change tracking are covered. |
| Agent/MCP workflows | Strong: tools are schema-described, read-only guarded, and include guided responses for common result sets. |
| Rust SDK ergonomics | Good: typed models, a fluent list query builder, auto-pagination, parallel GET helper, and no-MCP library builds are available. |
| SharePoint Online administration | Strong: hub sites, site designs, modern pages, tenant admin (site creation/deletion/restore, app catalog, CDN, external users, tenant settings, storage/governance reports). |
| Managed metadata/taxonomy | Strong: full v2.1 term store CRUD — groups, sets, terms, create/delete/update terms, child terms, term search, taxonomy field creation. |
| Auth parity | Good: Basic, Bearer, Cookie, Azure AD client credentials, custom `TokenProvider` (certificate, device-code, interactive — implement the trait), and anonymous are supported. Native NTLM and interactive browser remain deferred. |
| Classic workflows | Good: workflow templates, list associations, per-item and web instances, start workflow, terminate instance (SP 2013+). |
| Power Automate | `sp_trigger_flow` — trigger a flow via its HTTP request trigger URL. Cloud-only; self-authenticating SAS token URL; no SharePoint on-prem equivalent. |
| Custom actions | Good: web- and site-scoped custom action CRUD (ScriptLink, ribbon, ECB, SPFx app customizers). |
| Analytics and compliance | Good: site usage stats, audit log configuration, in-place records management. |
| Full Python SDK breadth | Partial: Secure Store, marketplace, app principal management, and Content Center/Syntex are intentionally out of scope. |

---

## Library usage

The crate exposes a `sharepoint_mcp` library that can be used in your own Rust application **without pulling in any MCP dependencies**. The MCP server layer (rmcp, schemars, anyhow, tracing-subscriber) is gated behind the `mcp` feature, which is enabled by default but can be disabled.

### Add to Cargo.toml

```toml
# Full library + MCP server (default)
sharepoint-mcp = { version = "3.2", git = "..." }

# Library only — no MCP overhead
sharepoint-mcp = { version = "3.1", git = "...", default-features = false }
```

### Basic example

```rust
use sharepoint_mcp::{Config, AuthMode, SharePointClient};

#[tokio::main]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let config = Config {
        site_url: "http://sharepoint.company.com/sites/mysite".into(),
        auth: AuthMode::Basic {
            username: "DOMAIN\\myuser".into(),
            password: "mypassword".into(),
        },
        tls_accept_invalid: false,
        timeout_secs: 30,
        read_only: false,
        max_retries: 3,
        max_concurrent: 0,
        audit_log: false,
        max_connections: 0,
        keep_alive_secs: 90,
    };

    let client = SharePointClient::new(config)?;

    // Read from environment instead
    // let client = SharePointClient::new(Config::from_env()?)?;

    // List all document libraries
    let lists = client.get_lists().await?;
    for list in &lists {
        println!("{}", list["Title"].as_str().unwrap_or(""));
    }

    // Query items with OData filtering
    use sharepoint_mcp::client::items::ItemQuery;
    let items = client.get_items("Tasks", ItemQuery {
        filter: Some("Status eq 'Active'"),
        select: Some("ID,Title,Status,DueDate"),
        orderby: Some("DueDate asc"),
        top: Some(50),
        skip: None,
        expand: None,
        skiptoken: None,
    }).await?;

    // Or use the fluent builder (auto-paging variant)
    let all_items = client
        .list_query("Tasks")
        .filter("Status eq 'Active'")
        .select("ID,Title,Status,DueDate")
        .execute_all()
        .await?;

    // Upload a file
    let data = std::fs::read("report.pdf")?;
    client.upload_file(
        "/sites/mysite/Shared Documents",
        "report.pdf",
        bytes::Bytes::from(data),
        true,
    ).await?;

    // Full-text search
    use sharepoint_mcp::client::search::SearchQuery;
    let results = client.search(SearchQuery {
        querytext: "ContentType:Document AND Title:budget*",
        select_properties: Some("Title,Path,LastModifiedTime"),
        row_limit: Some(10),
        start_row: None,
        source_id: None,
        sort_list: None,
        refiners: None,
        refinement_filters: None,
    }).await?;

    Ok(())
}
```

### Available public API

| Type / function | Description |
|-----------------|-------------|
| `Config` | Connection settings (site URL, auth, TLS, timeout, read-only flag) |
| `Config::from_env()` | Build config from environment variables |
| `AuthMode` | Enum: `None`, `Basic`, `Bearer`, `Cookie`, `AzureAd`, `Custom` |
| `TokenProvider` | Trait for custom async token providers |
| `SharePointClient::new(config)` | Build the HTTP client |
| `client.get_lists()` | All lists |
| `client.get_list(title)` / `get_list_by_id(guid)` | List metadata |
| `client.get_items(title, ItemQuery)` | OData item query (single page) |
| `client.get_all_items(title, ItemQuery)` | Auto-paged OData query — follows `__next` links |
| `client.list_query(title)` | Fluent builder: `.filter().select().top().execute()` / `.execute_all()` |
| `client.get_items_by_caml(title, CamlQuery)` | CAML list item query |
| `client.get_item(title, id)` | Single item |
| `client.create_item(title, fields)` | Create item (auto-fills `__metadata.type`) |
| `client.update_item(title, id, fields)` | Update item (unconditional overwrite) |
| `client.update_item_etag(title, id, etag, fields)` | ETag-checked update (412 on conflict) |
| `client.update_item_merge(title, id, fields)` | MERGE override for SP 2010/2013 compat |
| `client.delete_item(title, id)` | Delete item (unconditional) |
| `client.delete_item_etag(title, id, etag)` | ETag-checked delete (412 on conflict) |
| `client.get_file(url)` / `get_file_content(url)` | File metadata / base64 content |
| `client.get_file_by_resource_path(decoded_url)` | File metadata for names with `%` / `#` |
| `client.update_file_binary(url, bytes)` | Replace file bytes via `$value` PUT |
| `client.get_item_attachment_content(title, id, name)` | Download attachment bytes |
| `client.upload_file(folder, name, bytes, overwrite)` | Upload file |
| `client.upload_file_chunked(folder, name, bytes, overwrite, chunk_size)` | Chunked large-file upload |
| `client.parallel_get(paths)` | Concurrent GETs via `tokio::spawn` |
| `client.get_list_items_since_token(title, token, limit)` | `GetListItemChangesSinceToken` incremental sync |
| `client.search(SearchQuery)` | KQL search |
| `client.search_post(SearchQuery)` | POST-based KQL search for large queries |
| `client.search_people(query, row_limit)` | People search |
| `client.get_term_store_groups()` | Managed metadata term groups |
| `SpError` / `SpResult<T>` | Error type and result alias |
| `SpWeb`, `SpList`, `SpListItem`, `SpFile`, `SpUser`, `SpGroup` | Typed model structs for `serde_json::from_value` |

For the complete surface area see the client submodules: alerts, changes, events, features, files, hub sites, items, lists, navigation, pages, permissions, profiles, recycle bin, search, sharing, sites, taxonomy, users, and views.

---

## Building from source

```bash
# Default build (includes MCP server)
cargo build --release

# With HTTP/SSE transport (for Docker/LiteLLM)
cargo build --release --features http

# Library only (no MCP binary)
cargo build --lib --no-default-features

# Run tests
cargo test
```

**Requirements:** Rust 1.75+, OpenSSL dev headers (or use `rustls` — already configured in the default build).

---

## Docker image

Pre-built images are published to the GitHub Container Registry on every push to `main`:

```bash
docker pull ghcr.io/<owner>/sharepoint-mcp:latest
docker pull ghcr.io/<owner>/sharepoint-mcp:v3.1.0
```

Replace `<owner>` with the GitHub organisation or user that owns the repository.

---

## Versioning policy

This project follows [Semantic Versioning](https://semver.org).

| Change | Version bump |
| ------ | ------------ |
| New tool added, new env var, new optional config field | **MINOR** |
| Tool renamed or removed, field removed from `Config`, `SpError` variant removed | **MAJOR** |
| Bug fix, doc update, performance improvement, internal refactor | **PATCH** |
| New `[lib]` public type or method added | **MINOR** |
| Existing public type or method signature changed | **MAJOR** |

The MCP tool names (e.g. `sp_get_items`) and the `Config` struct fields are considered the public API for semver purposes. Internal client helpers (`unwrap_d`, `unwrap_results`, `request_digest`) are public for library consumers but may change in minor releases.

---

## Troubleshooting

**`SHAREPOINT_URL environment variable is required`**
The server did not find `SHAREPOINT_URL` at startup. Set it in your shell or MCP host config.

**`HTTP error 403`**
The request digest was rejected. The client automatically invalidates its digest cache on 403 and will re-fetch on the next write. If it persists, check that your credentials have write access to the target list/file.

**`HTTP error 401`**
Authentication failed. Verify `SHAREPOINT_USERNAME`/`SHAREPOINT_PASSWORD` (or your token/cookie) and that the account has access to the site.

**TLS errors on on-premises SharePoint**
Set `SHAREPOINT_TLS_INSECURE=true` to accept self-signed certificates. Do not use this in production with public sites.

**Digest cache / stale token**
The digest is cached for 25 minutes and automatically refreshed. If you see repeated `403` errors on write operations, set `RUST_LOG=sharepoint_mcp=debug` to trace digest fetch/invalidation.

**MCP host shows no tools**
Confirm the binary path is correct and that `SHAREPOINT_URL` is set — the server exits at startup if the URL is missing.
