# sharepoint-mcp

A SharePoint On-Premises REST API client for Rust — usable as a **library** in your own application or as a **Model Context Protocol (MCP) server** that exposes 85 tools to any AI assistant.

---

## Contents

- [Quickstart — MCP server (stdio)](#quickstart--mcp-server-stdio)
- [Quickstart — Docker + LiteLLM](#quickstart--docker--litellm)
- [Authentication](#authentication)
- [Environment variables](#environment-variables)
- [Read-only mode](#read-only-mode)
- [Tool index](#tool-index)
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
| Anonymous | _(none)_ |

Priority order when multiple are set: Bearer → Cookie → Basic → Azure AD.

**Azure AD setup:** Register an app in Entra ID, grant it `Sites.Selected` (or broader) SharePoint application permission, and obtain admin consent. Set the three required variables and optionally override `SHAREPOINT_AUTHORITY` for national clouds (GCC High/DoD: `https://login.microsoftonline.us`, China: `https://login.chinacloudapi.cn`). Tokens are fetched automatically and cached until 60 seconds before expiry.

**Custom provider (library only):** Pass `AuthMode::Custom(Arc::new(my_provider))` when constructing `Config` directly. Implement the `TokenProvider` trait to integrate MSAL, device-code flow, certificate auth, or any other mechanism. Your implementation handles caching and refresh.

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

Blocked operations (38 tools): all create/update/delete on webs, lists, fields, items, attachments, files, folders, groups, users, permissions, content types, views, and `sp_raw_post`.

---

## Tool index

### Web / Site (8)

| Tool | Description |
|------|-------------|
| `sp_get_web` | Get metadata for the configured web (title, URL, description) |
| `sp_get_webs` | List all sub-webs (sub-sites) |
| `sp_create_web` | Create a new sub-site |
| `sp_update_web` | Update web title or description |
| `sp_delete_web` | Delete the web and all its content |
| `sp_get_site_properties` | Site collection properties (owner, storage quota, audit) |
| `sp_get_regional_settings` | Locale, time zone, and calendar settings |
| `sp_get_navigation` | Top-bar and quick-launch navigation links |

### Lists (11)

| Tool | Description |
|------|-------------|
| `sp_get_lists` | All lists and document libraries |
| `sp_get_list` | List details by title |
| `sp_get_list_by_id` | List details by GUID |
| `sp_create_list` | Create a list (template IDs: 100=Generic, 101=DocLib, 107=Tasks) |
| `sp_update_list` | Update list properties |
| `sp_delete_list` | Delete a list permanently |
| `sp_get_list_fields` | All fields (columns) on a list |
| `sp_get_list_field` | Single field by display or internal name |
| `sp_add_list_field` | Add a new field (column) |
| `sp_update_list_field` | Update field properties |
| `sp_delete_list_field` | Delete a field |

### Items (8)

| Tool | Description |
|------|-------------|
| `sp_get_items` | Query items with OData `$filter`, `$select`, `$orderby`, pagination |
| `sp_get_item` | Single item by integer ID |
| `sp_create_item` | Create an item (auto-detects `__metadata.type` from list) |
| `sp_update_item` | Update item fields by ID |
| `sp_delete_item` | Delete an item by ID |
| `sp_get_item_attachments` | List attachments on an item |
| `sp_add_item_attachment` | Add an attachment (base64 content) |
| `sp_delete_item_attachment` | Delete an attachment by file name |

### Files (13)

| Tool | Description |
|------|-------------|
| `sp_get_file` | File metadata by server-relative URL |
| `sp_get_file_content` | Download file as base64 by server-relative URL |
| `sp_download_file_by_url` | Download file as base64 by absolute URL (e.g. `Path` from search) |
| `sp_upload_file` | Upload file (base64 content) to a folder |
| `sp_delete_file` | Delete a file |
| `sp_move_file` | Move or rename a file |
| `sp_copy_file` | Copy a file to a new location |
| `sp_check_out_file` | Check out a file for exclusive editing |
| `sp_check_in_file` | Check in a file (0=Minor, 1=Major, 2=Overwrite) |
| `sp_undo_checkout` | Discard checkout and revert changes |
| `sp_get_file_versions` | Version history for a file |
| `sp_restore_file_version` | Restore a file to a prior version by ID |
| `sp_delete_file_version` | Delete a specific file version |

### Folders (5)

| Tool | Description |
|------|-------------|
| `sp_get_folder` | Folder metadata by server-relative URL |
| `sp_get_folder_files` | Files directly inside a folder |
| `sp_get_folder_subfolders` | Sub-folders directly inside a folder |
| `sp_create_folder` | Create a folder |
| `sp_delete_folder` | Delete a folder and all its contents |

### Users & Groups (13)

| Tool | Description |
|------|-------------|
| `sp_get_current_user` | Currently authenticated user |
| `sp_get_site_users` | All users with site access |
| `sp_get_user_by_id` | User by integer ID |
| `sp_get_user_by_login` | User by login name (e.g. `DOMAIN\user`) |
| `sp_ensure_user` | Ensure a user exists in the site, adding them if needed |
| `sp_get_site_groups` | All SharePoint groups |
| `sp_get_group_by_id` | Group by integer ID |
| `sp_get_group_by_name` | Group by display name |
| `sp_get_group_members` | Members of a group |
| `sp_add_user_to_group` | Add a user to a group |
| `sp_remove_user_from_group` | Remove a user from a group |
| `sp_create_group` | Create a new group |
| `sp_delete_group` | Delete a group by ID |

### Search (3)

| Tool | Description |
|------|-------------|
| `sp_search` | KQL full-text search with managed property selection, sorting, and refiners |
| `sp_search_people` | Search the user profile store by name, email, or department |
| `sp_suggest` | Query suggestions for autocomplete |

### Permissions (10)

| Tool | Description |
|------|-------------|
| `sp_get_role_definitions` | All permission levels (Full Control, Contribute, Read, …) |
| `sp_get_role_assignments` | Role assignments on the current web |
| `sp_break_web_inheritance` | Break permission inheritance on the web |
| `sp_reset_web_inheritance` | Restore inherited permissions on the web |
| `sp_add_web_permission` | Grant a permission level to a user/group on the web |
| `sp_remove_web_permission` | Revoke a permission from the web |
| `sp_get_list_permissions` | Role assignments on a list |
| `sp_break_list_inheritance` | Break permission inheritance on a list |
| `sp_add_list_permission` | Grant a permission level to a user/group on a list |
| `sp_remove_list_permission` | Revoke a permission from a list |

### Content Types (4)

| Tool | Description |
|------|-------------|
| `sp_get_content_types` | All content types in the web |
| `sp_get_content_type` | Single content type by ID (e.g. `0x0101`) |
| `sp_create_content_type` | Create a new content type |
| `sp_delete_content_type` | Delete a content type by ID |

### Views (7)

| Tool | Description |
|------|-------------|
| `sp_get_list_views` | All views on a list |
| `sp_get_view` | Single view by title |
| `sp_get_default_view` | Default view of a list |
| `sp_create_view` | Create a new list view |
| `sp_update_view` | Update view properties |
| `sp_delete_view` | Delete a view |
| `sp_get_view_fields` | Fields (columns) included in a view |

### Raw / Debug (3)

| Tool | Description |
|------|-------------|
| `sp_get_digest` | Fetch the current form digest (useful for connectivity debugging) |
| `sp_raw_get` | Raw GET to any `/_api/…` path |
| `sp_raw_post` | Raw POST to any `/_api/…` path with a JSON body |

---

## Library usage

The crate exposes a `sharepoint_mcp` library that can be used in your own Rust application **without pulling in any MCP dependencies**. The MCP server layer (rmcp, schemars, anyhow, tracing-subscriber) is gated behind the `mcp` feature, which is enabled by default but can be disabled.

### Add to Cargo.toml

```toml
# Full library + MCP server (default)
sharepoint-mcp = { version = "0.6", git = "..." }

# Library only — no MCP overhead
sharepoint-mcp = { version = "0.6", git = "...", default-features = false }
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
    }).await?;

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
| `client.get_items(title, ItemQuery)` | OData item query |
| `client.get_item(title, id)` | Single item |
| `client.create_item(title, fields)` | Create item (auto-fills `__metadata.type`) |
| `client.update_item(title, id, fields)` | Update item |
| `client.delete_item(title, id)` | Delete item |
| `client.get_file(url)` / `get_file_content(url)` | File metadata / base64 content |
| `client.upload_file(folder, name, bytes, overwrite)` | Upload file |
| `client.search(SearchQuery)` | KQL search |
| `client.search_people(query, row_limit)` | People search |
| `SpError` / `SpResult<T>` | Error type and result alias |

For the complete surface area see the `client/` submodules: `files`, `items`, `lists`, `permissions`, `search`, `sites`, `users`, `views`.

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
docker pull ghcr.io/<owner>/sharepoint-mcp:v1.2.0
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
