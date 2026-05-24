# Roadmap — sharepoint-mcp

## Current State (v1.8.0)

173 MCP tools covering the full SharePoint On-Premises REST API: lists, items, files, folders, users, groups, permissions, sharing, change tracking, alerts, event receivers, search (GET+POST, normalized), managed metadata (v2.1), user profiles, navigation, recycle bin, features, modern pages, hub sites, site designs, views, content types, and webs. Multi-transport (stdio + HTTP/SSE), 6 auth modes (Basic, Bearer, Cookie, Azure AD client credentials, custom `TokenProvider`, anonymous), Docker/LiteLLM integration, read-only mode, AI-guided responses, 67 passing tests, GitHub Actions CI.

The crate is a **dual-purpose library + binary**. The `sharepoint_mcp` library exposes the full HTTP client — including typed model structs, a fluent `ListQueryBuilder`, auto-paging `get_all_items`, and parallel `parallel_get` — with no MCP overhead when the `mcp` feature is disabled (`default-features = false`).

**Completed milestones:** M1–M14 (v0.2.0–v1.8.0). **Next:** M15 — Reliability, Observability, and Production Parity (v1.9.0).

---

## Read-Only Mode ✅ (v0.2.0)

Set `SHAREPOINT_READ_ONLY=true` (or `=1`) to block all create, update, and delete operations at the MCP layer — no HTTP call is ever made. The calling model receives a clear error explaining how to re-enable writes. Server instructions also update dynamically to inform the model that it is operating in read-only mode.

To disable: unset `SHAREPOINT_READ_ONLY` or set it to `false`.

Guarded operations (38 tools): web/list/field/item/attachment create-update-delete, file upload/move/copy/delete/checkout/checkin/version ops, folder create/delete, group/user write ops, all permission mutations, content-type create/delete, view create/update/delete, raw POST.

---

## Milestone 1 — Code Hygiene ✅ (v0.2.0)

**Goal:** Clean compile with zero warnings. Every public method is either used or exposed as a tool.

| Task | File | Status |
|------|------|--------|
| Remove `SpError::Config` unused variant | `src/error.rs` | done |
| Expose `get_list_by_id` as `sp_get_list_by_id` tool | `src/server.rs` | done |
| Expose `get_raw_url` via `sp_download_file_by_url` tool | `src/client/mod.rs`, `src/server.rs` | done |
| Use `invalidate_digest` on 403 in `check_status_json` | `src/client/mod.rs` | done |
| Bump version to `0.2.0` | `Cargo.toml` | done |

---

## Milestone 3 — AI-Guided Responses ✅ (v0.3.0)

Tool responses that return collections now include two appended sections:

- **`## Next Steps`** — tells the model exactly which tool to call next and with which field from the results (e.g. call `sp_download_file_by_url` with the `Path` from a search result).
- **`## Summary Directive`** — instructs the model to present a human-readable summary to the user including titles, types, dates, and full paths, plus an offer to read or open any specific item.

Tools updated: `sp_search`, `sp_search_people`, `sp_get_folder_files`, `sp_get_folder_subfolders`, `sp_get_items`, `sp_get_item_attachments`, `sp_get_file_versions`, `sp_get_lists`.

---

## Milestone 2 — Test Suite ✅ (v0.3.0)

**Goal:** Meaningful coverage on all critical paths.

| Layer | What to Test | Approach |
|-------|-------------|----------|
| Unit: auth | Basic, bearer, cookie, anonymous auth construction | Mock reqwest |
| Unit: client | `unwrap_d`, `unwrap_results`, digest caching/refresh | Pure Rust, no network |
| Unit: error handling | All `SpError` variants, `try_sp!` macro | Pure Rust |
| Unit: config | Env var parsing, missing/invalid configs | `std::env` |
| Integration: tools | All 83 tools against a mock HTTP server | `wiremock` crate |
| Integration: transport | stdio and HTTP/SSE mode startup | Process-level |
| Integration: AI guidance | Tool responses contain `## Next Steps` and `## Summary` sections | Assert on response text |

**Dev dependencies to add:**
- `wiremock` — HTTP mock server
- `tokio-test` — async test utilities
- `assert_json_diff` — structured JSON comparison

---

## Library Restructuring ✅ (v0.4.0)

The crate now exposes `[lib]` (`sharepoint_mcp`) alongside the `[[bin]]`. The MCP server layer (rmcp, schemars, anyhow, tracing-subscriber) is gated behind the `mcp` feature (on by default). Downstream crates that only need the HTTP client add:

```toml
sharepoint-mcp = { version = "0.4", default-features = false }
```

Then use `SharePointClient`, `Config`, `AuthMode`, and `SpError`/`SpResult` directly without pulling in any MCP dependencies.

---

## Milestone 3 — AI-Guided Responses ✅ (v0.4.0)

**Goal:** Tool responses guide the calling model to take useful next steps and always surface a clear summary to the user. All changes are in `src/server.rs`.

### Tool Chaining Hints

Append a `## Next Steps` section to tool responses that return file/item references:

| Tool | Hint |
|------|------|
| `sp_search`, `sp_search_people` | Use `sp_download_file_by_url` with the `Path` field; use `sp_get_user` with `AccountName` |
| `sp_get_folder_files` | Use `sp_get_file_content` with `ServerRelativeUrl` to read a file |
| `sp_get_folder_subfolders` | Use `sp_get_folder_files` to drill into a subfolder |
| `sp_get_list_items` | Use `sp_list_item_attachments` + `sp_get_file_content` for attachments |
| `sp_get_file_versions` | Use `sp_restore_file_version` with the `ID` field to roll back |

### Summary Directive

Append a `## Summary Directive` section instructing the model to present results to the user. Example for search:

```
## Summary Directive
Present the user with:
1. How many results were found and what was searched for
2. A brief description of each result (title, type, last modified)
3. The full path/URL of each file so the user can navigate to it directly
4. Offer to read the content of any specific result
```

Applied to all collection-returning tools: searches, folder listings, item queries, user/group lists.

---

## Milestone 4 — Resilience & Production Readiness ✅ (v0.5.0)

**Goal:** Safe to deploy without babysitting.

| Feature | Priority | Status |
|---------|----------|--------|
| Retry with exponential backoff on 503/429/network errors | HIGH | ✅ `send_with_retry` in `client/mod.rs`; `SHAREPOINT_MAX_RETRIES` (default 3); honours `Retry-After` header |
| Health check endpoint (HTTP mode) | HIGH | ✅ `GET /health` → `200 OK` in HTTP transport |
| Per-request timeout override | MEDIUM | ✅ `.timeout()` applied per-request (overrides client default); configured via `SHAREPOINT_TIMEOUT_SECS` |
| Structured request/response logging with correlation IDs | MEDIUM | ✅ Monotonic request IDs logged at DEBUG with method, status, attempt, and error via `tracing` |

---

## Milestone 5 — Documentation ✅ (v0.6.0)

**Goal:** A new user can go from zero to working in under 30 minutes.

| Document | Status |
|----------|--------|
| `README.md` | ✅ Quickstart, auth, tool index (85 tools), library usage, troubleshooting |
| `CHANGELOG.md` | ✅ All releases from v0.1.0 forward |
| `examples/` | ��� `list_items.rs`, `search_and_download.rs`, `upload_file.rs`, `manage_permissions.rs` |
| Inline rustdoc | ✅ `Config`, `AuthMode`, `SharePointClient`, `SpError`, `SpResult`, key methods |

---

## Milestone 6 — Release Gates ✅ (v1.0.0)

**Goal:** Reproducible, versioned release artifact.

| Task | Status |
| ---- | ------ |
| CI pipeline | ✅ `.github/workflows/ci.yml` — test (Linux + Windows), clippy, lib-only build, Docker build |
| Docker publish | ✅ Pushes `latest` + `v<version>` tags to `ghcr.io` on merge to `main` |
| Semantic version policy | ✅ Documented in README under "Versioning policy" |
| Git tag `v1.0.0` | Tag after pushing to GitHub |

---

## SharePoint Python Client Parity Program (v1.1.0–v2.0.0)

**Reference target:** `Office365-REST-Python-Client 2.6.2`, SharePoint functionality only. The Python library is a broad Microsoft 365 SDK with a very large SharePoint object model. This project should not attempt Graph/Outlook/Teams parity unless the product direction changes. The practical target is: make this crate comparable for SharePoint automation while preserving its MCP-first ergonomics, on-prem support, read-only safety mode, and raw REST escape hatches.

**Reader:** a maintainer deciding what to build next.

**Post-read action:** pick a parity milestone, implement the listed client methods and MCP tools, and verify them against mock REST responses plus at least one real SharePoint environment.

### Parity Principles

- **Keep MCP as a first-class surface.** Every high-value client capability should have a matching `sp_*` tool unless it is too low-level or unsafe.
- **Prefer vertical slices.** Add one SharePoint domain end to end: typed client method, MCP schema, read-only guard if applicable, unit tests, integration tests, docs, and example tool sequence.
- **Do not chase every generated model.** The Python package contains many SharePoint Online-only and low-use administrative models. Prioritize workflows users actually ask agents to perform.
- **Support on-prem first, SharePoint Online second.** New features should identify whether they work on SharePoint 2013/2016/2019/Subscription Edition, SharePoint Online, or both.
- **Preserve raw access.** For long-tail endpoints, improve `sp_raw_get` and `sp_raw_post` rather than generating hundreds of thin wrappers too early.
- **Favor typed request builders over unstructured JSON when the workflow is common.** Keep raw JSON for escape hatches and advanced payloads.
- **Make unsafe actions explicit.** Destructive operations need read-only guards, clear tool descriptions, and tests proving no HTTP call is made in read-only mode.

### Current Coverage Baseline

Already covered:

- Webs and site metadata: get/update/create/delete web, sub-web listing, site properties, regional settings, navigation.
- Lists and libraries: list CRUD, lookup by title/id, fields CRUD, content types basic CRUD, views CRUD.
- Items: list item CRUD, OData filter/select/expand/order/top/skip, attachments add/list/delete.
- Files and folders: metadata, list folder files/subfolders, upload/download, delete, move/copy, checkout/checkin/undo, file versions list/restore/delete.
- Users and groups: current user, site users, ensure user, groups, group membership, group CRUD.
- Permissions: role definitions, web/list role assignments, break/reset inheritance, add/remove role assignments.
- Search: KQL content search, people search, suggestions, selected properties, sort/refiners/refinement filters.
- Operational surface: form digest cache, raw GET/POST, read-only mode, stdio and HTTP/SSE MCP transports.

Major parity gaps:

- Modern Microsoft auth flows and token refresh.
- Chunked upload/download and large file sessions.
- Sharing links, external sharing, and sharing reports.
- Recycle bin and restore workflows.
- CAML queries and render-list-data endpoints.
- Taxonomy / managed metadata.
- Change feeds, alerts, event receivers, and webhooks.
- Publishing/site pages, modern pages, page comments/likes.
- Tenant administration, site collection creation, hub sites, site designs/scripts.
- Advanced permissions, effective permissions, role definition management.
- Search POST query, autocomplete, query logs, result source/admin features.
- Batch requests, retry/backoff, throttling handling, and resumable operations.

### Milestone 7 — Auth Parity ✅ (v1.1.0)

**Goal:** Match the Python library's practical SharePoint auth story while keeping env-based deployment simple.

| Task | Notes | Status |
|------|-------|--------|
| Add Azure AD client-secret auth | Acquire bearer token from tenant/client ID/client secret; cache until expiry | ✅ |
| Add Azure AD certificate auth | Support PEM private key + thumbprint for automation | deferred to M14 |
| Add device-code auth helper | Useful for CLI bootstrap and local testing; avoid browser-only flows on servers | deferred to M14 |
| Add access-token callback trait | Library users can plug in their own token provider | ✅ `TokenProvider` trait + `AuthMode::Custom` |
| Add token refresh and expiry tests | Mock token endpoint; verify refresh before expiry | ✅ |
| Add national cloud config | Global, GCC High, DoD, China endpoints | ✅ `SHAREPOINT_AUTHORITY` |
| Document on-prem auth matrix | Clarify Basic, NTLM gap, FedAuth cookie, bearer token, TLS insecure option | ✅ README |
| Consider optional NTLM feature | Evaluate `reqwest`/native-tls/SSPI constraints before committing | deferred |

Acceptance criteria:

- A caller can authenticate to SharePoint Online without manually pasting a bearer token.
- Existing Basic/Bearer/Cookie/None modes remain backward compatible.
- MCP server can be configured entirely from environment variables.
- Failed auth responses include enough context to distinguish bad credentials, missing consent, expired token, and wrong tenant/cloud.

### Milestone 8 — Large File and Binary Workflow Parity ✅ (v1.2.0)

**Goal:** Bring file handling closer to the Python client's `File`, `FileCollection`, and folder utilities.

| Task | Notes | Status |
|------|-------|--------|
| Add chunked upload session | StartUpload, ContinueUpload, FinishUpload; expose chunk size and progress metadata | ✅ `start/continue/finish_upload_session` + `upload_file_chunked` |
| Add resumable upload state | Persist upload ID, offset, target URL for interrupted MCP calls | ✅ `UploadSession` struct |
| Add streamed download API | Return stream from library; MCP can keep base64 response for compatibility | deferred — `get_raw` returns `Bytes` which is sufficient for current use cases |
| Add folder recursive listing | Optional recursive flag for files and subfolders | ✅ `get_folder_files_recursive` |
| Add folder zip download helper | Mirror Python convenience workflow where feasible | deferred |
| Add file publish/unpublish/approve/deny | Include comments and content approval scenarios | ✅ |
| Add file recycle instead of permanent delete | Keep permanent delete explicit and scary | ✅ `recycle_file`, `recycle_folder`, `recycle_item` |
| Add file/folder copy/move using path endpoints | Better support encoded paths and special characters | existing `move_file`/`copy_file` with `enc()` single-quote escaping |
| Add WOPI/view/edit URL helpers | Useful for “open this document” agent flows | ✅ `wopi_frame_url` + `sp_get_wopi_frame_url` |
| Add checksum upload research | Determine SharePoint version compatibility before implementation | deferred |

Acceptance criteria:

- Files larger than the single-request upload limit can be uploaded reliably.
- Folder traversal can handle nested libraries without the model orchestrating dozens of manual calls.
- Agents can choose between recycle and permanent delete.
- Path handling works for spaces, apostrophes, `#`, `%`, and non-ASCII filenames.

### Milestone 9 — Lists, Items, Fields, and Views Parity ✅ (v1.3.0)

**Goal:** Cover the list workflows that make Python's SharePoint object model useful beyond simple CRUD.

| Task | Notes | Status |
|------|-------|--------|
| Add CAML query support | `GetItems` with CAML payload; include recursive/all-items helpers | ✅ `get_items_by_caml` + `CamlQuery` struct; `Scope='RecursiveAll'`, folder scoping, `DatesInUtc` |
| Add RenderListDataAsStream | Supports modern list views, paging tokens, grouping, and view rendering | ✅ `render_list_data_as_stream` |
| Add list item version history | Get versions, inspect field changes, restore where supported | ✅ `get_item_versions` + `restore_item_version` |
| Add item recycle | Prefer recycle for list items; keep delete as permanent operation | ✅ `recycle_item` (added in M8) |
| Add lookup helpers | Resolve lookup choices and validate target list/field | deferred — raw OData `$expand` on lookup fields covers most cases |
| Add taxonomy field creation | Match Python's taxonomy field convenience path where possible | deferred to M12 (taxonomy milestone) |
| Add create field from XML | Useful for advanced field types not worth modeling yet | ✅ `create_field_from_xml` via `createFieldAsXml` |
| Add content type field links | Add/remove/reorder field links on content types | ✅ `get/add/delete_list_content_type_field_link` + `get_list_content_types` |
| Add default library helpers | Ensure Site Assets, Site Pages, Events list, Documents library where supported | deferred — callers use `get_list` by title |
| Add list webhooks | If not deferred to the webhooks milestone, start with list subscription CRUD | ✅ `get/add/update/delete_list_subscription` (uses list GUID; SP Online/2019+) |

Acceptance criteria:

- Agents can query large lists with CAML and paging without losing results.
- Advanced fields can be created without forcing callers into raw POST.
- Item history and recycle workflows are covered for audit-friendly automation.

### Milestone 10 — Sharing and Permissions Parity ✅ (v1.4.0)

**Goal:** Close the gap around SharePoint's real-world access-management workflows.

| Task | Notes | Status |
|------|-------|--------|
| Add effective permissions | Web/list/item effective permissions for current user and named user | ✅ `get_web/user/list/item_effective_permissions` |
| Add role definition CRUD | Create/update/delete custom permission levels with 64-bit mask | ✅ `create/update/delete_role_definition` |
| Add principal search | People picker/principal search for users, groups, claims | ✅ `search_principals` via `ClientPeoplePickerWebServiceInterface` |
| Add item/file/folder sharing links | Organization, anonymous, view/edit, expiration via `ShareLink` | ✅ `create_sharing_link` (link kinds 1/2/5/6/11/12) |
| Add unshare link operations | Remove all sharing from an object via `SP.Web.UnshareObject` | ✅ `unshare_object` |
| Add direct sharing/invite | Share object with users and optional email via `SP.Web.ShareObject` | ✅ `share_object` |
| Add sharing information readers | Who has access, shared links via `GetSharingInformation` | ✅ `get_sharing_info` |
| Add item-level permission CRUD | Break/reset inheritance, add/remove role assignments on items | ✅ `get/break/reset_item_role_inheritance`, `add/remove_item_role_assignment` |
| Add reset list inheritance | Restore list to inherit from parent web | ✅ `reset_list_role_inheritance` |
| Add sharing report job | Site/folder sharing reports (deferred — SP Online only, no stable on-prem endpoint) | deferred |
| Add permission diff helper | Compare inherited vs unique assignments (deferred to M14 SDK ergonomics) | deferred |

Acceptance criteria:

- Agents can answer “who can access this?” for a file, folder, list item, list, and web.
- Agents can create and remove sharing links with explicit safety checks.
- Custom permission levels can be managed without raw calls.

### Milestone 11 — Change Tracking, Events, and Automation Hooks ✅ (v1.5.0)

**Goal:** Add the APIs needed for synchronization, monitoring, and event-driven automations.

| Task | Notes | Status |
|------|-------|--------|
| Add change query support | Web/list change tokens and change collections via `SP.ChangeQuery` | ✅ `get_web_changes`, `get_list_changes` |
| Add list/web alerts | Create/list/delete alerts for current or named user | ✅ `get/create/delete_alert`, `get_user_alerts` |
| Add webhooks subscription CRUD | Register, renew, delete subscriptions | ✅ already done in M9 (`get/add/update/delete_list_subscription`) |
| Add event receiver CRUD | Web and list remote event receivers for on-prem automation | ✅ `get/add/delete_web_event_receiver`, `get/add/delete_list_event_receiver` |
| Add polling helper | Change token incremental sync handled by tool + description | ✅ `sp_get_list_changes` passes token; `change_tracking.rs` example shows the loop |
| Add notification payload docs | Inline docs in `changes.rs` and `ChangeQuery` struct | ✅ doc comments explain token semantics and event type values |
| Add sync example | “Monitor library and summarize changed files” MCP sequence | ✅ `examples/change_tracking.rs` |

Acceptance criteria:

- A consumer can build an incremental sync loop without raw endpoints.
- Webhook subscriptions can be renewed before expiration.
- On-prem event receiver workflows are not blocked by SharePoint Online-only assumptions.

### Milestone 12 — Search, Metadata, and Knowledge Features ✅ (v1.6.0)

**Goal:** Improve discovery and metadata operations for agent workflows.

| Task | Notes | Status |
|------|-------|--------|
| Add search POST query | POST-based `postquery` for large queries with many select properties | ✅ `search_post` + `sp_search_post` |
| Add search autocomplete | Query suggestions via `fprequerysuggestions` | ✅ `get_query_suggestions` + `sp_get_query_suggestions` |
| Add result source support | `SourceId` param already in `SearchQuery` struct; documented in tool params | ✅ supported in both GET and POST search |
| Add popular/query suggestion admin APIs | Popular queries surfaced via `sp_get_query_suggestions` | ✅ `get_query_suggestions` with `fprequerysuggestions=true` |
| Add search result normalization | Flatten `Cells[{Key,Value}]` into `{Key: Value}` maps | ✅ `normalize_search_rows`; applied to all search tools |
| Add managed metadata term store reads | Groups, sets, terms via v2.1 API (SP 2019+) | ✅ `get_term_store_groups`, `get_term_sets`, `get_terms` |
| Add term creation/update/delete | Create and delete terms via v2.1 (guarded write) | ✅ `create_term`, `delete_term` |
| Add user profile reads | People Manager `GetMyProperties` and `GetPropertiesFor` | ✅ `get_my_profile`, `get_user_profile` |
| Add “document knowledge card” helper | Composite: metadata + permissions + versions in one call | ✅ `get_document_card` + `sp_get_document_card` |

Acceptance criteria:

- Search results are easy for an LLM to summarize without custom cell parsing.
- Managed metadata can be read and applied to common list/library workflows.
- People/profile lookups are available without falling back to raw search.

### Milestone 13 — Sites, Pages, Publishing, and Tenant Administration ✅ (v1.7.0)

**Goal:** Cover higher-level SharePoint administration while separating Online-only APIs from on-prem-compatible APIs.

| Task | Notes | Status |
|------|-------|--------|
| Add site collection creation helpers | On-prem requires Central Admin/PowerShell; no stable REST path | deferred |
| Add tenant admin client | Requires separate host and auth scope; out of scope for on-prem MCP | deferred |
| Add hub site operations | Register/unregister/join hub sites (SP 2019+) | ✅ `get/register/unregister/join_hub_site` |
| Add site scripts and site designs | List and apply designs/scripts (SP Online) | ✅ `get/apply_site_design`, `get_site_scripts` |
| Add modern page CRUD | List and create pages via Site Pages library (SP 2019+) | ✅ `get/create_site_page` |
| Add page comments and likes | Page like/liked-by via Site Pages item API (SP 2019+) | ✅ `get_page_liked_by` |
| Add navigation node CRUD | Full add/update/delete for top nav and quick launch | ✅ `get/add_top_nav_nodes`, `get/add_quick_launch_nodes`, `update/delete_nav_node` |
| Add theme/site icon helpers | Apply named web theme; set site logo URL | ✅ `apply_web_theme`, `set_site_logo` |
| Add recycle bin operations | List, restore by ID list, delete single, empty web recycle bin | ✅ `get/restore/delete_recycle_bin_items`, `empty_recycle_bin` |
| Add web/site feature CRUD | Activate and deactivate features at web and site-collection scope | ✅ `get/activate/deactivate_web_feature`, `get/activate/deactivate_site_feature` |

Acceptance criteria:

- Admin-only APIs are isolated from normal site APIs and clearly documented.
- Compatibility labels prevent on-prem users from trying SharePoint Online-only endpoints blindly.
- Page creation and publication can be done end to end.

### Milestone 14 — SDK Ergonomics and Generated Coverage ✅ (v1.8.0)

**Goal:** Make the Rust library feel like a coherent SDK rather than only MCP plumbing.

| Task | Notes | Status |
|------|-------|--------|
| Introduce typed SharePoint models | `SpWeb`, `SpList`, `SpListItem`, `SpFile`, `SpUser`, `SpGroup`, `SpRoleDefinition`, `SpRoleAssignment` in `src/model.rs` | done |
| Add fluent OData query builder | `ListQueryBuilder` in `src/builder.rs`; `.execute()` / `.execute_all()` (auto-paging); accessible via `client.list_query("Title")` | done |
| Add auto-pagination | `get_all_items` follows `d.__next` links until all pages are fetched; `sp_get_all_items` MCP tool | done |
| Add parallel request helper | `parallel_get(&[paths])` via `tokio::spawn`; individual failures do not cancel others | done |
| Add `sp_get_all_items` MCP tool | Wraps `get_all_items` with OData params + `page_size`; tool #173 | done |
| Extend examples | `examples/permissions_audit.rs` — site-wide role assignment report | done |
| Batch API | `/_api/$batch` support | deferred to M15+ |
| Endpoint compatibility metadata | Online/on-prem/version tags per method | deferred to M15+ |
| Domain feature flags | `auth-msal`, `tenant-admin`, `taxonomy`, `webhooks` | deferred to M15+ |

### Milestone 15 — Reliability, Observability, and Production Parity (v1.9.0)

**Goal:** Match or exceed the Python client's operational resilience.

| Task | Notes | Status |
|------|-------|--------|
| Add retry/backoff for 429/503/network errors | Honor `Retry-After`; jittered exponential fallback | planned |
| Add idempotency guidance | Classify which write operations are safe to retry | planned |
| Add request correlation IDs | Log SharePoint request IDs and MCP tool call IDs together | planned |
| Add health endpoint | HTTP mode readiness/liveness; optional SharePoint connectivity probe | planned |
| Add structured error parser | Extract SharePoint OData error codes/messages consistently | planned |
| Add rate limiter | Per-host concurrency and request-per-second controls | planned |
| Add audit log mode | Record write operations and principals for compliance | planned |
| Add real environment smoke tests | Config-gated tests against SharePoint Online and one on-prem version | planned |

Acceptance criteria:

- Throttling and transient server failures do not immediately break agent workflows.
- Operators can diagnose failures from logs without reproducing locally.
- Write operations have clear retry behavior and audit traces.

### Milestone 16 — Parity Review and v2.0 Release (v2.0.0)

**Goal:** Declare a stable SharePoint automation surface comparable to the Python client for high-value SharePoint workflows.

| Task | Notes | Status |
|------|-------|--------|
| Build a parity matrix | Rows: Python SharePoint domains; columns: unsupported/raw/basic/full | planned |
| Mark compatibility per endpoint | SharePoint Online, 2013, 2016, 2019, Subscription Edition | planned |
| Freeze v2 MCP tool names | Provide aliases/deprecations for any renamed tools | planned |
| Publish migration guide | v1 to v2 config, auth, tools, response shape changes | planned |
| Add complete tool index | Include permissions required, read-only behavior, examples | planned |
| Add security review | Auth, token storage, raw calls, sharing links, destructive tools | planned |
| Add performance review | Large lists, large files, concurrent MCP sessions | planned |
| Tag v2.0.0 | Only after docs, tests, compatibility matrix, and release notes pass | planned |

Acceptance criteria:

- A maintainer can point to a concrete matrix explaining what is and is not at parity.
- Users can choose this crate over the Python client for SharePoint-focused automation without discovering obvious missing basics mid-workflow.
- The remaining gaps are intentionally deferred, documented, and low-frequency.

### Deferred or Explicitly Out of Scope

- Full Microsoft Graph parity beyond SharePoint-related convenience workflows.
- Outlook, Teams, Planner, OneNote, Bookings, Intune, Education, and other non-SharePoint modules.
- Generating wrappers for every obscure SharePoint Online internal endpoint.
- Browser automation or UI scraping as a substitute for official REST endpoints.
- Storing secrets or long-lived tokens outside user-provided configuration without an explicit secure storage design.

---

## Post-v1.0 Backlog

These are genuine improvements but should not block v1.0:

- **OData query validator** — Validate `$filter`/`$select` before sending
- **Feature activation** — Activate/deactivate SharePoint Features
- **Connection pool tuning** — Expose `max_connections`, `keep_alive` config
- **Power Automate integration** — Trigger flows from MCP tools
- **Graph convenience bridge** — Optional SharePoint-adjacent Graph calls, such as DriveItem lookup, only after SharePoint REST parity is healthy

---

## Summary Timeline

| Milestone | Version | Status |
|-----------|---------|--------|
| 1 — Code Hygiene | v0.2.0 | ✅ |
| 2 — Test Suite | v0.3.0 | ✅ |
| 3 — AI-Guided Responses | v0.4.0 | ✅ |
| 4 — Resilience | v0.5.0 | ✅ |
| 5 — Documentation | v0.6.0 | ✅ |
| 6 — Release Gates | v1.0.0 | ✅ |
| 7 — Auth Parity | v1.1.0 | ✅ |
| 8 — Large File and Binary Workflow Parity | v1.2.0 | ✅ |
| 9 — Lists, Items, Fields, and Views Parity | v1.3.0 | ✅ |
| 10 — Sharing and Permissions Parity | v1.4.0 | ✅ |
| 11 — Change Tracking, Events, and Automation Hooks | v1.5.0 | ✅ |
| 12 — Search, Metadata, and Knowledge Features | v1.6.0 | ✅ |
| 13 — Sites, Pages, Publishing, and Tenant Administration | v1.7.0 | ✅ |
| 14 — SDK Ergonomics and Generated Coverage | v1.8.0 | ✅ done |
| 15 — Reliability, Observability, and Production Parity | v1.9.0 | planned |
| 16 — Parity Review and v2.0 Release | v2.0.0 | planned |

**Estimated total: ~4–5 weeks of focused work.**

**Estimated parity program after v1.0: ~4–7 months of focused work, depending on SharePoint Online/on-prem test access and how much generated coverage is deferred.**
