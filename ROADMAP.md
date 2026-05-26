# Roadmap — sharepoint-mcp

## Current State (v3.3.0)

275 MCP tools covering the SharePoint On-Premises and SharePoint Online REST API surface that is most useful for automation: lists, items, files, folders, users, groups, permissions, sharing, change tracking, alerts, event receivers, search (GET+POST, normalized, card-shaped), deep managed metadata (full v2.1 term store CRUD, search, hierarchy, taxonomy field creation), user profiles, navigation, recycle bin, features, modern pages (canvas/web-parts/comments/lifecycle), wiki pages, classic web part pages, document sets, content approval reports, hub sites, site designs, views, content types, webs, resource resolution, plain-text extraction, safe workflow planning, tenant admin (site creation/deletion/restore, tenant settings, app catalog, CDN, external users, themes, storage), site governance reporting, classic workflow discovery and control (templates, associations, instances, start/terminate), user custom actions (web- and site-scoped), site analytics, audit log configuration, in-place records management, and Power Automate HTTP trigger integration. Multi-transport (stdio + HTTP/SSE), 7 auth modes, Docker/LiteLLM integration, read-only mode, AI-guided responses, connection pool tuning, 180 passing tests, GitHub Actions CI.

The crate is a **dual-purpose library + binary**. The `sharepoint_mcp` library exposes the full HTTP client — including typed model structs, a fluent `ListQueryBuilder`, auto-paging `get_all_items`, parallel `parallel_get`, ETag-safe writes, MERGE/DELETE overrides, ResourcePath APIs, `$value` binary update, structured OData error parsing, AADSTS diagnostic hints, an OData query validator, concurrency limiter, audit log mode, resource handles with ranked resolution, model-ready content cards with incremental text chunking, schema-aware workflow planning tools, a full managed metadata / term store API, advanced page/wiki/document-set operations, tenant admin helpers with automatic admin-URL routing for SPO, classic workflow management, user custom action CRUD, site analytics/audit, and in-place records compliance — with no MCP overhead when the `mcp` feature is disabled (`default-features = false`).

**See also:** [PARITY.md](PARITY.md) (Python client comparison), [TOOLS.md](TOOLS.md) (complete tool index).

**Completed milestones:** M1–M30 (v0.2.0–v3.3.0).

---

## Read-Only Mode ✅ (v0.2.0)

Set `SHAREPOINT_READ_ONLY=true` (or `=1`) to block all create, update, and delete operations at the MCP layer — no HTTP call is ever made. The calling model receives a clear error explaining how to re-enable writes. Server instructions also update dynamically to inform the model that it is operating in read-only mode.

To disable: unset `SHAREPOINT_READ_ONLY` or set it to `false`.

Guarded operations (140 tools as of v3.2.0): create/update/delete/recycle/share/admin operations across webs, lists, fields, items, attachments, files, folders, groups, users, permissions, content types, views, taxonomy terms, navigation, alerts, event receivers, hub sites, features, pages, recycle bin, webhooks, custom actions, workflows, audit settings, records management, tenant admin operations, batch write ops, Power Automate flow triggers, and raw POST.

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
| Integration: tools | All MCP tools against a mock HTTP server | `wiremock` crate |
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
| `README.md` | ✅ Quickstart, auth, current tool surface summary, Python parity status, library usage, troubleshooting |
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

## SharePoint REST, Python Client, and Model-Assistive MCP Parity Program (v1.1.0–v3.0.0+)

**Reference target:** `Office365-REST-Python-Client 2.6.2`, SharePoint functionality only. The Python library is a broad Microsoft 365 SDK with a very large SharePoint object model. This project should not attempt Graph/Outlook/Teams parity unless the product direction changes. The practical target is: make this crate comparable for SharePoint automation while preserving its MCP-first ergonomics, on-prem support, read-only safety mode, and raw REST escape hatches.

**Microsoft REST target:** the SharePoint REST service documentation, including the core service overview, basic CRUD operations, lists/items, files/folders, OData query operations, batch requests, synchronization, and list permission examples. The practical target is not SharePoint Add-in packaging or browser cross-domain libraries; it is protocol-level correctness for clients that call `/_api` directly.

**MCP interface target:** [Design Choice: Model-Assistive MCP Interface](MCP_MODEL_ASSISTIVE_DESIGN.md). The practical target is to help the model resolve ambiguous user requests, handle SharePoint data efficiently, preserve source evidence, and plan writes safely.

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
- **Follow Microsoft REST semantics where compatibility matters.** Prefer first-class support for documented OData, form digest, ETag, method override, ResourcePath, and batch behaviors instead of relying only on SharePoint Online accepting newer HTTP shortcuts.
- **Shape tools for model utility.** Prefer resolver, card, chunking, schema-description, explanation, and plan/apply workflows when they reduce ambiguity or prevent unsafe model behavior.

### Current Coverage Baseline

Already covered:

- Webs and site metadata: get/update/create/delete web, sub-web listing, site properties, regional settings, navigation, themes, logo, features.
- Lists and libraries: list CRUD, lookup by title/id, fields CRUD, field XML creation, content types, content type field links, views, webhooks/subscriptions.
- Items: list item CRUD, OData filter/select/expand/order/top, auto-pagination, CAML, RenderListDataAsStream, item versions, recycle, attachments. Raw `$skip` is available today, but Microsoft documents `$skiptoken` as the reliable paging mechanism for list items.
- Files and folders: metadata, list folder files/subfolders, recursive listing, upload/download, chunked upload, delete, recycle, move/copy, checkout/checkin/undo, publish/approve, WOPI URL, file versions. ResourcePath support for `%` and `#` filenames remains a Microsoft-doc gap.
- Users, groups, and profiles: current user, site users, ensure user, groups, group membership, group CRUD, principal search, profile reads, document card helper.
- Permissions and sharing: role definition CRUD, web/list/item role assignments, inheritance break/reset, effective permissions, sharing information, sharing links, direct share, unshare.
- Search: KQL GET and POST search, people search, suggestions, query suggestions, selected properties, source IDs, sort/refiners/refinement filters, normalized result rows.
- Automation and administration: change queries, alerts, event receivers, recycle bin restore/delete/empty, modern page list/create, page likes, hub sites, site designs/scripts.
- Managed metadata: term group, term set, and term reads; create/delete term through v2.1 endpoints.
- Operational surface: form digest cache, raw GET/POST, read-only mode, retry/backoff, request IDs, health endpoint, stdio and HTTP/SSE MCP transports.
- Model assistance baseline: guided next-step text on major collection-returning tools, normalized search rows, document card helper, read-only safety guard, raw endpoint escape hatches.

Major parity gaps:

- Microsoft REST protocol gaps: `/_api/$batch`, ETag-aware updates/deletes, `POST` + `X-HTTP-Method: MERGE/DELETE` compatibility helpers, first-class `$skiptoken`, ResourcePath APIs, explicit `$value` file/attachment update wrappers, and `GetListItemChangesSinceToken`.
- Certificate, device-code, interactive, and full NTLM auth providers.
- Deep taxonomy / managed metadata: term search, groups/sets CRUD, labels, relations, and taxonomy field helpers.
- Full modern page and publishing model: canvas content, web parts, comments, promote/news operations, templates, and richer page lifecycle.
- Tenant administration and SharePoint Online admin: site collection creation, deleted site restore, tenant settings, app catalog, admin reports, CDN/theme management.
- Advanced file/session workflows: checksum upload, resumable persisted sessions, streaming download sessions, and folder zip download.
- Batch requests and bulk operation orchestration.
- Compatibility metadata and generated parity matrix by SharePoint version.
- Model-assistive workflows: target resolution, canonical resource handles, content extraction/chunking, search cards, schema-aware list helpers, permission explanations, digest/report tools, and plan/apply workflows.
- Niche Python domains: marketplace, secure store, workflows, custom actions, content center, migration, analytics, app principal management, and governance reports.

### Milestone 7 — Auth Parity ✅ (v1.1.0)

**Goal:** Match the Python library's practical SharePoint auth story while keeping env-based deployment simple.

| Task | Notes | Status |
|------|-------|--------|
| Add Azure AD client-secret auth | Acquire bearer token from tenant/client ID/client secret; cache until expiry | ✅ |
| Add Azure AD certificate auth | Support PEM private key + thumbprint for automation | deferred to M21 |
| Add device-code auth helper | Useful for CLI bootstrap and local testing; avoid browser-only flows on servers | deferred to M21 |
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
| Add file/folder copy/move using path endpoints | Better support encoded paths and special characters | baseline `move_file`/`copy_file` exists; ResourcePath support for `%` and `#` deferred to M15 |
| Add WOPI/view/edit URL helpers | Useful for “open this document” agent flows | ✅ `wopi_frame_url` + `sp_get_wopi_frame_url` |
| Add checksum upload research | Determine SharePoint version compatibility before implementation | deferred |

Acceptance criteria:

- Files larger than the single-request upload limit can be uploaded reliably.
- Folder traversal can handle nested libraries without the model orchestrating dozens of manual calls.
- Agents can choose between recycle and permanent delete.
- Path handling works for common server-relative URLs; `%` and `#` filenames are tracked in the Microsoft REST ResourcePath milestone.

### Milestone 9 — Lists, Items, Fields, and Views Parity ✅ (v1.3.0)

**Goal:** Cover the list workflows that make Python's SharePoint object model useful beyond simple CRUD.

| Task | Notes | Status |
|------|-------|--------|
| Add CAML query support | `GetItems` with CAML payload; include recursive/all-items helpers | ✅ `get_items_by_caml` + `CamlQuery` struct; `Scope='RecursiveAll'`, folder scoping, `DatesInUtc` |
| Add RenderListDataAsStream | Supports modern list views, paging tokens, grouping, and view rendering | ✅ `render_list_data_as_stream` |
| Add list item version history | Get versions, inspect field changes, restore where supported | ✅ `get_item_versions` + `restore_item_version` |
| Add item recycle | Prefer recycle for list items; keep delete as permanent operation | ✅ `recycle_item` (added in M8) |
| Add lookup helpers | Resolve lookup choices and validate target list/field | deferred — raw OData `$expand` on lookup fields covers most cases |
| Add taxonomy field creation | Match Python's taxonomy field convenience path where possible | deferred to M22 |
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
| Add permission diff helper | Compare inherited vs unique assignments | deferred to M20 |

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
| Add `sp_get_all_items` MCP tool | Wraps `get_all_items` with OData params + `page_size` | done |
| Extend examples | `examples/permissions_audit.rs` — site-wide role assignment report | done |
| Batch API | `/_api/$batch` support | deferred to M25 |
| Endpoint compatibility metadata | Online/on-prem/version tags per method | deferred to M15/M17 |
| Domain feature flags | `auth-msal`, `tenant-admin`, `taxonomy`, `webhooks` | deferred to M21/M24 |

### Milestone 15 — Microsoft REST Protocol Alignment ✅ (v1.9.0)

**Goal:** Close the gaps found by comparing the crate to Microsoft’s SharePoint REST documentation, especially the protocol details that affect on-prem compatibility, concurrency, paging, filenames, and synchronization.

| Task | Notes | Status |
|------|-------|--------|
| MERGE helper | `merge` + `merge_if_match` in `mod.rs`; `update_item_merge` in `items.rs` | done |
| DELETE override helper | `delete_override` in `mod.rs` | done |
| ETag parameters | `patch_if_match`, `delete_if_match` in `mod.rs`; `update_item_etag`, `delete_item_etag` in `items.rs` | done |
| Preserve overwrite convenience | Existing `patch`/`delete` keep `IF-MATCH: *` semantics; new ETag variants are additive | done |
| `$skiptoken` paging | `skiptoken` field on `ItemQuery`; `skiptoken` param on `sp_get_items` | done |
| ResourcePath file/folder APIs | `get_file_by_resource_path`, `get_folder_by_resource_path` in `files.rs` | done |
| File `$value` update | `put_bytes` in `mod.rs`; `update_file_binary` in `files.rs`; `sp_update_file_content` tool | done |
| Attachment content download | `get_item_attachment_content` in `items.rs`; `sp_get_item_attachment_content` tool | done |
| `GetListItemChangesSinceToken` | `get_list_items_since_token` in `changes.rs`; `sp_get_list_items_since_token` tool | done |
| Protocol alignment tests | 4 new tests: MERGE header, ETag DELETE, ResourcePath endpoint, sync token response | done |
| Attachment `$value` update | Update attachment binary content | deferred to M16+ |
| README compatibility matrix | Full matrix update | deferred to M17 |

### Milestone 16 — Reliability, Observability, and Production Parity ✅ (v2.0.0)

**Goal:** Finish the production hardening work that makes large SharePoint automation safe to run unattended.

| Task | Notes | Status |
|------|-------|--------|
| Add retry/backoff for 429/503/network errors | Honor `Retry-After`; jittered exponential fallback | ✅ implemented in core client |
| Add idempotency guidance | Classify which write operations are safe to retry | ✅ added to write tool descriptions |
| Add request correlation IDs | Log SharePoint request IDs and MCP tool call IDs together | ✅ request IDs logged at DEBUG |
| Add health endpoint | HTTP mode readiness/liveness; optional SharePoint connectivity probe | ✅ basic health endpoint exists; connectivity probe planned |
| Add structured error parser | Extract SharePoint OData error codes/messages consistently | ✅ `SpError::OData` + `extract_odata_error` in `error.rs` |
| Add rate limiter | Per-host concurrency and request-per-second controls | ✅ `SHAREPOINT_MAX_CONCURRENT` semaphore in client |
| Add audit log mode | Record write operations and principals for compliance | ✅ `SHAREPOINT_AUDIT_LOG` logs writes at INFO |
| Add real environment smoke tests | Config-gated tests against SharePoint Online and one on-prem version | deferred — requires live SharePoint access |
| Add OData query validator | Validate common `$filter`, `$select`, `$expand`, and `$orderby` mistakes before sending | ✅ `src/odata_validator.rs` exported as `pub mod` |
| Add endpoint compatibility metadata | Mark tools as SP2013/2016/2019/Subscription/Online compatible | deferred to M17 |

Acceptance criteria:

- Throttling and transient server failures do not immediately break agent workflows.
- Operators can diagnose failures from logs without reproducing locally.
- Write operations have clear retry behavior and audit traces.
- Tool descriptions and docs warn users before they call endpoints unavailable on their SharePoint version.

### Milestone 17 — Parity Review and v2.1 Release ✅ (v2.1.0)

**Goal:** Declare a stable SharePoint automation surface comparable to the Python client for high-value SharePoint workflows, while explicitly documenting lower-frequency gaps.

| Task | Notes | Status |
|------|-------|--------|
| Build a parity matrix | `PARITY.md` — rows: Python SharePoint domains; columns: Full/Basic/Partial/Raw/Deferred | ✅ |
| Mark compatibility per endpoint | SP version tags in all version-sensitive tool descriptions | ✅ |
| Freeze v2 MCP tool names | Stability guarantee documented in `TOOLS.md` and `README.md` | ✅ |
| Publish migration guide | v1→v2 migration guide in `TOOLS.md` covering `SpError::OData` and new `Config` fields | ✅ |
| Add complete tool index | `TOOLS.md` — all 183 tools with domain, R/W, SP version, description | ✅ |
| Add security review | Security and credential hygiene notes added to `README.md` | ✅ |
| Add performance review | Concurrency and throttling notes added to `README.md` | ✅ |
| Tag v2.1.0 | Version bumped; 93 tests passing | ✅ |

Acceptance criteria:

- A maintainer can point to a concrete matrix explaining what is and is not at parity.
- Users can choose this crate over the Python client for SharePoint-focused automation without discovering obvious missing basics mid-workflow.
- The remaining gaps are intentionally deferred, documented, and low-frequency.

### Milestone 18 — Model-Ready Resolution and Handles ✅ (v2.2.0)

**Goal:** Help the model turn ambiguous user language into exact SharePoint targets and carry those targets between tools safely.

| Task | Notes | Status |
|------|-------|--------|
| Add canonical resource handles | `spx:<base64url-json>` handles for web, list, list-id, item, file, folder, user, user-id, group, group-id | done |
| Add handle parser/resolver | `parse_handle` decodes; `inspect_handle` fetches live metadata and returns recommended follow-up tools | done |
| Add `sp_resolve_target` | Runs lists + files + principals search concurrently; returns all ranked candidates sorted by confidence | done |
| Add type-specific resolvers | `sp_resolve_file`, `sp_resolve_list`, `sp_resolve_user_or_group` for constrained workflows | done |
| Add ambiguity responses | Candidates array with confidence scores; `next_tool`/`next_hint` guide the model; LLM instruction to present top options when scores are close | done |
| Add resolver tests | 18 tests: handle round-trips, similarity bands, URL extraction, `resolve_lists` ranking and truncation, `inspect_handle` wiremock | done |

Acceptance criteria:

- A model can resolve "the Q4 planning doc" or "the Tasks list" into exact SharePoint handles. ✅
- Follow-up tools can accept handles without requiring the model to reconstruct IDs and URLs manually. ✅
- Ambiguous matches are surfaced to the user instead of silently selecting the wrong object. ✅

### Milestone 19 — Model-Ready Content and Search Cards ✅ (v2.3.0)

**Goal:** Return SharePoint content in shapes that fit model context windows and preserve source evidence for user-facing answers.

| Task | Notes | Status |
|------|-------|--------|
| Add `sp_search_cards` | Title, type, server-relative path, handle, modified, author, HTML-stripped highlights, next_tool/next_hint | done |
| Expand document cards | `sp_get_file_card`: size, author, version, checkout state, approval status, WOPI view URL, optional recent versions | done |
| Add folder/library cards | `sp_get_folder_card`: file_count, total_size, stale_count, checked_out_count, recent_files sorted by modified | done |
| Add text extraction | `sp_extract_text`: 33 plain-text extensions, binary returns supported=false with no network call, max_chars truncation | done |
| Add chunking API | `sp_get_text_chunks`: chunk_index, total_chunks, char_start, char_end for incremental reading | done |
| Add citation-ready response shape | All cards include handle, url, title, author, modified — enough to cite any result | done |
| Add large-response controls | max_chars on extract_text, max on search_cards, max_recent on folder_card, max_versions on file_card | done |

Acceptance criteria:

- A model can search, inspect, and summarize SharePoint content without parsing verbose raw SharePoint JSON. ✅
- Long documents can be read incrementally without overflowing context. ✅
- User-facing summaries preserve source handles and metadata needed for follow-up inspection. ✅

### Milestone 20 — Safe Workflow Planning and Explanations ✅ (v2.4.0)

**Goal:** Make write-heavy and permission-heavy SharePoint workflows reviewable, explainable, and safer for agent use.

| Task | Notes | Status |
|------|-------|--------|
| Add schema-aware list description | `sp_describe_list_for_model` with internal names, required fields, choices, lookup hints, taxonomy hints, content types, and read-only fields | done |
| Add item payload validation | `sp_validate_item_fields` checks creates/updates before sending writes | done |
| Add plan/preview/apply primitives | `sp_preview_item_update` with before/after diff, risk level (LOW/MEDIUM/HIGH), and confirmation text | done |
| Add permission explanation | `sp_explain_access` and `sp_permission_summary` translate role assignments into user-facing explanations | done |
| Add change and content digests | `sp_changes_digest` (per-type counts, incremental token) and `sp_stale_content_report` | done |
| Add audit-friendly plan output | Preview includes target handle, field diffs, risks, and confirmation text | done |

Acceptance criteria:

- A model can explain why a user has access to a file, folder, list item, list, or web. ✅
- A model can validate list item payloads before attempting writes. ✅
- Broad write operations can be planned and previewed before being applied. ✅
- Read-only mode prevents all apply-style tools from making HTTP write calls. ✅

### Milestone 21 — Auth Completion ✅ (v2.5.0)

**Goal:** Close the authentication gap with the Python client for enterprise and desktop scenarios.

| Task | Notes | Status |
|------|-------|--------|
| Add certificate auth provider | `AuthMode::Certificate` — RS256 JWT assertion, `cert-auth` feature | done |
| Add device-code auth helper | `begin_device_code_flow` / `poll_device_code_token` in `src/device_code.rs` | done |
| Add interactive auth helper | Skipped — incompatible with non-interactive MCP server model | deferred |
| Add optional NTLM provider research spike | Documented in `AuthMode` NTLM note; native SSPI not viable without platform deps | done |
| Add token cache interface | `AuthMode::Custom(Arc<dyn TokenProvider>)` already covers this; custom provider pattern documented | done |
| Add auth diagnostics | `aad_error_hint()` classifies AADSTS codes; wired into `resolve_azure_token` and cert token resolution | done |
| Add examples | Deferred to a dedicated examples milestone | deferred |

Acceptance criteria:

- SharePoint Online app-only auth can be done with either secret or certificate. ✅
- Local users can bootstrap a token without manually pasting bearer tokens. ✅
- On-prem users have a documented answer for Basic, cookie, bearer, and NTLM constraints. ✅

### Milestone 22 — Deep Taxonomy and Managed Metadata (v2.6.0)

**Goal:** Move from basic term reads/writes to a taxonomy workflow surface comparable to the Python package's managed metadata support.

| Task | Notes | Status |
|------|-------|--------|
| Add term search | Search terms by label, optional set/group/language filters | ✅ |
| Add term group CRUD | Create, update, delete groups where API/version allows | ✅ |
| Add term set CRUD | Create, update, delete sets; support owner/contact/custom properties where available | ✅ |
| Add term update | Rename terms, set descriptions, update custom properties, deprecate/reuse where supported | ✅ |
| Add label management | Add/remove labels, set default label, language tag handling | ✅ |
| Add hierarchy helpers | Children, parent, path, ancestors, merge/move/copy where available | ✅ |
| Add taxonomy field helpers | Create managed metadata fields and wire hidden note fields when REST supports it; document raw XML fallback | ✅ |
| Add compatibility tests | Separate SP2019+/Online v2.1 tests from legacy CSOM/SOAP fallback docs | ✅ |

Acceptance criteria:

- A caller can create a managed metadata field and populate it without raw endpoint spelunking.
- Term store operations clearly state SharePoint version support.
- Existing basic taxonomy tools remain backward compatible.

### Milestone 23 — Advanced Content, Pages, and Publishing (v2.7.0)

**Goal:** Close the gap with Python's page, publishing, comments, likes, web part, and document set workflows.

| Task | Notes | Status |
|------|-------|--------|
| Add modern page read/update | Canvas content, title area, layout, promotion state, publishing state | ✅ |
| Add web part operations | List/add/update/remove client-side web parts on modern pages | ✅ |
| Add page comments | Read/add/delete/like comments where supported | ✅ |
| Add page lifecycle helpers | Publish, unpublish, promote as news, copy page with assets, schedule where available | ✅ |
| Add page templates | Create from template and list templates | ✅ |
| Add classic/wiki page helpers | Create/update wiki and classic web part pages for older on-prem deployments | ✅ |
| Add document set helpers | Create document sets and manage document set metadata | ✅ |
| Add content approval reports | Summarize pending/approved/rejected content in libraries | ✅ |

Acceptance criteria:

- Agents can create and update useful modern pages, not only empty page items.
- On-prem classic page workflows are not blocked by SharePoint Online-only assumptions.
- Page operations have read-only guards and clear compatibility notes.

### Milestone 24 — Tenant Admin and SharePoint Online Services (v2.8.0)

**Goal:** Add an optional admin surface for SharePoint Online and tenant-level workflows without bloating the on-prem default path.

| Task | Notes | Status |
|------|-------|--------|
| Add tenant admin client | Separate admin URL, auth scope, and feature flag | ✅ |
| Add site collection creation | Team site, communication site, and classic site creation where supported | ✅ |
| Add deleted site restore | Restore deleted site by URL or ID | ✅ |
| Add tenant settings | Read/update selected safe tenant settings | ✅ |
| Add app catalog operations | List/upload/deploy/remove app packages where supported | ✅ |
| Add tenant theme/CDN operations | Theme management and CDN origins where supported | ✅ |
| Add external user management | List/remove external users and invitations where supported | ✅ |
| Add admin reports | Sharing/governance/storage reports where API is stable | ✅ |
| Add admin-mode docs | Permissions, consent, safety boundaries, and Online-only warnings | ✅ |

Acceptance criteria:

- Admin APIs are isolated behind explicit config and feature flags.
- Normal site-level MCP usage does not accidentally expose tenant-wide destructive operations.
- SharePoint Online-only status is visible in tool descriptions and docs.

### Milestone 25 — Advanced File, Batch, and Bulk Operations ✅ (v2.9.0)

**Goal:** Match the Python client's high-volume and advanced binary workflows.

| Task | Notes | Status |
|------|-------|--------|
| Add `/_api/$batch` support | Per-subrequest results; write ops use ChangeSet envelopes (SP 2016+/Online) | ✅ |
| Add batch builder | Typed builder for GET/POST/PATCH/DELETE operations | ✅ |
| Add resumable upload sessions | Session state (upload ID, offset, file URL) returned to caller between MCP calls | ✅ |
| Add folder mirror download | Recursively download a folder tree to a local directory | ✅ |
| Add delete-all file versions | Remove all non-current versions in one call | ✅ |
| Add download file to path | Write file bytes to a local path | ✅ |
| Add concurrency controls | Per-host bulk operation limits via `SHAREPOINT_MAX_CONCURRENT` | ✅ |

**Not in scope (documented as intentionally absent):** checksum upload, streaming download API, folder zip export, file version bulk operations beyond delete-all, atomic batch mode (SharePoint does not support cross-ChangeSet atomicity).

Acceptance criteria:

- Bulk operations can be faster without becoming harder to audit. ✅
- Resumable uploads can survive across multiple MCP calls. ✅
- Batch failures are reported per subrequest with enough detail to retry safely. ✅

### Milestone 26 — Long-Tail SharePoint Domain Coverage ✅ (v3.0.0)

**Goal:** Deliberately choose which lower-frequency Python domains deserve wrappers and which should remain raw calls.

| Domain | Candidate scope | Decision | Status |
|--------|-----------------|----------|--------|
| Custom actions | User custom actions CRUD for scripts/links/ribbon integrations | WRAP | ✅ done |
| Workflows / workflow services | Classic workflow services for on-prem deployments | WRAP | ✅ done |
| Analytics and audit | Site/page analytics, audit exports, audit mask settings | WRAP | ✅ done |
| Compliance and governance | In-place records management, item record status | WRAP | ✅ done |
| Secure Store | Read/manage target applications | raw endpoint guidance | out of scope (no stable public REST) |
| Marketplace and app principal management | App metadata, permissions, app principal lifecycle | raw endpoint guidance | out of scope (Graph-preferred) |
| Content Center / Syntex | Model listing/publication and content center integration | explicitly out of scope | no stable on-prem REST surface |
| Migration / mount / large operation APIs | Only wrap if a real automation use case appears | explicitly out of scope | deferred until use case appears |

**Delivered (18 new tools, 256 → 274):**

- `src/client/customactions.rs` — `get_web_custom_actions`, `get_site_custom_actions`, `add_web_custom_action`, `delete_web_custom_action`, `add_site_custom_action`, `delete_site_custom_action`
- `src/client/workflows.rs` — `get_workflow_templates`, `get_list_workflow_associations`, `get_list_item_workflow_instances`, `get_web_workflow_instances`, `terminate_workflow_instance`, `start_list_item_workflow`
- `src/client/analytics.rs` — `get_site_usage`, `get_audit_settings`, `set_audit_settings`, `set_audit_settings_full`, `declare_item_as_record`, `undeclare_item_from_record`, `get_item_record_status`

Acceptance criteria:

- Each long-tail domain has a decision: wrapper now, raw endpoint guidance, or explicitly out of scope. ✅
- Wrappers are added only when they serve repeated real workflows. ✅
- The parity matrix remains honest about domains intentionally left uncovered. ✅

### Milestone 27 — v3 Release Correctness (v3.1.0)

**Goal:** Align implementation, safety model, and public documentation before treating v3 as settled. No new feature scope — only correctness, protocol accuracy, and documentation truth.

| Task | Area | Status |
|------|------|--------|
| Fix `sp_execute_batch` read-only bypass | `src/server.rs` | ✅ done |
| Add ChangeSet wrapping for batch write ops | `src/client/batch.rs` | ✅ done |
| Correct batch SP compat claim (SP 2013 → SP 2016+/Online) | `batch.rs`, `server.rs`, docs | ✅ done |
| Remove "atomic/best-effort batch modes" overclaim | `ROADMAP.md` | ✅ done |
| Correct M25 overclaims (checksum upload, streaming, zip download, persisted sessions, version bulk ops) | `ROADMAP.md`, `CHANGELOG.md` | ✅ done |
| Refresh `README.md` for v3 (274 tools, cert/device-code auth, 138 guarded writes, batch status) | `README.md` | ✅ done |
| Refresh `PARITY.md` for v3 | `PARITY.md` | ✅ done |
| Regenerate `TOOLS.md` from 274 tool definitions | `TOOLS.md` | ✅ done |

Acceptance criteria:

- `sp_execute_batch` with any write op is blocked in read-only mode.
- Batch write ops use ChangeSet envelopes per Microsoft's documented format.
- All public docs report consistent tool counts and version numbers.
- No doc section still calls a completed feature "deferred" or "a gap".
- M25 roadmap and changelog describe only what is actually implemented.

### Milestone 28 — Connection Pool Tuning ✅ (v3.2.0)

**Goal:** Expose connection pool and TCP keep-alive knobs to operators without requiring code changes.

| Task | File | Status |
|------|------|--------|
| Add `max_connections` field to `Config` | `src/config.rs` | ✅ done |
| Add `keep_alive_secs` field to `Config` | `src/config.rs` | ✅ done |
| Parse `SHAREPOINT_MAX_CONNECTIONS` env var | `src/config.rs` | ✅ done |
| Parse `SHAREPOINT_KEEP_ALIVE_SECS` env var | `src/config.rs` | ✅ done |
| Wire `pool_max_idle_per_host` into ClientBuilder | `src/client/mod.rs` | ✅ done |
| Wire `tcp_keepalive` into ClientBuilder | `src/client/mod.rs` | ✅ done |
| Add 2 new config tests | `src/config.rs` | ✅ done |

Acceptance criteria:

- Operators can cap idle connections per host without modifying code. ✅
- Operators can set TCP keep-alive or disable it entirely via env vars. ✅
- Default values (reqwest pool default, 90s keep-alive) are preserved when vars are unset. ✅

### Milestone 29 — Power Automate HTTP Trigger Integration ✅ (v3.2.0)

**Goal:** Add a first-class MCP tool that triggers Power Automate flows configured with an "HTTP request received" trigger, without SharePoint authentication headers interfering with the self-authenticating SAS token URL.

| Task | File | Status |
|------|------|--------|
| Create `src/client/flows.rs` with `trigger_flow` | `src/client/flows.rs` | ✅ done |
| Wire `pub mod flows` into `src/client/mod.rs` | `src/client/mod.rs` | ✅ done |
| Add `TriggerFlowParams` struct | `src/server.rs` | ✅ done |
| Add `sp_trigger_flow` MCP tool | `src/server.rs` | ✅ done |
| Guard `sp_trigger_flow` with `guard_write!` | `src/server.rs` | ✅ done |
| Add 3 wiremock tests | `src/client/flows.rs` | ✅ done |

**Design note:** `trigger_flow` calls `send_with_retry` directly (for 429/503 resilience) but deliberately skips `apply_auth` — trigger URLs are self-authenticating via the embedded SAS token. Adding SharePoint auth headers would likely cause 403 responses from Power Automate.

Acceptance criteria:

- `sp_trigger_flow` POSTs JSON to any Power Automate HTTP trigger URL and returns status + body. ✅
- No SharePoint authentication headers are added to the flow trigger request. ✅
- Blocked in read-only mode; 4xx/5xx responses surface as `SpError::Http`. ✅
- 202 Accepted (no body) and 200 with JSON body are both handled correctly. ✅

### Milestone 30 — Documentation Alignment (v3.3.0)

**Goal:** Make every public doc file consistent with the current v3.2.0 codebase. No implementation changes — only documentation truth.

| Task | File | Status |
|------|------|--------|
| Fix tool count to 275 in README tool index section | `README.md` | ✅ done |
| Add `AuthMode::Certificate` as first-class auth row with env vars | `README.md` | ✅ done |
| Update read-only guard count to 140 | `README.md` | ✅ done |
| Add Power Automate row to Python parity table | `README.md` | ✅ done |
| Update library version snippets to `3.2` | `README.md` | ✅ done |
| Add `max_connections` / `keep_alive_secs` to Config struct example | `README.md` | ✅ done |
| Update header to v3.2.0 / 275 tools | `PARITY.md` | ✅ done |
| Update certificate auth row to first-class `AuthMode::Certificate` | `PARITY.md` | ✅ done |
| Move Power Automate out of "Out of Scope" to its own classification | `PARITY.md` | ✅ done |
| Soften Modern Pages, Taxonomy Field, App Catalog, CDN, External User labels | `PARITY.md` | ✅ done |
| Update read-only guard count in legacy milestone text | `ROADMAP.md` | ✅ done |
| Fix M27 acceptance criteria to reference actual v3.2.0/275 | `ROADMAP.md` | ✅ done |
| Fix migration count and Config literal note | `TOOLS.md` | ✅ done |

Acceptance criteria:

- Every doc file reports v3.2.0 and 275 tools where a count is stated.
- `AuthMode::Certificate` is described as first-class in README and PARITY.
- Power Automate is documented as a cloud convenience integration, not "out of scope".
- Guard count is 140 everywhere it is stated as a specific number.
- Library version snippets in README reference `3.2`.
- TOOLS.md migration guide covers all Config fields through v3.2.

---

### Deferred or Explicitly Out of Scope

- Full Microsoft Graph parity beyond SharePoint-related convenience workflows.
- Outlook, Teams, Planner, OneNote, Bookings, Intune, Education, and other non-SharePoint modules.
- Generating wrappers for every obscure SharePoint Online internal endpoint.
- Browser automation or UI scraping as a substitute for official REST endpoints.
- Storing secrets or long-lived tokens outside user-provided configuration without an explicit secure storage design.

---

## Parking Lot

These are genuine improvements, but they should not displace the parity milestones above:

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
| 15 — Microsoft REST Protocol Alignment | v1.9.0 | ✅ done |
| 16 — Reliability, Observability, and Production Parity | v2.0.0 | ✅ done |
| 17 — Parity Review and v2.1 Release | v2.1.0 | ✅ done |
| 18 — Model-Ready Resolution and Handles | v2.2.0 | ✅ |
| 19 — Model-Ready Content and Search Cards | v2.3.0 | ✅ |
| 20 — Safe Workflow Planning and Explanations | v2.4.0 | ✅ |
| 21 — Auth Completion | v2.5.0 | ✅ |
| 22 — Deep Taxonomy and Managed Metadata | v2.6.0 | ✅ |
| 23 — Advanced Content, Pages, and Publishing | v2.7.0 | ✅ |
| 24 — Tenant Admin and SharePoint Online Services | v2.8.0 | ✅ |
| 25 — Advanced File, Batch, and Bulk Operations | v2.9.0 | ✅ |
| 26 — Long-Tail SharePoint Domain Coverage | v3.0.0 | ✅ |
| 27 — v3 Release Correctness | v3.1.0 | ✅ |
| 28 — Connection Pool Tuning | v3.2.0 | ✅ |
| 29 — Power Automate HTTP Trigger | v3.2.0 | ✅ |
| 30 — Documentation Alignment | v3.3.0 | ✅ |

**Historical estimate through v1.0:** ~4–5 weeks of focused work.

**Estimated parity program after v1.8: ~6–12 months of focused work, depending on SharePoint Online/on-prem test access, tenant-admin permissions, Microsoft REST compatibility testing, model-assistive workflow depth, extraction dependencies, and how much long-tail coverage is intentionally deferred.**
