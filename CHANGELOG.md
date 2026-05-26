# Changelog

All notable changes to this project are documented here.

---

## [3.3.0] — Documentation Alignment

### Changed

- `README.md`: corrected tool count to 275 in tool index section; updated `AuthMode::Certificate` as first-class auth row with its three env vars (`SHAREPOINT_CERTIFICATE_PEM`/`SHAREPOINT_CERTIFICATE_PATH`, `SHAREPOINT_CERTIFICATE_THUMBPRINT`); updated read-only guard count to 140; added Power Automate row to Python parity table; updated library version snippets to `3.2`; added `max_connections`/`keep_alive_secs` fields to the Config struct example.
- `PARITY.md`: updated header to v3.2.0 / 275 tools; updated certificate auth row to reflect first-class `AuthMode::Certificate`; moved Power Automate from "Intentionally Out of Scope" to its own section classified as a cloud convenience integration; softened `Site Pages CRUD`, `App catalog`, `CDN`, `External user management`, and `Taxonomy field helpers` from "Full" to "Basic" with accurate notes on what is and is not covered.
- `ROADMAP.md`: updated read-only guard count from 93 to 140 in the legacy milestone section; removed brittle version number from M27 acceptance criteria; added M30 milestone.
- `TOOLS.md`: updated migration guide tool count to 183 → 275 and version range to v2.2–v3.2; added `max_connections` and `keep_alive_secs` to the Config literal migration note; fixed `<Field>` and `<View>` inline HTML warnings; fixed pipe-in-table-cell issue in `sp_get_user_by_login` row; added trailing newline.
- Version bumped to 3.3.0.

---

## [3.2.0] — Connection Pool Tuning and Power Automate Integration

### Added

- **Connection pool tuning (M28)** — two new `Config` fields and environment variables:
  - `max_connections` / `SHAREPOINT_MAX_CONNECTIONS` — cap on idle connections per host (`pool_max_idle_per_host`). Default `0` (reqwest default, typically unlimited).
  - `keep_alive_secs` / `SHAREPOINT_KEEP_ALIVE_SECS` — TCP keep-alive interval in seconds. Default `90`. Set to `0` to disable keep-alive.
- **`src/client/flows.rs`** — new module with `SharePointClient::trigger_flow`:
  - Accepts the full Power Automate HTTP trigger webhook URL and an optional JSON payload.
  - Does NOT add SharePoint auth headers — trigger URLs are self-authenticating via embedded SAS token.
  - Returns `(status, body)` on 2xx; `SpError::Http` on any other status.
- **`sp_trigger_flow` MCP tool (275th tool)** — trigger a Power Automate flow via its HTTP request trigger URL. Blocked in read-only mode.
- **5 new tests** — 2 config pool tests (`from_env_pool_defaults`, `from_env_pool_tuning`) and 3 `flows.rs` tests (`trigger_flow_posts_and_returns_202`, `trigger_flow_returns_json_body_on_200`, `trigger_flow_returns_err_on_403`). Total: 180 passing tests.

### Changed

- `src/client/mod.rs`: applies `pool_max_idle_per_host` when `max_connections > 0`; applies `tcp_keepalive` based on `keep_alive_secs`.
- Version bumped to 3.2.0.

---

## [3.1.0] — v3 Release Correctness

### Fixed

- **`sp_execute_batch` read-only bypass** — batches containing any write op (`post`, `patch`, `delete`) now trigger the `guard_write!` check before any HTTP call is made. All-GET batches are still permitted in read-only mode.
- **Batch ChangeSet protocol** — write operations in `execute_batch` are now wrapped in a `--changeset` envelope per Microsoft's batch specification. GET operations remain as top-level batch parts. This is required for SharePoint Online and SP 2016+ to accept write operations in a batch request.
- **Batch SP version claim** — corrected from "SP 2013+" to "SP 2016+ / SharePoint Online" in `batch.rs` module doc, `execute_batch` doc comment, and `sp_execute_batch` tool description.
- **M25 roadmap/changelog accuracy** — removed claims about checksum upload, streaming download API, folder zip export, file-version bulk operations, and atomic batch mode; these were not implemented. Updated language to match what exists: resumable session state returned to caller, folder-mirror download, per-subrequest batch results, delete-all file versions.

### Changed

- `README.md` refreshed for v3.0.0: 274 tools, certificate auth and device-code helpers, 138 guarded write tools, batch as SP 2016+/Online.
- `PARITY.md` refreshed for v3.0.0: auth, batch, taxonomy, pages, tenant admin, workflows, custom actions, analytics, and model-assistive tools all marked current.
- `TOOLS.md` regenerated from the 274 current tool definitions.
- Version bumped to 3.1.0.

---

## [3.0.0] — Long-Tail SharePoint Domain Coverage

### Added

- **`src/client/customactions.rs`** — new module with 6 client methods for web- and site-scoped user custom actions:
  - `get_web_custom_actions` / `get_site_custom_actions` — list custom actions at web or site collection scope.
  - `add_web_custom_action` / `add_site_custom_action` — inject ScriptLink, ribbon buttons, ECB items, or SPFx app customizers.
  - `delete_web_custom_action` / `delete_site_custom_action` — remove by GUID.
- **`src/client/workflows.rs`** — new module with 6 client methods for classic SharePoint workflow management:
  - `get_workflow_templates` — list SP 2010 workflow templates on the web.
  - `get_list_workflow_associations` — list workflow associations (with subscription GUIDs) for a list.
  - `get_list_item_workflow_instances` / `get_web_workflow_instances` — inspect running/completed instances.
  - `terminate_workflow_instance` — cancel a running instance via SP 2013 workflow interop.
  - `start_list_item_workflow` — start a workflow on a list item by association GUID.
- **`src/client/analytics.rs`** — new module with 7 client methods for site analytics, audit, and records compliance:
  - `get_site_usage` — bandwidth, hits, storage, and visit statistics.
  - `get_audit_settings` / `set_audit_settings` / `set_audit_settings_full` — read and update the audit event bitmask and log trimming retention period.
  - `declare_item_as_record` / `undeclare_item_from_record` — in-place records management without moving items to a Records Center.
  - `get_item_record_status` — check whether an item is currently declared as a record.
- **18 new MCP tools** (256 → 274): `sp_get_web_custom_actions`, `sp_get_site_custom_actions`, `sp_add_web_custom_action`, `sp_delete_web_custom_action`, `sp_add_site_custom_action`, `sp_delete_site_custom_action`, `sp_get_workflow_templates`, `sp_get_list_workflow_associations`, `sp_get_list_item_workflow_instances`, `sp_get_web_workflow_instances`, `sp_terminate_workflow_instance`, `sp_start_list_item_workflow`, `sp_get_site_usage`, `sp_get_audit_settings`, `sp_set_audit_settings`, `sp_declare_item_as_record`, `sp_undeclare_item_from_record`, `sp_get_item_record_status`.
- **9 new tests** in the three new modules: 3 in `customactions.rs`, 3 in `workflows.rs`, 3 in `analytics.rs`.

### Changed

- `src/client/mod.rs`: added `pub mod analytics`, `pub mod customactions`, `pub mod workflows`.
- `src/server.rs`: 8 new param structs for M26 operations (`AddCustomActionParams`, `CustomActionIdParam`, `WorkflowAssociationsParams`, `WorkflowInstancesParams`, `TerminateWorkflowParams`, `StartWorkflowParams`, `SetAuditSettingsParams`, `RecordManagementParams`).
- Version bumped to 3.0.0.

---

## [2.9.0] — Advanced File, Batch, and Bulk Operations

### Added

- **`src/client/batch.rs`** — new module with OData `/_api/$batch` support:
  - `BatchOp` enum: `Get`, `Post`, `Patch`, `Delete`.
  - `BatchBuilder` — fluent builder for composing operation sequences.
  - `BatchResult` — per-operation result with `index`, `status`, `body`, `ok`.
  - `SharePointClient::execute_batch(ops)` — multipart/mixed batch request; GET ops are top-level parts, write ops are grouped in a ChangeSet envelope per Microsoft's specification. SP 2016+ / SharePoint Online.
- **`src/client/files.rs`** additions:
  - `delete_all_file_versions` — deletes all non-current versions in one call (SP 2013+).
  - `download_file_to_path` — writes file bytes to a local path, creating parent dirs automatically.
  - `download_folder_to_directory` — recursively downloads a folder tree to a local directory, returns per-file results.
- **7 new MCP tools** (249 → 256): `sp_execute_batch`, `sp_start_upload_session`, `sp_upload_session_chunk`, `sp_finish_upload_session`, `sp_delete_all_file_versions`, `sp_download_file_to_path`, `sp_download_folder_to_directory`.
- **5 new tests** in `batch.rs`: `extract_boundary_parses_quoted`, `extract_boundary_parses_unquoted`, `parse_batch_response_single_ok`, `parse_batch_response_mixed_status`, `batch_builder_accumulates_ops`.

### Changed

- `src/client/mod.rs`: added `pub mod batch`.
- `src/server.rs`: 7 new param structs for M25 operations (`StartUploadSessionParams`, `UploadSessionChunkParams`, `FinishUploadSessionParams`, `BatchExecuteParams`, `DownloadFileToPathParams`, `DownloadFolderParams`).
- Version bumped to 2.9.0.

---

## [2.8.0] — Tenant Admin and SharePoint Online Services

### Added

- **`src/client/admin.rs`** — new module with 14 client methods for SPO tenant admin and site-level governance:
  - **Site management** (SPO only): `create_modern_site` (team/communication/group sites via `SPSiteManager/Create`), `list_deleted_sites`, `restore_deleted_site`, `permanently_delete_site`.
  - **Tenant settings** (SPO only): `get_tenant_properties` (full admin tenant object), `get_tenant_sharing_settings` (key policy fields extracted).
  - **App catalog**: `list_tenant_apps`, `get_tenant_app`, `deploy_tenant_app` (with `skip_feature_deployment`), `retract_tenant_app`.
  - **Themes**: `get_tenant_theme_options`, `apply_theme_to_site`.
  - **CDN** (SPO only): `get_cdn_origins`, `add_cdn_origin`.
  - **External users** (SPO only): `get_external_users` (paginated, filterable), `remove_external_users`.
  - **Storage/reports**: `get_site_storage_metrics`, `get_site_governance_report`.
- **Admin URL routing**: `admin_api()`, `admin_get()`, `admin_post()` helpers on `SharePointClient` — automatically derive the `{tenant}-admin.sharepoint.com/_api` URL for SPO; fall back to the configured `site_url` for on-premises.
- **16 new MCP tools** (233 → 249): `sp_create_modern_site`, `sp_list_deleted_sites`, `sp_restore_deleted_site`, `sp_permanently_delete_site`, `sp_get_tenant_properties`, `sp_get_tenant_sharing_settings`, `sp_list_tenant_apps`, `sp_get_tenant_app`, `sp_deploy_tenant_app`, `sp_retract_tenant_app`, `sp_get_tenant_theme_options`, `sp_apply_theme_to_site`, `sp_get_cdn_origins`, `sp_add_cdn_origin`, `sp_get_external_users`, `sp_remove_external_users`, `sp_get_site_storage_metrics`, `sp_get_site_governance_report`.
- **6 new tests** in `admin.rs`: `list_tenant_apps_returns_vec`, `get_tenant_app_returns_item`, `get_tenant_theme_options_returns_value`, `get_site_storage_metrics_returns_value`, `admin_api_derives_admin_url_for_spo`, `admin_api_falls_back_for_on_prem`.

### Changed

- `src/client/mod.rs`: added `pub(crate) admin_api()`, `admin_get()`, `admin_post()` helpers; added `pub mod admin`.
- `src/server.rs`: 10 new param structs for M24 admin operations.
- Version bumped to 2.8.0.

---

## [2.7.0] — Advanced Content, Pages, and Publishing

### Added

- **`src/client/pages.rs`** — expanded from 4 to 19 client methods covering modern pages, wiki/classic pages, document sets, and content approval:
  - **Modern page reads**: `get_page` (full metadata including CanvasContent1, PromotedState), `get_page_canvas_content` (parsed JSON), `list_page_web_parts` (extracts webPartData from canvas sections).
  - **Modern page writes**: `update_page` (PATCH any fields), `update_page_canvas_content` (replace canvas sections).
  - **Page lifecycle**: `promote_page_as_news` (PromotedState=1), `demote_page_from_news` (PromotedState=0), `copy_page` (duplicate canvas + title into new draft).
  - **Page comments**: `get_page_comments`, `add_page_comment`, `delete_page_comment` — SP 2019+ / Online.
  - **Wiki pages**: `create_wiki_page` (AddTemplateFile type 1 + WikiField init), `update_wiki_page` (PATCH WikiField) — all SP versions.
  - **Classic pages**: `create_web_part_page` (AddTemplateFile type 0) — all SP versions.
  - **Document sets**: `create_document_set` (folder creation), `get_document_set_contents` (list files in set) — SP 2010+ with Document Set feature.
  - **Content approval**: `get_content_approval_report` (pending/approved/rejected counts + item lists) — SP 2010+.
- **19 new MCP tools** (214 → 233): `sp_get_page`, `sp_update_page`, `sp_get_page_canvas_content`, `sp_update_page_canvas_content`, `sp_list_page_web_parts`, `sp_get_page_comments`, `sp_add_page_comment`, `sp_delete_page_comment`, `sp_promote_page_as_news`, `sp_demote_page_from_news`, `sp_copy_page`, `sp_create_wiki_page`, `sp_update_wiki_page`, `sp_create_web_part_page`, `sp_create_document_set`, `sp_get_document_set_contents`, `sp_get_content_approval_report`.
- **5 new tests** in `pages.rs`: `get_page_returns_item`, `list_page_web_parts_parses_canvas`, `get_page_comments_returns_list`, `get_content_approval_report_returns_counts`, `promote_page_as_news_patches_field`.

### Changed

- `src/client/pages.rs`: existing `get_site_pages`, `create_site_page`, `get_page_liked_by`, `like_page`, `unlike_page` retained unchanged; new methods added alongside them.
- `src/server.rs`: 10 new param structs added for M23 page operations.
- Version bumped to 2.7.0.

---

## [2.6.0] — Deep Taxonomy and Managed Metadata

### Added

- **`src/client/taxonomy.rs`** — expanded from 5 to 17 client methods covering the full SharePoint REST v2.1 term store surface:
  - **Term store**: `get_term_store` — term store info, language tags.
  - **Term group CRUD**: `get_term_group`, `create_term_group`, `update_term_group`, `delete_term_group`.
  - **Term set CRUD**: `get_term_set`, `create_term_set`, `update_term_set`, `delete_term_set`.
  - **Term CRUD**: `get_term`, `update_term` (rename labels, change descriptions, deprecate/re-enable), `create_child_term` (hierarchical creation), `get_term_children`, `get_term_relations`.
  - **Search**: `search_terms(label, set_id, language_tag)` — POSTs to `/v2.1/termstore/searchTerm`.
  - **Taxonomy field helpers**: `create_taxonomy_field(list_title, field_title, set_id, allow_multiple, required)` — creates a `TaxonomyFieldType` / `TaxonomyFieldTypeMulti` column and best-effort term-set wiring via PATCH; `get_list_taxonomy_fields(list_title)` — lists existing MM columns via v1 REST (SP 2013+ compatible).
- **14 new MCP tools** (200 → 214): `sp_search_terms`, `sp_get_term`, `sp_get_term_set`, `sp_get_term_children`, `sp_create_term_group`, `sp_update_term_group`, `sp_delete_term_group`, `sp_create_term_set`, `sp_update_term_set`, `sp_delete_term_set`, `sp_update_term`, `sp_create_child_term`, `sp_create_taxonomy_field`, `sp_get_list_taxonomy_fields`.
- **Version compatibility** documented on every method and tool description: v2.1 endpoint methods (SP 2019+ / Online), field creation (SP 2013+).
- **6 new tests** in `taxonomy.rs`: `get_term_store_groups_returns_vec`, `create_term_group_posts_display_name`, `get_term_set_returns_value`, `get_terms_returns_vec`, `get_term_children_returns_vec`, `search_terms_posts_label`.

### Changed

- `src/client/taxonomy.rs`: existing `get_term_store_groups`, `get_term_sets`, `get_terms`, `create_term`, `delete_term` retained unchanged; new methods added alongside them.
- `src/server.rs`: 11 new param structs added (`SearchTermsParams`, `CreateTermGroupParams`, `UpdateTermGroupParams`, `CreateTermSetParams`, `UpdateTermSetParams`, `GetTermParams`, `UpdateTermParams`, `CreateChildTermParams`, `GetTermChildrenParams`, `CreateTaxonomyFieldParams`).
- Version bumped to 2.6.0.

---

## [2.5.0] — Auth Completion

### Added

- **`AuthMode::Certificate`** — Azure AD app-only authentication using certificate client assertion (RS256 JWT). Instead of transmitting a client secret, signs a short-lived JWT with an RSA private key. The assertion is exchanged for a bearer token via the `client_credentials` grant and cached with the same expiry logic as `AuthMode::AzureAd`. Requires the new `cert-auth` Cargo feature (enabled by default).
- **`cert-auth` Cargo feature** (default-on) — gates `jsonwebtoken` v9 as an optional dependency. Disable with `default-features = false` to trim binary size when certificate auth is not needed. When disabled, attempting to use `AuthMode::Certificate` returns a clear compile-time–friendly runtime error with remediation instructions.
- **`src/device_code.rs`** — standalone Azure AD Device Authorization (device code) flow helpers:
  - `DeviceCodeFlow` struct — `user_code`, `verification_uri`, `device_code`, `expires_in`, `interval`, `message`.
  - `begin_device_code_flow(tenant_id, client_id, scope, authority)` — starts the flow and returns a `DeviceCodeFlow` whose `user_code` and `verification_uri` should be displayed to the user.
  - `poll_device_code_token(flow)` — polls the token endpoint; returns `Ok(None)` while pending, `Ok(Some(token))` when the user completes auth, and `Err` when expired or declined. Does not require a `SharePointClient` instance — intended for bootstrapping interactive sessions.
- **`aad_error_hint(body)` pub(crate) helper** in `device_code.rs` — classifies AADSTS error codes (`AADSTS700016`, `AADSTS7000215`, `AADSTS700082`, `AADSTS65001`, `AADSTS70011`, `AADSTS900023`, `AADSTS53003`, `AADSTS50053`) into human-readable remediation hints.
- **Auth diagnostics** — `resolve_azure_token` now appends an `aad_error_hint` to the error message when an AADSTS code is recognised in the response body, making common Azure AD misconfigurations immediately actionable.
- **NTLM documentation** — `AuthMode` doc comment now explains the three practical options for NTLM / Windows Integrated Auth on SharePoint On-Premises (Basic if IIS allows it, Cookie with a pre-authenticated session, or a custom `TokenProvider` backed by SSPI / `reqwest-ntlm`).
- **New environment variables**: `SHAREPOINT_CERTIFICATE_PEM` (inline PEM), `SHAREPOINT_CERTIFICATE_PATH` (path to PEM file), `SHAREPOINT_CERTIFICATE_THUMBPRINT` (`x5t` value).
- **9 new tests**: `from_env_certificate_auth`, `from_env_certificate_missing_thumbprint_errors`, `from_env_certificate_takes_priority_over_secret`, `from_env_azure_ad_missing_secret_errors_with_hint`, `begin_device_code_flow_parses_response`, `poll_device_code_token_returns_none_when_pending`, `poll_device_code_token_returns_token_when_authorized`, `poll_device_code_token_errors_on_declined`, `aad_error_hint_classifies_known_codes`.

### Changed

- `src/config.rs`: `AuthMode` priority order updated to Bearer → Cookie → Basic → Certificate/AzureAd (detected by `SHAREPOINT_TENANT_ID`). When `SHAREPOINT_TENANT_ID` is set, `SHAREPOINT_CERTIFICATE_PEM` / `SHAREPOINT_CERTIFICATE_PATH` triggers certificate auth; otherwise `SHAREPOINT_CLIENT_SECRET` triggers client-secret auth with a clearer error when neither credential is present.
- `src/client/mod.rs`: `apply_auth` handles `Certificate` variant; `audit()` logs the client ID for cert auth; `resolve_azure_token` injects AADSTS diagnostic hints.
- `src/lib.rs`: exports `DeviceCodeFlow`, `begin_device_code_flow`, `poll_device_code_token`.
- Version bumped to 2.5.0.

---

## [2.4.0] — Safe Workflow Planning and Explanations

### Added

- **`src/client/planner.rs`**: new module providing schema-aware planning, validation, permission inspection, and content health tools.
  - `FieldSchema` / `ListSchema` — structured field metadata with type name, choices, lookup info, required flag, read-only flag, and a plain-English value hint. `ListSchema.to_json(include_read_only)` separates writable fields from system/computed fields.
  - `ValidationResult` / `ValidationIssue` — client-side validation of a proposed field payload. Checks choice membership, boolean type, required-but-null, read-only field writes, and (on create) missing required fields.
  - `ItemUpdatePreview` / `FieldDiff` — before/after diff for a proposed item update with risk assessment (LOW / MEDIUM / HIGH) and a `confirmation_text` the agent can show to the user before applying.
  - `PermissionSummary` / `RoleAssignment` — full role assignment listing for a list or the site web: principal name, login, type (User / SecurityGroup / SharePointGroup), and role names.
  - `AccessExplanation` — decoded effective base permissions for a specific login, with convenience flags `can_read`, `can_write`, `can_delete`, `can_manage` and a plain-English `note`.
  - `ChangesDigest` / `ChangeEntry` — change log summary: total count plus per-type counts (adds, updates, deletes, other), most recent entries with timestamps and item IDs, and the last change token for incremental polling.
  - `decode_base_permissions(high, low)` — decodes SharePoint's 64-bit `High`/`Low` base-permission mask into 34 named permission strings.
  - `SYSTEM_INTERNAL_NAMES` constant — list of 27 system field names treated as read-only regardless of `ReadOnlyField`.
- **Client methods on `SharePointClient`**: `describe_list`, `validate_item_fields`, `preview_item_update`, `get_permission_summary`, `explain_access`, `get_changes_digest`, `stale_content_report`.
- **7 new MCP tools** (193 → 200): `sp_describe_list_for_model`, `sp_validate_item_fields`, `sp_preview_item_update`, `sp_permission_summary`, `sp_explain_access`, `sp_changes_digest`, `sp_stale_content_report`.
- **10 new tests** in `src/client/planner.rs`: `field_type_name_known_values`, `decode_base_permissions_full_mask`, `decode_base_permissions_read_only`, `decode_base_permissions_empty_mask`, `permission_summary_note_levels`, `field_hint_choice`, `field_hint_lookup`, `describe_list_shapes_fields` (wiremock), `validate_item_fields_catches_bad_choice` (wiremock).

### Changed

- `src/client/mod.rs`: added `pub mod planner`.
- `src/server.rs`: added `DescribeListParams`, `ValidateItemFieldsParams`, `PreviewItemUpdateParams`, `PermissionSummaryParams`, `ExplainAccessParams`, `ChangesDigestParams`, `StaleContentReportParams` parameter structs.
- Version bumped to 2.4.0.

---

## [2.3.0] — Model-Ready Content and Search Cards

### Added

- **`src/client/cards.rs`**: new module with five content-card types and five client methods.
  - `SearchCard` — title, resource_type, server-relative url, extension, author, modified, HTML-stripped highlights, handle, next_tool, next_hint.
  - `FileCard` — name, title, size_bytes, author, modified, version, version_count, checked_out_by, approval_status, wopi_view_url, recent_versions.
  - `FolderCard` — file_count, subfolder_count, total_size_bytes, stale_count (files not modified in N days), checked_out_count, recent_files (sorted by modified desc).
  - `TextExtract` — supported flag, extension, text content, truncated flag, char_count. Returns `supported=false` for binary formats (docx, pdf, xlsx, …) without making a network call.
  - `TextChunk` — chunk_index, total_chunks, char_start, char_end, text. Enables incremental reading of large files within context window budgets.
- **Client methods on `SharePointClient`**: `search_cards`, `get_file_card`, `get_folder_card`, `extract_text`, `get_text_chunks`.
- **5 new MCP tools** (188 → 193): `sp_search_cards`, `sp_get_file_card`, `sp_get_folder_card`, `sp_extract_text`, `sp_get_text_chunks`.
- **16 new tests** in `src/client/cards.rs`: helper unit tests (strip_html, is_text_extractable, moderation_label, parse_sp_timestamp), search_cards (shaped results, empty results), extract_text (unsupported skips network, reads plain text, truncates), get_text_chunks (first/second chunk, last chunk smaller, out-of-range error, unsupported type error).
- **`is_text_extractable(ext)` public helper** — 33 supported plain-text extensions listed in `TEXT_EXTENSIONS`.

### Changed

- `src/client/mod.rs`: added `pub mod cards`.
- `src/server.rs`: added `SearchCardsParams`, `FileCardParams`, `FolderCardParams`, `ExtractTextParams`, `TextChunkParams` parameter structs; imported `cards::is_text_extractable`.
- Version bumped to 2.3.0.

---

## [2.2.0] — Model-Ready Resolution and Handles

### Added

- **Resource handle system** (`src/client/resolver.rs`): opaque `spx:<base64url-json>` handles encode a resource type and primary value (plus optional secondary value for `item` handles). Public API: `make_handle(type, value)`, `make_handle2(type, value, value2)`, `parse_handle(handle) -> Option<(type, value, Option<value2>)>`. Supported types: `web`, `list`, `list-id`, `item`, `file`, `folder`, `user`, `user-id`, `group`, `group-id`.
- **`Candidate` struct**: returned by all resolver methods. Fields: `handle`, `resource_type`, `title`, `url`, `confidence` (0.0–1.0), `next_tool`, `next_hint`. Confidence bands: 1.0 = exact, 0.85 = prefix match, 0.7 = substring, 0.6 = all words, 0.25–0.55 = partial word, 0.0 = no match.
- **`similarity(query, candidate) -> f64`**: case-insensitive multi-band scoring function.
- **`resolve_lists(query, max)`**: scans all site lists and returns ranked `Candidate` objects.
- **`resolve_files(query, max)`**: runs a KQL search and returns ranked file candidates with server-relative URLs and handles.
- **`resolve_users_or_groups(query, max)`**: queries the People Picker service and returns ranked user/group candidates.
- **`inspect_handle(handle)`**: decodes an `spx:` handle and fetches live metadata from SharePoint for the referenced resource.
- **5 new MCP tools** (183 → 188): `sp_resolve_target` (cross-type ranked search), `sp_resolve_list`, `sp_resolve_file`, `sp_resolve_user_or_group`, `sp_inspect_handle`.
- **18 new tests** in `src/client/resolver.rs`: handle round-trips (single value, two-value, special characters), similarity scoring (exact, prefix, substring, all-words, partial, no match), `extract_server_relative`, `resolve_lists` (ranking, max truncation), and `inspect_handle` (wiremock list fetch, invalid handle rejection).

### Changed

- `src/client/mod.rs`: added `pub mod resolver`.
- `src/server.rs`: imported `resolver::parse_handle`; added `ResolveTargetParams`, `ResolveQueryParams`, `InspectHandleParams` parameter structs.
- Version bumped to 2.2.0.

---

## [2.1.0] — Parity Review and v2.1 Release

### Added

- **`PARITY.md`**: domain-by-domain comparison against `Office365-REST-Python-Client 2.6.x` with coverage levels (Full / Basic / Partial / Raw / Deferred), SP version notes, and an ordered list of remaining high-value gaps.
- **`TOOLS.md`**: complete tool index — all 183 `sp_*` tools organised by domain with R/W status, minimum SP version (`SP 2013+` / `SP 2016+ / Online` / `SP 2019+ / Online` / `Online only`), and description. Includes the v1→v2 migration guide and environment variable reference.
- **Version annotations** on all SP version–sensitive tools. The four webhook tools (`sp_get_list_subscriptions`, `sp_add_list_subscription`, `sp_update_list_subscription`, `sp_delete_list_subscription`) now explicitly state "Requires SP 2016+ or SharePoint Online" in their descriptions.
- **Production and security notes** in README: concurrency tuning, audit log setup, credential hygiene, read-only safety mode, and a summary of v1→v2 migration steps.
- **Tool name stability guarantee**: all 183 `sp_*` tool names are frozen for the v2.x release series and documented in TOOLS.md.

### Changed

- README updated: new [TOOLS.md](TOOLS.md) and [PARITY.md](PARITY.md) links, `SHAREPOINT_MAX_CONCURRENT` and `SHAREPOINT_AUDIT_LOG` added to env var table, library example includes `max_concurrent`/`audit_log` fields, Docker tag updated to v2.1.0, library version references updated to 2.1.
- Version bumped to 2.1.0.

---

## [2.0.0] — Reliability, Observability, and Production Parity

### Added

- **Structured OData error parser** (`src/error.rs`): new `SpError::OData { status, code, message }` variant. When SharePoint returns a JSON error body in the form `{"error":{"code":"...","message":{"value":"..."}}}`, the client now parses it into a richer variant with the extracted code and message. Raw `SpError::Http` is still returned for non-OData error bodies. Helper methods on `SpError`: `is_precondition_failed()`, `is_throttled()`, `is_forbidden()`, `is_not_found()`, `odata_code()`. Public `extract_odata_error(body)` function for callers that need to parse error bodies themselves.
- **OData query validator** (`src/odata_validator.rs`): lightweight client-side validation for OData query parameters before they are sent to SharePoint. `validate_filter` checks for blank values and unbalanced single quotes (including `''` escape sequences). `validate_select` and `validate_expand` check for blank or empty field names and unexpected characters. `validate_orderby` validates field name and `asc`/`desc` direction. Top-level `validate_odata_params(filter, select, expand, orderby)` validates all four in one call. Exported as `pub mod odata_validator` from the library crate.
- **Concurrency limiter** (`src/config.rs`, `src/client/mod.rs`): `SHAREPOINT_MAX_CONCURRENT` env var (default `0` = unlimited) creates a `tokio::sync::Semaphore` on the client. All JSON-response requests (`get`, `post`, `patch`, `delete`, and all write helpers) acquire a permit before sending, capping the number of simultaneous in-flight requests to the SharePoint host. Set to a value like `4` to prevent overwhelming on-prem farms under batch workloads.
- **Audit log mode** (`src/config.rs`, `src/client/mod.rs`): `SHAREPOINT_AUDIT_LOG=true` (or `=1`) logs every write operation at `INFO` level via `tracing` with the HTTP method, full URL, and auth principal (username for Basic, client ID for AzureAd, or a mode label for other auth types). Covers `post`, `post_bytes`, `post_no_body`, `patch`, `patch_if_match`, `delete`, `delete_if_match`, `delete_override`, `merge`, `merge_if_match`, and `put_bytes`.
- **Idempotency guidance** in MCP tool descriptions: key write tools now include an "Idempotency:" sentence classifying retry safety — creates are marked NOT safe (would create duplicates), updates are marked conditionally safe (same payload is idempotent), deletes are marked safe (404 on retry = success), and ETag-gated tools explain the re-read-and-retry pattern on 412.
- 22 new tests: 10 for `SpError` helpers and `extract_odata_error`, 12 for `odata_validator` (filter, select, expand, orderby, and combined param validation).

### Changed

- Total test count: 71 → 93.
- Version bumped to 2.0.0.

### Fixed

- `SpError::Http` for OData error responses now surfaces the structured code and message directly in the error string instead of the raw JSON body, making log output and error handling significantly more readable.

---

## [1.9.0] — Microsoft REST Protocol Alignment

### Added

- **HTTP method overrides** (`merge`, `merge_if_match`, `delete_override`): `POST + X-HTTP-Method: MERGE/DELETE` helpers for SharePoint 2010/2013 farms and HTTP proxies that reject native PATCH/DELETE requests.
- **ETag-safe writes** (`patch_if_match`, `delete_if_match`, `update_item_etag`, `delete_item_etag`): optimistic-concurrency variants of update/delete that fail with HTTP 412 when a concurrent modification is detected. Read the current ETag from `__metadata.etag` in any prior `get_item` response.
- **`update_item_merge`** (`src/client/items.rs`): alias for update via the MERGE override, for on-prem compatibility.
- **`$skiptoken` paging** (`ItemQuery.skiptoken`): `ItemQuery` and `GetItemsParams` now accept an optional `$skiptoken` for opaque server-side continuation paging. `sp_get_items` exposes this as the new `skiptoken` parameter.
- **`put_bytes`** (`src/client/mod.rs`): PUT binary data to any REST endpoint (used for `$value` updates).
- **ResourcePath file/folder APIs** (`get_file_by_resource_path`, `get_folder_by_resource_path`): retrieve file and folder metadata via `GetByServerRelativePath(decodedUrl='...')`, which correctly handles file names that contain `%`, `#`, and other characters that break the standard URL-encoded endpoint.
- **File binary content update** (`update_file_binary`): replace a file's bytes in-place via the `$value` PUT endpoint, incrementing the version counter without touching metadata.
- **Attachment content download** (`get_item_attachment_content`): retrieve an item attachment's raw bytes.
- **`GetListItemChangesSinceToken`** (`get_list_items_since_token`): Microsoft's documented list incremental-sync endpoint — returns full item field data embedded in an XML string alongside the next `NewChangeToken`.
- **10 new MCP tools** (173 → 183): `sp_update_item_merge`, `sp_update_item_safe`, `sp_delete_item_safe`, `sp_get_item_attachment_content`, `sp_get_file_by_resource_path`, `sp_get_folder_by_resource_path`, `sp_update_file_content`, `sp_get_list_items_since_token`, plus `sp_get_items` gained the `skiptoken` parameter and two additional tools (confirmed by `grep -c "async fn sp_" server.rs` = 183).
- 4 new integration tests: `update_item_merge_sends_x_http_method_merge`, `delete_item_etag_sends_specific_etag`, `get_file_by_resource_path_uses_decoded_url_endpoint`, `get_list_items_since_token_returns_xml_string`.

### Changed

- Total MCP tool count: 173 → 183.
- Total test count: 67 → 71.
- Version bumped to 1.9.0.

---

## [1.8.0] — SDK Ergonomics and Generated Coverage

### Added

- **Typed model structs** (`src/model.rs`): `SpWeb`, `SpList`, `SpListItem`, `SpFile`, `SpUser`, `SpGroup`, `SpRoleDefinition`, `SpRoleAssignment` — all `#[derive(Debug, Clone, Deserialize)]` with `#[serde(rename_all = "PascalCase")]`. Re-exported from `lib.rs`.
- **`ListQueryBuilder`** (`src/builder.rs`): fluent OData query builder. Chain `.filter()`, `.select()`, `.expand()`, `.orderby()`, `.top()`, `.skip()`, then call `.execute()` for a single page or `.execute_all()` to follow all `__next` links automatically. Accessible via `client.list_query("MyList")`.
- **`SharePointClient::get_all_items`** (`src/client/items.rs`): auto-paging method that follows OData `d.__next` continuation links until every page has been fetched. `top` controls page size; defaults to 5 000.
- **`SharePointClient::parallel_get`** (`src/client/mod.rs`): issues multiple GET requests concurrently via `tokio::spawn`. Returns one `SpResult<Value>` per path in input order; individual failures do not cancel other requests.
- **`sp_get_all_items`** MCP tool: wraps `get_all_items` with the same OData parameters as `sp_get_items` plus an optional `page_size`. Returns all items regardless of list size — tool #173.
- **`examples/permissions_audit.rs`**: site-wide permissions report — iterates every visible list, fetches role assignments, and prints a formatted table of principals and their permission levels.
- 4 new unit tests in `model::tests`.

### Changed

- Total MCP tool count: 172 → 173.
- Total test count: 63 → 67.
- Version bumped to 1.8.0.

---

## [1.7.0] — Sites, Pages, Publishing, and Tenant Administration

### Added

- **Navigation CRUD** (`get_top_nav_nodes`, `get_quick_launch_nodes`, `add_top_nav_node`, `add_quick_launch_node`, `update_nav_node`, `delete_nav_node`): full create/read/update/delete for top navigation bar and quick launch nodes. Works on all SP versions.
- **Recycle bin** (`get_recycle_bin_items`, `restore_recycle_bin_items`, `delete_recycle_bin_item`, `empty_recycle_bin`): list first-stage recycle bin items, restore by GUID list, permanently delete a single item, or empty the entire web recycle bin.
- **Web and site features** (`get_web_features`, `activate_web_feature`, `deactivate_web_feature`, `get_site_features`, `activate_site_feature`, `deactivate_site_feature`): activate and deactivate features by GUID at both the web and site-collection scope.
- **Modern pages** (`get_site_pages`, `create_site_page`, `get_page_liked_by`): list and create pages in the Site Pages library; read page like counts. Requires SP 2019+.
- **Hub sites** (`get_hub_sites`, `register_hub_site`, `unregister_hub_site`, `join_hub_site`): full hub site lifecycle. Requires SP 2019+.
- **Site designs and scripts** (`get_site_designs`, `apply_site_design`, `get_site_scripts`): list and apply site designs and scripts. SharePoint Online only.
- **Theme / branding** (`apply_web_theme`, `set_site_logo`): apply a named theme to the current web and set the site logo URL.
- **24 new MCP tools**: `sp_get_top_nav_nodes`, `sp_get_quick_launch_nodes`, `sp_add_top_nav_node`, `sp_add_quick_launch_node`, `sp_update_nav_node`, `sp_delete_nav_node`, `sp_get_recycle_bin`, `sp_restore_recycle_bin_items`, `sp_delete_recycle_bin_item`, `sp_empty_recycle_bin`, `sp_get_web_features`, `sp_activate_web_feature`, `sp_deactivate_web_feature`, `sp_get_site_features`, `sp_activate_site_feature`, `sp_deactivate_site_feature`, `sp_get_site_pages`, `sp_create_site_page`, `sp_get_page_liked_by`, `sp_get_hub_sites`, `sp_register_hub_site`, `sp_unregister_hub_site`, `sp_join_hub_site`, `sp_get_site_designs`, `sp_apply_site_design`, `sp_get_site_scripts`, `sp_apply_web_theme`, `sp_set_site_logo`.

### Changed

- Total MCP tool count: 148 → 172. (28 tools added; site designs/scripts count as 3 above)
- Version bumped to 1.7.0.

---

## [1.6.0] — Search, Metadata, and Knowledge Features

### Added

- **Search POST query** (`search_post`): POST-based `/_api/search/postquery` that handles large queries with many select properties or refinement filters without hitting URL length limits. Accepts the same `SearchQuery` parameters as the existing GET-based `search`.
- **Search result normalization** (`normalize_search_rows`): public helper that flattens SharePoint's verbose `Rows[].Cells[{Key,Value}]` structure into plain `{Title: "...", Path: "..."}` maps. Applied to `sp_search`, `sp_search_post`, and `sp_search_people` — agents no longer need to navigate the Cells wrapper.
- **Query suggestions** (`get_query_suggestions`): retrieve pre-query suggestions and popular completions via `/_api/search/suggest` with `fprequerysuggestions=true`.
- **Term store reads** (`get_term_store_groups`, `get_term_sets`, `get_terms`): browse the Managed Metadata term hierarchy via the v2.1 REST API. **Requires SharePoint 2019+ or SharePoint Online.**
- **Term write** (`create_term`, `delete_term`): add or remove terms in a term set via the v2.1 API.
- **User profiles** (`get_my_profile`, `get_user_profile`): retrieve all People Manager profile properties for the current user or a named user via `SP.UserProfiles.PeopleManager`.
- **Document knowledge card** (`get_document_card`): composite helper that assembles item metadata (with File/Author/Editor expansion), effective permissions, version count, and 5 most recent versions in a single call. Partial failures surface as error fields rather than failing the whole request.
- **10 new MCP tools**: `sp_search_post`, `sp_get_query_suggestions`, `sp_get_term_store_groups`, `sp_get_term_sets`, `sp_get_terms`, `sp_create_term`, `sp_delete_term`, `sp_get_my_profile`, `sp_get_user_profile`, `sp_get_document_card`.
- 1 new test: `get_my_profile_returns_d`.

### Changed

- `sp_search` and `sp_search_people` now return normalized flat objects instead of the raw verbose `Cells` structure.
- Total MCP tool count: 138 → 148.
- Version bumped to 1.6.0.

---

## [1.5.0] — Change Tracking, Events, and Automation Hooks

### Added

- **Change query** (`get_web_changes`, `get_list_changes`): POST-based `SP.ChangeQuery` against the web or any list. Supports incremental sync via `change_token_start` — store the last `ChangeToken.StringValue` and pass it back to poll only for changes since the last call. Configurable per object type (item/file/folder/list/web) and change type (add/update/delete/rename/move/restore).
- **Alerts** (`get_alerts`, `get_user_alerts`, `create_alert`, `delete_alert`): list and manage email/SMS alerts for the current user or a named user. Create alerts by list GUID with configurable event type and delivery frequency.
- **Event receivers** (`get_web_event_receivers`, `get_list_event_receivers`, `add_web_event_receiver`, `add_list_event_receiver`, `delete_web_event_receiver`, `delete_list_event_receiver`): full CRUD for remote event receivers on the web or a specific list. Supports all SharePoint event type integers (ItemAdding/ItemUpdating/ItemAdded/ItemUpdated etc.) and synchronous/asynchronous delivery modes. Essential for on-prem and classic SharePoint automation.
- **`examples/change_tracking.rs`**: runnable example demonstrating an incremental sync loop — first call retrieves all recorded changes, subsequent calls resume from the last change token.
- **12 new MCP tools**: `sp_get_web_changes`, `sp_get_list_changes`, `sp_get_alerts`, `sp_get_user_alerts`, `sp_create_alert`, `sp_delete_alert`, `sp_get_web_event_receivers`, `sp_get_list_event_receivers`, `sp_add_event_receiver`, `sp_delete_event_receiver`. (Two tools — add/delete — handle both web and list scope via an optional `list_title` parameter.)
- 1 new test: `get_list_changes_returns_vec`.

### Changed

- Total MCP tool count: 126 → 138.
- Version bumped to 1.5.0.

---

## [1.4.0] — Sharing and Permissions Parity

### Added

- **Effective permissions** (`get_web_effective_permissions`, `get_user_effective_permissions`, `get_list_effective_permissions`, `get_item_effective_permissions`): read the current user's or any named user's effective base permissions on the web, a list, or a specific item. Returns `High`/`Low` bitmask values.
- **Role definition CRUD** (`create_role_definition`, `update_role_definition`, `delete_role_definition`): create custom permission levels with a 64-bit permissions mask, patch existing definitions, or delete them.
- **Reset list role inheritance** (`reset_list_role_inheritance`): restore a list's permissions to inherit from the parent web.
- **Item-level permissions** (`get_item_role_assignments`, `break_item_role_inheritance`, `reset_item_role_inheritance`, `add_item_role_assignment`, `remove_item_role_assignment`): full unique-permissions lifecycle on individual list items.
- **Principal search** (`search_principals`): search for users, groups, and distribution lists via the `ClientPeoplePickerWebServiceInterface`. Returns resolved `ClientPeoplePickerEntity` objects including `Key`, `DisplayText`, `EntityType`.
- **Sharing information** (`get_sharing_info`): read sharing status, shared links, and external users for a list item via `GetSharingInformation`.
- **Sharing links** (`create_sharing_link`): create anonymous (5/6), organisation (11/12), or standard (1/2) view/edit sharing links with optional expiration via the `ShareLink` endpoint.
- **Direct sharing** (`share_object`): share a file, folder, or item directly with one or more users/groups via `SP.Web.ShareObject`, with optional email notification.
- **Unshare** (`unshare_object`): revoke all sharing from an object via `SP.Web.UnshareObject`.
- **18 new MCP tools**: `sp_get_web_effective_permissions`, `sp_get_user_effective_permissions`, `sp_get_list_effective_permissions`, `sp_get_item_effective_permissions`, `sp_create_role_definition`, `sp_update_role_definition`, `sp_delete_role_definition`, `sp_reset_list_inheritance`, `sp_get_item_permissions`, `sp_break_item_inheritance`, `sp_reset_item_inheritance`, `sp_add_item_permission`, `sp_remove_item_permission`, `sp_get_sharing_info`, `sp_create_sharing_link`, `sp_share_object`, `sp_unshare_object`, `sp_search_principals`.

### Changed

- Total MCP tool count: 108 → 126.
- Version bumped to 1.4.0.

---

## [1.3.0] — Lists, Items, Fields, and Views Parity

### Added

- **CAML query** (`get_items_by_caml`, `CamlQuery` struct): POST-based list item query using `<View>` XML. Supports `Scope='RecursiveAll'`, joins, lookup fields, folder scoping, and `DatesInUtc`.
- **`RenderListDataAsStream`** (`render_list_data_as_stream`): modern list view rendering with paging tokens (`NextHref`), grouped results, and taxonomy field support.
- **Item version history** (`get_item_versions`, `restore_item_version`): inspect field values at each version, restore to a prior version. Requires versioning enabled on the list.
- **Create field from XML** (`create_field_from_xml`): create a list field from raw CAML `<Field>` schema XML via `createFieldAsXml`. Supports Lookup, Managed Metadata, Calculated, and other advanced field types.
- **List content types** (`get_list_content_types`): list all content types on a specific list or library.
- **Content type field links** (`get_list_content_type_field_links`, `add_list_content_type_field_link`, `delete_list_content_type_field_link`): manage which fields are included in a list content type.
- **List webhooks / subscriptions** (`get_list_subscriptions`, `add_list_subscription`, `update_list_subscription`, `delete_list_subscription`): full subscription CRUD. Webhooks use the list GUID (from `sp_get_list` `Id` field). Primarily supported on SharePoint Online and 2019+.
- **12 new MCP tools**: `sp_get_items_by_caml`, `sp_render_list_data`, `sp_get_item_versions`, `sp_restore_item_version`, `sp_create_field_from_xml`, `sp_get_list_content_types`, `sp_get_list_ct_field_links`, `sp_add_list_ct_field_link`, `sp_delete_list_ct_field_link`, `sp_get_list_subscriptions`, `sp_add_list_subscription`, `sp_update_list_subscription`, `sp_delete_list_subscription`.
- 2 new tests: `get_items_by_caml_returns_vec`, `get_item_versions_returns_vec`.

### Changed

- Total MCP tool count: 95 → 108.
- Version bumped to 1.3.0.

---

## [1.2.0] — Large File and Binary Workflow Parity

### Added

- **Chunked upload** (`upload_file_chunked`, `start_upload_session`, `continue_upload_session`, `finish_upload_session`): files larger than the configurable chunk size (default 10 MiB) are uploaded via SharePoint's `startupload` / `continueupload` / `finishupload` session API. Files at or below the threshold use the existing single-request path.
- **Recursive folder listing** (`get_folder_files_recursive`): BFS traversal of a folder tree; returns a flat list of all file metadata objects including `ServerRelativeUrl`.
- **File recycle** (`recycle_file`, `recycle_folder`): move files and folders to the recycle bin instead of permanent deletion.
- **Item recycle** (`recycle_item`): move a list item to the recycle bin.
- **Content approval workflow** (`publish_file`, `unpublish_file`, `approve_file`, `deny_file`): full publish/unpublish and approve/deny lifecycle with optional comment parameter.
- **WOPI frame URL helper** (`wopi_frame_url`): constructs the `_layouts/15/WopiFrame.aspx` URL for opening a file in Office Online Server.
- **`UploadSession` struct** exported from `sharepoint_mcp::client::files`.
- **10 new MCP tools**: `sp_recycle_file`, `sp_recycle_folder`, `sp_recycle_list_item`, `sp_publish_file`, `sp_unpublish_file`, `sp_approve_file`, `sp_deny_file`, `sp_get_folder_files_recursive`, `sp_upload_file_chunked`, `sp_get_wopi_frame_url`.
- 4 new tests: `recycle_file_calls_recycle_endpoint`, `get_folder_files_recursive_traverses_subfolders`, `wopi_frame_url_view`, `new_guid_looks_like_uuid`.

### Changed

- Total MCP tool count: 85 → 95.
- Version bumped to 1.2.0.

---

## [1.1.0] — Auth Parity

### Added

- **Azure AD client credentials flow** (`AuthMode::AzureAd`): tokens are fetched automatically via `POST /{tenant}/oauth2/v2.0/token` and cached until 60 seconds before expiry. Configured via `SHAREPOINT_TENANT_ID`, `SHAREPOINT_CLIENT_ID`, `SHAREPOINT_CLIENT_SECRET`.
- **National cloud support**: override `SHAREPOINT_AUTHORITY` for GCC High/DoD (`https://login.microsoftonline.us`) or China (`https://login.chinacloudapi.cn`).
- **Scope override**: `SHAREPOINT_SCOPE` overrides the default `{scheme}://{host}/.default` derived from `SHAREPOINT_URL`.
- **`TokenProvider` trait** (`AuthMode::Custom`): pluggable async token callback — implement `get_token()` to integrate MSAL, device-code, certificate, or cached external tokens.
- `apply_auth` is now `async`, enabling token resolution for Azure AD and custom providers without additional locks at the call sites.
- `TokenProvider` re-exported from the library root (`use sharepoint_mcp::TokenProvider`).
- 4 new config tests: `from_env_azure_ad_auth`, `from_env_azure_ad_with_authority_and_scope`, `from_env_azure_ad_missing_client_id_errors`, `from_env_bearer_takes_priority_over_azure_ad`.

### Changed

- Auth priority order updated: Bearer → Cookie → Basic → Azure AD → None.
- `Config` rustdoc table extended with all Azure AD environment variables.
- README Authentication section and Environment variables table updated with Azure AD entries and custom provider guidance.
- Version bumped to 1.1.0.

---

## [1.0.0] — Release

### Added

- GitHub Actions CI pipeline (`.github/workflows/ci.yml`): tests on Linux and Windows, `cargo clippy -- -D warnings`, library-only build (`--no-default-features`), Docker image build and publish to `ghcr.io` on merge to `main`.
- Semantic versioning policy documented in README.
- `SHAREPOINT_MAX_RETRIES` added to README environment variable table.

### Changed

- README library example updated with `max_retries` field and correct `SearchQuery` field names.
- Version bumped to 1.0.0.

---

## [0.6.0] — Documentation

### Added

- `CHANGELOG.md` tracking all releases from v0.1.0.
- `examples/` directory with four runnable programs: `list_items`, `search_and_download`, `upload_file`, `manage_permissions`.
- Inline rustdoc on all public types: `Config`, `AuthMode`, `SharePointClient`, `SpError`, `SpResult`, and key methods. Includes a compiled doctest.

---

## [0.5.0] — Resilience & Production Readiness

### Added

- **Retry with exponential backoff** on HTTP 429, 502, 503, 504, and network errors (connect/timeout). Configured via `SHAREPOINT_MAX_RETRIES` (default 3). Respects `Retry-After` response header on 429.
- **Health check endpoint** — `GET /health` returns `200 OK` in HTTP transport mode, suitable for Kubernetes liveness/readiness probes.
- **Per-request timeout** — `.timeout()` is now applied at the request level, enabling future per-call overrides without changing the client-wide setting.
- **Structured request logging** — each HTTP request gets a monotonic `req_id`. Requests log at `DEBUG`, retries at `WARN`. Enable with `RUST_LOG=sharepoint_mcp=debug`.
- New `Config` field `max_retries: u32` (env: `SHAREPOINT_MAX_RETRIES`, default `3`).

---

## [0.4.0] — Library Restructuring

### Added

- `[lib]` target (`sharepoint_mcp`) alongside the binary. The full HTTP client is now usable without MCP overhead.
- `mcp` Cargo feature (default on) gates all MCP dependencies (rmcp, schemars, anyhow, tracing-subscriber). Disable with `default-features = false` for library-only use.
- `http` feature implies `mcp` and adds the HTTP/SSE transport.
- Binary now requires `--features mcp` (satisfied by default).

### Changed

- `Config::from_env()` now returns `SpResult` instead of `anyhow::Result`, removing the `anyhow` dependency from the core library.
- Version bumped to 0.4.0.

---

## [0.3.0] — Test Suite & AI-Guided Responses

### Added

- 49 integration and unit tests using `wiremock` across all client modules (`client/mod`, `files`, `items`, `lists`, `search`, `sites`).
- `ok_guided` / `ok_vec_guided` helpers append `## Next Steps` and `## Summary Directive` sections to collection-returning tool responses, guiding the model to take useful follow-up actions.
- AI guidance applied to 8 tools: `sp_search`, `sp_search_people`, `sp_get_lists`, `sp_get_items`, `sp_get_item_attachments`, `sp_get_folder_files`, `sp_get_folder_subfolders`, `sp_get_file_versions`.

### Fixed

- `get_file_content`: path was `\$value` (backslash), corrected to `/$value`.
- Digest cache invalidated on 403 in `check_status_json`.

### Changed

- Dev dependencies: `wiremock = "0.6"`, `tokio-test = "0.4"`, `assert-json-diff = "2"`.

---

## [0.2.0] — Code Hygiene & Read-Only Mode

### Added

- `SHAREPOINT_READ_ONLY=true` (or `=1`) blocks all write/delete/create operations at the MCP layer. Affects 38 tools. Server instructions update dynamically when active.
- `sp_get_list_by_id` tool — exposes `get_list_by_id` which was previously dead code.
- `sp_download_file_by_url` tool — downloads a file by absolute URL (e.g. `Path` from search results).
- `guard_write!` macro applied to all mutating tools.
- `read_only: bool` field added to `Config`.

### Fixed

- Removed unused `SpError::Config` variant (was never constructed).
- `invalidate_digest()` called on 403 in `check_status_json` so the next write re-fetches the digest.
- HTTP transport: replaced deprecated `SseServer` API with `StreamableHttpService` + `LocalSessionManager` (rmcp 1.7.0).

### Changed

- Version bumped to 0.2.0.

---

## [0.1.0] — Initial Release

### Added

- 83 MCP tools covering the full SharePoint On-Premises REST API: lists, items, files, folders, users, groups, permissions, search, views, content types, and webs.
- Four authentication modes: Basic (NTLM/form), Bearer token, Cookie, Anonymous.
- Dual transport: stdio (default) and HTTP/SSE (via `--features http`).
- Request digest caching with 25-minute TTL.
- Docker image with multi-stage build; `docker-compose.yml` for co-deployment with LiteLLM.
- `SHAREPOINT_TLS_INSECURE` flag for self-signed certificates common in on-premises environments.
