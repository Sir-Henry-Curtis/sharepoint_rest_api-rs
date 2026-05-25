# Tool Index — sharepoint-mcp v2.1.0

183 MCP tools organized by domain. Column key:
- **R/W**: `R` = read-only (safe in read-only mode), `W` = write (blocked by `SHAREPOINT_READ_ONLY=true`)
- **SP Version**: minimum SharePoint version; `SP 2013+` means all supported on-prem versions and Online

Tool names are **stable for the v2.x release series**. See [migration guide](#migration-guide-v1x--v2x) for v1→v2 changes.

---

## Webs & Sites (26 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_web` | R | SP 2013+ | Get current web metadata (title, URL, ID, description) |
| `sp_get_webs` | R | SP 2013+ | List all sub-webs of the current site |
| `sp_create_web` | W | SP 2013+ | Create a sub-web under the current site |
| `sp_update_web` | W | SP 2013+ | Update web properties (title, description, regional settings) |
| `sp_delete_web` | W | SP 2013+ | Permanently delete the current web |
| `sp_get_site_properties` | R | SP 2013+ | Get site collection–level properties |
| `sp_get_regional_settings` | R | SP 2013+ | Get locale, time zone, and calendar settings |
| `sp_get_navigation` | R | SP 2013+ | Get top nav and quick launch structure |
| `sp_get_top_nav_nodes` | R | SP 2013+ | Get top navigation bar nodes |
| `sp_get_quick_launch_nodes` | R | SP 2013+ | Get quick launch (left nav) nodes |
| `sp_add_top_nav_node` | W | SP 2013+ | Add a node to the top navigation bar |
| `sp_add_quick_launch_node` | W | SP 2013+ | Add a node to the quick launch |
| `sp_update_nav_node` | W | SP 2013+ | Update a navigation node's title or URL |
| `sp_delete_nav_node` | W | SP 2013+ | Delete a navigation node |
| `sp_get_web_features` | R | SP 2013+ | List activated features on the web |
| `sp_activate_web_feature` | W | SP 2013+ | Activate a web feature by GUID |
| `sp_deactivate_web_feature` | W | SP 2013+ | Deactivate a web feature by GUID |
| `sp_get_site_features` | R | SP 2013+ | List activated features on the site collection |
| `sp_activate_site_feature` | W | SP 2013+ | Activate a site-collection feature by GUID |
| `sp_deactivate_site_feature` | W | SP 2013+ | Deactivate a site-collection feature by GUID |
| `sp_get_web_effective_permissions` | R | SP 2013+ | Get effective permissions for the current user on the web |
| `sp_get_web_event_receivers` | R | SP 2013+ | List remote event receivers on the web |
| `sp_add_web_permission` | W | SP 2013+ | Add a role assignment to the web |
| `sp_remove_web_permission` | W | SP 2013+ | Remove a role assignment from the web |
| `sp_break_web_inheritance` | W | SP 2013+ | Break permission inheritance on the web |
| `sp_reset_web_inheritance` | W | SP 2013+ | Restore permission inheritance on the web |
| `sp_apply_web_theme` | W | SP 2013+ | Apply a named theme to the web |
| `sp_set_site_logo` | W | SP 2013+ | Set the site logo URL |
| `sp_get_web_changes` | R | SP 2013+ | Get change log entries for the web since a change token |

---

## Lists & Fields (43 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_lists` | R | SP 2013+ | List all lists and libraries on the site |
| `sp_get_list` | R | SP 2013+ | Get list metadata by title |
| `sp_get_list_by_id` | R | SP 2013+ | Get list metadata by GUID |
| `sp_create_list` | W | SP 2013+ | Create a list or library (template IDs: 100=generic, 101=doc lib) |
| `sp_update_list` | W | SP 2013+ | Update list properties |
| `sp_delete_list` | W | SP 2013+ | Permanently delete a list and all its items |
| `sp_get_list_fields` | R | SP 2013+ | Get all fields defined on a list |
| `sp_get_list_field` | R | SP 2013+ | Get a specific list field by display or internal name |
| `sp_add_list_field` | W | SP 2013+ | Add a typed field to a list |
| `sp_update_list_field` | W | SP 2013+ | Update field properties (display name, required, etc.) |
| `sp_delete_list_field` | W | SP 2013+ | Delete a field from a list |
| `sp_create_field_from_xml` | W | SP 2013+ | Add a field from raw CAML `<Field>` XML |
| `sp_get_content_types` | R | SP 2013+ | List all content types on the web |
| `sp_get_content_type` | R | SP 2013+ | Get a specific content type by ID |
| `sp_create_content_type` | W | SP 2013+ | Create a web-level content type |
| `sp_delete_content_type` | W | SP 2013+ | Delete a content type by ID |
| `sp_get_list_content_types` | R | SP 2013+ | List content types associated with a list |
| `sp_get_list_ct_field_links` | R | SP 2013+ | Get field links for a list content type |
| `sp_add_list_ct_field_link` | W | SP 2013+ | Add a field link to a list content type |
| `sp_delete_list_ct_field_link` | W | SP 2013+ | Remove a field link from a list content type |
| `sp_get_list_views` | R | SP 2013+ | List all views on a list |
| `sp_get_view` | R | SP 2013+ | Get a view by title |
| `sp_get_default_view` | R | SP 2013+ | Get the default view of a list |
| `sp_get_view_fields` | R | SP 2013+ | Get fields included in a view |
| `sp_create_view` | W | SP 2013+ | Create a new list view |
| `sp_update_view` | W | SP 2013+ | Update view properties |
| `sp_delete_view` | W | SP 2013+ | Delete a view |
| `sp_get_list_subscriptions` | R | SP 2016+ / Online | List all webhook subscriptions on a list |
| `sp_add_list_subscription` | W | SP 2016+ / Online | Register a webhook subscription on a list |
| `sp_update_list_subscription` | W | SP 2016+ / Online | Renew a webhook subscription's expiration date |
| `sp_delete_list_subscription` | W | SP 2016+ / Online | Delete a webhook subscription |
| `sp_get_list_effective_permissions` | R | SP 2013+ | Get effective permissions for the current user on a list |
| `sp_get_list_permissions` | R | SP 2013+ | Get all role assignments on a list |
| `sp_add_list_permission` | W | SP 2013+ | Add a role assignment to a list |
| `sp_remove_list_permission` | W | SP 2013+ | Remove a role assignment from a list |
| `sp_break_list_inheritance` | W | SP 2013+ | Break permission inheritance on a list |
| `sp_reset_list_inheritance` | W | SP 2013+ | Restore permission inheritance on a list |
| `sp_get_list_event_receivers` | R | SP 2013+ | List remote event receivers on a list |
| `sp_get_list_changes` | R | SP 2013+ | Get change log entries for a list since a change token |
| `sp_get_list_items_since_token` | R | SP 2013+ | Incremental item sync via `GetListItemChangesSinceToken` |
| `sp_get_items_by_caml` | R | SP 2013+ | Query list items with a CAML `<View>` expression |
| `sp_render_list_data` | R | SP 2013+ | Query list via `RenderListDataAsStream` (modern paging tokens) |
| `sp_recycle_list_item` | W | SP 2013+ | Move a list item to the recycle bin |

---

## List Items (23 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_items` | R | SP 2013+ | Query list items with OData params (`$filter`, `$select`, `$top`, `$skiptoken`) |
| `sp_get_all_items` | R | SP 2013+ | Fetch all items across all pages, auto-following `__next` links |
| `sp_get_item` | R | SP 2013+ | Get a single item by integer ID |
| `sp_create_item` | W | SP 2013+ | Create a list item |
| `sp_update_item` | W | SP 2013+ | Update item fields (PATCH, `IF-MATCH: *`) |
| `sp_update_item_merge` | W | SP 2013+ | Update item via `POST + X-HTTP-Method: MERGE` (on-prem compat) |
| `sp_update_item_safe` | W | SP 2013+ | Update item only if ETag matches (optimistic concurrency) |
| `sp_delete_item` | W | SP 2013+ | Permanently delete an item |
| `sp_delete_item_safe` | W | SP 2013+ | Delete item only if ETag matches |
| `sp_get_item_attachments` | R | SP 2013+ | List attachment files on an item |
| `sp_get_item_attachment_content` | R | SP 2013+ | Download an attachment as base64 |
| `sp_add_item_attachment` | W | SP 2013+ | Upload a file as an item attachment |
| `sp_delete_item_attachment` | W | SP 2013+ | Delete an item attachment by file name |
| `sp_get_item_versions` | R | SP 2013+ | List all versions of a list item |
| `sp_restore_item_version` | W | SP 2013+ | Restore a list item to a prior version |
| `sp_get_item_effective_permissions` | R | SP 2013+ | Get effective permissions on an item |
| `sp_get_item_permissions` | R | SP 2013+ | Get all role assignments on an item |
| `sp_add_item_permission` | W | SP 2013+ | Add a role assignment to an item |
| `sp_remove_item_permission` | W | SP 2013+ | Remove a role assignment from an item |
| `sp_break_item_inheritance` | W | SP 2013+ | Break permission inheritance on an item |
| `sp_reset_item_inheritance` | W | SP 2013+ | Restore permission inheritance on an item |
| `sp_get_recycle_bin` | R | SP 2013+ | List first-stage recycle bin items |
| `sp_restore_recycle_bin_items` | W | SP 2013+ | Restore recycle bin items by GUID list |
| `sp_delete_recycle_bin_item` | W | SP 2013+ | Permanently delete a recycle bin item |
| `sp_empty_recycle_bin` | W | SP 2013+ | Empty the entire web recycle bin |

---

## Files & Folders (31 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_file` | R | SP 2013+ | Get file metadata by server-relative URL |
| `sp_get_file_content` | R | SP 2013+ | Download file content as base64 |
| `sp_download_file_by_url` | R | SP 2013+ | Download file content by absolute URL |
| `sp_get_file_by_resource_path` | R | SP 2013+ | Get file metadata via `GetByServerRelativePath` (handles `%` and `#` names) |
| `sp_upload_file` | W | SP 2013+ | Upload a file (single request, base64 input) |
| `sp_upload_file_chunked` | W | SP 2013+ | Upload a file using chunked upload sessions (reliable for >100 MB) |
| `sp_update_file_content` | W | SP 2013+ | Replace file bytes via `$value` PUT (idempotent) |
| `sp_delete_file` | W | SP 2013+ | Permanently delete a file |
| `sp_recycle_file` | W | SP 2013+ | Move a file to the recycle bin |
| `sp_move_file` | W | SP 2013+ | Move or rename a file |
| `sp_copy_file` | W | SP 2013+ | Copy a file to a new location |
| `sp_get_file_versions` | R | SP 2013+ | List version history for a file |
| `sp_delete_file_version` | W | SP 2013+ | Delete a specific file version by ID |
| `sp_restore_file_version` | W | SP 2013+ | Restore a prior file version |
| `sp_check_out_file` | W | SP 2013+ | Check out a file for editing |
| `sp_check_in_file` | W | SP 2013+ | Check in a file with a comment and check-in type |
| `sp_undo_checkout` | W | SP 2013+ | Discard a checkout and revert to the last checked-in version |
| `sp_publish_file` | W | SP 2013+ | Publish a major version of a file |
| `sp_unpublish_file` | W | SP 2013+ | Unpublish a file's major version |
| `sp_approve_file` | W | SP 2013+ | Approve a file (content approval) |
| `sp_deny_file` | W | SP 2013+ | Deny a file (content approval) |
| `sp_get_folder` | R | SP 2013+ | Get folder metadata by server-relative URL |
| `sp_get_folder_files` | R | SP 2013+ | List files directly inside a folder |
| `sp_get_folder_subfolders` | R | SP 2013+ | List sub-folders directly inside a folder |
| `sp_get_folder_files_recursive` | R | SP 2013+ | Recursively list all files under a folder |
| `sp_get_folder_by_resource_path` | R | SP 2013+ | Get folder metadata via `GetByServerRelativePath` |
| `sp_create_folder` | W | SP 2013+ | Create a folder at a server-relative path |
| `sp_delete_folder` | W | SP 2013+ | Permanently delete a folder |
| `sp_recycle_folder` | W | SP 2013+ | Move a folder to the recycle bin |
| `sp_get_wopi_frame_url` | R | SP 2013+ (needs OOS) | Get the Office Online Server view/edit URL for a file |

---

## Users & Groups (18 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_current_user` | R | SP 2013+ | Get the authenticated user's site user properties |
| `sp_get_site_users` | R | SP 2013+ | List all users who have accessed the site |
| `sp_get_user_by_id` | R | SP 2013+ | Get a site user by integer ID |
| `sp_get_user_by_login` | R | SP 2013+ | Get a site user by claims login name |
| `sp_ensure_user` | W | SP 2013+ | Ensure a user exists in the site user collection |
| `sp_get_my_profile` | R | SP 2013+ | Get all profile properties for the current user |
| `sp_get_user_profile` | R | SP 2013+ | Get all profile properties for a named user (People Manager) |
| `sp_get_user_effective_permissions` | R | SP 2013+ | Get effective permissions for a named user on the web |
| `sp_get_user_alerts` | R | SP 2013+ | List alerts for a specific user |
| `sp_get_site_groups` | R | SP 2013+ | List all SharePoint groups on the site |
| `sp_get_group_by_id` | R | SP 2013+ | Get a group by integer ID |
| `sp_get_group_by_name` | R | SP 2013+ | Get a group by display name |
| `sp_get_group_members` | R | SP 2013+ | List members of a group |
| `sp_create_group` | W | SP 2013+ | Create a new SharePoint group |
| `sp_delete_group` | W | SP 2013+ | Delete a group |
| `sp_add_user_to_group` | W | SP 2013+ | Add a user to a group by login name |
| `sp_remove_user_from_group` | W | SP 2013+ | Remove a user from a group |
| `sp_search_principals` | R | SP 2013+ | People-picker principal search across users and groups |

---

## Permissions & Sharing (9 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_role_definitions` | R | SP 2013+ | List all permission levels on the site |
| `sp_get_role_assignments` | R | SP 2013+ | Get role assignments on the web |
| `sp_create_role_definition` | W | SP 2013+ | Create a custom permission level with a 64-bit mask |
| `sp_update_role_definition` | W | SP 2013+ | Update a custom permission level |
| `sp_delete_role_definition` | W | SP 2013+ | Delete a custom permission level |
| `sp_get_sharing_info` | R | SP 2013+ | Get sharing information for a list item |
| `sp_create_sharing_link` | W | SP 2013+ | Create a sharing link for a list item |
| `sp_share_object` | W | SP 2013+ | Share an object directly with users |
| `sp_unshare_object` | W | SP 2013+ | Remove all sharing from an object |

---

## Search (5 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_search` | R | SP 2013+ | KQL search via GET (selected properties, sort, refiners) |
| `sp_search_post` | R | SP 2013+ | KQL search via POST (large queries, many select properties) |
| `sp_search_people` | R | SP 2013+ | Search the people profile store |
| `sp_get_query_suggestions` | R | SP 2013+ | KQL autocomplete suggestions |
| `sp_suggest` | R | SP 2013+ | Search-as-you-type suggestions |

---

## Managed Metadata — Term Store (4 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_term_store_groups` | R | SP 2019+ / Online | List all term groups in the default term store |
| `sp_get_term_sets` | R | SP 2019+ / Online | List term sets within a term group |
| `sp_get_terms` | R | SP 2019+ / Online | List terms within a term set |
| `sp_create_term` | W | SP 2019+ / Online | Create a new term in a term set |
| `sp_delete_term` | W | SP 2019+ / Online | Delete a term by GUID |

---

## Change Tracking & Events (13 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_web_changes` | R | SP 2013+ | Web-level change log entries since a token |
| `sp_get_list_changes` | R | SP 2013+ | List-level change log entries since a token |
| `sp_get_list_items_since_token` | R | SP 2013+ | Incremental item sync via `GetListItemChangesSinceToken` |
| `sp_get_alerts` | R | SP 2013+ | List all alerts on the current web |
| `sp_get_user_alerts` | R | SP 2013+ | List alerts for a specific user |
| `sp_create_alert` | W | SP 2013+ | Create an alert for the current user |
| `sp_delete_alert` | W | SP 2013+ | Delete an alert by GUID |
| `sp_get_web_event_receivers` | R | SP 2013+ | List remote event receivers on the web |
| `sp_get_list_event_receivers` | R | SP 2013+ | List remote event receivers on a list |
| `sp_add_web_event_receiver` | W | SP 2013+ | Register a remote event receiver on the web |
| `sp_delete_web_event_receiver` | W | SP 2013+ | Delete a remote event receiver from the web |
| `sp_add_event_receiver` | W | SP 2013+ | Register a remote event receiver on a list |
| `sp_delete_event_receiver` | W | SP 2013+ | Delete a remote event receiver from a list |

---

## Administration (16 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_site_pages` | R | SP 2019+ / Online | List pages in the Site Pages library |
| `sp_create_site_page` | W | SP 2019+ / Online | Create a modern page |
| `sp_get_page_liked_by` | R | SP 2019+ / Online | List users who liked a page |
| `sp_get_hub_sites` | R | SP 2019+ / Online | List all hub sites in the tenant |
| `sp_register_hub_site` | W | SP 2019+ / Online | Register the current site as a hub |
| `sp_unregister_hub_site` | W | SP 2019+ / Online | Unregister the current site as a hub |
| `sp_join_hub_site` | W | SP 2019+ / Online | Associate the current site with a hub |
| `sp_get_site_designs` | R | Online only | List available site designs |
| `sp_apply_site_design` | W | Online only | Apply a site design to a web |
| `sp_get_site_scripts` | R | Online only | List available site scripts |
| `sp_get_recycle_bin` | R | SP 2013+ | List first-stage recycle bin items |
| `sp_restore_recycle_bin_items` | W | SP 2013+ | Restore recycle bin items by GUID list |
| `sp_delete_recycle_bin_item` | W | SP 2013+ | Permanently delete a recycle bin item |
| `sp_empty_recycle_bin` | W | SP 2013+ | Empty the entire web recycle bin |
| `sp_get_document_card` | R | SP 2013+ | Composite card: metadata + permissions + versions in one call |

---

## Raw Access & Utility (3 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_digest` | R | SP 2013+ | Return the cached form digest value (useful for debugging auth issues) |
| `sp_raw_get` | R | SP 2013+ | GET any `/_api` path and return the raw JSON response |
| `sp_raw_post` | W | SP 2013+ | POST to any `/_api` path with a JSON body |

---

## Migration Guide: v1.x → v2.x

### Breaking changes

**`SpError` has a new `OData` variant.**
Code that does exhaustive matching on `SpError` (using `match err { ... }` without a wildcard) must add a branch for `SpError::OData { status, code, message }`. The new variant fires whenever SharePoint returns a structured `{"error":{...}}` body — previously these became `SpError::Http`. The display string is now `"SharePoint OData error {status} [{code}]: {message}"` instead of raw JSON.

**`Config` struct has two new required fields** when constructed directly.
If you build `Config { .. }` with a struct literal (not via `Config::from_env()`), add:
```rust
max_concurrent: 0,   // 0 = no limit (previous behaviour)
audit_log: false,    // false = no audit logging (previous behaviour)
```
Both fields have environment-variable overrides (`SHAREPOINT_MAX_CONCURRENT`, `SHAREPOINT_AUDIT_LOG`) and default to the previous behaviour when unset.

### Non-breaking additions (v2.0)

- `SpError::OData` — new variant (see above)
- `SpError::is_precondition_failed()`, `is_throttled()`, `is_forbidden()`, `is_not_found()`, `odata_code()` — convenience accessors
- `extract_odata_error(body: &str) -> Option<(String, String)>` — public helper
- `sharepoint_mcp::odata_validator` — new public module with `validate_filter`, `validate_select`, `validate_expand`, `validate_orderby`, `validate_odata_params`
- `Config::max_concurrent` — new field, default 0 (unlimited)
- `Config::audit_log` — new field, default false
- `SHAREPOINT_MAX_CONCURRENT` and `SHAREPOINT_AUDIT_LOG` environment variables

### Non-breaking additions (v1.9)

- `ItemQuery::skiptoken` field — add `skiptoken: None` to any existing `ItemQuery { .. }` struct literals
- ETag/MERGE write helpers, ResourcePath APIs, `$value` PUT, `GetListItemChangesSinceToken`

### Non-breaking additions (v1.8)

- `src/model.rs` — typed `SpWeb`, `SpList`, `SpListItem`, `SpFile`, `SpUser`, `SpGroup`, `SpRoleDefinition`, `SpRoleAssignment`
- `ListQueryBuilder` — fluent query builder, accessible via `client.list_query("Title")`
- `SharePointClient::get_all_items`, `SharePointClient::parallel_get`

### Tool name stability guarantee

All 183 `sp_*` tool names in v2.x are **stable**. Tools will not be renamed or removed within the v2.x release series. New tools may be added. If a tool must be renamed for correctness reasons, the old name will be kept as a documented alias until v3.x.

---

## Environment Variables Reference

| Variable | Default | Description |
|----------|---------|-------------|
| `SHAREPOINT_URL` | *(required)* | Base site URL, e.g. `https://sp.company.com/sites/mysite` |
| `SHAREPOINT_TOKEN` | — | Static bearer token (takes priority over all other auth) |
| `SHAREPOINT_COOKIE` | — | Full `Cookie` header value, e.g. `FedAuth=abc; rtFa=xyz` |
| `SHAREPOINT_USERNAME` | — | Basic auth username |
| `SHAREPOINT_PASSWORD` | — | Basic auth password |
| `SHAREPOINT_TENANT_ID` | — | Azure AD tenant ID |
| `SHAREPOINT_CLIENT_ID` | — | Azure AD app client ID |
| `SHAREPOINT_CLIENT_SECRET` | — | Azure AD app client secret |
| `SHAREPOINT_AUTHORITY` | `https://login.microsoftonline.com` | Azure AD authority (override for GCC/DoD/China) |
| `SHAREPOINT_SCOPE` | `{scheme}://{host}/.default` | OAuth2 scope |
| `SHAREPOINT_TLS_INSECURE` | `false` | Accept self-signed / invalid TLS certificates |
| `SHAREPOINT_TIMEOUT_SECS` | `30` | Per-request HTTP timeout in seconds |
| `SHAREPOINT_READ_ONLY` | `false` | Block all write operations |
| `SHAREPOINT_MAX_RETRIES` | `3` | Max retry attempts on 429/502/503/504 and network errors |
| `SHAREPOINT_MAX_CONCURRENT` | `0` (unlimited) | Max simultaneous in-flight HTTP requests |
| `SHAREPOINT_AUDIT_LOG` | `false` | Log all write operations at INFO level via `tracing` |
