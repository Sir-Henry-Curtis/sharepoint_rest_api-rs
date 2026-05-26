# Tool Index — sharepoint-mcp v3.2.0

275 MCP tools organized by domain. Column key:
- **R/W**: `R` = read-only (safe in read-only mode), `W` = write (blocked by `SHAREPOINT_READ_ONLY=true`)
- **SP Version**: minimum SharePoint version required

Tool names are **stable across v2.x and v3.x**. All v2.x names are present in v3.x unchanged.

---

## Webs & Sites (10 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_web` | R | SP 2013+ | Get information about the configured SharePoint web (site). Returns title, URL, description, serv... |
| `sp_get_webs` | R | SP 2013+ | List all sub-webs (sub-sites) of the current SharePoint web. |
| `sp_create_web` | W | SP 2013+ | Create a new sub-web (sub-site) under the current web. |
| `sp_update_web` | W | SP 2013+ | Update properties of the current SharePoint web, such as title or description. |
| `sp_delete_web` | W | SP 2013+ | Delete the current SharePoint web. WARNING: This is permanent and deletes all content within the ... |
| `sp_get_site_properties` | R | SP 2013+ | Get site collection properties including URL, title, owner, storage quota, and audit settings. |
| `sp_get_regional_settings` | R | SP 2013+ | Get regional settings for the web including locale, time zone, and calendar type. |
| `sp_get_navigation` | R | SP 2013+ | Get the navigation structure (top bar and quick launch links) of the web. |
| `sp_apply_web_theme` | W | SP 2013+ | Apply a named theme to the current web, e.g. 'Office', 'Teal', 'Blue'. |
| `sp_set_site_logo` | W | SP 2013+ | Set the site logo image by providing a server-relative URL to the image file. |

---

## Lists & Fields (41 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_lists` | R | SP 2013+ | Get all lists and document libraries in the SharePoint web. |
| `sp_get_list` | R | SP 2013+ | Get detailed information about a specific list or document library by its title. |
| `sp_get_list_by_id` | R | SP 2013+ | Get detailed information about a specific list or document library by its GUID. Use when you have... |
| `sp_create_list` | W | SP 2013+ | Create a new list or document library. Common template IDs: 100=Generic List, 101=Document Librar... |
| `sp_update_list` | W | SP 2013+ | Update properties of an existing list, such as title, description, or content type settings. |
| `sp_delete_list` | W | SP 2013+ | Permanently delete a list and all its items. This cannot be undone. Idempotency: Safe to retry — ... |
| `sp_get_list_fields` | R | SP 2013+ | Get all fields (columns) defined on a SharePoint list, including their type, internal name, and d... |
| `sp_get_list_field` | R | SP 2013+ | Get details of a specific field on a list by its display or internal name. |
| `sp_add_list_field` | W | SP 2013+ | Add a new field (column) to a list. Provide the full SP.Field JSON definition including __metadat... |
| `sp_update_list_field` | W | SP 2013+ | Update properties of an existing list field, such as display name, description, or required status. |
| `sp_delete_list_field` | W | SP 2013+ | Delete a field (column) from a list by its display or internal name. |
| `sp_create_field_from_xml` | W | SP 2013+ | Create a list field from a raw CAML `<Field>` schema XML string. Use for advanced field types like ... |
| `sp_get_content_types` | R | SP 2013+ | Get all content types available in the current web. |
| `sp_get_content_type` | R | SP 2013+ | Get a specific content type by its ID string, e.g. '0x0101' for Document. |
| `sp_create_content_type` | W | SP 2013+ | Create a new content type. Provide the full SP.ContentType JSON definition. |
| `sp_delete_content_type` | W | SP 2013+ | Delete a content type by its ID string. |
| `sp_get_list_content_types` | R | SP 2013+ | Get all content types associated with a specific list or library. Returns content type IDs and na... |
| `sp_get_list_ct_field_links` | R | SP 2013+ | Get all field links (field-to-content-type associations) for a content type on a specific list. R... |
| `sp_add_list_ct_field_link` | W | SP 2013+ | Add a field to a list content type as a field link. The field must already exist on the list. Use... |
| `sp_delete_list_ct_field_link` | W | SP 2013+ | Remove a field link from a list content type by field link GUID. Use sp_get_list_ct_field_links t... |
| `sp_get_list_views` | R | SP 2013+ | Get all views defined on a SharePoint list. |
| `sp_get_view` | R | SP 2013+ | Get a specific list view by its title. |
| `sp_get_default_view` | R | SP 2013+ | Get the default view of a list. |
| `sp_get_view_fields` | R | SP 2013+ | Get the fields (columns) included in a specific list view. |
| `sp_create_view` | W | SP 2013+ | Create a new view on a list. Specify fields as a comma-separated list of internal field names. |
| `sp_update_view` | W | SP 2013+ | Update properties of an existing list view. |
| `sp_delete_view` | W | SP 2013+ | Delete a view from a list. |
| `sp_get_list_subscriptions` | R | SP 2016+ / Online | Get all webhook subscriptions registered on a list. Requires the list GUID (use sp_get_list and r... |
| `sp_add_list_subscription` | W | SP 2016+ / Online | Register a webhook on a list. SharePoint will POST a notification to notification_url when list i... |
| `sp_update_list_subscription` | W | SP 2016+ / Online | Renew a webhook subscription by updating its expiration date. Use before the current expiration t... |
| `sp_delete_list_subscription` | W | SP 2016+ / Online | Delete a webhook subscription. SharePoint will stop sending notifications to the registered URL. ... |
| `sp_get_list_permissions` | R | SP 2013+ | Get all role assignments (permissions) for a specific list. |
| `sp_add_list_permission` | W | SP 2013+ | Add a permission to a specific list for a principal (user or group). |
| `sp_remove_list_permission` | W | SP 2013+ | Remove a permission from a specific list for a principal. |
| `sp_break_list_inheritance` | W | SP 2013+ | Break role inheritance on a list so it can have permissions independent from the parent web. |
| `sp_reset_list_inheritance` | W | SP 2013+ | Reset a list's permissions to inherit from the parent web (removes unique permissions). |
| `sp_get_list_effective_permissions` | R | SP 2013+ | Get the effective base permissions of the current user on a specific list. |
| `sp_get_list_event_receivers` | R | SP 2013+ | List all remote event receivers registered on a specific list. |
| `sp_get_list_changes` | R | SP 2013+ | Query changes on a specific list using SP.ChangeQuery. Returns change objects with ChangeType and... |
| `sp_get_list_items_since_token` | R | SP 2013+ | Synchronise list items using Microsoft's GetListItemChangesSinceToken endpoint. Returns full item... |
| `sp_get_list_taxonomy_fields` | R | SP 2019+ / Online | List all managed metadata columns on a SharePoint list. Returns fields whose TypeAsString is Taxo... |

---

## List Items (24 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_items` | R | SP 2013+ | Query items from a SharePoint list with optional OData filtering, field selection, ordering, and ... |
| `sp_get_all_items` | R | SP 2013+ | Retrieve ALL items from a SharePoint list, automatically following __next pagination links until ... |
| `sp_get_item` | R | SP 2013+ | Get a single list item by its integer ID. |
| `sp_create_item` | W | SP 2013+ | Create a new item in a SharePoint list. Provide field values as a JSON object. The __metadata.typ... |
| `sp_update_item` | W | SP 2013+ | Update an existing list item by ID. Only the fields provided in the JSON object are updated; othe... |
| `sp_update_item_merge` | W | SP 2013+ | Update a list item using POST + X-HTTP-Method: MERGE instead of PATCH. Use this on SharePoint 201... |
| `sp_update_item_safe` | W | SP 2013+ | Update a list item only if its ETag matches the provided value (optimistic concurrency). Returns ... |
| `sp_delete_item` | W | SP 2013+ | Delete a list item permanently by its integer ID. Idempotency: Safe to retry — a second call retu... |
| `sp_delete_item_safe` | W | SP 2013+ | Delete a list item only if its ETag matches the provided value (optimistic concurrency). Returns ... |
| `sp_get_item_attachments` | R | SP 2013+ | Get all attachment files for a specific list item. |
| `sp_get_item_attachment_content` | R | SP 2013+ | Download the binary content of a list item attachment and return it as a base64-encoded string. U... |
| `sp_add_item_attachment` | W | SP 2013+ | Add a file attachment to a list item. Provide file content as base64-encoded string. |
| `sp_delete_item_attachment` | W | SP 2013+ | Delete an attachment from a list item by file name. |
| `sp_get_item_versions` | R | SP 2013+ | Get the version history for a list item. Returns each version's field values, version label, crea... |
| `sp_restore_item_version` | W | SP 2013+ | Restore a list item to a previous version by version ID (integer from sp_get_item_versions). Requ... |
| `sp_get_item_permissions` | R | SP 2013+ | Get all role assignments (permissions) for a specific list item. |
| `sp_add_item_permission` | W | SP 2013+ | Add a permission to a specific list item for a principal. The item must have unique permissions (... |
| `sp_remove_item_permission` | W | SP 2013+ | Remove a permission from a specific list item for a principal. |
| `sp_break_item_inheritance` | W | SP 2013+ | Break role inheritance on a list item so it can have unique permissions independent from the pare... |
| `sp_reset_item_inheritance` | W | SP 2013+ | Reset a list item's permissions to inherit from the parent list (removes unique permissions). |
| `sp_get_item_effective_permissions` | R | SP 2013+ | Get the effective base permissions of the current user on a specific list item. |
| `sp_get_items_by_caml` | R | SP 2013+ | Query list items using a CAML `<View>` XML expression. Supports recursive folder traversal (Scope='... |
| `sp_render_list_data` | R | SP 2013+ | Query a list using RenderListDataAsStream, which supports paging tokens, grouped views, and moder... |
| `sp_recycle_list_item` | W | SP 2013+ | Move a list item to the recycle bin instead of permanent deletion. Returns the recycle bin item G... |

---

## Files & Folders (36 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_file` | R | SP 2013+ | Get metadata for a file by its server-relative URL. Returns name, size, ETag, check-out status, a... |
| `sp_get_file_content` | R | SP 2013+ | Download the content of a file as base64-encoded binary content. Use for reading documents, image... |
| `sp_download_file_by_url` | R | SP 2013+ | Download a file by its absolute URL (e.g. the Path field from sp_search results). Returns base64-... |
| `sp_get_file_by_resource_path` | R | SP 2013+ | Get file metadata using the GetByServerRelativePath endpoint. Use this instead of sp_get_file whe... |
| `sp_upload_file` | W | SP 2013+ | Upload a file to a SharePoint folder. Provide content as a base64-encoded string. Returns file me... |
| `sp_upload_file_chunked` | W | SP 2013+ | Upload a file of any size using automatic chunked upload. Files smaller than chunk_size (default ... |
| `sp_update_file_content` | W | SP 2013+ | Replace a file's binary content via the REST $value PUT endpoint. Updates only the file bytes — m... |
| `sp_delete_file` | W | SP 2013+ | Delete a file permanently by its server-relative URL. |
| `sp_recycle_file` | W | SP 2013+ | Move a file to the SharePoint recycle bin instead of permanent deletion. Returns the recycle bin ... |
| `sp_move_file` | W | SP 2013+ | Move or rename a file by providing source and destination server-relative URLs. |
| `sp_copy_file` | W | SP 2013+ | Copy a file to a new location. Both source and destination are server-relative URLs. |
| `sp_get_file_versions` | R | SP 2013+ | Get the version history of a file, including version labels, comments, and modification dates. |
| `sp_delete_file_version` | W | SP 2013+ | Delete a specific file version by version ID. |
| `sp_restore_file_version` | W | SP 2013+ | Restore a file to a specific previous version by version ID (integer from sp_get_file_versions). |
| `sp_delete_all_file_versions` | W | SP 2013+ | Delete ALL non-current versions of a file, keeping only the latest. Irreversible — deleted versio... |
| `sp_check_out_file` | W | SP 2013+ | Check out a file for exclusive editing. The file will be locked to the current user. |
| `sp_check_in_file` | W | SP 2013+ | Check in a file to publish changes. Specify check-in type: 0=Minor version, 1=Major version (defa... |
| `sp_undo_checkout` | W | SP 2013+ | Undo a file check-out, discarding any changes made during the checkout. |
| `sp_publish_file` | W | SP 2013+ | Publish a file to make it visible to all users with read access. Requires versioning to be enable... |
| `sp_unpublish_file` | W | SP 2013+ | Unpublish a previously published file, returning it to draft state. Requires versioning enabled o... |
| `sp_approve_file` | W | SP 2013+ | Approve a file that is pending content approval. Makes it visible to all readers. Requires conten... |
| `sp_deny_file` | W | SP 2013+ | Deny/reject a file from content approval, keeping it in pending state. Requires content approval ... |
| `sp_download_file_to_path` | W | SP 2013+ | Download a file by server-relative URL to a local filesystem path. Parent directories are created... |
| `sp_start_upload_session` | W | SP 2016+ / Online | Start a resumable large-file upload session. Creates a placeholder file and returns {upload_id, f... |
| `sp_upload_session_chunk` | W | SP 2016+ / Online | Upload a non-final chunk to an in-progress upload session. Pass the upload_id, file_url, and next... |
| `sp_finish_upload_session` | W | SP 2016+ / Online | Send the final chunk and finalize a resumable upload session. Pass the session state from the las... |
| `sp_get_folder` | R | SP 2013+ | Get metadata about a folder by its server-relative URL. Includes item count, creation time, and l... |
| `sp_get_folder_files` | R | SP 2013+ | List all files directly inside a folder specified by server-relative URL. |
| `sp_get_folder_subfolders` | R | SP 2013+ | List all sub-folders directly inside a folder specified by server-relative URL. |
| `sp_get_folder_files_recursive` | R | SP 2013+ | Recursively list all files in a folder and every subfolder. Returns a flat list of file metadata ... |
| `sp_get_folder_by_resource_path` | R | SP 2013+ | Get folder metadata using the GetByServerRelativePath endpoint. Use this instead of sp_get_folder... |
| `sp_create_folder` | W | SP 2013+ | Create a new folder at the specified server-relative URL. Intermediate folders are not created au... |
| `sp_delete_folder` | W | SP 2013+ | Delete a folder and all its contents permanently by server-relative URL. |
| `sp_recycle_folder` | W | SP 2013+ | Move a folder and all its contents to the recycle bin. Returns the recycle bin item GUID. Prefer ... |
| `sp_download_folder_to_directory` | W | SP 2013+ | Download all files in a folder (recursively) to a local directory, mirroring the folder structure... |
| `sp_get_wopi_frame_url` | R | SP 2013+ | Get the Office Online Server (WOPI) frame URL for viewing or editing a file in a browser. action ... |

---

## Batch Operations (1 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_execute_batch` | W | SP 2016+ / Online | Execute multiple REST operations in a single batch HTTP request. operations is a JSON array where... |

---

## Users & Groups (18 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_current_user` | R | SP 2013+ | Get information about the currently authenticated user, including login name, email, and display ... |
| `sp_get_site_users` | R | SP 2013+ | Get all users who have been given access to the site collection. |
| `sp_get_user_by_id` | R | SP 2013+ | Get user details by their integer ID. |
| `sp_get_user_by_login` | R | SP 2013+ | Get user details by their login name, e.g. `DOMAIN\username` or `i:0#.w\|domain\user`. |
| `sp_ensure_user` | W | SP 2013+ | Ensure a user exists in the site user collection by login name. Returns the user object, adding t... |
| `sp_get_my_profile` | R | SP 2013+ | Get all user profile properties for the currently authenticated user via the SharePoint People Ma... |
| `sp_get_user_profile` | R | SP 2013+ | Get all user profile properties for a specific user by their account name (claims login, e.g. 'i:... |
| `sp_get_user_effective_permissions` | R | SP 2013+ | Get the effective base permissions of a specific user on the site web. Provide the user's login n... |
| `sp_get_user_alerts` | R | SP 2013+ | List all alerts configured for a specific user by login name. |
| `sp_get_site_groups` | R | SP 2013+ | Get all SharePoint groups on the site. |
| `sp_get_group_by_id` | R | SP 2013+ | Get a SharePoint group by its integer ID. |
| `sp_get_group_by_name` | R | SP 2013+ | Get a SharePoint group by its display name. |
| `sp_get_group_members` | R | SP 2013+ | Get all members of a SharePoint group by group ID. |
| `sp_create_group` | W | SP 2013+ | Create a new SharePoint group. |
| `sp_delete_group` | W | SP 2013+ | Delete a SharePoint group by its integer ID. |
| `sp_add_user_to_group` | W | SP 2013+ | Add a user to a SharePoint group by group ID and user login name. |
| `sp_remove_user_from_group` | W | SP 2013+ | Remove a user from a SharePoint group by group ID and user login name. |
| `sp_search_principals` | R | SP 2013+ | Search for users, groups, and distribution lists by name or email using the SharePoint People Pic... |

---

## Permissions & Sharing (14 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_role_definitions` | R | SP 2013+ | Get all available role definitions (permission levels) for the site, such as Full Control, Contri... |
| `sp_create_role_definition` | W | SP 2013+ | Create a new role definition (permission level) on the site. Specify name, description, and a 64-... |
| `sp_update_role_definition` | W | SP 2013+ | Update an existing role definition. You can change the name, description, and/or permissions bitm... |
| `sp_delete_role_definition` | W | SP 2013+ | Delete a role definition (permission level) by its integer ID. This is permanent. |
| `sp_get_role_assignments` | R | SP 2013+ | Get all role assignments (who has what permission) on the current web. |
| `sp_break_web_inheritance` | W | SP 2013+ | Break role inheritance on the web so it can have unique permissions. Optionally copy existing ass... |
| `sp_reset_web_inheritance` | W | SP 2013+ | Reset the web to inherit permissions from its parent site. |
| `sp_add_web_permission` | W | SP 2013+ | Add a permission (role assignment) to the web for a principal (user or group). Use sp_get_role_de... |
| `sp_remove_web_permission` | W | SP 2013+ | Remove a permission (role assignment) from the web for a principal. |
| `sp_get_web_effective_permissions` | R | SP 2013+ | Get the effective base permissions of the current user on the site web. Returns High/Low bitmask ... |
| `sp_get_sharing_info` | R | SP 2013+ | Get sharing information for a list item, including shared links, external users, and sharing status. |
| `sp_create_sharing_link` | W | SP 2013+ | Create a sharing link for a list item. Link kinds: 1=view, 2=edit, 5=anonymous view, 6=anonymous ... |
| `sp_share_object` | W | SP 2013+ | Directly share a file, folder, or item with one or more users. Provide the absolute URL, login na... |
| `sp_unshare_object` | W | SP 2013+ | Remove all sharing from a file or item (revokes all sharing links and direct shares). Provide the... |

---

## Search (5 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_search` | R | SP 2013+ | Search SharePoint content using KQL (Keyword Query Language). Returns matched items with their ma... |
| `sp_search_post` | R | SP 2013+ | Search the SharePoint index using a POST request — identical parameters to sp_search but avoids U... |
| `sp_search_people` | R | SP 2013+ | Search for people in the SharePoint user profile store. Returns display name, job title, departme... |
| `sp_suggest` | R | SP 2013+ | Get search query suggestions for autocomplete based on a partial query string. |
| `sp_get_query_suggestions` | R | SP 2013+ | Get query suggestions and popular completions for a partial search string. Returns an array of su... |

---

## Managed Metadata (18 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_term_store_groups` | R | SP 2019+ / Online | List all term groups in the default term store. Requires SharePoint 2019+ or SharePoint Online (u... |
| `sp_get_term_sets` | R | SP 2019+ / Online | List all term sets within a term group. Provide the group GUID from sp_get_term_store_groups. Req... |
| `sp_get_terms` | R | SP 2019+ / Online | List all terms in a term set. Provide the set GUID from sp_get_term_sets. Requires SP 2019+. |
| `sp_get_term` | R | SP 2019+ / Online | Get a single term by its GUID within a term set. Returns the full term object including labels, d... |
| `sp_get_term_set` | R | SP 2019+ / Online | Get a single term set by its GUID. Returns displayName, description, isOpen, createdDateTime, and... |
| `sp_get_term_children` | R | SP 2019+ / Online | Get the direct child terms of a term. Use this to walk the hierarchy one level at a time. Returns... |
| `sp_search_terms` | R | SP 2019+ / Online | Search for terms by label across the default term store. Optionally restrict to a specific set_id... |
| `sp_create_term` | W | SP 2019+ / Online | Create a new term in a term set. Provide the set GUID, display label, and BCP-47 language tag (de... |
| `sp_update_term` | W | SP 2019+ / Online | Update a term — rename labels, add or change descriptions, or deprecate/re-enable it. Provide lab... |
| `sp_delete_term` | W | SP 2019+ / Online | Delete a term by its GUID from a term set. This is permanent. Requires SP 2019+. |
| `sp_create_child_term` | W | SP 2019+ / Online | Create a child term under an existing parent term, building a hierarchical taxonomy. Provide the ... |
| `sp_create_term_group` | W | SP 2019+ / Online | Create a new term group in the default term store. Requires SP 2019+ or SharePoint Online. |
| `sp_update_term_group` | W | SP 2019+ / Online | Rename a term group or update its description. Only provide the fields you want to change. Requir... |
| `sp_delete_term_group` | W | SP 2019+ / Online | Delete a term group and all its term sets and terms. This is permanent. Requires SP 2019+. |
| `sp_create_term_set` | W | SP 2019+ / Online | Create a term set inside a term group. Provide the parent group_id GUID, a display name, and a BC... |
| `sp_update_term_set` | W | SP 2019+ / Online | Update a term set's description or open/closed status. Omit fields you don't want to change. Requ... |
| `sp_delete_term_set` | W | SP 2019+ / Online | Delete a term set and all its terms. This is permanent. Requires SP 2019+. |
| `sp_create_taxonomy_field` | W | SP 2019+ / Online | Create a managed metadata (TaxonomyFieldType) column on a SharePoint list and attempt to wire it ... |

---

## Modern Pages, Wiki & Document Sets (20 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_site_pages` | R | SP 2019+ / Online | List all pages in the Site Pages library. Returns metadata for each page including Title, FileRef... |
| `sp_create_site_page` | W | SP 2019+ / Online | Create a new modern page in the Site Pages library. After creation, use sp_publish_file with the ... |
| `sp_get_page` | R | SP 2019+ / Online | Get a single modern page by item ID, including CanvasContent1 (web part regions), LayoutWebpartsC... |
| `sp_update_page` | W | SP 2019+ / Online | Update fields on a modern page item. Pass any writable page fields as a JSON object, e.g. {\"Titl... |
| `sp_get_page_canvas_content` | R | SP 2019+ / Online | Get the CanvasContent1 field of a modern page parsed as JSON (array of section objects containing... |
| `sp_update_page_canvas_content` | W | SP 2019+ / Online | Replace the CanvasContent1 (canvas sections/web parts) on a modern page. Provide the JSON string ... |
| `sp_list_page_web_parts` | R | SP 2019+ / Online | List all web part descriptors embedded in a modern page's canvas (CanvasContent1). Returns webPar... |
| `sp_get_page_liked_by` | R | SP 2019+ / Online | List users who have liked a page. Provide the item ID from sp_get_site_pages. Requires SP 2019+ o... |
| `sp_get_page_comments` | R | SP 2019+ / Online | List comments on a modern page item. Requires SP 2019+ or SharePoint Online. |
| `sp_add_page_comment` | W | SP 2019+ / Online | Add a text comment to a modern page item. Requires SP 2019+ or SharePoint Online. |
| `sp_delete_page_comment` | W | SP 2019+ / Online | Delete a comment from a modern page by page item ID and comment ID. Requires SP 2019+ or SharePoi... |
| `sp_promote_page_as_news` | W | SP 2019+ / Online | Promote a modern page as a news post (sets PromotedState=1). Call sp_publish_file with the page's... |
| `sp_demote_page_from_news` | W | SP 2019+ / Online | Demote a news post back to a regular page (sets PromotedState=0). Requires SP 2019+. |
| `sp_copy_page` | W | SP 2019+ / Online | Copy a modern page by duplicating its canvas content into a new page with a new title. The copy i... |
| `sp_create_wiki_page` | W | SP 2013+ | Create a wiki page using AddTemplateFile. Works on all SharePoint versions. Provide the folder's ... |
| `sp_update_wiki_page` | W | SP 2013+ | Update the HTML body (WikiField) of an existing wiki page by list item ID. Works on all SharePoin... |
| `sp_create_web_part_page` | W | SP 2013+ | Create a classic web part page using AddTemplateFile (templateFileType=0). Works on all SharePoin... |
| `sp_create_document_set` | W | SP 2013+ | Create a document set folder in a library. Requires the Document Set content type to be added to ... |
| `sp_get_document_set_contents` | R | SP 2013+ | List files inside a document set folder by its server-relative URL. Compatible with SP 2010+. |
| `sp_get_content_approval_report` | R | SP 2013+ | Generate a content approval status report for a library. Returns counts of pending, approved, and... |

---

## Hub Sites & Site Designs (7 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_hub_sites` | R | Online only | List all hub sites in the tenant. Requires SharePoint 2019+ or SharePoint Online. |
| `sp_register_hub_site` | W | Online only | Register the current site collection as a hub site. Requires SP 2019+. |
| `sp_unregister_hub_site` | W | Online only | Unregister the current site collection from being a hub site. Requires SP 2019+. |
| `sp_join_hub_site` | W | Online only | Associate the current site with a hub site by the hub's GUID. Requires SP 2019+. |
| `sp_get_site_designs` | R | Online only | List all site designs available in the tenant. SharePoint Online only. |
| `sp_apply_site_design` | W | Online only | Apply a site design to a web by its GUID and the web's absolute URL. SharePoint Online only. |
| `sp_get_site_scripts` | R | Online only | List all site scripts available in the tenant. SharePoint Online only. |

---

## Navigation & Branding (6 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_top_nav_nodes` | R | SP 2013+ | List all nodes in the site's top navigation bar. |
| `sp_get_quick_launch_nodes` | R | SP 2013+ | List all nodes in the site's quick launch (left navigation) bar. |
| `sp_add_top_nav_node` | W | SP 2013+ | Add a navigation node to the top navigation bar. |
| `sp_add_quick_launch_node` | W | SP 2013+ | Add a navigation node to the quick launch (left nav) bar. |
| `sp_update_nav_node` | W | SP 2013+ | Update an existing navigation node's title, URL, or external flag by its integer ID. |
| `sp_delete_nav_node` | W | SP 2013+ | Delete a navigation node by its integer ID. Removes it from whichever nav bar it belongs to. |

---

## Features & Recycle Bin (10 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_web_features` | R | SP 2013+ | List all activated features on the current web. Each feature has a DefinitionId GUID and DisplayN... |
| `sp_activate_web_feature` | W | SP 2013+ | Activate a web-scoped SharePoint feature by its GUID. Use force=true to re-activate an already-ac... |
| `sp_deactivate_web_feature` | W | SP 2013+ | Deactivate a web-scoped SharePoint feature by its GUID. |
| `sp_get_site_features` | R | SP 2013+ | List all activated features on the site collection. Each feature has a DefinitionId GUID and Disp... |
| `sp_activate_site_feature` | W | SP 2013+ | Activate a site-collection-scoped SharePoint feature by its GUID. |
| `sp_deactivate_site_feature` | W | SP 2013+ | Deactivate a site-collection-scoped SharePoint feature by its GUID. |
| `sp_get_recycle_bin` | R | SP 2013+ | List all items in the web recycle bin (first stage). Each item has an Id GUID, Title, DeletedDate... |
| `sp_restore_recycle_bin_items` | W | SP 2013+ | Restore one or more items from the recycle bin. Provide item GUIDs from sp_get_recycle_bin as a c... |
| `sp_delete_recycle_bin_item` | W | SP 2013+ | Permanently delete a single item from the recycle bin by its GUID. This cannot be undone. |
| `sp_empty_recycle_bin` | W | SP 2013+ | Permanently delete all items in the web recycle bin (empty recycle bin). This cannot be undone. |

---

## Change Tracking & Events (7 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_web_changes` | R | SP 2013+ | Query changes at the web (site) level using SP.ChangeQuery. Returns an array of change objects ea... |
| `sp_get_alerts` | R | SP 2013+ | List all email/SMS alerts configured for the currently authenticated user. |
| `sp_create_alert` | W | SP 2013+ | Create an alert on a list for the current user. Event types: 1=All changes, 2=Item added, 3=Item ... |
| `sp_delete_alert` | W | SP 2013+ | Delete an alert by its GUID. |
| `sp_get_web_event_receivers` | R | SP 2013+ | List all remote event receivers registered on the current web. |
| `sp_add_event_receiver` | W | SP 2013+ | Register a remote event receiver on the web or a specific list. If list_title is provided the rec... |
| `sp_delete_event_receiver` | W | SP 2013+ | Delete a remote event receiver by GUID. If list_title is provided the receiver is removed from th... |

---

## Tenant Administration (18 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_create_modern_site` | W | Online only | [SharePoint Online only] Create a modern site collection. web_template: 'STS#3'=Team site, 'SITEP... |
| `sp_list_deleted_sites` | R | Online only | [SharePoint Online only] List deleted site collections in the tenant recycle bin. Routes to the t... |
| `sp_restore_deleted_site` | W | Online only | [SharePoint Online only] Restore a deleted site collection from the tenant recycle bin by its ful... |
| `sp_permanently_delete_site` | W | Online only | [SharePoint Online only] Permanently delete a site from the tenant recycle bin. IRREVERSIBLE — th... |
| `sp_get_tenant_properties` | R | Online only | [SharePoint Online only] Get tenant-level properties including storage quota, sharing settings, a... |
| `sp_get_tenant_sharing_settings` | R | Online only | [SharePoint Online only] Get a concise summary of the tenant's external sharing, link type, and g... |
| `sp_list_tenant_apps` | R | Online only | List all apps available in the tenant app catalog. Returns Title, AppId, Deployed, and AppCatalog... |
| `sp_get_tenant_app` | R | Online only | Get details for a specific app in the tenant app catalog by its GUID (from sp_list_tenant_apps). |
| `sp_deploy_tenant_app` | W | Online only | Deploy an app from the tenant app catalog. Set skip_feature_deployment=true to enable the app ten... |
| `sp_retract_tenant_app` | W | Online only | Retract a deployed app from the tenant app catalog. The app remains in the catalog but is no long... |
| `sp_get_tenant_theme_options` | R | Online only | Get tenant theming options including the active theme package and list of available themes. [Shar... |
| `sp_apply_theme_to_site` | W | Online only | Apply a theme to the current site. Provide the theme package JSON string (palette + fonts) obtain... |
| `sp_get_cdn_origins` | R | Online only | [SharePoint Online only] Get CDN origins for the tenant. cdn_type: 0=Public CDN, 1=Private CDN. R... |
| `sp_add_cdn_origin` | W | Online only | [SharePoint Online only] Add a CDN origin to the tenant. cdn_type: 0=Public, 1=Private. origin_ur... |
| `sp_get_external_users` | R | Online only | [SharePoint Online only] List external (guest) users in the tenant. Supports pagination via page_... |
| `sp_remove_external_users` | W | Online only | [SharePoint Online only] Remove external users from the tenant by their UniqueId values (from sp_... |
| `sp_get_site_storage_metrics` | R | SP 2019+ / Online | Get storage usage metrics for the current site collection: Used, Allocated, and UsageWarningLevel... |
| `sp_get_site_governance_report` | R | SP 2019+ / Online | Get a site-level governance snapshot combining storage metrics and site properties. For external ... |

---

## Classic Workflows (6 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_workflow_templates` | R | SP 2013+ | List all SP 2010 workflow templates available on the current web. Returns Id, Name, and IsDeclara... |
| `sp_get_list_workflow_associations` | R | SP 2013+ | List workflow associations on a list or library. Returns association Id (GUID needed to start wor... |
| `sp_get_list_item_workflow_instances` | R | SP 2013+ | List workflow instances currently running or completed on a specific list item. Returns instance ... |
| `sp_get_web_workflow_instances` | R | SP 2013+ | List all workflow instances across the current web. Useful for a site-wide workflow health overvi... |
| `sp_terminate_workflow_instance` | W | SP 2013+ | Terminate (cancel) a running workflow instance by its GUID. The instance GUID comes from sp_get_l... |
| `sp_start_list_item_workflow` | W | SP 2013+ | Start a workflow on a list item by its association GUID. Obtain association_id from sp_get_list_w... |

---

## Custom Actions (6 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_web_custom_actions` | R | SP 2013+ | List all user custom actions registered on the current web (site). Returns Id, Title, Location, S... |
| `sp_add_web_custom_action` | W | SP 2013+ | Add a user custom action to the current web. location: 'ScriptLink' (inject JS/CSS), 'CommandUI.R... |
| `sp_delete_web_custom_action` | W | SP 2013+ | Delete a web-scoped custom action by its GUID (from sp_get_web_custom_actions). |
| `sp_get_site_custom_actions` | R | SP 2013+ | List all user custom actions registered on the site collection. Site-collection actions are visib... |
| `sp_add_site_custom_action` | W | SP 2013+ | Add a user custom action to the site collection. Site-collection actions are visible to all webs.... |
| `sp_delete_site_custom_action` | W | SP 2013+ | Delete a site-collection-scoped custom action by its GUID (from sp_get_site_custom_actions). |

---

## Analytics, Audit & Compliance (6 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_site_usage` | R | SP 2013+ | Get basic usage statistics for the site collection: Bandwidth (bytes), Hits, Storage (bytes), Sto... |
| `sp_get_audit_settings` | R | SP 2013+ | Get the current audit event settings for the site collection: AuditMaskType bitmask and log trimm... |
| `sp_set_audit_settings` | W | SP 2013+ | Update the audit event bitmask (and optionally the log trimming period) for the site collection. ... |
| `sp_declare_item_as_record` | W | SP 2013+ | Declare a list item as an in-place record. The item stays in place but is locked from modificatio... |
| `sp_undeclare_item_from_record` | W | SP 2013+ | Undeclare an in-place record, restoring normal edit and delete permissions. Requires the In-Place... |
| `sp_get_item_record_status` | R | SP 2013+ | Check whether a list item is declared as an in-place record. Returns ComplianceAssetId and _IsRec... |

---

## Model-Assistive Tools (18 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_resolve_target` | R | SP 2013+ | Search across lists, files, and users/groups simultaneously and return ranked candidates with opa... |
| `sp_resolve_list` | R | SP 2013+ | Resolve a free-text query to matching SharePoint lists and return ranked candidates with spx: han... |
| `sp_resolve_file` | R | SP 2013+ | Resolve a free-text query to matching SharePoint files via KQL search and return ranked candidate... |
| `sp_resolve_user_or_group` | R | SP 2013+ | Resolve a free-text query to matching SharePoint users or groups via the People Picker and return... |
| `sp_inspect_handle` | R | SP 2013+ | Decode an opaque spx: resource handle and fetch the current metadata for that resource from Share... |
| `sp_get_document_card` | R | SP 2013+ | Assemble a knowledge card for a list item: metadata (with file and author expansion), effective p... |
| `sp_get_file_card` | R | SP 2013+ | Return an enriched metadata card for a SharePoint file: name, title, size, author, last-modified ... |
| `sp_get_folder_card` | R | SP 2013+ | Return a summary card for a SharePoint folder or document library: file count, subfolder count, t... |
| `sp_search_cards` | R | SP 2013+ | Run a full-text search and return model-ready cards instead of raw SharePoint JSON. Each card inc... |
| `sp_extract_text` | R | SP 2013+ | Extract plain text from a SharePoint file and return it directly in the response. Supported forma... |
| `sp_get_text_chunks` | R | SP 2013+ | Read a plain-text file incrementally by returning one bounded chunk at a time. Call with chunk_in... |
| `sp_describe_list_for_model` | R | SP 2013+ | Return a model-friendly schema for a SharePoint list: writable fields with type, required flag, c... |
| `sp_validate_item_fields` | R | SP 2013+ | Validate a proposed field payload against a list's schema before writing. Returns valid=true/fals... |
| `sp_preview_item_update` | R | SP 2013+ | Fetch the current state of a list item and compute a before/after diff for proposed field changes... |
| `sp_permission_summary` | R | SP 2013+ | Summarise all role assignments on a SharePoint list, or the site web if list_title is omitted. Re... |
| `sp_explain_access` | R | SP 2013+ | Decode a user's effective base permissions on the site web or a specific list and return named pe... |
| `sp_changes_digest` | R | SP 2013+ | Return a summary of recent changes to a SharePoint list: total count, counts by type (adds/update... |
| `sp_stale_content_report` | R | SP 2013+ | Find files in a folder or document library that have not been modified in stale_days days (defaul... |

---

## Power Automate (1 tool)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_trigger_flow` | W | Cloud only | Trigger a Power Automate flow via its HTTP request trigger URL. The trigger_url must be the full webhook URL from the flow's "When an HTTP request is received" trigger card — it contains an embedded SAS token and is self-authenticating. No SharePoint auth headers are added. Returns the HTTP status code and response body (202 Accepted is normal; body is null). |

---

## Raw Access & Utility (3 tools)

| Tool | R/W | SP Version | Description |
|------|-----|-----------|-------------|
| `sp_get_digest` | R | SP 2013+ | Fetch the current form digest value used for write operations. Useful for debugging authenticatio... |
| `sp_raw_get` | R | SP 2013+ | Make a raw GET request to any SharePoint REST API endpoint path (relative to /_api). Useful for a... |
| `sp_raw_post` | W | SP 2013+ | Make a raw POST request to any SharePoint REST API endpoint. Provide the path relative to /_api a... |

---

*Total: 275 tools.*

---

## Migration Guide: v1.x → v2.x

### Breaking changes

**`SpError` has a new `OData` variant.**
Code that does exhaustive matching on `SpError` must add a branch for `SpError::OData { status, code, message }`.

**`Config` struct has two new required fields** when constructed directly.
Add `max_concurrent: 0, audit_log: false` to any direct struct literals.

### Non-breaking additions (v2.x → v3.x)

- All v2.x tool names are present in v3.x — no renames or removals.
- 92 new tools added across v2.2–v3.2 (183 → 275).
- New client modules: `batch`, `admin`, `pages` (expanded), `analytics`, `customactions`, `workflows`, `flows`.
- `Config` struct: two new fields in v3.2 — add `max_connections: 0, keep_alive_secs: 90` to any direct struct literals.

---

## Environment Variables Reference

| Variable | Default | Description |
|----------|---------|-------------|
| `SHAREPOINT_URL` | *(required)* | Base site URL, e.g. `https://sp.company.com/sites/mysite` |
| `SHAREPOINT_TOKEN` | — | Static bearer token (highest priority) |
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
| `SHAREPOINT_READ_ONLY` | `false` | Block all write operations at the MCP layer |
| `SHAREPOINT_MAX_RETRIES` | `3` | Max retry attempts on 429/502/503/504 and network errors |
| `SHAREPOINT_MAX_CONCURRENT` | `0` (unlimited) | Max simultaneous in-flight HTTP requests |
| `SHAREPOINT_MAX_CONNECTIONS` | `0` (reqwest default) | Max idle connections per host in the connection pool |
| `SHAREPOINT_KEEP_ALIVE_SECS` | `90` | TCP keep-alive interval in seconds; set to `0` to disable |
| `SHAREPOINT_AUDIT_LOG` | `false` | Log all write operations at INFO level via `tracing` |
