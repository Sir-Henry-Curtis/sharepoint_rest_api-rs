# SharePoint Parity Matrix

**Reference:** `Office365-REST-Python-Client 2.6.x` (SharePoint functionality only)
**This crate:** `sharepoint-mcp v3.2.0` — 275 MCP tools, dual library + binary

Coverage levels:
- **Full** — first-class typed client methods, MCP tools, tests, and docs
- **Basic** — key operations covered; some edge cases or advanced parameters use `sp_raw_get`/`sp_raw_post`
- **Partial** — read or write only, or limited to the most common paths
- **Raw** — reachable via `sp_raw_get`/`sp_raw_post` but no typed wrapper exists
- **Out of scope** — explicitly not planned; see bottom of this file

---

## Core SharePoint Object Model

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Webs** | Full | **Full** | Get, create, update, delete, sub-webs, site properties, regional settings |
| **Lists** | Full | **Full** | CRUD, fields, content types, views, CAML, OData, pagination, RenderListDataAsStream |
| **List Items** | Full | **Full** | CRUD, attachments, versions, recycle, MERGE override, ETag-safe writes, CAML, OData, auto-paging |
| **Files** | Full | **Full** | Upload (single + chunked + resumable sessions), download (to base64 or local path), versions, checkout/checkin, publish/approve, move, copy, recycle, `$value` update, ResourcePath, delete-all versions, folder mirror download |
| **Folders** | Full | **Full** | Get, create, delete, recycle, recursive listing, ResourcePath |
| **Users** | Full | **Full** | Current user, site users, lookup by ID/login, ensure user, user profile (People Manager) |
| **Groups** | Full | **Full** | CRUD, members, principal search |
| **Permissions** | Full | **Full** | Role definitions CRUD, web/list/item role assignments, inheritance break/reset, effective permissions |
| **Sharing** | Full | **Full** | Sharing links (org/anon/view/edit), direct share, unshare, sharing information |
| **Navigation** | Full | **Full** | Top nav and quick launch read/create/update/delete |
| **Content Types** | Partial | **Basic** | Web-level content types read/create/delete; list content types + field links covered; no content type update |
| **Site Properties** | Partial | **Basic** | Read site properties, regional settings, apply theme, set logo |
| **Features** | Basic | **Full** | Web and site-collection feature activate/deactivate |
| **Recycle Bin** | Partial | **Full** | List, restore by GUID list, delete single, empty web recycle bin |

---

## Search

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **KQL Search** | Full | **Full** | GET + POST queries, result normalization, selected properties, source IDs, sort, refiners, refinement filters |
| **People Search** | Full | **Full** | People search with display name, job title, department, email |
| **Query Suggestions** | Basic | **Full** | Autocomplete via `fprequerysuggestions` |
| **Search Cards** | Basic | **Full** | `sp_get_document_card` composite card; `sp_extract_text` plain-text extraction with chunking |

---

## Change Tracking and Events

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Change Queries** | Basic | **Full** | Web and list change tokens, `GetListItemChangesSinceToken`, incremental sync |
| **Alerts** | Basic | **Full** | Create, list, delete alerts for current and named users |
| **Webhooks** | Basic | **Full** | List subscription CRUD (SP 2016+/Online) |
| **Event Receivers** | Basic | **Full** | Web and list remote event receivers (on-prem automation) |

---

## User Profiles

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **People Manager** | Full | **Full** | `GetMyProperties`, `GetPropertiesFor` |
| **Profile updates** | Full | **Deferred** | Writing profile properties is an admin operation with limited REST support |
| **Audiences** | Basic | **Deferred** | No stable REST surface for on-prem |

---

## Managed Metadata (Taxonomy)

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Term store reads** | Full | **Full** | Groups, sets, terms via v2.1 API (SP 2019+/Online) |
| **Term CRUD** | Full | **Full** | Create, update, delete terms; child terms; term relations |
| **Term set CRUD** | Full | **Full** | Create, update, delete term sets |
| **Term group CRUD** | Full | **Full** | Create, delete term groups |
| **Taxonomy field helpers** | Full | **Basic** | Create managed metadata site columns via REST; hidden note-field wiring is best-effort and may require fallback XML on some SP versions |
| **Term search** | Basic | **Full** | `sp_search_terms` with text query |

---

## Modern Pages and Publishing

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Site Pages CRUD** | Full | **Basic** | List, create, get, update, copy, delete modern pages; canvas content read/write; web part descriptor list. First-class add/update/remove web part operations and page template/scheduling workflows are not yet implemented. |
| **Page likes** | Basic | **Full** | `sp_get_page_liked_by`, `sp_like_page`, `sp_unlike_page` |
| **Page comments** | Basic | **Full** | List, add, delete page comments |
| **News promotion** | Basic | **Full** | Promote/demote pages as news posts |
| **Wiki pages** | Basic | **Full** | Create and update wiki pages via REST |
| **Classic web part pages** | Basic | **Full** | Create classic web part pages |
| **Document sets** | Full | **Full** | Create document sets, list contents |
| **Content approval** | Basic | **Full** | Content approval report by moderation status |

---

## Hub Sites and Site Designs (SP 2019+ / Online)

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Hub sites** | Basic | **Full** | List, register, unregister, join (SP 2019+/Online) |
| **Site designs** | Basic | **Full** | List and apply site designs (Online only) |
| **Site scripts** | Basic | **Partial** | List only; create/update/delete deferred |

---

## Administration and Tenant (SharePoint Online)

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Modern site creation** | Full | **Full** | Team, communication, and group-connected sites via `SPSiteManager/Create` |
| **Deleted site restore** | Basic | **Full** | List, restore, permanently delete from admin recycle bin |
| **Tenant settings** | Full | **Full** | Get tenant properties, sharing settings |
| **App catalog** | Basic | **Basic** | List, get, deploy, retract tenant apps; package upload/remove and invitation workflows not covered |
| **Themes** | Basic | **Full** | Get theme options, apply theme to site |
| **CDN** | Basic | **Basic** | Get and add CDN origins (SP Online only); broader CDN management deferred |
| **External user management** | Basic | **Basic** | List (paginated, filterable), remove external users; invitation workflows not covered |
| **Storage and governance** | Basic | **Full** | Site storage metrics, governance report |

---

## Classic Workflows (SP 2013+)

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Workflow templates** | Basic | **Full** | List SP 2010 templates registered on the web |
| **List workflow associations** | Basic | **Full** | List associations with subscription GUIDs |
| **Workflow instances** | Basic | **Full** | Per-item and web-wide instance listing |
| **Workflow control** | Basic | **Full** | Start workflow on list item, terminate running instance |

See the Power Automate section below for the HTTP trigger integration.

---

## Power Automate (Cloud)

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **HTTP trigger** | ❌ | **Basic** | `sp_trigger_flow` — POST JSON to a Power Automate HTTP trigger URL; self-authenticating SAS token; no SharePoint auth headers added; cloud-only |
| **Flow management** | ❌ | **Out of scope** | Creating, listing, or managing flows via the Power Automate REST API is not a SharePoint REST concern |

This is a cloud convenience integration. It is outside Microsoft SharePoint REST parity and outside Python SharePoint client parity — classified separately from the SharePoint domain table above.

---

## Custom Actions

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Web-scoped custom actions** | Basic | **Full** | List, add, delete (ScriptLink, ribbon, ECB, SPFx app customizers) |
| **Site-scoped custom actions** | Basic | **Full** | List, add, delete at site collection scope |

---

## Analytics, Audit, and Compliance

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Site usage** | Basic | **Full** | Bandwidth, hits, storage, visits |
| **Audit settings** | Basic | **Full** | Read and write audit event bitmask, log trimming retention |
| **In-place records management** | Basic | **Full** | Declare/undeclare items as records, check record status |

---

## Authentication

| Auth Method | Python Client | This Crate | Notes |
|-------------|--------------|------------|-------|
| Basic (username/password) | ✅ | ✅ | On-prem FBA/NTLM fallback |
| Bearer token | ✅ | ✅ | Static token, never refreshed |
| Cookie (FedAuth) | ✅ | ✅ | Full `Cookie` header value |
| Azure AD client credentials | ✅ | ✅ | Token cached until 60 s before expiry |
| Custom token provider | ✅ | ✅ | `TokenProvider` trait with `get_token()` |
| Certificate auth | ✅ | ✅ | First-class `AuthMode::Certificate` (RS256 JWT assertion, `cert-auth` feature); configure via `SHAREPOINT_CERTIFICATE_PEM`/`SHAREPOINT_CERTIFICATE_PATH` + `SHAREPOINT_CERTIFICATE_THUMBPRINT` |
| Device code | ✅ | ✅ | `begin_device_code_flow` / `poll_device_code_token` helpers in `src/device_code.rs` |
| Interactive browser | ✅ | **Deferred** | MCP server is non-interactive; library can wrap via `TokenProvider` |
| NTLM (native) | ✅ | **Deferred** | Requires SSPI/GSSAPI bindings — research spike planned |

---

## Protocol Correctness

| Feature | Python Client | This Crate | Notes |
|---------|--------------|------------|-------|
| Form digest cache | ✅ | ✅ | 25-min TTL, auto-refresh on 403 |
| OData verbose JSON | ✅ | ✅ | `application/json;odata=verbose` |
| `X-HTTP-Method: MERGE` | ✅ | ✅ | `merge()` / `merge_if_match()` for on-prem compat |
| `X-HTTP-Method: DELETE` | ✅ | ✅ | `delete_override()` |
| ETag optimistic concurrency | ✅ | ✅ | `IF-MATCH: etag` on PATCH and DELETE |
| `$skiptoken` paging | ✅ | ✅ | Opaque continuation token for list items |
| ResourcePath (`%`/`#` names) | ✅ | ✅ | `GetByServerRelativePath(decodedUrl='...')` |
| `$value` file/attachment | ✅ | ✅ | Binary content update via PUT |
| `GetListItemChangesSinceToken` | ✅ | ✅ | Incremental list sync |
| `$batch` requests | ✅ | ✅ | GET ops as top-level parts; write ops in ChangeSet envelope. SP 2016+/Online. |
| Retry on 429/503 | ✅ | ✅ | Exponential backoff, `Retry-After` header |
| Concurrency limiting | Partial | ✅ | `SHAREPOINT_MAX_CONCURRENT` semaphore |
| Audit logging | ❌ | ✅ | `SHAREPOINT_AUDIT_LOG` — writes logged at INFO |
| Structured OData errors | Partial | ✅ | `SpError::OData { code, message }` |

---

## Model-Assistive Tools (No Python Equivalent)

| Tool | Description |
|------|-------------|
| `sp_resolve_target` | Ranked resolution across lists, files, and search — canonical resource handle |
| `sp_get_document_card` | Composite metadata + permissions + versions card in one call |
| `sp_extract_text` | Plain-text extraction from Office/PDF files with source-preserving chunking |
| `sp_get_permission_summary` | Human-readable permission explanation for a resource |
| `sp_preview_update` | Safe preview of what a list item update would change |
| `sp_get_change_digest` | Summarized recent changes to a list |
| `sp_get_stale_content` | Report on items not modified within a threshold period |
| `sp_explain_access` | Explains why a user does or doesn't have access to a resource |
| `sp_plan_list_schema` | Schema validation and safe change planning for list fields |

---

## Intentionally Out of Scope

The following Python client domains have no planned SharePoint REST equivalent in this crate:

- Microsoft Graph (Outlook, Teams, Planner, OneNote, Bookings, Intune, Education)
- SharePoint Add-in packaging and cross-domain libraries
- Browser UI automation as a substitute for REST endpoints
- Storing secrets outside user-provided configuration
- SharePoint Syntex / Content Center (no stable on-prem REST surface)
- Marketplace and app principal management (Graph-preferred; no typed wrappers planned)
- Secure Store Service (no stable public REST surface)
- Migration and mount APIs (deferred until a real automation use case appears)
