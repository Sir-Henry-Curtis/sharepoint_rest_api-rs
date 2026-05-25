# SharePoint Parity Matrix

**Reference:** `Office365-REST-Python-Client 2.6.x` (SharePoint functionality only)
**This crate:** `sharepoint-mcp v2.1.0` — 183 MCP tools, dual library + binary

Coverage levels:
- **Full** — first-class typed client methods, MCP tools, tests, and docs
- **Basic** — key operations covered; some edge cases or advanced parameters use `sp_raw_get`/`sp_raw_post`
- **Partial** — read or write only, or limited to the most common paths
- **Raw** — reachable via `sp_raw_get`/`sp_raw_post` but no typed wrapper exists
- **Deferred** — explicitly out of scope for now; tracked in ROADMAP

---

## Core SharePoint Object Model

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Webs** | Full | **Full** | Get, create, update, delete, sub-webs, site properties, regional settings |
| **Lists** | Full | **Full** | CRUD, fields, content types, views, CAML, OData, pagination, RenderListDataAsStream |
| **List Items** | Full | **Full** | CRUD, attachments, versions, recycle, MERGE override, ETag-safe writes, CAML, OData, auto-paging |
| **Files** | Full | **Full** | Upload (single + chunked), download, versions, checkout/checkin, publish/approve, move, copy, recycle, `$value` update, ResourcePath |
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
| **Search Cards** | Basic | **Partial** | `sp_get_document_card` composite helper; full search card format deferred to M19 |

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
| **Term CRUD** | Full | **Partial** | Create and delete terms; no term update, label management, or hierarchy helpers yet — M22 |
| **Term set CRUD** | Full | **Deferred** | M22 |
| **Term group CRUD** | Full | **Deferred** | M22 |
| **Taxonomy field helpers** | Full | **Deferred** | Creating managed metadata fields via REST is complex; M22 |
| **Term search** | Basic | **Deferred** | M22 |

---

## Modern Pages and Publishing

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Site Pages CRUD** | Full | **Partial** | List and create modern pages (SP 2019+); no canvas/web-part content, scheduling — M23 |
| **Page likes** | Basic | **Basic** | `sp_get_page_liked_by` read-only |
| **Page comments** | Basic | **Deferred** | M23 |
| **Web parts** | Full | **Deferred** | M23 |
| **Classic/wiki pages** | Basic | **Deferred** | M23 |
| **Document sets** | Full | **Deferred** | M23 |
| **Publishing pages** | Full | **Deferred** | M23 |

---

## Hub Sites and Site Designs (SP 2019+ / Online)

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Hub sites** | Basic | **Full** | List, register, unregister, join (SP 2019+/Online) |
| **Site designs** | Basic | **Full** | List and apply site designs (Online only) |
| **Site scripts** | Basic | **Partial** | List only; create/update/delete deferred |

---

## Administration and Tenant

| Domain | Python Client Coverage | This Crate | Notes |
|--------|----------------------|------------|-------|
| **Site collection creation** | Full | **Deferred** | No stable REST path for on-prem; M24 for Online admin client |
| **Deleted site restore** | Basic | **Deferred** | M24 |
| **Tenant settings** | Full | **Deferred** | M24 — requires separate admin URL and auth scope |
| **App catalog** | Basic | **Deferred** | M24 |
| **External user management** | Basic | **Deferred** | M24 |

---

## Authentication

| Auth Method | Python Client | This Crate | Notes |
|-------------|--------------|------------|-------|
| Basic (username/password) | ✅ | ✅ | On-prem FBA/NTLM fallback |
| Bearer token | ✅ | ✅ | Static token, never refreshed |
| Cookie (FedAuth) | ✅ | ✅ | Full `Cookie` header value |
| Azure AD client credentials | ✅ | ✅ | Token cached until 60 s before expiry |
| Custom token provider | ✅ | ✅ | `TokenProvider` trait with `get_token()` |
| Certificate auth | ✅ | **Deferred** | M21 |
| Device code | ✅ | **Deferred** | M21 |
| Interactive browser | ✅ | **Deferred** | M21; MCP server remains non-interactive |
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
| `$batch` requests | ✅ | **Deferred** | M25 |
| Retry on 429/503 | ✅ | ✅ | Exponential backoff, `Retry-After` header |
| Concurrency limiting | Partial | ✅ | `SHAREPOINT_MAX_CONCURRENT` semaphore |
| Audit logging | ❌ | ✅ | `SHAREPOINT_AUDIT_LOG` — writes logged at INFO |
| Structured OData errors | Partial | ✅ | `SpError::OData { code, message }` |

---

## Intentionally Out of Scope

The following Python client domains have no planned SharePoint REST equivalent in this crate:

- Microsoft Graph (Outlook, Teams, Planner, OneNote, Bookings, Intune, Education)
- SharePoint Add-in packaging and cross-domain libraries
- Browser UI automation as a substitute for REST endpoints
- Storing secrets outside user-provided configuration
- Power Automate trigger wrappers
- SharePoint Syntex / Content Center (evaluate in M26)
- Marketplace and app principal management (evaluate in M26)
- Classic workflow services (evaluate in M26)

---

## Remaining High-Value Gaps (Ordered)

1. **`$batch` requests** (M25) — bulk operations in a single HTTP call
2. **Certificate and device-code auth** (M21) — enterprise auth completion
3. **Deep taxonomy CRUD** (M22) — term sets, labels, hierarchy
4. **Modern page content** (M23) — canvas, web parts, page lifecycle
5. **Tenant admin client** (M24) — site collection creation, deleted site restore
6. **Model-ready resolution** (M18) — `sp_resolve_target`, canonical resource handles
7. **Content extraction and chunking** (M19) — text extraction, source-preserving search cards
