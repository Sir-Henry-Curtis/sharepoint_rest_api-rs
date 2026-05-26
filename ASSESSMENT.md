# Current Codebase Assessment

Date: 2026-05-26

## Reader And Post-Read Action

This assessment is for the project maintainer deciding what to do next after the
v3.2 implementation stabilized. After reading it, the maintainer should be able
to separate implementation work from documentation cleanup, decide which parity
claims need softer wording, and prioritize the next small set of changes before
publishing the current story as settled.

## Executive Verdict

The codebase is on the right track, and the build/test baseline is stable.

The current implementation is no longer blocked by the earlier v3.0 concerns
around batch safety or missing ChangeSet support. The crate now presents as
`sharepoint-mcp` v3.2.0, exposes 275 MCP tools, has 140 read-only guard call
sites, and passes the full local Rust test suite when tests are allowed to bind
local mock-server ports.

The main remaining risk is documentation truth, not implementation direction.
`README.md`, `PARITY.md`, `ROADMAP.md`, and parts of `TOOLS.md` need a focused
refresh so version numbers, tool counts, guard counts, auth capabilities, Power
Automate scope, and long-tail parity claims all match the code.

## Verification Snapshot

- `cargo build` passes for `sharepoint-mcp v3.2.0`.
- `cargo test` passes with local port binding allowed for `wiremock`.
- Unit tests: 180 passed, 0 failed.
- Doc tests: 9 passed, 0 failed.
- The first sandboxed test attempt failed because `wiremock` could not bind local
  ports. That was an execution-environment restriction, not a code failure.
- Remaining compiler noise is limited to unused-import warnings:
  - `BatchOp` in the MCP server batch tool implementation.
  - `path_regex` in custom action tests.
- Current working tree state observed during assessment:
  - branch `master` tracking `origin/master`;
  - `ASSESSMENT.md` is untracked/new assessment material.

## Implementation State

The project now has a broad, coherent SharePoint automation surface:

- Core SharePoint object model: webs, lists, fields, content types, views, list
  items, attachments, files, folders, users, groups, permissions, sharing,
  recycle bin, features, navigation, alerts, event receivers, and change
  tracking.
- Protocol helpers: form digest caching, structured OData errors, retry/backoff,
  concurrency limiting, audit logging, MERGE/DELETE method overrides,
  ETag-aware writes, ResourcePath file/folder access, `$value` binary update,
  `$skiptoken`, auto-pagination, CAML queries, RenderListDataAsStream, and
  `GetListItemChangesSinceToken`.
- Batch support: `/_api/$batch` uses top-level GET parts and wraps write
  operations in a ChangeSet. Read-only mode now blocks batch payloads that
  include write operations.
- Auth: anonymous, Basic, static bearer, cookie/FedAuth, Azure AD client secret,
  first-class certificate auth, custom token provider, and device-code helper
  functions. Native NTLM and interactive browser auth remain intentionally
  deferred.
- Model-assistive MCP surface: resolvers, resource handles, search cards,
  document/file/folder cards, text extraction and chunking, schema-aware list
  helpers, update previews, permission summaries, access explanations, change
  digests, and stale-content reports.
- SharePoint Online and admin helpers: modern site creation, deleted-site
  restore/delete, tenant properties, app catalog list/get/deploy/retract,
  tenant theme options, CDN origin get/add, external user list/remove, storage
  metrics, and governance summaries.
- Advanced content helpers: modern pages, canvas content read/write, page web
  part listing, comments, likes, news promotion/demotion, page copy, wiki pages,
  classic web part page creation, document sets, and content approval reports.
- Long-tail SharePoint domains: deep v2.1 term store support, custom actions,
  classic workflows, analytics, audit settings, and in-place records management.
- Power Automate convenience: a cloud-only HTTP trigger wrapper that deliberately
  does not add SharePoint auth headers because the trigger URL is
  self-authenticating.

This is substantial implementation coverage and is consistent with the
project's stated direction: SharePoint REST first, MCP first, pragmatic Python
client parity, and agent safety through explicit read-only guards.

## Microsoft REST Parity

The library is strongly aligned with Microsoft's documented SharePoint REST
model for normal automation.

Microsoft's REST documentation centers on `/_api/site`, `/_api/web`, and walking
the SharePoint object model from those entry points. The crate follows that
shape through typed wrappers and raw `/_api` escape hatches. The implementation
also matches the documented model for form digest writes, OData query options,
list and item CRUD, file and folder operations, attachments, search GET/POST,
permissions, synchronization/change APIs, and batch requests.

The earlier batch concern is resolved in the current code. Microsoft documents
SharePoint REST `$batch` support for SharePoint Online and SharePoint 2016 and
later, with multipart request bodies, top-level read parts, ChangeSets for
writes, and no transactional all-or-nothing behavior. The current crate now
uses SharePoint 2016+/Online wording and wraps write operations in a ChangeSet.

The one Microsoft REST wording nuance to keep visible is list-item paging:
Microsoft documents `$skiptoken` for paging list items and notes that `$skip`
does not work with SharePoint list item queries. The crate exposes both because
raw OData-style parameters can still be useful in some contexts, but public docs
should describe `$skiptoken` as the reliable list-item paging path.

## Python Library Parity

The Python comparison target remains useful, but the correct standard is
"high-value SharePoint functionality", not full generated Microsoft 365 SDK
parity.

`Office365-REST-Python-Client` is broader than this crate. Its `ClientContext`
covers SharePoint REST object models, while its `GraphClient` covers wider
Microsoft Graph domains such as Outlook, OneDrive, Teams, OneNote, Planner,
users, and groups. It also exposes many generated or service-specific
SharePoint Online surfaces that this Rust crate should not blindly clone.

For daily SharePoint automation, this crate is close to the Python library in
the areas that matter most:

- Lists, list items, fields, content types, views, CAML, OData, and
  RenderListDataAsStream.
- Files, folders, uploads, chunked/resumable upload sessions, downloads,
  versions, checkout/checkin, publish/approve, move/copy, recycle, ResourcePath,
  and `$value` update.
- Users, groups, principal search, profiles, permissions, sharing, role
  assignments, effective permissions, and inheritance workflows.
- Search, change tracking, webhooks/subscriptions, event receivers, recycle bin,
  taxonomy v2.1, modern pages, document sets, admin helpers, custom actions, and
  classic workflows.

Python remains ahead in these areas:

- Native NTLM and interactive browser auth.
- Very broad generated object-model coverage across Microsoft 365 and obscure
  SharePoint Online services.
- Deeper tenant administration surfaces, including many reports, policies,
  Syntex/content-center, migration, billing, Copilot, home-site, multi-geo, and
  newer Online-only endpoints.
- Richer first-class page and publishing service operations, especially page
  templates, scheduling, images/assets, and component-level page APIs.
- Some app catalog and CDN operations beyond the current list/get/deploy/retract
  and get/add-origin subset.

The crate compensates with things the Python library does not primarily target:
MCP schemas, read-only safety, model-assistive cards and resolvers, guided
responses, workflow planning helpers, and an agent-friendly operational shape.

## Documentation Drift

This is the highest-value cleanup area.

`README.md` is close but not internally consistent:

- It says 275 tools near the top and in migration text, but the tool index
  section still says 274.
- It documents certificate auth as custom-provider-only in one place even
  though first-class certificate auth now exists.
- It omits the certificate environment variables from the main auth method
  table.
- It says 138 blocked write tools, while the server currently has 140
  read-only guard call sites.
- It describes Power Automate as out of scope in the Python parity table even
  though a cloud-only HTTP trigger tool now exists.
- Library dependency snippets still use version `3.1`.

`PARITY.md` is materially stale:

- It identifies the crate as v3.1.0 with 274 tools instead of v3.2.0 with 275
  tools.
- It describes certificate auth as only custom-provider-based.
- It says Power Automate trigger wrappers are out of scope, but the feature now
  exists.
- Some "Full" labels are too strong for long-tail domains where the crate
  covers the high-value subset rather than the Python library's broader service
  model.

`ROADMAP.md` is mostly current at the top, but older sections still need
reconciliation:

- The current-state section correctly says v3.2.0, 275 tools, 180 passing
  tests, connection pool tuning, and Power Automate integration.
- The old read-only milestone still says 93 guarded operations.
- Milestone 27 acceptance criteria still talks about v3.0.0/274 tools even
  though the project is now v3.2.0/275 tools.
- Some milestone wording overstates page, app catalog, CDN, and external-user
  breadth compared with what is implemented.

`TOOLS.md` is the closest to current truth:

- It correctly says v3.2.0 and 275 tools.
- It includes the Power Automate tool.
- Its migration guide still says 183 to 274 tools across v2.2-v3.1, which should
  become 183 to 275 across v2.2-v3.2.
- Its direct-struct-literal migration note only mentions `max_concurrent` and
  `audit_log`; v3.2 direct config construction also needs `max_connections` and
  `keep_alive_secs`.

## Parity Claims To Soften

The implementation is strong, but a few "Full" or completed milestone claims
should be adjusted so future readers do not infer broader coverage than exists.

Modern pages and publishing:

- The crate can list modern pages, create/update page items, read/write canvas
  content, list web part descriptors, manage comments/likes, promote/demote news
  state, copy a page, and create wiki/classic page types.
- It does not yet expose first-class add/update/remove client-side web part
  operations, page template workflows, page scheduling, image asset helpers, or
  the full page service model available in the Python library.
- Recommended wording: "Strong for page item and canvas workflows; partial for
  full publishing/page-service parity."

Tenant admin:

- The crate covers modern site creation, deleted-site restore/delete, tenant
  properties, sharing summary, app catalog list/get/deploy/retract, theme
  options, CDN get/add, external user list/remove, storage, and governance
  summaries.
- It does not cover the Python library's broad tenant policy/report/service
  surface.
- It does not implement app package upload/remove or invitation workflows.
- Recommended wording: "Strong high-value SPO admin subset; not full tenant
  administration parity."

Taxonomy:

- Term store v2.1 support is strong for groups, sets, terms, hierarchy,
  relations, search, and core CRUD.
- Taxonomy field creation still has caveats around hidden note-field wiring on
  some SharePoint versions.
- Recommended wording: "Strong v2.1 term store parity; taxonomy field helpers
  are best-effort with documented fallback."

Power Automate:

- The HTTP trigger tool is implemented and tested.
- It is not SharePoint REST parity and not Python SharePoint parity.
- Recommended wording: "Cloud convenience integration, outside Microsoft
  SharePoint REST parity."

## Recommended Next Steps

1. Refresh `README.md` for v3.2.0:
   - 275 tools everywhere;
   - 140 guarded write call sites or use wording that avoids a brittle exact
     count;
   - first-class certificate auth and env vars;
   - version snippets updated to `3.2`;
   - Power Automate described as implemented but outside SharePoint REST parity.

2. Refresh `PARITY.md`:
   - v3.2.0 and 275 tools;
   - certificate auth as first-class;
   - Power Automate no longer listed as out of scope, but classified separately;
   - soften Modern Pages, Tenant Admin, CDN, External Users, App Catalog, and
     Taxonomy Field Helper labels where appropriate.

3. Refresh `ROADMAP.md`:
   - read-only count language;
   - M27 acceptance criteria from v3.0/274 to the actual v3.2/275 state;
   - page/admin overclaims in M23/M24;
   - keep M28/M29 as completed and verified.

4. Refresh `TOOLS.md`:
   - migration count from 183 to 275;
   - direct `Config` literal migration note for all newer fields;
   - ensure Power Automate is clearly marked cloud-only and not SharePoint auth
     backed.

5. Clean warning-only code issues when convenient:
   - remove unused `BatchOp` import;
   - remove unused `path_regex` import.

6. Optional release-quality checks:
   - run `cargo clippy`;
   - run `cargo fmt --check`;
   - consider a small generated consistency check that counts MCP tools and
     guarded write tools so README/PARITY/TOOLS drift is easier to catch.

## Current Readiness Call

The implementation is ready to be treated as a stable, working v3.2 codebase.
Build and tests pass. The safety model is materially better than the older
assessment described: batch writes are guarded, write batch parts use ChangeSet
wrapping, and Power Automate trigger support is implemented and tested.

The project should not yet present the docs/parity story as fully settled.
Before publishing or tagging the docs as authoritative, update the public files
so they say one consistent thing:

- v3.2.0;
- 275 tools;
- 180 passing unit tests plus 9 passing doc tests;
- first-class certificate auth;
- read-only guard count or non-brittle guarded-write wording;
- batch support aligned with Microsoft REST docs;
- Power Automate as a cloud convenience integration;
- strong but not total parity with the Python library's broader SharePoint and
  Microsoft 365 object model.

## Sources Checked

- Microsoft SharePoint REST overview: https://learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins/get-to-know-the-sharepoint-rest-service
- Microsoft basic REST operations: https://learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins/complete-basic-operations-using-sharepoint-rest-endpoints
- Microsoft OData query operations: https://learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins/use-odata-query-operations-in-sharepoint-rest-requests
- Microsoft lists and list items with REST: https://learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins/working-with-lists-and-list-items-with-rest
- Microsoft folders and files with REST: https://learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins/working-with-folders-and-files-with-rest
- Microsoft batch requests with REST APIs: https://learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins/make-batch-requests-with-the-rest-apis
- Microsoft SharePoint Search REST overview: https://learn.microsoft.com/en-us/sharepoint/dev/general-development/sharepoint-search-rest-api-overview
- Office365-REST-Python-Client repository: https://github.com/vgrem/office365-rest-python-client
- Office365-REST-Python-Client releases: https://github.com/vgrem/Office365-REST-Python-Client/releases
