# Design Choice: Model-Assistive MCP Interface

## Decision

The MCP server should optimize for helping the model complete SharePoint tasks safely and accurately, not only for exposing more SharePoint REST endpoints.

Endpoint coverage is still important, but the most useful MCP interface turns SharePoint data into model-ready context: resolved targets, stable handles, concise summaries, validated payloads, safe plans, and clear next actions.

## Reader

This document is for maintainers adding new MCP tools or changing tool response shapes.

After reading it, a maintainer should be able to decide whether a new capability should be a low-level endpoint wrapper, a model-assistive workflow tool, or both.

## Context

The server already exposes a broad SharePoint surface: lists, items, files, folders, search, permissions, sharing, taxonomy, pages, change tracking, alerts, webhooks, recycle bin, features, and raw REST calls.

That breadth is useful, but models can still struggle with common SharePoint friction:

- Users refer to things by fuzzy names, not IDs or server-relative URLs.
- Search results can be too raw or too noisy to act on directly.
- Downloaded file bytes are less useful than extracted, chunked text with citations.
- List writes require internal field names, required fields, choice values, lookup IDs, and taxonomy conventions.
- Permission results are accurate but not always explainable to a human.
- Write operations need reviewable plans, not only direct mutation tools.
- Long SharePoint responses can overflow the model context without summarization or paging discipline.

## Design Principles

### Resolve Before Acting

When a user names a document, list, folder, person, group, or page, the model should be able to call a resolver tool and receive ranked candidates with exact handles.

The server should prefer returning stable handles over asking the model to remember IDs, URLs, titles, and list/item pairs separately.

### Return Model-Ready Data

Tool responses should minimize SharePoint response ceremony. A good response includes:

- A concise summary of what was found.
- Stable handles for exact follow-up calls.
- Key metadata needed for user-facing answers.
- Suggested next tools where the next step is obvious.
- Warnings for permission, compatibility, or destructive-action risks.

Raw JSON should remain available, but common workflows should not require the model to parse raw SharePoint shapes.

### Preserve Evidence

When the model summarizes or answers from SharePoint content, responses should preserve enough source detail for the user to trust the answer.

For documents, that means title, URL/path, modified date, author when available, chunk/page/section labels when available, and the handle needed to reopen or inspect the source.

### Plan Writes Before Applying

Destructive or broad write workflows should support a dry-run or plan/apply pattern.

The model should be able to build a reviewable plan, show the user what will change, and apply the plan only after confirmation. Read-only mode must block apply-style tools.

### Explain SharePoint Concepts in User Terms

The server should translate complex SharePoint structures into human-facing explanations where possible.

Examples include effective permissions, inherited role assignments, required list fields, content approval state, checked-out files, recycle-bin impact, and sharing links.

### Keep Raw Escape Hatches

The server should keep raw REST tools for advanced users and long-tail endpoints. Model-assistive tools should sit on top of the same client primitives, not remove or hide low-level access.

## Proposed Capabilities

### Target Resolution

Add resolver tools that convert fuzzy user language into ranked SharePoint objects.

Candidate tools:

- `sp_resolve_target`
- `sp_resolve_file`
- `sp_resolve_list`
- `sp_resolve_user_or_group`

Returned candidates should include object type, display name, path or URL, IDs, confidence, last modified metadata where available, and suggested next tools.

### Canonical Resource Handles

Introduce stable handles in tool responses so the model can pass exact objects between tools.

Example handle shapes:

- `sharepoint://web/current`
- `sharepoint://list/{list-id}`
- `sharepoint://item/{list-id}/{item-id}`
- `sharepoint://file/{server-relative-url}`
- `sharepoint://folder/{server-relative-url}`
- `sharepoint://user/{principal-id}`

Handles should be parseable by helper tools and should not replace normal URLs in user-facing answers.

### Content Extraction and Chunking

Add tools that return text, structure, and chunks instead of only file bytes.

Candidate tools:

- `sp_extract_file_text`
- `sp_get_file_chunks`
- `sp_get_page_text`
- `sp_get_document_context`

Initial implementation can support plain text, HTML, JSON, CSV, and common Office/PDF formats where a safe extraction dependency is available. Unsupported file types should return metadata and a clear extraction error.

### Search Cards and Document Cards

Add model-ready result cards that combine search hits with the metadata the model usually needs.

Candidate tools:

- `sp_search_cards`
- `sp_get_document_card`
- `sp_get_folder_card`

Cards should include title, type, path, handle, author/editor, modified date, size, checked-out state, content approval state, version count, sharing/permission summary where feasible, and recommended next actions.

### Schema-Aware List Helpers

Add tools that help the model create and update list items correctly.

Candidate tools:

- `sp_describe_list_for_model`
- `sp_validate_item_fields`
- `sp_prepare_item_create`
- `sp_prepare_item_update`

These tools should expose internal names, required fields, read-only fields, choice values, lookup hints, taxonomy hints, content types, and example payloads.

### Safe Plan and Apply Workflows

Add plan tools for write-heavy workflows.

Candidate tools:

- `sp_plan_item_updates`
- `sp_plan_file_operations`
- `sp_preview_plan`
- `sp_apply_plan`

Plans should be explicit, serializable, auditable, and blocked by read-only mode when applied. A plan should include every target handle, operation, before/after summary where feasible, and known risks.

### Permission Explanation

Add explanation tools on top of existing permission APIs.

Candidate tools:

- `sp_explain_access`
- `sp_explain_sharing`
- `sp_permission_summary`

The output should answer user questions like "why can Alice see this?" or "who outside the team has access?" in plain language while preserving the underlying principals and role definitions.

### Library, Folder, and Change Digests

Add summarization tools for broad SharePoint areas.

Candidate tools:

- `sp_summarize_library`
- `sp_summarize_folder`
- `sp_changes_digest`
- `sp_stale_content_report`

These should group data by useful user-facing categories: recently changed, stale, checked out, pending approval, unusually shared, large files, missing metadata, or likely duplicates.

## Response Shape Guidance

Model-assistive tools should prefer this shape:

```json
{
  "summary": "Short human-readable summary.",
  "items": [],
  "handles": [],
  "next_actions": [],
  "warnings": [],
  "raw": {}
}
```

The `raw` field should be optional and should be omitted by default for large responses. Tools should offer a way to request raw details when needed.

## Non-Goals

- Do not build a general reasoning engine inside this server.
- Do not replace the model's judgment with hidden automation.
- Do not summarize content without preserving source handles.
- Do not require all endpoints to use model-assistive wrappers.
- Do not store user confirmations or plan state outside an explicit persistence design.

## Implementation Order

1. Target resolution and canonical handles.
2. Search cards and document/folder cards.
3. Content extraction and chunking.
4. Schema-aware list helpers.
5. Plan/preview/apply workflows.
6. Permission explanations and digest/report tools.

This order gives the model better target selection first, better context second, and safer writes third.
