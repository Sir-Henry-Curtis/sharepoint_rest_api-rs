use base64::{engine::general_purpose::URL_SAFE_NO_PAD, Engine};
use serde_json::{json, Value};

use crate::error::{SpError, SpResult};
use super::{search::{normalize_search_rows, SearchQuery}, SharePointClient};

// ── Handle encoding ───────────────────────────────────────────────────────────

/// Encode a single-value resource handle.
///
/// Format: `spx:<base64url-no-pad-json>`
/// Payload: `{"t": "<type>", "v": "<value>"}`
///
/// Resource types: `web`, `list`, `list-id`, `item`, `file`, `folder`,
///                 `user`, `user-id`, `group`, `group-id`
pub fn make_handle(resource_type: &str, value: &str) -> String {
    let payload = json!({"t": resource_type, "v": value});
    let encoded = URL_SAFE_NO_PAD.encode(payload.to_string().as_bytes());
    format!("spx:{}", encoded)
}

/// Encode a two-value resource handle (e.g. list title + item ID for `item` type).
pub fn make_handle2(resource_type: &str, value: &str, value2: &str) -> String {
    let payload = json!({"t": resource_type, "v": value, "v2": value2});
    let encoded = URL_SAFE_NO_PAD.encode(payload.to_string().as_bytes());
    format!("spx:{}", encoded)
}

/// Decode an `spx:` handle into `(type, primary_value, optional_secondary_value)`.
pub fn parse_handle(handle: &str) -> Option<(String, String, Option<String>)> {
    let encoded = handle.strip_prefix("spx:")?;
    let bytes = URL_SAFE_NO_PAD.decode(encoded).ok()?;
    let json: Value = serde_json::from_slice(&bytes).ok()?;
    let t = json.get("t")?.as_str()?.to_string();
    let v = json.get("v")?.as_str()?.to_string();
    let v2 = json.get("v2").and_then(|s| s.as_str()).map(|s| s.to_string());
    Some((t, v, v2))
}

// ── Candidate ─────────────────────────────────────────────────────────────────

/// A ranked match returned by resolver tools.
#[derive(Debug, Clone)]
pub struct Candidate {
    /// Opaque resource handle — pass directly to follow-up tools.
    pub handle: String,
    /// Resource type: `list`, `file`, `folder`, `user`, `group`, `web`.
    pub resource_type: String,
    /// Human-readable title or display name.
    pub title: String,
    /// Server-relative URL or login name, when available.
    pub url: Option<String>,
    /// Match confidence 0.0–1.0. Scores ≥ 0.7 are strong matches.
    pub confidence: f64,
    /// Recommended next MCP tool to call with this handle.
    pub next_tool: String,
    /// Short hint for using the handle with the recommended tool.
    pub next_hint: String,
}

impl Candidate {
    pub fn to_json(&self) -> Value {
        json!({
            "handle": self.handle,
            "resource_type": self.resource_type,
            "title": self.title,
            "url": self.url,
            "confidence": self.confidence,
            "next_tool": self.next_tool,
            "next_hint": self.next_hint,
        })
    }
}

// ── Similarity scoring ────────────────────────────────────────────────────────

/// Score how well `candidate` matches `query` (case-insensitive).
///
/// Scoring bands:
/// - 1.0  exact match
/// - 0.85 prefix/suffix containment
/// - 0.7  substring match
/// - 0.6  all meaningful query words found in candidate
/// - 0.25–0.55 partial word match (scaled by ratio)
/// - 0.0  no overlap
pub fn similarity(query: &str, candidate: &str) -> f64 {
    let q = query.to_lowercase();
    let c = candidate.to_lowercase();
    if c == q {
        return 1.0;
    }
    if c.starts_with(&q) || q.starts_with(&c) {
        return 0.85;
    }
    if c.contains(&q) || q.contains(&c) {
        return 0.7;
    }
    let words: Vec<&str> = q.split_whitespace().filter(|w| w.len() > 2).collect();
    if !words.is_empty() {
        let match_count = words.iter().filter(|w| c.contains(*w)).count();
        if match_count == words.len() {
            return 0.6;
        }
        if match_count > 0 {
            let ratio = match_count as f64 / words.len() as f64;
            return 0.25 + 0.3 * ratio;
        }
    }
    0.0
}

// ── Resolution methods ────────────────────────────────────────────────────────

impl SharePointClient {
    /// Resolve a free-text query against all site lists, ranked by confidence.
    pub async fn resolve_lists(&self, query: &str, max: usize) -> SpResult<Vec<Candidate>> {
        let lists = self.get_lists().await?;
        let mut candidates: Vec<Candidate> = lists
            .into_iter()
            .filter_map(|item| {
                let title = item.get("Title")?.as_str()?.to_string();
                let id = item.get("Id").and_then(|v| v.as_str()).map(|s| s.to_string());
                let conf = similarity(query, &title);
                if conf == 0.0 {
                    return None;
                }
                let handle = match &id {
                    Some(guid) if !guid.is_empty() => make_handle("list-id", guid),
                    _ => make_handle("list", &title),
                };
                Some(Candidate {
                    handle,
                    resource_type: "list".to_string(),
                    title,
                    url: None,
                    confidence: conf,
                    next_tool: "sp_get_items".to_string(),
                    next_hint: "Pass this candidate's title as list_title to sp_get_items.".to_string(),
                })
            })
            .collect();
        candidates.sort_by(|a, b| {
            b.confidence.partial_cmp(&a.confidence).unwrap_or(std::cmp::Ordering::Equal)
        });
        candidates.truncate(max);
        Ok(candidates)
    }

    /// Resolve a free-text query to matching files via KQL search, ranked by confidence.
    pub async fn resolve_files(&self, query: &str, max: usize) -> SpResult<Vec<Candidate>> {
        let row_limit = ((max * 3).max(10)) as u32;
        let sq = SearchQuery {
            querytext: query,
            row_limit: Some(row_limit),
            start_row: None,
            select_properties: Some("Title,Path,Filename,FileExtension,LastModifiedTime,Author"),
            source_id: None,
            sort_list: None,
            refiners: None,
            refinement_filters: None,
        };
        let rows_val = self.search(sq).await?;
        let rows = normalize_search_rows(rows_val);
        let mut candidates: Vec<Candidate> = rows
            .into_iter()
            .filter_map(|item| {
                let path = item.get("Path").and_then(|v| v.as_str()).map(|s| s.to_string())?;
                let title = item
                    .get("Filename")
                    .or_else(|| item.get("Title"))
                    .and_then(|v| v.as_str())
                    .unwrap_or(&path)
                    .to_string();
                let server_relative = extract_server_relative(&path);
                let conf = similarity(query, &title)
                    .max(similarity(query, server_relative.as_deref().unwrap_or(&path)));
                if conf == 0.0 {
                    return None;
                }
                let handle_url = server_relative.clone().unwrap_or_else(|| path.clone());
                Some(Candidate {
                    handle: make_handle("file", &handle_url),
                    resource_type: "file".to_string(),
                    title,
                    url: server_relative,
                    confidence: conf,
                    next_tool: "sp_get_file".to_string(),
                    next_hint: "Pass the url field to sp_get_file or sp_download_file_by_url.".to_string(),
                })
            })
            .collect();
        candidates.sort_by(|a, b| {
            b.confidence.partial_cmp(&a.confidence).unwrap_or(std::cmp::Ordering::Equal)
        });
        candidates.truncate(max);
        Ok(candidates)
    }

    /// Resolve a free-text query to matching users or groups via the People Picker.
    pub async fn resolve_users_or_groups(&self, query: &str, max: usize) -> SpResult<Vec<Candidate>> {
        let suggestions = ((max * 2).max(10)) as u32;
        let principals = self.search_principals(query, suggestions).await?;
        let mut candidates: Vec<Candidate> = principals
            .into_iter()
            .filter_map(|p| {
                let display = p
                    .get("DisplayText")
                    .or_else(|| p.get("EntityData").and_then(|e| e.get("DisplayName")))
                    .and_then(|v| v.as_str())
                    .unwrap_or("")
                    .to_string();
                if display.is_empty() {
                    return None;
                }
                let key = p
                    .get("Key")
                    .and_then(|v| v.as_str())
                    .unwrap_or("")
                    .to_string();
                let entity_type = p
                    .get("EntityType")
                    .and_then(|v| v.as_str())
                    .unwrap_or("User");
                let is_group = entity_type.contains("Group");
                let conf = similarity(query, &display)
                    .max(if key.is_empty() { 0.0 } else { similarity(query, &key) });
                if conf == 0.0 {
                    return None;
                }
                let (resource_type, handle, next_tool, next_hint) = if is_group {
                    (
                        "group",
                        make_handle("group", &display),
                        "sp_get_group_members",
                        "Pass this group's title to sp_get_group_members.",
                    )
                } else {
                    (
                        "user",
                        make_handle("user", &key),
                        "sp_get_user",
                        "Pass the login_name (url field) to sp_get_user.",
                    )
                };
                Some(Candidate {
                    handle,
                    resource_type: resource_type.to_string(),
                    title: display,
                    url: if key.is_empty() { None } else { Some(key) },
                    confidence: conf,
                    next_tool: next_tool.to_string(),
                    next_hint: next_hint.to_string(),
                })
            })
            .collect();
        candidates.sort_by(|a, b| {
            b.confidence.partial_cmp(&a.confidence).unwrap_or(std::cmp::Ordering::Equal)
        });
        candidates.truncate(max);
        Ok(candidates)
    }

    /// Decode an `spx:` handle and fetch the current resource metadata from SharePoint.
    pub async fn inspect_handle(&self, handle: &str) -> SpResult<Value> {
        let (resource_type, value, value2) = parse_handle(handle)
            .ok_or_else(|| SpError::sp(format!("Invalid handle: {}", handle)))?;
        match resource_type.as_str() {
            "list" => {
                let data = self.get_list(&value).await?;
                Ok(json!({ "resource_type": "list", "handle": handle, "data": data }))
            }
            "list-id" => {
                let data = self.get_list_by_id(&value).await?;
                Ok(json!({ "resource_type": "list-id", "handle": handle, "data": data }))
            }
            "file" => {
                let data = self.get_file(&value).await?;
                Ok(json!({ "resource_type": "file", "handle": handle, "data": data }))
            }
            "folder" => {
                let data = self.get_folder(&value).await?;
                Ok(json!({ "resource_type": "folder", "handle": handle, "data": data }))
            }
            "user" => {
                let data = self.get_user_by_login(&value).await?;
                Ok(json!({ "resource_type": "user", "handle": handle, "data": data }))
            }
            "user-id" => {
                let id: u64 = value
                    .parse()
                    .map_err(|_| SpError::sp(format!("user-id handle has invalid id: {}", value)))?;
                let data = self.get_user_by_id(id).await?;
                Ok(json!({ "resource_type": "user-id", "handle": handle, "data": data }))
            }
            "group" => {
                let data = self.get_group_by_name(&value).await?;
                Ok(json!({ "resource_type": "group", "handle": handle, "data": data }))
            }
            "group-id" => {
                let id: u64 = value
                    .parse()
                    .map_err(|_| SpError::sp(format!("group-id handle has invalid id: {}", value)))?;
                let data = self.get_group_by_id(id).await?;
                Ok(json!({ "resource_type": "group-id", "handle": handle, "data": data }))
            }
            "item" => {
                let item_id: u64 = value2
                    .as_deref()
                    .unwrap_or("")
                    .parse()
                    .map_err(|_| SpError::sp("item handle missing or invalid v2 (item id)"))?;
                let data = self.get_item(&value, item_id).await?;
                Ok(json!({
                    "resource_type": "item",
                    "handle": handle,
                    "list": value,
                    "item_id": item_id,
                    "data": data,
                }))
            }
            "web" => {
                let data = self.get_web(Some(&value)).await?;
                Ok(json!({ "resource_type": "web", "handle": handle, "data": data }))
            }
            other => Err(SpError::sp(format!("Unknown handle resource_type: {}", other))),
        }
    }
}

// ── Helpers ───────────────────────────────────────────────────────────────────

/// Extract the server-relative path from a full absolute URL.
///
/// `"https://sp.example.com/sites/mysite/Lib/file.pdf"` → `"/sites/mysite/Lib/file.pdf"`
fn extract_server_relative(full_url: &str) -> Option<String> {
    if full_url.starts_with('/') {
        return Some(full_url.to_string());
    }
    if let Some(after_scheme) = full_url.find("://") {
        let rest = &full_url[after_scheme + 3..];
        if let Some(path_start) = rest.find('/') {
            return Some(rest[path_start..].to_string());
        }
    }
    None
}

// ── Tests ─────────────────────────────────────────────────────────────────────

#[cfg(test)]
mod tests {
    use super::*;

    // ── Handle round-trip ─────────────────────────────────────────────────────

    #[test]
    fn make_and_parse_single_value_handle() {
        let h = make_handle("list", "Tasks");
        assert!(h.starts_with("spx:"));
        let (t, v, v2) = parse_handle(&h).unwrap();
        assert_eq!(t, "list");
        assert_eq!(v, "Tasks");
        assert!(v2.is_none());
    }

    #[test]
    fn make_and_parse_two_value_handle() {
        let h = make_handle2("item", "Tasks", "42");
        let (t, v, v2) = parse_handle(&h).unwrap();
        assert_eq!(t, "item");
        assert_eq!(v, "Tasks");
        assert_eq!(v2.as_deref(), Some("42"));
    }

    #[test]
    fn handle_with_special_chars_round_trips() {
        let h = make_handle("file", "/sites/mysite/Shared Documents/Q4 Report.docx");
        let (t, v, _) = parse_handle(&h).unwrap();
        assert_eq!(t, "file");
        assert_eq!(v, "/sites/mysite/Shared Documents/Q4 Report.docx");
    }

    #[test]
    fn parse_handle_invalid_prefix_returns_none() {
        assert!(parse_handle("not-an-spx-handle").is_none());
        assert!(parse_handle("spx:!!!invalid_base64!!!").is_none());
    }

    // ── Similarity scoring ────────────────────────────────────────────────────

    #[test]
    fn similarity_exact_is_one() {
        assert_eq!(similarity("Tasks", "Tasks"), 1.0);
        assert_eq!(similarity("tasks", "TASKS"), 1.0);
    }

    #[test]
    fn similarity_prefix_match() {
        assert_eq!(similarity("Task", "Tasks"), 0.85);
    }

    #[test]
    fn similarity_substring_match() {
        let s = similarity("Q4 Report", "2024 Q4 Report Final");
        assert_eq!(s, 0.7);
    }

    #[test]
    fn similarity_all_words() {
        // word order differs — not a substring, but all meaningful words appear
        let s = similarity("document planning", "Q4 Planning Document Final");
        assert_eq!(s, 0.6);
    }

    #[test]
    fn similarity_partial_words() {
        let s = similarity("planning review", "Q4 Planning Document");
        assert!(s > 0.25 && s < 0.6, "got {}", s);
    }

    #[test]
    fn similarity_no_match_is_zero() {
        assert_eq!(similarity("xyz_unlikely_string", "Tasks"), 0.0);
    }

    // ── extract_server_relative ───────────────────────────────────────────────

    #[test]
    fn extracts_path_from_absolute_url() {
        assert_eq!(
            extract_server_relative("https://sp.example.com/sites/mysite/Lib/file.pdf"),
            Some("/sites/mysite/Lib/file.pdf".to_string())
        );
    }

    #[test]
    fn passthrough_when_already_relative() {
        assert_eq!(
            extract_server_relative("/sites/mysite/Lib/file.pdf"),
            Some("/sites/mysite/Lib/file.pdf".to_string())
        );
    }

    #[test]
    fn returns_none_for_bare_hostname() {
        assert_eq!(extract_server_relative("https://sp.example.com"), None);
    }

    // ── resolve_lists (wiremock) ──────────────────────────────────────────────

    #[tokio::test]
    async fn resolve_lists_returns_ranked_candidates() {
        use wiremock::{Mock, MockServer, ResponseTemplate};
        use wiremock::matchers::{method, path};

        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/lists"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {
                    "results": [
                        {"Title": "Tasks", "Id": "aaaa-1111"},
                        {"Title": "Q4 Planning Tasks", "Id": "bbbb-2222"},
                        {"Title": "Documents", "Id": "cccc-3333"},
                    ]
                }
            })))
            .mount(&server)
            .await;

        let cfg = crate::config::Config {
            site_url: server.uri(),
            auth: crate::config::AuthMode::None,
            tls_accept_invalid: false,
            timeout_secs: 5,
            read_only: false,
            max_retries: 0,
            max_concurrent: 0,
            audit_log: false,
        max_connections: 0,
        keep_alive_secs: 90,
        };
        let client = SharePointClient::new(cfg).unwrap();
        let candidates = client.resolve_lists("tasks", 5).await.unwrap();

        // Both "Tasks" and "Q4 Planning Tasks" should match; "Documents" should not
        assert!(candidates.len() >= 2, "expected at least 2 matches, got {}", candidates.len());
        // Highest confidence first
        assert!(candidates[0].confidence >= candidates[1].confidence);
        // "Tasks" should score highest (exact match)
        assert_eq!(candidates[0].title, "Tasks");
        assert_eq!(candidates[0].confidence, 1.0);
        // All handles should be valid
        for c in &candidates {
            assert!(c.handle.starts_with("spx:"), "handle malformed: {}", c.handle);
            assert!(parse_handle(&c.handle).is_some());
        }
    }

    #[tokio::test]
    async fn resolve_lists_truncates_to_max() {
        use wiremock::{Mock, MockServer, ResponseTemplate};
        use wiremock::matchers::{method, path};

        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/lists"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {
                    "results": [
                        {"Title": "Task Alpha", "Id": "1"},
                        {"Title": "Task Beta", "Id": "2"},
                        {"Title": "Task Gamma", "Id": "3"},
                        {"Title": "Task Delta", "Id": "4"},
                    ]
                }
            })))
            .mount(&server)
            .await;

        let cfg = crate::config::Config {
            site_url: server.uri(),
            auth: crate::config::AuthMode::None,
            tls_accept_invalid: false,
            timeout_secs: 5,
            read_only: false,
            max_retries: 0,
            max_concurrent: 0,
            audit_log: false,
        max_connections: 0,
        keep_alive_secs: 90,
        };
        let client = SharePointClient::new(cfg).unwrap();
        let candidates = client.resolve_lists("task", 2).await.unwrap();
        assert!(candidates.len() <= 2);
    }

    // ── inspect_handle (wiremock) ─────────────────────────────────────────────

    #[tokio::test]
    async fn inspect_handle_for_list() {
        use wiremock::{Mock, MockServer, ResponseTemplate};
        use wiremock::matchers::{method, path};

        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/lists/getbytitle('Tasks')"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"Title": "Tasks", "Id": "aaaa-1111", "ItemCount": 42}
            })))
            .mount(&server)
            .await;

        let cfg = crate::config::Config {
            site_url: server.uri(),
            auth: crate::config::AuthMode::None,
            tls_accept_invalid: false,
            timeout_secs: 5,
            read_only: false,
            max_retries: 0,
            max_concurrent: 0,
            audit_log: false,
        max_connections: 0,
        keep_alive_secs: 90,
        };
        let client = SharePointClient::new(cfg).unwrap();
        let handle = make_handle("list", "Tasks");
        let result = client.inspect_handle(&handle).await.unwrap();
        assert_eq!(result["resource_type"], "list");
        assert_eq!(result["data"]["Title"], "Tasks");
        assert_eq!(result["data"]["ItemCount"], 42);
    }

    #[tokio::test]
    async fn inspect_handle_rejects_invalid_handle() {
        let cfg = crate::config::Config {
            site_url: "http://localhost".to_string(),
            auth: crate::config::AuthMode::None,
            tls_accept_invalid: false,
            timeout_secs: 5,
            read_only: false,
            max_retries: 0,
            max_concurrent: 0,
            audit_log: false,
        max_connections: 0,
        keep_alive_secs: 90,
        };
        let client = SharePointClient::new(cfg).unwrap();
        let err = client.inspect_handle("not-a-handle").await.unwrap_err();
        assert!(err.to_string().contains("Invalid handle"));
    }
}
