use serde_json::{json, Value};

use crate::client::resolver::make_handle;
use crate::client::search::{normalize_search_rows, SearchQuery};
use crate::error::{SpError, SpResult};
use super::SharePointClient;

// ── Text-extractable extensions ───────────────────────────────────────────────

const TEXT_EXTENSIONS: &[&str] = &[
    "txt", "csv", "md", "markdown", "html", "htm", "xml", "json",
    "log", "yaml", "yml", "toml", "ini", "cfg", "py", "rs", "js",
    "ts", "jsx", "tsx", "css", "scss", "sql", "sh", "bat", "ps1",
    "rb", "go", "java", "c", "cpp", "h", "cs",
];

pub fn is_text_extractable(ext: &str) -> bool {
    TEXT_EXTENSIONS.contains(&ext)
}

// ── Helpers ───────────────────────────────────────────────────────────────────

fn strip_html(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut in_tag = false;
    for c in s.chars() {
        match c {
            '<' => in_tag = true,
            '>' => in_tag = false,
            _ if !in_tag => out.push(c),
            _ => {}
        }
    }
    out.split_whitespace().collect::<Vec<_>>().join(" ")
}

fn moderation_label(status: i64) -> &'static str {
    match status {
        0 => "Approved",
        1 => "Denied",
        2 => "Pending",
        3 => "Draft",
        4 => "Scheduled",
        _ => "Unknown",
    }
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}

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

/// Parse a SharePoint ISO 8601 timestamp string to Unix seconds.
///
/// Handles `"2024-11-15T09:30:00Z"` and `"2024-11-15T09:30:00"`.
/// Intentionally avoids pulling in a date library.
fn parse_sp_timestamp(s: &str) -> Result<u64, ()> {
    let s = s.trim_end_matches('Z');
    let parts: Vec<&str> = s.splitn(2, 'T').collect();
    if parts.len() != 2 {
        return Err(());
    }
    let date_parts: Vec<u32> = parts[0].split('-').filter_map(|p| p.parse().ok()).collect();
    let time_parts: Vec<u32> = parts[1].split(':').filter_map(|p| p.parse().ok()).collect();
    if date_parts.len() < 3 || time_parts.len() < 2 {
        return Err(());
    }
    let (y, m, d) = (date_parts[0], date_parts[1], date_parts[2]);
    let (h, min) = (time_parts[0], time_parts[1]);
    let sec = time_parts.get(2).copied().unwrap_or(0);

    let leap_days = (1970..y as u64).filter(|&yr| is_leap(yr)).count() as u64;
    let days_in_years = (y as u64).saturating_sub(1970) * 365 + leap_days;
    let days_in_months = days_before_month(m, is_leap(y as u64));
    let total_days = days_in_years + days_in_months + (d as u64).saturating_sub(1);
    Ok(total_days * 86400 + h as u64 * 3600 + min as u64 * 60 + sec as u64)
}

fn is_leap(year: u64) -> bool {
    (year % 4 == 0 && year % 100 != 0) || year % 400 == 0
}

fn days_before_month(month: u32, leap: bool) -> u64 {
    const DAYS: [u64; 13] = [0, 31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    let mut days = 0u64;
    for m in 1..month {
        days += DAYS[m as usize];
        if m == 2 && leap {
            days += 1;
        }
    }
    days
}

// ── SearchCard ────────────────────────────────────────────────────────────────

/// A model-ready search result card.
#[derive(Debug)]
pub struct SearchCard {
    pub handle: String,
    pub title: String,
    pub resource_type: String,
    pub url: Option<String>,
    pub extension: Option<String>,
    pub modified: Option<String>,
    pub author: Option<String>,
    pub highlights: Option<String>,
    pub next_tool: String,
    pub next_hint: String,
}

impl SearchCard {
    pub fn to_json(&self) -> Value {
        json!({
            "handle": self.handle,
            "title": self.title,
            "resource_type": self.resource_type,
            "url": self.url,
            "extension": self.extension,
            "modified": self.modified,
            "author": self.author,
            "highlights": self.highlights,
            "next_tool": self.next_tool,
            "next_hint": self.next_hint,
        })
    }
}

// ── FileCard ──────────────────────────────────────────────────────────────────

/// Enriched file metadata card.
#[derive(Debug)]
pub struct FileCard {
    pub handle: String,
    pub title: String,
    pub name: String,
    pub extension: String,
    pub url: String,
    pub size_bytes: u64,
    pub author: Option<String>,
    pub modified: Option<String>,
    pub version: Option<String>,
    pub version_count: usize,
    pub checked_out_by: Option<String>,
    pub approval_status: Option<String>,
    pub wopi_view_url: String,
    pub recent_versions: Vec<Value>,
}

impl FileCard {
    pub fn to_json(&self) -> Value {
        json!({
            "handle": self.handle,
            "title": self.title,
            "name": self.name,
            "extension": self.extension,
            "url": self.url,
            "size_bytes": self.size_bytes,
            "author": self.author,
            "modified": self.modified,
            "version": self.version,
            "version_count": self.version_count,
            "checked_out_by": self.checked_out_by,
            "approval_status": self.approval_status,
            "wopi_view_url": self.wopi_view_url,
            "recent_versions": self.recent_versions,
        })
    }
}

// ── FolderCard ────────────────────────────────────────────────────────────────

/// Folder or document library summary card.
#[derive(Debug)]
pub struct FolderCard {
    pub handle: String,
    pub name: String,
    pub url: String,
    pub file_count: usize,
    pub subfolder_count: usize,
    pub total_size_bytes: u64,
    pub stale_count: usize,
    pub checked_out_count: usize,
    pub recent_files: Vec<Value>,
}

impl FolderCard {
    pub fn to_json(&self) -> Value {
        json!({
            "handle": self.handle,
            "name": self.name,
            "url": self.url,
            "file_count": self.file_count,
            "subfolder_count": self.subfolder_count,
            "total_size_bytes": self.total_size_bytes,
            "stale_count": self.stale_count,
            "checked_out_count": self.checked_out_count,
            "recent_files": self.recent_files,
        })
    }
}

// ── TextExtract ───────────────────────────────────────────────────────────────

/// Result of a plain-text extraction operation.
#[derive(Debug)]
pub struct TextExtract {
    pub handle: String,
    pub url: String,
    pub supported: bool,
    pub extension: String,
    pub text: Option<String>,
    pub truncated: bool,
    pub char_count: usize,
}

impl TextExtract {
    pub fn to_json(&self) -> Value {
        json!({
            "handle": self.handle,
            "url": self.url,
            "supported": self.supported,
            "extension": self.extension,
            "text": self.text,
            "truncated": self.truncated,
            "char_count": self.char_count,
        })
    }
}

// ── TextChunk ─────────────────────────────────────────────────────────────────

/// One chunk from an incrementally-read text file.
#[derive(Debug)]
pub struct TextChunk {
    pub handle: String,
    pub url: String,
    pub chunk_index: usize,
    pub total_chunks: usize,
    pub text: String,
    pub char_start: usize,
    pub char_end: usize,
}

impl TextChunk {
    pub fn to_json(&self) -> Value {
        json!({
            "handle": self.handle,
            "url": self.url,
            "chunk_index": self.chunk_index,
            "total_chunks": self.total_chunks,
            "text": self.text,
            "char_start": self.char_start,
            "char_end": self.char_end,
        })
    }
}

// ── Client methods ────────────────────────────────────────────────────────────

impl SharePointClient {
    /// Run a search and return model-ready cards instead of raw SharePoint JSON.
    ///
    /// Each card includes an opaque handle, citation-ready metadata
    /// (title, url, extension, author, modified), HTML-stripped highlights
    /// from `HitHighlightedSummary`, and `next_tool`/`next_hint` for follow-up.
    pub async fn search_cards(&self, query: &str, max: usize) -> SpResult<Vec<SearchCard>> {
        let sq = SearchQuery {
            querytext: query,
            row_limit: Some(max as u32),
            start_row: None,
            select_properties: Some(
                "Title,Path,FileType,FileExtension,LastModifiedTime,Author,\
                 HitHighlightedSummary,ContentClass,IsDocument",
            ),
            source_id: None,
            sort_list: None,
            refiners: None,
            refinement_filters: None,
        };
        let rows_val = self.search(sq).await?;
        let rows = normalize_search_rows(rows_val);
        let cards = rows
            .into_iter()
            .filter_map(|item| {
                let path = item.get("Path").and_then(|v| v.as_str()).map(|s| s.to_string())?;
                let title = item
                    .get("Title")
                    .and_then(|v| v.as_str())
                    .filter(|s| !s.is_empty())
                    .unwrap_or(&path)
                    .to_string();
                let extension = item
                    .get("FileExtension")
                    .or_else(|| item.get("FileType"))
                    .and_then(|v| v.as_str())
                    .map(|s| s.to_lowercase());
                let is_document = item
                    .get("IsDocument")
                    .and_then(|v| v.as_bool())
                    .unwrap_or(false);
                let content_class = item
                    .get("ContentClass")
                    .and_then(|v| v.as_str())
                    .unwrap_or("");
                let resource_type = if is_document || content_class.to_lowercase().contains("document") {
                    "file"
                } else if content_class.contains("STS_Web") {
                    "web"
                } else {
                    "item"
                };
                let server_relative = extract_server_relative(&path);
                let handle =
                    make_handle(resource_type, server_relative.as_deref().unwrap_or(&path));
                let highlights = item
                    .get("HitHighlightedSummary")
                    .and_then(|v| v.as_str())
                    .map(strip_html)
                    .filter(|s| !s.is_empty());
                let (next_tool, next_hint) = if resource_type == "file" {
                    (
                        "sp_get_file_card",
                        "Pass the url to sp_get_file_card for enriched metadata, \
                         or sp_extract_text to read content.",
                    )
                } else {
                    (
                        "sp_raw_get",
                        "Pass the url to sp_raw_get or sp_get_file to inspect this resource.",
                    )
                };
                Some(SearchCard {
                    handle,
                    title,
                    resource_type: resource_type.to_string(),
                    url: server_relative.or(Some(path)),
                    extension,
                    modified: item
                        .get("LastModifiedTime")
                        .and_then(|v| v.as_str())
                        .map(|s| s.to_string()),
                    author: item
                        .get("Author")
                        .and_then(|v| v.as_str())
                        .map(|s| s.to_string()),
                    highlights,
                    next_tool: next_tool.to_string(),
                    next_hint: next_hint.to_string(),
                })
            })
            .collect();
        Ok(cards)
    }

    /// Return an enriched file metadata card with checkout state, approval status,
    /// version label, and optionally a list of recent versions.
    ///
    /// `max_versions = 0` skips the versions call entirely.
    pub async fn get_file_card(&self, url: &str, max_versions: usize) -> SpResult<FileCard> {
        let meta = self.get_file(url).await?;
        let versions = if max_versions > 0 {
            let mut v = self.get_file_versions(url).await.unwrap_or_default();
            v.truncate(max_versions);
            v
        } else {
            vec![]
        };

        let name = meta
            .get("Name")
            .and_then(|v| v.as_str())
            .unwrap_or("")
            .to_string();
        let title = meta
            .get("Title")
            .and_then(|v| v.as_str())
            .filter(|s| !s.is_empty())
            .unwrap_or(&name)
            .to_string();
        let extension = name.rsplit('.').next().unwrap_or("").to_lowercase();
        let file_url = meta
            .get("ServerRelativeUrl")
            .and_then(|v| v.as_str())
            .unwrap_or(url)
            .to_string();
        let size_bytes = meta
            .get("Length")
            .and_then(|v| {
                v.as_str()
                    .and_then(|s| s.parse::<u64>().ok())
                    .or_else(|| v.as_u64())
            })
            .unwrap_or(0);
        let author = meta
            .pointer("/Author/Title")
            .or_else(|| meta.get("Author"))
            .and_then(|v| v.as_str())
            .map(|s| s.to_string());
        let modified = meta
            .get("TimeLastModified")
            .and_then(|v| v.as_str())
            .map(|s| s.to_string());
        let version = meta
            .get("UIVersionLabel")
            .and_then(|v| v.as_str())
            .map(|s| s.to_string());
        let checked_out_by = meta
            .pointer("/CheckedOutByUser/Title")
            .and_then(|v| v.as_str())
            .map(|s| s.to_string());
        let approval_status = meta
            .get("ModerationStatus")
            .and_then(|v| v.as_i64())
            .map(|s| moderation_label(s).to_string());
        let handle = make_handle("file", &file_url);
        let wopi_view_url = self.wopi_frame_url(&file_url, "view");
        let version_count = versions.len();

        Ok(FileCard {
            handle,
            title,
            name,
            extension,
            url: file_url,
            size_bytes,
            author,
            modified,
            version,
            version_count,
            checked_out_by,
            approval_status,
            wopi_view_url,
            recent_versions: versions,
        })
    }

    /// Return a summary card for a folder or document library.
    ///
    /// Fetches folder metadata, files, and subfolders concurrently. Counts stale files
    /// (not modified in `stale_days` days) and checked-out files, and returns the
    /// `max_recent` most-recently-modified files as a summary list.
    pub async fn get_folder_card(
        &self,
        url: &str,
        stale_days: u64,
        max_recent: usize,
    ) -> SpResult<FolderCard> {
        let (meta_res, files_res, subfolders_res) = tokio::join!(
            self.get_folder(url),
            self.get_folder_files(url),
            self.get_folder_subfolders(url),
        );

        let meta = meta_res.unwrap_or_default();
        let files = files_res.unwrap_or_default();
        let subfolders = subfolders_res.unwrap_or_default();

        let name = meta
            .get("Name")
            .and_then(|v| v.as_str())
            .unwrap_or("")
            .to_string();
        let folder_url = meta
            .get("ServerRelativeUrl")
            .and_then(|v| v.as_str())
            .unwrap_or(url)
            .to_string();
        let handle = make_handle("folder", &folder_url);

        let now_secs = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map(|d| d.as_secs())
            .unwrap_or(0);
        let stale_threshold = stale_days * 86400;

        let mut total_size: u64 = 0;
        let mut stale_count = 0usize;
        let mut checked_out_count = 0usize;
        let mut dated_files: Vec<(u64, &Value)> = Vec::new();

        for f in &files {
            total_size += f
                .get("Length")
                .and_then(|v| {
                    v.as_str()
                        .and_then(|s| s.parse::<u64>().ok())
                        .or_else(|| v.as_u64())
                })
                .unwrap_or(0);

            if let Some(ts) = f.get("TimeLastModified").and_then(|v| v.as_str()) {
                if let Ok(modified_secs) = parse_sp_timestamp(ts) {
                    if now_secs > modified_secs && (now_secs - modified_secs) > stale_threshold {
                        stale_count += 1;
                    }
                    dated_files.push((modified_secs, f));
                }
            }

            let checkout_type = f
                .get("CheckOutType")
                .and_then(|v| v.as_i64())
                .unwrap_or(2);
            if checkout_type < 2 {
                checked_out_count += 1;
            }
        }

        dated_files.sort_by(|a, b| b.0.cmp(&a.0));
        let recent_files: Vec<Value> = dated_files
            .into_iter()
            .take(max_recent)
            .map(|(_, f)| {
                json!({
                    "name": f.get("Name").and_then(|v| v.as_str()),
                    "url": f.get("ServerRelativeUrl").and_then(|v| v.as_str()),
                    "modified": f.get("TimeLastModified").and_then(|v| v.as_str()),
                    "size_bytes": f.get("Length")
                        .and_then(|v| v.as_str().and_then(|s| s.parse::<u64>().ok()).or_else(|| v.as_u64()))
                        .unwrap_or(0),
                    "checked_out": f.get("CheckOutType").and_then(|v| v.as_i64()).unwrap_or(2) < 2,
                })
            })
            .collect();

        Ok(FolderCard {
            handle,
            name,
            url: folder_url,
            file_count: files.len(),
            subfolder_count: subfolders.len(),
            total_size_bytes: total_size,
            stale_count,
            checked_out_count,
            recent_files,
        })
    }

    /// Extract plain text from a SharePoint file.
    ///
    /// Only plain-text formats are supported (txt, csv, md, html, json, rs, py, …).
    /// For unsupported binary formats (docx, pdf, xlsx, …) returns `supported: false`
    /// with a clear message — no network call is made.
    ///
    /// Set `max_chars = 0` for no truncation, or provide a positive limit.
    pub async fn extract_text(&self, url: &str, max_chars: usize) -> SpResult<TextExtract> {
        let ext = url.rsplit('.').next().unwrap_or("").to_lowercase();
        let handle = make_handle("file", url);

        if !is_text_extractable(&ext) {
            return Ok(TextExtract {
                handle,
                url: url.to_string(),
                supported: false,
                extension: ext,
                text: None,
                truncated: false,
                char_count: 0,
            });
        }

        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/$value",
            enc(url)
        );
        let bytes = self.get_raw(&path).await?;
        let raw = String::from_utf8_lossy(&bytes).to_string();
        let (text, truncated) = if max_chars > 0 && raw.chars().count() > max_chars {
            let t: String = raw.chars().take(max_chars).collect();
            (t, true)
        } else {
            (raw, false)
        };
        let char_count = text.chars().count();

        Ok(TextExtract {
            handle,
            url: url.to_string(),
            supported: true,
            extension: ext,
            text: Some(text),
            truncated,
            char_count,
        })
    }

    /// Return a single bounded chunk from a text file for incremental reading.
    ///
    /// Downloads the full file content, then returns the slice at `chunk_index`
    /// (0-based). Use `total_chunks` to know how many calls cover the entire file.
    ///
    /// Only plain-text formats are supported; binary files return an error.
    pub async fn get_text_chunks(
        &self,
        url: &str,
        chunk_size: usize,
        chunk_index: usize,
    ) -> SpResult<TextChunk> {
        let ext = url.rsplit('.').next().unwrap_or("").to_lowercase();
        if !is_text_extractable(&ext) {
            return Err(SpError::sp(format!(
                "Text chunking is not supported for .{} files. \
                 Supported: {}",
                ext,
                TEXT_EXTENSIONS.join(", ")
            )));
        }

        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/$value",
            enc(url)
        );
        let bytes = self.get_raw(&path).await?;
        let full_text = String::from_utf8_lossy(&bytes).to_string();
        let chars: Vec<char> = full_text.chars().collect();
        let total_chars = chars.len();
        let effective_chunk = chunk_size.max(1);
        let total_chunks = ((total_chars + effective_chunk - 1) / effective_chunk).max(1);

        if chunk_index >= total_chunks {
            return Err(SpError::sp(format!(
                "chunk_index {} is out of range (file has {} chunks of size {})",
                chunk_index, total_chunks, effective_chunk
            )));
        }

        let char_start = chunk_index * effective_chunk;
        let char_end = (char_start + effective_chunk).min(total_chars);
        let text: String = chars[char_start..char_end].iter().collect();
        let handle = make_handle("file", url);

        Ok(TextChunk {
            handle,
            url: url.to_string(),
            chunk_index,
            total_chunks,
            text,
            char_start,
            char_end,
        })
    }
}

// ── Tests ─────────────────────────────────────────────────────────────────────

#[cfg(test)]
mod tests {
    use super::*;

    // ── Helper unit tests ─────────────────────────────────────────────────────

    #[test]
    fn strip_html_removes_tags() {
        assert_eq!(strip_html("<b>Hello</b> <i>world</i>"), "Hello world");
    }

    #[test]
    fn strip_html_empty_and_plain() {
        assert_eq!(strip_html(""), "");
        assert_eq!(strip_html("plain text"), "plain text");
    }

    #[test]
    fn is_text_extractable_known_types() {
        assert!(is_text_extractable("txt"));
        assert!(is_text_extractable("csv"));
        assert!(is_text_extractable("md"));
        assert!(is_text_extractable("rs"));
        assert!(is_text_extractable("json"));
        assert!(!is_text_extractable("docx"));
        assert!(!is_text_extractable("pdf"));
        assert!(!is_text_extractable("xlsx"));
        assert!(!is_text_extractable("png"));
    }

    #[test]
    fn moderation_label_values() {
        assert_eq!(moderation_label(0), "Approved");
        assert_eq!(moderation_label(1), "Denied");
        assert_eq!(moderation_label(2), "Pending");
        assert_eq!(moderation_label(3), "Draft");
    }

    #[test]
    fn parse_sp_timestamp_valid() {
        let ts = parse_sp_timestamp("2024-01-01T00:00:00Z").unwrap();
        assert!(ts > 1_700_000_000, "expected ts > 1_700_000_000, got {}", ts);
        assert!(ts < 1_800_000_000, "expected ts < 1_800_000_000, got {}", ts);
    }

    #[test]
    fn parse_sp_timestamp_without_z() {
        let with_z = parse_sp_timestamp("2024-06-15T12:00:00Z").unwrap();
        let without_z = parse_sp_timestamp("2024-06-15T12:00:00").unwrap();
        assert_eq!(with_z, without_z);
    }

    #[test]
    fn parse_sp_timestamp_invalid() {
        assert!(parse_sp_timestamp("not-a-date").is_err());
        assert!(parse_sp_timestamp("").is_err());
    }

    fn test_cfg(base_url: &str) -> crate::config::Config {
        crate::config::Config {
            site_url: base_url.trim_end_matches('/').to_string(),
            auth: crate::config::AuthMode::None,
            tls_accept_invalid: false,
            timeout_secs: 5,
            read_only: false,
            max_retries: 0,
            max_concurrent: 0,
            audit_log: false,
        max_connections: 0,
        keep_alive_secs: 90,
        }
    }

    // ── search_cards ──────────────────────────────────────────────────────────

    #[tokio::test]
    async fn search_cards_shapes_results() {
        use wiremock::{Mock, MockServer, ResponseTemplate};
        use wiremock::matchers::{method, path};

        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/search/query"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {
                    "query": {
                        "PrimaryQueryResult": {
                            "RelevantResults": {
                                "Table": {
                                    "Rows": {
                                        "results": [{
                                            "Cells": { "results": [
                                                {"Key": "Title",                "Value": "Q4 Report"},
                                                {"Key": "Path",                 "Value": "https://sp.example.com/sites/test/Docs/Q4Report.docx"},
                                                {"Key": "FileExtension",        "Value": "docx"},
                                                {"Key": "LastModifiedTime",     "Value": "2024-10-01T09:00:00Z"},
                                                {"Key": "Author",               "Value": "Jane Smith"},
                                                {"Key": "HitHighlightedSummary","Value": "<b>Q4</b> Report summary"},
                                                {"Key": "IsDocument",           "Value": true}
                                            ]}
                                        }]
                                    }
                                }
                            }
                        }
                    }
                }
            })))
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let cards = client.search_cards("Q4 Report", 5).await.unwrap();
        assert_eq!(cards.len(), 1);
        let c = &cards[0];
        assert_eq!(c.title, "Q4 Report");
        assert_eq!(c.resource_type, "file");
        assert_eq!(c.extension.as_deref(), Some("docx"));
        assert_eq!(c.author.as_deref(), Some("Jane Smith"));
        // HTML stripped
        assert_eq!(c.highlights.as_deref(), Some("Q4 Report summary"));
        // server-relative URL extracted
        assert_eq!(c.url.as_deref(), Some("/sites/test/Docs/Q4Report.docx"));
        assert!(c.handle.starts_with("spx:"));
        assert_eq!(c.next_tool, "sp_get_file_card");
    }

    #[tokio::test]
    async fn search_cards_empty_results() {
        use wiremock::{Mock, MockServer, ResponseTemplate};
        use wiremock::matchers::{method, path};

        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/search/query"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {
                    "query": {
                        "PrimaryQueryResult": {
                            "RelevantResults": {
                                "Table": { "Rows": { "results": [] } }
                            }
                        }
                    }
                }
            })))
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let cards = client.search_cards("nothing", 5).await.unwrap();
        assert!(cards.is_empty());
    }

    // ── extract_text ──────────────────────────────────────────────────────────

    #[tokio::test]
    async fn extract_text_unsupported_skips_network() {
        // No mock server needed — should return immediately without HTTP call
        let client = SharePointClient::new(test_cfg("http://localhost:1")).unwrap();
        let result = client
            .extract_text("/sites/test/Report.docx", 0)
            .await
            .unwrap();
        assert!(!result.supported);
        assert_eq!(result.extension, "docx");
        assert!(result.text.is_none());
    }

    #[tokio::test]
    async fn extract_text_reads_plain_text() {
        use wiremock::{Mock, MockServer, ResponseTemplate};
        use wiremock::matchers::{method, path};

        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path(
                "/_api/web/GetFileByServerRelativeUrl('/sites/test/notes.txt')/$value",
            ))
            .respond_with(
                ResponseTemplate::new(200).set_body_bytes(b"Hello SharePoint".to_vec()),
            )
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let result = client
            .extract_text("/sites/test/notes.txt", 0)
            .await
            .unwrap();
        assert!(result.supported);
        assert_eq!(result.text.as_deref(), Some("Hello SharePoint"));
        assert!(!result.truncated);
        assert_eq!(result.char_count, 16);
    }

    #[tokio::test]
    async fn extract_text_truncates_at_max_chars() {
        use wiremock::{Mock, MockServer, ResponseTemplate};
        use wiremock::matchers::{method, path};

        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path(
                "/_api/web/GetFileByServerRelativeUrl('/sites/test/notes.txt')/$value",
            ))
            .respond_with(
                ResponseTemplate::new(200).set_body_bytes(b"Hello SharePoint World".to_vec()),
            )
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let result = client
            .extract_text("/sites/test/notes.txt", 5)
            .await
            .unwrap();
        assert!(result.supported);
        assert!(result.truncated);
        assert_eq!(result.text.as_deref(), Some("Hello"));
        assert_eq!(result.char_count, 5);
    }

    // ── get_text_chunks ───────────────────────────────────────────────────────

    #[tokio::test]
    async fn text_chunks_first_and_second_chunk() {
        use wiremock::{Mock, MockServer, ResponseTemplate};
        use wiremock::matchers::{method, path};

        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path(
                "/_api/web/GetFileByServerRelativeUrl('/data.csv')/$value",
            ))
            .respond_with(
                ResponseTemplate::new(200).set_body_bytes(b"abcdefghij".to_vec()),
            )
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();

        let c0 = client.get_text_chunks("/data.csv", 4, 0).await.unwrap();
        assert_eq!(c0.text, "abcd");
        assert_eq!(c0.chunk_index, 0);
        assert_eq!(c0.total_chunks, 3); // ceil(10/4) = 3
        assert_eq!(c0.char_start, 0);
        assert_eq!(c0.char_end, 4);

        let c1 = client.get_text_chunks("/data.csv", 4, 1).await.unwrap();
        assert_eq!(c1.text, "efgh");
        assert_eq!(c1.char_start, 4);
        assert_eq!(c1.char_end, 8);
    }

    #[tokio::test]
    async fn text_chunks_last_chunk_smaller() {
        use wiremock::{Mock, MockServer, ResponseTemplate};
        use wiremock::matchers::{method, path};

        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path(
                "/_api/web/GetFileByServerRelativeUrl('/data.csv')/$value",
            ))
            .respond_with(
                ResponseTemplate::new(200).set_body_bytes(b"abcdefghij".to_vec()),
            )
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let c2 = client.get_text_chunks("/data.csv", 4, 2).await.unwrap();
        assert_eq!(c2.text, "ij"); // only 2 chars remaining
        assert_eq!(c2.char_start, 8);
        assert_eq!(c2.char_end, 10);
    }

    #[tokio::test]
    async fn text_chunks_out_of_range_errors() {
        use wiremock::{Mock, MockServer, ResponseTemplate};
        use wiremock::matchers::{method, path};

        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path(
                "/_api/web/GetFileByServerRelativeUrl('/small.txt')/$value",
            ))
            .respond_with(ResponseTemplate::new(200).set_body_bytes(b"hi".to_vec()))
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let err = client
            .get_text_chunks("/small.txt", 100, 5)
            .await
            .unwrap_err();
        assert!(err.to_string().contains("out of range"));
    }

    #[tokio::test]
    async fn text_chunks_unsupported_type_errors() {
        let client = SharePointClient::new(test_cfg("http://localhost:1")).unwrap();
        let err = client
            .get_text_chunks("/sites/test/file.docx", 1000, 0)
            .await
            .unwrap_err();
        assert!(err.to_string().contains("not supported for .docx"));
    }
}
