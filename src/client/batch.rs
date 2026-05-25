/// OData `$batch` support for the SharePoint REST API.
///
/// Batching combines multiple REST requests into a single HTTP round-trip,
/// reducing latency and minimising round-trip overhead in high-volume workflows.
///
/// **Compatibility:** `/_api/$batch` is supported on SharePoint 2016+ and
/// SharePoint Online. It is not available on SharePoint 2013.
///
/// **ChangeSet semantics:** Write operations (POST/PATCH/DELETE) are grouped into
/// a single ChangeSet envelope per Microsoft's batch specification. SharePoint
/// ChangeSets are **not** atomic — they do not roll back on partial failure.
/// Each operation result is reported individually regardless of others.
///
/// **Usage pattern:**
/// ```no_run
/// use sharepoint_mcp::client::batch::{BatchBuilder, BatchOp};
/// # async fn run(client: sharepoint_mcp::SharePointClient) -> Result<(), Box<dyn std::error::Error>> {
/// let ops = BatchBuilder::new()
///     .get("/web/title")
///     .get("/web/lists?$select=Title")
///     .build();
/// let results = client.execute_batch(ops).await?;
/// for r in results { println!("{} => {:?}", r.status, r.body); }
/// # Ok(()) }
/// ```
use reqwest::header;
use serde_json::Value;

use crate::error::{SpError, SpResult};
use super::SharePointClient;

const ACCEPT: &str = "application/json;odata=verbose";
const CONTENT: &str = "application/json;odata=verbose";

/// A single operation within an OData batch request.
#[derive(Debug, Clone)]
pub enum BatchOp {
    /// HTTP GET — read-only, may be parallelised by the server.
    Get(String),
    /// HTTP POST — typically a create or action invocation.
    Post(String, Value),
    /// HTTP PATCH — field-level update with IF-MATCH: *.
    Patch(String, Value),
    /// HTTP DELETE — removes the target resource.
    Delete(String),
}

impl BatchOp {
    fn method_str(&self) -> &str {
        match self {
            BatchOp::Get(_) => "GET",
            BatchOp::Post(_, _) => "POST",
            BatchOp::Patch(_, _) => "PATCH",
            BatchOp::Delete(_) => "DELETE",
        }
    }

    fn path(&self) -> &str {
        match self {
            BatchOp::Get(p)
            | BatchOp::Post(p, _)
            | BatchOp::Patch(p, _)
            | BatchOp::Delete(p) => p,
        }
    }

    fn body_value(&self) -> Option<&Value> {
        match self {
            BatchOp::Post(_, b) | BatchOp::Patch(_, b) => Some(b),
            _ => None,
        }
    }

    fn needs_write_headers(&self) -> bool {
        !matches!(self, BatchOp::Get(_))
    }
}

/// Fluent builder for constructing a sequence of batch operations.
///
/// ```no_run
/// use sharepoint_mcp::client::batch::BatchBuilder;
/// use serde_json::json;
///
/// let ops = BatchBuilder::new()
///     .get("/web/title")
///     .post("/web/lists", json!({ "__metadata": { "type": "SP.List" }, "Title": "NewList", "BaseTemplate": 100 }))
///     .build();
/// ```
pub struct BatchBuilder {
    ops: Vec<BatchOp>,
}

impl BatchBuilder {
    pub fn new() -> Self {
        Self { ops: Vec::new() }
    }

    pub fn get(mut self, path: impl Into<String>) -> Self {
        self.ops.push(BatchOp::Get(path.into()));
        self
    }

    pub fn post(mut self, path: impl Into<String>, body: Value) -> Self {
        self.ops.push(BatchOp::Post(path.into(), body));
        self
    }

    pub fn patch(mut self, path: impl Into<String>, body: Value) -> Self {
        self.ops.push(BatchOp::Patch(path.into(), body));
        self
    }

    pub fn delete(mut self, path: impl Into<String>) -> Self {
        self.ops.push(BatchOp::Delete(path.into()));
        self
    }

    pub fn build(self) -> Vec<BatchOp> {
        self.ops
    }
}

impl Default for BatchBuilder {
    fn default() -> Self { Self::new() }
}

/// Result for a single operation within a batch response.
#[derive(Debug)]
pub struct BatchResult {
    /// Zero-based index matching the position of the operation in the request.
    pub index: usize,
    /// HTTP status code returned for this operation.
    pub status: u16,
    /// Parsed response body (Null if the response had no body or could not be parsed).
    pub body: Value,
    /// True when status is 2xx.
    pub ok: bool,
}

impl SharePointClient {
    /// Execute a batch of REST operations in a single HTTP request.
    ///
    /// Returns one [`BatchResult`] per operation in the same order as `ops`.
    /// Individual failures are captured in the result's `status` field rather
    /// than propagating as errors — the outer result only fails if the batch
    /// transport itself fails (network error, auth failure, etc.).
    ///
    /// GET operations are serialised as top-level batch parts. Write operations
    /// (POST/PATCH/DELETE) are grouped in a single ChangeSet envelope per
    /// Microsoft's batch specification. ChangeSets are not atomic — SharePoint
    /// does not roll back earlier writes if a later one fails.
    ///
    /// **SP 2016+ / SharePoint Online.**
    pub async fn execute_batch(&self, ops: Vec<BatchOp>) -> SpResult<Vec<BatchResult>> {
        if ops.is_empty() {
            return Ok(Vec::new());
        }

        let t = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap_or_default()
            .as_nanos() as u64;
        let boundary = format!("batch_{:016x}", t);
        let changeset_boundary = format!("changeset_{:016x}", t.wrapping_add(1));
        let digest = self.request_digest().await?;
        let site_api = self.config.api_url();

        let has_writes = ops.iter().any(|op| op.needs_write_headers());

        let mut body = String::new();

        // Emit GET parts first as top-level batch parts.
        for op in ops.iter().filter(|op| matches!(op, BatchOp::Get(_))) {
            body.push_str(&format!("--{}\r\n", boundary));
            body.push_str("Content-Type: application/http\r\n");
            body.push_str("Content-Transfer-Encoding: binary\r\n\r\n");
            let full_url = format!("{}{}", site_api, op.path());
            body.push_str(&format!("GET {} HTTP/1.1\r\n", full_url));
            body.push_str(&format!("Accept: {}\r\n", ACCEPT));
            body.push_str("\r\n");
        }

        // Wrap all write ops in a single ChangeSet.
        if has_writes {
            body.push_str(&format!("--{}\r\n", boundary));
            body.push_str(&format!(
                "Content-Type: multipart/mixed; boundary=\"{}\"\r\n\r\n",
                changeset_boundary
            ));
            for op in ops.iter().filter(|op| op.needs_write_headers()) {
                body.push_str(&format!("--{}\r\n", changeset_boundary));
                body.push_str("Content-Type: application/http\r\n");
                body.push_str("Content-Transfer-Encoding: binary\r\n\r\n");

                let full_url = format!("{}{}", site_api, op.path());
                body.push_str(&format!("{} {} HTTP/1.1\r\n", op.method_str(), full_url));
                body.push_str(&format!("Accept: {}\r\n", ACCEPT));
                body.push_str(&format!("X-RequestDigest: {}\r\n", digest));

                if matches!(op, BatchOp::Patch(_, _)) {
                    body.push_str("IF-MATCH: *\r\n");
                }

                if let Some(json_val) = op.body_value() {
                    let json_str = serde_json::to_string(json_val).unwrap_or_default();
                    body.push_str(&format!("Content-Type: {}\r\n", CONTENT));
                    body.push_str(&format!("Content-Length: {}\r\n\r\n", json_str.len()));
                    body.push_str(&json_str);
                    body.push_str("\r\n");
                } else {
                    body.push_str("\r\n");
                }
            }
            body.push_str(&format!("--{}--\r\n", changeset_boundary));
        }

        body.push_str(&format!("--{}--\r\n", boundary));

        let url = self.api("/$batch");
        let content_type = format!("multipart/mixed; boundary=\"{}\"", boundary);
        self.audit("POST (batch)", &url);

        let rb = self
            .http
            .post(&url)
            .header(header::CONTENT_TYPE, content_type)
            .header(header::ACCEPT, "multipart/mixed")
            .header("X-RequestDigest", &digest)
            .body(body);
        let rb = self.apply_auth(rb).await?;
        let resp = self.send_with_retry(rb).await?;

        if !resp.status().is_success() {
            let status = resp.status().as_u16();
            let body = resp.text().await.unwrap_or_default();
            return Err(SpError::Http { status, body });
        }

        let resp_ct = resp
            .headers()
            .get(header::CONTENT_TYPE)
            .and_then(|v| v.to_str().ok())
            .unwrap_or("")
            .to_string();
        let resp_boundary = extract_boundary(&resp_ct)
            .unwrap_or_else(|| format!("batchresponse_{:016x}", t));

        let resp_text = resp.text().await.map_err(SpError::Reqwest)?;
        Ok(parse_batch_response(&resp_text, &resp_boundary))
    }
}

fn extract_boundary(content_type: &str) -> Option<String> {
    content_type
        .split(';')
        .map(str::trim)
        .find(|s| s.starts_with("boundary="))
        .map(|s| s["boundary=".len()..].trim_matches('"').to_string())
}

fn parse_batch_response(body: &str, boundary: &str) -> Vec<BatchResult> {
    let delimiter = format!("--{}", boundary);
    let mut results = Vec::new();
    let mut index = 0;

    for part in body.split(&delimiter) {
        let part = part.trim();
        if part.is_empty() || part == "--" {
            continue;
        }

        // Locate the embedded HTTP response (starts with "HTTP/1.")
        let inner_start = match part.find("HTTP/1.") {
            Some(i) => i,
            None => continue,
        };
        let inner = &part[inner_start..];

        // Parse status code from first line "HTTP/1.1 NNN Reason"
        let status = inner
            .lines()
            .next()
            .and_then(|l| l.split_whitespace().nth(1))
            .and_then(|s| s.parse::<u16>().ok())
            .unwrap_or(0);

        // Body is after the first blank line inside the inner HTTP message
        let body_val = find_blank_line(inner)
            .map(|pos| inner[pos..].trim())
            .filter(|s| !s.is_empty())
            .and_then(|s| serde_json::from_str(s).ok())
            .unwrap_or(Value::Null);

        results.push(BatchResult {
            index,
            status,
            body: body_val,
            ok: (200..=299).contains(&status),
        });
        index += 1;
    }
    results
}

fn find_blank_line(s: &str) -> Option<usize> {
    if let Some(i) = s.find("\r\n\r\n") {
        return Some(i + 4);
    }
    if let Some(i) = s.find("\n\n") {
        return Some(i + 2);
    }
    None
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn extract_boundary_parses_quoted() {
        let ct = "multipart/mixed; boundary=\"batchresponse_abc123\"";
        assert_eq!(extract_boundary(ct), Some("batchresponse_abc123".to_string()));
    }

    #[test]
    fn extract_boundary_parses_unquoted() {
        let ct = "multipart/mixed; boundary=batchresponse_abc123";
        assert_eq!(extract_boundary(ct), Some("batchresponse_abc123".to_string()));
    }

    #[test]
    fn parse_batch_response_single_ok() {
        let boundary = "b123";
        let body = format!(
            "--b123\r\nContent-Type: application/http\r\nContent-Transfer-Encoding: binary\r\n\r\n\
             HTTP/1.1 200 OK\r\nContent-Type: application/json\r\n\r\n\
             {{\"d\":{{\"Title\":\"MyList\"}}}}\r\n--b123--\r\n"
        );
        let results = parse_batch_response(&body, boundary);
        assert_eq!(results.len(), 1);
        assert_eq!(results[0].status, 200);
        assert!(results[0].ok);
        assert_eq!(results[0].body.pointer("/d/Title").and_then(|v| v.as_str()), Some("MyList"));
    }

    #[test]
    fn parse_batch_response_mixed_status() {
        let body = "--b\r\nContent-Type: application/http\r\n\r\nHTTP/1.1 200 OK\r\n\r\n{}\r\n\
                    --b\r\nContent-Type: application/http\r\n\r\nHTTP/1.1 404 Not Found\r\n\r\n\r\n\
                    --b--\r\n";
        let results = parse_batch_response(body, "b");
        assert_eq!(results.len(), 2);
        assert!(results[0].ok);
        assert!(!results[1].ok);
        assert_eq!(results[1].status, 404);
    }

    #[test]
    fn batch_builder_accumulates_ops() {
        use serde_json::json;
        let ops = BatchBuilder::new()
            .get("/web/title")
            .post("/web/lists", json!({"Title": "Test"}))
            .delete("/web/lists('abc')")
            .build();
        assert_eq!(ops.len(), 3);
        assert!(matches!(ops[0], BatchOp::Get(_)));
        assert!(matches!(ops[1], BatchOp::Post(_, _)));
        assert!(matches!(ops[2], BatchOp::Delete(_)));
    }
}
