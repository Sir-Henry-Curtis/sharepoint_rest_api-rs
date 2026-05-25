use thiserror::Error;

/// Errors returned by the SharePoint client.
#[derive(Debug, Error)]
pub enum SpError {
    /// The server returned a non-success HTTP status code.
    #[error("HTTP error {status}: {body}")]
    Http { status: u16, body: String },

    /// The server returned a structured OData error response.
    ///
    /// SharePoint REST APIs return errors in the form
    /// `{"error":{"code":"...","message":{"value":"..."}}}`.
    /// This variant carries the parsed code and message for easier matching
    /// and display without requiring callers to parse the raw body.
    #[error("SharePoint OData error {status} [{code}]: {message}")]
    OData { status: u16, code: String, message: String },

    /// A network-level error from the underlying HTTP client.
    #[error("Request failed: {0}")]
    Reqwest(#[from] reqwest::Error),

    /// The response body could not be parsed as JSON.
    #[error("JSON error: {0}")]
    Json(#[from] serde_json::Error),

    /// A URL could not be parsed.
    #[error("URL error: {0}")]
    Url(#[from] url::ParseError),

    /// A SharePoint-specific error (e.g. missing config, bad response structure).
    #[error("SharePoint error: {0}")]
    SharePoint(String),
}

impl SpError {
    /// Convenience constructor for [`SpError::SharePoint`].
    pub fn sp(msg: impl Into<String>) -> Self {
        SpError::SharePoint(msg.into())
    }

    /// Returns `true` if this is an HTTP 412 Precondition Failed (ETag mismatch).
    pub fn is_precondition_failed(&self) -> bool {
        matches!(self, SpError::Http { status: 412, .. } | SpError::OData { status: 412, .. })
    }

    /// Returns `true` if this is an HTTP 429 Too Many Requests (throttled).
    pub fn is_throttled(&self) -> bool {
        matches!(self, SpError::Http { status: 429, .. } | SpError::OData { status: 429, .. })
    }

    /// Returns `true` if this is an HTTP 403 Forbidden (often a stale form digest).
    pub fn is_forbidden(&self) -> bool {
        matches!(self, SpError::Http { status: 403, .. } | SpError::OData { status: 403, .. })
    }

    /// Returns `true` if this is an HTTP 404 Not Found.
    pub fn is_not_found(&self) -> bool {
        matches!(self, SpError::Http { status: 404, .. } | SpError::OData { status: 404, .. })
    }

    /// Extract the OData error code if this is an [`SpError::OData`] variant.
    pub fn odata_code(&self) -> Option<&str> {
        match self {
            SpError::OData { code, .. } => Some(code),
            _ => None,
        }
    }
}

/// Try to parse a SharePoint OData error body.
///
/// SharePoint REST error responses look like:
/// ```json
/// {"error":{"code":"-2130575248, Microsoft.SharePoint.SPException","message":{"lang":"en-US","value":"List 'X' does not exist."}}}
/// ```
/// Returns `(code, message)` if parsing succeeds; `None` otherwise.
pub(crate) fn extract_odata_error(body: &str) -> Option<(String, String)> {
    let json: serde_json::Value = serde_json::from_str(body).ok()?;
    let error = json.get("error")?;
    let code = error.get("code")?.as_str()?.to_string();
    let message = error
        .pointer("/message/value")
        .or_else(|| error.get("message"))
        .and_then(|v| v.as_str())?
        .to_string();
    Some((code, message))
}

/// Alias for `Result<T, `[`SpError`]`>`.
pub type SpResult<T> = Result<T, SpError>;

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn http_error_display() {
        let e = SpError::Http { status: 404, body: "Not Found".into() };
        assert_eq!(e.to_string(), "HTTP error 404: Not Found");
    }

    #[test]
    fn sharepoint_error_display() {
        let e = SpError::SharePoint("list not found".into());
        assert_eq!(e.to_string(), "SharePoint error: list not found");
    }

    #[test]
    fn sp_constructor() {
        let e = SpError::sp("something went wrong");
        assert!(matches!(e, SpError::SharePoint(msg) if msg == "something went wrong"));
    }

    #[test]
    fn json_error_from() {
        let raw = serde_json::from_str::<serde_json::Value>("{bad json}");
        let e = SpError::Json(raw.unwrap_err());
        assert!(e.to_string().starts_with("JSON error:"));
    }

    #[test]
    fn odata_error_display() {
        let e = SpError::OData {
            status: 400,
            code: "-1, InvalidOperationException".into(),
            message: "Invalid field name".into(),
        };
        assert_eq!(e.to_string(), "SharePoint OData error 400 [-1, InvalidOperationException]: Invalid field name");
    }

    #[test]
    fn is_precondition_failed_http() {
        let e = SpError::Http { status: 412, body: "Precondition Failed".into() };
        assert!(e.is_precondition_failed());
        let e2 = SpError::Http { status: 404, body: "Not Found".into() };
        assert!(!e2.is_precondition_failed());
    }

    #[test]
    fn is_precondition_failed_odata() {
        let e = SpError::OData { status: 412, code: "abc".into(), message: "conflict".into() };
        assert!(e.is_precondition_failed());
    }

    #[test]
    fn is_throttled() {
        assert!(SpError::Http { status: 429, body: String::new() }.is_throttled());
        assert!(!SpError::Http { status: 503, body: String::new() }.is_throttled());
    }

    #[test]
    fn is_not_found() {
        assert!(SpError::Http { status: 404, body: String::new() }.is_not_found());
        assert!(!SpError::Http { status: 400, body: String::new() }.is_not_found());
    }

    #[test]
    fn odata_code_accessor() {
        let e = SpError::OData { status: 400, code: "MyCode".into(), message: "msg".into() };
        assert_eq!(e.odata_code(), Some("MyCode"));
        let e2 = SpError::Http { status: 400, body: String::new() };
        assert_eq!(e2.odata_code(), None);
    }

    #[test]
    fn extract_odata_error_standard_format() {
        let body = r#"{"error":{"code":"-2130575248, Microsoft.SharePoint.SPException","message":{"lang":"en-US","value":"List does not exist."}}}"#;
        let (code, msg) = extract_odata_error(body).unwrap();
        assert_eq!(code, "-2130575248, Microsoft.SharePoint.SPException");
        assert_eq!(msg, "List does not exist.");
    }

    #[test]
    fn extract_odata_error_flat_message() {
        let body = r#"{"error":{"code":"403","message":"Access denied"}}"#;
        let (code, msg) = extract_odata_error(body).unwrap();
        assert_eq!(code, "403");
        assert_eq!(msg, "Access denied");
    }

    #[test]
    fn extract_odata_error_non_error_body() {
        assert!(extract_odata_error("not json").is_none());
        assert!(extract_odata_error(r#"{"d":{"Title":"ok"}}"#).is_none());
    }
}
