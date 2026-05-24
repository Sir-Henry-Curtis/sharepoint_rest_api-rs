use thiserror::Error;

/// Errors returned by the SharePoint client.
#[derive(Debug, Error)]
pub enum SpError {
    /// The server returned a non-success HTTP status code.
    #[error("HTTP error {status}: {body}")]
    Http { status: u16, body: String },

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
}
