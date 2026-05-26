/// Power Automate HTTP trigger integration.
///
/// Power Automate flows configured with an **HTTP request trigger** expose a
/// webhook URL that accepts an HTTPS POST with a JSON body. This module
/// provides a typed wrapper around that call.
///
/// **How it works:** The caller supplies the full trigger URL (copied from the
/// flow definition's "When an HTTP request is received" trigger card). The
/// client POSTs JSON to that URL without SharePoint authentication headers —
/// the trigger URL is self-authenticating via an embedded SAS token.
///
/// **Typical response codes:**
/// - `202 Accepted` — flow has been queued; the response body is usually empty
///   or contains a `location` header for polling the run status.
/// - `400 Bad Request` — the payload does not match the flow's expected schema.
/// - `403 Forbidden` — the SAS token in the trigger URL has expired or is invalid.
///
/// **SharePoint version:** The trigger URL is issued by Power Automate (cloud),
/// so there is no on-premises SharePoint version requirement. The flow itself
/// may connect back to on-premises SharePoint via a data gateway.
use serde_json::Value;

use crate::error::{SpError, SpResult};
use super::SharePointClient;

impl SharePointClient {
    /// Trigger a Power Automate flow via its HTTP request trigger URL.
    ///
    /// `trigger_url` — the full webhook URL from the flow's "When an HTTP
    /// request is received" trigger. The URL contains an embedded SAS token
    /// and must not have SharePoint auth headers added.
    ///
    /// `payload` — JSON body to send. Pass `None` or `Value::Null` for flows
    /// that accept an empty body. Pass `Some(json!({...}))` to send a structured
    /// payload matching the flow's expected JSON schema.
    ///
    /// Returns the response body as parsed JSON, or `Value::Null` if the response
    /// has no body (202 Accepted is normal).
    pub async fn trigger_flow(
        &self,
        trigger_url: &str,
        payload: Option<Value>,
    ) -> SpResult<(u16, Value)> {
        let body = payload.unwrap_or(Value::Null);

        let rb = if body.is_null() {
            self.http
                .post(trigger_url)
                .header(reqwest::header::CONTENT_TYPE, "application/json")
        } else {
            let json_str = serde_json::to_string(&body).unwrap_or_default();
            self.http
                .post(trigger_url)
                .header(reqwest::header::CONTENT_TYPE, "application/json")
                .body(json_str)
        };

        // Deliberately NO apply_auth — trigger URLs are self-authenticating.
        let resp = self
            .send_with_retry(rb)
            .await
            .map_err(|e| e)?;

        let status = resp.status().as_u16();
        let text = resp.text().await.map_err(SpError::Reqwest)?;
        let body_val = serde_json::from_str(&text).unwrap_or(Value::Null);

        if (200..=299).contains(&status as &u16) {
            Ok((status, body_val))
        } else {
            Err(SpError::Http { status, body: text })
        }
    }
}

#[cfg(test)]
mod tests {
    use wiremock::matchers::{method, path};
    use wiremock::{Mock, MockServer, ResponseTemplate};
    use serde_json::json;
    use crate::config::{AuthMode, Config};
    use super::*;

    fn make_client(base_url: &str) -> SharePointClient {
        SharePointClient::new(Config {
            site_url: base_url.trim_end_matches('/').to_string(),
            auth: AuthMode::None,
            tls_accept_invalid: false,
            timeout_secs: 5,
            read_only: false,
            max_retries: 0,
            max_concurrent: 0,
            audit_log: false,
            max_connections: 0,
            keep_alive_secs: 90,
        })
        .unwrap()
    }

    #[tokio::test]
    async fn trigger_flow_posts_and_returns_202() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/api/workflows/abc123/triggers/manual/run"))
            .respond_with(ResponseTemplate::new(202))
            .mount(&server)
            .await;

        let client = make_client(&server.uri());
        let url = format!(
            "{}/api/workflows/abc123/triggers/manual/run",
            server.uri()
        );
        let (status, body) = client.trigger_flow(&url, Some(json!({ "item": "hello" }))).await.unwrap();
        assert_eq!(status, 202);
        assert!(body.is_null()); // 202 has no body
    }

    #[tokio::test]
    async fn trigger_flow_returns_json_body_on_200() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/api/workflows/abc123/triggers/manual/run"))
            .respond_with(
                ResponseTemplate::new(200)
                    .set_body_json(json!({ "result": "ok" }))
            )
            .mount(&server)
            .await;

        let client = make_client(&server.uri());
        let url = format!(
            "{}/api/workflows/abc123/triggers/manual/run",
            server.uri()
        );
        let (status, body) = client.trigger_flow(&url, None).await.unwrap();
        assert_eq!(status, 200);
        assert_eq!(body["result"].as_str(), Some("ok"));
    }

    #[tokio::test]
    async fn trigger_flow_returns_err_on_403() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/api/workflows/abc123/triggers/manual/run"))
            .respond_with(ResponseTemplate::new(403).set_body_string("Forbidden"))
            .mount(&server)
            .await;

        let client = make_client(&server.uri());
        let url = format!(
            "{}/api/workflows/abc123/triggers/manual/run",
            server.uri()
        );
        let result = client.trigger_flow(&url, None).await;
        assert!(result.is_err());
        if let Err(SpError::Http { status, .. }) = result {
            assert_eq!(status, 403);
        }
    }
}
