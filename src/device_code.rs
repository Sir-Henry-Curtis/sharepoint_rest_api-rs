//! Azure AD Device Authorization (device code) flow.
//!
//! Use this when a user must authenticate interactively but there is no browser
//! available in-process (CLI tools, headless servers, bootstrapping scripts).
//!
//! # Flow
//!
//! 1. Call [`begin_device_code_flow`] — displays a short `user_code` and a URL.
//! 2. Ask the user to visit `verification_uri` and enter `user_code`.
//! 3. Poll [`poll_device_code_token`] every `interval` seconds until it returns
//!    `Ok(Some(token))`.
//! 4. Construct a [`Config`](crate::Config) with [`AuthMode::Bearer`](crate::AuthMode::Bearer)
//!    using the returned token.
//!
//! Tokens obtained this way are short-lived user-delegated tokens, not
//! application tokens. For unattended service accounts prefer
//! [`AuthMode::AzureAd`](crate::AuthMode::AzureAd) or
//! [`AuthMode::Certificate`](crate::AuthMode::Certificate).

use crate::error::{SpError, SpResult};

/// Intermediate state returned by [`begin_device_code_flow`].
///
/// Show [`user_code`](DeviceCodeFlow::user_code) and
/// [`verification_uri`](DeviceCodeFlow::verification_uri) to the user, then
/// pass this value to [`poll_device_code_token`].
#[derive(Debug, Clone)]
pub struct DeviceCodeFlow {
    /// Short alphanumeric code the user enters at `verification_uri`.
    pub user_code: String,
    /// URL where the user completes authentication (typically `https://microsoft.com/devicelogin`).
    pub verification_uri: String,
    /// Opaque device code used to poll the token endpoint. Not shown to the user.
    pub device_code: String,
    /// Seconds until the flow expires.
    pub expires_in: u64,
    /// Minimum poll interval in seconds.
    pub interval: u64,
    /// Human-readable instruction message from Azure AD.
    pub message: String,
    // Internal: built token endpoint URL
    pub(crate) token_url: String,
    // Internal: client_id to include in poll requests
    pub(crate) client_id: String,
}

/// Start the device code flow for a given tenant, client app, and scope.
///
/// `scope` is typically `"{scheme}://{sharepoint-host}/.default"` for SharePoint.
/// `authority` defaults to `https://login.microsoftonline.com` when `None`.
///
/// Returns a [`DeviceCodeFlow`] value whose `user_code` and `verification_uri`
/// should be displayed to the user before calling [`poll_device_code_token`].
pub async fn begin_device_code_flow(
    tenant_id: &str,
    client_id: &str,
    scope: &str,
    authority: Option<&str>,
) -> SpResult<DeviceCodeFlow> {
    let authority_base = authority.unwrap_or("https://login.microsoftonline.com");
    let device_url = format!("{}/{}/oauth2/v2.0/devicecode", authority_base, tenant_id);
    let token_url = format!("{}/{}/oauth2/v2.0/token", authority_base, tenant_id);

    let client = reqwest::Client::builder()
        .timeout(std::time::Duration::from_secs(30))
        .build()
        .map_err(SpError::Reqwest)?;

    let params = [("client_id", client_id), ("scope", scope)];
    let resp = client
        .post(&device_url)
        .form(&params)
        .send()
        .await
        .map_err(SpError::Reqwest)?;

    let status = resp.status().as_u16();
    let body = resp.text().await.map_err(SpError::Reqwest)?;
    if status >= 400 {
        let hint = aad_error_hint(&body);
        return Err(SpError::sp(format!("Device code request failed ({status}): {body}{hint}")));
    }

    let json: serde_json::Value = serde_json::from_str(&body).map_err(SpError::Json)?;
    let device_code = json["device_code"].as_str()
        .ok_or_else(|| SpError::sp("device_code missing from response"))?.to_string();
    let user_code = json["user_code"].as_str()
        .ok_or_else(|| SpError::sp("user_code missing from response"))?.to_string();
    let verification_uri = json["verification_uri"].as_str()
        .ok_or_else(|| SpError::sp("verification_uri missing from response"))?.to_string();
    let expires_in = json["expires_in"].as_u64().unwrap_or(900);
    let interval = json["interval"].as_u64().unwrap_or(5);
    let message = json["message"].as_str().unwrap_or("").to_string();

    Ok(DeviceCodeFlow {
        user_code,
        verification_uri,
        device_code,
        expires_in,
        interval,
        message,
        token_url,
        client_id: client_id.to_string(),
    })
}

/// Poll for the access token.
///
/// Call this every [`DeviceCodeFlow::interval`] seconds after displaying the
/// `user_code` prompt to the user.
///
/// Returns:
/// - `Ok(None)` — still waiting for the user to authenticate (poll again later).
/// - `Ok(Some(token))` — authentication succeeded; use the token as a bearer token.
/// - `Err(_)` — expired, declined, or a network error. Stop polling.
pub async fn poll_device_code_token(flow: &DeviceCodeFlow) -> SpResult<Option<String>> {
    let client = reqwest::Client::builder()
        .timeout(std::time::Duration::from_secs(30))
        .build()
        .map_err(SpError::Reqwest)?;

    let params = [
        ("grant_type", "urn:ietf:params:oauth:grant-type:device_code"),
        ("client_id", flow.client_id.as_str()),
        ("device_code", flow.device_code.as_str()),
    ];

    let resp = client
        .post(&flow.token_url)
        .form(&params)
        .send()
        .await
        .map_err(SpError::Reqwest)?;

    let status = resp.status().as_u16();
    let body = resp.text().await.map_err(SpError::Reqwest)?;
    let json: serde_json::Value = serde_json::from_str(&body).map_err(SpError::Json)?;

    if status == 200 {
        let token = json["access_token"].as_str()
            .ok_or_else(|| SpError::sp("access_token missing from device code response"))?
            .to_string();
        return Ok(Some(token));
    }

    let error = json["error"].as_str().unwrap_or("");
    match error {
        "authorization_pending" => Ok(None),
        "slow_down" => Ok(None),
        "authorization_declined" => Err(SpError::sp("Device code flow was declined by the user.")),
        "expired_token" => Err(SpError::sp(
            "Device code flow expired. Call begin_device_code_flow again to restart."
        )),
        _ => {
            let desc = json["error_description"].as_str().unwrap_or(&body);
            let hint = aad_error_hint(&body);
            Err(SpError::sp(format!("Device code token error: {desc}{hint}")))
        }
    }
}

/// Return a human-readable hint for common AADSTS error codes embedded in the body.
pub(crate) fn aad_error_hint(body: &str) -> &'static str {
    if body.contains("AADSTS7000215") || body.contains("AADSTS700082") {
        " — Client secret may be expired or incorrect. Check in Azure portal."
    } else if body.contains("AADSTS700016") {
        " — Application not found. Verify SHAREPOINT_CLIENT_ID matches the app registration."
    } else if body.contains("AADSTS65001") {
        " — Admin consent required. A global admin must grant consent for this app."
    } else if body.contains("AADSTS70011") {
        " — Invalid scope. Check the scope against the app registration's exposed APIs."
    } else if body.contains("AADSTS900023") || body.contains("AADSTS90002") {
        " — Tenant not found. Verify SHAREPOINT_TENANT_ID."
    } else if body.contains("AADSTS53003") {
        " — A Conditional Access policy is blocking this app. Contact your Azure AD admin."
    } else if body.contains("AADSTS50053") {
        " — Account is locked. Check Azure AD sign-in logs."
    } else {
        ""
    }
}

// ── Tests ─────────────────────────────────────────────────────────────────────

#[cfg(test)]
mod tests {
    use super::*;
    use wiremock::{Mock, MockServer, ResponseTemplate};
    use wiremock::matchers::{method, path};

    #[tokio::test]
    async fn begin_device_code_flow_parses_response() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/my-tenant/oauth2/v2.0/devicecode"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "device_code": "device-code-xyz",
                "user_code": "ABCD-1234",
                "verification_uri": "https://microsoft.com/devicelogin",
                "expires_in": 900,
                "interval": 5,
                "message": "To sign in, use a web browser to open https://microsoft.com/devicelogin and enter code ABCD-1234."
            })))
            .mount(&server)
            .await;

        let flow = begin_device_code_flow(
            "my-tenant", "my-client-id", "https://sp.example.com/.default",
            Some(&server.uri()),
        ).await.unwrap();

        assert_eq!(flow.user_code, "ABCD-1234");
        assert_eq!(flow.verification_uri, "https://microsoft.com/devicelogin");
        assert_eq!(flow.device_code, "device-code-xyz");
        assert_eq!(flow.expires_in, 900);
        assert_eq!(flow.interval, 5);
        assert!(flow.message.contains("ABCD-1234"));
    }

    #[tokio::test]
    async fn poll_device_code_token_returns_none_when_pending() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/my-tenant/oauth2/v2.0/token"))
            .respond_with(ResponseTemplate::new(400).set_body_json(serde_json::json!({
                "error": "authorization_pending",
                "error_description": "The user has not yet completed authentication."
            })))
            .mount(&server)
            .await;

        let flow = DeviceCodeFlow {
            user_code: "ABCD".into(),
            verification_uri: "https://example.com".into(),
            device_code: "dc-xyz".into(),
            expires_in: 900,
            interval: 5,
            message: String::new(),
            token_url: format!("{}/my-tenant/oauth2/v2.0/token", server.uri()),
            client_id: "my-client-id".into(),
        };

        let result = poll_device_code_token(&flow).await.unwrap();
        assert!(result.is_none());
    }

    #[tokio::test]
    async fn poll_device_code_token_returns_token_when_authorized() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/my-tenant/oauth2/v2.0/token"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "access_token": "eyJ.bearer.token",
                "token_type": "Bearer",
                "expires_in": 3600
            })))
            .mount(&server)
            .await;

        let flow = DeviceCodeFlow {
            user_code: "ABCD".into(),
            verification_uri: "https://example.com".into(),
            device_code: "dc-xyz".into(),
            expires_in: 900,
            interval: 5,
            message: String::new(),
            token_url: format!("{}/my-tenant/oauth2/v2.0/token", server.uri()),
            client_id: "my-client-id".into(),
        };

        let result = poll_device_code_token(&flow).await.unwrap();
        assert_eq!(result, Some("eyJ.bearer.token".to_string()));
    }

    #[tokio::test]
    async fn poll_device_code_token_errors_on_declined() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/my-tenant/oauth2/v2.0/token"))
            .respond_with(ResponseTemplate::new(400).set_body_json(serde_json::json!({
                "error": "authorization_declined",
                "error_description": "The user declined."
            })))
            .mount(&server)
            .await;

        let flow = DeviceCodeFlow {
            user_code: "ABCD".into(),
            verification_uri: "https://example.com".into(),
            device_code: "dc-xyz".into(),
            expires_in: 900,
            interval: 5,
            message: String::new(),
            token_url: format!("{}/my-tenant/oauth2/v2.0/token", server.uri()),
            client_id: "my-client-id".into(),
        };

        let err = poll_device_code_token(&flow).await.unwrap_err();
        assert!(err.to_string().contains("declined"));
    }

    #[test]
    fn aad_error_hint_classifies_known_codes() {
        assert!(aad_error_hint("AADSTS7000215: invalid_client").contains("expired"));
        assert!(aad_error_hint("AADSTS700016: application not found").contains("not found"));
        assert!(aad_error_hint("AADSTS65001: consent required").contains("consent"));
        assert!(aad_error_hint("AADSTS53003: conditional access").contains("Conditional Access"));
        assert!(aad_error_hint("random error").is_empty());
    }
}
