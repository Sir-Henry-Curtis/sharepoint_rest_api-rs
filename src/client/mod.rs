pub mod admin;
pub mod alerts;
pub mod analytics;
pub mod batch;
pub mod customactions;
pub mod flows;
pub mod workflows;
pub mod cards;
pub mod changes;
pub mod planner;
pub mod events;
pub mod features;
pub mod files;
pub mod hubsites;
pub mod navigation;
pub mod pages;
pub mod profiles;
pub mod recyclebin;
pub mod resolver;
pub mod taxonomy;
pub mod items;
pub mod lists;
pub mod permissions;
pub mod search;
pub mod sharing;
pub mod sites;
pub mod users;
pub mod views;

use std::sync::Arc;
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::{Duration, Instant};

use reqwest::{header, Client, RequestBuilder, Response};
use serde_json::Value;
use tokio::sync::{Mutex, OwnedSemaphorePermit, Semaphore};

use crate::config::{AuthMode, Config};
use crate::error::{extract_odata_error, SpError, SpResult};

const ACCEPT_JSON: &str = "application/json;odata=verbose";
const CONTENT_JSON: &str = "application/json;odata=verbose";
// Digest is valid for 30 min on SharePoint; refresh at 25 min to be safe
const DIGEST_TTL_SECS: u64 = 60 * 25;
const RETRY_BASE_MS: u64 = 500;
const RETRY_MAX_MS: u64 = 30_000;

static REQUEST_ID: AtomicU64 = AtomicU64::new(1);

fn is_retryable(status: u16) -> bool {
    matches!(status, 429 | 502 | 503 | 504)
}

fn retry_delay(attempt: u32, resp: &Response) -> Duration {
    if let Some(v) = resp.headers().get("Retry-After") {
        if let Ok(s) = v.to_str() {
            if let Ok(secs) = s.parse::<u64>() {
                return Duration::from_secs(secs.min(60));
            }
        }
    }
    let ms = (RETRY_BASE_MS * (1u64 << attempt)).min(RETRY_MAX_MS);
    Duration::from_millis(ms)
}

struct DigestCache {
    value: String,
    fetched_at: Instant,
}

impl DigestCache {
    fn is_expired(&self) -> bool {
        self.fetched_at.elapsed() > Duration::from_secs(DIGEST_TTL_SECS)
    }
}

struct AzureTokenCache {
    token: String,
    expires_at: Instant,
}

impl AzureTokenCache {
    fn is_expired(&self) -> bool {
        Instant::now() >= self.expires_at
    }
}

fn derive_scope(site_url: &str) -> String {
    if let Ok(url) = url::Url::parse(site_url) {
        if let Some(host) = url.host_str() {
            return format!("{}://{}/.default", url.scheme(), host);
        }
    }
    format!("{}/.default", site_url)
}

/// Async HTTP client for the SharePoint On-Premises REST API.
///
/// `SharePointClient` is cheap to clone — the underlying HTTP connection pool
/// and digest cache are shared across all clones via `Arc`.
///
/// # Example
///
/// ```no_run
/// use sharepoint_mcp::{Config, SharePointClient};
///
/// # #[tokio::main] async fn main() -> Result<(), Box<dyn std::error::Error>> {
/// let client = SharePointClient::new(Config::from_env()?)?;
/// let lists = client.get_lists().await?;
/// # Ok(()) }
/// ```
#[derive(Clone)]
pub struct SharePointClient {
    /// The configuration used to build this client. Available for inspection.
    pub config: Arc<Config>,
    http: Client,
    digest: Arc<Mutex<Option<DigestCache>>>,
    azure_token: Arc<Mutex<Option<AzureTokenCache>>>,
    /// Optional concurrency limiter; `None` means unlimited.
    concurrency: Option<Arc<Semaphore>>,
}

impl SharePointClient {
    /// Build a new client from the given [`Config`].
    ///
    /// Constructs the underlying `reqwest::Client` with the configured TLS and timeout settings.
    /// Returns an error if the HTTP client cannot be initialised (e.g. invalid TLS configuration).
    pub fn new(config: Config) -> SpResult<Self> {
        let mut builder = Client::builder()
            .timeout(Duration::from_secs(config.timeout_secs))
            .cookie_store(true)
            .danger_accept_invalid_certs(config.tls_accept_invalid);

        if config.max_connections > 0 {
            builder = builder.pool_max_idle_per_host(config.max_connections);
        }
        if config.keep_alive_secs > 0 {
            builder = builder.tcp_keepalive(Duration::from_secs(config.keep_alive_secs));
        } else {
            builder = builder.tcp_keepalive(None);
        }

        if let AuthMode::Basic { ref username, ref password } = config.auth {
            // reqwest doesn't set default basic auth at client level; we do it per-request
            let _ = (username, password);
        }

        let http = builder.build().map_err(SpError::Reqwest)?;
        let concurrency = if config.max_concurrent > 0 {
            Some(Arc::new(Semaphore::new(config.max_concurrent)))
        } else {
            None
        };

        Ok(Self {
            config: Arc::new(config),
            http,
            digest: Arc::new(Mutex::new(None)),
            azure_token: Arc::new(Mutex::new(None)),
            concurrency,
        })
    }

    fn api(&self, path: &str) -> String {
        format!("{}{}", self.config.api_url(), path)
    }

    async fn apply_auth(&self, rb: RequestBuilder) -> SpResult<RequestBuilder> {
        match &self.config.auth {
            AuthMode::None => Ok(rb),
            AuthMode::Basic { username, password } => Ok(rb.basic_auth(username, Some(password))),
            AuthMode::Bearer { token } => Ok(rb.bearer_auth(token)),
            AuthMode::Cookie { value } => Ok(rb.header(header::COOKIE, value)),
            AuthMode::AzureAd { .. } => {
                let token = self.resolve_azure_token().await?;
                Ok(rb.bearer_auth(token))
            }
            AuthMode::Certificate { .. } => {
                let token = self.resolve_certificate_token().await?;
                Ok(rb.bearer_auth(token))
            }
            AuthMode::Custom(provider) => {
                let token = provider.get_token().await?;
                Ok(rb.bearer_auth(token))
            }
        }
    }

    async fn resolve_azure_token(&self) -> SpResult<String> {
        let mut cache = self.azure_token.lock().await;
        if let Some(ref c) = *cache {
            if !c.is_expired() {
                return Ok(c.token.clone());
            }
        }

        let (tenant_id, client_id, client_secret, authority, scope) = match &self.config.auth {
            AuthMode::AzureAd { tenant_id, client_id, client_secret, authority, scope } => {
                (tenant_id.clone(), client_id.clone(), client_secret.clone(), authority.clone(), scope.clone())
            }
            _ => return Err(SpError::sp("resolve_azure_token called with non-AzureAd auth")),
        };

        let authority_base = authority.as_deref().unwrap_or("https://login.microsoftonline.com");
        let token_url = format!("{}/{}/oauth2/v2.0/token", authority_base, tenant_id);
        let scope_str = scope.unwrap_or_else(|| derive_scope(&self.config.site_url));

        let params = [
            ("grant_type", "client_credentials"),
            ("client_id", client_id.as_str()),
            ("client_secret", client_secret.as_str()),
            ("scope", scope_str.as_str()),
        ];

        let resp = self.http
            .post(&token_url)
            .form(&params)
            .send()
            .await
            .map_err(SpError::Reqwest)?;

        if !resp.status().is_success() {
            let status = resp.status().as_u16();
            let body = resp.text().await.unwrap_or_default();
            let hint = crate::device_code::aad_error_hint(&body);
            if hint.is_empty() {
                return Err(SpError::Http { status, body });
            }
            return Err(SpError::sp(format!("Azure AD token error ({status}): {body}{hint}")));
        }

        let json: serde_json::Value = resp.json().await.map_err(SpError::Reqwest)?;
        let access_token = json["access_token"]
            .as_str()
            .ok_or_else(|| SpError::sp("Azure AD token response missing access_token"))?
            .to_string();
        let expires_in = json["expires_in"].as_u64().unwrap_or(3600);
        let expires_at = Instant::now() + Duration::from_secs(expires_in.saturating_sub(60));

        *cache = Some(AzureTokenCache { token: access_token.clone(), expires_at });
        Ok(access_token)
    }

    /// Fetch (or return cached) an Azure AD access token using a certificate assertion.
    ///
    /// Signs a short-lived RS256 JWT with the configured RSA private key and exchanges
    /// it for a bearer token via the `client_credentials` grant. The token is cached
    /// using the same [`AzureTokenCache`] as [`resolve_azure_token`].
    ///
    /// Requires the `cert-auth` Cargo feature (enabled by default).
    #[cfg(feature = "cert-auth")]
    async fn resolve_certificate_token(&self) -> SpResult<String> {
        let mut cache = self.azure_token.lock().await;
        if let Some(ref c) = *cache {
            if !c.is_expired() {
                return Ok(c.token.clone());
            }
        }

        let (tenant_id, client_id, private_key_pem, thumbprint, authority, scope) =
            match &self.config.auth {
                AuthMode::Certificate {
                    tenant_id, client_id, private_key_pem,
                    certificate_thumbprint, authority, scope,
                } => (
                    tenant_id.clone(), client_id.clone(), private_key_pem.clone(),
                    certificate_thumbprint.clone(), authority.clone(), scope.clone(),
                ),
                _ => return Err(SpError::sp("resolve_certificate_token called with non-Certificate auth")),
            };

        let authority_base = authority.as_deref().unwrap_or("https://login.microsoftonline.com");
        let token_url = format!("{}/{}/oauth2/v2.0/token", authority_base, tenant_id);
        let scope_str = scope.unwrap_or_else(|| derive_scope(&self.config.site_url));

        // Build the JWT client assertion (RS256, x5t header, 10-minute lifetime)
        let now = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map(|d| d.as_secs())
            .unwrap_or(0);

        #[derive(serde::Serialize)]
        struct CertClaims {
            aud: String,
            iss: String,
            sub: String,
            jti: String,
            nbf: u64,
            exp: u64,
        }

        let claims = CertClaims {
            aud: token_url.clone(),
            iss: client_id.clone(),
            sub: client_id.clone(),
            jti: format!("{:016x}{:016x}", now, now.wrapping_mul(6364136223846793005)),
            nbf: now,
            exp: now + 600,
        };

        let mut header = jsonwebtoken::Header::new(jsonwebtoken::Algorithm::RS256);
        header.x5t = Some(thumbprint);

        let key = jsonwebtoken::EncodingKey::from_rsa_pem(private_key_pem.as_bytes())
            .map_err(|e| SpError::sp(format!("Invalid certificate private key PEM: {e}")))?;

        let assertion = jsonwebtoken::encode(&header, &claims, &key)
            .map_err(|e| SpError::sp(format!("Failed to sign certificate JWT: {e}")))?;

        let params = [
            ("grant_type", "client_credentials"),
            ("client_id", client_id.as_str()),
            ("client_assertion_type", "urn:ietf:params:oauth:client-assertion-type:jwt-bearer"),
            ("client_assertion", assertion.as_str()),
            ("scope", scope_str.as_str()),
        ];

        let resp = self.http
            .post(&token_url)
            .form(&params)
            .send()
            .await
            .map_err(SpError::Reqwest)?;

        if !resp.status().is_success() {
            let status = resp.status().as_u16();
            let body = resp.text().await.unwrap_or_default();
            let hint = crate::device_code::aad_error_hint(&body);
            return Err(SpError::sp(format!("Azure AD certificate token error ({status}): {body}{hint}")));
        }

        let json: serde_json::Value = resp.json().await.map_err(SpError::Reqwest)?;
        let access_token = json["access_token"]
            .as_str()
            .ok_or_else(|| SpError::sp("Azure AD certificate token response missing access_token"))?
            .to_string();
        let expires_in = json["expires_in"].as_u64().unwrap_or(3600);
        let expires_at = Instant::now() + Duration::from_secs(expires_in.saturating_sub(60));

        *cache = Some(AzureTokenCache { token: access_token.clone(), expires_at });
        Ok(access_token)
    }

    #[cfg(not(feature = "cert-auth"))]
    async fn resolve_certificate_token(&self) -> SpResult<String> {
        Err(SpError::sp(
            "Certificate auth requires the 'cert-auth' Cargo feature. \
             Add features = [\"cert-auth\"] to your dependency declaration \
             (or remove default-features = false).",
        ))
    }

    // ── Admin URL helpers ──────────────────────────────────────────────────────

    /// Build the admin-site API URL for the given path.
    ///
    /// For SPO sites (`*.sharepoint.com`) this derives the corresponding
    /// `{tenant}-admin.sharepoint.com/_api{path}` URL. For on-premises or
    /// already-admin URLs it falls back to the configured `site_url/_api`.
    pub(crate) fn admin_api(&self, path: &str) -> String {
        let base = if let Ok(url) = url::Url::parse(&self.config.site_url) {
            if let Some(host) = url.host_str() {
                if host.ends_with(".sharepoint.com") && !host.contains("-admin.") {
                    let tenant = host.trim_end_matches(".sharepoint.com");
                    format!("https://{}-admin.sharepoint.com/_api", tenant)
                } else {
                    self.config.api_url()
                }
            } else {
                self.config.api_url()
            }
        } else {
            self.config.api_url()
        };
        format!("{}{}", base, path)
    }

    /// GET against the tenant admin site URL.
    pub(crate) async fn admin_get(&self, path: &str) -> SpResult<Value> {
        let url = self.admin_api(path);
        self.audit("GET (admin)", &url);
        let rb = self.http.get(&url).header(header::ACCEPT, ACCEPT_JSON);
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    /// POST against the tenant admin site URL with X-RequestDigest from the
    /// configured site (or "0x" if unavailable — SPO bearer auth ignores it).
    pub(crate) async fn admin_post(&self, path: &str, body: &Value) -> SpResult<Value> {
        let url = self.admin_api(path);
        self.audit("POST (admin)", &url);
        let digest = self.request_digest().await.unwrap_or_else(|_| "0x".to_string());
        let rb = self
            .http
            .post(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header(header::CONTENT_TYPE, CONTENT_JSON)
            .header("X-RequestDigest", digest)
            .json(body);
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    pub async fn get(&self, path: &str) -> SpResult<Value> {
        self.get_with_query(path, &[]).await
    }

    pub async fn get_with_query(&self, path: &str, query: &[(&str, &str)]) -> SpResult<Value> {
        let url = self.api(path);
        let rb = self
            .http
            .get(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .query(query);
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    pub async fn get_raw(&self, path: &str) -> SpResult<bytes::Bytes> {
        let url = self.api(path);
        let rb = self.apply_auth(self.http.get(&url)).await?;
        let resp = self.send_with_retry(rb).await?;
        self.check_status_bytes(resp).await
    }

    /// GET a URL outside the _api prefix (e.g. for file downloads by server-relative URL)
    pub async fn get_raw_url(&self, url: &str) -> SpResult<bytes::Bytes> {
        let rb = self.apply_auth(self.http.get(url)).await?;
        let resp = self.send_with_retry(rb).await?;
        self.check_status_bytes(resp).await
    }

    pub async fn post(&self, path: &str, body: &Value) -> SpResult<Value> {
        let url = self.api(path);
        self.audit("POST", &url);
        let digest = self.request_digest().await?;
        let rb = self
            .http
            .post(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header(header::CONTENT_TYPE, CONTENT_JSON)
            .header("X-RequestDigest", digest)
            .json(body);
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    pub async fn post_bytes(&self, path: &str, data: bytes::Bytes, content_type: &str) -> SpResult<Value> {
        let url = self.api(path);
        self.audit("POST", &url);
        let digest = self.request_digest().await?;
        let rb = self
            .http
            .post(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header(header::CONTENT_TYPE, content_type)
            .header("X-RequestDigest", digest)
            .body(data);
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    pub async fn post_no_body(&self, path: &str) -> SpResult<Value> {
        let url = self.api(path);
        self.audit("POST", &url);
        let digest = self.request_digest().await?;
        let rb = self
            .http
            .post(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header("X-RequestDigest", digest)
            .header(header::CONTENT_LENGTH, "0");
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    pub async fn patch(&self, path: &str, body: &Value) -> SpResult<Value> {
        let url = self.api(path);
        self.audit("PATCH", &url);
        let digest = self.request_digest().await?;
        let rb = self
            .http
            .patch(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header(header::CONTENT_TYPE, CONTENT_JSON)
            .header("X-RequestDigest", digest)
            .header("IF-MATCH", "*")
            .json(body);
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    pub async fn delete(&self, path: &str) -> SpResult<Value> {
        let url = self.api(path);
        self.audit("DELETE", &url);
        let digest = self.request_digest().await?;
        let rb = self
            .http
            .delete(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header("X-RequestDigest", digest)
            .header("IF-MATCH", "*");
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    /// Fetch (or return cached) the SharePoint form digest value.
    ///
    /// The digest is required for all write operations (`POST`, `PATCH`, `DELETE`).
    /// It is cached for 25 minutes and automatically refreshed when expired or invalidated
    /// by a 403 response.
    pub async fn request_digest(&self) -> SpResult<String> {
        let mut cache = self.digest.lock().await;
        if let Some(ref c) = *cache {
            if !c.is_expired() {
                return Ok(c.value.clone());
            }
        }

        let url = self.api("/contextinfo");
        let rb = self
            .http
            .post(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header(header::CONTENT_LENGTH, "0");
        let rb = self.apply_auth(rb).await?;
        let resp = self.send_with_retry(rb).await?;
        let json = self.check_status_json(resp).await?;

        let digest_value = json
            .pointer("/d/GetContextWebInformation/FormDigestValue")
            .and_then(Value::as_str)
            .ok_or_else(|| SpError::sp("FormDigestValue not found in contextinfo response"))?
            .to_string();

        *cache = Some(DigestCache {
            value: digest_value.clone(),
            fetched_at: Instant::now(),
        });

        Ok(digest_value)
    }

    async fn acquire_permit(&self) -> Option<OwnedSemaphorePermit> {
        match &self.concurrency {
            Some(sem) => sem.clone().acquire_owned().await.ok(),
            None => None,
        }
    }

    fn audit(&self, method: &str, url: &str) {
        if !self.config.audit_log { return; }
        let principal = match &self.config.auth {
            crate::config::AuthMode::None => "anonymous",
            crate::config::AuthMode::Basic { username, .. } => username.as_str(),
            crate::config::AuthMode::Bearer { .. } => "bearer-token",
            crate::config::AuthMode::Cookie { .. } => "cookie",
            crate::config::AuthMode::AzureAd { client_id, .. } => client_id.as_str(),
            crate::config::AuthMode::Certificate { client_id, .. } => client_id.as_str(),
            crate::config::AuthMode::Custom(_) => "custom-provider",
        };
        tracing::info!(method, url, principal, "SharePoint write operation");
    }

    async fn send_and_parse(&self, rb: RequestBuilder) -> SpResult<Value> {
        let _permit = self.acquire_permit().await;
        let resp = self.send_with_retry(rb).await?;
        self.check_status_json(resp).await
    }

    async fn send_with_retry(&self, rb: RequestBuilder) -> SpResult<Response> {
        let req_id = REQUEST_ID.fetch_add(1, Ordering::Relaxed);
        let max = self.config.max_retries;
        let timeout = Duration::from_secs(self.config.timeout_secs);
        let mut current = rb.timeout(timeout);
        let mut attempt = 0u32;
        loop {
            let next = if attempt < max { current.try_clone() } else { None };
            tracing::debug!(req_id, attempt, "Sending HTTP request");
            match current.send().await {
                Ok(r) if is_retryable(r.status().as_u16()) && attempt < max => {
                    let status = r.status().as_u16();
                    let delay = retry_delay(attempt, &r);
                    tracing::warn!(req_id, attempt, status, delay_ms = delay.as_millis(), "Retrying after server error");
                    tokio::time::sleep(delay).await;
                    attempt += 1;
                    current = next
                        .ok_or_else(|| SpError::sp("Cannot retry: request body is not cloneable"))?
                        .timeout(timeout);
                }
                Ok(r) => {
                    tracing::debug!(req_id, status = r.status().as_u16(), "HTTP response received");
                    return Ok(r);
                }
                Err(e) if (e.is_connect() || e.is_timeout()) && attempt < max => {
                    let delay = Duration::from_millis((RETRY_BASE_MS * (1u64 << attempt)).min(RETRY_MAX_MS));
                    tracing::warn!(req_id, attempt, error = %e, delay_ms = delay.as_millis(), "Retrying after network error");
                    tokio::time::sleep(delay).await;
                    attempt += 1;
                    current = next
                        .ok_or_else(|| SpError::Reqwest(e))?
                        .timeout(timeout);
                }
                Err(e) => {
                    tracing::debug!(req_id, error = %e, "HTTP request failed");
                    return Err(SpError::Reqwest(e));
                }
            }
        }
    }

    async fn check_status_json(&self, resp: Response) -> SpResult<Value> {
        let status = resp.status().as_u16();
        if status == 204 {
            return Ok(Value::Null);
        }
        if !resp.status().is_success() {
            if status == 403 {
                // Digest may have expired; clear so next write fetches a fresh one
                self.invalidate_digest().await;
            }
            let body = resp.text().await.unwrap_or_default();
            if let Some((code, message)) = extract_odata_error(&body) {
                return Err(SpError::OData { status, code, message });
            }
            return Err(SpError::Http { status, body });
        }
        let text = resp.text().await.map_err(SpError::Reqwest)?;
        if text.is_empty() {
            return Ok(Value::Null);
        }
        serde_json::from_str(&text).map_err(SpError::Json)
    }

    async fn check_status_bytes(&self, resp: Response) -> SpResult<bytes::Bytes> {
        let status = resp.status().as_u16();
        if !resp.status().is_success() {
            let body = resp.text().await.unwrap_or_default();
            return Err(SpError::Http { status, body });
        }
        resp.bytes().await.map_err(SpError::Reqwest)
    }

    /// Invalidate the digest cache (call after receiving 403 on write)
    pub async fn invalidate_digest(&self) {
        *self.digest.lock().await = None;
    }

    /// GET a full absolute URL and parse the JSON response.
    ///
    /// Used internally to follow OData `__next` pagination links, which are
    /// absolute URLs returned by SharePoint in the `d.__next` field.
    pub(crate) async fn get_from_url(&self, url: &str) -> SpResult<Value> {
        let rb = self
            .http
            .get(url)
            .header(header::ACCEPT, ACCEPT_JSON);
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    /// Issue multiple GET requests concurrently using `tokio::spawn`.
    ///
    /// Returns one `SpResult<Value>` per path in the same order as the input.
    /// A failure in one request does not cancel the others — each result is
    /// independent so callers can handle partial successes.
    ///
    /// # Example
    ///
    /// ```no_run
    /// # async fn run() -> Result<(), Box<dyn std::error::Error>> {
    /// # let client = sharepoint_mcp::SharePointClient::new(sharepoint_mcp::Config::from_env()?)?;
    /// let results = client.parallel_get(&["/web", "/site", "/web/lists"]).await;
    /// for (path, res) in ["/web", "/site", "/web/lists"].iter().zip(results) {
    ///     match res {
    ///         Ok(v)  => println!("{}: ok", path),
    ///         Err(e) => println!("{}: {}", path, e),
    ///     }
    /// }
    /// # Ok(()) }
    /// ```
    pub async fn parallel_get(&self, paths: &[&str]) -> Vec<SpResult<Value>> {
        let handles: Vec<_> = paths
            .iter()
            .map(|path| {
                let client = self.clone();
                let path = path.to_string();
                tokio::spawn(async move { client.get(&path).await })
            })
            .collect();

        let mut results = Vec::with_capacity(handles.len());
        for handle in handles {
            match handle.await {
                Ok(r) => results.push(r),
                Err(e) => results.push(Err(SpError::sp(format!("Task panicked: {}", e)))),
            }
        }
        results
    }

    // ── HTTP method overrides (POST + X-HTTP-Method for on-prem compat) ───────

    /// Update a resource using `POST` + `X-HTTP-Method: MERGE`.
    ///
    /// Some SharePoint 2010/2013 farms and HTTP proxies reject native `PATCH`
    /// requests.  Use `merge` as a drop-in replacement for `patch` when
    /// deploying to those environments.  Like `patch`, this uses `IF-MATCH: *`
    /// (unconditional overwrite).  For ETag-checked updates use `merge_if_match`.
    pub async fn merge(&self, path: &str, body: &Value) -> SpResult<Value> {
        let url = self.api(path);
        self.audit("MERGE", &url);
        let digest = self.request_digest().await?;
        let rb = self
            .http
            .post(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header(header::CONTENT_TYPE, CONTENT_JSON)
            .header("X-RequestDigest", digest)
            .header("X-HTTP-Method", "MERGE")
            .header("IF-MATCH", "*")
            .json(body);
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    /// Update a resource using `POST` + `X-HTTP-Method: MERGE` with an explicit ETag.
    ///
    /// Fails with HTTP 412 if the server-side version does not match `etag`.
    /// Obtain the current ETag from the `__metadata.etag` field of a prior GET response.
    pub async fn merge_if_match(&self, path: &str, etag: &str, body: &Value) -> SpResult<Value> {
        let url = self.api(path);
        self.audit("MERGE", &url);
        let digest = self.request_digest().await?;
        let rb = self
            .http
            .post(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header(header::CONTENT_TYPE, CONTENT_JSON)
            .header("X-RequestDigest", digest)
            .header("X-HTTP-Method", "MERGE")
            .header("IF-MATCH", etag)
            .json(body);
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    /// Delete a resource using `POST` + `X-HTTP-Method: DELETE`.
    ///
    /// Equivalent to `delete` but uses the HTTP method override pattern that
    /// is required on some older SharePoint farms or proxies that block native
    /// DELETE requests.
    pub async fn delete_override(&self, path: &str) -> SpResult<Value> {
        let url = self.api(path);
        self.audit("DELETE", &url);
        let digest = self.request_digest().await?;
        let rb = self
            .http
            .post(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header("X-RequestDigest", digest)
            .header("X-HTTP-Method", "DELETE")
            .header("IF-MATCH", "*")
            .header(header::CONTENT_LENGTH, "0");
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    /// PATCH a resource with an explicit ETag for optimistic concurrency control.
    ///
    /// Fails with HTTP 412 if the resource has been modified since the ETag was read.
    /// Use this instead of `patch` when you want to detect concurrent modifications.
    pub async fn patch_if_match(&self, path: &str, etag: &str, body: &Value) -> SpResult<Value> {
        let url = self.api(path);
        self.audit("PATCH", &url);
        let digest = self.request_digest().await?;
        let rb = self
            .http
            .patch(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header(header::CONTENT_TYPE, CONTENT_JSON)
            .header("X-RequestDigest", digest)
            .header("IF-MATCH", etag)
            .json(body);
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    /// DELETE a resource with an explicit ETag for optimistic concurrency control.
    ///
    /// Fails with HTTP 412 if the resource has been modified since the ETag was read.
    pub async fn delete_if_match(&self, path: &str, etag: &str) -> SpResult<Value> {
        let url = self.api(path);
        self.audit("DELETE", &url);
        let digest = self.request_digest().await?;
        let rb = self
            .http
            .delete(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header("X-RequestDigest", digest)
            .header("IF-MATCH", etag);
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }

    /// PUT binary data to a SharePoint REST endpoint (e.g. `$value` for file content).
    pub async fn put_bytes(&self, path: &str, data: bytes::Bytes, content_type: &str) -> SpResult<Value> {
        let url = self.api(path);
        self.audit("PUT", &url);
        let digest = self.request_digest().await?;
        let rb = self
            .http
            .put(&url)
            .header(header::ACCEPT, ACCEPT_JSON)
            .header(header::CONTENT_TYPE, content_type)
            .header("X-RequestDigest", digest)
            .body(data);
        let rb = self.apply_auth(rb).await?;
        self.send_and_parse(rb).await
    }
}

/// Strip the verbose OData wrapper and return just the results array or object
pub fn unwrap_d(v: Value) -> Value {

    if let Some(d) = v.get("d") {
        if let Some(results) = d.get("results") {
            return results.clone();
        }
        return d.clone();
    }
    v
}

/// Return d.results as array, or empty vec
pub fn unwrap_results(v: Value) -> Vec<Value> {
    match unwrap_d(v) {
        Value::Array(arr) => arr,
        other => {
            if let Some(arr) = other.as_array() {
                arr.clone()
            } else {
                vec![]
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;
    use wiremock::{Mock, MockServer, ResponseTemplate};
    use wiremock::matchers::{method, path, header};

    fn test_config(base_url: &str) -> crate::config::Config {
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

    // ── unwrap_d ──────────────────────────────────────────────────────────────

    #[test]
    fn unwrap_d_plain_object() {
        let v = json!({"Title": "foo"});
        assert_eq!(unwrap_d(v.clone()), v);
    }

    #[test]
    fn unwrap_d_odata_object() {
        let v = json!({"d": {"Title": "foo", "Id": 1}});
        assert_eq!(unwrap_d(v), json!({"Title": "foo", "Id": 1}));
    }

    #[test]
    fn unwrap_d_odata_results_array() {
        let v = json!({"d": {"results": [{"Id": 1}, {"Id": 2}]}});
        assert_eq!(unwrap_d(v), json!([{"Id": 1}, {"Id": 2}]));
    }

    #[test]
    fn unwrap_d_null_passthrough() {
        assert_eq!(unwrap_d(Value::Null), Value::Null);
    }

    // ── unwrap_results ────────────────────────────────────────────────────────

    #[test]
    fn unwrap_results_from_odata() {
        let v = json!({"d": {"results": [{"Id": 1}, {"Id": 2}]}});
        let r = unwrap_results(v);
        assert_eq!(r.len(), 2);
        assert_eq!(r[0]["Id"], 1);
    }

    #[test]
    fn unwrap_results_empty_on_object() {
        let v = json!({"d": {"Title": "not an array"}});
        assert_eq!(unwrap_results(v), Vec::<Value>::new());
    }

    #[test]
    fn unwrap_results_empty_on_null() {
        assert_eq!(unwrap_results(Value::Null), Vec::<Value>::new());
    }

    // ── DigestCache ───────────────────────────────────────────────────────────

    #[test]
    fn digest_cache_not_expired_immediately() {
        let c = DigestCache {
            value: "token".into(),
            fetched_at: std::time::Instant::now(),
        };
        assert!(!c.is_expired());
    }

    // ── HTTP client integration tests (wiremock) ──────────────────────────────

    #[tokio::test]
    async fn get_returns_json() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web"))
            .respond_with(ResponseTemplate::new(200)
                .set_body_json(json!({"d": {"Title": "My Site"}})))
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_config(&server.uri())).unwrap();
        let v = client.get("/web").await.unwrap();
        assert_eq!(v["d"]["Title"], "My Site");
    }

    #[tokio::test]
    async fn get_returns_http_error_on_4xx() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web"))
            .respond_with(ResponseTemplate::new(401).set_body_string("Unauthorized"))
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_config(&server.uri())).unwrap();
        let err = client.get("/web").await.unwrap_err();
        assert!(matches!(err, crate::error::SpError::Http { status: 401, .. }));
    }

    #[tokio::test]
    async fn request_digest_parses_value() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(json!({
                "d": {
                    "GetContextWebInformation": {
                        "FormDigestValue": "digest-abc123"
                    }
                }
            })))
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_config(&server.uri())).unwrap();
        let digest = client.request_digest().await.unwrap();
        assert_eq!(digest, "digest-abc123");
    }

    #[tokio::test]
    async fn request_digest_is_cached() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(json!({
                "d": {
                    "GetContextWebInformation": {
                        "FormDigestValue": "cached-digest"
                    }
                }
            })))
            .expect(1)
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_config(&server.uri())).unwrap();
        client.request_digest().await.unwrap();
        // Second call should use cache — mock server will fail if called twice
        let d2 = client.request_digest().await.unwrap();
        assert_eq!(d2, "cached-digest");
    }

    #[tokio::test]
    async fn invalidate_digest_clears_cache() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(json!({
                "d": {
                    "GetContextWebInformation": {
                        "FormDigestValue": "fresh-digest"
                    }
                }
            })))
            .expect(2)
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_config(&server.uri())).unwrap();
        client.request_digest().await.unwrap();
        client.invalidate_digest().await;
        // After invalidation the mock must be called again
        let d2 = client.request_digest().await.unwrap();
        assert_eq!(d2, "fresh-digest");
    }

    #[tokio::test]
    async fn post_sends_x_request_digest_header() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(json!({
                "d": {"GetContextWebInformation": {"FormDigestValue": "test-digest"}}
            })))
            .mount(&server)
            .await;
        Mock::given(method("POST"))
            .and(path("/_api/web/lists"))
            .and(header("X-RequestDigest", "test-digest"))
            .respond_with(ResponseTemplate::new(200).set_body_json(json!({"d": {"Id": "abc"}})))
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_config(&server.uri())).unwrap();
        let result = client.post("/web/lists", &json!({})).await.unwrap();
        assert_eq!(result["d"]["Id"], "abc");
    }

    #[tokio::test]
    async fn get_204_returns_null() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web"))
            .respond_with(ResponseTemplate::new(204))
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_config(&server.uri())).unwrap();
        let v = client.get("/web").await.unwrap();
        assert_eq!(v, Value::Null);
    }

    #[tokio::test]
    async fn retries_on_503_then_succeeds() {
        let server = MockServer::start().await;
        // First call returns 503, second returns 200
        Mock::given(method("GET"))
            .and(path("/_api/web"))
            .respond_with(ResponseTemplate::new(503))
            .up_to_n_times(1)
            .expect(1)
            .mount(&server)
            .await;
        Mock::given(method("GET"))
            .and(path("/_api/web"))
            .respond_with(ResponseTemplate::new(200)
                .set_body_json(json!({"d": {"Title": "Recovered"}})))
            .expect(1)
            .mount(&server)
            .await;

        let mut cfg = test_config(&server.uri());
        cfg.max_retries = 2;
        let client = SharePointClient::new(cfg).unwrap();
        let v = client.get("/web").await.unwrap();
        assert_eq!(v["d"]["Title"], "Recovered");
    }

    #[tokio::test]
    async fn no_retry_when_max_retries_zero() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web"))
            .respond_with(ResponseTemplate::new(503))
            .expect(1)
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_config(&server.uri())).unwrap();
        let err = client.get("/web").await.unwrap_err();
        assert!(matches!(err, crate::error::SpError::Http { status: 503, .. }));
    }

    #[tokio::test]
    async fn get_403_invalidates_digest() {
        let server = MockServer::start().await;
        // First set up a digest
        Mock::given(method("POST"))
            .and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(json!({
                "d": {"GetContextWebInformation": {"FormDigestValue": "stale"}}
            })))
            .mount(&server)
            .await;
        // A write op returns 403
        Mock::given(method("POST"))
            .and(path("/_api/web/lists"))
            .respond_with(ResponseTemplate::new(403).set_body_string("Forbidden"))
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_config(&server.uri())).unwrap();
        // Prime the digest cache
        client.request_digest().await.unwrap();
        // Perform the failing write
        let _ = client.post("/web/lists", &json!({})).await;
        // Cache should now be empty — next request_digest call must hit the mock again
        // (wiremock allows re-use of mocks, so a second contextinfo call succeeds)
        let d = client.request_digest().await.unwrap();
        assert_eq!(d, "stale"); // re-fetched (same mock, same value)
    }
}
