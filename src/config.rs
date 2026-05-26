use std::sync::Arc;

use crate::error::SpResult;

/// A pluggable async token provider. Implement this trait to use a custom
/// authentication flow (e.g. MSAL, device code, certificate, or cached tokens).
///
/// The client calls [`get_token`](TokenProvider::get_token) before each request.
/// Your implementation is responsible for caching and refreshing the token.
///
/// # Example
///
/// ```no_run
/// use sharepoint_mcp::{TokenProvider, SpResult};
/// use std::pin::Pin;
/// use std::future::Future;
///
/// struct MyProvider;
///
/// impl TokenProvider for MyProvider {
///     fn get_token(&self) -> Pin<Box<dyn Future<Output = SpResult<String>> + Send + '_>> {
///         Box::pin(async { Ok("my-cached-token".into()) })
///     }
/// }
/// ```
pub trait TokenProvider: Send + Sync {
    fn get_token(&self) -> std::pin::Pin<Box<dyn std::future::Future<Output = SpResult<String>> + Send + '_>>;
}

/// Authentication method for the SharePoint REST API client.
///
/// Set exactly one variant. If multiple credentials are present in the environment,
/// priority order is: Bearer → Cookie → Basic → Certificate/AzureAd (TENANT_ID present) → None.
/// When `SHAREPOINT_TENANT_ID` is set, certificate auth is selected if
/// `SHAREPOINT_CERTIFICATE_PEM` or `SHAREPOINT_CERTIFICATE_PATH` is also present;
/// otherwise client-secret (`AzureAd`) is used.
///
/// # NTLM / Windows Integrated Authentication
///
/// Native NTLM is not built in because `reqwest` does not include NTLM by default
/// and platform SSPI requires OS-specific bindings. Options:
///
/// 1. **[`AuthMode::Basic`]** — works if the IIS site has Basic auth enabled.
/// 2. **[`AuthMode::Cookie`]** — authenticate externally (browser, MSAL.NET) and
///    pass the resulting `FedAuth` / `rtFa` cookie string.
/// 3. **[`AuthMode::Custom`]** — implement [`TokenProvider`] backed by the `windows`
///    crate's SSPI bindings (Windows only) or the `reqwest-ntlm` community crate.
#[derive(Clone)]
pub enum AuthMode {
    /// No authentication — suitable for sites with anonymous access or for testing.
    None,
    /// HTTP Basic authentication (forms-based on SharePoint On-Premises).
    Basic { username: String, password: String },
    /// Static OAuth2 / bearer token. The token is sent as-is and never refreshed.
    Bearer { token: String },
    /// Cookie-based authentication. Provide the full `Cookie` header value,
    /// e.g. `"FedAuth=abc123; rtFa=xyz"`.
    Cookie { value: String },
    /// Azure AD application identity (client credentials — client secret flow).
    ///
    /// Tokens are fetched automatically and cached until 60 seconds before expiry.
    /// Requires an app registration with `Sites.Selected` (or broader) permission
    /// and admin consent.
    AzureAd {
        /// Azure AD tenant ID (GUID or primary domain, e.g. `contoso.onmicrosoft.com`).
        tenant_id: String,
        /// App registration client ID.
        client_id: String,
        /// App registration client secret.
        client_secret: String,
        /// Authority base URL. Defaults to `https://login.microsoftonline.com`.
        /// Override for national clouds (GCC High: `…microsoftonline.us`,
        /// China: `…chinacloudapi.cn`).
        authority: Option<String>,
        /// OAuth2 scope. Defaults to `{scheme}://{host}/.default` derived from `site_url`.
        scope: Option<String>,
    },
    /// Azure AD application identity (client credentials — certificate assertion flow).
    ///
    /// Signs a short-lived RS256 JWT with an RSA private key instead of sending a
    /// client secret. Preferred for production: rotating certificates is safer than
    /// rotating secrets, and certificates are never transmitted over the wire.
    ///
    /// Requires the `cert-auth` Cargo feature (enabled by default).
    ///
    /// # Preparing the thumbprint (`certificate_thumbprint` / `x5t`)
    ///
    /// Compute the SHA-1 fingerprint of the **DER-encoded** certificate, then
    /// base64url-encode (no padding) the raw bytes:
    ///
    /// ```sh
    /// openssl x509 -in cert.pem -outform DER | openssl dgst -sha1 -binary | base64 | tr '+/' '-_' | tr -d '='
    /// ```
    Certificate {
        /// Azure AD tenant ID.
        tenant_id: String,
        /// App registration client ID.
        client_id: String,
        /// PEM-encoded RSA private key (PKCS#1 `BEGIN RSA PRIVATE KEY` or
        /// PKCS#8 `BEGIN PRIVATE KEY` format).
        private_key_pem: String,
        /// SHA-1 thumbprint of the certificate, base64url-encoded without padding
        /// (the `x5t` JWT header claim).
        certificate_thumbprint: String,
        /// Authority base URL (same as [`AzureAd`](AuthMode::AzureAd)).
        authority: Option<String>,
        /// OAuth2 scope (same as [`AzureAd`](AuthMode::AzureAd)).
        scope: Option<String>,
    },
    /// Custom async token provider. The client calls [`TokenProvider::get_token`] before
    /// every request. Your implementation controls caching, refresh, and persistence.
    Custom(Arc<dyn TokenProvider>),
}

impl std::fmt::Debug for AuthMode {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::None => write!(f, "None"),
            Self::Basic { username, .. } => write!(f, "Basic {{ username: {username:?}, .. }}"),
            Self::Bearer { .. } => write!(f, "Bearer {{ .. }}"),
            Self::Cookie { .. } => write!(f, "Cookie {{ .. }}"),
            Self::AzureAd { tenant_id, client_id, .. } => {
                write!(f, "AzureAd {{ tenant_id: {tenant_id:?}, client_id: {client_id:?}, .. }}")
            }
            Self::Certificate { tenant_id, client_id, .. } => {
                write!(f, "Certificate {{ tenant_id: {tenant_id:?}, client_id: {client_id:?}, .. }}")
            }
            Self::Custom(_) => write!(f, "Custom(..)"),
        }
    }
}

/// Connection configuration for [`SharePointClient`](crate::SharePointClient).
///
/// Construct directly or load from environment variables with [`Config::from_env`].
///
/// # Environment variables
///
/// | Variable | Field / Auth | Default |
/// |----------|-------------|---------|
/// | `SHAREPOINT_URL` | `site_url` | *(required)* |
/// | `SHAREPOINT_TOKEN` | Bearer auth | — |
/// | `SHAREPOINT_COOKIE` | Cookie auth | — |
/// | `SHAREPOINT_USERNAME` | Basic auth username | — |
/// | `SHAREPOINT_PASSWORD` | Basic auth password | — |
/// | `SHAREPOINT_TENANT_ID` | AzureAd / Certificate tenant ID | — |
/// | `SHAREPOINT_CLIENT_ID` | AzureAd / Certificate client ID | — |
/// | `SHAREPOINT_CLIENT_SECRET` | AzureAd client secret | — |
/// | `SHAREPOINT_CERTIFICATE_PEM` | Certificate: PEM key (inline) | — |
/// | `SHAREPOINT_CERTIFICATE_PATH` | Certificate: path to PEM key file | — |
/// | `SHAREPOINT_CERTIFICATE_THUMBPRINT` | Certificate: x5t (base64url SHA-1) | — |
/// | `SHAREPOINT_AUTHORITY` | Azure AD authority URL | `https://login.microsoftonline.com` |
/// | `SHAREPOINT_SCOPE` | OAuth2 scope | `{scheme}://{host}/.default` |
/// | `SHAREPOINT_TLS_INSECURE` | `tls_accept_invalid` | `false` |
/// | `SHAREPOINT_TIMEOUT_SECS` | `timeout_secs` | `30` |
/// | `SHAREPOINT_READ_ONLY` | `read_only` | `false` |
/// | `SHAREPOINT_MAX_RETRIES` | `max_retries` | `3` |
/// | `SHAREPOINT_MAX_CONCURRENT` | `max_concurrent` | `0` (unlimited) |
/// | `SHAREPOINT_AUDIT_LOG` | `audit_log` | `false` |
/// | `SHAREPOINT_MAX_CONNECTIONS` | `max_connections` | `0` (reqwest default) |
/// | `SHAREPOINT_KEEP_ALIVE_SECS` | `keep_alive_secs` | `90` |
#[derive(Debug, Clone)]
pub struct Config {
    /// Base URL of the SharePoint site, e.g. `http://sp.company.com/sites/mysite`.
    /// Trailing slash is stripped automatically.
    pub site_url: String,
    /// Authentication method. See [`AuthMode`].
    pub auth: AuthMode,
    /// Accept self-signed or invalid TLS certificates.
    /// Set to `true` for on-premises deployments with internal CAs.
    pub tls_accept_invalid: bool,
    /// Per-request HTTP timeout in seconds. Default: 30.
    pub timeout_secs: u64,
    /// When `true`, all create/update/delete operations are blocked before any HTTP call is made.
    /// The caller receives a clear error message. Does not affect read operations.
    pub read_only: bool,
    /// Maximum number of retry attempts on 429/502/503/504 and network errors.
    /// Retries use exponential backoff (500 ms base, capped at 30 s).
    /// Set to `0` to disable retries entirely. Default: 3.
    pub max_retries: u32,
    /// Maximum number of concurrent HTTP requests to the SharePoint host.
    /// A semaphore with this many permits is created when the client is built.
    /// Set to `0` (the default) for no concurrency limit.
    pub max_concurrent: usize,
    /// When `true`, every write operation (POST/PATCH/DELETE) is logged at INFO level
    /// with the HTTP method, path, and a truncated representation of the auth principal.
    /// Useful for compliance auditing in production environments.
    pub audit_log: bool,
    /// Maximum number of idle connections kept alive per host in the connection pool.
    /// Maps to `reqwest::ClientBuilder::pool_max_idle_per_host`. Set to `0` (the default)
    /// to use reqwest's default behaviour (unlimited idle connections per host).
    /// Reducing this (e.g. to `4`) lowers the file-descriptor footprint on idle clients.
    pub max_connections: usize,
    /// TCP keep-alive interval in seconds. Set to `0` to disable TCP keep-alive entirely.
    /// Default is `90` seconds — appropriate for most on-premises and Online deployments.
    /// Increase this if you see idle connections being silently dropped by network equipment.
    pub keep_alive_secs: u64,
}

impl Config {
    /// Load configuration from environment variables.
    ///
    /// `SHAREPOINT_URL` is required; all other variables are optional.
    /// Returns [`SpError::SharePoint`](crate::SpError) if `SHAREPOINT_URL` is not set.
    pub fn from_env() -> SpResult<Self> {
        let site_url = std::env::var("SHAREPOINT_URL")
            .map_err(|_| crate::error::SpError::sp("SHAREPOINT_URL environment variable is required"))?
            .trim_end_matches('/')
            .to_string();

        let auth = if let Ok(token) = std::env::var("SHAREPOINT_TOKEN") {
            AuthMode::Bearer { token }
        } else if let Ok(cookie) = std::env::var("SHAREPOINT_COOKIE") {
            AuthMode::Cookie { value: cookie }
        } else if let Ok(username) = std::env::var("SHAREPOINT_USERNAME") {
            let password = std::env::var("SHAREPOINT_PASSWORD").unwrap_or_default();
            AuthMode::Basic { username, password }
        } else if let Ok(tenant_id) = std::env::var("SHAREPOINT_TENANT_ID") {
            let client_id = std::env::var("SHAREPOINT_CLIENT_ID")
                .map_err(|_| crate::error::SpError::sp("SHAREPOINT_CLIENT_ID is required when SHAREPOINT_TENANT_ID is set"))?;
            let authority = std::env::var("SHAREPOINT_AUTHORITY").ok();
            let scope = std::env::var("SHAREPOINT_SCOPE").ok();

            // Certificate auth: triggered by SHAREPOINT_CERTIFICATE_PEM (inline) or
            // SHAREPOINT_CERTIFICATE_PATH (path to a PEM file).
            let cert_pem = std::env::var("SHAREPOINT_CERTIFICATE_PEM").ok()
                .or_else(|| {
                    std::env::var("SHAREPOINT_CERTIFICATE_PATH").ok()
                        .and_then(|p| std::fs::read_to_string(p).ok())
                });

            if let Some(private_key_pem) = cert_pem {
                let certificate_thumbprint = std::env::var("SHAREPOINT_CERTIFICATE_THUMBPRINT")
                    .map_err(|_| crate::error::SpError::sp(
                        "SHAREPOINT_CERTIFICATE_THUMBPRINT is required for certificate auth \
                         (base64url-encoded SHA-1 of the DER certificate)"
                    ))?;
                AuthMode::Certificate { tenant_id, client_id, private_key_pem, certificate_thumbprint, authority, scope }
            } else {
                let client_secret = std::env::var("SHAREPOINT_CLIENT_SECRET")
                    .map_err(|_| crate::error::SpError::sp(
                        "SHAREPOINT_CLIENT_SECRET is required when SHAREPOINT_TENANT_ID is set \
                         (or set SHAREPOINT_CERTIFICATE_PEM / SHAREPOINT_CERTIFICATE_PATH for certificate auth)"
                    ))?;
                AuthMode::AzureAd { tenant_id, client_id, client_secret, authority, scope }
            }
        } else {
            AuthMode::None
        };

        let tls_accept_invalid = std::env::var("SHAREPOINT_TLS_INSECURE")
            .map(|v| v == "1" || v.to_lowercase() == "true")
            .unwrap_or(false);

        let timeout_secs = std::env::var("SHAREPOINT_TIMEOUT_SECS")
            .ok()
            .and_then(|v| v.parse().ok())
            .unwrap_or(30);

        let read_only = std::env::var("SHAREPOINT_READ_ONLY")
            .map(|v| v == "1" || v.to_lowercase() == "true")
            .unwrap_or(false);

        let max_retries = std::env::var("SHAREPOINT_MAX_RETRIES")
            .ok()
            .and_then(|v| v.parse().ok())
            .unwrap_or(3);

        let max_concurrent = std::env::var("SHAREPOINT_MAX_CONCURRENT")
            .ok()
            .and_then(|v| v.parse().ok())
            .unwrap_or(0);

        let audit_log = std::env::var("SHAREPOINT_AUDIT_LOG")
            .map(|v| v == "1" || v.to_lowercase() == "true")
            .unwrap_or(false);

        let max_connections = std::env::var("SHAREPOINT_MAX_CONNECTIONS")
            .ok()
            .and_then(|v| v.parse().ok())
            .unwrap_or(0);

        let keep_alive_secs = std::env::var("SHAREPOINT_KEEP_ALIVE_SECS")
            .ok()
            .and_then(|v| v.parse().ok())
            .unwrap_or(90);

        Ok(Self {
            site_url,
            auth,
            tls_accept_invalid,
            timeout_secs,
            read_only,
            max_retries,
            max_concurrent,
            audit_log,
            max_connections,
            keep_alive_secs,
        })
    }

    /// Returns the base URL for `/_api` requests, e.g. `http://sp.company.com/sites/mysite/_api`.
    pub fn api_url(&self) -> String {
        format!("{}/_api", self.site_url)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::sync::{Mutex, OnceLock};

    static ENV_LOCK: OnceLock<Mutex<()>> = OnceLock::new();

    fn with_env<F: FnOnce()>(f: F) {
        let _guard = ENV_LOCK.get_or_init(|| Mutex::new(())).lock().unwrap();
        clear_env();
        f();
        clear_env();
    }

    fn clear_env() {
        for key in &[
            "SHAREPOINT_URL", "SHAREPOINT_TOKEN", "SHAREPOINT_COOKIE",
            "SHAREPOINT_USERNAME", "SHAREPOINT_PASSWORD",
            "SHAREPOINT_TENANT_ID", "SHAREPOINT_CLIENT_ID", "SHAREPOINT_CLIENT_SECRET",
            "SHAREPOINT_CERTIFICATE_PEM", "SHAREPOINT_CERTIFICATE_PATH",
            "SHAREPOINT_CERTIFICATE_THUMBPRINT",
            "SHAREPOINT_AUTHORITY", "SHAREPOINT_SCOPE",
            "SHAREPOINT_TLS_INSECURE", "SHAREPOINT_TIMEOUT_SECS",
            "SHAREPOINT_READ_ONLY", "SHAREPOINT_MAX_RETRIES",
        ] {
            std::env::remove_var(key);
        }
    }

    #[test]
    fn from_env_requires_url() {
        with_env(|| {
            assert!(Config::from_env().is_err());
        });
    }

    #[test]
    fn from_env_basic_url() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com/sites/test");
            let cfg = Config::from_env().unwrap();
            assert_eq!(cfg.site_url, "http://sp.example.com/sites/test");
            assert!(!cfg.read_only);
        });
    }

    #[test]
    fn from_env_strips_trailing_slash() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com/sites/test/");
            let cfg = Config::from_env().unwrap();
            assert_eq!(cfg.site_url, "http://sp.example.com/sites/test");
        });
    }

    #[test]
    fn from_env_bearer_auth() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_TOKEN", "mytoken");
            let cfg = Config::from_env().unwrap();
            assert!(matches!(cfg.auth, AuthMode::Bearer { token } if token == "mytoken"));
        });
    }

    #[test]
    fn from_env_basic_auth() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_USERNAME", "domain\\user");
            std::env::set_var("SHAREPOINT_PASSWORD", "secret");
            let cfg = Config::from_env().unwrap();
            assert!(matches!(&cfg.auth, AuthMode::Basic { username, password }
                if username == "domain\\user" && password == "secret"));
        });
    }

    #[test]
    fn from_env_cookie_auth() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_COOKIE", "FedAuth=abc123");
            let cfg = Config::from_env().unwrap();
            assert!(matches!(&cfg.auth, AuthMode::Cookie { value } if value == "FedAuth=abc123"));
        });
    }

    #[test]
    fn from_env_read_only_true_string() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_READ_ONLY", "true");
            assert!(Config::from_env().unwrap().read_only);
        });
    }

    #[test]
    fn from_env_read_only_true_one() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_READ_ONLY", "1");
            assert!(Config::from_env().unwrap().read_only);
        });
    }

    #[test]
    fn from_env_read_only_false_by_default() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            assert!(!Config::from_env().unwrap().read_only);
        });
    }

    #[test]
    fn api_url_appends_api() {
        let cfg = Config {
            site_url: "http://sp.example.com/sites/test".into(),
            auth: AuthMode::None,
            tls_accept_invalid: false,
            timeout_secs: 30,
            read_only: false,
            max_retries: 0,
            max_concurrent: 0,
            audit_log: false,
            max_connections: 0,
            keep_alive_secs: 90,
        };
        assert_eq!(cfg.api_url(), "http://sp.example.com/sites/test/_api");
    }

    #[test]
    fn from_env_azure_ad_auth() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_TENANT_ID", "my-tenant");
            std::env::set_var("SHAREPOINT_CLIENT_ID", "my-client");
            std::env::set_var("SHAREPOINT_CLIENT_SECRET", "my-secret");
            let cfg = Config::from_env().unwrap();
            assert!(matches!(&cfg.auth, AuthMode::AzureAd {
                tenant_id, client_id, client_secret, authority, scope
            } if tenant_id == "my-tenant"
                && client_id == "my-client"
                && client_secret == "my-secret"
                && authority.is_none()
                && scope.is_none()));
        });
    }

    #[test]
    fn from_env_azure_ad_with_authority_and_scope() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_TENANT_ID", "my-tenant");
            std::env::set_var("SHAREPOINT_CLIENT_ID", "my-client");
            std::env::set_var("SHAREPOINT_CLIENT_SECRET", "my-secret");
            std::env::set_var("SHAREPOINT_AUTHORITY", "https://login.microsoftonline.us");
            std::env::set_var("SHAREPOINT_SCOPE", "https://sp.example.com/.default");
            let cfg = Config::from_env().unwrap();
            assert!(matches!(&cfg.auth, AuthMode::AzureAd { authority, scope, .. }
                if authority.as_deref() == Some("https://login.microsoftonline.us")
                && scope.as_deref() == Some("https://sp.example.com/.default")));
        });
    }

    #[test]
    fn from_env_azure_ad_missing_client_id_errors() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_TENANT_ID", "my-tenant");
            // CLIENT_ID intentionally absent
            std::env::set_var("SHAREPOINT_CLIENT_SECRET", "my-secret");
            assert!(Config::from_env().is_err());
        });
    }

    #[test]
    fn from_env_bearer_takes_priority_over_azure_ad() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_TOKEN", "explicit-token");
            std::env::set_var("SHAREPOINT_TENANT_ID", "my-tenant");
            std::env::set_var("SHAREPOINT_CLIENT_ID", "my-client");
            std::env::set_var("SHAREPOINT_CLIENT_SECRET", "my-secret");
            let cfg = Config::from_env().unwrap();
            assert!(matches!(cfg.auth, AuthMode::Bearer { .. }));
        });
    }

    #[test]
    fn from_env_certificate_auth() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_TENANT_ID", "tenant-xyz");
            std::env::set_var("SHAREPOINT_CLIENT_ID", "client-abc");
            std::env::set_var("SHAREPOINT_CERTIFICATE_PEM", "-----BEGIN PRIVATE KEY-----\ntest\n-----END PRIVATE KEY-----");
            std::env::set_var("SHAREPOINT_CERTIFICATE_THUMBPRINT", "AABBCC==");
            let cfg = Config::from_env().unwrap();
            assert!(matches!(&cfg.auth, AuthMode::Certificate {
                tenant_id, client_id, certificate_thumbprint, ..
            } if tenant_id == "tenant-xyz"
                && client_id == "client-abc"
                && certificate_thumbprint == "AABBCC=="));
        });
    }

    #[test]
    fn from_env_certificate_missing_thumbprint_errors() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_TENANT_ID", "tenant-xyz");
            std::env::set_var("SHAREPOINT_CLIENT_ID", "client-abc");
            std::env::set_var("SHAREPOINT_CERTIFICATE_PEM", "-----BEGIN PRIVATE KEY-----\ntest\n-----END PRIVATE KEY-----");
            // thumbprint intentionally absent
            let err = Config::from_env().unwrap_err();
            assert!(err.to_string().contains("THUMBPRINT"));
        });
    }

    #[test]
    fn from_env_certificate_takes_priority_over_secret() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_TENANT_ID", "tenant-xyz");
            std::env::set_var("SHAREPOINT_CLIENT_ID", "client-abc");
            std::env::set_var("SHAREPOINT_CLIENT_SECRET", "my-secret");
            std::env::set_var("SHAREPOINT_CERTIFICATE_PEM", "-----BEGIN PRIVATE KEY-----\ntest\n-----END PRIVATE KEY-----");
            std::env::set_var("SHAREPOINT_CERTIFICATE_THUMBPRINT", "AABBCC==");
            let cfg = Config::from_env().unwrap();
            assert!(matches!(cfg.auth, AuthMode::Certificate { .. }));
        });
    }

    #[test]
    fn from_env_pool_defaults() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            let cfg = Config::from_env().unwrap();
            assert_eq!(cfg.max_connections, 0);
            assert_eq!(cfg.keep_alive_secs, 90);
        });
    }

    #[test]
    fn from_env_pool_tuning() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_MAX_CONNECTIONS", "8");
            std::env::set_var("SHAREPOINT_KEEP_ALIVE_SECS", "30");
            let cfg = Config::from_env().unwrap();
            assert_eq!(cfg.max_connections, 8);
            assert_eq!(cfg.keep_alive_secs, 30);
        });
    }

    #[test]
    fn from_env_azure_ad_missing_secret_errors_with_hint() {
        with_env(|| {
            std::env::set_var("SHAREPOINT_URL", "http://sp.example.com");
            std::env::set_var("SHAREPOINT_TENANT_ID", "my-tenant");
            std::env::set_var("SHAREPOINT_CLIENT_ID", "my-client");
            // Neither secret nor certificate PEM present
            let err = Config::from_env().unwrap_err();
            let msg = err.to_string();
            assert!(msg.contains("CLIENT_SECRET") || msg.contains("CERTIFICATE"));
        });
    }
}
