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
/// priority order is: Bearer → Cookie → AzureAd → Basic → None.
#[derive(Clone)]
pub enum AuthMode {
    /// No authentication — suitable for sites with anonymous access or for testing.
    None,
    /// HTTP Basic authentication (NTLM or forms-based on SharePoint on-premises).
    Basic { username: String, password: String },
    /// Static OAuth2 / bearer token. The token is sent as-is and never refreshed.
    Bearer { token: String },
    /// Cookie-based authentication. Provide the full `Cookie` header value,
    /// e.g. `"FedAuth=abc123; rtFa=xyz"`.
    Cookie { value: String },
    /// Azure AD application identity (client credentials flow). Tokens are fetched
    /// automatically and cached until 60 seconds before expiry.
    ///
    /// Requires an app registration with SharePoint `Sites.Selected` (or broader)
    /// application permission and admin consent.
    AzureAd {
        /// Azure AD tenant ID (a GUID or primary domain, e.g. `contoso.onmicrosoft.com`).
        tenant_id: String,
        /// App registration client ID.
        client_id: String,
        /// App registration client secret.
        client_secret: String,
        /// Azure AD authority base URL. Defaults to `https://login.microsoftonline.com`.
        /// Override for national clouds:
        /// - GCC High / DoD: `https://login.microsoftonline.us`
        /// - China: `https://login.chinacloudapi.cn`
        authority: Option<String>,
        /// OAuth2 scope. Defaults to `{scheme}://{host}/.default` derived from `site_url`.
        /// Override if your SharePoint URL doesn't match the registered app's audience.
        scope: Option<String>,
    },
    /// Custom async token provider. The client calls [`TokenProvider::get_token`] before
    /// every request. Your implementation controls caching and refresh.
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
/// | Variable | Field | Default |
/// |----------|-------|---------|
/// | `SHAREPOINT_URL` | `site_url` | *(required)* |
/// | `SHAREPOINT_TOKEN` | Bearer auth | — |
/// | `SHAREPOINT_COOKIE` | Cookie auth | — |
/// | `SHAREPOINT_USERNAME` | Basic auth username | — |
/// | `SHAREPOINT_PASSWORD` | Basic auth password | — |
/// | `SHAREPOINT_TENANT_ID` | Azure AD tenant ID | — |
/// | `SHAREPOINT_CLIENT_ID` | Azure AD client ID | — |
/// | `SHAREPOINT_CLIENT_SECRET` | Azure AD client secret | — |
/// | `SHAREPOINT_AUTHORITY` | Azure AD authority URL | `https://login.microsoftonline.com` |
/// | `SHAREPOINT_SCOPE` | OAuth2 scope | `{scheme}://{host}/.default` |
/// | `SHAREPOINT_TLS_INSECURE` | `tls_accept_invalid` | `false` |
/// | `SHAREPOINT_TIMEOUT_SECS` | `timeout_secs` | `30` |
/// | `SHAREPOINT_READ_ONLY` | `read_only` | `false` |
/// | `SHAREPOINT_MAX_RETRIES` | `max_retries` | `3` |
/// | `SHAREPOINT_MAX_CONCURRENT` | `max_concurrent` | `0` (unlimited) |
/// | `SHAREPOINT_AUDIT_LOG` | `audit_log` | `false` |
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
            let client_secret = std::env::var("SHAREPOINT_CLIENT_SECRET")
                .map_err(|_| crate::error::SpError::sp("SHAREPOINT_CLIENT_SECRET is required when SHAREPOINT_TENANT_ID is set"))?;
            let authority = std::env::var("SHAREPOINT_AUTHORITY").ok();
            let scope = std::env::var("SHAREPOINT_SCOPE").ok();
            AuthMode::AzureAd { tenant_id, client_id, client_secret, authority, scope }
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

        Ok(Self {
            site_url,
            auth,
            tls_accept_invalid,
            timeout_secs,
            read_only,
            max_retries,
            max_concurrent,
            audit_log,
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
}
