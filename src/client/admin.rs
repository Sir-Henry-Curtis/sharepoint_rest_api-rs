/// Tenant admin and SharePoint Online service operations.
///
/// **SharePoint Online only** unless otherwise noted. All operations in this
/// module route to the tenant admin site (`{tenant}-admin.sharepoint.com`) or
/// use site-level endpoints that require a tenant-admin-consented Azure AD app
/// registration. On-premises deployments fall back to the configured `site_url`
/// which will typically return 403 or 404 for admin endpoints.
///
/// **Required permissions (Azure AD app registration):**
/// - `Sites.FullControl.All` or `SharePoint > AllSites.FullControl` for site
///   management and tenant settings.
/// - `Sites.Read.All` suffices for read-only admin operations.
///
/// **Auth note:** All admin write operations (`create_modern_site`,
/// `restore_deleted_site`, `deploy_tenant_app`, etc.) also require a write
/// permit from the MCP server (`SHAREPOINT_READ_ONLY=false`).
use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

impl SharePointClient {
    // ── Site management ────────────────────────────────────────────────────────

    /// Create a modern SharePoint Online site collection.
    ///
    /// `web_template` selects the site type:
    /// - `"STS#3"` — Team site (no Microsoft 365 group)
    /// - `"SITEPAGEPUBLISHING#0"` — Communication site
    /// - `"GROUP#0"` — Team site with Microsoft 365 group (requires `alias`)
    ///
    /// **SPO only.** Requires `Sites.FullControl.All`.
    pub async fn create_modern_site(
        &self,
        title: &str,
        url: &str,
        web_template: &str,
        description: Option<&str>,
        lcid: Option<u32>,
    ) -> SpResult<Value> {
        let body = json!({
            "request": {
                "Title": title,
                "Url": url,
                "Lcid": lcid.unwrap_or(1033),
                "ShareByEmailEnabled": false,
                "Classification": "",
                "Description": description.unwrap_or(""),
                "WebTemplate": web_template
            }
        });
        let v = self.admin_post("/SPSiteManager/Create", &body).await?;
        Ok(unwrap_d(v))
    }

    /// List deleted site collections in the tenant recycle bin.
    ///
    /// Returns up to 200 entries by default. **SPO only.**
    pub async fn list_deleted_sites(&self) -> SpResult<Vec<Value>> {
        let v = self.admin_get("/SPO.Tenant/GetDeletedSiteCollections").await?;
        Ok(unwrap_results(v))
    }

    /// Restore a deleted site collection from the tenant recycle bin.
    ///
    /// `deleted_site_url` — the full URL of the deleted site as shown in
    /// `list_deleted_sites`. **SPO only.**
    pub async fn restore_deleted_site(&self, deleted_site_url: &str) -> SpResult<Value> {
        let body = json!({ "siteUrl": deleted_site_url });
        let v = self.admin_post("/SPO.Tenant/RestoreDeletedSite", &body).await?;
        Ok(unwrap_d(v))
    }

    /// Permanently delete a site from the tenant recycle bin (irreversible).
    ///
    /// **SPO only. This is destructive — the site cannot be recovered.**
    pub async fn permanently_delete_site(&self, deleted_site_url: &str) -> SpResult<Value> {
        let body = json!({ "siteUrl": deleted_site_url });
        let v = self.admin_post("/SPO.Tenant/RemoveDeletedSite", &body).await?;
        Ok(unwrap_d(v))
    }

    // ── Tenant settings ────────────────────────────────────────────────────────

    /// Get tenant-level properties including storage quota, sharing settings,
    /// external sharing policy, and other governance controls.
    ///
    /// **SPO only.** Requires `SharePoint > AllSites.Read` or higher.
    pub async fn get_tenant_properties(&self) -> SpResult<Value> {
        let v = self
            .admin_get("/Microsoft.Online.SharePoint.TenantAdministration.Tenant")
            .await?;
        Ok(unwrap_d(v))
    }

    /// Get a concise summary of the tenant's sharing and governance settings.
    ///
    /// Extracts key policy fields from tenant properties. **SPO only.**
    pub async fn get_tenant_sharing_settings(&self) -> SpResult<Value> {
        let v = self.get_tenant_properties().await?;
        let keys = [
            "SharingCapability",
            "DefaultSharingLinkType",
            "RequireAcceptingAccountMatchInvitedAccount",
            "SharingDomainRestrictionMode",
            "AllowedDomainListForSyncClient",
            "ExternalServicesEnabled",
            "AllowEveryoneExceptExternalUsersClaimInPrivateSite",
            "UseFindPeopleInPeoplePicker",
        ];
        let mut out = serde_json::Map::new();
        for key in &keys {
            if let Some(val) = v.get(key) {
                out.insert((*key).to_string(), val.clone());
            }
        }
        Ok(Value::Object(out))
    }

    // ── App catalog ────────────────────────────────────────────────────────────

    /// List all apps available in the tenant app catalog.
    ///
    /// Returns app metadata including `Title`, `AppId`, `Deployed`, `AppCatalogVersion`.
    /// **SPO.** Works from any site that has app catalog access.
    pub async fn list_tenant_apps(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/tenantappcatalog/AvailableApps").await?;
        Ok(unwrap_results(v))
    }

    /// Get details for a specific app in the tenant app catalog by its GUID.
    ///
    /// **SPO.**
    pub async fn get_tenant_app(&self, app_id: &str) -> SpResult<Value> {
        let path = format!(
            "/web/tenantappcatalog/AvailableApps/GetById('{}')",
            enc(app_id)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    /// Deploy an app from the tenant app catalog to make it available site-wide.
    ///
    /// `skip_feature_deployment` — when `true`, the app is deployed tenant-wide
    /// without requiring site admins to install it on individual sites. **SPO.**
    pub async fn deploy_tenant_app(
        &self,
        app_id: &str,
        skip_feature_deployment: bool,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/tenantappcatalog/AvailableApps/GetById('{}')/Deploy",
            enc(app_id)
        );
        let body = json!({ "skipFeatureDeployment": skip_feature_deployment });
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    /// Retract a deployed app from the tenant app catalog.
    ///
    /// The app remains in the catalog but is no longer available to sites. **SPO.**
    pub async fn retract_tenant_app(&self, app_id: &str) -> SpResult<Value> {
        let path = format!(
            "/web/tenantappcatalog/AvailableApps/GetById('{}')/Retract",
            enc(app_id)
        );
        self.post_no_body(&path).await
    }

    // ── Themes ─────────────────────────────────────────────────────────────────

    /// Get tenant theming options including the current theme and available themes.
    ///
    /// Returns the active theme package and whether custom themes are enabled.
    /// **SPO.** Compatible with modern page rendering.
    pub async fn get_tenant_theme_options(&self) -> SpResult<Value> {
        let v = self.get("/thememanager/GetTenantThemingOptions").await?;
        Ok(unwrap_d(v))
    }

    /// Apply a theme to the current site.
    ///
    /// `theme_package_json` — a JSON string representing the theme package
    /// (palette, fonts, background colour). Obtain theme packages from
    /// `get_tenant_theme_options` or the SharePoint Theme Generator.
    ///
    /// **SPO.** Applies to the configured site, not the entire tenant.
    pub async fn apply_theme_to_site(&self, theme_package_json: &str) -> SpResult<Value> {
        let theme_pkg: Value = serde_json::from_str(theme_package_json)
            .unwrap_or(Value::Null);
        let body = json!({
            "updateNavBar": false,
            "themePackage": theme_pkg
        });
        let v = self.post("/thememanager/ApplyTheme", &body).await?;
        Ok(unwrap_d(v))
    }

    // ── CDN ────────────────────────────────────────────────────────────────────

    /// Get CDN origins for the tenant.
    ///
    /// `cdn_type` — `0` = Public CDN, `1` = Private CDN.
    ///
    /// **SPO only.**
    pub async fn get_cdn_origins(&self, cdn_type: u32) -> SpResult<Vec<Value>> {
        let body = json!({ "cdnType": cdn_type });
        let v = self
            .admin_post(
                "/Microsoft.Online.SharePoint.TenantAdministration.Tenant/GetSPOTenantCdnOrigins",
                &body,
            )
            .await?;
        Ok(unwrap_results(v))
    }

    /// Add a CDN origin to the tenant.
    ///
    /// `cdn_type` — `0` = Public CDN, `1` = Private CDN.
    /// `origin_url` — server-relative path of the library to include, e.g.
    /// `*/masterpage` or `*/style%20library`.
    ///
    /// **SPO only.** Requires tenant admin.
    pub async fn add_cdn_origin(&self, cdn_type: u32, origin_url: &str) -> SpResult<Value> {
        let body = json!({ "cdnType": cdn_type, "originUrl": origin_url });
        let v = self
            .admin_post(
                "/Microsoft.Online.SharePoint.TenantAdministration.Tenant/AddTenantCdnOrigin",
                &body,
            )
            .await?;
        Ok(unwrap_d(v))
    }

    // ── External users ─────────────────────────────────────────────────────────

    /// List external (guest) users in the tenant.
    ///
    /// `page_size` — number of users per page (default 50, max 50).
    /// `position` — zero-based page offset.
    /// `filter` — partial email or display name match.
    ///
    /// Returns `{ "TotalUserCount": n, "ExternalUserCollection": [...] }`.
    /// **SPO only.** Requires tenant admin.
    pub async fn get_external_users(
        &self,
        page_size: Option<u32>,
        position: Option<u32>,
        filter: Option<&str>,
    ) -> SpResult<Value> {
        let body = json!({
            "pageSize": page_size.unwrap_or(50).min(50),
            "position": position.unwrap_or(0),
            "filter": filter.unwrap_or(""),
            "sortOrder": 0
        });
        let v = self
            .admin_post(
                "/Microsoft.Online.SharePoint.TenantAdministration.Tenant/GetExternalUsers",
                &body,
            )
            .await?;
        Ok(unwrap_d(v))
    }

    /// Remove external users from the tenant by their unique IDs.
    ///
    /// `unique_ids` — list of `UniqueId` values from `get_external_users`.
    /// **SPO only. This removes the users' access to all tenant resources.**
    pub async fn remove_external_users(&self, unique_ids: Vec<String>) -> SpResult<Value> {
        let body = json!({ "uniqueIds": unique_ids });
        let v = self
            .admin_post(
                "/Microsoft.Online.SharePoint.TenantAdministration.Tenant/RemoveExternalUsers",
                &body,
            )
            .await?;
        Ok(unwrap_d(v))
    }

    // ── Storage and reports ────────────────────────────────────────────────────

    /// Get storage usage metrics for the current site collection.
    ///
    /// Returns `Used`, `Allocated`, `UsageWarningLevel`, and `GracePeriod` in bytes.
    /// Compatible with SP 2016+ and SharePoint Online.
    pub async fn get_site_storage_metrics(&self) -> SpResult<Value> {
        let v = self.get("/site/storageMetrics").await?;
        Ok(unwrap_d(v))
    }

    /// Get a site-level governance summary: storage usage, sharing settings,
    /// external user count (SPO), and content approval state across libraries.
    ///
    /// Combines `get_site_storage_metrics` and site properties for a quick
    /// governance snapshot. Returns partial results if individual calls fail.
    pub async fn get_site_governance_report(&self) -> SpResult<Value> {
        let storage = self.get_site_storage_metrics().await.ok();
        let site_info = self.get("/site").await.ok().map(unwrap_d);

        Ok(json!({
            "storage_metrics": storage,
            "site_info": site_info,
            "notes": [
                "For external user counts use sp_get_external_users (SPO only).",
                "For content approval queue use sp_get_content_approval_report per library."
            ]
        }))
    }
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}

#[cfg(test)]
mod tests {
    use wiremock::matchers::{method, path, path_regex};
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

    fn results_wrap(items: Vec<serde_json::Value>) -> serde_json::Value {
        json!({ "d": { "results": items } })
    }

    fn d_wrap(v: serde_json::Value) -> serde_json::Value {
        json!({ "d": v })
    }

    #[tokio::test]
    async fn list_tenant_apps_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path_regex(r"/_api/web/tenantappcatalog/AvailableApps"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                results_wrap(vec![
                    json!({ "Title": "My App", "AppId": "abc-123", "Deployed": true }),
                ])
            ))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let apps = client.list_tenant_apps().await.unwrap();
        assert_eq!(apps.len(), 1);
        assert_eq!(apps[0]["Title"].as_str(), Some("My App"));
    }

    #[tokio::test]
    async fn get_tenant_app_returns_item() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path_regex(r"/_api/web/tenantappcatalog/AvailableApps/GetById"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                d_wrap(json!({ "AppId": "abc-123", "Title": "My App" }))
            ))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let app = client.get_tenant_app("abc-123").await.unwrap();
        assert_eq!(app["AppId"].as_str(), Some("abc-123"));
    }

    #[tokio::test]
    async fn get_tenant_theme_options_returns_value() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/thememanager/GetTenantThemingOptions"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                d_wrap(json!({ "themingEnabled": true, "themes": [] }))
            ))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let opts = client.get_tenant_theme_options().await.unwrap();
        assert_eq!(opts["themingEnabled"].as_bool(), Some(true));
    }

    #[tokio::test]
    async fn get_site_storage_metrics_returns_value() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/site/storageMetrics"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                d_wrap(json!({ "Used": 12345, "Allocated": 1073741824 }))
            ))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let metrics = client.get_site_storage_metrics().await.unwrap();
        assert_eq!(metrics["Used"].as_u64(), Some(12345));
    }

    #[tokio::test]
    async fn admin_api_derives_admin_url_for_spo() {
        let client = make_client("https://contoso.sharepoint.com/sites/mysite");
        let url = client.admin_api("/SPO.Tenant/GetDeletedSiteCollections");
        assert!(url.starts_with("https://contoso-admin.sharepoint.com/_api/"));
    }

    #[tokio::test]
    async fn admin_api_falls_back_for_on_prem() {
        let client = make_client("http://myserver/sites/mysite");
        let url = client.admin_api("/SPO.Tenant/GetDeletedSiteCollections");
        assert!(url.starts_with("http://myserver/sites/mysite/_api/"));
    }
}
