/// Hub site operations and site design/script utilities.
///
/// **Hub sites** require SharePoint 2019+ or SharePoint Online.
/// **Site designs and scripts** are SharePoint Online only.
use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_results};

const SITE_SCRIPT_UTIL: &str =
    "/Microsoft.SharePoint.Utilities.WebTemplateExtensions.SiteScriptUtility";

impl SharePointClient {
    // ── Hub sites ─────────────────────────────────────────────────────────────

    /// List all hub sites in the tenant. Requires SP 2019+.
    pub async fn get_hub_sites(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/HubSites").await?;
        Ok(unwrap_results(v))
    }

    /// Register the current site collection as a hub site. Requires SP 2019+.
    pub async fn register_hub_site(&self) -> SpResult<Value> {
        self.post_no_body("/site/RegisterHubSite").await
    }

    /// Unregister the current site collection from being a hub site.
    pub async fn unregister_hub_site(&self) -> SpResult<Value> {
        self.post_no_body("/site/UnRegisterHubSite").await
    }

    /// Associate the current site with a hub site by the hub's GUID.
    pub async fn join_hub_site(&self, hub_site_id: &str) -> SpResult<Value> {
        let path = format!("/site/JoinHubSite('{}')", hub_site_id);
        self.post_no_body(&path).await
    }

    // ── Site designs (SP Online) ──────────────────────────────────────────────

    /// List all site designs available in the tenant. Requires SharePoint Online.
    pub async fn get_site_designs(&self) -> SpResult<Vec<Value>> {
        let path = format!("{}/GetSiteDesigns", SITE_SCRIPT_UTIL);
        let body = json!({});
        let v = self.post(&path, &body).await?;
        Ok(unwrap_results(v))
    }

    /// Apply a site design to the current web by its GUID. Requires SharePoint Online.
    pub async fn apply_site_design(&self, design_id: &str, web_url: &str) -> SpResult<Value> {
        let path = format!("{}/ApplySiteDesign", SITE_SCRIPT_UTIL);
        let body = json!({ "siteDesignId": design_id, "webUrl": web_url });
        self.post(&path, &body).await
    }

    /// List all site scripts available in the tenant. Requires SharePoint Online.
    pub async fn get_site_scripts(&self) -> SpResult<Vec<Value>> {
        let path = format!("{}/GetSiteScripts", SITE_SCRIPT_UTIL);
        let body = json!({});
        let v = self.post(&path, &body).await?;
        Ok(unwrap_results(v))
    }
}
