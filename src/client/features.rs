use serde_json::Value;

use crate::error::SpResult;
use super::{SharePointClient, unwrap_results};

impl SharePointClient {
    // ── Web features ──────────────────────────────────────────────────────────

    /// List all activated features on the current web.
    pub async fn get_web_features(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/features").await?;
        Ok(unwrap_results(v))
    }

    /// Activate a web-scoped feature by its GUID.
    pub async fn activate_web_feature(&self, feature_id: &str, force: bool) -> SpResult<Value> {
        let path = format!(
            "/web/features/add(featureId=guid'{}',force={})",
            feature_id, force
        );
        self.post_no_body(&path).await
    }

    /// Deactivate a web-scoped feature by its GUID.
    pub async fn deactivate_web_feature(&self, feature_id: &str) -> SpResult<Value> {
        let path = format!("/web/features/remove(featureId=guid'{}')", feature_id);
        self.post_no_body(&path).await
    }

    // ── Site collection features ──────────────────────────────────────────────

    /// List all activated features on the site collection.
    pub async fn get_site_features(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/site/features").await?;
        Ok(unwrap_results(v))
    }

    /// Activate a site-collection-scoped feature by its GUID.
    pub async fn activate_site_feature(&self, feature_id: &str, force: bool) -> SpResult<Value> {
        let path = format!(
            "/site/features/add(featureId=guid'{}',force={})",
            feature_id, force
        );
        self.post_no_body(&path).await
    }

    /// Deactivate a site-collection-scoped feature by its GUID.
    pub async fn deactivate_site_feature(&self, feature_id: &str) -> SpResult<Value> {
        let path = format!("/site/features/remove(featureId=guid'{}')", feature_id);
        self.post_no_body(&path).await
    }
}
