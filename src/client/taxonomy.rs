/// Managed Metadata Term Store via the SharePoint REST v2.1 API.
///
/// **Version requirement:** SharePoint 2019 / Subscription Edition or SharePoint Online.
/// For SharePoint 2013/2016 use the CSOM taxonomy service or raw SOAP calls.
use serde_json::{json, Value};

use crate::error::SpResult;
use super::SharePointClient;

fn unwrap_v2(v: Value) -> Vec<Value> {
    v.get("value")
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default()
}

impl SharePointClient {
    // ── Term groups ───────────────────────────────────────────────────────────

    /// List all term groups in the default term store. Requires SP 2019+.
    pub async fn get_term_store_groups(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/v2.1/termstore/groups").await?;
        Ok(unwrap_v2(v))
    }

    // ── Term sets ─────────────────────────────────────────────────────────────

    /// List all term sets within a group (by group GUID). Requires SP 2019+.
    pub async fn get_term_sets(&self, group_id: &str) -> SpResult<Vec<Value>> {
        let path = format!("/v2.1/termstore/groups/{}/sets", group_id);
        let v = self.get(&path).await?;
        Ok(unwrap_v2(v))
    }

    // ── Terms ─────────────────────────────────────────────────────────────────

    /// List all terms in a term set (by set GUID). Requires SP 2019+.
    pub async fn get_terms(&self, set_id: &str) -> SpResult<Vec<Value>> {
        let path = format!("/v2.1/termstore/sets/{}/terms", set_id);
        let v = self.get(&path).await?;
        Ok(unwrap_v2(v))
    }

    /// Create a term in a term set. `language_tag` should be a BCP-47 tag such as `"en-US"`.
    /// Requires SP 2019+.
    pub async fn create_term(
        &self,
        set_id: &str,
        label: &str,
        language_tag: &str,
    ) -> SpResult<Value> {
        let path = format!("/v2.1/termstore/sets/{}/terms", set_id);
        let body = json!({
            "labels": [
                {
                    "languageTag": language_tag,
                    "name": label,
                    "isDefault": true
                }
            ]
        });
        self.post(&path, &body).await
    }

    /// Delete a term by its GUID. Requires SP 2019+.
    pub async fn delete_term(&self, set_id: &str, term_id: &str) -> SpResult<Value> {
        let path = format!("/v2.1/termstore/sets/{}/terms/{}", set_id, term_id);
        self.delete(&path).await
    }
}
