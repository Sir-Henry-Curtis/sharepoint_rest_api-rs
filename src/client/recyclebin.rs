use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_results};

impl SharePointClient {
    // ── Recycle bin reads ─────────────────────────────────────────────────────

    /// List items in the web recycle bin (first stage).
    pub async fn get_recycle_bin_items(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/RecycleBin").await?;
        Ok(unwrap_results(v))
    }

    // ── Restore ───────────────────────────────────────────────────────────────

    /// Restore one or more items from the recycle bin by their GUIDs.
    pub async fn restore_recycle_bin_items(&self, item_ids: &[&str]) -> SpResult<Value> {
        let ids: Vec<Value> = item_ids.iter().map(|id| json!(id)).collect();
        let body = json!({
            "ids": {
                "__metadata": { "type": "Collection(Edm.Guid)" },
                "results": ids
            }
        });
        self.post("/site/RecycleBin/RestoreByIds", &body).await
    }

    // ── Permanent delete ──────────────────────────────────────────────────────

    /// Permanently delete a single item from the recycle bin by its GUID.
    pub async fn delete_recycle_bin_item(&self, item_id: &str) -> SpResult<Value> {
        let path = format!("/web/RecycleBin('{}')", item_id);
        self.delete(&path).await
    }

    /// Permanently delete all items in the web recycle bin (empty recycle bin).
    pub async fn empty_recycle_bin(&self) -> SpResult<Value> {
        self.post_no_body("/web/RecycleBin/DeleteAll").await
    }
}
