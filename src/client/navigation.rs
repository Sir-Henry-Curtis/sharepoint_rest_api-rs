use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

impl SharePointClient {
    // ── Top navigation bar ────────────────────────────────────────────────────

    pub async fn get_top_nav_nodes(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/navigation/topnavigationbar").await?;
        Ok(unwrap_results(v))
    }

    pub async fn add_top_nav_node(&self, title: &str, url: &str, is_external: bool) -> SpResult<Value> {
        let body = nav_node_body(title, url, is_external);
        let v = self.post("/web/navigation/topnavigationbar", &body).await?;
        Ok(unwrap_d(v))
    }

    // ── Quick launch ──────────────────────────────────────────────────────────

    pub async fn get_quick_launch_nodes(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/navigation/quicklaunch").await?;
        Ok(unwrap_results(v))
    }

    pub async fn add_quick_launch_node(&self, title: &str, url: &str, is_external: bool) -> SpResult<Value> {
        let body = nav_node_body(title, url, is_external);
        let v = self.post("/web/navigation/quicklaunch", &body).await?;
        Ok(unwrap_d(v))
    }

    // ── Node mutation ─────────────────────────────────────────────────────────

    pub async fn update_nav_node(
        &self,
        node_id: u64,
        title: Option<&str>,
        url: Option<&str>,
        is_external: Option<bool>,
    ) -> SpResult<Value> {
        let path = format!("/web/navigation/GetNodeById({})", node_id);
        let mut body = json!({ "__metadata": { "type": "SP.NavigationNode" } });
        if let Some(t) = title { body["Title"] = json!(t); }
        if let Some(u) = url { body["Url"] = json!(u); }
        if let Some(e) = is_external { body["IsExternal"] = json!(e); }
        self.patch(&path, &body).await
    }

    pub async fn delete_nav_node(&self, node_id: u64) -> SpResult<Value> {
        let path = format!("/web/navigation/GetNodeById({})", node_id);
        self.delete(&path).await
    }
}

fn nav_node_body(title: &str, url: &str, is_external: bool) -> Value {
    json!({
        "__metadata": { "type": "SP.NavigationNode" },
        "Title": title,
        "Url": url,
        "IsExternal": is_external
    })
}
