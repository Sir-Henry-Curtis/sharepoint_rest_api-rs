use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

impl SharePointClient {
    pub async fn get_list_views(&self, list_title: &str) -> SpResult<Vec<Value>> {
        let path = format!("/web/lists/getbytitle('{}')/views", enc(list_title));
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    pub async fn get_view_by_title(&self, list_title: &str, view_title: &str) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/views/getbytitle('{}')",
            enc(list_title),
            enc(view_title)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_default_view(&self, list_title: &str) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')/defaultview", enc(list_title));
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn create_view(
        &self,
        list_title: &str,
        view_title: &str,
        view_fields: &[&str],
        query: Option<&str>,
        row_limit: Option<u32>,
        personal_view: bool,
    ) -> SpResult<Value> {
        let fields_json: Vec<serde_json::Value> = view_fields
            .iter()
            .map(|f| serde_json::Value::String(f.to_string()))
            .collect();

        let mut body = json!({
            "__metadata": { "type": "SP.View" },
            "Title": view_title,
            "PersonalView": personal_view,
            "ViewFields": {
                "__metadata": { "type": "Collection(Edm.String)" },
                "results": fields_json
            }
        });

        if let Some(q) = query {
            body["ViewQuery"] = json!(q);
        }
        if let Some(rl) = row_limit {
            body["RowLimit"] = json!(rl);
        }

        let path = format!("/web/lists/getbytitle('{}')/views", enc(list_title));
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    pub async fn update_view(
        &self,
        list_title: &str,
        view_title: &str,
        updates: &Value,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/views/getbytitle('{}')",
            enc(list_title),
            enc(view_title)
        );
        self.patch(&path, updates).await
    }

    pub async fn delete_view(&self, list_title: &str, view_title: &str) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/views/getbytitle('{}')",
            enc(list_title),
            enc(view_title)
        );
        self.delete(&path).await
    }

    pub async fn get_view_fields(&self, list_title: &str, view_title: &str) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/lists/getbytitle('{}')/views/getbytitle('{}')/viewfields",
            enc(list_title),
            enc(view_title)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}
