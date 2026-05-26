use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

pub struct ItemQuery<'a> {
    pub filter: Option<&'a str>,
    pub select: Option<&'a str>,
    pub expand: Option<&'a str>,
    pub orderby: Option<&'a str>,
    pub top: Option<u32>,
    pub skip: Option<u32>,
    /// OData `$skiptoken` for server-side continuation paging.
    ///
    /// SharePoint returns an opaque skip token in `d.__next` URLs when a result
    /// set spans multiple pages.  Pass the token extracted from that URL here
    /// to resume from the same position.  Use [`SharePointClient::get_all_items`]
    /// for automatic multi-page retrieval instead of managing tokens manually.
    pub skiptoken: Option<&'a str>,
}

/// Parameters for a CAML-based list item query.
pub struct CamlQuery<'a> {
    /// The `<View>` XML that defines the query. Include `<Query>`, `<RowLimit>`, and
    /// `Scope='RecursiveAll'` as needed.
    pub view_xml: &'a str,
    /// Restrict the query to a specific folder (server-relative URL). `None` queries the whole list.
    pub folder_url: Option<&'a str>,
    /// Return dates in UTC instead of local time.
    pub dates_in_utc: bool,
}

impl SharePointClient {
    pub async fn get_items(&self, list_title: &str, q: ItemQuery<'_>) -> SpResult<Vec<Value>> {
        let path = format!("/web/lists/getbytitle('{}')/items", enc(list_title));
        let mut params: Vec<(&str, String)> = vec![];

        if let Some(f) = q.filter    { params.push(("$filter",     f.to_string())); }
        if let Some(s) = q.select    { params.push(("$select",     s.to_string())); }
        if let Some(e) = q.expand    { params.push(("$expand",     e.to_string())); }
        if let Some(o) = q.orderby   { params.push(("$orderby",    o.to_string())); }
        if let Some(t) = q.top       { params.push(("$top",        t.to_string())); }
        if let Some(s) = q.skip      { params.push(("$skip",       s.to_string())); }
        if let Some(st) = q.skiptoken { params.push(("$skiptoken", st.to_string())); }

        let pairs: Vec<(&str, &str)> = params.iter().map(|(k, v)| (*k, v.as_str())).collect();
        let v = self.get_with_query(&path, &pairs).await?;
        Ok(unwrap_results(v))
    }

    /// Retrieve all items from a list, following SharePoint's `d.__next` pagination links
    /// until every page has been fetched.
    ///
    /// Set `q.top` to control the page size (SharePoint caps each page at ~5 000 items).
    /// Unlike [`get_items`](Self::get_items), `q.skip` is ignored because OData server-side
    /// paging via `__next` does not support explicit skip on subsequent pages.
    pub async fn get_all_items(&self, list_title: &str, q: ItemQuery<'_>) -> SpResult<Vec<Value>> {
        let path = format!("/web/lists/getbytitle('{}')/items", enc(list_title));
        let mut params: Vec<(&str, String)> = vec![];
        if let Some(f) = q.filter  { params.push(("$filter",  f.to_string())); }
        if let Some(s) = q.select  { params.push(("$select",  s.to_string())); }
        if let Some(e) = q.expand  { params.push(("$expand",  e.to_string())); }
        if let Some(o) = q.orderby { params.push(("$orderby", o.to_string())); }
        if let Some(t) = q.top    { params.push(("$top",     t.to_string())); }

        let pairs: Vec<(&str, &str)> = params.iter().map(|(k, v)| (*k, v.as_str())).collect();
        let raw = self.get_with_query(&path, &pairs).await?;
        let mut next_url = raw.pointer("/d/__next").and_then(|v| v.as_str()).map(str::to_owned);
        let mut all = unwrap_results(raw);

        while let Some(url) = next_url {
            let raw = self.get_from_url(&url).await?;
            next_url = raw.pointer("/d/__next").and_then(|v| v.as_str()).map(str::to_owned);
            all.extend(unwrap_results(raw));
        }

        Ok(all)
    }

    pub async fn get_item(&self, list_title: &str, id: u64) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')/items({})", enc(list_title), id);
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn create_item(&self, list_title: &str, fields: &Value) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')/items", enc(list_title));
        // The caller must include __metadata.type; we ensure it exists
        let mut body = fields.clone();
        if body.get("__metadata").is_none() {
            // Fetch the list entity type name
            let list = self.get_list(list_title).await?;
            let type_name = list
                .pointer("/d/ListItemEntityTypeFullName")
                .or_else(|| list.get("ListItemEntityTypeFullName"))
                .and_then(Value::as_str)
                .unwrap_or("SP.Data.ListItem")
                .to_string();
            body["__metadata"] = json!({ "type": type_name });
        }
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    pub async fn update_item(&self, list_title: &str, id: u64, fields: &Value) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')/items({})", enc(list_title), id);
        let mut body = fields.clone();
        if body.get("__metadata").is_none() {
            let list = self.get_list(list_title).await?;
            let type_name = list
                .pointer("/d/ListItemEntityTypeFullName")
                .or_else(|| list.get("ListItemEntityTypeFullName"))
                .and_then(Value::as_str)
                .unwrap_or("SP.Data.ListItem")
                .to_string();
            body["__metadata"] = json!({ "type": type_name });
        }
        self.patch(&path, &body).await
    }

    pub async fn delete_item(&self, list_title: &str, id: u64) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')/items({})", enc(list_title), id);
        self.delete(&path).await
    }

    /// Move a list item to the recycle bin. Returns the recycle bin item GUID.
    pub async fn recycle_item(&self, list_title: &str, id: u64) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')/items({})/recycle()", enc(list_title), id);
        self.post_no_body(&path).await
    }

    // ── CAML query ────────────────────────────────────────────────────────────

    /// Query list items using a CAML `<View>` XML expression.
    ///
    /// CAML supports joins, lookups, recursive folder traversal (`Scope='RecursiveAll'`),
    /// and complex filter logic not expressible in OData. For simple queries prefer
    /// [`get_items`](Self::get_items) with OData parameters.
    pub async fn get_items_by_caml(&self, list_title: &str, q: &CamlQuery<'_>) -> SpResult<Vec<Value>> {
        let path = format!("/web/lists/getbytitle('{}')/GetItems", enc(list_title));
        let mut query = json!({
            "__metadata": {"type": "SP.CamlQuery"},
            "ViewXml": q.view_xml,
            "DatesInUtc": q.dates_in_utc,
        });
        if let Some(folder) = q.folder_url {
            query["FolderServerRelativeUrl"] = json!(folder);
        }
        let body = json!({ "query": query });
        let v = self.post(&path, &body).await?;
        Ok(unwrap_results(v))
    }

    // ── Item versions ─────────────────────────────────────────────────────────

    /// Get the version history for a list item. Requires versioning enabled on the list.
    pub async fn get_item_versions(&self, list_title: &str, id: u64) -> SpResult<Vec<Value>> {
        let path = format!("/web/lists/getbytitle('{}')/items({})/versions", enc(list_title), id);
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    /// Restore a list item to a previous version by version ID.
    pub async fn restore_item_version(&self, list_title: &str, id: u64, version_id: u64) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/versions({})/restoreVersion()",
            enc(list_title), id, version_id
        );
        self.post_no_body(&path).await
    }

    // ── Attachments ───────────────────────────────────────────────────────────

    pub async fn get_item_attachments(&self, list_title: &str, id: u64) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/AttachmentFiles",
            enc(list_title), id
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    pub async fn add_item_attachment(
        &self,
        list_title: &str,
        id: u64,
        file_name: &str,
        data: bytes::Bytes,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/AttachmentFiles/add(FileName='{}')",
            enc(list_title), id, enc(file_name)
        );
        let v = self.post_bytes(&path, data, "application/octet-stream").await?;
        Ok(unwrap_d(v))
    }

    pub async fn delete_item_attachment(
        &self,
        list_title: &str,
        id: u64,
        file_name: &str,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/AttachmentFiles/getByFileName('{}')",
            enc(list_title), id, enc(file_name)
        );
        self.delete(&path).await
    }

    /// Download the raw bytes of an item attachment.
    pub async fn get_item_attachment_content(
        &self,
        list_title: &str,
        id: u64,
        file_name: &str,
    ) -> SpResult<bytes::Bytes> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/AttachmentFiles/getByFileName('{}')/{}",
            enc(list_title), id, enc(file_name), "$value"
        );
        self.get_raw(&path).await
    }

    // ── ETag-safe and MERGE-override writes ───────────────────────────────────

    /// Update a list item using `POST` + `X-HTTP-Method: MERGE`.
    ///
    /// Use this on SharePoint 2010/2013 farms or behind proxies that reject native
    /// PATCH requests.  Semantics are identical to `update_item` (unconditional overwrite).
    pub async fn update_item_merge(&self, list_title: &str, id: u64, fields: &Value) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')/items({})", enc(list_title), id);
        let mut body = fields.clone();
        if body.get("__metadata").is_none() {
            let list = self.get_list(list_title).await?;
            let type_name = list
                .pointer("/d/ListItemEntityTypeFullName")
                .or_else(|| list.get("ListItemEntityTypeFullName"))
                .and_then(Value::as_str)
                .unwrap_or("SP.Data.ListItem")
                .to_string();
            body["__metadata"] = json!({ "type": type_name });
        }
        self.merge(&path, &body).await
    }

    /// Update a list item only if its ETag matches (optimistic concurrency).
    ///
    /// Fails with HTTP 412 if the item was modified since the ETag was obtained.
    /// Read the current ETag from `__metadata.etag` in a prior `get_item` response.
    pub async fn update_item_etag(&self, list_title: &str, id: u64, etag: &str, fields: &Value) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')/items({})", enc(list_title), id);
        let mut body = fields.clone();
        if body.get("__metadata").is_none() {
            let list = self.get_list(list_title).await?;
            let type_name = list
                .pointer("/d/ListItemEntityTypeFullName")
                .or_else(|| list.get("ListItemEntityTypeFullName"))
                .and_then(Value::as_str)
                .unwrap_or("SP.Data.ListItem")
                .to_string();
            body["__metadata"] = json!({ "type": type_name });
        }
        self.patch_if_match(&path, etag, &body).await
    }

    /// Delete a list item only if its ETag matches (optimistic concurrency).
    ///
    /// Fails with HTTP 412 if the item was modified since the ETag was obtained.
    pub async fn delete_item_etag(&self, list_title: &str, id: u64, etag: &str) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')/items({})", enc(list_title), id);
        self.delete_if_match(&path, etag).await
    }
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}

#[cfg(test)]
mod tests {
    use super::*;
    use wiremock::{Mock, MockServer, ResponseTemplate};
    use wiremock::matchers::{method, path};

    fn cfg(base: &str) -> crate::config::Config {
        crate::config::Config {
            site_url: base.trim_end_matches('/').to_string(),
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

    fn digest_resp() -> serde_json::Value {
        serde_json::json!({"d": {"GetContextWebInformation": {"FormDigestValue": "d1"}}})
    }

    #[tokio::test]
    async fn get_items_by_caml_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(digest_resp()))
            .mount(&server).await;
        Mock::given(method("POST"))
            .and(path("/_api/web/lists/getbytitle('Tasks')/GetItems"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"results": [{"ID": 1, "Title": "CAML item"}]}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let q = CamlQuery {
            view_xml: "<View><Query/><RowLimit>10</RowLimit></View>",
            folder_url: None,
            dates_in_utc: false,
        };
        let items = client.get_items_by_caml("Tasks", &q).await.unwrap();
        assert_eq!(items.len(), 1);
        assert_eq!(items[0]["Title"], "CAML item");
    }

    #[tokio::test]
    async fn get_item_versions_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/lists/getbytitle('Tasks')/items(5)/versions"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"results": [
                    {"VersionId": 512, "VersionLabel": "1.0"},
                    {"VersionId": 1024, "VersionLabel": "2.0"}
                ]}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let versions = client.get_item_versions("Tasks", 5).await.unwrap();
        assert_eq!(versions.len(), 2);
        assert_eq!(versions[1]["VersionLabel"], "2.0");
    }

    #[tokio::test]
    async fn get_items_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/lists/getbytitle('Tasks')/items"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"results": [
                    {"ID": 1, "Title": "Do laundry"},
                    {"ID": 2, "Title": "Buy groceries"}
                ]}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let items = client.get_items("Tasks", ItemQuery {
            filter: None, select: None, expand: None,
            orderby: None, top: Some(10), skip: None, skiptoken: None,
        }).await.unwrap();
        assert_eq!(items.len(), 2);
        assert_eq!(items[0]["Title"], "Do laundry");
    }

    #[tokio::test]
    async fn get_item_by_id() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/lists/getbytitle('Tasks')/items(5)"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"ID": 5, "Title": "Task Five"}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let item = client.get_item("Tasks", 5).await.unwrap();
        assert_eq!(item["ID"], 5);
        assert_eq!(item["Title"], "Task Five");
    }

    #[tokio::test]
    async fn get_item_attachments_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/lists/getbytitle('Tasks')/items(1)/AttachmentFiles"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"results": [
                    {"FileName": "report.pdf", "ServerRelativeUrl": "/sites/test/Lists/Tasks/Attachments/1/report.pdf"}
                ]}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let att = client.get_item_attachments("Tasks", 1).await.unwrap();
        assert_eq!(att.len(), 1);
        assert_eq!(att[0]["FileName"], "report.pdf");
    }

    #[tokio::test]
    async fn create_item_auto_fetches_entity_type() {
        let server = MockServer::start().await;
        // Digest
        Mock::given(method("POST")).and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(digest_resp()))
            .mount(&server).await;
        // List metadata for entity type (called twice — once for type, once for POST)
        Mock::given(method("GET"))
            .and(path("/_api/web/lists/getbytitle('Tasks')"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"ListItemEntityTypeFullName": "SP.Data.TasksListItem"}
            })))
            .mount(&server).await;
        // Item POST
        Mock::given(method("POST"))
            .and(path("/_api/web/lists/getbytitle('Tasks')/items"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"ID": 99, "Title": "New Task"}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let fields = serde_json::json!({"Title": "New Task"});
        let result = client.create_item("Tasks", &fields).await.unwrap();
        assert_eq!(result["ID"], 99);
    }

    #[tokio::test]
    async fn update_item_merge_sends_x_http_method_merge() {
        use wiremock::matchers::header;
        let server = MockServer::start().await;
        Mock::given(method("POST")).and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(digest_resp()))
            .mount(&server).await;
        Mock::given(method("GET"))
            .and(path("/_api/web/lists/getbytitle('Tasks')"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"ListItemEntityTypeFullName": "SP.Data.TasksListItem"}
            })))
            .mount(&server).await;
        Mock::given(method("POST"))
            .and(path("/_api/web/lists/getbytitle('Tasks')/items(3)"))
            .and(header("X-HTTP-Method", "MERGE"))
            .respond_with(ResponseTemplate::new(204))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let result = client.update_item_merge("Tasks", 3, &serde_json::json!({"Title": "Updated"})).await.unwrap();
        assert_eq!(result, serde_json::Value::Null);
    }

    #[tokio::test]
    async fn delete_item_etag_sends_specific_etag() {
        use wiremock::matchers::header;
        let server = MockServer::start().await;
        Mock::given(method("POST")).and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(digest_resp()))
            .mount(&server).await;
        Mock::given(method("DELETE"))
            .and(path("/_api/web/lists/getbytitle('Tasks')/items(7)"))
            .and(header("IF-MATCH", "\"1\""))
            .respond_with(ResponseTemplate::new(204))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let result = client.delete_item_etag("Tasks", 7, "\"1\"").await.unwrap();
        assert_eq!(result, serde_json::Value::Null);
    }
}
