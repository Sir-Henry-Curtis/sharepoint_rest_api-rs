use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_results};

/// Parameters for a SharePoint change query (`SP.ChangeQuery`).
///
/// Pass a `change_token_start` obtained from a prior response to resume an
/// incremental sync from exactly that point.  Omit it to retrieve all
/// recorded changes (subject to server-side retention limits).
pub struct ChangeQuery<'a> {
    /// Resume from this token (from a previous change object's `ChangeToken.StringValue`).
    pub change_token_start: Option<&'a str>,
    // ── Change types ──────────────────────────────────────────────────────────
    pub add: bool,
    pub update: bool,
    pub delete_object: bool,
    pub rename: bool,
    pub move_: bool,
    pub restore: bool,
    // ── Object types ──────────────────────────────────────────────────────────
    pub item: bool,
    pub file: bool,
    pub folder: bool,
    pub list: bool,
    pub web: bool,
    /// Recurse into all sub-folders when querying a list.
    pub recursive_all: bool,
}

impl Default for ChangeQuery<'_> {
    fn default() -> Self {
        Self {
            change_token_start: None,
            add: true,
            update: true,
            delete_object: true,
            rename: true,
            move_: true,
            restore: true,
            item: true,
            file: true,
            folder: true,
            list: false,
            web: false,
            recursive_all: false,
        }
    }
}

impl SharePointClient {
    // ── Web-level change query ────────────────────────────────────────────────

    /// Retrieve changes at the site-web level since the given change token.
    pub async fn get_web_changes(&self, q: &ChangeQuery<'_>) -> SpResult<Vec<Value>> {
        let body = build_query_body(q);
        let v = self.post("/web/GetChanges", &body).await?;
        Ok(unwrap_results(v))
    }

    // ── List-level change query ───────────────────────────────────────────────

    /// Retrieve changes on a specific list since the given change token.
    pub async fn get_list_changes(&self, list_title: &str, q: &ChangeQuery<'_>) -> SpResult<Vec<Value>> {
        let path = format!("/web/lists/getbytitle('{}')/GetChanges", enc(list_title));
        let body = build_query_body(q);
        let v = self.post(&path, &body).await?;
        Ok(unwrap_results(v))
    }

    // ── GetListItemChangesSinceToken ──────────────────────────────────────────

    /// Synchronise list items using Microsoft's `GetListItemChangesSinceToken` endpoint.
    ///
    /// This is the documented incremental-sync API for SharePoint lists, complementing
    /// `SP.ChangeQuery`.  Unlike `get_list_changes`, the response includes full item
    /// field values alongside the change metadata.
    ///
    /// Pass `sync_token = None` on the first call to retrieve all items; subsequent calls
    /// pass the token from the previous response to receive only items changed since then.
    ///
    /// The response body is a JSON object whose `d.GetListItemChangesSinceToken` field
    /// contains an XML string.  Parse `<z:row>` elements for item data and extract the
    /// `NewChangeToken` attribute from `<rs:data>` for use in the next incremental call.
    pub async fn get_list_items_since_token(
        &self,
        list_title: &str,
        sync_token: Option<&str>,
        row_limit: u32,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/GetListItemChangesSinceToken",
            enc(list_title)
        );
        let mut query = json!({
            "__metadata": { "type": "SP.ChangeLogItemQuery" },
            "RowLimit": row_limit.to_string()
        });
        if let Some(token) = sync_token {
            query["ChangeToken"] = json!(token);
        }
        let body = json!({ "query": query });
        self.post(&path, &body).await
    }
}

fn build_query_body(q: &ChangeQuery<'_>) -> Value {
    let mut query = json!({
        "__metadata": { "type": "SP.ChangeQuery" },
        "Add": q.add,
        "Update": q.update,
        "DeleteObject": q.delete_object,
        "Rename": q.rename,
        "Move": q.move_,
        "Restore": q.restore,
        "Item": q.item,
        "File": q.file,
        "Folder": q.folder,
        "List": q.list,
        "Web": q.web,
        "RecursiveAll": q.recursive_all
    });
    if let Some(token) = q.change_token_start {
        query["ChangeTokenStart"] = json!({
            "__metadata": { "type": "SP.ChangeToken" },
            "StringValue": token
        });
    }
    json!({ "query": query })
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;
    use wiremock::{Mock, MockServer, ResponseTemplate};
    use wiremock::matchers::{method, path};

    fn test_config(base_url: &str) -> crate::config::Config {
        crate::config::Config {
            site_url: base_url.trim_end_matches('/').to_string(),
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

    #[tokio::test]
    async fn get_list_changes_returns_vec() {
        let server = MockServer::start().await;
        // Digest endpoint
        Mock::given(method("POST"))
            .and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(json!({
                "d": { "GetContextWebInformation": { "FormDigestValue": "d" } }
            })))
            .mount(&server)
            .await;
        // GetChanges endpoint
        Mock::given(method("POST"))
            .and(path("/_api/web/lists/getbytitle('Documents')/GetChanges"))
            .respond_with(ResponseTemplate::new(200).set_body_json(json!({
                "d": { "results": [
                    { "ChangeType": 1, "ItemId": 1 },
                    { "ChangeType": 2, "ItemId": 2 }
                ]}
            })))
            .mount(&server)
            .await;

        let client = crate::client::SharePointClient::new(test_config(&server.uri())).unwrap();
        let changes = client.get_list_changes("Documents", &ChangeQuery::default()).await.unwrap();
        assert_eq!(changes.len(), 2);
        assert_eq!(changes[0]["ChangeType"], 1);
    }

    #[tokio::test]
    async fn get_list_items_since_token_returns_xml_string() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(json!({
                "d": { "GetContextWebInformation": { "FormDigestValue": "d" } }
            })))
            .mount(&server).await;
        Mock::given(method("POST"))
            .and(path("/_api/web/lists/getbytitle('Tasks')/GetListItemChangesSinceToken"))
            .respond_with(ResponseTemplate::new(200).set_body_json(json!({
                "d": { "GetListItemChangesSinceToken": "<listitems NewChangeToken=\"1234\"/>" }
            })))
            .mount(&server).await;

        let client = crate::client::SharePointClient::new(test_config(&server.uri())).unwrap();
        let v = client.get_list_items_since_token("Tasks", None, 100).await.unwrap();
        assert!(v.pointer("/d/GetListItemChangesSinceToken").is_some());
    }
}
