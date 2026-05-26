use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

impl SharePointClient {
    pub async fn get_lists(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/lists").await?;
        Ok(unwrap_results(v))
    }

    pub async fn get_list(&self, title: &str) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')", enc(title));
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_list_by_id(&self, id: &str) -> SpResult<Value> {
        let path = format!("/web/lists('{}')", id);
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn create_list(&self, title: &str, description: &str, template: u32) -> SpResult<Value> {
        let body = json!({
            "__metadata": { "type": "SP.List" },
            "Title": title,
            "Description": description,
            "BaseTemplate": template,
            "AllowContentTypes": true,
            "ContentTypesEnabled": false
        });
        let v = self.post("/web/lists", &body).await?;
        Ok(unwrap_d(v))
    }

    pub async fn update_list(&self, title: &str, updates: &Value) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')", enc(title));
        let mut body = updates.clone();
        body["__metadata"] = json!({ "type": "SP.List" });
        self.patch(&path, &body).await
    }

    pub async fn delete_list(&self, title: &str) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')", enc(title));
        self.delete(&path).await
    }

    // ── Fields ────────────────────────────────────────────────────────────────

    pub async fn get_list_fields(&self, list_title: &str) -> SpResult<Vec<Value>> {
        let path = format!("/web/lists/getbytitle('{}')/fields", enc(list_title));
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    pub async fn get_list_field(&self, list_title: &str, field_name: &str) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/fields/getbytitle('{}')",
            enc(list_title),
            enc(field_name)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn add_list_field(&self, list_title: &str, field_def: &Value) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')/fields", enc(list_title));
        let v = self.post(&path, field_def).await?;
        Ok(unwrap_d(v))
    }

    pub async fn update_list_field(&self, list_title: &str, field_name: &str, updates: &Value) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/fields/getbytitle('{}')",
            enc(list_title),
            enc(field_name)
        );
        self.patch(&path, updates).await
    }

    pub async fn delete_list_field(&self, list_title: &str, field_name: &str) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/fields/getbytitle('{}')",
            enc(list_title),
            enc(field_name)
        );
        self.delete(&path).await
    }

    // ── Content Types ─────────────────────────────────────────────────────────

    pub async fn get_content_types(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/contenttypes").await?;
        Ok(unwrap_results(v))
    }

    pub async fn get_content_type(&self, id: &str) -> SpResult<Value> {
        let path = format!("/web/contenttypes/getbyid('{}')", enc(id));
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn create_content_type(&self, def: &Value) -> SpResult<Value> {
        let v = self.post("/web/contenttypes", def).await?;
        Ok(unwrap_d(v))
    }

    pub async fn delete_content_type(&self, id: &str) -> SpResult<Value> {
        let path = format!("/web/contenttypes/getbyid('{}')", enc(id));
        self.delete(&path).await
    }

    // ── List content types ────────────────────────────────────────────────────

    /// Get all content types associated with a specific list or library.
    pub async fn get_list_content_types(&self, list_title: &str) -> SpResult<Vec<Value>> {
        let path = format!("/web/lists/getbytitle('{}')/contenttypes", enc(list_title));
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    /// Get all field links (field-to-content-type associations) for a list content type.
    pub async fn get_list_content_type_field_links(
        &self,
        list_title: &str,
        ct_id: &str,
    ) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/lists/getbytitle('{}')/contenttypes('{}')/fieldlinks",
            enc(list_title),
            enc(ct_id)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    /// Add a field to a list content type as a field link.
    pub async fn add_list_content_type_field_link(
        &self,
        list_title: &str,
        ct_id: &str,
        field_internal_name: &str,
        required: bool,
        hidden: bool,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/contenttypes('{}')/fieldlinks",
            enc(list_title),
            enc(ct_id)
        );
        let body = json!({
            "__metadata": {"type": "SP.FieldLink"},
            "FieldInternalName": field_internal_name,
            "Required": required,
            "Hidden": hidden
        });
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    /// Remove a field link from a list content type by its GUID.
    pub async fn delete_list_content_type_field_link(
        &self,
        list_title: &str,
        ct_id: &str,
        field_link_id: &str,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/contenttypes('{}')/fieldlinks('{}')",
            enc(list_title),
            enc(ct_id),
            enc(field_link_id)
        );
        self.delete(&path).await
    }

    // ── RenderListDataAsStream ────────────────────────────────────────────────

    /// Query a list using `RenderListDataAsStream`, which supports paging tokens,
    /// grouped views, and modern SharePoint list rendering.
    ///
    /// `view_xml` is the full `<View>` XML including `<Query>` and `<RowLimit>`.
    /// Returns the raw response object with `Row`, `NextHref`, `FirstRow`, and `LastRow` fields.
    pub async fn render_list_data_as_stream(
        &self,
        list_title: &str,
        view_xml: &str,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/RenderListDataAsStream",
            enc(list_title)
        );
        let body = json!({
            "parameters": {
                "__metadata": {"type": "SP.RenderListDataParameters"},
                "ViewXml": view_xml,
                "RenderOptions": 2,
                "AllowMultipleValueFilterForTaxonomyFields": true,
            }
        });
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    // ── Create field from XML ─────────────────────────────────────────────────

    /// Create a list field from raw CAML `<Field>` schema XML.
    ///
    /// Use for advanced field types (Lookup, Managed Metadata, Calculated) not
    /// easily expressed through `add_list_field`. Example:
    /// `<Field Type='Note' DisplayName='Notes' Name='Notes' StaticName='Notes'/>`
    pub async fn create_field_from_xml(
        &self,
        list_title: &str,
        schema_xml: &str,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/fields/createFieldAsXml",
            enc(list_title)
        );
        let body = json!({
            "parameters": {
                "__metadata": {"type": "SP.XmlSchemaFieldCreationInformation"},
                "SchemaXml": schema_xml
            }
        });
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    // ── List subscriptions (webhooks) ─────────────────────────────────────────

    /// Get all webhook subscriptions on a list. Pass the list GUID (not title).
    /// Note: Webhooks are primarily supported on SharePoint Online and SharePoint 2019+.
    pub async fn get_list_subscriptions(&self, list_id: &str) -> SpResult<Vec<Value>> {
        let path = format!("/web/lists('{}')/subscriptions", list_id);
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    /// Register a webhook on a list. `list_id` is the list GUID.
    /// `expiration_datetime` is ISO 8601 (max 180 days from now for SharePoint Online),
    /// e.g. `"2026-11-01T00:00:00Z"`.
    pub async fn add_list_subscription(
        &self,
        list_id: &str,
        notification_url: &str,
        expiration_datetime: &str,
        client_state: Option<&str>,
    ) -> SpResult<Value> {
        let path = format!("/web/lists('{}')/subscriptions", list_id);
        let resource = format!("{}/_api/web/lists('{}')", self.config.site_url, list_id);
        let mut body = json!({
            "resource": resource,
            "notificationUrl": notification_url,
            "expirationDateTime": expiration_datetime,
        });
        if let Some(state) = client_state {
            body["clientState"] = json!(state);
        }
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    /// Renew or update a webhook subscription's expiration date.
    pub async fn update_list_subscription(
        &self,
        list_id: &str,
        subscription_id: &str,
        expiration_datetime: &str,
    ) -> SpResult<Value> {
        let path = format!("/web/lists('{}')/subscriptions('{}')", list_id, subscription_id);
        let body = json!({ "expirationDateTime": expiration_datetime });
        self.patch(&path, &body).await
    }

    /// Delete a webhook subscription by subscription ID.
    pub async fn delete_list_subscription(
        &self,
        list_id: &str,
        subscription_id: &str,
    ) -> SpResult<Value> {
        let path = format!("/web/lists('{}')/subscriptions('{}')", list_id, subscription_id);
        self.delete(&path).await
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

    fn digest_mock(body: serde_json::Value) -> ResponseTemplate {
        ResponseTemplate::new(200).set_body_json(body)
    }

    #[tokio::test]
    async fn get_lists_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET")).and(path("/_api/web/lists"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"results": [
                    {"Title": "Documents", "BaseTemplate": 101},
                    {"Title": "Tasks", "BaseTemplate": 107}
                ]}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let lists = client.get_lists().await.unwrap();
        assert_eq!(lists.len(), 2);
        assert_eq!(lists[0]["Title"], "Documents");
    }

    #[tokio::test]
    async fn get_list_unwraps_d() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/lists/getbytitle('Documents')"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"Title": "Documents", "Id": "guid-123", "ItemCount": 42}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let list = client.get_list("Documents").await.unwrap();
        assert_eq!(list["Title"], "Documents");
        assert_eq!(list["ItemCount"], 42);
    }

    #[tokio::test]
    async fn get_list_by_id_unwraps_d() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/lists('guid-abc')"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"Title": "MyList", "Id": "guid-abc"}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let list = client.get_list_by_id("guid-abc").await.unwrap();
        assert_eq!(list["Title"], "MyList");
    }

    #[tokio::test]
    async fn create_list_sends_post_with_digest() {
        let server = MockServer::start().await;
        Mock::given(method("POST")).and(path("/_api/contextinfo"))
            .respond_with(digest_mock(serde_json::json!({
                "d": {"GetContextWebInformation": {"FormDigestValue": "d1"}}
            })))
            .mount(&server).await;
        Mock::given(method("POST")).and(path("/_api/web/lists"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"Title": "New List", "Id": "new-guid"}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let result = client.create_list("New List", "desc", 100).await.unwrap();
        assert_eq!(result["Title"], "New List");
    }

    #[tokio::test]
    async fn get_list_fields_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/lists/getbytitle('Tasks')/fields"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"results": [{"Title": "Title"}, {"Title": "Status"}]}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let fields = client.get_list_fields("Tasks").await.unwrap();
        assert_eq!(fields.len(), 2);
    }
}
