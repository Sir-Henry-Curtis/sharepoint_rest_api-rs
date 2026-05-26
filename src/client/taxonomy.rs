/// Managed Metadata Term Store via the SharePoint REST v2.1 API.
///
/// **Version requirement:** SharePoint 2019 / Subscription Edition or SharePoint Online.
/// For SharePoint 2013/2016 use the CSOM taxonomy service or raw SOAP calls —
/// the v2.1 endpoint does not exist on older farms.
use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_results};

fn unwrap_v2(v: Value) -> Vec<Value> {
    v.get("value")
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default()
}

impl SharePointClient {
    // ── Term store ────────────────────────────────────────────────────────────

    /// Get the default term store info (id, name, defaultLanguageTag, languageTags).
    /// Requires SP 2019+.
    pub async fn get_term_store(&self) -> SpResult<Value> {
        self.get("/v2.1/termstore").await
    }

    // ── Term groups ───────────────────────────────────────────────────────────

    /// List all term groups in the default term store. Requires SP 2019+.
    pub async fn get_term_store_groups(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/v2.1/termstore/groups").await?;
        Ok(unwrap_v2(v))
    }

    /// Get a single term group by its GUID. Requires SP 2019+.
    pub async fn get_term_group(&self, group_id: &str) -> SpResult<Value> {
        let path = format!("/v2.1/termstore/groups/{}", group_id);
        self.get(&path).await
    }

    /// Create a term group in the default term store. Requires SP 2019+.
    pub async fn create_term_group(
        &self,
        name: &str,
        description: Option<&str>,
    ) -> SpResult<Value> {
        let mut body = json!({ "displayName": name });
        if let Some(d) = description {
            body["description"] = json!(d);
        }
        self.post("/v2.1/termstore/groups", &body).await
    }

    /// Rename or update the description of a term group. Requires SP 2019+.
    pub async fn update_term_group(
        &self,
        group_id: &str,
        name: Option<&str>,
        description: Option<&str>,
    ) -> SpResult<Value> {
        let path = format!("/v2.1/termstore/groups/{}", group_id);
        let mut body = json!({});
        if let Some(n) = name { body["displayName"] = json!(n); }
        if let Some(d) = description { body["description"] = json!(d); }
        self.patch(&path, &body).await
    }

    /// Delete a term group (and all its sets and terms). Requires SP 2019+.
    pub async fn delete_term_group(&self, group_id: &str) -> SpResult<Value> {
        let path = format!("/v2.1/termstore/groups/{}", group_id);
        self.delete(&path).await
    }

    // ── Term sets ─────────────────────────────────────────────────────────────

    /// List all term sets within a group (by group GUID). Requires SP 2019+.
    pub async fn get_term_sets(&self, group_id: &str) -> SpResult<Vec<Value>> {
        let path = format!("/v2.1/termstore/groups/{}/sets", group_id);
        let v = self.get(&path).await?;
        Ok(unwrap_v2(v))
    }

    /// Get a single term set by its GUID. Requires SP 2019+.
    pub async fn get_term_set(&self, set_id: &str) -> SpResult<Value> {
        let path = format!("/v2.1/termstore/sets/{}", set_id);
        self.get(&path).await
    }

    /// Create a term set inside a group. `language_tag` is BCP-47 (e.g. `"en-US"`).
    /// Requires SP 2019+.
    pub async fn create_term_set(
        &self,
        group_id: &str,
        name: &str,
        language_tag: &str,
        description: Option<&str>,
    ) -> SpResult<Value> {
        let mut body = json!({
            "displayName": name,
            "parentGroup": { "id": group_id },
            "localizedNames": [{ "languageTag": language_tag, "name": name }],
        });
        if let Some(d) = description {
            body["description"] = json!(d);
        }
        self.post("/v2.1/termstore/sets", &body).await
    }

    /// Update a term set's description or open/closed status. Requires SP 2019+.
    pub async fn update_term_set(
        &self,
        set_id: &str,
        description: Option<&str>,
        is_open: Option<bool>,
    ) -> SpResult<Value> {
        let path = format!("/v2.1/termstore/sets/{}", set_id);
        let mut body = json!({});
        if let Some(d) = description { body["description"] = json!(d); }
        if let Some(o) = is_open { body["isOpen"] = json!(o); }
        self.patch(&path, &body).await
    }

    /// Delete a term set and all its terms. Requires SP 2019+.
    pub async fn delete_term_set(&self, set_id: &str) -> SpResult<Value> {
        let path = format!("/v2.1/termstore/sets/{}", set_id);
        self.delete(&path).await
    }

    // ── Terms ─────────────────────────────────────────────────────────────────

    /// List all terms in a term set (by set GUID). Requires SP 2019+.
    pub async fn get_terms(&self, set_id: &str) -> SpResult<Vec<Value>> {
        let path = format!("/v2.1/termstore/sets/{}/terms", set_id);
        let v = self.get(&path).await?;
        Ok(unwrap_v2(v))
    }

    /// Get a single term by its GUID within a set. Requires SP 2019+.
    pub async fn get_term(&self, set_id: &str, term_id: &str) -> SpResult<Value> {
        let path = format!("/v2.1/termstore/sets/{}/terms/{}", set_id, term_id);
        self.get(&path).await
    }

    /// Create a top-level term in a term set. `language_tag` should be BCP-47
    /// such as `"en-US"`. Requires SP 2019+.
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

    /// Create a child term under an existing parent term. Requires SP 2019+.
    pub async fn create_child_term(
        &self,
        set_id: &str,
        parent_term_id: &str,
        label: &str,
        language_tag: &str,
    ) -> SpResult<Value> {
        let path = format!("/v2.1/termstore/sets/{}/terms/{}/children", set_id, parent_term_id);
        let body = json!({
            "labels": [{ "languageTag": language_tag, "name": label, "isDefault": true }]
        });
        self.post(&path, &body).await
    }

    /// Update a term — rename its default label, change descriptions, or deprecate it.
    ///
    /// `labels` replaces the full label list; omit to leave unchanged.
    /// Each label entry: `{"languageTag": "en-US", "name": "Label", "isDefault": true}`.
    /// `descriptions` entries: `{"languageTag": "en-US", "description": "..."}`.
    /// Requires SP 2019+.
    pub async fn update_term(
        &self,
        set_id: &str,
        term_id: &str,
        labels: Option<&Value>,
        descriptions: Option<&Value>,
        is_deprecated: Option<bool>,
    ) -> SpResult<Value> {
        let path = format!("/v2.1/termstore/sets/{}/terms/{}", set_id, term_id);
        let mut body = json!({});
        if let Some(l) = labels { body["labels"] = l.clone(); }
        if let Some(d) = descriptions { body["descriptions"] = d.clone(); }
        if let Some(dep) = is_deprecated { body["isDeprecated"] = json!(dep); }
        self.patch(&path, &body).await
    }

    /// Delete a term by its GUID. Requires SP 2019+.
    pub async fn delete_term(&self, set_id: &str, term_id: &str) -> SpResult<Value> {
        let path = format!("/v2.1/termstore/sets/{}/terms/{}", set_id, term_id);
        self.delete(&path).await
    }

    // ── Hierarchy ─────────────────────────────────────────────────────────────

    /// Get the direct children of a term. Requires SP 2019+.
    pub async fn get_term_children(&self, set_id: &str, term_id: &str) -> SpResult<Vec<Value>> {
        let path = format!("/v2.1/termstore/sets/{}/terms/{}/children", set_id, term_id);
        let v = self.get(&path).await?;
        Ok(unwrap_v2(v))
    }

    /// Get all relations (parent, synonym, etc.) for a term. Requires SP 2019+.
    pub async fn get_term_relations(&self, set_id: &str, term_id: &str) -> SpResult<Vec<Value>> {
        let path = format!("/v2.1/termstore/sets/{}/terms/{}/relations", set_id, term_id);
        let v = self.get(&path).await?;
        Ok(unwrap_v2(v))
    }

    // ── Search ────────────────────────────────────────────────────────────────

    /// Search for terms by label across the term store (or within a specific set).
    ///
    /// Optionally filter by `set_id` and `language_tag` (BCP-47). Requires SP 2019+.
    pub async fn search_terms(
        &self,
        label: &str,
        set_id: Option<&str>,
        language_tag: Option<&str>,
    ) -> SpResult<Vec<Value>> {
        let mut body = json!({ "label": label });
        if let Some(s) = set_id { body["setId"] = json!(s); }
        if let Some(l) = language_tag { body["languageTag"] = json!(l); }
        let v = self.post("/v2.1/termstore/searchTerm", &body).await?;
        Ok(v.get("value").and_then(|v| v.as_array()).cloned().unwrap_or_default())
    }

    // ── Taxonomy field ────────────────────────────────────────────────────────

    /// Create a managed metadata (TaxonomyFieldType) column on a list.
    ///
    /// **Notes on wiring:**
    /// The REST API creates the field scaffold. For full term store wiring on
    /// SharePoint On-Premises 2016/2019, a second PATCH to the hidden `TaxCatchAll`
    /// note field may be required. SharePoint Online typically auto-wires the field
    /// when `SspId` and `TermSetId` are supplied.
    ///
    /// `allow_multiple` creates a `TaxonomyFieldTypeMulti` instead of single-value.
    pub async fn create_taxonomy_field(
        &self,
        list_title: &str,
        field_title: &str,
        set_id: &str,
        allow_multiple: bool,
        required: bool,
    ) -> SpResult<Value> {
        let type_str = if allow_multiple { "TaxonomyFieldTypeMulti" } else { "TaxonomyFieldType" };
        // First create the base field
        let path = format!("/web/lists/getbytitle('{}')/fields", list_title.replace('\'', "''"));
        let body = json!({
            "__metadata": { "type": "SP.FieldCreationInformation" },
            "Title": field_title,
            "FieldTypeKind": 1,
            "Required": required,
            "TypeAsString": type_str,
        });
        let created = self.post(&path, &body).await?;

        // Attempt to wire term set via PATCH — succeeds on SPO, may need manual wiring on-prem
        if let Some(internal_name) = created
            .pointer("/d/InternalName")
            .or_else(|| created.get("InternalName"))
            .and_then(|v| v.as_str())
        {
            let patch_path = format!(
                "/web/lists/getbytitle('{}')/fields/getbyinternalnameortitle('{}')",
                list_title.replace('\'', "''"),
                internal_name.replace('\'', "''")
            );
            let wire_body = json!({
                "__metadata": { "type": "SP.FieldTaxonomy" },
                "SspId": "00000000-0000-0000-0000-000000000000",
                "TermSetId": set_id,
                "AnchorId": "00000000-0000-0000-0000-000000000000",
            });
            // Best-effort — ignore errors here so the field is still returned
            let _ = self.patch(&patch_path, &wire_body).await;
        }

        Ok(created)
    }

    // ── Legacy compatibility (SP 2013/2016) ───────────────────────────────────

    /// List taxonomy fields on a list using the v1 REST API.
    ///
    /// Returns fields whose `TypeAsString` is `TaxonomyFieldType` or
    /// `TaxonomyFieldTypeMulti`. Compatible with SharePoint 2013+.
    pub async fn get_list_taxonomy_fields(&self, list_title: &str) -> SpResult<Vec<Value>> {
        let path = format!("/web/lists/getbytitle('{}')/fields", list_title.replace('\'', "''"));
        let v = self.get_with_query(&path, &[("$filter", "substringof('TaxonomyFieldType', TypeAsString)")]).await?;
        Ok(unwrap_results(v))
    }
}

// ── Tests ─────────────────────────────────────────────────────────────────────

#[cfg(test)]
mod tests {
    use super::*;
    use wiremock::{Mock, MockServer, ResponseTemplate};
    use wiremock::matchers::{method, path};

    fn test_cfg(base_url: &str) -> crate::config::Config {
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
    async fn get_term_store_groups_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/v2.1/termstore/groups"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "value": [
                    {"id": "g1", "displayName": "Site Collection - Contoso", "description": ""},
                    {"id": "g2", "displayName": "People", "description": ""},
                ]
            })))
            .mount(&server).await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let groups = client.get_term_store_groups().await.unwrap();
        assert_eq!(groups.len(), 2);
        assert_eq!(groups[0]["displayName"], "Site Collection - Contoso");
    }

    #[tokio::test]
    async fn create_term_group_posts_display_name() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/_api/v2.1/termstore/groups"))
            .respond_with(ResponseTemplate::new(201).set_body_json(serde_json::json!({
                "id": "new-group-id", "displayName": "MyGroup"
            })))
            .mount(&server).await;

        // Also mock contextinfo for digest
        Mock::given(method("POST"))
            .and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"GetContextWebInformation": {"FormDigestValue": "digest"}}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let result = client.create_term_group("MyGroup", Some("A test group")).await.unwrap();
        assert_eq!(result["displayName"], "MyGroup");
    }

    #[tokio::test]
    async fn get_term_set_returns_value() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/v2.1/termstore/sets/set-123"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "id": "set-123", "displayName": "Departments", "isOpen": true
            })))
            .mount(&server).await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let set = client.get_term_set("set-123").await.unwrap();
        assert_eq!(set["displayName"], "Departments");
    }

    #[tokio::test]
    async fn get_terms_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/v2.1/termstore/sets/set-abc/terms"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "value": [
                    {"id": "t1", "labels": [{"name": "Finance", "isDefault": true}]},
                    {"id": "t2", "labels": [{"name": "HR", "isDefault": true}]},
                ]
            })))
            .mount(&server).await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let terms = client.get_terms("set-abc").await.unwrap();
        assert_eq!(terms.len(), 2);
    }

    #[tokio::test]
    async fn get_term_children_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/v2.1/termstore/sets/set-abc/terms/t1/children"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "value": [
                    {"id": "t1-1", "labels": [{"name": "Accounts Payable", "isDefault": true}]},
                ]
            })))
            .mount(&server).await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let children = client.get_term_children("set-abc", "t1").await.unwrap();
        assert_eq!(children.len(), 1);
        assert_eq!(children[0]["id"], "t1-1");
    }

    #[tokio::test]
    async fn search_terms_posts_label() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/_api/v2.1/termstore/searchTerm"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "value": [
                    {"id": "t1", "labels": [{"name": "Finance", "isDefault": true}], "setId": "set-abc"},
                ]
            })))
            .mount(&server).await;

        Mock::given(method("POST"))
            .and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"GetContextWebInformation": {"FormDigestValue": "digest"}}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let results = client.search_terms("Finance", None, Some("en-US")).await.unwrap();
        assert_eq!(results.len(), 1);
        assert_eq!(results[0]["id"], "t1");
    }
}
