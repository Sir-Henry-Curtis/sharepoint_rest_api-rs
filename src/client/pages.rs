/// Modern page, wiki page, document set, and content approval operations.
///
/// **Version notes:**
/// - Modern pages (`CanvasContent1`, comments, PromotedState): SP 2019+ / Online.
/// - Wiki and web-part pages: all SharePoint versions via file/list REST APIs.
/// - Document sets: SP 2010+ (requires Document Set content type installed on library).
/// - Content approval reports: SP 2010+ when content approval is enabled on a library.
use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

const SITE_PAGES: &str = "Site Pages";

impl SharePointClient {
    // ── Page reads ────────────────────────────────────────────────────────────

    /// List all pages in the Site Pages library.
    pub async fn get_site_pages(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/lists/getbytitle('Site%20Pages')/items").await?;
        Ok(unwrap_results(v))
    }

    /// Get a single page by item ID including canvas content and promotion state.
    ///
    /// **SP 2019+ / Online** for `CanvasContent1`, `PromotedState`, `BannerImageUrl`.
    pub async fn get_page(&self, item_id: u64) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})\
             ?$select=Id,Title,FileRef,CanvasContent1,LayoutWebpartsContent,\
             PageLayoutType,PromotedState,BannerImageUrl,Modified,Author/Title\
             &$expand=Author",
            enc(SITE_PAGES), item_id
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    /// Update fields on a page item. Common fields: `Title`, `PromotedState`,
    /// `CanvasContent1`, `LayoutWebpartsContent`, `BannerImageUrl`.
    ///
    /// **SP 2019+ / Online** required for canvas/promotion fields.
    pub async fn update_page(
        &self,
        item_id: u64,
        fields: &serde_json::Map<String, Value>,
    ) -> SpResult<Value> {
        let entity_path = format!(
            "/web/lists/getbytitle('{}')/ListItemEntityTypeFullName",
            enc(SITE_PAGES)
        );
        let et = self.get(&entity_path).await?;
        let entity_type = et
            .pointer("/d/ListItemEntityTypeFullName")
            .and_then(Value::as_str)
            .unwrap_or("SP.Data.SitePagesItem")
            .to_string();

        let mut body = serde_json::Map::new();
        body.insert(
            "__metadata".into(),
            json!({ "type": entity_type }),
        );
        body.extend(fields.clone());
        let body = Value::Object(body);

        let path = format!(
            "/web/lists/getbytitle('{}')/items({})",
            enc(SITE_PAGES), item_id
        );
        self.patch(&path, &body).await
    }

    /// Get the raw `CanvasContent1` string parsed as JSON.
    /// Returns an empty array if the field is absent or blank.
    ///
    /// **SP 2019+ / Online** — classic pages always return an empty array.
    pub async fn get_page_canvas_content(&self, item_id: u64) -> SpResult<Value> {
        let page = self.get_page(item_id).await?;
        let raw = page
            .pointer("/d/CanvasContent1")
            .or_else(|| page.get("CanvasContent1"))
            .and_then(Value::as_str)
            .unwrap_or("[]");
        let parsed: Value = serde_json::from_str(raw).unwrap_or(Value::Array(vec![]));
        Ok(parsed)
    }

    /// Replace the `CanvasContent1` field on a page. Provide the canvas as a
    /// JSON string (array of section objects).
    ///
    /// **SP 2019+ / Online.** The caller is responsible for re-publishing after update.
    pub async fn update_page_canvas_content(
        &self,
        item_id: u64,
        canvas_json: &str,
    ) -> SpResult<Value> {
        let mut fields = serde_json::Map::new();
        fields.insert("CanvasContent1".into(), Value::String(canvas_json.to_string()));
        self.update_page(item_id, &fields).await
    }

    /// Extract web part descriptors from `CanvasContent1`.
    ///
    /// Parses every canvas section and returns the `webPartData` objects found
    /// within column controls. Returns an empty list for classic/wiki pages.
    ///
    /// **SP 2019+ / Online.**
    pub async fn list_page_web_parts(&self, item_id: u64) -> SpResult<Vec<Value>> {
        let canvas = self.get_page_canvas_content(item_id).await?;
        let mut parts: Vec<Value> = Vec::new();
        if let Value::Array(sections) = &canvas {
            for section in sections {
                if let Some(Value::Array(cols)) = section.get("columns") {
                    for col in cols {
                        if let Some(Value::Array(controls)) = col.get("controls") {
                            for ctrl in controls {
                                if let Some(wp_data) = ctrl.get("webPartData") {
                                    parts.push(wp_data.clone());
                                }
                            }
                        }
                    }
                }
            }
        }
        Ok(parts)
    }

    // ── Page create ───────────────────────────────────────────────────────────

    /// Create a new modern page in the Site Pages library.
    ///
    /// After creation call `publish_file` with the page's `FileRef` to make it visible.
    pub async fn create_site_page(&self, title: &str) -> SpResult<Value> {
        let entity_path = format!(
            "/web/lists/getbytitle('{}')/ListItemEntityTypeFullName",
            enc(SITE_PAGES)
        );
        let et = self.get(&entity_path).await?;
        let entity_type = et
            .pointer("/d/ListItemEntityTypeFullName")
            .and_then(Value::as_str)
            .unwrap_or("SP.Data.SitePagesItem")
            .to_string();

        let body = json!({
            "__metadata": { "type": entity_type },
            "Title": title,
            "FileSystemObjectType": 0
        });
        let path = format!("/web/lists/getbytitle('{}')/items", enc(SITE_PAGES));
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    /// Copy a modern page: reads `CanvasContent1` from the source and creates
    /// a new page with that content and the given title.
    ///
    /// Returns the new page item. The new page is created as a draft; call
    /// `publish_file` to make it visible. **SP 2019+ / Online.**
    pub async fn copy_page(&self, source_item_id: u64, new_title: &str) -> SpResult<Value> {
        let source = self.get_page(source_item_id).await?;
        let canvas = source
            .pointer("/d/CanvasContent1")
            .or_else(|| source.get("CanvasContent1"))
            .and_then(Value::as_str)
            .unwrap_or("[]")
            .to_string();
        let layout = source
            .pointer("/d/LayoutWebpartsContent")
            .or_else(|| source.get("LayoutWebpartsContent"))
            .and_then(Value::as_str)
            .map(|s| s.to_string());

        let new_page = self.create_site_page(new_title).await?;
        let new_id = new_page
            .pointer("/d/Id")
            .or_else(|| new_page.get("Id"))
            .and_then(Value::as_u64)
            .unwrap_or(0);

        if new_id > 0 {
            let mut fields = serde_json::Map::new();
            fields.insert("CanvasContent1".into(), Value::String(canvas));
            if let Some(lw) = layout {
                fields.insert("LayoutWebpartsContent".into(), Value::String(lw));
            }
            let updated = self.update_page(new_id, &fields).await?;
            Ok(updated)
        } else {
            Ok(new_page)
        }
    }

    // ── Page lifecycle ────────────────────────────────────────────────────────

    /// Promote a page as a news post by setting `PromotedState` to 1.
    ///
    /// Call `publish_file` on the page's `FileRef` afterwards to make the
    /// promotion visible to readers. **SP 2019+ / Online.**
    pub async fn promote_page_as_news(&self, item_id: u64) -> SpResult<Value> {
        let mut fields = serde_json::Map::new();
        fields.insert("PromotedState".into(), json!(1));
        self.update_page(item_id, &fields).await
    }

    /// Demote a news post back to a regular page by setting `PromotedState` to 0.
    ///
    /// **SP 2019+ / Online.**
    pub async fn demote_page_from_news(&self, item_id: u64) -> SpResult<Value> {
        let mut fields = serde_json::Map::new();
        fields.insert("PromotedState".into(), json!(0));
        self.update_page(item_id, &fields).await
    }

    // ── Page comments ─────────────────────────────────────────────────────────

    /// List comments on a page item. **SP 2019+ / Online.**
    pub async fn get_page_comments(&self, item_id: u64) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/comments",
            enc(SITE_PAGES), item_id
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    /// Add a comment to a page item. **SP 2019+ / Online.**
    pub async fn add_page_comment(&self, item_id: u64, text: &str) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/comments",
            enc(SITE_PAGES), item_id
        );
        let body = json!({ "text": text });
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    /// Delete a comment by its ID. **SP 2019+ / Online.**
    pub async fn delete_page_comment(&self, item_id: u64, comment_id: u64) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/comments({})",
            enc(SITE_PAGES), item_id, comment_id
        );
        self.delete(&path).await
    }

    // ── Page social ───────────────────────────────────────────────────────────

    /// List users who liked a specific page item.
    /// Requires SharePoint 2019+ or SharePoint Online.
    pub async fn get_page_liked_by(&self, item_id: u64) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/likedBy",
            enc(SITE_PAGES), item_id
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    /// Like a page on behalf of the current user. Requires SP 2019+.
    pub async fn like_page(&self, item_id: u64) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/like",
            enc(SITE_PAGES), item_id
        );
        self.post_no_body(&path).await
    }

    /// Unlike a page on behalf of the current user. Requires SP 2019+.
    pub async fn unlike_page(&self, item_id: u64) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/unlike",
            enc(SITE_PAGES), item_id
        );
        self.post_no_body(&path).await
    }

    // ── Wiki and classic pages ─────────────────────────────────────────────────

    /// Create a wiki page in a folder using `AddTemplateFile`.
    ///
    /// `folder_server_relative_url` — server-relative URL of the target folder,
    /// e.g. `/sites/mysite/SitePages`.
    /// `page_name` — filename including `.aspx` extension.
    /// `html_content` — initial HTML body content for the `WikiField`.
    ///
    /// Compatible with all SharePoint versions. The page is created as a draft;
    /// call `publish_file` on the returned `ServerRelativeUrl` to publish.
    pub async fn create_wiki_page(
        &self,
        folder_server_relative_url: &str,
        page_name: &str,
        html_content: &str,
    ) -> SpResult<Value> {
        let full_url = format!("{}/{}", folder_server_relative_url.trim_end_matches('/'), page_name);
        let path = format!(
            "/web/GetFolderByServerRelativeUrl('{}')/Files/AddTemplateFile\
             (urlOfFile='{}',templateFileType=1)",
            enc(folder_server_relative_url),
            enc(&full_url)
        );
        let file_item = self.post_no_body(&path).await?;

        // Set the WikiField content on the created list item
        let item_url = file_item
            .pointer("/d/ListItemAllFields/__deferred/uri")
            .and_then(Value::as_str)
            .or_else(|| {
                // Build a relative path from the file's server-relative URL
                file_item.pointer("/d/ServerRelativeUrl").and_then(Value::as_str)
            });

        if let Some(_item_uri) = item_url {
            // Find the list item by file URL and update WikiField
            let item_path = format!(
                "/web/GetFileByServerRelativeUrl('{}')/ListItemAllFields",
                enc(&full_url)
            );
            let item_data = self.get(&item_path).await?;
            let item_id = item_data
                .pointer("/d/Id")
                .or_else(|| item_data.get("Id"))
                .and_then(Value::as_u64);

            if let Some(id) = item_id {
                // Find the containing list to patch the WikiField
                let list_name = folder_server_relative_url
                    .trim_start_matches('/')
                    .split('/')
                    .last()
                    .unwrap_or("SitePages");
                let et_path = format!(
                    "/web/lists/getbytitle('{}')/ListItemEntityTypeFullName",
                    enc(list_name)
                );
                let et = self.get(&et_path).await?;
                let entity_type = et
                    .pointer("/d/ListItemEntityTypeFullName")
                    .and_then(Value::as_str)
                    .unwrap_or("SP.Data.SitePagesItem")
                    .to_string();

                let patch_body = json!({
                    "__metadata": { "type": entity_type },
                    "WikiField": html_content
                });
                let patch_path = format!(
                    "/web/lists/getbytitle('{}')/items({})",
                    enc(list_name), id
                );
                let _ = self.patch(&patch_path, &patch_body).await;
            }
        }

        Ok(unwrap_d(file_item))
    }

    /// Update the HTML body of an existing wiki page by list item ID.
    ///
    /// Compatible with all SharePoint versions.
    pub async fn update_wiki_page(
        &self,
        list_title: &str,
        item_id: u64,
        html_content: &str,
    ) -> SpResult<Value> {
        let et_path = format!(
            "/web/lists/getbytitle('{}')/ListItemEntityTypeFullName",
            enc(list_title)
        );
        let et = self.get(&et_path).await?;
        let entity_type = et
            .pointer("/d/ListItemEntityTypeFullName")
            .and_then(Value::as_str)
            .unwrap_or("SP.Data.SitePagesItem")
            .to_string();

        let body = json!({
            "__metadata": { "type": entity_type },
            "WikiField": html_content
        });
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})",
            enc(list_title), item_id
        );
        self.patch(&path, &body).await
    }

    /// Create a classic web part page using `AddTemplateFile` (type 0 = StandardPage).
    ///
    /// `folder_server_relative_url` — server-relative URL of the target folder.
    /// `page_name` — filename including `.aspx` extension.
    ///
    /// Note: This creates an empty classic page. Adding web parts to it requires
    /// CSOM or manual edit; REST does not expose classic web part CRUD.
    ///
    /// Compatible with all SharePoint versions.
    pub async fn create_web_part_page(
        &self,
        folder_server_relative_url: &str,
        page_name: &str,
    ) -> SpResult<Value> {
        let full_url = format!("{}/{}", folder_server_relative_url.trim_end_matches('/'), page_name);
        let path = format!(
            "/web/GetFolderByServerRelativeUrl('{}')/Files/AddTemplateFile\
             (urlOfFile='{}',templateFileType=0)",
            enc(folder_server_relative_url),
            enc(&full_url)
        );
        let v = self.post_no_body(&path).await?;
        Ok(unwrap_d(v))
    }

    // ── Document sets ─────────────────────────────────────────────────────────

    /// Create a document set folder in a library.
    ///
    /// `lib_title` — display name of the document library.
    /// `parent_folder_url` — server-relative URL of the parent folder (or library root).
    /// `set_name` — name of the new document set.
    ///
    /// **Requires** the Document Set content type to be added to the library.
    /// REST creates the folder; use `sp_update_list_item` to set custom metadata.
    ///
    /// Compatible with SP 2010+ when the Document Set feature is activated.
    pub async fn create_document_set(
        &self,
        parent_folder_url: &str,
        set_name: &str,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/GetFolderByServerRelativeUrl('{}')/Folders/Add('{}')",
            enc(parent_folder_url),
            enc(set_name)
        );
        let v = self.post_no_body(&path).await?;
        Ok(unwrap_d(v))
    }

    /// List items (files and sub-folders) inside a document set folder.
    ///
    /// `folder_url` — server-relative URL of the document set folder.
    ///
    /// Returns files via the Folder's Files endpoint. Compatible with SP 2010+.
    pub async fn get_document_set_contents(&self, folder_url: &str) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/GetFolderByServerRelativeUrl('{}')/Files",
            enc(folder_url)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    // ── Content approval reports ──────────────────────────────────────────────

    /// Aggregate content approval status report for a library.
    ///
    /// Returns counts of Pending (2), Approved (0), and Rejected (1) items plus
    /// up to `max_items` (default 50) pending items for review.
    ///
    /// Requires content approval (`_ModerationStatus`) to be enabled on the library.
    /// Compatible with SP 2010+.
    pub async fn get_content_approval_report(
        &self,
        lib_title: &str,
        max_items: Option<usize>,
    ) -> SpResult<Value> {
        let limit = max_items.unwrap_or(50);

        let pending_path = format!(
            "/web/lists/getbytitle('{}')/items\
             ?$filter=OData__ModerationStatus eq 2\
             &$select=Id,Title,FileRef,OData__ModerationStatus,OData__ModerationComments,Modified,Editor/Title\
             &$expand=Editor&$top={}",
            enc(lib_title), limit
        );
        let approved_count_path = format!(
            "/web/lists/getbytitle('{}')/items\
             ?$filter=OData__ModerationStatus eq 0&$select=Id&$top=1000",
            enc(lib_title)
        );
        let rejected_count_path = format!(
            "/web/lists/getbytitle('{}')/items\
             ?$filter=OData__ModerationStatus eq 1\
             &$select=Id,Title,FileRef,OData__ModerationComments,Modified\
             &$top={}",
            enc(lib_title), limit
        );

        let pending_v = self.get(&pending_path).await?;
        let approved_v = self.get(&approved_count_path).await?;
        let rejected_v = self.get(&rejected_count_path).await?;

        let pending_items = unwrap_results(pending_v);
        let approved_items = unwrap_results(approved_v);
        let rejected_items = unwrap_results(rejected_v);

        Ok(json!({
            "library": lib_title,
            "summary": {
                "pending_count": pending_items.len(),
                "approved_count": approved_items.len(),
                "rejected_count": rejected_items.len()
            },
            "pending_items": pending_items,
            "rejected_items": rejected_items
        }))
    }
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}

#[cfg(test)]
mod tests {
    use wiremock::matchers::{method, path_regex};
    use wiremock::{Mock, MockServer, ResponseTemplate};
    use serde_json::json;
    use crate::config::{AuthMode, Config};
    use super::*;

    fn make_client(base_url: &str) -> SharePointClient {
        SharePointClient::new(Config {
            site_url: base_url.trim_end_matches('/').to_string(),
            auth: AuthMode::None,
            tls_accept_invalid: false,
            timeout_secs: 5,
            read_only: false,
            max_retries: 0,
            max_concurrent: 0,
            audit_log: false,
        max_connections: 0,
        keep_alive_secs: 90,
        })
        .unwrap()
    }

    fn d_wrap(v: serde_json::Value) -> serde_json::Value {
        json!({ "d": v })
    }

    fn results_wrap(items: Vec<serde_json::Value>) -> serde_json::Value {
        json!({ "d": { "results": items } })
    }

    #[tokio::test]
    async fn get_page_returns_item() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path_regex(r"/_api/web/lists.*items\(42\)"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                d_wrap(json!({ "Id": 42, "Title": "Home", "CanvasContent1": "[]" }))
            ))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let page = client.get_page(42).await.unwrap();
        assert_eq!(page.get("Id").and_then(|v| v.as_u64()), Some(42));
    }

    #[tokio::test]
    async fn list_page_web_parts_parses_canvas() {
        let server = MockServer::start().await;
        let canvas = json!([{
            "columns": [{
                "controls": [{
                    "webPartData": { "id": "abc", "title": "Image" }
                }]
            }]
        }]);
        Mock::given(method("GET"))
            .and(path_regex(r"/_api/web/lists.*items\(10\)"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                d_wrap(json!({ "Id": 10, "CanvasContent1": canvas.to_string() }))
            ))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let parts = client.list_page_web_parts(10).await.unwrap();
        assert_eq!(parts.len(), 1);
        assert_eq!(parts[0].get("title").and_then(|v| v.as_str()), Some("Image"));
    }

    #[tokio::test]
    async fn get_page_comments_returns_list() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path_regex(r"/_api/web/lists.*items\(5\)/comments"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                results_wrap(vec![json!({ "id": "1", "text": "Great post!" })])
            ))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let comments = client.get_page_comments(5).await.unwrap();
        assert_eq!(comments.len(), 1);
    }

    #[tokio::test]
    async fn get_content_approval_report_returns_counts() {
        let server = MockServer::start().await;
        // All three sub-requests hit list items — match by path prefix only
        // (ModerationStatus filter is in the query string, not the path)
        Mock::given(method("GET"))
            .and(path_regex(r"/_api/web/lists.*items"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                results_wrap(vec![json!({ "Id": 1, "Title": "Doc" })])
            ))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let report = client.get_content_approval_report("Documents", Some(10)).await.unwrap();
        assert!(report.get("summary").is_some());
        assert_eq!(report["library"].as_str(), Some("Documents"));
    }

    #[tokio::test]
    async fn promote_page_as_news_patches_field() {
        let server = MockServer::start().await;
        // Entity type lookup
        Mock::given(method("GET"))
            .and(path_regex(r"ListItemEntityTypeFullName"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                d_wrap(json!({ "ListItemEntityTypeFullName": "SP.Data.SitePagesItem" }))
            ))
            .mount(&server)
            .await;
        // Digest for the PATCH request
        Mock::given(method("POST"))
            .and(wiremock::matchers::path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                json!({ "d": { "GetContextWebInformation": { "FormDigestValue": "digest" } } })
            ))
            .mount(&server)
            .await;
        Mock::given(method("PATCH"))
            .and(path_regex(r"/_api/web/lists.*items\(7\)"))
            .respond_with(ResponseTemplate::new(200).set_body_json(json!({})))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let result = client.promote_page_as_news(7).await;
        assert!(result.is_ok());
    }
}
