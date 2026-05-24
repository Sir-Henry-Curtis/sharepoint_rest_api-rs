/// Modern page operations via the SitePages library.
///
/// Pages are list items in the `Site Pages` library. Publishing uses the
/// existing `publish_file` method. Canvas content editing (regions/web parts)
/// requires the `CanvasContent1` field which contains JSON-encoded page layout.
///
/// **Version note:** Modern pages require SharePoint 2019+ or SharePoint Online.
/// Classic wiki/web-part pages work on all versions via the normal list item API.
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

    // ── Page create ───────────────────────────────────────────────────────────

    /// Create a new modern page in the Site Pages library.
    ///
    /// After creation call `publish_file` with the page's `FileRef` to make it visible.
    pub async fn create_site_page(&self, title: &str) -> SpResult<Value> {
        // Determine the entity type name from the list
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
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}
