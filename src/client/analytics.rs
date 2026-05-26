/// Site analytics, audit settings, and in-place records management.
///
/// **Audit settings** (SP 2010+): Read and update the bitmask of events
/// captured in the SharePoint audit log for a site collection.
///
/// **Records management** (SP 2013+): Declare and undeclare list items as
/// in-place records without moving them to a Records Center.
///
/// **Site usage** (SP 2013+): Basic bandwidth, hit, and storage statistics
/// for the site collection. Page-level analytics require SP Online.
///
/// # Audit mask values
///
/// | Value | Event |
/// |-------|-------|
/// | 1 | CheckOut |
/// | 2 | CheckIn |
/// | 4 | View |
/// | 8 | Delete |
/// | 16 | Update |
/// | 32 | ProfileChange |
/// | 64 | ChildDelete |
/// | 128 | SchemaChange |
/// | 256 | SecurityChange |
/// | 1024 | Undelete |
/// | 2048 | Workflow |
/// | 4096 | Copy |
/// | 8192 | Move |
/// | 14575 | All events |
use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d};

impl SharePointClient {
    // ── Site usage ────────────────────────────────────────────────────────────

    /// Get basic usage statistics for the site collection.
    ///
    /// Returns `Bandwidth` (bytes transferred), `Hits`, `Storage` (bytes used),
    /// `StoragePercentageUsed`, `Visits`, and `DiscussionStorage`.
    ///
    /// Compatible with SP 2013+. For detailed page analytics, use SharePoint
    /// Online reporting features or the Microsoft Graph API.
    pub async fn get_site_usage(&self) -> SpResult<Value> {
        let v = self.get("/site/usage").await?;
        Ok(unwrap_d(v))
    }

    // ── Audit settings ────────────────────────────────────────────────────────

    /// Get the current audit settings for the site collection.
    ///
    /// Returns `AuditMaskType` (the active event bitmask) and the
    /// `AuditLogTrimmingRetention` period in days.
    ///
    /// Compatible with SP 2010+.
    pub async fn get_audit_settings(&self) -> SpResult<Value> {
        let v = self.get("/site/audit").await?;
        Ok(unwrap_d(v))
    }

    /// Update the audit event bitmask for the site collection.
    ///
    /// `audit_mask` — sum of the event flags to enable. Use 14575 to log
    /// all events. See the module documentation for individual flag values.
    ///
    /// Compatible with SP 2010+.
    pub async fn set_audit_settings(&self, audit_mask: u32) -> SpResult<Value> {
        let body = json!({
            "__metadata": { "type": "SP.Audit" },
            "AuditMaskType": audit_mask
        });
        self.patch("/site/audit", &body).await
    }

    /// Update both the audit event mask and the log trimming retention period.
    ///
    /// `audit_mask` — event flags bitmask (see module docs for values).
    /// `trimming_days` — how many days to retain audit entries (0 = never trim).
    ///
    /// Compatible with SP 2010+.
    pub async fn set_audit_settings_full(
        &self,
        audit_mask: u32,
        trimming_days: u32,
    ) -> SpResult<Value> {
        let body = json!({
            "__metadata": { "type": "SP.Audit" },
            "AuditMaskType": audit_mask,
            "AuditLogTrimmingRetention": trimming_days
        });
        self.patch("/site/audit", &body).await
    }

    // ── In-place records management ────────────────────────────────────────────

    /// Declare a list item as an in-place record.
    ///
    /// The item remains in its current location but is locked from
    /// modification and deletion according to the site's record declaration
    /// policy. Requires the In-Place Records Management site collection feature
    /// to be activated.
    ///
    /// Compatible with SP 2013+.
    pub async fn declare_item_as_record(
        &self,
        list_title: &str,
        item_id: u64,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/DeclareItemAsRecord()",
            enc(list_title),
            item_id
        );
        self.post_no_body(&path).await
    }

    /// Undeclare an in-place record, restoring normal edit/delete permissions.
    ///
    /// Requires the In-Place Records Management feature and sufficient permissions.
    /// Compatible with SP 2013+.
    pub async fn undeclare_item_from_record(
        &self,
        list_title: &str,
        item_id: u64,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/UndeclareItemFromRecord()",
            enc(list_title),
            item_id
        );
        self.post_no_body(&path).await
    }

    /// Check whether an item is currently declared as an in-place record.
    ///
    /// Returns the item's compliance-related fields: `ComplianceAssetId`,
    /// `IsRecord` (SP Online), and `_IsRecord`/`RecordStatus` where available.
    ///
    /// Compatible with SP 2013+.
    pub async fn get_item_record_status(
        &self,
        list_title: &str,
        item_id: u64,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})\
             ?$select=Id,Title,ComplianceAssetId,_IsRecord",
            enc(list_title),
            item_id
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}

#[cfg(test)]
mod tests {
    use wiremock::matchers::{method, path, path_regex};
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

    fn d_wrap(v: Value) -> Value {
        json!({ "d": v })
    }

    #[tokio::test]
    async fn get_site_usage_returns_value() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/site/usage"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                d_wrap(json!({ "Bandwidth": 1024, "Hits": 500, "Visits": 100 }))
            ))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let usage = client.get_site_usage().await.unwrap();
        assert_eq!(usage["Hits"].as_u64(), Some(500));
    }

    #[tokio::test]
    async fn get_audit_settings_returns_value() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/site/audit"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                d_wrap(json!({ "AuditMaskType": 256, "AuditLogTrimmingRetention": 90 }))
            ))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let settings = client.get_audit_settings().await.unwrap();
        assert_eq!(settings["AuditMaskType"].as_u64(), Some(256));
    }

    #[tokio::test]
    async fn get_item_record_status_returns_value() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path_regex(r"/_api/web/lists.*items\(7\)"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                d_wrap(json!({ "Id": 7, "Title": "Contract.pdf", "_IsRecord": true }))
            ))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let status = client.get_item_record_status("Contracts", 7).await.unwrap();
        assert_eq!(status["_IsRecord"].as_bool(), Some(true));
    }
}
