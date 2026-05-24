use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

impl SharePointClient {
    // ── Alert reads ───────────────────────────────────────────────────────────

    /// List all alerts for the currently authenticated user.
    pub async fn get_alerts(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/alerts").await?;
        Ok(unwrap_results(v))
    }

    /// List all alerts for a specific user identified by login name.
    pub async fn get_user_alerts(&self, login_name: &str) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/siteusers/getbyloginname('{}')/alerts",
            enc(login_name)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    // ── Alert write ───────────────────────────────────────────────────────────

    /// Create an alert on a list for the current user.
    ///
    /// `event_type` values: 1=All changes, 2=Item added, 3=Item changed,
    /// 4=Item deleted, 5=Discussion closed, 6=Discussion added.
    ///
    /// `frequency` values: 0=Immediately, 1=Daily, 2=Weekly.
    pub async fn create_alert(
        &self,
        title: &str,
        list_id: &str,
        event_type: u32,
        frequency: u32,
    ) -> SpResult<Value> {
        let body = json!({
            "__metadata": { "type": "SP.Alert" },
            "Title": title,
            "ListID": list_id,
            "AlertType": 1,
            "EventType": event_type,
            "Frequency": frequency
        });
        let v = self.post("/web/alerts", &body).await?;
        Ok(unwrap_d(v))
    }

    /// Delete an alert by its GUID.
    pub async fn delete_alert(&self, alert_id: &str) -> SpResult<Value> {
        let path = format!("/web/alerts('{}')", alert_id);
        self.delete(&path).await
    }
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}
