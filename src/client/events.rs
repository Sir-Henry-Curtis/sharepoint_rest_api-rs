use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

impl SharePointClient {
    // ── Web-level event receivers ─────────────────────────────────────────────

    /// List all event receivers registered on the current web.
    pub async fn get_web_event_receivers(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/eventreceivers").await?;
        Ok(unwrap_results(v))
    }

    /// Register a remote event receiver on the current web.
    ///
    /// Common `event_type` values: 10001=ItemAdding, 10002=ItemUpdating,
    /// 10003=ItemDeleting, 10201=ItemAdded, 10202=ItemUpdated, 10203=ItemDeleted.
    ///
    /// `synchronization`: 1=Synchronous (before event), 2=Asynchronous (after event).
    pub async fn add_web_event_receiver(
        &self,
        name: &str,
        receiver_url: &str,
        event_type: u32,
        sequence_number: u32,
        synchronization: u8,
    ) -> SpResult<Value> {
        let body = json!({
            "__metadata": { "type": "SP.EventReceiverDefinitionCreationInformation" },
            "ReceiverName": name,
            "ReceiverUrl": receiver_url,
            "EventType": event_type,
            "SequenceNumber": sequence_number,
            "Synchronization": synchronization
        });
        let v = self.post("/web/eventreceivers", &body).await?;
        Ok(unwrap_d(v))
    }

    /// Remove a web-level event receiver by its GUID.
    pub async fn delete_web_event_receiver(&self, receiver_id: &str) -> SpResult<Value> {
        let path = format!("/web/eventreceivers('{}')", receiver_id);
        self.delete(&path).await
    }

    // ── List-level event receivers ────────────────────────────────────────────

    /// List all event receivers registered on a specific list.
    pub async fn get_list_event_receivers(&self, list_title: &str) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/lists/getbytitle('{}')/eventreceivers",
            enc(list_title)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    /// Register a remote event receiver on a specific list.
    pub async fn add_list_event_receiver(
        &self,
        list_title: &str,
        name: &str,
        receiver_url: &str,
        event_type: u32,
        sequence_number: u32,
        synchronization: u8,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/eventreceivers",
            enc(list_title)
        );
        let body = json!({
            "__metadata": { "type": "SP.EventReceiverDefinitionCreationInformation" },
            "ReceiverName": name,
            "ReceiverUrl": receiver_url,
            "EventType": event_type,
            "SequenceNumber": sequence_number,
            "Synchronization": synchronization
        });
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    /// Remove a list-level event receiver by its GUID.
    pub async fn delete_list_event_receiver(
        &self,
        list_title: &str,
        receiver_id: &str,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/eventreceivers('{}')",
            enc(list_title), receiver_id
        );
        self.delete(&path).await
    }
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}
