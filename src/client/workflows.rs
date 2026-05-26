/// Classic SharePoint workflow discovery and management.
///
/// Covers SharePoint 2010 and 2013 workflow services via the REST API.
/// SharePoint 2010 workflows on SP 2013/2016/2019 are accessed through
/// the workflow interop service.
///
/// **Version notes:**
/// - `get_workflow_templates`, `get_list_workflow_associations`,
///   `get_list_item_workflow_instances`: SP 2013+ REST API.
/// - `terminate_workflow_instance`: SP 2013+ workflow services.
/// - Power Automate (cloud flows) and SharePoint 2013 workflows on SPO
///   cannot be managed via the on-premises REST API surface.
///
/// **Important:** Starting workflows programmatically via REST requires knowing
/// the workflow subscription GUID. Use `get_list_workflow_associations` to
/// retrieve it. Workflow start parameters vary by workflow definition.
use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

impl SharePointClient {
    // ── Templates ─────────────────────────────────────────────────────────────

    /// List all workflow templates available on the current web.
    ///
    /// Returns SP 2010 workflow templates registered with the site.
    /// Compatible with SP 2013+.
    pub async fn get_workflow_templates(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/WorkflowTemplates").await?;
        Ok(unwrap_results(v))
    }

    // ── Associations ──────────────────────────────────────────────────────────

    /// List all workflow associations on a specific list or library.
    ///
    /// Each association has an `Id` (GUID) needed to start the workflow,
    /// a `Name`, `ListId`, `TaskListId`, `HistoryListId`, and `Enabled` flag.
    ///
    /// Compatible with SP 2013+.
    pub async fn get_list_workflow_associations(&self, list_title: &str) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/lists/getbytitle('{}')/WorkflowAssociations",
            enc(list_title)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    // ── Instances ─────────────────────────────────────────────────────────────

    /// List workflow instances running on a specific list item.
    ///
    /// Returns instance status, start time, workflow association ID,
    /// and status description. Compatible with SP 2013+.
    pub async fn get_list_item_workflow_instances(
        &self,
        list_title: &str,
        item_id: u64,
    ) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/WorkflowInstances",
            enc(list_title),
            item_id
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    /// List all workflow instances across the current web (site-wide).
    ///
    /// Useful for a workflow health overview. Returns the same fields as
    /// `get_list_item_workflow_instances`. Compatible with SP 2013+.
    pub async fn get_web_workflow_instances(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/WorkflowInstances").await?;
        Ok(unwrap_results(v))
    }

    // ── Control ───────────────────────────────────────────────────────────────

    /// Terminate (cancel) a running workflow instance by its GUID.
    ///
    /// The instance GUID comes from `get_list_item_workflow_instances` or
    /// `get_web_workflow_instances`. Terminating a workflow cannot be undone.
    ///
    /// Uses the SP 2013 workflow interop service. Compatible with SP 2013+.
    pub async fn terminate_workflow_instance(&self, instance_id: &str) -> SpResult<Value> {
        let path = format!(
            "/SP.WorkflowServices.WorkflowInstanceService.Current/\
             TerminateWorkflow(instanceId=guid'{}')",
            enc(instance_id)
        );
        self.post_no_body(&path).await
    }

    /// Start a workflow on a list item by its association GUID.
    ///
    /// `association_id` — workflow association GUID from `get_list_workflow_associations`.
    /// `list_id` — GUID of the list (available in the association response).
    /// `item_id` — integer ID of the list item to run the workflow on.
    /// `params` — optional workflow input parameters as a JSON object.
    ///
    /// Returns the new workflow instance. Compatible with SP 2013+.
    pub async fn start_list_item_workflow(
        &self,
        association_id: &str,
        list_id: &str,
        item_id: u64,
        params: Option<Value>,
    ) -> SpResult<Value> {
        let workflow_params = params.unwrap_or_else(|| json!({}));
        let body = json!({
            "payload": {
                "associationId": association_id,
                "initiationParameters": {
                    "properties": workflow_params
                }
            }
        });
        let path = format!(
            "/SP.WorkflowServices.WorkflowInstanceService.Current/\
             StartWorkflowOnListItemBySubscriptionId(\
             subscriptionId=guid'{}',itemId={},listId=guid'{}')",
            enc(association_id),
            item_id,
            enc(list_id)
        );
        let v = self.post(&path, &body).await?;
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

    fn results_wrap(items: Vec<Value>) -> Value {
        json!({ "d": { "results": items } })
    }

    #[tokio::test]
    async fn get_workflow_templates_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/WorkflowTemplates"))
            .respond_with(ResponseTemplate::new(200).set_body_json(results_wrap(vec![
                json!({ "Id": "tmpl-1", "Name": "Approval", "IsDeclarative": false })
            ])))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let templates = client.get_workflow_templates().await.unwrap();
        assert_eq!(templates.len(), 1);
        assert_eq!(templates[0]["Name"].as_str(), Some("Approval"));
    }

    #[tokio::test]
    async fn get_list_workflow_associations_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path_regex(r"/_api/web/lists.*WorkflowAssociations"))
            .respond_with(ResponseTemplate::new(200).set_body_json(results_wrap(vec![
                json!({ "Id": "assoc-1", "Name": "Invoice Approval", "Enabled": true })
            ])))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let assocs = client.get_list_workflow_associations("Invoices").await.unwrap();
        assert_eq!(assocs.len(), 1);
    }

    #[tokio::test]
    async fn get_list_item_workflow_instances_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path_regex(r"/_api/web/lists.*items\(42\)/WorkflowInstances"))
            .respond_with(ResponseTemplate::new(200).set_body_json(results_wrap(vec![
                json!({ "Id": "inst-1", "Status": 2, "StatusDescription": "Completed" })
            ])))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let instances = client.get_list_item_workflow_instances("Invoices", 42).await.unwrap();
        assert_eq!(instances.len(), 1);
    }
}
