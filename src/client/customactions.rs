/// User custom action CRUD for scripts, links, and ribbon integrations.
///
/// Custom actions let administrators inject JavaScript, CSS, and ribbon
/// buttons into SharePoint sites without deploying farm solutions. They are
/// scoped to either the **web** (site) or the **site collection**.
///
/// **Common `Location` values:**
/// - `"ScriptLink"` — inject a JavaScript or CSS resource link.
/// - `"CommandUI.Ribbon"` — add a ribbon button (requires `CommandUIExtension` XML).
/// - `"EditControlBlock"` — add an item to the ECB (right-click) context menu.
/// - `"ClientSideExtension.ApplicationCustomizer"` — SPFx app customizer (SPO).
///
/// Compatible with SP 2010+. SPFx locations require SP 2019+ / Online.
use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

impl SharePointClient {
    // ── Web-scoped custom actions ──────────────────────────────────────────────

    /// List all user custom actions registered on the current web.
    pub async fn get_web_custom_actions(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/usercustomactions").await?;
        Ok(unwrap_results(v))
    }

    /// Add a user custom action to the current web.
    ///
    /// `location` — where the action appears (e.g. `"ScriptLink"`).
    /// `script_src` — server-relative URL of a JS/CSS file (for ScriptLink).
    /// `script_block` — inline script body (alternative to `script_src`).
    /// `command_ui_extension` — XML string for ribbon/ECB customisations.
    /// `sequence` — ordering among actions at the same location (default 100).
    ///
    /// Returns the created custom action object including its `Id` GUID.
    pub async fn add_web_custom_action(
        &self,
        title: &str,
        location: &str,
        description: Option<&str>,
        sequence: Option<u32>,
        script_src: Option<&str>,
        script_block: Option<&str>,
        command_ui_extension: Option<&str>,
    ) -> SpResult<Value> {
        let mut body = json!({
            "__metadata": { "type": "SP.UserCustomAction" },
            "Title": title,
            "Location": location,
            "Sequence": sequence.unwrap_or(100)
        });
        if let Some(desc) = description {
            body["Description"] = json!(desc);
        }
        if let Some(src) = script_src {
            body["ScriptSrc"] = json!(src);
        }
        if let Some(block) = script_block {
            body["ScriptBlock"] = json!(block);
        }
        if let Some(xml) = command_ui_extension {
            body["CommandUIExtension"] = json!(xml);
        }
        let v = self.post("/web/usercustomactions", &body).await?;
        Ok(unwrap_d(v))
    }

    /// Delete a web-scoped custom action by its GUID.
    pub async fn delete_web_custom_action(&self, action_id: &str) -> SpResult<Value> {
        let path = format!("/web/usercustomactions('{}')", enc(action_id));
        self.delete(&path).await
    }

    // ── Site-collection-scoped custom actions ──────────────────────────────────

    /// List all user custom actions registered on the site collection.
    pub async fn get_site_custom_actions(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/site/usercustomactions").await?;
        Ok(unwrap_results(v))
    }

    /// Add a user custom action to the site collection.
    ///
    /// Same parameters as [`add_web_custom_action`](Self::add_web_custom_action).
    /// Site-collection actions are visible to all webs in the collection.
    pub async fn add_site_custom_action(
        &self,
        title: &str,
        location: &str,
        description: Option<&str>,
        sequence: Option<u32>,
        script_src: Option<&str>,
        script_block: Option<&str>,
        command_ui_extension: Option<&str>,
    ) -> SpResult<Value> {
        let mut body = json!({
            "__metadata": { "type": "SP.UserCustomAction" },
            "Title": title,
            "Location": location,
            "Sequence": sequence.unwrap_or(100)
        });
        if let Some(desc) = description {
            body["Description"] = json!(desc);
        }
        if let Some(src) = script_src {
            body["ScriptSrc"] = json!(src);
        }
        if let Some(block) = script_block {
            body["ScriptBlock"] = json!(block);
        }
        if let Some(xml) = command_ui_extension {
            body["CommandUIExtension"] = json!(xml);
        }
        let v = self.post("/site/usercustomactions", &body).await?;
        Ok(unwrap_d(v))
    }

    /// Delete a site-collection-scoped custom action by its GUID.
    pub async fn delete_site_custom_action(&self, action_id: &str) -> SpResult<Value> {
        let path = format!("/site/usercustomactions('{}')", enc(action_id));
        self.delete(&path).await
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

    fn d_wrap(v: Value) -> Value {
        json!({ "d": v })
    }

    #[tokio::test]
    async fn get_web_custom_actions_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/usercustomactions"))
            .respond_with(ResponseTemplate::new(200).set_body_json(results_wrap(vec![
                json!({ "Id": "guid-1", "Title": "MyScript", "Location": "ScriptLink" })
            ])))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let actions = client.get_web_custom_actions().await.unwrap();
        assert_eq!(actions.len(), 1);
        assert_eq!(actions[0]["Title"].as_str(), Some("MyScript"));
    }

    #[tokio::test]
    async fn get_site_custom_actions_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/site/usercustomactions"))
            .respond_with(ResponseTemplate::new(200).set_body_json(results_wrap(vec![
                json!({ "Id": "guid-2", "Title": "SiteAction", "Location": "ScriptLink" })
            ])))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let actions = client.get_site_custom_actions().await.unwrap();
        assert_eq!(actions.len(), 1);
    }

    #[tokio::test]
    async fn add_web_custom_action_posts_body() {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                json!({ "d": { "GetContextWebInformation": { "FormDigestValue": "digest" } } })
            ))
            .mount(&server)
            .await;
        Mock::given(method("POST"))
            .and(path("/_api/web/usercustomactions"))
            .respond_with(ResponseTemplate::new(201).set_body_json(
                d_wrap(json!({ "Id": "new-guid", "Title": "Test", "Location": "ScriptLink" }))
            ))
            .mount(&server)
            .await;
        let client = make_client(&server.uri());
        let result = client
            .add_web_custom_action("Test", "ScriptLink", None, None, Some("~/test.js"), None, None)
            .await
            .unwrap();
        assert_eq!(result["Title"].as_str(), Some("Test"));
    }
}
