use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d};

impl SharePointClient {
    // ── User profiles (People Manager) ───────────────────────────────────────

    /// Get all profile properties for the currently authenticated user.
    pub async fn get_my_profile(&self) -> SpResult<Value> {
        let v = self.get("/SP.UserProfiles.PeopleManager/GetMyProperties").await?;
        Ok(unwrap_d(v))
    }

    /// Get all profile properties for a specific user by account name.
    ///
    /// `account_name` is the claims-based login name, e.g. `"i:0#.w|domain\\user"`.
    pub async fn get_user_profile(&self, account_name: &str) -> SpResult<Value> {
        let path = format!(
            "/SP.UserProfiles.PeopleManager/GetPropertiesFor(accountName=@v)?@v='{}'",
            enc(account_name)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    // ── Document knowledge card ───────────────────────────────────────────────

    /// Assemble a "knowledge card" for a list item by gathering metadata,
    /// effective permissions, and version history in a single composite call.
    ///
    /// Partial failures (e.g. versioning not enabled) are surfaced as error fields
    /// rather than failing the whole call, so the agent always gets what is available.
    pub async fn get_document_card(&self, list_title: &str, item_id: u64) -> SpResult<Value> {
        // Item metadata with file and author expansion
        let item_path = format!(
            "/web/lists/getbytitle('{}')/items({})?$expand=File,Author,Editor",
            enc(list_title), item_id
        );
        let item_result = self.get(&item_path).await;
        let perms_result = self.get_item_effective_permissions(list_title, item_id).await;
        let versions_result = self.get_item_versions(list_title, item_id).await;

        let mut card = json!({
            "list": list_title,
            "item_id": item_id
        });

        match item_result {
            Ok(v) => card["metadata"] = unwrap_d(v),
            Err(e) => card["metadata_error"] = json!(e.to_string()),
        }
        match perms_result {
            Ok(v) => card["effective_permissions"] = v,
            Err(e) => card["permissions_error"] = json!(e.to_string()),
        }
        match versions_result {
            Ok(v) => {
                card["version_count"] = json!(v.len());
                card["recent_versions"] = json!(v.into_iter().take(5).collect::<Vec<_>>());
            }
            Err(e) => card["versions_error"] = json!(e.to_string()),
        }

        Ok(card)
    }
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
    async fn get_my_profile_returns_d() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/SP.UserProfiles.PeopleManager/GetMyProperties"))
            .respond_with(ResponseTemplate::new(200).set_body_json(json!({
                "d": { "DisplayName": "Alice", "AccountName": "domain\\alice" }
            })))
            .mount(&server)
            .await;

        let client = SharePointClient::new(test_config(&server.uri())).unwrap();
        let profile = client.get_my_profile().await.unwrap();
        assert_eq!(profile["DisplayName"], "Alice");
    }
}
