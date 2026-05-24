use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

impl SharePointClient {
    // ── Users ─────────────────────────────────────────────────────────────────

    pub async fn get_current_user(&self) -> SpResult<Value> {
        let v = self.get("/web/currentuser").await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_site_users(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/siteusers").await?;
        Ok(unwrap_results(v))
    }

    pub async fn get_user_by_id(&self, id: u64) -> SpResult<Value> {
        let path = format!("/web/siteusers/getbyid({})", id);
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_user_by_login(&self, login_name: &str) -> SpResult<Value> {
        let path = format!(
            "/web/siteusers/getbyloginname('{}')",
            enc(login_name)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn ensure_user(&self, login_name: &str) -> SpResult<Value> {
        let body = json!({ "logonName": login_name });
        let v = self.post("/web/ensureuser", &body).await?;
        Ok(unwrap_d(v))
    }

    // ── Groups ────────────────────────────────────────────────────────────────

    pub async fn get_site_groups(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/sitegroups").await?;
        Ok(unwrap_results(v))
    }

    pub async fn get_group_by_id(&self, id: u64) -> SpResult<Value> {
        let path = format!("/web/sitegroups/getbyid({})", id);
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_group_by_name(&self, name: &str) -> SpResult<Value> {
        let path = format!("/web/sitegroups/getbyname('{}')", enc(name));
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_group_members(&self, group_id: u64) -> SpResult<Vec<Value>> {
        let path = format!("/web/sitegroups/getbyid({})/users", group_id);
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    pub async fn add_user_to_group(&self, group_id: u64, login_name: &str) -> SpResult<Value> {
        let path = format!("/web/sitegroups/getbyid({})/users", group_id);
        let body = json!({
            "__metadata": { "type": "SP.User" },
            "LoginName": login_name
        });
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    pub async fn remove_user_from_group(&self, group_id: u64, login_name: &str) -> SpResult<Value> {
        let path = format!(
            "/web/sitegroups/getbyid({})/users/removeByLoginName(loginName='{}')",
            group_id,
            enc(login_name)
        );
        self.post_no_body(&path).await
    }

    pub async fn create_group(&self, title: &str, description: &str) -> SpResult<Value> {
        let body = json!({
            "__metadata": { "type": "SP.Group" },
            "Title": title,
            "Description": description
        });
        let v = self.post("/web/sitegroups", &body).await?;
        Ok(unwrap_d(v))
    }

    pub async fn delete_group(&self, group_id: u64) -> SpResult<Value> {
        let path = format!("/web/sitegroups/removeById({})", group_id);
        self.post_no_body(&path).await
    }

    // ── Principal search ──────────────────────────────────────────────────────

    /// Search for users, groups, and distribution lists via the People Picker service.
    ///
    /// Returns the raw JSON array of `ClientPeoplePickerEntity` objects.
    pub async fn search_principals(&self, query: &str, max_suggestions: u32) -> SpResult<Vec<Value>> {
        let body = json!({
            "queryParams": {
                "__metadata": {
                    "type": "SP.UI.ApplicationPages.ClientPeoplePickerQueryParameters"
                },
                "AllowMultipleEntities": false,
                "MaximumEntitySuggestions": max_suggestions,
                "PrincipalSource": 15,
                "PrincipalType": 15,
                "QueryString": query
            }
        });
        let v = self.post(
            "/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser",
            &body,
        ).await?;
        // The response wraps the result in d.ClientPeoplePickerSearchUser, which is a JSON string
        let raw = v
            .pointer("/d/ClientPeoplePickerSearchUser")
            .and_then(|s| s.as_str())
            .unwrap_or("[]");
        let parsed: Vec<Value> = serde_json::from_str(raw).unwrap_or_default();
        Ok(parsed)
    }
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}
