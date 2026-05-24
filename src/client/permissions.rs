use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

impl SharePointClient {
    // ── Site-level role definitions ───────────────────────────────────────────

    pub async fn get_role_definitions(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/roledefinitions").await?;
        Ok(unwrap_results(v))
    }

    pub async fn create_role_definition(
        &self,
        name: &str,
        description: &str,
        permissions_mask: u64,
    ) -> SpResult<Value> {
        let high = (permissions_mask >> 32) as u32;
        let low = (permissions_mask & 0xFFFF_FFFF) as u32;
        let body = json!({
            "__metadata": { "type": "SP.RoleDefinition" },
            "Name": name,
            "Description": description,
            "BasePermissions": {
                "__metadata": { "type": "SP.BasePermissions" },
                "High": high.to_string(),
                "Low": low.to_string()
            }
        });
        let v = self.post("/web/roledefinitions", &body).await?;
        Ok(unwrap_d(v))
    }

    pub async fn update_role_definition(
        &self,
        id: u64,
        name: Option<&str>,
        description: Option<&str>,
        permissions_mask: Option<u64>,
    ) -> SpResult<Value> {
        let path = format!("/web/roledefinitions/getbyid({})", id);
        let mut body = json!({ "__metadata": { "type": "SP.RoleDefinition" } });
        if let Some(n) = name {
            body["Name"] = json!(n);
        }
        if let Some(d) = description {
            body["Description"] = json!(d);
        }
        if let Some(mask) = permissions_mask {
            let high = (mask >> 32) as u32;
            let low = (mask & 0xFFFF_FFFF) as u32;
            body["BasePermissions"] = json!({
                "__metadata": { "type": "SP.BasePermissions" },
                "High": high.to_string(),
                "Low": low.to_string()
            });
        }
        self.patch(&path, &body).await
    }

    pub async fn delete_role_definition(&self, id: u64) -> SpResult<Value> {
        let path = format!("/web/roledefinitions/getbyid({})", id);
        self.delete(&path).await
    }

    // ── Site-level role assignments ───────────────────────────────────────────

    pub async fn get_role_assignments(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/roleassignments").await?;
        Ok(unwrap_results(v))
    }

    pub async fn break_role_inheritance(&self, copy_assignments: bool, clear_subscopes: bool) -> SpResult<Value> {
        let path = format!(
            "/web/breakroleinheritance(copyRoleAssignments={},clearSubscopes={})",
            copy_assignments, clear_subscopes
        );
        self.post_no_body(&path).await
    }

    pub async fn reset_role_inheritance(&self) -> SpResult<Value> {
        self.post_no_body("/web/resetroleinheritance").await
    }

    pub async fn add_role_assignment(
        &self,
        principal_id: u64,
        role_def_id: u64,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/roleassignments/addroleassignment(principalid={},roledefid={})",
            principal_id, role_def_id
        );
        self.post_no_body(&path).await
    }

    pub async fn remove_role_assignment(&self, principal_id: u64, role_def_id: u64) -> SpResult<Value> {
        let path = format!(
            "/web/roleassignments/removeroleassignment(principalid={},roledefid={})",
            principal_id, role_def_id
        );
        self.post_no_body(&path).await
    }

    // ── Effective permissions ─────────────────────────────────────────────────

    pub async fn get_web_effective_permissions(&self) -> SpResult<Value> {
        let v = self.get("/web/effectivebasepermissions").await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_user_effective_permissions(&self, login_name: &str) -> SpResult<Value> {
        let path = format!(
            "/web/getusereffectivepermissions(@user)?@user='{}'",
            enc(login_name)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_list_effective_permissions(&self, list_title: &str) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/effectivebasepermissions",
            enc(list_title)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_item_effective_permissions(&self, list_title: &str, item_id: u64) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/effectivebasepermissions",
            enc(list_title), item_id
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    // ── List-level permissions ────────────────────────────────────────────────

    pub async fn get_list_role_assignments(&self, list_title: &str) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/lists/getbytitle('{}')/roleassignments",
            enc(list_title)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    pub async fn break_list_inheritance(
        &self,
        list_title: &str,
        copy_assignments: bool,
        clear_subscopes: bool,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/breakroleinheritance(copyRoleAssignments={},clearSubscopes={})",
            enc(list_title), copy_assignments, clear_subscopes
        );
        self.post_no_body(&path).await
    }

    pub async fn reset_list_role_inheritance(&self, list_title: &str) -> SpResult<Value> {
        let path = format!("/web/lists/getbytitle('{}')/resetroleinheritance", enc(list_title));
        self.post_no_body(&path).await
    }

    pub async fn add_list_role_assignment(
        &self,
        list_title: &str,
        principal_id: u64,
        role_def_id: u64,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/roleassignments/addroleassignment(principalid={},roledefid={})",
            enc(list_title), principal_id, role_def_id
        );
        self.post_no_body(&path).await
    }

    pub async fn remove_list_role_assignment(
        &self,
        list_title: &str,
        principal_id: u64,
        role_def_id: u64,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/roleassignments/removeroleassignment(principalid={},roledefid={})",
            enc(list_title), principal_id, role_def_id
        );
        self.post_no_body(&path).await
    }

    // ── Item-level permissions ────────────────────────────────────────────────

    pub async fn get_item_role_assignments(&self, list_title: &str, item_id: u64) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/roleassignments",
            enc(list_title), item_id
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    pub async fn break_item_role_inheritance(
        &self,
        list_title: &str,
        item_id: u64,
        copy_assignments: bool,
        clear_subscopes: bool,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/breakroleinheritance(copyRoleAssignments={},clearSubscopes={})",
            enc(list_title), item_id, copy_assignments, clear_subscopes
        );
        self.post_no_body(&path).await
    }

    pub async fn reset_item_role_inheritance(&self, list_title: &str, item_id: u64) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/resetroleinheritance",
            enc(list_title), item_id
        );
        self.post_no_body(&path).await
    }

    pub async fn add_item_role_assignment(
        &self,
        list_title: &str,
        item_id: u64,
        principal_id: u64,
        role_def_id: u64,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/roleassignments/addroleassignment(principalid={},roledefid={})",
            enc(list_title), item_id, principal_id, role_def_id
        );
        self.post_no_body(&path).await
    }

    pub async fn remove_item_role_assignment(
        &self,
        list_title: &str,
        item_id: u64,
        principal_id: u64,
        role_def_id: u64,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/roleassignments/removeroleassignment(principalid={},roledefid={})",
            enc(list_title), item_id, principal_id, role_def_id
        );
        self.post_no_body(&path).await
    }
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}
