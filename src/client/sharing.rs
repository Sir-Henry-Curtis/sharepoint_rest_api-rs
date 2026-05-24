use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d};

impl SharePointClient {
    // ── Sharing information ───────────────────────────────────────────────────

    /// Return sharing information for a list item (shared links, external users, etc.)
    pub async fn get_sharing_info(&self, list_title: &str, item_id: u64) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/GetSharingInformation",
            enc(list_title), item_id
        );
        let body = json!({});
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    // ── Sharing links ─────────────────────────────────────────────────────────

    /// Create a sharing link for a list item.
    ///
    /// `link_kind` values:
    /// - `1` = View (organisation-scoped view)
    /// - `2` = Edit (organisation-scoped edit)
    /// - `5` = Anonymous view
    /// - `6` = Anonymous edit
    /// - `11` = Organisation view
    /// - `12` = Organisation edit
    pub async fn create_sharing_link(
        &self,
        list_title: &str,
        item_id: u64,
        link_kind: u32,
        expiration: Option<&str>,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/lists/getbytitle('{}')/items({})/ShareLink",
            enc(list_title), item_id
        );
        let mut settings = json!({
            "__metadata": { "type": "SP.Sharing.LinkSettings" },
            "LinkKind": link_kind
        });
        if let Some(exp) = expiration {
            settings["ExpirationDateTime"] = json!(exp);
        }
        let body = json!({
            "request": {
                "__metadata": { "type": "SP.Sharing.ShareLinkRequest" },
                "settings": settings
            }
        });
        let v = self.post(&path, &body).await?;
        Ok(unwrap_d(v))
    }

    // ── Direct sharing ────────────────────────────────────────────────────────

    /// Share an object (file, folder, item) directly with a user or group.
    ///
    /// `url` must be the absolute URL of the object.
    /// `role_value` is a string like `"role:1073741826"` for read or `"role:1073741827"` for contribute.
    pub async fn share_object(
        &self,
        url: &str,
        login_names: &[&str],
        role_value: &str,
        send_email: bool,
        email_body: Option<&str>,
    ) -> SpResult<Value> {
        let people_picker = json!(login_names
            .iter()
            .map(|l| json!({
                "Key": l,
                "IsResolved": true,
                "EntityType": "User"
            }))
            .collect::<Vec<_>>());
        let body = json!({
            "url": url,
            "peoplePickerInput": people_picker.to_string(),
            "roleValue": role_value,
            "sendEmail": send_email,
            "emailBody": email_body.unwrap_or(""),
            "useSimplifiedRoles": true
        });
        let v = self.post("/SP.Web.ShareObject", &body).await?;
        Ok(unwrap_d(v))
    }

    /// Remove all sharing from an object (revoke all external/anonymous links).
    pub async fn unshare_object(&self, url: &str) -> SpResult<Value> {
        let body = json!({ "url": url });
        let v = self.post("/SP.Web.UnshareObject", &body).await?;
        Ok(unwrap_d(v))
    }
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}
