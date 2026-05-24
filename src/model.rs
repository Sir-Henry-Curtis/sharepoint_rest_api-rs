use serde::Deserialize;

/// Typed representation of a SharePoint Web (site).
///
/// Deserialise from the response of [`SharePointClient::get_web`].
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "PascalCase")]
pub struct SpWeb {
    pub id: Option<String>,
    pub title: Option<String>,
    pub url: Option<String>,
    pub description: Option<String>,
    pub server_relative_url: Option<String>,
    pub web_template: Option<String>,
    pub language: Option<u32>,
    pub created: Option<String>,
}

/// Typed representation of a SharePoint List or Library.
///
/// Deserialise from items in the response of [`SharePointClient::get_lists`].
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "PascalCase")]
pub struct SpList {
    pub id: Option<String>,
    pub title: Option<String>,
    pub description: Option<String>,
    pub base_template: Option<u32>,
    pub item_count: Option<u64>,
    pub created: Option<String>,
    pub last_item_modified_date: Option<String>,
    pub hidden: Option<bool>,
    pub has_unique_role_assignments: Option<bool>,
}

/// Typed representation of a SharePoint List Item.
///
/// Deserialise from items in the response of [`SharePointClient::get_items`] or
/// [`SharePointClient::get_all_items`].
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "PascalCase")]
pub struct SpListItem {
    #[serde(rename = "ID")]
    pub id: Option<u64>,
    pub title: Option<String>,
    pub modified: Option<String>,
    pub created: Option<String>,
    pub author_id: Option<u64>,
    pub editor_id: Option<u64>,
    #[serde(rename = "GUID")]
    pub guid: Option<String>,
    pub file_ref: Option<String>,
    pub file_leaf_ref: Option<String>,
    pub content_type_id: Option<String>,
}

/// Typed representation of a SharePoint File.
///
/// Deserialise from the `File` expand on a library item or from file metadata endpoints.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "PascalCase")]
pub struct SpFile {
    pub name: Option<String>,
    pub server_relative_url: Option<String>,
    pub time_created: Option<String>,
    pub time_last_modified: Option<String>,
    pub length: Option<String>,
    pub check_out_type: Option<u8>,
    pub major_version: Option<u32>,
    pub minor_version: Option<u32>,
}

/// Typed representation of a SharePoint User principal.
///
/// Deserialise from the response of [`SharePointClient::get_user`] or the
/// `Author`/`Editor` expand on a list item.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "PascalCase")]
pub struct SpUser {
    pub id: Option<u64>,
    pub title: Option<String>,
    pub login_name: Option<String>,
    pub email: Option<String>,
    pub is_site_admin: Option<bool>,
}

/// Typed representation of a SharePoint Group.
///
/// Deserialise from items in the response of [`SharePointClient::get_groups`].
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "PascalCase")]
pub struct SpGroup {
    pub id: Option<u64>,
    pub title: Option<String>,
    pub description: Option<String>,
    pub login_name: Option<String>,
    pub owner_title: Option<String>,
}

/// Typed representation of a SharePoint Role Definition (permission level).
///
/// Deserialise from items in the response of [`SharePointClient::get_role_definitions`].
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "PascalCase")]
pub struct SpRoleDefinition {
    pub id: Option<u64>,
    pub name: Option<String>,
    pub description: Option<String>,
    pub hidden: Option<bool>,
    pub order: Option<u32>,
}

/// Typed representation of a SharePoint Role Assignment.
///
/// Deserialise from items in the response of [`SharePointClient::get_role_assignments`]
/// or [`SharePointClient::get_list_role_assignments`].
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "PascalCase")]
pub struct SpRoleAssignment {
    pub principal_id: Option<u64>,
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn deserialise_sp_web() {
        let v = json!({ "Title": "Acme", "Url": "http://sp/sites/acme", "Language": 1033 });
        let web: SpWeb = serde_json::from_value(v).unwrap();
        assert_eq!(web.title.as_deref(), Some("Acme"));
        assert_eq!(web.language, Some(1033));
    }

    #[test]
    fn deserialise_sp_list_item_id() {
        let v = json!({ "ID": 42, "Title": "Task A", "GUID": "abc-123" });
        let item: SpListItem = serde_json::from_value(v).unwrap();
        assert_eq!(item.id, Some(42));
        assert_eq!(item.guid.as_deref(), Some("abc-123"));
    }

    #[test]
    fn deserialise_sp_user() {
        let v = json!({ "Id": 7, "Title": "Alice", "LoginName": "DOMAIN\\alice", "Email": "alice@corp.com" });
        let user: SpUser = serde_json::from_value(v).unwrap();
        assert_eq!(user.id, Some(7));
        assert_eq!(user.email.as_deref(), Some("alice@corp.com"));
    }

    #[test]
    fn deserialise_sp_file() {
        let v = json!({
            "Name": "report.docx",
            "ServerRelativeUrl": "/sites/acme/Shared Documents/report.docx",
            "Length": "12345"
        });
        let f: SpFile = serde_json::from_value(v).unwrap();
        assert_eq!(f.name.as_deref(), Some("report.docx"));
        assert_eq!(f.length.as_deref(), Some("12345"));
    }
}
