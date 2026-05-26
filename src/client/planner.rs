use serde_json::{json, Map, Value};

use crate::client::changes::ChangeQuery;
use crate::client::resolver::make_handle;
use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

// ── Field type mapping ────────────────────────────────────────────────────────

fn field_type_name(kind: u64) -> &'static str {
    match kind {
        2 => "Text",
        3 => "Note",
        4 => "DateTime",
        5 => "Counter",
        6 => "Choice",
        7 => "Lookup",
        8 => "Boolean",
        9 => "Number",
        10 => "Currency",
        11 => "URL",
        12 => "Computed",
        14 => "Guid",
        15 => "Integer",
        17 => "File",
        18 => "Attachments",
        20 => "User",
        21 => "Recurrence",
        23 => "MultiChoice",
        24 => "Calculated",
        27 => "Image",
        31 => "ModerationStatus",
        33 => "ContentTypeId",
        71 => "Geolocation",
        999 => "ManagedMetadata",
        _ => "Unknown",
    }
}

fn field_hint(kind: u64, choices: &[String], lookup_list: &str) -> String {
    match kind {
        2 => "string".to_string(),
        3 => "multi-line string".to_string(),
        4 => "ISO 8601 date, e.g. \"2024-01-15T09:00:00Z\"".to_string(),
        6 | 23 => {
            if choices.is_empty() {
                "choice string".to_string()
            } else {
                format!("one of: {}", choices.join(", "))
            }
        }
        7 => {
            if lookup_list.is_empty() {
                "integer LookupId".to_string()
            } else {
                format!("integer LookupId from list \"{}\"", lookup_list)
            }
        }
        8 => "true or false".to_string(),
        9 | 10 => "number".to_string(),
        11 => r#"{"Url": "https://...", "Description": "label"}"#.to_string(),
        15 => "integer".to_string(),
        20 => "login name string, e.g. \"i:0#.w|domain\\\\user\"".to_string(),
        999 => "\"TermLabel|TermGuid\" (e.g. \"Technology|a1b2c3...\")".to_string(),
        _ => "see SharePoint documentation".to_string(),
    }
}

// ── Base permissions decoding ─────────────────────────────────────────────────

fn decode_base_permissions(high: u64, low: u64) -> Vec<&'static str> {
    let mask = (high << 32) | low;
    let bits: &[(u64, &str)] = &[
        (0x0000_0000_0000_0001, "ViewListItems"),
        (0x0000_0000_0000_0002, "AddListItems"),
        (0x0000_0000_0000_0004, "EditListItems"),
        (0x0000_0000_0000_0008, "DeleteListItems"),
        (0x0000_0000_0000_0010, "ApproveItems"),
        (0x0000_0000_0000_0020, "OpenItems"),
        (0x0000_0000_0000_0040, "ViewVersions"),
        (0x0000_0000_0000_0080, "DeleteVersions"),
        (0x0000_0000_0000_0100, "CancelCheckout"),
        (0x0000_0000_0000_0200, "ManagePersonalViews"),
        (0x0000_0000_0000_0800, "ManageLists"),
        (0x0000_0000_0000_1000, "ViewFormPages"),
        (0x0000_0000_0001_0000, "Open"),
        (0x0000_0000_0002_0000, "ViewPages"),
        (0x0000_0000_0004_0000, "AddAndCustomizePages"),
        (0x0000_0000_0008_0000, "ApplyThemesAndBorders"),
        (0x0000_0000_0010_0000, "ApplyStyleSheets"),
        (0x0000_0000_0020_0000, "ViewUsageData"),
        (0x0000_0000_0040_0000, "CreateSSCSite"),
        (0x0000_0000_0080_0000, "ManageSubwebs"),
        (0x0000_0000_0100_0000, "CreateGroups"),
        (0x0000_0000_0200_0000, "ManagePermissions"),
        (0x0000_0000_0400_0000, "BrowseDirectories"),
        (0x0000_0000_0800_0000, "BrowseUserInfo"),
        (0x0000_0000_1000_0000, "AddDelPrivateWebParts"),
        (0x0000_0000_2000_0000, "UpdatePersonalWebParts"),
        (0x0000_0000_4000_0000, "ManageWeb"),
        (0x0000_0001_0000_0000, "AnonymousSearchAccessWebLists"),
        (0x0000_1000_0000_0000, "UseClientIntegration"),
        (0x0000_2000_0000_0000, "UseRemoteAPIs"),
        (0x0000_4000_0000_0000, "ManageAlerts"),
        (0x0000_8000_0000_0000, "CreateAlerts"),
        (0x0001_0000_0000_0000, "EditMyUserInfo"),
        (0x4000_0000_0000_0000, "EnumeratePermissions"),
    ];
    bits.iter()
        .filter_map(|(bit, name)| if mask & bit != 0 { Some(*name) } else { None })
        .collect()
}

fn permission_summary_note(perms: &[&str]) -> &'static str {
    let has = |p: &str| perms.contains(&p);
    if has("ManageWeb") || has("ManagePermissions") {
        "Full management access"
    } else if has("ManageLists") && has("EditListItems") {
        "Edit and manage lists (Design-level)"
    } else if has("EditListItems") && has("AddListItems") && has("DeleteListItems") {
        "Read and write items (Contribute-level)"
    } else if has("EditListItems") || has("AddListItems") {
        "Partial write access"
    } else if has("ViewListItems") {
        "Read-only access"
    } else {
        "No significant list access detected"
    }
}

// ── Timestamp helpers ─────────────────────────────────────────────────────────

fn parse_sp_ts(s: &str) -> Option<u64> {
    let s = s.trim_end_matches('Z');
    let parts: Vec<&str> = s.splitn(2, 'T').collect();
    if parts.len() != 2 {
        return None;
    }
    let dp: Vec<u32> = parts[0].split('-').filter_map(|p| p.parse().ok()).collect();
    let tp: Vec<u32> = parts[1].split(':').filter_map(|p| p.parse().ok()).collect();
    if dp.len() < 3 || tp.len() < 2 {
        return None;
    }
    let (y, m, d) = (dp[0], dp[1], dp[2]);
    let (h, min) = (tp[0], tp[1]);
    let sec = tp.get(2).copied().unwrap_or(0);
    let leap_days = (1970..y as u64).filter(|&yr| (yr % 4 == 0 && yr % 100 != 0) || yr % 400 == 0).count() as u64;
    let days_y = (y as u64).saturating_sub(1970) * 365 + leap_days;
    let leap = (y as u64 % 4 == 0 && y as u64 % 100 != 0) || y as u64 % 400 == 0;
    let month_days: [u64; 13] = [0, 31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    let mut days_m = 0u64;
    for mo in 1..m {
        days_m += month_days[mo as usize];
        if mo == 2 && leap { days_m += 1; }
    }
    Some((days_y + days_m + (d as u64).saturating_sub(1)) * 86400 + h as u64 * 3600 + min as u64 * 60 + sec as u64)
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}

// ── Types ─────────────────────────────────────────────────────────────────────

#[derive(Debug)]
pub struct FieldSchema {
    pub internal_name: String,
    pub display_name: String,
    pub type_name: String,
    pub type_kind: u64,
    pub required: bool,
    pub read_only: bool,
    pub choices: Vec<String>,
    pub lookup_list: String,
    pub lookup_field: String,
    pub hint: String,
}

impl FieldSchema {
    pub fn to_json(&self) -> Value {
        json!({
            "internal_name": self.internal_name,
            "display_name": self.display_name,
            "type": self.type_name,
            "required": self.required,
            "read_only": self.read_only,
            "choices": if self.choices.is_empty() { Value::Null } else { json!(self.choices) },
            "lookup_list": if self.lookup_list.is_empty() { Value::Null } else { json!(self.lookup_list) },
            "lookup_field": if self.lookup_field.is_empty() { Value::Null } else { json!(self.lookup_field) },
            "hint": self.hint,
        })
    }
}

#[derive(Debug)]
pub struct ListSchema {
    pub title: String,
    pub description: String,
    pub item_count: u64,
    pub has_unique_permissions: bool,
    pub content_types: Vec<String>,
    pub writable_fields: Vec<FieldSchema>,
    pub read_only_fields: Vec<FieldSchema>,
}

impl ListSchema {
    pub fn to_json(&self, include_read_only: bool) -> Value {
        let mut fields: Vec<Value> = self.writable_fields.iter().map(|f| f.to_json()).collect();
        if include_read_only {
            fields.extend(self.read_only_fields.iter().map(|f| f.to_json()));
        }
        json!({
            "title": self.title,
            "description": self.description,
            "item_count": self.item_count,
            "has_unique_permissions": self.has_unique_permissions,
            "content_types": self.content_types,
            "fields": fields,
            "writable_field_count": self.writable_fields.len(),
        })
    }
}

#[derive(Debug)]
pub struct ValidationIssue {
    pub field: String,
    pub severity: &'static str,
    pub message: String,
}

impl ValidationIssue {
    fn to_json(&self) -> Value {
        json!({"field": self.field, "severity": self.severity, "message": self.message})
    }
}

#[derive(Debug)]
pub struct ValidationResult {
    pub valid: bool,
    pub issues: Vec<ValidationIssue>,
}

impl ValidationResult {
    pub fn to_json(&self) -> Value {
        json!({
            "valid": self.valid,
            "issue_count": self.issues.len(),
            "issues": self.issues.iter().map(|i| i.to_json()).collect::<Vec<_>>(),
        })
    }
}

#[derive(Debug)]
pub struct FieldDiff {
    pub field: String,
    pub display_name: String,
    pub before: Value,
    pub after: Value,
}

impl FieldDiff {
    fn to_json(&self) -> Value {
        json!({"field": self.field, "display_name": self.display_name, "before": self.before, "after": self.after})
    }
}

#[derive(Debug)]
pub struct ItemUpdatePreview {
    pub list: String,
    pub item_id: u64,
    pub handle: String,
    pub diff: Vec<FieldDiff>,
    pub risks: Vec<String>,
    pub confirmation_text: String,
    pub proposed_fields: Value,
}

impl ItemUpdatePreview {
    pub fn to_json(&self) -> Value {
        json!({
            "list": self.list,
            "item_id": self.item_id,
            "handle": self.handle,
            "field_diffs": self.diff.iter().map(|d| d.to_json()).collect::<Vec<_>>(),
            "risks": self.risks,
            "confirmation_text": self.confirmation_text,
            "proposed_fields": self.proposed_fields,
        })
    }
}

#[derive(Debug)]
pub struct RoleAssignment {
    pub member_name: String,
    pub member_login: String,
    pub member_type: String,
    pub roles: Vec<String>,
}

impl RoleAssignment {
    fn to_json(&self) -> Value {
        json!({
            "member_name": self.member_name,
            "member_login": self.member_login,
            "member_type": self.member_type,
            "roles": self.roles,
        })
    }
}

#[derive(Debug)]
pub struct PermissionSummary {
    pub resource_type: String,
    pub resource_title: String,
    pub inherits_permissions: bool,
    pub role_assignments: Vec<RoleAssignment>,
}

impl PermissionSummary {
    pub fn to_json(&self) -> Value {
        json!({
            "resource_type": self.resource_type,
            "resource_title": self.resource_title,
            "inherits_permissions": self.inherits_permissions,
            "role_assignment_count": self.role_assignments.len(),
            "role_assignments": self.role_assignments.iter().map(|r| r.to_json()).collect::<Vec<_>>(),
        })
    }
}

#[derive(Debug)]
pub struct AccessExplanation {
    pub login_name: String,
    pub resource: String,
    pub permissions: Vec<String>,
    pub can_read: bool,
    pub can_write: bool,
    pub can_delete: bool,
    pub can_manage: bool,
    pub note: String,
}

impl AccessExplanation {
    pub fn to_json(&self) -> Value {
        json!({
            "login_name": self.login_name,
            "resource": self.resource,
            "permissions": self.permissions,
            "can_read": self.can_read,
            "can_write": self.can_write,
            "can_delete": self.can_delete,
            "can_manage": self.can_manage,
            "note": self.note,
        })
    }
}

#[derive(Debug)]
pub struct ChangeEntry {
    pub change_type: String,
    pub item_id: Option<u64>,
    pub time: Option<String>,
    pub token: Option<String>,
}

impl ChangeEntry {
    fn to_json(&self) -> Value {
        json!({"change_type": self.change_type, "item_id": self.item_id, "time": self.time, "token": self.token})
    }
}

#[derive(Debug)]
pub struct ChangesDigest {
    pub list: String,
    pub total: usize,
    pub adds: usize,
    pub updates: usize,
    pub deletes: usize,
    pub other: usize,
    pub recent: Vec<ChangeEntry>,
    pub last_token: Option<String>,
}

impl ChangesDigest {
    pub fn to_json(&self) -> Value {
        json!({
            "list": self.list,
            "total": self.total,
            "adds": self.adds,
            "updates": self.updates,
            "deletes": self.deletes,
            "other": self.other,
            "recent_changes": self.recent.iter().map(|e| e.to_json()).collect::<Vec<_>>(),
            "last_token": self.last_token,
        })
    }
}

// ── System field names to exclude from writable list ─────────────────────────

const SYSTEM_INTERNAL_NAMES: &[&str] = &[
    "ID", "Modified", "Created", "Author", "Editor", "owshiddenversion",
    "WorkflowVersion", "_UIVersion", "_UIVersionString", "_Level",
    "_IsCurrentVersion", "Attachments", "ContentTypeId", "GUID",
    "UniqueId", "_HasCopyDestinations", "_CopySource", "ItemChildCount",
    "FolderChildCount", "AppAuthor", "AppEditor", "MetaInfo",
    "ProgId", "SortBehavior", "CheckoutUser", "SMTotalSize",
];

// ── Client methods ────────────────────────────────────────────────────────────

impl SharePointClient {
    /// Return a model-friendly schema for a SharePoint list.
    ///
    /// Fetches list metadata, fields, and content types in parallel. Writable
    /// fields are separated from read-only/system fields. Each field includes
    /// a plain-English `hint` for the correct value format.
    pub async fn describe_list(&self, title: &str) -> SpResult<ListSchema> {
        let (meta_res, fields_res, ct_res) = tokio::join!(
            self.get_list(title),
            self.get_list_fields(title),
            self.get_list_content_types(title),
        );

        let meta = meta_res?;
        let raw_fields = fields_res.unwrap_or_default();
        let raw_cts = ct_res.unwrap_or_default();

        let list_title = meta.get("Title").and_then(|v| v.as_str()).unwrap_or(title).to_string();
        let description = meta.get("Description").and_then(|v| v.as_str()).unwrap_or("").to_string();
        let item_count = meta.get("ItemCount").and_then(|v| v.as_u64()).unwrap_or(0);
        let has_unique = meta.get("HasUniqueRoleAssignments").and_then(|v| v.as_bool()).unwrap_or(false);
        let content_types: Vec<String> = raw_cts
            .iter()
            .filter_map(|ct| ct.get("Name").and_then(|v| v.as_str()).map(|s| s.to_string()))
            .collect();

        let mut writable = Vec::new();
        let mut read_only_fields = Vec::new();

        for f in raw_fields {
            let internal = f.get("InternalName").and_then(|v| v.as_str()).unwrap_or("").to_string();
            if internal.is_empty() { continue; }
            let display = f.get("Title").and_then(|v| v.as_str()).unwrap_or(&internal).to_string();
            let hidden = f.get("Hidden").and_then(|v| v.as_bool()).unwrap_or(false);
            if hidden { continue; }

            let type_kind = f.get("FieldTypeKind").and_then(|v| v.as_u64()).unwrap_or(2);
            let is_read_only = f.get("ReadOnlyField").and_then(|v| v.as_bool()).unwrap_or(false)
                || SYSTEM_INTERNAL_NAMES.contains(&internal.as_str())
                || matches!(type_kind, 12 | 14 | 17 | 18 | 33); // Computed, Guid, File, Attachments, ContentTypeId

            let choices: Vec<String> = f
                .pointer("/Choices/results")
                .and_then(|v| v.as_array())
                .map(|arr| arr.iter().filter_map(|v| v.as_str().map(|s| s.to_string())).collect())
                .unwrap_or_default();
            let lookup_list = f.get("LookupList").and_then(|v| v.as_str()).unwrap_or("").to_string();
            let lookup_field = f.get("LookupField").and_then(|v| v.as_str()).unwrap_or("").to_string();
            let required = f.get("Required").and_then(|v| v.as_bool()).unwrap_or(false);
            let hint = field_hint(type_kind, &choices, &lookup_list);
            let type_name = field_type_name(type_kind).to_string();

            let schema = FieldSchema { internal_name: internal, display_name: display, type_name, type_kind, required, read_only: is_read_only, choices, lookup_list, lookup_field, hint };

            if is_read_only { read_only_fields.push(schema); } else { writable.push(schema); }
        }

        Ok(ListSchema { title: list_title, description, item_count, has_unique_permissions: has_unique, content_types, writable_fields: writable, read_only_fields })
    }

    /// Validate a proposed field map against the list schema before a write.
    ///
    /// Set `is_create = true` to also flag missing required fields as errors.
    pub async fn validate_item_fields(
        &self,
        list_title: &str,
        proposed: &Map<String, Value>,
        is_create: bool,
    ) -> SpResult<ValidationResult> {
        let schema = self.describe_list(list_title).await?;
        let all_fields: Vec<&FieldSchema> = schema.writable_fields.iter().chain(schema.read_only_fields.iter()).collect();

        let mut issues: Vec<ValidationIssue> = Vec::new();

        for (key, val) in proposed {
            let field_def = all_fields.iter().find(|f| f.internal_name == *key || f.display_name == *key);
            match field_def {
                None => issues.push(ValidationIssue {
                    field: key.clone(),
                    severity: "warning",
                    message: format!("Field '{}' not found in list schema — it may be unknown or internal.", key),
                }),
                Some(f) if f.read_only => issues.push(ValidationIssue {
                    field: key.clone(),
                    severity: "error",
                    message: format!("Field '{}' ({}) is read-only and cannot be written.", key, f.type_name),
                }),
                Some(f) => {
                    // Choice validation
                    if matches!(f.type_kind, 6 | 23) && !f.choices.is_empty() {
                        let v_str = val.as_str().unwrap_or("");
                        if !f.choices.iter().any(|c| c == v_str) && !val.is_null() {
                            issues.push(ValidationIssue {
                                field: key.clone(),
                                severity: "error",
                                message: format!("'{}' is not a valid choice for '{}'. Valid choices: {}", v_str, f.display_name, f.choices.join(", ")),
                            });
                        }
                    }
                    // Boolean validation
                    if f.type_kind == 8 && val.as_bool().is_none() && !val.is_null() {
                        issues.push(ValidationIssue {
                            field: key.clone(),
                            severity: "error",
                            message: format!("Field '{}' (Boolean) requires true or false, got: {}", f.display_name, val),
                        });
                    }
                    // Required check on null
                    if f.required && (val.is_null() || val.as_str().map(|s| s.is_empty()).unwrap_or(false)) {
                        issues.push(ValidationIssue {
                            field: key.clone(),
                            severity: "error",
                            message: format!("Field '{}' is required and cannot be set to null or empty.", f.display_name),
                        });
                    }
                }
            }
        }

        // For creates, check that all required writable fields are present
        if is_create {
            for f in &schema.writable_fields {
                if f.required && !proposed.contains_key(&f.internal_name) && !proposed.contains_key(&f.display_name) {
                    issues.push(ValidationIssue {
                        field: f.internal_name.clone(),
                        severity: "error",
                        message: format!("Required field '{}' ({}) is missing from the payload.", f.display_name, f.type_name),
                    });
                }
            }
        }

        let valid = !issues.iter().any(|i| i.severity == "error");
        Ok(ValidationResult { valid, issues })
    }

    /// Fetch the current item and compute a before/after diff for proposed changes.
    ///
    /// Returns risks (overwriting non-null values, clearing required fields) and
    /// a `confirmation_text` that can be shown to the user before applying.
    /// Does not perform any write operation.
    pub async fn preview_item_update(
        &self,
        list_title: &str,
        item_id: u64,
        proposed: &Map<String, Value>,
    ) -> SpResult<ItemUpdatePreview> {
        let (item_res, schema_res) = tokio::join!(
            self.get_item(list_title, item_id),
            self.describe_list(list_title),
        );
        let current = item_res?;
        let schema = schema_res?;
        let field_map: std::collections::HashMap<&str, &FieldSchema> = schema.writable_fields.iter()
            .chain(schema.read_only_fields.iter())
            .map(|f| (f.internal_name.as_str(), f))
            .collect();

        let mut diffs: Vec<FieldDiff> = Vec::new();
        let mut risks: Vec<String> = Vec::new();

        for (key, new_val) in proposed {
            let display = field_map.get(key.as_str()).map(|f| f.display_name.as_str()).unwrap_or(key.as_str());
            let before = current.get(key).cloned().unwrap_or(Value::Null);
            if before != *new_val {
                if !before.is_null() && new_val.is_null() {
                    let req = field_map.get(key.as_str()).map(|f| f.required).unwrap_or(false);
                    if req {
                        risks.push(format!("Clearing required field '{}' — this may cause a validation error.", display));
                    } else {
                        risks.push(format!("Clearing existing value in '{}'.", display));
                    }
                } else if !before.is_null() && !new_val.is_null() && before != *new_val {
                    risks.push(format!("Overwriting '{}': {:?} → {:?}", display, before.to_string(), new_val.to_string()));
                }
                diffs.push(FieldDiff { field: key.clone(), display_name: display.to_string(), before, after: new_val.clone() });
            }
        }

        let risk_level = if risks.is_empty() { "LOW" } else if risks.len() <= 2 { "MEDIUM" } else { "HIGH" };

        let diff_summary: Vec<String> = diffs.iter().map(|d| {
            format!("  {}: {} → {}", d.display_name, d.before, d.after)
        }).collect();

        let confirmation = format!(
            "Update {} field(s) on item #{} in '{}':\n{}\nRisk: {}\nApply with: sp_update_item(list_title='{}', item_id={}, updates={{...}})",
            diffs.len(), item_id, list_title,
            diff_summary.join("\n"),
            risk_level,
            list_title, item_id
        );

        let handle = make_handle2(list_title, item_id);
        Ok(ItemUpdatePreview { list: list_title.to_string(), item_id, handle, diff: diffs, risks, confirmation_text: confirmation, proposed_fields: Value::Object(proposed.clone()) })
    }

    /// Summarise all role assignments on a list, or the web if `list_title` is None.
    ///
    /// Expands `Member` and `RoleDefinitionBindings` so each assignment shows
    /// the principal's display name, login, type, and the role names they hold.
    pub async fn get_permission_summary(&self, list_title: Option<&str>) -> SpResult<PermissionSummary> {
        let (assignments_val, rtype, rtitle, inherits_flag) = if let Some(title) = list_title {
            let path = format!("/web/lists/getbytitle('{}')/roleassignments", enc(title));
            let v = self.get_with_query(&path, &[("$expand", "Member,RoleDefinitionBindings")]).await?;
            let meta = self.get_list(title).await.unwrap_or_default();
            let inherits = !meta.get("HasUniqueRoleAssignments").and_then(|v| v.as_bool()).unwrap_or(false);
            (unwrap_results(v), "list", title.to_string(), inherits)
        } else {
            let v = self.get_with_query("/web/roleassignments", &[("$expand", "Member,RoleDefinitionBindings")]).await?;
            let web = self.get_web(None).await.unwrap_or_default();
            let title = web.get("Title").and_then(|v| v.as_str()).unwrap_or("(web)").to_string();
            (unwrap_results(v), "web", title, false)
        };

        let role_assignments: Vec<RoleAssignment> = assignments_val.iter().filter_map(|ra| {
            let member = ra.get("Member")?;
            let member_name = member.get("Title").and_then(|v| v.as_str()).unwrap_or("").to_string();
            let member_login = member.get("LoginName").and_then(|v| v.as_str()).unwrap_or("").to_string();
            let principal_type = member.get("PrincipalType").and_then(|v| v.as_u64()).unwrap_or(0);
            let member_type = match principal_type {
                1 => "User",
                2 => "DistributionList",
                4 => "SecurityGroup",
                8 => "SharePointGroup",
                _ => "Unknown",
            }.to_string();
            let roles: Vec<String> = ra
                .pointer("/RoleDefinitionBindings/results")
                .and_then(|v| v.as_array())
                .map(|arr| arr.iter().filter_map(|r| r.get("Name").and_then(|v| v.as_str()).map(|s| s.to_string())).collect())
                .unwrap_or_default();
            Some(RoleAssignment { member_name, member_login, member_type, roles })
        }).collect();

        Ok(PermissionSummary { resource_type: rtype.to_string(), resource_title: rtitle, inherits_permissions: inherits_flag, role_assignments })
    }

    /// Decode a user's effective base permissions on the web or a specific list.
    ///
    /// Returns a list of permission names the user holds, plus convenience flags
    /// (`can_read`, `can_write`, `can_delete`, `can_manage`) and a plain-English note.
    pub async fn explain_access(
        &self,
        login_name: &str,
        list_title: Option<&str>,
    ) -> SpResult<AccessExplanation> {
        let resource = match list_title {
            Some(t) => format!("list:{}", t),
            None => "web".to_string(),
        };

        let perm_val = match list_title {
            Some(t) => {
                let path = format!(
                    "/web/lists/getbytitle('{}')/getusereffectivepermissions(@u)?@u='{}'",
                    enc(t), enc(login_name)
                );
                let v = self.get(&path).await?;
                unwrap_d(v)
            }
            None => self.get_user_effective_permissions(login_name).await?,
        };

        let high = perm_val.get("High")
            .and_then(|v| v.as_str().and_then(|s| s.parse::<u64>().ok()).or_else(|| v.as_u64()))
            .unwrap_or(0);
        let low = perm_val.get("Low")
            .and_then(|v| v.as_str().and_then(|s| s.parse::<u64>().ok()).or_else(|| v.as_u64()))
            .unwrap_or(0);

        let perms = decode_base_permissions(high, low);
        let can_read = perms.contains(&"ViewListItems");
        let can_write = perms.contains(&"EditListItems") || perms.contains(&"AddListItems");
        let can_delete = perms.contains(&"DeleteListItems");
        let can_manage = perms.contains(&"ManageLists") || perms.contains(&"ManagePermissions") || perms.contains(&"ManageWeb");
        let note = permission_summary_note(&perms).to_string();

        Ok(AccessExplanation {
            login_name: login_name.to_string(),
            resource,
            permissions: perms.iter().map(|s| s.to_string()).collect(),
            can_read,
            can_write,
            can_delete,
            can_manage,
            note,
        })
    }

    /// Summarise list changes since an optional token, returning counts by type
    /// and the most recent change entries.
    pub async fn get_changes_digest(
        &self,
        list_title: &str,
        since_token: Option<&str>,
        max: usize,
    ) -> SpResult<ChangesDigest> {
        let q = ChangeQuery {
            change_token_start: since_token,
            ..ChangeQuery::default()
        };
        let changes = self.get_list_changes(list_title, &q).await?;
        let total = changes.len();
        let mut adds = 0usize;
        let mut updates = 0usize;
        let mut deletes = 0usize;
        let mut other = 0usize;
        let mut entries: Vec<ChangeEntry> = Vec::new();
        let mut last_token: Option<String> = None;

        for c in &changes {
            let change_type_int = c.get("ChangeType").and_then(|v| v.as_u64()).unwrap_or(0);
            let change_type_str = match change_type_int {
                1 => { adds += 1; "Add" }
                2 => { updates += 1; "Update" }
                3 => { deletes += 1; "Delete" }
                4 => { other += 1; "Rename" }
                5 => { other += 1; "Move" }
                6 => { other += 1; "Restore" }
                _ => { other += 1; "Other" }
            };
            let item_id = c.get("ItemId").and_then(|v| v.as_u64());
            let time = c.get("Time").and_then(|v| v.as_str()).map(|s| s.to_string());
            let token = c.pointer("/ChangeToken/StringValue").and_then(|v| v.as_str()).map(|s| s.to_string());
            if let Some(t) = &token { last_token = Some(t.clone()); }
            if entries.len() < max {
                entries.push(ChangeEntry { change_type: change_type_str.to_string(), item_id, time, token });
            }
        }

        Ok(ChangesDigest { list: list_title.to_string(), total, adds, updates, deletes, other, recent: entries, last_token })
    }

    /// Find files in a folder (recursively) that have not been modified in `stale_days` days.
    ///
    /// Returns files sorted oldest-first, capped at `max` results.
    pub async fn stale_content_report(
        &self,
        folder_url: &str,
        stale_days: u64,
        max: usize,
    ) -> SpResult<Vec<Value>> {
        let files = self.get_folder_files_recursive(folder_url).await?;
        let now = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map(|d| d.as_secs())
            .unwrap_or(0);
        let threshold = stale_days * 86400;

        let mut stale: Vec<(u64, Value)> = files
            .into_iter()
            .filter_map(|f| {
                let ts_str = f.get("TimeLastModified").and_then(|v| v.as_str())?;
                let ts = parse_sp_ts(ts_str)?;
                if now > ts && (now - ts) > threshold {
                    let days_old = (now - ts) / 86400;
                    let card = json!({
                        "name": f.get("Name").and_then(|v| v.as_str()),
                        "url": f.get("ServerRelativeUrl").and_then(|v| v.as_str()),
                        "last_modified": ts_str,
                        "days_since_modified": days_old,
                        "size_bytes": f.get("Length").and_then(|v| v.as_str().and_then(|s| s.parse::<u64>().ok()).or_else(|| v.as_u64())).unwrap_or(0),
                    });
                    Some((ts, card))
                } else {
                    None
                }
            })
            .collect();

        stale.sort_by_key(|(ts, _)| *ts); // oldest first
        Ok(stale.into_iter().take(max).map(|(_, v)| v).collect())
    }
}

fn make_handle2(list_title: &str, item_id: u64) -> String {
    make_handle("item", &format!("{}|{}", list_title, item_id))
}

// ── Tests ─────────────────────────────────────────────────────────────────────

#[cfg(test)]
mod tests {
    use super::*;

    // ── Unit tests ────────────────────────────────────────────────────────────

    #[test]
    fn field_type_name_known_values() {
        assert_eq!(field_type_name(2), "Text");
        assert_eq!(field_type_name(6), "Choice");
        assert_eq!(field_type_name(7), "Lookup");
        assert_eq!(field_type_name(20), "User");
        assert_eq!(field_type_name(999), "ManagedMetadata");
        assert_eq!(field_type_name(0), "Unknown");
    }

    #[test]
    fn decode_base_permissions_full_mask() {
        let perms = decode_base_permissions(0x7FFF_FFFF, 0xFFFF_FFFF);
        assert!(perms.contains(&"ViewListItems"));
        assert!(perms.contains(&"EditListItems"));
        assert!(perms.contains(&"DeleteListItems"));
        assert!(perms.contains(&"ManageWeb"));
        assert!(perms.contains(&"ManagePermissions"));
    }

    #[test]
    fn decode_base_permissions_read_only() {
        // Only ViewListItems (0x01) + Open (0x10000) + ViewPages (0x20000)
        let perms = decode_base_permissions(0, 0x01 | 0x10000 | 0x20000);
        assert!(perms.contains(&"ViewListItems"));
        assert!(!perms.contains(&"EditListItems"));
        assert!(!perms.contains(&"DeleteListItems"));
    }

    #[test]
    fn decode_base_permissions_empty_mask() {
        let perms = decode_base_permissions(0, 0);
        assert!(perms.is_empty());
    }

    #[test]
    fn permission_summary_note_levels() {
        assert_eq!(permission_summary_note(&["ManageWeb"]), "Full management access");
        assert_eq!(permission_summary_note(&["ViewListItems"]), "Read-only access");
        assert_eq!(permission_summary_note(&["EditListItems", "AddListItems", "DeleteListItems"]), "Read and write items (Contribute-level)");
        assert_eq!(permission_summary_note(&[]), "No significant list access detected");
    }

    #[test]
    fn field_hint_choice() {
        let h = field_hint(6, &["Alpha".to_string(), "Beta".to_string()], "");
        assert!(h.contains("Alpha"));
        assert!(h.contains("Beta"));
    }

    #[test]
    fn field_hint_lookup() {
        let h = field_hint(7, &[], "Tasks");
        assert!(h.contains("Tasks"));
        assert!(h.contains("LookupId"));
    }

    fn test_cfg(base_url: &str) -> crate::config::Config {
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

    // ── describe_list (wiremock) ──────────────────────────────────────────────

    #[tokio::test]
    async fn describe_list_shapes_fields() {
        use wiremock::{Mock, MockServer, ResponseTemplate};
        use wiremock::matchers::{method, path};

        let server = MockServer::start().await;
        Mock::given(method("GET")).and(path("/_api/web/lists/getbytitle('Tasks')"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"Title": "Tasks", "Description": "A task list", "ItemCount": 10, "HasUniqueRoleAssignments": false}
            }))).mount(&server).await;
        Mock::given(method("GET")).and(path("/_api/web/lists/getbytitle('Tasks')/fields"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": { "results": [
                    {"InternalName": "Title", "Title": "Task Name", "FieldTypeKind": 2, "Required": true, "ReadOnlyField": false, "Hidden": false},
                    {"InternalName": "Status", "Title": "Status", "FieldTypeKind": 6, "Required": false, "ReadOnlyField": false, "Hidden": false,
                     "Choices": {"results": ["Not Started", "In Progress", "Done"]}},
                    {"InternalName": "ID", "Title": "ID", "FieldTypeKind": 15, "Required": false, "ReadOnlyField": true, "Hidden": false},
                    {"InternalName": "Modified", "Title": "Modified", "FieldTypeKind": 4, "Required": false, "ReadOnlyField": false, "Hidden": false},
                ]}
            }))).mount(&server).await;
        Mock::given(method("GET")).and(path("/_api/web/lists/getbytitle('Tasks')/contenttypes"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": { "results": [{"Name": "Item"}, {"Name": "Task"}] }
            }))).mount(&server).await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let schema = client.describe_list("Tasks").await.unwrap();
        assert_eq!(schema.title, "Tasks");
        assert_eq!(schema.item_count, 10);
        assert_eq!(schema.content_types, vec!["Item", "Task"]);
        // Status should be writable
        let status = schema.writable_fields.iter().find(|f| f.internal_name == "Status");
        assert!(status.is_some());
        assert_eq!(status.unwrap().choices, vec!["Not Started", "In Progress", "Done"]);
        // ID should be read-only (system field)
        let id_field = schema.read_only_fields.iter().find(|f| f.internal_name == "ID");
        assert!(id_field.is_some());
        // Modified should be read-only (system field)
        let modified_field = schema.read_only_fields.iter().find(|f| f.internal_name == "Modified");
        assert!(modified_field.is_some());
    }

    // ── validate_item_fields ──────────────────────────────────────────────────

    #[tokio::test]
    async fn validate_item_fields_catches_bad_choice() {
        use wiremock::{Mock, MockServer, ResponseTemplate};
        use wiremock::matchers::{method, path};

        let server = MockServer::start().await;
        Mock::given(method("GET")).and(path("/_api/web/lists/getbytitle('Tasks')"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"Title": "Tasks", "ItemCount": 0, "HasUniqueRoleAssignments": false}
            }))).mount(&server).await;
        Mock::given(method("GET")).and(path("/_api/web/lists/getbytitle('Tasks')/fields"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": { "results": [
                    {"InternalName": "Status", "Title": "Status", "FieldTypeKind": 6, "Required": false, "ReadOnlyField": false, "Hidden": false,
                     "Choices": {"results": ["Open", "Closed"]}}
                ]}
            }))).mount(&server).await;
        Mock::given(method("GET")).and(path("/_api/web/lists/getbytitle('Tasks')/contenttypes"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({"d": {"results": []}}))).mount(&server).await;

        let client = SharePointClient::new(test_cfg(&server.uri())).unwrap();
        let mut fields = Map::new();
        fields.insert("Status".to_string(), serde_json::json!("InvalidChoice"));
        let result = client.validate_item_fields("Tasks", &fields, false).await.unwrap();
        assert!(!result.valid);
        assert!(result.issues.iter().any(|i| i.severity == "error" && i.message.contains("InvalidChoice")));
    }
}
