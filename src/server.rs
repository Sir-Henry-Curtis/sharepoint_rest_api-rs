use std::sync::Arc;

use anyhow::Result;
use base64::{engine::general_purpose, Engine};
use rmcp::{
    ServerHandler,
    handler::server::{router::tool::ToolRouter, wrapper::Parameters},
    model::{CallToolResult, Content, Implementation, ServerCapabilities, ServerInfo},
    schemars, tool, tool_handler, tool_router,
};
use serde::Deserialize;
use serde_json::{json, Value};

use crate::client::{cards::is_text_extractable, changes::ChangeQuery, items::{CamlQuery, ItemQuery}, resolver::parse_handle, search::{normalize_search_rows, SearchQuery}, SharePointClient};
use crate::config::Config;

// ── Helpers ───────────────────────────────────────────────────────────────────

fn ok(v: Value) -> CallToolResult {
    let text = serde_json::to_string_pretty(&v)
        .unwrap_or_else(|e| format!("{{\"error\": \"{}\"}}", e));
    CallToolResult::success(vec![Content::text(text)])
}

fn ok_vec(v: Vec<Value>) -> CallToolResult {
    ok(Value::Array(v))
}

fn ok_guided(v: Value, next_steps: &str, summary: &str) -> CallToolResult {
    let json_text = serde_json::to_string_pretty(&v)
        .unwrap_or_else(|e| format!("{{\"error\": \"{}\"}}", e));
    let text = format!(
        "{}\n\n## Next Steps\n{}\n\n## Summary Directive\n{}",
        json_text, next_steps, summary
    );
    CallToolResult::success(vec![Content::text(text)])
}

fn ok_vec_guided(v: Vec<Value>, next_steps: &str, summary: &str) -> CallToolResult {
    ok_guided(Value::Array(v), next_steps, summary)
}

fn sp_err(e: impl std::fmt::Display) -> CallToolResult {
    CallToolResult::error(vec![Content::text(format!("Error: {}", e))])
}

macro_rules! try_sp {
    ($expr:expr) => {
        match $expr {
            Ok(v) => v,
            Err(e) => return sp_err(e),
        }
    };
}

macro_rules! guard_write {
    ($self:expr) => {
        if $self.read_only {
            return sp_err(
                "Operation not permitted: server is in read-only mode. \
                 Set SHAREPOINT_READ_ONLY=false (or unset it) to enable write operations.",
            );
        }
    };
}

// ── Server ────────────────────────────────────────────────────────────────────

#[derive(Clone)]
pub struct SharePointServer {
    client: Arc<SharePointClient>,
    tool_router: ToolRouter<Self>,
    read_only: bool,
}

impl SharePointServer {
    pub async fn new(config: Config) -> Result<Self> {
        let read_only = config.read_only;
        let client =
            SharePointClient::new(config).map_err(|e| anyhow::anyhow!("{}", e))?;
        Ok(Self {
            client: Arc::new(client),
            tool_router: Self::tool_router(),
            read_only,
        })
    }
}

// ── Parameter structs ─────────────────────────────────────────────────────────

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct SiteUrlParam {
    #[schemars(description = "Optional sub-site URL. Omit to use the configured default site.")]
    pub site_url: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateWebParams {
    #[schemars(description = "Title of the new web")]
    pub title: String,
    #[schemars(description = "URL segment for the new web (no spaces)")]
    pub url: String,
    #[schemars(description = "Description of the new web")]
    pub description: Option<String>,
    #[schemars(description = "SharePoint web template, e.g. 'STS#0' for Team Site")]
    pub template: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateWebParams {
    #[schemars(description = "New title for the web")]
    pub title: Option<String>,
    #[schemars(description = "New description for the web")]
    pub description: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ListTitleParam {
    #[schemars(description = "Exact title of the SharePoint list or library")]
    pub list_title: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ListIdParam {
    #[schemars(description = "GUID of the SharePoint list, e.g. 'a1b2c3d4-...'")]
    pub list_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct AbsoluteUrlParam {
    #[schemars(description = "Absolute URL of the file, e.g. the Path property returned by sp_search")]
    pub url: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateListParams {
    #[schemars(description = "Title of the new list")]
    pub title: String,
    #[schemars(description = "Description of the new list")]
    pub description: Option<String>,
    #[schemars(description = "List template ID: 100=Generic, 101=Document Library, 106=Events, 107=Tasks, 109=Picture Library")]
    pub template: Option<u32>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateListParams {
    #[schemars(description = "Title of the list to update")]
    pub list_title: String,
    #[schemars(description = "JSON object of list properties to update, e.g. {\"Title\":\"New Name\"}")]
    pub updates: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct GetItemsParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "OData $filter expression, e.g. \"Status eq 'Active'\"")]
    pub filter: Option<String>,
    #[schemars(description = "Comma-separated fields to return, e.g. \"Title,ID,Author\"")]
    pub select: Option<String>,
    #[schemars(description = "Fields to expand, e.g. \"Author,Editor\"")]
    pub expand: Option<String>,
    #[schemars(description = "OData $orderby expression, e.g. \"Created desc\"")]
    pub orderby: Option<String>,
    #[schemars(description = "Maximum number of items to return (default 100)")]
    pub top: Option<u32>,
    #[schemars(description = "Number of items to skip for pagination")]
    pub skip: Option<u32>,
    #[schemars(description = "Opaque $skiptoken from a prior response d.__next URL for server-side continuation paging")]
    pub skiptoken: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct GetAllItemsParams {
    #[schemars(description = "Exact title of the list to query")]
    pub list_title: String,
    #[schemars(description = "OData $filter expression, e.g. \"Status eq 'Active'\"")]
    pub filter: Option<String>,
    #[schemars(description = "Comma-separated fields to return, e.g. \"ID,Title,Modified\"")]
    pub select: Option<String>,
    #[schemars(description = "Comma-separated relationships to expand, e.g. \"File,Author\"")]
    pub expand: Option<String>,
    #[schemars(description = "OData $orderby expression, e.g. \"Modified desc\"")]
    pub orderby: Option<String>,
    #[schemars(description = "Page size per HTTP request (default 5000, SharePoint maximum ~5000)")]
    pub page_size: Option<u32>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateItemMergeParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub id: u64,
    #[schemars(description = "JSON object of field values to update")]
    pub fields: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateItemEtagParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub id: u64,
    #[schemars(description = "ETag value from __metadata.etag of a prior get_item response, e.g. \"\\\"1\\\"\"")]
    pub etag: String,
    #[schemars(description = "JSON object of field values to update")]
    pub fields: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct DeleteItemEtagParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub id: u64,
    #[schemars(description = "ETag value from __metadata.etag of a prior get_item response, e.g. \"\\\"1\\\"\"")]
    pub etag: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct GetItemAttachmentContentParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub item_id: u64,
    #[schemars(description = "Exact attachment file name, e.g. \"report.pdf\"")]
    pub file_name: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ResourcePathParam {
    #[schemars(description = "Server-relative path with unencoded characters, e.g. \"/sites/test/docs/Q4 #report.docx\"")]
    pub decoded_url: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateFileContentParams {
    #[schemars(description = "Server-relative URL of the file to update")]
    pub url: String,
    #[schemars(description = "New file content as a base64-encoded string")]
    pub content_base64: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ListItemsSinceTokenParams {
    #[schemars(description = "Title of the list to sync")]
    pub list_title: String,
    #[schemars(description = "Sync token from the NewChangeToken of a prior response. Omit for an initial full sync.")]
    pub sync_token: Option<String>,
    #[schemars(description = "Maximum number of items to return per call (default 1000)")]
    pub row_limit: Option<u32>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ItemByIdParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateItemParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "JSON object of field values, e.g. {\"Title\":\"My Item\",\"Status\":\"Active\"}")]
    pub fields: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateItemParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub id: u64,
    #[schemars(description = "JSON object of fields to update")]
    pub fields: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct AddFieldParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Field definition JSON. Must include __metadata.type, e.g. {\"__metadata\":{\"type\":\"SP.Field\"},\"Title\":\"MyField\",\"FieldTypeKind\":2}")]
    pub field_def: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct FieldNameParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Internal or display name of the field")]
    pub field_name: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateFieldParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Internal or display name of the field")]
    pub field_name: String,
    #[schemars(description = "JSON object of field properties to update")]
    pub updates: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ServerRelativeUrlParam {
    #[schemars(description = "Server-relative URL, e.g. '/sites/mysite/Shared Documents/folder'")]
    pub url: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UploadFileParams {
    #[schemars(description = "Server-relative URL of the destination folder")]
    pub folder_url: String,
    #[schemars(description = "File name including extension")]
    pub file_name: String,
    #[schemars(description = "Base64-encoded file content")]
    pub content_base64: String,
    #[schemars(description = "Whether to overwrite an existing file (default true)")]
    pub overwrite: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct MoveFileParams {
    #[schemars(description = "Source server-relative URL")]
    pub source_url: String,
    #[schemars(description = "Destination server-relative URL (full path including file name)")]
    pub dest_url: String,
    #[schemars(description = "Whether to overwrite the destination if it exists (default false)")]
    pub overwrite: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CheckInParams {
    #[schemars(description = "Server-relative URL of the file")]
    pub url: String,
    #[schemars(description = "Check-in comment")]
    pub comment: Option<String>,
    #[schemars(description = "Check-in type: 0=Minor, 1=Major, 2=Overwrite (default 1)")]
    pub checkin_type: Option<u8>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct FileCommentParams {
    #[schemars(description = "Server-relative URL of the file, e.g. '/sites/mysite/Shared Documents/report.docx'")]
    pub url: String,
    #[schemars(description = "Optional comment for the publish/approve/deny operation")]
    pub comment: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ChunkedUploadParams {
    #[schemars(description = "Server-relative URL of the destination folder")]
    pub folder_url: String,
    #[schemars(description = "File name including extension")]
    pub file_name: String,
    #[schemars(description = "Base64-encoded file content")]
    pub content_base64: String,
    #[schemars(description = "Whether to overwrite an existing file (default true)")]
    pub overwrite: Option<bool>,
    #[schemars(description = "Chunk size in bytes (default 10485760 = 10 MiB). Files smaller than this use a single-request upload.")]
    pub chunk_size: Option<usize>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct WopiFrameParams {
    #[schemars(description = "Server-relative URL of the file to open")]
    pub url: String,
    #[schemars(description = "WOPI action: 'view' (default), 'edit', or 'mobileview'")]
    pub action: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct StartUploadSessionParams {
    #[schemars(description = "Server-relative URL of the destination folder, e.g. /sites/mysite/Documents")]
    pub folder_url: String,
    #[schemars(description = "File name including extension")]
    pub file_name: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UploadSessionChunkParams {
    #[schemars(description = "Upload ID from sp_start_upload_session")]
    pub upload_id: String,
    #[schemars(description = "Server-relative URL of the in-progress file from sp_start_upload_session")]
    pub file_url: String,
    #[schemars(description = "Current byte offset from sp_start_upload_session or previous sp_upload_session_chunk")]
    pub next_offset: u64,
    #[schemars(description = "Base64-encoded chunk data (non-final — use sp_finish_upload_session for the last chunk)")]
    pub chunk_base64: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct FinishUploadSessionParams {
    #[schemars(description = "Upload ID from sp_start_upload_session")]
    pub upload_id: String,
    #[schemars(description = "Server-relative URL of the in-progress file")]
    pub file_url: String,
    #[schemars(description = "Current byte offset (accumulated total of all prior chunks)")]
    pub next_offset: u64,
    #[schemars(description = "Base64-encoded final chunk data")]
    pub final_chunk_base64: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct BatchExecuteParams {
    #[schemars(description = "Array of batch operations. Each item: {\"op\": \"get\"|\"post\"|\"patch\"|\"delete\", \"path\": \"/web/...\", \"body\": {...}}. Body is required for post and patch.")]
    pub operations: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct DownloadFileToPathParams {
    #[schemars(description = "Server-relative URL of the file to download, e.g. /sites/mysite/Documents/report.docx")]
    pub file_url: String,
    #[schemars(description = "Absolute local filesystem path to write the file, e.g. /tmp/report.docx")]
    pub local_path: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct DownloadFolderParams {
    #[schemars(description = "Server-relative URL of the folder to download recursively")]
    pub folder_url: String,
    #[schemars(description = "Absolute local directory path where files will be written, e.g. /tmp/mysite-docs")]
    pub local_dir: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CamlQueryParams {
    #[schemars(description = "Title of the list to query")]
    pub list_title: String,
    #[schemars(description = "CAML <View> XML, e.g. \"<View Scope='RecursiveAll'><Query><Where><Eq><FieldRef Name='Status'/><Value Type='Text'>Active</Value></Eq></Where></Query><RowLimit>100</RowLimit></View>\"")]
    pub view_xml: String,
    #[schemars(description = "Optional server-relative folder URL to restrict the query to a specific subfolder")]
    pub folder_url: Option<String>,
    #[schemars(description = "Return dates in UTC (default false)")]
    pub dates_in_utc: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ItemVersionParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub id: u64,
    #[schemars(description = "Version ID (integer from sp_get_item_versions)")]
    pub version_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct RenderListDataParams {
    #[schemars(description = "Title of the list or library")]
    pub list_title: String,
    #[schemars(description = "Full <View> XML including <Query> and <RowLimit>, e.g. \"<View><Query><OrderBy><FieldRef Name='Modified' Ascending='FALSE'/></OrderBy></Query><RowLimit>50</RowLimit></View>\"")]
    pub view_xml: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateFieldFromXmlParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "CAML <Field> schema XML, e.g. \"<Field Type='Note' DisplayName='Description' Name='Description' StaticName='Description'/>\"")]
    pub schema_xml: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ListContentTypeFieldLinkParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Content type ID string, e.g. '0x0101'")]
    pub ct_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct AddFieldLinkParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Content type ID string, e.g. '0x0101'")]
    pub ct_id: String,
    #[schemars(description = "Internal name of the field to add")]
    pub field_internal_name: String,
    #[schemars(description = "Whether the field is required in this content type (default false)")]
    pub required: Option<bool>,
    #[schemars(description = "Whether to hide the field (default false)")]
    pub hidden: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct DeleteFieldLinkParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Content type ID string, e.g. '0x0101'")]
    pub ct_id: String,
    #[schemars(description = "GUID of the field link to remove")]
    pub field_link_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct AddSubscriptionParams {
    #[schemars(description = "List GUID (use sp_get_list to find the Id field)")]
    pub list_id: String,
    #[schemars(description = "HTTPS URL that will receive webhook notifications")]
    pub notification_url: String,
    #[schemars(description = "Expiration datetime in ISO 8601 format, e.g. '2026-11-01T00:00:00Z'. Max 180 days from now for SharePoint Online.")]
    pub expiration_datetime: String,
    #[schemars(description = "Optional opaque string returned with each notification to identify the subscription")]
    pub client_state: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateSubscriptionParams {
    #[schemars(description = "List GUID")]
    pub list_id: String,
    #[schemars(description = "Subscription GUID (from sp_get_list_subscriptions)")]
    pub subscription_id: String,
    #[schemars(description = "New expiration datetime in ISO 8601 format")]
    pub expiration_datetime: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct SubscriptionIdParams {
    #[schemars(description = "List GUID")]
    pub list_id: String,
    #[schemars(description = "Subscription GUID")]
    pub subscription_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ItemAttachmentUploadParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub item_id: u64,
    #[schemars(description = "Attachment file name")]
    pub file_name: String,
    #[schemars(description = "Base64-encoded attachment content")]
    pub content_base64: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ItemAttachmentDeleteParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub item_id: u64,
    #[schemars(description = "Attachment file name")]
    pub file_name: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UserIdParam {
    #[schemars(description = "Integer user ID")]
    pub id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UserLoginParam {
    #[schemars(description = "User login name, e.g. 'DOMAIN\\\\username' or 'i:0#.w|domain\\\\user'")]
    pub login_name: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct GroupIdParam {
    #[schemars(description = "Integer group ID")]
    pub id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct GroupNameParam {
    #[schemars(description = "Group display name")]
    pub name: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct GroupMemberParams {
    #[schemars(description = "Integer group ID")]
    pub group_id: u64,
    #[schemars(description = "User login name")]
    pub login_name: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateGroupParams {
    #[schemars(description = "Group title")]
    pub title: String,
    #[schemars(description = "Group description")]
    pub description: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct SearchParams {
    #[schemars(description = "KQL query string, e.g. 'ContentType:Document AND Title:report*'")]
    pub query: String,
    #[schemars(description = "Comma-separated managed properties to return")]
    pub select_properties: Option<String>,
    #[schemars(description = "Starting result row for pagination (default 0)")]
    pub start_row: Option<u32>,
    #[schemars(description = "Maximum results to return (default 10, max 500)")]
    pub row_limit: Option<u32>,
    #[schemars(description = "Sort expression, e.g. 'LastModifiedTime:descending'")]
    pub sort_list: Option<String>,
    #[schemars(description = "Refiners to include in results")]
    pub refiners: Option<String>,
    #[schemars(description = "Refinement filters to apply")]
    pub refinement_filters: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct PeopleSearchParams {
    #[schemars(description = "Name, email, or other people search query")]
    pub query: String,
    #[schemars(description = "Maximum results to return (default 10)")]
    pub row_limit: Option<u32>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct SuggestParam {
    #[schemars(description = "Partial query string for autocomplete suggestions")]
    pub query: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct PermissionParams {
    #[schemars(description = "Principal ID (user or group integer ID)")]
    pub principal_id: u64,
    #[schemars(description = "Role definition ID (from sp_get_role_definitions)")]
    pub role_def_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ListPermissionParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Principal ID (user or group integer ID)")]
    pub principal_id: u64,
    #[schemars(description = "Role definition ID (from sp_get_role_definitions)")]
    pub role_def_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct InheritanceParams {
    #[schemars(description = "Copy existing role assignments to the broken inheritance")]
    pub copy_assignments: Option<bool>,
    #[schemars(description = "Clear role assignments on sub-scopes")]
    pub clear_subscopes: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ListInheritanceParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Copy existing role assignments")]
    pub copy_assignments: Option<bool>,
    #[schemars(description = "Clear role assignments on sub-scopes")]
    pub clear_subscopes: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ViewParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "View title")]
    pub view_title: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateViewParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Title for the new view")]
    pub view_title: String,
    #[schemars(description = "Comma-separated field internal names to include")]
    pub fields: Option<String>,
    #[schemars(description = "CAML query string for the view")]
    pub query: Option<String>,
    #[schemars(description = "Rows per page (default 30)")]
    pub row_limit: Option<u32>,
    #[schemars(description = "Whether this is a personal view (default false)")]
    pub personal_view: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateViewParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Title of the view to update")]
    pub view_title: String,
    #[schemars(description = "JSON object of view properties to update")]
    pub updates: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ContentTypeIdParam {
    #[schemars(description = "Content type ID string, e.g. '0x0101'")]
    pub id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ContentTypeDefParam {
    #[schemars(description = "Full SP.ContentType JSON definition")]
    pub definition: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct FileVersionParams {
    #[schemars(description = "Server-relative URL of the file")]
    pub url: String,
    #[schemars(description = "Version ID integer")]
    pub version_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct RawGetParam {
    #[schemars(description = "API path relative to /_api, e.g. '/web/features'")]
    pub path: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct RawPostParam {
    #[schemars(description = "API path relative to /_api")]
    pub path: String,
    #[schemars(description = "JSON body to send")]
    pub body: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct NavNodeParams {
    #[schemars(description = "Display title of the navigation node")]
    pub title: String,
    #[schemars(description = "URL the node links to (server-relative or absolute)")]
    pub url: String,
    #[schemars(description = "True if the URL is external to the site (default false)")]
    pub is_external: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct NavNodeIdParam {
    #[schemars(description = "Integer ID of the navigation node (from sp_get_top_nav_nodes or sp_get_quick_launch_nodes)")]
    pub node_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateNavNodeParams {
    #[schemars(description = "Integer ID of the navigation node to update")]
    pub node_id: u64,
    #[schemars(description = "New display title (optional)")]
    pub title: Option<String>,
    #[schemars(description = "New URL (optional)")]
    pub url: Option<String>,
    #[schemars(description = "Whether the link is external (optional)")]
    pub is_external: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct RecycleBinItemParam {
    #[schemars(description = "GUID of the recycle bin item (from sp_get_recycle_bin)")]
    pub item_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct RestoreRecycleBinParams {
    #[schemars(description = "One or more recycle bin item GUIDs to restore (comma-separated)")]
    pub item_ids: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct FeatureIdParam {
    #[schemars(description = "Feature GUID, e.g. 'B21B090C-C796-4B0F-AC0F-7EF1659E20B5'")]
    pub feature_id: String,
    #[schemars(description = "Force activation even if already active (default false)")]
    pub force: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct DeactivateFeatureParam {
    #[schemars(description = "Feature GUID to deactivate")]
    pub feature_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct PageItemIdParam {
    #[schemars(description = "Integer item ID of the page in the Site Pages library")]
    pub item_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreatePageParams {
    #[schemars(description = "Title for the new page")]
    pub title: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdatePageParams {
    #[schemars(description = "Integer item ID of the page in the Site Pages library")]
    pub item_id: u64,
    #[schemars(description = "JSON object of fields to update, e.g. {\"Title\": \"New Title\", \"PromotedState\": 1}")]
    pub fields: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdatePageCanvasParams {
    #[schemars(description = "Integer item ID of the page in the Site Pages library")]
    pub item_id: u64,
    #[schemars(description = "Canvas content as a JSON string (array of section objects from CanvasContent1 field)")]
    pub canvas_json: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct AddPageCommentParams {
    #[schemars(description = "Integer item ID of the page in the Site Pages library")]
    pub item_id: u64,
    #[schemars(description = "Text body of the comment to add")]
    pub text: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct DeletePageCommentParams {
    #[schemars(description = "Integer item ID of the page in the Site Pages library")]
    pub item_id: u64,
    #[schemars(description = "Integer ID of the comment to delete")]
    pub comment_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CopyPageParams {
    #[schemars(description = "Item ID of the source page to copy")]
    pub source_item_id: u64,
    #[schemars(description = "Title for the new copied page")]
    pub new_title: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateWikiPageParams {
    #[schemars(description = "Server-relative URL of the target folder, e.g. /sites/mysite/SitePages")]
    pub folder_server_relative_url: String,
    #[schemars(description = "Filename including .aspx extension, e.g. MyPage.aspx")]
    pub page_name: String,
    #[schemars(description = "Initial HTML body content for the WikiField")]
    pub html_content: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateWikiPageParams {
    #[schemars(description = "Display name of the list or library containing the wiki page")]
    pub list_title: String,
    #[schemars(description = "Integer item ID of the wiki page list item")]
    pub item_id: u64,
    #[schemars(description = "New HTML body content for the WikiField")]
    pub html_content: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateWebPartPageParams {
    #[schemars(description = "Server-relative URL of the target folder, e.g. /sites/mysite/SitePages")]
    pub folder_server_relative_url: String,
    #[schemars(description = "Filename including .aspx extension, e.g. MyWebPartPage.aspx")]
    pub page_name: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateDocumentSetParams {
    #[schemars(description = "Server-relative URL of the parent folder or library root, e.g. /sites/mysite/Documents")]
    pub parent_folder_url: String,
    #[schemars(description = "Name of the new document set folder")]
    pub set_name: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct GetDocumentSetContentsParams {
    #[schemars(description = "Server-relative URL of the document set folder")]
    pub folder_url: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ContentApprovalReportParams {
    #[schemars(description = "Display name of the library to report on")]
    pub lib_title: String,
    #[schemars(description = "Maximum number of pending/rejected items to return (default 50)")]
    pub max_items: Option<usize>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct HubSiteIdParam {
    #[schemars(description = "Hub site GUID (from sp_get_hub_sites)")]
    pub hub_site_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ApplySiteDesignParams {
    #[schemars(description = "Site design GUID (from sp_get_site_designs)")]
    pub design_id: String,
    #[schemars(description = "Absolute URL of the web to apply the design to")]
    pub web_url: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ApplyThemeParams {
    #[schemars(description = "Theme name, e.g. 'Office', 'Teal', 'Blue'")]
    pub theme_name: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct SetSiteLogoParams {
    #[schemars(description = "Server-relative URL of the logo image, e.g. '/sites/mysite/SiteAssets/logo.png'")]
    pub logo_url: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateModernSiteParams {
    #[schemars(description = "Display title for the new site")]
    pub title: String,
    #[schemars(description = "Full URL for the new site, e.g. https://contoso.sharepoint.com/sites/mysite")]
    pub url: String,
    #[schemars(description = "Site template: 'STS#3' (Team site), 'SITEPAGEPUBLISHING#0' (Communication site), 'GROUP#0' (Team site with M365 group)")]
    pub web_template: String,
    #[schemars(description = "Optional site description")]
    pub description: Option<String>,
    #[schemars(description = "Language code (default 1033 = English)")]
    pub lcid: Option<u32>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct DeletedSiteUrlParam {
    #[schemars(description = "Full URL of the deleted site as shown in sp_list_deleted_sites")]
    pub deleted_site_url: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct TenantAppIdParam {
    #[schemars(description = "App GUID from sp_list_tenant_apps or sp_get_tenant_app")]
    pub app_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct DeployTenantAppParams {
    #[schemars(description = "App GUID from sp_list_tenant_apps")]
    pub app_id: String,
    #[schemars(description = "When true, deploy tenant-wide without per-site install (default false)")]
    pub skip_feature_deployment: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ApplyThemeToSiteParams {
    #[schemars(description = "Theme package as a JSON string (palette + fonts). Obtain from sp_get_tenant_theme_options.")]
    pub theme_package_json: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct GetCdnOriginsParams {
    #[schemars(description = "CDN type: 0 = Public, 1 = Private")]
    pub cdn_type: u32,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct AddCdnOriginParams {
    #[schemars(description = "CDN type: 0 = Public, 1 = Private")]
    pub cdn_type: u32,
    #[schemars(description = "Server-relative path pattern for the origin, e.g. '*/masterpage'")]
    pub origin_url: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct GetExternalUsersParams {
    #[schemars(description = "Number of users per page (max 50, default 50)")]
    pub page_size: Option<u32>,
    #[schemars(description = "Zero-based page offset for pagination")]
    pub position: Option<u32>,
    #[schemars(description = "Optional partial email or display name filter")]
    pub filter: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct RemoveExternalUsersParams {
    #[schemars(description = "List of UniqueId values from sp_get_external_users to remove")]
    pub unique_ids: Vec<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct AddCustomActionParams {
    #[schemars(description = "Display title for the custom action")]
    pub title: String,
    #[schemars(description = "Location: 'ScriptLink', 'CommandUI.Ribbon', 'EditControlBlock', or 'ClientSideExtension.ApplicationCustomizer'")]
    pub location: String,
    #[schemars(description = "Optional description")]
    pub description: Option<String>,
    #[schemars(description = "Ordering sequence among actions at the same location (default 100)")]
    pub sequence: Option<u32>,
    #[schemars(description = "Server-relative URL of JS/CSS to inject (for ScriptLink)")]
    pub script_src: Option<String>,
    #[schemars(description = "Inline JavaScript to execute (alternative to script_src)")]
    pub script_block: Option<String>,
    #[schemars(description = "XML for ribbon/ECB customisations (CommandUIExtension)")]
    pub command_ui_extension: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CustomActionIdParam {
    #[schemars(description = "GUID of the custom action (from sp_get_web_custom_actions or sp_get_site_custom_actions)")]
    pub action_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct WorkflowAssociationsParams {
    #[schemars(description = "Display name of the list or library to query workflow associations for")]
    pub list_title: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct WorkflowInstancesParams {
    #[schemars(description = "Display name of the list containing the item")]
    pub list_title: String,
    #[schemars(description = "Integer item ID to retrieve workflow instances for")]
    pub item_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct TerminateWorkflowParams {
    #[schemars(description = "GUID of the workflow instance to terminate (from sp_get_list_item_workflow_instances)")]
    pub instance_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct StartWorkflowParams {
    #[schemars(description = "Workflow association GUID from sp_get_list_workflow_associations")]
    pub association_id: String,
    #[schemars(description = "GUID of the list (from the workflow association response)")]
    pub list_id: String,
    #[schemars(description = "Integer item ID to start the workflow on")]
    pub item_id: u64,
    #[schemars(description = "Optional workflow initiation parameters as a JSON object")]
    pub params: Option<Value>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct SetAuditSettingsParams {
    #[schemars(description = "Audit event bitmask (sum of flags: 1=CheckOut, 2=CheckIn, 4=View, 8=Delete, 16=Update, 256=SecurityChange, 14575=All)")]
    pub audit_mask: u32,
    #[schemars(description = "Log trimming retention in days (0 = never trim)")]
    pub trimming_days: Option<u32>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct RecordManagementParams {
    #[schemars(description = "Display name of the list containing the item")]
    pub list_title: String,
    #[schemars(description = "Integer item ID to declare/undeclare as a record")]
    pub item_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct TriggerFlowParams {
    #[schemars(description = "Full HTTPS webhook URL from the Power Automate flow's 'When an HTTP request is received' trigger. Contains an embedded SAS token.")]
    pub trigger_url: String,
    #[schemars(description = "Optional JSON payload to send as the request body. Omit or set to null for flows that accept an empty body.")]
    pub payload: Option<Value>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct QuerySuggestionsParams {
    #[schemars(description = "Partial query string to get completions for")]
    pub query: String,
    #[schemars(description = "Maximum number of suggestions to return (default 10)")]
    pub count: Option<u32>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct TermGroupIdParam {
    #[schemars(description = "Term group GUID (from sp_get_term_store_groups)")]
    pub group_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct TermSetIdParam {
    #[schemars(description = "Term set GUID (from sp_get_term_sets)")]
    pub set_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateTermParams {
    #[schemars(description = "Term set GUID (from sp_get_term_sets)")]
    pub set_id: String,
    #[schemars(description = "Display label for the new term")]
    pub label: String,
    #[schemars(description = "BCP-47 language tag for the label, e.g. 'en-US'")]
    pub language_tag: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct DeleteTermParams {
    #[schemars(description = "Term set GUID")]
    pub set_id: String,
    #[schemars(description = "Term GUID to delete (from sp_get_terms)")]
    pub term_id: String,
}

// M22 — Deep Taxonomy params

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct SearchTermsParams {
    #[schemars(description = "Label text to search for (partial match supported on most SP versions)")]
    pub label: String,
    #[schemars(description = "Restrict search to a specific term set GUID (optional)")]
    pub set_id: Option<String>,
    #[schemars(description = "BCP-47 language tag filter, e.g. 'en-US' (optional)")]
    pub language_tag: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateTermGroupParams {
    #[schemars(description = "Display name for the new term group")]
    pub name: String,
    #[schemars(description = "Optional description of the group")]
    pub description: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateTermGroupParams {
    #[schemars(description = "GUID of the term group to update")]
    pub group_id: String,
    #[schemars(description = "New display name (omit to leave unchanged)")]
    pub name: Option<String>,
    #[schemars(description = "New description (omit to leave unchanged)")]
    pub description: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateTermSetParams {
    #[schemars(description = "GUID of the parent term group")]
    pub group_id: String,
    #[schemars(description = "Display name for the new term set")]
    pub name: String,
    #[schemars(description = "BCP-47 language tag for the set name, e.g. 'en-US'")]
    pub language_tag: Option<String>,
    #[schemars(description = "Optional description")]
    pub description: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateTermSetParams {
    #[schemars(description = "GUID of the term set to update")]
    pub set_id: String,
    #[schemars(description = "New description (omit to leave unchanged)")]
    pub description: Option<String>,
    #[schemars(description = "Whether the set is open (users can add terms) — omit to leave unchanged")]
    pub is_open: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct GetTermParams {
    #[schemars(description = "Term set GUID")]
    pub set_id: String,
    #[schemars(description = "Term GUID to retrieve")]
    pub term_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateTermParams {
    #[schemars(description = "Term set GUID")]
    pub set_id: String,
    #[schemars(description = "Term GUID to update")]
    pub term_id: String,
    #[schemars(description = "Full replacement label array, e.g. [{\"languageTag\":\"en-US\",\"name\":\"NewName\",\"isDefault\":true}]. Omit to leave labels unchanged.")]
    pub labels: Option<Value>,
    #[schemars(description = "Full replacement descriptions array, e.g. [{\"languageTag\":\"en-US\",\"description\":\"...\"}]. Omit to leave unchanged.")]
    pub descriptions: Option<Value>,
    #[schemars(description = "Set true to deprecate the term (hidden from new assignments); false to re-enable")]
    pub is_deprecated: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateChildTermParams {
    #[schemars(description = "Term set GUID")]
    pub set_id: String,
    #[schemars(description = "GUID of the parent term")]
    pub parent_term_id: String,
    #[schemars(description = "Display label for the new child term")]
    pub label: String,
    #[schemars(description = "BCP-47 language tag, e.g. 'en-US'")]
    pub language_tag: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct GetTermChildrenParams {
    #[schemars(description = "Term set GUID")]
    pub set_id: String,
    #[schemars(description = "Parent term GUID")]
    pub term_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateTaxonomyFieldParams {
    #[schemars(description = "Exact title of the list or library to add the column to")]
    pub list_title: String,
    #[schemars(description = "Display name for the new managed metadata column")]
    pub field_title: String,
    #[schemars(description = "GUID of the term set to bind this column to")]
    pub set_id: String,
    #[schemars(description = "Allow multiple term selections (TaxonomyFieldTypeMulti) — defaults to false")]
    pub allow_multiple: Option<bool>,
    #[schemars(description = "Whether the field is required — defaults to false")]
    pub required: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UserAccountParam {
    #[schemars(description = "User account name (claims login), e.g. 'i:0#.w|domain\\\\user'")]
    pub account_name: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct DocumentCardParams {
    #[schemars(description = "Title of the list or library containing the item")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub item_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateRoleDefinitionParams {
    #[schemars(description = "Display name for the new role definition")]
    pub name: String,
    #[schemars(description = "Description of what this role allows")]
    pub description: String,
    #[schemars(description = "64-bit permissions mask. High 32 bits shifted left; use 0 for no permissions. Common: 138612833 = Read, 1011028719 = Contribute.")]
    pub permissions_mask: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UpdateRoleDefinitionParams {
    #[schemars(description = "Integer ID of the role definition to update (from sp_get_role_definitions)")]
    pub id: u64,
    #[schemars(description = "New display name (optional)")]
    pub name: Option<String>,
    #[schemars(description = "New description (optional)")]
    pub description: Option<String>,
    #[schemars(description = "New 64-bit permissions mask (optional)")]
    pub permissions_mask: Option<u64>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct RoleDefinitionIdParam {
    #[schemars(description = "Integer ID of the role definition")]
    pub id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UserEffectivePermissionsParams {
    #[schemars(description = "User login name, e.g. 'DOMAIN\\\\username' or 'i:0#.w|domain\\\\user'")]
    pub login_name: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ItemPermissionsParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub item_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ItemBreakInheritanceParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub item_id: u64,
    #[schemars(description = "Copy existing role assignments to the new unique scope (default true)")]
    pub copy_assignments: Option<bool>,
    #[schemars(description = "Clear subscope role assignments (default false)")]
    pub clear_subscopes: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ItemRoleAssignmentParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub item_id: u64,
    #[schemars(description = "Principal ID (user or group integer ID)")]
    pub principal_id: u64,
    #[schemars(description = "Role definition ID (from sp_get_role_definitions)")]
    pub role_def_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct GetSharingInfoParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub item_id: u64,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateSharingLinkParams {
    #[schemars(description = "Title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID")]
    pub item_id: u64,
    #[schemars(description = "Link kind: 1=view, 2=edit, 5=anonymous view, 6=anonymous edit, 11=org view, 12=org edit")]
    pub link_kind: u32,
    #[schemars(description = "Optional expiration datetime in ISO 8601 format, e.g. '2026-12-31T23:59:59Z'")]
    pub expiration: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ShareObjectParams {
    #[schemars(description = "Absolute URL of the file, folder, or item to share")]
    pub url: String,
    #[schemars(description = "Login name(s) of the users/groups to share with (comma-separated)")]
    pub login_names: String,
    #[schemars(description = "Role value string, e.g. 'role:1073741826' for read or 'role:1073741827' for contribute")]
    pub role_value: String,
    #[schemars(description = "Send an email notification to the recipients (default false)")]
    pub send_email: Option<bool>,
    #[schemars(description = "Optional email body text")]
    pub email_body: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct UnshareObjectParams {
    #[schemars(description = "Absolute URL of the object to stop sharing")]
    pub url: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct SearchPrincipalsParams {
    #[schemars(description = "Name, email, or partial login to search for")]
    pub query: String,
    #[schemars(description = "Maximum number of suggestions to return (default 50)")]
    pub max_suggestions: Option<u32>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ChangeQueryParams {
    #[schemars(description = "Title of the list to query. Omit to query web-level changes.")]
    pub list_title: Option<String>,
    #[schemars(description = "Resume from this change token (the StringValue from a prior change object). Omit for all recorded changes.")]
    pub change_token: Option<String>,
    #[schemars(description = "Include added items/files/folders (default true)")]
    pub add: Option<bool>,
    #[schemars(description = "Include updated items/files/folders (default true)")]
    pub update: Option<bool>,
    #[schemars(description = "Include deleted items/files/folders (default true)")]
    pub delete_object: Option<bool>,
    #[schemars(description = "Include renames (default true)")]
    pub rename: Option<bool>,
    #[schemars(description = "Include moves (default true)")]
    pub move_: Option<bool>,
    #[schemars(description = "Include restores from recycle bin (default true)")]
    pub restore: Option<bool>,
    #[schemars(description = "Track item changes (default true)")]
    pub item: Option<bool>,
    #[schemars(description = "Track file changes (default true)")]
    pub file: Option<bool>,
    #[schemars(description = "Track folder changes (default true)")]
    pub folder: Option<bool>,
    #[schemars(description = "Track list-level changes (default false)")]
    pub list: Option<bool>,
    #[schemars(description = "Track web-level changes (default false)")]
    pub web: Option<bool>,
    #[schemars(description = "Recurse into all sub-folders (default false)")]
    pub recursive_all: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct CreateAlertParams {
    #[schemars(description = "Alert display title")]
    pub title: String,
    #[schemars(description = "GUID of the list to alert on (from sp_get_list Id field)")]
    pub list_id: String,
    #[schemars(description = "Event type: 1=All changes, 2=Item added, 3=Item changed, 4=Item deleted")]
    pub event_type: u32,
    #[schemars(description = "Delivery frequency: 0=Immediately, 1=Daily, 2=Weekly")]
    pub frequency: u32,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct AlertIdParam {
    #[schemars(description = "Alert GUID (from sp_get_alerts)")]
    pub alert_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct AddEventReceiverParams {
    #[schemars(description = "Optional list title. Omit to register on the web.")]
    pub list_title: Option<String>,
    #[schemars(description = "Display name for the event receiver")]
    pub name: String,
    #[schemars(description = "HTTPS URL that SharePoint will call when the event fires")]
    pub receiver_url: String,
    #[schemars(description = "Event type integer. Common values: 10001=ItemAdding, 10002=ItemUpdating, 10003=ItemDeleting, 10201=ItemAdded, 10202=ItemUpdated, 10203=ItemDeleted")]
    pub event_type: u32,
    #[schemars(description = "Execution order for this receiver among multiple receivers (default 10000)")]
    pub sequence_number: Option<u32>,
    #[schemars(description = "1=Synchronous (fires before event completes), 2=Asynchronous (fires after). Default 2.")]
    pub synchronization: Option<u8>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct DeleteEventReceiverParams {
    #[schemars(description = "Optional list title. Omit to delete from the web.")]
    pub list_title: Option<String>,
    #[schemars(description = "Event receiver GUID (from sp_get_web_event_receivers or sp_get_list_event_receivers)")]
    pub receiver_id: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct SearchCardsParams {
    #[schemars(description = "Full-text search query")]
    pub query: String,
    #[schemars(description = "Maximum number of result cards to return (default 10)")]
    pub max: Option<usize>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct FileCardParams {
    #[schemars(description = "Server-relative URL of the file, e.g. /sites/mysite/Docs/file.docx")]
    pub url: String,
    #[schemars(description = "Include up to this many recent versions in the card (default 0 = skip versions)")]
    pub max_versions: Option<usize>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct FolderCardParams {
    #[schemars(description = "Server-relative URL of the folder or document library, e.g. /sites/mysite/Shared Documents")]
    pub url: String,
    #[schemars(description = "Number of days without modification before a file is considered stale (default 90)")]
    pub stale_days: Option<u64>,
    #[schemars(description = "Maximum number of most-recently-modified files to include in the summary (default 5)")]
    pub max_recent: Option<usize>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ExtractTextParams {
    #[schemars(description = "Server-relative URL of the file to read, e.g. /sites/mysite/notes.txt")]
    pub url: String,
    #[schemars(description = "Maximum characters to return (default 0 = no limit). Use to stay within context window budgets.")]
    pub max_chars: Option<usize>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct TextChunkParams {
    #[schemars(description = "Server-relative URL of the plain-text file to chunk")]
    pub url: String,
    #[schemars(description = "Characters per chunk (default 4000). Tune to fit your context window.")]
    pub chunk_size: Option<usize>,
    #[schemars(description = "Zero-based chunk index to retrieve (default 0). Increment to read subsequent pages.")]
    pub chunk_index: Option<usize>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ResolveTargetParams {
    #[schemars(description = "Free-text search query, e.g. 'Q4 planning doc' or 'Tasks list'")]
    pub query: String,
    #[schemars(description = "Maximum number of candidates to return per resource category (default 5)")]
    pub max_per_type: Option<usize>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ResolveQueryParams {
    #[schemars(description = "Free-text search query")]
    pub query: String,
    #[schemars(description = "Maximum number of candidates to return (default 5)")]
    pub max: Option<usize>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct InspectHandleParams {
    #[schemars(description = "Opaque spx: handle returned by a resolver tool")]
    pub handle: String,
}

// M20 — Planning / Explanation params

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct DescribeListParams {
    #[schemars(description = "Exact title of the SharePoint list or library")]
    pub list_title: String,
    #[schemars(description = "Include read-only system fields in the output (default false)")]
    pub include_read_only: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ValidateItemFieldsParams {
    #[schemars(description = "Exact title of the list to validate against")]
    pub list_title: String,
    #[schemars(description = "JSON object of field internal-names to proposed values, e.g. {\"Title\":\"My task\",\"Status\":\"Open\"}")]
    pub fields: Value,
    #[schemars(description = "Set true to also flag missing required fields (use before sp_create_item)")]
    pub is_create: Option<bool>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct PreviewItemUpdateParams {
    #[schemars(description = "Exact title of the list")]
    pub list_title: String,
    #[schemars(description = "Integer item ID to preview the update for")]
    pub item_id: u64,
    #[schemars(description = "JSON object of field internal-names to new values")]
    pub proposed_fields: Value,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct PermissionSummaryParams {
    #[schemars(description = "Exact title of the list/library to inspect. Omit to inspect web-level permissions.")]
    pub list_title: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ExplainAccessParams {
    #[schemars(description = "Login name of the user, e.g. \"i:0#.w|domain\\\\user\"")]
    pub login_name: String,
    #[schemars(description = "Exact title of the list/library. Omit to check web-level access.")]
    pub list_title: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct ChangesDigestParams {
    #[schemars(description = "Exact title of the list to inspect")]
    pub list_title: String,
    #[schemars(description = "Opaque change token from a previous digest's last_token field (omit for all changes)")]
    pub since_token: Option<String>,
    #[schemars(description = "Maximum number of recent change entries to include in the response (default 20)")]
    pub max: Option<usize>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
pub struct StaleContentReportParams {
    #[schemars(description = "Server-relative URL of the folder or library root, e.g. /sites/mysite/Shared Documents")]
    pub folder_url: String,
    #[schemars(description = "Days without modification before a file is considered stale (default 90)")]
    pub stale_days: Option<u64>,
    #[schemars(description = "Maximum number of stale files to return, oldest first (default 50)")]
    pub max_results: Option<usize>,
}

// ── MCP Tools ─────────────────────────────────────────────────────────────────

#[tool_router(router = tool_router)]
impl SharePointServer {
    // ── Sites / Webs ──────────────────────────────────────────────────────────

    #[tool(description = "Get information about the configured SharePoint web (site). Returns title, URL, description, server-relative URL, and other metadata.")]
    async fn sp_get_web(&self, Parameters(p): Parameters<SiteUrlParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_web(p.site_url.as_deref()).await);
        ok(v)
    }

    #[tool(description = "List all sub-webs (sub-sites) of the current SharePoint web.")]
    async fn sp_get_webs(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_webs().await);
        ok_vec(v)
    }

    #[tool(description = "Create a new sub-web (sub-site) under the current web.")]
    async fn sp_create_web(&self, Parameters(p): Parameters<CreateWebParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .create_web(
                    &p.title,
                    &p.url,
                    p.description.as_deref().unwrap_or(""),
                    p.template.as_deref().unwrap_or("STS#0"),
                )
                .await
        );
        ok(v)
    }

    #[tool(description = "Update properties of the current SharePoint web, such as title or description.")]
    async fn sp_update_web(&self, Parameters(p): Parameters<UpdateWebParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.update_web(p.title.as_deref(), p.description.as_deref()).await);
        ok(v)
    }

    #[tool(description = "Delete the current SharePoint web. WARNING: This is permanent and deletes all content within the web.")]
    async fn sp_delete_web(&self) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_web().await);
        ok(v)
    }

    #[tool(description = "Get site collection properties including URL, title, owner, storage quota, and audit settings.")]
    async fn sp_get_site_properties(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_site_properties().await);
        ok(v)
    }

    #[tool(description = "Get regional settings for the web including locale, time zone, and calendar type.")]
    async fn sp_get_regional_settings(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_regional_settings().await);
        ok(v)
    }

    #[tool(description = "Get the navigation structure (top bar and quick launch links) of the web.")]
    async fn sp_get_navigation(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_navigation().await);
        ok(v)
    }

    // ── Lists ─────────────────────────────────────────────────────────────────

    #[tool(description = "Get all lists and document libraries in the SharePoint web.")]
    async fn sp_get_lists(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_lists().await);
        ok_vec_guided(v,
            "- To query items in a list: call `sp_get_items` with the list `Title`\n\
             - To inspect columns: call `sp_get_list_fields` with the list `Title`\n\
             - To get a specific list by GUID: call `sp_get_list_by_id`",
            "Present the user with: each list's title, base template type, and item count. \
             Offer to explore items or columns for any specific list."
        )
    }

    #[tool(description = "Get detailed information about a specific list or document library by its title.")]
    async fn sp_get_list(&self, Parameters(p): Parameters<ListTitleParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_list(&p.list_title).await);
        ok(v)
    }

    #[tool(description = "Get detailed information about a specific list or document library by its GUID. Use when you have a list ID from another tool response rather than the title.")]
    async fn sp_get_list_by_id(&self, Parameters(p): Parameters<ListIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_list_by_id(&p.list_id).await);
        ok(v)
    }

    #[tool(description = "Create a new list or document library. Common template IDs: 100=Generic List, 101=Document Library, 106=Events, 107=Tasks, 109=Picture Library. Idempotency: NOT safe to retry — will error if a list with this title already exists. Use sp_get_list to check before creating.")]
    async fn sp_create_list(&self, Parameters(p): Parameters<CreateListParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .create_list(
                    &p.title,
                    p.description.as_deref().unwrap_or(""),
                    p.template.unwrap_or(100),
                )
                .await
        );
        ok(v)
    }

    #[tool(description = "Update properties of an existing list, such as title, description, or content type settings.")]
    async fn sp_update_list(&self, Parameters(p): Parameters<UpdateListParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.update_list(&p.list_title, &p.updates).await);
        ok(v)
    }

    #[tool(description = "Permanently delete a list and all its items. This cannot be undone. Idempotency: Safe to retry — a second call returns 404 which can be treated as success.")]
    async fn sp_delete_list(&self, Parameters(p): Parameters<ListTitleParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_list(&p.list_title).await);
        ok(v)
    }

    // ── Fields ────────────────────────────────────────────────────────────────

    #[tool(description = "Get all fields (columns) defined on a SharePoint list, including their type, internal name, and display name.")]
    async fn sp_get_list_fields(&self, Parameters(p): Parameters<ListTitleParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_list_fields(&p.list_title).await);
        ok_vec(v)
    }

    #[tool(description = "Get details of a specific field on a list by its display or internal name.")]
    async fn sp_get_list_field(&self, Parameters(p): Parameters<FieldNameParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_list_field(&p.list_title, &p.field_name).await);
        ok(v)
    }

    #[tool(description = "Add a new field (column) to a list. Provide the full SP.Field JSON definition including __metadata.type and FieldTypeKind. FieldTypeKind values: 2=Text, 3=Note, 4=DateTime, 6=Choice, 7=Lookup, 9=Boolean, 10=Number, 15=URL.")]
    async fn sp_add_list_field(&self, Parameters(p): Parameters<AddFieldParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.add_list_field(&p.list_title, &p.field_def).await);
        ok(v)
    }

    #[tool(description = "Update properties of an existing list field, such as display name, description, or required status.")]
    async fn sp_update_list_field(&self, Parameters(p): Parameters<UpdateFieldParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .update_list_field(&p.list_title, &p.field_name, &p.updates)
                .await
        );
        ok(v)
    }

    #[tool(description = "Delete a field (column) from a list by its display or internal name.")]
    async fn sp_delete_list_field(&self, Parameters(p): Parameters<FieldNameParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_list_field(&p.list_title, &p.field_name).await);
        ok(v)
    }

    // ── Items ─────────────────────────────────────────────────────────────────

    #[tool(description = "Query items from a SharePoint list with optional OData filtering, field selection, ordering, and pagination. Returns an array of item objects.")]
    async fn sp_get_items(&self, Parameters(p): Parameters<GetItemsParams>) -> CallToolResult {
        let q = ItemQuery {
            filter: p.filter.as_deref(),
            select: p.select.as_deref(),
            expand: p.expand.as_deref(),
            orderby: p.orderby.as_deref(),
            top: p.top.or(Some(100)),
            skip: p.skip,
            skiptoken: p.skiptoken.as_deref(),
        };
        let v = try_sp!(self.client.get_items(&p.list_title, q).await);
        ok_vec_guided(v,
            "- To get attachments for an item: call `sp_get_item_attachments` with the list title and item `ID`\n\
             - To view a single item in full detail: call `sp_get_item` with the list title and item `ID`\n\
             - For more results: increase `top` or use `skip` to paginate",
            "Present the user with: item count, the key field values for each item (title, status, dates), \
             and each item's ID. Offer to retrieve attachments or full details for any specific item."
        )
    }

    #[tool(description = "Get a single list item by its integer ID.")]
    async fn sp_get_item(&self, Parameters(p): Parameters<ItemByIdParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_item(&p.list_title, p.id).await);
        ok(v)
    }

    #[tool(description = "Create a new item in a SharePoint list. Provide field values as a JSON object. The __metadata.type is auto-detected from the list if not provided. Idempotency: NOT safe to retry — each call creates a new item. Check for an existing item with sp_get_items before retrying a failed create.")]
    async fn sp_create_item(&self, Parameters(p): Parameters<CreateItemParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.create_item(&p.list_title, &p.fields).await);
        ok(v)
    }

    #[tool(description = "Update an existing list item by ID. Only the fields provided in the JSON object are updated; other fields remain unchanged. Idempotency: Conditionally safe to retry — sending the same fields twice produces the same result, but a 412 response means a concurrent modification; use sp_update_item_safe with an ETag if concurrent writes are possible.")]
    async fn sp_update_item(&self, Parameters(p): Parameters<UpdateItemParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.update_item(&p.list_title, p.id, &p.fields).await);
        ok(v)
    }

    #[tool(description = "Delete a list item permanently by its integer ID. Idempotency: Safe to retry — a second call returns 404 which can be treated as success (item is gone either way).")]
    async fn sp_delete_item(&self, Parameters(p): Parameters<ItemByIdParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_item(&p.list_title, p.id).await);
        ok(v)
    }

    #[tool(description = "Get all attachment files for a specific list item.")]
    async fn sp_get_item_attachments(&self, Parameters(p): Parameters<ItemByIdParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_item_attachments(&p.list_title, p.id).await);
        ok_vec_guided(v,
            "- To read an attachment's content: call `sp_get_file_content` with the `ServerRelativeUrl` value",
            "Present the user with: each attachment's file name and its full server-relative URL. \
             Offer to read the content of any specific attachment."
        )
    }

    #[tool(description = "Add a file attachment to a list item. Provide file content as base64-encoded string.")]
    async fn sp_add_item_attachment(&self, Parameters(p): Parameters<ItemAttachmentUploadParams>) -> CallToolResult {
        guard_write!(self);
        let data = match general_purpose::STANDARD.decode(&p.content_base64) {
            Ok(d) => bytes::Bytes::from(d),
            Err(e) => return sp_err(format!("Invalid base64 content: {}", e)),
        };
        let v = try_sp!(
            self.client
                .add_item_attachment(&p.list_title, p.item_id, &p.file_name, data)
                .await
        );
        ok(v)
    }

    #[tool(description = "Delete an attachment from a list item by file name.")]
    async fn sp_delete_item_attachment(&self, Parameters(p): Parameters<ItemAttachmentDeleteParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .delete_item_attachment(&p.list_title, p.item_id, &p.file_name)
                .await
        );
        ok(v)
    }

    // ── Folders ───────────────────────────────────────────────────────────────

    #[tool(description = "Get metadata about a folder by its server-relative URL. Includes item count, creation time, and last modified time.")]
    async fn sp_get_folder(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_folder(&p.url).await);
        ok(v)
    }

    #[tool(description = "List all files directly inside a folder specified by server-relative URL.")]
    async fn sp_get_folder_files(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_folder_files(&p.url).await);
        ok_vec_guided(v,
            "- To read a file's content: call `sp_get_file_content` with the `ServerRelativeUrl` value\n\
             - To get full file metadata: call `sp_get_file` with the `ServerRelativeUrl` value\n\
             - To see version history: call `sp_get_file_versions` with the `ServerRelativeUrl` value",
            "Present the user with: each file's name, size, last modified date, and full server-relative URL. \
             Offer to read the content of any specific file."
        )
    }

    #[tool(description = "List all sub-folders directly inside a folder specified by server-relative URL.")]
    async fn sp_get_folder_subfolders(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_folder_subfolders(&p.url).await);
        ok_vec_guided(v,
            "- To list files inside a subfolder: call `sp_get_folder_files` with the `ServerRelativeUrl` value\n\
             - To explore nested subfolders: call `sp_get_folder_subfolders` with the `ServerRelativeUrl` value",
            "Present the user with: each subfolder's name and its full server-relative URL. \
             Offer to explore any specific subfolder."
        )
    }

    #[tool(description = "Create a new folder at the specified server-relative URL. Intermediate folders are not created automatically.")]
    async fn sp_create_folder(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.create_folder(&p.url).await);
        ok(v)
    }

    #[tool(description = "Delete a folder and all its contents permanently by server-relative URL.")]
    async fn sp_delete_folder(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_folder(&p.url).await);
        ok(v)
    }

    // ── Files ─────────────────────────────────────────────────────────────────

    #[tool(description = "Get metadata for a file by its server-relative URL. Returns name, size, ETag, check-out status, and timestamps.")]
    async fn sp_get_file(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_file(&p.url).await);
        ok(v)
    }

    #[tool(description = "Download the content of a file as base64-encoded binary content. Use for reading documents, images, or any file type.")]
    async fn sp_get_file_content(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        let b64 = try_sp!(self.client.get_file_content(&p.url).await);
        ok(json!({ "content_base64": b64, "url": p.url }))
    }

    #[tool(description = "Download a file by its absolute URL (e.g. the Path field from sp_search results). Returns base64-encoded content. Use this when you have a full URL rather than a server-relative path.")]
    async fn sp_download_file_by_url(&self, Parameters(p): Parameters<AbsoluteUrlParam>) -> CallToolResult {
        let b64 = try_sp!(self.client.get_file_content_by_absolute_url(&p.url).await);
        ok(json!({ "content_base64": b64, "url": p.url }))
    }

    #[tool(description = "Upload a file to a SharePoint folder. Provide content as a base64-encoded string. Returns file metadata on success.")]
    async fn sp_upload_file(&self, Parameters(p): Parameters<UploadFileParams>) -> CallToolResult {
        guard_write!(self);
        let data = match general_purpose::STANDARD.decode(&p.content_base64) {
            Ok(d) => bytes::Bytes::from(d),
            Err(e) => return sp_err(format!("Invalid base64 content: {}", e)),
        };
        let v = try_sp!(
            self.client
                .upload_file(&p.folder_url, &p.file_name, data, p.overwrite.unwrap_or(true))
                .await
        );
        ok(v)
    }

    #[tool(description = "Delete a file permanently by its server-relative URL.")]
    async fn sp_delete_file(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_file(&p.url).await);
        ok(v)
    }

    #[tool(description = "Move or rename a file by providing source and destination server-relative URLs.")]
    async fn sp_move_file(&self, Parameters(p): Parameters<MoveFileParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .move_file(&p.source_url, &p.dest_url, p.overwrite.unwrap_or(false))
                .await
        );
        ok(v)
    }

    #[tool(description = "Copy a file to a new location. Both source and destination are server-relative URLs.")]
    async fn sp_copy_file(&self, Parameters(p): Parameters<MoveFileParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .copy_file(&p.source_url, &p.dest_url, p.overwrite.unwrap_or(false))
                .await
        );
        ok(v)
    }

    #[tool(description = "Check out a file for exclusive editing. The file will be locked to the current user.")]
    async fn sp_check_out_file(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.check_out_file(&p.url).await);
        ok(v)
    }

    #[tool(description = "Check in a file to publish changes. Specify check-in type: 0=Minor version, 1=Major version (default), 2=Overwrite current version.")]
    async fn sp_check_in_file(&self, Parameters(p): Parameters<CheckInParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .check_in_file(
                    &p.url,
                    p.comment.as_deref().unwrap_or(""),
                    p.checkin_type.unwrap_or(1),
                )
                .await
        );
        ok(v)
    }

    #[tool(description = "Undo a file check-out, discarding any changes made during the checkout.")]
    async fn sp_undo_checkout(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.undo_checkout(&p.url).await);
        ok(v)
    }

    #[tool(description = "Get the version history of a file, including version labels, comments, and modification dates.")]
    async fn sp_get_file_versions(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_file_versions(&p.url).await);
        ok_vec_guided(v,
            "- To restore a version: call `sp_restore_file_version` with the file URL and the version `ID`\n\
             - To delete a specific version: call `sp_delete_file_version` with the file URL and version `ID`",
            "Present the user with: each version's label, creation date, size, and author. \
             Offer to restore any specific version."
        )
    }

    #[tool(description = "Restore a file to a specific previous version by version ID (integer from sp_get_file_versions).")]
    async fn sp_restore_file_version(&self, Parameters(p): Parameters<FileVersionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.restore_file_version(&p.url, p.version_id).await);
        ok(v)
    }

    #[tool(description = "Delete a specific file version by version ID.")]
    async fn sp_delete_file_version(&self, Parameters(p): Parameters<FileVersionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_file_version(&p.url, p.version_id).await);
        ok(v)
    }

    #[tool(description = "Delete ALL non-current versions of a file, keeping only the latest. Irreversible — deleted versions cannot be restored. Useful for reclaiming storage after many revisions. Compatible with SP 2013+.")]
    async fn sp_delete_all_file_versions(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_all_file_versions(&p.url).await);
        ok(v)
    }

    // ── Users ─────────────────────────────────────────────────────────────────

    #[tool(description = "Get information about the currently authenticated user, including login name, email, and display name.")]
    async fn sp_get_current_user(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_current_user().await);
        ok(v)
    }

    #[tool(description = "Get all users who have been given access to the site collection.")]
    async fn sp_get_site_users(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_site_users().await);
        ok_vec(v)
    }

    #[tool(description = "Get user details by their integer ID.")]
    async fn sp_get_user_by_id(&self, Parameters(p): Parameters<UserIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_user_by_id(p.id).await);
        ok(v)
    }

    #[tool(description = "Get user details by their login name, e.g. 'DOMAIN\\\\username' or 'i:0#.w|domain\\\\user'.")]
    async fn sp_get_user_by_login(&self, Parameters(p): Parameters<UserLoginParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_user_by_login(&p.login_name).await);
        ok(v)
    }

    #[tool(description = "Ensure a user exists in the site user collection by login name. Returns the user object, adding them to the site if needed.")]
    async fn sp_ensure_user(&self, Parameters(p): Parameters<UserLoginParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.ensure_user(&p.login_name).await);
        ok(v)
    }

    // ── Groups ────────────────────────────────────────────────────────────────

    #[tool(description = "Get all SharePoint groups on the site.")]
    async fn sp_get_site_groups(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_site_groups().await);
        ok_vec(v)
    }

    #[tool(description = "Get a SharePoint group by its integer ID.")]
    async fn sp_get_group_by_id(&self, Parameters(p): Parameters<GroupIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_group_by_id(p.id).await);
        ok(v)
    }

    #[tool(description = "Get a SharePoint group by its display name.")]
    async fn sp_get_group_by_name(&self, Parameters(p): Parameters<GroupNameParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_group_by_name(&p.name).await);
        ok(v)
    }

    #[tool(description = "Get all members of a SharePoint group by group ID.")]
    async fn sp_get_group_members(&self, Parameters(p): Parameters<GroupIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_group_members(p.id).await);
        ok_vec(v)
    }

    #[tool(description = "Add a user to a SharePoint group by group ID and user login name.")]
    async fn sp_add_user_to_group(&self, Parameters(p): Parameters<GroupMemberParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.add_user_to_group(p.group_id, &p.login_name).await);
        ok(v)
    }

    #[tool(description = "Remove a user from a SharePoint group by group ID and user login name.")]
    async fn sp_remove_user_from_group(&self, Parameters(p): Parameters<GroupMemberParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.remove_user_from_group(p.group_id, &p.login_name).await);
        ok(v)
    }

    #[tool(description = "Create a new SharePoint group.")]
    async fn sp_create_group(&self, Parameters(p): Parameters<CreateGroupParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .create_group(&p.title, p.description.as_deref().unwrap_or(""))
                .await
        );
        ok(v)
    }

    #[tool(description = "Delete a SharePoint group by its integer ID.")]
    async fn sp_delete_group(&self, Parameters(p): Parameters<GroupIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_group(p.id).await);
        ok(v)
    }

    // ── Search ────────────────────────────────────────────────────────────────

    #[tool(description = "Search SharePoint content using KQL (Keyword Query Language). Returns matched items with their managed properties. Supports filtering by content type, site, date ranges, and more.")]
    async fn sp_search(&self, Parameters(p): Parameters<SearchParams>) -> CallToolResult {
        let q = SearchQuery {
            querytext: &p.query,
            source_id: None,
            select_properties: p.select_properties.as_deref(),
            start_row: p.start_row,
            row_limit: p.row_limit.or(Some(10)),
            sort_list: p.sort_list.as_deref(),
            refiners: p.refiners.as_deref(),
            refinement_filters: p.refinement_filters.as_deref(),
        };
        let rows_obj = try_sp!(self.client.search(q).await);
        let items = normalize_search_rows(rows_obj);
        ok_vec_guided(items,
            "- To read a file found in results: call `sp_download_file_by_url` with the `Path` value\n\
             - To get server-relative file metadata: call `sp_get_file` using the path from `OriginalPath`\n\
             - For more results: increase `row_limit` or use `start_row` to paginate",
            "Present the user with: (1) total result count and what was searched for, \
             (2) for each result: title, content type, last modified date, and full path URL, \
             (3) an offer to read the content of any specific file."
        )
    }

    #[tool(description = "Search the SharePoint index using a POST request — identical parameters to sp_search but avoids URL length limits for complex queries with many select properties or refinement filters. Results are returned as flat key-value objects (normalized from SharePoint's verbose Cells format).")]
    async fn sp_search_post(&self, Parameters(p): Parameters<SearchParams>) -> CallToolResult {
        let q = SearchQuery {
            querytext: &p.query,
            source_id: None,
            select_properties: p.select_properties.as_deref(),
            start_row: p.start_row,
            row_limit: p.row_limit.or(Some(10)),
            sort_list: p.sort_list.as_deref(),
            refiners: p.refiners.as_deref(),
            refinement_filters: p.refinement_filters.as_deref(),
        };
        let rows_obj = try_sp!(self.client.search_post(q).await);
        let items = normalize_search_rows(rows_obj);
        ok_vec_guided(items,
            "- To read a file: call `sp_download_file_by_url` with the `Path` field\n\
             - For pagination: increment `start_row` by `row_limit`",
            "Present each result with its title, content type, last modified date, and full path URL."
        )
    }

    #[tool(description = "Search for people in the SharePoint user profile store. Returns display name, job title, department, email, and phone.")]
    async fn sp_search_people(&self, Parameters(p): Parameters<PeopleSearchParams>) -> CallToolResult {
        let rows_obj = try_sp!(self.client.search_people(&p.query, p.row_limit.or(Some(10))).await);
        let items = normalize_search_rows(rows_obj);
        ok_vec_guided(items,
            "- To get full user details or group membership: call `sp_get_user_by_login` with the `AccountName` value",
            "Present the user with: each person's display name, job title, department, and email address."
        )
    }

    #[tool(description = "Get search query suggestions for autocomplete based on a partial query string.")]
    async fn sp_suggest(&self, Parameters(p): Parameters<SuggestParam>) -> CallToolResult {
        let v = try_sp!(self.client.suggest(&p.query).await);
        ok(v)
    }

    #[tool(description = "Get query suggestions and popular completions for a partial search string. Returns an array of suggested query strings.")]
    async fn sp_get_query_suggestions(&self, Parameters(p): Parameters<QuerySuggestionsParams>) -> CallToolResult {
        let count = p.count.unwrap_or(10);
        let v = try_sp!(self.client.get_query_suggestions(&p.query, count).await);
        ok(v)
    }

    // ── Managed Metadata (Term Store v2.1 — SP 2019+ / Online) ───────────────

    #[tool(description = "List all term groups in the default term store. Requires SharePoint 2019+ or SharePoint Online (uses the v2.1 API).")]
    async fn sp_get_term_store_groups(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_term_store_groups().await);
        ok_vec(v)
    }

    #[tool(description = "List all term sets within a term group. Provide the group GUID from sp_get_term_store_groups. Requires SP 2019+.")]
    async fn sp_get_term_sets(&self, Parameters(p): Parameters<TermGroupIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_term_sets(&p.group_id).await);
        ok_vec(v)
    }

    #[tool(description = "List all terms in a term set. Provide the set GUID from sp_get_term_sets. Requires SP 2019+.")]
    async fn sp_get_terms(&self, Parameters(p): Parameters<TermSetIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_terms(&p.set_id).await);
        ok_vec(v)
    }

    #[tool(description = "Create a new term in a term set. Provide the set GUID, display label, and BCP-47 language tag (default 'en-US'). Requires SP 2019+.")]
    async fn sp_create_term(&self, Parameters(p): Parameters<CreateTermParams>) -> CallToolResult {
        guard_write!(self);
        let lang = p.language_tag.as_deref().unwrap_or("en-US");
        let v = try_sp!(self.client.create_term(&p.set_id, &p.label, lang).await);
        ok(v)
    }

    #[tool(description = "Delete a term by its GUID from a term set. This is permanent. Requires SP 2019+.")]
    async fn sp_delete_term(&self, Parameters(p): Parameters<DeleteTermParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_term(&p.set_id, &p.term_id).await);
        ok(v)
    }

    // ── Taxonomy — M22 additions ──────────────────────────────────────────────

    #[tool(description = "Search for terms by label across the default term store. Optionally restrict to a specific set_id or language_tag. Returns matching term objects with id, labels, and setId. Requires SP 2019+ or SharePoint Online (v2.1 API).")]
    async fn sp_search_terms(&self, Parameters(p): Parameters<SearchTermsParams>) -> CallToolResult {
        let results = try_sp!(self.client.search_terms(&p.label, p.set_id.as_deref(), p.language_tag.as_deref()).await);
        ok_guided(
            Value::Array(results),
            "Use each term's id and setId with sp_get_term or sp_get_term_children to explore the hierarchy.",
            "Report the count of matches and list each term's default label and setId.",
        )
    }

    #[tool(description = "Get a single term by its GUID within a term set. Returns the full term object including labels, descriptions, isDeprecated, and customProperties. Requires SP 2019+.")]
    async fn sp_get_term(&self, Parameters(p): Parameters<GetTermParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_term(&p.set_id, &p.term_id).await);
        ok(v)
    }

    #[tool(description = "Get a single term set by its GUID. Returns displayName, description, isOpen, createdDateTime, and parentGroup info. Requires SP 2019+.")]
    async fn sp_get_term_set(&self, Parameters(p): Parameters<TermSetIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_term_set(&p.set_id).await);
        ok(v)
    }

    #[tool(description = "Get the direct child terms of a term. Use this to walk the hierarchy one level at a time. Returns child term objects with id and labels. Requires SP 2019+.")]
    async fn sp_get_term_children(&self, Parameters(p): Parameters<GetTermChildrenParams>) -> CallToolResult {
        let children = try_sp!(self.client.get_term_children(&p.set_id, &p.term_id).await);
        ok_guided(
            Value::Array(children),
            "Call sp_get_term_children again on any child's id to descend further. Use sp_get_term for full details on a specific child.",
            "Report the count of children and each child's default label.",
        )
    }

    #[tool(description = "Create a new term group in the default term store. Requires SP 2019+ or SharePoint Online.")]
    async fn sp_create_term_group(&self, Parameters(p): Parameters<CreateTermGroupParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.create_term_group(&p.name, p.description.as_deref()).await);
        ok(v)
    }

    #[tool(description = "Rename a term group or update its description. Only provide the fields you want to change. Requires SP 2019+.")]
    async fn sp_update_term_group(&self, Parameters(p): Parameters<UpdateTermGroupParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.update_term_group(&p.group_id, p.name.as_deref(), p.description.as_deref()).await);
        ok(v)
    }

    #[tool(description = "Delete a term group and all its term sets and terms. This is permanent. Requires SP 2019+.")]
    async fn sp_delete_term_group(&self, Parameters(p): Parameters<TermGroupIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_term_group(&p.group_id).await);
        ok(v)
    }

    #[tool(description = "Create a term set inside a term group. Provide the parent group_id GUID, a display name, and a BCP-47 language tag (default 'en-US'). Requires SP 2019+.")]
    async fn sp_create_term_set(&self, Parameters(p): Parameters<CreateTermSetParams>) -> CallToolResult {
        guard_write!(self);
        let lang = p.language_tag.as_deref().unwrap_or("en-US");
        let v = try_sp!(self.client.create_term_set(&p.group_id, &p.name, lang, p.description.as_deref()).await);
        ok(v)
    }

    #[tool(description = "Update a term set's description or open/closed status. Omit fields you don't want to change. Requires SP 2019+.")]
    async fn sp_update_term_set(&self, Parameters(p): Parameters<UpdateTermSetParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.update_term_set(&p.set_id, p.description.as_deref(), p.is_open).await);
        ok(v)
    }

    #[tool(description = "Delete a term set and all its terms. This is permanent. Requires SP 2019+.")]
    async fn sp_delete_term_set(&self, Parameters(p): Parameters<TermSetIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_term_set(&p.set_id).await);
        ok(v)
    }

    #[tool(description = "Update a term — rename labels, add or change descriptions, or deprecate/re-enable it. Provide labels as a full replacement array: [{\"languageTag\":\"en-US\",\"name\":\"NewName\",\"isDefault\":true}]. Requires SP 2019+.")]
    async fn sp_update_term(&self, Parameters(p): Parameters<UpdateTermParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.update_term(
            &p.set_id, &p.term_id,
            p.labels.as_ref(), p.descriptions.as_ref(), p.is_deprecated
        ).await);
        ok(v)
    }

    #[tool(description = "Create a child term under an existing parent term, building a hierarchical taxonomy. Provide the set_id, parent_term_id, display label, and language_tag (default 'en-US'). Requires SP 2019+.")]
    async fn sp_create_child_term(&self, Parameters(p): Parameters<CreateChildTermParams>) -> CallToolResult {
        guard_write!(self);
        let lang = p.language_tag.as_deref().unwrap_or("en-US");
        let v = try_sp!(self.client.create_child_term(&p.set_id, &p.parent_term_id, &p.label, lang).await);
        ok(v)
    }

    #[tool(description = "Create a managed metadata (TaxonomyFieldType) column on a SharePoint list and attempt to wire it to a term set. Works best on SharePoint Online; on-premises may require a follow-up PATCH to fully bind the term store. set_id is the term set GUID. Requires SP 2019+ for automatic term-set wiring; field creation itself works on SP 2013+.")]
    async fn sp_create_taxonomy_field(&self, Parameters(p): Parameters<CreateTaxonomyFieldParams>) -> CallToolResult {
        guard_write!(self);
        let multi = p.allow_multiple.unwrap_or(false);
        let req = p.required.unwrap_or(false);
        let v = try_sp!(self.client.create_taxonomy_field(&p.list_title, &p.field_title, &p.set_id, multi, req).await);
        ok_guided(
            v,
            "Verify the field is correctly wired by calling sp_get_list_taxonomy_fields. On SharePoint On-Premises, a manual PATCH to TaxCatchAll may be needed.",
            "Report the new field's InternalName and TypeAsString. Warn if the response doesn't include TermSetId (indicates wiring may be incomplete).",
        )
    }

    #[tool(description = "List all managed metadata columns on a SharePoint list. Returns fields whose TypeAsString is TaxonomyFieldType or TaxonomyFieldTypeMulti. Compatible with SharePoint 2013+.")]
    async fn sp_get_list_taxonomy_fields(&self, Parameters(p): Parameters<ListTitleParam>) -> CallToolResult {
        let fields = try_sp!(self.client.get_list_taxonomy_fields(&p.list_title).await);
        ok_vec(fields)
    }

    // ── User profiles ─────────────────────────────────────────────────────────

    #[tool(description = "Get all user profile properties for the currently authenticated user via the SharePoint People Manager API.")]
    async fn sp_get_my_profile(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_my_profile().await);
        ok(v)
    }

    #[tool(description = "Get all user profile properties for a specific user by their account name (claims login, e.g. 'i:0#.w|domain\\\\user').")]
    async fn sp_get_user_profile(&self, Parameters(p): Parameters<UserAccountParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_user_profile(&p.account_name).await);
        ok(v)
    }

    // ── Document knowledge card ───────────────────────────────────────────────

    #[tool(description = "Assemble a knowledge card for a list item: metadata (with file and author expansion), effective permissions for the current user, version count, and the 5 most recent versions — all in a single call. Partial failures (e.g. versioning not enabled) appear as error fields so the agent always receives what is available.")]
    async fn sp_get_document_card(&self, Parameters(p): Parameters<DocumentCardParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_document_card(&p.list_title, p.item_id).await);
        ok(v)
    }

    // ── Permissions ───────────────────────────────────────────────────────────

    #[tool(description = "Get all available role definitions (permission levels) for the site, such as Full Control, Contribute, Read.")]
    async fn sp_get_role_definitions(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_role_definitions().await);
        ok_vec(v)
    }

    #[tool(description = "Get all role assignments (who has what permission) on the current web.")]
    async fn sp_get_role_assignments(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_role_assignments().await);
        ok_vec(v)
    }

    #[tool(description = "Break role inheritance on the web so it can have unique permissions. Optionally copy existing assignments.")]
    async fn sp_break_web_inheritance(&self, Parameters(p): Parameters<InheritanceParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .break_role_inheritance(
                    p.copy_assignments.unwrap_or(false),
                    p.clear_subscopes.unwrap_or(true),
                )
                .await
        );
        ok(v)
    }

    #[tool(description = "Reset the web to inherit permissions from its parent site.")]
    async fn sp_reset_web_inheritance(&self) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.reset_role_inheritance().await);
        ok(v)
    }

    #[tool(description = "Add a permission (role assignment) to the web for a principal (user or group). Use sp_get_role_definitions to find role_def_id.")]
    async fn sp_add_web_permission(&self, Parameters(p): Parameters<PermissionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.add_role_assignment(p.principal_id, p.role_def_id).await);
        ok(v)
    }

    #[tool(description = "Remove a permission (role assignment) from the web for a principal.")]
    async fn sp_remove_web_permission(&self, Parameters(p): Parameters<PermissionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.remove_role_assignment(p.principal_id, p.role_def_id).await);
        ok(v)
    }

    #[tool(description = "Get all role assignments (permissions) for a specific list.")]
    async fn sp_get_list_permissions(&self, Parameters(p): Parameters<ListTitleParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_list_role_assignments(&p.list_title).await);
        ok_vec(v)
    }

    #[tool(description = "Break role inheritance on a list so it can have permissions independent from the parent web.")]
    async fn sp_break_list_inheritance(&self, Parameters(p): Parameters<ListInheritanceParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .break_list_inheritance(
                    &p.list_title,
                    p.copy_assignments.unwrap_or(false),
                    p.clear_subscopes.unwrap_or(true),
                )
                .await
        );
        ok(v)
    }

    #[tool(description = "Add a permission to a specific list for a principal (user or group).")]
    async fn sp_add_list_permission(&self, Parameters(p): Parameters<ListPermissionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .add_list_role_assignment(&p.list_title, p.principal_id, p.role_def_id)
                .await
        );
        ok(v)
    }

    #[tool(description = "Remove a permission from a specific list for a principal.")]
    async fn sp_remove_list_permission(&self, Parameters(p): Parameters<ListPermissionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .remove_list_role_assignment(&p.list_title, p.principal_id, p.role_def_id)
                .await
        );
        ok(v)
    }

    #[tool(description = "Reset a list's permissions to inherit from the parent web (removes unique permissions).")]
    async fn sp_reset_list_inheritance(&self, Parameters(p): Parameters<ListTitleParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.reset_list_role_inheritance(&p.list_title).await);
        ok(v)
    }

    // ── Effective permissions ─────────────────────────────────────────────────

    #[tool(description = "Get the effective base permissions of the current user on the site web. Returns High/Low bitmask values.")]
    async fn sp_get_web_effective_permissions(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_web_effective_permissions().await);
        ok(v)
    }

    #[tool(description = "Get the effective base permissions of a specific user on the site web. Provide the user's login name.")]
    async fn sp_get_user_effective_permissions(&self, Parameters(p): Parameters<UserEffectivePermissionsParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_user_effective_permissions(&p.login_name).await);
        ok(v)
    }

    #[tool(description = "Get the effective base permissions of the current user on a specific list.")]
    async fn sp_get_list_effective_permissions(&self, Parameters(p): Parameters<ListTitleParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_list_effective_permissions(&p.list_title).await);
        ok(v)
    }

    #[tool(description = "Get the effective base permissions of the current user on a specific list item.")]
    async fn sp_get_item_effective_permissions(&self, Parameters(p): Parameters<ItemPermissionsParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_item_effective_permissions(&p.list_title, p.item_id).await);
        ok(v)
    }

    // ── Role definition CRUD ──────────────────────────────────────────────────

    #[tool(description = "Create a new role definition (permission level) on the site. Specify name, description, and a 64-bit permissions bitmask.")]
    async fn sp_create_role_definition(&self, Parameters(p): Parameters<CreateRoleDefinitionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .create_role_definition(&p.name, &p.description, p.permissions_mask)
                .await
        );
        ok(v)
    }

    #[tool(description = "Update an existing role definition. You can change the name, description, and/or permissions bitmask.")]
    async fn sp_update_role_definition(&self, Parameters(p): Parameters<UpdateRoleDefinitionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .update_role_definition(
                    p.id,
                    p.name.as_deref(),
                    p.description.as_deref(),
                    p.permissions_mask,
                )
                .await
        );
        ok(v)
    }

    #[tool(description = "Delete a role definition (permission level) by its integer ID. This is permanent.")]
    async fn sp_delete_role_definition(&self, Parameters(p): Parameters<RoleDefinitionIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_role_definition(p.id).await);
        ok(v)
    }

    // ── Item-level permissions ────────────────────────────────────────────────

    #[tool(description = "Get all role assignments (permissions) for a specific list item.")]
    async fn sp_get_item_permissions(&self, Parameters(p): Parameters<ItemPermissionsParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_item_role_assignments(&p.list_title, p.item_id).await);
        ok_vec(v)
    }

    #[tool(description = "Break role inheritance on a list item so it can have unique permissions independent from the parent list.")]
    async fn sp_break_item_inheritance(&self, Parameters(p): Parameters<ItemBreakInheritanceParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .break_item_role_inheritance(
                    &p.list_title,
                    p.item_id,
                    p.copy_assignments.unwrap_or(true),
                    p.clear_subscopes.unwrap_or(false),
                )
                .await
        );
        ok(v)
    }

    #[tool(description = "Reset a list item's permissions to inherit from the parent list (removes unique permissions).")]
    async fn sp_reset_item_inheritance(&self, Parameters(p): Parameters<ItemPermissionsParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.reset_item_role_inheritance(&p.list_title, p.item_id).await);
        ok(v)
    }

    #[tool(description = "Add a permission to a specific list item for a principal. The item must have unique permissions (use sp_break_item_inheritance first if needed).")]
    async fn sp_add_item_permission(&self, Parameters(p): Parameters<ItemRoleAssignmentParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .add_item_role_assignment(&p.list_title, p.item_id, p.principal_id, p.role_def_id)
                .await
        );
        ok(v)
    }

    #[tool(description = "Remove a permission from a specific list item for a principal.")]
    async fn sp_remove_item_permission(&self, Parameters(p): Parameters<ItemRoleAssignmentParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .remove_item_role_assignment(&p.list_title, p.item_id, p.principal_id, p.role_def_id)
                .await
        );
        ok(v)
    }

    // ── Sharing ───────────────────────────────────────────────────────────────

    #[tool(description = "Get sharing information for a list item, including shared links, external users, and sharing status.")]
    async fn sp_get_sharing_info(&self, Parameters(p): Parameters<GetSharingInfoParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_sharing_info(&p.list_title, p.item_id).await);
        ok(v)
    }

    #[tool(description = "Create a sharing link for a list item. Link kinds: 1=view, 2=edit, 5=anonymous view, 6=anonymous edit, 11=org view, 12=org edit.")]
    async fn sp_create_sharing_link(&self, Parameters(p): Parameters<CreateSharingLinkParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .create_sharing_link(&p.list_title, p.item_id, p.link_kind, p.expiration.as_deref())
                .await
        );
        ok(v)
    }

    #[tool(description = "Directly share a file, folder, or item with one or more users. Provide the absolute URL, login names (comma-separated), and a role value like 'role:1073741826' (read) or 'role:1073741827' (contribute).")]
    async fn sp_share_object(&self, Parameters(p): Parameters<ShareObjectParams>) -> CallToolResult {
        guard_write!(self);
        let logins: Vec<&str> = p.login_names.split(',').map(str::trim).collect();
        let v = try_sp!(
            self.client
                .share_object(
                    &p.url,
                    &logins,
                    &p.role_value,
                    p.send_email.unwrap_or(false),
                    p.email_body.as_deref(),
                )
                .await
        );
        ok(v)
    }

    #[tool(description = "Remove all sharing from a file or item (revokes all sharing links and direct shares). Provide the absolute URL of the object.")]
    async fn sp_unshare_object(&self, Parameters(p): Parameters<UnshareObjectParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.unshare_object(&p.url).await);
        ok(v)
    }

    // ── Principal search ──────────────────────────────────────────────────────

    #[tool(description = "Search for users, groups, and distribution lists by name or email using the SharePoint People Picker. Returns principal entities with Key, DisplayText, EntityType, and other fields.")]
    async fn sp_search_principals(&self, Parameters(p): Parameters<SearchPrincipalsParams>) -> CallToolResult {
        let max = p.max_suggestions.unwrap_or(50);
        let v = try_sp!(self.client.search_principals(&p.query, max).await);
        ok_vec(v)
    }

    // ── Content Types ─────────────────────────────────────────────────────────

    #[tool(description = "Get all content types available in the current web.")]
    async fn sp_get_content_types(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_content_types().await);
        ok_vec(v)
    }

    #[tool(description = "Get a specific content type by its ID string, e.g. '0x0101' for Document.")]
    async fn sp_get_content_type(&self, Parameters(p): Parameters<ContentTypeIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_content_type(&p.id).await);
        ok(v)
    }

    #[tool(description = "Create a new content type. Provide the full SP.ContentType JSON definition.")]
    async fn sp_create_content_type(&self, Parameters(p): Parameters<ContentTypeDefParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.create_content_type(&p.definition).await);
        ok(v)
    }

    #[tool(description = "Delete a content type by its ID string.")]
    async fn sp_delete_content_type(&self, Parameters(p): Parameters<ContentTypeIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_content_type(&p.id).await);
        ok(v)
    }

    // ── Views ─────────────────────────────────────────────────────────────────

    #[tool(description = "Get all views defined on a SharePoint list.")]
    async fn sp_get_list_views(&self, Parameters(p): Parameters<ListTitleParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_list_views(&p.list_title).await);
        ok_vec(v)
    }

    #[tool(description = "Get a specific list view by its title.")]
    async fn sp_get_view(&self, Parameters(p): Parameters<ViewParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_view_by_title(&p.list_title, &p.view_title).await);
        ok(v)
    }

    #[tool(description = "Get the default view of a list.")]
    async fn sp_get_default_view(&self, Parameters(p): Parameters<ListTitleParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_default_view(&p.list_title).await);
        ok(v)
    }

    #[tool(description = "Create a new view on a list. Specify fields as a comma-separated list of internal field names.")]
    async fn sp_create_view(&self, Parameters(p): Parameters<CreateViewParams>) -> CallToolResult {
        guard_write!(self);
        let fields: Vec<&str> = p
            .fields
            .as_deref()
            .unwrap_or("Title")
            .split(',')
            .map(str::trim)
            .collect();
        let v = try_sp!(
            self.client
                .create_view(
                    &p.list_title,
                    &p.view_title,
                    &fields,
                    p.query.as_deref(),
                    p.row_limit.or(Some(30)),
                    p.personal_view.unwrap_or(false),
                )
                .await
        );
        ok(v)
    }

    #[tool(description = "Update properties of an existing list view.")]
    async fn sp_update_view(&self, Parameters(p): Parameters<UpdateViewParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .update_view(&p.list_title, &p.view_title, &p.updates)
                .await
        );
        ok(v)
    }

    #[tool(description = "Delete a view from a list.")]
    async fn sp_delete_view(&self, Parameters(p): Parameters<ViewParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_view(&p.list_title, &p.view_title).await);
        ok(v)
    }

    #[tool(description = "Get the fields (columns) included in a specific list view.")]
    async fn sp_get_view_fields(&self, Parameters(p): Parameters<ViewParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_view_fields(&p.list_title, &p.view_title).await);
        ok_vec(v)
    }

    // ── CAML queries ─────────────────────────────────────────────────────────

    #[tool(description = "Query list items using a CAML <View> XML expression. Supports recursive folder traversal (Scope='RecursiveAll'), joins, lookup fields, and complex filters not possible with OData. Prefer sp_get_items for simple queries.")]
    async fn sp_get_items_by_caml(&self, Parameters(p): Parameters<CamlQueryParams>) -> CallToolResult {
        let q = CamlQuery {
            view_xml: &p.view_xml,
            folder_url: p.folder_url.as_deref(),
            dates_in_utc: p.dates_in_utc.unwrap_or(false),
        };
        let v = try_sp!(self.client.get_items_by_caml(&p.list_title, &q).await);
        ok_vec_guided(v,
            "- To read attachments: call `sp_get_item_attachments` with the item `ID`\n\
             - To view version history: call `sp_get_item_versions` with list title and item `ID`",
            "Present the user with: item count, then for each item its ID, Title, and other key fields returned."
        )
    }

    // ── RenderListDataAsStream ─────────────────────────────────────────────────

    #[tool(description = "Query a list using RenderListDataAsStream, which supports paging tokens, grouped views, and modern SharePoint rendering. The view_xml must be a complete <View> element including <Query> and <RowLimit>. Returns Row array, NextHref for paging, and row range metadata.")]
    async fn sp_render_list_data(&self, Parameters(p): Parameters<RenderListDataParams>) -> CallToolResult {
        let v = try_sp!(self.client.render_list_data_as_stream(&p.list_title, &p.view_xml).await);
        ok(v)
    }

    // ── Item versions ─────────────────────────────────────────────────────────

    #[tool(description = "Get the version history for a list item. Returns each version's field values, version label, creation date, and author. Requires versioning enabled on the list.")]
    async fn sp_get_item_versions(&self, Parameters(p): Parameters<ItemByIdParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_item_versions(&p.list_title, p.id).await);
        ok_vec_guided(v,
            "- To restore an item to a specific version: call `sp_restore_item_version` with list title, item ID, and version ID",
            "Present the user with: each version's label, creation date, and the values of changed fields."
        )
    }

    #[tool(description = "Restore a list item to a previous version by version ID (integer from sp_get_item_versions). Requires versioning enabled on the list.")]
    async fn sp_restore_item_version(&self, Parameters(p): Parameters<ItemVersionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.restore_item_version(&p.list_title, p.id, p.version_id).await);
        ok(v)
    }

    // ── Create field from XML ─────────────────────────────────────────────────

    #[tool(description = "Create a list field from a raw CAML <Field> schema XML string. Use for advanced field types like Lookup, Managed Metadata, or Calculated fields. Example schema: \"<Field Type='Note' DisplayName='Description' Name='Description' StaticName='Description'/>\".")]
    async fn sp_create_field_from_xml(&self, Parameters(p): Parameters<CreateFieldFromXmlParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.create_field_from_xml(&p.list_title, &p.schema_xml).await);
        ok(v)
    }

    // ── List content types ────────────────────────────────────────────────────

    #[tool(description = "Get all content types associated with a specific list or library. Returns content type IDs and names. Use the ID values for sp_get_list_ct_field_links and sp_add_list_ct_field_link.")]
    async fn sp_get_list_content_types(&self, Parameters(p): Parameters<ListTitleParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_list_content_types(&p.list_title).await);
        ok_vec(v)
    }

    // ── Content type field links ──────────────────────────────────────────────

    #[tool(description = "Get all field links (field-to-content-type associations) for a content type on a specific list. Returns field internal names, required flag, and hidden flag.")]
    async fn sp_get_list_ct_field_links(&self, Parameters(p): Parameters<ListContentTypeFieldLinkParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_list_content_type_field_links(&p.list_title, &p.ct_id).await);
        ok_vec(v)
    }

    #[tool(description = "Add a field to a list content type as a field link. The field must already exist on the list. Use sp_get_list_fields to find field internal names.")]
    async fn sp_add_list_ct_field_link(&self, Parameters(p): Parameters<AddFieldLinkParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .add_list_content_type_field_link(
                    &p.list_title,
                    &p.ct_id,
                    &p.field_internal_name,
                    p.required.unwrap_or(false),
                    p.hidden.unwrap_or(false),
                )
                .await
        );
        ok(v)
    }

    #[tool(description = "Remove a field link from a list content type by field link GUID. Use sp_get_list_ct_field_links to find the field link ID.")]
    async fn sp_delete_list_ct_field_link(&self, Parameters(p): Parameters<DeleteFieldLinkParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .delete_list_content_type_field_link(&p.list_title, &p.ct_id, &p.field_link_id)
                .await
        );
        ok(v)
    }

    // ── List subscriptions (webhooks) ─────────────────────────────────────────

    #[tool(description = "Get all webhook subscriptions registered on a list. Requires the list GUID (use sp_get_list and read the 'Id' field). Primarily supported on SharePoint Online and 2019+.")]
    async fn sp_get_list_subscriptions(&self, Parameters(p): Parameters<ListIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_list_subscriptions(&p.list_id).await);
        ok_vec_guided(v,
            "- To renew a subscription before it expires: call `sp_update_list_subscription` with the subscription `id`\n\
             - To remove a subscription: call `sp_delete_list_subscription`",
            "Present the user with: each subscription's ID, notification URL, expiration date, and client state."
        )
    }

    #[tool(description = "Register a webhook on a list. SharePoint will POST a notification to notification_url when list items change. Requires the list GUID. Requires SP 2016+ or SharePoint Online. Max expiration is 180 days for SharePoint Online.")]
    async fn sp_add_list_subscription(&self, Parameters(p): Parameters<AddSubscriptionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .add_list_subscription(
                    &p.list_id,
                    &p.notification_url,
                    &p.expiration_datetime,
                    p.client_state.as_deref(),
                )
                .await
        );
        ok(v)
    }

    #[tool(description = "Renew a webhook subscription by updating its expiration date. Use before the current expiration to avoid losing notifications. Requires SP 2016+ or SharePoint Online.")]
    async fn sp_update_list_subscription(&self, Parameters(p): Parameters<UpdateSubscriptionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .update_list_subscription(&p.list_id, &p.subscription_id, &p.expiration_datetime)
                .await
        );
        ok(v)
    }

    #[tool(description = "Delete a webhook subscription. SharePoint will stop sending notifications to the registered URL. Requires SP 2016+ or SharePoint Online.")]
    async fn sp_delete_list_subscription(&self, Parameters(p): Parameters<SubscriptionIdParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .delete_list_subscription(&p.list_id, &p.subscription_id)
                .await
        );
        ok(v)
    }

    // ── Recycle bin ───────────────────────────────────────────────────────────

    #[tool(description = "Move a file to the SharePoint recycle bin instead of permanent deletion. Returns the recycle bin item GUID. Prefer this over sp_delete_file for reversible operations.")]
    async fn sp_recycle_file(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.recycle_file(&p.url).await);
        ok(v)
    }

    #[tool(description = "Move a folder and all its contents to the recycle bin. Returns the recycle bin item GUID. Prefer this over sp_delete_folder for reversible operations.")]
    async fn sp_recycle_folder(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.recycle_folder(&p.url).await);
        ok(v)
    }

    #[tool(description = "Move a list item to the recycle bin instead of permanent deletion. Returns the recycle bin item GUID.")]
    async fn sp_recycle_list_item(&self, Parameters(p): Parameters<ItemByIdParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.recycle_item(&p.list_title, p.id).await);
        ok(v)
    }

    // ── Content approval ──────────────────────────────────────────────────────

    #[tool(description = "Publish a file to make it visible to all users with read access. Requires versioning to be enabled on the library. Optionally include a comment.")]
    async fn sp_publish_file(&self, Parameters(p): Parameters<FileCommentParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.publish_file(&p.url, p.comment.as_deref().unwrap_or("")).await);
        ok(v)
    }

    #[tool(description = "Unpublish a previously published file, returning it to draft state. Requires versioning enabled on the library.")]
    async fn sp_unpublish_file(&self, Parameters(p): Parameters<FileCommentParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.unpublish_file(&p.url, p.comment.as_deref().unwrap_or("")).await);
        ok(v)
    }

    #[tool(description = "Approve a file that is pending content approval. Makes it visible to all readers. Requires content approval enabled on the library.")]
    async fn sp_approve_file(&self, Parameters(p): Parameters<FileCommentParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.approve_file(&p.url, p.comment.as_deref().unwrap_or("")).await);
        ok(v)
    }

    #[tool(description = "Deny/reject a file from content approval, keeping it in pending state. Requires content approval enabled on the library.")]
    async fn sp_deny_file(&self, Parameters(p): Parameters<FileCommentParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.deny_file(&p.url, p.comment.as_deref().unwrap_or("")).await);
        ok(v)
    }

    // ── Recursive listing ─────────────────────────────────────────────────────

    #[tool(description = "Recursively list all files in a folder and every subfolder. Returns a flat list of file metadata including ServerRelativeUrl and Name for each file. Use this instead of manually calling sp_get_folder_subfolders + sp_get_folder_files in a loop.")]
    async fn sp_get_folder_files_recursive(&self, Parameters(p): Parameters<ServerRelativeUrlParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_folder_files_recursive(&p.url).await);
        ok_vec_guided(v,
            "- To read a file's content: call `sp_get_file_content` with the `ServerRelativeUrl` value\n\
             - To recycle a file: call `sp_recycle_file` with the `ServerRelativeUrl` value",
            "Present the user with: total file count, then for each file its name, size, last modified date, \
             and full server-relative URL. Group by folder path where possible."
        )
    }

    // ── Chunked upload ────────────────────────────────────────────────────────

    #[tool(description = "Upload a file of any size using automatic chunked upload. Files smaller than chunk_size (default 10 MiB) use a single request; larger files are split automatically. More reliable than sp_upload_file for files over 100 MB.")]
    async fn sp_upload_file_chunked(&self, Parameters(p): Parameters<ChunkedUploadParams>) -> CallToolResult {
        guard_write!(self);
        let data = match general_purpose::STANDARD.decode(&p.content_base64) {
            Ok(d) => bytes::Bytes::from(d),
            Err(e) => return sp_err(format!("Invalid base64 content: {}", e)),
        };
        let v = try_sp!(
            self.client
                .upload_file_chunked(&p.folder_url, &p.file_name, data, p.overwrite.unwrap_or(true), p.chunk_size)
                .await
        );
        ok(v)
    }

    // ── Batch — M25 ───────────────────────────────────────────────────────────

    #[tool(description = "Execute multiple REST operations in a single batch HTTP request. operations is a JSON array where each item has 'op' ('get'|'post'|'patch'|'delete'), 'path' (relative to /_api), and optional 'body' (JSON object for post/patch). Returns one result per operation with status, body, and ok flag. Faster than individual calls for 3+ operations. SP 2016+ / SharePoint Online. Write operations (post/patch/delete) are blocked in read-only mode.")]
    async fn sp_execute_batch(&self, Parameters(p): Parameters<BatchExecuteParams>) -> CallToolResult {
        use crate::client::batch::{BatchOp, BatchBuilder};
        let arr = match p.operations.as_array() {
            Some(a) => a.clone(),
            None => return sp_err("operations must be a JSON array"),
        };
        // Check for any write ops before building, so read-only guard fires before any work.
        let has_write = arr.iter().any(|item| {
            !matches!(item["op"].as_str().unwrap_or("get"), "get")
        });
        if has_write {
            guard_write!(self);
        }
        let mut builder = BatchBuilder::new();
        for item in &arr {
            let op_str = item["op"].as_str().unwrap_or("get");
            let path = match item["path"].as_str() {
                Some(p) => p.to_string(),
                None => return sp_err("each operation must have a 'path' field"),
            };
            let body = item.get("body").cloned().unwrap_or(Value::Null);
            builder = match op_str {
                "get" => builder.get(path),
                "post" => builder.post(path, body),
                "patch" => builder.patch(path, body),
                "delete" => builder.delete(path),
                other => return sp_err(format!("unknown op '{}'; use get/post/patch/delete", other)),
            };
        }
        let results = try_sp!(self.client.execute_batch(builder.build()).await);
        let out: Vec<Value> = results
            .into_iter()
            .map(|r| json!({ "index": r.index, "status": r.status, "ok": r.ok, "body": r.body }))
            .collect();
        ok(Value::Array(out))
    }

    // ── Upload sessions — M25 ─────────────────────────────────────────────────

    #[tool(description = "Start a resumable large-file upload session. Creates a placeholder file and returns {upload_id, file_url, next_offset} that you must pass to sp_upload_session_chunk and sp_finish_upload_session. Use sp_upload_file_chunked instead when all data fits in one call.")]
    async fn sp_start_upload_session(&self, Parameters(p): Parameters<StartUploadSessionParams>) -> CallToolResult {
        guard_write!(self);
        let session = try_sp!(self.client.start_upload_session(&p.folder_url, &p.file_name).await);
        ok(json!({
            "upload_id": session.upload_id,
            "file_url": session.file_url,
            "next_offset": session.next_offset
        }))
    }

    #[tool(description = "Upload a non-final chunk to an in-progress upload session. Pass the upload_id, file_url, and next_offset from sp_start_upload_session or the previous call. Returns {upload_id, file_url, next_offset} for the next chunk.")]
    async fn sp_upload_session_chunk(&self, Parameters(p): Parameters<UploadSessionChunkParams>) -> CallToolResult {
        guard_write!(self);
        let chunk = match general_purpose::STANDARD.decode(&p.chunk_base64) {
            Ok(d) => bytes::Bytes::from(d),
            Err(e) => return sp_err(format!("Invalid base64 chunk: {}", e)),
        };
        let chunk_len = chunk.len() as u64;
        let mut session = crate::client::files::UploadSession {
            upload_id: p.upload_id,
            file_url: p.file_url,
            next_offset: p.next_offset,
        };
        try_sp!(self.client.continue_upload_session(&mut session, chunk).await);
        ok(json!({
            "upload_id": session.upload_id,
            "file_url": session.file_url,
            "next_offset": session.next_offset,
            "chunk_bytes": chunk_len
        }))
    }

    #[tool(description = "Send the final chunk and finalize a resumable upload session. Pass the session state from the last sp_upload_session_chunk call plus the final base64 chunk. Returns the uploaded file's metadata.")]
    async fn sp_finish_upload_session(&self, Parameters(p): Parameters<FinishUploadSessionParams>) -> CallToolResult {
        guard_write!(self);
        let chunk = match general_purpose::STANDARD.decode(&p.final_chunk_base64) {
            Ok(d) => bytes::Bytes::from(d),
            Err(e) => return sp_err(format!("Invalid base64 final chunk: {}", e)),
        };
        let session = crate::client::files::UploadSession {
            upload_id: p.upload_id,
            file_url: p.file_url,
            next_offset: p.next_offset,
        };
        let v = try_sp!(self.client.finish_upload_session(session, chunk).await);
        ok(v)
    }

    // ── Download — M25 ────────────────────────────────────────────────────────

    #[tool(description = "Download a file by server-relative URL to a local filesystem path. Parent directories are created automatically. Returns bytes_written and local_path. Useful for archiving or processing files locally.")]
    async fn sp_download_file_to_path(&self, Parameters(p): Parameters<DownloadFileToPathParams>) -> CallToolResult {
        let bytes = try_sp!(self.client.download_file_to_path(&p.file_url, &p.local_path).await);
        ok(json!({ "local_path": p.local_path, "bytes_written": bytes }))
    }

    #[tool(description = "Download all files in a folder (recursively) to a local directory, mirroring the folder structure. Returns a list of result strings per file (OK with byte count or ERROR with message). Useful for bulk archiving.")]
    async fn sp_download_folder_to_directory(&self, Parameters(p): Parameters<DownloadFolderParams>) -> CallToolResult {
        let results = try_sp!(self.client.download_folder_to_directory(&p.folder_url, &p.local_dir).await);
        let count = results.len();
        ok(json!({ "local_dir": p.local_dir, "files": results, "count": count }))
    }

    // ── WOPI ──────────────────────────────────────────────────────────────────

    #[tool(description = "Get the Office Online Server (WOPI) frame URL for viewing or editing a file in a browser. action can be 'view' (default), 'edit', or 'mobileview'. Returns a URL to open directly in a browser or embed in an iframe. Requires Office Online Server integration on the SharePoint farm.")]
    async fn sp_get_wopi_frame_url(&self, Parameters(p): Parameters<WopiFrameParams>) -> CallToolResult {
        let action = p.action.as_deref().unwrap_or("view");
        let url = self.client.wopi_frame_url(&p.url, action);
        ok(json!({ "wopi_frame_url": url, "action": action, "file_url": p.url }))
    }

    // ── Navigation ────────────────────────────────────────────────────────────

    #[tool(description = "List all nodes in the site's top navigation bar.")]
    async fn sp_get_top_nav_nodes(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_top_nav_nodes().await);
        ok_vec(v)
    }

    #[tool(description = "List all nodes in the site's quick launch (left navigation) bar.")]
    async fn sp_get_quick_launch_nodes(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_quick_launch_nodes().await);
        ok_vec(v)
    }

    #[tool(description = "Add a navigation node to the top navigation bar.")]
    async fn sp_add_top_nav_node(&self, Parameters(p): Parameters<NavNodeParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.add_top_nav_node(&p.title, &p.url, p.is_external.unwrap_or(false)).await);
        ok(v)
    }

    #[tool(description = "Add a navigation node to the quick launch (left nav) bar.")]
    async fn sp_add_quick_launch_node(&self, Parameters(p): Parameters<NavNodeParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.add_quick_launch_node(&p.title, &p.url, p.is_external.unwrap_or(false)).await);
        ok(v)
    }

    #[tool(description = "Update an existing navigation node's title, URL, or external flag by its integer ID.")]
    async fn sp_update_nav_node(&self, Parameters(p): Parameters<UpdateNavNodeParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .update_nav_node(p.node_id, p.title.as_deref(), p.url.as_deref(), p.is_external)
                .await
        );
        ok(v)
    }

    #[tool(description = "Delete a navigation node by its integer ID. Removes it from whichever nav bar it belongs to.")]
    async fn sp_delete_nav_node(&self, Parameters(p): Parameters<NavNodeIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_nav_node(p.node_id).await);
        ok(v)
    }

    // ── Recycle bin ───────────────────────────────────────────────────────────

    #[tool(description = "List all items in the web recycle bin (first stage). Each item has an Id GUID, Title, DeletedDate, and DeletedByName.")]
    async fn sp_get_recycle_bin(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_recycle_bin_items().await);
        ok_vec(v)
    }

    #[tool(description = "Restore one or more items from the recycle bin. Provide item GUIDs from sp_get_recycle_bin as a comma-separated string.")]
    async fn sp_restore_recycle_bin_items(&self, Parameters(p): Parameters<RestoreRecycleBinParams>) -> CallToolResult {
        guard_write!(self);
        let ids: Vec<&str> = p.item_ids.split(',').map(str::trim).collect();
        let v = try_sp!(self.client.restore_recycle_bin_items(&ids).await);
        ok(v)
    }

    #[tool(description = "Permanently delete a single item from the recycle bin by its GUID. This cannot be undone.")]
    async fn sp_delete_recycle_bin_item(&self, Parameters(p): Parameters<RecycleBinItemParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_recycle_bin_item(&p.item_id).await);
        ok(v)
    }

    #[tool(description = "Permanently delete all items in the web recycle bin (empty recycle bin). This cannot be undone.")]
    async fn sp_empty_recycle_bin(&self) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.empty_recycle_bin().await);
        ok(v)
    }

    // ── Web features ──────────────────────────────────────────────────────────

    #[tool(description = "List all activated features on the current web. Each feature has a DefinitionId GUID and DisplayName.")]
    async fn sp_get_web_features(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_web_features().await);
        ok_vec(v)
    }

    #[tool(description = "Activate a web-scoped SharePoint feature by its GUID. Use force=true to re-activate an already-active feature.")]
    async fn sp_activate_web_feature(&self, Parameters(p): Parameters<FeatureIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.activate_web_feature(&p.feature_id, p.force.unwrap_or(false)).await);
        ok(v)
    }

    #[tool(description = "Deactivate a web-scoped SharePoint feature by its GUID.")]
    async fn sp_deactivate_web_feature(&self, Parameters(p): Parameters<DeactivateFeatureParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.deactivate_web_feature(&p.feature_id).await);
        ok(v)
    }

    #[tool(description = "List all activated features on the site collection. Each feature has a DefinitionId GUID and DisplayName.")]
    async fn sp_get_site_features(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_site_features().await);
        ok_vec(v)
    }

    #[tool(description = "Activate a site-collection-scoped SharePoint feature by its GUID.")]
    async fn sp_activate_site_feature(&self, Parameters(p): Parameters<FeatureIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.activate_site_feature(&p.feature_id, p.force.unwrap_or(false)).await);
        ok(v)
    }

    #[tool(description = "Deactivate a site-collection-scoped SharePoint feature by its GUID.")]
    async fn sp_deactivate_site_feature(&self, Parameters(p): Parameters<DeactivateFeatureParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.deactivate_site_feature(&p.feature_id).await);
        ok(v)
    }

    // ── Modern pages ──────────────────────────────────────────────────────────

    #[tool(description = "List all pages in the Site Pages library. Returns metadata for each page including Title, FileRef, Modified, and Author. Requires SP 2019+.")]
    async fn sp_get_site_pages(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_site_pages().await);
        ok_vec(v)
    }

    #[tool(description = "Create a new modern page in the Site Pages library. After creation, use sp_publish_file with the page's FileRef to make it visible. Requires SP 2019+.")]
    async fn sp_create_site_page(&self, Parameters(p): Parameters<CreatePageParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.create_site_page(&p.title).await);
        ok(v)
    }

    #[tool(description = "List users who have liked a page. Provide the item ID from sp_get_site_pages. Requires SP 2019+ or SharePoint Online.")]
    async fn sp_get_page_liked_by(&self, Parameters(p): Parameters<PageItemIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_page_liked_by(p.item_id).await);
        ok_vec(v)
    }

    // ── Pages — M23 additions ─────────────────────────────────────────────────

    #[tool(description = "Get a single modern page by item ID, including CanvasContent1 (web part regions), LayoutWebpartsContent, PageLayoutType, PromotedState, and BannerImageUrl. Requires SP 2019+.")]
    async fn sp_get_page(&self, Parameters(p): Parameters<PageItemIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_page(p.item_id).await);
        ok(v)
    }

    #[tool(description = "Update fields on a modern page item. Pass any writable page fields as a JSON object, e.g. {\"Title\": \"New Title\", \"PromotedState\": 1}. Requires SP 2019+.")]
    async fn sp_update_page(&self, Parameters(p): Parameters<UpdatePageParams>) -> CallToolResult {
        guard_write!(self);
        let map = match p.fields.as_object() {
            Some(m) => m.clone(),
            None => return sp_err("fields must be a JSON object"),
        };
        let v = try_sp!(self.client.update_page(p.item_id, &map).await);
        ok(v)
    }

    #[tool(description = "Get the CanvasContent1 field of a modern page parsed as JSON (array of section objects containing web part controls). Returns empty array for classic pages. Requires SP 2019+.")]
    async fn sp_get_page_canvas_content(&self, Parameters(p): Parameters<PageItemIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_page_canvas_content(p.item_id).await);
        ok(v)
    }

    #[tool(description = "Replace the CanvasContent1 (canvas sections/web parts) on a modern page. Provide the JSON string for the new canvas. The caller should re-publish after updating. Requires SP 2019+.")]
    async fn sp_update_page_canvas_content(&self, Parameters(p): Parameters<UpdatePageCanvasParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.update_page_canvas_content(p.item_id, &p.canvas_json).await);
        ok(v)
    }

    #[tool(description = "List all web part descriptors embedded in a modern page's canvas (CanvasContent1). Returns webPartData objects for each control. Returns empty list for classic/wiki pages. Requires SP 2019+.")]
    async fn sp_list_page_web_parts(&self, Parameters(p): Parameters<PageItemIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.list_page_web_parts(p.item_id).await);
        ok_vec(v)
    }

    #[tool(description = "List comments on a modern page item. Requires SP 2019+ or SharePoint Online.")]
    async fn sp_get_page_comments(&self, Parameters(p): Parameters<PageItemIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_page_comments(p.item_id).await);
        ok_vec(v)
    }

    #[tool(description = "Add a text comment to a modern page item. Requires SP 2019+ or SharePoint Online.")]
    async fn sp_add_page_comment(&self, Parameters(p): Parameters<AddPageCommentParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.add_page_comment(p.item_id, &p.text).await);
        ok(v)
    }

    #[tool(description = "Delete a comment from a modern page by page item ID and comment ID. Requires SP 2019+ or SharePoint Online.")]
    async fn sp_delete_page_comment(&self, Parameters(p): Parameters<DeletePageCommentParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_page_comment(p.item_id, p.comment_id).await);
        ok(v)
    }

    #[tool(description = "Promote a modern page as a news post (sets PromotedState=1). Call sp_publish_file with the page's FileRef afterwards to make the promotion visible. Requires SP 2019+.")]
    async fn sp_promote_page_as_news(&self, Parameters(p): Parameters<PageItemIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.promote_page_as_news(p.item_id).await);
        ok(v)
    }

    #[tool(description = "Demote a news post back to a regular page (sets PromotedState=0). Requires SP 2019+.")]
    async fn sp_demote_page_from_news(&self, Parameters(p): Parameters<PageItemIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.demote_page_from_news(p.item_id).await);
        ok(v)
    }

    #[tool(description = "Copy a modern page by duplicating its canvas content into a new page with a new title. The copy is created as a draft; call sp_publish_file to publish it. Requires SP 2019+.")]
    async fn sp_copy_page(&self, Parameters(p): Parameters<CopyPageParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.copy_page(p.source_item_id, &p.new_title).await);
        ok(v)
    }

    #[tool(description = "Create a wiki page using AddTemplateFile. Works on all SharePoint versions. Provide the folder's server-relative URL, the page filename (.aspx), and initial HTML content. Call sp_publish_file to publish.")]
    async fn sp_create_wiki_page(&self, Parameters(p): Parameters<CreateWikiPageParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.create_wiki_page(&p.folder_server_relative_url, &p.page_name, &p.html_content).await);
        ok(v)
    }

    #[tool(description = "Update the HTML body (WikiField) of an existing wiki page by list item ID. Works on all SharePoint versions.")]
    async fn sp_update_wiki_page(&self, Parameters(p): Parameters<UpdateWikiPageParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.update_wiki_page(&p.list_title, p.item_id, &p.html_content).await);
        ok(v)
    }

    #[tool(description = "Create a classic web part page using AddTemplateFile (templateFileType=0). Works on all SharePoint versions. Adding web parts to the page requires CSOM or manual edit — REST does not support classic web part CRUD.")]
    async fn sp_create_web_part_page(&self, Parameters(p): Parameters<CreateWebPartPageParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.create_web_part_page(&p.folder_server_relative_url, &p.page_name).await);
        ok(v)
    }

    #[tool(description = "Create a document set folder in a library. Requires the Document Set content type to be added to the library. Works on SP 2010+ with the Document Set feature activated.")]
    async fn sp_create_document_set(&self, Parameters(p): Parameters<CreateDocumentSetParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.create_document_set(&p.parent_folder_url, &p.set_name).await);
        ok(v)
    }

    #[tool(description = "List files inside a document set folder by its server-relative URL. Compatible with SP 2010+.")]
    async fn sp_get_document_set_contents(&self, Parameters(p): Parameters<GetDocumentSetContentsParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_document_set_contents(&p.folder_url).await);
        ok_vec(v)
    }

    #[tool(description = "Generate a content approval status report for a library. Returns counts of pending, approved, and rejected items, plus the pending and rejected items themselves for review. Requires content approval enabled on the library. Compatible with SP 2010+.")]
    async fn sp_get_content_approval_report(&self, Parameters(p): Parameters<ContentApprovalReportParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_content_approval_report(&p.lib_title, p.max_items).await);
        ok(v)
    }

    // ── Tenant admin — M24 (SharePoint Online only) ───────────────────────────

    #[tool(description = "[SharePoint Online only] Create a modern site collection. web_template: 'STS#3'=Team site, 'SITEPAGEPUBLISHING#0'=Communication site, 'GROUP#0'=Team site with M365 group. Routes to the tenant admin site. Requires Sites.FullControl.All.")]
    async fn sp_create_modern_site(&self, Parameters(p): Parameters<CreateModernSiteParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.create_modern_site(&p.title, &p.url, &p.web_template, p.description.as_deref(), p.lcid).await);
        ok(v)
    }

    #[tool(description = "[SharePoint Online only] List deleted site collections in the tenant recycle bin. Routes to the tenant admin site.")]
    async fn sp_list_deleted_sites(&self) -> CallToolResult {
        let v = try_sp!(self.client.list_deleted_sites().await);
        ok_vec(v)
    }

    #[tool(description = "[SharePoint Online only] Restore a deleted site collection from the tenant recycle bin by its full URL. Routes to the tenant admin site.")]
    async fn sp_restore_deleted_site(&self, Parameters(p): Parameters<DeletedSiteUrlParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.restore_deleted_site(&p.deleted_site_url).await);
        ok(v)
    }

    #[tool(description = "[SharePoint Online only] Permanently delete a site from the tenant recycle bin. IRREVERSIBLE — the site cannot be recovered after this operation. Routes to the tenant admin site.")]
    async fn sp_permanently_delete_site(&self, Parameters(p): Parameters<DeletedSiteUrlParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.permanently_delete_site(&p.deleted_site_url).await);
        ok(v)
    }

    #[tool(description = "[SharePoint Online only] Get tenant-level properties including storage quota, sharing settings, and governance policy. Routes to the tenant admin site. Requires tenant admin.")]
    async fn sp_get_tenant_properties(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_tenant_properties().await);
        ok(v)
    }

    #[tool(description = "[SharePoint Online only] Get a concise summary of the tenant's external sharing, link type, and governance settings extracted from tenant properties.")]
    async fn sp_get_tenant_sharing_settings(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_tenant_sharing_settings().await);
        ok(v)
    }

    #[tool(description = "List all apps available in the tenant app catalog. Returns Title, AppId, Deployed, and AppCatalogVersion for each app. Works from any SPO site with app catalog access.")]
    async fn sp_list_tenant_apps(&self) -> CallToolResult {
        let v = try_sp!(self.client.list_tenant_apps().await);
        ok_vec(v)
    }

    #[tool(description = "Get details for a specific app in the tenant app catalog by its GUID (from sp_list_tenant_apps).")]
    async fn sp_get_tenant_app(&self, Parameters(p): Parameters<TenantAppIdParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_tenant_app(&p.app_id).await);
        ok(v)
    }

    #[tool(description = "Deploy an app from the tenant app catalog. Set skip_feature_deployment=true to enable the app tenant-wide without per-site install. [SharePoint Online]")]
    async fn sp_deploy_tenant_app(&self, Parameters(p): Parameters<DeployTenantAppParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.deploy_tenant_app(&p.app_id, p.skip_feature_deployment.unwrap_or(false)).await);
        ok(v)
    }

    #[tool(description = "Retract a deployed app from the tenant app catalog. The app remains in the catalog but is no longer available to sites. [SharePoint Online]")]
    async fn sp_retract_tenant_app(&self, Parameters(p): Parameters<TenantAppIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.retract_tenant_app(&p.app_id).await);
        ok(v)
    }

    #[tool(description = "Get tenant theming options including the active theme package and list of available themes. [SharePoint Online]")]
    async fn sp_get_tenant_theme_options(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_tenant_theme_options().await);
        ok(v)
    }

    #[tool(description = "Apply a theme to the current site. Provide the theme package JSON string (palette + fonts) obtained from sp_get_tenant_theme_options. [SharePoint Online]")]
    async fn sp_apply_theme_to_site(&self, Parameters(p): Parameters<ApplyThemeToSiteParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.apply_theme_to_site(&p.theme_package_json).await);
        ok(v)
    }

    #[tool(description = "[SharePoint Online only] Get CDN origins for the tenant. cdn_type: 0=Public CDN, 1=Private CDN. Routes to the tenant admin site.")]
    async fn sp_get_cdn_origins(&self, Parameters(p): Parameters<GetCdnOriginsParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_cdn_origins(p.cdn_type).await);
        ok_vec(v)
    }

    #[tool(description = "[SharePoint Online only] Add a CDN origin to the tenant. cdn_type: 0=Public, 1=Private. origin_url is a server-relative path pattern, e.g. '*/masterpage'. Routes to the tenant admin site.")]
    async fn sp_add_cdn_origin(&self, Parameters(p): Parameters<AddCdnOriginParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.add_cdn_origin(p.cdn_type, &p.origin_url).await);
        ok(v)
    }

    #[tool(description = "[SharePoint Online only] List external (guest) users in the tenant. Supports pagination via page_size and position, and partial name/email filter. Routes to the tenant admin site.")]
    async fn sp_get_external_users(&self, Parameters(p): Parameters<GetExternalUsersParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_external_users(p.page_size, p.position, p.filter.as_deref()).await);
        ok(v)
    }

    #[tool(description = "[SharePoint Online only] Remove external users from the tenant by their UniqueId values (from sp_get_external_users). This removes their access to all tenant resources.")]
    async fn sp_remove_external_users(&self, Parameters(p): Parameters<RemoveExternalUsersParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.remove_external_users(p.unique_ids).await);
        ok(v)
    }

    #[tool(description = "Get storage usage metrics for the current site collection: Used, Allocated, and UsageWarningLevel in bytes. Compatible with SP 2016+ and SharePoint Online.")]
    async fn sp_get_site_storage_metrics(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_site_storage_metrics().await);
        ok(v)
    }

    #[tool(description = "Get a site-level governance snapshot combining storage metrics and site properties. For external user counts use sp_get_external_users (SPO). For content approval queues use sp_get_content_approval_report.")]
    async fn sp_get_site_governance_report(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_site_governance_report().await);
        ok(v)
    }

    // ── Hub sites ─────────────────────────────────────────────────────────────

    #[tool(description = "List all hub sites in the tenant. Requires SharePoint 2019+ or SharePoint Online.")]
    async fn sp_get_hub_sites(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_hub_sites().await);
        ok_vec(v)
    }

    #[tool(description = "Register the current site collection as a hub site. Requires SP 2019+.")]
    async fn sp_register_hub_site(&self) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.register_hub_site().await);
        ok(v)
    }

    #[tool(description = "Unregister the current site collection from being a hub site. Requires SP 2019+.")]
    async fn sp_unregister_hub_site(&self) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.unregister_hub_site().await);
        ok(v)
    }

    #[tool(description = "Associate the current site with a hub site by the hub's GUID. Requires SP 2019+.")]
    async fn sp_join_hub_site(&self, Parameters(p): Parameters<HubSiteIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.join_hub_site(&p.hub_site_id).await);
        ok(v)
    }

    // ── Site designs and scripts (SharePoint Online) ──────────────────────────

    #[tool(description = "List all site designs available in the tenant. SharePoint Online only.")]
    async fn sp_get_site_designs(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_site_designs().await);
        ok_vec(v)
    }

    #[tool(description = "Apply a site design to a web by its GUID and the web's absolute URL. SharePoint Online only.")]
    async fn sp_apply_site_design(&self, Parameters(p): Parameters<ApplySiteDesignParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.apply_site_design(&p.design_id, &p.web_url).await);
        ok(v)
    }

    #[tool(description = "List all site scripts available in the tenant. SharePoint Online only.")]
    async fn sp_get_site_scripts(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_site_scripts().await);
        ok_vec(v)
    }

    // ── Theme / branding ──────────────────────────────────────────────────────

    #[tool(description = "Apply a named theme to the current web, e.g. 'Office', 'Teal', 'Blue'.")]
    async fn sp_apply_web_theme(&self, Parameters(p): Parameters<ApplyThemeParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.apply_web_theme(&p.theme_name).await);
        ok(v)
    }

    #[tool(description = "Set the site logo image by providing a server-relative URL to the image file.")]
    async fn sp_set_site_logo(&self, Parameters(p): Parameters<SetSiteLogoParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.set_site_logo(&p.logo_url).await);
        ok(v)
    }

    // ── Change tracking ───────────────────────────────────────────────────────

    #[tool(description = "Query changes at the web (site) level using SP.ChangeQuery. Returns an array of change objects each with ChangeType, ChangeToken.StringValue, and (where applicable) ItemId, ListId. Use the last ChangeToken.StringValue as change_token on the next call to poll for new changes incrementally.")]
    async fn sp_get_web_changes(&self, Parameters(p): Parameters<ChangeQueryParams>) -> CallToolResult {
        let q = ChangeQuery {
            change_token_start: p.change_token.as_deref(),
            add: p.add.unwrap_or(true),
            update: p.update.unwrap_or(true),
            delete_object: p.delete_object.unwrap_or(true),
            rename: p.rename.unwrap_or(true),
            move_: p.move_.unwrap_or(true),
            restore: p.restore.unwrap_or(true),
            item: p.item.unwrap_or(true),
            file: p.file.unwrap_or(true),
            folder: p.folder.unwrap_or(true),
            list: p.list.unwrap_or(false),
            web: p.web.unwrap_or(false),
            recursive_all: p.recursive_all.unwrap_or(false),
        };
        let v = try_sp!(self.client.get_web_changes(&q).await);
        ok_vec_guided(
            v,
            "Store the last ChangeToken.StringValue and pass it as change_token on your next sp_get_web_changes call to poll for new changes only.",
            "Summarise what changed: how many additions, updates, and deletions. Note which lists or items were affected.",
        )
    }

    #[tool(description = "Query changes on a specific list using SP.ChangeQuery. Returns change objects with ChangeType and ChangeToken.StringValue. Pass the last token back as change_token to continue an incremental sync loop.")]
    async fn sp_get_list_changes(&self, Parameters(p): Parameters<ChangeQueryParams>) -> CallToolResult {
        let list_title = match &p.list_title {
            Some(t) => t.clone(),
            None => return sp_err("list_title is required for sp_get_list_changes"),
        };
        let q = ChangeQuery {
            change_token_start: p.change_token.as_deref(),
            add: p.add.unwrap_or(true),
            update: p.update.unwrap_or(true),
            delete_object: p.delete_object.unwrap_or(true),
            rename: p.rename.unwrap_or(true),
            move_: p.move_.unwrap_or(true),
            restore: p.restore.unwrap_or(true),
            item: p.item.unwrap_or(true),
            file: p.file.unwrap_or(true),
            folder: p.folder.unwrap_or(true),
            list: p.list.unwrap_or(false),
            web: p.web.unwrap_or(false),
            recursive_all: p.recursive_all.unwrap_or(false),
        };
        let v = try_sp!(self.client.get_list_changes(&list_title, &q).await);
        ok_vec_guided(
            v,
            "Store the last ChangeToken.StringValue and pass it as change_token on your next sp_get_list_changes call to resume from that point.",
            "Summarise the changes: counts by ChangeType, affected item IDs, and whether any items were deleted vs updated.",
        )
    }

    // ── Alerts ────────────────────────────────────────────────────────────────

    #[tool(description = "List all email/SMS alerts configured for the currently authenticated user.")]
    async fn sp_get_alerts(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_alerts().await);
        ok_vec(v)
    }

    #[tool(description = "List all alerts configured for a specific user by login name.")]
    async fn sp_get_user_alerts(&self, Parameters(p): Parameters<UserLoginParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_user_alerts(&p.login_name).await);
        ok_vec(v)
    }

    #[tool(description = "Create an alert on a list for the current user. Event types: 1=All changes, 2=Item added, 3=Item changed, 4=Item deleted. Frequency: 0=Immediately, 1=Daily, 2=Weekly.")]
    async fn sp_create_alert(&self, Parameters(p): Parameters<CreateAlertParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(
            self.client
                .create_alert(&p.title, &p.list_id, p.event_type, p.frequency)
                .await
        );
        ok(v)
    }

    #[tool(description = "Delete an alert by its GUID.")]
    async fn sp_delete_alert(&self, Parameters(p): Parameters<AlertIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_alert(&p.alert_id).await);
        ok(v)
    }

    // ── Event receivers ───────────────────────────────────────────────────────

    #[tool(description = "List all remote event receivers registered on the current web.")]
    async fn sp_get_web_event_receivers(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_web_event_receivers().await);
        ok_vec(v)
    }

    #[tool(description = "List all remote event receivers registered on a specific list.")]
    async fn sp_get_list_event_receivers(&self, Parameters(p): Parameters<ListTitleParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_list_event_receivers(&p.list_title).await);
        ok_vec(v)
    }

    #[tool(description = "Register a remote event receiver on the web or a specific list. If list_title is provided the receiver is scoped to that list; otherwise it is registered at the web level. Common event_type values: 10001=ItemAdding, 10002=ItemUpdating, 10003=ItemDeleting, 10201=ItemAdded, 10202=ItemUpdated, 10203=ItemDeleted. synchronization: 1=sync (before), 2=async (after).")]
    async fn sp_add_event_receiver(&self, Parameters(p): Parameters<AddEventReceiverParams>) -> CallToolResult {
        guard_write!(self);
        let seq = p.sequence_number.unwrap_or(10000);
        let sync = p.synchronization.unwrap_or(2);
        let v = if let Some(ref list_title) = p.list_title {
            try_sp!(
                self.client
                    .add_list_event_receiver(list_title, &p.name, &p.receiver_url, p.event_type, seq, sync)
                    .await
            )
        } else {
            try_sp!(
                self.client
                    .add_web_event_receiver(&p.name, &p.receiver_url, p.event_type, seq, sync)
                    .await
            )
        };
        ok(v)
    }

    #[tool(description = "Delete a remote event receiver by GUID. If list_title is provided the receiver is removed from that list; otherwise it is removed from the web.")]
    async fn sp_delete_event_receiver(&self, Parameters(p): Parameters<DeleteEventReceiverParams>) -> CallToolResult {
        guard_write!(self);
        let v = if let Some(ref list_title) = p.list_title {
            try_sp!(self.client.delete_list_event_receiver(list_title, &p.receiver_id).await)
        } else {
            try_sp!(self.client.delete_web_event_receiver(&p.receiver_id).await)
        };
        ok(v)
    }

    // ── ETag-safe writes and MERGE override ──────────────────────────────────

    #[tool(description = "Update a list item using POST + X-HTTP-Method: MERGE instead of PATCH. Use this on SharePoint 2010/2013 farms or behind HTTP proxies that reject native PATCH requests. Functionally equivalent to sp_update_item but uses the HTTP method override pattern for maximum on-premises compatibility. Idempotency: Conditionally safe to retry — same as sp_update_item.")]
    async fn sp_update_item_merge(&self, Parameters(p): Parameters<UpdateItemMergeParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.update_item_merge(&p.list_title, p.id, &p.fields).await);
        ok(v)
    }

    #[tool(description = "Update a list item only if its ETag matches the provided value (optimistic concurrency). Returns HTTP 412 if the item was modified since you last read it. Read the current ETag from __metadata.etag in a sp_get_item response. Use this instead of sp_update_item when concurrent modifications must be detected. Idempotency: On 412, re-read the item, check current values, get the new ETag, and retry with updated fields — do not retry with the same stale ETag.")]
    async fn sp_update_item_safe(&self, Parameters(p): Parameters<UpdateItemEtagParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.update_item_etag(&p.list_title, p.id, &p.etag, &p.fields).await);
        ok(v)
    }

    #[tool(description = "Delete a list item only if its ETag matches the provided value (optimistic concurrency). Returns HTTP 412 if the item was modified since you last read it. Use this instead of sp_delete_item when you must not delete a modified item. Idempotency: On 412, re-read the item to decide whether to proceed; on 404, the item is already gone — treat as success.")]
    async fn sp_delete_item_safe(&self, Parameters(p): Parameters<DeleteItemEtagParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_item_etag(&p.list_title, p.id, &p.etag).await);
        ok(v)
    }

    // ── Attachment content ────────────────────────────────────────────────────

    #[tool(description = "Download the binary content of a list item attachment and return it as a base64-encoded string. Use sp_get_item_attachments to list available attachment file names first.")]
    async fn sp_get_item_attachment_content(&self, Parameters(p): Parameters<GetItemAttachmentContentParams>) -> CallToolResult {
        let data = try_sp!(self.client.get_item_attachment_content(&p.list_title, p.item_id, &p.file_name).await);
        let b64 = general_purpose::STANDARD.encode(&data);
        ok(json!({
            "list_title": p.list_title,
            "item_id": p.item_id,
            "file_name": p.file_name,
            "content_base64": b64,
            "size_bytes": data.len()
        }))
    }

    // ── ResourcePath APIs (filenames with % and #) ────────────────────────────

    #[tool(description = "Get file metadata using the GetByServerRelativePath endpoint. Use this instead of sp_get_file when the file name contains % or # characters that cause 404 errors with the standard URL-encoded endpoint. Provide the unencoded server-relative path.")]
    async fn sp_get_file_by_resource_path(&self, Parameters(p): Parameters<ResourcePathParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_file_by_resource_path(&p.decoded_url).await);
        ok(v)
    }

    #[tool(description = "Get folder metadata using the GetByServerRelativePath endpoint. Use this instead of sp_get_folder when the folder name contains % or # characters. Provide the unencoded server-relative path.")]
    async fn sp_get_folder_by_resource_path(&self, Parameters(p): Parameters<ResourcePathParam>) -> CallToolResult {
        let v = try_sp!(self.client.get_folder_by_resource_path(&p.decoded_url).await);
        ok(v)
    }

    // ── File binary content update ($value) ───────────────────────────────────

    #[tool(description = "Replace a file's binary content via the REST $value PUT endpoint. Updates only the file bytes — metadata (author, title) and versioning are unaffected. Provide the server-relative URL and the new content as a base64-encoded string. Use sp_upload_file to create or fully overwrite a file entry. Idempotency: Safe to retry — PUT with the same content is idempotent.")]
    async fn sp_update_file_content(&self, Parameters(p): Parameters<UpdateFileContentParams>) -> CallToolResult {
        guard_write!(self);
        let data = match general_purpose::STANDARD.decode(&p.content_base64) {
            Ok(d) => bytes::Bytes::from(d),
            Err(e) => return sp_err(format!("Invalid base64 content: {}", e)),
        };
        let v = try_sp!(self.client.update_file_binary(&p.url, data).await);
        ok(v)
    }

    // ── GetListItemChangesSinceToken ──────────────────────────────────────────

    #[tool(description = "Synchronise list items using Microsoft's GetListItemChangesSinceToken endpoint. Returns full item field data alongside change metadata. Omit sync_token for an initial full sync; pass the NewChangeToken from the previous response for incremental updates. The response d.GetListItemChangesSinceToken field contains an XML string — extract NewChangeToken from <rs:data> for the next call and read <z:row> elements for changed items.")]
    async fn sp_get_list_items_since_token(&self, Parameters(p): Parameters<ListItemsSinceTokenParams>) -> CallToolResult {
        let v = try_sp!(
            self.client
                .get_list_items_since_token(&p.list_title, p.sync_token.as_deref(), p.row_limit.unwrap_or(1000))
                .await
        );
        ok_guided(
            v,
            "Extract `d.GetListItemChangesSinceToken` — it is an XML string. Parse `NewChangeToken` from `<rs:data>` and store it for the next call. Read `<z:row>` elements for changed item field values.",
            "Report: how many items were returned (ItemCount), whether a NewChangeToken was present, and a brief summary of what fields were included.",
        )
    }

    // ── Auto-pagination ───────────────────────────────────────────────────────

    #[tool(description = "Retrieve ALL items from a SharePoint list, automatically following __next pagination links until every page has been fetched. Use this instead of sp_get_items when a list may have more than 5 000 items. Supports the same OData filter, select, expand, and orderby parameters as sp_get_items. page_size controls how many items are fetched per HTTP request (default 5000).")]
    async fn sp_get_all_items(&self, Parameters(p): Parameters<GetAllItemsParams>) -> CallToolResult {
        let q = ItemQuery {
            filter: p.filter.as_deref(),
            select: p.select.as_deref(),
            expand: p.expand.as_deref(),
            orderby: p.orderby.as_deref(),
            top: p.page_size.or(Some(5000)),
            skip: None,
            skiptoken: None,
        };
        let v = try_sp!(self.client.get_all_items(&p.list_title, q).await);
        ok_vec_guided(
            v,
            "All pages have been fetched. Use the returned items directly — no further pagination calls are needed.",
            "Report the total item count and a concise summary of the data. Highlight any notable patterns (e.g. status distribution, date ranges).",
        )
    }

    // ── Content Cards and Text Extraction ────────────────────────────────────

    #[tool(description = "Run a full-text search and return model-ready cards instead of raw SharePoint JSON. Each card includes an opaque handle, title, resource_type, server-relative url, file extension, author, last-modified date, HTML-stripped highlights, and next_tool/next_hint for immediate follow-up. Use this instead of sp_search when you want structured results the model can cite directly.")]
    async fn sp_search_cards(&self, Parameters(p): Parameters<SearchCardsParams>) -> CallToolResult {
        let max = p.max.unwrap_or(10);
        let cards = try_sp!(self.client.search_cards(&p.query, max).await);
        let json_cards: Vec<serde_json::Value> = cards.iter().map(|c| c.to_json()).collect();
        ok_guided(
            serde_json::Value::Array(json_cards),
            "For each file card, pass the url to sp_get_file_card for enriched metadata or sp_extract_text to read content. Use the handle in sp_inspect_handle to verify the resource is still accessible.",
            "Report each result's title, resource_type, author, modified date, and highlights. Offer to open or read any specific file.",
        )
    }

    #[tool(description = "Return an enriched metadata card for a SharePoint file: name, title, size, author, last-modified date, version label, checkout status, approval status, WOPI view URL, and optional recent versions. Use this after sp_search_cards or sp_resolve_file to get full file context before reading or editing.")]
    async fn sp_get_file_card(&self, Parameters(p): Parameters<FileCardParams>) -> CallToolResult {
        let max_versions = p.max_versions.unwrap_or(0);
        let card = try_sp!(self.client.get_file_card(&p.url, max_versions).await);
        ok_guided(
            card.to_json(),
            "Use wopi_view_url to open the file in browser. Pass url to sp_extract_text to read its text content (plain-text files only). Use the handle in sp_inspect_handle to refresh metadata.",
            "Report the file's title, version, size, author, modified date, and checkout/approval status. Note if the file is checked out or pending approval.",
        )
    }

    #[tool(description = "Return a summary card for a SharePoint folder or document library: file count, subfolder count, total size, stale-file count (not modified in stale_days), checked-out file count, and a list of the most-recently-modified files. Use this to understand library contents before searching or downloading.")]
    async fn sp_get_folder_card(&self, Parameters(p): Parameters<FolderCardParams>) -> CallToolResult {
        let stale_days = p.stale_days.unwrap_or(90);
        let max_recent = p.max_recent.unwrap_or(5);
        let card = try_sp!(self.client.get_folder_card(&p.url, stale_days, max_recent).await);
        ok_guided(
            card.to_json(),
            "Use sp_get_file_card on any recent_files entry to inspect a specific file. Use sp_get_folder_files for the full file list.",
            "Report file_count, total_size_bytes, stale_count, and checked_out_count. Highlight any files that are checked out or stale.",
        )
    }

    #[tool(description = "Extract plain text from a SharePoint file and return it directly in the response. Supported formats: txt, csv, md, html, json, yaml, xml, and common code file types (py, rs, js, ts, cs, sql, …). Returns supported=false for binary formats (docx, pdf, xlsx, …) with no network call — use sp_get_file_card for those. Set max_chars to stay within context window budgets (0 = no limit).")]
    async fn sp_extract_text(&self, Parameters(p): Parameters<ExtractTextParams>) -> CallToolResult {
        let max_chars = p.max_chars.unwrap_or(0);
        let result = try_sp!(self.client.extract_text(&p.url, max_chars).await);
        if !result.supported {
            return sp_err(format!(
                "Text extraction is not supported for .{} files. \
                 Supported plain-text extensions: txt, csv, md, html, json, yaml, xml, \
                 and common code types. Use sp_get_file_card to inspect metadata instead.",
                result.extension
            ));
        }
        ok_guided(
            result.to_json(),
            "If truncated=true, call sp_get_text_chunks with chunk_size and chunk_index to read the rest incrementally.",
            "Report char_count and whether the result was truncated. Summarize the content and offer to read more if truncated.",
        )
    }

    #[tool(description = "Read a plain-text file incrementally by returning one bounded chunk at a time. Call with chunk_index=0 first; use total_chunks to know how many calls are needed to read the full file. chunk_size controls characters per chunk (default 4000 — tune to your context window). Only plain-text formats are supported (same as sp_extract_text).")]
    async fn sp_get_text_chunks(&self, Parameters(p): Parameters<TextChunkParams>) -> CallToolResult {
        let chunk_size = p.chunk_size.unwrap_or(4000);
        let chunk_index = p.chunk_index.unwrap_or(0);
        // Validate extension before making the network call
        let ext = p.url.rsplit('.').next().unwrap_or("").to_lowercase();
        if !is_text_extractable(&ext) {
            return sp_err(format!(
                "Text chunking is not supported for .{} files. \
                 Use sp_extract_text or sp_get_file_card instead.",
                ext
            ));
        }
        let chunk = try_sp!(self.client.get_text_chunks(&p.url, chunk_size, chunk_index).await);
        ok_guided(
            chunk.to_json(),
            "If chunk_index + 1 < total_chunks, call sp_get_text_chunks again with chunk_index incremented to read the next page.",
            "Report chunk_index, total_chunks, char_start, char_end, and a summary of this chunk's content. Tell the user how many chunks remain.",
        )
    }

    // ── Resolution and Handles ────────────────────────────────────────────────

    #[tool(description = "Search across lists, files, and users/groups simultaneously and return ranked candidates with opaque spx: handles. Use this when the user mentions a resource ambiguously (e.g. 'the tasks list', 'the Q4 report'). Each candidate includes a handle, confidence score (1.0=exact, 0.7+=strong, below 0.5=weak), recommended next_tool, and next_hint. If a single candidate has confidence ≥ 0.9, proceed with it directly. If multiple candidates are close, present the top options to the user.")]
    async fn sp_resolve_target(&self, Parameters(p): Parameters<ResolveTargetParams>) -> CallToolResult {
        let max = p.max_per_type.unwrap_or(5);
        let (lists, files, principals) = tokio::join!(
            self.client.resolve_lists(&p.query, max),
            self.client.resolve_files(&p.query, max),
            self.client.resolve_users_or_groups(&p.query, max),
        );
        let mut all: Vec<serde_json::Value> = Vec::new();
        if let Ok(cs) = lists { all.extend(cs.iter().map(|c| c.to_json())); }
        if let Ok(cs) = files { all.extend(cs.iter().map(|c| c.to_json())); }
        if let Ok(cs) = principals { all.extend(cs.iter().map(|c| c.to_json())); }
        all.sort_by(|a, b| {
            let ca = a["confidence"].as_f64().unwrap_or(0.0);
            let cb = b["confidence"].as_f64().unwrap_or(0.0);
            cb.partial_cmp(&ca).unwrap_or(std::cmp::Ordering::Equal)
        });
        ok_guided(
            serde_json::Value::Array(all),
            "Pick the candidate with the highest confidence. If confidence ≥ 0.9, proceed with its handle directly using the next_tool. If two candidates are within 0.1 of each other, present both titles to the user for disambiguation.",
            "Report the top 3 candidates with their resource_type, title, and confidence. Ask the user to confirm if no candidate scores above 0.7.",
        )
    }

    #[tool(description = "Resolve a free-text query to matching SharePoint lists and return ranked candidates with spx: handles. Use when the user refers to a list or library by approximate name (e.g. 'task list', 'documents'). Returns up to max candidates sorted by confidence.")]
    async fn sp_resolve_list(&self, Parameters(p): Parameters<ResolveQueryParams>) -> CallToolResult {
        let max = p.max.unwrap_or(5);
        let candidates = try_sp!(self.client.resolve_lists(&p.query, max).await);
        let json_candidates: Vec<serde_json::Value> = candidates.iter().map(|c| c.to_json()).collect();
        ok_guided(
            serde_json::Value::Array(json_candidates),
            "Use the handle from the top candidate with sp_inspect_handle to verify, or pass the title directly to sp_get_items.",
            "Report each candidate's title and confidence. Highlight exact matches (confidence=1.0).",
        )
    }

    #[tool(description = "Resolve a free-text query to matching SharePoint files via KQL search and return ranked candidates with spx: handles. Use when the user refers to a document by approximate name or description (e.g. 'the Q4 report', 'budget spreadsheet'). Returns up to max candidates sorted by confidence.")]
    async fn sp_resolve_file(&self, Parameters(p): Parameters<ResolveQueryParams>) -> CallToolResult {
        let max = p.max.unwrap_or(5);
        let candidates = try_sp!(self.client.resolve_files(&p.query, max).await);
        let json_candidates: Vec<serde_json::Value> = candidates.iter().map(|c| c.to_json()).collect();
        ok_guided(
            serde_json::Value::Array(json_candidates),
            "Use the url field with sp_get_file or sp_download_file_by_url to access the file. Use sp_inspect_handle with the handle to fetch full metadata.",
            "Report each candidate's title, url, and confidence. For strong matches (≥0.7), offer to open or download the file.",
        )
    }

    #[tool(description = "Resolve a free-text query to matching SharePoint users or groups via the People Picker and return ranked candidates with spx: handles. Use when the user mentions a person or group by name (e.g. 'john smith', 'site owners'). Returns up to max candidates sorted by confidence.")]
    async fn sp_resolve_user_or_group(&self, Parameters(p): Parameters<ResolveQueryParams>) -> CallToolResult {
        let max = p.max.unwrap_or(5);
        let candidates = try_sp!(self.client.resolve_users_or_groups(&p.query, max).await);
        let json_candidates: Vec<serde_json::Value> = candidates.iter().map(|c| c.to_json()).collect();
        ok_guided(
            serde_json::Value::Array(json_candidates),
            "For users, pass the url (login name) to sp_get_user. For groups, pass the title to sp_get_group_members. Use sp_inspect_handle with the handle to fetch full metadata.",
            "Report each candidate's title, resource_type (user/group), and confidence.",
        )
    }

    #[tool(description = "Decode an opaque spx: resource handle and fetch the current metadata for that resource from SharePoint. Returns the resource type, original handle, and live data from the REST API. Use this to verify a handle is still valid or to refresh stale data. Supported handle types: list, list-id, file, folder, user, user-id, group, group-id, item, web.")]
    async fn sp_inspect_handle(&self, Parameters(p): Parameters<InspectHandleParams>) -> CallToolResult {
        // Surface a friendly error if the handle is obviously wrong before hitting the network
        if parse_handle(&p.handle).is_none() {
            return sp_err(format!(
                "Invalid handle '{}'. Expected format: spx:<base64>. Obtain handles from sp_resolve_* tools.",
                p.handle
            ));
        }
        let v = try_sp!(self.client.inspect_handle(&p.handle).await);
        ok_guided(
            v,
            "The data field contains the live SharePoint resource. Use the resource_type to determine which follow-up tools apply.",
            "Report the resource_type and key identifying fields (Title, Id, ServerRelativeUrl as appropriate). Note if the resource was not found.",
        )
    }

    // ── Planning and Explanation ──────────────────────────────────────────────

    #[tool(description = "Return a model-friendly schema for a SharePoint list: writable fields with type, required flag, choices, lookup info, and a plain-English value hint. Use this before sp_create_item or sp_update_item to know exactly what fields exist and what values are accepted. Pass include_read_only=true to also see system and computed fields.")]
    async fn sp_describe_list_for_model(&self, Parameters(p): Parameters<DescribeListParams>) -> CallToolResult {
        let include_ro = p.include_read_only.unwrap_or(false);
        let schema = try_sp!(self.client.describe_list(&p.list_title).await);
        ok_guided(
            schema.to_json(include_ro),
            "Pass internal_name keys and hint-compatible values to sp_validate_item_fields before writing. Use sp_preview_item_update for update safety checks.",
            "Report writable_field_count and list the required fields with their type and hint. Warn if any required field has no default.",
        )
    }

    #[tool(description = "Validate a proposed field payload against a list's schema before writing. Returns valid=true/false and a list of issues with severity (error or warning). Errors block a safe write; warnings are advisory. Set is_create=true to also catch missing required fields (use before sp_create_item).")]
    async fn sp_validate_item_fields(&self, Parameters(p): Parameters<ValidateItemFieldsParams>) -> CallToolResult {
        let map = match p.fields.as_object() {
            Some(m) => m.clone(),
            None => return sp_err("fields must be a JSON object, e.g. {\"Title\": \"My task\"}"),
        };
        let is_create = p.is_create.unwrap_or(false);
        let result = try_sp!(self.client.validate_item_fields(&p.list_title, &map, is_create).await);
        ok_guided(
            result.to_json(),
            "If valid=false, fix all error-severity issues before calling sp_create_item or sp_update_item. Warnings may be ignored for optional fields.",
            "Report valid, issue_count, and summarise each error. If valid=true, confirm the payload is safe to submit.",
        )
    }

    #[tool(description = "Fetch the current state of a list item and compute a before/after diff for proposed field changes. Returns each changed field with old and new values, a list of risks (overwriting non-null values, clearing required fields), a risk level (LOW/MEDIUM/HIGH), and confirmation_text to show the user before applying. Does not write anything.")]
    async fn sp_preview_item_update(&self, Parameters(p): Parameters<PreviewItemUpdateParams>) -> CallToolResult {
        let map = match p.proposed_fields.as_object() {
            Some(m) => m.clone(),
            None => return sp_err("proposed_fields must be a JSON object"),
        };
        let preview = try_sp!(self.client.preview_item_update(&p.list_title, p.item_id, &map).await);
        ok_guided(
            preview.to_json(),
            "Show the user the confirmation_text. If they confirm, call sp_update_item with proposed_fields as the updates payload. If risk is HIGH, summarise the risks clearly.",
            "Report field_diffs count, risk level, and any non-empty risks. Display the confirmation_text verbatim before asking the user to confirm.",
        )
    }

    #[tool(description = "Summarise all role assignments on a SharePoint list, or the site web if list_title is omitted. Returns each principal's display name, login, member type (User/SecurityGroup/SharePointGroup), and role names. Use this to understand who has access before making permission changes.")]
    async fn sp_permission_summary(&self, Parameters(p): Parameters<PermissionSummaryParams>) -> CallToolResult {
        let summary = try_sp!(self.client.get_permission_summary(p.list_title.as_deref()).await);
        ok_guided(
            summary.to_json(),
            "Use sp_explain_access with a specific login_name to check one user's effective permissions. Use sp_grant_permission or sp_remove_permission to modify access.",
            "Report resource_type, resource_title, inherits_permissions, and role_assignment_count. List each principal and their roles.",
        )
    }

    #[tool(description = "Decode a user's effective base permissions on the site web or a specific list and return named permission flags plus convenience booleans: can_read, can_write, can_delete, can_manage. Use this before granting or revoking access to understand what a user currently has.")]
    async fn sp_explain_access(&self, Parameters(p): Parameters<ExplainAccessParams>) -> CallToolResult {
        let explanation = try_sp!(self.client.explain_access(&p.login_name, p.list_title.as_deref()).await);
        ok_guided(
            explanation.to_json(),
            "If can_write=false and write access is needed, use sp_grant_permission. If can_manage=true, this user can change permissions themselves.",
            "Report can_read, can_write, can_delete, can_manage, and the note. List the key permission names.",
        )
    }

    #[tool(description = "Return a summary of recent changes to a SharePoint list: total count, counts by type (adds/updates/deletes), and the most recent change entries with timestamps and item IDs. Pass since_token from a prior response to see only new changes. Use this to detect stale data, audit recent activity, or decide whether to re-fetch items.")]
    async fn sp_changes_digest(&self, Parameters(p): Parameters<ChangesDigestParams>) -> CallToolResult {
        let max = p.max.unwrap_or(20);
        let digest = try_sp!(self.client.get_changes_digest(&p.list_title, p.since_token.as_deref(), max).await);
        ok_guided(
            digest.to_json(),
            "Save last_token to call sp_changes_digest again later for incremental updates. If total > 0 and you have cached item data, re-fetch any changed item IDs.",
            "Report total, adds, updates, deletes, and last_token. Highlight if there are recent deletes or a high change volume.",
        )
    }

    #[tool(description = "Find files in a folder or document library that have not been modified in stale_days days (default 90). Returns files sorted oldest-first with name, URL, last_modified, days_since_modified, and size_bytes. Use this to identify content that may need reviewing, archiving, or deletion.")]
    async fn sp_stale_content_report(&self, Parameters(p): Parameters<StaleContentReportParams>) -> CallToolResult {
        let stale_days = p.stale_days.unwrap_or(90);
        let max = p.max_results.unwrap_or(50);
        let files = try_sp!(self.client.stale_content_report(&p.folder_url, stale_days, max).await);
        ok_guided(
            Value::Array(files),
            "For each stale file, use sp_get_file_card to inspect metadata or sp_extract_text to review content. Consider using sp_delete_file or sp_move_file to archive.",
            "Report the count of stale files found, the oldest file's last_modified date, and total size_bytes. Offer to review or archive the top results.",
        )
    }

    // ── Custom actions — M26 ──────────────────────────────────────────────────

    #[tool(description = "List all user custom actions registered on the current web (site). Returns Id, Title, Location, ScriptSrc, ScriptBlock, Sequence, and Description. Compatible with SP 2010+.")]
    async fn sp_get_web_custom_actions(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_web_custom_actions().await);
        ok_vec(v)
    }

    #[tool(description = "List all user custom actions registered on the site collection. Site-collection actions are visible to all webs in the collection. Compatible with SP 2010+.")]
    async fn sp_get_site_custom_actions(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_site_custom_actions().await);
        ok_vec(v)
    }

    #[tool(description = "Add a user custom action to the current web. location: 'ScriptLink' (inject JS/CSS), 'CommandUI.Ribbon' (ribbon button), 'EditControlBlock' (context menu), 'ClientSideExtension.ApplicationCustomizer' (SPFx, SP 2019+/Online). Returns the new action including its Id GUID.")]
    async fn sp_add_web_custom_action(&self, Parameters(p): Parameters<AddCustomActionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.add_web_custom_action(
            &p.title, &p.location, p.description.as_deref(),
            p.sequence, p.script_src.as_deref(),
            p.script_block.as_deref(), p.command_ui_extension.as_deref()
        ).await);
        ok(v)
    }

    #[tool(description = "Delete a web-scoped custom action by its GUID (from sp_get_web_custom_actions).")]
    async fn sp_delete_web_custom_action(&self, Parameters(p): Parameters<CustomActionIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_web_custom_action(&p.action_id).await);
        ok(v)
    }

    #[tool(description = "Add a user custom action to the site collection. Site-collection actions are visible to all webs. Same parameters as sp_add_web_custom_action.")]
    async fn sp_add_site_custom_action(&self, Parameters(p): Parameters<AddCustomActionParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.add_site_custom_action(
            &p.title, &p.location, p.description.as_deref(),
            p.sequence, p.script_src.as_deref(),
            p.script_block.as_deref(), p.command_ui_extension.as_deref()
        ).await);
        ok(v)
    }

    #[tool(description = "Delete a site-collection-scoped custom action by its GUID (from sp_get_site_custom_actions).")]
    async fn sp_delete_site_custom_action(&self, Parameters(p): Parameters<CustomActionIdParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.delete_site_custom_action(&p.action_id).await);
        ok(v)
    }

    // ── Workflows — M26 ──────────────────────────────────────────────────────

    #[tool(description = "List all SP 2010 workflow templates available on the current web. Returns Id, Name, and IsDeclarative for each template. Compatible with SP 2013+.")]
    async fn sp_get_workflow_templates(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_workflow_templates().await);
        ok_vec(v)
    }

    #[tool(description = "List workflow associations on a list or library. Returns association Id (GUID needed to start workflows), Name, ListId, Enabled, and history/task list references. Compatible with SP 2013+.")]
    async fn sp_get_list_workflow_associations(&self, Parameters(p): Parameters<WorkflowAssociationsParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_list_workflow_associations(&p.list_title).await);
        ok_vec(v)
    }

    #[tool(description = "List workflow instances currently running or completed on a specific list item. Returns instance Id, Status, StatusDescription, and start time. Compatible with SP 2013+.")]
    async fn sp_get_list_item_workflow_instances(&self, Parameters(p): Parameters<WorkflowInstancesParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_list_item_workflow_instances(&p.list_title, p.item_id).await);
        ok_vec(v)
    }

    #[tool(description = "List all workflow instances across the current web. Useful for a site-wide workflow health overview. Compatible with SP 2013+.")]
    async fn sp_get_web_workflow_instances(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_web_workflow_instances().await);
        ok_vec(v)
    }

    #[tool(description = "Terminate (cancel) a running workflow instance by its GUID. The instance GUID comes from sp_get_list_item_workflow_instances. Termination cannot be undone. Compatible with SP 2013+.")]
    async fn sp_terminate_workflow_instance(&self, Parameters(p): Parameters<TerminateWorkflowParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.terminate_workflow_instance(&p.instance_id).await);
        ok(v)
    }

    #[tool(description = "Start a workflow on a list item by its association GUID. Obtain association_id from sp_get_list_workflow_associations and list_id from the same response. Compatible with SP 2013+.")]
    async fn sp_start_list_item_workflow(&self, Parameters(p): Parameters<StartWorkflowParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.start_list_item_workflow(&p.association_id, &p.list_id, p.item_id, p.params).await);
        ok(v)
    }

    // ── Analytics and compliance — M26 ────────────────────────────────────────

    #[tool(description = "Get basic usage statistics for the site collection: Bandwidth (bytes), Hits, Storage (bytes), StoragePercentageUsed, and Visits. Compatible with SP 2013+.")]
    async fn sp_get_site_usage(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_site_usage().await);
        ok(v)
    }

    #[tool(description = "Get the current audit event settings for the site collection: AuditMaskType bitmask and log trimming retention days. Flag values: 1=CheckOut, 2=CheckIn, 4=View, 8=Delete, 16=Update, 256=SecurityChange, 14575=All. Compatible with SP 2010+.")]
    async fn sp_get_audit_settings(&self) -> CallToolResult {
        let v = try_sp!(self.client.get_audit_settings().await);
        ok(v)
    }

    #[tool(description = "Update the audit event bitmask (and optionally the log trimming period) for the site collection. audit_mask is a sum of flags: 1=CheckOut, 2=CheckIn, 4=View, 8=Delete, 16=Update, 256=SecurityChange, 14575=All. trimming_days=0 means never trim. Compatible with SP 2010+.")]
    async fn sp_set_audit_settings(&self, Parameters(p): Parameters<SetAuditSettingsParams>) -> CallToolResult {
        guard_write!(self);
        let v = if let Some(days) = p.trimming_days {
            try_sp!(self.client.set_audit_settings_full(p.audit_mask, days).await)
        } else {
            try_sp!(self.client.set_audit_settings(p.audit_mask).await)
        };
        ok(v)
    }

    #[tool(description = "Declare a list item as an in-place record. The item stays in place but is locked from modification per the site's record policy. Requires the In-Place Records Management feature. Compatible with SP 2013+.")]
    async fn sp_declare_item_as_record(&self, Parameters(p): Parameters<RecordManagementParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.declare_item_as_record(&p.list_title, p.item_id).await);
        ok(v)
    }

    #[tool(description = "Undeclare an in-place record, restoring normal edit and delete permissions. Requires the In-Place Records Management feature and sufficient permissions. Compatible with SP 2013+.")]
    async fn sp_undeclare_item_from_record(&self, Parameters(p): Parameters<RecordManagementParams>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.undeclare_item_from_record(&p.list_title, p.item_id).await);
        ok(v)
    }

    #[tool(description = "Check whether a list item is declared as an in-place record. Returns ComplianceAssetId and _IsRecord fields. Compatible with SP 2013+.")]
    async fn sp_get_item_record_status(&self, Parameters(p): Parameters<RecordManagementParams>) -> CallToolResult {
        let v = try_sp!(self.client.get_item_record_status(&p.list_title, p.item_id).await);
        ok(v)
    }

    // ── Power Automate — M29 ─────────────────────────────────────────────────

    #[tool(description = "Trigger a Power Automate flow via its HTTP request trigger URL. The trigger_url is the full webhook URL from the flow's 'When an HTTP request is received' trigger card. No SharePoint authentication headers are sent — the URL is self-authenticating. payload is an optional JSON object. Returns {status, body} where status 202 means the flow was queued successfully. Blocked in read-only mode.")]
    async fn sp_trigger_flow(&self, Parameters(p): Parameters<TriggerFlowParams>) -> CallToolResult {
        guard_write!(self);
        let (status, body) = try_sp!(self.client.trigger_flow(&p.trigger_url, p.payload).await);
        ok(json!({ "status": status, "body": body }))
    }

    // ── Utility ───────────────────────────────────────────────────────────────

    #[tool(description = "Fetch the current form digest value used for write operations. Useful for debugging authentication and connectivity.")]
    async fn sp_get_digest(&self) -> CallToolResult {
        let digest = try_sp!(self.client.request_digest().await);
        ok(json!({ "digest": digest }))
    }

    #[tool(description = "Make a raw GET request to any SharePoint REST API endpoint path (relative to /_api). Useful for accessing endpoints not covered by other tools.")]
    async fn sp_raw_get(&self, Parameters(p): Parameters<RawGetParam>) -> CallToolResult {
        let v = try_sp!(self.client.get(&p.path).await);
        ok(v)
    }

    #[tool(description = "Make a raw POST request to any SharePoint REST API endpoint. Provide the path relative to /_api and a JSON body.")]
    async fn sp_raw_post(&self, Parameters(p): Parameters<RawPostParam>) -> CallToolResult {
        guard_write!(self);
        let v = try_sp!(self.client.post(&p.path, &p.body).await);
        ok(v)
    }
}

// ── ServerHandler ─────────────────────────────────────────────────────────────

#[tool_handler(router = self.tool_router)]
impl ServerHandler for SharePointServer {
    fn get_info(&self) -> ServerInfo {
        let instructions = if self.read_only {
            "SharePoint On-Premises REST API MCP server — READ-ONLY MODE. \
             All create, update, and delete operations are disabled. \
             Only read and search tools are available. \
             To enable writes, unset SHAREPOINT_READ_ONLY or set it to false. \
             Server-relative URLs follow the pattern: /sites/mysite/LibraryName/folder/file.ext"
        } else {
            "SharePoint On-Premises REST API MCP server. \
             Configure via SHAREPOINT_URL environment variable. \
             For write operations, a request digest is automatically managed. \
             Server-relative URLs follow the pattern: /sites/mysite/LibraryName/folder/file.ext"
        };
        ServerInfo::new(ServerCapabilities::builder().enable_tools().build())
            .with_server_info(Implementation::new(
                "sharepoint-mcp",
                env!("CARGO_PKG_VERSION"),
            ))
            .with_instructions(instructions)
    }
}
