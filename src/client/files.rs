use base64::{engine::general_purpose, Engine};
use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

const DEFAULT_CHUNK_SIZE: usize = 10 * 1024 * 1024; // 10 MiB

/// In-progress state for a resumable file upload session.
///
/// Obtain with [`SharePointClient::start_upload_session`], advance with
/// [`continue_upload_session`](SharePointClient::continue_upload_session),
/// and close with [`finish_upload_session`](SharePointClient::finish_upload_session).
pub struct UploadSession {
    /// Upload ID (GUID) used to correlate chunks with SharePoint.
    pub upload_id: String,
    /// Server-relative URL of the partially-uploaded file.
    pub file_url: String,
    /// Byte offset where the next chunk should begin.
    pub next_offset: u64,
}

fn new_guid() -> String {
    use std::time::{SystemTime, UNIX_EPOCH};
    let t = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_nanos() as u64;
    format!(
        "{:08x}-{:04x}-4{:03x}-{:04x}-{:012x}",
        (t >> 32) as u32,
        (t >> 16) as u16,
        (t >> 4) as u16 & 0x0fff,
        (t as u16 & 0x3fff) | 0x8000,
        t & 0x0000_ffff_ffff_ffff
    )
}

impl SharePointClient {
    // ── Folders ───────────────────────────────────────────────────────────────

    pub async fn get_folder(&self, server_relative_url: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFolderByServerRelativeUrl('{}')",
            enc(server_relative_url)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_folder_files(&self, server_relative_url: &str) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/GetFolderByServerRelativeUrl('{}')/Files",
            enc(server_relative_url)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    pub async fn get_folder_subfolders(&self, server_relative_url: &str) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/GetFolderByServerRelativeUrl('{}')/Folders",
            enc(server_relative_url)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    pub async fn create_folder(&self, server_relative_url: &str) -> SpResult<Value> {
        let body = json!({
            "__metadata": { "type": "SP.Folder" },
            "ServerRelativeUrl": server_relative_url
        });
        let v = self.post("/web/folders", &body).await?;
        Ok(unwrap_d(v))
    }

    pub async fn delete_folder(&self, server_relative_url: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFolderByServerRelativeUrl('{}')",
            enc(server_relative_url)
        );
        self.delete(&path).await
    }

    // ── Files ─────────────────────────────────────────────────────────────────

    pub async fn get_file(&self, server_relative_url: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')",
            enc(server_relative_url)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    /// Returns base64-encoded content using a server-relative URL via the /_api path
    pub async fn get_file_content(&self, server_relative_url: &str) -> SpResult<String> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/$value",
            enc(server_relative_url)
        );
        let bytes = self.get_raw(&path).await?;
        Ok(general_purpose::STANDARD.encode(&bytes))
    }

    /// Returns base64-encoded content using an absolute URL (e.g. Path from a search result)
    pub async fn get_file_content_by_absolute_url(&self, absolute_url: &str) -> SpResult<String> {
        let bytes = self.get_raw_url(absolute_url).await?;
        Ok(general_purpose::STANDARD.encode(&bytes))
    }

    /// Upload a file; data should be raw bytes
    pub async fn upload_file(
        &self,
        folder_server_relative_url: &str,
        file_name: &str,
        data: bytes::Bytes,
        overwrite: bool,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/GetFolderByServerRelativeUrl('{}')/Files/add(url='{}',overwrite={})",
            enc(folder_server_relative_url),
            enc(file_name),
            overwrite
        );
        let v = self
            .post_bytes(&path, data, "application/octet-stream")
            .await?;
        Ok(unwrap_d(v))
    }

    pub async fn delete_file(&self, server_relative_url: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')",
            enc(server_relative_url)
        );
        self.delete(&path).await
    }

    pub async fn move_file(
        &self,
        server_relative_url: &str,
        new_server_relative_url: &str,
        overwrite: bool,
    ) -> SpResult<Value> {
        // flags: 1 = overwrite
        let flags = if overwrite { 1 } else { 0 };
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/moveto(newurl='{}',flags={})",
            enc(server_relative_url),
            enc(new_server_relative_url),
            flags
        );
        self.post_no_body(&path).await
    }

    pub async fn copy_file(
        &self,
        server_relative_url: &str,
        new_server_relative_url: &str,
        overwrite: bool,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/copyto(strnewurl='{}',boverwrite={})",
            enc(server_relative_url),
            enc(new_server_relative_url),
            overwrite
        );
        self.post_no_body(&path).await
    }

    // ── Check-out / Check-in ──────────────────────────────────────────────────

    pub async fn check_out_file(&self, server_relative_url: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/checkout",
            enc(server_relative_url)
        );
        self.post_no_body(&path).await
    }

    /// checkin_type: 0 = Minor, 1 = Major, 2 = Overwrite
    pub async fn check_in_file(
        &self,
        server_relative_url: &str,
        comment: &str,
        checkin_type: u8,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/checkin(comment='{}',checkintype={})",
            enc(server_relative_url),
            enc(comment),
            checkin_type
        );
        self.post_no_body(&path).await
    }

    pub async fn undo_checkout(&self, server_relative_url: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/undocheckout",
            enc(server_relative_url)
        );
        self.post_no_body(&path).await
    }

    // ── Versions ──────────────────────────────────────────────────────────────

    pub async fn get_file_versions(&self, server_relative_url: &str) -> SpResult<Vec<Value>> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/versions",
            enc(server_relative_url)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_results(v))
    }

    pub async fn restore_file_version(&self, server_relative_url: &str, version_id: u64) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/versions/restoreByLabel(versionlabel='{}')",
            enc(server_relative_url),
            version_id
        );
        self.post_no_body(&path).await
    }

    pub async fn delete_file_version(&self, server_relative_url: &str, version_id: u64) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/versions/deleteById(vid={})",
            enc(server_relative_url),
            version_id
        );
        self.delete(&path).await
    }

    /// Delete all non-current versions of a file, keeping only the latest.
    ///
    /// Useful for reclaiming storage after a large number of revisions accumulate.
    /// **Irreversible** — deleted versions cannot be restored. Compatible with SP 2013+.
    pub async fn delete_all_file_versions(&self, server_relative_url: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/Versions/DeleteAll()",
            enc(server_relative_url)
        );
        self.post_no_body(&path).await
    }

    // ── Recycle ───────────────────────────────────────────────────────────────

    /// Move a file to the SharePoint recycle bin. Returns the recycle bin item GUID.
    pub async fn recycle_file(&self, server_relative_url: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/recycle()",
            enc(server_relative_url)
        );
        self.post_no_body(&path).await
    }

    /// Move a folder and all its contents to the recycle bin. Returns the recycle bin item GUID.
    pub async fn recycle_folder(&self, server_relative_url: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFolderByServerRelativeUrl('{}')/recycle()",
            enc(server_relative_url)
        );
        self.post_no_body(&path).await
    }

    // ── Content approval ──────────────────────────────────────────────────────

    /// Publish a file (minor → major version). Requires versioning enabled on the library.
    pub async fn publish_file(&self, server_relative_url: &str, comment: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/publish(comment='{}')",
            enc(server_relative_url),
            enc(comment)
        );
        self.post_no_body(&path).await
    }

    /// Unpublish a file back to draft state.
    pub async fn unpublish_file(&self, server_relative_url: &str, comment: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/unpublish(comment='{}')",
            enc(server_relative_url),
            enc(comment)
        );
        self.post_no_body(&path).await
    }

    /// Approve a file pending content approval.
    pub async fn approve_file(&self, server_relative_url: &str, comment: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/approve(comment='{}')",
            enc(server_relative_url),
            enc(comment)
        );
        self.post_no_body(&path).await
    }

    /// Deny a file pending content approval, keeping it in pending state.
    pub async fn deny_file(&self, server_relative_url: &str, comment: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/deny(comment='{}')",
            enc(server_relative_url),
            enc(comment)
        );
        self.post_no_body(&path).await
    }

    // ── Recursive listing ─────────────────────────────────────────────────────

    /// Recursively list all files in a folder and every subfolder.
    ///
    /// Traverses the folder tree breadth-first and returns a flat list of all file
    /// metadata objects. Each object includes `ServerRelativeUrl` and `Name`.
    pub async fn get_folder_files_recursive(&self, server_relative_url: &str) -> SpResult<Vec<Value>> {
        let mut all_files = Vec::new();
        let mut queue = vec![server_relative_url.to_string()];
        while let Some(folder) = queue.pop() {
            let files = self.get_folder_files(&folder).await?;
            all_files.extend(files);
            let subfolders = self.get_folder_subfolders(&folder).await?;
            for sub in subfolders {
                if let Some(url) = sub.get("ServerRelativeUrl").and_then(Value::as_str) {
                    queue.push(url.to_string());
                }
            }
        }
        Ok(all_files)
    }

    // ── WOPI ──────────────────────────────────────────────────────────────────

    /// Construct the WopiFrame URL for opening a file in Office Online Server.
    ///
    /// `action` should be `"view"`, `"edit"`, or `"mobileview"`.
    /// Uses the `_layouts/15/WopiFrame.aspx` endpoint supported by SharePoint
    /// on-premises with an Office Online Server integration.
    pub fn wopi_frame_url(&self, server_relative_url: &str, action: &str) -> String {
        let encoded = server_relative_url.replace(' ', "%20");
        format!(
            "{}/_layouts/15/WopiFrame.aspx?sourcedoc={}&action={}",
            self.config.site_url.trim_end_matches('/'),
            encoded,
            action
        )
    }

    // ── Chunked upload ────────────────────────────────────────────────────────

    /// Begin a resumable upload session for large files.
    ///
    /// Creates a 0-byte placeholder at `{folder_url}/{file_name}` and opens a
    /// SharePoint upload session. Send chunks with
    /// [`continue_upload_session`](Self::continue_upload_session) and finalise with
    /// [`finish_upload_session`](Self::finish_upload_session). For an automatic
    /// wrapper see [`upload_file_chunked`](Self::upload_file_chunked).
    pub async fn start_upload_session(
        &self,
        folder_url: &str,
        file_name: &str,
    ) -> SpResult<UploadSession> {
        let add_path = format!(
            "/web/GetFolderByServerRelativeUrl('{}')/Files/add(url='{}',overwrite=true)",
            enc(folder_url),
            enc(file_name)
        );
        self.post_bytes(&add_path, bytes::Bytes::new(), "application/octet-stream").await?;

        let file_url = format!("{}/{}", folder_url.trim_end_matches('/'), file_name);
        let upload_id = new_guid();
        let start_path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/startupload(uploadId=guid'{}')",
            enc(&file_url),
            upload_id
        );
        self.post_no_body(&start_path).await?;

        Ok(UploadSession { upload_id, file_url, next_offset: 0 })
    }

    /// Send a non-final chunk to an in-progress upload session.
    pub async fn continue_upload_session(
        &self,
        session: &mut UploadSession,
        chunk: bytes::Bytes,
    ) -> SpResult<()> {
        let len = chunk.len() as u64;
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/continueupload(uploadId=guid'{}',fileOffset={})",
            enc(&session.file_url),
            session.upload_id,
            session.next_offset,
        );
        self.post_bytes(&path, chunk, "application/octet-stream").await?;
        session.next_offset += len;
        Ok(())
    }

    /// Send the final chunk and complete the upload. Returns the uploaded file's metadata.
    pub async fn finish_upload_session(
        &self,
        session: UploadSession,
        last_chunk: bytes::Bytes,
    ) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/finishupload(uploadId=guid'{}',fileOffset={})",
            enc(&session.file_url),
            session.upload_id,
            session.next_offset,
        );
        let v = self.post_bytes(&path, last_chunk, "application/octet-stream").await?;
        Ok(unwrap_d(v))
    }

    /// Upload any size file using chunked sessions automatically.
    ///
    /// Files whose size is ≤ `chunk_size` use a single request (same as
    /// [`upload_file`](Self::upload_file)). Larger files are split and uploaded via
    /// `startupload` / `continueupload` / `finishupload`. `chunk_size` defaults to
    /// 10 MiB when `None`.
    pub async fn upload_file_chunked(
        &self,
        folder_url: &str,
        file_name: &str,
        data: bytes::Bytes,
        overwrite: bool,
        chunk_size: Option<usize>,
    ) -> SpResult<Value> {
        let chunk_sz = chunk_size.unwrap_or(DEFAULT_CHUNK_SIZE);
        if data.len() <= chunk_sz {
            return self.upload_file(folder_url, file_name, data, overwrite).await;
        }
        let mut session = self.start_upload_session(folder_url, file_name).await?;
        let mut offset = 0usize;
        while offset + chunk_sz < data.len() {
            let chunk = data.slice(offset..offset + chunk_sz);
            self.continue_upload_session(&mut session, chunk).await?;
            offset += chunk_sz;
        }
        self.finish_upload_session(session, data.slice(offset..)).await
    }

    // ── ResourcePath APIs (filenames with % and #) ────────────────────────────

    /// Get file metadata using the `GetByServerRelativePath` endpoint.
    ///
    /// Use this instead of [`get_file`](Self::get_file) when the file name or
    /// folder contains `%`, `#`, or other characters that are percent-encoded in
    /// the standard `GetByServerRelativeUrl` endpoint and cause a 404 on some
    /// SharePoint versions.  `decoded_url` should be the unencoded server-relative
    /// path, e.g. `/sites/test/docs/Q4 #summary.docx`.
    pub async fn get_file_by_resource_path(&self, decoded_url: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativePath(decodedUrl='{}')",
            enc(decoded_url)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    /// Get folder metadata using the `GetByServerRelativePath` endpoint.
    ///
    /// Use this instead of [`get_folder`](Self::get_folder) when the folder name
    /// contains `%`, `#`, or other special characters.
    pub async fn get_folder_by_resource_path(&self, decoded_url: &str) -> SpResult<Value> {
        let path = format!(
            "/web/GetFolderByServerRelativePath(decodedUrl='{}')",
            enc(decoded_url)
        );
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    // ── Download to local filesystem ──────────────────────────────────────────

    /// Download a file by its server-relative URL and write it to a local path.
    ///
    /// Parent directories are created automatically. Returns the number of bytes
    /// written. The path must be writable by the process.
    pub async fn download_file_to_path(
        &self,
        file_server_relative_url: &str,
        local_path: &str,
    ) -> SpResult<u64> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/$value",
            enc(file_server_relative_url)
        );
        let bytes = self.get_raw(&path).await?;
        let len = bytes.len() as u64;
        let lp = std::path::Path::new(local_path);
        if let Some(parent) = lp.parent() {
            std::fs::create_dir_all(parent).map_err(|e| {
                crate::error::SpError::sp(format!("Cannot create dir '{}': {}", parent.display(), e))
            })?;
        }
        std::fs::write(lp, &bytes).map_err(|e| {
            crate::error::SpError::sp(format!("Cannot write '{}': {}", local_path, e))
        })?;
        Ok(len)
    }

    /// Download all files in a folder (recursively) to a local directory.
    ///
    /// Mirrors the folder structure under `local_dir`. Returns a list of
    /// local paths written. Errors per file are captured as strings in the
    /// returned list rather than aborting the whole download.
    pub async fn download_folder_to_directory(
        &self,
        folder_server_relative_url: &str,
        local_dir: &str,
    ) -> SpResult<Vec<String>> {
        let files = self.get_folder_files_recursive(folder_server_relative_url).await?;
        let base = folder_server_relative_url.trim_end_matches('/');
        let mut results = Vec::new();
        for file in &files {
            let file_url = match file["ServerRelativeUrl"].as_str() {
                Some(u) => u,
                None => continue,
            };
            let rel = file_url
                .strip_prefix(base)
                .unwrap_or(file_url)
                .trim_start_matches('/');
            let local_path = format!("{}/{}", local_dir.trim_end_matches('/'), rel);
            match self.download_file_to_path(file_url, &local_path).await {
                Ok(n) => results.push(format!("OK ({} bytes): {}", n, local_path)),
                Err(e) => results.push(format!("ERROR: {} — {}", local_path, e)),
            }
        }
        Ok(results)
    }

    // ── File binary content update ($value) ───────────────────────────────────

    /// Replace a file's binary content via the `$value` PUT endpoint.
    ///
    /// Updates the file bytes in-place.  If versioning is enabled on the library
    /// a new minor version is created.  File metadata (title, author, etc.) is
    /// not affected.  The caller must base64-decode the content before passing it.
    ///
    /// Use [`upload_file`](Self::upload_file) instead when creating a new file or
    /// when you want to overwrite the file entry entirely.
    pub async fn update_file_binary(&self, server_relative_url: &str, data: bytes::Bytes) -> SpResult<Value> {
        let path = format!(
            "/web/GetFileByServerRelativeUrl('{}')/$value",
            enc(server_relative_url)
        );
        self.put_bytes(&path, data, "application/octet-stream").await
    }
}

fn enc(s: &str) -> String {
    s.replace('\'', "''")
}

#[cfg(test)]
mod tests {
    use super::*;
    use wiremock::{Mock, MockServer, ResponseTemplate};
    use wiremock::matchers::{method, path};

    fn cfg(base: &str) -> crate::config::Config {
        crate::config::Config {
            site_url: base.trim_end_matches('/').to_string(),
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
    async fn get_file_returns_metadata() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/GetFileByServerRelativeUrl('/sites/test/docs/file.txt')"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"Name": "file.txt", "Length": "1234", "ServerRelativeUrl": "/sites/test/docs/file.txt"}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let v = client.get_file("/sites/test/docs/file.txt").await.unwrap();
        assert_eq!(v["Name"], "file.txt");
        assert_eq!(v["Length"], "1234");
    }

    #[tokio::test]
    async fn get_file_content_returns_base64() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/GetFileByServerRelativeUrl('/sites/test/docs/hello.txt')/$value"))
            .respond_with(ResponseTemplate::new(200).set_body_bytes(b"hello world".to_vec()))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let b64 = client.get_file_content("/sites/test/docs/hello.txt").await.unwrap();
        let decoded = base64::engine::general_purpose::STANDARD.decode(&b64).unwrap();
        assert_eq!(decoded, b"hello world");
    }

    #[tokio::test]
    async fn get_folder_files_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/GetFolderByServerRelativeUrl('/sites/test/docs')/Files"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"results": [
                    {"Name": "a.txt", "ServerRelativeUrl": "/sites/test/docs/a.txt"},
                    {"Name": "b.txt", "ServerRelativeUrl": "/sites/test/docs/b.txt"}
                ]}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let files = client.get_folder_files("/sites/test/docs").await.unwrap();
        assert_eq!(files.len(), 2);
        assert_eq!(files[0]["Name"], "a.txt");
    }

    #[tokio::test]
    async fn get_file_versions_returns_vec() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/_api/web/GetFileByServerRelativeUrl('/sites/test/docs/report.docx')/versions"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"results": [
                    {"ID": 512, "VersionLabel": "1.0"},
                    {"ID": 1024, "VersionLabel": "2.0"}
                ]}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let versions = client.get_file_versions("/sites/test/docs/report.docx").await.unwrap();
        assert_eq!(versions.len(), 2);
        assert_eq!(versions[1]["VersionLabel"], "2.0");
    }

    #[tokio::test]
    async fn get_file_content_by_absolute_url_returns_base64() {
        let server = MockServer::start().await;
        Mock::given(method("GET"))
            .and(path("/sites/test/docs/readme.txt"))
            .respond_with(ResponseTemplate::new(200).set_body_bytes(b"readme content".to_vec()))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let abs_url = format!("{}/sites/test/docs/readme.txt", server.uri());
        let b64 = client.get_file_content_by_absolute_url(&abs_url).await.unwrap();
        let decoded = base64::engine::general_purpose::STANDARD.decode(&b64).unwrap();
        assert_eq!(decoded, b"readme content");
    }

    #[tokio::test]
    async fn recycle_file_calls_recycle_endpoint() {
        let server = MockServer::start().await;
        // recycle is a POST that needs a digest
        Mock::given(method("POST"))
            .and(path("/_api/contextinfo"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"GetContextWebInformation": {"FormDigestValue": "d1"}}
            })))
            .mount(&server).await;
        Mock::given(method("POST"))
            .and(path("/_api/web/GetFileByServerRelativeUrl('/sites/test/docs/file.txt')/recycle()"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"Recycle": "guid-1234"}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let v = client.recycle_file("/sites/test/docs/file.txt").await.unwrap();
        assert!(!v.is_null());
    }

    #[tokio::test]
    async fn get_folder_files_recursive_traverses_subfolders() {
        let server = MockServer::start().await;
        // Root files
        Mock::given(method("GET"))
            .and(path("/_api/web/GetFolderByServerRelativeUrl('/docs')/Files"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"results": [{"Name": "root.txt", "ServerRelativeUrl": "/docs/root.txt"}]}
            })))
            .mount(&server).await;
        // Root subfolders
        Mock::given(method("GET"))
            .and(path("/_api/web/GetFolderByServerRelativeUrl('/docs')/Folders"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"results": [{"Name": "sub", "ServerRelativeUrl": "/docs/sub"}]}
            })))
            .mount(&server).await;
        // Subfolder files
        Mock::given(method("GET"))
            .and(path("/_api/web/GetFolderByServerRelativeUrl('/docs/sub')/Files"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"results": [{"Name": "child.txt", "ServerRelativeUrl": "/docs/sub/child.txt"}]}
            })))
            .mount(&server).await;
        // Subfolder has no further subfolders
        Mock::given(method("GET"))
            .and(path("/_api/web/GetFolderByServerRelativeUrl('/docs/sub')/Folders"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({"d": {"results": []}})))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let files = client.get_folder_files_recursive("/docs").await.unwrap();
        assert_eq!(files.len(), 2);
        let names: Vec<&str> = files.iter()
            .filter_map(|f| f.get("Name").and_then(|v| v.as_str()))
            .collect();
        assert!(names.contains(&"root.txt"));
        assert!(names.contains(&"child.txt"));
    }

    #[test]
    fn wopi_frame_url_view() {
        let cfg = crate::config::Config {
            site_url: "http://sp.example.com/sites/test".into(),
            auth: crate::config::AuthMode::None,
            tls_accept_invalid: false,
            timeout_secs: 5,
            read_only: false,
            max_retries: 0,
            max_concurrent: 0,
            audit_log: false,
        max_connections: 0,
        keep_alive_secs: 90,
        };
        let client = SharePointClient::new(cfg).unwrap();
        let url = client.wopi_frame_url("/sites/test/docs/report.docx", "view");
        assert!(url.contains("WopiFrame.aspx"));
        assert!(url.contains("action=view"));
        assert!(url.contains("report.docx"));
    }

    #[test]
    fn new_guid_looks_like_uuid() {
        let g = new_guid();
        let parts: Vec<&str> = g.split('-').collect();
        assert_eq!(parts.len(), 5);
        assert_eq!(parts[0].len(), 8);
        assert_eq!(parts[1].len(), 4);
        assert_eq!(parts[2].len(), 4);
        assert_eq!(parts[3].len(), 4);
        assert_eq!(parts[4].len(), 12);
        // Version 4 indicator
        assert!(parts[2].starts_with('4'));
    }

    #[tokio::test]
    async fn get_file_by_resource_path_uses_decoded_url_endpoint() {
        let server = MockServer::start().await;
        // Test verifies the GetByServerRelativePath endpoint is called (not GetByServerRelativeUrl).
        // The decodedUrl path is kept simple here; in production it may contain '#' or '%' which
        // SharePoint decodes server-side after reqwest percent-encodes them in transit.
        Mock::given(method("GET"))
            .and(path("/_api/web/GetFileByServerRelativePath(decodedUrl='/sites/test/docs/report.docx')"))
            .respond_with(ResponseTemplate::new(200).set_body_json(serde_json::json!({
                "d": {"Name": "report.docx", "Length": "2048"}
            })))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let v = client.get_file_by_resource_path("/sites/test/docs/report.docx").await.unwrap();
        assert_eq!(v["Name"], "report.docx");
    }
}
