/// Upload a local file to a SharePoint document library folder.
///
/// Run with:
///   SHAREPOINT_URL=http://sp.company.com/sites/mysite \
///   SHAREPOINT_USERNAME=DOMAIN\\user \
///   SHAREPOINT_PASSWORD=secret \
///   cargo run --example upload_file -- /local/path/report.pdf "/sites/mysite/Shared Documents"

use sharepoint_mcp::{Config, SharePointClient};

#[tokio::main]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let local_path = std::env::args().nth(1)
        .unwrap_or_else(|| "README.md".into());
    let sp_folder = std::env::args().nth(2)
        .unwrap_or_else(|| "/sites/mysite/Shared Documents".into());

    let file_name = std::path::Path::new(&local_path)
        .file_name()
        .and_then(|n| n.to_str())
        .unwrap_or("upload");

    let data = std::fs::read(&local_path)
        .map_err(|e| format!("Cannot read {local_path}: {e}"))?;
    let size = data.len();

    let client = SharePointClient::new(Config::from_env()?)?;

    println!("Uploading '{file_name}' ({size} bytes) → {sp_folder}/");

    let result = client.upload_file(
        &sp_folder,
        file_name,
        bytes::Bytes::from(data),
        true,  // overwrite if exists
    ).await?;

    let server_url = result["ServerRelativeUrl"].as_str().unwrap_or("");
    let etag = result["ETag"].as_str().unwrap_or("");
    println!("Upload complete.");
    println!("  Server URL: {server_url}");
    println!("  ETag:       {etag}");

    // Verify by reading back the metadata
    let meta = client.get_file(server_url).await?;
    let length = meta["Length"].as_str().unwrap_or("?");
    println!("  Verified:   {length} bytes on server");

    Ok(())
}
