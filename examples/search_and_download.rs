/// Search SharePoint for documents matching a query, then download the first result.
///
/// Run with:
///   SHAREPOINT_URL=http://sp.company.com/sites/mysite \
///   SHAREPOINT_USERNAME=DOMAIN\\user \
///   SHAREPOINT_PASSWORD=secret \
///   cargo run --example search_and_download -- "budget report"

use base64::Engine as _;
use sharepoint_mcp::{Config, SharePointClient};
use sharepoint_mcp::client::search::SearchQuery;

#[tokio::main]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let query = std::env::args().nth(1).unwrap_or_else(|| "ContentType:Document".into());

    let client = SharePointClient::new(Config::from_env()?)?;

    println!("Searching for: {query}");

    let results = client.search(SearchQuery {
        querytext: &query,
        select_properties: Some("Title,Path,LastModifiedTime,FileExtension,Author"),
        row_limit: Some(10),
        start_row: None,
        source_id: None,
        sort_list: Some("LastModifiedTime:descending"),
        refiners: None,
        refinement_filters: None,
    }).await?;

    let rows = results
        .pointer("/PrimaryQueryResult/RelevantResults/Table/Rows/results")
        .and_then(|v| v.as_array())
        .map(|a| a.as_slice())
        .unwrap_or(&[]);

    println!("Found {} result(s)\n", rows.len());

    for row in rows {
        let cells = row
            .pointer("/Cells/results")
            .and_then(|v| v.as_array())
            .map(|a| a.as_slice())
            .unwrap_or(&[]);

        let get = |key: &str| -> &str {
            cells.iter()
                .find(|c| c["Key"].as_str() == Some(key))
                .and_then(|c| c["Value"].as_str())
                .unwrap_or("")
        };

        println!("  Title:    {}", get("Title"));
        println!("  Path:     {}", get("Path"));
        println!("  Modified: {}", get("LastModifiedTime"));
        println!("  Author:   {}", get("Author"));
        println!();
    }

    // Download the first result if one exists
    if let Some(first) = rows.first() {
        let cells = first
            .pointer("/Cells/results")
            .and_then(|v| v.as_array())
            .map(|a| a.as_slice())
            .unwrap_or(&[]);

        let path = cells.iter()
            .find(|c| c["Key"].as_str() == Some("Path"))
            .and_then(|c| c["Value"].as_str())
            .unwrap_or("");

        if !path.is_empty() {
            println!("Downloading first result from: {path}");
            let b64 = client.get_file_content_by_absolute_url(path).await?;
            let decoded = base64::engine::general_purpose::STANDARD.decode(&b64)?;
            println!("Downloaded {} bytes", decoded.len());
        }
    }

    Ok(())
}
