/// Connect to SharePoint, list all document libraries, then query items from a named list.
///
/// Run with:
///   SHAREPOINT_URL=http://sp.company.com/sites/mysite \
///   SHAREPOINT_USERNAME=DOMAIN\\user \
///   SHAREPOINT_PASSWORD=secret \
///   cargo run --example list_items -- Tasks "Status eq 'Active'"

use sharepoint_mcp::{Config, SharePointClient};
use sharepoint_mcp::client::items::ItemQuery;

#[tokio::main]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let list_title = std::env::args().nth(1).unwrap_or_else(|| "Tasks".into());
    let filter = std::env::args().nth(2);

    let client = SharePointClient::new(Config::from_env()?)?;

    // List all lists on the site
    println!("Lists on this site:");
    let lists = client.get_lists().await?;
    for list in &lists {
        let title = list["Title"].as_str().unwrap_or("(untitled)");
        let count = list["ItemCount"].as_u64().unwrap_or(0);
        println!("  {title} ({count} items)");
    }
    println!();

    // Query items from the target list
    println!("Items in '{list_title}'{}:",
        filter.as_deref().map(|f| format!(" where {f}")).unwrap_or_default());

    let items = client.get_items(&list_title, ItemQuery {
        filter: filter.as_deref(),
        select: Some("ID,Title,Created,Modified,Author"),
        expand: Some("Author"),
        orderby: Some("Modified desc"),
        top: Some(20),
        skip: None,
        skiptoken: None,
    }).await?;

    if items.is_empty() {
        println!("  (no items found)");
    }

    for item in &items {
        let id = item["ID"].as_u64().unwrap_or(0);
        let title = item["Title"].as_str().unwrap_or("(no title)");
        let modified = item["Modified"].as_str().unwrap_or("");
        let author = item.pointer("/Author/Title")
            .and_then(|v| v.as_str())
            .unwrap_or("");
        println!("  [{id}] {title}  —  {modified}  by {author}");
    }

    println!("\nTotal: {} item(s)", items.len());

    Ok(())
}
