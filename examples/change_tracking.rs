/// Example: incremental change tracking for a document library.
///
/// This demonstrates a polling loop that uses SharePoint's GetChanges API
/// to detect file additions, updates, and deletions since the last check.
///
/// Run with:
///   SHAREPOINT_URL=https://sharepoint.example.com/sites/mysite \
///   SHAREPOINT_BEARER=<token> \
///   cargo run --example change_tracking
use sharepoint_mcp::{client::changes::ChangeQuery, Config, SharePointClient};

#[tokio::main]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let config = Config::from_env()?;
    let client = SharePointClient::new(config)?;

    let list_title = "Documents";

    // First call: no token → retrieve all recorded changes.
    let q = ChangeQuery::default();
    let changes = client.get_list_changes(list_title, &q).await?;

    println!("Initial sync: {} change(s) found", changes.len());

    // The last change token is the resume point for the next poll.
    let last_token = changes
        .last()
        .and_then(|c| c.pointer("/ChangeToken/StringValue"))
        .and_then(|v| v.as_str())
        .map(String::from);

    for change in &changes {
        let change_type = change["ChangeType"].as_u64().unwrap_or(0);
        let item_id = change["ItemId"].as_u64();
        println!(
            "  ChangeType={} ItemId={:?}",
            change_type, item_id
        );
    }

    // Second call: resume from the token — only new changes since last poll.
    if let Some(ref token) = last_token {
        println!("\nPolling for changes since last token...");
        let q2 = ChangeQuery {
            change_token_start: Some(token),
            ..ChangeQuery::default()
        };
        let new_changes = client.get_list_changes(list_title, &q2).await?;
        println!("{} new change(s) since last poll", new_changes.len());
    }

    Ok(())
}
