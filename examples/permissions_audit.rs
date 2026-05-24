//! Site-wide permissions audit — prints a role assignment report for every list.
//!
//! Run with:
//!   SHAREPOINT_URL=http://sp/sites/mysite \
//!   SHAREPOINT_AUTH=basic \
//!   SHAREPOINT_USERNAME="DOMAIN\\user" \
//!   SHAREPOINT_PASSWORD=secret \
//!   cargo run --example permissions_audit

use sharepoint_mcp::{Config, SharePointClient};

#[tokio::main]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let client = SharePointClient::new(Config::from_env()?)?;

    println!("Fetching lists …");
    let lists = client.get_lists().await?;

    let col_list = 40usize;
    let col_id   = 10usize;
    let col_name = 32usize;
    let col_role = 40usize;

    println!(
        "{:<col_list$} {:<col_id$} {:<col_name$} {}",
        "List", "PrincipalId", "Principal Name", "Role Definitions",
        col_list = col_list, col_id = col_id, col_name = col_name,
    );
    println!("{}", "-".repeat(col_list + col_id + col_name + col_role + 3));

    let mut total_lists = 0usize;
    let mut skipped = 0usize;

    for list in &lists {
        let title = list["Title"].as_str().unwrap_or("<untitled>");
        let hidden = list["Hidden"].as_bool().unwrap_or(false);
        if hidden { continue; }
        total_lists += 1;

        let assignments = match client.get_list_role_assignments(title).await {
            Ok(a) => a,
            Err(e) => {
                eprintln!("  [skip] '{}': {}", title, e);
                skipped += 1;
                continue;
            }
        };

        if assignments.is_empty() {
            println!("{:<col_list$} (inherits permissions)", title, col_list = col_list);
            continue;
        }

        for ra in &assignments {
            let principal_id = ra["PrincipalId"].as_u64().unwrap_or(0);
            let principal_name = ra
                .pointer("/Member/Title")
                .and_then(|v| v.as_str())
                .unwrap_or("?");
            let role_defs = ra
                .pointer("/RoleDefinitionBindings/results")
                .and_then(|v| v.as_array())
                .map(|arr| {
                    arr.iter()
                        .filter_map(|rd| rd["Name"].as_str())
                        .collect::<Vec<_>>()
                        .join(", ")
                })
                .unwrap_or_default();

            println!(
                "{:<col_list$} {:<col_id$} {:<col_name$} {}",
                title, principal_id, principal_name, role_defs,
                col_list = col_list, col_id = col_id, col_name = col_name,
            );
        }
    }

    println!();
    println!(
        "Audited {} lists ({} skipped due to permission errors).",
        total_lists, skipped
    );

    Ok(())
}
