/// Inspect and manage permissions on a SharePoint list.
///
/// Shows current role assignments, breaks inheritance, and grants a user Contribute access.
///
/// Run with:
///   SHAREPOINT_URL=http://sp.company.com/sites/mysite \
///   SHAREPOINT_USERNAME=DOMAIN\\admin \
///   SHAREPOINT_PASSWORD=secret \
///   cargo run --example manage_permissions -- "My List" "DOMAIN\\targetuser"

use sharepoint_mcp::{Config, SharePointClient};

#[tokio::main]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let list_title = std::env::args().nth(1).unwrap_or_else(|| "Tasks".into());
    let login_name = std::env::args().nth(2);

    let client = SharePointClient::new(Config::from_env()?)?;

    // Show all available permission levels
    println!("Available permission levels:");
    let role_defs = client.get_role_definitions().await?;
    for rd in &role_defs {
        let id = rd["Id"].as_u64().unwrap_or(0);
        let name = rd["Name"].as_str().unwrap_or("");
        println!("  [{id}] {name}");
    }
    println!();

    // Show current permissions on the list
    println!("Current permissions on '{list_title}':");
    let assignments = client.get_list_role_assignments(&list_title).await?;
    if assignments.is_empty() {
        println!("  (inheriting from parent)");
    }
    for a in &assignments {
        let member = a.pointer("/Member/Title").and_then(|v| v.as_str()).unwrap_or("?");
        println!("  {member}");
    }
    println!();

    // Optionally grant a user Contribute access
    if let Some(login) = login_name {
        println!("Ensuring user '{login}' exists on site...");
        let user = client.ensure_user(&login).await?;
        let user_id = user["Id"].as_u64()
            .ok_or("User ID not found in response")?;
        println!("  User ID: {user_id}");

        // Find the Contribute role definition ID
        let contribute_id = role_defs.iter()
            .find(|rd| rd["Name"].as_str() == Some("Contribute"))
            .and_then(|rd| rd["Id"].as_u64())
            .ok_or("Contribute permission level not found")?;

        // Break inheritance (copies existing assignments) then grant access
        println!("Breaking permission inheritance on '{list_title}'...");
        client.break_list_inheritance(&list_title, true, false).await?;

        println!("Granting Contribute to user {user_id} on '{list_title}'...");
        client.add_list_role_assignment(&list_title, user_id, contribute_id).await?;

        println!("Done. '{login}' now has Contribute access to '{list_title}'.");
    }

    Ok(())
}
