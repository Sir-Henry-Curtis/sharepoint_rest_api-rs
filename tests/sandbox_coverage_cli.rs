use std::future::Future;
use std::pin::Pin;

use bytes::Bytes;
use serde_json::{json, Value};
use sharepoint_mcp::client::batch::BatchBuilder;
use sharepoint_mcp::client::cards::is_text_extractable;
use sharepoint_mcp::client::changes::ChangeQuery;
use sharepoint_mcp::client::items::{CamlQuery, ItemQuery};
use sharepoint_mcp::client::resolver::{make_handle, make_handle2, parse_handle, similarity};
use sharepoint_mcp::client::search::{normalize_search_rows, SearchQuery};
use sharepoint_mcp::client::{unwrap_d, unwrap_results};
use sharepoint_mcp::odata_validator::{
    validate_expand, validate_filter, validate_odata_params, validate_orderby, validate_select,
};
use sharepoint_mcp::{Config, SharePointClient, SpResult};

type CaseResult = Result<(), String>;
type CaseFuture<'a> = Pin<Box<dyn Future<Output = CaseResult> + Send + 'a>>;
type CaseFn = for<'a> fn(&'a Ctx) -> CaseFuture<'a>;

struct Case {
    name: &'static str,
    destructive: bool,
    admin: bool,
    optional: bool,
    run: CaseFn,
}

struct Ctx {
    client: SharePointClient,
    list_title: String,
    folder_url: String,
    file_url: String,
    absolute_file_url: String,
    user_login: String,
    group_name: String,
}

#[tokio::main]
async fn main() {
    let args: Vec<String> = std::env::args().collect();
    if has(&args, "--help") || has(&args, "-h") {
        print_help();
        return;
    }

    let cases = cases();
    if has(&args, "--list") {
        for case in &cases {
            println!("{}", case.name);
        }
        return;
    }

    let destructive = has(&args, "--destructive");
    let admin = has(&args, "--admin");
    let optional = has(&args, "--optional");
    let filter = value_after(&args, "--case");

    let config = match Config::from_env() {
        Ok(config) => config,
        Err(err) => {
            eprintln!("configuration error: {err}");
            std::process::exit(2);
        }
    };
    let site_url = config.site_url.clone();
    let client = match SharePointClient::new(config) {
        Ok(client) => client,
        Err(err) => {
            eprintln!("client error: {err}");
            std::process::exit(2);
        }
    };

    let ctx = Ctx {
        client,
        list_title: env("SP_TEST_LIST_TITLE", "Tasks"),
        folder_url: env("SP_TEST_FOLDER_URL", "/Shared Documents"),
        file_url: env("SP_TEST_FILE_URL", "/Shared Documents/sandbox.txt"),
        absolute_file_url: env(
            "SP_TEST_ABSOLUTE_FILE_URL",
            &(site_url + "/Shared%20Documents/sandbox.txt"),
        ),
        user_login: env(
            "SP_TEST_USER_LOGIN",
            "i:0#.f|membership|sandbox@example.com",
        ),
        group_name: env("SP_TEST_GROUP_NAME", "Members"),
    };

    let mut passed = 0usize;
    let mut failed = 0usize;
    let mut skipped = 0usize;

    for case in cases {
        if let Some(filter) = filter {
            if !case.name.contains(filter) {
                continue;
            }
        }
        if case.destructive && !destructive {
            println!("SKIP {} (requires --destructive)", case.name);
            skipped += 1;
            continue;
        }
        if case.admin && !admin {
            println!("SKIP {} (requires --admin)", case.name);
            skipped += 1;
            continue;
        }
        if case.optional && !optional {
            println!("SKIP {} (requires --optional)", case.name);
            skipped += 1;
            continue;
        }

        print!("RUN  {} ... ", case.name);
        match (case.run)(&ctx).await {
            Ok(()) => {
                println!("ok");
                passed += 1;
            }
            Err(err) => {
                println!("FAILED");
                eprintln!("  {err}");
                failed += 1;
            }
        }
    }

    println!();
    println!("sandbox coverage result: {passed} passed; {failed} failed; {skipped} skipped");
    if failed > 0 {
        std::process::exit(1);
    }
}

fn cases() -> Vec<Case> {
    vec![
        c(
            "pure.odata_validator",
            false,
            false,
            false,
            pure_odata_validator,
        ),
        c(
            "pure.unwrap_helpers",
            false,
            false,
            false,
            pure_unwrap_helpers,
        ),
        c(
            "pure.search_normalizer",
            false,
            false,
            false,
            pure_search_normalizer,
        ),
        c(
            "pure.resolver_helpers",
            false,
            false,
            false,
            pure_resolver_helpers,
        ),
        c("pure.card_helpers", false, false, false, pure_card_helpers),
        c("http.core.get", false, false, false, core_get),
        c("http.core.query", false, false, false, core_query),
        c("http.core.raw", false, false, false, core_raw),
        c("http.core.parallel", false, false, false, core_parallel),
        c("http.core.digest", false, false, false, core_digest),
        c("sites.web", false, false, false, sites_web),
        c("sites.metadata", false, false, false, sites_metadata),
        c("lists.read", false, false, false, lists_read),
        c("items.read", false, false, false, items_read),
        c("items.caml", false, false, false, items_caml),
        c(
            "builder.list_query",
            false,
            false,
            false,
            builder_list_query,
        ),
        c("files.read", false, false, false, files_read),
        c("users.read", false, false, false, users_read),
        c("permissions.read", false, false, false, permissions_read),
        c("views.read", false, false, false, views_read),
        c("search.read", false, false, false, search_read),
        c("changes.read", false, false, false, changes_read),
        c("batch.read", false, false, true, batch_read),
        c("features.read", false, false, true, features_read),
        c("navigation.read", false, false, true, navigation_read),
        c("recyclebin.read", false, false, true, recyclebin_read),
        c("profiles.read", false, false, true, profiles_read),
        c("pages.read", false, false, true, pages_read),
        c("hubsites.read", false, false, true, hubsites_read),
        c("workflows.read", false, false, true, workflows_read),
        c("taxonomy.read", false, false, true, taxonomy_read),
        c("analytics.read", false, false, true, analytics_read),
        c("customactions.read", false, false, true, customactions_read),
        c("events.read", false, false, true, events_read),
        c("sharing.read", false, false, true, sharing_read),
        c("resolver.read", false, false, true, resolver_read),
        c("cards.read", false, false, true, cards_read),
        c(
            "writes.list_item_lifecycle",
            true,
            false,
            false,
            writes_list_item_lifecycle,
        ),
        c(
            "writes.folder_file_lifecycle",
            true,
            false,
            false,
            writes_folder_file_lifecycle,
        ),
        c("admin.read", false, true, true, admin_read),
    ]
}

fn c(name: &'static str, destructive: bool, admin: bool, optional: bool, run: CaseFn) -> Case {
    Case {
        name,
        destructive,
        admin,
        optional,
        run,
    }
}

fn pure_odata_validator(_: &Ctx) -> CaseFuture<'_> {
    Box::pin(async {
        validate_filter("Title eq 'Sandbox'").map_err(str_err)?;
        validate_select("Id,Title,Modified").map_err(str_err)?;
        validate_expand("Author,Editor").map_err(str_err)?;
        validate_orderby("Modified desc").map_err(str_err)?;
        validate_odata_params(Some("Title ne 'x'"), Some("Id,Title"), None, Some("Id asc"))
            .map_err(str_err)?;
        assert_err(validate_filter("Title eq 'unterminated"));
        Ok(())
    })
}

fn pure_unwrap_helpers(_: &Ctx) -> CaseFuture<'_> {
    Box::pin(async {
        let wrapped = json!({"d": {"results": [{"Id": 1}]}});
        expect(
            unwrap_results(wrapped).len() == 1,
            "unwrap_results should return one row",
        )?;
        expect(
            unwrap_d(json!({"d": {"Title": "x"}}))["Title"] == "x",
            "unwrap_d should unwrap d",
        )?;
        Ok(())
    })
}

fn pure_search_normalizer(_: &Ctx) -> CaseFuture<'_> {
    Box::pin(async {
        let rows = json!({"results": [{"Cells": {"results": [
            {"Key": "Title", "Value": "Sandbox"},
            {"Key": "Path", "Value": "/x"}
        ]}}]});
        let normalized = normalize_search_rows(rows);
        expect(
            normalized[0]["Title"] == "Sandbox",
            "search row should normalize",
        )?;
        Ok(())
    })
}

fn pure_resolver_helpers(_: &Ctx) -> CaseFuture<'_> {
    Box::pin(async {
        let h = make_handle("list", "Tasks");
        expect(parse_handle(&h).is_some(), "handle should parse")?;
        let h2 = make_handle2("item", "Tasks", "1");
        expect(
            parse_handle(&h2).and_then(|(_, _, b)| b).as_deref() == Some("1"),
            "two-part handle should parse",
        )?;
        expect(
            similarity("tasks", "Tasks") > 0.5,
            "similarity should score close names",
        )?;
        Ok(())
    })
}

fn pure_card_helpers(_: &Ctx) -> CaseFuture<'_> {
    Box::pin(async {
        expect(is_text_extractable("txt"), "txt should be extractable")?;
        expect(
            !is_text_extractable("png"),
            "png should not be text extractable",
        )?;
        Ok(())
    })
}

fn core_get(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move { ok_value(ctx.client.get("/web").await) })
}

fn core_query(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_value(
            ctx.client
                .get_with_query("/web/lists", &[("$top", "1")])
                .await,
        )
    })
}

fn core_raw(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ctx.client
            .get_raw("/web")
            .await
            .map(|_: Bytes| ())
            .map_err(str_err)?;
        ctx.client
            .get_raw_url(&ctx.absolute_file_url)
            .await
            .map(|_: Bytes| ())
            .map_err(str_err)?;
        Ok(())
    })
}

fn core_parallel(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        let results = ctx.client.parallel_get(&["/web", "/web/lists"]).await;
        expect(
            results.iter().all(Result::is_ok),
            "parallel_get should return all successes",
        )
    })
}

fn core_digest(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        let digest = ctx.client.request_digest().await.map_err(str_err)?;
        expect(!digest.is_empty(), "request digest should not be empty")?;
        ctx.client.invalidate_digest().await;
        Ok(())
    })
}

fn sites_web(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_value(ctx.client.get_web(None).await)?;
        ok_vec(ctx.client.get_webs().await)
    })
}

fn sites_metadata(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_value(ctx.client.get_site_properties().await)?;
        ok_value(ctx.client.get_regional_settings().await)?;
        ok_value(ctx.client.get_navigation().await)
    })
}

fn lists_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_vec(ctx.client.get_lists().await)?;
        ok_value(ctx.client.get_list(&ctx.list_title).await)?;
        ok_vec(ctx.client.get_list_fields(&ctx.list_title).await)?;
        ok_vec(ctx.client.get_content_types().await)?;
        ok_vec(ctx.client.get_list_content_types(&ctx.list_title).await)?;
        Ok(())
    })
}

fn items_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        let q = ItemQuery {
            filter: None,
            select: Some("Id,Title"),
            expand: None,
            orderby: Some("Id asc"),
            top: Some(1),
            skip: None,
            skiptoken: None,
        };
        ok_vec(ctx.client.get_items(&ctx.list_title, q).await)?;
        ok_vec(
            ctx.client
                .get_all_items(
                    &ctx.list_title,
                    ItemQuery {
                        filter: None,
                        select: Some("Id,Title"),
                        expand: None,
                        orderby: None,
                        top: Some(1),
                        skip: None,
                        skiptoken: None,
                    },
                )
                .await,
        )?;
        ok_value(ctx.client.get_item(&ctx.list_title, 1).await)?;
        ok_vec(ctx.client.get_item_versions(&ctx.list_title, 1).await)?;
        ok_vec(ctx.client.get_item_attachments(&ctx.list_title, 1).await)
    })
}

fn items_caml(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        let q = CamlQuery {
            view_xml: "<View><RowLimit>1</RowLimit></View>",
            folder_url: None,
            dates_in_utc: true,
        };
        ok_vec(ctx.client.get_items_by_caml(&ctx.list_title, &q).await)
    })
}

fn builder_list_query(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_vec(
            ctx.client
                .list_query(&ctx.list_title)
                .select("Id,Title")
                .orderby("Id asc")
                .top(1)
                .execute()
                .await,
        )
    })
}

fn files_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_value(ctx.client.get_folder(&ctx.folder_url).await)?;
        ok_vec(ctx.client.get_folder_files(&ctx.folder_url).await)?;
        ok_vec(ctx.client.get_folder_subfolders(&ctx.folder_url).await)?;
        ok_value(ctx.client.get_file(&ctx.file_url).await)?;
        ctx.client
            .get_file_content(&ctx.file_url)
            .await
            .map(|_| ())
            .map_err(str_err)?;
        ctx.client
            .get_file_content_by_absolute_url(&ctx.absolute_file_url)
            .await
            .map(|_| ())
            .map_err(str_err)?;
        ok_vec(ctx.client.get_file_versions(&ctx.file_url).await)?;
        let url = ctx.client.wopi_frame_url(&ctx.file_url, "view");
        expect(
            url.contains("WopiFrame"),
            "wopi_frame_url should build a WOPI URL",
        )?;
        ok_value(ctx.client.get_file_by_resource_path(&ctx.file_url).await)?;
        ok_value(
            ctx.client
                .get_folder_by_resource_path(&ctx.folder_url)
                .await,
        )
    })
}

fn users_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_value(ctx.client.get_current_user().await)?;
        ok_vec(ctx.client.get_site_users().await)?;
        ok_value(ctx.client.get_user_by_id(1).await)?;
        ok_value(ctx.client.get_user_by_login(&ctx.user_login).await)?;
        ok_vec(ctx.client.get_site_groups().await)?;
        ok_value(ctx.client.get_group_by_id(1).await)?;
        ok_value(ctx.client.get_group_by_name(&ctx.group_name).await)?;
        ok_vec(ctx.client.get_group_members(1).await)?;
        ok_vec(ctx.client.search_principals("sandbox", 5).await)
    })
}

fn permissions_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_vec(ctx.client.get_role_definitions().await)?;
        ok_vec(ctx.client.get_role_assignments().await)?;
        ok_value(ctx.client.get_web_effective_permissions().await)?;
        ok_value(
            ctx.client
                .get_user_effective_permissions(&ctx.user_login)
                .await,
        )?;
        ok_value(
            ctx.client
                .get_list_effective_permissions(&ctx.list_title)
                .await,
        )?;
        ok_value(
            ctx.client
                .get_item_effective_permissions(&ctx.list_title, 1)
                .await,
        )?;
        ok_vec(ctx.client.get_list_role_assignments(&ctx.list_title).await)?;
        ok_vec(
            ctx.client
                .get_item_role_assignments(&ctx.list_title, 1)
                .await,
        )
    })
}

fn views_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_vec(ctx.client.get_list_views(&ctx.list_title).await)?;
        ok_value(ctx.client.get_default_view(&ctx.list_title).await)
    })
}

fn search_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        let q = SearchQuery {
            querytext: "sandbox",
            source_id: None,
            select_properties: Some("Title,Path"),
            start_row: Some(0),
            row_limit: Some(5),
            sort_list: None,
            refiners: None,
            refinement_filters: None,
        };
        ok_value(ctx.client.search(q).await)?;
        ok_value(
            ctx.client
                .search_post(SearchQuery {
                    querytext: "sandbox",
                    source_id: None,
                    select_properties: Some("Title,Path"),
                    start_row: Some(0),
                    row_limit: Some(5),
                    sort_list: None,
                    refiners: None,
                    refinement_filters: None,
                })
                .await,
        )?;
        ok_value(ctx.client.search_people("sandbox", Some(5)).await)?;
        ok_value(ctx.client.suggest("sand").await)?;
        ok_value(ctx.client.get_query_suggestions("sand", 5).await)
    })
}

fn changes_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        let q = ChangeQuery::default();
        ok_vec(ctx.client.get_web_changes(&q).await)?;
        ok_vec(ctx.client.get_list_changes(&ctx.list_title, &q).await)?;
        ok_value(
            ctx.client
                .get_list_items_since_token(&ctx.list_title, None, 1)
                .await,
        )
    })
}

fn batch_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        let ops = BatchBuilder::new()
            .get("/web")
            .get("/web/lists?$top=1")
            .build();
        ctx.client
            .execute_batch(ops)
            .await
            .map(|_| ())
            .map_err(str_err)
    })
}

fn features_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_vec(ctx.client.get_web_features().await)?;
        ok_vec(ctx.client.get_site_features().await)
    })
}

fn navigation_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_vec(ctx.client.get_top_nav_nodes().await)?;
        ok_vec(ctx.client.get_quick_launch_nodes().await)
    })
}

fn recyclebin_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move { ok_vec(ctx.client.get_recycle_bin_items().await) })
}

fn profiles_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_value(ctx.client.get_my_profile().await)?;
        ok_value(ctx.client.get_user_profile(&ctx.user_login).await)?;
        ok_value(ctx.client.get_document_card(&ctx.list_title, 1).await)
    })
}

fn pages_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_vec(ctx.client.get_site_pages().await)?;
        ok_value(ctx.client.get_page(1).await)?;
        ok_value(ctx.client.get_page_canvas_content(1).await)?;
        ok_vec(ctx.client.list_page_web_parts(1).await)?;
        ok_vec(ctx.client.get_page_comments(1).await)?;
        ok_vec(ctx.client.get_page_liked_by(1).await)
    })
}

fn hubsites_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_vec(ctx.client.get_hub_sites().await)?;
        ok_vec(ctx.client.get_site_designs().await)?;
        ok_vec(ctx.client.get_site_scripts().await)
    })
}

fn workflows_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_vec(ctx.client.get_workflow_templates().await)?;
        ok_vec(
            ctx.client
                .get_list_workflow_associations(&ctx.list_title)
                .await,
        )?;
        ok_vec(ctx.client.get_web_workflow_instances().await)
    })
}

fn taxonomy_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_value(ctx.client.get_term_store().await)?;
        ok_vec(ctx.client.get_term_store_groups().await)?;
        ok_vec(ctx.client.get_list_taxonomy_fields(&ctx.list_title).await)
    })
}

fn analytics_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_value(ctx.client.get_site_usage().await)?;
        ok_value(ctx.client.get_audit_settings().await)?;
        ok_value(ctx.client.get_item_record_status(&ctx.list_title, 1).await)
    })
}

fn customactions_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_vec(ctx.client.get_web_custom_actions().await)?;
        ok_vec(ctx.client.get_site_custom_actions().await)
    })
}

fn events_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_vec(ctx.client.get_web_event_receivers().await)?;
        ok_vec(ctx.client.get_list_event_receivers(&ctx.list_title).await)
    })
}

fn sharing_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move { ok_value(ctx.client.get_sharing_info(&ctx.list_title, 1).await) })
}

fn resolver_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ctx.client
            .resolve_lists(&ctx.list_title, 5)
            .await
            .map(|_| ())
            .map_err(str_err)?;
        ctx.client
            .resolve_files("sandbox", 5)
            .await
            .map(|_| ())
            .map_err(str_err)?;
        ctx.client
            .resolve_users_or_groups("sandbox", 5)
            .await
            .map(|_| ())
            .map_err(str_err)?;
        ok_value(
            ctx.client
                .inspect_handle(&make_handle("list", &ctx.list_title))
                .await,
        )
    })
}

fn cards_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ctx.client
            .search_cards("sandbox", 5)
            .await
            .map(|_| ())
            .map_err(str_err)?;
        ctx.client
            .get_file_card(&ctx.file_url, 5)
            .await
            .map(|_| ())
            .map_err(str_err)?;
        ctx.client
            .get_folder_card(&ctx.folder_url, 5, 5)
            .await
            .map(|_| ())
            .map_err(str_err)?;
        ctx.client
            .extract_text(&ctx.file_url, 2000)
            .await
            .map(|_| ())
            .map_err(str_err)?;
        ctx.client
            .get_text_chunks(&ctx.file_url, 500, 3)
            .await
            .map(|_| ())
            .map_err(str_err)
    })
}

fn writes_list_item_lifecycle(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        let created = ctx
            .client
            .create_item(&ctx.list_title, &json!({"Title": "sandbox coverage"}))
            .await
            .map_err(str_err)?;
        let id = created
            .get("Id")
            .or_else(|| created.get("ID"))
            .and_then(Value::as_u64)
            .unwrap_or(1);
        ok_value(
            ctx.client
                .update_item(
                    &ctx.list_title,
                    id,
                    &json!({"Title": "sandbox coverage updated"}),
                )
                .await,
        )?;
        ok_value(
            ctx.client
                .update_item_merge(
                    &ctx.list_title,
                    id,
                    &json!({"Title": "sandbox coverage merged"}),
                )
                .await,
        )?;
        ok_value(ctx.client.delete_item(&ctx.list_title, id).await)
    })
}

fn writes_folder_file_lifecycle(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        let folder = format!("{}/coverage-cli", ctx.folder_url.trim_end_matches('/'));
        ok_value(ctx.client.create_folder(&folder).await)?;
        ok_value(
            ctx.client
                .upload_file(
                    &folder,
                    "coverage.txt",
                    Bytes::from_static(b"coverage"),
                    true,
                )
                .await,
        )?;
        let file = format!("{folder}/coverage.txt");
        ok_value(
            ctx.client
                .update_file_binary(&file, Bytes::from_static(b"coverage updated"))
                .await,
        )?;
        ok_value(ctx.client.delete_file(&file).await)?;
        ok_value(ctx.client.delete_folder(&folder).await)
    })
}

fn admin_read(ctx: &Ctx) -> CaseFuture<'_> {
    Box::pin(async move {
        ok_vec(ctx.client.list_deleted_sites().await)?;
        ok_value(ctx.client.get_tenant_properties().await)?;
        ok_value(ctx.client.get_tenant_sharing_settings().await)?;
        ok_vec(ctx.client.list_tenant_apps().await)?;
        ok_value(ctx.client.get_tenant_theme_options().await)?;
        ok_value(ctx.client.get_site_storage_metrics().await)?;
        ok_value(ctx.client.get_site_governance_report().await)
    })
}

fn ok_value(result: SpResult<Value>) -> CaseResult {
    result.map(|_| ()).map_err(str_err)
}

fn ok_vec(result: SpResult<Vec<Value>>) -> CaseResult {
    result.map(|_| ()).map_err(str_err)
}

fn expect(condition: bool, message: &str) -> CaseResult {
    if condition {
        Ok(())
    } else {
        Err(message.to_string())
    }
}

fn assert_err<T, E: std::fmt::Display>(result: Result<T, E>) {
    assert!(result.is_err());
}

fn str_err(err: impl std::fmt::Display) -> String {
    match err.to_string().as_str() {
        s if s.is_empty() => "unknown error".to_string(),
        s => s.to_string(),
    }
}

fn env(name: &str, default: &str) -> String {
    std::env::var(name).unwrap_or_else(|_| default.to_string())
}

fn has(args: &[String], flag: &str) -> bool {
    args.iter().any(|arg| arg == flag)
}

fn value_after<'a>(args: &'a [String], flag: &str) -> Option<&'a str> {
    args.windows(2)
        .find_map(|pair| (pair[0] == flag).then_some(pair[1].as_str()))
}

fn print_help() {
    println!("Sandbox SharePoint coverage CLI");
    println!();
    println!("Required env: SHAREPOINT_URL plus whichever auth env vars your sandbox uses.");
    println!("Optional env: SP_TEST_LIST_TITLE, SP_TEST_FOLDER_URL,");
    println!("              SP_TEST_FILE_URL, SP_TEST_ABSOLUTE_FILE_URL, SP_TEST_USER_LOGIN,");
    println!("              SP_TEST_GROUP_NAME.");
    println!();
    println!("Usage:");
    println!("  cargo test --test sandbox_coverage_cli -- --list");
    println!("  cargo test --test sandbox_coverage_cli -- --case lists.read");
    println!("  cargo test --test sandbox_coverage_cli -- --optional");
    println!("  cargo test --test sandbox_coverage_cli -- --destructive");
    println!("  cargo test --test sandbox_coverage_cli -- --admin --optional");
}
