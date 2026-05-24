use anyhow::Result;
use tracing_subscriber::{fmt, EnvFilter};

use sharepoint_mcp::config::Config;
use sharepoint_mcp::server::SharePointServer;

#[tokio::main]
async fn main() -> Result<()> {
    // All logging goes to stderr — stdout is reserved for the MCP stdio transport
    fmt()
        .with_writer(std::io::stderr)
        .with_env_filter(
            EnvFilter::try_from_default_env()
                .unwrap_or_else(|_| EnvFilter::new("sharepoint_mcp=info,warn")),
        )
        .init();

    let config = Config::from_env()?;
    let transport_mode = std::env::var("MCP_TRANSPORT").unwrap_or_else(|_| "stdio".to_string());

    let server = SharePointServer::new(config).await?;

    match transport_mode.to_lowercase().as_str() {
        #[cfg(feature = "http")]
        "http" | "sse" => {
            let host = std::env::var("MCP_HOST").unwrap_or_else(|_| "0.0.0.0".to_string());
            let port: u16 = std::env::var("MCP_PORT")
                .unwrap_or_else(|_| "8080".to_string())
                .parse()
                .unwrap_or(8080);
            tracing::info!(host, port, "Starting SharePoint MCP server (SSE/HTTP)");
            run_sse(server, &host, port).await?;
        }
        _ => {
            tracing::info!("Starting SharePoint MCP server (stdio)");
            use rmcp::ServiceExt;
            let service = server.serve(rmcp::transport::stdio()).await?;
            service.waiting().await?;
        }
    }

    Ok(())
}

#[cfg(feature = "http")]
async fn run_sse(server: SharePointServer, host: &str, port: u16) -> Result<()> {
    use rmcp::transport::streamable_http_server::{
        StreamableHttpServerConfig, StreamableHttpService,
        session::local::LocalSessionManager,
    };
    use tokio_util::sync::CancellationToken;

    let ct = CancellationToken::new();
    let config = StreamableHttpServerConfig::default()
        .with_cancellation_token(ct.child_token());

    let service: StreamableHttpService<SharePointServer, LocalSessionManager> =
        StreamableHttpService::new(move || Ok(server.clone()), Default::default(), config);

    let router = axum::Router::new()
        .route("/health", axum::routing::get(|| async { "OK" }))
        .nest_service("/mcp", service);
    let listener = tokio::net::TcpListener::bind(format!("{}:{}", host, port)).await?;

    axum::serve(listener, router)
        .with_graceful_shutdown(async move { ct.cancelled_owned().await })
        .await?;

    Ok(())
}
