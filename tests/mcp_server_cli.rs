use std::path::PathBuf;
use std::process::Stdio;
use std::time::Duration;

use serde_json::{json, Value};
use tokio::io::{AsyncBufReadExt, AsyncWriteExt, BufReader};
use tokio::process::{Child, ChildStdin, ChildStdout, Command};
use tokio::time::timeout;

type CliResult<T> = Result<T, String>;

struct Args {
    cmd: String,
    expected_tool_count: usize,
    call_read_tools: bool,
    read_only_guard: bool,
    list: bool,
    required_tools: Vec<String>,
    calls: Vec<ToolCall>,
}

struct ToolCall {
    name: String,
    arguments: Value,
}

struct McpSession {
    child: Child,
    stdin: ChildStdin,
    stdout: BufReader<ChildStdout>,
    next_id: u64,
}

#[tokio::main]
async fn main() {
    let args = match parse_args() {
        Ok(args) => args,
        Err(err) => {
            eprintln!("{err}");
            print_help();
            std::process::exit(2);
        }
    };

    if args.list {
        print_cases();
        return;
    }

    if let Err(err) = run(args).await {
        eprintln!("mcp server cli failed: {err}");
        std::process::exit(1);
    }
}

async fn run(args: Args) -> CliResult<()> {
    println!("starting MCP server: {}", args.cmd);
    let mut session = McpSession::spawn(&args.cmd, false).await?;
    session.initialize().await?;
    println!("initialize ... ok");

    let tools = session.list_tools().await?;
    println!("tools/list ... ok ({} tools)", tools.len());
    if tools.len() != args.expected_tool_count {
        return Err(format!(
            "expected {} tools, got {}",
            args.expected_tool_count,
            tools.len()
        ));
    }

    for required in &args.required_tools {
        if !tools.iter().any(|tool| tool == required) {
            return Err(format!("required tool not found: {required}"));
        }
    }
    println!("required tool names ... ok");

    if args.call_read_tools {
        session
            .call_tool("sp_get_web", json!({ "site_url": null }))
            .await?;
        println!("tools/call sp_get_web ... ok");
        session.call_tool("sp_get_lists", json!({})).await?;
        println!("tools/call sp_get_lists ... ok");
    }

    for call in &args.calls {
        session
            .call_tool(&call.name, call.arguments.clone())
            .await?;
        println!("tools/call {} ... ok", call.name);
    }

    session.shutdown().await;

    if args.read_only_guard {
        let mut guarded = McpSession::spawn(&args.cmd, true).await?;
        guarded.initialize().await?;
        let result = guarded
            .call_tool(
                "sp_create_list",
                json!({
                    "title": "mcp-cli-guard-check",
                    "description": "must be blocked by read-only mode",
                    "template": 100
                }),
            )
            .await?;
        let text = result_text(&result);
        if !text.contains("read-only mode") && !text.contains("Operation not permitted") {
            return Err(format!(
                "read-only guard did not return the expected error: {text}"
            ));
        }
        println!("read-only write guard ... ok");
        guarded.shutdown().await;
    }

    Ok(())
}

impl McpSession {
    async fn spawn(cmd: &str, read_only: bool) -> CliResult<Self> {
        let mut command = Command::new(cmd);
        command
            .stdin(Stdio::piped())
            .stdout(Stdio::piped())
            .stderr(Stdio::inherit())
            .env("MCP_TRANSPORT", "stdio");
        if read_only {
            command.env("SHAREPOINT_READ_ONLY", "true");
        }

        let mut child = command
            .spawn()
            .map_err(|err| format!("failed to spawn MCP server '{cmd}': {err}"))?;
        let stdin = child
            .stdin
            .take()
            .ok_or_else(|| "failed to open server stdin".to_string())?;
        let stdout = child
            .stdout
            .take()
            .ok_or_else(|| "failed to open server stdout".to_string())?;

        Ok(Self {
            child,
            stdin,
            stdout: BufReader::new(stdout),
            next_id: 1,
        })
    }

    async fn initialize(&mut self) -> CliResult<Value> {
        let response = self
            .request(
                "initialize",
                json!({
                    "protocolVersion": "2025-06-18",
                    "capabilities": {},
                    "clientInfo": {
                        "name": "sharepoint-mcp-server-cli",
                        "version": env!("CARGO_PKG_VERSION")
                    }
                }),
            )
            .await?;
        self.notification("notifications/initialized", json!({}))
            .await?;
        Ok(response)
    }

    async fn list_tools(&mut self) -> CliResult<Vec<String>> {
        let response = self.request("tools/list", json!({})).await?;
        let tools = response
            .pointer("/result/tools")
            .and_then(Value::as_array)
            .ok_or_else(|| format!("tools/list response missing result.tools: {response}"))?;
        Ok(tools
            .iter()
            .filter_map(|tool| tool.get("name").and_then(Value::as_str).map(str::to_string))
            .collect())
    }

    async fn call_tool(&mut self, name: &str, arguments: Value) -> CliResult<Value> {
        let response = self
            .request(
                "tools/call",
                json!({
                    "name": name,
                    "arguments": arguments
                }),
            )
            .await?;
        if response.get("error").is_some() {
            return Err(format!("tool call returned JSON-RPC error: {response}"));
        }
        Ok(response)
    }

    async fn request(&mut self, method: &str, params: Value) -> CliResult<Value> {
        let id = self.next_id;
        self.next_id += 1;
        let message = json!({
            "jsonrpc": "2.0",
            "id": id,
            "method": method,
            "params": params
        });
        self.write_json(&message).await?;

        loop {
            let response = self.read_json().await?;
            if response.get("id").and_then(Value::as_u64) == Some(id) {
                return Ok(response);
            }
        }
    }

    async fn notification(&mut self, method: &str, params: Value) -> CliResult<()> {
        self.write_json(&json!({
            "jsonrpc": "2.0",
            "method": method,
            "params": params
        }))
        .await
    }

    async fn write_json(&mut self, value: &Value) -> CliResult<()> {
        let mut line = serde_json::to_vec(value).map_err(str_err)?;
        line.push(b'\n');
        self.stdin.write_all(&line).await.map_err(str_err)?;
        self.stdin.flush().await.map_err(str_err)
    }

    async fn read_json(&mut self) -> CliResult<Value> {
        let mut line = String::new();
        let read = timeout(Duration::from_secs(30), self.stdout.read_line(&mut line))
            .await
            .map_err(|_| "timed out waiting for MCP server response".to_string())?
            .map_err(str_err)?;
        if read == 0 {
            return Err("MCP server stdout closed".to_string());
        }
        serde_json::from_str(line.trim_end()).map_err(str_err)
    }

    async fn shutdown(&mut self) {
        let _ = self.child.start_kill();
        let _ = timeout(Duration::from_secs(5), self.child.wait()).await;
    }
}

fn parse_args() -> CliResult<Args> {
    let raw: Vec<String> = std::env::args().skip(1).collect();
    if has(&raw, "--help") || has(&raw, "-h") {
        print_help();
        std::process::exit(0);
    }

    let mut required_tools = vec![
        "sp_get_web".to_string(),
        "sp_get_lists".to_string(),
        "sp_get_digest".to_string(),
        "sp_raw_get".to_string(),
    ];
    let mut calls = Vec::new();
    let mut cmd = std::env::var("MCP_TEST_SERVER_CMD").unwrap_or_else(|_| default_server_cmd());
    let mut expected_tool_count = std::env::var("MCP_EXPECT_TOOL_COUNT")
        .ok()
        .and_then(|value| value.parse().ok())
        .unwrap_or(275);

    let mut i = 0;
    while i < raw.len() {
        match raw[i].as_str() {
            "--cmd" => {
                i += 1;
                cmd = raw.get(i).ok_or("--cmd requires a path")?.clone();
            }
            "--expected-tool-count" => {
                i += 1;
                expected_tool_count = raw
                    .get(i)
                    .ok_or("--expected-tool-count requires a number")?
                    .parse()
                    .map_err(|_| "--expected-tool-count must be a number".to_string())?;
            }
            "--require-tool" => {
                i += 1;
                required_tools.push(raw.get(i).ok_or("--require-tool requires a name")?.clone());
            }
            "--call" => {
                let name = raw.get(i + 1).ok_or("--call requires a tool name")?.clone();
                let args = raw.get(i + 2).ok_or("--call requires a JSON object")?;
                let arguments = serde_json::from_str(args).map_err(str_err)?;
                calls.push(ToolCall { name, arguments });
                i += 2;
            }
            "--list" | "--call-read-tools" | "--read-only-guard" => {}
            other => return Err(format!("unknown argument: {other}")),
        }
        i += 1;
    }

    Ok(Args {
        cmd,
        expected_tool_count,
        call_read_tools: has(&raw, "--call-read-tools"),
        read_only_guard: has(&raw, "--read-only-guard"),
        list: has(&raw, "--list"),
        required_tools,
        calls,
    })
}

fn default_server_cmd() -> String {
    if let Some(path) = option_env!("CARGO_BIN_EXE_sharepoint-mcp") {
        return path.to_string();
    }

    let mut path = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
    path.push("target");
    path.push("debug");
    path.push(if cfg!(windows) {
        "sharepoint-mcp.exe"
    } else {
        "sharepoint-mcp"
    });
    path.to_string_lossy().into_owned()
}

fn result_text(response: &Value) -> String {
    response
        .pointer("/result/content/0/text")
        .and_then(Value::as_str)
        .unwrap_or("")
        .to_string()
}

fn has(args: &[String], flag: &str) -> bool {
    args.iter().any(|arg| arg == flag)
}

fn str_err(err: impl std::fmt::Display) -> String {
    err.to_string()
}

fn print_cases() {
    println!("handshake");
    println!("tools/list");
    println!("required tool names");
    println!("tools/call read tools (--call-read-tools)");
    println!("read-only write guard (--read-only-guard)");
    println!("custom tool calls (--call <name> <json>)");
}

fn print_help() {
    println!("MCP server protocol CLI");
    println!();
    println!("Required env: SHAREPOINT_URL plus auth env vars if calling SharePoint tools.");
    println!("Optional env: MCP_TEST_SERVER_CMD, MCP_EXPECT_TOOL_COUNT.");
    println!();
    println!("Usage:");
    println!("  cargo build --bin sharepoint-mcp");
    println!("  cargo test --test mcp_server_cli -- --list");
    println!("  cargo test --test mcp_server_cli");
    println!("  cargo test --test mcp_server_cli -- --call-read-tools");
    println!("  cargo test --test mcp_server_cli -- --read-only-guard");
    println!("  cargo test --test mcp_server_cli -- --call sp_get_web '{{\"site_url\":null}}'");
    println!("  cargo test --test mcp_server_cli -- --cmd target/debug/sharepoint-mcp");
}
