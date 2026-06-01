# Sandbox coverage CLI

`sandbox_coverage_cli.rs` is a harness-free Cargo test target that behaves like a
CLI program. It is intended to be run against a disposable SharePoint sandbox
whose fixtures exercise the library's public client surface.

Run it with the same authentication environment variables documented in the
project README:

```sh
cargo test --test sandbox_coverage_cli -- --list
cargo test --test sandbox_coverage_cli -- --case lists.read
cargo test --test sandbox_coverage_cli -- --optional
cargo test --test sandbox_coverage_cli -- --destructive
cargo test --test sandbox_coverage_cli -- --admin --optional
```

Required:

- `SHAREPOINT_URL`
- One supported auth configuration, unless the sandbox allows anonymous access

Optional sandbox fixture variables:

- `SP_TEST_LIST_TITLE` defaults to `Tasks`
- `SP_TEST_FOLDER_URL` defaults to `/Shared Documents`
- `SP_TEST_FILE_URL` defaults to `/Shared Documents/sandbox.txt`
- `SP_TEST_ABSOLUTE_FILE_URL` defaults to `SHAREPOINT_URL/Shared%20Documents/sandbox.txt`
- `SP_TEST_USER_LOGIN` defaults to `i:0#.f|membership|sandbox@example.com`
- `SP_TEST_GROUP_NAME` defaults to `Members`

Use `--destructive` only with a disposable sandbox. Those cases create, update,
and delete list items, folders, and files.

## MCP server CLI

`mcp_server_cli.rs` is a second harness-free Cargo test target. It spawns the
`sharepoint-mcp` binary over the default stdio transport and speaks MCP
JSON-RPC directly. This validates the server process, initialization handshake,
tool schema delivery, tool count, selected tool names, optional tool calls, and
the read-only write guard.

Build the server binary first:

```sh
cargo build --bin sharepoint-mcp
```

List the MCP test cases:

```sh
cargo test --test mcp_server_cli -- --list
```

Run the default protocol checks:

```sh
cargo test --test mcp_server_cli
```

The default checks require `SHAREPOINT_URL` because the server validates its
configuration at startup, but they do not call SharePoint. A placeholder URL is
enough for handshake and tool-list checks:

```sh
SHAREPOINT_URL=http://localhost cargo test --test mcp_server_cli
```

On PowerShell:

```powershell
$env:SHAREPOINT_URL = "http://localhost"
cargo test --test mcp_server_cli
```

Run the read-only guard check. This starts a second server process with
`SHAREPOINT_READ_ONLY=true` and calls `sp_create_list`, expecting the MCP server
to block it before any SharePoint request is made:

```sh
cargo test --test mcp_server_cli -- --read-only-guard
```

Call read tools against a configured sandbox:

```sh
cargo test --test mcp_server_cli -- --call-read-tools
```

Call a specific MCP tool with JSON arguments:

```sh
cargo test --test mcp_server_cli -- --call sp_get_web '{"site_url":null}'
```

Override the server command or expected tool count:

```sh
cargo test --test mcp_server_cli -- --cmd target/debug/sharepoint-mcp
cargo test --test mcp_server_cli -- --expected-tool-count 275
```

Equivalent environment variables:

- `MCP_TEST_SERVER_CMD` overrides the server binary path
- `MCP_EXPECT_TOOL_COUNT` overrides the expected number of tools

## Measuring coverage

Use `cargo-llvm-cov` to measure coverage for the library's unit tests and this
sandbox CLI target.

Install the required Rust component and cargo subcommand:

```sh
rustup component add llvm-tools-preview
cargo install cargo-llvm-cov
```

Run normal library and unit-test coverage:

```sh
cargo llvm-cov --all-features
```

Generate an HTML report:

```sh
cargo llvm-cov --all-features --html
```

Open the report at:

```txt
target/llvm-cov/html/index.html
```

Run coverage for the sandbox CLI after setting `SHAREPOINT_URL` and the auth
environment variables for the sandbox:

```sh
cargo llvm-cov --test sandbox_coverage_cli -- --optional
```

Include destructive and tenant-admin cases only against a disposable sandbox:

```sh
cargo llvm-cov --test sandbox_coverage_cli -- --optional --destructive --admin
```

Generate a machine-readable LCOV report:

```sh
cargo llvm-cov --all-features --lcov --output-path lcov.info
```

A useful end-to-end workflow is:

```sh
cargo llvm-cov clean
cargo llvm-cov --all-features --html
cargo llvm-cov --test sandbox_coverage_cli --html -- --optional --destructive --admin
```

Because `sandbox_coverage_cli` is configured with `harness = false`, arguments
after `--` are passed directly to the CLI. Inspect the HTML report for uncovered
files, functions, and branches, then add or refine cases until the measured
coverage matches the target.
