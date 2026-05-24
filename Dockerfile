# Multi-stage build — final image is a minimal Debian slim with just the binary

# ── Build ─────────────────────────────────────────────────────────────────────
FROM rust:1.82-slim AS builder

RUN apt-get update && apt-get install -y pkg-config libssl-dev && rm -rf /var/lib/apt/lists/*

WORKDIR /build

# Cache dependencies before copying source
COPY Cargo.toml Cargo.lock* ./
RUN mkdir src && echo 'fn main(){}' > src/main.rs
# Build with http feature enabled so the container can serve SSE
RUN cargo build --release --features http || true
RUN rm -rf src

COPY src ./src
RUN touch src/main.rs && cargo build --release --features http

# ── Runtime ───────────────────────────────────────────────────────────────────
FROM debian:bookworm-slim

RUN apt-get update && apt-get install -y ca-certificates libssl3 && rm -rf /var/lib/apt/lists/*

COPY --from=builder /build/target/release/sharepoint-mcp /usr/local/bin/sharepoint-mcp

# Default to HTTP/SSE transport so the container can be connected to via LiteLLM
ENV MCP_TRANSPORT=http
ENV MCP_HOST=0.0.0.0
ENV MCP_PORT=8080
ENV RUST_LOG=warn

EXPOSE 8080

ENTRYPOINT ["/usr/local/bin/sharepoint-mcp"]
