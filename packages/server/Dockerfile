# syntax=docker/dockerfile:1.7
# Multi-stage On-Premise / LAN Docker build for `rspreadsheet-server` (RSWS v2).
# Build from the RSpreadsheet monorepo root:
#   docker build -f packages/server/Dockerfile -t rspreadsheet-server:latest .

FROM rust:1.89-bookworm AS builder

WORKDIR /app
ENV CARGO_TARGET_DIR=/app/target

COPY Cargo.toml Cargo.lock* ./
COPY crates ./crates
COPY bindings/wasm-heap ./bindings/wasm-heap
COPY apps/cli/Cargo.toml ./apps/cli/Cargo.toml
COPY apps/desktop/Cargo.toml ./apps/desktop/Cargo.toml
RUN mkdir -p apps/cli/src apps/desktop/src \
    && printf 'fn main() {}\n' > apps/cli/src/main.rs \
    && printf '' > apps/desktop/src/lib.rs \
    && printf 'fn main() {}\n' > apps/desktop/src/main.rs \
    && printf 'fn main() {}\n' > apps/desktop/build.rs

RUN cargo build --release --manifest-path crates/rspreadsheet-server/Cargo.toml --bin rspreadsheet-server \
    && strip /app/target/release/rspreadsheet-server

FROM debian:bookworm-slim AS runtime

RUN apt-get update \
    && apt-get install -y --no-install-recommends ca-certificates curl \
    && rm -rf /var/lib/apt/lists/* \
    && groupadd --gid 10001 rspreadsheet \
    && useradd --uid 10001 --gid 10001 --shell /usr/sbin/nologin --create-home rspreadsheet \
    && mkdir -p /data \
    && chown -R rspreadsheet:rspreadsheet /data

COPY --from=builder /app/target/release/rspreadsheet-server /usr/local/bin/rspreadsheet-server

USER rspreadsheet
WORKDIR /data

ENV RSPREADSHEET_BIND=0.0.0.0 \
    RSPREADSHEET_PORT=8787 \
    RSPREADSHEET_DATA_DIR=/data

EXPOSE 8787
VOLUME ["/data"]

# Rust server awaits Ctrl+C (SIGINT) to flush WAL and save .xlsx atomically on shutdown.
STOPSIGNAL SIGINT

HEALTHCHECK --interval=15s --timeout=3s --start-period=5s --retries=3 \
    CMD ["sh", "-c", "curl -fsS http://127.0.0.1:${RSPREADSHEET_PORT:-8787}/health >/dev/null || exit 1"]

ENTRYPOINT ["/usr/local/bin/rspreadsheet-server"]
