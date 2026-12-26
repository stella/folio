FROM oven/bun:1.5.0-slim@sha256:87bb0c95059d336a4f0eeb75385e4035a6027e7323ac0d91587c2fa83e44123d AS bun
FROM node:26.15.1-bookworm-slim@sha256:91800df00693b328158b9ed5ed77eb28d63afdba500fed37789eed57dc17e214 AS node
FROM rust:1.100.1-bookworm@sha256:ee8a3230f0354f37138a93947f3e75893448215e160623e125340aa2da114b1d AS tools

COPY --from=bun /usr/local/bin/bun /usr/local/bin/bun
COPY --from=node /usr/local/bin/node /usr/local/bin/node
RUN ln -s /usr/local/bin/bun /usr/local/bin/bunx
RUN apt-get update && apt-get install -y --no-install-recommends \
      bash ca-certificates curl git python3 \
    && rm -rf /var/lib/apt/lists/*
RUN rustup component add clippy rustfmt && rustup target add wasm32-unknown-unknown

# Keep source, tests, toolchains and dependency caches for offline work.
# Resolve submodules from a full Git clone, then omit Git metadata from the image.
FROM tools AS source
COPY . /src
WORKDIR /src
RUN GIT_TERMINAL_PROMPT=0 git -c credential.helper= -c protocol.allow=never \
      -c protocol.https.allow=always submodule update --init --recursive \
    && find /src -name .git -prune -exec rm -rf {} +

FROM tools
COPY --from=source /src /src
WORKDIR /src
RUN BUN_INSTALL_GLOBAL_STORE=0 bun install --frozen-lockfile --ignore-scripts --network-concurrency=8
RUN cargo fetch --locked
# The CLI must match the wasm-bindgen runtime in the committed Cargo lockfile.
RUN cargo metadata --locked --format-version 1 --features wasm > /tmp/cargo-metadata.json \
    && version=$(python3 -c 'import json; packages=json.load(open("/tmp/cargo-metadata.json"))["packages"]; print(next(p["version"] for p in packages if p["name"] == "wasm-bindgen"))') \
    && cargo install wasm-bindgen-cli --version "$version" --locked \
    && rm /tmp/cargo-metadata.json
RUN cargo build --locked --workspace
RUN bun --filter @stll/docx-core wasm:generate && bun --filter @stll/folio-core wasm:generate
RUN bun run build
RUN bun x --no-install playwright install --with-deps chromium

CMD ["bash"]
