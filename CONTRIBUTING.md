# Contributing to Mizurisu Agent

## Local Development

Requires Node.js `>= 22`, `pnpm@10`, and (for desktop builds) Rust stable.

```bash
pnpm install
pnpm typecheck
pnpm test
pnpm build
```

For Tauri Rust unit tests:

```bash
cargo test --manifest-path apps/desktop/src-tauri/Cargo.toml --lib
```

## Guidelines

- Maintain strict TypeScript checking and add Vitest tests under `packages/app/src/__tests__/`.
- Never disable Tauri CSP (`csp: null`) or widen Tauri capabilities unnecessarily.
- Keep `pnpm-lock.yaml` in sync with `package.json` changes.
