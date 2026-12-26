# Repository Guidelines

## Project Structure

- `apps/addin/src/` contains the React/Vite Word task pane, its controllers/hooks, and Office.js/OOXML adapters. The manifest is `apps/addin/manifest.xml` and icons are in `apps/addin/public/assets/`. The Fastify model gateway lives in `apps/gateway/src/`.
- Under `packages/`, `protocol` defines contracts and the canonical `doc-fp-v1` fingerprint, `intel` handles document analysis (snapshot, index, injection scan), `engine` is the shared orchestration kernel (policy, plans, context budget, tool loop, conversation, plan execution, skills), and `tools` defines the 28 semantic tool specs, registry, input validation, and the Node-only encrypted snapshot store (`@word-agent/tools/snapshots`). Keep Office.js code in the add-in. Legacy `packages/extensions` and `rules/` were removed in M2; built-in skills now live in `packages/engine/skills/`.
- `services/` contains the .NET Word COM bridge (`word-bridge`), the .NET service host (`host`), plus the Python/PyMuPDF analyzer (`pdf-analyzer`). Find YAML cases and sample documents in `benchmarks/cases/` and `benchmarks/fixtures/`. Development scripts live in `tools/dev/` and packaging scripts in `installer/`.
- Current architecture and contracts: [README.md](README.md), [docs/engineering/M2-KERNEL-API.md](docs/engineering/M2-KERNEL-API.md), [docs/engineering/INTERFACES.md](docs/engineering/INTERFACES.md). Release verification status: [docs/engineering/RELEASE-0.2.0.md](docs/engineering/RELEASE-0.2.0.md).

## Build, Test, and Development

Run commands from the repository root using Node.js 24 and the pnpm version pinned in `package.json`.

- `pnpm install` installs dependencies. `pnpm build:packages` compiles shared packages, and `pnpm build` also builds both apps. `pnpm typecheck` checks strict TypeScript types.
- After building the shared packages, run `pnpm dev:gateway` and `pnpm dev:addin` in separate terminals. Follow the [setup guide](docs/engineering/HOW-TO-USE.md) for the HTTPS certificate and Word sideloading.
- `pnpm test` runs the workspace Vitest suites. `powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1` builds the .NET services and runs the bridge/host and analyzer suites. See the [service prerequisites](docs/engineering/ENVIRONMENT.md).
- `pnpm verify` runs TypeScript suites, guard probes, build, Python analyzer tests, smoke checks, and Word load evidence; it does not replace `Test-Services.ps1` or benchmark runs. Numbers drift: trust command output rather than hard-coded counts in docs.

## Coding Style

Use two spaces in TypeScript/TSX and four in C# and Python. Follow `camelCase` for TypeScript functions and `PascalCase` for types and React components. Match local import extensions (`.ts` in the gateway, `.js` in the add-in). Save `.ps1` files as UTF-8 with BOM. Update both locales in `apps/addin/src/i18n/` when changing task pane text. Route Word edits through the existing `EditPlan` preview, authorization, execution, and verification flow. Keep value imports of Office/Gateway/Bridge/PDF/Agent/state implementations out of UI components; put IO orchestration in `apps/addin/src/controllers/` or existing service modules (see `apps/addin/src/architecture.test.ts`).

## Testing Guidelines

Keep `*.test.ts` beside source or in the gateway and benchmark `test/` folders. Component DOM behavior tests use `*.test.tsx` with `// @vitest-environment jsdom` at the top. Run one file with `pnpm --filter @word-agent/addin run test src/office/host.test.ts`. Under each service’s `tests/` directory, use `*Tests.cs` for the bridge/host runner and `test_*.py` for Python `unittest`. Verify host-dependent behavior in [desktop Word](docs/engineering/TESTING.md) and read its “not verified” section before claiming release readiness.

Run coverage with `pnpm --filter @word-agent/engine exec vitest run --coverage`. For `engine`, `intel`, and `tools`, V8 thresholds are 85% for statements, functions, and lines and 75% for branches. Gateway thresholds are 70% for statements, functions, and lines and 65% for branches.

## Documentation

User-facing docs that assert test/tool counts or field names are checked by `apps/addin/src/devDocs.test.ts`; update docs and run it when changing the 28-tool surface or schema fields. Prefer pointing to commands/current files over hard-coded totals. Do not bump package versions or create tags/push from docs changes.

## Commits and Pull Requests

Use short, imperative subjects such as `Fix undo verification`. In PRs, explain the change, list checks and results, link relevant issues, and include screenshots for task pane changes.
