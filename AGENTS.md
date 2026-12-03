# Repository Guidelines

## Project Structure

- `apps/addin/src/` contains the React/Vite Word task pane and Office.js adapters. The manifest is `apps/addin/manifest.xml` and icons are in `apps/addin/public/assets/`. The Fastify model gateway lives in `apps/gateway/src/`.
- Under `packages/`, `protocol` defines contracts, `intel` handles document analysis, and `engine` handles policy and transactions. `tools` defines document tools and `extensions` handles skills, memory, and MCP. Keep Office.js code in the add-in.
- `services/` contains the .NET Word COM bridge and host, plus the Python/PyMuPDF analyzer. Find YAML cases and sample documents in `benchmarks/cases/` and `benchmarks/fixtures/`. Development scripts live in `tools/dev/` and packaging scripts in `installer/`.

## Build, Test, and Development

Run commands from the repository root using Node.js 24 and the pnpm version pinned in `package.json`.

- `pnpm install` installs dependencies. `pnpm build:packages` compiles shared packages, and `pnpm build` also builds both apps. `pnpm typecheck` checks strict TypeScript types.
- After building the shared packages, run `pnpm dev:gateway` and `pnpm dev:addin` in separate terminals. Follow the [setup guide](docs/engineering/HOW-TO-USE.md) for the HTTPS certificate and Word sideloading.
- `pnpm test` runs the workspace Vitest suites. `powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1` builds the .NET services and runs the bridge and analyzer suites. See the [service prerequisites](docs/engineering/ENVIRONMENT.md).

## Coding Style

Use two spaces in TypeScript/TSX and four in C# and Python. Follow `camelCase` for TypeScript functions and `PascalCase` for types and React components. Match local import extensions (`.ts` in the gateway, `.js` in the add-in). Save `.ps1` files as UTF-8 with BOM. Update both locales in `apps/addin/src/i18n/` when changing task pane text. Route Word edits through the existing `EditPlan` preview, authorization, execution, and verification flow.

## Testing Guidelines

Keep `*.test.ts` beside source or in the gateway and benchmark `test/` folders. Run one file with `pnpm --filter @word-agent/addin run test src/office/host.test.ts`. Under each service’s `tests/` directory, use `*Tests.cs` for the bridge runner and `test_*.py` for Python `unittest`. Verify host-dependent behavior in [desktop Word](docs/engineering/TESTING.md).

Run coverage with `pnpm --filter @word-agent/engine exec vitest run --coverage`. For `engine`, `intel`, `tools`, and `extensions`, V8 thresholds are 85% for statements, functions, and lines and 75% for branches. Gateway thresholds are 70% and 65%, respectively.

## Commits and Pull Requests

Use short, imperative subjects such as `Fix undo verification`. In PRs, explain the change, list checks and results, link relevant issues, and include screenshots for task pane changes.
