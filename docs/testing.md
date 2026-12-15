# Testing

Use `pnpm check` for the default local gate. Run the specialized checks when a change affects packaging, a fresh consumer installation, or browser behavior.

While a change is in progress, run only the test files that cover it, such as `pnpm vitest run src/docx/invariants.test.ts`, and reserve `pnpm check` for once before the commit.
The whole suite takes minutes, so running it after every edit slows the work down without telling you more than the affected files do.

## Commands

| Command | Scope |
| --- | --- |
| `pnpm check` | Lint, typecheck, unit and integration tests, fixture sanitizer tests, build script tests, site release and release command tests, and demo dependency agreement |
| `pnpm test` | Vitest tests under `src/` |
| `pnpm typecheck` | TypeScript checks for the package, E2E project, demo, and documentation site |
| `pnpm lint` | Biome checks |
| `pnpm test:package` | Published tarball contents, leaf-import size, declaration reports, and the core entry in a Node runtime with no DOM |
| `pnpm verify:package` | Fresh installation, declarations under bundler and `nodenext` resolution, entries, bundle, and stylesheet |
| `pnpm test:e2e` | Playwright tests against a locally installed Chrome |
| `pnpm bench` | Local import, state creation, edit, and export scaling measurements |
| `pnpm check:demo-library` | The site and demo both run the library from the sources, or both pin the same published release and have it installed |
| `pnpm test:site-release` | Offline Node tests for released-demo preparation and the production branch rebuild |
| `pnpm test:release` | Offline Node tests for the release pull request command |
| `pnpm test:build` | Offline Node tests for the paths the build gives relative imports in the JavaScript and the declarations |

The unit suite requires `xmllint` for OOXML schema validation. `verify:package` also needs network access to install the packed package and its peer dependencies in a temporary project.

`biome.json` switches Biome's Markdown and YAML formatters off, so `pnpm lint` does not format those files.
The Markdown formatter pads every table to its widest row and, with its default parser, rewrites the front matter a changeset file opens with, and the YAML formatter's double quotes disagree with the single quotes pnpm writes into `pnpm-workspace.yaml`.

`check:demo-library` is offline. `test:site-release` uses Node's test runner to check release preparation, failures, and safe production branch rebuilds in temporary workspaces. It runs the actual Changesets version command; registry, installation, and GitHub responses are substituted.

`pnpm spec 17.5.2.23` looks up an OOXML specification section. It is a utility, not a test.

`pnpm bench` prints timings and adjacent-size ratios for synthetic documents. Each case discards a warm-up pass, and the run is pinned to one worker so two bench files cannot contend for the machine. It is excluded from `pnpm check`; compare repeated runs on the same idle machine, since the export column moves several times over under load. `scripts/bench/baseline.md` records the numbers to compare against.

## Unit and integration tests

Place a test beside the source it covers, such as `src/docx/importDocx.test.ts` beside `src/docx/importDocx.ts`. Vitest scans `src/` only.

Vitest uses `isolate: false`, so test files in a worker share module state. Restore temporary overrides, scope retained data to its session, and do not let identifiers or caches depend on test order.

`src/__testing__/releaseKeptObjects.ts`, the suite's setup file, hands control back to the event loop after every test.
jsdom holds each document it builds in a `WeakRef`, whose target V8 keeps alive until the current job ends, and Vitest runs synchronous tests back to back inside one job.
Without the pause, every document a worker parsed stays in memory until the run ends, and `src/docx/exportSchemaValidation.test.ts` runs its worker out of memory.

The suite runs on the `Asia/Seoul` clock, which `vitest.config.ts` sets before any worker starts, so a wall-clock time read or written as an instant is off by nine hours on every machine rather than passing on one that runs on UTC.
Do not set `process.env.TZ` inside a test: the worker threads share one process, and the zone would move under every file running beside it.

Build a state for an opened document with `editorStateForSession`, because an option bag copied from the session by hand is how a test comes to hold values the editor itself never builds.

Shared helpers belong under `src/__testing__/` or a feature's `__testing__/` directory. The declaration build excludes those directories, and the package test ensures they are not published.

A component that one test renders can be declared inside that test.
`biome.json` turns `noComponentHookFactories` off in `*.test.ts` and `*.test.tsx`, because a test callback runs once, so nothing declared in it is remounted, and the rule never checks what a function returns, so it also reports capitalized helpers such as `CELL`.
`noNestedComponentDefinitions` runs there instead and reports a component declared inside another component.

The clipboard HTML each application writes is committed under `src/editor/clipboard/__testing__/html/`, since a paste is handed markup by the browser rather than a package. Those files follow the same content rules as [the fixture guide](../__fixtures__/README.md): no real organizations, people, or contact details, one language per file, and ASCII file names. They are written to the shape an application puts on the clipboard rather than captured from it, and each says so in its first line. Biome does not read them - the `files.includes` entry in `biome.json` is that exclusion - because Word's clipboard markup is deliberately not well-formed HTML and would otherwise fail the lint.

The suite uses a 30-second timeout because schema validation and tests that exercise compressed-size limits can legitimately take several seconds. [The fixture guide](../__fixtures__/README.md) owns the requirements for committed DOCX files, in two lanes: the conformance fixtures this project builds from controlled XML, and the [producer lane](../__fixtures__/README.md#producer-lane) under `__fixtures__/producers/` that a word processor saved, which suites reach through `producerFixtureNames` rather than `fixtureNames`.

`src/docx/fidelity.test.ts` records what each fixture loses on the way in as a file snapshot under `src/docx/__snapshots__/fidelity/<fixture>.json`, and a producer file's under `src/docx/__snapshots__/fidelity/producers/`, written through `toMatchFileSnapshot`. Update them with `pnpm exec vitest run -u src/docx/fidelity.test.ts`. A diff there is a change in what a document keeps, not test noise: read it in the PR and approve it deliberately, the way any behavior change is approved. A snapshot that grows says the editor started hiding something it used to model; one that shrinks says it learned to keep something it used to lose.

The fixture sanitizer CLI is checked by `pnpm test:fixtures`, also included in `pnpm check`.

## Tests that guard package rules

| Test | Rule it protects |
| --- | --- |
| `src/publicApi.test.ts` | Runtime exports for every JavaScript entry match `api-manifest.json`. |
| `src/folderBoundaries.test.ts` | Folder ranks are respected, every production file is reachable from an entry point, every production folder is ranked, and no two modules read each other at runtime. |
| `src/lockHonesty.test.ts` | A command's applicability result agrees with what it dispatches around locked content, across the bookmark and note markers a document is preserved with, and under every editing protection. Each place also states which guards refuse there, and the stated guards are held against the ones that answer. |
| `src/docx/exportSchemaValidation.test.ts` | Every fixture and representative edited export validates against the ECMA-376 Transitional schemas, a producer file's untouched export carries exactly the violations its producer wrote in, and editing a paragraph or a table of it adds no violation occurrence of its own. |
| `src/docx/importDocx.damaged.test.ts` | Every fixture of both lanes is damaged: the zip truncated or bit-flipped, the main part truncated, bit-flipped, or removed, and each other markup part truncated. Each damaged file is refused with a `DocxImportError` code, or it opens and its export is written or refused with a `DocxExportError` code, within ten seconds. The export runs on the opened document and on an editor state built from it. Which damaged files open is free to change. |
| `src/docx/writerProbes.test.ts` | Every export of `./commands` and `./table` either runs before a validated export as a writer probe or states why it reaches no writer. |
| `src/schema/domRoundtrip.test.ts` | Every fixture survives being drawn to the DOM and read back, which is the path an IME composition takes. |
| `src/schema/rawAttrs.test.ts` | Every attr the writer writes from says whether it carries raw XML, and each one that does is drawn holding its shape and not holding it. |
| `packaging/apiReport.test.ts` | The committed `etc/*.api.md` reports match the declarations built from each published entry point. |
| `packaging/coreRuntime.test.ts` | The built `dist/core.js` opens every fixture in a Node runtime holding no DOM globals, reading through the `xmlParser` option and reading the export back, answers the returned-file verifier and the file comparison there, and refuses with `no-xml-parser` when given neither the option nor a `DOMParser` global. |

Update `api-manifest.json` only when a public runtime API change is intentional. `pnpm api:update` does the same for the declaration reports, which record types and signatures rather than names. The lock test lists command factories explicitly so every new command must state how it behaves around locks and markers and under every editing protection. The probe test reads the same manifest, so a new command must also say what it writes into an exported package.

Each writer probe has a required `check(before, after)` for its immediate effect. The battery rejects display-only changes and exports every intermediate result before the next command can overwrite it. Every result must change an exported part, each distinct XML part is parsed once across the battery under the probe that wrote it first, and all distinct WordprocessingML outputs are validated in one batch. The final package must also hold every part no committed schema describes: the relationships, the content types, `word/comments.xml`, `word/commentsExtended.xml`, `word/people.xml`, `word/commentsIds.xml`, and `word/commentsExtensible.xml`. Optional package-wide assertions run on the final result as well. A setup step belongs in `prepare`, so the probe is measured against the state immediately before its own command.

The schema test requires `xmllint`, rejects a missing validator or an empty fixture set, and includes negative controls so a broken validation path cannot pass silently. Its MCE profile follows ECMA-376 Part 3 sections 7 and 9 for `Ignorable`, `ProcessContent`, `MustUnderstand`, and alternate content. The understood namespaces come from the imports of the committed WML schema and the supplied XML namespace schema. Known namespaces remain subject to validation even if declared ignorable. For unknown ignorable elements, `ProcessContent` preserves their children for validation; otherwise the subtree is removed. `AlternateContent` selects the first Choice whose required namespaces are understood, or its Fallback if no Choice matches. Declarations are resolved in their original scope before wrappers are removed.

This is a validation profile, not a complete MCE consumer: preservation hints and application-defined extension-element configurations are unsupported. Unsupported directives, unbound prefixes, and malformed alternate-content branch structure fail explicitly. Hand-built fixtures must not use `AlternateContent` to hide the markup they are meant to exercise; [the fixture guide](../__fixtures__/README.md) records that rule.

A real word processor writes markup the schemas reject, and the export hands the bytes of every block nobody edited back rather than correcting them, so the producer lane is held to an approved list of violations instead of to a clean validation. `PRODUCER_VIOLATIONS` in the schema test is that list, one entry per kind of violation. An edited export is then compared against the untouched one occurrence by occurrence, so that an edit adds no violation, not even one more of an approved kind, and `REBUILD_DROPS` beside it pins what a rebuilt paragraph or table stops being turned down for. [Known gaps](../__fixtures__/README.md#known-gaps) explains every entry in both, and a diff in either is approved the way a fidelity snapshot is.

Parts with no committed validation schema, including relationships, content types, people, commentsExtended, commentsIds, and commentsExtensible, are checked for well-formedness only. Parsing does not verify their vocabulary or cross-part references.

## Package checks

`pnpm test:package` runs four isolated checks against a clean build:

- `packaging/tarballContents.test.ts` packs the project and verifies exported files, declarations, the documents a consumer reads before installing, excluded development files, and resolved dependency ranges.
- `packaging/leafImportSize.test.ts` rebuilds the output, budgets what a small leaf import costs a consumer, and pins the modules it keeps, so that neither a shared bundle nor a top-level statement in an unrelated module rides along with it.
- `packaging/apiReport.test.ts` rebuilds the declarations and fails when a committed report in `etc/` no longer matches them.
- `packaging/coreRuntime.test.ts` loads the built core entry in a Node environment with no DOM globals, which is the runtime a server verifying a returned file actually has. The rest of the suite runs under jsdom, so this is the only place a global reached for by accident shows up as a failure.

`pnpm verify:package` installs the tarball and its peers in a temporary project outside the repository. It typechecks a consumer twice, under bundler and under `nodenext` module resolution, each as its own step, bundles it, loads every JavaScript entry, mounts `DocxEditor` over a fixture document in jsdom, and verifies the published stylesheet. It packs that tarball itself unless `DOCX_EDITOR_TARBALL` points it at one. This is the check that catches declarations or imports that work only inside the source workspace.

The mount reads `DOCX_EDITOR_REACT_RANGE` to install a different React range in the consumer project, and asserts that a consumer's own ref reaches the handle by exporting the opened document through `downloadDocx`. The `package` job verifies every supported React major on one runner, in parallel, over a tarball it packs once, so the suite reads as a single check.

Neither package command is part of `pnpm test`. `verify:package` is kept separate from `pnpm check` because it is slower and needs the network.

## Real-browser tests

`pnpm test:e2e` covers IME composition, focus, keyboard interaction, and layout behavior that jsdom cannot verify. See the [real-browser test guide](../e2e/README.md) for its prerequisites, suite layout, and known limits.

## Workflow audit

The `workflows` job audits the GitHub Actions configuration, `.github/workflows/` and `dependabot.yml` alike, with [zizmor](https://docs.zizmor.sh) under its default `regular` persona. Any finding fails the job and is reported as an annotation on the diff.
Every action is pinned to a commit SHA with the version in a trailing comment, and Dependabot's `github-actions` entry bumps those pins, including the zizmor action that fixes the analyzer version.

Run the same audit locally with `docker run --rm -v "$PWD:/workspace:ro" -w /workspace ghcr.io/zizmorcore/zizmor:1.31.1 .`, matching the version the action pins.

## Keeping the suite honest

Do not weaken or remove a test only to make a change pass.
When behavior changes intentionally, update the expectation and explain the decision.

Every check above runs on a pull request and again on `main`, and [releasing](./releasing.md) waits for that `main` run to pass before anything reaches npm.
