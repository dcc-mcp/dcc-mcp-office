# DCC Buddy for Office

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/dcc-buddy-dark.svg">
  <img src="docs/assets/brand/dcc-buddy-light.svg" width="252" alt="DCC Buddy">
</picture>

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/powerpoint-dark.svg">
  <img src="docs/assets/brand/powerpoint-light.svg" width="32" alt="">
</picture> PowerPoint ·
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/word-dark.svg">
  <img src="docs/assets/brand/word-light.svg" width="32" alt="">
</picture> Word ·
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/excel-dark.svg">
  <img src="docs/assets/brand/excel-light.svg" width="32" alt="">
</picture> Excel

`dcc-mcp-office` provides shared MCP tools for PowerPoint, Word, Excel, Outlook, Visio, Project and Access in the DCC-MCP ecosystem.

This repository implements the **shared core** of the
[DCC-MCP Office Automation Platform proposal](./docs/proposals/office-automation-platform-v1.0.md):
the `office-rpc/1` wire protocol, application document IRs, the C# STA COM
sidecar runtime (`office-host`), a reference stdio MCP server, the Open XML
batch worker, the Microsoft Graph connector stub and the Office-wide skill packs.
Application-specific adapters live in thin sibling repos and depend on this
one the way `dcc-mcp-maya` depends on `dcc-mcp-core`.

| Repo | Scope | Status |
|---|---|---|
| **dcc-mcp-office** (this repo) | shared protocol / IR / C# runtime / Open XML / Graph / generic skills | repository M1 complete; M2 shared core in place |
| dcc-mcp-PowerPoint | deck generate, slide compose, review decks | proposal Phase 1; external adapter |
| dcc-mcp-word | reflow, fields, TOC | proposal Phase 2; external adapter |
| dcc-mcp-excel | calculate, tables, charts, Graph workbook | proposal Phase 2; external adapter |
| dcc-mcp-outlook | drafts, calendar | planned proposal Phase 3; external adapter |

These status vocabularies describe different dimensions. See the
[delivery vocabulary crosswalk](./docs/README.md#delivery-vocabulary) before
comparing proposal phases, repository milestones, or tool priorities.

## Install and enable

Install the official [`dccmcp` CLI](https://github.com/dcc-mcp/dcc-mcp-cli),
which is the standard control plane for DCC-MCP adapters, skills and host
connections. The legacy `dcc-mcp-cli` executable name remains available only
as a compatibility alias.

```bash
# Linux and macOS
curl -fL https://raw.githubusercontent.com/dcc-mcp/dcc-mcp-cli/main/scripts/install-cli.sh -o install-cli.sh
sh ./install-cli.sh
```

```powershell
# Windows
Invoke-WebRequest https://raw.githubusercontent.com/dcc-mcp/dcc-mcp-cli/main/scripts/install-cli.ps1 -OutFile .\install-cli.ps1
& .\install-cli.ps1
```

Verify the CLI installation with `dccmcp --version` and check local readiness
with `dccmcp doctor`. `dccmcp doctor` reports gateway and instance status
without starting services, so it works on a fresh installation. `dccmcp list`
is a live inventory command: it auto-starts a loopback gateway when needed, but
only lists instances that an external runtime has already started and
registered. Discovery never launches an Office process. The gateway lifecycle
owner is the DCC-MCP runtime (the machine-wide `dcc-mcp-server gateway`
daemon, brought up and watched by each DCC backend's Runtime Supervisor); see
the [gateway guide](https://github.com/dcc-mcp/dcc-mcp-core/blob/main/docs/guide/gateway.md)
for startup and registration.

For a local checkout, build the Host with `vx run build`, then resolve the
built executable to an **absolute** path before assigning it. The client's
locator checks `DCC_OFFICE_HOST_EXE` with `is_file()` against the process
working directory, so a relative path fails closed once the server starts
outside the checkout:

```powershell
$resolvedHost = (Resolve-Path "dotnet/Office.Automation.Host/bin/Debug/net8.0-windows/dcc-office-host.exe").Path
$env:DCC_OFFICE_HOST_EXE = $resolvedHost   # Rust office-client locator
$env:DCC_OFFICE_HOST = $resolvedHost       # Python adapter client locator
```

The Rust client reads `DCC_OFFICE_HOST_EXE`. The Python client shipped in the
PowerPoint adapter reads `DCC_OFFICE_HOST`, then the executable's `lib`
directory, then `PATH`; it does not read `DCC_OFFICE_HOST_EXE`. Set both to the
same absolute path so a locally built Host is found in either flow. Setting
these variables only points the clients at the binary; it does not start or
register a gateway.

A process inherits environment variables only at startup. Start or restart the
adapter from this same PowerShell session after the assignments above (or set
both variables in the adapter's launch environment before starting it). An
adapter that is already running, or one started from another shell, will not
see these values and may fall back to `lib`/`PATH` or fail with
`OFFICE_HOST_NOT_FOUND`.

The Rust crates, C# Host and Office skills are source-level components of this
repository, not packages that `dccmcp` installs from the marketplace. The
official marketplace catalog currently has no Office entry and no `office`
target, so `dccmcp marketplace search --query office` yields no installable
package. The `office-batch-to-pdf`, `office-global-text-replace` and
`office-generate-production-dashboard` skills live in this repository's
[`skills/`](./skills/README.md) directory, not in the adapter package. Enable
Office capabilities by installing the matching application adapter (a
catalog-installable adapter such as `powerpoint` ships its own `powerpoint-*`
skill packs):

```bash
dccmcp dcc-types                          # powerpoint / word / excel are catalog-installable
dccmcp install --dcc-type powerpoint      # review the plan; add -x to execute with consent
dccmcp lint skills --warnings-as-errors   # validate this checkout's local SKILL.md packages
```

Start the installed adapter from this same PowerShell session so it inherits
the Host variables above. The launcher binds its bundled skill packs and Python
runtime to the official `dcc-mcp-server`, which registers the `powerpoint`
instance; keep the process running while tools are in use:

```powershell
dcc-mcp-powerpoint serve
```

Once the adapter is live and registered, refresh its skill list:

```bash
dccmcp reload-skills --dcc-type powerpoint
```

The marketplace is for optional community extensions only. When a real Office
package is published, confirm its exact name with `dccmcp marketplace search --dcc powerpoint`, then `dccmcp marketplace inspect <package_name>` and
`dccmcp marketplace install <package_name> --dcc powerpoint`. See
[`docs/operations.md`](./docs/operations.md) for host configuration.

## Executable showcase gallery

![dcc-mcp-office turns governed structured inputs into editable PowerPoint, Word and Excel artifacts plus verified PDF evidence](./docs/images/office-suite-showcase.webp)

Seven checked-in cases demonstrate the current PowerPoint, Word and Excel
stack with editable source files, native Office renders, sanitized
`office-rpc/1` transcripts and SHA-256 manifests. They are captured from the
repository's real Open XML and desktop COM paths—not from a substitute renderer.

| Presentation systems | Documents and data |
|---|---|
| [![One presentation story rendered through three project-owned brand templates](./showcase/template-gallery/preview.png)](./showcase/template-gallery/) | [![A polished Word brief exported through native Word](./showcase/word-executive-brief/preview.png)](./showcase/word-executive-brief/) |
| [![Original modern visual assets composed into semantic slide layouts](./showcase/image-rich-deck/preview.png)](./showcase/image-rich-deck/) | [![An editable Excel capability dashboard rendered through native Excel](./showcase/production-dashboard/preview.png)](./showcase/production-dashboard/) |

Explore the [complete showcase gallery](./showcase/README.md), including the
template-first deck pipeline, mixed-Office PDF batch, confirmation-gated global
replacement workflow and their reproducible verification evidence. Graph,
Office.js and the later application adapters remain outside this gallery's
current evidence boundary.

## Layout

```text
crates/
  office-protocol   office-rpc/1 catalog + typed wire DTOs for handshake,
                    commands, jobs, progress, events, and error codes
  office-ir         document IRs: common envelope + presentation / word / workbook
  office-client     Rust-side client for office-host.exe (namedpipe://)
  office-mcp-server reference stdio MCP surface; owns Host lifecycle and maps
                    live handshake capabilities through the catalog schemas
  office-tools      task-level MCP tool registry (office.batch.convert, ...)
  office-jobs       approval/checkpoint job phases + per-item aggregation
  office-graph      Microsoft Graph connector (OneDrive/SharePoint/Workbook)
  office-security   default-deny policy: ExecuteMso whitelist, AutomationSecurity
  office-testkit    JSON-RPC fixtures + FakeSidecar with fault injection
dotnet/
  Office.Automation.Runtime   STA dispatcher (message pump, IOleMessageFilter
                              busy retry, modal-dialog detection, soft timeouts),
                              COM object lifecycle rules
  Office.Automation.Com       per-app COM backends: PowerPoint/Word/Excel
                              (attach + security defaults, batch PDF export,
                              replace-text dry-run/commit, inspect, slide
                              previews with overflow detection)
  Office.Automation.OpenXml   batch structural worker (compiler, not renderer)
  Office.Automation.Host      office-host.exe entry point (--app=powerpoint|...)
                              + office-rpc/1 named-pipe JSON-RPC server,
                              bounded in-memory job tracker and event producer
skills/            office-wide skill packs (SKILL.md)
manifests/         catalog-referenced input JSON Schemas
templates/         external brand template packages and release catalog
tests/             golden-files / visual-snapshots / compatibility / security / stress
tests/fixtures/    small docx/xlsx fixtures for the Rust ↔ C# contract tests
docs/adr/          architecture decision records
docs/proposals/    the platform proposal this repo implements
```

The Host applies the catalog-owned default-deny policy again at the desktop
boundary. File access is confined to the process-bound `--workspace-root`
(the Host working directory when omitted); a request may echo that root but
cannot replace it. In-place replace commits and existing-output overwrites
require a byte-exact checkpoint plus structured `confirmation` proof. Desktop
COM is refused in Session 0, and audit records contain values read back from
the live Office application rather than unverified intent. Capabilities with
no explicit overwrite mode refuse existing destination artifacts.

`batch.convert` and `batch.replace_text` are asynchronous at the sidecar
boundary: `office.command.execute` returns a `job_id` immediately, callers poll
`office.job.get`, and `office.job.cancel` is observed between files. The pipe
delivers `office.job.progress` notifications plus job/application/document,
security, and modal events. `office.host.ping` reports Host state without
attaching to or starting an Office application. Job state is intentionally
process-local for M1; durable recovery remains the later `dcc-mcp-job` adapter.

Presentation templates are external, versioned folder packages. The Host
discovers packages from the release bundle, `%LOCALAPPDATA%\dcc-mcp\office-templates`,
or repeatable `--template-dir=<path>` arguments and advertises only validated,
materialized packages in the handshake. See
[`templates/README.md`](./templates/README.md) for the package contract and the
resolvable `brand://dcc-mcp/studio-light` example.

Host runtime settings use defaults → optional adjacent JSON → environment →
CLI precedence. JSONL request logs carry correlation, outcome, and duration
without payloads; `--parent-pid` and cancellable pipe I/O prevent orphaned
Office processes. Handshake now probes installation without launching an
empty PowerPoint window. See [`docs/operations.md`](./docs/operations.md).

## Quickstart

C# development uses [vx](https://github.com/loonghao/vx) (universal version
executor): `vx.toml` pins the .NET 8 LTS SDK and `vx.lock` makes installs
reproducible. CI installs the same toolchain through the official
[`loonghao/vx`](https://github.com/loonghao/vx) GitHub Action.
The Rust workspace requires Rust 1.88 or newer (the official MCP SDK's MSRV),
and CI checks both that minimum and current stable.

```bash
cargo test            # protocol/IR round-trips, policy defaults, no Office required
cargo run -p dcc-mcp-office-mcp-server -- --help
vx setup              # install the pinned .NET 8 LTS SDK into the vx store
vx run build          # build office-host with the vx-managed SDK
vx run self-test      # host self-test (compile + inspect round-trip, no Office needed)
```

With Microsoft Office installed, the real COM legs run too — the Rust client
drives a live host over the named pipe and validates PDF export, replace-text
and slide previews end to end:

```powershell
dotnet build dotnet/Office.Automation.Host          # or: vx run build
dotnet/Office.Automation.Host/bin/Debug/net8.0-windows/dcc-office-host.exe --app=powerpoint --self-test-com
$env:DCC_OFFICE_HOST_EXE = (Resolve-Path "dotnet/Office.Automation.Host/bin/Debug/net8.0-windows/dcc-office-host.exe").Path
cargo test -p dcc-mcp-office-client --test pipe_contract   # skips gracefully without Office
```

Prefer a system SDK? The same commands work without the `vx` prefix:

```bash
dotnet build dotnet/Office.Automation.Host
```

## CI / CD

- `.github/workflows/ci.yml` — Rust fmt/clippy/test, skill lint + dashboard
  e2e, and the C# host build/self-test (Windows, via `loonghao/vx`).
- `.github/workflows/publish-host.yml` — builds the complete Host bundle as a
  short-lived verification artifact, including the reference MCP server, on
  every distribution-related change.
- `.github/workflows/release.yml` — release-please automated versioning and
  releases: merging the release PR creates the immutable Rust source tag and
  attaches the Host and MCP server binaries, install bundle, manifest,
  checksums, SPDX SBOM, and GitHub attestations. See
  [`docs/distribution.md`](./docs/distribution.md).

## Repository roadmap

The `M` identifiers below are repository implementation checkpoints, not the
proposal's delivery phases or the tool registry's `P` support priorities. The
[canonical crosswalk](./docs/README.md#delivery-vocabulary) records how the
three dimensions relate.

| Milestone | Content | Acceptance (proposal §26/§27) |
|---|---|---|
| M0 | office-rpc/1 schema + C# host skeleton (handshake/STA queue, no COM) | contract tests green without Office |
| M1 | Open XML worker + COM sidecar MVP: named-pipe server, STA busy/modal ladder, batch convert / replace_text dry-run+commit / inspect / slide previews+overflow (PowerPoint, Word, Excel) | the 12 MVP criteria in §27 |
| M2 | deck generate pipeline (template registry → IR → OpenXML → COM finalize → previews → validation loop) — core pieces live here (IRs, brand:// registry, compile + finalize + render); the pipeline ships in dcc-mcp-PowerPoint | shipped in dcc-mcp-PowerPoint |
| M3 | Graph connector + Office.js add-in | cloud file scenarios |
| M4 | Visio/Project/Access + ecosystem (marketplace, SUA pack) | §26 Phase 4/5 |

## License

MIT
