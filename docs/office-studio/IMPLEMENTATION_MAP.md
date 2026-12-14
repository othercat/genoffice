# Inspected implementation map

This map records read-only source inspection, not a successful local build or
Office compatibility test.

Repository: othercat/genoffice.
Code baseline: [fa5b3a04aaaa15781f5ec38645cbbb2f7bb7490f](https://github.com/othercat/genoffice/tree/fa5b3a04aaaa15781f5ec38645cbbb2f7bb7490f).
Inspection date: 2026-12-14 (Asia/Shanghai).

Follow links relative to this repository when implementing against its newer
commits. Inspect actual code before assuming an API remained unchanged.

## 1. Repository rules

[CLAUDE.md](../../CLAUDE.md) requires semantic theme tokens for UI chrome,
consistent command routing in Docs, correct preload/main-process rebuilds, and
localization through the existing dictionaries.

[CONTRIBUTING.md](../../CONTRIBUTING.md) requires English code/comments/docs,
focused changes, appropriate tests, and open/save round-trip preservation. It
also explains which UI/Office acceptance drivers remain local rather than
committed or added to CI.

The contribution process described there concerns the upstream mirror. This
fork's implementation work should use a focused feature branch and retain the
upstream license/notices. Do not modify the reserved enterprise directory.

## 2. Development commands

Sources: [root package.json](../../package.json),
[shell package.json](../../apps/shell/package.json),
[Sheets package.json](../../apps/sheets/package.json),
[preload preparation](../../tools/build-stale-preloads.mjs).

| Entry                                     | Observed meaning                                                     |
| ----------------------------------------- | -------------------------------------------------------------------- |
| Node >=22.12.0, npm >=10                  | Root package engine requirements                                     |
| npm run dev                               | Starts all renderer dev servers and the unified shell                |
| npm run build                             | Builds Docs only                                                     |
| npm run build:all                         | Builds all editor applications, CLI, and shell                       |
| npm run shell                             | Runs build:all, then starts Electron with apps/shell                 |
| npm run native:build -w @genoffice/sheets | Builds the host-architecture Rust sidecar                            |
| npm run dist:mac                          | Release build, including universal sidecar preparation and packaging |

The dev command's predev step builds missing/stale editor and preload outputs.
The first Sheets build may require Rust even when the intended activity is only
opening a workbook.

Unpackaged runs use a development userData profile. The shell supports the
GENOFFICE_USER_DATA override for isolated local checks. Avoid release signing
and Universal packaging as prerequisites for the first M1 GUI.

These are defined entry points, not commands already run by the planning task.

## 3. Shell and persistent panels

Sources:

- [AppFrame](../../apps/shell/src/renderer/src/AppFrame.tsx)
- [Home](../../apps/shell/src/renderer/src/Home.tsx)
- [TabBar](../../apps/shell/src/renderer/src/TabBar.tsx)
- [TabManager](../../apps/shell/src/main/tab-manager.ts)
- [Tabs API](../../apps/shell/src/shared/tabs-api.ts)

AppFrame renders TabBar and Home. Home becomes hidden when a document tab is
active. Editors are WebContentsView instances managed by TabManager. Its normal
content bounds start below the tab strip and use the remaining window area.

A persistent studio panel therefore needs an explicit layout/inset integration.
Adding a panel only to Home will not keep it visible during document editing.
Preserve resize, UI scaling, and presentation-fullscreen branches.

## 4. Existing folder browsing

Sources:

- [Folder roots](../../apps/shell/src/main/folder-roots.ts)
- [Folder tree](../../apps/shell/src/main/folder-tree.ts)
- [Per-folder watch](../../apps/shell/src/main/per-folder-watch.ts)
- [Shell main](../../apps/shell/src/main/index.ts)

The shell already supports local folder roots, file browsing, recent/starred
files, and filesystem-triggered list/index refresh. Some files and directories
are filtered from the ordinary file tree.

Reuse these navigation capabilities. Studio artifacts and run state still come
from the explicit workspace model; filesystem appearance alone does not prove a
completed or accepted production stage.

## 5. Typed IPC boundary

Sources:

- [Home API](../../apps/shell/src/shared/home-api.ts)
- [Shell preload](../../apps/shell/src/preload/index.ts)
- [Shell main](../../apps/shell/src/main/index.ts)

Use a focused studio API/channel module alongside the existing interfaces.
Expose controlled project operations through preload and the Electron main
process. Do not give the React renderer a separate direct-filesystem persistence
implementation.

Reuse the same non-Electron storage logic from the CLI.

## 6. Existing project storage

Sources:

- [Project types](../../packages/project-store/src/types.ts)
- [Project store](../../packages/project-store/src/store.ts)
- [Project IPC](../../packages/project-store/src/ipc.ts)
- [Package configuration](../../packages/project-store/package.json)

The package is a local project/document/chat persistence implementation with no
Electron dependency. Existing storage under userData includes a project index,
per-project JSON, and per-file chat JSONL.

ProjectData currently contains identity, name, timestamps, and files. The index
maps file paths to projects and stable chat identities. Its project timeline
aggregates chat messages. Tool details may be truncated; attachments are path
references.

This is useful existing infrastructure. It is not yet the workflow/run/artifact
contract described in this planning set. Extend it additively with a root-backed
studio model and a clear authority boundary.

## 7. Editor save and external-change support

Sources:

- [Docs external-change detection](../../apps/docs/src/main/external-change.ts)
- [Docs atomic write](../../apps/docs/src/main/atomic-write.ts)
- [Shell atomic write](../../apps/shell/src/main/atomic-write.ts)
- [Document tab actions](../../apps/shell/src/main/tab-document-actions.ts)
- [Window close guard](../../apps/shell/src/main/window-close-guard.ts)

Existing code contains dirty/close/save behavior and external file checks. Docs'
external-change path can use mtime/size before reading hashes. Candidate adoption
is an explicit version boundary: perform a direct final hash check there even if
a lightweight watcher did not notice a change.

Use the editor's actual save result. Preserve its normal confirmation and
failure behavior. Inspect each editor separately before claiming equivalent
reload support across Docs, Sheets, and Slides.

## 8. Open/focus versus reload

Sources:

- [CLI open](../../packages/cli/src/commands/open.ts)
- [Control server](../../apps/shell/src/main/control-server.ts)
- [Control handlers](../../apps/shell/src/main/control-handlers.ts)
- [CLI GUI file checks](../../packages/cli/src/gui.ts)

The CLI can open a file and navigate to a slide, block, cell range, or PDF page.
Slides and blocks are zero-based; PDF page numbers are one-based.

Opening an already open path can activate its existing tab. That is not a
guarantee that the file has been read again.

GenOffice's file-writing CLI checks its published open-document registry and
normally refuses to write a file open in the GUI. OfficeCLI does not automatically
participate in that registry. The studio must coordinate the handoff explicitly.

## 9. Built-in AI visibility

Sources:

- [AI panel preferences](../../packages/ui/src/ai-panel-prefs.ts)
- [AI panel preference store](../../packages/ui/src/ai-panel-prefs-store.ts)
- [Settings modal](../../apps/shell/src/renderer/src/SettingsModal.tsx)
- [Shell main](../../apps/shell/src/main/index.ts)

Existing preferences control sidebar and selected-text AI affordances. These are
soft visibility controls: explicit menu/shortcut entry points can still reveal
the AI panel, and the shell still registers AI IPC.

A stronger uniform AI-disable mode would be new work and is not required for
Task 01. Hiding the UI is not proof that AI packages have been removed from the
runtime. The first milestone needs basic project/editor operation without
invoking another model or requiring credentials; optional entry points may remain.

## 10. Existing PDF export

Sources:

- [Headless export documentation](../headless-pdf-export.md)
- [CLI convert](../../packages/cli/src/commands/convert.ts)
- [CLI app exporter](../../packages/cli/src/formats/app-export.ts)
- [CLI resources](../../packages/cli/src/resources.ts)
- [Shell headless export](../../apps/shell/src/main/headless-export.ts)
- [Sheets export and scope selection](../../apps/sheets/src/renderer/page-layout-actions.ts)
- [Sheets headless request handling](../../apps/sheets/src/renderer/App.tsx)

DOCX/XLSX/PPTX conversion routes can invoke the packaged or development
application's hidden-window export path. The app uses the corresponding editor's
export implementation and checks that an output was produced.

A source-defined example after a full build is:

```bash
node packages/cli/dist/genoffice.cjs convert "/absolute/path/report.docx" \
  --to pdf --out "/absolute/path/report.pdf" --json
```

This has not been executed by the planning task. It reads saved file bytes.
In the inspected source, headless spreadsheet export includes every visible,
non-removed sheet; ordinary GUI export defaults to the active sheet. The existing
headless-export document is stale on this point. Record and validate the requested
scope against the actual code and resulting PDF.

## 11. External tool evidence and limits

### OfficeCLI

Reviewed source:
[iOfficeAI/OfficeCLI at 95b66e3392a33ec6150cbb2a18b2efaa99cabf76](https://github.com/iOfficeAI/OfficeCLI/tree/95b66e3392a33ec6150cbb2a18b2efaa99cabf76).

Relevant sources:

- [MCP server](https://github.com/iOfficeAI/OfficeCLI/blob/95b66e3392a33ec6150cbb2a18b2efaa99cabf76/src/officecli/McpServer.cs)
- [Formula-cache handling](https://github.com/iOfficeAI/OfficeCLI/blob/95b66e3392a33ec6150cbb2a18b2efaa99cabf76/src/officecli/Handlers/Excel/ExcelHandler.FormulaCache.cs)
- [Exporter plugin invocation](https://github.com/iOfficeAI/OfficeCLI/blob/95b66e3392a33ec6150cbb2a18b2efaa99cabf76/src/officecli/Core/Plugins/ExporterInvoker.cs)
- [Watch command](https://github.com/iOfficeAI/OfficeCLI/blob/95b66e3392a33ec6150cbb2a18b2efaa99cabf76/src/officecli/CommandBuilder.Watch.cs)
- [PPT dump limitations](https://github.com/iOfficeAI/OfficeCLI/blob/95b66e3392a33ec6150cbb2a18b2efaa99cabf76/src/officecli/Handlers/Pptx/PptxBatchEmitter.AuxParts.cs)

The built-in MCP server exposes a general OfficeCLI command tool over stdio.
CLI and MCP share command behavior. For batch through MCP, use an input file or
argument payload rather than consuming the JSON-RPC stdin.

There is a real formula evaluator. Persistent dependent-value correctness is a
separate limit: there is no maintained cross-cell dependency graph, and stale
cache handling can remove values and request recalculation by a spreadsheet app.

PDF export uses a plugin, not a universal built-in converter. HTML preview is
generated locally; screenshots require an available browser. Watch refreshes
OfficeCLI-mediated edits, not arbitrary external changes.

Dump/replay can drop unsupported package parts, including handout masters or
embedded fonts. Preserve received files through targeted edits and actual file
snapshots.

### ppt-master

Reference inspected:
[hugohe3/ppt-master](https://github.com/hugohe3/ppt-master), particularly
[Edit Native PPTX](https://github.com/hugohe3/ppt-master/blob/main/skills/ppt-master/workflows/edit-native-pptx.md).

Verify whether this is the user's actual installed skill. Its native editing
route preserves backing data and prescribes a new revision workspace for a
delivered PPTX. Do not assume a GUI edit updates an older SVG workspace.

### LibreOffice

The official
[PDF command-line documentation](https://help.libreoffice.org/latest/en-US/text/shared/guide/pdf_params.html)
provides an established conversion route. Its presence on the user's machine and
the actual results for the selected workbook/presentation remain runtime checks.

## 12. First implementation verification

The changed packages have their own typecheck/test scripts. Relevant examples:

```bash
npm run typecheck -w @genoffice/project-store
npm run test -w @genoffice/project-store
npm run typecheck -w @genoffice/shell
npm run test -w @genoffice/shell
```

Run any other affected workspace checks and the repository's required gates.
Do not present these examples as an exemption from CONTRIBUTING.md.

The Task 01 report must separate source evidence, checks actually run, GUI
observations, and unresolved limitations.
