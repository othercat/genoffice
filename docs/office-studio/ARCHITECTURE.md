# Office Studio architecture

Status: implementation design for this fork. New studio services and APIs below
are proposed, not existing upstream features.

## 1. Responsibility boundaries

| Component                 | Owns                                                                            | Does not own                                                  |
| ------------------------- | ------------------------------------------------------------------------------- | ------------------------------------------------------------- |
| Codex                     | Task reasoning, workflow selection, skill execution, interpretation of checks   | A separate studio-specific model service                      |
| GenOffice shell           | Project UI, document tabs, review, handoff, status presentation                 | Autonomous planning or scheduling                             |
| GenOffice editors         | Interactive document model, dirty state, save, normal rendering                 | Background edits made by an unrelated file tool               |
| Studio storage service    | Project manifest, artifact registration, revisions, run records, adoption rules | Document content in an alternative proprietary representation |
| OfficeCLI adapter         | Deterministic invocation, results, warnings, explicit flush/close               | User intent or general workflow planning                      |
| Skill workspace adapter   | Registering actual inputs, workspaces, outputs, and versions                    | Rewriting the skill's internal production method              |
| PDF/recalculation adapter | Explicit backend invocation and output registration                             | Claiming compatibility from a successful process exit         |
| DSH adapter, when needed  | Existing task dispatch and result handoff                                       | A new control plane in this repository                        |

The user's normal interfaces are Codex and the extended GenOffice application.

## 2. Integration approach

Extend the existing shell instead of extracting the editors into another
application. Keep upstream editing engines and menus intact wherever possible.

The active editor is an Electron WebContentsView, not a child of the shell's
React page. A persistent project/sidebar area therefore requires a coordinated
shell layout contract:

- AppFrame renders the studio navigation and detail surfaces.
- The main process applies the corresponding insets to the active editor view.
- Layout responds to resize, interface scale, tab switching, and presentation
  fullscreen.
- A collapsed panel returns space to the document.
- The editor's existing keyboard shortcuts and file actions continue to work.

Put new concerns in focused modules. Avoid growing the shell's main index or
each editor's entry file into a second application framework.

## 3. Canonical storage

Add a root-backed studio storage mode/module within @genoffice/project-store.
Reuse appropriate existing utilities and tests, while leaving the existing
chat-store format readable.

The canonical studio record lives with the user project. Local userData may
remember recently opened project roots, preferences, and chat associations.
Those entries are discoverable indexes, not independent copies of artifact
state.

Both the Electron main process and the deterministic CLI layer must use the same
validation and state-transition implementation. Renderer code calls typed IPC.
An MCP facade can expose the same operations after the CLI contract works; it
must not implement a second storage path.

See WORKSPACE_CONTRACT.md for the data model.

## 4. Minimum external integration

Task 01 needs a way for an external process to inspect a project and register a
candidate. Extend the existing GenOffice CLI with a clearly documented studio
namespace, or provide a small repository-owned CLI entry using the same module.

The proposed operations are:

| Operation          | Purpose                                                                                             |
| ------------------ | --------------------------------------------------------------------------------------------------- |
| inspect-project    | Return project revision, working documents, artifacts, and runs.                                    |
| register-candidate | Register an existing output file with an exact known input reference or an explicitly unknown base. |
| inspect-artifact   | Return provenance and actual file validation results.                                               |
| record-run         | Record an observed external operation and its receipts.                                             |
| request-adoption   | Apply the same baseline and dirty-state rules used by the GUI.                                      |

Only inspect-project and register-candidate need an external entry in Task 01.
The other operations may remain internal or be exposed in later tasks. Candidate
adoption in Task 01 is coordinated by the GUI/main process; an external CLI must
not assume an unavailable editor state means that the editor is clean.

These names express the desired contract. Final command spelling must be recorded
in the task's implementation report and help output. Do not document an
unimplemented command as usable.

Candidate registration is not execution. Importing a file must say that it was
externally supplied, unless an actual command and result are recorded. A "run
completed" state requires real completion evidence.

Do not assume there is an available API to submit work to the user's active
Codex conversation. Until validated, the studio may provide a copyable request
containing project ID, root, input artifact, expected result, and relevant
workflow reference.

## 5. Document handoff

### Begin work

1. Resolve the selected logical document and its working file.
2. Check the editor's actual dirty state.
3. Save using the existing editor command if the user chose to save.
4. Await successful save, read the resulting bytes, and capture/deduplicate a
   checkpoint.
5. Record the exact input artifact, file hash, and manifest revision.
6. Prepare a separate output path for the producer.

Never infer save success merely from a tab title or a timer.

### Produce a candidate

The producer modifies a separate file. OfficeCLI resident sessions explicitly
flush and close before another program consumes their output. Register the real
result only after it exists and can be read. Record warnings and validation
results, including partial or unsupported operations.

### Adopt a candidate

Acquire a short per-document handoff guard that suspends new edits and saves.
Wait for any in-flight save to finish before taking the manifest mutation lock.
Under the handoff guard, re-read the working file's content hash, the current
accepted artifact, and the GUI dirty state immediately before applying the result.

If the baseline is unchanged and the editor is clean, preserve the previous
checkpoint, persist a pending adoption record, and replace the working file
atomically. Explicitly reopen/reload the editor. Match the acknowledgement to the
document ID, editor session, adoption operation, and expected loaded hash; ignore
stale acknowledgements. The replaced editor session must lose write authority.

Release the guard only after verified loading or a preserved failure state.
If file adoption succeeded but the editor failed to load it, report "file
adopted; editor reload failed", retain both versions, and allow a safe retry.
Do not show the old canvas as a successfully completed handoff.

If the baseline changed, retain the candidate as a conflict. The user may review
it separately or request a new run against the current version. Do not overwrite
the new work.

Saving a dirty document during this process creates a new baseline. It does not
make an older candidate automatically safe to adopt. Re-evaluate the conflict.

For Task 01, it is acceptable to close the clean tab and reopen the accepted
working file. Repeating an "open" call that only activates an existing tab is not
proof of a reload.

### Manual edits

Use the existing editor save path. Reconcile successful saves into a new
checkpoint when the hash changes. Coalesce duplicate/no-op saves.

If a save has occurred but reconciliation is incomplete, show that state and
capture the latest saved bytes before the next run. Never silently supply an
older artifact to Codex.

## 6. Minimal concurrency and recovery

Use a short-lived per-project filesystem lock around manifest updates, an
expected revision check, and atomic manifest replacement. A lock conflict returns
a structured retryable result; the system does not invent a distributed lock
service.

Write immutable artifact bytes before adding their manifest reference. If the
process dies before registration, the file remains unregistered and cannot be
displayed as a successful stage. If metadata references a missing file, show a
missing-artifact state without fabricating a substitute.

Candidate adoption persists a small recovery record before changing the working
file. On restart, compare the intended old/new hashes and reconcile the working
file and manifest. If the working file matches neither hash, preserve that third
version and both snapshots, and surface a recovery conflict; never roll it back
over newer content. Recovery updates only the affected document/transaction
references, not an old copy of the whole project manifest. Preserve unrelated
document updates and do not report success while file and metadata disagree.

A file watcher invalidates cached views. It does not decide that work has
succeeded, that a PDF is current, or that an open editor can discard dirty data.

## 7. Workflow and executor records

A workflow describes the method, steps, skill/tool references, and parameters.
A run records an actual execution against exact inputs.

Codex remains responsible for choosing and executing that method. The studio
renders the recorded steps and actual output. There is no autonomous scheduler
behind the workflow view.

A local helper may execute a fixed operation such as PDF conversion. That helper
must have bounded inputs and report the actual result. It must not grow into
another general-purpose agent.

## 8. Tool-specific boundaries

### OfficeCLI

Use the CLI directly when a local script is the simplest path. Its existing MCP
server is also available. Do not add a compulsory extra MCP hop.

Capture structured success, warnings, per-item results, and rollback state.
Prefer targeted edits to copies of received files. Keep full Office snapshots;
dump/replay is not the default preservation strategy.

### ppt-master

Detect the actual installed skill and version. The reference project reviewed
during planning was hugohe3/ppt-master; that is an assumption to verify, not
permission to overwrite an existing user skill.

Keep its own production workspace, original native backing, and revision rules.
Associate its sources and results with studio artifacts. Do not redirect all of
its Python/SVG operations through OfficeCLI.

### PDF and spreadsheet recalculation

Select and record a formal renderer per export. Reuse GenOffice's existing
export path where it satisfies the requested scope. LibreOffice may supply
conversion or recalculation when needed.

The inspected source exports all visible, non-removed sheets on the headless
spreadsheet path, while ordinary GUI export defaults to the active sheet. The
older headless PDF document is stale on this point. Select and verify the actual
requested sheet/page scope rather than treating the two entry points as equal.

Always export saved input bytes. Record source hash, renderer/version, options,
and sheet/page scope. Treat a changed source or dirty editor as requiring a new
delivery check. Recalculation is a separate operation with required output-cell
checks; generating an XLSX is not evidence that those checks passed.

### DSH

Keep local operation independent of DSH. If later needed, adapt the existing
task/result interface after inspecting it in that project. Do not invent its
schema or add a second harness here.

## 9. Built-in AI in studio mode

Basic studio operation must not require invoking built-in AI or supplying model
credentials. Reuse existing visibility preferences to keep the main workflow
focused; optional AI entry points may remain.

Existing sidebar preferences only partially hide AI: explicit menus or shortcuts
can still reveal it. Do not describe that as a complete runtime shutdown. A
stronger unified disable mode is later work if the user actually needs it.
Dependency trimming is justified only by an observed startup or resource issue.

## 10. Validation approach

Test the state transitions that can lose work: dirty saves, stale candidate
adoption, content-hash changes, missing files, interrupted metadata writes, and
PDF freshness. Preserve upstream round-trip requirements when modifying
open/save paths.

Use the existing CUA/EGO setup or local manual interaction for the visible GUI
acceptance. Follow repository rules for local automation drivers; do not add a
new browser harness or a broad compatibility benchmark.

Source inspection is not runtime validation. The implementation report must name
the commands actually run, the files actually opened, and the remaining limits.
