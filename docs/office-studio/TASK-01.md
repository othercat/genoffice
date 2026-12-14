# Task 01: A real project workspace inside GenOffice

See the [delivery report](reports/TASK-01.md) for the implementation, launch commands and acceptance evidence.
Code baseline: fa5b3a04aaaa15781f5ec38645cbbb2f7bb7490f.
Primary acceptance machine: the user's Apple Silicon Mac.

## 1. Outcome

Deliver a running GenOffice GUI that Richard can use to open a project, inspect
materials and stage outputs, edit real documents with the existing editors,
save versions, inspect an external candidate, and safely adopt it.

Keep working until that visible and persistent loop is usable. A mockup, static
page, storage schema, or CLI-only demonstration is insufficient.

## 2. Read before implementation

Read applicable local AGENTS.md files, root CLAUDE.md and CONTRIBUTING.md, then
the full planning set listed in README.md.

The user's fork may have advanced beyond the reviewed baseline. Inspect the
actual checkout and origin/main. Preserve new changes; do not reset to the
baseline merely to match this document.

## 3. Required implementation

### A. Studio project storage

Extend @genoffice/project-store with the root-backed model and transitions from
WORKSPACE_CONTRACT.md. Keep legacy chat/project data readable.

Support project creation/opening, material import, logical Office documents,
immutable stage snapshots, candidate registration, exact version relationships,
and restart. Use real files and content hashes.

### B. Persistent UI around the existing editors

Add project navigation and artifact/run details to the existing shell.
Coordinate AppFrame and TabManager view bounds so these controls remain available
while Docs, Sheets, and Slides are active.

Support panel collapse, window resize, the existing interface scale, and
presentation fullscreen. Keep the central editor and normal editing commands.

Provide useful empty/error/missing-file states. Do not populate fake successful
runs to make the interface look complete.

### C. Native editor save and version capture

Import controlled DOCX, XLSX, and PPTX samples and open them through the existing
editors. Make and persist a simple manual change in each format.

Expose a clear save/checkpoint action and reconcile successful native saves.
Deduplicate unchanged bytes. If an editor save cannot yet be reconciled
automatically, show an explicit pending state and reconcile before any run or
candidate adoption. Do not let the next input point at an older saved artifact.

Historical snapshots must open without allowing in-place modification of the
immutable bytes. Use a read-only view or an editable working copy.

### D. External candidate handoff

Provide an external project-inspection and candidate-registration entry using the
same storage module as the GUI. Implement it in the existing CLI or a focused
repository entry; document the exact command and JSON result.

Generate one genuinely changed candidate outside the active GUI session, using
an existing GenOffice CLI capability or another deterministic local operation.
Register it with its exact base. The studio must display it without restarting.

This is an external-file handoff proof. It must not claim that OfficeCLI or
ppt-master has been integrated before those tools actually run.

Allow an unknown-base candidate to be viewed, with its missing relationship
clearly shown. Do not allow it to replace the current file in Task 01. Registering
a real candidate needs no predefined workflow or mandatory workflow editor.

### E. Safe adoption and reload

Implement baseline/hash/dirty checks under a short per-document handoff guard,
preservation of the previous checkpoint, recoverable adoption, and explicit
editor reload/reopen. Wait for in-flight saves and reject stale load receipts.
Persist recovery intent before replacing a working file. Preserve and report a
third working-file hash encountered during recovery; do not roll it back. Limit
recovery changes to the affected document so other project updates survive.

Test a stale candidate after the user has saved a newer version. Saving a dirty
document cannot bypass the baseline comparison. Ensure the previous editor model
cannot later write its old content over the accepted candidate.

### F. PDF relationship display

Open a real PDF and associate it with a saved source version only when it was
actually exported from that version. Show current, stale, unlinked, missing, and
reconciliation-pending states using the contract. Check real working-file hashes
when reopening a project.

Reuse an existing export route if it is convenient for the sample. Building a
new PDF adapter or installing LibreOffice is not required in Task 01.

### G. Studio mode and independence

Make basic project/edit/review work usable without invoking built-in AI or
supplying model credentials. Reuse existing visibility preferences where useful.
Optional AI entry points may remain; a uniform runtime-disable feature is not
required for Task 01.

No independent AionUi, Codex replacement, DSH requirement, or additional agent
loop may be introduced. Full removal of unused AI dependencies is not required.

## 4. Acceptance scenarios

| ID  | Scenario                                                                                                               | Required observation                                                                                                                                    |
| --- | ---------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------- |
| A01 | Launch the real application and open a project.                                                                        | Native Electron window, persistent studio navigation, real editor tabs, documented launch command.                                                      |
| A02 | Import DOCX/XLSX/PPTX plus one supporting material; register two stage outputs.                                        | Correct file identity and role, stable state after closing/reopening the project, no same-name collision.                                               |
| A03 | Edit a paragraph, a cell, and a slide title in the three editors.                                                      | Each edit survives save, close, and reopen in its original Office format; source hashes remain unchanged.                                               |
| A04 | Attempt navigation/adoption/close with dirty data or a failed save.                                                    | Save/discard/cancel semantics remain meaningful; cancellation preserves content; save failure does not advance the version.                             |
| A05 | Register and adopt a genuinely different candidate based on V1.                                                        | The file appears without app restart, V1 remains available, the new current document and loaded bytes agree.                                            |
| A06 | Save V2 after creating a V1-based candidate, then try adoption.                                                        | The conflict is visible, V2 remains current, the candidate remains reviewable; missing or externally changed working files are detected by actual hash. |
| A07 | Export a real PDF from saved V1, then save V2; also import an unlinked PDF and exercise pending save reconciliation.   | The known export becomes stale, the arbitrary PDF stays unlinked, and pending reconciliation cannot claim currentness.                                  |
| A08 | Restart normally and interrupt an adoption at a controlled boundary; include an unexpected third working-file version. | History persists; recovery reconciles old/new states or preserves the third version as a visible conflict, without losing unrelated document updates.   |

Use a small reproducible synthetic project. Do not need customer files to begin.
Do not expand A03 into an exhaustive Office benchmark. This milestone proves the
selected edits and handoff, not all formulas, animations, or complex layouts.

## 5. Development and validation

Use the repository-defined npm workspaces and the existing build scripts.
Node >=22.12.0, npm >=10, and a host Rust toolchain are relevant prerequisites.

- "npm run dev" starts the complete development shell.
- Its predev step may build missing editor/preload outputs and the Sheets sidecar.
- "npm run build" alone builds Docs, not the complete studio.
- "npm run build:all" or "npm run shell" is the full build/start path.
- Universal packaging, signing, and notarization are not first-run requirements.

Use the existing development userData isolation. Do not accidentally point the
modified application at a production profile while testing storage changes.

Add meaningful tests for the state transitions and recovery behavior. Follow
upstream requirements for round-trip preservation when touching open/save code.
Renderer-only visual changes do not need tests that merely repeat markup.

Run the changed-workspace checks during development, then the checks required by
CONTRIBUTING.md before reporting completion. Record command, result, and any
pre-existing or environment failure separately. Do not mark an unrun gate as
passed or repair unrelated engines just to broaden the task.

Perform the visible acceptance in the real GUI using the existing CUA/EGO tools
or local manual operation. Respect repository rules that keep local Office/UI
automation drivers out of the committed tree and CI.

## 6. Deliverables

1. The implementation, in focused commits.
2. A repeatable synthetic sample or sample-generation procedure.
3. A task report at docs/office-studio/reports/TASK-01.md with actual commit(s),
   environment, launch command, acceptance results, checks, and known limits.
4. GUI screenshots or a short recording sufficient to show the real workflow.
   Keep evidence reproducible and free of business data.
5. A short review procedure Richard can follow in the running application.

If part of acceptance is unavailable, keep the observed result and exact blocker
visible. Do not call the task complete based only on a successful build.

## 7. Scope boundary

Complete Task 01 before beginning full OfficeCLI or ppt-master integration.
The roadmap explains those next tasks. Fix issues necessary to make this slice
usable, but do not add a generic workflow scheduler, another harness, a new
database platform, or a rewritten document engine.
