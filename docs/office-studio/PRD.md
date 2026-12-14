# Office Studio PRD

## 1. Purpose

Build a desktop office studio by extending GenOffice. The primary work is editing
Office documents received from other people and producing revised documents,
presentations, spreadsheets, and PDFs through Codex.

The user assigns work in Codex. The desktop application is where the user
understands the project, sees the materials and intermediate results, reviews the
document, makes small manual changes, and inspects the final delivery.

The product should make this cycle dependable:

Receive files -> prepare a working version -> run a recorded production step ->
review the output -> manually adjust -> continue from the latest saved version ->
export the agreed deliverables.

## 2. Confirmed product decisions

| ID   | Decision                                                                                                                                        |
| ---- | ----------------------------------------------------------------------------------------------------------------------------------------------- |
| D-01 | The studio is an extension of this GenOffice fork and its editors.                                                                              |
| D-02 | Codex owns task understanding, planning, skill selection, and execution decisions.                                                              |
| D-03 | The studio and the document editor form one desktop entry point.                                                                                |
| D-04 | OfficeCLI is the preferred candidate for general Office file operations, subject to actual capability checks.                                   |
| D-05 | ppt-master retains its own documented production and revision workflow.                                                                         |
| D-06 | PDF export and spreadsheet recalculation use explicit, recorded backends. LibreOffice is an available option, not a startup prerequisite.       |
| D-07 | Project inputs, working files, snapshots, and deliveries remain real files.                                                                     |
| D-08 | Project records connect inputs, workflow versions, runs, and outputs; chat history is not the execution ledger.                                 |
| D-09 | DSH is used only when the existing remote/offline execution path is needed.                                                                     |
| D-10 | AionUi is not an additional application or mandatory harness in this workflow. Any future reuse belongs to a separate DSH integration decision. |

## 3. Target environment and user

Initial acceptance targets the user's Apple Silicon Mac and the local checkout
at /Users/lirichard/Workspace/AIProjects/genoffice.

Preserve the upstream platform structure. Windows packaging, remote workers,
mobile interfaces, and multi-user collaboration are outside the first milestone.

The primary user is a technical document owner working with Codex. The UI should
show document names, materials, stages, and results. Internal process arguments,
schema versions, and tool receipts belong in an expandable detail view.

## 4. Primary scenarios

### S-01: Revise a received presentation

Import a PPTX and supporting images, retain the source, and create a working
copy. Codex uses OfficeCLI or the selected ppt-master route to make a candidate.
The studio shows the candidate and its inputs. The user adjusts a title or image
in the existing Slides editor, saves, and continues from that saved version.

### S-02: Update a workbook and a report

Import an XLSX and a DOCX or PPTX report. Codex updates data, verifies the required
formula results, and uses those results in the report. The project records which
workbook version supplied the numbers. A formula cached value is not sufficient
evidence of a successful recalculation.

### S-03: Review and deliver

The user opens the current document and its generated PDF in the same
application. The PDF record identifies the exact saved source version, renderer,
and export scope. Further edits make that PDF stale until it is regenerated.

### S-04: Resume after a break

Reopening a project restores its materials, current documents, candidate outputs,
workflow records, and completed stages from disk. No Codex conversation needs to
remain open for the studio to display those records.

## 5. Functional requirements

| ID    | Requirement                                                                                | Acceptance intent                                                                   |
| ----- | ------------------------------------------------------------------------------------------ | ----------------------------------------------------------------------------------- |
| FR-01 | Open or create a project associated with a user-selected folder.                           | Reopen the same folder and recover its records.                                     |
| FR-02 | Import received documents and materials with clear source/working/output roles.            | Originals remain unchanged during editing and candidate adoption.                   |
| FR-03 | Keep project navigation available while a document editor is active.                       | The project view remains usable in Docs, Sheets, and Slides.                        |
| FR-04 | Reuse native GenOffice editing and save behavior.                                          | Simple edits persist and reopen in each of the three Office formats.                |
| FR-05 | Store real stage artifacts and their relationships.                                        | Each artifact resolves to an existing file and a verified content hash.             |
| FR-06 | Display recorded run inputs, outputs, checks, and an optional workflow or skill reference. | The UI can explain how a selected artifact was produced.                            |
| FR-07 | Support external tool results through a deterministic registration interface.              | A genuine external candidate appears without restarting the application.            |
| FR-08 | Protect manual changes during candidate adoption.                                          | Dirty or changed baselines cannot be silently overwritten.                          |
| FR-09 | Start the next operation from the latest reconciled saved version.                         | A user edit is present in the next run's input.                                     |
| FR-10 | Report tool failure, warnings, missing dependencies, and interrupted work accurately.      | A file's existence or process exit alone cannot fabricate completion.               |
| FR-11 | Export PDFs with an explicit source version and scope.                                     | The actual exported PDF is viewable and its freshness is derived correctly.         |
| FR-12 | Use OfficeCLI for supported read/modify/check operations.                                  | At least one verified received-file revision per format is demonstrated in Task 02. |
| FR-13 | Associate ppt-master's workspace and outputs with the same project.                        | Revisions use the installed skill's correct route and current input.                |
| FR-14 | Keep built-in AI optional in studio mode.                                                  | Basic project, editor, and file-handoff workflows work with no model credentials.   |
| FR-15 | Preserve the existing local/remote execution boundary.                                     | Ordinary local work does not depend on another harness or DSH worker.               |

Task 01 implements the foundation of FR-01 through FR-10 and FR-14/FR-15.
It displays real externally registered results but does not promise to control an
existing Codex session. Full automation and export requirements belong to the
later milestones in the roadmap. Task 01 does not require a predefined workflow
to register a genuine external candidate; a lightweight record of the observed
operation is sufficient.

## 6. Interface

### Project navigation

Provide a project selector and accessible groups for source materials, working
documents, stage outputs, and deliveries. Show relevant file type, version, and
state. Preserve the familiar document-opening action.

### Editor area

Use the existing editor for the file type. Do not replace it with an OfficeCLI
HTML iframe. Keep normal selection, editing, save, zoom, and presentation
behavior. Historical snapshots open as read-only views or editable copies;
editing an immutable snapshot in place is not allowed.

### Artifact and workflow details

For the selected artifact, show its inputs, predecessor, producing workflow/run,
current review state, and derived PDF. A compact step list is sufficient.
Show actual executor state and make unavailable actions visibly unavailable.

A future "continue" action may create a request for the existing Codex/DSH path.
Task 01 must not invent an API for controlling a live Codex session. A copyable
handoff description or a documented file/CLI request is acceptable until that
integration has been validated.

## 7. Content fidelity and capability boundaries

The initial native Office scope is DOCX, XLSX, and PPTX. PDF, images, Markdown,
and other files can be materials or supported previews. Existing upstream legacy
format conversion remains available but is not an assertion of verified fidelity.

Use working copies and narrow edits for received documents. Do not make
OfficeCLI dump-to-JSON and full replay the default editing path. Retain actual
Office snapshots rather than assuming a JSON representation is a lossless
document backup.

Distinguish these outcomes:

- The file can be parsed.
- The intended edit has been applied.
- Unchanged content has survived.
- The chosen renderer displays the intended layout.
- Formulas and dependent results have been evaluated as required.
- The final document and PDF have been reopened and reviewed.

No milestone promises universal Microsoft Office equivalence, macro execution,
perfect SmartArt/OLE rendering, or full formula compatibility.

## 8. Persistent project ownership

The project directory contains the real content and the canonical studio
manifest described in the workspace contract. Codex and the GUI operate through
the same deterministic storage implementation.

Extend the existing project-store package with the required root-backed
workspace model. The existing userData chat/project store may retain its legacy
chat responsibilities and a link to the studio project. It must not become a
second editable authority for studio file versions or run status.

## 9. Non-goals for version 1

- A new planner, agent loop, model router, long-term agent memory, or harness.
- An AionUi deployment alongside Codex.
- Reimplementation of Word layout, Excel calculation, or PowerPoint rendering.
- Mandatory migration of every skill to MCP or OfficeCLI.
- A generic DAG editor, distributed scheduler, or multi-user real-time editor.
- Automatic binary merging of competing DOCX/XLSX/PPTX versions.
- A mandatory cloud service, account, subscription, or model API key.
- Repository-wide rebranding, enterprise modules, or an Office compatibility benchmark project.

## 10. Success criteria

The user can open a project, understand the source and latest version of a
document, inspect a genuinely produced candidate, manually edit and save it,
and continue from that latest version without reconstructing the process from
chat history.

The first success is a usable desktop GUI with reliable file handoff. Version 1
then adds actual OfficeCLI operations, verified PDF/recalculation behavior, and
the user's ppt-master workflow, each with real outputs and bounded evidence.
