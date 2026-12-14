# Codex kickoff: implement Office Studio Task 01

Use this as the implementation assignment in the local Codex project.

---

Work in /Users/lirichard/Workspace/AIProjects/genoffice, whose origin is
https://github.com/othercat/genoffice.

Implement the Office Studio plan under docs/office-studio. The immediate scope is
Task 01: a real, usable project workspace inside the existing GenOffice desktop
application. Continue through a running GUI and real file handoff; do not stop
after analysis, scaffolding, storage types, or another plan.

## 1. Establish the actual checkout

Inspect git status, branch, remotes, and HEAD. Read applicable AGENTS.md files,
root CLAUDE.md and CONTRIBUTING.md, then every document in the reading order of
docs/office-studio/README.md.

Fetch origin and obtain the planning documents from origin/main without losing
local work. The source inspection baseline was
fa5b3a04aaaa15781f5ec38645cbbb2f7bb7490f; it is a reference, not a reset target.

Create or continue a focused feature branch named feat/office-studio-task-01
from the appropriate updated base. Preserve unrelated local changes. If necessary,
use an isolated worktree and explain its path. Do not discard, clean, force-push,
or reset user work to make the checkout convenient.

## 2. Follow the established product boundary

Codex remains the task and workflow decision maker. Extend this editor's shell
with project materials, stages, artifacts, provenance, and file handoff.

Reuse the existing Docs, Sheets, Slides, PDF, and other relevant editors.
OfficeCLI and ppt-master remain external production tools. DSH is optional.
Do not introduce AionUi as another harness, a new agent loop, a workflow
scheduler, a model-key prerequisite, or a rewritten Office engine.

The studio workspace contract is proposed new behavior, not an upstream API.
Implement it additively within the existing project-store package and a small
typed integration layer. Keep legacy project/chat data readable.

## 3. Deliver Task 01 completely

Implement the persistent project UI around the actual editor WebContentsViews,
including the coordinated bounds/insets. A Home-only side panel does not satisfy
the requirement.

Use real files in a project directory separate from this source repository.
Provide materials, working documents, immutable snapshots, known and unknown-base
candidates, and workflow/run details that reflect actual recorded activity.

Reuse the existing editor save commands. Capture successful saved versions,
protect dirty content, and make the latest saved version the next operation's
input.

Provide deterministic external project inspection and candidate registration.
Produce one genuine externally changed candidate, register it, review it, and
adopt it through guarded baseline/hash/dirty-state checks and an explicit editor
reload. Match load receipts to the correct document/session/operation/hash.
Preserve the original and prior versions. Recover an interrupted adoption;
preserve any unexpected third working-file version as a visible conflict.

Show PDF source/freshness relationships using a real PDF exported from a known
saved source. Arbitrary imported PDFs stay unlinked; saved-but-unreconciled
working bytes must not appear current. Do not pretend that OfficeCLI execution,
a new PDF adapter, or ppt-master automation is already done.
Those integrations belong to the later roadmap tasks.

Basic studio operation must not require invoking built-in AI or supplying model
credentials. Existing optional AI entry points may remain. Do not spend the first
milestone removing every AI dependency.

## 4. Build and verify in the real application

Use the package.json commands that actually exist. The full development entry is
npm run dev; its preparation may build missing preloads and the Sheets Rust
sidecar. npm run build builds Docs only. Use npm run build:all or npm run shell
when a full build/start is needed.

Use the existing development profile or an explicit isolated GENOFFICE_USER_DATA.
Do not require a signed DMG or Universal release before showing the GUI.

Use a small reproducible synthetic project containing DOCX, XLSX, PPTX, a material,
and a real PDF. Perform all Task 01 acceptance cases, including:

- Real project navigation while each Office editor is active.
- A manual text/cell/slide edit that survives save and reopen.
- Real candidate adoption with the old version preserved.
- A stale candidate after a newer manual save.
- Dirty and save-failed state handling.
- PDF stale and unlinked states.
- Normal restart and an interrupted adoption boundary.

Use existing CUA/EGO capabilities or local manual operation for visible checks.
Do not add a new automation harness or commit local Office/UI drivers prohibited
by repository rules.

Add meaningful tests for storage/state transitions and any touched open/save
behavior. Run changed-workspace checks and required repository gates. Record
baseline/environment failures separately; never claim an unrun or failed check
passed. Avoid unrelated engine refactors.

## 5. Finish with a reviewable result

Write docs/office-studio/reports/TASK-01.md in English with actual commits,
environment, exact launch command, implemented interfaces, acceptance evidence,
checks, remaining limitations, and a short user review procedure.

Provide screenshots or a short recording of the real application. Clearly label
any acceptance item that remains blocked; a static mockup does not satisfy it.

Commit the implementation in focused English commits and push the feature branch
to the user's origin when the work is ready. Provide the branch and commit IDs.
Do not automatically merge implementation into main.

Report to Richard in Chinese: what now works, how to launch it, what to inspect
in the GUI, what was actually tested, and any concrete remaining issue. Finish
Task 01 before starting the full OfficeCLI or ppt-master milestones.
