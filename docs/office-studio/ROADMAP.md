# Delivery roadmap

All tasks implement the product direction in PRD.md. A task is complete only
when its required observable behavior works and its evidence is recorded.
The planning documents themselves do not complete any implementation task.

## Task 01: Usable project workspace inside the existing editor

Deliver a running GUI with persistent project navigation, real imported
materials, current and historical Office files, simple manual edit/save,
candidate registration/adoption, conflict handling, and PDF source/freshness
display.

Provide a deterministic external inspection and candidate-registration entry.
Use a real changed file to prove the boundary. No simulated OfficeCLI execution.

This task does not require OfficeCLI installation, ppt-master execution, DSH,
new PDF conversion, a model API key, release signing, or a second harness.
See TASK-01.md for the full acceptance criteria.

## Task 02: OfficeCLI and a dependable delivery path

Add a thin OfficeCLI adapter using its real installed version and capabilities.

Required outcomes:

- Inspect a received DOCX/XLSX/PPTX and modify a working copy with targeted
  operations.
- Capture actual commands, structured results, warnings, and rollback state.
- Flush/close before cross-program handoff.
- Register and review real outputs through the Task 01 artifact model.
- Verify the intended edit and reopen outputs in the GUI for each supported
  format.
- For a selected XLSX sample, modify an input and check the required dependent
  result. Add a chosen recalculation route where the tool's results/caches are
  insufficient.
- Select one formal PDF renderer for a given export; record its version and
  scope, show the generated PDF, and invalidate it after a source change.

Start by checking the existing GenOffice PDF pipeline. Use LibreOffice where it
is the chosen conversion/recalculation path or where export scope requires it.
The inspected headless spreadsheet path exports all visible, non-removed sheets;
ordinary GUI export defaults to the active sheet. Older documentation differs.
Verify the requested scope through the actual chosen entry and resulting PDF.

A completed command does not automatically mean a candidate is accepted or the
project is delivered.

## Task 03: ppt-master workflow integration

[Task 03A](TASK-03A.md) implements a local wizard for new presentations.
It uses the skill's page converter and the native Slides session. The rest
of Task 03 still covers full skill orchestration, revision of an existing
native presentation, and delivery of a tracked final PDF.

Inspect the actual installed skill before adapting anything. Preserve its
workspace and generation/revision rules.

Prove one real presentation workflow from materials to a generated or revised
PPTX, review it in the existing editor, make a manual adjustment, and continue
from that latest saved PPTX through the skill's correct revision route.

Register source materials, skill/workflow version, run outputs, candidate
versions, and the final PDF. Do not overwrite manual changes by regenerating
from an obsolete SVG workspace. Do not rewrite the entire skill to use
OfficeCLI.

## Task 04: Consolidation and everyday use

Improve the interaction based on the first real projects:

- Clear capability status and useful failure messages.
- Efficient navigation among materials, artifacts, and the active editor.
- Reliable restart, reopen, and project movement.
- Repeatable local startup and a suitable Apple Silicon build.
- Focused maintenance boundaries for future upstream syncs.

Package/sign only when distribution is actually needed. Preserve the upstream
platform design; do not promise Windows acceptance before running it.

## Optional DSH integration

Add this only when a concrete task needs an existing remote or offline worker.
Inspect dsh-op-offline's current interface in that project first. Keep task
identity, recipient, input version, and output provenance intact.

DSH is not a prerequisite for Tasks 01 through 03. AionUi reuse is a separate
decision within the existing execution system, not a new desktop dependency here.

## Implementation rhythm

Finish each usable slice and report the actual commit, checks, GUI evidence,
remaining limitations, and a short review procedure. Task 01 is the immediate
Codex assignment. Later tasks are a plan, not authorization to silently add a
new agent platform or an unbounded set of integrations.

Do not spend time on a broad benchmark or speculative engine replacement.
Resolve a concrete file or workflow gap when it appears.
