# Office Studio planning baseline

The [Task 01 delivery report](reports/TASK-01.md) covers the first working build, native acceptance and remaining limits.
The [Task 03A presentation wizard](TASK-03A.md) covers local chapter authoring, the PPT Master 7 converter and the live editor checks.
Date: 2026-12-14 (Asia/Shanghai).
Owner: Richard Li.
Repository: [othercat/genoffice](https://github.com/othercat/genoffice).
Reviewed code baseline: [fa5b3a04aaaa15781f5ec38645cbbb2f7bb7490f](https://github.com/othercat/genoffice/tree/fa5b3a04aaaa15781f5ec38645cbbb2f7bb7490f).

## Product decision

Extend the existing GenOffice desktop editor into a project-aware office studio.
Codex remains the user's primary task and project execution interface. The studio
shows project materials, real document versions, workflow records, and results,
and provides the existing editors for review and manual adjustments.

OfficeCLI and skills such as ppt-master are production tools invoked by Codex.
LibreOffice may supply PDF conversion or spreadsheet recalculation where required.
DSH is an optional existing execution path. Opening the studio must not require
DSH, AionUi, a model API key, or another agent harness.

"Office Studio" is a working feature name, not a repository-wide rebranding task.

## Read order

1. [PRD](PRD.md): product requirements and scope.
2. [Architecture](ARCHITECTURE.md): ownership, integration boundaries, and file handoff.
3. [Workspace contract](WORKSPACE_CONTRACT.md): proposed persistent project and version model.
4. [Implementation map](IMPLEMENTATION_MAP.md): inspected code paths and commands.
5. [Roadmap](ROADMAP.md): delivery sequence and scope boundaries.
6. [Task 01](TASK-01.md): the first runnable GUI milestone and acceptance criteria.
7. [Codex kickoff](CODEX_TASK_01_PROMPT.md): implementation instructions.

Repository guidance still applies: read the root [CLAUDE.md](../../CLAUDE.md) and
[CONTRIBUTING.md](../../CONTRIBUTING.md), plus applicable local AGENTS.md files.
Keep repository code, comments, and documentation in English. Product strings use
the existing localization system, including Chinese.

## What is established and what is proposed

The implementation map records source inspection, not successful local runtime
tests. New studio APIs, metadata, UI, and commands described in this folder are
proposed implementation contracts. They are not capabilities that already exist.

The source checkout at /Users/lirichard/Workspace/AIProjects/genoffice is the
application repository. Office projects and customer documents belong in separate
user-selected working folders. Do not import business documents into this public
repository. Synthetic fixtures and non-sensitive implementation evidence are
sufficient for development.

## First delivery

Complete Task 01 through a running desktop GUI. It must display real project
files, reuse the existing DOCX/XLSX/PPTX editors, persist stage versions, and
handle a real external candidate without losing manual changes. A static mockup,
a directory listing, or another planning document does not complete Task 01.

Task 03A uses PPT Master's single-page converter. OfficeCLI execution, PDF
delivery, spreadsheet recalculation and the complete skill workflow have
separate milestones.

## Change discipline

Keep the fork's changes concentrated in the shell, project storage, typed
interfaces, and thin adapters. Preserve upstream document engines and existing
editing behavior. Record any necessary change to this plan in the affected
document with the reason and impact; do not silently expand the product into a
new agent platform.
