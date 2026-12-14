# Task 03A · Guided presentations

Richard approved this local implementation on 2026-12-14. Start from GenOffice
`f5c3887a` on MBP14 and the read-only PPT Master 7.0.0 checkout at
`b158aa03`. The separately installed 6.6.0 skill stays unchanged.

## Scope for this run

The one-time approval covers Git inspection, local edits, managed Node and Python,
the existing build and test tools, dependency caches and CUA Driver on MBP14.
Source, tests, work log and build outputs stay under the checkout's
`apps/{shell,slides}`, `packages/{project-store,pptx-ops,pptx-engine,pipelines,i18n}`,
`tools`, `skills` and `docs/office-studio` trees. Local samples, profile, logs
and evidence belong under `~/Workspace/genoffice/TASK-03A/`. Local IPC and
loopback only. Preserve the installations, file associations and original
documents. Switch the single app instance only after verifying it is safe,
then restore the original app. No publication or installation changes.

The starting data volume had 371322464 KiB available. Keep TASK-01 (630304 KiB)
and Deployment (221000 KiB), including the verified 4bd16b0a rollback bundle
for both Macs. No retired output is eligible for removal.

## Acceptance

- Confirm material, editable chapter plan and appearance before generating a new
  project presentation. Preserve the origin of the design and source material.
- Use the actual local PPT Master converter. Show its status and reject unsupported
  inputs explicitly. Keep the original skill and files intact.
- Append to the open GenOffice editor, preserve manual changes and notes, allow
  undo and save, guard stale regeneration and resume from the saved document.
- Distinguish engine, integration and native checks. OfficeCLI is a separate
  Task 02 dependency. The first live workflow should work without it.

## Try it on MBP14

Save open work and quit GenOffice normally. Double-click the local
`.command` launcher in `~/Workspace/genoffice/TASK-03A/` to start the
development build with its own profile. The launcher checks for an existing instance.
It uses the current checkout's build outputs and the managed Python environment
on this Mac. It leaves the packaged app and default file handlers in place.

1. In Office Studio, open a project and select **Presentation wizard**.
   Use the example, paste an outline, or import local Markdown or TXT.
   A `#` heading starts a chapter and its first slide. Use `##` to start
   another slide, `-` for points and `>` for speaker notes. A heading with
   no body creates a divider. Long bodies are split into seven-line pages.
2. Review titles, chapter names, body text and notes. Add, remove or move
   pages before creation. Pages with the same chapter name form one group.
   Choose a palette and create the first page.
3. Continue one page at a time, finish the selected chapter, or run the
   remaining pages. Pause after the active conversion. Click an existing
   page to view it. Manual changes can be made in Slides during an append.
   Use the native undo and redo controls or save a project version.
4. Lock pages or chapters to exclude them from generation. Unlocking keeps
   manual edits protected. Return to the project, select the working file
   and choose **Resume wizard** to continue. Changes to a brief persist when
   its page is generated. Save the PPTX before leaving the app.

For authored artwork, import self-contained SVG pages and select them in
filename order. They retain their design. The supported subset uses a
1280 × 720 viewBox, text, basic shapes and inline PNG or JPEG images.
Unsupported links, external assets and native chart or template dependencies
are rejected. The wizard accepts up to 100 pages. Plain-text input is limited
to 256 KiB for a file, individual SVG files to 8 MiB.

## Implementation boundary

The main process accepts `GENOFFICE_PPT_MASTER_ROOT` as a repository override.
Otherwise it looks for the bundled skill under `Resources/skills/ppt-master`
and then the local development checkout. It uses the managed interpreter at
`GENOFFICE_PPT_MASTER_PYTHON` or `~/CodexTools/python/bin/python`. The isolated
development launcher sets both overrides explicitly.
Project files cannot select an executable. The adapter verifies the v7 skill,
runs its attribution guard and calls `convert_svg_to_slide_shapes` locally.
GenOffice supplies the outline layouts and maps the resulting DrawingML and
embedded media to a native slide transaction.

The project stores the input plan, its revisions, original first-page PPTX,
workflow version and fingerprint, working file and saved checkpoints. SVGs
are stored by content hash in `runs/`. Each generated page carries a key.
The wizard checks slide XML, speaker notes, relationships and image bytes.
When a key is duplicated or the page has changed, direct replacement is
disabled. A replacement or insertion before existing slides requires a
saved editor, a fresh project revision and a guarded live session.
Normal tail appends preserve unsaved changes. The plan and locks are project
metadata. Undo affects slide transactions, and resuming reads the actual
slides to determine progress.

This slice does not run an agent for research or planning, fork or modify
PPT Master, rebuild arbitrary existing PPTX files from SVG, or require a
browser or OfficeCLI. Full skill-driven revision, OfficeCLI and final PDF
registration remain in their respective roadmap tasks.

### Optional deployment dependency

For the requested two-Mac upgrade, include the official v7 distribution in
the app so a target with managed Python can run without its own checkout.
Use an empty staging directory and export only the pinned third-party skill
tree. Do not bundle local projects, environment files, caches or repository
metadata. Keep the license and attribution checks with the distribution.

```sh
mkdir "$STAGE/ppt-master"
git -C "$GENOFFICE_PPT_MASTER_ROOT" archive b158aa03624783107ba77c812383b29f6b9c3505:skills/ppt-master | tar -xf - -C "$STAGE/ppt-master"
export PPT_MASTER_BUNDLE_DIR="$STAGE/ppt-master"
"${GENOFFICE_PPT_MASTER_PYTHON}" -IB "$PPT_MASTER_BUNDLE_DIR/scripts/attribution_guard.py"
```

Run the normal packager with that variable set. Verify the signed app's
identity and revision, compare the distribution with the export and exercise
generation on each target using the actual per-user Python interpreter.
The bundle option is off unless set at packaging time. Python and any
required site packages are supplied by the device.

## Development acceptance on 2026-12-14

MBP14, Apple Silicon, managed Node 22.24.0, npm 10.9.9 and Python 3.11.
The synthetic projects and receipts below are local to MBP14 under
`~/Workspace/genoffice/TASK-03A/`. No customer files are part of the tests.

- Automated checks passed for the Slides and Shell builds, TypeScript in
  Slides, Shell, Project Store and PPTX Engine, and the renderer theme check.
  The 62 targeted tests include three wizard tests with the v7 integration
  enabled, 13 project storage tests, 14 handoff and slide tool tests, and
  32 notes tests. ESLint reported one pre-existing dependency warning in
  the Slides app's load callback and no errors.
- The wizard suite checks text pagination, notes, out-of-order insertion,
  protected slides, replacement, reopening, inline PNG preservation, image
  changes at a stable path, and rejection of a linked local image. To run
  the converter cases, set the two runtime variables above and run
  `npm test -w @genoffice/shell -- tests/presentation.test.ts`.
- CUA Driver exercised the native app with an isolated profile. In the
  first deck a manual note survived appending, undo, redo and regeneration
  of a different page. Restarting the app recovered all three pages, the
  manual change indicator and the lock.
- In the second deck the edited heading survived moving back and forward
  in the wizard. Generating the rest of the first chapter left chapter
  two pending. Locking the chapter protected both of its pages. An edit
  made in Slides remained protected after unlocking. After another restart
  and two page-three replacements, pages one and two and both notes matched
  the saved V2 fingerprints. The final test changed notes on the selected
  page and verified both panes updated without a page switch before save.
- Independent file readback checked all 13 archived artifacts, both working
  files, four versions per file, the slide order from the presentation parts,
  the ZIP checksums and the preserved notes. The final example at
  `Example/work/e81ccaf0-*.pptx` contains three slides and three notes.
  Its SHA-256 is `a8504a8be8da7a5825342a499c78da8d3b7b2f176b6e723831f2e824a0dde116`.
- The skill's own delivery check reported zero errors and a font portability
  advisory for Aptos, Calibri Light and MS Gothic. No other OS, PowerPoint,
  browser, OfficeCLI, or final PDF delivery was tested. The original packaged
  GenOffice was restored as the sole instance with its save control disabled.

Use `evidence/chapter-wizard.jpg`, `evidence/chapter-complete.jpg` and
`evidence/wizard-verified.jpg` for the final UI, `evidence/acceptance.json`
for version fingerprints and `evidence/ppt-master-final.json` for the delivery
check. Earlier captures include the pre-fix divider and stale notes displays.
The initial development run preserved the PPT Master checkout, existing
installation and default handlers. The subsequent deployment and publication
request is tracked separately in the local deployment record.
