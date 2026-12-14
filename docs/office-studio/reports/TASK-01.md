# Task 01 · Office Studio in GenOffice

The feature branch is `feat/office-studio-task-01` in [othercat/genoffice](https://github.com/othercat/genoffice). It starts at planning commit `2fe1280ae509db6b49343b51c17d2a20f069e96f`. The earlier source review used `fa5b3a04aaaa15781f5ec38645cbbb2f7bb7490f`. No rollback or merge to main was performed.

- [993df082](https://github.com/othercat/genoffice/commit/993df0828c5f7ef180f8906660a3daa5794567d7) implements the project store, deterministic CLI, synthetic samples, tests and round-trip check.
- [f0ce8813](https://github.com/othercat/genoffice/commit/f0ce8813983a26229a49b60e76789e1bc0bbbf90) connects the shell, editor sessions, native saves and verified reloads.
- [f0a2efe6](https://github.com/othercat/genoffice/commit/f0a2efe6b4b3ce9070ead10e0d86a46e176485c2) wires the layered paper icon into the shell and desktop builds. [af03f5dc](https://github.com/othercat/genoffice/commit/af03f5dcf0bdac66a80f869f77f1f8fe3dd726d9) sets the final muted blue background and translucent document layers.

![Native shell on MBP16 with an external proposal selected beside the current DOCX](task-01/studio-ready.jpg)

## Review on MBP16

The prebuilt development session uses the logged-in account's `~/Workspace/genoffice/TASK-01/`. The app was left open on Harbor revision 21. If it is closed, double-click `runtime/Start GenOffice.command` or run the following on MBP16.

```sh
cd "$HOME/Workspace/genoffice/TASK-01"
./runtime/"Start GenOffice.command"
```

1. Use the Office Studio toggle at the top left. The current file is `Brief.docx` with document prefix `8699f012`. The document contains **Final forecast updated**. The other file with the same name has prefix `bb7a7550` and a separate history.
2. Before editing, select candidate `664858`. Inspect its V3 input and expand the source and execution details. Open a copy to see **Final forecast approved**. The copy is independent.
3. Select that candidate and choose **Adopt & reopen**. The original tab should be replaced, V4 should contain the approved text, and V3 should remain in Saved versions. Editing and saving the source first will intentionally make this proposal stale.
4. Inspect the older candidate `d22661` and the unknown-base file `21581f`. Both allow review. Neither can replace the document.
5. Open Budget and Review. Look for B2 **73** and **Harbor schedule**. Make a small change, save with Command-S or Save version, close the tab and reopen from the project. Open the linked and unlinked PDFs and compare their status.

The controls follow the application language. No sign-in, provider setup, DSH or model call was needed. The original optional AI controls remain available.

The [light](task-01/glass-light.jpg) and [dark](task-01/glass-dark.jpg) home screens show the new icon on MBP16. The artwork uses static translucent shading and transparent outer padding. The development build sets its Dock icon at launch. The packaged icon assets include ten macOS representations, six Windows sizes and eight Linux PNGs. The existing file-type icons are unchanged.

## Environment and reproduction

The original checkout and builds stayed on MBP14, macOS 15.8.3 arm64, Node 22.24.0, npm 10.9.9, Rust and Cargo 1.96.1. Initial project selection and imports used that machine. After the requested move, interactive debugging and acceptance used the Thunderbolt bridge to MBP16, MacBookPro18,1, macOS 14.7.4 arm64, Electron 43.8.10. Only runtime outputs, dependencies, license resources and controlled sample data were deployed. The native window captures below came from CUA Driver on MBP16. No browser or new GUI automation harness was used. Images span the acceptance runs, including the earlier layout before short document IDs were added for duplicates.

Use the following from a source checkout with the repository prerequisites. Pick an unused sample directory. The generator refuses to replace an existing directory. The development profile is separate from production data.

```sh
export TASK="$HOME/Workspace/genoffice/TASK-01"
mkdir -p "$TASK/Example"
export GENOFFICE_USER_DATA="$TASK/DevProfile"
npm ci --no-audit --no-fund
npm run fixtures
npm run fixtures -w @genoffice/sheets
npm run native:build -w @genoffice/sheets
node tools/office-studio-sample.mjs "$TASK/ExampleInputs"
npm run build:all
./node_modules/.bin/electron apps/shell
```

For live development use `npm run dev` with the same profile when the other instance is closed. The combined build and start command is `npm run shell`. The root `npm run build` covers Docs only. Rebuild the shell after main-process changes and rebuild preloads when their code changes.

Choose **Open or create project**, select `Example`, then import the four files in `ExampleInputs`. For the repeatable manual round trip, change the paragraph to **Draft forecast updated**, B2 from 42 to 73 and the slide title to **Harbor schedule**. Save, close and reopen each editor. Check the native output from the checkout.

```sh
node --experimental-strip-types tools/office-studio-roundtrip.mjs "$TASK/Example" "$TASK/ExampleInputs"
```

## External operations

Use the source entry below from the checkout. On the deployed MBP16 use `./runtime/studio` from the task directory in place of `node --experimental-strip-types tools/office-studio.mjs`. Both use the same store as Electron. The CLI never adopts a candidate.

```sh
studio() {
  node --experimental-strip-types tools/office-studio.mjs "$@"
}
ROOT="$HOME/Workspace/genoffice/TASK-01/Example"
studio inspect-project "$ROOT"
```

Inspection returns `ok`, `root`, `project`, `files`, `working`, `pdf` and `editorState`. The CLI reports editor state as `unavailable`. Use `project.revision`, the logical document ID and `working[documentId].savedInput` from inspection. If the input is missing, resolve the working-file or reload state first. Read the new revision before each write. The following are separate command examples. For a fresh imported Brief, use the original text before manually editing it.

```sh
studio revise-docx "$ROOT" "$REVISION" "$DOCUMENT_ID" 'Draft forecast' 'Reviewed forecast'
studio register-candidate "$ROOT" "$REVISION" "$DOCUMENT_ID" "$FILE" "$BASE_ARTIFACT_ID" "$BASE_SHA256"
studio register-candidate "$ROOT" "$REVISION" "$DOCUMENT_ID" "$FILE"
studio export-pdf "$ROOT" "$REVISION" "$DOCUMENT_ID"
```

Omitting both base arguments creates a review-only candidate. An external registration records the supplied relationship without inventing an executor. The local DOCX operation requires one unambiguous match inside a single plain text run. It reads the exact archived input, writes a different file, reopens the ZIP, checks the XML and CRCs, and records the operation. PDF export runs the built GenOffice CLI's headless conversion against a verified copy of a saved artifact. Imported PDFs stay unlinked even if their bytes match a known export.

Every successful mutation returns `ok`, `projectId`, `revision`, `documentId`, `artifactId` and the full `artifact`. A failed request exits nonzero with `ok: false`, `code`, `retryable` and `error`. This projection of the final external proposal shows the actual base.

```json
{
  "ok": true,
  "projectId": "dc3ad204-538c-49c1-9252-36e736032580",
  "revision": 21,
  "documentId": "8699f012-5846-4d3b-baa3-7830a841d68a",
  "artifactId": "66485836-91bd-4302-9b3a-18307954d8bc",
  "artifact": {
    "sha256": "7843d8d7ad5828403b0cee37390fbe220563ff4dbf3cf919741a98cbcba2129c",
    "basedOn": {
      "artifactId": "21eae861-ba98-408e-9dfa-6732dbe7df3b",
      "sha256": "513f8b38089339fdfe5a32b5abd1575351a25c66b5a0a32f03445cbf6f24077e"
    }
  }
}
```

## Native acceptance on 2026-12-14

| Case | Result and observed behavior                                                                                                                                                                                                                                                                                                                      | Evidence                                                                                                                                                        |
| ---- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| A01  | Passed. A single Electron shell reopened the moved Harbor directory. Project navigation remained beside native editor tabs. Collapse, resize from 1360 by 900 to 1520 by 960, 110% interface scale and reset worked. A slide show occupied the screen and Escape restored the panel.                                                              | [Workspace](task-01/studio-ready.jpg) · [Full screen](task-01/fullscreen.jpg)                                                                                   |
| A02  | Passed. Imported Brief, Budget, Review and Notes. The same-named second Brief received an independent working path and ID. External candidates and receipts survived a normal quit, moving the project and reopening.                                                                                                                             | [Two Brief files and candidate lineage](task-01/v1-candidate.jpg)                                                                                               |
| A03  | Passed. Changed the paragraph, B2 and the title in Docs, Sheets and Slides, respectively. Saved, closed each tab and reopened the original formats. Verified all source hashes, the saved ZIP contents and untouched parts.                                                                                                                       | [Paragraph](task-01/docs-v2-conflict.jpg) · [Cell](task-01/sheets-v2.jpg) · [Title](task-01/slides-v2.jpg)                                                      |
| A04  | Passed. Adoption refused a dirty editor. Cancelling the native close prompt kept the changed paragraph. Temporarily moving the synthetic working file caused a real save failure. V1 remained current. Restoring the file allowed a retry.                                                                                                        | [Dirty guard](task-01/dirty-guard.jpg) · [Later reconciliation](task-01/pending.jpg)                                                                            |
| A05  | Passed. A live V1-based external proposal changed Draft forecast to Reviewed forecast. Adoption opened a fresh tab, retained V1 and matched the candidate hash. The Handoff project also adopted DOCX, XLSX and PPTX independently. The three new sessions saved subsequent edits as V3.                                                          | [Before](task-01/v1-candidate.jpg) · [After](task-01/v1-adopted.jpg) · [Sheets](task-01/sheet-adopted.jpg) · [Continued editing](task-01/handoff-continued.jpg) |
| A06  | Passed. After manual V2, the V1 proposal showed a conflict and disabled adoption. The stale file opened separately. The unknown-base proposal had no adoption control. Editing and saving its review copy left both archives unchanged. A proposal using V2 was subsequently adopted as V3.                                                       | [Stale proposal](task-01/docs-v2-conflict.jpg) · [Latest proposal](task-01/studio-ready.jpg)                                                                    |
| A07  | Passed. GenOffice exported a one-page PDF from V1. A temporary live writer lock allowed the native save but blocked version capture. The UI reported pending for the working file and PDF. Closing the tab and capturing the disk version made the V1 PDF stale. Imported Independent.pdf remained unlinked. Opened the export in the PDF editor. | [Current in Handoff](task-01/sheet-adopted.jpg) · [Pending](task-01/pending.jpg) · [Stale and unlinked](task-01/pdf-linked.jpg)                                 |
| A08  | Passed. A separate Recovery project had three interrupted adoptions and an independent spreadsheet update. Startup retained the old file, finalized the replaced one and preserved the third hash with a visible conflict. Retry loaded the accepted V2. All four working hashes remained unchanged across recovery.                              | [Before retry](task-01/recovery.jpg) · [After retry](task-01/recovery-retried.jpg)                                                                              |

The controlled interruptions ran in disposable Node storage processes on the build machine. After the intent was durable, one exited immediately before the working rename and two exited immediately after it. A subsequent process placed a different valid DOCX in the third slot and checkpointed Budget V2. MBP16 opened the interrupted project at revision 8. Recovery advanced to 9, then verified reload advanced to 10. The unrelated Budget artifact stayed `81811280-5c8a-4590-b800-edafdf9f95fa`. The third file retained SHA-256 `513f8b38089339fdfe5a32b5abd1575351a25c66b5a0a32f03445cbf6f24077e`. No user files or running customer sessions were used.

The V1 adoption in Harbor preserved SHA-256 `f7e9e0b3ce1737dcbcde989761bb53fc67059f10bd952942f222ee074339ded3` in the archive. Both the adopted file and candidate had SHA-256 `4d98873d03224b9b9d2693cefd8db04fe01eb03077150677956edc521f6859f8`. Handoff subsequently reached revision 17 with **Live handoff verified**, **74** and **Harbor schedule verified**. A repeated save of unchanged DOCX bytes kept revision 15 before the other two changes.

## Storage and operational limits

- The versioned manifest is `.office-studio/project.json`. Its document entries hold pending and reload intent. The original project and chat data remain in userData. Only the selected studio root is remembered in app settings. The GUI and CLI use the same store. No database migration is required.
- Native saves use the editor's original serialization. A writer guard drains admitted saves, checks the live editor, current artifact and disk hashes, then retires the old session. A load receipt must match a fresh session, document, operation, request, path and actual loaded digest. A disk adoption with no verified receipt stays visible for retry.
- Sources and versions open through separate copies under `runs/`. A changed or missing archive is detected by hash. External tools with filesystem write access can still damage files. Use a local filesystem with hard links and atomic rename. The lock never takes over a live or foreign host's identity. Hash inspection is synchronous and targeted at small local projects. Use Refresh when filesystem notifications are unavailable.
- When disk and history disagree, close the editor and inspect the actual file before choosing Capture disk version. Recovery never overwrites a third version. Keep that file and import a copy for separate review. A detached or shared editor must be closed or returned to the shell for handoff.
- Tested on Apple Silicon using ordinary DOCX, XLSX, PPTX and PDF files. This slice does not certify encrypted files, arbitrary third-party package fidelity, advanced formula evaluation or complex slide effects. No OfficeCLI, ppt-master or new conversion backend was integrated. The studio UI provides English, Simplified Chinese and Traditional Chinese, with English fallback elsewhere.
- This is a development runtime. Universal packaging, signing, notarization and Windows or Linux execution were outside this run. The stock development Electron bundle did not pass strict deep signature verification on either Mac. Critical deployed files were compared by SHA-256. A missing optional PDF canvas module was supplied from the locked runtime dependencies and the document was reopened without that warning.

## Automated verification

| Check on MBP14                                                                                                                            | Actual result                                                                                                                                                                                                                                                                                |
| ----------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `npm ci --no-audit --no-fund`, fixture commands, Sheets native build, `npm run build:all`                                                 | Passed. The final icon-only resources and shell changes were built again with `npm run build -w @genoffice/shell`.                                                                                                                                                                           |
| `npm run typecheck`, `npm run lint`, `npm run licenses`                                                                                   | Passed across the repository. Lint reported 0 errors and 20 warnings. Shell type checking and targeted lint also passed after the icon change.                                                                                                                                               |
| `npm run format`, `npm run format:check`, `npm run format:check -- --base origin/main`                                                    | Passed on the deliverable files. The machine-local, previously untracked AGENTS file was excluded from formatting.                                                                                                                                                                           |
| `npm run check:theme-colors -- --base origin/main`, `npm run check:docs-commands -- --base origin/main`, `npm run check:english-comments` | Passed.                                                                                                                                                                                                                                                                                      |
| `npm test`                                                                                                                                | **Failed in Slides**. Of the Slides tests, 3,610 passed, 9 were skipped and 2 failed. Earlier attempts exposed missing Sheets fixtures and a missing Docs Vitest alias. Generated the fixtures and fixed the alias. Both workspaces passed on the next full run.                             |
| Affected suites in the full run                                                                                                           | Project store 138 passed, 2 skipped. Docs 9,320 passed, 20 skipped. Sheets 4,554 passed, 1 skipped. Rust 349 passed plus 9 doc tests. Shell 1,417 passed, 7 skipped. The focused handoff suite passed both tests.                                                                            |
| `npm run test -w @genoffice/slides -- system-fonts`                                                                                       | Reproduced the two failures at lines 58 and 72. The tests expect Hiragino Sans without the PowerPoint DFonts directory. This Mac resolved YuGothic. The font implementation, metrics, renderer package and that test match the planning commit. No fonts or substitution rules were changed. |
| Remaining suites, run individually with `npm run test -w @genoffice/<name>` after the root script stopped                                 | PDF 1,593 passed, 2 skipped. Markdown 1,520 passed. HTML 391 passed. Whiteboard 419 passed.                                                                                                                                                                                                  |
| `tools/office-studio-roundtrip.mjs` on Harbor from MBP16                                                                                  | Passed all three edits, original files, CRCs and byte comparisons. Checked Word styles, Excel package relationships and the PowerPoint theme. A separate comparison verified all 14 registered artifacts at revision 20.                                                                     |

Guard tests cover in-flight saves, retired sessions and mismatched document, request, session, operation, path, dirty state or hash. Store tests cover stale revisions, same-name files, archive corruption, truncated working packages, unlinked PDFs, interrupted adoption and unrelated writes. Native acceptance used synthetic data only. No private profiles or local UI drivers are included in this report.
