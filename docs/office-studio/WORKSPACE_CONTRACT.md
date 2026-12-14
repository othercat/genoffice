# Project workspace and file-version contract

Status: proposed version 1 contract. Implement through the existing
@genoffice/project-store package and shared deterministic operations.

## 1. Scope and authority

An office project is a user-selected directory containing real documents,
materials, and a studio manifest. It is separate from the application's source
checkout.

The canonical manifest is ".office-studio/project.json" under that project root.
The manifest is the authority for studio document identities, accepted versions,
workflow/run references, and artifact relationships. Real files are the authority
for document bytes.

The upstream userData project/chat store retains chat compatibility and may keep
a reference to the studio project ID and root. It must not separately own an
editable copy of the studio's current-artifact or run-status fields.

Do not introduce a new database for Task 01. A later index may be rebuildable
from project files and the manifest.

## 2. Suggested physical layout

| Path relative to project root | Purpose                                                                 |
| ----------------------------- | ----------------------------------------------------------------------- |
| .office-studio/project.json   | Canonical versioned manifest                                            |
| .office-studio/pending/       | Short-lived recoverable metadata/adoption transaction records           |
| inputs/                       | Imported source copies; never overwritten by production edits           |
| work/                         | Mutable files used by the existing GUI editors                          |
| artifacts/                    | Immutable source/checkpoint/candidate snapshots with unique paths       |
| workflows/                    | Workflow descriptions or recipes and their versioned references         |
| runs/                         | Operation plans, real tool receipts, logs, and temporary output folders |
| exports/                      | Uniquely named PDF or other delivery artifacts                          |

Existing projects may use different content subdirectories. Store explicit
relative paths; do not move a user's folder tree merely to match these names.
The metadata directory itself is not a visible material group.

Copy imports by default into the managed project. A reference to an external
file, if supported later, must be explicitly marked and must not be silently
treated as an archived source.

## 3. Minimal data model

The following TypeScript is a design contract, not an existing exported API.
Names may be adapted to repository conventions while preserving the semantics.

```ts
type ArtifactRole = 'source' | 'material' | 'checkpoint' | 'candidate' | 'export'
type RunStatus = 'planned' | 'running' | 'completed' | 'failed' | 'cancelled' | 'interrupted'
type ReviewStatus = 'unreviewed' | 'accepted' | 'rejected'
type Sha256 = string

interface FileRef {
  path: string // relative to project root
  sha256: Sha256
  sizeBytes: number
}

interface InputRef {
  artifactId: string
  sha256: Sha256
}

interface StudioDocument {
  id: string
  title: string
  format: 'docx' | 'xlsx' | 'pptx'
  workingPath: string
  currentArtifactId: string
}

interface StudioArtifact extends FileRef {
  id: string
  title: string
  documentId?: string
  role: ArtifactRole
  reviewStatus: ReviewStatus
  stageId?: string
  parentArtifactIds: string[]
  createdAt: string
  producer: 'import' | 'manual' | 'external' | 'officecli' | 'ppt-master' | 'exporter'
  runId?: string
  basedOn?: InputRef
  derivedFrom?: InputRef
  exportInfo?: {
    renderer: string
    version: string
    scope: string
    options: Record<string, unknown>
  }
}

interface StudioRun {
  id: string
  workflowId?: string
  workflowHash?: Sha256
  status: RunStatus
  inputs: InputRef[]
  outputArtifactIds: string[]
  executor: { kind: string; version?: string }
  receiptPaths: string[]
  startedAt?: string
  finishedAt?: string
  summary: string
}

interface StudioProject {
  schemaVersion: 1
  id: string
  title: string
  revision: number
  createdAt: string
  updatedAt: string
  stages: { id: string; title: string }[]
  documents: StudioDocument[]
  artifacts: StudioArtifact[]
  runs: StudioRun[]
  workflows: { id: string; path: string; sha256: Sha256 }[]
}
```

The absolute root is supplied when opening the project; it is not embedded in
every record. Relative file references make an intact project movable. Content
hashes must be computed from actual bytes; never use filenames or timestamps as
substitutes.

Artifact role describes how the file entered the project. Currentness is decided
by the logical document's currentArtifactId, not by a filename or by the word
"final". Accepted history may contain multiple previous artifacts.

## 4. File and version invariants

1. Source files and immutable artifact files are not edited in place.
2. Every currentArtifactId resolves to an existing, hashed artifact.
3. A working file may differ from its last checkpoint while editing. The UI must
   distinguish dirty editor content, saved-but-unreconciled bytes, and a captured
   current version.
4. No producer run begins from an obsolete checkpoint when a newer saved working
   file exists. Reconcile it first.
5. A candidate with a known base records that exact artifact ID and hash.
6. Unknown-base candidates may be imported and viewed. Their base remains unknown;
   do not silently assign the current document as their historical input.
7. Unknown-base or stale candidates cannot replace the current working file in
   Task 01. They remain separately reviewable. Later explicit branching/copying
   must preserve that provenance; it cannot fabricate a known historical base.
8. Files with the same name are distinct unless their stable identities and
   intended relationship match.
9. Hash mismatch, missing files, and unsupported schema versions are visible
   states. They must not be converted into empty documents or successful runs.
10. A content snapshot is preserved even when its later review metadata changes.

## 5. Manifest updates and recovery

A mutation includes an expected manifest revision. Under a per-project lock, the
storage layer reads the current revision, validates the mutation, stages the new
state, writes it atomically, and increments the revision.

Use a conflict response if the expected revision is stale. The caller reloads
state and decides what to do; it does not force the change.

Write artifact bytes first, verify their hash, and then reference them from the
manifest. Use unique filenames so interrupted operations cannot overwrite an
existing artifact. Unregistered files are not completed stages.

Adoption changes a working file and metadata. Persist the pending transaction
before replacing the working file, including operation/document IDs, expected
base, candidate, and old/new hashes. Use existing atomic-write helpers where
appropriate. On startup, reconcile against actual bytes and retain both
immutable versions.

If the working file matches neither the old nor new hash, preserve that third
version and surface a recovery conflict. Never roll back over unrecognized new
content. Recover only the affected document and transaction references under the
current manifest revision; restoring an old whole-manifest copy could discard
valid changes to other documents and is not allowed.

Task 01 does not need general distributed transactions, an event bus, or a
scheduler. It does need a meaningful recovery test for the adoption boundary.

## 6. Save and candidate adoption semantics

Editor state is at least clean, dirty, saving, or save-failed. Only an
acknowledged successful save can advance the saved version.

Before candidate adoption:

- Acquire a per-document handoff guard to suspend new edits and saves.
- Await an in-flight save before taking the short manifest mutation lock.
- Under the guard, verify the candidate's bytes still match its recorded hash.
- Verify the actual working file's content hash against the base.
- Verify currentArtifactId still identifies the expected base.
- Verify the editor is clean and is not saving.
- Prevent a stale editor session from writing back after replacement.

Saving dirty work may advance the document from V1 to V2. A candidate based on V1
then conflicts. The "save first" action must not bypass that second comparison.

After successful replacement, explicitly reload/reopen and await completion.
Associate the completion receipt with the document ID, editor session, adoption
operation, and expected loaded hash. Ignore acknowledgements from stale sessions.
A focused existing tab is not evidence that the new bytes were loaded.

Release the handoff guard after verified loading or a preserved failure state.
If disk adoption succeeded but loading failed, show "file adopted; editor reload
failed" and offer a safe reload retry; retain both versions. Do not report a
complete handoff while an old editor model remains on screen or can still save.

These are consistency rules, not a requirement for a new human approval prompt
on every operation. A future automated workflow may request adoption under its
existing authorization, but must pass the same checks.

## 7. Workflow and run semantics

Workflow definitions record methods and references. They are displayed by the
studio and interpreted/executed by Codex or an already selected deterministic
tool. Merely opening a project does not execute a recipe.

A run's completed state means its recorded executor actually completed and its
outputs were registered. It does not imply that the user accepted a candidate,
that all formulas were verified, or that the whole project is delivered.

Keep execution state, review state, and check results separate. An externally
supplied file can have an import record without a fabricated tool run. A receipt
may contain command arguments, tool version, exit status, warnings, and check
results. Store real observations and avoid embedding credentials.

A background process that cannot be recovered after restart becomes interrupted,
not completed. Completed runs and their files remain inspectable without the
original Codex session.

## 8. Derived PDF state

A PDF with a known source has derivedFrom identifying an exact artifact and
hash, plus the actual renderer and scope when known.

Compute display state:

| Condition                                                                                                                           | Display state                                  |
| ----------------------------------------------------------------------------------------------------------------------------------- | ---------------------------------------------- |
| Source ID/hash match the current saved artifact, working bytes match that artifact, editor is clean, and reconciliation is complete | Corresponds to current saved version           |
| Current artifact changed                                                                                                            | Needs export again                             |
| Working bytes changed or save reconciliation is pending                                                                             | Freshness unknown; reconcile the saved version |
| Editor has unsaved changes                                                                                                          | Does not include unsaved changes               |
| No reliable source relationship                                                                                                     | Source not linked                              |
| PDF bytes or source file are missing/mismatched                                                                                     | Missing or changed file                        |

An externally imported PDF with no reliable source evidence stays unlinked.
A recently modified PDF or a matching filename does not establish its source.
Link a PDF only to the saved input used by an actual known export; assigning an
arbitrary existing PDF to an artifact is not valid provenance.

On project reopen, compare actual working-file hashes with the recorded current
artifacts and reconstruct any reconciliation-pending state. In-memory save events
alone are insufficient to establish freshness after restart.

Task 01 may exercise this model with a real imported/generated PDF. Full
conversion and recalculation adapters belong to Task 02.

## 9. Deterministic interface expectations

All studio storage interfaces return structured business status and stable IDs.
The GUI IPC, external CLI, and later MCP facade share the implementation.

At minimum, external candidate registration accepts project root/ID, logical
document ID, candidate path, and an optional exact base reference. It validates
the file, copies it to an immutable artifact path, and returns the registered
artifact ID and new manifest revision.

Project inspection returns only recorded and observable state. It does not infer
an entire workflow from a directory name or Codex conversation.

## 10. Compatibility and migration

Read existing GenOffice projects and chats without destructive migration.
Creating a studio project is additive. A local recent-project registry may point
to the root-backed manifest; moving the intact project and opening the new root
must retain its stable studio project ID.

Reject unsupported future schema versions with an actionable message. Do not
rewrite them as version 1. Record any introduced migration and cover the
preservation of existing IDs and files with a targeted test.
