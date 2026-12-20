# GenOffice macOS releases

The Apple silicon release uses [othercat/genoffice](https://github.com/othercat/genoffice/releases/latest). The app reads `latest-mac.yml` from the stable release and pins the ZIP to the checked tag. Versions through 0.14.2 reveal the verified ZIP in Finder and require one last manual replacement. These builds use ad-hoc code signing without Apple Developer ID or notarization. macOS may require approval to launch them.

Starting with 0.14.3, choose **Update & Restart** to upgrade a writable installation at `~/Applications/GenOffice.app`. Other locations retain the verified ZIP flow. No update is installed just by checking the feed or quitting. The updater verifies the Ed25519 signature binding the version, size and SHA-512 of the full ZIP. A native helper checks the staged bytes again, verifies the app identity, version and code signature, then waits for a clean quit. Cancelling a save prompt disarms it. Only after the old process exits does the helper atomically swap the applications and launch the new one. A failed launch with no running app restores and reopens the old version. If a process remains alive without confirming startup, the helper leaves the backup in its private `.genoffice-update-*` directory for recovery.

Starting with 0.14.2, a matching previous version can download an incremental update. Checking fetches only the manifest. After the user requests the download, GenOffice verifies the delta and uses macOS `ditto` to stage a temporary archive of the installed app. It reuses unchanged compressed members, checks the reconstructed ZIP against the full release size and SHA-512, and removes the temporary files. Keep enough free space for the temporary archive and the new ZIP. A missing base, a version mismatch or a failed reconstruction falls back to the full ZIP. Cancelling stops the transfer. Version 0.14.1 understands only the full ZIP.

## Build on the development Mac

The release script reads the existing owner-only Ed25519 private key at `~/.config/genoffice/release/mac-arm64-ed25519.pem` on the release Mac. Keep it outside the checkout, build output and CI. The app, helper and release verifier use the public key in `apps/shell/src/main/release-key.json`. A missing or mismatched key stops publication. Replacing the pinned key requires a transition release signed with the previously trusted key or a manual reinstall.

Bump the version of `apps/shell/package.json` and its workspace entry in the root lockfile together. Use a clean, reviewed commit on main, Node 22, the locked dependencies, Rust and the Xcode command line tools. Use a fresh staging directory outside the checkout as `STAGE`. If bundling PPT Master, use only the tracked public export of the pinned MIT-licensed skill with its license and attribution files. Leave `PPT_MASTER_BUNDLE_DIR` unset for a build without that optional resource.

```sh
version=$(node -p 'require("./apps/shell/package.json").version')
export RUSTFLAGS="--remap-path-prefix=$HOME=/build"
export GENOFFICE_APP_VERSION="$version"
npm run notices
npm run build:all
node scripts/release-mac.cjs "$STAGE" "$PREVIOUS_ZIP"
node scripts/verify-release-mac.cjs "$STAGE/assets" "$(git rev-parse HEAD)" "$PREVIOUS_ZIP"
```

Set `PREVIOUS_ZIP` to the verified ZIP of the latest stable release with its published filename, for example `GenOffice-0.14.1-arm64.zip`. Leave it empty for a full-only release. Delta creation omits files smaller than 8 KiB from reuse and retains the delta only when it saves more than 20% of the full download. CI fetches the previous public asset independently and requires byte-for-byte reconstruction before publishing.

For v0.14.1 the optional resource is the `skills/ppt-master` subtree of [hugohe3/ppt-master at b158aa03](https://github.com/hugohe3/ppt-master/tree/b158aa03624783107ba77c812383b29f6b9c3505/skills/ppt-master). Use a clean export from that commit. Never package a live skill directory or local configuration.

Check GenOffice MCP with a test copy, including tracked guide changes in the main story, footnotes and endnotes. The DOCX `render` tool accepts `phonetic_guides: true` and `revision_view` of `markup`, `accepted` or `rejected`. Guide details are document-wide even when rendering one page. The PNGs for the latter two modes use distinct filename suffixes. Check Finder Quick Look and the Docs page preview as well. Quick Look is a sandboxed reading view with simplified layout. Use GenOffice page preview for print layout.

Finder chooses the DOCX preview provider. On macOS 27.2.1 and 27.3, Finder discovered the enabled GenOffice extension and still used the system Office generator, which omitted the readings. Verify the visible preview in Finder before claiming support on a particular system. GenOffice's page preview and MCP renderer work independently of that choice. For a portable preview, use the existing PDF export in page preview.

## Publish after approval

Confirm the remote main commit, repository description, asset inventory, distribution rights and release notes. Use a new lightweight tag pointing at that commit. Only run the following commands when authorized to publish the release.

```sh
git tag "v$version" HEAD
git push origin "refs/tags/v$version"
node scripts/publish-mac.cjs "$STAGE/assets" "$STAGE/notes.md" "$PREVIOUS_ZIP"
```

The script creates a draft with the ZIP, optional delta, SHA256SUMS and update manifest and dispatches [macOS release](../.github/workflows/release-mac.yml). A read-only job runs the regression tests. The publishing job checks the tag and main branch, the supplied ZIP hash, release metadata, signatures and extension. It checks the draft and asset IDs again before making it the latest release. No workflow signing keys are needed. If checking fails, inspect the draft and the run before retrying. For an unchanged draft, dispatch the workflow with the same SHA-256. Do not reuse a published tag.

Confirm the release via GitHub, verify the bytes from the public download URL and check for updates from the installed app. Keep local installation records and document samples out of the release.
