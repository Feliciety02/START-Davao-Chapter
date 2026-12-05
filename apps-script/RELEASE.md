# Releasing START

The code version is `CODE_VERSION` in `00_Config.gs`. The sign-in screen and **Me** page show the version served by the deployed Apps Script website. The `/exec?ping=1` endpoint reports it as JSON.

## Check and sync the bound project

1. Update `CODE_VERSION` for a new release. Run `node --test apps-script/tests/*.test.cjs` from the repository root. Commit the source before recording the new deployed base.
   When the React candidate is included, first run `npm ci --prefix portal`, `npm --prefix portal run check`, and `npm --prefix portal run browser:smoke`. The sync script rebuilds it before staging. The browser test uses a simulated Apps Script bridge; live role and data checks remain mandatory.
2. Install [Google clasp](https://developers.google.com/apps-script/guides/clasp), enable the Apps Script API, and sign in with an account that can edit the bound project. On Windows PowerShell, use `clasp.cmd login` if `clasp` is blocked by the script execution policy. The sync script uses `clasp.cmd` when available.
3. In the Apps Script editor, find the **Script ID** under **Project Settings → IDs**. In PowerShell, set `$env:START_SCRIPT_ID` to that ID for this session.
4. Run `powershell -ExecutionPolicy Bypass -File .\scripts\sync-apps-script.ps1` from the repository root. This pulls the live project into a temporary staging folder, overlays the local source, and prints the folder path and a SHA256 fingerprint of the pulled live files. Review the pulled originals (saved in a `.live` backup if they differ from `DEPLOYED_BASE`) and the staged files. Reconcile every live change with this branch before syncing. Clasp 3.4.1 pulls scripts as `.js`; the script maps the repository's `.gs` files to those names, including `09_Data_Flow.gs` to `09_Dataflow.js`. The comparison includes the preserved `07_Look` script; the fingerprint also covers `appsscript.json` and live-only source files.
5. After explicit owner approval to overwrite live Apps Script source, run `powershell -ExecutionPolicy Bypass -File .\scripts\sync-apps-script.ps1 -Push -ReviewedLiveHash <fingerprint>`. The script pulls again and refuses to push if the live source changed since review. It retains the live `07_Look` script, `appsscript.json`, and any other live files. Google clasp uploads the complete staged project. If the fingerprint changed, inspect and reconcile the new live source, then repeat step 4.
6. In Apps Script, update the **existing** web-app deployment to a **new version**. Keep the same deployment URL and access settings. The script sync alone does not update that published version.

If clasp is unavailable, follow the manual file replacement steps in this folder's README, keeping the live `07_Look` script complete. The staging script does not include spreadsheet data or run tracker setup.

## Verify the published version

1. Run `powershell -ExecutionPolicy Bypass -File .\scripts\check-live-version.ps1` from the repository root. It compares `CODE_VERSION` with the existing `/exec?ping=1` deployment.
2. Open the published portal in a private browser window and check the version on the sign-in screen. Sign in and check **Me** as well.
3. In the live tracker, test a registration, a check-in, one event, and the member and RR views. Test on a phone and with keyboard navigation.
   Compare the normal web-app URL with `?ui=react` before switching the React candidate on for everyone. See [the React candidate guide](../portal/README.md).
4. Publish any changed root app-shell files to GitHub Pages separately. Then open the installed app and confirm it loads the new portal.
5. After the public version matches and the released source is committed, run `powershell -ExecutionPolicy Bypass -File .\scripts\check-live-version.ps1 -RecordBase`. Commit the updated `DEPLOYED_BASE` file. The next release compares the live project against this commit.

The [Google clasp guide](https://developers.google.com/apps-script/guides/clasp) describes `pull`, `push`, and versioned deployments. `push` replaces the online code project as a whole, which is why the script starts from a fresh pull and retains live-only files.
