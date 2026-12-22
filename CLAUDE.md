# OutlookAI — Developer Guide

## Project Overview
OutlookAI is a VSTO add-in for Outlook desktop on Windows: chat in the compose
pane, Inbox Copilot and Inbox Reports taskpanes, Excel/PDF exports and voice
transcription, all running in-process on the signed-in user's ChatGPT
subscription (Codex OAuth; no API keys, no proxy). The primary deployment
target is multi-user RDS / Terminal Servers, where one shared ChatGPT sign-in
and one set of admin Settings serve every user. Releases are published on
GitHub and installed by the in-app updater.

Stack: C# 7.3 on .NET Framework 4.7.2 (VSTO, WinForms), WebView2 with HTML/JS
for the chat UI, xUnit tests, Windows PowerShell 5.1 install scripts.

Maintainers keep a local, gitignored `handoff.md` with release history and
current state; read it first when it exists.

## Quick Start
```powershell
$msbuild = "C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe"
$vstest  = "C:\Program Files\Microsoft Visual Studio\18\Community\Common7\IDE\CommonExtensions\Microsoft\TestWindow\vstest.console.exe"

# Build (Debug). Without the maintainer's signing certificate, add
# /p:ManifestCertificateThumbprint=<your cert> (README.md -> Contributing).
& $msbuild VSTO2\OutlookAI.sln /restore /p:RestorePackagesConfig=true /p:Configuration=Debug /p:Platform="Any CPU"

# Test: everything, or a filtered subset
& $vstest VSTO2\OutlookAI.Tests\bin\Debug\net472\OutlookAI.Tests.dll
& $vstest VSTO2\OutlookAI.Tests\bin\Debug\net472\OutlookAI.Tests.dll /TestCaseFilter:"FullyQualifiedName~ConfigTests"

# Install bundle (zip + .sha256, as published in a release) into out\
.\Deploy\Make-ReleaseZip.ps1 -Tag vX.Y.Z -OutDir out
```

## Architecture
- `VSTO2/OutlookAI/` — the add-in.
  - `ThisAddIn.cs`, `Ribbon.cs`; `TaskPane/` hosts the Chat, Inbox Copilot,
    Inbox Reports and Variants controllers and the WebView2 bridge.
  - `Services/CodexChatService.cs` (Responses API streaming, multi-round tool
    dispatch), `Services/CodexAuthService.cs` (OAuth, token refresh),
    `Services/OutlookToolHost.cs` + `Services/Tools/` (the 20 model-callable
    tools over Outlook COM; mailbox-wide scans go through
    `MailQueryEngine.cs` over `IMailReader`), `Services/Export/` (ClosedXML Excel, WebView2
    PDF), `Services/Models/` (model catalog, Update Models),
    `Services/Updates/` (in-app updater), `Services/QuickTools/` +
    `QuickTools/` (Clean up images → PDF: image collection, AI page plans,
    perspective cleanup, review window, PDF writer).
  - `Config.cs` (config layers, Settings save) and `SettingsForm.cs` (the
    admin Settings dialog).
  - `WebUI/` — `chat.js`, `markdown.js`, styles and the print template.
- `VSTO2/OutlookAI.Tests/` — xUnit (SDK-style project): unit tests, STA
  WinForms tests, and installer tests that run steps in PowerShell 5.1.
- `Deploy/` — install/uninstall scripts, `Make-ReleaseZip.ps1`, and
  `README.txt` (the deployment guide, shipped inside the zip).
- `.github/workflows/release.yml` — verify-only: checks a published
  release's assets and SHA256. Builds happen locally.
- `docs/superpowers/` — specs and plans per feature. They are point-in-time;
  addenda note later changes.

## Documentation Lookup Table
| Feature | Documentation | Key files |
|---|---|---|
| Install, RDS, updates, uninstall | `Deploy/README.txt` | `Deploy/Install-OutlookAI.ps1`, `Services/Updates/` |
| Config layers, Settings for every user | `Deploy/README.txt` (SETTINGS) | `Config.cs`, `SettingsForm.cs`, `Services/FileLock.cs` |
| Model catalog (Update Models) | `docs/superpowers/specs/2026-09-22-model-catalog-refresh-design.md` | `Services/Models/` |
| In-app updater | `docs/superpowers/specs/2026-05-20-in-app-updater-design.md` | `Services/Updates/` |
| OAuth and the Codex backend | `docs/superpowers/specs/2026-05-14-codex-oauth-migration-design.md` | `Services/CodexAuthService.cs`, `Services/CodexChatService.cs` |
| Calendar | `docs/superpowers/specs/2026-12-22-calendar-design.md` | `Services/Tools/CalendarEngine.cs`, `Services/Tools/OutlookCalendarReader.cs` |
| Tools | `README.md` (tools) | `Services/OutlookToolHost.cs`, `Services/Tools/` |
| Exports | `docs/superpowers/specs/2026-05-18-phase-5-exports-design.md` | `Services/Export/`, `TaskPane/Chat/ExportBridge.cs` |
| Quick Tools (images → PDF) | `docs/superpowers/specs/2026-10-13-quick-tools-images-to-pdf-design.md` | `Services/QuickTools/`, `QuickTools/` |

## Key Patterns

### Add-in (C#)
- C# 7.3 and .NET Framework 4.7.2. The add-in is an old-style csproj: add
  each new `.cs` file as a `<Compile Include>` entry.
- Config layers, setting by setting, later wins: defaults →
  `C:\Program Files\OutlookAI\config.xml` (also the only source of
  CodexAuthPath, VoiceModel, MaxBulkExportRows, ModelCatalogClientVersion) →
  per-user `%APPDATA%\OutlookAI\config.xml` →
  `C:\ProgramData\OutlookAI\config.xml`. Settings writes only the
  ProgramData file, and only what changed in the dialog (write tools per
  tool), merged under `FileLock` and swapped in atomically.
- The Settings dialog measures edits against baselines (what it last loaded,
  reloaded or saved). Values it shows on its own, such as a retired model's
  replacement or Auto for a model without the chosen effort, never count as
  edits.
- Open Settings only through `SettingsForm.Open` (ribbon button, compose
  gear, sign-in prompt): it reloads the saved config first, so a Save can't
  write stale values back.
- `Ribbon.xml` serves both the Inbox (`TabMail`) and compose
  (`TabNewMailMessage`) ribbons. Every callback needs a public handler in
  `Ribbon.cs` and control ids must be unique, or Office drops the add-in's
  whole ribbon (`RibbonTests`). Built-in icons are `imageMso` names.
- Calendar times are local, as Outlook shows them (`CalendarJson` converts at
  the boundary). Outlook expands a series only after `Sort("[Start]")` and then
  `IncludeRecurrences`; `Count` and `foreach` don't work on such a list. Every
  occurrence has the EntryID of its series, so ids carry the start.
- The model has no clock: `CodexChatService.Now` adds the date and time zone
  to the instructions of every question.
- Outlook COM access goes through `OutlookThreadMarshaller` onto the UI
  thread. Mailbox-wide work belongs in `MailQueryEngine`: small steps run in
  40 ms slices, folders that fail go into `MailScanCoverage`, and results
  carry it so a partial scan is never reported as complete. The folder list
  is remembered for one question (`IToolHost.BeginTurn` drops it). System
  folder names count only where Outlook puts them (`FolderClassifier`), so a
  client's own "Drafts" is searched. Reopen messages
  and folders with their StoreID (`IdResolver.TryResolve`).
- `OutlookAI.dll.config` has no redirects for packages other than the ones
  MSBuild generates, while the test host generates its own. A package bump
  that changes an assembly version can pass every test and still fail in
  Outlook (System.IO.Packaging 6.0.1 breaks ClosedXML).
- Change an open email only through `WordDraft` (Word editor): setting
  `MailItem.Body` drops the signature, its images and the quoted thread. The
  hidden bookmarks `_MailAutoSig` and `_MailOriginal` mark where they start.
  Try changes there in a real Word document; fakes don't show Word's quirks.
- Text for a reply belongs to one email: `ReplyActions` binds it to the
  selection it started from. An inline forward looks like an inline reply to
  Outlook, so `ExplorerReplyWindow` checks who the draft is addressed to.
- Record only through `DictationRecorder`. A control inside a task pane isn't
  told when the pane is hidden; `IHideAware` is.
- WinForms buttons need explicit `ForeColor`/`BackColor` and
  `UseVisualStyleBackColor = false`; Windows Server 2025 renders them blank
  otherwise.
- `auth.json` is shared by every RDS session and its refresh token works
  once: renew only through `CodexAuthService`, which holds the cross-process
  lock and re-reads the file first.
- Only `response.completed` ends a Responses stream successfully
  (`ResponsesStream`); anything else is an unfinished answer.
- Test seams are `internal` (e.g. `SettingsForm.SaveSettings`,
  `Config.SaveSettingsTo`, `Config.Clock`), visible to the tests through
  `InternalsVisibleTo`.

### Installer (PowerShell)
- Windows PowerShell 5.1 reads the BOM-less scripts as ANSI: keep
  `Install-OutlookAI.ps1` ASCII-only.
- Steps are delimited by `# --- N.` banners, which `InstallScriptConfigTests`
  uses to slice them; keep the banners.
- Updates keep both `config.xml` files and the per-user files.
- The new version is staged and checked in `OutlookAI.new` before anything
  changes; the current one waits in `OutlookAI.old`. A missing
  `OutlookAI.vsto` means an unfinished swap, so it leaves first and arrives
  last. `version.json` is written at the very end.

### Testing
- Tests that touch `Config` statics use `[Collection("Config")]` and
  `ConfigStateScope`; WinForms tests run on an STA thread (`Sta.Run`).
- Settings dialog tests drive the form with helpers (`Saves`, `Save`,
  `Reload`, `Pick`) while the save seam records instead of writing.
- For a behavior change, check that the new test fails without the fix.

## Release Process
1. Merge to `master` with `--no-ff` ("Merge: … (vX.Y.Z)") and push.
2. Push the annotated tag `vX.Y.Z` first; it starts the verify-only Release
   workflow, which waits for the release to appear.
3. Run `.\Deploy\Make-ReleaseZip.ps1 -Tag vX.Y.Z -OutDir out`, then
   `gh release create vX.Y.Z --title vX.Y.Z --notes-file <notes> out\*.zip out\*.zip.sha256`.
4. Check the workflow run and `releases/latest`, then delete `out\`.

## Code Quality Standards

### Code Review Checkpoints
After completing any feature or significant change, perform a self-review:
- [ ] All tests pass
- [ ] No hardcoded secrets, credentials, or PII
- [ ] Admin-only actions stay behind the Settings admin password
- [ ] Error handling covers edge cases (unreadable or busy files, another
      session saving at the same time)
- [ ] No unused usings or dead code introduced
- [ ] Documentation updated if behavior changed (`README.md`,
      `Deploy/README.txt`)

### Security
- Never commit secrets, tokens, `auth.json` or signing keys (`*.pfx` is
  gitignored).
- Validate input at the boundaries: config.xml values against the model
  catalog and the tool list; file actions through `IExportPathPolicy`.
- No send, delete or move tools: model writes are limited to the four
  admin-gated safe writes. `outlook_new_appointment` only opens a window; the
  user saves it.

## Data Sanitization
- Tests and docs use fake data only (generic names, example.com addresses,
  555-xxxx phone numbers).
- Never commit real mailbox content, trace logs or local credentials; keep
  local test tokens in gitignored `*.local.json` files.

## Important Gotchas
- **Subscription OAuth:** inference goes to
  `chatgpt.com/backend-api/codex/responses` (not `api.openai.com/v1/*`) with
  `stream: true` and dotted model slugs (`gpt-5.5`). The model list comes
  from `.../codex/models?client_version=X`, and the client version gates
  which models appear.
- **Antivirus** (e.g. Bitdefender) can quarantine `OutlookAI.dll` under
  Program Files or the updater's downloads, and deletes scratch `.ps1` files
  that contain delete loops; drive such experiments from Python.
- **WebView2:** the PDF renderer needs its own user-data folder
  (`%LOCALAPPDATA%\OutlookAI\WebView2PdfData`); sharing the chat's fails with
  HRESULT 0x8007139F.
- **RDS:** `C:\ProgramData\OutlookAI` (shared sign-in, Settings, model list)
  is writable by every signed-in user, an accepted risk documented in
  `Deploy/README.txt`.
