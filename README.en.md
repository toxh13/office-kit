<p align="center"><img src="build/icon.png" width="96" alt="Office Kit"></p>

# Office Kit

A Windows desktop app to **open, check and edit** Hangul (HWP/HWPX), Word, PowerPoint and Excel documents — by hand or by talking to an AI.

[Website](https://toxh13.github.io/office-kit/) · [Download (Releases)](https://github.com/toxh13/office-kit/releases/latest) · [한국어 README](README.md)

![Office Kit main window: document preview on the left, AI assistant on the right](site/images/main.png)

- Reads and edits HWP/HWPX, docx, pptx and xlsx **without** Hancom Office or Microsoft Office (built-in engines and editors).
- If those programs **are** installed, Office Kit uses them for exact previews and PDF export.
- Hangul documents can be saved as **PDF** even without Hancom Office.
- The AI uses the **Claude Code** or **Codex** CLI that you installed and signed in to yourself. Office Kit never handles your credentials.
- Office Kit does not include Claude Code or Codex. It runs the official program you installed, unmodified; sign-in happens inside that program with your own account, and usage counts against your own account. Office Kit is not affiliated with Anthropic or OpenAI.
- UI languages: Korean, English, Japanese (Settings → Preview · display → Language; follows Windows by default).

## Requirements

| Item | Details |
|---|---|
| OS | **Windows 10/11 (x64)** |
| AI features (optional) | [Claude Code](https://code.claude.com/docs) or [Codex CLI](https://github.com/openai/codex), installed and signed in by you. Viewing, editing and converting work without them |
| Exact preview / PDF (optional) | Installed Word, Excel, PowerPoint or Hancom Office. Otherwise the built-in engines are used |

## Install

1. Download **`OfficeKit-Setup-<version>.exe`** from [GitHub Releases](https://github.com/toxh13/office-kit/releases/latest).
2. Run it. It installs for the current user only, no admin rights needed (`%LOCALAPPDATA%\Programs\Office Kit`).
3. If "Windows protected your PC" appears, click **More info → Run anyway**. The installer is not code-signed.

The installer adds shortcuts, an **"Open with Office Kit"** context-menu entry and registers Office Kit as a *candidate* default app (you choose whether to make it the default). Uninstall from Settings → Apps.

When a new version is out, a bar in the Home tab tells you. It is downloaded and installed only when you press the button (see [New versions](#new-versions)). You can also download it from Releases and install it over the old one. Versions up to 0.2.0 do not have this notice, so get the new version from Releases yourself. The installer closes the app and the Office Kit server started by AI tools; restart Claude or the other AI app afterwards to connect again.

## Features

**Tabs for many documents, and AI that reads several at once** — open Hangul, Word, Excel, PowerPoint and PDF files as tabs in one window, like browser tabs (Ctrl+Tab, Ctrl+1–9, Ctrl+W, Ctrl+T for the home tab, Ctrl+N for another window). In the AI panel, **Add open tab** passes other tabs as read-only material, so you can say "fill this letter from the list in 명단.xlsx". Your tabs come back the next time you start the app. Every tab shows a format badge (한 for Hangul, W, X, P, PDF), and Settings → Preview · display → **Group tabs by format** keeps the same formats together (off by default). Office files downloaded from the internet open in a safe text preview tab with **Open in Windows program**.

**Preview and AI chat** — drop a document on the window; ask the AI things like "Fill the 담당자 field with Hong Gildong". Changes show up in the preview right away, with **View changes** and **Undo this chat**.

![AI chat screen (example conversation)](site/images/ai-chat.png)
*The conversation in this picture is an example for illustration.*

**Edit Hangul documents in the app** (Ctrl+E) — offline, no Hancom Office needed. Saved in the original format.

![Hangul editor](site/images/edit-hwp.png)

**Edit Word, Excel and PowerPoint files in the app** — built-in editor (see License for its origin), offline, no Microsoft Office needed.

| Document (docx) | Spreadsheet (xlsx) | Slides (pptx) |
|---|---|---|
| ![Document editor](site/images/edit-docx.png) | ![Spreadsheet editor](site/images/edit-xlsx.png) | ![Slide editor](site/images/edit-pptx.png) |

**Create many documents from a list** — one form and one Excel or CSV list give you one document per row. Use it for certificates, notices or application forms. It works offline, without the AI, and never changes the form or the list.

![Creating many documents from a list: each field of the form is matched to a column](site/images/merge.png)

Put `{{name}}`-style fields in the form where the values go (Hangul form fields work too). The first row of the list holds the column names.

1. Open the tools menu (🔧) → **Create many documents from a list**, then pick the form and the list.
2. Check which column fills each field. Matching names are paired for you; for the rest, pick a column or **Leave blank**. Set the file name (for example `{{성명}}_수료증`) and the folder.
3. Check one with **Preview the first**, then make them all.

| Item | Details |
|---|---|
| Form | hwp hwpx hwt docx pptx xlsx. The new documents have the same format |
| List | xlsx xlsm csv, at most 1,000 rows at a time |
| PDF (optional) | Hangul forms need no other program. Word, Excel and PowerPoint forms need that program. If a PDF cannot be made, the document is kept and the reason is shown |

- The form, the list and existing files are never overwritten; a number is added to the name instead.
- Hidden or filtered rows are left out, and you are told how many.
- Blank values, and places that cannot be filled (comments, charts), are reported.
- If one row fails, the rest are still made. You can save the result of every row as a CSV report.

**Find and mask personal data** — Korean resident registration numbers, phone numbers, e-mail, card, account, passport and driver's licence numbers. Creates a masked copy and leaves the original untouched. Works offline.

![Find and mask personal data](site/images/pii.png)

> Detection is pattern-based and **can miss things** (text inside images, numbers in unusual formats). Sheet names and embedded OLE objects cannot be masked; you are told where a value is left. Always open the masked copy and check it before sharing.

**New documents** — blank, from templates, or "ask the AI to write it".

![New document](site/images/new-doc.png)

**PDF tools** — view PDFs, ask the AI about them, merge, extract or delete pages, rotate. Offline; the original is kept.

![PDF tools](site/images/pdf-tools.png)

## New versions

- While the app is running, it asks GitHub once a day for the newest release. If there is one, a bar appears in the Home tab. A failed check is tried again an hour later, and a new version you have not installed or skipped is looked up again when the app starts.
- Read **Changes**, then choose **Download and install** or **Skip this version**. Nothing is downloaded or installed until you press the button.
- The file is installed only if its size and SHA-256 match the values GitHub gives; otherwise it is deleted and you are told. The app asks once more before installing.
- Office Kit closes during the install. Document tools connected to Claude or Codex stop too; restart that program to reconnect them.
- **Turn it off** in Settings → Preview · display → **New version notices**. **Check now** still works when it is off.
- The check sends no document, usage or version information. As with any web request, GitHub sees things like your IP address.
- The installer is not code-signed. On networks that need a proxy the check may fail; download from Releases instead.

## Data notice

- **When you use the AI features, document contents are sent to Anthropic (Claude Code) or OpenAI (Codex) under your own account**, and are handled under their terms and privacy policies.
- Without the AI, documents stay on your PC. Office Kit has no server of its own and sends no telemetry.
- Only one thing uses the network by itself: the once-a-day check for a new version on GitHub. It sends no document, usage or version information, and you can turn it off ([New versions](#new-versions)).
- Everything else happens only when you ask for it: the AI chat, downloading a new version (from GitHub), downloading the Hancom automation security module (from Hancom's official GitHub), or opening a link in your default browser.

## Use it from Claude Desktop, Claude Code or Codex (MCP)

In the app: Settings → **Connections** → turn on the target, then restart that program. Or from a terminal:

```powershell
office-kit setup claude-desktop
office-kit setup claude-code
office-kit setup codex
office-kit setup codex --remove
```

Manual config (Claude Desktop):

```json
{
  "mcpServers": {
    "office-kit": {
      "command": "C:\\Users\\<you>\\AppData\\Local\\Programs\\Office Kit\\Office Kit.exe",
      "args": ["C:\\Users\\<you>\\AppData\\Local\\Programs\\Office Kit\\resources\\app\\src\\mcp\\server.mjs"],
      "env": { "ELECTRON_RUN_AS_NODE": "1" }
    }
  }
}
```

No separate Node.js is needed. The 23 tools:

| Group | Tools |
|---|---|
| Common | `office_status` `office_info` `office_read` `office_fields` `office_fill` `office_replace` `office_set_cells` `office_convert` `office_create` `office_page_image` |
| Personal data | `office_find_pii` `office_mask_pii` |
| Batch / PDF | `office_hwpx_batch` `office_merge` `office_pdf_tools` |
| Per format | `hwp_inspect` `hwp_edit` `word_inspect` `word_edit` `ppt_inspect` `ppt_edit` `excel_inspect` `excel_edit` |

Example arguments for `office_merge` (many documents from a list). With `dry_run` set to `true` it only shows the matches and file names and makes nothing:

```json
{
  "template": "C:/문서/신청서.hwpx",
  "roster": "C:/문서/명단.xlsx",
  "outDir": "C:/문서/신청서들",
  "name": "{{성명}}_신청서",
  "dry_run": true
}
```

The same from a terminal, after turning on the command line in Settings → **Connections**:

```powershell
office-kit merge 신청서.hwpx 명단.xlsx --out 신청서들 --name "{{성명}}_신청서"
```

Tool messages and the command line (`office-kit help`) are in Korean.

## Known limitations

- Windows only; installer not code-signed.
- The built-in Hangul engine/editor and the in-app Office editor are not identical to Hancom Office or Microsoft Office. Check important documents after saving.
- PDF export of docx/pptx/xlsx needs the matching Microsoft Office program.

More details (in Korean): [README.md](README.md), [docs/FEATURES.md](docs/FEATURES.md). Building from source: [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md).

## Code signing policy

Office Kit plans to apply for free code signing from SignPath Foundation. What is signed, team roles and the privacy policy: [`docs/CODE-SIGNING-POLICY.md`](docs/CODE-SIGNING-POLICY.md). Current releases are not signed.

## License

- Office Kit's own source files: [MIT](LICENSE) © toxh13. Bundled third-party components and their licenses are listed in [THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt).
- **AGPL parts**: the office editor bundle (`vendor/office-editor/`, a modified ONLYOFFICE Docs Community Edition 9.4.0 with filex-office-editor) and files marked `SPDX-License-Identifier: AGPL-3.0-*` (filex patches, the font list generator) are under the **GNU AGPL v3** ([text](LICENSES/AGPL-3.0.txt), [ONLYOFFICE additional terms](LICENSES/ONLYOFFICE-additional-terms.txt)).
- Because the AGPL font list generator is loaded into the app's main process, **the installed application as a whole is distributed under the AGPL-3.0**. Its complete source is this repository at the matching release tag, plus the `office-editor-source-<version>.zip` attached to each Release. Details: [docs/LICENSES-OFFICE-EDITOR.md](docs/LICENSES-OFFICE-EDITOR.md).
- PDF.js (inside unpdf) is under the Apache License 2.0 ([text](LICENSES/Apache-2.0.txt)).
- **No warranty**: provided "as is", without warranty of any kind.

**Trademarks** — Hancom, Hangul (한글) and HWP are trademarks of Hancom Inc. Word, Excel and PowerPoint are trademarks of Microsoft and are used only to refer to file formats. ONLYOFFICE® and ONLYOFFICE Docs™ are trademarks of Ascensio System SIA. Claude is a trademark of Anthropic; Codex of OpenAI. Office Kit is not affiliated with or endorsed by any of them.
