# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this repository is

A PowerShell-based toolkit for automating Informatica PowerCenter operations (export, import, documentation, XML rebuild) via `pmrep.exe`. All work runs from `C:\users\sxinaganti\claud_infa\`.

---

## Primary script: infa_skill.ps1

All Informatica operations go through this single entry point.

```powershell
# Export mapping/workflow to XML
.\infa_skill.ps1 -Mode export -ObjectName <name> [-ObjectType workflow] [-FolderName <folder>]

# Export AND generate Excel business doc
.\infa_skill.ps1 -Mode exportdoc -ObjectName <name> [-FolderName <folder>]

# Export, generate doc, AND upload both to GitHub
.\infa_skill.ps1 -Mode exportdoc -ObjectName <name> -UploadToGitHub

# Generate Excel doc from existing XML (no re-export)
.\infa_skill.ps1 -Mode doc -ObjectName <name>

# Import XML into repository
.\infa_skill.ps1 -Mode import -ObjectName <name>
.\infa_skill.ps1 -Mode import -InputXml "C:\...\file.xml" [-RetainPersistent] [-ControlFile path]

# Build a new importable XML from a modified Excel doc (optionally upload)
.\infa_skill.ps1 -Mode buildxml -ExcelFile "path.xlsx" -NewObjectName <new_mapping_name> [-UploadToGitHub]

# Upload existing artefacts for an object to GitHub
.\infa_skill.ps1 -Mode github -ObjectName <name>
# Upload specific files
.\infa_skill.ps1 -Mode github -ObjectName <name> -InputXml "path.xml" -ExcelFile "path.xlsx"
```

**Default folder:** `OVT` — pass `-FolderName` to override.  
**Output files:** `temp\infa_exports\<name>.xml` and `temp\infa_exports\<name>_transform_doc.xlsx`.  
**Logs:** `temp\infa_logs\pmrep_{mode}_{name}_{timestamp}.log`.

---

## Configuration (hardcoded in infa_skill.ps1)

| Setting | Value |
|---------|-------|
| Repository | `RepSvcDev` |
| Domain | `DEVDOMG` |
| User domain | `infa_users` |
| pmrep.exe | `C:\Informatica\CDIPC_Client\clients\DeveloperClient\pcutils\10.5.8\pmrep.exe` (811 KB) |
| Credentials | Loaded from `.env` (`INFA_USERNAME`, `INFA_PASSWORD`) |
| GitHub | Loaded from `.env` (`GITHUB_TOKEN`, `GITHUB_REPO`, `GITHUB_BRANCH`, `GITHUB_PATH`) |

**Critical:** Only the 10.5.8 pmrep from `DeveloperClient\pcutils\` works. The one at `CommandLineUtilities\PC\server\bin\pmrep.exe` (639 KB) is too old and causes "Internal Error encountered in initializing Parser" on import.

---

## Architecture

```
infa_skill.ps1          ← main script (export / import / doc / exportdoc / buildxml / github)
infa_export_import_objects.ps1  ← legacy script (export/import only, no doc/buildxml)
import_control.xml      ← pmrep conflict-resolution rules (RESOLVECONFLICT per object type)
.env                    ← credentials (not in source control)
temp/infa_exports/      ← XML + Excel output files + powrmart.dtd (auto-copied)
temp/infa_logs/         ← pmrep stdout logs + script logs
```

**pmrep interaction:** `infa_skill.ps1` drives `pmrep.exe` by piping a heredoc of commands (`connect`, `objectexport`/`objectimport`, `disconnect`, `exit`) to its stdin via `Invoke-PmrepCommands`. It does **not** use pmrep command-line flags for auth — all commands are piped interactively.

**Excel generation** (`doc`/`exportdoc`): Uses PowerShell COM automation (`New-Object -ComObject Excel.Application`) to parse the exported XML and build a 7-sheet workbook: Summary, Source Definitions, Target Definitions, Transformations, Instances, Data Flow, SQL Queries.

**XML rebuild** (`buildxml`): Reads the 7 sheets back, reconstructs the Informatica XML DOM with all POWERMART/REPOSITORY/FOLDER/SOURCE/TARGET/TRANSFORMATION/MAPPING elements, injects the `<!DOCTYPE>` declaration, and saves UTF-8.

**DTD handling:** The script auto-copies `powrmart.dtd` (10.5.8) into `temp\infa_exports\` before every import so the DOCTYPE relative reference resolves correctly.

**GitHub upload** (`github` mode / `-UploadToGitHub`): Uses `Invoke-RestMethod` against the GitHub Contents API (`PUT /repos/{owner}/{repo}/contents/{path}`). Files are base64-encoded before upload, so both binary `.xlsx` and text `.xml` files work. Files are placed at `$GH_PATH/$FOLDER_NAME/<filename>` in the repo. If the file already exists the current SHA is fetched first so the API call is an update rather than a create. Requires `.env` keys: `GITHUB_TOKEN` (classic PAT or fine-grained with `contents: write`), `GITHUB_REPO` (`owner/repo`), optional `GITHUB_BRANCH` (default `main`), optional `GITHUB_PATH` (default `informatica`).

---

## Known issues & fixes

### "Cannot resolve conflict for the object X" on import
`import_control.xml` is missing a `RESOLVECONFLICT` rule for that object type. Add a rule or change `REUSE` to `REPLACE` for Source/Target definitions when importing back into the same repository.

### "Could not find Transformation definition for: SQ_xxx"
A non-reusable SQ (`REUSABLE="NO"`) with that name already exists in the repo under a different mapping. Rename it in the XML before importing:
```powershell
$f = "temp\infa_exports\<file>.xml"
$c = [System.IO.File]::ReadAllText($f, [System.Text.Encoding]::UTF8)
$c = $c -replace 'SQ_OLD_NAME', 'SQ_NEW_NAME'
[System.IO.File]::WriteAllText($f, $c, [System.Text.Encoding]::UTF8)
```

### "Attribute X is not declared for element Y" (DTD validation)
`powrmart.dtd` is not alongside the XML. The script copies it automatically; if running pmrep manually, copy `DeveloperClient\pcutils\10.5.8\powrmart.dtd` next to the XML first.

---

## Typical end-to-end workflow (clone a mapping)

```
1. .\infa_skill.ps1 -Mode exportdoc -ObjectName m_ORIGINAL
2. Open temp\infa_exports\m_ORIGINAL_transform_doc.xlsx, review and modify
3. .\infa_skill.ps1 -Mode buildxml -ExcelFile "...\m_ORIGINAL_transform_doc.xlsx" -NewObjectName m_NEW
4. (If needed) rename non-reusable SQs in the rebuilt XML with PowerShell -replace
5. .\infa_skill.ps1 -Mode import -InputXml "temp\infa_exports\m_NEW.xml"
```
