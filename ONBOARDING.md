# infa_skill — Informatica PowerCenter Automation Toolkit
### Onboarding Guide for SWAT Team Members

**Toolkit:** `infa_skill.ps1` | **Repo:** `C:\users\<your-id>\claud_infa\` | **Owner:** SWAT ETL Engineering

---

## What is infa_skill?

`infa_skill` is a PowerShell toolkit that automates the full Informatica PowerCenter development lifecycle
from a single script — export, document, clone, rebuild, import, and publish to GitHub — all driven by
plain English prompts in Claude Code.

**Instead of:**
> Open Designer → right-click → export → navigate folders → open XML → edit → import → resolve conflicts

**You say to Claude:**
> *"Export m_ODS_REGISTRATION_RAW from OVT, document it, and upload to GitHub"*

Claude reads this guide automatically and runs the right commands on your behalf.

---

## Prerequisites

| # | Requirement | Notes |
|---|---|---|
| 1 | **PowerCenter Client 10.5.8** | `pmrep.exe` must exist at `C:\Informatica\CDIPC_Client\clients\DeveloperClient\pcutils\10.5.8\pmrep.exe` (811 KB). Do NOT use the 639 KB version — it causes import parser errors. |
| 2 | **Claude Code** | Install from [claude.ai/code](https://claude.ai/code) — CLI or VS Code extension. Requires Claude Pro or Team plan. |
| 3 | **Informatica credentials** | Your personal username and password for `RepSvcDev` / `DEVDOMG`. |
| 4 | **GitHub PAT** | Classic PAT or fine-grained token with `contents: write` on the Informatica repo. Generate at GitHub → Settings → Developer Settings → Personal Access Tokens. |
| 5 | **PowerShell 5.1** | Pre-installed on Windows 11. No additional install needed. |
| 6 | **Microsoft Excel** | Required for Excel doc generation (COM automation). Must be installed locally. |

---

## One-Time Setup

### Step 1 — Clone the repo

```powershell
git clone https://github.com/<org>/<repo> C:\users\<your-id>\claud_infa
cd C:\users\<your-id>\claud_infa
```

### Step 2 — Create your `.env` file

Create a file named `.env` in `C:\users\<your-id>\claud_infa\` (this file is git-ignored — never commit it):

```
INFA_USERNAME=your_informatica_id
INFA_PASSWORD=your_informatica_password
GITHUB_TOKEN=ghp_xxxxxxxxxxxxxxxxxxxx
GITHUB_REPO=org/repo-name
GITHUB_BRANCH=main
GITHUB_PATH=informatica
```

### Step 3 — Create temp folders

These are auto-created on first run, but you can pre-create them:

```powershell
New-Item -ItemType Directory -Force "temp\infa_exports"
New-Item -ItemType Directory -Force "temp\infa_logs"
```

### Step 4 — Verify pmrep connectivity

```powershell
.\infa_skill.ps1 -Mode export -ObjectName m_ODS_REGISTRATION_RAW -FolderName OVT
```

**Expected:** `temp\infa_exports\m_ODS_REGISTRATION_RAW.xml` is created, log shows `0 Errors`.

### Step 5 — Open in Claude Code

**VS Code:** Open the `claud_infa` folder. The Claude Code extension picks up `CLAUDE.md` automatically.

**CLI:**
```powershell
cd C:\users\<your-id>\claud_infa
claude
```

Claude now has full context for every infa_skill command. Just describe what you want.

---

## All Modes — Quick Reference

```powershell
# Export mapping/workflow XML
.\infa_skill.ps1 -Mode export -ObjectName <name> [-ObjectType workflow] [-FolderName <folder>]

# Export + generate Excel business doc
.\infa_skill.ps1 -Mode exportdoc -ObjectName <name> [-FolderName <folder>]

# Export + doc + upload both to GitHub
.\infa_skill.ps1 -Mode exportdoc -ObjectName <name> -UploadToGitHub

# Generate Excel doc from existing XML (no re-export)
.\infa_skill.ps1 -Mode doc -ObjectName <name>

# Import XML into repository
.\infa_skill.ps1 -Mode import -ObjectName <name>
.\infa_skill.ps1 -Mode import -InputXml "C:\...\file.xml" [-RetainPersistent] [-ControlFile path]

# Build a new importable XML from a modified Excel doc
.\infa_skill.ps1 -Mode buildxml -ExcelFile "path.xlsx" -NewObjectName <new_name> [-UploadToGitHub]

# Upload existing artefacts for an object to GitHub
.\infa_skill.ps1 -Mode github -ObjectName <name>
.\infa_skill.ps1 -Mode github -ObjectName <name> -InputXml "path.xml" -ExcelFile "path.xlsx"
```

**Default folder:** `OVT` — pass `-FolderName ODIN` (or any folder name) to override.

---

## Using Claude Code (Natural Language)

Once Claude Code is open in the `claud_infa` folder, you can describe tasks in plain English.
Claude reads `CLAUDE.md` and `ONBOARDING.md` and translates your intent into the right commands.

### Example prompts

| What you say | What Claude does |
|---|---|
| *"Export m_ODS_DEALER_RAW from OVT and generate the doc"* | Runs `exportdoc` mode |
| *"Upload the latest m_ODS_DEALER_RAW artefacts to GitHub"* | Runs `github` mode |
| *"Clone m_ODS_DEALER_RAW to m_ODS_DEALER_RAW_v2 with these changes: ..."* | Exports, modifies XML, imports clone |
| *"Show me the lineage for AUCTION_CODE in m_ODS_DEALER_RAW"* | Reads XML and traces the column through all transformations |
| *"Import m_ODS_DEALER_RAW_v2 into OVT"* | Runs `import` mode with correct control file |
| *"What's in the LKP_PICKUP_LOCATIONS transformation?"* | Reads XML, explains SQL override, ports, and conditions |

---

## Typical End-to-End Workflow (Clone a Mapping)

```
1. Export + document the original:
   .\infa_skill.ps1 -Mode exportdoc -ObjectName m_ORIGINAL -FolderName OVT

2. Open temp\infa_exports\m_ORIGINAL_transform_doc.xlsx
   Review the 7 sheets: Summary, Sources, Targets, Transformations,
   Instances, Data Flow, SQL Queries
   Make your changes in the Excel

3. Rebuild the XML from the modified Excel:
   .\infa_skill.ps1 -Mode buildxml -ExcelFile "...\m_ORIGINAL_transform_doc.xlsx" -NewObjectName m_NEW

4. (If needed) rename non-reusable SQ transformations in the XML:
   $c = [System.IO.File]::ReadAllText("temp\infa_exports\m_NEW.xml", [System.Text.Encoding]::UTF8)
   $c = $c.Replace("SQ_OLD_NAME", "SQ_NEW_NAME")
   [System.IO.File]::WriteAllText("temp\infa_exports\m_NEW.xml", $c, [System.Text.Encoding]::UTF8)

5. Import the new mapping:
   .\infa_skill.ps1 -Mode import -InputXml "temp\infa_exports\m_NEW.xml" -FolderName OVT

6. Upload to GitHub:
   .\infa_skill.ps1 -Mode exportdoc -ObjectName m_NEW -FolderName OVT -UploadToGitHub
```

---

## Output Files

| File | Location | Description |
|---|---|---|
| `<name>.xml` | `temp\infa_exports\` | Informatica PowerCenter export XML |
| `<name>_transform_doc.xlsx` | `temp\infa_exports\` | 7-sheet Excel business documentation |
| `pmrep_<mode>_<name>_<ts>.log` | `temp\infa_logs\` | pmrep stdout log per run |
| `<name>_import_<ts>.log` | `temp\infa_logs\` | Detailed pmrep import validation log |

---

## GitHub Repository Structure

Every upload mirrors the Informatica folder hierarchy:

```
informatica/
  OVT/
    m_ODS_REGISTRATION_RAW.xml
    m_ODS_REGISTRATION_RAW_transform_doc.xlsx
    m_ODS_OFFERING_PROVIDER_RAW_CDC.xml
    ...
  ODIN/
    m_PS_EMPLOYEE_DATA_RAW.xml
    m_CAI_IAM_USER_STAGE_RAW.xml
    ...
  config/
    CLAUDE.md
    import_control.xml
    powrmart.dtd
```

---

## Configuration Reference

| Setting | Value |
|---|---|
| Repository | `RepSvcDev` |
| Domain | `DEVDOMG` |
| User domain | `infa_users` |
| pmrep.exe | `C:\Informatica\CDIPC_Client\clients\DeveloperClient\pcutils\10.5.8\pmrep.exe` |
| Credentials | Loaded from `.env` |
| GitHub | Loaded from `.env` |

---

## Common Issues and Fixes

| Issue | Cause | Fix |
|---|---|---|
| `Internal Error encountered in initializing Parser` on import | Wrong pmrep.exe (639 KB version at CommandLineUtilities) | Use `DeveloperClient\pcutils\10.5.8\pmrep.exe` (811 KB) |
| `Cannot resolve conflict for the object X` | No REPLACE rule in import_control.xml for that mapping | Add `<SPECIFICOBJECT FOLDERNAME="OVT" NAME="<mapping>" OBJECTTYPENAME="Mapping" REPOSITORYNAME="RepSvcDev" RESOLUTION="REPLACE"/>` to `import_control.xml` |
| `Could not find Transformation definition for: SQ_xxx` | Non-reusable SQ name already exists in repo under a different mapping | Rename the SQ in the XML using `.Replace()` before importing |
| `Attribute X is not declared for element Y` (DTD error) | `powrmart.dtd` not alongside the XML | infa_skill auto-copies it; if running pmrep manually, copy `DeveloperClient\pcutils\10.5.8\powrmart.dtd` next to the XML |
| GitHub upload 403/404 | Expired or insufficient PAT scope | Regenerate PAT with `contents: write` on the repo and update `.env` |
| `REP_12990 write-intent lock` on import | Mapping open in PowerCenter Designer by you or another user | Close the mapping in Designer, then re-import |
| `connect is an unknown command` (BOM in stdin) | COM automation (Excel/PowerPoint) corrupted `[Console]::OutputEncoding` | Run the import in a fresh PowerShell window: `powershell.exe -NoProfile -Command "& '.\infa_skill.ps1' -Mode import ..."` |
| Import shows `Reusing` instead of replacing | No SPECIFICOBJECT REPLACE rule in the dynamic control file | Ensure `import_control.xml` has a SPECIFICOBJECT entry for your mapping name and folder |

---

## Excel Documentation — 7 Sheets

The `_transform_doc.xlsx` generated by `exportdoc` / `doc` modes contains:

| Sheet | Contents |
|---|---|
| **Summary** | Mapping name, folder, source/target connections, partition count, braid variables |
| **Source Definitions** | All source tables, columns, data types, database connections |
| **Target Definitions** | Target table, all 180+ columns, data types, load type |
| **Transformations** | All transformations with type, reusability, description |
| **Instances** | Transformation instances within the mapping with instance names |
| **Data Flow** | Port-level lineage: source port → transformation → target port |
| **SQL Queries** | All SQL overrides (Source Qualifier, Lookup SQL, Pre/Post SQL) |

---

## Key Rules for XML Modifications

- Use **`.Replace()`** not **`-replace`** when editing Informatica XML — the `-replace` operator mangles `$$` variables
- Use **`[System.IO.File]::ReadAllText` / `WriteAllText`** with `[System.Text.Encoding]::UTF8` (no BOM)
- Use **literal single quotes** in XML expressions — `&apos;` in XML-encoded strings, not `''`
- Use **`nvarchar2`** not `nstring` for Oracle string column data types in rebuilt XML
- **Never commit `.env`** — it contains personal credentials

---

## Getting Help

- Open an issue or PR in the Informatica infrastructure repo
- Ping the SWAT ETL channel in Slack
- Ask Claude: *"What infa_skill modes are available and when do I use each one?"*
