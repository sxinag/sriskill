# infa_skill — Informatica PowerCenter Automation Toolkit
### Team Presentation | Cox Automotive | ETL Engineering

---

## Slide 1 — Agenda

1. Problem Statement
2. What is infa_skill?
3. Architecture Overview
4. Modes — Live Demo Walkthrough
5. GitHub Integration
6. XML Builder & Mapping Cloner
7. AI-Assisted Design Workflow
8. Real Examples From Our Team
9. Setup & Configuration
10. Q&A

---

## Slide 2 — Problem Statement

### Before infa_skill — the manual effort

| Task | Manual Steps | Time |
|------|-------------|------|
| Export a mapping | Log into Designer, navigate folder, File > Export | 5-10 min |
| Document a mapping | Read XML, build Excel manually | 2-4 hours |
| Import a modified mapping | Handle conflicts, rename duplicates (_1, _2) | 15-30 min |
| Upload artefacts to GitHub | Base64 encode, REST API call, handle SHA for updates | 20-30 min |
| Clone a mapping with modifications | Edit XML by hand, hope encoding stays intact | 30-60 min |

### Pain points
- pmrep.exe is a command-line tool — nobody remembers the exact flags
- XML files are hundreds of kilobytes — not human-readable
- Import conflicts create `mapping_1`, `mapping_2` duplicates silently
- No standard place to store or share mapping documentation
- BOM encoding bugs cause silent failures when pmrep is called from PowerShell

---

## Slide 3 — What is infa_skill?

> A single PowerShell script that automates the full Informatica lifecycle:
> **export → document → modify → build → import → publish**

### One script. Seven modes.

```powershell
.\infa_skill.ps1 -Mode <mode> [options]
```

| Mode | What it does |
|------|-------------|
| `export` | Export mapping/workflow XML from repository |
| `import` | Import XML into repository with conflict control |
| `doc` | Generate Excel business document from XML |
| `exportdoc` | Export + generate Excel in one step |
| `flowdoc` | Generate a high-level markdown data flow summary |
| `buildxml` | Rebuild importable XML from a modified Excel doc |
| `github` | Upload XML + Excel artefacts to GitHub |

### Key design decisions
- **No manual pmrep flags** — all auth is piped interactively via stdin (avoids BOM bug)
- **Credentials from `.env`** — no passwords hardcoded or passed on command line
- **Conflict-safe imports** — `import_control.xml` with REPLACE rules prevents `_1` duplicates
- **DTD auto-copied** — `powrmart.dtd` is placed next to every XML before import

---

## Slide 4 — Architecture

```
.env                         GitHub (GHE or github.com)
  |                               ^
  | credentials                   | Invoke-RestMethod (base64)
  v                               |
infa_skill.ps1  ─────────────────────────────────────────────
  |                                                           |
  |── Invoke-PmrepCommands ──> pmrep.exe (10.5.8)           |
  |       stdin pipe: connect/export/import/exit             |
  |       stdout: captured + logged                          |
  |                                                          |
  |── Build-ExcelDoc ──> Excel COM Automation                |
  |       New-Object -ComObject Excel.Application            |
  |       7-sheet workbook: Summary / Sources / Targets /    |
  |       Transformations / Instances / Data Flow / SQL      |
  |                                                          |
  |── Build-XmlFromExcel ──> XML DOM reconstruction          |
  |       Reads 7 sheets back → POWERMART XML with DOCTYPE   |
  |                                                          |
  |── Invoke-GitHubUpload ──> Contents API PUT               |
         /repos/{owner}/{repo}/contents/{path}/{file}

Output directories:
  temp\infa_exports\   ← XML + Excel + powrmart.dtd
  temp\infa_logs\      ← pmrep logs + script logs (timestamped)
```

---

## Slide 5 — Mode: export

### Export a mapping or workflow to XML

```powershell
# Export a mapping (default folder: OVT)
.\infa_skill.ps1 -Mode export -ObjectName m_FACT_RECON_RTL

# Export from a specific folder
.\infa_skill.ps1 -Mode export -ObjectName m_PS_EMPLOYEE_DATA_RAW -FolderName ODIN

# Export a workflow
.\infa_skill.ps1 -Mode export -ObjectName wf_MSC_RAW_MISC -ObjectType workflow

# Export a session
.\infa_skill.ps1 -Mode export -ObjectName s_m_DIM_AUCTION_HUB_RAW -ObjectType Session
```

### What it does internally
1. Connects to `RepSvcDev` on `DEVDOMG` domain
2. Runs `objectexport -n <name> -o <type> -f <folder> -m -s -b -r`
   - `-m` includes mappings, `-s` includes sessions, `-b` includes schedulers, `-r` includes reusable
3. Writes XML to `temp\infa_exports\<name>.xml`
4. Logs to `temp\infa_logs\<name>_export_<timestamp>.log`

---

## Slide 6 — Mode: import

### Import XML back into the repository

```powershell
# Import by object name (looks for temp\infa_exports\<name>.xml)
.\infa_skill.ps1 -Mode import -ObjectName m_PS_EMPLOYEE_DATA_RAW_claude_FILE -FolderName ODIN

# Import a specific XML file
.\infa_skill.ps1 -Mode import -InputXml "temp\infa_exports\m_ODS_Registration_raw_claude.xml" -FolderName OVT

# Import with a custom control file
.\infa_skill.ps1 -Mode import -ObjectName m_MY_MAPPING -ControlFile "my_control.xml"
```

### Conflict resolution — import_control.xml

Without control file: Informatica appends `_1`, `_2` to conflicting objects silently.

With `import_control.xml`:
```xml
<!-- Default: reuse existing objects (safe for shared sources/targets) -->
<TYPEOBJECT OBJECTTYPENAME="Mapping" RESOLUTION="REUSE"/>

<!-- Override for specific mappings: always replace -->
<SPECIFICOBJECT FOLDERNAME="ODIN"
                NAME="m_PS_EMPLOYEE_DATA_RAW_claude_FILE"
                OBJECTTYPENAME="Mapping"
                REPOSITORYNAME="RepSvcDev"
                RESOLUTION="REPLACE"/>
```

The script **auto-generates a dynamic control file** per import with the correct `FOLDERMAP` for the target folder — no manual editing needed.

---

## Slide 7 — Mode: exportdoc

### Export + document in one command

```powershell
# Export, generate Excel doc
.\infa_skill.ps1 -Mode exportdoc -ObjectName m_FACT_RECON_RTL

# Export, generate Excel doc, AND upload both to GitHub
.\infa_skill.ps1 -Mode exportdoc -ObjectName m_FACT_RECON_RTL -UploadToGitHub

# Works for sessions and workflows too
.\infa_skill.ps1 -Mode exportdoc -ObjectName s_m_DIM_AUCTION_HUB_RAW -ObjectType Session -UploadToGitHub
```

### The 7-sheet Excel workbook

| Sheet | Contents |
|-------|---------|
| Summary | Mapping name, folder, source/target databases, description |
| Source Definitions | All source tables with column names, datatypes, precision |
| Target Definitions | All target tables with column names, datatypes |
| Transformations | Each transformation: type, expressions, filter conditions, lookup SQL |
| Instances | Transformation instances and their positions in the mapping |
| Data Flow | All CONNECTOR elements — port-to-port lineage |
| SQL Queries | Source Qualifier SQL overrides, Pre/Post SQL |

---

## Slide 8 — Mode: flowdoc

### Generate a human-readable high-level data flow

```powershell
.\infa_skill.ps1 -Mode flowdoc -ObjectName m_ODS_Registration_raw
```

Produces `temp\infa_exports\m_ODS_Registration_raw_high_level_flow.md`:

```markdown
## m_ODS_Registration_raw — High Level Data Flow

Sources: ODS_SELLER_OFFERING_RAW, INVENTORY_ITEM, PURCHASE, INVOICE ...
    |
    v
SQ_ODS_REGISTRATION_RAW (Source Qualifier — complex SQL with CTEs)
    |
    v
exp_Validate_Test_Acct --> fil_Test_Accounts (drops test dealer accounts)
    |
    v
LKP_PICKUP_LOCATIONS (SQL override, cached)
EXP_REGISTRATION (TRIM + derived columns)
mplt_MAKE_MODEL_TRIM (reusable — Make/Model standardization)
mplt_ODS_RAW_AUDIT (reusable — batch key + audit trail)
    |
    v
FACT_REGISTRATION_ODS_RAW (187 columns, partition-managed)
```

---

## Slide 9 — Mode: buildxml

### Rebuild an importable XML from a modified Excel design doc

This enables a **no-Designer workflow** for cloning and modifying mappings:

```powershell
# 1. Export + document the original
.\infa_skill.ps1 -Mode exportdoc -ObjectName m_PS_EMPLOYEE_DATA_RAW

# 2. Open Excel, modify source columns, expressions, filter conditions

# 3. Rebuild the XML with a new mapping name
.\infa_skill.ps1 -Mode buildxml -ExcelFile "temp\infa_exports\m_PS_EMPLOYEE_DATA_RAW_transform_doc.xlsx" `
                                -NewObjectName m_PS_EMPLOYEE_DATA_RAW_claude_FILE

# 4. Import the rebuilt XML
.\infa_skill.ps1 -Mode import -ObjectName m_PS_EMPLOYEE_DATA_RAW_claude_FILE -FolderName ODIN
```

### What buildxml generates
- Full `POWERMART > REPOSITORY > FOLDER > SOURCE > TARGET > TRANSFORMATION > MAPPING` structure
- Injects `<!DOCTYPE POWERMART SYSTEM "powrmart.dtd">`
- UTF-8 without BOM
- Literal single quotes in expressions (not `&apos;`)
- `nvarchar2` not `nstring` for Oracle target types
- MAPPINGVARIABLE with correct DATATYPE (`decimal` not `integer` for PRECISION=19)

---

## Slide 10 — Mode: github

### Upload artefacts to GitHub (GHE or github.com)

```powershell
# Upload XML + Excel for an object (after export/doc)
.\infa_skill.ps1 -Mode github -ObjectName m_FACT_RECON_RTL

# Upload specific files
.\infa_skill.ps1 -Mode github -ObjectName m_FACT_RECON_RTL `
    -InputXml "temp\infa_exports\m_FACT_RECON_RTL.xml" `
    -ExcelFile "temp\infa_exports\m_FACT_RECON_RTL_transform_doc.xlsx"

# Or use -UploadToGitHub flag directly in exportdoc
.\infa_skill.ps1 -Mode exportdoc -ObjectName m_FACT_RECON_RTL -UploadToGitHub
```

### How it works
1. Reads `GITHUB_TOKEN`, `GITHUB_REPO`, `GITHUB_BRANCH`, `GITHUB_PATH` from `.env`
2. Base64-encodes the file content (handles both XML and binary `.xlsx`)
3. Calls `PUT /repos/{owner}/{repo}/contents/{path}/{file}`
4. If file already exists: fetches current SHA first, then updates (not duplicate)
5. Files land at: `{GITHUB_PATH}/{FOLDER_NAME}/{filename}` in the repo

### `.env` setup
```
GITHUB_TOKEN=ghp_xxxxxxxxxxxxxxxxxxxxx
GITHUB_REPO=coxauto-etl/infa-artefacts      # or full GHE URL
GITHUB_BRANCH=main
GITHUB_PATH=informatica
```

---

## Slide 11 — AI-Assisted Design Workflow

### Claude Code + infa_skill = full end-to-end automation

The team used Claude Code (AI assistant in VS Code) with infa_skill to:

```
1. Export reference mapping XML
   .\infa_skill.ps1 -Mode exportdoc -ObjectName m_PS_EMPLOYEE_DATA_RAW

2. Describe the change in natural language to Claude:
   "Replace Oracle source with flat file PSDimensionalData_FF,
    keep all transformations, rename to m_PS_EMPLOYEE_DATA_RAW_claude_FILE"

3. Claude reads the XML, builds a PowerShell generator script,
   applies all fixes (filter LIKE -> SUBSTR, port naming collisions,
   SESSIONEXTENSION subtype, MAPPINGVARIABLE datatypes)

4. Import the generated XML
   .\infa_skill.ps1 -Mode import -ObjectName m_PS_EMPLOYEE_DATA_RAW_claude_FILE -FolderName ODIN
```

### Design Spec workflow (new)
- Save requirements to `<mapping>_Design_spec.md`
- AI reads the spec + reference XML + SQL DDL files
- Generates complete XML with correct Informatica structure
- Import and validate in one command

### What Claude has automated for this team
| Mapping/Session | Description |
|-----------------|-------------|
| `m_PS_EMPLOYEE_DATA_RAW_claude_FILE` | Oracle source replaced with flat file (PSDimensionalData CSV) |
| `s_m_PS_EMPLOYEE_DATA_RAW_claude_FILE` | Session with File Reader extension |
| `m_CAI_IAM_USER_STAGE_RAW` | CSV flat file to Oracle staging (IAM employee data) |
| `s_m_CAI_IAM_USER_STAGE_RAW_TEST` | Session with stored proc begin/end |
| `m_ODS_REGISTRATION_RAW_claude` | Cloned from original with modified pickup location logic |

---

## Slide 12 — Real Examples: Data Lineage in Seconds

### Before: find a column's lineage
- Open Designer, navigate to mapping, trace ports manually through transformations
- 20-40 minutes for a complex mapping like `m_ODS_Registration_raw` (28 transformations)

### After: ask Claude + use the exported XML
```
"Use m_ODS_Registration_raw.xml and provide lineage for PICKUP_LOCATION_LKP"
```

Result in seconds:
```
fil_Test_Accounts.INVENTORY_ITEM_ID
  --> LKP_PICKUP_LOCATIONS (SQL override with 3-way CASE)
      CASE
        WHEN OFFSITE='Y' AND LOCATION_CODE='TEMP' -> ODS_LOCATION_RAW (LOCATION_ID|CODE)
        WHEN OFFSITE='Y'                          -> ODS_LOCATION_INFO_RAW (|CODE)
        ELSE                                      -> AUCTION location (|AUCTION_CODE)
  --> EXP_REGISTRATION: LTRIM(RTRIM(i_PICKUP_LOCATION_LKP))
  --> FACT_REGISTRATION_ODS_RAW.PICKUP_LOCATION_LKP
```

### Other lineage queries answered this way
- `AUCTION_CD` in `m_DIM_AUCTION_HUB`
- `LEASE_REIMB_KEY` in `m_FACT_RECON_RTL`
- `SUBCLASS` in `wf_MSC_RAW_MISC` (4 mappings)
- `PICKUP_LOCATION_LKP` in `m_ODS_Registration_raw`

---

## Slide 13 — Known Issues & Lessons Learned

| Issue | Root Cause | Fix Applied |
|-------|-----------|-------------|
| pmrep "Internal Error initializing Parser" | Wrong pmrep.exe (639 KB from CommandLineUtilities) | Use 10.5.8 from `DeveloperClient\pcutils` (811 KB) |
| Import creates `mapping_1` duplicate | REUSE rule in import_control.xml | Add `SPECIFICOBJECT RESOLUTION="REPLACE"` per mapping |
| BOM encoding breaks pmrep stdin | Excel COM changes `[Console]::OutputEncoding` | Use `System.Diagnostics.Process` not pipe operator |
| `LIKE '00%'` parse error in Filter | Informatica Filter does not support SQL LIKE | Use `SUBSTR(EMPLID,1,2) = '00'` |
| `$SESSION_BATCH_KEY` mangled to `$SESSION_ATCH_KEY` | PS `-replace` operator strips `$$` | Use `.Replace()` not `-replace` for Informatica variables |
| Session "extension subType invalid" | Wrong SESSIONEXTENSION SUBTYPE value | Use `NAME="File Reader" SUBTYPE="File Reader"` |
| MAPPINGVARIABLE "precision invalid" | `DATATYPE="integer"` for PRECISION=19 | Use `DATATYPE="decimal"` |
| Router port `DESCR1` naming collision | `DESCR`+`"1"` = `DESCR1`, conflicts with a column named `DESCR1` | Rename to `DESCR_V1` / `DESCR_D2`, update connectors |

---

## Slide 14 — Setup & Configuration

### Prerequisites
- Windows machine with Informatica 10.5.8 PowerCenter client installed
- PowerShell 5.1 (Windows built-in)
- Excel (for `doc` / `buildxml` modes — uses COM automation)
- Network access to `DEVDOMG` domain / `RepSvcDev` repository

### Directory structure
```
C:\users\<you>\claud_infa\
  infa_skill.ps1          <- main script
  import_control.xml      <- conflict resolution rules
  .env                    <- credentials (never commit this)
  temp\
    infa_exports\         <- XML output + Excel docs
    infa_logs\            <- timestamped pmrep + script logs
```

### `.env` file (create once)
```
INFA_USERNAME=your_username
INFA_PASSWORD=your_password
GITHUB_TOKEN=ghp_xxxxxxxxxxxxxxxx
GITHUB_REPO=your-org/your-repo
GITHUB_BRANCH=main
GITHUB_PATH=informatica
```

### First run test
```powershell
.\infa_skill.ps1 -Mode export -ObjectName m_ANY_SMALL_MAPPING -FolderName OVT
```

---

## Slide 15 — Quick Reference Card

```powershell
# ── EXPORT ──────────────────────────────────────────────────────
.\infa_skill.ps1 -Mode export    -ObjectName <name> [-FolderName OVT]
.\infa_skill.ps1 -Mode export    -ObjectName <name> -ObjectType workflow
.\infa_skill.ps1 -Mode export    -ObjectName <name> -ObjectType Session

# ── DOCUMENT ─────────────────────────────────────────────────────
.\infa_skill.ps1 -Mode doc       -ObjectName <name>          # doc from existing XML
.\infa_skill.ps1 -Mode exportdoc -ObjectName <name>          # export + doc
.\infa_skill.ps1 -Mode exportdoc -ObjectName <name> -UploadToGitHub
.\infa_skill.ps1 -Mode flowdoc   -ObjectName <name>          # markdown flow summary

# ── IMPORT ───────────────────────────────────────────────────────
.\infa_skill.ps1 -Mode import    -ObjectName <name> [-FolderName OVT]
.\infa_skill.ps1 -Mode import    -InputXml "temp\infa_exports\<file>.xml"

# ── BUILD & CLONE ─────────────────────────────────────────────────
.\infa_skill.ps1 -Mode buildxml  -ExcelFile "path.xlsx" -NewObjectName <new_name>
# PowerShell clone (rename only):
$c = [System.IO.File]::ReadAllText("original.xml", [System.Text.Encoding]::UTF8)
$c = $c.Replace('NAME ="OLD_NAME"', 'NAME ="NEW_NAME"')
[System.IO.File]::WriteAllText("new.xml", $c, [System.Text.Encoding]::UTF8)

# ── GITHUB ───────────────────────────────────────────────────────
.\infa_skill.ps1 -Mode github    -ObjectName <name>
.\infa_skill.ps1 -Mode github    -ObjectName <name> -InputXml "x.xml" -ExcelFile "x.xlsx"

# ── DEFAULT VALUES ────────────────────────────────────────────────
# Folder:    OVT
# Repo:      RepSvcDev
# Domain:    DEVDOMG
# pmrep:     C:\Informatica\CDIPC_Client\clients\DeveloperClient\pcutils\10.5.8\pmrep.exe
```

---

## Slide 16 — Roadmap / Future Ideas

| Idea | Benefit |
|------|---------|
| `validate` mode — run pmrep validate without import | Catch errors before committing to repo |
| Session statistics via repository DB SQL | 60-day run history, row counts (no pmcmd needed) |
| `compare` mode — diff two mapping XMLs | Review changes before re-import |
| Batch mode — export/doc entire folder at once | Full folder documentation in one command |
| Auto-update Design_spec.md from exported XML | Keeps design docs in sync with repo automatically |
| Workflow builder — generate session + workflow XML | Full workflow creation without Designer |
| Teams/email notification on import failure | Ops alerting without logging into Designer |

---

## Slide 17 — Summary

### infa_skill delivers

| Capability | Time saved |
|-----------|-----------|
| Export any object | 30 sec vs 5-10 min manual |
| Full 7-sheet design document | 30 sec vs 2-4 hours manual |
| Safe import with conflict control | 1 min vs 15-30 min + debugging |
| GitHub publish (XML + Excel) | 10 sec vs 20-30 min manual |
| Clone + rename a mapping | 30 sec vs 30-60 min manual XML editing |
| Data lineage for any column | Seconds (AI-assisted from XML) vs 20-40 min in Designer |

### The bigger picture
> infa_skill turns Informatica artefacts into **version-controlled, documented, shareable objects** —
> making the ETL repository transparent to the whole team, not just the person who built the mapping.

---

*Script location: `C:\users\sxinaganti\claud_infa\infa_skill.ps1`*
*Questions: srinivas.inaganti@coxautoinc.com*
