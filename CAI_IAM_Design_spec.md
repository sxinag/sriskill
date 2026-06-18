# Informatica Mapping Design Prompt — Employee Flat File Ingestion

## Context
Design a new Informatica PowerCenter mapping that replicates the logic of an existing Oracle-sourced employee mapping, replacing the Oracle source with a flat file. Produce both an importable XML and an Excel design document.

---

## Reference Files
All files are in `C:\users\sxinaganti\claud_infa\temp\infa_exports\`

| File | Role |
|------|------|
| `s_m_DIM_AUCTION_HUB_RAW.xml` | Reference mapping — source of all transformation logic, filter, MAPPINGVARIABLE definitions, target definition, and data flow |
| `s_m_DIM_AUCTION_HUB_RAW_transform_doc.xlsx` | Excel design template — use its 7-sheet structure (Summary, Source Definitions, Target Definitions, Transformations, Instances, Data Flow, SQL Queries) |
| `PSDimensionalData20260601.csv` | Flat file source — use its header row as the complete column/field layout |
| `CAI_IAM_USER_STAGE_FF.sql` | Targe table  — use its header row as the complete column/field layout / column lengths|

---

## Output Artifacts
Produce both files in `C:\users\sxinaganti\claud_infa\temp\infa_exports\`:

| Artifact | Name |
|----------|------|
| Informatica XML | `s_m_CAI_IAM_USER_STAGE_RAW_TEST.xml` |
| Excel design doc | `s_m_CAI_IAM_USER_STAGE_RAW_transform_doc.xlsx` |

---

## 1 — Source Definition

Replace the Oracle source (`CAI_IAM_EMP_USER_STAGE` from folder `SC_Dev_Short_Cut_Objects`) with a flat file source using these properties:

| Property | Value |
|----------|-------|
| Name | `FF_PSDimensionalData` |
| Type | `FLAT FILE` |
| DBDNAME | `FlatFile` |
| Delimiter | `,` (comma) |
| Quote character | `DOUBLE` |
| Skip rows | `1` (header row) |
| Strip trailing blanks | `YES` |

**Column layout** — derive all the fields from the CSV header row. All fields use `string` datatype. The columns present in the CSV but absent from the reference Oracle SQL CAI_IAM_USER_STAGE_FF.sql must be **included** as active fields:


## 2 — Target Definition

Keep **exactly** the same as SQL file columns- CAI_IAM_EMP_USER_STAGE.sql
- Instance name: `CAI_IAM_EMP_USER_STAGE`
- Retain all Oracle column types from the reference (`nvarchar2`, `date`, `timestamp`, `nchar`) — use `nvarchar2` not `nstring`

---

## 3 — Mapping Name

`m_CAI_IAM_USER_STAGE_RAW_TEST`
Folder: `ODIN` | Repository: `RepSvcDev`

---

## 4 — Transformation Design

Build the following transformation chain in order:

```
PSDimensionalData_FF
  --> SQ_PSDimensionalData_FF      (Source Qualifier) 
      --> VALID_RECORDS group  --> exp_PASSTHROUGH  
      

### 4g — Reusable Stored Procedures (outside MAPPING tag)
 use the s_m_PS_EMPLOYEE_DATA_RAW.xml for adding ODIN_INFA_SESSION_BEGIN and ODIN_INFA_SESSION_END .
- `ODIN_INFA_SESSION_BEGIN` — Source Pre Load
- `ODIN_INFA_SESSION_END` — Target Post Load
- Copy exactly from reference; both use `Variable:$DBConnection_ODINAPP_SRC`



## 6 — Mapping Variables

Extract all 8 `MAPPINGVARIABLE` tags from `s_m_DIM_AUCTION_HUB_RAW.xml` and include unchanged. Use **literal quotes** in `DEFAULTVALUE` attributes (not XML entities):



## 7 — Session creation Rules
Copy exactly all session properties except ODIN_INFA_SESSION_BEGIN and ODIN_INFA_SESSION_END . from `s_m_DIM_AUCTION_HUB_RAW.xml`
use the s_m_PS_EMPLOYEE_DATA_RAW.xml for adding ODIN_INFA_SESSION_BEGIN and ODIN_INFA_SESSION_END .
- `ODIN_INFA_SESSION_BEGIN` — Source Pre Load
- `ODIN_INFA_SESSION_END` — Target Post Load
- Copy exactly from reference; both use `Variable:$DBConnection_ODINAPP_SRC`

The session points to newly created mapping-m_CAI_IAM_USER_STAGE_RAW_TEST


---

## 8 — XML Generation Rules

- Encoding: UTF-8 without BOM
- DOCTYPE: `<!DOCTYPE POWERMART SYSTEM "powrmart.dtd">`
- Target field datatypes: `nvarchar2` (not `nstring`)
- String literals in expressions: literal single quotes (not `&apos;`)
- No `MAPPINGPARAMETER` elements
- No unicode / non-ASCII characters in any string literal
- `DBDNAME` on the source instance: `PSDimensionalData20260601`
- `import_control.xml` must include a `SPECIFICOBJECT RESOLUTION="REPLACE"` rule for `s_m_CAI_IAM_USER_STAGE_RAW` so re-imports overwrite rather than rename



## 8 — Import Command

Once both output files are validated, import using:

```powershell
.\infa_skill.ps1 -Mode import -ObjectName s_m_CAI_IAM_USER_STAGE_RAW_TEST.xml -FolderName ODIN
```
