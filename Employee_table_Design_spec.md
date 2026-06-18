# Informatica Mapping Design Prompt — Employee Flat File Ingestion

## Context
Design a new Informatica PowerCenter mapping that replicates the logic of an existing Oracle-sourced employee mapping, replacing the Oracle source with a flat file. Produce both an importable XML and an Excel design document.

---

## Reference Files
All files are in `C:\users\sxinaganti\claud_infa\temp\infa_exports\`

| File | Role |
|------|------|
| `s_m_PS_EMPLOYEE_DATA_RAW.xml` | Reference mapping — source of all transformation logic, filter, MAPPINGVARIABLE definitions, target definition, and data flow |
| `m_PS_EMPLOYEE_DATA_RAW_transform_doc.xlsx` | Excel design template — use its 7-sheet structure (Summary, Source Definitions, Target Definitions, Transformations, Instances, Data Flow, SQL Queries) |
| `PSDimensionalData20260601.csv` | Flat file source — use its header row as the complete column/field layout |

---

## Output Artifacts
Produce both files in `C:\users\sxinaganti\claud_infa\temp\infa_exports\`:

| Artifact | Name |
|----------|------|
| Informatica XML | `s_m_PS_EMPLOYEE_DATA_RAW_claude_FILE.xml` |
| Excel design doc | `s_m_PS_EMPLOYEE_DATA_RAW_claude_FILE_transform_doc.xlsx` |

---

## 1 — Source Definition

Replace the Oracle source (`CAI_IAM_EMP_USER_STAGE` from folder `SC_Dev_Short_Cut_Objects`) with a flat file source using these properties:

| Property | Value |
|----------|-------|
| Name | `PSDimensionalData_FF` |
| Type | `FLAT FILE` |
| DBDNAME | `PSDimensionalData20260601` |
| Delimiter | `,` (comma) |
| Quote character | `DOUBLE` |
| Skip rows | `1` (header row) |
| Strip trailing blanks | `YES` |

**Column layout** — derive all 69 fields from the CSV header row. All fields use `string` datatype. The columns present in the CSV but absent from the reference Oracle mapping (previously commented out in the SQL) must be **included** as active fields:

```
EEO1CODE, ADDRESS3, BUILDING, DESCR1, LANG_CD, DESCR2, JOB_INDICATOR,
START_DATE, END_DATE, SRC_KEY
```

Use the field name `DESCR1` (not `FF_DESCR1`).

---

## 2 — Target Definition

Keep **exactly** the same target as the reference mapping `s_m_PS_EMPLOYEE_DATA_RAW.xml`:

- Instance name: `Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW`
- Shortcut in folder `ODIN` pointing to `ODIN_PS_EMPLOYEE_DATA_RAW` in `SC_Dev_Short_Cut_Objects`
- Retain all Oracle column types from the reference (`nvarchar2`, `date`, `timestamp`, `nchar`) — use `nvarchar2` not `nstring`
- Also retain the flat file duplicate-records target: `ff_DUP_EMPLID_RECS` (pipe-delimited, fields: `EMPLID`, `NAME`, `REC_COUNTS`)

---

## 3 — Mapping Name

`m_PS_EMPLOYEE_DATA_RAW_claude_FILE`
Folder: `ODIN` | Repository: `RepSvcDev`

---

## 4 — Transformation Design

Build the following transformation chain in order:

```
PSDimensionalData_FF
  --> SQ_PSDimensionalData_FF      (Source Qualifier)
  --> FLT_EMPL_TYPE                (Filter)
  --> RTR_DUPS                     (Router)
      --> VALID_RECORDS group  --> exp_PASSTHROUGH  --> Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW
      --> DUPLICATE_RECORDS group  --> SRTTRANS      --> ff_DUP_EMPLID_RECS
      --> DEFAULT1 (catch-all, unconnected)
```

### 4a — SQ_PSDimensionalData_FF (Source Qualifier, REUSABLE=NO)
- All 69 CSV columns as `string` ports
- `Sql Query`: empty (flat file SQ — no SQL override)
- `Source Filter`: empty
- One `ASSOCIATED_SOURCE_INSTANCE` pointing to `PSDimensionalData_FF`

### 4b — FLT_EMPL_TYPE (Filter, REUSABLE=NO)
- All 69 columns as `INPUT/OUTPUT` ports
- Filter condition (Informatica expression syntax — no SQL `LIKE`):

```
(UPPER(LTRIM(RTRIM(IAM_EMPL_TYPE))) = 'PART-TIME EMPLOYEE'
 OR UPPER(LTRIM(RTRIM(IAM_EMPL_TYPE))) = 'FULL-TIME EMPLOYEE')
AND SUBSTR(EMPLID, 1, 2) = '00'
AND LENGTH(EMPLID) = 8
```

> This replaces the Oracle SQL WHERE clause from the reference SQ.

### 4c — RTR_DUPS (Router, REUSABLE=NO)
- Adapted from reference — no `REC_COUNT` port (not computable from flat file)
- Four groups:

| Group | Order | Type | Condition |
|-------|-------|------|-----------|
| INPUT | 1 | INPUT | — |
| VALID_RECORDS | 2 | OUTPUT | `1 = 1` |
| DUPLICATE_RECORDS | 3 | OUTPUT | `1 = 0` |
| DEFAULT1 | 4 | OUTPUT/DEFAULT | catch-all |

- Output port naming: append suffix `1` for VALID_RECORDS, `3` for DUPLICATE_RECORDS, `2` for DEFAULT1
- **Naming conflict rule**: `DESCR` + `"1"` = `DESCR1` and `DESCR` + `"2"` = `DESCR2` both collide with existing input ports of the same name. Rename only those two conflicting outputs:
  - VALID_RECORDS: `DESCR` output -> `DESCR_V1`
  - DEFAULT1: `DESCR` output -> `DESCR_D2`
- Update downstream connectors to use the renamed ports

### 4d — exp_PASSTHROUGH (Expression, REUSABLE=NO)
- All 69 CSV columns as `INPUT/OUTPUT string` ports (dates remain as strings — flat file source)
- `LOCATION_DESCR` is the input/output port name (maps to Oracle target field `DESCR_LOCATION`)
- Add all missing columns as `INPUT/OUTPUT` pass-through ports
- Computed output ports (carry over all expressions from reference, using **literal single quotes** — not `&apos;`):

| Port | Type | Expression |
|------|------|------------|
| `BATCH_KEY` | OUTPUT decimal | `$$SOURCE_BATCH_KEY` |
| `FILE_NAME` | OUTPUT string | `'PSDimensionalData_FF'` |
| `CREATED_TIMESTAMP` | OUTPUT date/time | `SESSSTARTTIME` |
| `CREATED_BY` | OUTPUT string | `$PMSessionName` |
| `LAST_UPDATE_TIMESTAMP` | OUTPUT date/time | `SESSSTARTTIME` |
| `LAST_UPDATE_BY` | OUTPUT string | `$PMSessionName` |
| `v_EMPL_TYPE` | LOCAL VARIABLE | `DECODE(TRUE, NOT ISNULL(EMPL_TYPE), UPPER(EMPL_TYPE), ISNULL(EMPL_TYPE) AND NOT ISNULL(IAM_EMPL_TYPE), UPPER(IAM_EMPL_TYPE), 'NULL_VALUE')` |
| `v_COMPENSATION_TYPE_CD` | LOCAL VARIABLE | `IIF(v_EMPL_TYPE='NULL_VALUE', NULL, :LKP.LKP_ODIN_XREF_COMPENSATION_TYPE_CD(v_EMPL_TYPE))` |
| `o_COMPENSATION_TYPE_CD` | OUTPUT string | `v_COMPENSATION_TYPE_CD` |
| `o_EMPL_STATUS` | OUTPUT string | `DECODE(TRUE, NOT ISNULL(EMPL_STATUS), EMPL_STATUS, ISNULL(EMPL_STATUS) AND NOT ISNULL(IAM_EMPL_STATUS) AND UPPER(IAM_EMPL_STATUS)='ACTIVE', 'A', ISNULL(EMPL_STATUS) AND NOT ISNULL(IAM_EMPL_STATUS) AND UPPER(IAM_EMPL_STATUS)='DISABLED', 'T', NULL)` |
| `o_HR_STATUS` | OUTPUT string | `DECODE(TRUE, NOT ISNULL(HR_STATUS), HR_STATUS, ISNULL(HR_STATUS) AND NOT ISNULL(IAM_WORKERSTATUS) AND UPPER(IAM_WORKERSTATUS)='EMPLOYEE, ACTIVE', 'A', ISNULL(HR_STATUS) AND NOT ISNULL(IAM_WORKERSTATUS) AND UPPER(IAM_WORKERSTATUS)='CONTRACTOR, ACTIVE', 'A', ISNULL(HR_STATUS) AND NOT ISNULL(IAM_WORKERSTATUS) AND UPPER(IAM_WORKERSTATUS)='EMPLOYEE, TERMINATED', 'I', ISNULL(HR_STATUS) AND NOT ISNULL(IAM_WORKERSTATUS) AND UPPER(IAM_WORKERSTATUS)='CONTRACTOR, TERMINATED', 'I', NULL)` |

### 4e — lkp_ODIN_XREF_COMPENSATION_TYPE_CD (Lookup, REUSABLE=NO)
- Copy exactly from `s_m_PS_EMPLOYEE_DATA_RAW.xml`
- Connected via `:LKP.` call in `exp_PASSTHROUGH` — no explicit port connector required

### 4f — SRTTRANS (Sorter, REUSABLE=NO)
- Sort keys: `EMPLID` ASCENDING, `NAME` ASCENDING
- `Distinct = YES`
- Receives only `EMPLID3` and `NAME3` from DUPLICATE_RECORDS group

### 4g — Reusable Stored Procedures (outside MAPPING tag)
- `ODIN_INFA_SESSION_BEGIN` — Source Pre Load
- `ODIN_INFA_SESSION_END` — Target Post Load
- Copy exactly from reference; both use `Variable:$DBConnection_ODINAPP_SRC`

---

## 5 — Connector Map (key field routing)

| From Instance | From Field | To Instance | To Field |
|---------------|-----------|-------------|----------|
| RTR_DUPS | `LOCATION_DESCR1` | exp_PASSTHROUGH | `LOCATION_DESCR` |
| exp_PASSTHROUGH | `LOCATION_DESCR` | Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW | `DESCR_LOCATION` |
| exp_PASSTHROUGH | `LASTUPDDTTM` | Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW | `SRC_LASTUPDDTTM` |
| exp_PASSTHROUGH | `JOB_ENTRY_DT` | Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW | `JOB_ENTRY_DATE` |
| exp_PASSTHROUGH | `o_COMPENSATION_TYPE_CD` | Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW | `COMPENSATION_TYPE_CD` |
| exp_PASSTHROUGH | `o_EMPL_STATUS` | Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW | `EMPL_STATUS` |
| exp_PASSTHROUGH | `o_HR_STATUS` | Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW | `HR_STATUS` |
| RTR_DUPS | `EMPLID3` | SRTTRANS | `EMPLID` |
| RTR_DUPS | `NAME3` | SRTTRANS | `NAME` |
| SRTTRANS | `EMPLID` | ff_DUP_EMPLID_RECS | `EMPLID` |
| SRTTRANS | `NAME` | ff_DUP_EMPLID_RECS | `NAME` |

All other fields: `RTR_DUPS VALID_RECORDS (name+"1")` -> `exp_PASSTHROUGH (name)` -> `Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW (name)` for fields that exist in the Oracle target.

---

## 6 — Mapping Variables

Extract all 8 `MAPPINGVARIABLE` tags from `s_m_PS_EMPLOYEE_DATA_RAW.xml` and include unchanged. Use **literal quotes** in `DEFAULTVALUE` attributes (not XML entities):

| Variable | Type | Default |
|----------|------|---------|
| `$$SOURCE_BATCH_KEY` | decimal | _(empty)_ |
| `$$SESSION_BATCH_KEY` | decimal | _(empty)_ |
| `$$SQ_HINT` | string | _(empty)_ |
| `$$WHERE_CLAUSE001` | string | _(empty)_ |
| `$$WHERE_CLAUSE002` | string | _(empty)_ |
| `$$WHERE_CLAUSE003` | string | _(empty)_ |
| `$$SRC` | string | `'WD'` |
| `$$SRC_COLUMN` | string | `'COMPENSATION_TYPE_CD'` |

---


## 7 — Session creation Rules
Copy exactly all session properties from `s_m_PS_EMPLOYEE_DATA_RAW.xml`
The session points to newly created mapping-m_PS_EMPLOYEE_DATA_RAW_claude_FILE


---

## 8 — XML Generation Rules

- Encoding: UTF-8 without BOM
- DOCTYPE: `<!DOCTYPE POWERMART SYSTEM "powrmart.dtd">`
- Target field datatypes: `nvarchar2` (not `nstring`)
- String literals in expressions: literal single quotes (not `&apos;`)
- No `MAPPINGPARAMETER` elements
- No unicode / non-ASCII characters in any string literal
- `DBDNAME` on the source instance: `PSDimensionalData20260601`
- `import_control.xml` must include a `SPECIFICOBJECT RESOLUTION="REPLACE"` rule for `m_PS_EMPLOYEE_DATA_RAW_claude_FILE` so re-imports overwrite rather than rename



## 8 — Import Command

Once both output files are validated, import using:

```powershell
.\infa_skill.ps1 -Mode import -ObjectName s_m_PS_EMPLOYEE_DATA_RAW_claude_FILE -FolderName ODIN
```
