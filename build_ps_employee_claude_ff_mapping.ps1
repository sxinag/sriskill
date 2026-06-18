#Requires -Version 5.1
<#
.SYNOPSIS
    Generates m_PS_EMPLOYEE_DATA_RAW_claude_ff Informatica mapping XML and Excel design doc.
.DESCRIPTION
    Produces:
      - temp\infa_exports\m_PS_EMPLOYEE_DATA_RAW_claude_ff.xml
      - temp\infa_exports\m_PS_EMPLOYEE_DATA_RAW_claude_ff_transform_doc.xlsx

    Flat-file adaptation of m_PS_EMPLOYEE_DATA_RAW:
      - Source: FlatFile (PSDimensionalData20260601.csv) instead of Oracle
      - Filter: FLT_EMPL_TYPE (new Filter transformation)
      - REC_COUNT: hardcoded to 1 via exp_ADD_REC_COUNT (no window function)
      - DESCR1/DESCR2 renamed to FF_DESCR1/FF_DESCR2 to avoid Router suffix conflicts
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
$ScriptRoot = "C:\Users\SXINAGANTI\claud_infa"
$ExportDir  = Join-Path $ScriptRoot "temp\infa_exports"
$XmlOut     = Join-Path $ExportDir  "m_PS_EMPLOYEE_DATA_RAW_claude_ff.xml"
$XlsxOut    = Join-Path $ExportDir  "m_PS_EMPLOYEE_DATA_RAW_claude_ff_transform_doc.xlsx"

if (-not (Test-Path $ExportDir)) { New-Item -ItemType Directory -Force -Path $ExportDir | Out-Null }

# ---------------------------------------------------------------------------
# Column definitions  (69 columns — all string, flat file)
# DESCR1 renamed FF_DESCR1, DESCR2 renamed FF_DESCR2 to avoid Router suffix conflict
# ---------------------------------------------------------------------------
$cols = @(
  @{N="EMPLID";             P=50;  IsNew=$false},
  @{N="NAME";               P=500; IsNew=$false},
  @{N="LAST_NAME";          P=100; IsNew=$false},
  @{N="FIRST_NAME";         P=100; IsNew=$false},
  @{N="MIDDLE_NAME";        P=100; IsNew=$false},
  @{N="PREFERRED_NAME";     P=200; IsNew=$false},
  @{N="CEH_PRF_LAST_NAME";  P=100; IsNew=$false},
  @{N="PREF_FIRST_NAME";    P=100; IsNew=$false},
  @{N="EMAIL_ADDR";         P=200; IsNew=$false},
  @{N="NAME_SUFFIX";        P=20;  IsNew=$false},
  @{N="HIRE_DT";            P=50;  IsNew=$false},
  @{N="REHIRE_DT";          P=50;  IsNew=$false},
  @{N="SERVICE_DT";         P=50;  IsNew=$false},
  @{N="CMPNY_SENIORITY_DT"; P=50;  IsNew=$false},
  @{N="TERMINATION_DT";     P=50;  IsNew=$false},
  @{N="LAST_DATE_WORKED";   P=50;  IsNew=$false},
  @{N="HR_STATUS";          P=10;  IsNew=$false},
  @{N="SUPERVISOR_ID";      P=50;  IsNew=$false},
  @{N="JOBCODE";            P=50;  IsNew=$false},
  @{N="DESCR";              P=500; IsNew=$false},
  @{N="EEO1CODE";           P=10;  IsNew=$true},
  @{N="REG_TEMP";           P=10;  IsNew=$false},
  @{N="FULL_PART_TIME";     P=10;  IsNew=$false},
  @{N="COMPANY";            P=50;  IsNew=$false},
  @{N="DEPTID";             P=50;  IsNew=$false},
  @{N="DESCR_DEPT";         P=500; IsNew=$false},
  @{N="LOCATION";           P=50;  IsNew=$false},
  @{N="LOCATION_DESCR";     P=500; IsNew=$false},
  @{N="ADDRESS1";           P=200; IsNew=$false},
  @{N="ADDRESS2";           P=200; IsNew=$false},
  @{N="ADDRESS3";           P=200; IsNew=$true},
  @{N="CITY";               P=100; IsNew=$false},
  @{N="STATE";              P=50;  IsNew=$false},
  @{N="COUNTY";             P=100; IsNew=$false},
  @{N="POSTAL";             P=50;  IsNew=$false},
  @{N="COUNTRY";            P=50;  IsNew=$false},
  @{N="MANAGER_LEVEL";      P=10;  IsNew=$false},
  @{N="MANAGER_LEVEL_DESC"; P=100; IsNew=$false},
  @{N="CEH_SUBDIVISION";    P=100; IsNew=$false},
  @{N="CEH_SUBDIVISN_DESC"; P=200; IsNew=$false},
  @{N="BUILDING";           P=50;  IsNew=$true},
  @{N="FF_DESCR1";          P=500; IsNew=$true},
  @{N="COUNTRY_CODE";       P=10;  IsNew=$false},
  @{N="LANG_CD";            P=10;  IsNew=$true},
  @{N="PER_ORG";            P=10;  IsNew=$false},
  @{N="ELIG_CONFIG1";       P=10;  IsNew=$false},
  @{N="ELIG_CONFIG6";       P=10;  IsNew=$false},
  @{N="CEH_BUS_ENTITY";     P=50;  IsNew=$false},
  @{N="BUSINESS_UNIT";      P=10;  IsNew=$false},
  @{N="FF_DESCR2";          P=500; IsNew=$true},
  @{N="EMPL_STATUS";        P=10;  IsNew=$false},
  @{N="JOB_INDICATOR";      P=10;  IsNew=$true},
  @{N="UNION_CD";           P=50;  IsNew=$false},
  @{N="CEH_HR_COREPILLAR";  P=100; IsNew=$false},
  @{N="CEH_HR_CAIDIVISION"; P=100; IsNew=$false},
  @{N="CEH_HR_CAIBRAND";    P=100; IsNew=$false},
  @{N="CEH_HR_CAIFUNCTION"; P=100; IsNew=$false},
  @{N="CEH_HR_CAIREPGROUP"; P=100; IsNew=$false},
  @{N="LASTUPDDTTM";        P=50;  IsNew=$false},
  @{N="TYPE_CHECKING";      P=10;  IsNew=$false},
  @{N="EMPL_TYPE";          P=50;  IsNew=$false},
  @{N="JOB_ENTRY_DT";       P=50;  IsNew=$false},
  @{N="LOGIN";              P=50;  IsNew=$false},
  @{N="START_DATE";         P=50;  IsNew=$true},
  @{N="END_DATE";           P=50;  IsNew=$true},
  @{N="SRC_KEY";            P=50;  IsNew=$true},
  @{N="IAM_WORKERSTATUS";   P=100; IsNew=$false},
  @{N="IAM_EMPL_STATUS";    P=50;  IsNew=$false},
  @{N="IAM_EMPL_TYPE";      P=50;  IsNew=$false}
)

# ---------------------------------------------------------------------------
# exp_PASSTHROUGH input/output passthrough field list
# (Receives from RTR_DUPS VALID_RECORDS — "1" suffix; excludes REC_COUNT)
# Note: LOCATION_DESCR (col) -> received as LOCATION_DESCR1 from router
#       and mapped to port named DESCR_LOCATION in exp_PASSTHROUGH
# ---------------------------------------------------------------------------
$expPassthroughFields = @(
  @{N="EMPLID";             P=50},
  @{N="NAME";               P=500},
  @{N="LAST_NAME";          P=100},
  @{N="FIRST_NAME";         P=100},
  @{N="MIDDLE_NAME";        P=100},
  @{N="PREFERRED_NAME";     P=200},
  @{N="CEH_PRF_LAST_NAME";  P=100},
  @{N="PREF_FIRST_NAME";    P=100},
  @{N="EMAIL_ADDR";         P=200},
  @{N="NAME_SUFFIX";        P=20},
  @{N="HIRE_DT";            P=50},
  @{N="REHIRE_DT";          P=50},
  @{N="SERVICE_DT";         P=50},
  @{N="CMPNY_SENIORITY_DT"; P=50},
  @{N="TERMINATION_DT";     P=50},
  @{N="LAST_DATE_WORKED";   P=50},
  @{N="HR_STATUS";          P=10},
  @{N="SUPERVISOR_ID";      P=50},
  @{N="JOBCODE";            P=50},
  @{N="DESCR";              P=500},
  @{N="EEO1CODE";           P=10},
  @{N="REG_TEMP";           P=10},
  @{N="FULL_PART_TIME";     P=10},
  @{N="COMPANY";            P=50},
  @{N="DEPTID";             P=50},
  @{N="DESCR_DEPT";         P=500},
  @{N="LOCATION";           P=50},
  @{N="DESCR_LOCATION";     P=500},   # LOCATION_DESCR1 from router mapped here
  @{N="ADDRESS1";           P=200},
  @{N="ADDRESS2";           P=200},
  @{N="ADDRESS3";           P=200},
  @{N="CITY";               P=100},
  @{N="STATE";              P=50},
  @{N="COUNTY";             P=100},
  @{N="POSTAL";             P=50},
  @{N="COUNTRY";            P=50},
  @{N="MANAGER_LEVEL";      P=10},
  @{N="MANAGER_LEVEL_DESC"; P=100},
  @{N="CEH_SUBDIVISION";    P=100},
  @{N="CEH_SUBDIVISN_DESC"; P=200},
  @{N="BUILDING";           P=50},
  @{N="FF_DESCR1";          P=500},
  @{N="COUNTRY_CODE";       P=10},
  @{N="LANG_CD";            P=10},
  @{N="PER_ORG";            P=10},
  @{N="ELIG_CONFIG1";       P=10},
  @{N="ELIG_CONFIG6";       P=10},
  @{N="CEH_BUS_ENTITY";     P=50},
  @{N="BUSINESS_UNIT";      P=10},
  @{N="FF_DESCR2";          P=500},
  @{N="EMPL_STATUS";        P=10},
  @{N="JOB_INDICATOR";      P=10},
  @{N="UNION_CD";           P=50},
  @{N="CEH_HR_COREPILLAR";  P=100},
  @{N="CEH_HR_CAIDIVISION"; P=100},
  @{N="CEH_HR_CAIBRAND";    P=100},
  @{N="CEH_HR_CAIFUNCTION"; P=100},
  @{N="CEH_HR_CAIREPGROUP"; P=100},
  @{N="LASTUPDDTTM";        P=50},
  @{N="TYPE_CHECKING";      P=10},
  @{N="EMPL_TYPE";          P=50},
  @{N="JOB_ENTRY_DT";       P=50},
  @{N="LOGIN";              P=50},
  @{N="START_DATE";         P=50},
  @{N="END_DATE";           P=50},
  @{N="SRC_KEY";            P=50},
  @{N="IAM_WORKERSTATUS";   P=100},
  @{N="IAM_EMPL_STATUS";    P=50},
  @{N="IAM_EMPL_TYPE";      P=50}
)

# ---------------------------------------------------------------------------
# Derived OUTPUT ports for exp_PASSTHROUGH (after passthrough fields)
# Use literal single quotes — XmlDocument encodes them to &apos; automatically
# ---------------------------------------------------------------------------
$derivedPorts = @(
  @{N="BATCH_KEY";             DT="decimal";   P=19;  Scale=0; PT="OUTPUT";
    Expr='$$SOURCE_BATCH_KEY';  DV="ERROR('transformation error')"},
  @{N="FILE_NAME";             DT="string";    P=50;  Scale=0; PT="OUTPUT";
    Expr="'PSDimensionalData'"; DV="ERROR('transformation error')"},
  @{N="CREATED_TIMESTAMP";     DT="date/time"; P=29;  Scale=9; PT="OUTPUT";
    Expr='SESSSTARTTIME';       DV="ERROR('transformation error')"},
  @{N="CREATED_BY";            DT="string";    P=100; Scale=0; PT="OUTPUT";
    Expr='$PMSessionName';      DV="ERROR('transformation error')"},
  @{N="LAST_UPDATE_TIMESTAMP"; DT="date/time"; P=29;  Scale=9; PT="OUTPUT";
    Expr='SESSSTARTTIME';       DV="ERROR('transformation error')"},
  @{N="LAST_UPDATE_BY";        DT="string";    P=100; Scale=0; PT="OUTPUT";
    Expr='$PMSessionName';      DV="ERROR('transformation error')"},
  @{N="v_EMPL_TYPE";           DT="string";    P=50;  Scale=0; PT="LOCAL VARIABLE";
    Expr="DECODE(TRUE,NOT ISNULL(EMPL_TYPE), UPPER(EMPL_TYPE),ISNULL(EMPL_TYPE) AND NOT ISNULL(IAM_EMPL_TYPE) , UPPER(IAM_EMPL_TYPE),'NULL_VALUE')";
    DV=""},
  @{N="v_COMPENSATION_TYPE_CD"; DT="string";   P=10;  Scale=0; PT="LOCAL VARIABLE";
    Expr="IIF(v_EMPL_TYPE='NULL_VALUE' , NULL, :LKP.lkp_ODIN_XREF_COMPENSATION_TYPE_CD(v_EMPL_TYPE))";
    DV=""},
  @{N="o_COMPENSATION_TYPE_CD"; DT="string";   P=10;  Scale=0; PT="OUTPUT";
    Expr="v_COMPENSATION_TYPE_CD"; DV="ERROR('transformation error')"},
  @{N="o_EMPL_STATUS";          DT="string";   P=10;  Scale=0; PT="OUTPUT";
    Expr="DECODE (TRUE,NOT ISNULL(EMPL_STATUS), EMPL_STATUS,ISNULL(EMPL_STATUS) AND NOT ISNULL(IAM_EMPL_STATUS) AND UPPER(IAM_EMPL_STATUS)='ACTIVE', 'A',ISNULL(EMPL_STATUS) AND NOT ISNULL(IAM_EMPL_STATUS) AND UPPER(IAM_EMPL_STATUS)='DISABLED', 'T',NULL)";
    DV="ERROR('transformation error')"},
  @{N="o_HR_STATUS";            DT="string";   P=10;  Scale=0; PT="OUTPUT";
    Expr="DECODE(TRUE,NOT ISNULL(HR_STATUS), HR_STATUS,ISNULL(HR_STATUS) AND NOT ISNULL(IAM_WORKERSTATUS) AND UPPER(IAM_WORKERSTATUS)='EMPLOYEE, ACTIVE' , 'A',ISNULL(HR_STATUS) AND NOT ISNULL(IAM_WORKERSTATUS) AND UPPER(IAM_WORKERSTATUS)='CONTRACTOR, ACTIVE' , 'A',ISNULL(HR_STATUS) AND NOT ISNULL(IAM_WORKERSTATUS) AND UPPER(IAM_WORKERSTATUS)='EMPLOYEE, TERMINATED' , 'I',ISNULL(HR_STATUS) AND NOT ISNULL(IAM_WORKERSTATUS) AND UPPER(IAM_WORKERSTATUS)='CONTRACTOR, TERMINATED' , 'I',NULL)";
    DV="ERROR('transformation error')"}
)

# ---------------------------------------------------------------------------
# Target fields for ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE (Oracle)
# ---------------------------------------------------------------------------
$targetFields = @(
  @{N="EMPLID";               P=50;  DT="nvarchar2"},
  @{N="NAME";                 P=500; DT="nvarchar2"},
  @{N="LAST_NAME";            P=100; DT="nvarchar2"},
  @{N="FIRST_NAME";           P=100; DT="nvarchar2"},
  @{N="MIDDLE_NAME";          P=100; DT="nvarchar2"},
  @{N="PREFERRED_NAME";       P=200; DT="nvarchar2"},
  @{N="CEH_PRF_LAST_NAME";    P=100; DT="nvarchar2"},
  @{N="PREF_FIRST_NAME";      P=100; DT="nvarchar2"},
  @{N="EMAIL_ADDR";           P=200; DT="nvarchar2"},
  @{N="NAME_SUFFIX";          P=20;  DT="nvarchar2"},
  @{N="HIRE_DT";              P=50;  DT="nvarchar2"},
  @{N="REHIRE_DT";            P=50;  DT="nvarchar2"},
  @{N="SERVICE_DT";           P=50;  DT="nvarchar2"},
  @{N="CMPNY_SENIORITY_DT";   P=50;  DT="nvarchar2"},
  @{N="TERMINATION_DT";       P=50;  DT="nvarchar2"},
  @{N="LAST_DATE_WORKED";     P=50;  DT="nvarchar2"},
  @{N="SUPERVISOR_ID";        P=50;  DT="nvarchar2"},
  @{N="JOBCODE";              P=50;  DT="nvarchar2"},
  @{N="DESCR";                P=500; DT="nvarchar2"},
  @{N="EEO1CODE";             P=10;  DT="nvarchar2"},
  @{N="REG_TEMP";             P=10;  DT="nvarchar2"},
  @{N="FULL_PART_TIME";       P=10;  DT="nvarchar2"},
  @{N="COMPANY";              P=50;  DT="nvarchar2"},
  @{N="DEPTID";               P=50;  DT="nvarchar2"},
  @{N="DESCR_DEPT";           P=500; DT="nvarchar2"},
  @{N="LOCATION";             P=50;  DT="nvarchar2"},
  @{N="DESCR_LOCATION";       P=500; DT="nvarchar2"},
  @{N="ADDRESS1";             P=200; DT="nvarchar2"},
  @{N="ADDRESS2";             P=200; DT="nvarchar2"},
  @{N="ADDRESS3";             P=200; DT="nvarchar2"},
  @{N="CITY";                 P=100; DT="nvarchar2"},
  @{N="STATE";                P=50;  DT="nvarchar2"},
  @{N="COUNTY";               P=100; DT="nvarchar2"},
  @{N="POSTAL";               P=50;  DT="nvarchar2"},
  @{N="COUNTRY";              P=50;  DT="nvarchar2"},
  @{N="MANAGER_LEVEL";        P=10;  DT="nvarchar2"},
  @{N="MANAGER_LEVEL_DESC";   P=100; DT="nvarchar2"},
  @{N="CEH_SUBDIVISION";      P=100; DT="nvarchar2"},
  @{N="CEH_SUBDIVISN_DESC";   P=200; DT="nvarchar2"},
  @{N="BUILDING";             P=50;  DT="nvarchar2"},
  @{N="FF_DESCR1";            P=500; DT="nvarchar2"},
  @{N="COUNTRY_CODE";         P=10;  DT="nvarchar2"},
  @{N="LANG_CD";              P=10;  DT="nvarchar2"},
  @{N="PER_ORG";              P=10;  DT="nvarchar2"},
  @{N="ELIG_CONFIG1";         P=10;  DT="nvarchar2"},
  @{N="ELIG_CONFIG6";         P=10;  DT="nvarchar2"},
  @{N="CEH_BUS_ENTITY";       P=50;  DT="nvarchar2"},
  @{N="BUSINESS_UNIT";        P=10;  DT="nvarchar2"},
  @{N="FF_DESCR2";            P=500; DT="nvarchar2"},
  @{N="JOB_INDICATOR";        P=10;  DT="nvarchar2"},
  @{N="UNION_CD";             P=50;  DT="nvarchar2"},
  @{N="CEH_HR_COREPILLAR";    P=100; DT="nvarchar2"},
  @{N="CEH_HR_CAIDIVISION";   P=100; DT="nvarchar2"},
  @{N="CEH_HR_CAIBRAND";      P=100; DT="nvarchar2"},
  @{N="CEH_HR_CAIFUNCTION";   P=100; DT="nvarchar2"},
  @{N="CEH_HR_CAIREPGROUP";   P=100; DT="nvarchar2"},
  @{N="SRC_LASTUPDDTTM";      P=50;  DT="nvarchar2"},
  @{N="TYPE_CHECKING";        P=10;  DT="nvarchar2"},
  @{N="JOB_ENTRY_DATE";       P=50;  DT="nvarchar2"},
  @{N="LOGIN";                P=50;  DT="nvarchar2"},
  @{N="START_DATE";           P=50;  DT="nvarchar2"},
  @{N="END_DATE";             P=50;  DT="nvarchar2"},
  @{N="SRC_KEY";              P=50;  DT="nvarchar2"},
  @{N="IAM_WORKERSTATUS";     P=100; DT="nvarchar2"},
  @{N="IAM_EMPL_STATUS";      P=50;  DT="nvarchar2"},
  @{N="IAM_EMPL_TYPE";        P=50;  DT="nvarchar2"},
  @{N="COMPENSATION_TYPE_CD"; P=10;  DT="nvarchar2"},
  @{N="EMPL_STATUS";          P=10;  DT="nvarchar2"},
  @{N="HR_STATUS";            P=10;  DT="nvarchar2"},
  @{N="BATCH_KEY";            P=19;  DT="nvarchar2"},
  @{N="FILE_NAME";            P=50;  DT="nvarchar2"},
  @{N="CREATED_TIMESTAMP";    P=50;  DT="nvarchar2"},
  @{N="CREATED_BY";           P=100; DT="nvarchar2"},
  @{N="LAST_UPDATE_TIMESTAMP";P=50;  DT="nvarchar2"},
  @{N="LAST_UPDATE_BY";       P=100; DT="nvarchar2"}
)

# ---------------------------------------------------------------------------
# Helper: add TABLEATTRIBUTE element
# ---------------------------------------------------------------------------
function Add-TableAttribute {
    param($parent, $doc, [string]$name, [string]$value)
    $el = $doc.CreateElement("TABLEATTRIBUTE")
    $el.SetAttribute("NAME", $name)
    $el.SetAttribute("VALUE", $value)
    $parent.AppendChild($el) | Out-Null
}

# ---------------------------------------------------------------------------
# Helper: add CONNECTOR element
# ---------------------------------------------------------------------------
function Add-Connector {
    param($parent, $doc,
          [string]$fromFld, [string]$fromInst, [string]$fromInstType,
          [string]$toFld,   [string]$toInst,   [string]$toInstType)
    $el = $doc.CreateElement("CONNECTOR")
    $el.SetAttribute("FROMFIELD",        $fromFld)
    $el.SetAttribute("FROMINSTANCE",     $fromInst)
    $el.SetAttribute("FROMINSTANCETYPE", $fromInstType)
    $el.SetAttribute("TOFIELD",          $toFld)
    $el.SetAttribute("TOINSTANCE",       $toInst)
    $el.SetAttribute("TOINSTANCETYPE",   $toInstType)
    $parent.AppendChild($el) | Out-Null
}

# ---------------------------------------------------------------------------
# Helper: add TRANSFORMFIELD (string) to a transformation
# ---------------------------------------------------------------------------
function Add-StringTransformField {
    param($parent, $doc, [string]$name, [int]$precision,
          [string]$portType, [string]$group = "",
          [string]$expression = "", [string]$defaultValue = "")
    $el = $doc.CreateElement("TRANSFORMFIELD")
    $el.SetAttribute("DATATYPE",       "string")
    $el.SetAttribute("DEFAULTVALUE",   $defaultValue)
    $el.SetAttribute("DESCRIPTION",    "")
    if ($expression -ne "") { $el.SetAttribute("EXPRESSION", $expression) }
    if ($expression -ne "") { $el.SetAttribute("EXPRESSIONTYPE", "GENERAL") }
    if ($group -ne "")      { $el.SetAttribute("GROUP", $group) }
    $el.SetAttribute("NAME",           $name)
    $el.SetAttribute("PICTURETEXT",    "")
    $el.SetAttribute("PORTTYPE",       $portType)
    $el.SetAttribute("PRECISION",      [string]$precision)
    $el.SetAttribute("SCALE",          "0")
    $parent.AppendChild($el) | Out-Null
}

# ===========================================================================
# BUILD XML
# ===========================================================================
Write-Host "Building XML mapping..." -ForegroundColor Cyan

$doc = New-Object System.Xml.XmlDocument
$doc.XmlResolver = $null

# XML declaration
$xmlDecl = $doc.CreateXmlDeclaration("1.0", "UTF-8", $null)
$doc.AppendChild($xmlDecl) | Out-Null

# POWERMART root
$pmEl = $doc.CreateElement("POWERMART")
$pmEl.SetAttribute("CREATION_DATE",       (Get-Date -Format "MM/dd/yyyy HH:mm:ss"))
$pmEl.SetAttribute("REPOSITORY_VERSION",  "189.98")
$doc.AppendChild($pmEl) | Out-Null

# REPOSITORY
$repoEl = $doc.CreateElement("REPOSITORY")
$repoEl.SetAttribute("NAME",         "RepSvcDev")
$repoEl.SetAttribute("VERSION",      "189")
$repoEl.SetAttribute("CODEPAGE",     "UTF-8")
$repoEl.SetAttribute("DATABASETYPE", "Oracle")
$pmEl.AppendChild($repoEl) | Out-Null

# FOLDER
$folderEl = $doc.CreateElement("FOLDER")
$folderEl.SetAttribute("NAME",        "ODIN")
$folderEl.SetAttribute("GROUP",       "")
$folderEl.SetAttribute("OWNER",       "Administrator")
$folderEl.SetAttribute("SHARED",      "NOTSHARED")
$folderEl.SetAttribute("DESCRIPTION", "")
$folderEl.SetAttribute("PERMISSIONS", "rwx---r--")
$folderEl.SetAttribute("UUID",        "")
$repoEl.AppendChild($folderEl) | Out-Null

# ---------------------------------------------------------------------------
# SOURCE 1 — FlatFile: ff_PSDimensionalData_claude
# ---------------------------------------------------------------------------
$srcFF = $doc.CreateElement("SOURCE")
$srcFF.SetAttribute("BUSINESSNAME",  "")
$srcFF.SetAttribute("DATABASETYPE",  "FLAT FILE")
$srcFF.SetAttribute("DBDNAME",       "PSDimensionalData20260601")
$srcFF.SetAttribute("DESCRIPTION",   "")
$srcFF.SetAttribute("NAME",          "ff_PSDimensionalData_claude")
$srcFF.SetAttribute("OBJECTVERSION", "1")
$srcFF.SetAttribute("OWNERNAME",     "")
$srcFF.SetAttribute("VERSIONNUMBER", "1")
$folderEl.AppendChild($srcFF) | Out-Null

# FLATFILE child
$ffEl = $doc.CreateElement("FLATFILE")
$ffEl.SetAttribute("CODEPAGE",               "MS1252")
$ffEl.SetAttribute("CONSECDELIMITERSASONE",  "NO")
$ffEl.SetAttribute("DELIMITED",              "YES")
$ffEl.SetAttribute("DELIMITERS",             ",")
$ffEl.SetAttribute("ESCAPE_CHARACTER",       "")
$ffEl.SetAttribute("KEEPESCAPECHAR",         "NO")
$ffEl.SetAttribute("LINESEQUENTIAL",         "NO")
$ffEl.SetAttribute("MULTIDELIMITERSASAND",   "NO")
$ffEl.SetAttribute("NULLCHARTYPE",           "ASCII")
$ffEl.SetAttribute("NULL_CHARACTER",         "*")
$ffEl.SetAttribute("PADBYTES",              "1")
$ffEl.SetAttribute("QUOTE_CHARACTER",        "DOUBLE")
$ffEl.SetAttribute("REPEATABLE",             "NO")
$ffEl.SetAttribute("ROWDELIMITER",           "0")
$ffEl.SetAttribute("SKIPROWS",               "1")
$ffEl.SetAttribute("STRIPTRAILINGBLANKS",    "YES")
$srcFF.AppendChild($ffEl) | Out-Null

# SOURCEFIELDs (all 69 string columns)
$fNum = 1
foreach ($c in $cols) {
    $sfEl = $doc.CreateElement("SOURCEFIELD")
    $sfEl.SetAttribute("BUSINESSNAME",    "")
    $sfEl.SetAttribute("DATATYPE",        "string")
    $sfEl.SetAttribute("DESCRIPTION",     "")
    $sfEl.SetAttribute("FIELDNUMBER",     [string]$fNum)
    $sfEl.SetAttribute("FIELDPROPERTY",   "0")
    $sfEl.SetAttribute("FIELDTYPE",       "ELEMITEM")
    $sfEl.SetAttribute("HIDDEN",          "NO")
    $sfEl.SetAttribute("KEYTYPE",         "NOT A KEY")
    $sfEl.SetAttribute("LENGTH",          "0")
    $sfEl.SetAttribute("LEVEL",           "0")
    $sfEl.SetAttribute("NAME",            $c.N)
    $sfEl.SetAttribute("NULLABLE",        "NULL")
    $sfEl.SetAttribute("OCCURS",          "0")
    $sfEl.SetAttribute("OFFSET",          "0")
    $sfEl.SetAttribute("PHYSICALLENGTH",  [string]$c.P)
    $sfEl.SetAttribute("PHYSICALOFFSET",  "0")
    $sfEl.SetAttribute("PICTURETEXT",     "")
    $sfEl.SetAttribute("PRECISION",       [string]$c.P)
    $sfEl.SetAttribute("SCALE",           "0")
    $sfEl.SetAttribute("USAGE_FLAGS",     "")
    $srcFF.AppendChild($sfEl) | Out-Null
    $fNum++
}

# ---------------------------------------------------------------------------
# SOURCE 2 — Oracle placeholder: ODIN_ORACLE_FIELD_PLACEHOLDER
# ---------------------------------------------------------------------------
$srcOracle = $doc.CreateElement("SOURCE")
$srcOracle.SetAttribute("BUSINESSNAME",  "")
$srcOracle.SetAttribute("DATABASETYPE",  "Oracle")
$srcOracle.SetAttribute("DBDNAME",       "Oracle")
$srcOracle.SetAttribute("DESCRIPTION",   "")
$srcOracle.SetAttribute("NAME",          "ODIN_ORACLE_FIELD_PLACEHOLDER")
$srcOracle.SetAttribute("OBJECTVERSION", "1")
$srcOracle.SetAttribute("OWNERNAME",     "")
$srcOracle.SetAttribute("VERSIONNUMBER", "3")
$folderEl.AppendChild($srcOracle) | Out-Null

$sf_vc = $doc.CreateElement("SOURCEFIELD")
$sf_vc.SetAttribute("BUSINESSNAME",""); $sf_vc.SetAttribute("DATATYPE","varchar2")
$sf_vc.SetAttribute("DESCRIPTION",""); $sf_vc.SetAttribute("FIELDNUMBER","1")
$sf_vc.SetAttribute("FIELDPROPERTY","0"); $sf_vc.SetAttribute("FIELDTYPE","ELEMITEM")
$sf_vc.SetAttribute("HIDDEN","NO"); $sf_vc.SetAttribute("KEYTYPE","NOT A KEY")
$sf_vc.SetAttribute("LENGTH","0"); $sf_vc.SetAttribute("LEVEL","0")
$sf_vc.SetAttribute("NAME","VARCHAR2_TYPE"); $sf_vc.SetAttribute("NULLABLE","NULL")
$sf_vc.SetAttribute("OCCURS","0"); $sf_vc.SetAttribute("OFFSET","0")
$sf_vc.SetAttribute("PHYSICALLENGTH","100"); $sf_vc.SetAttribute("PHYSICALOFFSET","0")
$sf_vc.SetAttribute("PICTURETEXT",""); $sf_vc.SetAttribute("PRECISION","100")
$sf_vc.SetAttribute("SCALE","0"); $sf_vc.SetAttribute("USAGE_FLAGS","")
$srcOracle.AppendChild($sf_vc) | Out-Null

$sf_dt = $doc.CreateElement("SOURCEFIELD")
$sf_dt.SetAttribute("BUSINESSNAME",""); $sf_dt.SetAttribute("DATATYPE","date")
$sf_dt.SetAttribute("DESCRIPTION",""); $sf_dt.SetAttribute("FIELDNUMBER","2")
$sf_dt.SetAttribute("FIELDPROPERTY","0"); $sf_dt.SetAttribute("FIELDTYPE","ELEMITEM")
$sf_dt.SetAttribute("HIDDEN","NO"); $sf_dt.SetAttribute("KEYTYPE","NOT A KEY")
$sf_dt.SetAttribute("LENGTH","0"); $sf_dt.SetAttribute("LEVEL","0")
$sf_dt.SetAttribute("NAME","DATE_TYPE"); $sf_dt.SetAttribute("NULLABLE","NULL")
$sf_dt.SetAttribute("OCCURS","0"); $sf_dt.SetAttribute("OFFSET","0")
$sf_dt.SetAttribute("PHYSICALLENGTH","19"); $sf_dt.SetAttribute("PHYSICALOFFSET","0")
$sf_dt.SetAttribute("PICTURETEXT",""); $sf_dt.SetAttribute("PRECISION","19")
$sf_dt.SetAttribute("SCALE","0"); $sf_dt.SetAttribute("USAGE_FLAGS","")
$srcOracle.AppendChild($sf_dt) | Out-Null

# ---------------------------------------------------------------------------
# TARGET 1 — Flat File: ff_DUP_EMPLID_RECS
# ---------------------------------------------------------------------------
$tgtFF = $doc.CreateElement("TARGET")
$tgtFF.SetAttribute("BUSINESSNAME",  "")
$tgtFF.SetAttribute("CONSTRAINT",    "")
$tgtFF.SetAttribute("DATABASETYPE",  "Flat File")
$tgtFF.SetAttribute("DESCRIPTION",   "")
$tgtFF.SetAttribute("NAME",          "ff_DUP_EMPLID_RECS")
$tgtFF.SetAttribute("OBJECTVERSION", "1")
$tgtFF.SetAttribute("TABLEOPTIONS",  "")
$tgtFF.SetAttribute("VERSIONNUMBER", "3")
$folderEl.AppendChild($tgtFF) | Out-Null

$ffTgt = $doc.CreateElement("FLATFILE")
$ffTgt.SetAttribute("CODEPAGE","MS1252"); $ffTgt.SetAttribute("CONSECDELIMITERSASONE","NO")
$ffTgt.SetAttribute("DELIMITED","YES"); $ffTgt.SetAttribute("DELIMITERS","|")
$ffTgt.SetAttribute("ESCAPE_CHARACTER",""); $ffTgt.SetAttribute("KEEPESCAPECHAR","NO")
$ffTgt.SetAttribute("LINESEQUENTIAL","NO"); $ffTgt.SetAttribute("MULTIDELIMITERSASAND","NO")
$ffTgt.SetAttribute("NULLCHARTYPE","ASCII"); $ffTgt.SetAttribute("NULL_CHARACTER","*")
$ffTgt.SetAttribute("PADBYTES","1"); $ffTgt.SetAttribute("QUOTE_CHARACTER","NONE")
$ffTgt.SetAttribute("REPEATABLE","NO"); $ffTgt.SetAttribute("ROWDELIMITER","0")
$ffTgt.SetAttribute("SKIPROWS","0"); $ffTgt.SetAttribute("STRIPTRAILINGBLANKS","NO")
$tgtFF.AppendChild($ffTgt) | Out-Null

$tf_dup1 = $doc.CreateElement("TARGETFIELD")
$tf_dup1.SetAttribute("BUSINESSNAME",""); $tf_dup1.SetAttribute("DATATYPE","nstring")
$tf_dup1.SetAttribute("DESCRIPTION",""); $tf_dup1.SetAttribute("FIELDNUMBER","1")
$tf_dup1.SetAttribute("KEYTYPE","NOT A KEY"); $tf_dup1.SetAttribute("NAME","EMPLID")
$tf_dup1.SetAttribute("NULLABLE","NULL"); $tf_dup1.SetAttribute("PICTURETEXT","")
$tf_dup1.SetAttribute("PRECISION","50"); $tf_dup1.SetAttribute("SCALE","0")
$tgtFF.AppendChild($tf_dup1) | Out-Null

$tf_dup2 = $doc.CreateElement("TARGETFIELD")
$tf_dup2.SetAttribute("BUSINESSNAME",""); $tf_dup2.SetAttribute("DATATYPE","nstring")
$tf_dup2.SetAttribute("DESCRIPTION",""); $tf_dup2.SetAttribute("FIELDNUMBER","2")
$tf_dup2.SetAttribute("KEYTYPE","NOT A KEY"); $tf_dup2.SetAttribute("NAME","NAME")
$tf_dup2.SetAttribute("NULLABLE","NULL"); $tf_dup2.SetAttribute("PICTURETEXT","")
$tf_dup2.SetAttribute("PRECISION","500"); $tf_dup2.SetAttribute("SCALE","0")
$tgtFF.AppendChild($tf_dup2) | Out-Null

$tf_dup3 = $doc.CreateElement("TARGETFIELD")
$tf_dup3.SetAttribute("BUSINESSNAME",""); $tf_dup3.SetAttribute("DATATYPE","number")
$tf_dup3.SetAttribute("DESCRIPTION",""); $tf_dup3.SetAttribute("FIELDNUMBER","3")
$tf_dup3.SetAttribute("KEYTYPE","NOT A KEY"); $tf_dup3.SetAttribute("NAME","REC_COUNTS")
$tf_dup3.SetAttribute("NULLABLE","NULL"); $tf_dup3.SetAttribute("PICTURETEXT","")
$tf_dup3.SetAttribute("PRECISION","10"); $tf_dup3.SetAttribute("SCALE","0")
$tgtFF.AppendChild($tf_dup3) | Out-Null

Add-TableAttribute $tgtFF $doc "Datetime Format"  "A  19 mm/dd/yyyy hh24:mi:ss"
Add-TableAttribute $tgtFF $doc "Thousand Separator" "None"
Add-TableAttribute $tgtFF $doc "Decimal Separator"  "."
Add-TableAttribute $tgtFF $doc "Line Endings"       "System default"

# ---------------------------------------------------------------------------
# TARGET 2 — Oracle: ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE
# ---------------------------------------------------------------------------
$tgtOracle = $doc.CreateElement("TARGET")
$tgtOracle.SetAttribute("BUSINESSNAME",  "")
$tgtOracle.SetAttribute("CONSTRAINT",    "")
$tgtOracle.SetAttribute("DATABASETYPE",  "Oracle")
$tgtOracle.SetAttribute("DESCRIPTION",   "")
$tgtOracle.SetAttribute("NAME",          "ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE")
$tgtOracle.SetAttribute("OBJECTVERSION", "1")
$tgtOracle.SetAttribute("TABLEOPTIONS",  "")
$tgtOracle.SetAttribute("VERSIONNUMBER", "1")
$folderEl.AppendChild($tgtOracle) | Out-Null

$tfNum = 1
foreach ($tf in $targetFields) {
    $tfEl = $doc.CreateElement("TARGETFIELD")
    $tfEl.SetAttribute("BUSINESSNAME",  "")
    $tfEl.SetAttribute("DATATYPE",      $tf.DT)
    $tfEl.SetAttribute("DESCRIPTION",   "")
    $tfEl.SetAttribute("FIELDNUMBER",   [string]$tfNum)
    $tfEl.SetAttribute("KEYTYPE",       "NOT A KEY")
    $tfEl.SetAttribute("NAME",          $tf.N)
    $tfEl.SetAttribute("NULLABLE",      "NULL")
    $tfEl.SetAttribute("PICTURETEXT",   "")
    $tfEl.SetAttribute("PRECISION",     [string]$tf.P)
    $tfEl.SetAttribute("SCALE",         "0")
    $tgtOracle.AppendChild($tfEl) | Out-Null
    $tfNum++
}

# ---------------------------------------------------------------------------
# REUSABLE TRANSFORMATION: ODIN_INFA_SESSION_BEGIN (Stored Procedure)
# ---------------------------------------------------------------------------
$sessBeginEl = $doc.CreateElement("TRANSFORMATION")
$sessBeginEl.SetAttribute("DESCRIPTION",   "")
$sessBeginEl.SetAttribute("NAME",          "ODIN_INFA_SESSION_BEGIN")
$sessBeginEl.SetAttribute("OBJECTVERSION", "1")
$sessBeginEl.SetAttribute("REUSABLE",      "YES")
$sessBeginEl.SetAttribute("TYPE",          "Stored Procedure")
$sessBeginEl.SetAttribute("VERSIONNUMBER", "5")
$folderEl.AppendChild($sessBeginEl) | Out-Null

$tfBeg = $doc.CreateElement("TRANSFORMFIELD")
$tfBeg.SetAttribute("DATATYPE","double"); $tfBeg.SetAttribute("DEFAULTVALUE","")
$tfBeg.SetAttribute("DESCRIPTION",""); $tfBeg.SetAttribute("NAME","SESS_BATCH_KEY")
$tfBeg.SetAttribute("PICTURETEXT",""); $tfBeg.SetAttribute("PORTTYPE","INPUT")
$tfBeg.SetAttribute("PRECISION","15"); $tfBeg.SetAttribute("SCALE","0")
$sessBeginEl.AppendChild($tfBeg) | Out-Null

Add-TableAttribute $sessBeginEl $doc "Stored Procedure Name"    "ODIN_INFA_SESSION_BEGIN"
Add-TableAttribute $sessBeginEl $doc "Connection Information"   'Variable:$DBConnection_ODINAPP_SRC'
Add-TableAttribute $sessBeginEl $doc "Call Text"                'ODIN_INFA_SESSION_BEGIN($$SESSION_BATCH_KEY)'
Add-TableAttribute $sessBeginEl $doc "Stored Procedure Type"    "Source Pre Load"
Add-TableAttribute $sessBeginEl $doc "Execution Order"          "1"
Add-TableAttribute $sessBeginEl $doc "Tracing Level"            "Normal"
Add-TableAttribute $sessBeginEl $doc "Subsecond Precision"      "6"
Add-TableAttribute $sessBeginEl $doc "Output is Repeatable"     "Based On Input Order"
Add-TableAttribute $sessBeginEl $doc "Output is Deterministic"  "NO"

# ---------------------------------------------------------------------------
# REUSABLE TRANSFORMATION: ODIN_INFA_SESSION_END (Stored Procedure)
# ---------------------------------------------------------------------------
$sessEndEl = $doc.CreateElement("TRANSFORMATION")
$sessEndEl.SetAttribute("DESCRIPTION",   "")
$sessEndEl.SetAttribute("NAME",          "ODIN_INFA_SESSION_END")
$sessEndEl.SetAttribute("OBJECTVERSION", "1")
$sessEndEl.SetAttribute("REUSABLE",      "YES")
$sessEndEl.SetAttribute("TYPE",          "Stored Procedure")
$sessEndEl.SetAttribute("VERSIONNUMBER", "5")
$folderEl.AppendChild($sessEndEl) | Out-Null

$tfEnd2 = $doc.CreateElement("TRANSFORMFIELD")
$tfEnd2.SetAttribute("DATATYPE","double"); $tfEnd2.SetAttribute("DEFAULTVALUE","")
$tfEnd2.SetAttribute("DESCRIPTION",""); $tfEnd2.SetAttribute("NAME","SESS_BATCH_KEY")
$tfEnd2.SetAttribute("PICTURETEXT",""); $tfEnd2.SetAttribute("PORTTYPE","INPUT")
$tfEnd2.SetAttribute("PRECISION","15"); $tfEnd2.SetAttribute("SCALE","0")
$sessEndEl.AppendChild($tfEnd2) | Out-Null

Add-TableAttribute $sessEndEl $doc "Stored Procedure Name"    "ODIN_INFA_SESSION_END"
Add-TableAttribute $sessEndEl $doc "Connection Information"   'Variable:$DBConnection_ODINAPP_SRC'
Add-TableAttribute $sessEndEl $doc "Call Text"                'ODIN_INFA_SESSION_END($$SESSION_BATCH_KEY)'
Add-TableAttribute $sessEndEl $doc "Stored Procedure Type"    "Target Post Load"
Add-TableAttribute $sessEndEl $doc "Execution Order"          "1"
Add-TableAttribute $sessEndEl $doc "Tracing Level"            "Normal"
Add-TableAttribute $sessEndEl $doc "Subsecond Precision"      "6"
Add-TableAttribute $sessEndEl $doc "Output is Repeatable"     "Based On Input Order"
Add-TableAttribute $sessEndEl $doc "Output is Deterministic"  "NO"

# ---------------------------------------------------------------------------
# REUSABLE TRANSFORMATION: lkp_ODIN_XREF_COMPENSATION_TYPE_CD (Lookup Procedure)
# ---------------------------------------------------------------------------
$lkpEl = $doc.CreateElement("TRANSFORMATION")
$lkpEl.SetAttribute("DESCRIPTION",   "")
$lkpEl.SetAttribute("NAME",          "lkp_ODIN_XREF_COMPENSATION_TYPE_CD")
$lkpEl.SetAttribute("OBJECTVERSION", "1")
$lkpEl.SetAttribute("REUSABLE",      "YES")
$lkpEl.SetAttribute("TYPE",          "Lookup Procedure")
$lkpEl.SetAttribute("VERSIONNUMBER", "1")
$folderEl.AppendChild($lkpEl) | Out-Null

# Lookup fields (from original mapping)
$lkpFields = @(
  @{N="SOURCE";               DT="nstring";   P=50;  Scale=0; PT="LOOKUP"},
  @{N="SOURCE_COLUMN";        DT="nstring";   P=50;  Scale=0; PT="LOOKUP"},
  @{N="SOURCE_VALUE";         DT="nstring";   P=100; Scale=0; PT="LOOKUP"},
  @{N="ODIN_DIM";             DT="nstring";   P=50;  Scale=0; PT="LOOKUP"},
  @{N="ODIN_VALUE";           DT="nstring";   P=100; Scale=0; PT="LOOKUP/OUTPUT"},
  @{N="CREATED_TIMESTAMP";    DT="date/time"; P=29;  Scale=9; PT="LOOKUP"},
  @{N="LAST_UPDATE_TIMESTAMP";DT="date/time"; P=29;  Scale=9; PT="LOOKUP"},
  @{N="SOURCE_COLUMN2";       DT="nstring";   P=30;  Scale=0; PT="LOOKUP"},
  @{N="SOURCE_VALUE2";        DT="nstring";   P=100; Scale=0; PT="LOOKUP"},
  @{N="i_EMPL_TYPE";          DT="string";    P=50;  Scale=0; PT="INPUT"}
)
foreach ($lf in $lkpFields) {
    $lfEl = $doc.CreateElement("TRANSFORMFIELD")
    $lfEl.SetAttribute("DATATYPE",     $lf.DT)
    $lfEl.SetAttribute("DEFAULTVALUE", "")
    $lfEl.SetAttribute("DESCRIPTION",  "")
    $lfEl.SetAttribute("NAME",         $lf.N)
    $lfEl.SetAttribute("PICTURETEXT",  "")
    $lfEl.SetAttribute("PORTTYPE",     $lf.PT)
    $lfEl.SetAttribute("PRECISION",    [string]$lf.P)
    $lfEl.SetAttribute("SCALE",        [string]$lf.Scale)
    $lkpEl.AppendChild($lfEl) | Out-Null
}

Add-TableAttribute $lkpEl $doc "Lookup Sql Override"              ""
Add-TableAttribute $lkpEl $doc "Lookup table name"               "ODIN_XREF"
Add-TableAttribute $lkpEl $doc "Lookup Source Filter"            "SOURCE=`$`$SRC&#xD;&#xA;AND SOURCE_COLUMN=`$`$SRC_COLUMN"
Add-TableAttribute $lkpEl $doc "Lookup caching enabled"          "YES"
Add-TableAttribute $lkpEl $doc "Lookup policy on multiple match" "Use Any Value"
Add-TableAttribute $lkpEl $doc "Lookup condition"                "SOURCE_VALUE = i_EMPL_TYPE"
Add-TableAttribute $lkpEl $doc "Connection Information"          "`$Target"
Add-TableAttribute $lkpEl $doc "Source Type"                     "Database"
Add-TableAttribute $lkpEl $doc "Recache if Stale"                "NO"
Add-TableAttribute $lkpEl $doc "Tracing Level"                   "Normal"
Add-TableAttribute $lkpEl $doc "Lookup cache directory name"     "`$PMCacheDir"
Add-TableAttribute $lkpEl $doc "Lookup cache initialize"         "NO"
Add-TableAttribute $lkpEl $doc "Lookup cache persistent"         "NO"
Add-TableAttribute $lkpEl $doc "Lookup Data Cache Size"          "Auto"
Add-TableAttribute $lkpEl $doc "Lookup Index Cache Size"         "Auto"
Add-TableAttribute $lkpEl $doc "Dynamic Lookup Cache"            "NO"
Add-TableAttribute $lkpEl $doc "Synchronize Dynamic Cache"       "NO"
Add-TableAttribute $lkpEl $doc "Output Old Value On Update"      "NO"
Add-TableAttribute $lkpEl $doc "Update Dynamic Cache Condition"  "TRUE"
Add-TableAttribute $lkpEl $doc "Cache File Name Prefix"          ""
Add-TableAttribute $lkpEl $doc "Re-cache from lookup source"     "NO"
Add-TableAttribute $lkpEl $doc "Insert Else Update"              "NO"
Add-TableAttribute $lkpEl $doc "Update Else Insert"              "NO"
Add-TableAttribute $lkpEl $doc "Datetime Format"                 ""
Add-TableAttribute $lkpEl $doc "Thousand Separator"              "None"
Add-TableAttribute $lkpEl $doc "Decimal Separator"               "."
Add-TableAttribute $lkpEl $doc "Case Sensitive String Comparison" "NO"
Add-TableAttribute $lkpEl $doc "Null ordering"                   "Null Is Highest Value"
Add-TableAttribute $lkpEl $doc "Sorted Input"                    "NO"
Add-TableAttribute $lkpEl $doc "Lookup source is static"         "NO"
Add-TableAttribute $lkpEl $doc "Pre-build lookup cache"          "Auto"
Add-TableAttribute $lkpEl $doc "Subsecond Precision"             "6"

# ---------------------------------------------------------------------------
# MAPPING element
# ---------------------------------------------------------------------------
$mappingEl = $doc.CreateElement("MAPPING")
$mappingEl.SetAttribute("DESCRIPTION",   "")
$mappingEl.SetAttribute("ISVALID",       "YES")
$mappingEl.SetAttribute("NAME",          "m_PS_EMPLOYEE_DATA_RAW_claude_ff")
$mappingEl.SetAttribute("OBJECTVERSION", "1")
$mappingEl.SetAttribute("VERSIONNUMBER", "1")
$folderEl.AppendChild($mappingEl) | Out-Null

# ---------------------------------------------------------------------------
# NON-REUSABLE TRANSFORMATION 1: SQ_ff_PSDimensionalData_claude (Source Qualifier)
# ---------------------------------------------------------------------------
$sqEl = $doc.CreateElement("TRANSFORMATION")
$sqEl.SetAttribute("DESCRIPTION",   "")
$sqEl.SetAttribute("NAME",          "SQ_ff_PSDimensionalData_claude")
$sqEl.SetAttribute("OBJECTVERSION", "1")
$sqEl.SetAttribute("REUSABLE",      "NO")
$sqEl.SetAttribute("TYPE",          "Source Qualifier")
$sqEl.SetAttribute("VERSIONNUMBER", "1")
$mappingEl.AppendChild($sqEl) | Out-Null

foreach ($c in $cols) {
    Add-StringTransformField $sqEl $doc $c.N $c.P "INPUT/OUTPUT"
}
# Additional date-type field for ODIN_ORACLE_FIELD_PLACEHOLDER link
$tfHireDt = $doc.CreateElement("TRANSFORMFIELD")
$tfHireDt.SetAttribute("DATATYPE","date/time"); $tfHireDt.SetAttribute("DEFAULTVALUE","")
$tfHireDt.SetAttribute("DESCRIPTION",""); $tfHireDt.SetAttribute("NAME","HIRE_DT")
$tfHireDt.SetAttribute("PICTURETEXT",""); $tfHireDt.SetAttribute("PORTTYPE","INPUT/OUTPUT")
$tfHireDt.SetAttribute("PRECISION","29"); $tfHireDt.SetAttribute("SCALE","9")
# Note: HIRE_DT already added as string above; the Oracle placeholder connector
# uses DATE_TYPE -> HIRE_DT to satisfy type linkage. Do NOT duplicate HIRE_DT port.
# The existing string HIRE_DT port suffices for the mapping.

Add-TableAttribute $sqEl $doc "Sql Query"              ""
Add-TableAttribute $sqEl $doc "User Defined Join"      ""
Add-TableAttribute $sqEl $doc "Source Filter"          ""
Add-TableAttribute $sqEl $doc "Number Of Sorted Ports" "0"
Add-TableAttribute $sqEl $doc "Tracing Level"          "Normal"
Add-TableAttribute $sqEl $doc "Select Distinct"        "NO"
Add-TableAttribute $sqEl $doc "Is Partitionable"       "NO"
Add-TableAttribute $sqEl $doc "Pre SQL"                ""
Add-TableAttribute $sqEl $doc "Post SQL"               ""
Add-TableAttribute $sqEl $doc "Output is deterministic" "NO"
Add-TableAttribute $sqEl $doc "Output is repeatable"   "Never"

# ---------------------------------------------------------------------------
# NON-REUSABLE TRANSFORMATION 2: FLT_EMPL_TYPE (Filter)
# ---------------------------------------------------------------------------
$fltEl = $doc.CreateElement("TRANSFORMATION")
$fltEl.SetAttribute("DESCRIPTION",   "")
$fltEl.SetAttribute("NAME",          "FLT_EMPL_TYPE")
$fltEl.SetAttribute("OBJECTVERSION", "1")
$fltEl.SetAttribute("REUSABLE",      "NO")
$fltEl.SetAttribute("TYPE",          "Filter")
$fltEl.SetAttribute("VERSIONNUMBER", "1")
$mappingEl.AppendChild($fltEl) | Out-Null

foreach ($c in $cols) {
    Add-StringTransformField $fltEl $doc $c.N $c.P "INPUT/OUTPUT"
}

Add-TableAttribute $fltEl $doc "Filter Condition" "INSTR('PART-TIME EMPLOYEE|FULL-TIME EMPLOYEE', UPPER(LTRIM(RTRIM(IAM_EMPL_TYPE)))) > 0 AND SUBSTR(EMPLID, 1, 2) = '00' AND LENGTH(LTRIM(RTRIM(EMPLID))) = 8"
Add-TableAttribute $fltEl $doc "Tracing Level"    "Normal"

# ---------------------------------------------------------------------------
# NON-REUSABLE TRANSFORMATION 3: exp_ADD_REC_COUNT (Expression)
# ---------------------------------------------------------------------------
$expAddEl = $doc.CreateElement("TRANSFORMATION")
$expAddEl.SetAttribute("DESCRIPTION",   "")
$expAddEl.SetAttribute("NAME",          "exp_ADD_REC_COUNT")
$expAddEl.SetAttribute("OBJECTVERSION", "1")
$expAddEl.SetAttribute("REUSABLE",      "NO")
$expAddEl.SetAttribute("TYPE",          "Expression")
$expAddEl.SetAttribute("VERSIONNUMBER", "1")
$mappingEl.AppendChild($expAddEl) | Out-Null

foreach ($c in $cols) {
    Add-StringTransformField $expAddEl $doc $c.N $c.P "INPUT/OUTPUT" "" $c.N ""
}

# REC_COUNT OUTPUT port hardcoded to 1
$rcEl = $doc.CreateElement("TRANSFORMFIELD")
$rcEl.SetAttribute("DATATYPE",       "decimal")
$rcEl.SetAttribute("DEFAULTVALUE",   "")
$rcEl.SetAttribute("DESCRIPTION",    "")
$rcEl.SetAttribute("EXPRESSION",     "1")
$rcEl.SetAttribute("EXPRESSIONTYPE", "GENERAL")
$rcEl.SetAttribute("NAME",           "REC_COUNT")
$rcEl.SetAttribute("PICTURETEXT",    "")
$rcEl.SetAttribute("PORTTYPE",       "OUTPUT")
$rcEl.SetAttribute("PRECISION",      "19")
$rcEl.SetAttribute("SCALE",          "0")
$expAddEl.AppendChild($rcEl) | Out-Null

Add-TableAttribute $expAddEl $doc "Tracing Level" "Normal"

# ---------------------------------------------------------------------------
# NON-REUSABLE TRANSFORMATION 4: RTR_DUPS (Router)
# ---------------------------------------------------------------------------
$rtrEl = $doc.CreateElement("TRANSFORMATION")
$rtrEl.SetAttribute("DESCRIPTION",   "")
$rtrEl.SetAttribute("NAME",          "RTR_DUPS")
$rtrEl.SetAttribute("OBJECTVERSION", "1")
$rtrEl.SetAttribute("REUSABLE",      "NO")
$rtrEl.SetAttribute("TYPE",          "Router")
$rtrEl.SetAttribute("VERSIONNUMBER", "1")
$mappingEl.AppendChild($rtrEl) | Out-Null

# GROUP definitions
$grpInput = $doc.CreateElement("GROUP")
$grpInput.SetAttribute("DESCRIPTION",""); $grpInput.SetAttribute("NAME","INPUT")
$grpInput.SetAttribute("ORDER","1"); $grpInput.SetAttribute("TYPE","INPUT")
$rtrEl.AppendChild($grpInput) | Out-Null

$grpValid = $doc.CreateElement("GROUP")
$grpValid.SetAttribute("DESCRIPTION",""); $grpValid.SetAttribute("EXPRESSION","REC_COUNT = 1")
$grpValid.SetAttribute("NAME","VALID_RECORDS"); $grpValid.SetAttribute("ORDER","2")
$grpValid.SetAttribute("TYPE","OUTPUT")
$rtrEl.AppendChild($grpValid) | Out-Null

$grpDefault = $doc.CreateElement("GROUP")
$grpDefault.SetAttribute("DESCRIPTION","Path for the data when none of the group conditions are satisfied.")
$grpDefault.SetAttribute("NAME","DEFAULT1"); $grpDefault.SetAttribute("ORDER","4")
$grpDefault.SetAttribute("TYPE","OUTPUT/DEFAULT")
$rtrEl.AppendChild($grpDefault) | Out-Null

$grpDup = $doc.CreateElement("GROUP")
$grpDup.SetAttribute("DESCRIPTION",""); $grpDup.SetAttribute("EXPRESSION","REC_COUNT != 1")
$grpDup.SetAttribute("NAME","DUPLICATE_RECORDS"); $grpDup.SetAttribute("ORDER","3")
$grpDup.SetAttribute("TYPE","OUTPUT")
$rtrEl.AppendChild($grpDup) | Out-Null

# INPUT group fields (all 69 cols + REC_COUNT)
foreach ($c in $cols) {
    $tfR = $doc.CreateElement("TRANSFORMFIELD")
    $tfR.SetAttribute("DATATYPE","string"); $tfR.SetAttribute("DEFAULTVALUE","")
    $tfR.SetAttribute("DESCRIPTION",""); $tfR.SetAttribute("GROUP","INPUT")
    $tfR.SetAttribute("NAME",$c.N); $tfR.SetAttribute("PICTURETEXT","")
    $tfR.SetAttribute("PORTTYPE","INPUT"); $tfR.SetAttribute("PRECISION",[string]$c.P)
    $tfR.SetAttribute("SCALE","0")
    $rtrEl.AppendChild($tfR) | Out-Null
}
$tfRC_in = $doc.CreateElement("TRANSFORMFIELD")
$tfRC_in.SetAttribute("DATATYPE","decimal"); $tfRC_in.SetAttribute("DEFAULTVALUE","")
$tfRC_in.SetAttribute("DESCRIPTION",""); $tfRC_in.SetAttribute("GROUP","INPUT")
$tfRC_in.SetAttribute("NAME","REC_COUNT"); $tfRC_in.SetAttribute("PICTURETEXT","")
$tfRC_in.SetAttribute("PORTTYPE","INPUT"); $tfRC_in.SetAttribute("PRECISION","19")
$tfRC_in.SetAttribute("SCALE","0")
$rtrEl.AppendChild($tfRC_in) | Out-Null

# VALID_RECORDS output group (suffix "1")
foreach ($c in $cols) {
    $tfR = $doc.CreateElement("TRANSFORMFIELD")
    $tfR.SetAttribute("DATATYPE","string"); $tfR.SetAttribute("DEFAULTVALUE","")
    $tfR.SetAttribute("DESCRIPTION",""); $tfR.SetAttribute("GROUP","VALID_RECORDS")
    $tfR.SetAttribute("NAME",($c.N + "1")); $tfR.SetAttribute("PICTURETEXT","")
    $tfR.SetAttribute("PORTTYPE","OUTPUT"); $tfR.SetAttribute("PRECISION",[string]$c.P)
    $tfR.SetAttribute("REF_FIELD",$c.N); $tfR.SetAttribute("SCALE","0")
    $rtrEl.AppendChild($tfR) | Out-Null
}
$tfRC_v = $doc.CreateElement("TRANSFORMFIELD")
$tfRC_v.SetAttribute("DATATYPE","decimal"); $tfRC_v.SetAttribute("DEFAULTVALUE","")
$tfRC_v.SetAttribute("DESCRIPTION",""); $tfRC_v.SetAttribute("GROUP","VALID_RECORDS")
$tfRC_v.SetAttribute("NAME","REC_COUNT1"); $tfRC_v.SetAttribute("PICTURETEXT","")
$tfRC_v.SetAttribute("PORTTYPE","OUTPUT"); $tfRC_v.SetAttribute("PRECISION","19")
$tfRC_v.SetAttribute("REF_FIELD","REC_COUNT"); $tfRC_v.SetAttribute("SCALE","0")
$rtrEl.AppendChild($tfRC_v) | Out-Null

# DUPLICATE_RECORDS output group (suffix "3")
foreach ($c in $cols) {
    $tfR = $doc.CreateElement("TRANSFORMFIELD")
    $tfR.SetAttribute("DATATYPE","string"); $tfR.SetAttribute("DEFAULTVALUE","")
    $tfR.SetAttribute("DESCRIPTION",""); $tfR.SetAttribute("GROUP","DUPLICATE_RECORDS")
    $tfR.SetAttribute("NAME",($c.N + "3")); $tfR.SetAttribute("PICTURETEXT","")
    $tfR.SetAttribute("PORTTYPE","OUTPUT"); $tfR.SetAttribute("PRECISION",[string]$c.P)
    $tfR.SetAttribute("REF_FIELD",$c.N); $tfR.SetAttribute("SCALE","0")
    $rtrEl.AppendChild($tfR) | Out-Null
}
$tfRC_d = $doc.CreateElement("TRANSFORMFIELD")
$tfRC_d.SetAttribute("DATATYPE","decimal"); $tfRC_d.SetAttribute("DEFAULTVALUE","")
$tfRC_d.SetAttribute("DESCRIPTION",""); $tfRC_d.SetAttribute("GROUP","DUPLICATE_RECORDS")
$tfRC_d.SetAttribute("NAME","REC_COUNT3"); $tfRC_d.SetAttribute("PICTURETEXT","")
$tfRC_d.SetAttribute("PORTTYPE","OUTPUT"); $tfRC_d.SetAttribute("PRECISION","19")
$tfRC_d.SetAttribute("REF_FIELD","REC_COUNT"); $tfRC_d.SetAttribute("SCALE","0")
$rtrEl.AppendChild($tfRC_d) | Out-Null

# DEFAULT1 output group (suffix "2")
foreach ($c in $cols) {
    $tfR = $doc.CreateElement("TRANSFORMFIELD")
    $tfR.SetAttribute("DATATYPE","string"); $tfR.SetAttribute("DEFAULTVALUE","")
    $tfR.SetAttribute("DESCRIPTION",""); $tfR.SetAttribute("GROUP","DEFAULT1")
    $tfR.SetAttribute("NAME",($c.N + "2")); $tfR.SetAttribute("PICTURETEXT","")
    $tfR.SetAttribute("PORTTYPE","OUTPUT"); $tfR.SetAttribute("PRECISION",[string]$c.P)
    $tfR.SetAttribute("REF_FIELD",$c.N); $tfR.SetAttribute("SCALE","0")
    $rtrEl.AppendChild($tfR) | Out-Null
}
$tfRC_def = $doc.CreateElement("TRANSFORMFIELD")
$tfRC_def.SetAttribute("DATATYPE","decimal"); $tfRC_def.SetAttribute("DEFAULTVALUE","")
$tfRC_def.SetAttribute("DESCRIPTION",""); $tfRC_def.SetAttribute("GROUP","DEFAULT1")
$tfRC_def.SetAttribute("NAME","REC_COUNT2"); $tfRC_def.SetAttribute("PICTURETEXT","")
$tfRC_def.SetAttribute("PORTTYPE","OUTPUT"); $tfRC_def.SetAttribute("PRECISION","19")
$tfRC_def.SetAttribute("REF_FIELD","REC_COUNT"); $tfRC_def.SetAttribute("SCALE","0")
$rtrEl.AppendChild($tfRC_def) | Out-Null

Add-TableAttribute $rtrEl $doc "Tracing Level" "Normal"

# ---------------------------------------------------------------------------
# NON-REUSABLE TRANSFORMATION 5: exp_PASSTHROUGH (Expression)
# ---------------------------------------------------------------------------
$expEl = $doc.CreateElement("TRANSFORMATION")
$expEl.SetAttribute("DESCRIPTION",   "")
$expEl.SetAttribute("NAME",          "exp_PASSTHROUGH")
$expEl.SetAttribute("OBJECTVERSION", "1")
$expEl.SetAttribute("REUSABLE",      "NO")
$expEl.SetAttribute("TYPE",          "Expression")
$expEl.SetAttribute("VERSIONNUMBER", "1")
$mappingEl.AppendChild($expEl) | Out-Null

# Passthrough INPUT/OUTPUT ports
foreach ($ef in $expPassthroughFields) {
    Add-StringTransformField $expEl $doc $ef.N $ef.P "INPUT/OUTPUT" "" $ef.N ""
}

# Derived OUTPUT and LOCAL VARIABLE ports
foreach ($dp in $derivedPorts) {
    $dpEl = $doc.CreateElement("TRANSFORMFIELD")
    $dpEl.SetAttribute("DATATYPE",       $dp.DT)
    $dpEl.SetAttribute("DEFAULTVALUE",   $dp.DV)
    $dpEl.SetAttribute("DESCRIPTION",    "")
    $dpEl.SetAttribute("EXPRESSION",     $dp.Expr)
    $dpEl.SetAttribute("EXPRESSIONTYPE", "GENERAL")
    $dpEl.SetAttribute("NAME",           $dp.N)
    $dpEl.SetAttribute("PICTURETEXT",    "")
    $dpEl.SetAttribute("PORTTYPE",       $dp.PT)
    $dpEl.SetAttribute("PRECISION",      [string]$dp.P)
    $dpEl.SetAttribute("SCALE",          [string]$dp.Scale)
    $expEl.AppendChild($dpEl) | Out-Null
}

Add-TableAttribute $expEl $doc "Tracing Level" "Normal"

# ---------------------------------------------------------------------------
# NON-REUSABLE TRANSFORMATION 6: SRTTRANS (Sorter)
# ---------------------------------------------------------------------------
$srtEl = $doc.CreateElement("TRANSFORMATION")
$srtEl.SetAttribute("DESCRIPTION",   "")
$srtEl.SetAttribute("NAME",          "SRTTRANS")
$srtEl.SetAttribute("OBJECTVERSION", "1")
$srtEl.SetAttribute("REUSABLE",      "NO")
$srtEl.SetAttribute("TYPE",          "Sorter")
$srtEl.SetAttribute("VERSIONNUMBER", "1")
$mappingEl.AppendChild($srtEl) | Out-Null

# EMPLID sort field
$srtEMPLID = $doc.CreateElement("TRANSFORMFIELD")
$srtEMPLID.SetAttribute("DATATYPE","string"); $srtEMPLID.SetAttribute("DEFAULTVALUE","")
$srtEMPLID.SetAttribute("DESCRIPTION",""); $srtEMPLID.SetAttribute("ISSORTKEY","YES")
$srtEMPLID.SetAttribute("NAME","EMPLID"); $srtEMPLID.SetAttribute("PICTURETEXT","")
$srtEMPLID.SetAttribute("PORTTYPE","INPUT/OUTPUT"); $srtEMPLID.SetAttribute("PRECISION","50")
$srtEMPLID.SetAttribute("SCALE","0"); $srtEMPLID.SetAttribute("SORTDIRECTION","ASCENDING")
$srtEl.AppendChild($srtEMPLID) | Out-Null

# NAME sort field
$srtNAME = $doc.CreateElement("TRANSFORMFIELD")
$srtNAME.SetAttribute("DATATYPE","string"); $srtNAME.SetAttribute("DEFAULTVALUE","")
$srtNAME.SetAttribute("DESCRIPTION",""); $srtNAME.SetAttribute("ISSORTKEY","YES")
$srtNAME.SetAttribute("NAME","NAME"); $srtNAME.SetAttribute("PICTURETEXT","")
$srtNAME.SetAttribute("PORTTYPE","INPUT/OUTPUT"); $srtNAME.SetAttribute("PRECISION","500")
$srtNAME.SetAttribute("SCALE","0"); $srtNAME.SetAttribute("SORTDIRECTION","ASCENDING")
$srtEl.AppendChild($srtNAME) | Out-Null

# REC_COUNT sort field
$srtRC = $doc.CreateElement("TRANSFORMFIELD")
$srtRC.SetAttribute("DATATYPE","decimal"); $srtRC.SetAttribute("DEFAULTVALUE","")
$srtRC.SetAttribute("DESCRIPTION",""); $srtRC.SetAttribute("ISSORTKEY","YES")
$srtRC.SetAttribute("NAME","REC_COUNT"); $srtRC.SetAttribute("PICTURETEXT","")
$srtRC.SetAttribute("PORTTYPE","INPUT/OUTPUT"); $srtRC.SetAttribute("PRECISION","19")
$srtRC.SetAttribute("SCALE","0"); $srtRC.SetAttribute("SORTDIRECTION","ASCENDING")
$srtEl.AppendChild($srtRC) | Out-Null

Add-TableAttribute $srtEl $doc "Sorter Cache Size"    "Auto"
Add-TableAttribute $srtEl $doc "Case Sensitive"       "YES"
Add-TableAttribute $srtEl $doc "Work Directory"       "`$PMTempDir"
Add-TableAttribute $srtEl $doc "Distinct"             "YES"
Add-TableAttribute $srtEl $doc "Tracing Level"        "Normal"
Add-TableAttribute $srtEl $doc "Null Treated Low"     "NO"
Add-TableAttribute $srtEl $doc "Merge Only"           "NO"
Add-TableAttribute $srtEl $doc "Partitioning"         "Order records for individual partitions"
Add-TableAttribute $srtEl $doc "Transformation Scope" "All Input"

# ---------------------------------------------------------------------------
# INSTANCE elements
# ---------------------------------------------------------------------------
# ff_PSDimensionalData_claude SOURCE instance
$instFF = $doc.CreateElement("INSTANCE")
$instFF.SetAttribute("NAME",                "ff_PSDimensionalData_claude")
$instFF.SetAttribute("DBDNAME",             "PSDimensionalData20260601")
$instFF.SetAttribute("TRANSFORMATION_NAME", "ff_PSDimensionalData_claude")
$instFF.SetAttribute("TRANSFORMATION_TYPE", "Source Definition")
$instFF.SetAttribute("TYPE",               "SOURCE")
$instFF.SetAttribute("DESCRIPTION",        "")
$mappingEl.AppendChild($instFF) | Out-Null

# ODIN_ORACLE_FIELD_PLACEHOLDER SOURCE instance
$instOrac = $doc.CreateElement("INSTANCE")
$instOrac.SetAttribute("NAME",                "ODIN_ORACLE_FIELD_PLACEHOLDER")
$instOrac.SetAttribute("DBDNAME",             "Oracle")
$instOrac.SetAttribute("TRANSFORMATION_NAME", "ODIN_ORACLE_FIELD_PLACEHOLDER")
$instOrac.SetAttribute("TRANSFORMATION_TYPE", "Source Definition")
$instOrac.SetAttribute("TYPE",               "SOURCE")
$instOrac.SetAttribute("DESCRIPTION",        "")
$mappingEl.AppendChild($instOrac) | Out-Null

# SQ_ff_PSDimensionalData_claude TRANSFORMATION instance (with ASSOCIATED_SOURCE_INSTANCEs)
$instSQ = $doc.CreateElement("INSTANCE")
$instSQ.SetAttribute("NAME",                "SQ_ff_PSDimensionalData_claude")
$instSQ.SetAttribute("REUSABLE",            "NO")
$instSQ.SetAttribute("TRANSFORMATION_NAME", "SQ_ff_PSDimensionalData_claude")
$instSQ.SetAttribute("TRANSFORMATION_TYPE", "Source Qualifier")
$instSQ.SetAttribute("TYPE",               "TRANSFORMATION")
$instSQ.SetAttribute("DESCRIPTION",        "")
$asi1 = $doc.CreateElement("ASSOCIATED_SOURCE_INSTANCE"); $asi1.SetAttribute("NAME","ff_PSDimensionalData_claude"); $instSQ.AppendChild($asi1) | Out-Null
$mappingEl.AppendChild($instSQ) | Out-Null

# FLT_EMPL_TYPE
$instFlt = $doc.CreateElement("INSTANCE")
$instFlt.SetAttribute("NAME","FLT_EMPL_TYPE"); $instFlt.SetAttribute("REUSABLE","NO")
$instFlt.SetAttribute("TRANSFORMATION_NAME","FLT_EMPL_TYPE"); $instFlt.SetAttribute("TRANSFORMATION_TYPE","Filter")
$instFlt.SetAttribute("TYPE","TRANSFORMATION"); $instFlt.SetAttribute("DESCRIPTION","")
$mappingEl.AppendChild($instFlt) | Out-Null

# exp_ADD_REC_COUNT
$instAddRC = $doc.CreateElement("INSTANCE")
$instAddRC.SetAttribute("NAME","exp_ADD_REC_COUNT"); $instAddRC.SetAttribute("REUSABLE","NO")
$instAddRC.SetAttribute("TRANSFORMATION_NAME","exp_ADD_REC_COUNT"); $instAddRC.SetAttribute("TRANSFORMATION_TYPE","Expression")
$instAddRC.SetAttribute("TYPE","TRANSFORMATION"); $instAddRC.SetAttribute("DESCRIPTION","")
$mappingEl.AppendChild($instAddRC) | Out-Null

# RTR_DUPS
$instRtr = $doc.CreateElement("INSTANCE")
$instRtr.SetAttribute("NAME","RTR_DUPS"); $instRtr.SetAttribute("REUSABLE","NO")
$instRtr.SetAttribute("TRANSFORMATION_NAME","RTR_DUPS"); $instRtr.SetAttribute("TRANSFORMATION_TYPE","Router")
$instRtr.SetAttribute("TYPE","TRANSFORMATION"); $instRtr.SetAttribute("DESCRIPTION","")
$mappingEl.AppendChild($instRtr) | Out-Null

# exp_PASSTHROUGH
$instExp = $doc.CreateElement("INSTANCE")
$instExp.SetAttribute("NAME","exp_PASSTHROUGH"); $instExp.SetAttribute("REUSABLE","NO")
$instExp.SetAttribute("TRANSFORMATION_NAME","exp_PASSTHROUGH"); $instExp.SetAttribute("TRANSFORMATION_TYPE","Expression")
$instExp.SetAttribute("TYPE","TRANSFORMATION"); $instExp.SetAttribute("DESCRIPTION","")
$mappingEl.AppendChild($instExp) | Out-Null

# lkp_ODIN_XREF_COMPENSATION_TYPE_CD (REUSABLE=YES)
$instLkp = $doc.CreateElement("INSTANCE")
$instLkp.SetAttribute("NAME","lkp_ODIN_XREF_COMPENSATION_TYPE_CD"); $instLkp.SetAttribute("REUSABLE","YES")
$instLkp.SetAttribute("TRANSFORMATION_NAME","lkp_ODIN_XREF_COMPENSATION_TYPE_CD"); $instLkp.SetAttribute("TRANSFORMATION_TYPE","Lookup Procedure")
$instLkp.SetAttribute("TYPE","TRANSFORMATION"); $instLkp.SetAttribute("DESCRIPTION","")
$mappingEl.AppendChild($instLkp) | Out-Null

# SRTTRANS
$instSrt = $doc.CreateElement("INSTANCE")
$instSrt.SetAttribute("NAME","SRTTRANS"); $instSrt.SetAttribute("REUSABLE","NO")
$instSrt.SetAttribute("TRANSFORMATION_NAME","SRTTRANS"); $instSrt.SetAttribute("TRANSFORMATION_TYPE","Sorter")
$instSrt.SetAttribute("TYPE","TRANSFORMATION"); $instSrt.SetAttribute("DESCRIPTION","")
$mappingEl.AppendChild($instSrt) | Out-Null

# ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE TARGET instance
$instTgtOracle = $doc.CreateElement("INSTANCE")
$instTgtOracle.SetAttribute("NAME","ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE")
$instTgtOracle.SetAttribute("TRANSFORMATION_NAME","ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE")
$instTgtOracle.SetAttribute("TRANSFORMATION_TYPE","Target Definition")
$instTgtOracle.SetAttribute("TYPE","TARGET"); $instTgtOracle.SetAttribute("DESCRIPTION","")
$mappingEl.AppendChild($instTgtOracle) | Out-Null

# ff_DUP_EMPLID_RECS TARGET instance
$instTgtFF = $doc.CreateElement("INSTANCE")
$instTgtFF.SetAttribute("NAME","ff_DUP_EMPLID_RECS")
$instTgtFF.SetAttribute("TRANSFORMATION_NAME","ff_DUP_EMPLID_RECS")
$instTgtFF.SetAttribute("TRANSFORMATION_TYPE","Target Definition")
$instTgtFF.SetAttribute("TYPE","TARGET"); $instTgtFF.SetAttribute("DESCRIPTION","")
$mappingEl.AppendChild($instTgtFF) | Out-Null

# ODIN_INFA_SESSION_BEGIN (REUSABLE=YES)
$instSB = $doc.CreateElement("INSTANCE")
$instSB.SetAttribute("NAME","ODIN_INFA_SESSION_BEGIN"); $instSB.SetAttribute("REUSABLE","YES")
$instSB.SetAttribute("TRANSFORMATION_NAME","ODIN_INFA_SESSION_BEGIN"); $instSB.SetAttribute("TRANSFORMATION_TYPE","Stored Procedure")
$instSB.SetAttribute("TYPE","TRANSFORMATION"); $instSB.SetAttribute("DESCRIPTION","")
$mappingEl.AppendChild($instSB) | Out-Null

# ODIN_INFA_SESSION_END (REUSABLE=YES)
$instSE = $doc.CreateElement("INSTANCE")
$instSE.SetAttribute("NAME","ODIN_INFA_SESSION_END"); $instSE.SetAttribute("REUSABLE","YES")
$instSE.SetAttribute("TRANSFORMATION_NAME","ODIN_INFA_SESSION_END"); $instSE.SetAttribute("TRANSFORMATION_TYPE","Stored Procedure")
$instSE.SetAttribute("TYPE","TRANSFORMATION"); $instSE.SetAttribute("DESCRIPTION","")
$mappingEl.AppendChild($instSE) | Out-Null

# ---------------------------------------------------------------------------
# CONNECTOR elements
# ---------------------------------------------------------------------------

# HOP 1: ff_PSDimensionalData_claude -> SQ_ff_PSDimensionalData_claude
foreach ($c in $cols) {
    Add-Connector $mappingEl $doc `
        $c.N "ff_PSDimensionalData_claude" "Source Definition" `
        $c.N "SQ_ff_PSDimensionalData_claude" "Source Qualifier"
}
# No oracle placeholder -> SQ connectors needed: all fields including dates come from flat file

# HOP 2: SQ_ff_PSDimensionalData_claude -> FLT_EMPL_TYPE
foreach ($c in $cols) {
    Add-Connector $mappingEl $doc `
        $c.N "SQ_ff_PSDimensionalData_claude" "Source Qualifier" `
        $c.N "FLT_EMPL_TYPE" "Filter"
}

# HOP 3: FLT_EMPL_TYPE -> exp_ADD_REC_COUNT
foreach ($c in $cols) {
    Add-Connector $mappingEl $doc `
        $c.N "FLT_EMPL_TYPE" "Filter" `
        $c.N "exp_ADD_REC_COUNT" "Expression"
}

# HOP 4: exp_ADD_REC_COUNT -> RTR_DUPS
foreach ($c in $cols) {
    Add-Connector $mappingEl $doc `
        $c.N "exp_ADD_REC_COUNT" "Expression" `
        $c.N "RTR_DUPS" "Router"
}
Add-Connector $mappingEl $doc `
    "REC_COUNT" "exp_ADD_REC_COUNT" "Expression" `
    "REC_COUNT" "RTR_DUPS" "Router"

# HOP 5: RTR_DUPS VALID_RECORDS -> exp_PASSTHROUGH
# For each col: FROMFIELD = col.N + "1"  -> TOFIELD = col.N
# EXCEPTION: LOCATION_DESCR1 -> DESCR_LOCATION
foreach ($c in $cols) {
    $fromFld = $c.N + "1"
    $toFld   = $c.N
    if ($c.N -eq "LOCATION_DESCR") { $toFld = "DESCR_LOCATION" }
    Add-Connector $mappingEl $doc `
        $fromFld "RTR_DUPS" "Router" `
        $toFld   "exp_PASSTHROUGH" "Expression"
}
# REC_COUNT1 is NOT connected to exp_PASSTHROUGH (exp has no REC_COUNT input)

# HOP 6: RTR_DUPS DUPLICATE_RECORDS -> SRTTRANS (only 3 fields)
Add-Connector $mappingEl $doc "EMPLID3"    "RTR_DUPS" "Router" "EMPLID"     "SRTTRANS" "Sorter"
Add-Connector $mappingEl $doc "NAME3"      "RTR_DUPS" "Router" "NAME"       "SRTTRANS" "Sorter"
Add-Connector $mappingEl $doc "REC_COUNT3" "RTR_DUPS" "Router" "REC_COUNT"  "SRTTRANS" "Sorter"

# HOP 7: SRTTRANS -> ff_DUP_EMPLID_RECS
Add-Connector $mappingEl $doc "EMPLID"    "SRTTRANS" "Sorter" "EMPLID"     "ff_DUP_EMPLID_RECS" "Target Definition"
Add-Connector $mappingEl $doc "NAME"      "SRTTRANS" "Sorter" "NAME"       "ff_DUP_EMPLID_RECS" "Target Definition"
Add-Connector $mappingEl $doc "REC_COUNT" "SRTTRANS" "Sorter" "REC_COUNTS" "ff_DUP_EMPLID_RECS" "Target Definition"

# HOP 8: exp_PASSTHROUGH -> ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE
# Passthrough fields (exp field -> target field)
# Note: EMPL_STATUS passthrough INPUT/OUTPUT port is NOT connected (o_EMPL_STATUS derived port connects)
$exp2tgt = @(
  @{F="EMPLID";             T="EMPLID"},
  @{F="NAME";               T="NAME"},
  @{F="LAST_NAME";          T="LAST_NAME"},
  @{F="FIRST_NAME";         T="FIRST_NAME"},
  @{F="MIDDLE_NAME";        T="MIDDLE_NAME"},
  @{F="PREFERRED_NAME";     T="PREFERRED_NAME"},
  @{F="CEH_PRF_LAST_NAME";  T="CEH_PRF_LAST_NAME"},
  @{F="PREF_FIRST_NAME";    T="PREF_FIRST_NAME"},
  @{F="EMAIL_ADDR";         T="EMAIL_ADDR"},
  @{F="NAME_SUFFIX";        T="NAME_SUFFIX"},
  @{F="HIRE_DT";            T="HIRE_DT"},
  @{F="REHIRE_DT";          T="REHIRE_DT"},
  @{F="SERVICE_DT";         T="SERVICE_DT"},
  @{F="CMPNY_SENIORITY_DT"; T="CMPNY_SENIORITY_DT"},
  @{F="TERMINATION_DT";     T="TERMINATION_DT"},
  @{F="LAST_DATE_WORKED";   T="LAST_DATE_WORKED"},
  @{F="SUPERVISOR_ID";      T="SUPERVISOR_ID"},
  @{F="JOBCODE";            T="JOBCODE"},
  @{F="DESCR";              T="DESCR"},
  @{F="EEO1CODE";           T="EEO1CODE"},
  @{F="REG_TEMP";           T="REG_TEMP"},
  @{F="FULL_PART_TIME";     T="FULL_PART_TIME"},
  @{F="COMPANY";            T="COMPANY"},
  @{F="DEPTID";             T="DEPTID"},
  @{F="DESCR_DEPT";         T="DESCR_DEPT"},
  @{F="LOCATION";           T="LOCATION"},
  @{F="DESCR_LOCATION";     T="DESCR_LOCATION"},
  @{F="ADDRESS1";           T="ADDRESS1"},
  @{F="ADDRESS2";           T="ADDRESS2"},
  @{F="ADDRESS3";           T="ADDRESS3"},
  @{F="CITY";               T="CITY"},
  @{F="STATE";              T="STATE"},
  @{F="COUNTY";             T="COUNTY"},
  @{F="POSTAL";             T="POSTAL"},
  @{F="COUNTRY";            T="COUNTRY"},
  @{F="MANAGER_LEVEL";      T="MANAGER_LEVEL"},
  @{F="MANAGER_LEVEL_DESC"; T="MANAGER_LEVEL_DESC"},
  @{F="CEH_SUBDIVISION";    T="CEH_SUBDIVISION"},
  @{F="CEH_SUBDIVISN_DESC"; T="CEH_SUBDIVISN_DESC"},
  @{F="BUILDING";           T="BUILDING"},
  @{F="FF_DESCR1";          T="FF_DESCR1"},
  @{F="COUNTRY_CODE";       T="COUNTRY_CODE"},
  @{F="LANG_CD";            T="LANG_CD"},
  @{F="PER_ORG";            T="PER_ORG"},
  @{F="ELIG_CONFIG1";       T="ELIG_CONFIG1"},
  @{F="ELIG_CONFIG6";       T="ELIG_CONFIG6"},
  @{F="CEH_BUS_ENTITY";     T="CEH_BUS_ENTITY"},
  @{F="BUSINESS_UNIT";      T="BUSINESS_UNIT"},
  @{F="FF_DESCR2";          T="FF_DESCR2"},
  @{F="JOB_INDICATOR";      T="JOB_INDICATOR"},
  @{F="UNION_CD";           T="UNION_CD"},
  @{F="CEH_HR_COREPILLAR";  T="CEH_HR_COREPILLAR"},
  @{F="CEH_HR_CAIDIVISION"; T="CEH_HR_CAIDIVISION"},
  @{F="CEH_HR_CAIBRAND";    T="CEH_HR_CAIBRAND"},
  @{F="CEH_HR_CAIFUNCTION"; T="CEH_HR_CAIFUNCTION"},
  @{F="CEH_HR_CAIREPGROUP"; T="CEH_HR_CAIREPGROUP"},
  @{F="LASTUPDDTTM";        T="SRC_LASTUPDDTTM"},
  @{F="TYPE_CHECKING";      T="TYPE_CHECKING"},
  @{F="JOB_ENTRY_DT";       T="JOB_ENTRY_DATE"},
  @{F="LOGIN";              T="LOGIN"},
  @{F="START_DATE";         T="START_DATE"},
  @{F="END_DATE";           T="END_DATE"},
  @{F="SRC_KEY";            T="SRC_KEY"},
  @{F="IAM_WORKERSTATUS";   T="IAM_WORKERSTATUS"},
  @{F="IAM_EMPL_STATUS";    T="IAM_EMPL_STATUS"},
  @{F="IAM_EMPL_TYPE";      T="IAM_EMPL_TYPE"},
  # Derived output ports
  @{F="o_COMPENSATION_TYPE_CD"; T="COMPENSATION_TYPE_CD"},
  @{F="o_EMPL_STATUS";          T="EMPL_STATUS"},
  @{F="o_HR_STATUS";            T="HR_STATUS"},
  @{F="BATCH_KEY";              T="BATCH_KEY"},
  @{F="FILE_NAME";              T="FILE_NAME"},
  @{F="CREATED_TIMESTAMP";      T="CREATED_TIMESTAMP"},
  @{F="CREATED_BY";             T="CREATED_BY"},
  @{F="LAST_UPDATE_TIMESTAMP";  T="LAST_UPDATE_TIMESTAMP"},
  @{F="LAST_UPDATE_BY";         T="LAST_UPDATE_BY"}
)

foreach ($m in $exp2tgt) {
    Add-Connector $mappingEl $doc `
        $m.F "exp_PASSTHROUGH" "Expression" `
        $m.T "ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE" "Target Definition"
}

# ---------------------------------------------------------------------------
# Save XML (no BOM, inject DOCTYPE)
# ---------------------------------------------------------------------------
$settings = New-Object System.Xml.XmlWriterSettings
$settings.Encoding    = New-Object System.Text.UTF8Encoding $false
$settings.Indent      = $true
$settings.IndentChars = "    "

$ms     = New-Object System.IO.MemoryStream
$writer = [System.Xml.XmlWriter]::Create($ms, $settings)
$doc.Save($writer)
$writer.Flush()
$writer.Close()

$raw = [System.Text.Encoding]::UTF8.GetString($ms.ToArray())

# Inject DOCTYPE after XML declaration
$raw = $raw -replace '(<\?xml[^?]*\?>)', "`$1`n<!DOCTYPE POWERMART SYSTEM `"powrmart.dtd`">"

$utf8NoBom = New-Object System.Text.UTF8Encoding $false
[System.IO.File]::WriteAllText($XmlOut, $raw, $utf8NoBom)

Write-Host "[SUCCESS] XML written: $XmlOut" -ForegroundColor Green

# ===========================================================================
# BUILD EXCEL DESIGN DOCUMENT
# ===========================================================================
Write-Host "Building Excel design document..." -ForegroundColor Cyan

# Excel color helpers (RGB -> Excel long: R + G*256 + B*65536)
$hdrBgExcel = 68  + (114 * 256) + (196 * 65536)  # RGB(68,114,196) blue
$hdrFgExcel = 255 + (255 * 256) + (255 * 65536)  # white

function Style-Header {
    param($ws, [int]$row, [int]$colCount)
    $range = $ws.Range($ws.Cells($row,1), $ws.Cells($row,$colCount))
    $range.Font.Bold      = $true
    $range.Font.Color     = $hdrFgExcel
    $range.Interior.Color = $hdrBgExcel
}

function AutoFit-Sheet { param($ws); $ws.Columns.AutoFit() | Out-Null }

$excel = $null
$wb    = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible      = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Add()

    while ($wb.Sheets.Count -gt 1) { $wb.Sheets.Item($wb.Sheets.Count).Delete() }

    # -----------------------------------------------------------------------
    # Sheet 1 — Summary
    # -----------------------------------------------------------------------
    $ws1 = $wb.Sheets.Item(1); $ws1.Name = "Summary"

    $titleR = $ws1.Range("A1:B1"); $titleR.Merge() | Out-Null
    $titleR.Value2 = "Informatica Mapping Design Document - m_PS_EMPLOYEE_DATA_RAW_claude_ff"
    $titleR.Font.Bold = $true; $titleR.Font.Size = 13
    $titleR.Font.Color = $hdrFgExcel; $titleR.Interior.Color = $hdrBgExcel

    $ws1.Cells(2,1).Value2 = "Label"; $ws1.Cells(2,2).Value2 = "Value"
    Style-Header $ws1 2 2

    $newCols = ($cols | Where-Object { $_.IsNew } | ForEach-Object { $_.N }) -join ", "

    $summaryRows = @(
      @("Mapping Name",        "m_PS_EMPLOYEE_DATA_RAW_claude_ff"),
      @("Object Type",         "mapping"),
      @("Folder",              "ODIN"),
      @("Repository",          "RepSvcDev"),
      @("Generated On",        (Get-Date -Format "yyyy-MM-dd HH:mm:ss")),
      @("",""),
      @("Sources",             "2 (ff_PSDimensionalData_claude, ODIN_ORACLE_FIELD_PLACEHOLDER)"),
      @("Targets",             "2 (ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE, ff_DUP_EMPLID_RECS)"),
      @("Transformations",     "6 non-reusable (SQ, FLT_EMPL_TYPE, exp_ADD_REC_COUNT, RTR_DUPS, exp_PASSTHROUGH, SRTTRANS)"),
      @("Reusable Transformations", "3 (ODIN_INFA_SESSION_BEGIN, ODIN_INFA_SESSION_END, lkp_ODIN_XREF_COMPENSATION_TYPE_CD)"),
      @("Source Type",         "Flat File CSV"),
      @("Source File",         "PSDimensionalData20260601.csv"),
      @("Filter Applied",      "IAM_EMPL_TYPE IN ('PART-TIME EMPLOYEE','FULL-TIME EMPLOYEE') AND EMPLID starts '00' AND LENGTH=8"),
      @("New Columns Added",   $newCols),
      @("",""),
      @("Design Notes",        "DESCR1/DESCR2 renamed to FF_DESCR1/FF_DESCR2 to avoid Informatica Router output suffix conflict."),
      @("",                    "REC_COUNT hardcoded to 1 in exp_ADD_REC_COUNT (replaces Oracle window function)."),
      @("",                    "Filter logic moved from SQ SQL WHERE clause to new FLT_EMPL_TYPE Filter transformation.")
    )

    $r = 3
    foreach ($sr in $summaryRows) {
        $ws1.Cells($r,1).Value2 = $sr[0]; $ws1.Cells($r,1).Font.Bold = ($sr[0] -ne "")
        $ws1.Cells($r,2).Value2 = $sr[1]; $r++
    }
    AutoFit-Sheet $ws1

    # -----------------------------------------------------------------------
    # Sheet 2 — Source Definitions
    # -----------------------------------------------------------------------
    $ws2 = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count)); $ws2.Name = "Source Definitions"
    $ws2.Cells(1,1).Value2="Source Name"; $ws2.Cells(1,2).Value2="DB Type"
    $ws2.Cells(1,3).Value2="Column Name"; $ws2.Cells(1,4).Value2="Data Type"
    $ws2.Cells(1,5).Value2="Precision";   $ws2.Cells(1,6).Value2="Is New Column"
    Style-Header $ws2 1 6
    $r = 2
    foreach ($c in $cols) {
        $ws2.Cells($r,1).Value2 = "ff_PSDimensionalData_claude"
        $ws2.Cells($r,2).Value2 = "Flat File"; $ws2.Cells($r,3).Value2 = $c.N
        $ws2.Cells($r,4).Value2 = "string";    $ws2.Cells($r,5).Value2 = [double]$c.P
        $ws2.Cells($r,6).Value2 = if ($c.IsNew) { "YES" } else { "NO" }
        $r++
    }
    # Oracle placeholder source fields
    @(@{N="VARCHAR2_TYPE"; P=100}, @{N="DATE_TYPE"; P=19}) | ForEach-Object {
        $ws2.Cells($r,1).Value2="ODIN_ORACLE_FIELD_PLACEHOLDER"; $ws2.Cells($r,2).Value2="Oracle"
        $ws2.Cells($r,3).Value2=$_.N; $ws2.Cells($r,4).Value2="varchar2/date"
        $ws2.Cells($r,5).Value2=[double]$_.P; $ws2.Cells($r,6).Value2="NO"; $r++
    }
    AutoFit-Sheet $ws2

    # -----------------------------------------------------------------------
    # Sheet 3 — Target Definitions
    # -----------------------------------------------------------------------
    $ws3 = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count)); $ws3.Name = "Target Definitions"
    $ws3.Cells(1,1).Value2="Target Name"; $ws3.Cells(1,2).Value2="DB Type"
    $ws3.Cells(1,3).Value2="Column Name"; $ws3.Cells(1,4).Value2="Data Type"; $ws3.Cells(1,5).Value2="Precision"
    Style-Header $ws3 1 5
    $r = 2
    # Oracle target
    foreach ($tf in $targetFields) {
        $ws3.Cells($r,1).Value2="ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE"; $ws3.Cells($r,2).Value2="Oracle"
        $ws3.Cells($r,3).Value2=$tf.N; $ws3.Cells($r,4).Value2=$tf.DT; $ws3.Cells($r,5).Value2=[double]$tf.P; $r++
    }
    # Flat file DUP target
    @(@{N="EMPLID";P=50;DT="nstring"},@{N="NAME";P=500;DT="nstring"},@{N="REC_COUNTS";P=10;DT="number"}) | ForEach-Object {
        $ws3.Cells($r,1).Value2="ff_DUP_EMPLID_RECS"; $ws3.Cells($r,2).Value2="Flat File"
        $ws3.Cells($r,3).Value2=$_.N; $ws3.Cells($r,4).Value2=$_.DT; $ws3.Cells($r,5).Value2=[double]$_.P; $r++
    }
    AutoFit-Sheet $ws3

    # -----------------------------------------------------------------------
    # Sheet 4 — Transformations
    # -----------------------------------------------------------------------
    $ws4 = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count)); $ws4.Name = "Transformations"
    $ws4.Cells(1,1).Value2="Transformation Name"; $ws4.Cells(1,2).Value2="Type"
    $ws4.Cells(1,3).Value2="Reusable";            $ws4.Cells(1,4).Value2="Field Name"
    $ws4.Cells(1,5).Value2="Data Type";           $ws4.Cells(1,6).Value2="Precision"
    $ws4.Cells(1,7).Value2="Port Type";           $ws4.Cells(1,8).Value2="Expression/Logic"
    Style-Header $ws4 1 8
    $r = 2

    # SQ
    foreach ($c in $cols) {
        $ws4.Cells($r,1).Value2="SQ_ff_PSDimensionalData_claude"; $ws4.Cells($r,2).Value2="Source Qualifier"
        $ws4.Cells($r,3).Value2="NO"; $ws4.Cells($r,4).Value2=$c.N; $ws4.Cells($r,5).Value2="string"
        $ws4.Cells($r,6).Value2=[double]$c.P; $ws4.Cells($r,7).Value2="INPUT/OUTPUT"; $ws4.Cells($r,8).Value2=""; $r++
    }
    # FLT_EMPL_TYPE
    foreach ($c in $cols) {
        $ws4.Cells($r,1).Value2="FLT_EMPL_TYPE"; $ws4.Cells($r,2).Value2="Filter"
        $ws4.Cells($r,3).Value2="NO"; $ws4.Cells($r,4).Value2=$c.N; $ws4.Cells($r,5).Value2="string"
        $ws4.Cells($r,6).Value2=[double]$c.P; $ws4.Cells($r,7).Value2="INPUT/OUTPUT"
        $ws4.Cells($r,8).Value2=if ($r -eq 2+($cols.Count)) {"INSTR('PART-TIME EMPLOYEE|FULL-TIME EMPLOYEE', UPPER(LTRIM(RTRIM(IAM_EMPL_TYPE)))) > 0 AND SUBSTR(EMPLID, 1, 2) = '00' AND LENGTH(LTRIM(RTRIM(EMPLID))) = 8"} else {""}
        $r++
    }
    # exp_ADD_REC_COUNT
    foreach ($c in $cols) {
        $ws4.Cells($r,1).Value2="exp_ADD_REC_COUNT"; $ws4.Cells($r,2).Value2="Expression"
        $ws4.Cells($r,3).Value2="NO"; $ws4.Cells($r,4).Value2=$c.N; $ws4.Cells($r,5).Value2="string"
        $ws4.Cells($r,6).Value2=[double]$c.P; $ws4.Cells($r,7).Value2="INPUT/OUTPUT"; $ws4.Cells($r,8).Value2=$c.N; $r++
    }
    $ws4.Cells($r,1).Value2="exp_ADD_REC_COUNT"; $ws4.Cells($r,2).Value2="Expression"
    $ws4.Cells($r,3).Value2="NO"; $ws4.Cells($r,4).Value2="REC_COUNT"; $ws4.Cells($r,5).Value2="decimal"
    $ws4.Cells($r,6).Value2=19; $ws4.Cells($r,7).Value2="OUTPUT"; $ws4.Cells($r,8).Value2="1 (hardcoded)"; $r++
    # RTR_DUPS
    $ws4.Cells($r,1).Value2="RTR_DUPS"; $ws4.Cells($r,2).Value2="Router"; $ws4.Cells($r,3).Value2="NO"
    $ws4.Cells($r,4).Value2="[all 69 cols + REC_COUNT]"; $ws4.Cells($r,5).Value2="string/decimal"
    $ws4.Cells($r,6).Value2=""; $ws4.Cells($r,7).Value2="INPUT->3 OUTPUT groups"
    $ws4.Cells($r,8).Value2="VALID_RECORDS: REC_COUNT=1 | DUPLICATE_RECORDS: REC_COUNT!=1 | DEFAULT1: else"; $r++
    # exp_PASSTHROUGH passthrough
    foreach ($ef in $expPassthroughFields) {
        $ws4.Cells($r,1).Value2="exp_PASSTHROUGH"; $ws4.Cells($r,2).Value2="Expression"
        $ws4.Cells($r,3).Value2="NO"; $ws4.Cells($r,4).Value2=$ef.N; $ws4.Cells($r,5).Value2="string"
        $ws4.Cells($r,6).Value2=[double]$ef.P; $ws4.Cells($r,7).Value2="INPUT/OUTPUT"; $ws4.Cells($r,8).Value2=$ef.N; $r++
    }
    # exp_PASSTHROUGH derived
    foreach ($dp in $derivedPorts) {
        $ws4.Cells($r,1).Value2="exp_PASSTHROUGH"; $ws4.Cells($r,2).Value2="Expression"
        $ws4.Cells($r,3).Value2="NO"; $ws4.Cells($r,4).Value2=$dp.N; $ws4.Cells($r,5).Value2=$dp.DT
        $ws4.Cells($r,6).Value2=[double]$dp.P; $ws4.Cells($r,7).Value2=$dp.PT; $ws4.Cells($r,8).Value2=$dp.Expr; $r++
    }
    # SRTTRANS
    @("EMPLID","NAME","REC_COUNT") | ForEach-Object {
        $ws4.Cells($r,1).Value2="SRTTRANS"; $ws4.Cells($r,2).Value2="Sorter"
        $ws4.Cells($r,3).Value2="NO"; $ws4.Cells($r,4).Value2=$_; $ws4.Cells($r,5).Value2="string/decimal"
        $ws4.Cells($r,6).Value2=""; $ws4.Cells($r,7).Value2="INPUT/OUTPUT (SORT KEY ASC)"; $ws4.Cells($r,8).Value2="DISTINCT=YES"; $r++
    }
    AutoFit-Sheet $ws4

    # -----------------------------------------------------------------------
    # Sheet 5 — Instances
    # -----------------------------------------------------------------------
    $ws5 = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count)); $ws5.Name = "Instances"
    $ws5.Cells(1,1).Value2="Instance Name"; $ws5.Cells(1,2).Value2="Transformation Name"
    $ws5.Cells(1,3).Value2="Transformation Type"; $ws5.Cells(1,4).Value2="Type"; $ws5.Cells(1,5).Value2="Reusable"
    Style-Header $ws5 1 5
    $r = 2
    $instancesXl = @(
      @{N="ff_PSDimensionalData_claude";           TN="ff_PSDimensionalData_claude";           TT="Source Definition"; T="SOURCE";         R="N/A"},
      @{N="ODIN_ORACLE_FIELD_PLACEHOLDER";         TN="ODIN_ORACLE_FIELD_PLACEHOLDER";         TT="Source Definition"; T="SOURCE";         R="N/A"},
      @{N="SQ_ff_PSDimensionalData_claude";        TN="SQ_ff_PSDimensionalData_claude";        TT="Source Qualifier";  T="TRANSFORMATION"; R="NO"},
      @{N="FLT_EMPL_TYPE";                         TN="FLT_EMPL_TYPE";                         TT="Filter";            T="TRANSFORMATION"; R="NO"},
      @{N="exp_ADD_REC_COUNT";                     TN="exp_ADD_REC_COUNT";                     TT="Expression";        T="TRANSFORMATION"; R="NO"},
      @{N="RTR_DUPS";                              TN="RTR_DUPS";                              TT="Router";            T="TRANSFORMATION"; R="NO"},
      @{N="exp_PASSTHROUGH";                       TN="exp_PASSTHROUGH";                       TT="Expression";        T="TRANSFORMATION"; R="NO"},
      @{N="lkp_ODIN_XREF_COMPENSATION_TYPE_CD";   TN="lkp_ODIN_XREF_COMPENSATION_TYPE_CD";   TT="Lookup Procedure";  T="TRANSFORMATION"; R="YES"},
      @{N="SRTTRANS";                              TN="SRTTRANS";                              TT="Sorter";            T="TRANSFORMATION"; R="NO"},
      @{N="ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE";      TN="ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE";      TT="Target Definition"; T="TARGET";         R="N/A"},
      @{N="ff_DUP_EMPLID_RECS";                   TN="ff_DUP_EMPLID_RECS";                   TT="Target Definition"; T="TARGET";         R="N/A"},
      @{N="ODIN_INFA_SESSION_BEGIN";               TN="ODIN_INFA_SESSION_BEGIN";               TT="Stored Procedure";  T="TRANSFORMATION"; R="YES"},
      @{N="ODIN_INFA_SESSION_END";                 TN="ODIN_INFA_SESSION_END";                 TT="Stored Procedure";  T="TRANSFORMATION"; R="YES"}
    )
    foreach ($inst in $instancesXl) {
        $ws5.Cells($r,1).Value2=$inst.N; $ws5.Cells($r,2).Value2=$inst.TN
        $ws5.Cells($r,3).Value2=$inst.TT; $ws5.Cells($r,4).Value2=$inst.T; $ws5.Cells($r,5).Value2=$inst.R; $r++
    }
    AutoFit-Sheet $ws5

    # -----------------------------------------------------------------------
    # Sheet 6 — Data Flow
    # -----------------------------------------------------------------------
    $ws6 = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count)); $ws6.Name = "Data Flow"
    $ws6.Cells(1,1).Value2="From Instance"; $ws6.Cells(1,2).Value2="From Field"
    $ws6.Cells(1,3).Value2="To Instance";   $ws6.Cells(1,4).Value2="To Field"
    Style-Header $ws6 1 4
    $r = 2

    # Hop 1: Source -> SQ
    foreach ($c in $cols) {
        $ws6.Cells($r,1).Value2="ff_PSDimensionalData_claude"; $ws6.Cells($r,2).Value2=$c.N
        $ws6.Cells($r,3).Value2="SQ_ff_PSDimensionalData_claude"; $ws6.Cells($r,4).Value2=$c.N; $r++
    }
    $ws6.Cells($r,1).Value2="ODIN_ORACLE_FIELD_PLACEHOLDER"; $ws6.Cells($r,2).Value2="DATE_TYPE"
    $ws6.Cells($r,3).Value2="SQ_ff_PSDimensionalData_claude"; $ws6.Cells($r,4).Value2="HIRE_DT"; $r++

    # Hop 2: SQ -> FLT
    foreach ($c in $cols) {
        $ws6.Cells($r,1).Value2="SQ_ff_PSDimensionalData_claude"; $ws6.Cells($r,2).Value2=$c.N
        $ws6.Cells($r,3).Value2="FLT_EMPL_TYPE"; $ws6.Cells($r,4).Value2=$c.N; $r++
    }

    # Hop 3: FLT -> exp_ADD_REC_COUNT
    foreach ($c in $cols) {
        $ws6.Cells($r,1).Value2="FLT_EMPL_TYPE"; $ws6.Cells($r,2).Value2=$c.N
        $ws6.Cells($r,3).Value2="exp_ADD_REC_COUNT"; $ws6.Cells($r,4).Value2=$c.N; $r++
    }

    # Hop 4: exp_ADD_REC_COUNT -> RTR_DUPS
    foreach ($c in $cols) {
        $ws6.Cells($r,1).Value2="exp_ADD_REC_COUNT"; $ws6.Cells($r,2).Value2=$c.N
        $ws6.Cells($r,3).Value2="RTR_DUPS"; $ws6.Cells($r,4).Value2=$c.N; $r++
    }
    $ws6.Cells($r,1).Value2="exp_ADD_REC_COUNT"; $ws6.Cells($r,2).Value2="REC_COUNT"
    $ws6.Cells($r,3).Value2="RTR_DUPS"; $ws6.Cells($r,4).Value2="REC_COUNT"; $r++

    # Hop 5: RTR_DUPS VALID -> exp_PASSTHROUGH
    foreach ($c in $cols) {
        $toFld = if ($c.N -eq "LOCATION_DESCR") { "DESCR_LOCATION" } else { $c.N }
        $ws6.Cells($r,1).Value2="RTR_DUPS"; $ws6.Cells($r,2).Value2=($c.N+"1")
        $ws6.Cells($r,3).Value2="exp_PASSTHROUGH"; $ws6.Cells($r,4).Value2=$toFld; $r++
    }

    # Hop 6: RTR_DUPS DUP -> SRTTRANS
    @("EMPLID3->EMPLID","NAME3->NAME","REC_COUNT3->REC_COUNT") | ForEach-Object {
        $parts = $_ -split "->"
        $ws6.Cells($r,1).Value2="RTR_DUPS"; $ws6.Cells($r,2).Value2=$parts[0]
        $ws6.Cells($r,3).Value2="SRTTRANS"; $ws6.Cells($r,4).Value2=$parts[1]; $r++
    }

    # Hop 7: SRTTRANS -> ff_DUP_EMPLID_RECS
    @("EMPLID->EMPLID","NAME->NAME","REC_COUNT->REC_COUNTS") | ForEach-Object {
        $parts = $_ -split "->"
        $ws6.Cells($r,1).Value2="SRTTRANS"; $ws6.Cells($r,2).Value2=$parts[0]
        $ws6.Cells($r,3).Value2="ff_DUP_EMPLID_RECS"; $ws6.Cells($r,4).Value2=$parts[1]; $r++
    }

    # Hop 8: exp_PASSTHROUGH -> ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE
    foreach ($m in $exp2tgt) {
        $ws6.Cells($r,1).Value2="exp_PASSTHROUGH"; $ws6.Cells($r,2).Value2=$m.F
        $ws6.Cells($r,3).Value2="ODIN_PS_EMPLOYEE_DATA_RAW_CLAUDE"; $ws6.Cells($r,4).Value2=$m.T; $r++
    }

    AutoFit-Sheet $ws6

    # -----------------------------------------------------------------------
    # Sheet 7 — SQL Queries
    # -----------------------------------------------------------------------
    $ws7 = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count)); $ws7.Name = "SQL Queries"
    $ws7.Cells(1,1).Value2="Transformation Name"; $ws7.Cells(1,2).Value2="Attribute"; $ws7.Cells(1,3).Value2="Value"
    Style-Header $ws7 1 3
    $r = 2

    $ws7.Cells($r,1).Value2="SQ_ff_PSDimensionalData_claude"
    $ws7.Cells($r,2).Value2="Sql Query"; $ws7.Cells($r,3).Value2="(empty - flat file, no SQL override)"; $r++

    $ws7.Cells($r,1).Value2="FLT_EMPL_TYPE"
    $ws7.Cells($r,2).Value2="Filter Condition"
    $ws7.Cells($r,3).Value2="INSTR('PART-TIME EMPLOYEE|FULL-TIME EMPLOYEE', UPPER(LTRIM(RTRIM(IAM_EMPL_TYPE)))) > 0 AND SUBSTR(EMPLID, 1, 2) = '00' AND LENGTH(LTRIM(RTRIM(EMPLID))) = 8"; $r++

    $ws7.Cells($r,1).Value2="lkp_ODIN_XREF_COMPENSATION_TYPE_CD"
    $ws7.Cells($r,2).Value2="Lookup Source Filter"
    $ws7.Cells($r,3).Value2='SOURCE=$$SRC AND SOURCE_COLUMN=$$SRC_COLUMN'; $r++

    $ws7.Cells($r,1).Value2="lkp_ODIN_XREF_COMPENSATION_TYPE_CD"
    $ws7.Cells($r,2).Value2="Lookup Condition"
    $ws7.Cells($r,3).Value2="SOURCE_VALUE = i_EMPL_TYPE"; $r++

    $ws7.Cells($r,1).Value2="exp_PASSTHROUGH"
    $ws7.Cells($r,2).Value2="v_COMPENSATION_TYPE_CD"
    $ws7.Cells($r,3).Value2="IIF(v_EMPL_TYPE='NULL_VALUE', NULL, :LKP.lkp_ODIN_XREF_COMPENSATION_TYPE_CD(v_EMPL_TYPE))"; $r++

    AutoFit-Sheet $ws7

    # ---- Save workbook ----
    $wb.SaveAs($XlsxOut, 51)  # 51 = xlOpenXMLWorkbook (.xlsx)
    $wb.Close($false)
    Write-Host "[SUCCESS] Excel written: $XlsxOut" -ForegroundColor Green

} finally {
    if ($wb    -ne $null) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)    | Out-Null } catch {} }
    if ($excel -ne $null) {
        $excel.Quit()
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

Write-Host ""
Write-Host "[SUCCESS] XML  : $XmlOut"  -ForegroundColor Green
Write-Host "[SUCCESS] Excel: $XlsxOut" -ForegroundColor Green
