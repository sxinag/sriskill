#Requires -Version 5.1
<#
.SYNOPSIS
    Generates m_PS_EMPLOYEE_DATA_RAW_FF Informatica mapping XML and Excel design doc.
.DESCRIPTION
    Produces:
      - temp\infa_exports\m_PS_EMPLOYEE_DATA_RAW_FF.xml
      - temp\infa_exports\m_PS_EMPLOYEE_DATA_RAW_FF_transform_doc.xlsx
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
$ScriptRoot  = "C:\Users\SXINAGANTI\claud_infa"
$ExportDir   = Join-Path $ScriptRoot "temp\infa_exports"
$XmlOut      = Join-Path $ExportDir  "m_PS_EMPLOYEE_DATA_RAW_FF.xml"
$XlsxOut     = Join-Path $ExportDir  "m_PS_EMPLOYEE_DATA_RAW_FF_transform_doc.xlsx"

if (-not (Test-Path $ExportDir)) { New-Item -ItemType Directory -Force -Path $ExportDir | Out-Null }

# ---------------------------------------------------------------------------
# Column definitions  (69 columns)
# ---------------------------------------------------------------------------
$cols = @(
  @{N="EMPLID";             P=50;  IsDate=$false; IsNew=$false},
  @{N="NAME";               P=500; IsDate=$false; IsNew=$false},
  @{N="LAST_NAME";          P=100; IsDate=$false; IsNew=$false},
  @{N="FIRST_NAME";         P=100; IsDate=$false; IsNew=$false},
  @{N="MIDDLE_NAME";        P=100; IsDate=$false; IsNew=$false},
  @{N="PREFERRED_NAME";     P=200; IsDate=$false; IsNew=$false},
  @{N="CEH_PRF_LAST_NAME";  P=100; IsDate=$false; IsNew=$false},
  @{N="PREF_FIRST_NAME";    P=100; IsDate=$false; IsNew=$false},
  @{N="EMAIL_ADDR";         P=200; IsDate=$false; IsNew=$false},
  @{N="NAME_SUFFIX";        P=20;  IsDate=$false; IsNew=$false},
  @{N="HIRE_DT";            P=50;  IsDate=$true;  IsNew=$false},
  @{N="REHIRE_DT";          P=50;  IsDate=$true;  IsNew=$false},
  @{N="SERVICE_DT";         P=50;  IsDate=$true;  IsNew=$false},
  @{N="CMPNY_SENIORITY_DT"; P=50;  IsDate=$true;  IsNew=$false},
  @{N="TERMINATION_DT";     P=50;  IsDate=$true;  IsNew=$false},
  @{N="LAST_DATE_WORKED";   P=50;  IsDate=$true;  IsNew=$false},
  @{N="HR_STATUS";          P=10;  IsDate=$false; IsNew=$false},
  @{N="SUPERVISOR_ID";      P=50;  IsDate=$false; IsNew=$false},
  @{N="JOBCODE";            P=50;  IsDate=$false; IsNew=$false},
  @{N="DESCR";              P=500; IsDate=$false; IsNew=$false},
  @{N="EEO1CODE";           P=10;  IsDate=$false; IsNew=$true},
  @{N="REG_TEMP";           P=10;  IsDate=$false; IsNew=$false},
  @{N="FULL_PART_TIME";     P=10;  IsDate=$false; IsNew=$false},
  @{N="COMPANY";            P=50;  IsDate=$false; IsNew=$false},
  @{N="DEPTID";             P=50;  IsDate=$false; IsNew=$false},
  @{N="DESCR_DEPT";         P=500; IsDate=$false; IsNew=$false},
  @{N="LOCATION";           P=50;  IsDate=$false; IsNew=$false},
  @{N="LOCATION_DESCR";     P=500; IsDate=$false; IsNew=$false},
  @{N="ADDRESS1";           P=200; IsDate=$false; IsNew=$false},
  @{N="ADDRESS2";           P=200; IsDate=$false; IsNew=$false},
  @{N="ADDRESS3";           P=200; IsDate=$false; IsNew=$true},
  @{N="CITY";               P=100; IsDate=$false; IsNew=$false},
  @{N="STATE";              P=50;  IsDate=$false; IsNew=$false},
  @{N="COUNTY";             P=100; IsDate=$false; IsNew=$false},
  @{N="POSTAL";             P=50;  IsDate=$false; IsNew=$false},
  @{N="COUNTRY";            P=50;  IsDate=$false; IsNew=$false},
  @{N="MANAGER_LEVEL";      P=10;  IsDate=$false; IsNew=$false},
  @{N="MANAGER_LEVEL_DESC"; P=100; IsDate=$false; IsNew=$false},
  @{N="CEH_SUBDIVISION";    P=100; IsDate=$false; IsNew=$false},
  @{N="CEH_SUBDIVISN_DESC"; P=200; IsDate=$false; IsNew=$false},
  @{N="BUILDING";           P=50;  IsDate=$false; IsNew=$true},
  @{N="DESCR1";             P=500; IsDate=$false; IsNew=$true},
  @{N="COUNTRY_CODE";       P=10;  IsDate=$false; IsNew=$false},
  @{N="LANG_CD";            P=10;  IsDate=$false; IsNew=$true},
  @{N="PER_ORG";            P=10;  IsDate=$false; IsNew=$false},
  @{N="ELIG_CONFIG1";       P=10;  IsDate=$false; IsNew=$false},
  @{N="ELIG_CONFIG6";       P=10;  IsDate=$false; IsNew=$false},
  @{N="CEH_BUS_ENTITY";     P=50;  IsDate=$false; IsNew=$false},
  @{N="BUSINESS_UNIT";      P=10;  IsDate=$false; IsNew=$false},
  @{N="DESCR2";             P=500; IsDate=$false; IsNew=$true},
  @{N="EMPL_STATUS";        P=10;  IsDate=$false; IsNew=$false},
  @{N="JOB_INDICATOR";      P=10;  IsDate=$false; IsNew=$true},
  @{N="UNION_CD";           P=50;  IsDate=$false; IsNew=$false},
  @{N="CEH_HR_COREPILLAR";  P=100; IsDate=$false; IsNew=$false},
  @{N="CEH_HR_CAIDIVISION"; P=100; IsDate=$false; IsNew=$false},
  @{N="CEH_HR_CAIBRAND";    P=100; IsDate=$false; IsNew=$false},
  @{N="CEH_HR_CAIFUNCTION"; P=100; IsDate=$false; IsNew=$false},
  @{N="CEH_HR_CAIREPGROUP"; P=100; IsDate=$false; IsNew=$false},
  @{N="LASTUPDDTTM";        P=50;  IsDate=$true;  IsNew=$false},
  @{N="TYPE_CHECKING";      P=10;  IsDate=$false; IsNew=$false},
  @{N="EMPL_TYPE";          P=50;  IsDate=$false; IsNew=$false},
  @{N="JOB_ENTRY_DT";       P=50;  IsDate=$true;  IsNew=$false},
  @{N="LOGIN";              P=50;  IsDate=$false; IsNew=$false},
  @{N="START_DATE";         P=50;  IsDate=$true;  IsNew=$true},
  @{N="END_DATE";           P=50;  IsDate=$true;  IsNew=$true},
  @{N="SRC_KEY";            P=50;  IsDate=$false; IsNew=$true},
  @{N="IAM_WORKERSTATUS";   P=100; IsDate=$false; IsNew=$false},
  @{N="IAM_EMPL_STATUS";    P=50;  IsDate=$false; IsNew=$false},
  @{N="IAM_EMPL_TYPE";      P=50;  IsDate=$false; IsNew=$false}
)

# ---------------------------------------------------------------------------
# Derived output ports for exp_PASSTHROUGH
# ---------------------------------------------------------------------------
$derivedPorts = @(
  @{N="BATCH_KEY";              DT="decimal";  P=19; Scale=0; PT="OUTPUT"; Expr='$$SOURCE_BATCH_KEY';         DV="ERROR('transformation error')"},
  @{N="FILE_NAME";              DT="string";   P=50; Scale=0; PT="OUTPUT"; Expr="'PSDimensionalData'";         DV="ERROR('transformation error')"},
  @{N="CREATED_TIMESTAMP";      DT="date/time";P=29; Scale=9; PT="OUTPUT"; Expr='SESSSTARTTIME';               DV="ERROR('transformation error')"},
  @{N="CREATED_BY";             DT="string";   P=100;Scale=0; PT="OUTPUT"; Expr='$PMSessionName';              DV="ERROR('transformation error')"},
  @{N="LAST_UPDATE_TIMESTAMP";  DT="date/time";P=29; Scale=9; PT="OUTPUT"; Expr='SESSSTARTTIME';               DV="ERROR('transformation error')"},
  @{N="LAST_UPDATE_BY";         DT="string";   P=100;Scale=0; PT="OUTPUT"; Expr='$PMSessionName';              DV="ERROR('transformation error')"},
  @{N="v_EMPL_TYPE";            DT="string";   P=50; Scale=0; PT="LOCAL VARIABLE";
    Expr="DECODE(TRUE,NOT ISNULL(EMPL_TYPE), UPPER(EMPL_TYPE),ISNULL(EMPL_TYPE) AND NOT ISNULL(IAM_EMPL_TYPE) , UPPER(IAM_EMPL_TYPE),'NULL_VALUE')";
    DV=""},
  @{N="o_EMPL_STATUS";          DT="string";   P=10; Scale=0; PT="OUTPUT";
    Expr="DECODE (TRUE,NOT ISNULL(EMPL_STATUS), EMPL_STATUS,ISNULL(EMPL_STATUS) AND NOT ISNULL(IAM_EMPL_STATUS) AND UPPER(IAM_EMPL_STATUS)='ACTIVE', 'A',ISNULL(EMPL_STATUS) AND NOT ISNULL(IAM_EMPL_STATUS) AND UPPER(IAM_EMPL_STATUS)='DISABLED', 'T',NULL)";
    DV="ERROR('transformation error')"},
  @{N="o_HR_STATUS";            DT="string";   P=10; Scale=0; PT="OUTPUT";
    Expr="DECODE(TRUE,NOT ISNULL(HR_STATUS), HR_STATUS,ISNULL(HR_STATUS) AND NOT ISNULL(IAM_WORKERSTATUS) AND UPPER(IAM_WORKERSTATUS)='EMPLOYEE, ACTIVE' , 'A',ISNULL(HR_STATUS) AND NOT ISNULL(IAM_WORKERSTATUS) AND UPPER(IAM_WORKERSTATUS)='CONTRACTOR, ACTIVE' , 'A',ISNULL(HR_STATUS) AND NOT ISNULL(IAM_WORKERSTATUS) AND UPPER(IAM_WORKERSTATUS)='EMPLOYEE, TERMINATED' , 'I',ISNULL(HR_STATUS) AND NOT ISNULL(IAM_WORKERSTATUS) AND UPPER(IAM_WORKERSTATUS)='CONTRACTOR, TERMINATED' , 'I',NULL)";
    DV="ERROR('transformation error')"}
)

# Derived target columns (exp output ports that connect to target, excluding v_EMPL_TYPE)
$derivedTargetCols = @(
  @{N="BATCH_KEY";              P=19;  DT="nvarchar2"},
  @{N="FILE_NAME";              P=50;  DT="nvarchar2"},
  @{N="CREATED_TIMESTAMP";      P=50;  DT="nvarchar2"},
  @{N="CREATED_BY";             P=100; DT="nvarchar2"},
  @{N="LAST_UPDATE_TIMESTAMP";  P=50;  DT="nvarchar2"},
  @{N="LAST_UPDATE_BY";         P=100; DT="nvarchar2"},
  @{N="o_EMPL_STATUS";          P=10;  DT="nvarchar2"},
  @{N="o_HR_STATUS";            P=10;  DT="nvarchar2"}
)

# ---------------------------------------------------------------------------
# Helper: create XML element with attributes
# ---------------------------------------------------------------------------
function New-XmlElement {
    param($doc, [string]$name, [hashtable]$attrs)
    $el = $doc.CreateElement($name)
    foreach ($kv in $attrs.GetEnumerator()) {
        $el.SetAttribute($kv.Key, $kv.Value)
    }
    return $el
}

# ---------------------------------------------------------------------------
# BUILD XML
# ---------------------------------------------------------------------------
Write-Host "Building XML mapping..." -ForegroundColor Cyan

$doc = New-Object System.Xml.XmlDocument
$doc.XmlResolver = $null

# XML declaration
$xmlDecl = $doc.CreateXmlDeclaration("1.0","UTF-8",$null)
$doc.AppendChild($xmlDecl) | Out-Null

# POWERMART root
$pmEl = $doc.CreateElement("POWERMART")
$pmEl.SetAttribute("CREATION_DATE", (Get-Date -Format "MM/dd/yyyy HH:mm:ss"))
$pmEl.SetAttribute("REPOSITORY_VERSION","189.98")
$doc.AppendChild($pmEl) | Out-Null

# REPOSITORY
$repoEl = $doc.CreateElement("REPOSITORY")
$repoEl.SetAttribute("NAME","RepSvcDev")
$repoEl.SetAttribute("VERSION","189")
$repoEl.SetAttribute("CODEPAGE","UTF-8")
$repoEl.SetAttribute("DATABASETYPE","Oracle")
$pmEl.AppendChild($repoEl) | Out-Null

# FOLDER
$folderEl = $doc.CreateElement("FOLDER")
$folderEl.SetAttribute("NAME","ODIN")
$folderEl.SetAttribute("GROUP","")
$folderEl.SetAttribute("OWNER","Administrator")
$folderEl.SetAttribute("SHARED","NOTSHARED")
$folderEl.SetAttribute("DESCRIPTION","")
$folderEl.SetAttribute("PERMISSIONS","rwx---r--")
$folderEl.SetAttribute("UUID","")
$repoEl.AppendChild($folderEl) | Out-Null

# ---- SOURCE (Flat File) ----
$srcEl = $doc.CreateElement("SOURCE")
$srcEl.SetAttribute("BUSINESSNAME","")
$srcEl.SetAttribute("DATABASETYPE","FLAT FILE")
$srcEl.SetAttribute("DBDNAME","PSDimensionalData20260601")
$srcEl.SetAttribute("DESCRIPTION","")
$srcEl.SetAttribute("NAME","ff_PSDimensionalData")
$srcEl.SetAttribute("OBJECTVERSION","1")
$srcEl.SetAttribute("OWNERNAME","")
$srcEl.SetAttribute("VERSIONNUMBER","1")
$folderEl.AppendChild($srcEl) | Out-Null

# FLATFILE child element
$ffEl = $doc.CreateElement("FLATFILE")
$ffEl.SetAttribute("CODEPAGE","MS1252")
$ffEl.SetAttribute("CONSECDELIMITERSASONE","NO")
$ffEl.SetAttribute("DELIMITED","YES")
$ffEl.SetAttribute("DELIMITERS",",")
$ffEl.SetAttribute("ESCAPE_CHARACTER","")
$ffEl.SetAttribute("KEEPESCAPECHAR","NO")
$ffEl.SetAttribute("LINESEQUENTIAL","NO")
$ffEl.SetAttribute("MULTIDELIMITERSASAND","NO")
$ffEl.SetAttribute("NULLCHARTYPE","ASCII")
$ffEl.SetAttribute("NULL_CHARACTER","*")
$ffEl.SetAttribute("PADBYTES","1")
$ffEl.SetAttribute("QUOTE_CHARACTER","DOUBLE")
$ffEl.SetAttribute("REPEATABLE","NO")
$ffEl.SetAttribute("ROWDELIMITER","0")
$ffEl.SetAttribute("SKIPROWS","1")
$ffEl.SetAttribute("STRIPTRAILINGBLANKS","YES")
$srcEl.AppendChild($ffEl) | Out-Null

# SOURCEFIELDs
$fNum = 1
foreach ($c in $cols) {
    $sfEl = $doc.CreateElement("SOURCEFIELD")
    $sfEl.SetAttribute("BUSINESSNAME","")
    $sfEl.SetAttribute("DATATYPE","string")
    $sfEl.SetAttribute("DESCRIPTION","")
    $sfEl.SetAttribute("FIELDNUMBER",[string]$fNum)
    $sfEl.SetAttribute("FIELDPROPERTY","0")
    $sfEl.SetAttribute("FIELDTYPE","ELEMITEM")
    $sfEl.SetAttribute("HIDDEN","NO")
    $sfEl.SetAttribute("KEYTYPE","NOT A KEY")
    $sfEl.SetAttribute("LENGTH","0")
    $sfEl.SetAttribute("LEVEL","0")
    $sfEl.SetAttribute("NAME",$c.N)
    $sfEl.SetAttribute("NULLABLE","NULL")
    $sfEl.SetAttribute("OCCURS","0")
    $sfEl.SetAttribute("OFFSET","0")
    $sfEl.SetAttribute("PHYSICALLENGTH",[string]$c.P)
    $sfEl.SetAttribute("PHYSICALOFFSET","0")
    $sfEl.SetAttribute("PICTURETEXT","")
    $sfEl.SetAttribute("PRECISION",[string]$c.P)
    $sfEl.SetAttribute("SCALE","0")
    $sfEl.SetAttribute("USAGE_FLAGS","")
    $srcEl.AppendChild($sfEl) | Out-Null
    $fNum++
}

# ---- TARGET (Oracle) ----
$tgtEl = $doc.CreateElement("TARGET")
$tgtEl.SetAttribute("BUSINESSNAME","")
$tgtEl.SetAttribute("CONSTRAINT","")
$tgtEl.SetAttribute("DATABASETYPE","Oracle")
$tgtEl.SetAttribute("DESCRIPTION","")
$tgtEl.SetAttribute("NAME","ODIN_PS_EMPLOYEE_DATA_RAW")
$tgtEl.SetAttribute("OBJECTVERSION","1")
$tgtEl.SetAttribute("TABLEOPTIONS","")
$tgtEl.SetAttribute("VERSIONNUMBER","1")
$folderEl.AppendChild($tgtEl) | Out-Null

# Passthrough TARGETFIELDs
$tfNum = 1
foreach ($c in $cols) {
    $tfEl = $doc.CreateElement("TARGETFIELD")
    $tfEl.SetAttribute("BUSINESSNAME","")
    $tfEl.SetAttribute("DATATYPE","nvarchar2")
    $tfEl.SetAttribute("DESCRIPTION","")
    $tfEl.SetAttribute("FIELDNUMBER",[string]$tfNum)
    $tfEl.SetAttribute("KEYTYPE","NOT A KEY")
    $tfEl.SetAttribute("NAME",$c.N)
    $tfEl.SetAttribute("NULLABLE","NULL")
    $tfEl.SetAttribute("PICTURETEXT","")
    $tfEl.SetAttribute("PRECISION",[string]$c.P)
    $tfEl.SetAttribute("SCALE","0")
    $tgtEl.AppendChild($tfEl) | Out-Null
    $tfNum++
}

# Derived TARGETFIELDs
foreach ($d in $derivedTargetCols) {
    $tfEl = $doc.CreateElement("TARGETFIELD")
    $tfEl.SetAttribute("BUSINESSNAME","")
    $tfEl.SetAttribute("DATATYPE",$d.DT)
    $tfEl.SetAttribute("DESCRIPTION","")
    $tfEl.SetAttribute("FIELDNUMBER",[string]$tfNum)
    $tfEl.SetAttribute("KEYTYPE","NOT A KEY")
    $tfEl.SetAttribute("NAME",$d.N)
    $tfEl.SetAttribute("NULLABLE","NULL")
    $tfEl.SetAttribute("PICTURETEXT","")
    $tfEl.SetAttribute("PRECISION",[string]$d.P)
    $tfEl.SetAttribute("SCALE","0")
    $tgtEl.AppendChild($tfEl) | Out-Null
    $tfNum++
}

# ---- Reusable TRANSFORMATION: ODIN_INFA_SESSION_END ----
$sessEndEl = $doc.CreateElement("TRANSFORMATION")
$sessEndEl.SetAttribute("DESCRIPTION","")
$sessEndEl.SetAttribute("NAME","ODIN_INFA_SESSION_END")
$sessEndEl.SetAttribute("OBJECTVERSION","1")
$sessEndEl.SetAttribute("REUSABLE","YES")
$sessEndEl.SetAttribute("TYPE","Stored Procedure")
$sessEndEl.SetAttribute("VERSIONNUMBER","5")
$folderEl.AppendChild($sessEndEl) | Out-Null

$tfEnd = $doc.CreateElement("TRANSFORMFIELD")
$tfEnd.SetAttribute("DATATYPE","double")
$tfEnd.SetAttribute("DEFAULTVALUE","")
$tfEnd.SetAttribute("DESCRIPTION","")
$tfEnd.SetAttribute("NAME","SESS_BATCH_KEY")
$tfEnd.SetAttribute("PICTURETEXT","")
$tfEnd.SetAttribute("PORTTYPE","INPUT")
$tfEnd.SetAttribute("PRECISION","15")
$tfEnd.SetAttribute("SCALE","0")
$sessEndEl.AppendChild($tfEnd) | Out-Null

$spAttrsEnd = @(
    @{NAME="Stored Procedure Name"; VALUE="ODIN_INFA_SESSION_END"},
    @{NAME="Connection Information"; VALUE='Variable:$DBConnection_ODINAPP_SRC'},
    @{NAME="Call Text";             VALUE="ODIN_INFA_SESSION_END(`$`$SESSION_BATCH_KEY)"},
    @{NAME="Stored Procedure Type"; VALUE="Target Post Load"},
    @{NAME="Execution Order";       VALUE="1"},
    @{NAME="Tracing Level";         VALUE="Normal"},
    @{NAME="Subsecond Precision";   VALUE="6"},
    @{NAME="Output is Repeatable";  VALUE="Based On Input Order"},
    @{NAME="Output is Deterministic";VALUE="NO"}
)
foreach ($a in $spAttrsEnd) {
    $taEl = $doc.CreateElement("TABLEATTRIBUTE")
    $taEl.SetAttribute("NAME",$a.NAME)
    $taEl.SetAttribute("VALUE",$a.VALUE)
    $sessEndEl.AppendChild($taEl) | Out-Null
}

# ---- Reusable TRANSFORMATION: ODIN_INFA_SESSION_BEGIN ----
$sessBeginEl = $doc.CreateElement("TRANSFORMATION")
$sessBeginEl.SetAttribute("DESCRIPTION","")
$sessBeginEl.SetAttribute("NAME","ODIN_INFA_SESSION_BEGIN")
$sessBeginEl.SetAttribute("OBJECTVERSION","1")
$sessBeginEl.SetAttribute("REUSABLE","YES")
$sessBeginEl.SetAttribute("TYPE","Stored Procedure")
$sessBeginEl.SetAttribute("VERSIONNUMBER","5")
$folderEl.AppendChild($sessBeginEl) | Out-Null

$tfBegin = $doc.CreateElement("TRANSFORMFIELD")
$tfBegin.SetAttribute("DATATYPE","double")
$tfBegin.SetAttribute("DEFAULTVALUE","")
$tfBegin.SetAttribute("DESCRIPTION","")
$tfBegin.SetAttribute("NAME","SESS_BATCH_KEY")
$tfBegin.SetAttribute("PICTURETEXT","")
$tfBegin.SetAttribute("PORTTYPE","INPUT")
$tfBegin.SetAttribute("PRECISION","15")
$tfBegin.SetAttribute("SCALE","0")
$sessBeginEl.AppendChild($tfBegin) | Out-Null

$spAttrsBegin = @(
    @{NAME="Stored Procedure Name"; VALUE="ODIN_INFA_SESSION_BEGIN"},
    @{NAME="Connection Information"; VALUE='Variable:$DBConnection_ODINAPP_SRC'},
    @{NAME="Call Text";             VALUE="ODIN_INFA_SESSION_BEGIN(`$`$SESSION_BATCH_KEY)"},
    @{NAME="Stored Procedure Type"; VALUE="Source Pre Load"},
    @{NAME="Execution Order";       VALUE="1"},
    @{NAME="Tracing Level";         VALUE="Normal"},
    @{NAME="Subsecond Precision";   VALUE="6"},
    @{NAME="Output is Repeatable";  VALUE="Based On Input Order"},
    @{NAME="Output is Deterministic";VALUE="NO"}
)
foreach ($a in $spAttrsBegin) {
    $taEl = $doc.CreateElement("TABLEATTRIBUTE")
    $taEl.SetAttribute("NAME",$a.NAME)
    $taEl.SetAttribute("VALUE",$a.VALUE)
    $sessBeginEl.AppendChild($taEl) | Out-Null
}

# ---- MAPPING element ----
$mappingEl = $doc.CreateElement("MAPPING")
$mappingEl.SetAttribute("DESCRIPTION","")
$mappingEl.SetAttribute("ISVALID","YES")
$mappingEl.SetAttribute("NAME","m_PS_EMPLOYEE_DATA_RAW_FF")
$mappingEl.SetAttribute("OBJECTVERSION","1")
$mappingEl.SetAttribute("VERSIONNUMBER","1")
$folderEl.AppendChild($mappingEl) | Out-Null

# ---- Non-reusable TRANSFORMATION: exp_PASSTHROUGH ----
$expEl = $doc.CreateElement("TRANSFORMATION")
$expEl.SetAttribute("DESCRIPTION","")
$expEl.SetAttribute("NAME","exp_PASSTHROUGH")
$expEl.SetAttribute("OBJECTVERSION","1")
$expEl.SetAttribute("REUSABLE","NO")
$expEl.SetAttribute("TYPE","Expression")
$expEl.SetAttribute("VERSIONNUMBER","1")
$mappingEl.AppendChild($expEl) | Out-Null

# Passthrough INPUT/OUTPUT ports for exp_PASSTHROUGH
foreach ($c in $cols) {
    $tfEl2 = $doc.CreateElement("TRANSFORMFIELD")
    $tfEl2.SetAttribute("DATATYPE","string")
    $tfEl2.SetAttribute("DEFAULTVALUE","")
    $tfEl2.SetAttribute("DESCRIPTION","")
    $tfEl2.SetAttribute("EXPRESSION",$c.N)
    $tfEl2.SetAttribute("EXPRESSIONTYPE","GENERAL")
    $tfEl2.SetAttribute("NAME",$c.N)
    $tfEl2.SetAttribute("PICTURETEXT","")
    $tfEl2.SetAttribute("PORTTYPE","INPUT/OUTPUT")
    $tfEl2.SetAttribute("PRECISION",[string]$c.P)
    $tfEl2.SetAttribute("SCALE","0")
    $expEl.AppendChild($tfEl2) | Out-Null
}

# Derived OUTPUT ports for exp_PASSTHROUGH
foreach ($dp in $derivedPorts) {
    $tfEl2 = $doc.CreateElement("TRANSFORMFIELD")
    $tfEl2.SetAttribute("DATATYPE",$dp.DT)
    $tfEl2.SetAttribute("DEFAULTVALUE",$dp.DV)
    $tfEl2.SetAttribute("DESCRIPTION","")
    $tfEl2.SetAttribute("EXPRESSION",$dp.Expr)
    $tfEl2.SetAttribute("EXPRESSIONTYPE","GENERAL")
    $tfEl2.SetAttribute("NAME",$dp.N)
    $tfEl2.SetAttribute("PICTURETEXT","")
    $tfEl2.SetAttribute("PORTTYPE",$dp.PT)
    $tfEl2.SetAttribute("PRECISION",[string]$dp.P)
    $tfEl2.SetAttribute("SCALE",[string]$dp.Scale)
    $expEl.AppendChild($tfEl2) | Out-Null
}

# TABLEATTRIBUTE for exp_PASSTHROUGH
$taExpEl = $doc.CreateElement("TABLEATTRIBUTE")
$taExpEl.SetAttribute("NAME","Tracing Level")
$taExpEl.SetAttribute("VALUE","Normal")
$expEl.AppendChild($taExpEl) | Out-Null

# ---- Non-reusable TRANSFORMATION: SQ_ff_PSDimensionalData ----
$sqEl = $doc.CreateElement("TRANSFORMATION")
$sqEl.SetAttribute("DESCRIPTION","")
$sqEl.SetAttribute("NAME","SQ_ff_PSDimensionalData")
$sqEl.SetAttribute("OBJECTVERSION","1")
$sqEl.SetAttribute("REUSABLE","NO")
$sqEl.SetAttribute("TYPE","Source Qualifier")
$sqEl.SetAttribute("VERSIONNUMBER","1")
$mappingEl.AppendChild($sqEl) | Out-Null

foreach ($c in $cols) {
    $tfEl3 = $doc.CreateElement("TRANSFORMFIELD")
    $tfEl3.SetAttribute("DATATYPE","string")
    $tfEl3.SetAttribute("DEFAULTVALUE","")
    $tfEl3.SetAttribute("DESCRIPTION","")
    $tfEl3.SetAttribute("NAME",$c.N)
    $tfEl3.SetAttribute("PICTURETEXT","")
    $tfEl3.SetAttribute("PORTTYPE","INPUT/OUTPUT")
    $tfEl3.SetAttribute("PRECISION",[string]$c.P)
    $tfEl3.SetAttribute("SCALE","0")
    $sqEl.AppendChild($tfEl3) | Out-Null
}

$sqTableAttrs = @(
    @{NAME="Sql Query";                  VALUE=""},
    @{NAME="User Defined Join";          VALUE=""},
    @{NAME="Source Filter";              VALUE=""},
    @{NAME="Number Of Sorted Ports";     VALUE="0"},
    @{NAME="Tracing Level";              VALUE="Normal"},
    @{NAME="Select Distinct";            VALUE="NO"},
    @{NAME="Is Partitionable";           VALUE="NO"},
    @{NAME="Pre SQL";                    VALUE=""},
    @{NAME="Post SQL";                   VALUE=""},
    @{NAME="Output is deterministic";    VALUE="NO"},
    @{NAME="Output is repeatable";       VALUE="Never"}
)
foreach ($a in $sqTableAttrs) {
    $taEl2 = $doc.CreateElement("TABLEATTRIBUTE")
    $taEl2.SetAttribute("NAME",$a.NAME)
    $taEl2.SetAttribute("VALUE",$a.VALUE)
    $sqEl.AppendChild($taEl2) | Out-Null
}

# ---- INSTANCE elements ----
$instances = @(
    @{NAME="ff_PSDimensionalData";      TRANSFORMATION_NAME="ff_PSDimensionalData";      TRANSFORMATION_TYPE="Source Definition"; TYPE="SOURCE"; DBDNAME="PSDimensionalData20260601"},
    @{NAME="SQ_ff_PSDimensionalData";   TRANSFORMATION_NAME="SQ_ff_PSDimensionalData";   TRANSFORMATION_TYPE="Source Qualifier";  TYPE="TRANSFORMATION"},
    @{NAME="exp_PASSTHROUGH";           TRANSFORMATION_NAME="exp_PASSTHROUGH";           TRANSFORMATION_TYPE="Expression";        TYPE="TRANSFORMATION"},
    @{NAME="ODIN_PS_EMPLOYEE_DATA_RAW"; TRANSFORMATION_NAME="ODIN_PS_EMPLOYEE_DATA_RAW"; TRANSFORMATION_TYPE="Target Definition"; TYPE="TARGET"},
    @{NAME="ODIN_INFA_SESSION_BEGIN";   TRANSFORMATION_NAME="ODIN_INFA_SESSION_BEGIN";   TRANSFORMATION_TYPE="Stored Procedure";  TYPE="TRANSFORMATION"},
    @{NAME="ODIN_INFA_SESSION_END";     TRANSFORMATION_NAME="ODIN_INFA_SESSION_END";     TRANSFORMATION_TYPE="Stored Procedure";  TYPE="TRANSFORMATION"}
)
foreach ($inst in $instances) {
    $instEl = $doc.CreateElement("INSTANCE")
    $instEl.SetAttribute("NAME",$inst.NAME)
    if ($inst.Contains('DBDNAME') -and $inst.DBDNAME) { $instEl.SetAttribute("DBDNAME",$inst.DBDNAME) }
    $instEl.SetAttribute("TRANSFORMATION_NAME",$inst.TRANSFORMATION_NAME)
    $instEl.SetAttribute("TRANSFORMATION_TYPE",$inst.TRANSFORMATION_TYPE)
    $instEl.SetAttribute("TYPE",$inst.TYPE)
    $instEl.SetAttribute("DESCRIPTION","")
    $mappingEl.AppendChild($instEl) | Out-Null
}

# ---- CONNECTOR elements ----
# Helper to add a connector
function Add-Connector {
    param($parent, $doc, [string]$fromInst, [string]$fromInstType, [string]$fromFld,
                          [string]$toInst,   [string]$toInstType,   [string]$toFld)
    $connEl = $doc.CreateElement("CONNECTOR")
    $connEl.SetAttribute("FROMFIELD",$fromFld)
    $connEl.SetAttribute("FROMINSTANCE",$fromInst)
    $connEl.SetAttribute("FROMINSTANCETYPE",$fromInstType)
    $connEl.SetAttribute("TOFIELD",$toFld)
    $connEl.SetAttribute("TOINSTANCE",$toInst)
    $connEl.SetAttribute("TOINSTANCETYPE",$toInstType)
    $parent.AppendChild($connEl) | Out-Null
}

# Source -> SQ
foreach ($c in $cols) {
    Add-Connector $mappingEl $doc `
        "ff_PSDimensionalData" "Source Definition" $c.N `
        "SQ_ff_PSDimensionalData" "Source Qualifier" $c.N
}

# SQ -> exp_PASSTHROUGH
foreach ($c in $cols) {
    Add-Connector $mappingEl $doc `
        "SQ_ff_PSDimensionalData" "Source Qualifier" $c.N `
        "exp_PASSTHROUGH" "Expression" $c.N
}

# exp_PASSTHROUGH -> Target (passthrough cols)
foreach ($c in $cols) {
    Add-Connector $mappingEl $doc `
        "exp_PASSTHROUGH" "Expression" $c.N `
        "ODIN_PS_EMPLOYEE_DATA_RAW" "Target Definition" $c.N
}

# exp_PASSTHROUGH -> Target (derived cols, skip v_EMPL_TYPE which is LOCAL VARIABLE)
$derivedConnCols = @("BATCH_KEY","FILE_NAME","CREATED_TIMESTAMP","CREATED_BY",
                     "LAST_UPDATE_TIMESTAMP","LAST_UPDATE_BY","o_EMPL_STATUS","o_HR_STATUS")
foreach ($dcol in $derivedConnCols) {
    Add-Connector $mappingEl $doc `
        "exp_PASSTHROUGH" "Expression" $dcol `
        "ODIN_PS_EMPLOYEE_DATA_RAW" "Target Definition" $dcol
}

# ---- Save XML (no BOM) ----
$settings = New-Object System.Xml.XmlWriterSettings
$settings.Encoding    = New-Object System.Text.UTF8Encoding $false
$settings.Indent      = $true
$settings.IndentChars = "    "

$ms = New-Object System.IO.MemoryStream
$writer = [System.Xml.XmlWriter]::Create($ms, $settings)
$doc.Save($writer)
$writer.Flush()
$writer.Close()

$raw = [System.Text.Encoding]::UTF8.GetString($ms.ToArray())

# Inject DOCTYPE after XML declaration
$raw = $raw -replace '(<\?xml[^?]*\?>)', "`$1`n<!DOCTYPE POWERMART SYSTEM `"powrmart.dtd`">"

# Also fix the Call Text attributes that have literal $$ (they were escaped during SetAttribute)
# The $$ was stored correctly via SetAttribute; XmlWriter will encode & -> &amp; which is correct XML.
# We need the actual pmrep call text to contain $$ not escaped $$.
# The SetAttribute already stored $$ as literal text (no encoding needed for $).

$utf8NoBom = New-Object System.Text.UTF8Encoding $false
[System.IO.File]::WriteAllText($XmlOut, $raw, $utf8NoBom)

Write-Host "[SUCCESS] XML file written: $XmlOut" -ForegroundColor Green

# ---------------------------------------------------------------------------
# BUILD EXCEL
# ---------------------------------------------------------------------------
Write-Host "Building Excel design document..." -ForegroundColor Cyan

$excel = $null
$wb    = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible     = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Add()

    # Remove extra default sheets so we have exactly 1
    while ($wb.Sheets.Count -gt 1) {
        $wb.Sheets.Item($wb.Sheets.Count).Delete()
    }

    # Color constants
    $hdrBg   = 0x4472C4  # blue  (RGB 68,114,196) - note: Excel uses BGR so we convert below
    $hdrFg   = 0xFFFFFF  # white
    $titleFg = 0xC44444  # dark red/blue for title - will use standard blue

    # Excel uses BGR order for colors in interior.color
    # RGB(68,114,196) -> BGR = 196*65536 + 114*256 + 68 = 12861508 -> actually Excel takes RGB as long
    # Excel ColorIndex is separate; use .Color property which takes RGB as a long (R + G*256 + B*65536)
    $hdrBgExcel  = 68 + (114 * 256) + (196 * 65536)   # RGB(68,114,196)
    $hdrFgExcel  = 255 + (255 * 256) + (255 * 65536)  # white
    $titleBgExcel = 68 + (114 * 256) + (196 * 65536)  # same blue for title

    function Style-HeaderRow {
        param($ws, [int]$row, [int]$colCount)
        $range = $ws.Range($ws.Cells($row,1), $ws.Cells($row,$colCount))
        $range.Font.Bold    = $true
        $range.Font.Color   = $hdrFgExcel
        $range.Interior.Color = $hdrBgExcel
    }

    function AutoFit-Sheet {
        param($ws)
        $ws.Columns.AutoFit() | Out-Null
    }

    # -----------------------------------------------------------------------
    # Sheet 1 - Summary
    # -----------------------------------------------------------------------
    $ws1 = $wb.Sheets.Item(1)
    $ws1.Name = "Summary"

    # Title row: merged A1:B1
    $titleRange = $ws1.Range("A1:B1")
    $titleRange.Merge() | Out-Null
    $titleRange.Value2 = "Business Transformation Document"
    $titleRange.Font.Bold = $true
    $titleRange.Font.Size = 14
    $titleRange.Font.Color   = $hdrFgExcel
    $titleRange.Interior.Color = $hdrBgExcel

    # Header labels row 2
    $ws1.Cells(2,1).Value2 = "Label"
    $ws1.Cells(2,2).Value2 = "Value"
    Style-HeaderRow $ws1 2 2

    $newColsList = ($cols | Where-Object { $_.IsNew } | ForEach-Object { $_.N }) -join ", "

    $summaryData = @(
        @("Mapping Name",       "m_PS_EMPLOYEE_DATA_RAW_FF"),
        @("Object Type",        "mapping"),
        @("Folder",             "ODIN"),
        @("Repository",         "RepSvcDev"),
        @("Generated On",       (Get-Date -Format "yyyy-MM-dd HH:mm:ss")),
        @("",""),
        @("Sources",            "1"),
        @("Targets",            "1"),
        @("Transformations",    "2 (exp_PASSTHROUGH, SQ_ff_PSDimensionalData)"),
        @("Source Type",        "Flat File (CSV)"),
        @("Source File",        "PSDimensionalData20260601.csv"),
        @("New Columns Added",  $newColsList)
    )

    $row = 3
    foreach ($item in $summaryData) {
        $ws1.Cells($row,1).Value2 = $item[0]
        $ws1.Cells($row,1).Font.Bold = $true
        $ws1.Cells($row,2).Value2 = $item[1]
        $row++
    }
    AutoFit-Sheet $ws1

    # -----------------------------------------------------------------------
    # Sheet 2 - Source Definitions
    # -----------------------------------------------------------------------
    $ws2 = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
    $ws2.Name = "Source Definitions"

    $ws2.Cells(1,1).Value2 = "Source Name"
    $ws2.Cells(1,2).Value2 = "DB Type"
    $ws2.Cells(1,3).Value2 = "Column Name"
    $ws2.Cells(1,4).Value2 = "Data Type"
    $ws2.Cells(1,5).Value2 = "Precision"
    $ws2.Cells(1,6).Value2 = "Is New Column"
    Style-HeaderRow $ws2 1 6

    $row = 2
    foreach ($c in $cols) {
        $ws2.Cells($row,1).Value2 = "ff_PSDimensionalData"
        $ws2.Cells($row,2).Value2 = "Flat File"
        $ws2.Cells($row,3).Value2 = $c.N
        $ws2.Cells($row,4).Value2 = "string"
        $ws2.Cells($row,5).Value2 = [double]$c.P
        $ws2.Cells($row,6).Value2 = if ($c.IsNew) { "YES" } else { "NO" }
        $row++
    }
    AutoFit-Sheet $ws2

    # -----------------------------------------------------------------------
    # Sheet 3 - Target Definitions
    # -----------------------------------------------------------------------
    $ws3 = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
    $ws3.Name = "Target Definitions"

    $ws3.Cells(1,1).Value2 = "Target Name"
    $ws3.Cells(1,2).Value2 = "DB Type"
    $ws3.Cells(1,3).Value2 = "Column Name"
    $ws3.Cells(1,4).Value2 = "Data Type"
    $ws3.Cells(1,5).Value2 = "Precision"
    Style-HeaderRow $ws3 1 5

    $row = 2
    foreach ($c in $cols) {
        $ws3.Cells($row,1).Value2 = "ODIN_PS_EMPLOYEE_DATA_RAW"
        $ws3.Cells($row,2).Value2 = "Oracle"
        $ws3.Cells($row,3).Value2 = $c.N
        $ws3.Cells($row,4).Value2 = "nstring"
        $ws3.Cells($row,5).Value2 = [double]$c.P
        $row++
    }
    # Derived target columns
    foreach ($d in $derivedTargetCols) {
        $ws3.Cells($row,1).Value2 = "ODIN_PS_EMPLOYEE_DATA_RAW"
        $ws3.Cells($row,2).Value2 = "Oracle"
        $ws3.Cells($row,3).Value2 = $d.N
        $ws3.Cells($row,4).Value2 = $d.DT
        $ws3.Cells($row,5).Value2 = [double]$d.P
        $row++
    }
    AutoFit-Sheet $ws3

    # -----------------------------------------------------------------------
    # Sheet 4 - Transformations
    # -----------------------------------------------------------------------
    $ws4 = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
    $ws4.Name = "Transformations"

    $ws4.Cells(1,1).Value2 = "Transformation Name"
    $ws4.Cells(1,2).Value2 = "Type"
    $ws4.Cells(1,3).Value2 = "Reusable"
    $ws4.Cells(1,4).Value2 = "Field Name"
    $ws4.Cells(1,5).Value2 = "Data Type"
    $ws4.Cells(1,6).Value2 = "Precision"
    $ws4.Cells(1,7).Value2 = "Port Type"
    $ws4.Cells(1,8).Value2 = "Expression/Logic"
    Style-HeaderRow $ws4 1 8

    $row = 2
    # exp_PASSTHROUGH - passthrough cols
    foreach ($c in $cols) {
        $ws4.Cells($row,1).Value2 = "exp_PASSTHROUGH"
        $ws4.Cells($row,2).Value2 = "Expression"
        $ws4.Cells($row,3).Value2 = "NO"
        $ws4.Cells($row,4).Value2 = $c.N
        $ws4.Cells($row,5).Value2 = "string"
        $ws4.Cells($row,6).Value2 = [double]$c.P
        $ws4.Cells($row,7).Value2 = "INPUT/OUTPUT"
        $ws4.Cells($row,8).Value2 = $c.N
        $row++
    }
    # exp_PASSTHROUGH - derived ports
    foreach ($dp in $derivedPorts) {
        $ws4.Cells($row,1).Value2 = "exp_PASSTHROUGH"
        $ws4.Cells($row,2).Value2 = "Expression"
        $ws4.Cells($row,3).Value2 = "NO"
        $ws4.Cells($row,4).Value2 = $dp.N
        $ws4.Cells($row,5).Value2 = $dp.DT
        $ws4.Cells($row,6).Value2 = [double]$dp.P
        $ws4.Cells($row,7).Value2 = $dp.PT
        # Decode &apos; back to single quotes for display
        $exprDisplay = $dp.Expr -replace "&apos;","'" -replace "&amp;","&"
        $ws4.Cells($row,8).Value2 = $exprDisplay
        $row++
    }
    # SQ_ff_PSDimensionalData - all cols
    foreach ($c in $cols) {
        $ws4.Cells($row,1).Value2 = "SQ_ff_PSDimensionalData"
        $ws4.Cells($row,2).Value2 = "Source Qualifier"
        $ws4.Cells($row,3).Value2 = "NO"
        $ws4.Cells($row,4).Value2 = $c.N
        $ws4.Cells($row,5).Value2 = "string"
        $ws4.Cells($row,6).Value2 = [double]$c.P
        $ws4.Cells($row,7).Value2 = "INPUT/OUTPUT"
        $ws4.Cells($row,8).Value2 = ""
        $row++
    }
    AutoFit-Sheet $ws4

    # -----------------------------------------------------------------------
    # Sheet 5 - Instances
    # -----------------------------------------------------------------------
    $ws5 = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
    $ws5.Name = "Instances"

    $ws5.Cells(1,1).Value2 = "Instance Name"
    $ws5.Cells(1,2).Value2 = "Transformation Name"
    $ws5.Cells(1,3).Value2 = "Transformation Type"
    $ws5.Cells(1,4).Value2 = "Type"
    Style-HeaderRow $ws5 1 4

    $row = 2
    foreach ($inst in $instances) {
        $ws5.Cells($row,1).Value2 = $inst.NAME
        $ws5.Cells($row,2).Value2 = $inst.TRANSFORMATION_NAME
        $ws5.Cells($row,3).Value2 = $inst.TRANSFORMATION_TYPE
        $ws5.Cells($row,4).Value2 = $inst.TYPE
        $row++
    }
    AutoFit-Sheet $ws5

    # -----------------------------------------------------------------------
    # Sheet 6 - Data Flow
    # -----------------------------------------------------------------------
    $ws6 = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
    $ws6.Name = "Data Flow"

    $ws6.Cells(1,1).Value2 = "From Instance"
    $ws6.Cells(1,2).Value2 = "From Field"
    $ws6.Cells(1,3).Value2 = "To Instance"
    $ws6.Cells(1,4).Value2 = "To Field"
    Style-HeaderRow $ws6 1 4

    $row = 2
    # Source -> SQ
    foreach ($c in $cols) {
        $ws6.Cells($row,1).Value2 = "ff_PSDimensionalData"
        $ws6.Cells($row,2).Value2 = $c.N
        $ws6.Cells($row,3).Value2 = "SQ_ff_PSDimensionalData"
        $ws6.Cells($row,4).Value2 = $c.N
        $row++
    }
    # SQ -> exp
    foreach ($c in $cols) {
        $ws6.Cells($row,1).Value2 = "SQ_ff_PSDimensionalData"
        $ws6.Cells($row,2).Value2 = $c.N
        $ws6.Cells($row,3).Value2 = "exp_PASSTHROUGH"
        $ws6.Cells($row,4).Value2 = $c.N
        $row++
    }
    # exp -> target (passthrough)
    foreach ($c in $cols) {
        $ws6.Cells($row,1).Value2 = "exp_PASSTHROUGH"
        $ws6.Cells($row,2).Value2 = $c.N
        $ws6.Cells($row,3).Value2 = "ODIN_PS_EMPLOYEE_DATA_RAW"
        $ws6.Cells($row,4).Value2 = $c.N
        $row++
    }
    # exp -> target (derived)
    foreach ($dcol in $derivedConnCols) {
        $ws6.Cells($row,1).Value2 = "exp_PASSTHROUGH"
        $ws6.Cells($row,2).Value2 = $dcol
        $ws6.Cells($row,3).Value2 = "ODIN_PS_EMPLOYEE_DATA_RAW"
        $ws6.Cells($row,4).Value2 = $dcol
        $row++
    }
    AutoFit-Sheet $ws6

    # -----------------------------------------------------------------------
    # Sheet 7 - SQL Queries
    # -----------------------------------------------------------------------
    $ws7 = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
    $ws7.Name = "SQL Queries"

    $ws7.Cells(1,1).Value2 = "Transformation Name"
    $ws7.Cells(1,2).Value2 = "Attribute"
    $ws7.Cells(1,3).Value2 = "Value"
    Style-HeaderRow $ws7 1 3

    $ws7.Cells(2,1).Value2 = "SQ_ff_PSDimensionalData"
    $ws7.Cells(2,2).Value2 = "Source Filter"
    $ws7.Cells(2,3).Value2 = ""
    AutoFit-Sheet $ws7

    # ---- Save workbook ----
    $wb.SaveAs($XlsxOut, 51)  # 51 = xlOpenXMLWorkbook
    $wb.Close($false)
    Write-Host "[SUCCESS] Excel file written: $XlsxOut" -ForegroundColor Green

} finally {
    if ($wb -ne $null)    { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)    | Out-Null } catch {} }
    if ($excel -ne $null) {
        $excel.Quit()
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

Write-Host ""
Write-Host "=== Generation Complete ===" -ForegroundColor Cyan
Write-Host "[SUCCESS] XML  : $XmlOut"    -ForegroundColor Green
Write-Host "[SUCCESS] Excel: $XlsxOut"   -ForegroundColor Green
