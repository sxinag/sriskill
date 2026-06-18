# build_cai_iam_user_stage_raw.ps1
# Builds s_m_CAI_IAM_USER_STAGE_RAW.xml
# Source : FF_PSDimensionalData (FLAT FILE, 69 CSV columns)
# Target : CAI_IAM_EMP_USER_STAGE (Oracle, ODINAPP)
# Mapping: m_CAI_IAM_USER_STAGE_RAW
# Session: s_m_CAI_IAM_USER_STAGE_RAW (copied from s_m_DIM_AUCTION_HUB_RAW)

$outDir = "C:\users\sxinaganti\claud_infa\temp\infa_exports"
$outXml = Join-Path $outDir "s_m_CAI_IAM_USER_STAGE_RAW_TEST.xml"
$refXml = Join-Path $outDir "s_m_DIM_AUCTION_HUB_RAW.xml"
[xml]$ref = [System.IO.File]::ReadAllText($refXml, [System.Text.Encoding]::UTF8)
$refFolder = $ref.POWERMART.REPOSITORY.FOLDER
$refSess   = $refFolder.SESSION

# -------------------------------------------------------------------------
# 69 CSV columns — [Name, CsvPrec, OraType, OraPrec, OraScale]
# CsvPrec = string precision in flat file source
# OraType/Prec/Scale = Oracle target column types from CAI_IAM_USER_STAGE_FF.sql
# -------------------------------------------------------------------------
$cols = @(
    @("EMPLID",             50,  "nvarchar2", 50,  0),
    @("NAME",              500,  "nvarchar2",500,  0),
    @("LAST_NAME",          50,  "nvarchar2", 50,  0),
    @("FIRST_NAME",         50,  "nvarchar2", 50,  0),
    @("MIDDLE_NAME",        50,  "nvarchar2", 50,  0),
    @("PREFERRED_NAME",    500,  "nvarchar2",500,  0),
    @("CEH_PRF_LAST_NAME",  50,  "nvarchar2", 50,  0),
    @("PREF_FIRST_NAME",    50,  "nvarchar2", 50,  0),
    @("EMAIL_ADDR",        500,  "nvarchar2",500,  0),
    @("NAME_SUFFIX",        50,  "nvarchar2", 50,  0),
    @("HIRE_DT",            50,  "nvarchar2", 50,  0),
    @("REHIRE_DT",          50,  "nvarchar2", 50,  0),
    @("SERVICE_DT",         50,  "nvarchar2", 50,  0),
    @("CMPNY_SENIORITY_DT", 50,  "nvarchar2", 50,  0),
    @("TERMINATION_DT",     50,  "nvarchar2", 50,  0),
    @("LAST_DATE_WORKED",   50,  "nvarchar2", 50,  0),
    @("HR_STATUS",          50,  "nvarchar2", 50,  0),
    @("SUPERVISOR_ID",      50,  "nvarchar2", 50,  0),
    @("JOBCODE",            50,  "nvarchar2", 50,  0),
    @("DESCR",             500,  "nvarchar2",500,  0),
    @("EEO1CODE",           50,  "nvarchar2", 50,  0),
    @("REG_TEMP",           50,  "nvarchar2", 50,  0),
    @("FULL_PART_TIME",     50,  "nvarchar2", 50,  0),
    @("COMPANY",            50,  "nvarchar2", 50,  0),
    @("DEPTID",             50,  "nvarchar2", 50,  0),
    @("DESCR_DEPT",        500,  "nvarchar2",500,  0),
    @("LOCATION",           50,  "nvarchar2", 50,  0),
    @("LOCATION_DESCR",    500,  "nvarchar2",500,  0),
    @("ADDRESS1",          500,  "nvarchar2",500,  0),
    @("ADDRESS2",          500,  "nvarchar2",500,  0),
    @("ADDRESS3",          500,  "nvarchar2",500,  0),
    @("CITY",               50,  "nvarchar2", 50,  0),
    @("STATE",              50,  "nvarchar2", 50,  0),
    @("COUNTY",             50,  "nvarchar2", 50,  0),
    @("POSTAL",             50,  "nvarchar2", 50,  0),
    @("COUNTRY",            50,  "nvarchar2", 50,  0),
    @("MANAGER_LEVEL",      50,  "nvarchar2", 50,  0),
    @("MANAGER_LEVEL_DESC",500,  "nvarchar2",500,  0),
    @("CEH_SUBDIVISION",    50,  "nvarchar2", 50,  0),
    @("CEH_SUBDIVISN_DESC",500,  "nvarchar2",500,  0),
    @("BUILDING",           50,  "nvarchar2", 50,  0),
    @("DESCR1",            500,  "nvarchar2",500,  0),
    @("COUNTRY_CODE",       50,  "nvarchar2", 50,  0),
    @("LANG_CD",            50,  "nvarchar2", 50,  0),
    @("PER_ORG",            50,  "nvarchar2", 50,  0),
    @("ELIG_CONFIG1",       50,  "nvarchar2", 50,  0),
    @("ELIG_CONFIG6",       50,  "nvarchar2", 50,  0),
    @("CEH_BUS_ENTITY",     50,  "nvarchar2", 50,  0),
    @("BUSINESS_UNIT",      50,  "nvarchar2", 50,  0),
    @("DESCR2",            500,  "nvarchar2",500,  0),
    @("EMPL_STATUS",        50,  "nvarchar2", 50,  0),
    @("JOB_INDICATOR",      50,  "nvarchar2", 50,  0),
    @("UNION_CD",           50,  "nvarchar2", 50,  0),
    @("CEH_HR_COREPILLAR", 500,  "nvarchar2",500,  0),
    @("CEH_HR_CAIDIVISION",500,  "nvarchar2",500,  0),
    @("CEH_HR_CAIBRAND",   500,  "nvarchar2",500,  0),
    @("CEH_HR_CAIFUNCTION",500,  "nvarchar2",500,  0),
    @("CEH_HR_CAIREPGROUP",500,  "nvarchar2",500,  0),
    @("LASTUPDDTTM",        50,  "nvarchar2", 50,  0),
    @("TYPE_CHECKING",      50,  "nvarchar2", 50,  0),
    @("EMPL_TYPE",          50,  "nvarchar2", 50,  0),
    @("JOB_ENTRY_DT",      125,  "nvarchar2",125,  0),
    @("LOGIN",              50,  "nvarchar2", 50,  0),
    @("START_DATE",         50,  "nvarchar2", 50,  0),
    @("END_DATE",           50,  "nvarchar2", 50,  0),
    @("SRC_KEY",            50,  "number(p,s)", 19, 0),
    @("IAM_WORKERSTATUS",   50,  "nvarchar2", 50,  0),
    @("IAM_EMPL_STATUS",    50,  "nvarchar2", 50,  0),
    @("IAM_EMPL_TYPE",      50,  "nvarchar2", 50,  0)
)

$sb = [System.Text.StringBuilder]::new(300000)
function A($s) { [void]$sb.AppendLine($s) }

# =========================================================================
# XML Header
# =========================================================================
A '<?xml version="1.0" encoding="UTF-8"?>'
A '<!-- Informatica proprietary -->'
A '<!DOCTYPE POWERMART SYSTEM "powrmart.dtd">'
A '<POWERMART CREATION_DATE="06/03/2026 00:00:00" REPOSITORY_VERSION="189.98">'
A '<REPOSITORY NAME="RepSvcDev" VERSION="189" CODEPAGE="UTF-8" DATABASETYPE="Oracle">'
A '<FOLDER NAME="ODIN" GROUP="" OWNER="Administrator" SHARED="NOTSHARED" DESCRIPTION="" PERMISSIONS="rwx---r--" UUID="">'

# =========================================================================
# SOURCE: FF_PSDimensionalData  (FLAT FILE — 69 CSV columns)
# =========================================================================
A '    <SOURCE BUSINESSNAME="" DATABASETYPE="FLAT FILE" DBDNAME="PSDimensionalData20260601" DESCRIPTION="" NAME="FF_PSDimensionalData" OBJECTVERSION="1" OWNERNAME="" VERSIONNUMBER="1">'
A '        <FLATFILE CODEPAGE="MS1252" CONSECDELIMITERSASONE="NO" DELIMITED="YES" DELIMITERS="," ESCAPE_CHARACTER="" KEEPESCAPECHAR="NO" LINESEQUENTIAL="NO" MULTIDELIMITERSASAND="NO" NULLCHARTYPE="ASCII" NULL_CHARACTER="*" PADBYTES="1" QUOTE_CHARACTER="DOUBLE" REPEATABLE="NO" ROWDELIMITER="0" SKIPROWS="1" STRIPTRAILINGBLANKS="YES" />'
$idx = 1
foreach ($c in $cols) {
    $n = $c[0]; $p = $c[1]
    A ("    <SOURCEFIELD BUSINESSNAME=`"`" DATATYPE=`"string`" DESCRIPTION=`"`" FIELDNUMBER=`"$idx`" FIELDPROPERTY=`"0`" FIELDTYPE=`"ELEMITEM`" HIDDEN=`"NO`" KEYTYPE=`"NOT A KEY`" LENGTH=`"0`" LEVEL=`"0`" NAME=`"$n`" NULLABLE=`"NULL`" OCCURS=`"0`" OFFSET=`"0`" PHYSICALLENGTH=`"$p`" PHYSICALOFFSET=`"0`" PICTURETEXT=`"`" PRECISION=`"$p`" SCALE=`"0`" USAGE_FLAGS=`"`" />")
    $idx++
}
A '    </SOURCE>'

# =========================================================================
# TARGET: CAI_IAM_EMP_USER_STAGE  (Oracle, ODINAPPADM)
# =========================================================================
A '    <TARGET BUSINESSNAME="" CONSTRAINT="" DATABASETYPE="Oracle" DESCRIPTION="" NAME="CAI_IAM_EMP_USER_STAGE" OBJECTVERSION="1" TABLEOPTIONS="" VERSIONNUMBER="1">'
$idx = 1
foreach ($c in $cols) {
    $n = $c[0]; $dt = $c[2]; $p = $c[3]; $s = $c[4]
    A ("    <TARGETFIELD BUSINESSNAME=`"`" DATATYPE=`"$dt`" DESCRIPTION=`"`" FIELDNUMBER=`"$idx`" KEYTYPE=`"NOT A KEY`" NAME=`"$n`" NULLABLE=`"NULL`" PICTURETEXT=`"`" PRECISION=`"$p`" SCALE=`"$s`"/>")
    $idx++
}
A '    </TARGET>'

# =========================================================================
# STORED PROCEDURES (copied from reference — INFA_SESSION_BEGIN/END)
# =========================================================================
A '    <TRANSFORMATION DESCRIPTION="" NAME="ODIN_INFA_SESSION_END" OBJECTVERSION="1" REUSABLE="YES" TYPE="Stored Procedure" VERSIONNUMBER="5">'
A '        <TRANSFORMFIELD DATATYPE="double" DEFAULTVALUE="" DESCRIPTION="" NAME="SESS_BATCH_KEY" PICTURETEXT="" PORTTYPE="INPUT" PRECISION="15" SCALE="0"/>'
A '        <TABLEATTRIBUTE NAME="Stored Procedure Name" VALUE="ODIN_INFA_SESSION_END"/>'
A '        <TABLEATTRIBUTE NAME="Connection Information" VALUE="Variable:$DBConnection_ODINAPP_SRC"/>'
A '        <TABLEATTRIBUTE NAME="Call Text" VALUE="ODIN_INFA_SESSION_END($$SESSION_BATCH_KEY)"/>'
A '        <TABLEATTRIBUTE NAME="Stored Procedure Type" VALUE="Target Post Load"/>'
A '        <TABLEATTRIBUTE NAME="Execution Order" VALUE="1"/>'
A '        <TABLEATTRIBUTE NAME="Tracing Level" VALUE="Normal"/>'
A '        <TABLEATTRIBUTE NAME="Subsecond Precision" VALUE="6"/>'
A '        <TABLEATTRIBUTE NAME="Output is Repeatable" VALUE="Based On Input Order"/>'
A '        <TABLEATTRIBUTE NAME="Output is Deterministic" VALUE="NO"/>'
A '    </TRANSFORMATION>'
A '    <TRANSFORMATION DESCRIPTION="" NAME="ODIN_INFA_SESSION_BEGIN" OBJECTVERSION="1" REUSABLE="YES" TYPE="Stored Procedure" VERSIONNUMBER="5">'
A '        <TRANSFORMFIELD DATATYPE="double" DEFAULTVALUE="" DESCRIPTION="" NAME="SESS_BATCH_KEY" PICTURETEXT="" PORTTYPE="INPUT" PRECISION="15" SCALE="0"/>'
A '        <TABLEATTRIBUTE NAME="Stored Procedure Name" VALUE="ODIN_INFA_SESSION_BEGIN"/>'
A '        <TABLEATTRIBUTE NAME="Connection Information" VALUE="Variable:$DBConnection_ODINAPP_SRC"/>'
A '        <TABLEATTRIBUTE NAME="Call Text" VALUE="ODIN_INFA_SESSION_BEGIN($$SESSION_BATCH_KEY)"/>'
A '        <TABLEATTRIBUTE NAME="Stored Procedure Type" VALUE="Source Pre Load"/>'
A '        <TABLEATTRIBUTE NAME="Execution Order" VALUE="1"/>'
A '        <TABLEATTRIBUTE NAME="Tracing Level" VALUE="Normal"/>'
A '        <TABLEATTRIBUTE NAME="Subsecond Precision" VALUE="6"/>'
A '        <TABLEATTRIBUTE NAME="Output is Repeatable" VALUE="Based On Input Order"/>'
A '        <TABLEATTRIBUTE NAME="Output is Deterministic" VALUE="NO"/>'
A '    </TRANSFORMATION>'

# =========================================================================
# CONFIG (copied from reference)
# =========================================================================
A '    <CONFIG DESCRIPTION="Default session configuration object" ISDEFAULT="YES" NAME="default_session_config" VERSIONNUMBER="5">'
foreach ($attr in $refFolder.CONFIG.ATTRIBUTE) {
    $val = [System.Security.SecurityElement]::Escape($attr.VALUE)
    A "        <ATTRIBUTE NAME=`"$($attr.NAME)`" VALUE=`"$val`"/>"
}
A '    </CONFIG>'

# =========================================================================
# MAPPING: m_CAI_IAM_USER_STAGE_RAW
# =========================================================================
A '    <MAPPING DESCRIPTION="" ISVALID="YES" NAME="m_CAI_IAM_USER_STAGE_RAW" OBJECTVERSION="1" VERSIONNUMBER="1">'

# ---- exp_PASSTHROUGH (simple passthrough of all 69 columns) --------
A '        <TRANSFORMATION DESCRIPTION="" NAME="exp_PASSTHROUGH" OBJECTVERSION="1" REUSABLE="NO" TYPE="Expression" VERSIONNUMBER="1">'
foreach ($c in $cols) {
    $n = $c[0]; $p = $c[1]
    A "            <TRANSFORMFIELD DATATYPE=`"string`" DEFAULTVALUE=`"`" DESCRIPTION=`"`" EXPRESSION=`"$n`" EXPRESSIONTYPE=`"GENERAL`" NAME=`"$n`" PICTURETEXT=`"`" PORTTYPE=`"INPUT/OUTPUT`" PRECISION=`"$p`" SCALE=`"0`" />"
}
A '            <TABLEATTRIBUTE NAME="Tracing Level" VALUE="Normal" />'
A '        </TRANSFORMATION>'

# ---- SQ_PSDimensionalData_FF (Flat File Source Qualifier) ----------
A '        <TRANSFORMATION DESCRIPTION="" NAME="SQ_PSDimensionalData_FF" OBJECTVERSION="1" REUSABLE="NO" TYPE="Source Qualifier" VERSIONNUMBER="1">'
foreach ($c in $cols) {
    $n = $c[0]; $p = $c[1]
    A "            <TRANSFORMFIELD DATATYPE=`"string`" DEFAULTVALUE=`"`" DESCRIPTION=`"`" NAME=`"$n`" PICTURETEXT=`"`" PORTTYPE=`"INPUT/OUTPUT`" PRECISION=`"$p`" SCALE=`"0`" />"
}
A '            <TABLEATTRIBUTE NAME="Sql Query" VALUE="" />'
A '            <TABLEATTRIBUTE NAME="User Defined Join" VALUE="" />'
A '            <TABLEATTRIBUTE NAME="Source Filter" VALUE="" />'
A '            <TABLEATTRIBUTE NAME="Number Of Sorted Ports" VALUE="0" />'
A '            <TABLEATTRIBUTE NAME="Tracing Level" VALUE="Normal" />'
A '            <TABLEATTRIBUTE NAME="Select Distinct" VALUE="NO" />'
A '            <TABLEATTRIBUTE NAME="Is Partitionable" VALUE="NO" />'
A '            <TABLEATTRIBUTE NAME="Pre SQL" VALUE="" />'
A '            <TABLEATTRIBUTE NAME="Post SQL" VALUE="" />'
A '            <TABLEATTRIBUTE NAME="Output is deterministic" VALUE="NO" />'
A '            <TABLEATTRIBUTE NAME="Output is repeatable" VALUE="Never" />'
A '        </TRANSFORMATION>'

# ---- INSTANCES -----
A '        <INSTANCE DBDNAME="PSDimensionalData20260601" DESCRIPTION="" NAME="FF_PSDimensionalData" TRANSFORMATION_NAME="FF_PSDimensionalData" TRANSFORMATION_TYPE="Source Definition" TYPE="SOURCE" />'
A '        <INSTANCE DESCRIPTION="" NAME="CAI_IAM_EMP_USER_STAGE" TRANSFORMATION_NAME="CAI_IAM_EMP_USER_STAGE" TRANSFORMATION_TYPE="Target Definition" TYPE="TARGET" />'
A '        <INSTANCE DESCRIPTION="" NAME="exp_PASSTHROUGH" REUSABLE="NO" TRANSFORMATION_NAME="exp_PASSTHROUGH" TRANSFORMATION_TYPE="Expression" TYPE="TRANSFORMATION" />'
A '        <INSTANCE DESCRIPTION="" NAME="SQ_PSDimensionalData_FF" REUSABLE="NO" TRANSFORMATION_NAME="SQ_PSDimensionalData_FF" TRANSFORMATION_TYPE="Source Qualifier" TYPE="TRANSFORMATION">'
A '            <ASSOCIATED_SOURCE_INSTANCE NAME="FF_PSDimensionalData" />'
A '        </INSTANCE>'
A '        <INSTANCE DESCRIPTION="" NAME="ODIN_INFA_SESSION_BEGIN" REUSABLE="YES" TRANSFORMATION_NAME="ODIN_INFA_SESSION_BEGIN" TRANSFORMATION_TYPE="Stored Procedure" TYPE="TRANSFORMATION" />'
A '        <INSTANCE DESCRIPTION="" NAME="ODIN_INFA_SESSION_END" REUSABLE="YES" TRANSFORMATION_NAME="ODIN_INFA_SESSION_END" TRANSFORMATION_TYPE="Stored Procedure" TYPE="TRANSFORMATION" />'

# ---- CONNECTORS ----
# FF source -> SQ
foreach ($c in $cols) {
    $n = $c[0]
    A "        <CONNECTOR FROMFIELD=`"$n`" FROMINSTANCE=`"FF_PSDimensionalData`" FROMINSTANCETYPE=`"Source Definition`" TOFIELD=`"$n`" TOINSTANCE=`"SQ_PSDimensionalData_FF`" TOINSTANCETYPE=`"Source Qualifier`" />"
}
# SQ -> exp_PASSTHROUGH
foreach ($c in $cols) {
    $n = $c[0]
    A "        <CONNECTOR FROMFIELD=`"$n`" FROMINSTANCE=`"SQ_PSDimensionalData_FF`" FROMINSTANCETYPE=`"Source Qualifier`" TOFIELD=`"$n`" TOINSTANCE=`"exp_PASSTHROUGH`" TOINSTANCETYPE=`"Expression`" />"
}
# exp_PASSTHROUGH -> target (all 69 columns, direct 1-to-1)
foreach ($c in $cols) {
    $n = $c[0]
    A "        <CONNECTOR FROMFIELD=`"$n`" FROMINSTANCE=`"exp_PASSTHROUGH`" FROMINSTANCETYPE=`"Expression`" TOFIELD=`"$n`" TOINSTANCE=`"CAI_IAM_EMP_USER_STAGE`" TOINSTANCETYPE=`"Target Definition`" />"
}

# ---- TARGETLOADORDER ----
A '        <TARGETLOADORDER ORDER="1" TARGETINSTANCE="CAI_IAM_EMP_USER_STAGE" />'

# ---- MAPPINGVARIABLE (7 vars from reference s_m_DIM_AUCTION_HUB_RAW.xml) ----
A '        <MAPPINGVARIABLE DATATYPE="string"  DEFAULTVALUE="" DESCRIPTION="" ISEXPRESSIONVARIABLE="NO" ISPARAM="YES" NAME="$$LOGICAL_END_DATE"   PRECISION="1000" SCALE="0" USERDEFINED="YES" />'
A '        <MAPPINGVARIABLE DATATYPE="string"  DEFAULTVALUE="" DESCRIPTION="" ISEXPRESSIONVARIABLE="NO" ISPARAM="YES" NAME="$$LOGICAL_START_DATE" PRECISION="1000" SCALE="0" USERDEFINED="YES" />'
A '        <MAPPINGVARIABLE DATATYPE="string"  DEFAULTVALUE="" DESCRIPTION="" ISEXPRESSIONVARIABLE="NO" ISPARAM="YES" NAME="$$SCHEMA_NAME"        PRECISION="100"  SCALE="0" USERDEFINED="YES" />'
A '        <MAPPINGVARIABLE DATATYPE="decimal" DEFAULTVALUE="" DESCRIPTION="" ISEXPRESSIONVARIABLE="NO" ISPARAM="YES" NAME="$$SESSION_BATCH_KEY"  PRECISION="19"   SCALE="0" USERDEFINED="YES" />'
A '        <MAPPINGVARIABLE DATATYPE="decimal" DEFAULTVALUE="" DESCRIPTION="" ISEXPRESSIONVARIABLE="NO" ISPARAM="YES" NAME="$$SOURCE_BATCH_KEY"   PRECISION="19"   SCALE="0" USERDEFINED="YES" />'
A '        <MAPPINGVARIABLE DATATYPE="string"  DEFAULTVALUE="" DESCRIPTION="" ISEXPRESSIONVARIABLE="NO" ISPARAM="YES" NAME="$$SRC_TBL_NAME"       PRECISION="100"  SCALE="0" USERDEFINED="YES" />'
A '        <MAPPINGVARIABLE DATATYPE="decimal" DEFAULTVALUE="" DESCRIPTION="" ISEXPRESSIONVARIABLE="NO" ISPARAM="YES" NAME="$$SOURCE_SYSTEM_KEY"  PRECISION="19"   SCALE="0" USERDEFINED="YES" />'
A '        <ERPINFO />'
A '    </MAPPING>'

# =========================================================================
# SESSION: s_m_CAI_IAM_USER_STAGE_RAW (copied from s_m_DIM_AUCTION_HUB_RAW)
# =========================================================================
A '    <SESSION DESCRIPTION="" ISVALID="YES" MAPPINGNAME="m_CAI_IAM_USER_STAGE_RAW" NAME="s_m_CAI_IAM_USER_STAGE_RAW_TEST" REUSABLE="YES" SORTORDER="Binary" VERSIONNUMBER="1">'

# SESSTRANSFORMATIONINST
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="YES" PARTITIONTYPE="PASS THROUGH" PIPELINE="1" SINSTANCENAME="CAI_IAM_EMP_USER_STAGE" STAGE="1" TRANSFORMATIONNAME="CAI_IAM_EMP_USER_STAGE" TRANSFORMATIONTYPE="Target Definition"/>'
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="NO" PIPELINE="0" SINSTANCENAME="ODIN_INFA_SESSION_END" STAGE="0" TRANSFORMATIONNAME="ODIN_INFA_SESSION_END" TRANSFORMATIONTYPE="Stored Procedure"/>'
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="NO" PIPELINE="0" SINSTANCENAME="ODIN_INFA_SESSION_BEGIN" STAGE="0" TRANSFORMATIONNAME="ODIN_INFA_SESSION_BEGIN" TRANSFORMATIONTYPE="Stored Procedure"/>'
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="NO" PIPELINE="0" SINSTANCENAME="FF_PSDimensionalData" STAGE="0" TRANSFORMATIONNAME="FF_PSDimensionalData" TRANSFORMATIONTYPE="Source Definition"/>'
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="YES" PARTITIONTYPE="PASS THROUGH" PIPELINE="1" SINSTANCENAME="SQ_PSDimensionalData_FF" STAGE="1" TRANSFORMATIONNAME="SQ_PSDimensionalData_FF" TRANSFORMATIONTYPE="Source Qualifier"/>'
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="NO" PIPELINE="1" SINSTANCENAME="exp_PASSTHROUGH" STAGE="1" TRANSFORMATIONNAME="exp_PASSTHROUGH" TRANSFORMATIONTYPE="Expression">'
A '            <PARTITION DESCRIPTION="" NAME="Partition #1"/>'
A '        </SESSTRANSFORMATIONINST>'

# CONFIGREFERENCE
A '        <CONFIGREFERENCE REFOBJECTNAME="default_session_config" TYPE="Session config">'
foreach ($attr in $refSess.CONFIGREFERENCE.ATTRIBUTE) {
    if ($attr.VALUE -and $attr.VALUE.Trim() -ne "") {
        $val = [System.Security.SecurityElement]::Escape($attr.VALUE)
        A "            <ATTRIBUTE NAME=`"$($attr.NAME)`" VALUE=`"$val`"/>"
    }
}
A '        </CONFIGREFERENCE>'

# SESSIONEXTENSION: Oracle target (Relational Writer)
A '        <SESSIONEXTENSION NAME="Relational Writer" SINSTANCENAME="CAI_IAM_EMP_USER_STAGE" SUBTYPE="Relational Writer" TRANSFORMATIONTYPE="Target Definition" TYPE="WRITER">'
A '            <CONNECTIONREFERENCE CNXREFNAME="DB Connection" CONNECTIONNAME="" CONNECTIONNUMBER="1" CONNECTIONSUBTYPE="" CONNECTIONTYPE="Relational" VARIABLE="$DBConnection_OVTAPP"/>'
A '            <ATTRIBUTE NAME="Target load type" VALUE="Bulk"/>'
A '            <ATTRIBUTE NAME="Insert" VALUE="YES"/>'
A '            <ATTRIBUTE NAME="Update as Update" VALUE="YES"/>'
A '            <ATTRIBUTE NAME="Update as Insert" VALUE="NO"/>'
A '            <ATTRIBUTE NAME="Update else Insert" VALUE="NO"/>'
A '            <ATTRIBUTE NAME="Enable array upsert or update" VALUE="NO"/>'
A '            <ATTRIBUTE NAME="Delete" VALUE="YES"/>'
A '            <ATTRIBUTE NAME="Truncate target table option" VALUE="NO"/>'
A '            <ATTRIBUTE NAME="Reject file directory" VALUE="$PMBadFileDir&#x5c;"/>'
A '            <ATTRIBUTE NAME="Reject filename" VALUE="cai_iam_emp_user_stage1.bad"/>'
A '        </SESSIONEXTENSION>'

# SESSIONEXTENSION: Flat File source (File Reader)
A '        <SESSIONEXTENSION NAME="File Reader" SINSTANCENAME="SQ_PSDimensionalData_FF" SUBTYPE="File Reader" TRANSFORMATIONTYPE="Source Qualifier" TYPE="READER">'
A '            <CONNECTIONREFERENCE CNXREFNAME="Connection" CONNECTIONNAME="" CONNECTIONNUMBER="1" CONNECTIONSUBTYPE="" CONNECTIONTYPE="" VARIABLE=""/>'
A '            <ATTRIBUTE NAME="Input Type" VALUE="File"/>'
A '            <ATTRIBUTE NAME="Concurrent read partitioning" VALUE="Optimize throughput"/>'
A '            <ATTRIBUTE NAME="Command Type" VALUE="Command Generating Data"/>'
A '            <ATTRIBUTE NAME="Source filetype" VALUE="Direct"/>'
A '            <ATTRIBUTE NAME="Source file directory" VALUE="$PMSourceFileDir&#x5c;"/>'
A '            <ATTRIBUTE NAME="Source filename" VALUE="PSDimensionalData20260601.csv"/>'
A '            <ATTRIBUTE NAME="File Reader Truncate String Null" VALUE="NO"/>'
A '        </SESSIONEXTENSION>'
A '        <SESSIONEXTENSION DSQINSTNAME="SQ_PSDimensionalData_FF" DSQINSTTYPE="Source Qualifier" NAME="File Reader" SINSTANCENAME="FF_PSDimensionalData" SUBTYPE="File Reader" TRANSFORMATIONTYPE="Source Definition" TYPE="READER"/>'

# SESSION-level ATTRIBUTES (copied from reference)
A '        <ATTRIBUTE NAME="General Options" VALUE=""/>'
A '        <ATTRIBUTE NAME="Write Backward Compatible Session Log File" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Session Log File Name" VALUE="$PMSessionLogFile"/>'
A '        <ATTRIBUTE NAME="Session Log File directory" VALUE="$PMSessionLogDir&#x5c;"/>'
A '        <ATTRIBUTE NAME="Parameter Filename" VALUE="$PMRootDir&#x5c;ParaFiles&#x5c;$PMWorkflowName.prm"/>'
A '        <ATTRIBUTE NAME="Enable Test Load" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="$Target connection value" VALUE="$DBConnection_OVTAPP"/>'
A '        <ATTRIBUTE NAME="Treat source rows as" VALUE="Insert"/>'
A '        <ATTRIBUTE NAME="Commit Type" VALUE="Target"/>'
A '        <ATTRIBUTE NAME="Commit Interval" VALUE="10000"/>'
A '        <ATTRIBUTE NAME="Commit On End Of File" VALUE="YES"/>'
A '        <ATTRIBUTE NAME="Rollback Transactions on Errors" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Recovery Strategy" VALUE="Fail task and continue workflow"/>'
A '        <ATTRIBUTE NAME="Java Classpath" VALUE=""/>'
A '        <ATTRIBUTE NAME="Performance" VALUE=""/>'
A '        <ATTRIBUTE NAME="DTM buffer size" VALUE="Auto"/>'
A '        <ATTRIBUTE NAME="Collect performance data" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Write performance data to repository" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Incremental Aggregation" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Enable high precision" VALUE="YES"/>'
A '        <ATTRIBUTE NAME="Session retry on deadlock" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Pushdown Optimization" VALUE="None"/>'
A '        <ATTRIBUTE NAME="Allow Temporary View for Pushdown" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Allow Temporary Sequence for Pushdown" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Allow Pushdown for User Incompatible Connections" VALUE="NO"/>'
A '    </SESSION>'

A '</FOLDER>'
A '</REPOSITORY>'
A '</POWERMART>'

# Write UTF-8 without BOM
$enc = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($outXml, $sb.ToString(), $enc)
Write-Host "Written : $outXml"
Write-Host "Size    : $([math]::Round((Get-Item $outXml).Length/1KB,1)) KB"
Write-Host "Lines   : $($sb.ToString().Split([char]10).Count)"
