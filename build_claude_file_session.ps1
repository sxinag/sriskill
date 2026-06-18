# build_claude_file_session.ps1
# Builds session s_m_PS_EMPLOYEE_DATA_RAW_claude_FILE for mapping m_PS_EMPLOYEE_DATA_RAW_claude_FILE
# Based on reference session s_m_PS_EMPLOYEE_DATA_RAW

$outDir = "C:\users\sxinaganti\claud_infa\temp\infa_exports"
$outXml = Join-Path $outDir "session_s_m_PS_EMPLOYEE_DATA_RAW_claude_FILE.xml"
$refXml = Join-Path $outDir "s_m_PS_EMPLOYEE_DATA_RAW.xml"

# Read the flat file SOURCE definition from the mapping XML (reuse what we already built)
$mapXml = Join-Path $outDir "s_m_PS_EMPLOYEE_DATA_RAW_claude_FILE.xml"
[xml]$mapDoc = [System.IO.File]::ReadAllText($mapXml, [System.Text.Encoding]::UTF8)
$ffSource = $mapDoc.POWERMART.REPOSITORY.FOLDER.SOURCE | Where-Object { $_.NAME -eq "PSDimensionalData_FF" }

# Read reference session XML for CONFIG, TASK, stored procs, target defs
[xml]$refDoc  = [System.IO.File]::ReadAllText($refXml, [System.Text.Encoding]::UTF8)
$refFolder    = $refDoc.POWERMART.REPOSITORY.FOLDER
$scFolder     = $refDoc.POWERMART.REPOSITORY.FOLDER | Where-Object { $_.NAME -eq "SC_Dev_Short_Cut_Objects" }

$sb = [System.Text.StringBuilder]::new(80000)
function A($s) { [void]$sb.AppendLine($s) }

# =====================================================================
# XML header
# =====================================================================
A '<?xml version="1.0" encoding="UTF-8"?>'
A '<!-- Informatica proprietary -->'
A '<!DOCTYPE POWERMART SYSTEM "powrmart.dtd">'
A '<POWERMART CREATION_DATE="06/02/2026 00:00:00" REPOSITORY_VERSION="189.98">'
A '<REPOSITORY NAME="RepSvcDev" VERSION="189" CODEPAGE="UTF-8" DATABASETYPE="Oracle">'
A '<FOLDER NAME="ODIN" GROUP="" OWNER="Administrator" SHARED="NOTSHARED" DESCRIPTION="" PERMISSIONS="rwx---r--" UUID="">'

# =====================================================================
# Flat file SOURCE definition (PSDimensionalData_FF) - from mapping XML
# =====================================================================
A '    <SOURCE BUSINESSNAME="" DATABASETYPE="FLAT FILE" DBDNAME="PSDimensionalData20260601" DESCRIPTION="" NAME="PSDimensionalData_FF" OBJECTVERSION="1" OWNERNAME="" VERSIONNUMBER="1">'
A '        <FLATFILE CODEPAGE="MS1252" CONSECDELIMITERSASONE="NO" DELIMITED="YES" DELIMITERS="," ESCAPE_CHARACTER="" KEEPESCAPECHAR="NO" LINESEQUENTIAL="NO" MULTIDELIMITERSASAND="NO" NULLCHARTYPE="ASCII" NULL_CHARACTER="*" PADBYTES="1" QUOTE_CHARACTER="DOUBLE" REPEATABLE="NO" ROWDELIMITER="0" SKIPROWS="1" STRIPTRAILINGBLANKS="YES" />'
foreach ($sf in $ffSource.SOURCEFIELD) {
    A ("    <SOURCEFIELD BUSINESSNAME=`"`" DATATYPE=`"string`" DESCRIPTION=`"`" FIELDNUMBER=`"$($sf.FIELDNUMBER)`" FIELDPROPERTY=`"0`" FIELDTYPE=`"ELEMITEM`" HIDDEN=`"NO`" KEYTYPE=`"NOT A KEY`" LENGTH=`"0`" LEVEL=`"0`" NAME=`"$($sf.NAME)`" NULLABLE=`"NULL`" OCCURS=`"0`" OFFSET=`"0`" PHYSICALLENGTH=`"$($sf.PHYSICALLENGTH)`" PHYSICALOFFSET=`"0`" PICTURETEXT=`"`" PRECISION=`"$($sf.PRECISION)`" SCALE=`"0`" USAGE_FLAGS=`"`" />")
}
A '    </SOURCE>'

# =====================================================================
# TARGET: ff_DUP_EMPLID_RECS (from reference)
# =====================================================================
A '    <TARGET BUSINESSNAME="" CONSTRAINT="" DATABASETYPE="Flat File" DESCRIPTION="" NAME="ff_DUP_EMPLID_RECS" OBJECTVERSION="1" TABLEOPTIONS="" VERSIONNUMBER="3">'
A '        <FLATFILE CODEPAGE="MS1252" CONSECDELIMITERSASONE="NO" DELIMITED="YES" DELIMITERS="|" ESCAPE_CHARACTER="" KEEPESCAPECHAR="NO" LINESEQUENTIAL="NO" MULTIDELIMITERSASAND="NO" NULLCHARTYPE="ASCII" NULL_CHARACTER="*" PADBYTES="1" QUOTE_CHARACTER="NONE" REPEATABLE="NO" ROWDELIMITER="0" SKIPROWS="0" STRIPTRAILINGBLANKS="NO"/>'
A '        <TARGETFIELD BUSINESSNAME="" DATATYPE="nstring" DESCRIPTION="" FIELDNUMBER="1" KEYTYPE="NOT A KEY" NAME="EMPLID" NULLABLE="NULL" PICTURETEXT="" PRECISION="50" SCALE="0"/>'
A '        <TARGETFIELD BUSINESSNAME="" DATATYPE="nstring" DESCRIPTION="" FIELDNUMBER="2" KEYTYPE="NOT A KEY" NAME="NAME" NULLABLE="NULL" PICTURETEXT="" PRECISION="500" SCALE="0"/>'
A '        <TABLEATTRIBUTE NAME="Datetime Format" VALUE="A  19 mm/dd/yyyy hh24:mi:ss"/>'
A '        <TABLEATTRIBUTE NAME="Thousand Separator" VALUE="None"/>'
A '        <TABLEATTRIBUTE NAME="Decimal Separator" VALUE="."/>'
A '        <TABLEATTRIBUTE NAME="Line Endings" VALUE="System default"/>'
A '    </TARGET>'

# =====================================================================
# Reusable TRANSFORMATIONS: ODIN_INFA_SESSION_END, ODIN_INFA_SESSION_BEGIN
# =====================================================================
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

# =====================================================================
# SHORTCUT to ODIN_PS_EMPLOYEE_DATA_RAW target
# =====================================================================
A '    <SHORTCUT COMMENTS="" FOLDERNAME="SC_Dev_Short_Cut_Objects" NAME="Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW" OBJECTSUBTYPE="Target Definition" OBJECTTYPE="TARGET" REFERENCETYPE="LOCAL" REFOBJECTNAME="ODIN_PS_EMPLOYEE_DATA_RAW" REPOSITORYNAME="RepSvcDev" VERSIONNUMBER="2" />'

# =====================================================================
# CONFIG (default_session_config) — from reference
# =====================================================================
A '    <CONFIG DESCRIPTION="Default session configuration object" ISDEFAULT="YES" NAME="default_session_config" VERSIONNUMBER="5">'
foreach ($attr in $refFolder.CONFIG.ATTRIBUTE) {
    $val = $attr.VALUE -replace '"', '&quot;' -replace '&', '&amp;' -replace '<', '&lt;' -replace '>', '&gt;'
    # Restore intentional XML entities already in the value
    $val = $val -replace '&amp;amp;', '&amp;' -replace '&amp;gt;', '&gt;' -replace '&amp;lt;', '&lt;'
    A "        <ATTRIBUTE NAME=`"$($attr.NAME)`" VALUE=`"$val`"/>"
}
A '    </CONFIG>'

# =====================================================================
# TASK: email_ODIN_Failure — from reference
# =====================================================================
$task = $refFolder.TASK | Where-Object { $_.NAME -eq "email_ODIN_Failure" }
A "    <TASK DESCRIPTION=`"`" NAME=`"email_ODIN_Failure`" REUSABLE=`"YES`" TYPE=`"Email`" VERSIONNUMBER=`"$($task.VERSIONNUMBER)`">"
foreach ($attr in $task.ATTRIBUTE) {
    $val = [System.Security.SecurityElement]::Escape($attr.VALUE)
    A "        <ATTRIBUTE NAME=`"$($attr.NAME)`" VALUE=`"$val`"/>"
}
A '    </TASK>'

# =====================================================================
# SESSION: s_m_PS_EMPLOYEE_DATA_RAW_claude_FILE
# =====================================================================
A '    <SESSION DESCRIPTION="" ISVALID="YES" MAPPINGNAME="m_PS_EMPLOYEE_DATA_RAW_claude_FILE" NAME="s_m_PS_EMPLOYEE_DATA_RAW_claude_FILE" REUSABLE="YES" SORTORDER="Binary" VERSIONNUMBER="1">'

# --- SESSTRANSFORMATIONINST -------------------------------------------
# Target (Oracle) — same Pre/Post SQL as reference
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="YES" PARTITIONTYPE="PASS THROUGH" PIPELINE="3" SINSTANCENAME="Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW" STAGE="1" TRANSFORMATIONNAME="Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW" TRANSFORMATIONTYPE="Target Definition">'
A '            <ATTRIBUTE NAME="Pre SQL" VALUE="begin&#xD;&#xA;ODINAPPADM.SP_ODIN_TRUNCATE_PARTITION (&apos;ODINAPPADM&apos;, &apos;ODIN_PS_EMPLOYEE_DATA_RAW&apos;, $$SOURCE_BATCH_KEY)&#x5c;;&#xD;&#xA;end&#x5c;;"/>'
A '            <ATTRIBUTE NAME="Post SQL" VALUE="begin &#xD;&#xA;DBMS_STATS.GATHER_TABLE_STATS (ownname =&gt; &apos;ODINAPPADM&apos;, tabname =&gt; &apos;ODIN_PS_EMPLOYEE_DATA_RAW&apos;, estimate_percent =&gt;0.1)&#x5c;;&#xD;&#xA;end&#x5c;;"/>'
A '        </SESSTRANSFORMATIONINST>'
# Stored Procedures
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="NO" PIPELINE="0" SINSTANCENAME="ODIN_INFA_SESSION_BEGIN" STAGE="0" TRANSFORMATIONNAME="ODIN_INFA_SESSION_BEGIN" TRANSFORMATIONTYPE="Stored Procedure"/>'
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="NO" PIPELINE="0" SINSTANCENAME="ODIN_INFA_SESSION_END" STAGE="0" TRANSFORMATIONNAME="ODIN_INFA_SESSION_END" TRANSFORMATIONTYPE="Stored Procedure"/>'
# Expression
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="NO" PIPELINE="3" SINSTANCENAME="exp_PASSTHROUGH" STAGE="4" TRANSFORMATIONNAME="exp_PASSTHROUGH" TRANSFORMATIONTYPE="Expression">'
A '            <PARTITION DESCRIPTION="" NAME="Partition #1"/>'
A '        </SESSTRANSFORMATIONINST>'
# Flat file Source Qualifier (replaces Oracle SQ)
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="YES" PARTITIONTYPE="PASS THROUGH" PIPELINE="3" SINSTANCENAME="SQ_PSDimensionalData_FF" STAGE="4" TRANSFORMATIONNAME="SQ_PSDimensionalData_FF" TRANSFORMATIONTYPE="Source Qualifier"/>'
# Flat file Source Definition
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="NO" PIPELINE="0" SINSTANCENAME="PSDimensionalData_FF" STAGE="0" TRANSFORMATIONNAME="PSDimensionalData_FF" TRANSFORMATIONTYPE="Source Definition"/>'
# Filter (new transformation)
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="NO" PIPELINE="3" SINSTANCENAME="FLT_EMPL_TYPE" STAGE="4" TRANSFORMATIONNAME="FLT_EMPL_TYPE" TRANSFORMATIONTYPE="Filter">'
A '            <PARTITION DESCRIPTION="" NAME="Partition #1"/>'
A '        </SESSTRANSFORMATIONINST>'
# Lookup
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="NO" PIPELINE="0" SINSTANCENAME="lkp_ODIN_XREF_COMPENSATION_TYPE_CD" STAGE="0" TRANSFORMATIONNAME="lkp_ODIN_XREF_COMPENSATION_TYPE_CD" TRANSFORMATIONTYPE="Lookup Procedure"/>'
# Duplicate file target
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="YES" PARTITIONTYPE="PASS THROUGH" PIPELINE="3" SINSTANCENAME="ff_DUP_EMPLID_RECS" STAGE="5" TRANSFORMATIONNAME="ff_DUP_EMPLID_RECS" TRANSFORMATIONTYPE="Target Definition">'
A '            <FLATFILE CODEPAGE="MS1252" CONSECDELIMITERSASONE="NO" DELIMITED="YES" DELIMITERS="|" ESCAPE_CHARACTER="" KEEPESCAPECHAR="NO" LINESEQUENTIAL="NO" MULTIDELIMITERSASAND="NO" NULLCHARTYPE="ASCII" NULL_CHARACTER="*" PADBYTES="1" QUOTE_CHARACTER="NONE" REPEATABLE="NO" ROWDELIMITER="0" SKIPROWS="0" STRIPTRAILINGBLANKS="NO"/>'
A '        </SESSTRANSFORMATIONINST>'
# Router
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="NO" PIPELINE="3" SINSTANCENAME="RTR_DUPS" STAGE="4" TRANSFORMATIONNAME="RTR_DUPS" TRANSFORMATIONTYPE="Router">'
A '            <PARTITION DESCRIPTION="" NAME="Partition #1"/>'
A '        </SESSTRANSFORMATIONINST>'
# Sorter
A '        <SESSTRANSFORMATIONINST ISREPARTITIONPOINT="NO" PIPELINE="3" SINSTANCENAME="SRTTRANS" STAGE="4" TRANSFORMATIONNAME="SRTTRANS" TRANSFORMATIONTYPE="Sorter">'
A '            <PARTITION DESCRIPTION="" NAME="Partition #1"/>'
A '        </SESSTRANSFORMATIONINST>'

# --- CONFIGREFERENCE --------------------------------------------------
A '        <CONFIGREFERENCE REFOBJECTNAME="default_session_config" TYPE="Session config">'
A '            <ATTRIBUTE NAME="Save session log for these runs" VALUE="5"/>'
A '            <ATTRIBUTE NAME="Stop on errors" VALUE="1"/>'
A '        </CONFIGREFERENCE>'

# --- SESSIONCOMPONENT (failure email) ---------------------------------
A '        <SESSIONCOMPONENT REFOBJECTNAME="email_ODIN_Failure" REUSABLE="YES" TYPE="Failure Email"/>'

# --- SESSIONEXTENSION: Oracle target (Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW) ---
A '        <SESSIONEXTENSION NAME="Relational Writer" SINSTANCENAME="Shortcut_to_ODIN_PS_EMPLOYEE_DATA_RAW" SUBTYPE="Relational Writer" TRANSFORMATIONTYPE="Target Definition" TYPE="WRITER">'
A '            <CONNECTIONREFERENCE CNXREFNAME="DB Connection" CONNECTIONNAME="" CONNECTIONNUMBER="1" CONNECTIONSUBTYPE="" CONNECTIONTYPE="Relational" VARIABLE="$Target"/>'
A '            <ATTRIBUTE NAME="Target load type" VALUE="Bulk"/>'
A '            <ATTRIBUTE NAME="Insert" VALUE="YES"/>'
A '            <ATTRIBUTE NAME="Update as Update" VALUE="YES"/>'
A '            <ATTRIBUTE NAME="Update as Insert" VALUE="NO"/>'
A '            <ATTRIBUTE NAME="Update else Insert" VALUE="NO"/>'
A '            <ATTRIBUTE NAME="Enable array upsert or update" VALUE="NO"/>'
A '            <ATTRIBUTE NAME="Delete" VALUE="YES"/>'
A '            <ATTRIBUTE NAME="Truncate target table option" VALUE="NO"/>'
A '            <ATTRIBUTE NAME="Reject file directory" VALUE="$PMBadFileDir&#x5c;"/>'
A '            <ATTRIBUTE NAME="Reject filename" VALUE="s_m_ps_employee_data_raw_claude_file1.bad"/>'
A '        </SESSIONEXTENSION>'

# --- SESSIONEXTENSION: Flat File Reader (SQ_PSDimensionalData_FF) ------
# Subtype mirrors the flat file target pattern: "File Writer" -> "File Reader"
A '        <SESSIONEXTENSION NAME="File Reader" SINSTANCENAME="SQ_PSDimensionalData_FF" SUBTYPE="File Reader" TRANSFORMATIONTYPE="Source Qualifier" TYPE="READER">'
A '            <CONNECTIONREFERENCE CNXREFNAME="Connection" CONNECTIONNAME="" CONNECTIONNUMBER="1" CONNECTIONSUBTYPE="" CONNECTIONTYPE="" VARIABLE=""/>'
A '            <ATTRIBUTE NAME="Source file directory" VALUE="$PMSourceFileDir&#x5c;"/>'
A '            <ATTRIBUTE NAME="Source filename" VALUE="PSDimensionalData20260601.csv"/>'
A '            <ATTRIBUTE NAME="Source filetype" VALUE="Direct"/>'
A '        </SESSIONEXTENSION>'

# --- SESSIONEXTENSION: Flat File source definition (PSDimensionalData_FF) ---
A '        <SESSIONEXTENSION DSQINSTNAME="SQ_PSDimensionalData_FF" DSQINSTTYPE="Source Qualifier" NAME="File Reader" SINSTANCENAME="PSDimensionalData_FF" SUBTYPE="File Reader" TRANSFORMATIONTYPE="Source Definition" TYPE="READER"/>'

# --- SESSIONEXTENSION: Lookup ---
A '        <SESSIONEXTENSION NAME="Relational Lookup" SINSTANCENAME="lkp_ODIN_XREF_COMPENSATION_TYPE_CD" SUBTYPE="Relational Lookup" TRANSFORMATIONTYPE="Lookup Procedure" TYPE="LOOKUPEXTENSION">'
A '            <CONNECTIONREFERENCE CNXREFNAME="DB Connection" CONNECTIONNAME="" CONNECTIONNUMBER="1" CONNECTIONSUBTYPE="" CONNECTIONTYPE="Relational" VARIABLE="$Target"/>'
A '        </SESSIONEXTENSION>'

# --- SESSIONEXTENSION: Duplicate file target (ff_DUP_EMPLID_RECS) ------
A '        <SESSIONEXTENSION NAME="File Writer" SINSTANCENAME="ff_DUP_EMPLID_RECS" SUBTYPE="File Writer" TRANSFORMATIONTYPE="Target Definition" TYPE="WRITER">'
A '            <CONNECTIONREFERENCE CNXREFNAME="Connection" CONNECTIONNAME="" CONNECTIONNUMBER="1" CONNECTIONSUBTYPE="" CONNECTIONTYPE="" VARIABLE=""/>'
A '            <ATTRIBUTE NAME="Merge Type" VALUE="No Merge"/>'
A '            <ATTRIBUTE NAME="Merge File Directory" VALUE="$PMTargetFileDir&#x5c;"/>'
A '            <ATTRIBUTE NAME="Merge File Name" VALUE="ff_duplicate_employee_recs.out"/>'
A '            <ATTRIBUTE NAME="Append if Exists" VALUE="NO"/>'
A '            <ATTRIBUTE NAME="Create Target Directory" VALUE="NO"/>'
A '            <ATTRIBUTE NAME="Header Options" VALUE="Output Field Names"/>'
A '            <ATTRIBUTE NAME="Header Command" VALUE=""/>'
A '            <ATTRIBUTE NAME="Footer Command" VALUE=""/>'
A '            <ATTRIBUTE NAME="Output Type" VALUE="File"/>'
A '            <ATTRIBUTE NAME="Merge Command" VALUE=""/>'
A '            <ATTRIBUTE NAME="Output file directory" VALUE="$PMTargetFileDir&#x5c;"/>'
A '            <ATTRIBUTE NAME="Output filename" VALUE="ff_dup_emplid_claude_file.csv"/>'
A '            <ATTRIBUTE NAME="Reject file directory" VALUE="$PMBadFileDir&#x5c;"/>'
A '            <ATTRIBUTE NAME="Reject filename" VALUE="ff_dup_emplid_claude_file1.bad"/>'
A '            <ATTRIBUTE NAME="Command" VALUE=""/>'
A '            <ATTRIBUTE NAME="Codepage Parameter" VALUE=""/>'
A '        </SESSIONEXTENSION>'

# --- Session-level ATTRIBUTES (from reference, updating log filename) --
A '        <ATTRIBUTE NAME="General Options" VALUE=""/>'
A '        <ATTRIBUTE NAME="Write Backward Compatible Session Log File" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Session Log File Name" VALUE="s_m_PS_EMPLOYEE_DATA_RAW_claude_FILE.log"/>'
A '        <ATTRIBUTE NAME="Session Log File directory" VALUE="$PMSessionLogDir&#x5c;"/>'
A '        <ATTRIBUTE NAME="Parameter Filename" VALUE="$PMRootDir&#x5c;ParaFiles&#x5c;$PMWorkflowName.prm"/>'
A '        <ATTRIBUTE NAME="Enable Test Load" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="$Source connection value" VALUE="$DBConnection_ODINAPP_SRC"/>'
A '        <ATTRIBUTE NAME="$Target connection value" VALUE="$DBConnection_ODINAPP_TGT"/>'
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
A '        <ATTRIBUTE NAME="Enable high precision" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Session retry on deadlock" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Pushdown Optimization" VALUE="None"/>'
A '        <ATTRIBUTE NAME="Allow Temporary View for Pushdown" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Allow Temporary Sequence for Pushdown" VALUE="NO"/>'
A '        <ATTRIBUTE NAME="Allow Pushdown for User Incompatible Connections" VALUE="NO"/>'
A '    </SESSION>'

A '</FOLDER>'

# =====================================================================
# SC_Dev_Short_Cut_Objects: Oracle target ODIN_PS_EMPLOYEE_DATA_RAW
# =====================================================================
A '<FOLDER NAME="SC_Dev_Short_Cut_Objects" GROUP="" OWNER="Administrator" SHARED="SHARED" DESCRIPTION="" PERMISSIONS="rwx---rwx" UUID="">'
$oraTarget = $scFolder.TARGET | Where-Object { $_.NAME -eq "ODIN_PS_EMPLOYEE_DATA_RAW" }
$targetXml  = [System.Xml.XmlWriter]$null
$sw         = New-Object System.IO.StringWriter
$xws        = New-Object System.Xml.XmlWriterSettings
$xws.Indent = $true; $xws.IndentChars = "    "; $xws.OmitXmlDeclaration = $true; $xws.ConformanceLevel = "Fragment"
$xw = [System.Xml.XmlWriter]::Create($sw, $xws)
$oraTarget.WriteTo($xw)
$xw.Flush()
A $sw.ToString()
A '</FOLDER>'

A '</REPOSITORY>'
A '</POWERMART>'

# Write UTF-8 without BOM
$enc = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($outXml, $sb.ToString(), $enc)
Write-Host "Session XML written: $outXml"
Write-Host "Size: $([math]::Round((Get-Item $outXml).Length/1KB,1)) KB"
