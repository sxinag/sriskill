# =============================================================================
# Informatica PowerCenter - Skill Script
# Combines export, import, and Excel business transformation document generation.
#
# Usage:
#   Export only:      .\infa_skill.ps1 -Mode export    -ObjectName <name> [-ObjectType <type>] [-FolderName <folder>]
#   Import only:      .\infa_skill.ps1 -Mode import    -ObjectName <name> [-ControlFile <path>] [-RetainPersistent]
#   Doc only:         .\infa_skill.ps1 -Mode doc        -ObjectName <name>
#   Export + Doc:     .\infa_skill.ps1 -Mode exportdoc  -ObjectName <name> [-UploadToGitHub]
#   Flow doc only:    .\infa_skill.ps1 -Mode flowdoc    -ObjectName <name> [-UploadToGitHub]
#   Import XML file:  .\infa_skill.ps1 -Mode import    -InputXml <path>   [-ControlFile <path>]
#   Build XML:        .\infa_skill.ps1 -Mode buildxml   -ExcelFile <path>  -NewObjectName <name> [-UploadToGitHub]
#   Upload to GitHub: .\infa_skill.ps1 -Mode github     -ObjectName <name> [-InputXml <path>] [-ExcelFile <path>]
# =============================================================================
param(
    [ValidateSet("export","import","doc","flowdoc","exportdoc","buildxml","github")]
    [string]$Mode             = "export",

    [string]$ObjectName       = "",
    [string]$ObjectType       = "",
    [string]$FolderName       = "",

    [string]$InputXml         = "",
    # buildxml params
    [string]$ExcelFile        = "",
    [string]$NewObjectName    = "",
    [string]$ControlFile      = "",
    [switch]$RetainPersistent,

    # GitHub upload params (can also be set via .env)
    [switch]$UploadToGitHub,
    [string]$GitHubToken      = "",
    [string]$GitHubRepo       = "",
    [string]$GitHubBranch     = "",
    [string]$GitHubPath       = ""
)

# ===== CONFIGURATION =====
$REPO_NAME       = "RepSvcDev"
$DOMAIN_NAME     = "DEVDOMG"
$INFA_USERDOMAIN = "infa_users"
$USERNAME        = "sxinaganti"
$PASSWORD        = '''*****'''

# ===== LOAD CREDENTIALS FROM .env =====
$ENV_FILE = Join-Path $PSScriptRoot ".env"
if (Test-Path $ENV_FILE) {
    Get-Content $ENV_FILE | ForEach-Object {
        $line = $_.Trim()
        if ($line -and $line -notmatch '^\s*#') {
            $parts = $line -split '=', 2
            if ($parts.Count -eq 2) {
                $key   = $parts[0].Trim()
                # Strip trailing inline comments (e.g. "value  # comment" -> "value")
                $value = ($parts[1] -replace '\s+#.*$', '').Trim()
                switch ($key) {
                    'INFA_USERNAME'  { $USERNAME   = $value }
                    'INFA_PASSWORD'  { $PASSWORD   = $value }
                    'GITHUB_TOKEN'   { if (-not $GitHubToken)  { $GitHubToken  = $value } }
                    'GITHUB_REPO'    { if (-not $GitHubRepo)   { $GitHubRepo   = $value } }
                    'GITHUB_BRANCH'  { if (-not $GitHubBranch) { $GitHubBranch = $value } }
                    'GITHUB_PATH'    { if (-not $GitHubPath)   { $GitHubPath   = $value } }
                }
            }
        }
    }
    Write-Host "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [INFO]    Credentials loaded from: $ENV_FILE"
} else {
    Write-Host "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [WARN]    .env not found at $ENV_FILE - using fallback credentials."
}

# ===== GITHUB DEFAULTS =====
$GH_TOKEN  = $GitHubToken
$GH_BRANCH = if ($GitHubBranch) { $GitHubBranch } else { "main" }
$GH_PATH   = if ($GitHubPath)   { $GitHubPath.TrimEnd('/') } else { "informatica" }

# Parse GITHUB_REPO - accept:
#   owner/repo                                          -> api.github.com
#   https://github.com/owner/repo[.git]                -> api.github.com
#   https://ghe.example.com/owner/repo[.git]           -> ghe.example.com/api/v3
#   git@ghe.example.com:owner/repo[.git]               -> ghe.example.com/api/v3
$GH_API_BASE  = "https://api.github.com"
$GH_REPO_PATH = $GitHubRepo   # owner/repo - resolved below

if ($GitHubRepo -match '^git@([^:]+):(.+?)(?:\.git)?$') {
    # SSH URL: git@host:owner/repo.git
    $ghHost       = $Matches[1]
    $GH_REPO_PATH = $Matches[2]
    $GH_API_BASE  = if ($ghHost -eq 'github.com') { "https://api.github.com" } else { "https://$ghHost/api/v3" }
} elseif ($GitHubRepo -match '^https?://([^/]+)/(.+?)(?:\.git)?$') {
    # HTTPS URL: https://host/owner/repo.git
    $ghHost       = $Matches[1]
    $GH_REPO_PATH = $Matches[2]
    $GH_API_BASE  = if ($ghHost -eq 'github.com') { "https://api.github.com" } else { "https://$ghHost/api/v3" }
}
# else: treat as plain "owner/repo" - defaults already set above

# ===== OBJECT DEFAULTS =====
$OBJECT_NAME = "m_TEST_PROD_DATA_COPY"
$OBJECT_TYPE = "mapping"
$FOLDER_NAME = "OVT"
if ($ObjectName) { $OBJECT_NAME = $ObjectName }
if ($ObjectType) { $OBJECT_TYPE = $ObjectType }
if ($FolderName) { $FOLDER_NAME = $FolderName }

# When -InputXml is supplied without -ObjectName, derive the object name from
# the XML filename so all logs are named after the actual object being imported.
if (-not $ObjectName -and $InputXml) {
    $OBJECT_NAME = [System.IO.Path]::GetFileNameWithoutExtension($InputXml)
}

# ===== PATHS =====
$PMREP_HOME   = "C:\Informatica\CDIPC_Client\clients\DeveloperClient\pcutils\10.5.8"
$PMREP        = "$PMREP_HOME\pmrep.exe"
$POWRMART_DTD = "$PMREP_HOME\powrmart.dtd"
$EXPORT_DIR   = "C:\users\sxinaganti\claud_infa\temp\infa_exports"
$LOG_DIR      = "C:\users\sxinaganti\claud_infa\temp\infa_logs"
$TS           = Get-Date -Format 'yyyyMMdd_HHmmss'

$OUTPUT_XML         = "$EXPORT_DIR\${OBJECT_NAME}.xml"
$EXPORT_PMREP_LOG   = "$LOG_DIR\${OBJECT_NAME}_export_${TS}.log"
$DEFAULT_IMPORT_XML = "$EXPORT_DIR\${OBJECT_NAME}.xml"
$DEFAULT_CTRL_FILE  = "C:\users\sxinaganti\claud_infa\import_control.xml"
$IMPORT_PMREP_LOG   = "$LOG_DIR\${OBJECT_NAME}_import_${TS}.log"
$SCRIPT_LOG         = "$LOG_DIR\pmrep_${Mode}_${OBJECT_NAME}_${TS}.log"

# ===== ENVIRONMENT =====
$env:INFA_SKIP_SENSITIVE_DATA = "yes"
$env:INFA_DOMAINS_FILE        = "C:\Informatica\CDIPC_Client\clients\PowerCenterClient\domains.infa"
$env:INFA_TRUSTSTORE          = "C:\informatica\security"
$env:INFA_TRUSTSTORE_PASSWORD = "&TF99*NvRkuus2Mrev%ZAUEYnM&*EdWE8sP*"

# ===== ENSURE DIRECTORIES =====
foreach ($dir in @(
    $EXPORT_DIR, $LOG_DIR,
    (Split-Path $DEFAULT_CTRL_FILE -Parent)
)) { if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null } }

# ===== LOGGING =====
function Log        { param([string]$m) $l="[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [INFO]    $m"; Write-Host $l; Add-Content $SCRIPT_LOG $l }
function LogWarn    { param([string]$m) $l="[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [WARN]    $m"; Write-Host $l -ForegroundColor Yellow; Add-Content $SCRIPT_LOG $l }
function LogError   { param([string]$m) $l="[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [ERROR]   $m"; Write-Host $l -ForegroundColor Red; Add-Content $SCRIPT_LOG $l }
function LogSuccess { param([string]$m) $l="[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [SUCCESS] $m"; Write-Host $l -ForegroundColor Green; Add-Content $SCRIPT_LOG $l }
function Error-Exit { param([string]$m) LogError $m; LogError "Script log: $SCRIPT_LOG"; exit 1 }

# ===== VERIFY pmrep.exe =====
if (($Mode -in @("export","exportdoc","import")) -and -not (Test-Path $PMREP)) {
    Error-Exit "pmrep.exe not found at: $PMREP"
}

# ---------------------------------------------------------------------------
# Invoke-PmrepCommands — pipes commands to pmrep via stdin
# ---------------------------------------------------------------------------
function Invoke-PmrepCommands {
    param([string[]]$Commands)
    $Commands | ForEach-Object { Log "  pmrep> $($_ -replace '(-x\s+)\S+','$1*****')" }

    # Use System.Diagnostics.Process with an explicit ASCII StreamWriter so that
    # no encoding preamble (BOM) is ever written to pmrep's stdin.
    # PowerShell's pipe operator inherits [Console]::OutputEncoding which Excel COM
    # can change to UTF-8-with-BOM, causing pmrep to reject the first command.
    $psi = New-Object System.Diagnostics.ProcessStartInfo($PMREP)
    $psi.UseShellExecute         = $false
    $psi.RedirectStandardInput   = $true
    $psi.RedirectStandardOutput  = $true
    $psi.RedirectStandardError   = $true
    $psi.CreateNoWindow          = $true
    $proc = [System.Diagnostics.Process]::Start($psi)

    $proc.StandardInput.NewLine  = "`n"
    foreach ($cmd in $Commands) { $proc.StandardInput.WriteLine($cmd) }
    $proc.StandardInput.Close()

    $stdOut = $proc.StandardOutput.ReadToEnd()
    $stdErr = $proc.StandardError.ReadToEnd()
    $proc.WaitForExit()
    $rc = $proc.ExitCode

    $combined = ($stdOut + $stdErr).Trim()
    $output   = if ($combined) { $combined -split "`r?`n" } else { @() }
    if ($output) { $output | ForEach-Object { Add-Content $SCRIPT_LOG "  [pmrep] $_" } }
    return [PSCustomObject]@{ Output = $output; ExitCode = $rc }
}

# ---------------------------------------------------------------------------
# Run-Export
# ---------------------------------------------------------------------------
function Run-Export {
    Log "===== pmrep objectexport ====="
    Log "Object : $OBJECT_NAME  Type: $OBJECT_TYPE  Folder: $FOLDER_NAME"
    Log "Output : $OUTPUT_XML"

    $connectCmd = "connect -r $REPO_NAME -d $DOMAIN_NAME -n $USERNAME -x $PASSWORD -s $INFA_USERDOMAIN"
    $exportCmd  = "objectexport -n `"$OBJECT_NAME`" -o $OBJECT_TYPE -f `"$FOLDER_NAME`" -m -s -b -r -u `"$OUTPUT_XML`" -l `"$EXPORT_PMREP_LOG`""

    $result = Invoke-PmrepCommands -Commands @($connectCmd, $exportCmd, "disconnect", "exit")
    $fileOk = (Test-Path $OUTPUT_XML) -and ((Get-Item $OUTPUT_XML).Length -gt 0)

    if (-not $fileOk) {
        if ($result.Output) { $result.Output | ForEach-Object { LogError "pmrep: $_" } }
        if (Test-Path $EXPORT_PMREP_LOG) { Get-Content $EXPORT_PMREP_LOG | ForEach-Object { LogError "  $_" } }
        Error-Exit "Export failed (exit code: $($result.ExitCode)) - no output file created."
    }

    if ($result.ExitCode -ne 0) { LogWarn "Export completed with warnings (exit code: $($result.ExitCode))." }

    # Copy correct-version DTD alongside XML for import-time resolution
    Copy-Item $POWRMART_DTD -Destination $EXPORT_DIR -Force
    Log "Copied powrmart.dtd (10.5.8) to export directory."

    LogSuccess "Export completed. XML: $OUTPUT_XML ($([Math]::Round((Get-Item $OUTPUT_XML).Length/1KB,1)) KB)"
}

# ---------------------------------------------------------------------------
# Run-Import
# ---------------------------------------------------------------------------
function Run-Import {
    param([string]$XmlFile, [string]$CtrlFile, [bool]$Retain)

    if (-not $XmlFile)              { Error-Exit "Input XML not specified." }
    if (-not (Test-Path $XmlFile))  { Error-Exit "Input XML not found: $XmlFile" }
    if (-not $CtrlFile)             { Error-Exit "Control file not specified." }
    if (-not (Test-Path $CtrlFile)) { Error-Exit "Control file not found: $CtrlFile" }

    # Derive the source folder from the XML so the foldermap always matches.
    # pmrep rejects the import if the control file has a FOLDERMAP for a folder
    # that is NOT present in the XML (e.g. OVT entry when XML is for ODIN).
    $xmlFolderName = $FOLDER_NAME
    try {
        $xmlDoc = [xml](Get-Content $XmlFile -Raw)
        $xmlFolderEl = $xmlDoc.POWERMART.REPOSITORY.FOLDER
        if ($xmlFolderEl -is [array]) { $xmlFolderEl = $xmlFolderEl[0] }
        if ($xmlFolderEl -and $xmlFolderEl.NAME) { $xmlFolderName = $xmlFolderEl.NAME }
    } catch { LogWarn "Could not parse folder name from XML - using '$xmlFolderName'." }

    # Build a dynamic control file scoped to exactly the folder in the XML.
    $baseCtrl  = [xml](Get-Content $CtrlFile -Raw)
    $resolveXml = ($baseCtrl.IMPORTPARAMS.RESOLVECONFLICT.TYPEOBJECT | ForEach-Object {
        "    <TYPEOBJECT OBJECTTYPENAME=`"$($_.OBJECTTYPENAME)`" RESOLUTION=`"$($_.RESOLUTION)`"/>"
    }) -join "`n"
    $specificXml = ($baseCtrl.IMPORTPARAMS.RESOLVECONFLICT.SPECIFICOBJECT |
        Where-Object { $_.FOLDERNAME -eq $xmlFolderName } |
        ForEach-Object {
            "    <SPECIFICOBJECT FOLDERNAME=`"$($_.FOLDERNAME)`" NAME=`"$($_.NAME)`" OBJECTTYPENAME=`"$($_.OBJECTTYPENAME)`" REPOSITORYNAME=`"$($_.REPOSITORYNAME)`" RESOLUTION=`"$($_.RESOLUTION)`"/>"
        }) -join "`n"
    $dynCtrl = @"
<?xml version="1.0" encoding="UTF-8"?>
<IMPORTPARAMS CHECKIN_AFTER_IMPORT="NO" MOVE_EXISTING_OBJECTS="NO">
<FOLDERMAP SOURCEFOLDERNAME="$xmlFolderName"
           SOURCEREPOSITORYNAME="$REPO_NAME"
           TARGETFOLDERNAME="$xmlFolderName"
           TARGETREPOSITORYNAME="$REPO_NAME"/>
<RESOLVECONFLICT>
$resolveXml
$specificXml
</RESOLVECONFLICT>
</IMPORTPARAMS>
"@
    $dynCtrlFile = "$LOG_DIR\import_control_${xmlFolderName}_${TS}.xml"
    [System.IO.File]::WriteAllText($dynCtrlFile, $dynCtrl, [System.Text.Encoding]::UTF8)
    Log "Dynamic control file: $dynCtrlFile (folder: $xmlFolderName)"
    $CtrlFile = $dynCtrlFile

    # Delete previous import log so each run starts clean
    if (Test-Path $IMPORT_PMREP_LOG) { Remove-Item $IMPORT_PMREP_LOG -Force; Log "Deleted previous import log." }

    # Ensure correct DTD is alongside the import XML
    $importDir = Split-Path $XmlFile -Parent
    Copy-Item $POWRMART_DTD -Destination $importDir -Force
    Log "Copied powrmart.dtd (10.5.8) to import XML directory."

    Log "===== pmrep objectimport ====="
    Log "Input XML : $XmlFile"
    Log "Control   : $CtrlFile"

    $importCmd  = "objectimport -i `"$XmlFile`" -c `"$CtrlFile`" -l `"$IMPORT_PMREP_LOG`""
    if ($Retain) { $importCmd += " -p" }
    $connectCmd = "connect -r $REPO_NAME -d $DOMAIN_NAME -n $USERNAME -x $PASSWORD -s $INFA_USERDOMAIN"

    Push-Location $importDir
    $result = Invoke-PmrepCommands -Commands @($connectCmd, $importCmd, "disconnect", "exit")
    Pop-Location

    $hasError = $result.Output -match '(?i)(error|failed|OPB-)'
    if ($result.ExitCode -ne 0 -or $hasError) {
        if ($result.Output) { $result.Output | ForEach-Object { LogError "pmrep: $_" } }
        if (Test-Path $IMPORT_PMREP_LOG) {
            LogError "--- pmrep import log ---"
            Get-Content $IMPORT_PMREP_LOG | ForEach-Object { LogError "  $_" }
        }
        Error-Exit "Import failed (exit code: $($result.ExitCode))."
    }

    LogSuccess "Import completed. XML: $XmlFile"
    if (Test-Path $IMPORT_PMREP_LOG) {
        Log "--- pmrep import log summary ---"
        Get-Content $IMPORT_PMREP_LOG | ForEach-Object { Log "  $_" }
    }
}

# ---------------------------------------------------------------------------
# Build-TransformDoc — parses exported XML and creates Excel workbook
# ---------------------------------------------------------------------------
function Build-TransformDoc {
    param([string]$XmlFile)

    if (-not (Test-Path $XmlFile)) { Error-Exit "XML not found for doc generation: $XmlFile" }

    Log "===== Building Transformation Document ====="
    Log "Source XML : $XmlFile"

    # Parse XML
    $xml    = [xml](Get-Content $XmlFile -Raw)
    $pm     = $xml.POWERMART
    $repo   = $pm.REPOSITORY
    $folder = if ($repo.FOLDER -is [array]) { $repo.FOLDER[0] } else { $repo.FOLDER }

    # Find mapping matching OBJECT_NAME, or first mapping
    $allMappings = @($folder.MAPPING)
    $mapping = $allMappings | Where-Object { $_.NAME -eq $OBJECT_NAME } | Select-Object -First 1
    if (-not $mapping) { $mapping = $allMappings | Select-Object -First 1 }

    # Helper: always return an array of child nodes
    function Get-Children { param($parent, $tag)
        if ($null -eq $parent) { return @() }
        $n = $parent.$tag
        if ($null -eq $n) { return @() }
        if ($n -is [System.Xml.XmlElement]) { return @($n) }
        return @($n)
    }

    $sources       = Get-Children $folder 'SOURCE'
    $targets       = Get-Children $folder 'TARGET'
    $folderTrans   = Get-Children $folder 'TRANSFORMATION'
    $mapTrans      = Get-Children $mapping 'TRANSFORMATION'
    $instances     = Get-Children $mapping 'INSTANCE'
    $connectors    = Get-Children $mapping 'CONNECTOR'
    $allTrans      = $folderTrans + $mapTrans

    $excelFile = "$EXPORT_DIR\${OBJECT_NAME}_transform_doc.xlsx"
    Log "Output Excel : $excelFile"

    # Launch Excel via COM
    try {
        $excel = New-Object -ComObject Excel.Application
    } catch {
        Error-Exit "Microsoft Excel not found. Cannot create transformation document."
    }
    $excel.Visible       = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Add()

    # Remove extra default sheets
    while ($wb.Sheets.Count -gt 1) { $wb.Sheets.Item($wb.Sheets.Count).Delete() }

    # ---- helpers ----
    function New-Sheet {
        param($name, $isFirst = $false)
        if ($isFirst) { $sh = $wb.Sheets.Item(1); $sh.Name = $name }
        else { $sh = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wb.Sheets.Item($wb.Sheets.Count)); $sh.Name = $name }
        return $sh
    }

    function Write-Header {
        param($sh, [string[]]$cols, $row = 1)
        for ($c = 0; $c -lt $cols.Count; $c++) {
            $cell = $sh.Cells.Item($row, $c+1)
            $cell.Value2              = $cols[$c]
            $cell.Font.Bold           = $true
            $cell.Interior.Color      = 0x4472C4   # blue
            $cell.Font.Color          = 0xFFFFFF   # white
        }
    }

    function AutoFit { param($sh) $sh.UsedRange.Columns.AutoFit() | Out-Null }

    function v { param($n, $a) if ($null -eq $n) { return "" }; $val = $n.$a; if ($null -eq $val) { "" } else { "$val" } }

    # ================================================================
    # Sheet 1 — Summary
    # ================================================================
    $sh = New-Sheet "Summary" $true
    $sh.Columns.Item(1).ColumnWidth = 28
    $sh.Columns.Item(2).ColumnWidth = 45

    $title = $sh.Cells.Item(1,1)
    $title.Value2    = "Business Transformation Document"
    $title.Font.Size = 14
    $title.Font.Bold = $true
    $title.Font.Color = 0x4472C4
    $sh.Range($sh.Cells.Item(1,1), $sh.Cells.Item(1,2)).Merge() | Out-Null

    $summaryRows = @(
        @("Mapping Name",       (v $mapping 'NAME')),
        @("Object Type",        $OBJECT_TYPE),
        @("Folder",             (v $folder 'NAME')),
        @("Repository",         (v $repo 'NAME')),
        @("Repository Version", (v $repo 'VERSION')),
        @("Creation Date",      (v $pm 'CREATION_DATE')),
        @("Generated On",       (Get-Date -Format 'MM/dd/yyyy HH:mm:ss')),
        @("",                   ""),
        @("Sources",            "$($sources.Count)"),
        @("Targets",            "$($targets.Count)"),
        @("Transformations",    "$($allTrans.Count)"),
        @("Instances",          "$($instances.Count)"),
        @("Connectors",         "$($connectors.Count)")
    )
    $r = 3
    foreach ($summaryRow in $summaryRows) {
        if ($summaryRow[0] -ne "") {
            $sh.Cells.Item($r,1).Value2    = [string]$summaryRow[0]
            $sh.Cells.Item($r,1).Font.Bold = $true
            $sh.Cells.Item($r,2).Value2    = [string]$summaryRow[1]
        }
        $r++
    }

    # ================================================================
    # Sheet 2 — Source Definitions
    # ================================================================
    $sh = New-Sheet "Source Definitions"
    Write-Header $sh @("Source Name","DB Name","DB Type","Owner","Column Name","Data Type","Precision","Scale","Key Type","Nullable")
    $r = 2
    foreach ($src in $sources) {
        $fields = Get-Children $src 'SOURCEFIELD'
        if ($fields.Count -eq 0) {
            $sh.Cells.Item($r,1).Value2 = (v $src 'NAME')
            $sh.Cells.Item($r,2).Value2 = (v $src 'DBDNAME')
            $sh.Cells.Item($r,3).Value2 = (v $src 'DATABASETYPE')
            $sh.Cells.Item($r,4).Value2 = (v $src 'OWNERNAME')
            $r++; continue
        }
        foreach ($f in $fields) {
            $sh.Cells.Item($r,1).Value2  = (v $src 'NAME')
            $sh.Cells.Item($r,2).Value2  = (v $src 'DBDNAME')
            $sh.Cells.Item($r,3).Value2  = (v $src 'DATABASETYPE')
            $sh.Cells.Item($r,4).Value2  = (v $src 'OWNERNAME')
            $sh.Cells.Item($r,5).Value2  = (v $f 'NAME')
            $sh.Cells.Item($r,6).Value2  = (v $f 'DATATYPE')
            $sh.Cells.Item($r,7).Value2  = (v $f 'PRECISION')
            $sh.Cells.Item($r,8).Value2  = (v $f 'SCALE')
            $sh.Cells.Item($r,9).Value2  = (v $f 'KEYTYPE')
            $sh.Cells.Item($r,10).Value2 = (v $f 'NULLABLE')
            $r++
        }
    }
    AutoFit $sh

    # ================================================================
    # Sheet 3 — Target Definitions
    # ================================================================
    $sh = New-Sheet "Target Definitions"
    Write-Header $sh @("Target Name","DB Type","Column Name","Data Type","Precision","Scale","Key Type","Nullable")
    $r = 2
    foreach ($tgt in $targets) {
        $fields = Get-Children $tgt 'TARGETFIELD'
        foreach ($f in $fields) {
            $sh.Cells.Item($r,1).Value2 = (v $tgt 'NAME')
            $sh.Cells.Item($r,2).Value2 = (v $tgt 'DATABASETYPE')
            $sh.Cells.Item($r,3).Value2 = (v $f 'NAME')
            $sh.Cells.Item($r,4).Value2 = (v $f 'DATATYPE')
            $sh.Cells.Item($r,5).Value2 = (v $f 'PRECISION')
            $sh.Cells.Item($r,6).Value2 = (v $f 'SCALE')
            $sh.Cells.Item($r,7).Value2 = (v $f 'KEYTYPE')
            $sh.Cells.Item($r,8).Value2 = (v $f 'NULLABLE')
            $r++
        }
    }
    AutoFit $sh

    # ================================================================
    # Sheet 4 — Transformations
    # ================================================================
    $sh = New-Sheet "Transformations"
    Write-Header $sh @("Transformation Name","Type","Reusable","Field Name","Data Type","Precision","Scale","Port Type","Expression")
    $r = 2
    foreach ($tr in $allTrans) {
        $fields = Get-Children $tr 'TRANSFORMFIELD'
        if ($fields.Count -eq 0) {
            $sh.Cells.Item($r,1).Value2 = (v $tr 'NAME')
            $sh.Cells.Item($r,2).Value2 = (v $tr 'TYPE')
            $sh.Cells.Item($r,3).Value2 = (v $tr 'REUSABLE')
            $r++; continue
        }
        foreach ($f in $fields) {
            $sh.Cells.Item($r,1).Value2 = (v $tr 'NAME')
            $sh.Cells.Item($r,2).Value2 = (v $tr 'TYPE')
            $sh.Cells.Item($r,3).Value2 = (v $tr 'REUSABLE')
            $sh.Cells.Item($r,4).Value2 = (v $f 'NAME')
            $sh.Cells.Item($r,5).Value2 = (v $f 'DATATYPE')
            $sh.Cells.Item($r,6).Value2 = (v $f 'PRECISION')
            $sh.Cells.Item($r,7).Value2 = (v $f 'SCALE')
            $sh.Cells.Item($r,8).Value2 = (v $f 'PORTTYPE')
            $expr = $f.EXPRESSION
            if ($expr) { $sh.Cells.Item($r,9).Value2 = "$expr" }
            $r++
        }
    }
    # Wrap text in Expression column (col 9) and set reasonable width
    $sh.Columns.Item(9).ColumnWidth  = 60
    $sh.Columns.Item(9).WrapText     = $true
    AutoFit $sh
    $sh.Columns.Item(9).ColumnWidth  = 60   # re-cap after autofit

    # ================================================================
    # Sheet 5 — Mapping Instances
    # ================================================================
    $sh = New-Sheet "Instances"
    Write-Header $sh @("Instance Name","Transformation Name","Transformation Type","Type")
    $r = 2
    foreach ($inst in $instances) {
        $sh.Cells.Item($r,1).Value2 = (v $inst 'NAME')
        $sh.Cells.Item($r,2).Value2 = (v $inst 'TRANSFORMATION_NAME')
        $sh.Cells.Item($r,3).Value2 = (v $inst 'TRANSFORMATION_TYPE')
        $sh.Cells.Item($r,4).Value2 = (v $inst 'TYPE')
        $r++
    }
    AutoFit $sh

    # ================================================================
    # Sheet 6 — Data Flow (Connectors)
    # ================================================================
    $sh = New-Sheet "Data Flow"
    Write-Header $sh @("From Instance","From Field","To Instance","To Field")
    $r = 2
    foreach ($conn in $connectors) {
        $sh.Cells.Item($r,1).Value2 = (v $conn 'FROMINSTANCE')
        $sh.Cells.Item($r,2).Value2 = (v $conn 'FROMFIELD')
        $sh.Cells.Item($r,3).Value2 = (v $conn 'TOINSTANCE')
        $sh.Cells.Item($r,4).Value2 = (v $conn 'TOFIELD')
        $r++
    }
    AutoFit $sh

    # ================================================================
    # Sheet 7 — SQL Queries (Source Qualifier attributes)
    # ================================================================
    $sh = New-Sheet "SQL Queries"
    Write-Header $sh @("Transformation Name","Attribute","Value")
    $sh.Columns.Item(3).ColumnWidth = 80
    $sh.Columns.Item(3).WrapText    = $true
    $r = 2
    foreach ($tr in $allTrans) {
        $attrs = Get-Children $tr 'TABLEATTRIBUTE'
        foreach ($a in $attrs) {
            $val = (v $a 'VALUE')
            if ($val -ne "") {
                $sh.Cells.Item($r,1).Value2 = (v $tr 'NAME')
                $sh.Cells.Item($r,2).Value2 = (v $a 'NAME')
                $sh.Cells.Item($r,3).Value2 = $val
                $r++
            }
        }
    }
    $sh.Columns.Item(1).AutoFit() | Out-Null
    $sh.Columns.Item(2).AutoFit() | Out-Null

    # ================================================================
    # Activate Summary sheet, save, and close
    # ================================================================
    $wb.Sheets.Item("Summary").Activate()

    # Wait for any existing lock on the xlsx to clear before SaveAs
    if (Test-Path $excelFile) {
        $lockWait = 0
        while ($lockWait -lt 60) {
            try {
                $fs = [System.IO.File]::Open($excelFile, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
                $fs.Close(); $fs.Dispose()
                break
            } catch {
                Log "xlsx locked by another process, waiting 5s... ($lockWait/60s)"
                Start-Sleep -Seconds 5; $lockWait += 5
            }
        }
    }

    $wb.SaveAs($excelFile)
    $wb.Close($false)
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)    | Out-Null
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()

    LogSuccess "Transformation document created: $excelFile"
}

# ---------------------------------------------------------------------------
# Build-XmlFromExcel — reads a transform_doc.xlsx and builds an Informatica
# import-ready XML with a new mapping name.
# ---------------------------------------------------------------------------
function Build-XmlFromExcel {
    param([string]$ExcelFile, [string]$NewMappingName)

    if (-not (Test-Path $ExcelFile)) { Error-Exit "Excel file not found: $ExcelFile" }
    if (-not $NewMappingName)        { Error-Exit "NewObjectName is required for buildxml mode." }

    $outXml = "$EXPORT_DIR\${NewMappingName}.xml"
    Log "===== Building XML from Excel ====="
    Log "Excel     : $ExcelFile"
    Log "New name  : $NewMappingName"
    Log "Output    : $outXml"

    # Open Excel
    try { $excel = New-Object -ComObject Excel.Application }
    catch { Error-Exit "Microsoft Excel not available." }
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Open($ExcelFile)

    # Read a sheet into an array of hashtables (row 1 = headers)
    function Read-Sheet {
        param([string]$name)
        try { $sh = $wb.Sheets.Item($name) } catch { return @() }
        $rCount = $sh.UsedRange.Rows.Count
        $cCount = $sh.UsedRange.Columns.Count
        if ($rCount -lt 2) { return @() }
        $hdrs = @()
        for ($c = 1; $c -le $cCount; $c++) {
            $h = $sh.Cells.Item(1,$c).Value2
            $hdrs += if ($null -eq $h) { "Col$c" } else { "$h" }
        }
        $rows = [System.Collections.Generic.List[hashtable]]::new()
        for ($r = 2; $r -le $rCount; $r++) {
            $row = @{}; $hasData = $false
            for ($c = 1; $c -le $cCount; $c++) {
                $raw = $sh.Cells.Item($r,$c).Value2
                # Convert numeric Excel values (doubles) to clean strings
                $sval = if ($null -eq $raw) { "" }
                        elseif ($raw -is [double] -and $raw -eq [math]::Floor($raw)) { "$([int]$raw)" }
                        else { "$raw" }
                $row[$hdrs[$c-1]] = $sval
                if ($sval -ne "") { $hasData = $true }
            }
            if ($hasData) { $rows.Add($row) }
        }
        return $rows
    }

    # Read Summary label-value pairs (col A = label, col B = value, data starts row 3)
    function Read-Summary {
        $sh  = $wb.Sheets.Item("Summary")
        $map = @{}
        for ($r = 3; $r -le $sh.UsedRange.Rows.Count; $r++) {
            $key = $sh.Cells.Item($r,1).Value2
            $val = $sh.Cells.Item($r,2).Value2
            if ($key -and $val) { $map["$key"] = "$val" }
        }
        return $map
    }

    $summary   = Read-Summary
    $srcRows   = Read-Sheet "Source Definitions"
    $tgtRows   = Read-Sheet "Target Definitions"
    $transRows = Read-Sheet "Transformations"
    $sqlRows   = Read-Sheet "SQL Queries"
    $instRows  = Read-Sheet "Instances"
    $flowRows  = Read-Sheet "Data Flow"

    $wb.Close($false); $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null

    # Extract metadata from Summary
    $repoName   = if ($summary['Repository'])         { $summary['Repository'] }         else { $REPO_NAME }
    $repoVer    = if ($summary['Repository Version']) { $summary['Repository Version'] } else { "189" }
    $folderName = if ($summary['Folder'])             { $summary['Folder'] }             else { $FOLDER_NAME }
    $createdOn  = Get-Date -Format "MM/dd/yyyy HH:mm:ss"

    # Group helper
    function Group-By { param($rows, $key)
        $grp = [ordered]@{}
        foreach ($r in $rows) {
            $k = $r[$key]
            if (-not $grp.Contains($k)) { $grp[$k] = [System.Collections.Generic.List[hashtable]]::new() }
            $grp[$k].Add($r)
        }
        return $grp
    }

    $srcGroups   = Group-By $srcRows   "Source Name"
    $tgtGroups   = Group-By $tgtRows   "Target Name"
    $transGroups = Group-By $transRows "Transformation Name"
    $sqlGroups   = Group-By $sqlRows   "Transformation Name"

    # Build XML using XmlDocument
    $doc  = New-Object System.Xml.XmlDocument
    $decl = $doc.CreateXmlDeclaration("1.0","UTF-8",$null)
    $doc.AppendChild($decl) | Out-Null
    # DOCTYPE intentionally omitted — it causes "Internal Error initializing Parser" on import
    # when the DTD cannot be resolved. pmrep does not require it for objectimport.

    $pm = $doc.CreateElement("POWERMART")
    $pm.SetAttribute("CREATION_DATE", $createdOn)
    $pm.SetAttribute("REPOSITORY_VERSION", "$repoVer.98")
    $doc.AppendChild($pm) | Out-Null

    $repoEl = $doc.CreateElement("REPOSITORY")
    $repoEl.SetAttribute("NAME",         $repoName)
    $repoEl.SetAttribute("VERSION",      $repoVer)
    $repoEl.SetAttribute("CODEPAGE",     "UTF-8")
    $repoEl.SetAttribute("DATABASETYPE", "Oracle")
    $pm.AppendChild($repoEl) | Out-Null

    $folderEl = $doc.CreateElement("FOLDER")
    $folderEl.SetAttribute("NAME",        $folderName)
    $folderEl.SetAttribute("GROUP",       "")
    $folderEl.SetAttribute("SHARED",      "NOTSHARED")
    $folderEl.SetAttribute("DESCRIPTION", "")
    $repoEl.AppendChild($folderEl) | Out-Null

    # ---- SOURCE elements ----
    foreach ($srcName in $srcGroups.Keys) {
        if (-not $srcName) { continue }
        $firstRow = $srcGroups[$srcName][0]
        $srcEl = $doc.CreateElement("SOURCE")
        $srcEl.SetAttribute("NAME",         $srcName)
        $srcEl.SetAttribute("BUSINESSNAME", "")
        $srcEl.SetAttribute("DATABASETYPE", $firstRow["DB Type"])
        $srcEl.SetAttribute("DBDNAME",      $firstRow["DB Name"])
        $srcEl.SetAttribute("DESCRIPTION",  "")
        $srcEl.SetAttribute("OBJECTVERSION","1")
        $srcEl.SetAttribute("OWNERNAME",    $firstRow["Owner"])
        foreach ($frow in $srcGroups[$srcName]) {
            if (-not $frow["Column Name"]) { continue }
            $ff = $doc.CreateElement("SOURCEFIELD")
            $ff.SetAttribute("NAME",      $frow["Column Name"])
            $ff.SetAttribute("DATATYPE",  $frow["Data Type"])
            $ff.SetAttribute("PRECISION", $frow["Precision"])
            $ff.SetAttribute("SCALE",     $frow["Scale"])
            $ff.SetAttribute("KEYTYPE",   $frow["Key Type"])
            $ff.SetAttribute("NULLABLE",  $frow["Nullable"])
            $ff.SetAttribute("BUSINESSNAME",""); $ff.SetAttribute("DESCRIPTION","")
            $ff.SetAttribute("FIELDNUMBER","1"); $ff.SetAttribute("FIELDPROPERTY","0")
            $ff.SetAttribute("FIELDTYPE","ELEMITEM"); $ff.SetAttribute("HIDDEN","NO")
            $ff.SetAttribute("LENGTH","0"); $ff.SetAttribute("LEVEL","0")
            $ff.SetAttribute("OCCURS","0"); $ff.SetAttribute("OFFSET","0")
            $ff.SetAttribute("PHYSICALLENGTH","0"); $ff.SetAttribute("PHYSICALOFFSET","0")
            $ff.SetAttribute("PICTURETEXT",""); $ff.SetAttribute("USAGE_FLAGS","")
            $srcEl.AppendChild($ff) | Out-Null
        }
        $folderEl.AppendChild($srcEl) | Out-Null
    }

    # ---- TARGET elements ----
    foreach ($tgtName in $tgtGroups.Keys) {
        if (-not $tgtName) { continue }
        $firstRow = $tgtGroups[$tgtName][0]
        $tgtEl = $doc.CreateElement("TARGET")
        $tgtEl.SetAttribute("NAME",         $tgtName)
        $tgtEl.SetAttribute("BUSINESSNAME", "")
        $tgtEl.SetAttribute("CONSTRAINT",   "")
        $tgtEl.SetAttribute("DATABASETYPE", $firstRow["DB Type"])
        $tgtEl.SetAttribute("DESCRIPTION",  "")
        $tgtEl.SetAttribute("OBJECTVERSION","1")
        $tgtEl.SetAttribute("TABLEOPTIONS", "")
        foreach ($frow in $tgtGroups[$tgtName]) {
            if (-not $frow["Column Name"]) { continue }
            $ff = $doc.CreateElement("TARGETFIELD")
            $ff.SetAttribute("NAME",      $frow["Column Name"])
            $ff.SetAttribute("DATATYPE",  $frow["Data Type"])
            $ff.SetAttribute("PRECISION", $frow["Precision"])
            $ff.SetAttribute("SCALE",     $frow["Scale"])
            $ff.SetAttribute("KEYTYPE",      $frow["Key Type"])
            $ff.SetAttribute("NULLABLE",     $frow["Nullable"])
            $ff.SetAttribute("BUSINESSNAME", "")
            $ff.SetAttribute("DESCRIPTION",  "")
            $ff.SetAttribute("FIELDNUMBER",  "1")
            $ff.SetAttribute("PICTURETEXT",  "")
            $tgtEl.AppendChild($ff) | Out-Null
        }
        $folderEl.AppendChild($tgtEl) | Out-Null
    }

    # ---- TRANSFORMATION elements (folder level) ----
    foreach ($trName in $transGroups.Keys) {
        if (-not $trName) { continue }
        $firstRow = $transGroups[$trName][0]
        $trEl = $doc.CreateElement("TRANSFORMATION")
        $trEl.SetAttribute("NAME",        $trName)
        $trEl.SetAttribute("TYPE",        $firstRow["Type"])
        $trEl.SetAttribute("REUSABLE",    $firstRow["Reusable"])
        $trEl.SetAttribute("DESCRIPTION", "")
        $trEl.SetAttribute("OBJECTVERSION","1")
        foreach ($frow in $transGroups[$trName]) {
            if (-not $frow["Field Name"]) { continue }
            $ff = $doc.CreateElement("TRANSFORMFIELD")
            $ff.SetAttribute("NAME",      $frow["Field Name"])
            $ff.SetAttribute("DATATYPE",  $frow["Data Type"])
            $ff.SetAttribute("PRECISION", $frow["Precision"])
            $ff.SetAttribute("SCALE",     $frow["Scale"])
            $ff.SetAttribute("PORTTYPE",  $frow["Port Type"])
            $ff.SetAttribute("DESCRIPTION","")
            if ($frow["Expression"] -ne "") { $ff.SetAttribute("EXPRESSION", $frow["Expression"]) }
            $trEl.AppendChild($ff) | Out-Null
        }
        # Add SQL / table attributes from SQL Queries sheet
        if ($sqlGroups.Contains($trName)) {
            foreach ($sq in $sqlGroups[$trName]) {
                $ta = $doc.CreateElement("TABLEATTRIBUTE")
                $ta.SetAttribute("NAME",  $sq["Attribute"])
                $ta.SetAttribute("VALUE", $sq["Value"])
                $trEl.AppendChild($ta) | Out-Null
            }
        }
        $folderEl.AppendChild($trEl) | Out-Null
    }

    # ---- MAPPING element ----
    $mapEl = $doc.CreateElement("MAPPING")
    $mapEl.SetAttribute("NAME",         $NewMappingName)
    $mapEl.SetAttribute("DESCRIPTION",  "")
    $mapEl.SetAttribute("OBJECTVERSION","1")
    $mapEl.SetAttribute("ISVALID",      "YES")

    # INSTANCE elements
    foreach ($ir in $instRows) {
        if (-not $ir["Instance Name"]) { continue }
        $instEl = $doc.CreateElement("INSTANCE")
        $instEl.SetAttribute("NAME",                 $ir["Instance Name"])
        $instEl.SetAttribute("TRANSFORMATION_NAME",  $ir["Transformation Name"])
        $instEl.SetAttribute("TRANSFORMATION_TYPE",  $ir["Transformation Type"])
        $instEl.SetAttribute("TYPE",                 $ir["Type"])
        $instEl.SetAttribute("DESCRIPTION",          "")
        $mapEl.AppendChild($instEl) | Out-Null
    }

    # Build instance-name → transformation-type lookup for CONNECTOR type attributes
    $instTypeLookup = @{}
    foreach ($ir in $instRows) {
        $n = $ir["Instance Name"]
        $t = $ir["Transformation Type"]
        if ($n -and $t) { $instTypeLookup[$n] = $t }
    }

    # CONNECTOR elements — FROMINSTANCETYPE and TOINSTANCETYPE are required by the DTD
    foreach ($cr in $flowRows) {
        if (-not $cr["From Instance"]) { continue }
        $fromType = if ($instTypeLookup.ContainsKey($cr["From Instance"])) { $instTypeLookup[$cr["From Instance"]] } else { "" }
        $toType   = if ($instTypeLookup.ContainsKey($cr["To Instance"]))   { $instTypeLookup[$cr["To Instance"]] }   else { "" }
        $connEl = $doc.CreateElement("CONNECTOR")
        $connEl.SetAttribute("FROMINSTANCE",     $cr["From Instance"])
        $connEl.SetAttribute("FROMINSTANCETYPE", $fromType)
        $connEl.SetAttribute("FROMFIELD",        $cr["From Field"])
        $connEl.SetAttribute("TOINSTANCE",       $cr["To Instance"])
        $connEl.SetAttribute("TOINSTANCETYPE",   $toType)
        $connEl.SetAttribute("TOFIELD",          $cr["To Field"])
        $mapEl.AppendChild($connEl) | Out-Null
    }

    $folderEl.AppendChild($mapEl) | Out-Null

    # Save with indentation
    # Save without DOCTYPE first (CreateDocumentType tries to load the DTD from disk)
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent             = $true
    $settings.IndentChars        = "    "
    $settings.Encoding           = [System.Text.Encoding]::UTF8
    $settings.OmitXmlDeclaration = $false
    $writer = [System.Xml.XmlWriter]::Create($outXml, $settings)
    $doc.Save($writer)
    $writer.Flush(); $writer.Close()

    # Inject DOCTYPE after the XML declaration — pmrep requires it to identify the
    # POWERMART schema; without it pmrep uses its internal schema which doesn't
    # declare the POWERMART element. Run-Import copies the correct DTD alongside.
    $raw = [System.IO.File]::ReadAllText($outXml, [System.Text.Encoding]::UTF8)
    $raw = $raw -replace '(<\?xml[^?]*\?\>)', "`$1`n<!DOCTYPE POWERMART SYSTEM `"powrmart.dtd`">"
    [System.IO.File]::WriteAllText($outXml, $raw, [System.Text.Encoding]::UTF8)

    LogSuccess "XML file created: $outXml ($([Math]::Round((Get-Item $outXml).Length/1KB,1)) KB)"
    LogSuccess "Mapping name    : $NewMappingName"
    LogSuccess "Ready to import : .\infa_skill.ps1 -Mode import -InputXml `"$outXml`""
}

# ---------------------------------------------------------------------------
# Build-HighLevelFlowDoc - parses exported XML and writes a Mermaid flowchart
# ---------------------------------------------------------------------------
function Build-HighLevelFlowDoc {
    param([string]$XmlFile)

    if (-not (Test-Path $XmlFile)) { Error-Exit "XML not found for flow doc generation: $XmlFile" }

    Log "===== Building High-Level Flow Document ====="
    Log "Source XML : $XmlFile"

    $xml    = [xml](Get-Content $XmlFile -Raw)
    $folder = $xml.POWERMART.REPOSITORY.FOLDER
    if ($folder -is [array]) { $folder = $folder[0] }

    $allMappings = @($folder.MAPPING)
    $mapping = $allMappings | Where-Object { $_.NAME -eq $OBJECT_NAME } | Select-Object -First 1
    if (-not $mapping) { $mapping = $allMappings | Select-Object -First 1 }
    if (-not $mapping) { Error-Exit "No mapping found in XML: $XmlFile" }

    function Get-Kids { param($p, $t)
        if ($null -eq $p) { return @() }
        $n = $p.$t
        if ($null -eq $n) { return @() }
        if ($n -is [System.Xml.XmlElement]) { return @($n) }
        return @($n)
    }

    $instances  = Get-Kids $mapping 'INSTANCE'
    $connectors = Get-Kids $mapping 'CONNECTOR'
    $allTrans   = (Get-Kids $folder 'TRANSFORMATION') + (Get-Kids $mapping 'TRANSFORMATION')

    $transLookup = @{}
    foreach ($tr in $allTrans) { if ($tr.NAME) { $transLookup[$tr.NAME] = $tr } }

    function Get-TAttr { param($tr, [string]$n)
        if ($null -eq $tr) { return "" }
        foreach ($a in (Get-Kids $tr 'TABLEATTRIBUTE')) {
            if ($a.NAME -eq $n -and $a.VALUE) { return $a.VALUE.Trim() }
        }
        return ""
    }

    function Clip { param([string]$s, [int]$max = 55)
        $s = ($s -replace '\s+', ' ').Trim()
        if ($s.Length -gt $max) { return $s.Substring(0, $max) + "..." }
        return $s
    }

    function SafeLabel { param([string]$s)
        return ($s -replace '"', "'" -replace '[{}\[\]<>|&]', ' ').Trim()
    }

    function Get-Detail { param($tr, [string]$type)
        if ($type -match 'Source Qualifier') {
            $sql = Get-TAttr $tr "Sql Query"
            if ($sql) { return "(custom SQL)" }
            return ""
        }
        if ($type -match 'Filter') {
            $v = Get-TAttr $tr "Filter Condition"
            if ($v) { return SafeLabel (Clip $v) }
            return ""
        }
        if ($type -match 'Update Strategy') {
            $v = Get-TAttr $tr "Update Strategy Expression"
            if ($v) { return SafeLabel (Clip $v) }
            return ""
        }
        if ($type -match 'Lookup') {
            $v = Get-TAttr $tr "Lookup table name"
            if ($v) { return "lkp: $(SafeLabel $v)" }
            return ""
        }
        if ($type -match 'Aggregator') {
            $gbs = @(Get-Kids $tr 'TRANSFORMFIELD' | Where-Object { $_.PORTTYPE -eq 'GROUP BY' } | ForEach-Object { $_.NAME })
            if ($gbs.Count) {
                $top = $gbs[0..([Math]::Min(2, $gbs.Count - 1))] -join ', '
                return "GROUP BY: $top"
            }
            return ""
        }
        if ($type -match 'Joiner') {
            $v = Get-TAttr $tr "Join Condition"
            if ($v) { return SafeLabel (Clip $v 45) }
            return ""
        }
        return ""
    }

    # Assign short node IDs and build Mermaid node declarations
    $nodeId   = @{}
    $nodeDecl = [System.Collections.Generic.List[string]]::new()
    $idx = 0
    foreach ($inst in $instances) {
        $id    = "N$idx"; $idx++
        $iName = "$($inst.NAME)"
        $tName = "$($inst.TRANSFORMATION_NAME)"
        $type  = "$($inst.TRANSFORMATION_TYPE)"
        $nodeId[$iName] = $id

        $tr     = $transLookup[$tName]
        $detail = Get-Detail -tr $tr -type $type
        $lbl    = if ($detail) { "$(SafeLabel $iName)\n$(SafeLabel $detail)" } else { SafeLabel $iName }

        if ($type -match 'Source Definition') {
            $nodeDecl.Add("    $id[(`"Source: $(SafeLabel $tName)`")]")
        } elseif ($type -match 'Target Definition') {
            $nodeDecl.Add("    $id[(`"Target: $(SafeLabel $tName)`")]")
        } elseif ($type -match 'Router') {
            $nodeDecl.Add("    $id{`"$lbl`"}")
        } elseif ($type -match 'Stored Procedure') {
            $nodeDecl.Add("    $id[[`"$lbl`"]]")
        } elseif ($type -match 'Mapplet') {
            $nodeDecl.Add("    $id[[`"$lbl`"]]")
        } else {
            $nodeDecl.Add("    $id[`"$lbl`"]")
        }
    }

    # Deduplicate connectors to instance-level edges (many field-level connectors per pair)
    $seenEdges = [System.Collections.Generic.HashSet[string]]::new()
    $edges     = [System.Collections.Generic.List[hashtable]]::new()
    foreach ($conn in $connectors) {
        $key = "$($conn.FROMINSTANCE)|$($conn.TOINSTANCE)"
        if ($seenEdges.Add($key)) {
            $edges.Add(@{ From = "$($conn.FROMINSTANCE)"; To = "$($conn.TOINSTANCE)" })
        }
    }

    # Compose Mermaid markdown
    $md = [System.Collections.Generic.List[string]]::new()
    $md.Add("# $OBJECT_NAME High-Level Data Flow")
    $md.Add("")
    $md.Add('```mermaid')
    $md.Add("flowchart LR")
    foreach ($d in $nodeDecl) { $md.Add($d) }
    $md.Add("")
    foreach ($e in $edges) {
        $f = $nodeId[$e.From]; $t = $nodeId[$e.To]
        if ($f -and $t) { $md.Add("    $f --> $t") }
    }
    $md.Add('```')

    $outFile = "$EXPORT_DIR\${OBJECT_NAME}_high_level_flow.md"
    $utf8    = New-Object System.Text.UTF8Encoding $false
    [System.IO.File]::WriteAllText($outFile, ($md -join "`n"), $utf8)

    LogSuccess "High-level flow document created: $outFile"
}

# ---------------------------------------------------------------------------
# Push-ToGitHub - uploads a single file to a GitHub repo via REST API.
# Creates the file if it doesn't exist; updates (with the existing SHA) if it does.
# ---------------------------------------------------------------------------
function Push-ToGitHub {
    param(
        [string]$FilePath,
        [string]$RepoPath,
        [string]$CommitMsg = ""
    )

    if (-not $GH_TOKEN)    { Error-Exit "GITHUB_TOKEN not configured. Add GITHUB_TOKEN=<token> to .env or pass -GitHubToken." }
    if (-not $GH_REPO_PATH) { Error-Exit "GITHUB_REPO not configured. Add GITHUB_REPO=owner/repo (or a full URL) to .env or pass -GitHubRepo." }
    if (-not (Test-Path $FilePath)) { Error-Exit "File not found for GitHub upload: $FilePath" }

    $fileName = [System.IO.Path]::GetFileName($FilePath)
    $msg      = if ($CommitMsg) { $CommitMsg } else { "Update $fileName via infa_skill" }
    $apiUrl   = "$GH_API_BASE/repos/$GH_REPO_PATH/contents/$RepoPath"

    $headers = @{
        "Authorization" = "Bearer $GH_TOKEN"
        "Accept"        = "application/vnd.github+json"
        "User-Agent"    = "infa-skill-powershell"
    }

    # Check if the file already exists on the target branch so we can supply SHA for update.
    # Must pass ?ref= otherwise GitHub returns the default branch, not $GH_BRANCH.
    $existingSha = $null
    try {
        $existing    = Invoke-RestMethod -Uri "$apiUrl`?ref=$GH_BRANCH" -Headers $headers -Method Get -ErrorAction Stop
        $existingSha = $existing.sha
        if ($existingSha) {
            Log "GitHub: '$RepoPath' exists on '$GH_BRANCH' (SHA $($existingSha.Substring(0,8))...) - updating."
        } else {
            Log "GitHub: '$RepoPath' GET returned 200 but no SHA - will attempt create."
        }
    } catch {
        $sc = $_.Exception.Response.StatusCode.value__
        if ($sc -eq 404) {
            Log "GitHub: '$RepoPath' not found on '$GH_BRANCH' - creating."
        } else {
            LogWarn "GitHub: GET check returned HTTP $sc - attempting create anyway."
        }
    }

    # Read file bytes with retry in case a COM/process lock hasn't cleared yet
    $bytes = $null
    for ($attempt = 1; $attempt -le 8; $attempt++) {
        try {
            $bytes = [System.IO.File]::ReadAllBytes($FilePath)
            break
        } catch [System.IO.IOException] {
            if ($attempt -eq 8) { Error-Exit "Cannot read file for upload (still locked after retries): $FilePath" }
            Log "File locked by another process, retrying in 5s... (attempt $attempt)"
            Start-Sleep -Seconds 5
        }
    }
    $content = [Convert]::ToBase64String($bytes)

    $body = [ordered]@{
        message = $msg
        content = $content
        branch  = $GH_BRANCH
    }
    if ($existingSha) { $body.sha = $existingSha }

    $bodyJson = $body | ConvertTo-Json -Depth 5

    try {
        $result = Invoke-RestMethod -Uri $apiUrl -Headers $headers -Method Put -Body $bodyJson -ContentType "application/json" -ErrorAction Stop
        LogSuccess "GitHub upload OK : $($result.content.html_url)"
    } catch {
        $sc  = $_.Exception.Response.StatusCode.value__
        $raw = ""
        try {
            $stream = $_.Exception.Response.GetResponseStream()
            $reader = New-Object System.IO.StreamReader($stream)
            $raw    = $reader.ReadToEnd()
        } catch {}
        Error-Exit "GitHub upload failed (HTTP $sc): $($_.Exception.Message)`n  $raw"
    }
}

# ---------------------------------------------------------------------------
# Push-FilesToGitHub - uploads the XML and/or Excel artefacts for $OBJECT_NAME
# ---------------------------------------------------------------------------
function Push-FilesToGitHub {
    param([string[]]$Files)

    Log "===== GitHub Upload  Repo: $GH_REPO_PATH  API: $GH_API_BASE  Branch: $GH_BRANCH  Path: $GH_PATH ====="

    foreach ($f in $Files) {
        if (-not (Test-Path $f)) { LogWarn "Skipping (not found): $f"; continue }
        $fname    = [System.IO.Path]::GetFileName($f)
        $repoPath = "$GH_PATH/$FOLDER_NAME/$fname"
        Log "Uploading: $fname -> $repoPath"
        Push-ToGitHub -FilePath $f -RepoPath $repoPath -CommitMsg "[$OBJECT_NAME] $fname via infa_skill"
    }
}

# ===== ENTRY POINT =====
Log "===== Informatica Skill Started  Mode: $Mode  Object: $OBJECT_NAME ====="
Log "Repository : $REPO_NAME  Domain: $DOMAIN_NAME  User: $USERNAME"
Log "Script log : $SCRIPT_LOG"

switch ($Mode) {

    "export" {
        Log "Object : $OBJECT_NAME  Type: $OBJECT_TYPE  Folder: $FOLDER_NAME"
        Run-Export
    }

    "import" {
        $resolvedXml  = if ($InputXml)    { $InputXml }    else { $DEFAULT_IMPORT_XML }
        $resolvedCtrl = if ($ControlFile) { $ControlFile } else { $DEFAULT_CTRL_FILE }
        Log "Import XML : $resolvedXml"
        Log "Control    : $resolvedCtrl"
        Run-Import -XmlFile $resolvedXml -CtrlFile $resolvedCtrl -Retain $RetainPersistent.IsPresent
    }

    "doc" {
        $xmlToDoc = if ($InputXml) { $InputXml } else { $OUTPUT_XML }
        Build-TransformDoc -XmlFile $xmlToDoc
    }

    "exportdoc" {
        Log "Object : $OBJECT_NAME  Type: $OBJECT_TYPE  Folder: $FOLDER_NAME"
        Run-Export
        Build-TransformDoc    -XmlFile $OUTPUT_XML
        Build-HighLevelFlowDoc -XmlFile $OUTPUT_XML
        if ($UploadToGitHub) {
            $xlsxFile = "$EXPORT_DIR\${OBJECT_NAME}_transform_doc.xlsx"
            $mdFile   = "$EXPORT_DIR\${OBJECT_NAME}_high_level_flow.md"
            Push-FilesToGitHub -Files @($OUTPUT_XML, $xlsxFile, $mdFile)
        }
    }

    "flowdoc" {
        $xmlSrc = if ($InputXml) { $InputXml } else { $OUTPUT_XML }
        Build-HighLevelFlowDoc -XmlFile $xmlSrc
        if ($UploadToGitHub) {
            $mdFile = "$EXPORT_DIR\${OBJECT_NAME}_high_level_flow.md"
            Push-FilesToGitHub -Files @($mdFile)
        }
    }

    "buildxml" {
        $srcExcel  = if ($ExcelFile)      { $ExcelFile }      else { "$EXPORT_DIR\${OBJECT_NAME}_transform_doc.xlsx" }
        $newName   = if ($NewObjectName)  { $NewObjectName }  else { $OBJECT_NAME }
        Log "Excel     : $srcExcel"
        Log "New name  : $newName"
        Build-XmlFromExcel -ExcelFile $srcExcel -NewMappingName $newName
        if ($UploadToGitHub) {
            $builtXml = "$EXPORT_DIR\${newName}.xml"
            Push-FilesToGitHub -Files @($builtXml)
        }
    }

    "github" {
        # Collect files to upload: explicit paths, or derive from object name
        $filesToUpload = [System.Collections.Generic.List[string]]::new()

        if ($InputXml  -and (Test-Path $InputXml))  { $filesToUpload.Add((Resolve-Path $InputXml).Path) }
        if ($ExcelFile -and (Test-Path $ExcelFile)) { $filesToUpload.Add((Resolve-Path $ExcelFile).Path) }

        if ($filesToUpload.Count -eq 0) {
            # If ObjectName looks like a filename (has an extension), search common locations
            if ([System.IO.Path]::HasExtension($OBJECT_NAME)) {
                $searchDirs = @($EXPORT_DIR, $PSScriptRoot, (Get-Location).Path)
                foreach ($dir in $searchDirs) {
                    $candidate = Join-Path $dir $OBJECT_NAME
                    if (Test-Path $candidate) { $filesToUpload.Add((Resolve-Path $candidate).Path); break }
                }
                # Also accept it as a bare absolute/relative path
                if ($filesToUpload.Count -eq 0 -and (Test-Path $OBJECT_NAME)) {
                    $filesToUpload.Add((Resolve-Path $OBJECT_NAME).Path)
                }
            }

            if ($filesToUpload.Count -eq 0) {
                # Default: upload the standard XML and xlsx artefacts for the named object
                $xmlFile  = "$EXPORT_DIR\${OBJECT_NAME}.xml"
                $xlsxFile = "$EXPORT_DIR\${OBJECT_NAME}_transform_doc.xlsx"
                if (Test-Path $xmlFile)  { $filesToUpload.Add($xmlFile) }
                if (Test-Path $xlsxFile) { $filesToUpload.Add($xlsxFile) }
            }
        }

        if ($filesToUpload.Count -eq 0) {
            Error-Exit "No files found to upload for '$OBJECT_NAME'. Run export/exportdoc first, or pass -InputXml/-ExcelFile."
        }

        Push-FilesToGitHub -Files $filesToUpload
    }
}
