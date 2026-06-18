# =============================================================================
# Informatica PowerCenter - Object Export / Import Script (PowerShell / Windows)
# Converted from: infa_export_import_objects
# Usage:
#   Export: .\infa_export_import_objects.ps -Mode export -ObjectName <name> [-ObjectType <type>] [-FolderName <folder>]
#   Import: .\infa_export_import_objects.ps -Mode import -ObjectName <name> [-ControlFile <path>] [-RetainPersistent]
#           .\infa_export_import_objects.ps -Mode import -InputXml <path>   [-ControlFile <path>] [-RetainPersistent]
#
# Examples:
#   .\infa_export_import_objects.ps -Mode export -ObjectName m_DIM_AUCTION_HUB
#   .\infa_export_import_objects.ps -Mode export -ObjectName wf_OVT_LOAD -ObjectType workflow
#   .\infa_export_import_objects.ps -Mode import -ObjectName m_DIM_AUCTION_HUB
#   .\infa_export_import_objects.ps -Mode import -InputXml C:\path\to\custom.xml -ControlFile C:\path\to\ctrl.xml
# =============================================================================
param(
    [ValidateSet("export","import","sessiondoc")]
    [string]$Mode           = "export",  # export | import | sessiondoc

    # Export object overrides (optional — defaults to config section below)
    [string]$ObjectName     = "",        # override $OBJECT_NAME
    [string]$ObjectType     = "",        # override $OBJECT_TYPE
    [string]$FolderName     = "",        # override $FOLDER_NAME

    # Import-specific overrides (optional — defaults to config section below)
    [string]$InputXml       = "",        # -i <input_xml_file_name>
    [string]$ControlFile    = "",        # -c <control_file_name>
    [switch]$RetainPersistent            # -p  retain persistent value
)

# ===== USER CONFIGURATION =====
$REPO_NAME       = "RepSvcDev"        # Repository service name
$DOMAIN_NAME     = "DEVDOMG"          # Domain name
$INFA_USERDOMAIN = "infa_users"

# Credentials — loaded from .env file; values below are fallbacks only
$USERNAME        = "sxinaganti"
$PASSWORD        = '''*****'''

# ===== LOAD CREDENTIALS FROM .env FILE =====
# .env file location: same directory as this script
# Format:  KEY=VALUE  (one per line, # = comment, no quotes needed around values)
$ENV_FILE = Join-Path $PSScriptRoot ".env"
if (Test-Path $ENV_FILE) {
    Get-Content $ENV_FILE | ForEach-Object {
        $line = $_.Trim()
        if ($line -and $line -notmatch '^\s*#') {
            $parts = $line -split '=', 2
            if ($parts.Count -eq 2) {
                $key   = $parts[0].Trim()
                $value = $parts[1].Trim()
                switch ($key) {
                    'INFA_USERNAME' { $USERNAME = $value }
                    'INFA_PASSWORD' { $PASSWORD = $value }
                }
            }
        }
    }
    Write-Host "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [INFO]    Credentials loaded from: $ENV_FILE"
} else {
    Write-Host "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [WARN]    .env file not found at $ENV_FILE - using fallback credentials."
}

# Object details (export) — defaults; overridden by -ObjectName / -ObjectType / -FolderName params
$OBJECT_NAME = "m_TEST_PROD_DATA_COPY"
$OBJECT_TYPE = "mapping"
$FOLDER_NAME = "OVT"

if ($ObjectName) { $OBJECT_NAME = $ObjectName }
if ($ObjectType) { $OBJECT_TYPE = $ObjectType }
if ($FolderName) { $FOLDER_NAME = $FolderName }

# pmrep executable — must match repository version (189.98 = 10.5.8)
# CommandLineUtilities pmrep (639 KB) is an older build and fails objectimport with
# "Internal Error encountered in initializing Parser" against a 10.5.8 repository.
$PMREP_HOME  = "C:\Informatica\CDIPC_Client\clients\DeveloperClient\pcutils\10.5.8"
$PMREP       = "$PMREP_HOME\pmrep.exe"

# DTD ships alongside the 10.5.8 pmrep.exe — no separate copy needed
$POWRMART_DTD = "$PMREP_HOME\powrmart.dtd"

# Base directories — all file paths are derived from OBJECT_NAME automatically
$EXPORT_DIR  = "C:\users\sxinaganti\claud_infa\temp\infa_exports"
$LOG_DIR     = "C:\users\sxinaganti\claud_infa\temp\infa_logs"
$TS          = Get-Date -Format 'yyyyMMdd_HHmmss'

# Export output files — derived from OBJECT_NAME
$OUTPUT_XML       = "$EXPORT_DIR\${OBJECT_NAME}.xml"
$EXPORT_PMREP_LOG = "$LOG_DIR\${OBJECT_NAME}_export_${TS}.log"

# Import default files (overridden by -InputXml / -ControlFile params)
$DEFAULT_IMPORT_XML   = "$EXPORT_DIR\${OBJECT_NAME}.xml"
$DEFAULT_CONTROL_FILE = "C:\users\sxinaganti\claud_infa\import_control.xml"
$IMPORT_PMREP_LOG     = "$LOG_DIR\${OBJECT_NAME}_import_${TS}.log"

# Script-level log — derived from Mode and OBJECT_NAME
$SCRIPT_LOG = "$LOG_DIR\pmrep_${Mode}_${OBJECT_NAME}_${TS}.log"

# ===== ENVIRONMENT SETTINGS =====
$env:INFA_SKIP_SENSITIVE_DATA = "yes"
$env:INFA_DOMAINS_FILE        = "C:\Informatica\CDIPC_Client\clients\PowerCenterClient\domains.infa"
$env:INFA_TRUSTSTORE          = "C:\informatica\security"
$env:INFA_TRUSTSTORE_PASSWORD = "&TF99*NvRkuus2Mrev%ZAUEYnM&*EdWE8sP*"

# ===== ENSURE DIRECTORIES EXIST =====
foreach ($dir in @(
    (Split-Path $OUTPUT_XML           -Parent),
    (Split-Path $EXPORT_PMREP_LOG     -Parent),
    (Split-Path $DEFAULT_CONTROL_FILE -Parent),
    (Split-Path $IMPORT_PMREP_LOG     -Parent),
    (Split-Path $SCRIPT_LOG           -Parent)
)) {
    if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
}

# ===== LOGGING FUNCTIONS =====
function Log {
    param([string]$Message)
    $line = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [INFO]    $Message"
    Write-Host $line
    Add-Content -Path $SCRIPT_LOG -Value $line
}

function LogWarn {
    param([string]$Message)
    $line = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [WARN]    $Message"
    Write-Host $line -ForegroundColor Yellow
    Add-Content -Path $SCRIPT_LOG -Value $line
}

function LogError {
    param([string]$Message)
    $line = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [ERROR]   $Message"
    Write-Host $line -ForegroundColor Red
    Add-Content -Path $SCRIPT_LOG -Value $line
}

function LogSuccess {
    param([string]$Message)
    $line = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [SUCCESS] $Message"
    Write-Host $line -ForegroundColor Green
    Add-Content -Path $SCRIPT_LOG -Value $line
}

function Error-Exit {
    param([string]$Message)
    LogError $Message
    LogError "Script log: $SCRIPT_LOG"
    exit 1
}

# ===== VERIFY pmrep.exe =====
if (-not (Test-Path $PMREP)) {
    Error-Exit "pmrep.exe not found at: $PMREP. Update PMREP_HOME to match your Informatica install path."
}

# ---------------------------------------------------------------------------
# Invoke-PmrepCommands
# Pipes commands to pmrep via stdin — avoids 'pmrep script' which is
# unsupported in some versions. pmrep parses quoted arguments from stdin
# the same way it does from a file, so 'Latha$276' is handled correctly.
# ---------------------------------------------------------------------------
function Invoke-PmrepCommands {
    param([string[]]$Commands)

    $Commands | ForEach-Object {
        $masked = $_ -replace '(-x\s+)\S+', '$1*****'
        Log "  pmrep> $masked"
    }

    $inputText = $Commands -join "`n"
    $output    = $inputText | & $PMREP
    $rc        = $LASTEXITCODE

    if ($output) {
        $output | ForEach-Object { Add-Content -Path $SCRIPT_LOG -Value "  [pmrep] $_" }
    }

    return [PSCustomObject]@{ Output = $output; ExitCode = $rc }
}

# ---------------------------------------------------------------------------
# Run-Export
# pmrep objectexport:
#   -n <object_name>  -o <object_type>  -f <folder>
#   -m (pk-fk)  -s (shortcuts)  -b (non-reusable)  -r (reusable)
#   -u <xml_output>  -l <log>
# ---------------------------------------------------------------------------
function Run-Export {
    Log "===== pmrep objectexport ====="
    Log "Object     : $OBJECT_NAME  Type: $OBJECT_TYPE  Folder: $FOLDER_NAME"
    Log "Output XML : $OUTPUT_XML"
    Log "pmrep log  : $EXPORT_PMREP_LOG"

    $connectCmd = "connect -r $REPO_NAME -d $DOMAIN_NAME -n $USERNAME -x $PASSWORD -s $INFA_USERDOMAIN"
    $exportCmd  = "objectexport " +
                  "-n `"$OBJECT_NAME`" " +
                  "-o $OBJECT_TYPE " +
                  "-f `"$FOLDER_NAME`" " +
                  "-m -s -b -r " +
                  "-u `"$OUTPUT_XML`" " +
                  "-l `"$EXPORT_PMREP_LOG`""

    Log "Connecting and running export..."
    $result = Invoke-PmrepCommands -Commands @(
        $connectCmd,
        $exportCmd,
        "disconnect",
        "exit"
    )

    $fileOk = (Test-Path $OUTPUT_XML) -and ((Get-Item $OUTPUT_XML).Length -gt 0)

    if (-not $fileOk) {
        if ($result.Output) { $result.Output | ForEach-Object { LogError "pmrep: $_" } }
        if (Test-Path $EXPORT_PMREP_LOG) {
            LogError "--- pmrep export log ($EXPORT_PMREP_LOG) ---"
            Get-Content $EXPORT_PMREP_LOG | ForEach-Object { LogError "  $_" }
        }
        Error-Exit "Export failed (exit code: $($result.ExitCode)) - no output file created."
    }

    if ($result.ExitCode -ne 0) { LogWarn "Export completed with warnings (exit code: $($result.ExitCode))." }

    # Copy the correct-version DTD alongside the XML so pmrep's parser can resolve
    # the relative "powrmart.dtd" reference in the DOCTYPE declaration at import time.
    $exportDir = Split-Path $OUTPUT_XML -Parent
    Copy-Item $POWRMART_DTD -Destination $exportDir -Force
    Log "Copied powrmart.dtd (10.5.8) to export directory."

    LogSuccess "Export completed."
    LogSuccess "  XML File  : $OUTPUT_XML ($([Math]::Round((Get-Item $OUTPUT_XML).Length / 1KB, 1)) KB)"
    LogSuccess "  pmrep log : $EXPORT_PMREP_LOG"
    LogSuccess "  Script log: $SCRIPT_LOG"
}

# ---------------------------------------------------------------------------
# Run-Import
# pmrep objectimport:
#   -i <input_xml_file_name>   XML file to import
#   -c <control_file_name>     Control file (defines conflict resolution rules)
#   [-l <log_file_name>]       pmrep internal import log
#   [-p]                       Retain persistent value
#
# Control file is an XML file that specifies:
#   - Target folder
#   - Conflict resolution (REPLACE | RENAME | REUSE)
#   - Connection assignments
# ---------------------------------------------------------------------------
function Run-Import {
    param(
        [string]$XmlFile,
        [string]$CtrlFile,
        [bool]  $Retain
    )

    # Validate inputs
    if (-not $XmlFile)               { Error-Exit "Input XML file not specified. Use -InputXml <path>." }
    if (-not (Test-Path $XmlFile))   { Error-Exit "Input XML file not found: $XmlFile" }
    if (-not $CtrlFile)              { Error-Exit "Control file not specified. Use -ControlFile <path>." }
    if (-not (Test-Path $CtrlFile))  { Error-Exit "Control file not found: $CtrlFile" }

    # Ensure the correct-version DTD is in the same directory as the import XML
    # so pmrep's parser can resolve the relative "powrmart.dtd" DOCTYPE reference.
    $importDir = Split-Path $XmlFile -Parent
    Copy-Item $POWRMART_DTD -Destination $importDir -Force
    Log "Copied powrmart.dtd (10.5.8) to import XML directory."

    # Delete the import log from any previous run so each run starts clean
    if (Test-Path $IMPORT_PMREP_LOG) {
        Remove-Item $IMPORT_PMREP_LOG -Force
        Log "Deleted previous import log: $IMPORT_PMREP_LOG"
    }

    Log "===== pmrep objectimport ====="
    Log "Input XML    : $XmlFile"
    Log "Control file : $CtrlFile"
    Log "pmrep log    : $IMPORT_PMREP_LOG"
    Log "Retain (-p)  : $Retain"

    # Build objectimport command
    # pmrep objectimport -i <xml> -c <control> -s <source_repo> [-l <log>] [-p]
    $importCmd = "objectimport " +
                 "-i `"$XmlFile`" " +
                 "-c `"$CtrlFile`" " +
                 "-l `"$IMPORT_PMREP_LOG`""
    if ($Retain) { $importCmd += " -p" }

    $connectCmd = "connect -r $REPO_NAME -d $DOMAIN_NAME -n $USERNAME -x $PASSWORD -s $INFA_USERDOMAIN"

    # Change to the XML file's directory so pmrep resolves the relative
    # "powrmart.dtd" DOCTYPE reference against the correct location.
    Push-Location (Split-Path $XmlFile -Parent)
    Log "Connecting and running import..."
    $result = Invoke-PmrepCommands -Commands @(
        $connectCmd,
        $importCmd,
        "disconnect",
        "exit"
    )
    Pop-Location

    # For import, success is determined by exit code AND absence of error keywords
    # (no output file to check — import writes into the repository)
    $hasError = $result.Output -match '(?i)(error|failed|OPB-)'

    if ($result.ExitCode -ne 0 -or $hasError) {
        if ($result.Output) { $result.Output | ForEach-Object { LogError "pmrep: $_" } }
        if (Test-Path $IMPORT_PMREP_LOG) {
            LogError "--- pmrep import log ($IMPORT_PMREP_LOG) ---"
            Get-Content $IMPORT_PMREP_LOG | ForEach-Object { LogError "  $_" }
        }
        Error-Exit "Import failed (exit code: $($result.ExitCode))."
    }

    if ($result.ExitCode -ne 0) { LogWarn "Import completed with warnings (exit code: $($result.ExitCode))." }

    LogSuccess "Import completed."
    LogSuccess "  XML File    : $XmlFile"
    LogSuccess "  Control file: $CtrlFile"
    LogSuccess "  pmrep log   : $IMPORT_PMREP_LOG"
    LogSuccess "  Script log  : $SCRIPT_LOG"

    # Print pmrep import log summary to console
    if (Test-Path $IMPORT_PMREP_LOG) {
        Log "--- pmrep import log summary ---"
        Get-Content $IMPORT_PMREP_LOG | ForEach-Object { Log "  $_" }
    }
}

# ---------------------------------------------------------------------------
# Read-SessionDetails
# Parses a session XML exported from pmrep and logs a structured summary:
#   - Session header (name, mapping, validity, version)
#   - Transformation instances in the session
#   - Connection references (DB connections / variables)
#   - Per-transformation session extension attributes
#     (target load type, insert/update strategy, SQ overrides)
#   - Session config attributes
# Called automatically after a session export, or directly via -Mode sessiondoc.
# ---------------------------------------------------------------------------
function Read-SessionDetails {
    param([string]$XmlFile)

    if (-not (Test-Path $XmlFile)) {
        LogError "Session XML not found: $XmlFile"
        return
    }

    try { [xml]$xml = [System.IO.File]::ReadAllText($XmlFile, [System.Text.Encoding]::UTF8) }
    catch { LogError "Failed to parse XML: $_"; return }

    $folder = $xml.POWERMART.REPOSITORY.FOLDER
    $sess   = $folder.SESSION

    if (-not $sess) {
        Log "No SESSION element found in $XmlFile — file may be a mapping-only export."
        return
    }

    Log "=================================================================="
    Log "  SESSION DETAILS"
    Log "=================================================================="
    Log "  Session Name   : $($sess.NAME)"
    Log "  Mapping Name   : $($sess.MAPPINGNAME)"
    Log "  Valid          : $($sess.ISVALID)"
    Log "  Version        : $($sess.VERSIONNUMBER)"
    Log "  Description    : $($sess.DESCRIPTION)"
    Log "------------------------------------------------------------------"

    # --- Transformation instances ------------------------------------------
    $insts = @($sess.SESSTRANSFORMATIONINST)
    if ($insts.Count -gt 0) {
        Log "  TRANSFORMATION INSTANCES ($($insts.Count))"
        Log ("  {0,-45} {1}" -f "Instance Name", "Type")
        Log ("  {0,-45} {1}" -f ("-" * 44), ("-" * 25))
        foreach ($inst in $insts) {
            Log ("  {0,-45} {1}" -f $inst.SINSTANCENAME, $inst.TRANSFORMATIONTYPE)
        }
        Log "------------------------------------------------------------------"
    }

    # --- Connection references ---------------------------------------------
    $conns = @($sess.CONNECTIONREFERENCE) | Where-Object { $_.VARIABLE }
    if ($conns.Count -gt 0) {
        Log "  CONNECTION REFERENCES ($($conns.Count))"
        Log ("  {0,-35} {1,-30} {2}" -f "Variable", "Connection Name", "Type")
        Log ("  {0,-35} {1,-30} {2}" -f ("-" * 34), ("-" * 29), ("-" * 20))
        foreach ($cn in $conns) {
            Log ("  {0,-35} {1,-30} {2}" -f $cn.VARIABLE, $cn.CONNECTIONNAME, $cn.CONNECTIONTYPE)
        }
        Log "------------------------------------------------------------------"
    }

    # --- Session extension attributes (per transformation) ----------------
    $exts = @($sess.SESSIONEXTENSION) | Where-Object { $_.ATTRIBUTE }
    if ($exts.Count -gt 0) {
        Log "  SESSION EXTENSION ATTRIBUTES"
        foreach ($ext in $exts) {
            Log "    [$($ext.SINSTANCENAME)]"
            foreach ($attr in $ext.ATTRIBUTE) {
                if ($attr.VALUE -and $attr.VALUE.Trim() -ne "") {
                    Log ("      {0,-40} : {1}" -f $attr.NAME, $attr.VALUE)
                }
            }
        }
        Log "------------------------------------------------------------------"
    }

    # --- CONFIG attributes -------------------------------------------------
    $cfg = $folder.CONFIG
    if ($cfg) {
        Log "  SESSION CONFIG: $($cfg.NAME)"
        $cfgAttrs = @($cfg.ATTRIBUTE) | Where-Object { $_.VALUE -and $_.VALUE.Trim() -ne "" }
        foreach ($attr in $cfgAttrs) {
            Log ("    {0,-40} : {1}" -f $attr.NAME, $attr.VALUE)
        }
        Log "------------------------------------------------------------------"
    }

    # --- TASK (pre/post session commands) ---------------------------------
    $tasks = @($folder.TASK)
    if ($tasks.Count -gt 0) {
        Log "  TASKS ($($tasks.Count))"
        foreach ($t in $tasks) {
            Log "    NAME=$($t.NAME)  TYPE=$($t.TYPE)  REUSABLE=$($t.REUSABLE)"
        }
        Log "------------------------------------------------------------------"
    }

    LogSuccess "Session details parsed from: $XmlFile"
}

# ===== ENTRY POINT =====
Log "===== Informatica pmrep Script Started  Mode: $Mode ====="
Log "Repository : $REPO_NAME  Domain: $DOMAIN_NAME  User: $USERNAME"
Log "Script log : $SCRIPT_LOG"

switch ($Mode) {
    "export" {
        Log "Object     : $OBJECT_NAME  Type: $OBJECT_TYPE  Folder: $FOLDER_NAME"
        Run-Export
        # Auto-parse session details when exporting a session object
        if ($OBJECT_TYPE -eq "session") {
            Log "===== Session Details ====="
            Read-SessionDetails -XmlFile $OUTPUT_XML
        }
    }
    "import" {
        $resolvedXml  = if ($InputXml)    { $InputXml }    else { $DEFAULT_IMPORT_XML }
        $resolvedCtrl = if ($ControlFile) { $ControlFile } else { $DEFAULT_CONTROL_FILE }
        Log "Import XML : $resolvedXml"
        Log "Control    : $resolvedCtrl"
        Log "Retain (-p): $($RetainPersistent.IsPresent)"
        Run-Import -XmlFile $resolvedXml -CtrlFile $resolvedCtrl -Retain $RetainPersistent.IsPresent
    }
    "sessiondoc" {
        # Parse and display session details from an existing exported XML —
        # no pmrep connection required.
        $resolvedXml = if ($InputXml) { $InputXml } else { $DEFAULT_IMPORT_XML }
        Log "Session XML: $resolvedXml"
        Read-SessionDetails -XmlFile $resolvedXml
    }
}
