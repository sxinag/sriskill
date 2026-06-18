# build_ods_registration_raw_claude.ps1
# Clones m_ODS_Registration_raw.xml and renames the mapping to m_ODS_REGISTRATION_RAW_claude
# Output: temp\infa_exports\m_ODS_Registration_raw_claude.xml

$SrcFile = "C:\users\sxinaganti\claud_infa\temp\infa_exports\m_ODS_Registration_raw.xml"
$OutFile = "C:\users\sxinaganti\claud_infa\temp\infa_exports\m_ODS_Registration_raw_claude.xml"

$OldMappingName = "m_ODS_REGISTRATION_RAW"
$NewMappingName = "m_ODS_REGISTRATION_RAW_claude"

Write-Host "Reading source XML..."
$content = [System.IO.File]::ReadAllText($SrcFile, [System.Text.Encoding]::UTF8)

# Sanity check
if ($content.IndexOf($OldMappingName) -lt 0) {
    Write-Host "ERROR: Could not find mapping name '$OldMappingName' in source file." -ForegroundColor Red
    exit 1
}

# Replace only the MAPPING NAME attribute — not the session TASK references or any other
# The MAPPING element looks like: <MAPPING DESCRIPTION="" ISVALID="YES" NAME="m_ODS_REGISTRATION_RAW" ...>
# Use .Replace() (not -replace) to avoid PowerShell mangling special characters
$content = $content.Replace(
    'NAME ="' + $OldMappingName + '"',
    'NAME ="' + $NewMappingName + '"'
)

Write-Host "Writing cloned XML to: $OutFile"
[System.IO.File]::WriteAllText($OutFile, $content, [System.Text.Encoding]::UTF8)

# Verify
$verify = [System.IO.File]::ReadAllText($OutFile, [System.Text.Encoding]::UTF8)
$countNew = ([regex]::Matches($verify, [regex]::Escape($NewMappingName))).Count
$countOld = ([regex]::Matches($verify, [regex]::Escape($OldMappingName))).Count

Write-Host ""
Write-Host "--- Verification ---"
Write-Host "Occurrences of '$NewMappingName' in output: $countNew"
Write-Host "Remaining occurrences of '$OldMappingName' in output: $countOld"

if ($countNew -gt 0 -and $countOld -eq 0) {
    Write-Host "SUCCESS: Mapping renamed correctly." -ForegroundColor Green
    Write-Host "Output file: $OutFile"
} else {
    Write-Host "WARNING: Check output — old name still present or new name not found." -ForegroundColor Yellow
}

$fileSize = (Get-Item $OutFile).Length
$fileSizeKB = [Math]::Round($fileSize / 1024, 1)
Write-Host "File size: $fileSizeKB KB"
