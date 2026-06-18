
$outPath = "C:\users\sxinaganti\claud_infa\temp\infa_exports\PS_EMPLOYEE_DATA_RAW_Business_Document_20260531.xlsx"
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Add()

$clrNavy  = 0x003366
$clrTeal  = 0x17375E
$clrLtBlue= 0xDCE6F1
$clrWhite = 0xFFFFFF
$clrGold  = 0xFFC000
$clrGray  = 0xD9D9D9

function Set-Cell($ws,$r,$c,$val,$bold=$false,$bg=$null,$fc=$null,$sz=10,$wrap=$false,$italic=$false,$hAlign=$null){
    $cell=$ws.Cells($r,$c); $cell.Value2=$val
    $cell.Font.Size=$sz; $cell.Font.Bold=$bold
    if($italic){$cell.Font.Italic=$true}
    if($bg -ne $null){$cell.Interior.Color=$bg}
    if($fc -ne $null){$cell.Font.Color=$fc}
    if($wrap){$cell.WrapText=$true}
    if($hAlign){$cell.HorizontalAlignment=$hAlign}
}
function Add-Header($ws,$r,$cols,$titles,$bg,$fc=0xFFFFFF){
    for($i=0;$i -lt $titles.Count;$i++){Set-Cell $ws $r ($i+1) $titles[$i] $true $bg $fc 10}
    $ws.Range($ws.Cells($r,1),$ws.Cells($r,$cols)).Borders.Weight=2
}
function Merge-Write($ws,$r,$cFrom,$cTo,$val,$bold=$false,$bg=$null,$fc=$null,$sz=10,$wrap=$false,$italic=$false,$hAlign=$null){
    $ws.Range($ws.Cells($r,$cFrom),$ws.Cells($r,$cTo)).Merge()|Out-Null
    Set-Cell $ws $r $cFrom $val $bold $bg $fc $sz $wrap $italic $hAlign
}

#===========================================================================
# SHEET 1 - OVERVIEW
#===========================================================================
$ws1=$wb.Sheets(1); $ws1.Name="Overview"; $ws1.Tab.Color=$clrNavy
$ws1.Rows(1).RowHeight=40
Merge-Write $ws1 1 1 8 "PeopleSoft Employee Data - Business Document" $true $clrNavy 0xFFFFFF 16 $false $false -4108
$ws1.Rows(2).RowHeight=22
Merge-Write $ws1 2 1 8 "Mapping: m_PS_EMPLOYEE_DATA_RAW  |  Source: PSDimensionalData20260526.csv  |  Generated: 2026-05-31" $false $clrTeal 0xFFFFFF 11 $false $true -4108

Set-Cell $ws1 4 1 "DOCUMENT DETAILS" $true $clrTeal 0xFFFFFF 11
$ws1.Range($ws1.Cells(4,1),$ws1.Cells(4,8)).Merge()|Out-Null
$details=@(
    @("Document Title","PeopleSoft Employee Data - Business Transformation Document"),
    @("Mapping Name","m_PS_EMPLOYEE_DATA_RAW"),
    @("Mapping Folder","ODIN"),
    @("Repository","RepSvcDev  (Domain: DEVDOMG)"),
    @("Source System","PeopleSoft HCM / IAM Stage  (ODINAPPADM.CAI_IAM_EMP_USER_STAGE)"),
    @("Source File","PSDimensionalData20260526.csv  -  39,644 records (extract date 2026-05-26)"),
    @("Primary Target","ODIN_PS_EMPLOYEE_DATA_RAW  (Oracle - ODINAPPADM schema)"),
    @("Secondary Target","ff_DUP_EMPLID_RECS  (Flat File - duplicate EMPLID audit)"),
    @("Generated On","2026-05-31"),
    @("Author / Tool","Claude AI - Informatica PowerCenter Skill")
)
$r=5
foreach($d in $details){
    Set-Cell $ws1 $r 1 $d[0] $true $clrGray 0x000000 10
    $ws1.Range($ws1.Cells($r,2),$ws1.Cells($r,8)).Merge()|Out-Null
    Set-Cell $ws1 $r 2 $d[1] $false $clrWhite 0x000000 10
    $r++
}
$r++
Merge-Write $ws1 $r 1 8 "PURPOSE & SCOPE" $true $clrTeal 0xFFFFFF 11; $r++
$ws1.Rows($r).RowHeight=60
Merge-Write $ws1 $r 1 8 "This mapping loads PeopleSoft HCM employee records from the CAI IAM staging table into the ODIN target table. It processes 39,644 records (29,034 employees), applies derivation logic for HR_STATUS / EMPL_STATUS / COMPENSATION_TYPE, routes duplicate EMPLIDs to an audit flat file, and deduplicates the final output via a sorter." $false $clrLtBlue 0x000000 10 $true; $r+=2
Merge-Write $ws1 $r 1 8 "MAPPING FLOW" $true $clrTeal 0xFFFFFF 11; $r++
Add-Header $ws1 $r 4 @("Step","Component","Type","Description") $clrNavy; $r++
$flow=@(
    @("1","ODIN_INFA_SESSION_BEGIN","Stored Procedure","Pre-load proc - initialises session batch key in ODINAPPADM"),
    @("2","CAI_IAM_EMP_USER_STAGE","Source Definition","Oracle source table in ODINAPPADM schema"),
    @("3","SQ_CAI_IAM_EMP_USER_STAGE","Source Qualifier","SQL with date casting; filters Full-Time/Part-Time employees, 8-char EMPLID starting '00'"),
    @("4","exp_PASSTHROUGH","Expression","Pass-through 60+ fields + derive HR_STATUS, EMPL_STATUS, EMPL_TYPE, FILE_NAME, audit timestamps"),
    @("5","lkp_ODIN_XREF_COMPENSATION_TYPE_CD","Lookup","Translates EMPL_TYPE to COMPENSATION_TYPE_CD via ODIN_XREF table"),
    @("6","RTR_DUPS","Router","Routes unique EMPLIDs to Oracle target; duplicate EMPLIDs to flat-file audit"),
    @("7","SRTTRANS","Sorter","Sort EMPLID+NAME, DISTINCT=YES - deduplicates before final load"),
    @("8","ODIN_PS_EMPLOYEE_DATA_RAW","Target (Oracle)","Primary target table"),
    @("9","ff_DUP_EMPLID_RECS","Target (Flat File)","Audit file for duplicate EMPLID records"),
    @("10","ODIN_INFA_SESSION_END","Stored Procedure","Post-load proc - closes session batch key")
)
foreach($f in $flow){
    $bg=if([int]$f[0]%2 -eq 0){$clrLtBlue}else{$clrWhite}
    for($c=0;$c -lt 4;$c++){Set-Cell $ws1 $r ($c+1) $f[$c] $false $bg 0x000000 10 $true}
    $ws1.Rows($r).RowHeight=30; $r++
}
$ws1.Columns("A").ColumnWidth=22; $ws1.Columns("B").ColumnWidth=35
$ws1.Columns("C").ColumnWidth=22; $ws1.Columns("D").ColumnWidth=80
Write-Host "Sheet 1 done"

#===========================================================================
# SHEET 2 - SOURCE DATA PROFILE
#===========================================================================
$ws2=$wb.Sheets.Add([System.Reflection.Missing]::Value,$wb.Sheets($wb.Sheets.Count))
$ws2.Name="Source Data Profile"; $ws2.Tab.Color=0x00B0F0
$ws2.Rows(1).RowHeight=36
Merge-Write $ws2 1 1 5 "SOURCE DATA PROFILE - PSDimensionalData20260526.csv" $true $clrNavy 0xFFFFFF 14 $false $false -4108

$r=3
Merge-Write $ws2 $r 1 5 "RECORD COUNT SUMMARY" $true $clrTeal 0xFFFFFF 11; $r++
Add-Header $ws2 $r 3 @("Metric","Count","Notes") $clrNavy; $r++
$stats=@(
    @("Total Records in CSV","39,644","All rows including header"),
    @("Full-Time Employees","24,576","IAM_EMPL_TYPE = Full-Time Employee"),
    @("Part-Time Employees","4,453","IAM_EMPL_TYPE = Part-Time Employee"),
    @("International Employees","3,176","IAM_EMPL_TYPE = International Employee"),
    @("Contingent Workers","6,413","IAM_EMPL_TYPE = Contingent Worker"),
    @("Non Workers","664","IAM_EMPL_TYPE = Non Worker"),
    @("International Contractors","361","IAM_EMPL_TYPE = International Contractor"),
    @("Records loaded to ODIN (filtered)","~29,034","Only Full-Time + Part-Time with 8-digit 00XXXXXX EMPLID"),
    @("Contractor records (C-prefix, excluded)","10,610","Excluded by SQ filter - not loaded to ODIN target"),
    @("Records with no/dummy email","1,494","EMAIL_ADDR blank or noemail@coxautoinc.com"),
    @("Duplicate EMPLIDs","0","No duplicates - ff_DUP_EMPLID_RECS will be empty"),
    @("Records with HR_STATUS = A","27,529","PeopleSoft Active"),
    @("Records with HR_STATUS = I","1,302","PeopleSoft Inactive/Terminated"),
    @("Records with no HR_STATUS (IAM-only)","10,813","Status derived from IAM_WORKERSTATUS")
)
for($i=0;$i -lt $stats.Count;$i++){
    $bg=if($i%2 -eq 0){$clrWhite}else{$clrLtBlue}
    if($stats[$i][0] -like "*loaded*"){$bg=$clrGold}
    for($c=0;$c -lt 3;$c++){Set-Cell $ws2 $r ($c+1) $stats[$i][$c] ($stats[$i][0] -like "*loaded*") $bg 0x000000 10}
    $r++
}

$r++
Merge-Write $ws2 $r 1 5 "GEOGRAPHIC DISTRIBUTION" $true $clrTeal 0xFFFFFF 11; $r++
Add-Header $ws2 $r 2 @("Country","Count") $clrNavy; $r++
$geos=@(@("US","31,927"),@("GB","2,536"),@("IN","2,331"),@("VN","1,091"),@("AU","495"),@("CA","130"),@("BO","106"),@("BR","98"),@("ES","88"),@("PL","86"),@("Other","<86 each"))
foreach($g in $geos){
    $bg=if([array]::IndexOf($geos,$g)%2 -eq 0){$clrWhite}else{$clrLtBlue}
    Set-Cell $ws2 $r 1 $g[0] $false $bg 0x000000 10
    Set-Cell $ws2 $r 2 $g[1] $false $bg 0x000000 10; $r++
}

$r++
Merge-Write $ws2 $r 1 5 "BRAND DISTRIBUTION (CEH_HR_CAIBRAND)" $true $clrTeal 0xFFFFFF 11; $r++
Add-Header $ws2 $r 2 @("CAI Brand","Count") $clrNavy; $r++
$brands=@(@("MANHEIM","17,618"),@("COX AUTOMOTIVE","4,287"),@("DFS","2,879"),@("DEALERTRACK","2,484"),@("(blank)","1,936"),@("Wholesale UK","1,505"),@("DEALER.COM","1,124"),@("Corporate Services UK","1,068"),@("AUTOTRADER","1,015"),@("VAUTO","961"))
foreach($b in $brands){
    $bg=if([array]::IndexOf($brands,$b)%2 -eq 0){$clrWhite}else{$clrLtBlue}
    Set-Cell $ws2 $r 1 $b[0] $false $bg 0x000000 10
    Set-Cell $ws2 $r 2 $b[1] $false $bg 0x000000 10; $r++
}

$ws2.Columns("A").ColumnWidth=38; $ws2.Columns("B").ColumnWidth=16; $ws2.Columns("C").ColumnWidth=55
Write-Host "Sheet 2 done"

#===========================================================================
# SHEET 3 - FIELD MAPPING
#===========================================================================
$ws3=$wb.Sheets.Add([System.Reflection.Missing]::Value,$wb.Sheets($wb.Sheets.Count))
$ws3.Name="Field Mapping"; $ws3.Tab.Color=0x00B050
$ws3.Rows(1).RowHeight=36
Merge-Write $ws3 1 1 7 "FIELD MAPPING - Source to Target" $true $clrNavy 0xFFFFFF 14 $false $false -4108
$r=3
Add-Header $ws3 $r 7 @("#","Source Column","Src Data Type","Target Column","Tgt Data Type","Port Type","Transformation / Expression") $clrNavy; $r++

$fields=@(
    @("1","EMPLID","string(50)","EMPLID","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("2","NAME","string(100)","NAME","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("3","LAST_NAME","string(50)","LAST_NAME","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("4","FIRST_NAME","string(50)","FIRST_NAME","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("5","MIDDLE_NAME","string(50)","MIDDLE_NAME","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("6","PREFERRED_NAME","string(100)","PREFERRED_NAME","varchar2(100)","INPUT/OUTPUT","Direct pass-through"),
    @("7","CEH_PRF_LAST_NAME","string(50)","CEH_PRF_LAST_NAME","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("8","PREF_FIRST_NAME","string(50)","PREF_FIRST_NAME","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("9","EMAIL_ADDR","string(100)","EMAIL_ADDR","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("10","NAME_SUFFIX","string(5)","NAME_SUFFIX","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("11","HIRE_DT","string (raw)","HIRE_DT","date","INPUT/OUTPUT","TO_DATE(SUBSTR(TRIM(HIRE_DT),1,19),'YYYY-MM-DD') - null on error"),
    @("12","REHIRE_DT","string (raw)","REHIRE_DT","date","INPUT/OUTPUT","TO_DATE(SUBSTR(TRIM(REHIRE_DT),1,9),'DD-Mon-RR') - null on error"),
    @("13","SERVICE_DT","string (raw)","SERVICE_DT","date","INPUT/OUTPUT","TO_DATE(SUBSTR(TRIM(SERVICE_DT),1,9),'DD-Mon-RR') - null on error"),
    @("14","CMPNY_SENIORITY_DT","string (raw)","CMPNY_SENIORITY_DT","date","INPUT/OUTPUT","TO_DATE(SUBSTR(TRIM(CMPNY_SENIORITY_DT),1,9),'DD-Mon-RR') - null on error"),
    @("15","TERMINATION_DT","string (raw)","TERMINATION_DT","date","INPUT/OUTPUT","TO_DATE(SUBSTR(TRIM(TERMINATION_DT),1,19),'YYYY-MM-DD') - null on error"),
    @("16","LAST_DATE_WORKED","string (raw)","LAST_DATE_WORKED","date","INPUT/OUTPUT","TO_DATE(SUBSTR(TRIM(LAST_DATE_WORKED),1,19),'YYYY-MM-DD') - null on error"),
    @("17","HR_STATUS","string(1)","o_HR_STATUS","string(10)","OUTPUT","DECODE: PS HR_STATUS; fallback IAM_WORKERSTATUS -> 'A'/'I'  (see Business Rules)"),
    @("18","SUPERVISOR_ID","string(8)","SUPERVISOR_ID","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("19","JOBCODE","string(50)","JOBCODE","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("20","DESCR","string(500)","DESCR","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("21","REG_TEMP","string(1)","REG_TEMP","varchar2(1)","INPUT/OUTPUT","Direct pass-through"),
    @("22","FULL_PART_TIME","string(1)","FULL_PART_TIME","varchar2(1)","INPUT/OUTPUT","Direct pass-through"),
    @("23","COMPANY","string(50)","COMPANY","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("24","DEPTID","string(50)","DEPTID","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("25","DESCR_DEPT","string(500)","DESCR_DEPT","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("26","LOCATION","string(50)","LOCATION","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("27","LOCATION_DESCR","string(500)","LOCATION_DESCR","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("28","ADDRESS1","string(500)","ADDRESS1","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("29","ADDRESS2","string(500)","ADDRESS2","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("30","CITY","string(50)","CITY","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("31","STATE","string(50)","STATE","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("32","COUNTY","string(50)","COUNTY","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("33","POSTAL","string(50)","POSTAL","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("34","COUNTRY","string(50)","COUNTRY","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("35","MANAGER_LEVEL","string(2)","MANAGER_LEVEL","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("36","MANAGER_LEVEL_DESC","string(50)","MANAGER_LEVEL_DESC","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("37","CEH_SUBDIVISION","string(50)","CEH_SUBDIVISION","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("38","CEH_SUBDIVISN_DESC","string(50)","CEH_SUBDIVISN_DESC","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("39","COUNTRY_CODE","string(10)","COUNTRY_CODE","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("40","PER_ORG","string(10)","PER_ORG","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("41","ELIG_CONFIG1","string(10)","ELIG_CONFIG1","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("42","ELIG_CONFIG6","string(10)","ELIG_CONFIG6","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("43","CEH_BUS_ENTITY","string(50)","CEH_BUS_ENTITY","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("44","BUSINESS_UNIT","string(10)","BUSINESS_UNIT","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("45","EMPL_STATUS","string(2)","o_EMPL_STATUS","string(10)","OUTPUT","DECODE: PS EMPL_STATUS; fallback IAM_EMPL_STATUS Active->'A' / Disabled->'T'"),
    @("46","UNION_CD","string(50)","UNION_CD","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("47","CEH_HR_COREPILLAR","string(50)","CEH_HR_COREPILLAR","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("48","CEH_HR_CAIDIVISION","string(50)","CEH_HR_CAIDIVISION","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("49","CEH_HR_CAIBRAND","string(50)","CEH_HR_CAIBRAND","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("50","CEH_HR_CAIFUNCTION","string(50)","CEH_HR_CAIFUNCTION","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("51","CEH_HR_CAIREPGROUP","string(50)","CEH_HR_CAIREPGROUP","varchar2(500)","INPUT/OUTPUT","Direct pass-through"),
    @("52","LASTUPDDTTM","string (raw)","LASTUPDDTTM","date","INPUT/OUTPUT","TO_DATE(SUBSTR(TRIM(LASTUPDDTTM),1,19),'YYYY-MM-DD') - null on error"),
    @("53","TYPE_CHECKING","string(1)","TYPE_CHECKING","varchar2(1)","INPUT/OUTPUT","Direct pass-through"),
    @("54","EMPL_TYPE","string(50)","EMPL_TYPE","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("55","JOB_ENTRY_DT","string (raw)","JOB_ENTRY_DT","date","INPUT/OUTPUT","TO_DATE(SUBSTR(TRIM(JOB_ENTRY_DT),1,19),'YYYY-MM-DD') - null on error"),
    @("56","LOGIN","string(50)","LOGIN","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("57","IAM_WORKERSTATUS","string(50)","IAM_WORKERSTATUS","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("58","IAM_EMPL_STATUS","string(50)","IAM_EMPL_STATUS","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("59","IAM_EMPL_TYPE","string(50)","IAM_EMPL_TYPE","varchar2(50)","INPUT/OUTPUT","Direct pass-through"),
    @("60","(derived)","N/A","COMPENSATION_TYPE_CD","string(10)","OUTPUT","Lookup ODIN_XREF: SOURCE_VALUE=v_EMPL_TYPE -> return ODIN_VALUE"),
    @("61","(system)","N/A","FILE_NAME","string(10)","OUTPUT","Hardcoded constant: 'PSUserExport'"),
    @("62","(system)","N/A","CREATED_TIMESTAMP","date/time","OUTPUT","SESSSTARTTIME (Informatica session start)"),
    @("63","(system)","N/A","CREATED_BY","string(10)","OUTPUT","$PMSessionName (Informatica session name)"),
    @("64","(system)","N/A","LAST_UPDATE_TIMESTAMP","date/time","OUTPUT","SESSSTARTTIME"),
    @("65","(system)","N/A","LAST_UPDATE_BY","string(10)","OUTPUT","$PMSessionName"),
    @("66","$$SOURCE_BATCH_KEY","parameter","BATCH_KEY","decimal(19)","OUTPUT","Session parameter passed at runtime")
)
$dateNums=@("11","12","13","14","15","16","52","55")
$derivNums=@("17","45","60")
$sysNums=@("61","62","63","64","65","66")
foreach($f in $fields){
    $bg=if([int]$f[0] % 2 -eq 0){$clrWhite}else{$clrLtBlue}
    if($dateNums -contains $f[0]){$bg=0xFFFACD}
    if($derivNums -contains $f[0]){$bg=0xE2EFDA}
    if($sysNums -contains $f[0]){$bg=0xFCE4D6}
    for($c=0;$c -lt 7;$c++){Set-Cell $ws3 $r ($c+1) $f[$c] $false $bg 0x000000 9 $true}
    $ws3.Rows($r).RowHeight=24; $r++
}
$r++
Set-Cell $ws3 $r 1 "LEGEND:" $true $clrGray 0x000000 9; $r++
@(@("White/Blue","Direct pass-through fields",$clrWhite),@("Yellow","Date fields with SQL casting",0xFFFACD),@("Green","Derived/computed fields",0xE2EFDA),@("Orange","System/session fields",0xFCE4D6)) | ForEach-Object {
    Set-Cell $ws3 $r 1 $_[0] $false $_[2] 0x000000 9
    Set-Cell $ws3 $r 2 $_[1] $false $_[2] 0x000000 9; $r++
}
$ws3.Columns("A").ColumnWidth=5; $ws3.Columns("B").ColumnWidth=28
$ws3.Columns("C").ColumnWidth=18; $ws3.Columns("D").ColumnWidth=28
$ws3.Columns("E").ColumnWidth=18; $ws3.Columns("F").ColumnWidth=16
$ws3.Columns("G").ColumnWidth=72
Write-Host "Sheet 3 done"

#===========================================================================
# SHEET 4 - BUSINESS RULES
#===========================================================================
$ws4=$wb.Sheets.Add([System.Reflection.Missing]::Value,$wb.Sheets($wb.Sheets.Count))
$ws4.Name="Business Rules"; $ws4.Tab.Color=0xFFC000
$ws4.Rows(1).RowHeight=36
Merge-Write $ws4 1 1 5 "BUSINESS RULES & TRANSFORMATION LOGIC" $true $clrNavy 0xFFFFFF 14 $false $false -4108
$r=3

# Source Filter
Merge-Write $ws4 $r 1 5 "1. SOURCE FILTER  (SQ_CAI_IAM_EMP_USER_STAGE)" $true $clrTeal 0xFFFFFF 11; $r++
Add-Header $ws4 $r 3 @("Filter Condition","Values Included","Business Reason") $clrNavy; $r++
@(
    @("IAM_EMPL_TYPE","'Part-Time Employee', 'Full-Time Employee' (UPPER TRIM)","Load only actual employees - excludes contractors, non-workers, service accounts"),
    @("EMPLID prefix","Must start with '00'","Numeric employee IDs; contractors use C-prefix and are excluded"),
    @("EMPLID length","Exactly 8 characters","Enforces PeopleSoft standard EMPLID format"),
    @("Optional params","$$WHERE_CLAUSE001 / 002 / 003","Runtime parameterised filters for incremental or targeted loads")
) | ForEach-Object {$i=[array]::IndexOf(@(0,1,2,3),[array]::IndexOf(@(0,1,2,3),$_)); $bg=if($r%2-eq 0){$clrWhite}else{$clrLtBlue}; for($c=0;$c-lt 3;$c++){Set-Cell $ws4 $r ($c+1) $_[$c] $false $bg 0x000000 10 $true}; $ws4.Rows($r).RowHeight=36; $r++}

$r++
# HR_STATUS
Merge-Write $ws4 $r 1 5 "2. HR_STATUS DERIVATION  (o_HR_STATUS)" $true $clrTeal 0xFFFFFF 11; $r++
Merge-Write $ws4 $r 1 5 "Rule: Use PeopleSoft HR_STATUS if populated; otherwise derive from IAM_WORKERSTATUS." $false 0xFFF2CC 0x000000 10 $true; $ws4.Rows($r).RowHeight=28; $r++
Add-Header $ws4 $r 4 @("Priority","Condition","Output Value","Business Meaning") $clrNavy; $r++
@(
    @("1","HR_STATUS is NOT NULL","HR_STATUS (as-is)","Use PeopleSoft value directly"),
    @("2","HR_STATUS NULL  +  IAM_WORKERSTATUS = 'EMPLOYEE, ACTIVE'","'A'","Active employee - IAM source"),
    @("3","HR_STATUS NULL  +  IAM_WORKERSTATUS = 'EMPLOYEE, TERMINATED'","'I'","Terminated employee - IAM source"),
    @("4","HR_STATUS NULL  +  IAM_WORKERSTATUS = 'CONTRACTOR, ACTIVE'","'A'","Active contractor treated as Active"),
    @("5","HR_STATUS NULL  +  IAM_WORKERSTATUS = 'EMPLOYEE, PENDING'","'A'","Pending hire mapped to Active"),
    @("6","HR_STATUS NULL  +  IAM_WORKERSTATUS = 'EMPLOYEE, INACTIVE'","'I'","Inactive employee mapped to I"),
    @("7","HR_STATUS NULL  +  IAM_WORKERSTATUS = 'CONTRACTOR, TERMINATED'","'I'","Terminated contractor mapped to I"),
    @("8","All other combinations","NULL","Status cannot be determined")
) | ForEach-Object {$bg=if($r%2-eq 0){$clrWhite}else{$clrLtBlue}; for($c=0;$c-lt 4;$c++){Set-Cell $ws4 $r ($c+1) $_[$c] $false $bg 0x000000 10 $true}; $ws4.Rows($r).RowHeight=30; $r++}

$r++
# EMPL_STATUS
Merge-Write $ws4 $r 1 5 "3. EMPL_STATUS DERIVATION  (o_EMPL_STATUS)" $true $clrTeal 0xFFFFFF 11; $r++
Merge-Write $ws4 $r 1 5 "Rule: Use PeopleSoft EMPL_STATUS if populated; otherwise derive from IAM_EMPL_STATUS." $false 0xFFF2CC 0x000000 10 $true; $ws4.Rows($r).RowHeight=28; $r++
Add-Header $ws4 $r 4 @("Priority","Condition","Output Value","Business Meaning") $clrNavy; $r++
@(
    @("1","EMPL_STATUS is NOT NULL","EMPL_STATUS (as-is)","Use PeopleSoft value directly"),
    @("2","EMPL_STATUS NULL  +  IAM_EMPL_STATUS = 'Active'","'A'","Map IAM Active to PeopleSoft code A"),
    @("3","EMPL_STATUS NULL  +  IAM_EMPL_STATUS = 'Disabled'","'T'","Map IAM Disabled to PeopleSoft code T (Terminated)"),
    @("4","All other combinations","NULL","Cannot determine employment status")
) | ForEach-Object {$bg=if($r%2-eq 0){$clrWhite}else{$clrLtBlue}; for($c=0;$c-lt 4;$c++){Set-Cell $ws4 $r ($c+1) $_[$c] $false $bg 0x000000 10 $true}; $ws4.Rows($r).RowHeight=36; $r++}

$r++
# EMPL_TYPE variable
Merge-Write $ws4 $r 1 5 "4. EMPL_TYPE DERIVATION  (local variable v_EMPL_TYPE - input to Lookup)" $true $clrTeal 0xFFFFFF 11; $r++
Add-Header $ws4 $r 3 @("Condition","Output Value","Purpose") $clrNavy; $r++
@(
    @("EMPL_TYPE is NOT NULL","UPPER(EMPL_TYPE)","Use PeopleSoft type, uppercased for lookup key match"),
    @("EMPL_TYPE NULL  +  IAM_EMPL_TYPE NOT NULL","UPPER(IAM_EMPL_TYPE)","Fall back to IAM type, uppercased"),
    @("Both NULL","'NULL_VALUE'","Sentinel - downstream lookup returns NULL without error")
) | ForEach-Object {$bg=if($r%2-eq 0){$clrWhite}else{$clrLtBlue}; for($c=0;$c-lt 3;$c++){Set-Cell $ws4 $r ($c+1) $_[$c] $false $bg 0x000000 10 $true}; $ws4.Rows($r).RowHeight=36; $r++}

$r++
# Lookup
Merge-Write $ws4 $r 1 5 "5. COMPENSATION_TYPE_CD LOOKUP  (lkp_ODIN_XREF_COMPENSATION_TYPE_CD)" $true $clrTeal 0xFFFFFF 11; $r++
Add-Header $ws4 $r 2 @("Attribute","Value") $clrNavy; $r++
@(
    @("Lookup Table","ODIN_XREF  (ODINAPPADM schema)"),
    @("Source Filter","SOURCE = $$SRC  AND  SOURCE_COLUMN = $$SRC_COLUMN"),
    @("Lookup Condition","SOURCE_VALUE = v_EMPL_TYPE  (case-insensitive)"),
    @("Return Column","ODIN_VALUE  ->  o_COMPENSATION_TYPE_CD"),
    @("Caching","Enabled (auto index + data cache in $PMCacheDir)"),
    @("Multi-match Policy","Use Any Value"),
    @("NULL Sentinel Handling","v_EMPL_TYPE = 'NULL_VALUE' -> IIF skips lookup, returns NULL")
) | ForEach-Object {$bg=if($r%2-eq 0){$clrWhite}else{$clrLtBlue}; for($c=0;$c-lt 2;$c++){Set-Cell $ws4 $r ($c+1) $_[$c] $false $bg 0x000000 10 $true}; $r++}

$r++
# Date casting
Merge-Write $ws4 $r 1 5 "6. DATE FIELD CASTING  (Source Qualifier SQL)" $true $clrTeal 0xFFFFFF 11; $r++
Add-Header $ws4 $r 4 @("Column","Raw CSV Format","SQL Cast","Notes") $clrNavy; $r++
@(
    @("HIRE_DT","YYYY-MM-DD","TO_DATE(SUBSTR(TRIM(col),1,19),'YYYY-MM-DD')","NULL on conversion error"),
    @("TERMINATION_DT","YYYY-MM-DD","TO_DATE(SUBSTR(TRIM(col),1,19),'YYYY-MM-DD')","NULL on conversion error"),
    @("LAST_DATE_WORKED","YYYY-MM-DD","TO_DATE(SUBSTR(TRIM(col),1,19),'YYYY-MM-DD')","NULL on conversion error"),
    @("LASTUPDDTTM","YYYY-MM-DD","TO_DATE(SUBSTR(TRIM(col),1,19),'YYYY-MM-DD')","NULL on conversion error"),
    @("JOB_ENTRY_DT","YYYY-MM-DD","TO_DATE(SUBSTR(TRIM(col),1,19),'YYYY-MM-DD')","NULL on conversion error"),
    @("REHIRE_DT","DD-Mon-RR  (e.g. 1-Jul-24)","TO_DATE(SUBSTR(TRIM(col),1,9),'DD-Mon-RR')","2-digit year; 00-49->2000s, 50-99->1900s"),
    @("SERVICE_DT","DD-Mon-RR","TO_DATE(SUBSTR(TRIM(col),1,9),'DD-Mon-RR')","Same 2-digit year rules"),
    @("CMPNY_SENIORITY_DT","DD-Mon-RR","TO_DATE(SUBSTR(TRIM(col),1,9),'DD-Mon-RR')","Same 2-digit year rules")
) | ForEach-Object {$bg=if($r%2-eq 0){0xFFFACD}else{0xFFFFCC}; for($c=0;$c-lt 4;$c++){Set-Cell $ws4 $r ($c+1) $_[$c] $false $bg 0x000000 10 $true}; $ws4.Rows($r).RowHeight=30; $r++}

$ws4.Columns("A").ColumnWidth=8; $ws4.Columns("B").ColumnWidth=55
$ws4.Columns("C").ColumnWidth=22; $ws4.Columns("D").ColumnWidth=38
$ws4.Columns("E").ColumnWidth=20
Write-Host "Sheet 4 done"

#===========================================================================
# SHEET 5 - DATA QUALITY & ROUTING
#===========================================================================
$ws5=$wb.Sheets.Add([System.Reflection.Missing]::Value,$wb.Sheets($wb.Sheets.Count))
$ws5.Name="Data Quality & Routing"; $ws5.Tab.Color=0xFF0000
$ws5.Rows(1).RowHeight=36
Merge-Write $ws5 1 1 5 "DATA QUALITY, ROUTING & SESSION MANAGEMENT" $true $clrNavy 0xFFFFFF 14 $false $false -4108
$r=3

Merge-Write $ws5 $r 1 5 "1. DUPLICATE EMPLID DETECTION  (RTR_DUPS Router)" $true $clrTeal 0xFFFFFF 11; $r++
Merge-Write $ws5 $r 1 5 "The Source Qualifier adds COUNT(*) OVER (PARTITION BY EMPLID) AS REC_COUNT. RTR_DUPS routes records based on this count." $false 0xFFF2CC 0x000000 10 $true; $ws5.Rows($r).RowHeight=40; $r++
Add-Header $ws5 $r 4 @("Router Group","Condition","Target","Action") $clrNavy; $r++
@(
    @("Group 1  (Unique)","REC_COUNT = 1","ODIN_PS_EMPLOYEE_DATA_RAW (Oracle)","Record is unique - load to main Oracle target table"),
    @("Group 2  (Dup First)","REC_COUNT > 1  (first occurrence)","ff_DUP_EMPLID_RECS (Flat File)","Write EMPLID + NAME + REC_COUNT to audit flat file"),
    @("Group 3  (Dup Others)","REC_COUNT > 1  (subsequent)","ff_DUP_EMPLID_RECS (Flat File)","All occurrences captured; file used for downstream investigation")
) | ForEach-Object {$bg=if($r%2-eq 0){$clrWhite}else{$clrLtBlue}; for($c=0;$c-lt 4;$c++){Set-Cell $ws5 $r ($c+1) $_[$c] $false $bg 0x000000 10 $true}; $ws5.Rows($r).RowHeight=40; $r++}

$r++
Merge-Write $ws5 $r 1 5 "2. DEDUPLICATION  (SRTTRANS Sorter)" $true $clrTeal 0xFFFFFF 11; $r++
Add-Header $ws5 $r 2 @("Attribute","Value") $clrNavy; $r++
@(
    @("Sort Keys","EMPLID (asc), NAME (asc)"),
    @("DISTINCT","YES - removes fully duplicate rows before final load"),
    @("Transformation Scope","All Input (global - not per partition)"),
    @("Cache","Auto-sized ($PMTempDir work directory)"),
    @("Result for this extract","0 duplicate EMPLIDs detected - ff_DUP_EMPLID_RECS will be empty")
) | ForEach-Object {$bg=if($r%2-eq 0){$clrWhite}else{$clrLtBlue}; for($c=0;$c-lt 2;$c++){Set-Cell $ws5 $r ($c+1) $_[$c] $false $bg 0x000000 10}; $r++}

$r++
Merge-Write $ws5 $r 1 5 "3. SESSION MANAGEMENT  (Stored Procedures)" $true $clrTeal 0xFFFFFF 11; $r++
Add-Header $ws5 $r 4 @("Stored Procedure","Execution","Call Text","Purpose") $clrNavy; $r++
@(
    @("ODIN_INFA_SESSION_BEGIN","Source Pre Load","ODIN_INFA_SESSION_BEGIN($$SESSION_BATCH_KEY)","Opens batch session record - sets up load lineage and audit tracking in ODINAPPADM"),
    @("ODIN_INFA_SESSION_END","Target Post Load","ODIN_INFA_SESSION_END($$SESSION_BATCH_KEY)","Closes batch session record - marks load complete; used by monitoring and reconciliation")
) | ForEach-Object {$bg=if($r%2-eq 0){$clrWhite}else{$clrLtBlue}; for($c=0;$c-lt 4;$c++){Set-Cell $ws5 $r ($c+1) $_[$c] $false $bg 0x000000 10 $true}; $ws5.Rows($r).RowHeight=48; $r++}

$r++
Merge-Write $ws5 $r 1 5 "4. DATA QUALITY OBSERVATIONS (from CSV analysis)" $true $clrTeal 0xFFFFFF 11; $r++
Add-Header $ws5 $r 3 @("Observation","Count / Impact","Recommendation") $clrNavy; $r++
@(
    @("Records with no/dummy email","1,494 records","Flag for IAM provisioning review; downstream processes relying on email will fail"),
    @("Contractor records (C-prefix EMPLID)","10,610 excluded","Filtered by SQ - do NOT appear in ODIN_PS_EMPLOYEE_DATA_RAW; verify separate contractor mapping"),
    @("Missing HR_STATUS (IAM-only)","10,813 records","Fully covered by HR_STATUS derivation rules; verify IAM_WORKERSTATUS completeness"),
    @("Blank COMPANY / CAIBRAND","~1,936 records","Gaps in org hierarchy - trace to upstream PS/IAM export; may impact reporting dimensions"),
    @("Two-digit year in REHIRE/SERVICE/CMPNY dates","Varies","RR format: 00-49 = 2000-2049, 50-99 = 1950-1999; review records near year boundary"),
    @("Duplicate EMPLIDs","0 in this extract","No action needed; monitor future extracts - RTR_DUPS will capture if they appear")
) | ForEach-Object {$bg=if($r%2-eq 0){$clrWhite}else{$clrLtBlue}; for($c=0;$c-lt 3;$c++){Set-Cell $ws5 $r ($c+1) $_[$c] $false $bg 0x000000 10 $true}; $ws5.Rows($r).RowHeight=44; $r++}

$ws5.Columns("A").ColumnWidth=30; $ws5.Columns("B").ColumnWidth=50
$ws5.Columns("C").ColumnWidth=20; $ws5.Columns("D").ColumnWidth=50
Write-Host "Sheet 5 done"

# Remove extra blank sheets
while($wb.Sheets.Count -gt 5){try{$wb.Sheets(1).Delete()}catch{break}}

$wb.SaveAs($outPath)
$wb.Close($false)
$xl.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null

if(Test-Path $outPath){
    $sz=[math]::Round((Get-Item $outPath).Length/1KB,1)
    Write-Host "SUCCESS: $outPath ($sz KB)"
}else{Write-Host "ERROR: file not created"}
