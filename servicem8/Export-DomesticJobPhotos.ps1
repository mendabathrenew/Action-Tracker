# Export-DomesticJobPhotos.ps1
# Weekly export of ServiceM8 job photos for COMPLETED DOMESTIC jobs.
#
# Naming:  Surname_DD-MM-YYYY_job            (before/after and extras added below)
# Rule:    photo named "...before..." (else earliest upload)  -> _before
#          photo named "...after..."  (else latest upload)    -> _after
#          all other photos                                   -> _extra01, _extra02, ...
#          Customer signatures are skipped.
#
# Run modes:
#   -Mode Probe   Checks authentication, lists categories, finds one job with photos,
#                 and tests one photo download. Saves nothing to the photo bank.
#   -Mode Run     Exports the week's completed domestic jobs and writes a CSV report.
#
# Requirements: Windows PowerShell 5.1 or PowerShell 7, the OneDrive folder synced on this PC,
# and the ServiceM8 API key stored in the environment variable SERVICEM8_API_KEY.

param(
    [ValidateSet('Probe','Run')]
    [string]$Mode = 'Probe',

    # Folder in the synced OneDrive "Photo bank" library
    [string]$OutRoot = 'C:\Users\nicky\OneDrive - Mendabath UK Ltd\Mendabath UK''s files - Photo bank',

    # Week to report on: Monday to Friday containing this date (default: today)
    [datetime]$WeekOf = (Get-Date)
)

# Keep a log of every run so a scheduled run can be checked afterwards.
$LogDir = Join-Path $env:USERPROFILE 'Documents\Scripts\logs'
New-Item -ItemType Directory -Force $LogDir | Out-Null
Start-Transcript -Path (Join-Path $LogDir ("{0}_{1:yyyy-MM-dd_HHmm}.log" -f $Mode, (Get-Date))) | Out-Null

# ---------------- Settings ----------------
$ApiBase          = 'https://api.servicem8.com/api_1.0'
$AuthScheme       = 'ApiKey'        # confirmed working by probe
$StatusDone       = 'Completed'     # job status value (confirm in probe output)
$CategoryDomestic = 'Domestic'      # category name as shown in ServiceM8
$MaxNameLength    = 120
# ------------------------------------------

$ApiKey = [Environment]::GetEnvironmentVariable('SERVICEM8_API_KEY', 'User')
if (-not $ApiKey) { $ApiKey = $env:SERVICEM8_API_KEY }
if (-not $ApiKey) { throw 'SERVICEM8_API_KEY is not set. See the setup notes.' }

$AuthSchemes = @{
    'Basic'  = @{ Authorization = 'Basic ' + [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("$($ApiKey):")); Accept = 'application/json' }
    'Bearer' = @{ Authorization = "Bearer $ApiKey"; Accept = 'application/json' }
    'ApiKey' = @{ 'X-API-Key' = $ApiKey; Accept = 'application/json' }
}
$Headers = $AuthSchemes[$AuthScheme]

function Invoke-SM8 {
    param([string]$Path, [string]$Filter)
    $uri = "$ApiBase/$Path"
    if ($Filter) { $uri += '?$filter=' + [uri]::EscapeDataString($Filter) }
    $r = Invoke-RestMethod -Uri $uri -Headers $Headers -Method Get
    # Windows PowerShell 5.1 returns a JSON list as ONE object; unpack it so callers get items.
    # Some endpoints wrap the list as { value: [...], Count: n }.
    if ($r -and $r.PSObject.Properties['value'] -and $r.PSObject.Properties['Count']) { $r = $r.value }
    foreach ($item in $r) { $item }
}

function Get-SafeName([string]$s) {
    $bad = [IO.Path]::GetInvalidFileNameChars() -join ''
    ($s -replace "[$([regex]::Escape($bad))]", '') -replace '\s+', ' '
}

function Get-Surname([string]$fullName) {
    $parts = $fullName.Trim() -split '\s+'
    return $parts[-1]
}

function Get-Photos([string]$jobUuid) {
    # Attachment fields: attachment_name, file_type (e.g. ".jpg"), timestamp, uuid
    @(Invoke-SM8 -Path 'attachment.json' -Filter ("related_object_uuid eq '{0}'" -f $jobUuid)) |
        Where-Object {
            $_.active -eq 1 -and
            $_.file_type -match '^\.(jpe?g|png|heic)$' -and
            $_.signature_data -ne $true -and            # customer signatures are not job photos
            $_.attachment_source -notmatch 'SIGN' -and
            $_.attachment_name -notmatch 'signature'
        } |
        Sort-Object -Property timestamp
}

# Monday and Friday of the week containing $WeekOf
$monday = $WeekOf.Date.AddDays(-(([int]$WeekOf.DayOfWeek + 6) % 7))
$friday = $monday.AddDays(4)

if ($Mode -eq 'Probe') {
    Write-Host 'PROBE: authentication...' -ForegroundColor Cyan
    $null = Invoke-SM8 -Path 'job.json'
    Write-Host '  OK' -ForegroundColor Green

    Write-Host 'PROBE: categories...' -ForegroundColor Cyan
    try {
        $cats = @(Invoke-SM8 -Path 'category.json')
        $cats | ForEach-Object { '  {0}  {1}' -f $_.uuid, $_.name }
    } catch {
        Write-Host ("  category.json failed: {0}" -f $_.Exception.Message) -ForegroundColor Yellow
    }

    Write-Host 'PROBE: looking for a domestic job with photos (50 most recent domestic jobs)...' -ForegroundColor Cyan
    $allJobs = @(Invoke-SM8 -Path 'job.json')
    $domesticJobs = foreach ($j in $allJobs) {
        if ($j.category_uuid -eq '7339fca9-c1c1-4e05-9868-2298372121db') { $j }
    }
    $jobs = @($domesticJobs | Sort-Object -Property edit_date -Descending | Select-Object -First 50)
    $found = $null
    foreach ($j in $jobs) {
        $p = Get-Photos $j.uuid
        if ($p.Count -gt 0) { $found = $j; $photos = $p; break }
    }
    if (-not $found) {
        Write-Host 'No photos found on the 50 most recent domestic jobs. Send this output and I will widen the search.' -ForegroundColor Yellow
        return
    }
    Write-Host ("Job {0}: {1} photos. Attachment fields:" -f $found.generated_job_id, $photos.Count) -ForegroundColor Cyan
    $photos[0].PSObject.Properties | ForEach-Object { '  {0} = {1}' -f $_.Name, $_.Value }

    Write-Host 'PROBE: company lookup...' -ForegroundColor Cyan
    try {
        $c = Invoke-SM8 -Path ("company/{0}.json" -f $found.company_uuid)
        '  company name: {0}' -f $c.name
    } catch {
        Write-Host ("  company lookup failed: {0}" -f $_.Exception.Message) -ForegroundColor Yellow
    }

    Write-Host 'PROBE: photo download...' -ForegroundColor Cyan
    $test = Join-Path $env:TEMP ('probe_' + $photos[0].uuid + $photos[0].file_type)
    try {
        Invoke-WebRequest -Uri "$ApiBase/Attachment/$($photos[0].uuid).file" -Headers $Headers -OutFile $test -UseBasicParsing
        Write-Host "  Download OK: $test" -ForegroundColor Green
    } catch {
        Write-Host ("  Download FAILED: {0}" -f $_.Exception.Message) -ForegroundColor Red
    }
    Write-Host 'Probe finished. Nothing was saved to the photo bank.'
    return
}

# ---------------- Run mode ----------------
if (-not (Test-Path $OutRoot)) { throw "Photo bank folder not found: $OutRoot (is OneDrive synced?)" }

$domesticUuid = (@(Invoke-SM8 -Path 'category.json') | Where-Object { $_.name -eq $CategoryDomestic } | Select-Object -First 1).uuid
if (-not $domesticUuid) { throw "Category '$CategoryDomestic' not found in ServiceM8." }

$report = New-Object System.Collections.Generic.List[object]
$jobs = @(Invoke-SM8 -Path 'job.json')

$domestic = foreach ($j in $jobs) {
    if ($j.status -ne $StatusDone -or $j.category_uuid -ne $domesticUuid) { continue }
    # Jobs without a completion date have "0000-00-00 00:00:00"
    if (-not $j.completion_date -or $j.completion_date -like '0000*') { continue }
    $d = [datetime]$j.completion_date
    if ($d.Date -ge $monday -and $d.Date -le $friday) { $j }
}

foreach ($job in $domestic) {
    $company = Invoke-SM8 -Path ("company/{0}.json" -f $job.company_uuid)
    $surname = Get-SafeName (Get-Surname $company.name)
    $jobTag  = Get-SafeName ($job.job_description -split "`n" | Select-Object -First 1)
    $dateTag = ([datetime]$job.completion_date).ToString('dd-MM-yyyy')

    $photos = @(Get-Photos $job.uuid)

    # Before/after: use the words "before"/"after" in the photo name when present,
    # otherwise earliest upload = before, latest upload = after.
    $n = $photos.Count
    $beforeIdx = -1; $afterIdx = -1
    for ($i = 0; $i -lt $n; $i++) {
        if ($beforeIdx -lt 0 -and $photos[$i].attachment_name -match 'before') { $beforeIdx = $i }
    }
    for ($i = $n - 1; $i -ge 0; $i--) {
        if ($afterIdx -lt 0 -and $photos[$i].attachment_name -match 'after') { $afterIdx = $i }
    }
    if ($n -gt 0 -and $beforeIdx -lt 0) { $beforeIdx = 0 }
    if ($afterIdx -lt 0 -or $afterIdx -eq $beforeIdx) { $afterIdx = $n - 1 }
    if ($afterIdx -eq $beforeIdx) { $afterIdx = -1 }   # only one photo

    $saved = 0; $failed = 0; $reason = ''; $extraN = 0
    for ($i = 0; $i -lt $n; $i++) {
        if ($i -eq $beforeIdx)     { $tag = '_before' }
        elseif ($i -eq $afterIdx)  { $tag = '_after' }
        else                       { $extraN++; $tag = '_extra{0:D2}' -f $extraN }

        $ext  = $photos[$i].file_type
        $base = "{0}_{1}_{2}{3}" -f $surname, $dateTag, $jobTag, $tag
        if ($base.Length + $ext.Length -gt $MaxNameLength) {
            $base = "{0}_{1}_{2}{3}" -f $surname, $dateTag, ($jobTag.Split(' ')[0]), $tag
        }
        $dest = Join-Path $OutRoot ($base + $ext)
        if (Test-Path $dest) { continue }   # already saved on an earlier run

        try {
            Invoke-WebRequest -Uri "$ApiBase/Attachment/$($photos[$i].uuid).file" -Headers $Headers -OutFile $dest -UseBasicParsing
            $saved++
        } catch {
            $failed++
            $reason = $_.Exception.Message
        }
    }

    $report.Add([pscustomobject]@{
        JobNumber = $job.generated_job_id
        Client    = $company.name
        Completed = $dateTag
        Photos    = $photos.Count
        Saved     = $saved
        Failed    = $failed
        Note      = $reason
    })
}

$weekTag = $monday.ToString('yyyy-MM-dd')
$reportPath = Join-Path $OutRoot ("Report_{0}_domestic.csv" -f $weekTag)
$report | Export-Csv -Path $reportPath -NoTypeInformation -Encoding UTF8
Write-Host ("Done. {0} domestic jobs. Report: {1}" -f $report.Count, $reportPath) -ForegroundColor Green

Stop-Transcript | Out-Null
