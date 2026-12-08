# Export-DomesticJobPhotos.ps1
# Weekly export of ServiceM8 job photos for COMPLETED DOMESTIC jobs.
#
# Naming:  Surname_DD-MM-YYYY_job            (before/after and extras added below)
# Rule:    earliest uploaded photo  -> _before
#          latest uploaded photo    -> _after
#          all other photos         -> _extra01, _extra02, ...
#
# Run modes:
#   -Mode Probe   Lists the fields the script reads from one job and tests one
#                 photo download. Saves nothing to the photo bank. Run this first.
#   -Mode Run     Exports the week's completed domestic jobs and writes a report.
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

# ---------------- Settings to confirm against your ServiceM8 data ----------------
$ApiBase        = 'https://api.servicem8.com/api_1.0'
$StatusDone     = 'Completed'      # job status value
$CategoryDomestic = 'Domestic'     # job category value
$MaxNameLength  = 120              # full filename length limit before shortening
# -----------------------------------------------------------------------------------

$ApiKey = [Environment]::GetEnvironmentVariable('SERVICEM8_API_KEY', 'User')
if (-not $ApiKey) { $ApiKey = $env:SERVICEM8_API_KEY }
if (-not $ApiKey) { throw 'SERVICEM8_API_KEY is not set. See the setup notes.' }

# Auth scheme is unverified. Probe mode tries each scheme below and prints which one works.
# Set $AuthScheme to the working name once known (Run mode uses it).
$AuthScheme = 'Basic'
$AuthSchemes = @{
    'Basic'   = @{ Authorization = 'Basic ' + [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("$($ApiKey):")); Accept = 'application/json' }
    'Bearer'  = @{ Authorization = "Bearer $ApiKey"; Accept = 'application/json' }
    'ApiKey'  = @{ 'X-API-Key' = $ApiKey; Accept = 'application/json' }
}
$Headers = $AuthSchemes[$AuthScheme]

function Invoke-SM8 {
    param([string]$Path, [string]$Filter)
    $uri = "$ApiBase/$Path"
    if ($Filter) { $uri += '?$filter=' + [uri]::EscapeDataString($Filter) }
    Invoke-RestMethod -Uri $uri -Headers $Headers -Method Get
}

function Get-SafeName([string]$s) {
    $bad = [IO.Path]::GetInvalidFileNameChars() -join ''
    ($s -replace "[$([regex]::Escape($bad))]", '') -replace '\s+', ' '
}

function Get-Surname([string]$fullName) {
    $parts = $fullName.Trim() -split '\s+'
    return $parts[-1]
}

# Monday and Friday of the week containing $WeekOf
$monday = $WeekOf.Date.AddDays(-(([int]$WeekOf.DayOfWeek + 6) % 7))
$friday = $monday.AddDays(4)

if ($Mode -eq 'Probe') {
    Write-Host 'PROBE: testing authentication schemes...' -ForegroundColor Cyan
    $working = $null
    foreach ($name in $AuthSchemes.Keys) {
        $Headers = $AuthSchemes[$name]
        try {
            $null = Invoke-SM8 -Path 'job.json'
            Write-Host ("  {0}: OK" -f $name) -ForegroundColor Green
            if (-not $working) { $working = $name }
        } catch {
            $code = $_.Exception.Response.StatusCode.value__
            Write-Host ("  {0}: failed ({1})" -f $name, $code) -ForegroundColor Yellow
        }
    }
    if (-not $working) {
        Write-Host 'No scheme worked. Send this output to support, or check the key type in ServiceM8.' -ForegroundColor Red
        return
    }
    $AuthScheme = $working
    $Headers = $AuthSchemes[$working]
    Write-Host ("Using '{0}'. Set `$AuthScheme = '{0}' at the top of the script." -f $working) -ForegroundColor Cyan

    Write-Host 'PROBE: reading jobs...' -ForegroundColor Cyan
    $jobs = Invoke-SM8 -Path 'job.json'
    Write-Host ("Jobs returned: {0}" -f @($jobs).Count)
    if (@($jobs).Count -gt 0) {
        $sample = @($jobs)[0]
        Write-Host 'Fields on the first job (check the status, category and date names):' -ForegroundColor Cyan
        $sample.PSObject.Properties | ForEach-Object { '{0} = {1}' -f $_.Name, $_.Value }
        $att = Invoke-SM8 -Path 'attachment.json' -Filter ("related_object_uuid eq '{0}'" -f $sample.uuid)
        $img = @($att) | Where-Object { $_.file_name -match '\.(jpe?g|png|heic)$' } | Select-Object -First 1
        if ($img) {
            $test = Join-Path $env:TEMP ('probe_' + $img.file_name)
            try {
                Invoke-WebRequest -Uri "$ApiBase/Attachment/$($img.uuid).file" -Headers $Headers -OutFile $test
                Write-Host "Photo download OK: $test" -ForegroundColor Green
            } catch {
                Write-Host ("Photo download FAILED: {0}" -f $_.Exception.Message) -ForegroundColor Red
            }
        } else { Write-Host 'No image attachment found on the first job.' }
    }
    Write-Host 'Probe finished. Nothing was saved to the photo bank.'
    return
}

# ---------------- Run mode ----------------
if (-not (Test-Path $OutRoot)) { throw "Photo bank folder not found: $OutRoot (is OneDrive synced?)" }

$report = New-Object System.Collections.Generic.List[object]
$jobs = @(Invoke-SM8 -Path 'job.json')

$domestic = $jobs | Where-Object {
    $_.status -eq $StatusDone -and
    $_.category -eq $CategoryDomestic -and
    ([datetime]$_.completion_date).Date -ge $monday -and
    ([datetime]$_.completion_date).Date -le $friday
}

foreach ($job in $domestic) {
    $company = Invoke-SM8 -Path ("company/{0}.json" -f $job.company_uuid)
    $surname = Get-SafeName (Get-Surname $company.name)
    $jobTag  = Get-SafeName $job.job_description.Split("`n")[0]
    $dateTag = ([datetime]$job.completion_date).ToString('dd-MM-yyyy')

    $photos = @(Invoke-SM8 -Path 'attachment.json' -Filter ("related_object_uuid eq '{0}'" -f $job.uuid)) |
        Where-Object { $_.file_name -match '\.(jpe?g|png|heic)$' } |
        Sort-Object { [datetime]$_.timestamp }

    $saved = 0; $failed = 0
    for ($i = 0; $i -lt $photos.Count; $i++) {
        if ($i -eq 0)                    { $tag = '_before' }
        elseif ($i -eq $photos.Count - 1) { $tag = '_after' }
        else                              { $tag = '_extra{0:D2}' -f $i }

        $ext  = [IO.Path]::GetExtension($photos[$i].file_name)
        $base = "{0}_{1}_{2}{3}" -f $surname, $dateTag, $jobTag, $tag
        if ($base.Length + $ext.Length -gt $MaxNameLength) {
            $base = "{0}_{1}_{2}{3}" -f $surname, $dateTag, ($jobTag.Split(' ')[0]), $tag
        }
        $dest = Join-Path $OutRoot ($base + $ext)
        if (Test-Path $dest) { continue }   # already saved on an earlier run

        try {
            Invoke-WebRequest -Uri "$ApiBase/Attachment/$($photos[$i].uuid).file" -Headers $Headers -OutFile $dest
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
        Note      = if ($failed) { $reason } else { '' }
    })
}

$weekTag = $monday.ToString('yyyy-MM-dd')
$reportPath = Join-Path $OutRoot ("Report_{0}_domestic.csv" -f $weekTag)
$report | Export-Csv -Path $reportPath -NoTypeInformation -Encoding UTF8
Write-Host ("Done. {0} domestic jobs. Report: {1}" -f $report.Count, $reportPath) -ForegroundColor Green
