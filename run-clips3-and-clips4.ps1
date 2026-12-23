$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath 'D:\editorBackend\abuse-checker'

if (-not (Test-Path -LiteralPath 'D:\editorBackend\Abuse_Checker_clips3')) { throw 'Missing clips3 folder.' }
if (-not (Test-Path -LiteralPath 'D:\editorBackend\Abuse_Checker_clips4')) { throw 'Missing clips4 folder.' }
if (-not (Test-Path -LiteralPath '.\output\clip_abuse_status.xlsx')) { throw 'Missing output\clip_abuse_status.xlsx; keep the current workbook before running.' }

$failure = $null
try {
    # This finishes only batches already staged under the old clips3 plan.
    docker compose --env-file .env run --rm --build clip-drain
    if ($LASTEXITCODE -ne 0) { throw "Old clips3 batch drain failed: $LASTEXITCODE" }

    $verified = $false
    for ($attempt = 1; $attempt -le 5; $attempt++) {
        # One process alternates clips3/clips4 uploads and alone writes Excel.
        docker compose --env-file .env run --rm --build clip-scan
        if ($LASTEXITCODE -ne 0) { throw "Combined scan failed: $LASTEXITCODE" }
        docker compose --env-file .env run --rm clip-verify
        if ($LASTEXITCODE -eq 0) {
            Start-Sleep -Seconds 60
            docker compose --env-file .env run --rm clip-verify
            if ($LASTEXITCODE -eq 0) { $verified = $true; break }
        }
        Write-Host 'New MP4 files appeared; refreshing the combined plan.'
    }
    if (-not $verified) { throw 'Not every clip has a final 0/1 result. GPU scanner will stop; rerun after checking output.' }
    Write-Host 'Both folders verified in output\clip_abuse_status.xlsx.'
}
catch {
    $failure = $_
    Write-Error $_
}
finally {
    # Stops scanner processes and GPU memory use; Vast instance stays running.
    docker compose --env-file .env run --rm clip-stop
    if ($LASTEXITCODE -ne 0) { Write-Error 'GPU scanner stop request failed. Run supervisorctl stop abuse-checker on the GPU.' }
}
if ($failure) { exit 1 }
