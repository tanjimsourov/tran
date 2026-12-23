$ErrorActionPreference = 'Stop'
$source = Split-Path -Parent $MyInvocation.MyCommand.Path
$target = 'D:\editorBackend\abuse-checker'
if (-not (Test-Path -LiteralPath $target -PathType Container)) { throw "Missing client folder: $target" }
$files = @(
    'clip_scan_launcher.py', 'compose.yaml', 'Dockerfile', 'drain_clips3.py',
    'prepare_resume.py', 'run-clips3-and-clips4.ps1', 'run_folder_abuse.py',
    'stop_gpu_service.py', 'verify_clip_output.py'
)
foreach ($name in $files) {
    $from = Join-Path $source $name
    $to = Join-Path $target $name
    if (-not (Test-Path -LiteralPath $from -PathType Leaf)) { throw "Missing package file: $from" }
    Copy-Item -LiteralPath $from -Destination $to -Force
    if (-not (Test-Path -LiteralPath $to -PathType Leaf)) { throw "Copy failed: $to" }
}
Set-Location -LiteralPath $target
if (-not (Test-Path -LiteralPath '.\.env' -PathType Leaf)) { throw 'Missing .env in client folder.' }
docker compose --env-file .env config --quiet
if ($LASTEXITCODE -ne 0) { throw 'Docker Compose configuration failed.' }
docker compose --env-file .env run --rm --build clip-scan
exit $LASTEXITCODE
