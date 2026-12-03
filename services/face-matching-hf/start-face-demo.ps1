# Runs the Lost & Found face-matching service on this laptop and exposes it through a free
# Cloudflare quick tunnel, then points the Supabase process-face function at it.
#
#   powershell -ExecutionPolicy Bypass -File services\face-matching-hf\start-face-demo.ps1
#
# Needs: .venv in this folder (Python 3.11), cloudflared, and `npx supabase login --token ...`
# done once. Keep the window open during the demo; Ctrl+C stops everything.
# The tunnel address changes on every start, which is why the secret is updated each time.

$ErrorActionPreference = "Stop"
$Here = Split-Path -Parent $MyInvocation.MyCommand.Path
$Repo = Resolve-Path (Join-Path $Here "..\..")
$ProjectRef = "zyxhmcggvbivpyagromj"   # varisahayak-face project hosting face-bridge
$Port = 8080

# The API key the process-face function sends; read from the app's git-ignored .env.
$keyLine = Get-Content (Join-Path $Repo ".env") | Where-Object { $_ -match '^\s*FACE_API_KEY\s*=' } | Select-Object -First 1
if (-not $keyLine) { throw "FACE_API_KEY is missing from .env" }
$ApiKey = ($keyLine -split '=', 2)[1].Trim().Trim('"').Trim("'")

$env:FACE_API_KEY = $ApiKey
$env:PORT = "$Port"
$env:TF_CPP_MIN_LOG_LEVEL = "2"
$env:TF_USE_LEGACY_KERAS = "1"
$env:DEEPFACE_HOME = Join-Path $Here ".deepface"
$env:FACE_STORE_PATH = Join-Path $Here "store\faces.json"
$env:PYTHONUNBUFFERED = "1"
# RetinaFace is a second large TensorFlow model; on an 8 GB laptop loading it next to Facenet
# runs out of memory and the server is killed mid-request. OpenCV's Haar detector is light but
# marks shirts and backgrounds as faces on real phone selfies. MTCNN is small and accurate.
$env:FACE_REGISTRATION_DETECTOR = "mtcnn"
$env:FACE_RECOGNITION_DETECTOR = "mtcnn"
# Each extra augmented copy costs a full detect + embed pass; 8 made one registration take
# about a minute on this laptop, past face-bridge's 45 s budget. 2 keeps it near 20 s.
$env:AUGMENTATIONS_PER_PHOTO = "2"
# Measured on real phone selfies: same person 0.16, two different people 0.38. 0.40 let the
# second through, so the cut-off is tightened.
$env:FACE_MATCH_TOLERANCE = "0.30"

$logs = Join-Path $Here "logs"
New-Item -ItemType Directory -Force $logs | Out-Null

Write-Host "Starting face service on port $Port (first start loads the models, about 1 minute)..."
$py = Join-Path $Here ".venv\Scripts\python.exe"
$svc = Start-Process -FilePath $py -WorkingDirectory $Here -PassThru -NoNewWindow `
    -ArgumentList "-m", "waitress", "--host=127.0.0.1", "--port=$Port", "--threads=4", "wsgi:app" `
    -RedirectStandardOutput (Join-Path $logs "service.out.log") -RedirectStandardError (Join-Path $logs "service.err.log")

$ok = $false
for ($i = 0; $i -lt 90; $i++) {
    Start-Sleep -Seconds 2
    try { Invoke-RestMethod "http://127.0.0.1:$Port/health" -TimeoutSec 5 | Out-Null; $ok = $true; break } catch {}
    if ($svc.HasExited) { break }
}
if (-not $ok) { Write-Host "Face service did not start; see $logs\service.err.log"; exit 1 }
Write-Host "Face service is up."

Write-Host "Opening Cloudflare tunnel..."
$cfLog = Join-Path $logs "cloudflared.log"
if (Test-Path $cfLog) { Remove-Item $cfLog }
$cfExe = (Get-Command cloudflared -ErrorAction SilentlyContinue).Source
if (-not $cfExe) { $cfExe = "${env:ProgramFiles(x86)}\cloudflared\cloudflared.exe" }
# cloudflared prints the tunnel address to stderr; capture it there. (A --logfile argument
# breaks on this repository's path, which contains a space.)
$cf = Start-Process -FilePath $cfExe -PassThru -NoNewWindow `
    -ArgumentList "tunnel", "--no-autoupdate", "--url", "http://127.0.0.1:$Port" `
    -RedirectStandardError $cfLog -RedirectStandardOutput (Join-Path $logs "cloudflared.out.log")
$url = $null
for ($i = 0; $i -lt 60 -and -not $url; $i++) {
    Start-Sleep -Seconds 1
    if (Test-Path $cfLog) {
        $m = Select-String -Path $cfLog -Pattern 'https://[a-z0-9-]+\.trycloudflare\.com' | Select-Object -First 1
        if ($m) { $url = $m.Matches[0].Value }
    }
}
if (-not $url) { Write-Host "Tunnel did not come up; see $cfLog"; Stop-Process $svc.Id; exit 1 }
Write-Host "Public address: $url"

Write-Host "Pointing the face-bridge function at it..."
$envFile = Join-Path $env:TEMP "face-secrets.env"
Set-Content -Path $envFile -Value "FACE_API_URL=$url`nFACE_API_KEY=$ApiKey" -Encoding ascii
try {
    Push-Location $Repo
    npx supabase secrets set --env-file $envFile --project-ref $ProjectRef
} finally {
    Pop-Location
    Remove-Item $envFile -ErrorAction SilentlyContinue
}

Write-Host ""
Write-Host "Lost & Found face matching is LIVE. Keep this window open. Press Ctrl+C to stop."
try {
    while (-not $svc.HasExited -and -not $cf.HasExited) { Start-Sleep -Seconds 5 }
    Write-Host "A process stopped; check the logs folder."
} finally {
    foreach ($p in @($cf, $svc)) { if ($p -and -not $p.HasExited) { Stop-Process -Id $p.Id -Force } }
}
