$ErrorActionPreference = "Stop"

$projectDir = "C:\Users\tadvi\Desktop\F.L.E.X\WEB\F.L.E.X. PDF"
if (Test-Path (Join-Path $projectDir "package.json")) {
  Set-Location $projectDir
}

$appPath = ".\src\App.jsx"
if (-not (Test-Path $appPath)) {
  throw "Missing src/App.jsx in $(Get-Location)"
}

$bak = Join-Path $env:TEMP ("App-zip-fix-" + (Get-Date -Format "yyyyMMdd-HHmmss") + ".jsx")
Copy-Item $appPath $bak -Force
Write-Host "Backed up src/App.jsx -> $bak" -ForegroundColor Cyan

$lines = [System.Collections.Generic.List[string]]::new([string[]](Get-Content -Path $appPath))

for ($i = $lines.Count - 1; $i -ge 0; $i--) {
  if ($lines[$i] -match '^\s*\},\s*\[activeTool,\s*files\]\s*;\s*$') {
    $hasUseEffectAbove = $false
    for ($j = $i - 1; $j -ge [Math]::Max(0, $i - 80); $j--) {
      if ($lines[$j] -match '\buseEffect\s*\(') {
        $hasUseEffectAbove = $true
        break
      }
      if ($lines[$j] -match '^\s*(?:const|let|var|function|return)\b') {
        break
      }
    }
    if (-not $hasUseEffectAbove) {
      Write-Host ("Removed stray line {0}: {1}" -f ($i + 1), $lines[$i]) -ForegroundColor Yellow
      $lines.RemoveAt($i)
    }
  }
}

Set-Content -Path $appPath -Value ($lines -join "`r`n") -Encoding UTF8

npm run build
if ($LASTEXITCODE -ne 0) {
  throw "npm run build failed."
}

Write-Host "`nSUCCESS: dist/ built cleanly. Restart 'npm run preview' and press Ctrl + Shift + R." -ForegroundColor Green
