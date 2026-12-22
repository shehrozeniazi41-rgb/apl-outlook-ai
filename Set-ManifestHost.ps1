param(
  [Parameter(Mandatory=$true)]
  [ValidatePattern('^https://[A-Za-z0-9.-]+(/[A-Za-z0-9._/-]+)?$')]
  [string]$BaseUrl
)
$ErrorActionPreference = 'Stop'
$BaseUrl = $BaseUrl.TrimEnd('/')
$manifestPath = Join-Path $PSScriptRoot 'manifest.xml'
if (-not (Test-Path $manifestPath)) { throw "manifest.xml not found in $PSScriptRoot" }
$content = Get-Content -LiteralPath $manifestPath -Raw
$hostUri = [Uri]$BaseUrl
$content = $content.Replace('https://YOUR-USERNAME.github.io/apl-outlook-ai', $BaseUrl)
$content = $content.Replace('https://YOUR-USERNAME.github.io', $hostUri.GetLeftPart([UriPartial]::Authority))
$outPath = Join-Path $PSScriptRoot 'APL-Outlook-AI-Assistant.xml'
Set-Content -LiteralPath $outPath -Value $content -Encoding UTF8
[xml]$null = Get-Content -LiteralPath $outPath -Raw
Write-Host "Created: $outPath" -ForegroundColor Green
Write-Host "Hosting URL: $BaseUrl"
Write-Host 'Review that all URLs in the manifest point to your published HTTPS site before importing.'
