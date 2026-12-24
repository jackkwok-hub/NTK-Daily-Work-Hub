param(
  [Parameter(ValueFromRemainingArguments = $true)]
  [string[]]$Files
)

$ErrorActionPreference = "Stop"
$targets = @("HANDOVER.md")
if ($Files) { $targets += $Files }

$chunks = foreach ($f in $targets) {
  if (Test-Path $f) {
    "==================== $f ===================="
    Get-Content $f -Raw
    ""
  } else {
    Write-Warning "File not found: $f"
  }
}

$chunks -join "`r`n" | Set-Clipboard
Write-Host "Copied to clipboard: $($targets -join ', ')" -ForegroundColor Green