$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $PSScriptRoot
$pythonCommand = Get-Command python -ErrorAction Stop
$demoCandidates = @(
  Get-ChildItem -LiteralPath (Join-Path $projectRoot "examples") -File -Filter "EVOSkill_*.xlsx"
)
if ($demoCandidates.Count -ne 1) {
  throw "Expected exactly one sanitized EVOSkill demo workbook; found $($demoCandidates.Count)."
}
$demoInput = $demoCandidates[0].FullName

$promptCandidates = @(
  Get-ChildItem -LiteralPath (Join-Path $projectRoot "prompts\versions") -File -Filter "*v5.4*" |
    Sort-Object Length -Descending
)
if ($promptCandidates.Count -eq 0) {
  throw "Could not locate the v5.4 integrated prompt."
}
$promptFile = $promptCandidates[0].FullName

$entrypointCandidates = @(
  Get-ChildItem -LiteralPath $projectRoot -File -Filter "*.py" |
    Where-Object {
      Select-String -LiteralPath $_.FullName -SimpleMatch -Pattern "--analyze-gaps" -Quiet
    }
)
if ($entrypointCandidates.Count -ne 1) {
  throw "Expected exactly one EVOSkill CLI entrypoint; found $($entrypointCandidates.Count)."
}
$entrypoint = $entrypointCandidates[0].FullName
$previewOutput = Join-Path $projectRoot "output\demo_preview.xlsx"

& $pythonCommand.Source $entrypoint `
  --input $demoInput `
  --prompt $promptFile `
  --output $previewOutput `
  --ground-truth-version "DEMO-SYNTHETIC-v1" `
  --model "gpt-5.6-sol-2026-07-09" `
  --thinking off `
  --analyze-gaps `
  --dry-run

if ($LASTEXITCODE -ne 0) {
  throw "EVOSkill demo preflight failed with exit code $LASTEXITCODE."
}
