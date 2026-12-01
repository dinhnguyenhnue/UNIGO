<#
.SYNOPSIS
  Delegate one task from Claude (orchestrator) to Codex CLI or Gemini CLI.

.DESCRIPTION
  - Adds a standard preamble: follow .agents/AGENTS.md, stay in scope, report back.
  - Mode "read":  runs in the repo with read-only permissions, then checks nothing changed.
  - Mode "write": creates a separate git worktree + branch (agent/<run-id>) next to the repo,
                  the agent edits only there; nothing is committed, merged or pushed.
                  Claude reviews the diff and merges if it passes.
  - Saves prompt, full log and final answer under .agents/runs/<run-id>/ (git-ignored).

.EXAMPLE
  .\scripts\delegate.ps1 -Agent gemini -Mode read -Task "Tom tat muc IV trong .agents/AGENTS.md"
.EXAMPLE
  .\scripts\delegate.ps1 -Agent codex -Mode write -TaskFile .agents\runs\task.md
#>
param(
  [Parameter(Mandatory = $true)][ValidateSet('codex', 'gemini')][string]$Agent,
  [ValidateSet('read', 'write')][string]$Mode = 'read',
  [string]$Task,
  [string]$TaskFile,
  [string]$Model
)

$ErrorActionPreference = 'Stop'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding = $utf8
$OutputEncoding = $utf8

# ---- Task text -------------------------------------------------------------
if ($TaskFile) { $Task = [IO.File]::ReadAllText((Resolve-Path $TaskFile), [Text.Encoding]::UTF8) }
if ([string]::IsNullOrWhiteSpace($Task)) { throw 'Provide -Task or -TaskFile.' }

# ---- Paths -----------------------------------------------------------------
$repo = (git -C $PSScriptRoot rev-parse --show-toplevel).Trim() -replace '/', '\'
$runId = '{0}-{1}-{2}' -f (Get-Date -Format 'yyyyMMdd-HHmmss'), $Agent, $Mode
$runDir = Join-Path $repo ".agents\runs\$runId"
New-Item -ItemType Directory -Force $runDir | Out-Null

$workDir = $repo
$branch = $null
if ($Mode -eq 'write') {
  $branch = "agent/$runId"
  $workDir = Join-Path (Split-Path $repo -Parent) ("{0}-worktrees\{1}" -f (Split-Path $repo -Leaf), $runId)
  git -C $repo worktree add -q -b $branch $workDir HEAD
  if ($LASTEXITCODE -ne 0) { throw "git worktree add failed" }
}

# ---- Prompt ----------------------------------------------------------------
if ($Mode -eq 'read') {
  $modeRule = '- MODE: READ-ONLY. Do NOT create, modify or delete any file. Only read and answer.'
} else {
  $modeRule = "- MODE: WRITE. You are in a separate git worktree on branch '$branch'. Change only the files needed for this task. Do NOT commit, merge, push or delete unrelated files."
}
$prompt = @"
You are a delegated agent working for Claude (the orchestrator) in the UNIGO repository.
Rules:
- First read .agents/AGENTS.md completely and follow it. If a skill in .agents/skills/ fits the task, read its SKILL.md and follow it.
$modeRule
- Answer in Vietnamese.
- End your answer with three short sections: "Da lam", "File da doi", "Chua chac chan".

TASK:
$Task
"@
$promptFile = Join-Path $runDir 'prompt.md'
$logFile = Join-Path $runDir 'log.txt'
$resultFile = Join-Path $runDir 'result.md'
[IO.File]::WriteAllText($promptFile, $prompt, $utf8)

$before = (git -C $repo status --porcelain) -join "`n"

# ---- Run -------------------------------------------------------------------
# The prompt goes in through cmd.exe file redirection ("< prompt.md") so the UTF-8
# bytes reach the CLI untouched (PowerShell 5.1 pipes re-encode text to native programs).
$modelArg = if ($Model) { " -m `"$Model`"" } else { '' }
if ($Agent -eq 'codex') {
  $sandbox = if ($Mode -eq 'read') { 'read-only' } else { 'workspace-write' }
  $cmdLine = "codex.cmd exec -C `"$workDir`" -s $sandbox --color never$modelArg -o `"$resultFile`" - < `"$promptFile`" > `"$logFile`" 2>&1"
  cmd.exe /d /c $cmdLine
  $exitCode = $LASTEXITCODE
} else {
  $approval = if ($Mode -eq 'read') { 'plan' } else { 'auto_edit' }
  $cmdLine = "gemini.cmd -p `"Carry out the task given above.`" --approval-mode $approval --skip-trust -o text$modelArg < `"$promptFile`" > `"$resultFile`" 2> `"$logFile`""
  Push-Location $workDir
  try { cmd.exe /d /c $cmdLine; $exitCode = $LASTEXITCODE } finally { Pop-Location }
}
if (-not (Test-Path $resultFile)) { [IO.File]::WriteAllText($resultFile, '', $utf8) }
if ($exitCode -ne 0) {
  Write-Output "---- last lines of log ($logFile) ----"
  Get-Content $logFile -Tail 15 -Encoding UTF8
}

# ---- Checks & summary --------------------------------------------------------
$after = (git -C $repo status --porcelain) -join "`n"
$warning = ''
if ($Mode -eq 'read' -and $before -ne $after) {
  $warning = 'WARNING: repo changed during a read-only run. Review with git status.'
}
$changes = ''
if ($Mode -eq 'write') {
  $changes = (git -C $workDir status --porcelain) -join "`n"
  [IO.File]::WriteAllText((Join-Path $runDir 'changes.txt'), $changes, $utf8)
}

Write-Output '==================== RESULT ===================='
Get-Content $resultFile -Encoding UTF8
Write-Output ''
Write-Output '==================== DELEGATE SUMMARY ===================='
Write-Output "Agent    : $Agent ($Mode)"
Write-Output "Exit code: $exitCode"
Write-Output "Run dir  : $runDir"
Write-Output "Result   : $resultFile"
if ($branch) {
  Write-Output "Worktree : $workDir"
  Write-Output "Branch   : $branch"
  Write-Output "Changes  :"
  if ($changes) { Write-Output $changes } else { Write-Output '  (none)' }
}
if ($warning) { Write-Output $warning }
exit $exitCode
