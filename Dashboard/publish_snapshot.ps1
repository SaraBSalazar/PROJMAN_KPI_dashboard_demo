# Re-export the read-only KPI snapshot and republish it to its existing shared link.
#
# Run by the "KPI snapshot publish" Windows scheduled task (see HOW_TO_RUN.md), or by hand:
#     powershell -ExecutionPolicy Bypass -File publish_snapshot.ps1
#
# Steps: export the HTML from the live Excel/CSV files, then ask Claude Code (headless) to
# republish it to -ArtifactUrl so the link people already have shows the new data. If any
# data file is locked (open in Excel / mid-OneDrive-sync) the exporter exits 2 and this
# script stops without publishing -- the next scheduled run picks it up instead.
#
# Everything is appended to -LogFile next to this script.
#
# All machine- and person-specific paths are parameters -- there are no sensible defaults
# to ship in a public repo, so fill in your own before running this (or pass them on the
# command line every time):
#   powershell -File publish_snapshot.ps1 -ArtifactUrl "https://claude.ai/code/artifact/..." `
#       -Python "C:\path\to\python.exe" -ClaudeExe "C:\path\to\claude.exe"
param(
    [string]$Python      = "C:\path\to\your\python.exe",
    [string]$ClaudeExe   = (Join-Path $env:USERPROFILE ".local\bin\claude.exe"),
    [string]$ArtifactUrl = "",  # the existing artifact link to republish to -- see HOW_TO_RUN.md
    [string]$LogFile     = $null  # defaults to publish_snapshot.log next to this script
)

# Not "Stop": in Windows PowerShell 5.1 a native command writing to stderr under
# $ErrorActionPreference="Stop" raises NativeCommandError and kills the script, even on a
# clean exit code. Exit codes are checked explicitly below instead.
$ErrorActionPreference = "Continue"

$DashboardDir = Split-Path -Parent $MyInvocation.MyCommand.Path
# The Claude CLI must run from the repo root: it is the trusted workspace, and running it
# from a subfolder instead makes every tool call (the publish included) stall on a trust
# prompt that a non-interactive session can never answer.
$RepoRoot     = Split-Path -Parent (Split-Path -Parent $DashboardDir)
$SnapshotFile = Join-Path (Split-Path -Parent $DashboardDir) "Share\_artifact_snapshot.html"
if (-not $LogFile) { $LogFile = Join-Path $DashboardDir "publish_snapshot.log" }

function Write-Log($message) {
    $line = "[{0}] {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $message
    # Write-Host, not Write-Output: anything written to the output stream inside a function
    # is returned by that function, so a caller expecting an exit code would get an array of
    # log lines instead and misread every result.
    Write-Host $line
    Add-Content -Path $LogFile -Value $line -Encoding utf8
}

function ConvertTo-QuotedArgString($argList) {
    <#  One argv array -> the single command-line string Win32 CreateProcess expects,
        quoted per the MSVCRT/CommandLineToArgvW rules every non-cmd.exe Windows program
        parses its argv with (PowerShell's own native-exe invocation included).

        This is the actual fix for a bug that silently broke every scheduled publish on the
        private tree this demo is kept in sync with: Start-Process -ArgumentList $argList,
        given an ARRAY, just joins the elements with plain spaces and does NO quoting at
        all -- so a multi-line prompt (the Artifact-publish prompt below) arrives at the
        claude CLI as its first word only, with the rest landing as separate stray
        arguments.

        [System.Diagnostics.ProcessStartInfo].ArgumentList -- the obvious-looking .NET fix,
        which quotes each element automatically -- was tried and reverted: on the machine
        this was fixed on, that property does not exist on the installed .NET Framework at
        all; accessing it resolves to $null with no error, so every .Add() call below it
        silently no-ops and the child process ends up launched with ZERO arguments -- worse
        than the original bug, not better. Build the quoted string by hand instead; it has
        no such dependency. #>
    $parts = foreach ($arg in $argList) {
        $text = [string]$arg
        if ($text -eq "") { '""'; continue }
        if ($text -notmatch '[\s"]') { $text; continue }
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('"')
        $backslashes = 0
        foreach ($ch in $text.ToCharArray()) {
            if ($ch -eq '\') { $backslashes++; continue }
            if ($ch -eq '"') {
                # N backslashes immediately before a literal quote must become 2N+1 (the
                # extra one escapes the quote itself) -- CommandLineToArgvW's own rule.
                [void]$sb.Append('\' * ($backslashes * 2 + 1)).Append('"')
                $backslashes = 0
                continue
            }
            if ($backslashes -gt 0) { [void]$sb.Append('\' * $backslashes); $backslashes = 0 }
            [void]$sb.Append($ch)
        }
        # Backslashes trailing the whole argument sit right before the CLOSING quote this
        # function adds next, so they need doubling too, even with no literal quote to escape.
        if ($backslashes -gt 0) { [void]$sb.Append('\' * ($backslashes * 2)) }
        [void]$sb.Append('"')
        $sb.ToString()
    }
    return ($parts -join ' ')
}

function Invoke-Captured($exe, $argList, $workDir) {
    <#  Run a native command and return @{ Code; Out; Err }. Start-Process (rather than a
        bare call with 2>&1) keeps PowerShell 5.1 from turning ordinary stderr output into a
        terminating NativeCommandError. -ArgumentList is given ONE pre-quoted string (see
        ConvertTo-QuotedArgString), never the raw array -- passing the array here is exactly
        the bug this function used to have.  #>
    $outFile = [System.IO.Path]::GetTempFileName()
    $errFile = [System.IO.Path]::GetTempFileName()
    try {
        $proc = Start-Process -FilePath $exe -ArgumentList (ConvertTo-QuotedArgString $argList) -WorkingDirectory $workDir `
            -NoNewWindow -Wait -PassThru -RedirectStandardOutput $outFile -RedirectStandardError $errFile
        return @{
            Code = $proc.ExitCode
            Out  = (Get-Content $outFile -Raw -Encoding utf8)
            Err  = (Get-Content $errFile -Raw -Encoding utf8)
        }
    } finally {
        Remove-Item $outFile, $errFile -Force -ErrorAction SilentlyContinue
    }
}

function Test-ArtifactPublished($jsonLines, $artifactId) {
    <#  Whether the Artifact tool actually ran and succeeded, read from the --output-format
        stream-json transcript -- NOT a text search for the word "Published" near the
        artifact id. That text match could match Claude's own explanation of why it DIDN'T
        publish just as readily as a real success (both "published" and the artifact id can
        appear within the same few hundred characters of prose about failing to publish).

        This instead looks for the real signal: an assistant message whose content includes
        a tool_use block named "Artifact", followed by that tool call's own tool_result (not
        flagged is_error) naming this artifact id. Anything else -- including Claude merely
        TALKING about the Artifact tool -- returns false.  #>
    $openArtifactCalls = @{}
    foreach ($line in ($jsonLines -split "`r?`n")) {
        if (-not $line.Trim()) { continue }
        try { $obj = $line | ConvertFrom-Json } catch { continue }

        if ($obj.type -eq "assistant" -and $obj.message.content) {
            foreach ($block in $obj.message.content) {
                if ($block.type -eq "tool_use" -and $block.name -eq "Artifact") {
                    $openArtifactCalls[$block.id] = $true
                }
            }
        }
        if ($obj.type -eq "user" -and $obj.message.content) {
            foreach ($block in $obj.message.content) {
                if ($block.type -ne "tool_result" -or -not $openArtifactCalls.ContainsKey($block.tool_use_id)) { continue }
                if ($block.is_error) { continue }
                $text = if ($block.content -is [array]) { ($block.content | ForEach-Object { $_.text }) -join "`n" }
                        else { [string]$block.content }
                if ($text -match [regex]::Escape($artifactId)) { return $true }
            }
        }
    }
    return $false
}

Write-Log "--- snapshot publish started ---"

if (-not $ArtifactUrl)           { Write-Log "ABORT: -ArtifactUrl was not set. Pass the artifact link to republish to."; exit 1 }
if (-not (Test-Path $Python))    { Write-Log "ABORT: python not found at $Python"; exit 1 }
if (-not (Test-Path $ClaudeExe)) { Write-Log "ABORT: claude CLI not found at $ClaudeExe"; exit 1 }

# 1. Export -----------------------------------------------------------------------------------
$export = Invoke-Captured $Python @("export_snapshot.py") $DashboardDir
foreach ($stream in @($export.Out, $export.Err)) {
    if ($stream) { $stream.TrimEnd() -split "`r?`n" | ForEach-Object { Write-Log "  export: $_" } }
}

if ($export.Code -eq 2) {
    Write-Log "SKIPPED: a data file was locked. Nothing published; will retry next run."
    exit 0
}
if ($export.Code -ne 0) {
    Write-Log "ABORT: export failed (exit $($export.Code)). Nothing published."
    exit 1
}
if (-not (Test-Path $SnapshotFile)) {
    Write-Log "ABORT: expected $SnapshotFile after export, but it is missing."
    exit 1
}

# 2. Republish to the existing artifact link ----------------------------------------------------
# The file is already built, so the headless session only needs the Artifact tool: one call,
# passing `url` so it updates that artifact in place instead of creating a new link.
$prompt = @'
Publish an already-built HTML file as an artifact, updating an EXISTING artifact so its link keeps working.

file_path: {0}
url: {1}

Call the Artifact tool exactly once with that file_path and url, and set favicon to the bar-chart emoji. The file is complete already: do not read, edit, rebuild or review it, and do not call any other tool.
'@ -f $SnapshotFile, $ArtifactUrl

$artifactId = ([uri]$ArtifactUrl).Segments[-1].Trim('/')
$published = $false

# A headless session occasionally ends without running the tool (a permission prompt it
# can't answer), so try twice before giving up -- an unattended weekly run that silently
# skips is worse than one that retries.
foreach ($attempt in 1, 2) {
    Write-Log "publishing to $ArtifactUrl (attempt $attempt of 2) ..."
    # stream-json surfaces the Artifact tool's own result, which is the only trustworthy
    # proof the publish happened: `claude -p` exits 0 even when it ran no tool at all.
    $publish = Invoke-Captured $ClaudeExe @(
        "-p", $prompt, "--allowed-tools", "Artifact", "--permission-mode", "acceptEdits",
        "--output-format", "stream-json", "--verbose"
    ) $RepoRoot

    # Log the session's closing message rather than the whole JSON stream.
    foreach ($line in ($publish.Out -split "`r?`n")) {
        if (-not $line.Trim()) { continue }
        try { $obj = $line | ConvertFrom-Json } catch { continue }
        if ($obj.type -eq "result" -and $obj.result) {
            $obj.result.TrimEnd() -split "`r?`n" | ForEach-Object { Write-Log "  claude: $_" }
        }
    }
    if ($publish.Err) { $publish.Err.TrimEnd() -split "`r?`n" | ForEach-Object { Write-Log "  claude(err): $_" } }

    if ($publish.Code -eq 0 -and (Test-ArtifactPublished $publish.Out $artifactId)) {
        $published = $true
        break
    }
    Write-Log "  attempt $attempt did not publish (claude exit $($publish.Code))."
    if ($attempt -lt 2) { Start-Sleep -Seconds 20 }
}

if (-not $published) {
    Write-Log ("ABORT: both attempts ended without publishing (no Artifact result for $artifactId) -- " +
               "usually a permission prompt a non-interactive run can't answer. The exported file on " +
               "disk IS up to date; publish it from an interactive Claude session, or just run this " +
               "script again.")
    exit 1
}

Write-Log "--- snapshot publish finished OK (artifact updated) ---"
exit 0
