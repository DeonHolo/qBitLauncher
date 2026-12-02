# Real result-window click callback, plans, workers and disposable file deletion.
# Only the dialog presentation and qBittorrent transport are substituted; no UI opens.
param([string]$SourcePath, [string]$ResultPath)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
. (Join-Path $PSScriptRoot '..\Source\Services.ps1')
. (Join-Path $PSScriptRoot '..\Source\Workflow.ps1')
. (Join-Path $PSScriptRoot '..\Source\UI.ps1')
$tempBase = [IO.Path]::GetFullPath([IO.Path]::GetTempPath())
$testRoot = Join-Path $tempBase ('qbitlauncher-cleanup-flow-' + [Guid]::NewGuid().ToString('N'))
$script:checks = 0; $script:popupErrors = New-Object System.Collections.ArrayList; $script:shownHashes = New-Object System.Collections.ArrayList; $script:shownRemoved = New-Object System.Collections.ArrayList
$script:removeTorrent = $false
function Assert-Flow { param([bool]$Condition, [string]$Message); if (-not $Condition) { throw $Message }; $script:checks++ }
function Show-CleanupConfirmForm {
    param($TorrentLabel, $TorrentHash, $SourcePath, $RootFolder, $SelectedPath, $TorrentRemoved)
    [void]$script:shownHashes.Add($TorrentHash); [void]$script:shownRemoved.Add($TorrentRemoved)
    return @{ RemoveSource = $true; RemoveExtracted = $false; RemoveTorrent = $script:removeTorrent; Permanent = $true; Acknowledged = $false; Plan = (Get-CleanupPlan -SourcePath $SourcePath -ExtractedPath $RootFolder -SelectedPath $SelectedPath -Mode SourceOnly) }
}
function Show-ThemedMessageBox {
    param($Message, $Title, $Buttons, $Icon)
    if ($Title -eq 'Permanent deletion') { return [Windows.Forms.DialogResult]::Yes }
    [void]$script:popupErrors.Add($Message)
}
function Invoke-ResponsiveTask {
    param($Title, $Action, $Arguments, $Functions, $Variables, [switch]$NoCancel)
    $task = Start-AppWorker -Action $Action -Arguments $Arguments -Functions $Functions -Variables $Variables
    try {
        $deadline = [DateTime]::UtcNow.AddSeconds(8)
        while (-not $task.Handle.IsCompleted -and [DateTime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 10 }
        if (-not $task.Handle.IsCompleted) { throw 'Fixture cleanup worker did not complete.' }
        $received = Receive-AppWorker $task
        if ($received.Error) { throw $received.Error }
        return $received.Values
    } finally { Stop-AppWorker $task }
}
function Remove-QBittorrentTorrent {
    param($TorrentHash, [bool]$DeleteFiles)
    if ($DeleteFiles) { throw 'The fixture must not request downloaded-file deletion from qBittorrent.' }
    [IO.File]::AppendAllText($Global:UserSettings.FixtureApiLog, $TorrentHash + [Environment]::NewLine)
    if ($Global:UserSettings.FixtureApiFails) { throw 'Fixture API unavailable' }
}
function Connect-QBittorrentApi { throw 'The fixture must not connect to qBittorrent.' }
function Invoke-QBittorrentApiRequest { throw 'The fixture must not send HTTP requests.' }
function Invoke-QBittorrentLocalApiRepairFlow { param($ErrorMessage, $RetryAction); return @{ Status = 'NotApplicable'; Message = $ErrorMessage } }
function New-FlowHarness {
    param($Definition, [string]$sourcePath, [string]$RootFolder, [string]$SessionId, [bool]$BreakLogger)
    $selectionState = @{ TorrentHash = ''; TorrentRemoved = $false; LastError = '' }
    $list = [pscustomobject]@{ SelectedItems = @() }; $TorrentName = 'Fixture game'
    $observed = @{ Logs = New-Object System.Collections.ArrayList; Renders = 0; BreakLogger = $BreakLogger }
    $addLog = { param($message); if ($observed.BreakLogger) { throw 'Fixture logger failed' }; [void]$observed.Logs.Add($message) }.GetNewClosure()
    $render = { $observed.Renders++ }.GetNewClosure()
    $notify = @($Definition.Body.EndBlock.Statements | Where-Object { $_ -is [Management.Automation.Language.AssignmentStatementAst] -and $_.Left.Extent.Text -eq '$cleanupMessages' })[0]
    if ($notify) { Invoke-Expression $notify.Extent.Text }
    $click = $Definition.Find({ param($node) $node -is [Management.Automation.Language.InvokeMemberExpressionAst] -and $node.Expression.Extent.Text -eq '$buttonMap.Cleanup' -and $node.Member.Value -eq 'Add_Click' }, $true)
    return @{ Action = (Invoke-Expression $click.Arguments[0].Extent.Text); State = $selectionState; Observed = $observed }
}
try {
    [void][IO.Directory]::CreateDirectory($testRoot)
    $Global:ConfigFile = Join-Path $testRoot 'config.json'; $Global:DataDirectory = Join-Path $testRoot 'appdata'; $Global:ScriptDir = Join-Path $testRoot 'Launcher'
    [void][IO.Directory]::CreateDirectory($Global:ScriptDir)
    Get-UserSettings
    $tokens = $null; $errors = $null
    if (-not $SourcePath) { $SourcePath = Join-Path $PSScriptRoot '..\Source\UI.ps1' }
    $ast = [Management.Automation.Language.Parser]::ParseFile($SourcePath, [ref]$tokens, [ref]$errors)
    if ($errors.Count) { throw ($errors.Message -join "`n") }
    $definition = $ast.Find({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Show-ExecutableSelectionForm' }, $false)
    foreach ($case in @('SourceOnly', 'SourceAndEntry', 'BrokenNotification', 'ApiFailure')) {
        $directory = Join-Path $testRoot $case; [void][IO.Directory]::CreateDirectory($directory)
        $archive = Join-Path $directory ('Game [source] ' + [char]0x6e38 + '.rar')
        $gameFolder = Join-Path $directory 'Extracted game'; [void][IO.Directory]::CreateDirectory($gameFolder)
        $game = Join-Path $gameFolder 'Game.exe'; [IO.File]::WriteAllText($archive, 'fixture archive'); [IO.File]::WriteAllText($game, 'fixture game')
        $Global:UserSettings.FixtureApiLog = Join-Path $directory 'api-calls.txt'; $Global:UserSettings.FixtureApiFails = $case -eq 'ApiFailure'
        $entry = Save-LauncherSession -SourcePath $archive -RootFolder $gameFolder -ArchivePath $archive -TorrentHash ('a' * 40) -TorrentName 'Fixture game'
        Get-UserSettings
        $script:removeTorrent = $case -ne 'SourceOnly'; $script:popupErrors.Clear(); $script:shownHashes.Clear(); $script:shownRemoved.Clear()
        $harness = New-FlowHarness $definition $archive $gameFolder $entry.Id ($case -eq 'BrokenNotification')
        & $harness.Action
        Assert-Flow ([IO.File]::Exists($game) -and [IO.Directory]::Exists($gameFolder)) "$case removed the extracted game during source-only file cleanup."
        Assert-Flow ($script:shownHashes[0] -ceq ('a' * 40)) "$case failed to restore a reopened session's torrent identity before showing cleanup."
        if ($case -eq 'ApiFailure') {
            Assert-Flow ([IO.File]::Exists($archive) -and $script:popupErrors.Count -eq 1 -and $script:popupErrors[0] -match 'Fixture API unavailable') 'A genuine API failure must preserve source files and report the actual failure.'
            continue
        }
        Assert-Flow (-not [IO.File]::Exists($archive) -and $script:popupErrors.Count -eq 0 -and $harness.Observed.Renders -eq 1) "$case did not complete source deletion and refresh the original window without a false error."
        if ($case -eq 'SourceOnly') {
            Assert-Flow (-not [IO.File]::Exists($Global:UserSettings.FixtureApiLog)) 'Deleting only source files must not call qBittorrent.'
        }
        else {
            Get-UserSettings
            $saved = Get-LauncherSession -Id $entry.Id
            Assert-Flow ($saved.TorrentRemoved -and -not $saved.TorrentHash -and $harness.State.TorrentRemoved) "$case lost a successful torrent removal while updating the view."
            Assert-Flow ([IO.File]::ReadAllLines($Global:UserSettings.FixtureApiLog).Count -eq 1) "$case repeated the completed torrent-removal request."
            # Reopening after completed cleanup must show the correct disabled reason.
            $script:removeTorrent = $false
            $reopened = New-FlowHarness $definition $archive $gameFolder $entry.Id $false
            & $reopened.Action
            Assert-Flow ($script:shownRemoved[1] -and -not $script:shownHashes[1] -and $script:popupErrors.Count -eq 0) 'A reopened session must explain already completed entry removal and tolerate an absent source.'
        }
    }
    $result = @{ Passed = $true; Checks = $script:checks; Suite = 'CleanupIntegration'; PowerShellVersion = $PSVersionTable.PSVersion.ToString() }
    if ($ResultPath) { [IO.File]::WriteAllText($ResultPath, ($result | ConvertTo-Json)) } else { [pscustomobject]$result }
}
catch {
    if ($ResultPath) { [IO.File]::WriteAllText($ResultPath, (@{ Passed = $false; Checks = $script:checks; Error = $_.Exception.Message; Suite = 'CleanupIntegration' } | ConvertTo-Json)); exit 1 }
    throw
}
finally {
    $resolved = [IO.Path]::GetFullPath($testRoot)
    if ($resolved.StartsWith($tempBase, [StringComparison]::OrdinalIgnoreCase) -and [IO.Path]::GetFileName($resolved).StartsWith('qbitlauncher-cleanup-flow-') -and [IO.Directory]::Exists($resolved)) { Remove-Item -LiteralPath $resolved -Recurse -Force }
}
