#Requires -Version 7

if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    throw 'Run this test with pwsh -NoProfile -STA -File tests\ui_hot_reload.ps1'
}

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework

$root = Split-Path $PSScriptRoot -Parent
$mainPath = Join-Path $root 'main_ui.ps1'
$tokens = $null
$parseErrors = $null
$mainAst = [System.Management.Automation.Language.Parser]::ParseFile($mainPath, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw ($parseErrors | Out-String) }
foreach ($name in 'Initialize-UiHelperTypes', 'Save-UiRuntimeState', 'Restore-UiRuntimeState', 'Import-UiFunctions', 'New-MainWindow') {
    $definition = $mainAst.Find({
        param($node)
        $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
    }, $true)
    if (-not $definition) { throw "Missing function: $name" }
    . ([scriptblock]::Create($definition.Extent.Text))
}

function Replace-TestFunction {
    param([string]$Source, [string]$Name, [string]$Replacement)
    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseInput($Source, [ref]$tokens, [ref]$errors)
    if ($errors.Count) { throw ($errors | Out-String) }
    $definition = $ast.Find({
        param($node)
        $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $Name
    }, $true)
    if (-not $definition) { throw "Missing function: $Name" }
    return $Source.Substring(0, $definition.Extent.StartOffset) + $Replacement + $Source.Substring($definition.Extent.EndOffset)
}

function Wait-TestCondition {
    param([scriptblock]$Condition, [string]$Description)
    $timeout = [DateTime]::UtcNow.AddSeconds(12)
    while ([DateTime]::UtcNow -lt $timeout) {
        [System.Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke(
            [Action]{}, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle
        )
        if (& $Condition) { return }
        Start-Sleep -Milliseconds 50
    }
    $diagnostics = if ($SyncHash.UiFunctionsWatcher) {
        " change=$($SyncHash.UiFunctionsWatcher.LastChangeUtcTicks) processed=$($SyncHash.UiFunctionsLastProcessedUtcTicks) messages=$($SyncHash.TestMessages -join '; ') helper=$([bool](Get-Command New-TestControl -ErrorAction SilentlyContinue))"
    } else {
        ''
    }
    $tabDiagnostics = if ($outputTab) {
        " headerCount=$($outputTab.Header.Children.Count) tooltip=$($outputTab.Header.ToolTip) content=$($outputTab.Content.GetType().FullName)"
    } else {
        ''
    }
    throw "Timed out: $Description$diagnostics$tabDiagnostics"
}

$directory = Join-Path ([System.IO.Path]::GetTempPath()) ("ScriptRunnerTest-" + [guid]::NewGuid())
[void][System.IO.Directory]::CreateDirectory($directory)
$uiDirectory = Join-Path $directory 'ui'
[void][System.IO.Directory]::CreateDirectory($uiDirectory)
$uiFunctionsPath = Join-Path $uiDirectory 'functions.ps1'
$foundationPath = Join-Path $uiDirectory 'foundation.ps1'
$componentsPath = Join-Path $uiDirectory 'components.ps1'
$outputPath = Join-Path $uiDirectory 'output.ps1'
$tasksPath = Join-Path $uiDirectory 'tasks.ps1'
$scheduledTogglePath = Join-Path $uiDirectory 'scheduled_toggle.ps1'
$customControlPath = Join-Path $uiDirectory 'test_control.ps1'
$jobPath = Join-Path $directory 'job.ps1'
$configPath = Join-Path $directory 'config.json'
$timer = $null
$watcher = $null
$windowShown = $false
$SyncHash = @{
    Host = $host
    ScriptRoot = $directory
    UiFunctionDefinitions = @{}
    UiFunctionsLastProcessedUtcTicks = 0L
    JobStates = @{}
    JobRecords = @{}
    ScheduledUi = [System.Collections.ArrayList]::new()
    ManualUi = [System.Collections.ArrayList]::new()
    RetiredUi = [System.Collections.ArrayList]::new()
    TestMessages = [System.Collections.ArrayList]::new()
}

try {
    $compatibilitySource = [System.IO.File]::ReadAllText((Join-Path $root 'ui\functions.ps1'))
    $foundationSource = [System.IO.File]::ReadAllText((Join-Path $root 'ui\foundation.ps1'))
    $componentsSource = [System.IO.File]::ReadAllText((Join-Path $root 'ui\components.ps1'))
    $outputSource = [System.IO.File]::ReadAllText((Join-Path $root 'ui\output.ps1'))
    $tasksSource = [System.IO.File]::ReadAllText((Join-Path $root 'ui\tasks.ps1'))
    $toggleSource = [System.IO.File]::ReadAllText((Join-Path $root 'ui\scheduled_toggle.ps1'))
    $foundationSource = Replace-TestFunction $foundationSource 'Show-Message' 'function Show-Message { param($Message, $Icon) [void]$SyncHash.TestMessages.Add($Message) }'
    [System.IO.File]::WriteAllText($uiFunctionsPath, $compatibilitySource)
    [System.IO.File]::WriteAllText($foundationPath, $foundationSource)
    [System.IO.File]::WriteAllText($componentsPath, $componentsSource)
    [System.IO.File]::WriteAllText($outputPath, $outputSource)
    [System.IO.File]::WriteAllText($tasksPath, $tasksSource)
    [System.IO.File]::WriteAllText($scheduledTogglePath, $toggleSource)
    [System.IO.File]::WriteAllText($jobPath, "while (`$true) { Write-Output 'tick'; Start-Sleep -Milliseconds 120 }")
    $config = @{
        ui = @{ useBuiltInOutput = $true }
        longRunning = @(@{ id = 'test'; title = 'test'; displayName = 'start'; stopDisplayName = 'stop'; scriptPath = $jobPath })
        oneTime = @(
            @{ id = 'manual'; title = 'manual'; displayName = 'manual'; scriptPath = $jobPath }
            @{ id = 'manual2'; title = 'manual'; displayName = 'manual2'; scriptPath = $jobPath }
        )
    } | ConvertTo-Json -Depth 5
    [System.IO.File]::WriteAllText($configPath, $config)

    Initialize-UiHelperTypes
    Import-UiFunctions -Directory $uiDirectory
    $SyncHash.Config = Read-ValidatedConfig -Path $configPath
    $SyncHash.ScheduledOnStartCallback = { param($JobName) Invoke-ScheduledOnStart -JobName $JobName }
    $SyncHash.ScheduledOnExitCallback = { param($JobName) Invoke-ScheduledOnExit -JobName $JobName }
    $SyncHash.Form = New-MainWindow
    if ($SyncHash.Form.ThemeMode -ne [System.Windows.ThemeMode]::System) {
        throw 'Main window is not following the system theme'
    }
    if ($SyncHash.Form.Content.RowDefinitions.Count -ne 3 -or
        [System.Windows.Controls.Grid]::GetRow($SyncHash.PanelSplitter) -ne 1 -or
        [System.Windows.Controls.Grid]::GetRow($SyncHash.OutputTabs) -ne 2 -or
        $SyncHash.PanelSplitter.ResizeDirection -ne [System.Windows.Controls.GridResizeDirection]::Rows -or
        $SyncHash.PanelSplitter.ResizeBehavior -ne [System.Windows.Controls.GridResizeBehavior]::PreviousAndNext -or
        $SyncHash.PanelSplitter.Visibility -ne [System.Windows.Visibility]::Collapsed) {
        throw 'Panel splitter is not configured between the operations and output panels'
    }
    $SyncHash.Form.ShowInTaskbar = $false
    $SyncHash.Form.WindowStyle = [System.Windows.WindowStyle]::None
    $SyncHash.Form.Opacity = 0
    $SyncHash.Form.Left = -10000
    $SyncHash.Form.Top = -10000
    $SyncHash.Form.Show()
    $windowShown = $true
    Wait-TestCondition { $SyncHash.ScheduledUi[0].ToggleButton.IsLoaded } 'scheduled toggle visual initialization'

    $scheduledPanel = $SyncHash.ScheduledUi[0].ToggleButton.Parent
    $scheduledButtons = @($scheduledPanel.Children | Where-Object { $_ -is [System.Windows.Controls.Button] })
    $toggleButton = $SyncHash.ScheduledUi[0].ToggleButton
    $manualButton = $SyncHash.ManualUi[0].Button
    if ($scheduledButtons.Count -ne 1 -or
        $toggleButton.Content -ne 'start' -or
        $toggleButton.ReadLocalValue([System.Windows.FrameworkElement]::StyleProperty) -ne [System.Windows.DependencyProperty]::UnsetValue -or
        $toggleButton.ReadLocalValue([System.Windows.Controls.Control]::TemplateProperty) -ne [System.Windows.DependencyProperty]::UnsetValue -or
        $toggleButton.Template -ne $manualButton.Template) {
        throw 'Long-running task did not retain the active theme style and template'
    }
    $lightPalette = Get-ScheduledTogglePalette -Button $toggleButton
    $lightStoppedColor = [System.Windows.Media.BrushConverter]::new().ConvertFromString($lightPalette.Stopped).ToString()
    $lightStoppedHoverColor = [System.Windows.Media.BrushConverter]::new().ConvertFromString($lightPalette.StoppedHover).ToString()
    $lightStoppedPressedColor = [System.Windows.Media.BrushConverter]::new().ConvertFromString($lightPalette.StoppedPressed).ToString()
    $startBorder = $toggleButton.Resources['ScriptRunner.Toggle.BackgroundElement']
    if ($null -eq $startBorder -or
        $startBorder -isnot [System.Windows.Controls.Border] -or
        $toggleButton.Background.ToString() -ne $lightStoppedColor -or
        $startBorder.Background.ToString() -ne $lightStoppedColor -or
        $toggleButton.Resources['ScriptRunner.Toggle.HoverBackground'].ToString() -ne $lightStoppedHoverColor -or
        $toggleButton.Resources['ScriptRunner.Toggle.PressedBackground'].ToString() -ne $lightStoppedPressedColor -or
        $toggleButton.Resources['ScriptRunner.Toggle.StateListeners'].Count -ne 3) {
        throw 'Start button background, hover, or pressed colors are incorrect'
    }
    Set-ScheduledToggleBackground -Button $toggleButton -InteractionState Hover
    if ($startBorder.Background.ToString() -ne $lightStoppedHoverColor) {
        throw 'Start button hover background is incorrect'
    }
    Set-ScheduledToggleBackground -Button $toggleButton -InteractionState Pressed
    if ($startBorder.Background.ToString() -ne $lightStoppedPressedColor) {
        throw 'Start button pressed background is incorrect'
    }
    Set-ScheduledToggleBackground -Button $toggleButton
    $themeForeground = $toggleButton.Foreground
    $toggleButton.Foreground = [System.Windows.Media.Brushes]::White
    $darkPalette = Get-ScheduledTogglePalette -Button $toggleButton
    $darkStoppedColor = [System.Windows.Media.BrushConverter]::new().ConvertFromString($darkPalette.Stopped).ToString()
    $darkStoppedHoverColor = [System.Windows.Media.BrushConverter]::new().ConvertFromString($darkPalette.StoppedHover).ToString()
    $darkStoppedPressedColor = [System.Windows.Media.BrushConverter]::new().ConvertFromString($darkPalette.StoppedPressed).ToString()
    if ($toggleButton.Background.ToString() -ne $darkStoppedColor -or
        $darkPalette.Stopped -eq $lightPalette.Stopped -or
        $toggleButton.Resources['ScriptRunner.Toggle.HoverBackground'].ToString() -ne $darkStoppedHoverColor -or
        $toggleButton.Resources['ScriptRunner.Toggle.PressedBackground'].ToString() -ne $darkStoppedPressedColor) {
        throw 'Button did not switch to a dark-theme palette when its theme foreground changed'
    }
    $toggleButton.Foreground = $themeForeground
    if ($toggleButton.Background.ToString() -ne $lightStoppedColor) {
        throw 'Button did not restore its palette when the theme foreground changed back'
    }
    $watcher = [ScriptRunner.ConfigChangeSignal]::new($uiDirectory, '*.ps1')
    $SyncHash.UiFunctionsWatcher = $watcher
    $uiFunctionsDirectory = $uiDirectory

    $tick = $mainAst.Find({
        param($node)
        $node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
            $node.Expression.Extent.Text -eq '$uiFunctionsRefreshTimer' -and
            $node.Member.Value -eq 'add_Tick'
    }, $true)
    if (-not $tick) { throw 'Missing UI function watcher callback' }
    $timer = [System.Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromMilliseconds(100)
    $timer.add_Tick($tick.Arguments[0].ScriptBlock.GetScriptBlock())
    $timer.Start()

    $definition = $SyncHash.Config.longRunning[0]
    if (-not (Start-ScriptJob -JobName $definition.JobName -ScriptPath $jobPath -JobDescription 'test' -Item $definition.Item -TaskKey $definition.TaskKey -TaskKind Scheduled -OnStart $SyncHash.ScheduledOnStartCallback -OnExit $SyncHash.ScheduledOnExitCallback)) {
        throw 'Failed to start test job'
    }
    $job = $SyncHash.JobStates[$definition.JobName]
    $pidBefore = $job.ProcessId
    $outputTab = $job.OutputTab
    Wait-TestCondition { $job.OutputTextBox.Text.Contains('tick') } 'initial job output'
    for ($lineNumber = 0; $lineNumber -lt 100; $lineNumber++) {
        Add-OutputLine -TextBox $job.OutputTextBox -Line "scroll test $lineNumber"
    }
    Wait-TestCondition {
        $job.OutputTextBox.GetLastVisibleLineIndex() -ge ($job.OutputTextBox.LineCount - 1)
    } 'selected output tab scrolling to the newest line'
    if ($SyncHash.PanelSplitter.Visibility -ne [System.Windows.Visibility]::Visible) {
        throw 'Panel splitter was not shown with the output panel'
    }
    $scheduledActions = @($outputTab.Content.Resources['ScriptRunner.Output.ActionEntries'])
    if ($scheduledActions.Count -ne 1 -or
        $scheduledActions[0].Button.Content -ne 'stop' -or
        -not [object]::ReferenceEquals(
            $outputTab.Content.Resources['ScriptRunner.Output.TextBox'],
            $job.OutputTextBox
        )) {
        throw 'Scheduled output tab did not expose the matching quick action'
    }
    if ($outputTab.Header.Children.Count -ne 3 -or
        $outputTab.Header.Children[1].Text.Contains('运行中') -or
        $outputTab.Header.ToolTip -ne '运行中' -or
        $outputTab.Content.Resources['ScriptRunner.Output.StatusText'].Text -ne '状态: 运行中' -or
        $outputTab.Content.Resources['ScriptRunner.Output.StatusIndicator'].Fill.ToString() -ne '#FF2F80ED') {
        throw 'Output tab did not show the compact title, running status dot, and detailed status'
    }
    $SyncHash.OperationsExpander.IsExpanded = $false
    if ($SyncHash.PanelSplitter.Visibility -ne [System.Windows.Visibility]::Collapsed) {
        throw 'Panel splitter should be hidden when the operations panel is collapsed'
    }
    $SyncHash.OperationsExpander.IsExpanded = $true
    if ($SyncHash.PanelSplitter.Visibility -ne [System.Windows.Visibility]::Visible) {
        throw 'Panel splitter was not restored when the operations panel expanded'
    }

    $legacyHeaderLabel = $outputTab.Header.Children[1]
    $legacyCloseButton = $outputTab.Header.Children[2]
    $legacyStatusText = $outputTab.Content.Resources['ScriptRunner.Output.StatusText']
    $legacyHeaderLabel.Text = "$($outputTab.Header.Children[1].Text) - 运行中"
    $outputTab.Header.ToolTip = $null
    $outputTab.Header.Children.Clear()
    [void]$outputTab.Header.Children.Add($legacyHeaderLabel)
    [void]$outputTab.Header.Children.Add($legacyCloseButton)
    [void]$outputTab.Content.Resources['ScriptRunner.Output.Actions'].Children.Remove($legacyStatusText)
    $outputTab.Content.Resources.Remove('ScriptRunner.Output.StatusIndicator')
    $outputTab.Content.Resources.Remove('ScriptRunner.Output.StatusText')
    $legacyDockPanel = $outputTab.Content
    [void]$legacyDockPanel.Children.Remove($job.OutputTextBox)
    $outputTab.Content = $job.OutputTextBox

    [System.IO.File]::WriteAllText($customControlPath, "function New-TestControl { 'loaded' }")
    Wait-TestCondition {
        (Get-Command New-TestControl -CommandType Function -ErrorAction SilentlyContinue) -and
        $SyncHash.UiFunctionsLastProcessedUtcTicks -ge $watcher.LastChangeUtcTicks -and
        $outputTab.Header.Children.Count -eq 3 -and
        $outputTab.Header.Children[1].Text -eq 'test' -and
        $outputTab.Header.ToolTip -eq '运行中' -or
        $SyncHash.TestMessages.Count -gt 0
    } 'automatic discovery of a new control file'
    if ($SyncHash.TestMessages.Count -gt 0) {
        throw "Legacy tab reload warned: $($SyncHash.TestMessages[-1])"
    }
    if ((New-TestControl) -ne 'loaded' -or $job.Process.HasExited -or
        $job.ProcessId -ne $pidBefore -or -not [object]::ReferenceEquals($job.OutputTab, $outputTab) -or
        -not [object]::ReferenceEquals($outputTab.Header.Children[1], $legacyHeaderLabel) -or
        -not [object]::ReferenceEquals($outputTab.Header.Children[2], $legacyCloseButton) -or
        $outputTab.Content -isnot [System.Windows.Controls.DockPanel] -or
        -not [object]::ReferenceEquals($outputTab.Content.Resources['ScriptRunner.Output.TextBox'], $job.OutputTextBox) -or
        $outputTab.Content.Resources['ScriptRunner.Output.StatusText'].Text -ne '状态: 运行中' -or
        $outputTab.Content.Resources['ScriptRunner.Output.StatusIndicator'].Fill.ToString() -ne '#FF2F80ED') {
        throw 'Adding a custom control file did not migrate the legacy tab while preserving the active job'
    }

    $safeHeader = $outputTab.Header
    $outputTab.Header = [System.Windows.Controls.Border]::new()
    $unsafeMessageCount = $SyncHash.TestMessages.Count
    [System.IO.File]::WriteAllText(
        $customControlPath,
        "function New-TestControl { 'loaded' }`nfunction Unsafe-ReloadHelper { 'unsafe' }"
    )
    Wait-TestCondition {
        $SyncHash.TestMessages.Count -gt $unsafeMessageCount -and
        $SyncHash.UiFunctionsLastProcessedUtcTicks -ge $watcher.LastChangeUtcTicks
    } 'unsafe tab reload warning'
    if ($outputTab.Header -isnot [System.Windows.Controls.Border] -or
        (Get-Command Unsafe-ReloadHelper -CommandType Function -ErrorAction SilentlyContinue) -or
        $job.Process.HasExited -or
        -not [object]::ReferenceEquals($job.OutputTab, $outputTab)) {
        throw 'Unsafe tab hot reload did not warn and roll back without affecting the job'
    }
    $outputTab.Header = $safeHeader
    $unsafeRestoreTicks = $watcher.LastChangeUtcTicks
    [System.IO.File]::WriteAllText($customControlPath, "function New-TestControl { 'loaded' }")
    Wait-TestCondition {
        $watcher.LastChangeUtcTicks -gt $unsafeRestoreTicks -and
        $SyncHash.UiFunctionsLastProcessedUtcTicks -ge $watcher.LastChangeUtcTicks
    } 'restore after unsafe reload'

    $toggleUpdated = $toggleSource.Replace('#F0DDDD', '#F1DDDD')
    if ($toggleUpdated -ceq $toggleSource) { throw 'Scheduled toggle test replacement did not match' }
    $toggleMessageCount = $SyncHash.TestMessages.Count
    [System.IO.File]::WriteAllText($scheduledTogglePath, $toggleUpdated)
    Wait-TestCondition {
        $SyncHash.ScheduledUi[0].ToggleButton.Background.ToString() -eq '#FFF1DDDD' -or
        $SyncHash.TestMessages.Count -gt $toggleMessageCount -or
        ($watcher.LastChangeUtcTicks -gt 0 -and
            $SyncHash.UiFunctionsLastProcessedUtcTicks -ge $watcher.LastChangeUtcTicks)
    } 'automatic reload of dedicated control file'
    if ($SyncHash.ScheduledUi[0].ToggleButton.Background.ToString() -ne '#FFF1DDDD') {
        throw 'Dedicated control file did not update the running-state button background'
    }
    if ($job.Process.HasExited -or $job.ProcessId -ne $pidBefore -or
        -not [object]::ReferenceEquals($job.OutputTab, $outputTab)) {
        throw 'Reloading the dedicated control file did not preserve the active job and output tab'
    }

    [System.IO.File]::WriteAllText($scheduledTogglePath, $toggleSource)
    Wait-TestCondition { $SyncHash.ScheduledUi[0].ToggleButton.Background.ToString() -eq '#FFF0DDDD' } 'restore dedicated control file'

    $updatedComponents = $componentsSource.Replace('$button.Height = 25', '$button.Height = 42')
    $updatedOutput = $outputSource.Replace(
        '$TextBox.AppendText($Line + [Environment]::NewLine)',
        '$TextBox.AppendText("updated: " + $Line + [Environment]::NewLine)'
    )
    if ($updatedComponents -ceq $componentsSource -or $updatedOutput -ceq $outputSource) {
        throw 'Test replacements did not match'
    }
    [System.IO.File]::WriteAllText($componentsPath, $updatedComponents)
    [System.IO.File]::WriteAllText($outputPath, $updatedOutput)
    Wait-TestCondition { $SyncHash.ScheduledUi[0].ToggleButton.Height -eq 42 -and $job.OutputTextBox.Text.Contains('updated: tick') } 'automatic reload and active job output'
    if ($job.Process.HasExited -or $job.ProcessId -ne $pidBefore -or
        -not [object]::ReferenceEquals($job.OutputTab, $outputTab) -or
        $SyncHash.ScheduledUi[0].ToggleButton.Content -ne 'stop' -or
        $SyncHash.ScheduledUi[0].ToggleButton.Tag -ne 'Running' -or
        $SyncHash.ScheduledUi[0].ToggleButton.Background.ToString() -ne ([System.Windows.Media.BrushConverter]::new().ConvertFromString($lightPalette.Running).ToString()) -or
        $startBorder.Background.ToString() -ne ([System.Windows.Media.BrushConverter]::new().ConvertFromString($lightPalette.Running).ToString()) -or
        $SyncHash.ScheduledUi[0].ToggleButton.Resources['ScriptRunner.Toggle.HoverBackground'].ToString() -ne ([System.Windows.Media.BrushConverter]::new().ConvertFromString($lightPalette.RunningHover).ToString()) -or
        $SyncHash.ScheduledUi[0].ToggleButton.Resources['ScriptRunner.Toggle.PressedBackground'].ToString() -ne ([System.Windows.Media.BrushConverter]::new().ConvertFromString($lightPalette.RunningPressed).ToString())) {
        throw 'Reload did not preserve the running job, output tab, or button state'
    }

    $previousControl = $SyncHash.ScheduledUi[0].ToggleButton
    $syntaxMessageCount = $SyncHash.TestMessages.Count
    [System.IO.File]::WriteAllText($outputPath, $updatedOutput + "`nfunction Invalid {")
    Wait-TestCondition { $SyncHash.TestMessages.Count -gt $syntaxMessageCount } 'syntax error notification'
    if (-not [object]::ReferenceEquals($previousControl, $SyncHash.ScheduledUi[0].ToggleButton) -or
        (New-StandardButton 'check').Height -ne 42 -or $job.Process.HasExited) {
        throw 'Syntax error did not preserve the previous UI and job'
    }

    $broken = (Replace-TestFunction $updatedComponents 'New-StandardButton' "function New-StandardButton { throw 'refresh failure' }") + "`nfunction Test-NewHelper { 'new' }"
    $rollbackDockPanel = $outputTab.Content
    [void]$rollbackDockPanel.Children.Remove($job.OutputTextBox)
    $outputTab.Content = $job.OutputTextBox
    $refreshMessageCount = $SyncHash.TestMessages.Count
    [System.IO.File]::WriteAllText($outputPath, $updatedOutput)
    [System.IO.File]::WriteAllText($componentsPath, $broken)
    Wait-TestCondition { $SyncHash.TestMessages.Count -gt $refreshMessageCount } 'refresh error notification'
    if (-not [object]::ReferenceEquals($previousControl, $SyncHash.ScheduledUi[0].ToggleButton) -or
        (New-StandardButton 'check').Height -ne 42 -or $job.Process.HasExited -or
        (Get-Command Test-NewHelper -CommandType Function -ErrorAction SilentlyContinue) -or
        -not [object]::ReferenceEquals($outputTab.Content, $job.OutputTextBox)) {
        throw 'Refresh failure did not restore the previous UI, methods, and job'
    }
    $outputTab.Content = $null
    [void]$rollbackDockPanel.Children.Add($job.OutputTextBox)
    $outputTab.Content = $rollbackDockPanel

    $removed = Replace-TestFunction $foundationSource 'Get-UseBuiltInOutput' ''
    $removedMessageCount = $SyncHash.TestMessages.Count
    [System.IO.File]::WriteAllText($componentsPath, $updatedComponents)
    [System.IO.File]::WriteAllText($foundationPath, $removed)
    Wait-TestCondition { $SyncHash.TestMessages.Count -gt $removedMessageCount } 'removed function notification'
    if (-not [object]::ReferenceEquals($previousControl, $SyncHash.ScheduledUi[0].ToggleButton) -or
        -not (Get-Command Get-UseBuiltInOutput -CommandType Function -ErrorAction SilentlyContinue)) {
        throw 'Removing a loaded function was not rejected'
    }

    $deletedMessageCount = $SyncHash.TestMessages.Count
    [System.IO.File]::WriteAllText($foundationPath, $foundationSource)
    [System.IO.File]::Delete($tasksPath)
    Wait-TestCondition { $SyncHash.TestMessages.Count -gt $deletedMessageCount } 'deleted file notification'
    if (-not [object]::ReferenceEquals($previousControl, $SyncHash.ScheduledUi[0].ToggleButton) -or $job.Process.HasExited) {
        throw 'Deleting the method file did not preserve the previous UI and job'
    }

    [System.IO.File]::WriteAllText($foundationPath, $foundationSource)
    [System.IO.File]::WriteAllText($componentsPath, $componentsSource)
    [System.IO.File]::WriteAllText($outputPath, $outputSource)
    [System.IO.File]::WriteAllText($tasksPath, $tasksSource)
    Wait-TestCondition { $SyncHash.ScheduledUi[0].ToggleButton.Height -eq 25 } 'recovery after failure'
    $SyncHash.ScheduledUi[0].ToggleButton.RaiseEvent(
        [System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)
    )
    if ($SyncHash.JobStates.ContainsKey($definition.JobName) -or
        $SyncHash.ScheduledUi[0].ToggleButton.Content -ne 'start' -or
        $SyncHash.ScheduledUi[0].ToggleButton.Tag -ne 'Stopped' -or
        $outputTab.Content.Resources['ScriptRunner.Output.ActionEntries'][0].Button.Content -ne 'start' -or
        $outputTab.Header.Children[1].Text.Contains('已停止') -or
        $outputTab.Header.ToolTip -ne '已停止' -or
        $outputTab.Content.Resources['ScriptRunner.Output.StatusText'].Text -ne '状态: 已停止' -or
        $outputTab.Content.Resources['ScriptRunner.Output.StatusIndicator'].Fill.ToString() -ne '#FF8A8F98') {
        throw 'Rebuilt toggle button did not stop the job and return to the start state'
    }

    $scheduledQuickAction = $outputTab.Content.Resources['ScriptRunner.Output.ActionEntries'][0].Button
    $scheduledQuickAction.RaiseEvent(
        [System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)
    )
    Wait-TestCondition { $SyncHash.JobStates.ContainsKey($definition.JobName) } 'scheduled quick-action restart'
    if ($scheduledQuickAction.Content -ne 'stop') {
        throw 'Scheduled quick action did not enter the running state'
    }
    $scheduledQuickAction.RaiseEvent(
        [System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)
    )

    $SyncHash.ManualUi[0].Button.RaiseEvent(
        [System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)
    )
    $manualDefinition = $SyncHash.Config.oneTime[0]
    Wait-TestCondition { $SyncHash.JobStates.ContainsKey($manualDefinition.JobName) } 'manual task start'
    $manualJob = $SyncHash.JobStates[$manualDefinition.JobName]
    $manualActions = @($manualJob.OutputTab.Content.Resources['ScriptRunner.Output.ActionEntries'])
    if ($manualActions.Count -ne 2 -or
        $manualActions[0].Button.Content -ne '停止' -or
        -not $manualActions[0].Button.IsEnabled -or
        $manualActions[1].Button.IsEnabled) {
        throw 'Manual output tab did not expose the grouped quick actions and current stop action'
    }
    $manualActions[0].Button.RaiseEvent(
        [System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)
    )
    if ($SyncHash.JobStates.ContainsKey($manualDefinition.JobName)) {
        throw 'Manual quick action did not stop the running task'
    }

    'PASS: UI extension discovery, custom control reload, native button template, state backgrounds, hover/pressed colors, active job and output, output quick actions, rollback, recovery'
} finally {
    if ($timer) { $timer.Stop() }
    if ($watcher) { $watcher.Dispose() }
    if ($windowShown -and $SyncHash.Form -and $SyncHash.Form.IsVisible) {
        $SyncHash.Form.Close()
    }
    foreach ($job in @($SyncHash.JobStates.Values)) {
        if ($job.Timer) { $job.Timer.Stop() }
        if ($job.Process) {
            if (-not $job.Process.HasExited) { $job.Process.Kill($true) }
            $job.Process.WaitForExit()
            $job.Process.Dispose()
        }
    }
    if (Test-Path -LiteralPath $directory) {
        Remove-Item -LiteralPath $directory -Recurse -Force
    }
}
