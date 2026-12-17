function Get-OutputTabStatusBrush {
    param([string]$Status)

    $color = if ($Status -eq '运行中') {
        '#2F80ED'
    } elseif ($Status -match '^启动失败$' -or
        ($Status -match '^已结束 \((?<ExitCode>-?\d+)\)$' -and
            [int]$Matches.ExitCode -ne 0)) {
        '#D64545'
    } elseif ($Status -match '^已结束 \(0\)$') {
        '#2E9D55'
    } else {
        '#8A8F98'
    }

    return [System.Windows.Media.BrushConverter]::new().ConvertFromString($color)
}

function Ensure-OutputTabStatusLayout {
    param([System.Windows.Controls.TabItem]$Tab)

    if (-not $Tab) {
        throw '无法迁移空的输出标签页。'
    }
    if ($Tab.Header -isnot [System.Windows.Controls.StackPanel]) {
        throw "输出标签页 '$($Tab.Tag)' 的标题不是可迁移的 StackPanel。"
    }
    if ($Tab.Content -isnot [System.Windows.Controls.DockPanel] -and
        $Tab.Content -isnot [System.Windows.Controls.TextBox]) {
        throw "输出标签页 '$($Tab.Tag)' 的内容不是可迁移的 DockPanel 或 TextBox。"
    }

    $content = $Tab.Content
    if ($content -is [System.Windows.Controls.TextBox]) {
        $textBox = $content
        $Tab.Content = $null
        $content = [System.Windows.Controls.DockPanel]::new()
        $content.LastChildFill = $true
        $content.Resources['ScriptRunner.Output.TextBox'] = $textBox
        $actions = [System.Windows.Controls.WrapPanel]::new()
        $actions.Margin = [System.Windows.Thickness]::new(4, 0, 4, 0)
        [System.Windows.Controls.DockPanel]::SetDock($actions, [System.Windows.Controls.Dock]::Top)
        [void]$content.Children.Add($actions)
        [void]$content.Children.Add($textBox)
        $content.Resources['ScriptRunner.Output.Actions'] = $actions
        $Tab.Content = $content
    }

    $actions = $content.Resources['ScriptRunner.Output.Actions']
    if (-not $actions) {
        $actions = [System.Windows.Controls.WrapPanel]::new()
        $actions.Margin = [System.Windows.Thickness]::new(4, 0, 4, 0)
        [System.Windows.Controls.DockPanel]::SetDock($actions, [System.Windows.Controls.Dock]::Top)
        $content.Children.Insert(0, $actions)
        $content.Resources['ScriptRunner.Output.Actions'] = $actions
    }
    if (-not $content.Resources['ScriptRunner.Output.TextBox'] -or
        $content.Resources['ScriptRunner.Output.TextBox'] -isnot [System.Windows.Controls.TextBox]) {
        throw "输出标签页 '$($Tab.Tag)' 缺少有效的输出文本框。"
    }

    $statusIndicator = $content.Resources['ScriptRunner.Output.StatusIndicator']
    $statusText = $content.Resources['ScriptRunner.Output.StatusText']
    $headerLabel = @($Tab.Header.Children | Where-Object {
        $_ -is [System.Windows.Controls.TextBlock]
    })[0]
    $closeButton = @($Tab.Header.Children | Where-Object {
        $_ -is [System.Windows.Controls.Button]
    })[0]

    $tabLabel = if ($headerLabel) { [string]$headerLabel.Text } else { [string]$Tab.Tag }
    $status = if ($Tab.Header.ToolTip) { [string]$Tab.Header.ToolTip } else { '' }
    if ([string]::IsNullOrWhiteSpace($status) -and
        $tabLabel -match '^(?<Label>.+) - (?<Status>运行中|启动失败|已结束(?: \(-?\d+\))?|已停止)$') {
        $tabLabel = $Matches.Label
        $status = $Matches.Status
    }

    $isRunning = $false
    foreach ($jobState in $SyncHash.JobStates.Values) {
        if ([object]::ReferenceEquals($jobState.OutputTab, $Tab)) {
            $isRunning = $true
            $tabLabel = [string]$jobState.OutputTabLabel
            $status = '运行中'
            $content.Resources['ScriptRunner.Output.TaskKey'] = [string]$jobState.TaskKey
            $content.Resources['ScriptRunner.Output.TaskKind'] = [string]$jobState.TaskKind
            $content.Resources['ScriptRunner.Output.OutputTabKey'] = [string]$jobState.OutputTabKey
            break
        }
    }
    if (-not $isRunning) {
        foreach ($record in $SyncHash.JobRecords.Values) {
            if ([string]$record.OutputTabKey -eq [string]$Tab.Tag) {
                $tabLabel = [string]$record.OutputTabLabel
                $status = [string]$record.State -replace '^状态:\s*', ''
                $content.Resources['ScriptRunner.Output.TaskKey'] = [string]$record.TaskKey
                $content.Resources['ScriptRunner.Output.TaskKind'] = [string]$record.TaskKind
                $content.Resources['ScriptRunner.Output.OutputTabKey'] = [string]$record.OutputTabKey
                break
            }
        }
    }
    if ([string]::IsNullOrWhiteSpace($status)) {
        $status = '已停止'
    }

    $needsHeaderMigration = -not $statusIndicator -or
        $Tab.Header.Children.Count -ne 3 -or
        $Tab.Header.Children[0] -isnot [System.Windows.Shapes.Ellipse] -or
        -not $headerLabel -or -not $closeButton
    if ($needsHeaderMigration) {
        if (-not $headerLabel) {
            $headerLabel = [System.Windows.Controls.TextBlock]::new()
            $headerLabel.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
        }
        if (-not $closeButton) {
            $closeButton = [System.Windows.Controls.Button]::new()
            $closeButton.Content = '×'
            $closeButton.Width = 20
            $closeButton.Height = 20
            $closeButton.Margin = [System.Windows.Thickness]::new(6, 0, 0, 0)
            $closeButton.Padding = [System.Windows.Thickness]::new(0)
            $closeButton.ToolTip = '任务结束或停止后可关闭此标签'
            $closeButton.Add_Click({
                foreach ($jobState in $SyncHash.JobStates.Values) {
                    if ([object]::ReferenceEquals($jobState.OutputTab, $Tab)) {
                        return
                    }
                }
                [void]$SyncHash.OutputTabs.Items.Remove($Tab)
                if ($SyncHash.OutputTabs.Items.Count -eq 0) {
                    Set-OutputTabsVisible -IsVisible $false
                }
            }.GetNewClosure())
        }
        $statusIndicator = [System.Windows.Shapes.Ellipse]::new()
        $statusIndicator.Width = 10
        $statusIndicator.Height = 10
        $statusIndicator.Margin = [System.Windows.Thickness]::new(0, 0, 6, 0)
        $statusIndicator.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
        $Tab.Header.Children.Clear()
        [void]$Tab.Header.Children.Add($statusIndicator)
        [void]$Tab.Header.Children.Add($headerLabel)
        [void]$Tab.Header.Children.Add($closeButton)
        $content.Resources['ScriptRunner.Output.StatusIndicator'] = $statusIndicator
    }

    if (-not $statusText) {
        $statusText = [System.Windows.Controls.TextBlock]::new()
        $statusText.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
        $statusText.Margin = [System.Windows.Thickness]::new(10, 0, 0, 0)
        $content.Resources['ScriptRunner.Output.StatusText'] = $statusText
    }
    if (-not $actions.Children.Contains($statusText)) {
        [void]$actions.Children.Add($statusText)
    }

    $headerLabel.Text = $tabLabel
    $closeButton.IsEnabled = -not $isRunning
    $statusIndicator.Fill = Get-OutputTabStatusBrush -Status $status
    $statusIndicator.ToolTip = $status
    $statusText.Text = "状态: $status"
    $statusText.ToolTip = $status
    $Tab.Header.ToolTip = $status
    return $true
}

function Set-OutputTabState {
    param(
        [System.Windows.Controls.TabItem]$Tab,
        [string]$TabLabel,
        [string]$Status,
        [bool]$CanClose
    )

    if (-not (Ensure-OutputTabStatusLayout -Tab $Tab)) {
        throw "输出标签页 '$($Tab.Tag)' 无法安全迁移。"
    }
    $statusIndicator = $Tab.Content.Resources['ScriptRunner.Output.StatusIndicator']
    $statusText = $Tab.Content.Resources['ScriptRunner.Output.StatusText']
    $Tab.Header.Children[1].Text = $TabLabel
    $Tab.Header.Children[2].IsEnabled = $CanClose
    $Tab.Header.ToolTip = $Status
    $statusIndicator.Fill = Get-OutputTabStatusBrush -Status $Status
    $statusIndicator.ToolTip = $Status
    $statusText.Text = "状态: $Status"
    $statusText.ToolTip = $Status
    Update-OutputTabActions -Tab $Tab
}

function Get-OutputTextBox {
    param([System.Windows.Controls.TabItem]$Tab)

    if ($Tab.Content -is [System.Windows.Controls.TextBox]) {
        return $Tab.Content
    }

    return $Tab.Content.Resources['ScriptRunner.Output.TextBox']
}

function Set-OutputTabsVisible {
    param([bool]$IsVisible)

    if ($IsVisible) {
        if ($SyncHash.OperationsExpander.IsExpanded) {
            $SyncHash.OperationsRow.Height = [System.Windows.GridLength]::new(2, [System.Windows.GridUnitType]::Star)
            $SyncHash.PanelSplitter.Visibility = [System.Windows.Visibility]::Visible
        } else {
            $SyncHash.OperationsRow.Height = [System.Windows.GridLength]::Auto
            $SyncHash.PanelSplitter.Visibility = [System.Windows.Visibility]::Collapsed
        }
        $SyncHash.SplitterRow.Height = [System.Windows.GridLength]::Auto
        $SyncHash.OutputRow.Height = [System.Windows.GridLength]::new(1, [System.Windows.GridUnitType]::Star)
        $SyncHash.OutputTabs.Visibility = [System.Windows.Visibility]::Visible
        return
    }

    $SyncHash.OutputTabs.Visibility = [System.Windows.Visibility]::Collapsed
    $SyncHash.PanelSplitter.Visibility = [System.Windows.Visibility]::Collapsed
    $SyncHash.SplitterRow.Height = [System.Windows.GridLength]::Auto
    $SyncHash.OutputRow.Height = [System.Windows.GridLength]::Auto
    $SyncHash.OperationsRow.Height = [System.Windows.GridLength]::new(1, [System.Windows.GridUnitType]::Star)
}

function New-JobOutputTab {
    param(
        [string]$TabKey,
        [string]$TabLabel,
        [string]$TaskKey,
        [ValidateSet('Scheduled', 'Manual')]
        [string]$TaskKind
    )

    foreach ($existingTab in $SyncHash.OutputTabs.Items) {
        if ($existingTab.Tag -eq $TabKey) {
            if (-not (Ensure-OutputTabStatusLayout -Tab $existingTab)) {
                throw "输出标签页 '$TabKey' 无法安全迁移。"
            }
            $existingActions = if ($existingTab.Content -is [System.Windows.Controls.DockPanel]) {
                @($existingTab.Content.Resources['ScriptRunner.Output.ActionEntries'])
            } else {
                @()
            }
            if ($existingActions.Count -eq 0) {
                Configure-OutputTabActions -Tab $existingTab -TaskKey $TaskKey -TaskKind $TaskKind -OutputTabKey $TabKey
            }
            Set-OutputTabState -Tab $existingTab -TabLabel $TabLabel -Status '运行中' -CanClose $false
            $SyncHash.OutputTabs.SelectedItem = $existingTab
            Set-OutputTabsVisible -IsVisible $true
            Add-OutputLine -TextBox (Get-OutputTextBox -Tab $existingTab) -Line "--- 新一轮运行: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') ---"

            return [pscustomobject]@{
                Tab     = $existingTab
                TextBox = (Get-OutputTextBox -Tab $existingTab)
                Created = $false
            }
        }
    }

    $textBox = [System.Windows.Controls.TextBox]::new()
    $textBox.IsReadOnly = $true
    $textBox.AcceptsReturn = $true
    $textBox.TextWrapping = [System.Windows.TextWrapping]::NoWrap
    $textBox.VerticalScrollBarVisibility = [System.Windows.Controls.ScrollBarVisibility]::Auto
    $textBox.HorizontalScrollBarVisibility = [System.Windows.Controls.ScrollBarVisibility]::Auto
    $textBox.FontFamily = [System.Windows.Media.FontFamily]::new('Consolas')
    $textBox.Margin = [System.Windows.Thickness]::new(4)
    $textBox.Tag = 0

    $header = [System.Windows.Controls.StackPanel]::new()
    $header.Orientation = [System.Windows.Controls.Orientation]::Horizontal
    $statusIndicator = [System.Windows.Shapes.Ellipse]::new()
    $statusIndicator.Width = 10
    $statusIndicator.Height = 10
    $statusIndicator.Margin = [System.Windows.Thickness]::new(0, 0, 6, 0)
    $statusIndicator.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $statusIndicator.Fill = Get-OutputTabStatusBrush -Status '运行中'
    $statusIndicator.ToolTip = '运行中'
    $headerLabel = [System.Windows.Controls.TextBlock]::new()
    $headerLabel.Text = $TabLabel
    $headerLabel.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $closeButton = [System.Windows.Controls.Button]::new()
    $closeButton.Content = '×'
    $closeButton.Width = 20
    $closeButton.Height = 20
    $closeButton.Margin = [System.Windows.Thickness]::new(6, 0, 0, 0)
    $closeButton.Padding = [System.Windows.Thickness]::new(0)
    $closeButton.IsEnabled = $false
    $closeButton.ToolTip = '任务结束或停止后可关闭此标签'
    $header.ToolTip = '运行中'
    [void]$header.Children.Add($statusIndicator)
    [void]$header.Children.Add($headerLabel)
    [void]$header.Children.Add($closeButton)

    $tab = [System.Windows.Controls.TabItem]::new()
    $tab.Header = $header
    $tab.Tag = $TabKey
    $content = [System.Windows.Controls.DockPanel]::new()
    $content.LastChildFill = $true
    $content.Resources['ScriptRunner.Output.TextBox'] = $textBox
    $actions = [System.Windows.Controls.WrapPanel]::new()
    $actions.Margin = [System.Windows.Thickness]::new(4, 0, 4, 0)
    [System.Windows.Controls.DockPanel]::SetDock($actions, [System.Windows.Controls.Dock]::Top)
    $statusText = [System.Windows.Controls.TextBlock]::new()
    $statusText.Text = '状态: 运行中'
    $statusText.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $statusText.Margin = [System.Windows.Thickness]::new(10, 0, 0, 0)
    $statusText.ToolTip = '运行中'
    [void]$content.Children.Add($actions)
    [void]$content.Children.Add($textBox)
    $content.Resources['ScriptRunner.Output.Actions'] = $actions
    $content.Resources['ScriptRunner.Output.StatusIndicator'] = $statusIndicator
    $content.Resources['ScriptRunner.Output.StatusText'] = $statusText
    $tab.Content = $content
    Configure-OutputTabActions -Tab $tab -TaskKey $TaskKey -TaskKind $TaskKind -OutputTabKey $TabKey

    $closeHandler = {
        foreach ($jobState in $SyncHash.JobStates.Values) {
            if ([object]::ReferenceEquals($jobState.OutputTab, $tab)) {
                return
            }
        }

        [void]$SyncHash.OutputTabs.Items.Remove($tab)
        if ($SyncHash.OutputTabs.Items.Count -eq 0) {
            Set-OutputTabsVisible -IsVisible $false
        }
    }.GetNewClosure()
    $closeButton.Add_Click($closeHandler)

    [void]$SyncHash.OutputTabs.Items.Add($tab)
    Set-OutputTabsVisible -IsVisible $true
    $SyncHash.OutputTabs.SelectedItem = $tab

    return [pscustomobject]@{
        Tab     = $tab
        TextBox = $textBox
        Created = $true
    }
}

function Get-OutputTabTaskEntries {
    param(
        [string]$TaskKey,
        [string]$TaskKind,
        [string]$OutputTabKey
    )

    $entries = [System.Collections.ArrayList]::new()
    if ($TaskKind -eq 'Scheduled') {
        foreach ($definition in $SyncHash.Config.longRunning) {
            if ($definition.TaskKey -eq $TaskKey -or $definition.JobName -eq $OutputTabKey) {
                [void]$entries.Add([pscustomobject]@{
                    Definition = $definition
                    TaskKind   = 'Scheduled'
                    TabKey     = $OutputTabKey
                    TabLabel   = Get-DisplayDescription -Title ([string]$definition.Item.title) -DisplayName ([string]$definition.Item.displayName)
                })
                return ,$entries
            }
        }
    } elseif ($TaskKind -eq 'Manual') {
        foreach ($definition in $SyncHash.Config.oneTime) {
            $tabKey = "ManualGroup:$($definition.Item.title)"
            if ($tabKey -eq $OutputTabKey) {
                [void]$entries.Add([pscustomobject]@{
                    Definition = $definition
                    TaskKind   = 'Manual'
                    TabKey     = $OutputTabKey
                    TabLabel   = [string]$definition.Item.title
                })
            }
        }
    }

    if ($entries.Count -eq 0) {
        foreach ($record in $SyncHash.JobRecords.Values) {
            $recordOutputTabKey = if ($record.ContainsKey('OutputTabKey')) {
                [string]$record.OutputTabKey
            } elseif ($SyncHash.JobStates.ContainsKey($record.JobName)) {
                [string]$SyncHash.JobStates[$record.JobName].OutputTabKey
            } elseif ($record.TaskKind -eq 'Scheduled') {
                [string]$record.JobName
            } else {
                ''
            }
            if ($record.TaskKind -ne $TaskKind -or $recordOutputTabKey -ne $OutputTabKey) {
                continue
            }
            [void]$entries.Add([pscustomobject]@{
                Definition = [pscustomobject]@{
                    TaskKey = $record.TaskKey
                    JobName = $record.JobName
                    Item    = $record.Item
                }
                TaskKind = $record.TaskKind
                TabKey   = $OutputTabKey
                TabLabel = $record.Description
            })
        }
    }

    return ,$entries
}

function Invoke-OutputTaskAction {
    param([psobject]$Entry)

    $definition = $Entry.Definition
    $jobName = $definition.JobName
    if ($SyncHash.JobStates.ContainsKey($jobName)) {
        Stop-ScriptJob -JobName $jobName | Out-Null
        return
    }

    $hasOtherManualJob = $Entry.TaskKind -eq 'Manual' -and
        @($SyncHash.JobStates.Values | Where-Object { $_.TaskKind -eq 'Manual' }).Count -gt 0
    if ($hasOtherManualJob) {
        return
    }

    $description = if ($Entry.TaskKind -eq 'Scheduled') {
        Get-DisplayDescription -Title ([string]$definition.Item.title) -DisplayName ([string]$definition.Item.displayName)
    } else {
        [string]$definition.Item.displayName
    }
    $onStart = if ($Entry.TaskKind -eq 'Scheduled') {
        $SyncHash.ScheduledOnStartCallback
    } else {
        { Set-ManualButtonsState -IsEnabled $false }
    }
    $onExit = if ($Entry.TaskKind -eq 'Scheduled') {
        $SyncHash.ScheduledOnExitCallback
    } else {
        { Set-ManualButtonsState -IsEnabled $true }
    }

    Start-ScriptJob -JobName $jobName -ScriptPath ([string]$definition.Item.scriptPath) `
        -JobDescription $description -Item $definition.Item -TaskKey $definition.TaskKey `
        -TaskKind $Entry.TaskKind -OutputTabKey $Entry.TabKey -OutputTabLabel $Entry.TabLabel `
        -OnStart $onStart -OnExit $onExit | Out-Null
}

function Configure-OutputTabActions {
    param(
        [System.Windows.Controls.TabItem]$Tab,
        [string]$TaskKey,
        [string]$TaskKind,
        [string]$OutputTabKey
    )

    $actions = $Tab.Content.Resources['ScriptRunner.Output.Actions']
    if (-not $actions) {
        return
    }

    $Tab.Content.Resources['ScriptRunner.Output.TaskKey'] = $TaskKey
    $Tab.Content.Resources['ScriptRunner.Output.TaskKind'] = $TaskKind
    $Tab.Content.Resources['ScriptRunner.Output.OutputTabKey'] = $OutputTabKey
    $actionEntries = [System.Collections.ArrayList]::new()
    foreach ($entry in (Get-OutputTabTaskEntries -TaskKey $TaskKey -TaskKind $TaskKind -OutputTabKey $OutputTabKey)) {
        $button = if ($TaskKind -eq 'Scheduled') {
            New-ScheduledToggleButton -Content ([string]$entry.Definition.Item.displayName)
        } else {
            New-StandardButton -Content ([string]$entry.Definition.Item.displayName)
        }
        $actionEntry = [pscustomobject]@{
            Entry  = $entry
            Button = $button
        }
        [void]$actionEntries.Add($actionEntry)
        $button.Add_Click({
            Invoke-OutputTaskAction -Entry $entry
        }.GetNewClosure())
    }
    $actions.Children.Clear()
    foreach ($actionEntry in $actionEntries) {
        [void]$actions.Children.Add($actionEntry.Button)
    }
    $statusText = $Tab.Content.Resources['ScriptRunner.Output.StatusText']
    if ($statusText) {
        [void]$actions.Children.Add($statusText)
    }
    $Tab.Content.Resources['ScriptRunner.Output.ActionEntries'] = $actionEntries
    Update-OutputTabActions -Tab $Tab
}

function Update-OutputTabActions {
    param([System.Windows.Controls.TabItem]$Tab)

    if (-not $Tab -or -not $Tab.Content -or $Tab.Content -isnot [System.Windows.Controls.DockPanel]) {
        return
    }
    $actionEntries = $Tab.Content.Resources['ScriptRunner.Output.ActionEntries']
    foreach ($actionEntry in @($actionEntries)) {
        $entry = $actionEntry.Entry
        $jobName = $entry.Definition.JobName
        $isRunning = $SyncHash.JobStates.ContainsKey($jobName)
        $hasOtherManualJob = $entry.TaskKind -eq 'Manual' -and -not $isRunning -and
            @($SyncHash.JobStates.Values | Where-Object { $_.TaskKind -eq 'Manual' }).Count -gt 0

        if ($entry.TaskKind -eq 'Scheduled') {
            $actionEntry.Button.Content = if ($isRunning) {
                [string]$entry.Definition.Item.stopDisplayName
            } else {
                [string]$entry.Definition.Item.displayName
            }
            Set-ScheduledToggleVisualState -Button $actionEntry.Button -IsRunning $isRunning
        } else {
            $actionEntry.Button.Content = if ($isRunning) { '停止' } else { [string]$entry.Definition.Item.displayName }
        }
        $actionEntry.Button.IsEnabled = -not $hasOtherManualJob
        $actionEntry.Button.ToolTip = if ($isRunning) { '停止此任务' } else { "运行: $($entry.Definition.Item.displayName)" }
    }
}

function Refresh-OutputTabActions {
    foreach ($tab in @($SyncHash.OutputTabs.Items)) {
        if (-not $tab) {
            continue
        }
        Ensure-OutputTabStatusLayout -Tab $tab | Out-Null
        $taskKey = $tab.Content.Resources['ScriptRunner.Output.TaskKey']
        $taskKind = $tab.Content.Resources['ScriptRunner.Output.TaskKind']
        $tabKey = $tab.Content.Resources['ScriptRunner.Output.OutputTabKey']
        Configure-OutputTabActions -Tab $tab -TaskKey $taskKey -TaskKind $taskKind -OutputTabKey $tabKey
    }
}

function Add-OutputLine {
    param(
        [System.Windows.Controls.TextBox]$TextBox,
        [string]$Line
    )

    $Line = [regex]::Replace($Line, '\x1B\[[0-9;:]*m', '')
    $TextBox.AppendText($Line + [Environment]::NewLine)

    $addedLines = 1
    $lineBreakIndex = $Line.IndexOf("`n")
    while ($lineBreakIndex -ge 0) {
        $addedLines++
        $lineBreakIndex = $Line.IndexOf("`n", $lineBreakIndex + 1)
    }

    $lineCount = [int]$TextBox.Tag + $addedLines
    $maxLines = 1000
    $maxCharacters = 50000
    while ($lineCount -gt $maxLines -or $TextBox.Text.Length -gt $maxCharacters) {
        $lineEnd = $TextBox.Text.IndexOf("`n")
        if ($lineEnd -lt 0) {
            $TextBox.Clear()
            $lineCount = 0
            break
        }

        $TextBox.Select(0, $lineEnd + 1)
        $TextBox.SelectedText = ''
        $lineCount--
    }
    $TextBox.Tag = $lineCount

    $selectedTab = $SyncHash.OutputTabs.SelectedItem
    if ($selectedTab -and
        [object]::ReferenceEquals((Get-OutputTextBox -Tab $selectedTab), $TextBox)) {
        $TextBox.ScrollToEnd()
    }
}

function Flush-JobOutput {
    param([hashtable]$JobState)

    if (-not $JobState.OutputCapture) {
        return
    }

    $line = $null
    while ($JobState.OutputCapture.Lines.TryDequeue([ref]$line)) {
        Add-OutputLine -TextBox $JobState.OutputTextBox -Line $line
    }
}
