function Set-ManualButtonsState {
    param([bool]$IsEnabled)

    foreach ($entry in $SyncHash.ManualUi) {
        $entry.Button.IsEnabled = $IsEnabled
    }
    foreach ($tab in @($SyncHash.OutputTabs.Items)) {
        Update-OutputTabActions -Tab $tab
    }
}

function Set-ScheduledState {
    param(
        [string]$JobName,
        [bool]$IsRunning
    )

    foreach ($entry in $SyncHash.ScheduledUi) {
        if ($entry.JobName -eq $JobName) {
            if ($IsRunning) {
                $entry.ToggleButton.Content = [string]$entry.Item.stopDisplayName
            } else {
                $entry.ToggleButton.Content = [string]$entry.Item.displayName
            }
            Set-ScheduledToggleVisualState -Button $entry.ToggleButton -IsRunning $IsRunning
            $entry.StatusText.Text = if ($IsRunning) { '状态: 运行中' } else { '状态: 已停止' }
            break
        }
    }
    foreach ($entry in $SyncHash.RetiredUi) {
        if ($entry.JobName -eq $JobName) {
            $record = $SyncHash.JobRecords[$JobName]
            $entry.StatusText.Text = if ($IsRunning) { '状态: 运行中' } elseif ($record) { $record.State } else { '状态: 已停止' }
            $entry.StopButton.IsEnabled = $IsRunning
            break
        }
    }
    foreach ($tab in @($SyncHash.OutputTabs.Items)) {
        Update-OutputTabActions -Tab $tab
    }
}

function Invoke-ScheduledOnStart {
    param([string]$JobName)

    Set-ScheduledState -JobName $JobName -IsRunning $true
}

function Invoke-ScheduledOnExit {
    param([string]$JobName)

    Set-ScheduledState -JobName $JobName -IsRunning $false
}

function Set-JobRecordState {
    param(
        [string]$JobName,
        [string]$State
    )

    if ($SyncHash.JobRecords.ContainsKey($JobName)) {
        $SyncHash.JobRecords[$JobName].State = $State
    }
    foreach ($entry in $SyncHash.RetiredUi) {
        if ($entry.JobName -eq $JobName) {
            $entry.StatusText.Text = $State
            $entry.StopButton.IsEnabled = $SyncHash.JobStates.ContainsKey($JobName)
            break
        }
    }
    if ($SyncHash.OperationsPanel) {
        Update-RetiredJobsUi
    }
}

function Start-ScriptJob {
    param(
        [string]$JobName,
        [string]$ScriptPath,
        [string]$JobDescription,
        [psobject]$Item,
        [string]$TaskKey,
        [ValidateSet('Scheduled', 'Manual')]
        [string]$TaskKind,
        [string]$OutputTabKey,
        [string]$OutputTabLabel,
        [scriptblock]$OnStart,
        [scriptblock]$OnExit
    )

    if ($SyncHash.JobStates.ContainsKey($JobName)) {
        Show-Message "$JobDescription 已在运行。"
        return $false
    }

    $commandSpec = Split-CommandAndArguments -CommandLine $ScriptPath
    $rawCommandPath = $commandSpec.CommandPath
    $rawArguments = $commandSpec.Arguments
    $resolvedScriptPath = Resolve-ScriptPath -Path $rawCommandPath

    if (-not (Test-Path $resolvedScriptPath)) {
        Show-Message "错误: 未找到脚本 '$resolvedScriptPath'" ([System.Windows.MessageBoxImage]::Error)
        return $false
    }

    $useBuiltInOutput = Get-UseBuiltInOutput -Item $Item
    $outputTab = $null
    $outputTextBox = $null
    $outputTabCreated = $false
    if ($useBuiltInOutput) {
        if ([string]::IsNullOrWhiteSpace($OutputTabKey)) {
            $OutputTabKey = $JobName
        }
        if ([string]::IsNullOrWhiteSpace($OutputTabLabel)) {
            $OutputTabLabel = $JobDescription
        }

        $output = New-JobOutputTab -TabKey $OutputTabKey -TabLabel $OutputTabLabel -TaskKey $TaskKey -TaskKind $TaskKind
        $outputTab = $output.Tab
        $outputTextBox = $output.TextBox
        $outputTabCreated = $output.Created
    }

    $process = $null
    $outputCapture = $null
    $processStarted = $false
    try {
        $extension = [System.IO.Path]::GetExtension($resolvedScriptPath)
        if ($useBuiltInOutput) {
            $processPath = $resolvedScriptPath
            $processArguments = $rawArguments
            $processWorkingDirectory = $null

            if ($extension -ieq '.lnk') {
                $shell = $null
                $shortcut = $null
                try {
                    $shell = New-Object -ComObject WScript.Shell
                    $shortcut = $shell.CreateShortcut($resolvedScriptPath)
                    $processPath = [string]$shortcut.TargetPath
                    $shortcutArguments = [string]$shortcut.Arguments
                    $processWorkingDirectory = [string]$shortcut.WorkingDirectory
                } finally {
                    if ($shortcut -and [System.Runtime.InteropServices.Marshal]::IsComObject($shortcut)) {
                        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($shortcut)
                    }
                    if ($shell -and [System.Runtime.InteropServices.Marshal]::IsComObject($shell)) {
                        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($shell)
                    }
                }

                if ([string]::IsNullOrWhiteSpace($processPath)) {
                    throw "快捷方式没有有效的目标程序: $resolvedScriptPath"
                }
                if (-not [string]::IsNullOrWhiteSpace($shortcutArguments)) {
                    $processArguments = $shortcutArguments
                    if (-not [string]::IsNullOrWhiteSpace($rawArguments)) {
                        $processArguments += " $rawArguments"
                    }
                }
            }

            $extension = [System.IO.Path]::GetExtension($processPath)
            Initialize-UiHelperTypes
            $startInfo = [System.Diagnostics.ProcessStartInfo]::new()
            $startInfo.UseShellExecute = $false
            $startInfo.CreateNoWindow = $true
            $startInfo.RedirectStandardOutput = $true
            $startInfo.RedirectStandardError = $true
            if (-not [string]::IsNullOrWhiteSpace($processWorkingDirectory)) {
                $startInfo.WorkingDirectory = $processWorkingDirectory
            }

            if ($extension -ieq '.ps1') {
                $startInfo.FileName = 'pwsh.exe'
                $startInfo.Arguments = "-File `"$processPath`""
                if (-not [string]::IsNullOrWhiteSpace($processArguments)) {
                    $startInfo.Arguments += " $processArguments"
                }
            } elseif ($extension -iin '.bat', '.cmd') {
                $startInfo.FileName = if ([string]::IsNullOrWhiteSpace($env:ComSpec)) { 'cmd.exe' } else { $env:ComSpec }
                $commandLine = '""{0}"' -f $processPath
                if (-not [string]::IsNullOrWhiteSpace($processArguments)) {
                    $commandLine += " $processArguments"
                }
                $commandLine += '"'
                $startInfo.Arguments = "/d /s /c $commandLine"
            } else {
                $startInfo.FileName = $processPath
                $startInfo.Arguments = $processArguments
            }

            $outputEncodingName = Get-OptionalOutputEncoding -Object $Item
            if ($null -eq $outputEncodingName) {
                $outputEncodingName = $SyncHash.Config.OutputEncoding
            }
            $outputEncoding = ConvertTo-TextEncoding -EncodingName $outputEncodingName
            $startInfo.StandardOutputEncoding = $outputEncoding
            $startInfo.StandardErrorEncoding = $outputEncoding
            $process = [System.Diagnostics.Process]::new()
            $process.StartInfo = $startInfo
            $outputCapture = [ScriptRunner.OutputCapture]::new()
            $outputHandler = [System.Diagnostics.DataReceivedEventHandler]$outputCapture.OnDataReceived
            $process.add_OutputDataReceived($outputHandler)
            $process.add_ErrorDataReceived($outputHandler)

            if (-not $process.Start()) {
                throw "无法启动进程 '$processPath'。"
            }
            $processStarted = $true

            $process.BeginOutputReadLine()
            $process.BeginErrorReadLine()
        } elseif ($extension -ieq '.ps1') {
            $pwshArguments = "-File `"$resolvedScriptPath`""
            if (-not [string]::IsNullOrWhiteSpace($rawArguments)) {
                $pwshArguments = "$pwshArguments $rawArguments"
            }
            $process = Start-Process -FilePath 'pwsh.exe' -ArgumentList $pwshArguments -PassThru
        } else {
            if ([string]::IsNullOrWhiteSpace($rawArguments)) {
                $process = Start-Process -FilePath $resolvedScriptPath -PassThru
            } else {
                $process = Start-Process -FilePath $resolvedScriptPath -ArgumentList $rawArguments -PassThru
            }
        }
    } catch {
        $startupError = $_.Exception.Message
        if ($process -and $useBuiltInOutput) {
            try {
                if ($processStarted -and -not $process.HasExited) {
                    $process.Kill($true)
                    $process.WaitForExit()
                }
            } catch {
                $startupError += "`n清理启动失败的进程时出错: $($_.Exception.Message)"
            } finally {
                $process.Dispose()
            }
        }
        if ($outputTabCreated) {
            [void]$SyncHash.OutputTabs.Items.Remove($outputTab)
            if ($SyncHash.OutputTabs.Items.Count -eq 0) {
                Set-OutputTabsVisible -IsVisible $false
            }
        } elseif ($outputTab) {
            Set-OutputTabState -Tab $outputTab -TabLabel $OutputTabLabel -Status '启动失败' -CanClose $true
            Add-OutputLine -TextBox $outputTextBox -Line "启动失败: $startupError"
        }
        Show-Message "启动 $JobDescription 失败: $startupError" ([System.Windows.MessageBoxImage]::Error)
        return $false
    }

    $SyncHash.JobStates[$JobName] = @{
        Process       = $process
        Description   = $JobDescription
        ProcessId     = $process.Id
        TaskKey        = $TaskKey
        TaskKind       = $TaskKind
        Timer          = $null
        OnExit        = $OnExit
        OutputTab     = $outputTab
        OutputTabKey  = $OutputTabKey
        OutputTabLabel = $OutputTabLabel
        OutputTextBox = $outputTextBox
        OutputCapture = $outputCapture
    }
    $SyncHash.JobRecords[$JobName] = @{
        JobName      = $JobName
        TaskKey      = $TaskKey
        TaskKind     = $TaskKind
        Description  = $JobDescription
        Item         = $Item
        ProcessId    = $process.Id
        StartedAt    = Get-Date
        State        = '状态: 运行中'
        OutputTabKey = $OutputTabKey
        OutputTabLabel = $OutputTabLabel
    }

    if ($OnStart) {
        & $OnStart $JobName
    }

    $timer = [System.Windows.Threading.DispatcherTimer]::new()
    if ($useBuiltInOutput) {
        $timer.Interval = [TimeSpan]::FromMilliseconds(100)
    } else {
        $timer.Interval = [TimeSpan]::FromSeconds(1)
    }
    $timer | Add-Member -NotePropertyName JobName -NotePropertyValue $JobName
    $timer.add_Tick({
        param($sender, $args)

        $jobName = $sender.JobName
        if (-not $jobName) {
            $sender.Stop()
            return
        }

        $jobState = $SyncHash.JobStates[$jobName]
        if (-not $jobState) {
            $sender.Stop()
            return
        }

        Flush-JobOutput -JobState $jobState
        $jobState.Process.Refresh()
        if ($jobState.Process.HasExited) {
            $jobState.Process.WaitForExit()
            Flush-JobOutput -JobState $jobState
            $exitCode = $jobState.Process.ExitCode
            $sender.Stop()
            $SyncHash.JobStates.Remove($jobName)
            Set-JobRecordState -JobName $jobName -State "状态: 已结束 ($exitCode)"
            if ($jobState.OutputTab) {
                Set-OutputTabState -Tab $jobState.OutputTab -TabLabel $jobState.OutputTabLabel -Status "已结束 ($exitCode)" -CanClose $true
            }
            $jobState.Process.Dispose()
            if ($jobState.OnExit) {
                & $jobState.OnExit $jobName
            }
        }
    })
    $timer.Start()
    $SyncHash.JobStates[$JobName].Timer = $timer

    return $true
}

function Stop-ScriptJob {
    param([string]$JobName)

    if (-not $SyncHash.JobStates.ContainsKey($JobName)) {
        Show-Message "任务 '$JobName' 未在运行。"
        return $false
    }

    $job = $SyncHash.JobStates[$JobName]
    $onExit = $job.OnExit

    try {
        if ($job.Process) {
            if (-not $job.Process.HasExited) {
                $job.Process.Kill($true)
            }
            $job.Process.WaitForExit()
        } elseif ($job.ProcessId) {
            Stop-Process -Id $job.ProcessId -Force -ErrorAction Stop
            Wait-Process -Id $job.ProcessId -ErrorAction SilentlyContinue
        }
    } catch {
        Show-Message "终止 $($job.Description) 时出错: $_" ([System.Windows.MessageBoxImage]::Error)
        return $false
    }

    $SyncHash.JobStates.Remove($JobName)
    Set-JobRecordState -JobName $JobName -State '状态: 已停止'

    Flush-JobOutput -JobState $job
    if ($job.OutputTab) {
        Set-OutputTabState -Tab $job.OutputTab -TabLabel $job.OutputTabLabel -Status '已停止' -CanClose $true
    }

    if ($job.Timer) {
        $job.Timer.Stop()
    }

    if ($job.Process) {
        $job.Process.Dispose()
    }

    if ($onExit) {
        & $onExit $JobName
    }

    return $true
}

function Stop-AllTrackedJobs {
    $jobNames = @($SyncHash.JobStates.Keys)
    foreach ($jobName in $jobNames) {
        if ($SyncHash.JobStates.ContainsKey($jobName)) {
            Stop-ScriptJob -JobName $jobName | Out-Null
        }
    }
}

function Register-ManualRun {
    param([psobject]$Entry)

    $button = $Entry.Button
    $jobName = $Entry.JobName
    $scriptPath = [string]$Entry.Item.scriptPath
    $description = $Entry.Description
    $outputTabKey = $Entry.OutputTabKey
    $outputTabLabel = $Entry.OutputTabLabel

    $handler = {
        $onStart = { Set-ManualButtonsState -IsEnabled $false }
        $onExit = { Set-ManualButtonsState -IsEnabled $true }

        if (-not (Start-ScriptJob -JobName $jobName -ScriptPath $scriptPath -JobDescription $description -Item $Entry.Item -TaskKey $Entry.TaskKey -TaskKind Manual -OutputTabKey $outputTabKey -OutputTabLabel $outputTabLabel -OnStart $onStart -OnExit $onExit)) {
            Set-ManualButtonsState -IsEnabled $true
        }
    }.GetNewClosure()

    $button.Add_Click($handler)
}

function Get-ConfiguredTaskKeys {
    $keys = @{}
    foreach ($definition in @($SyncHash.Config.longRunning) + @($SyncHash.Config.oneTime)) {
        $keys[$definition.TaskKey] = $true
    }
    return $keys
}

function Update-RetiredJobsUi {
    if ($SyncHash.RetiredGroupBox) {
        [void]$SyncHash.OperationsPanel.Children.Remove($SyncHash.RetiredGroupBox)
        $SyncHash.RetiredGroupBox = $null
    }
    $SyncHash.RetiredUi.Clear()
    $configuredKeys = Get-ConfiguredTaskKeys
    $retiredRecords = @(
        $SyncHash.JobRecords.Values |
            Where-Object { -not $configuredKeys.ContainsKey($_.TaskKey) -and $SyncHash.JobStates.ContainsKey($_.JobName) } |
            Sort-Object StartedAt
    )
    if ($retiredRecords.Count -eq 0) {
        return
    }

    $groupBox = New-GroupBox -Header '配置中已移除的任务'
    $panel = [System.Windows.Controls.StackPanel]::new()
    foreach ($record in $retiredRecords) {
        $row = New-GroupPanel
        $description = [System.Windows.Controls.TextBlock]::new()
        $description.Text = "$($record.Description) (PID: $($record.ProcessId))"
        $description.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
        $statusText = [System.Windows.Controls.TextBlock]::new()
        $statusText.Text = $record.State
        $statusText.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
        $statusText.Margin = [System.Windows.Thickness]::new(10, 0, 0, 0)
        $stopButton = New-StandardButton -Content '停止'
        $stopButton.IsEnabled = $SyncHash.JobStates.ContainsKey($record.JobName)
        [void]$row.Children.Add($description)
        [void]$row.Children.Add($statusText)
        [void]$row.Children.Add($stopButton)
        [void]$panel.Children.Add($row)

        $entry = [pscustomobject]@{
            JobName    = $record.JobName
            StatusText = $statusText
            StopButton = $stopButton
        }
        $null = $SyncHash.RetiredUi.Add($entry)
        $jobName = $record.JobName
        $stopButton.Add_Click({
            Stop-ScriptJob -JobName $jobName | Out-Null
        }.GetNewClosure())
    }
    $groupBox.Content = $panel
    [void]$SyncHash.OperationsPanel.Children.Add($groupBox)
    $SyncHash.RetiredGroupBox = $groupBox
}

function Register-ScheduledTaskHandlers {
    foreach ($entry in $SyncHash.ScheduledUi) {
        $scheduledEntry = $entry
        $jobName = $scheduledEntry.JobName
        $scheduledItem = $scheduledEntry.Item

        $toggleHandler = {
            if ($SyncHash.JobStates.ContainsKey($jobName)) {
                Stop-ScriptJob -JobName $jobName | Out-Null
            } else {
                $description = Get-DisplayDescription -Title ([string]$scheduledItem.title) -DisplayName ([string]$scheduledItem.displayName)
                Start-ScriptJob -JobName $jobName -ScriptPath ([string]$scheduledItem.scriptPath) -JobDescription $description -Item $scheduledItem -TaskKey $scheduledEntry.TaskKey -TaskKind Scheduled -OnStart $SyncHash.ScheduledOnStartCallback -OnExit $SyncHash.ScheduledOnExitCallback | Out-Null
            }
        }.GetNewClosure()

        $scheduledEntry.ToggleButton.Add_Click($toggleHandler)
    }
}

function Update-OperationsUi {
    $SyncHash.ScheduledUi.Clear()
    $SyncHash.ManualUi.Clear()
    $SyncHash.OperationsPanel.Children.Clear()

    foreach ($definition in $SyncHash.Config.longRunning) {
        $groupBox = New-LongRunningGroup -Definition $definition
        [void]$SyncHash.OperationsPanel.Children.Add($groupBox)
        $running = $SyncHash.JobStates.ContainsKey($definition.JobName)
        Set-ScheduledState -JobName $definition.JobName -IsRunning $running
    }

    $oneTimeGroups = Get-OneTimeGroups -Items $SyncHash.Config.oneTime
    $SyncHash.OneTimeGroups = $oneTimeGroups
    $buttonIndex = 0
    foreach ($group in $oneTimeGroups) {
        $groupBox = New-OneTimeGroup -Group $group -ButtonIndex ([ref]$buttonIndex)
        [void]$SyncHash.OperationsPanel.Children.Add($groupBox)
    }

    Register-ScheduledTaskHandlers
    foreach ($entry in $SyncHash.ManualUi) {
        Register-ManualRun -Entry $entry
    }
    $hasRunningManualJob = @($SyncHash.JobStates.Values | Where-Object TaskKind -eq 'Manual').Count -gt 0
    Set-ManualButtonsState -IsEnabled (-not $hasRunningManualJob)
    Update-RetiredJobsUi
    Refresh-OutputTabActions
}
