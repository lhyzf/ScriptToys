function New-StandardButton {
    param([string]$Content)

    $button = [System.Windows.Controls.Button]::new()
    $button.Content = $Content
    $button.Height = 25
    $button.Margin = [System.Windows.Thickness]::new(5)
    $button.Padding = [System.Windows.Thickness]::new(5, 2, 5, 2)
    return $button
}

function New-GroupPanel {
    $panel = [System.Windows.Controls.StackPanel]::new()
    $panel.Orientation = [System.Windows.Controls.Orientation]::Horizontal
    $panel.Margin = [System.Windows.Thickness]::new(5)
    return $panel
}

function New-GroupBox {
    param(
        [string]$Header,
        [bool]$HasBottomMargin = $true
    )

    $groupBox = [System.Windows.Controls.GroupBox]::new()
    $groupBox.Header = $Header

    if ($HasBottomMargin) {
        $groupBox.Margin = [System.Windows.Thickness]::new(0, 0, 0, 10)
    }

    return $groupBox
}

function New-LongRunningGroup {
    param(
        [psobject]$Definition
    )

    $item = $Definition.Item
    $groupBox = New-GroupBox -Header ([string]$Item.title)
    $panel = New-GroupPanel

    $toggleButton = New-ScheduledToggleButton -Content ([string]$Item.displayName)

    $statusText = [System.Windows.Controls.TextBlock]::new()
    $statusText.Text = '状态: 已停止'
    $statusText.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $statusText.Margin = [System.Windows.Thickness]::new(10, 0, 0, 0)

    [void]$panel.Children.Add($toggleButton)
    [void]$panel.Children.Add($statusText)

    $groupBox.Content = $panel

    $null = $SyncHash.ScheduledUi.Add([pscustomobject]@{
        TaskKey     = $Definition.TaskKey
        Item        = $item
        JobName     = $Definition.JobName
        ToggleButton = $toggleButton
        StatusText  = $statusText
    })

    return $groupBox
}

function New-OneTimeGroup {
    param(
        [psobject]$Group,
        [ref]$ButtonIndex
    )

    $groupBox = New-GroupBox -Header ([string]$Group.Name) -HasBottomMargin $false
    $panel = New-GroupPanel

    foreach ($item in $Group.Items) {
        $currentIndex = $ButtonIndex.Value
        $button = New-StandardButton -Content ([string]$item.Item.displayName)
        [void]$panel.Children.Add($button)

        $definition = $item
        $null = $SyncHash.ManualUi.Add([pscustomobject]@{
            Index       = $currentIndex
            TaskKey     = $definition.TaskKey
            Item        = $definition.Item
            JobName     = $definition.JobName
            Description = [string]$definition.Item.displayName
            OutputTabKey = "ManualGroup:$($Group.Name)"
            OutputTabLabel = [string]$Group.Name
            Button      = $button
        })

        $ButtonIndex.Value = $currentIndex + 1
    }

    $groupBox.Content = $panel
    return $groupBox
}
