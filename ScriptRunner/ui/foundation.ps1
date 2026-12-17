function Show-Message {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Message,
        [System.Windows.MessageBoxImage]$Icon = [System.Windows.MessageBoxImage]::Information
    )

    if ($SyncHash.Form) {
        [System.Windows.MessageBox]::Show(
            $SyncHash.Form,
            $Message,
            '提示',
            [System.Windows.MessageBoxButton]::OK,
            $Icon
        ) | Out-Null
        return
    }

    [System.Windows.MessageBox]::Show(
        $Message,
        '提示',
        [System.Windows.MessageBoxButton]::OK,
        $Icon
    ) | Out-Null
}

function Resolve-ScriptPath {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return $Path
    }

    if ([System.IO.Path]::IsPathRooted($Path)) {
        return $Path
    }

    return Join-Path $SyncHash.ScriptRoot $Path
}

function Get-OptionalBoolean {
    param(
        [object]$Object,
        [string]$PropertyName,
        [bool]$DefaultValue
    )

    if ($null -eq $Object) {
        return $DefaultValue
    }

    $property = $Object.PSObject.Properties[$PropertyName]
    if ($null -eq $property -or $null -eq $property.Value) {
        return $DefaultValue
    }

    if ($property.Value -isnot [bool]) {
        throw "配置项 '$PropertyName' 必须是 true 或 false。"
    }

    return $property.Value
}

function Get-OptionalOutputEncoding {
    param([object]$Object)

    if ($null -eq $Object) {
        return $null
    }

    $property = $Object.PSObject.Properties['outputEncoding']
    if ($null -eq $property -or $null -eq $property.Value) {
        return $null
    }

    if ($property.Value -is [string]) {
        if ([string]::IsNullOrWhiteSpace($property.Value)) {
            return $null
        }

        return $property.Value.Trim()
    }

    if ($property.Value -is [int] -or $property.Value -is [long]) {
        return [long]$property.Value
    }

    throw "配置项 'outputEncoding' 必须是编码名称或代码页编号。"
}

function ConvertTo-TextEncoding {
    param([object]$EncodingName)

    if ($EncodingName -is [int] -or $EncodingName -is [long]) {
        return [System.Text.Encoding]::GetEncoding([int]$EncodingName)
    }

    if ($null -ne $EncodingName) {
        if ([string]$EncodingName -match '^\d+$') {
            return [System.Text.Encoding]::GetEncoding([int]$EncodingName)
        }

        return [System.Text.Encoding]::GetEncoding([string]$EncodingName)
    }

    return [System.Text.Encoding]::UTF8
}

function Get-UseBuiltInOutput {
    param([psobject]$Item)

    return (Get-OptionalBoolean -Object $Item -PropertyName 'useBuiltInOutput' -DefaultValue $SyncHash.Config.UseBuiltInOutput)
}

function Split-CommandAndArguments {
    param([string]$CommandLine)

    if ([string]::IsNullOrWhiteSpace($CommandLine)) {
        return @{
            CommandPath = $CommandLine
            Arguments   = ''
        }
    }

    $trimmed = $CommandLine.Trim()

    if ($trimmed -match '^"(?<cmd>[^"]+)"\s*(?<args>.*)$') {
        return @{
            CommandPath = $Matches.cmd
            Arguments   = $Matches.args
        }
    }

    if ($trimmed -match "^'(?<cmd>[^']+)'\s*(?<args>.*)$") {
        return @{
            CommandPath = $Matches.cmd
            Arguments   = $Matches.args
        }
    }

    if ($trimmed -match '^(?<cmd>\S+)\s*(?<args>.*)$') {
        return @{
            CommandPath = $Matches.cmd
            Arguments   = $Matches.args
        }
    }

    return @{
        CommandPath = $trimmed
        Arguments   = ''
    }
}

function Get-DisplayDescription {
    param(
        [string]$Title,
        [string]$DisplayName
    )

    if ([string]::IsNullOrWhiteSpace($Title)) {
        return $DisplayName
    }

    return $Title
}

function Get-OneTimeGroups {
    param([object[]]$Items)

    $groups = [System.Collections.ArrayList]::new()
    $lookup = @{}

    foreach ($definition in $Items) {
        $titleKey = [string]$definition.Item.title
        if (-not $lookup.ContainsKey($titleKey)) {
            $group = [pscustomobject]@{
                Name  = $titleKey
                Items = [System.Collections.ArrayList]::new()
            }
            $null = $groups.Add($group)
            $lookup[$titleKey] = $group
        }

        $null = $lookup[$titleKey].Items.Add($definition)
    }

    return $groups
}

function New-TaskDefinitions {
    param(
        [object[]]$Items,
        [ValidateSet('Scheduled', 'Manual')]
        [string]$Kind,
        [hashtable]$SeenExplicitIds,
        [hashtable]$SeenFallbackIds
    )

    $definitions = [System.Collections.ArrayList]::new()
    foreach ($item in $Items) {
        if ($null -eq $item -or $item -isnot [pscustomobject]) {
            throw "$Kind 任务必须是 JSON 对象。"
        }

        $idProperty = $item.PSObject.Properties['id']
        $explicitId = if ($idProperty) { ([string]$idProperty.Value).Trim() } else { '' }
        if (-not [string]::IsNullOrWhiteSpace($explicitId)) {
            $identity = "$Kind`nid:$explicitId"
            if ($SeenExplicitIds.ContainsKey($identity)) {
                throw "$Kind 任务的 id '$explicitId' 重复。"
            }
            $SeenExplicitIds[$identity] = $true
        } else {
            $identityData = [ordered]@{
                Kind           = $Kind
                Title          = [string]$item.title
                DisplayName    = [string]$item.displayName
                StopDisplayName = [string]$item.stopDisplayName
                ScriptPath     = [string]$item.scriptPath
            }
            $identity = ConvertTo-Json -InputObject $identityData -Compress
            $occurrence = 0
            if ($SeenFallbackIds.ContainsKey($identity)) {
                $occurrence = [int]$SeenFallbackIds[$identity]
            }
            $SeenFallbackIds[$identity] = $occurrence + 1
            $identity = "$identity`n$occurrence"
        }

        $sha256 = [System.Security.Cryptography.SHA256]::Create()
        try {
            $digest = [Convert]::ToHexString(
                $sha256.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($identity))
            ).Substring(0, 20)
        } finally {
            $sha256.Dispose()
        }

        $jobPrefix = if ($Kind -eq 'Scheduled') { 'ScheduledTask' } else { 'ManualTask' }
        $null = $definitions.Add([pscustomobject]@{
            Item    = $item
            TaskKey = "$Kind`:$digest"
            JobName = "${jobPrefix}_$digest"
        })
    }

    return ,$definitions
}

function Read-ValidatedConfig {
    param([string]$Path)

    $config = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    if ($null -eq $config -or $config -isnot [pscustomobject]) {
        throw '配置文件根节点必须是 JSON 对象。'
    }

    $globalUseBuiltInOutput = Get-OptionalBoolean -Object $config.ui -PropertyName 'useBuiltInOutput' -DefaultValue $false
    $globalOutputEncoding = Get-OptionalOutputEncoding -Object $config.ui
    if ($null -ne $globalOutputEncoding) {
        $null = ConvertTo-TextEncoding -EncodingName $globalOutputEncoding
    }

    $longRunningItems = @()
    $oneTimeItems = @()
    if ($null -ne $config.longRunning) {
        $longRunningItems = @($config.longRunning)
    }
    if ($null -ne $config.oneTime) {
        $oneTimeItems = @($config.oneTime)
    }
    foreach ($item in $longRunningItems + $oneTimeItems) {
        if ($null -eq $item -or $item -isnot [pscustomobject]) {
            throw '每个任务配置都必须是 JSON 对象。'
        }
        $null = Get-OptionalBoolean -Object $item -PropertyName 'useBuiltInOutput' -DefaultValue $globalUseBuiltInOutput
        $itemOutputEncoding = Get-OptionalOutputEncoding -Object $item
        if ($null -ne $itemOutputEncoding) {
            $null = ConvertTo-TextEncoding -EncodingName $itemOutputEncoding
        }
    }

    $seenExplicitIds = @{}
    $seenFallbackIds = @{}
    return [pscustomobject]@{
        UseBuiltInOutput = $globalUseBuiltInOutput
        OutputEncoding   = $globalOutputEncoding
        longRunning      = New-TaskDefinitions -Items $longRunningItems -Kind Scheduled -SeenExplicitIds $seenExplicitIds -SeenFallbackIds $seenFallbackIds
        oneTime          = New-TaskDefinitions -Items $oneTimeItems -Kind Manual -SeenExplicitIds $seenExplicitIds -SeenFallbackIds $seenFallbackIds
    }
}
