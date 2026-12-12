# ============================================================================
# BanyanSourceHelpers.ps1 - source/artifact parsing shared by the release gate.
#
# The Word front end has four contracts the gate checks in more than one place:
#   - Ribbon.xml declares the custom UI the source ships;
#   - Banyan.dotm carries the customUI14.xml Word actually loads;
#   - modRibbonCallbacks.OnAction dispatches each ribbon control id;
#   - every dispatched handler is a Public procedure in a src module.
# Keeping the parsers here means the artifact-consistency check and the feature
# matrix agree on what "the same ribbon" and "a real handler" mean.
# ============================================================================

# Parse a customUI XML document (Ribbon.xml or the dotm's customUI14.xml) into
# a plain object: onLoad plus ordered tabs/groups/buttons with their callback
# attributes. XML namespace prefixes are handled by matching local names.
function Get-BanyanRibbonDefinition {
    param([Parameter(Mandatory = $true)][string]$XmlText)

    $document = New-Object System.Xml.XmlDocument
    $document.PreserveWhitespace = $false
    $document.LoadXml($XmlText)

    function Get-LocalName($Node) { return [string]$Node.LocalName }
    function Get-Attr($Node, [string]$Name) {
        if ($Node.HasAttribute($Name)) { return [string]$Node.GetAttribute($Name) }
        return ''
    }

    $root = $document.DocumentElement
    $definition = [ordered]@{
        onLoad = Get-Attr $root 'onLoad'
        tabs   = (New-Object System.Collections.ArrayList)
    }

    $tabNodes = @($document.GetElementsByTagName('tab'))
    foreach ($tabNode in $tabNodes) {
        $tab = [ordered]@{
            id     = Get-Attr $tabNode 'id'
            label  = Get-Attr $tabNode 'label'
            groups = (New-Object System.Collections.ArrayList)
        }
        $groupNodes = @($tabNode.ChildNodes | Where-Object { (Get-LocalName $_) -eq 'group' })
        foreach ($groupNode in $groupNodes) {
            $group = [ordered]@{
                id      = Get-Attr $groupNode 'id'
                label   = Get-Attr $groupNode 'label'
                buttons = (New-Object System.Collections.ArrayList)
            }
            $controlNodes = @($groupNode.ChildNodes | Where-Object {
                    (Get-LocalName $_) -in @('button', 'toggleButton', 'dropDown', 'menu', 'splitButton')
                })
            foreach ($controlNode in $controlNodes) {
                [void]$group.buttons.Add([pscustomobject]@{
                        kind      = Get-LocalName $controlNode
                        id        = Get-Attr $controlNode 'id'
                        onAction  = Get-Attr $controlNode 'onAction'
                        getLabel  = Get-Attr $controlNode 'getLabel'
                        getVisible = Get-Attr $controlNode 'getVisible'
                        image     = Get-Attr $controlNode 'image'
                        size      = Get-Attr $controlNode 'size'
                        label     = Get-Attr $controlNode 'label'
                    })
            }
            [void]$tab.groups.Add([pscustomobject]$group)
        }
        [void]$definition.tabs.Add([pscustomobject]$tab)
    }

    # Materialize ArrayLists as arrays for callers.
    $definition.tabs = @($definition.tabs | ForEach-Object {
            $_.groups = @($_.groups | ForEach-Object {
                    $_.buttons = @($_.buttons)
                    $_
                })
            $_
        })
    return [pscustomobject]$definition
}

function Get-BanyanRibbonControlIds {
    param([Parameter(Mandatory = $true)][string]$XmlText)
    $definition = Get-BanyanRibbonDefinition -XmlText $XmlText
    $ids = New-Object System.Collections.ArrayList
    foreach ($tab in $definition.tabs) {
        foreach ($group in $tab.groups) {
            foreach ($button in $group.buttons) { [void]$ids.Add($button.id) }
        }
    }
    return @($ids)
}

# Parse modRibbonCallbacks.OnAction into a map controlId -> dispatched token.
# "Exit Sub" and other statements are kept verbatim; the caller decides which
# are documented legacy no-ops.
function Get-BanyanOnActionMap {
    param([Parameter(Mandatory = $true)][string]$ModRibbonCallbacksPath)

    $lines = @(Get-Content -LiteralPath $ModRibbonCallbacksPath -Encoding UTF8)
    $map = @{}
    $inOnAction = $false
    foreach ($line in $lines) {
        if ($line -match '^\s*Public\s+Sub\s+OnAction\s*\(') { $inOnAction = $true; continue }
        if (-not $inOnAction) { continue }
        if ($line -match '^\s*End\s+Sub\s*$') { break }
        if ($line -match '^\s*Case\s+"([^"]+)"\s*:\s*(.+?)\s*$') {
            $map[$Matches[1]] = $Matches[2]
        }
        elseif ($line -match '^\s*Case\s+"([^"]+)"\s*$') {
            $map[$Matches[1]] = ''
        }
    }
    return $map
}

# Public procedure names across src .bas/.cls modules, mapped to their file.
function Get-BanyanPublicProcedures {
    param([Parameter(Mandatory = $true)][string]$SourceRoot)

    $procedures = @{}
    $files = @(Get-ChildItem -LiteralPath $SourceRoot -File |
            Where-Object { $_.Extension -in @('.bas', '.cls') })
    foreach ($file in $files) {
        $text = Get-Content -LiteralPath $file.FullName -Raw -Encoding UTF8
        foreach ($match in [regex]::Matches($text, '(?m)^\s*Public\s+(?:Sub|Function)\s+([A-Za-z_][A-Za-z0-9_]*)')) {
            $name = $match.Groups[1].Value
            if (-not $procedures.ContainsKey($name)) {
                $procedures[$name] = 'src\' + $file.Name
            }
        }
    }
    return $procedures
}

# Normalize VBA module text for artifact/source comparison.
#
# The VBE re-formats modules when it exports them: it strips the extra spaces
# used to align continuation arguments, always writes a trailing newline, and
# puts its own Attribute header first. Those differences are not content
# changes, so compare "semantic lines": drop Attribute lines and blank lines,
# collapse whitespace runs outside double-quoted literals, trim line ends.
function ConvertTo-BanyanComparableModuleText {
    param([string]$Text)

    $normalized = $Text -replace "`r`n", "`n" -replace "`r", "`n"
    $result = New-Object System.Collections.Generic.List[string]
    foreach ($line in ($normalized -split "`n")) {
        $trimmed = $line.Trim()
        if ($trimmed.Length -eq 0) { continue }
        if ($trimmed -match '^Attribute\s') { continue }

        $builder = New-Object System.Text.StringBuilder
        $inQuote = $false
        $previousWasSpace = $false
        foreach ($character in $trimmed.ToCharArray()) {
            if ($character -eq '"') {
                $inQuote = -not $inQuote
                [void]$builder.Append($character)
                $previousWasSpace = $false
                continue
            }
            if (-not $inQuote -and ($character -eq ' ' -or $character -eq "`t")) {
                if (-not $previousWasSpace) { [void]$builder.Append(' ') }
                $previousWasSpace = $true
                continue
            }
            [void]$builder.Append($character)
            $previousWasSpace = $false
        }
        $result.Add($builder.ToString())
    }
    return (@($result) -join "`n")
}
