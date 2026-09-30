<#
.SYNOPSIS
    Power Query Clipboard Manager (PowerShell Edition for Windows)
    Zero-dependency standalone script for managing Power Query clipboard objects.

.DESCRIPTION
    Allows Windows users to inspect, save, and restore Power Query 'Microsoft Mashup Format'
    clipboard objects without requiring Python or external software.

.EXAMPLE
    .\pq-clip.ps1 inspect
    .\pq-clip.ps1 save -Output "queries.json"
    .\pq-clip.ps1 copy -Input "queries.json"
    .\pq-clip.ps1 scaffold -Input "sales.pq" -Name "FactSales" -Group "Facts" -Copy
#>

[CmdletBinding()]
param (
    [Parameter(Position = 0, Mandatory = $true)]
    [ValidateSet("inspect", "save", "copy", "scaffold")]
    [string]$Command,

    [Parameter(ValueFromPipeline = $true)]
    [string]$InputPath,

    [string]$Output,
    [string]$Name = "ImportedQuery",
    [string]$Group = "",
    [switch]$Load = $true,
    [switch]$Copy
)

Add-Type -AssemblyName PresentationCore, WindowsBase

$MashupFormatName = "Microsoft Mashup Format"

function Get-MashupXmlFromClipboard {
    try {
        $data = [System.Windows.Clipboard]::GetDataObject()
        if ($null -ne $data -and $data.GetDataPresent($MashupFormatName)) {
            $raw = $data.GetData($MashupFormatName)
            if ($raw -is [System.IO.MemoryStream]) {
                $reader = New-Object System.IO.StreamReader($raw, [System.Text.Encoding]::UTF8)
                return $reader.ReadToEnd()
            } elseif ($raw -is [string]) {
                return $raw
            }
        }
    } catch {
        Write-Warning "Failed reading mashup from clipboard: $_"
    }
    return $null
}

function Set-MashupToClipboard([string]$MashupXml, [string]$PlainText) {
    $dataObj = New-Object System.Windows.DataObject
    $dataObj.SetData($MashupFormatName, $MashupXml)
    $dataObj.SetData([System.Windows.DataFormats]::UnicodeText, $PlainText)
    [System.Windows.Clipboard]::SetDataObject($dataObj, $true)
}

function Parse-MashupXml([string]$XmlText) {
    [xml]$doc = $XmlText
    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace("m", "http://schemas.microsoft.com/DataMashup")

    $client = $doc.SelectSingleNode("//m:Client", $ns).InnerText
    $version = $doc.SelectSingleNode("//m:Version", $ns).InnerText
    $culture = $doc.SelectSingleNode("//m:Culture", $ns).InnerText

    $queries = @()
    $nodes = $doc.SelectNodes("//m:Query", $ns)
    foreach ($q in $nodes) {
        $name = $q.GetAttribute("Name")
        $formula = $q.SelectSingleNode("m:Formula", $ns).InnerText
        $load = $q.SelectSingleNode("m:LoadToReport", $ns).InnerText
        $isParam = $q.SelectSingleNode("m:IsParameterQuery", $ns).InnerText

        # Find parent group if any
        $parentGroup = ""
        $p = $q.ParentNode
        while ($p -ne $null -and $p.LocalName -ne "Mashup") {
            if ($p.LocalName -eq "QueryGroup") {
                $grpName = $p.GetAttribute("Name")
                if ($parentGroup) { $parentGroup = "$grpName/$parentGroup" } else { $parentGroup = $grpName }
            }
            $p = $p.ParentNode
        }

        $queries += [PSCustomObject]@{
            name = $name
            group = $parentGroup
            load_to_report = ($load -eq "true")
            is_parameter_query = ($isParam -eq "true")
            formula = $formula
        }
    }

    return [PSCustomObject]@{
        metadata = [PSCustomObject]@{
            client = $client
            version = $version
            culture = $culture
        }
        queries = $queries
    }
}

function Build-MashupXmlFromQueries($Queries, $Metadata) {
    $client = if ($Metadata.client) { $Metadata.client } else { "PBIDesktop" }
    $version = if ($Metadata.version) { $Metadata.version } else { "2.128.0.0" }
    $culture = if ($Metadata.culture) { $Metadata.culture } else { "en-US" }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<Mashup xmlns="http://schemas.microsoft.com/DataMashup">')
    [void]$sb.AppendLine("  <Client>$client</Client>")
    [void]$sb.AppendLine("  <Version>$version</Version>")
    [void]$sb.AppendLine("  <MinVersion>2.25.0.0</MinVersion>")
    [void]$sb.AppendLine("  <Culture>$culture</Culture>")
    [void]$sb.AppendLine("  <SafeCombine>true</SafeCombine>")
    [void]$sb.AppendLine("  <Items>")

    # Group queries
    $grouped = $Queries | Group-Object -Property group
    foreach ($grp in $grouped) {
        if ($grp.Name) {
            [void]$sb.AppendLine("    <QueryGroup Name=""$($grp.Name)"">")
            [void]$sb.AppendLine("      <Items>")
            foreach ($q in $grp.Group) {
                [void]$sb.AppendLine("        <Query Name=""$($q.name)"">")
                [void]$sb.AppendLine("          <Formula><![CDATA[$($q.formula)]]></Formula>")
                [void]$sb.AppendLine("          <LoadToReport>$($q.load_to_report.ToString().ToLower())</LoadToReport>")
                [void]$sb.AppendLine("          <IsParameterQuery>$($q.is_parameter_query.ToString().ToLower())</IsParameterQuery>")
                [void]$sb.AppendLine("          <IsDirectQuery>false</IsDirectQuery>")
                [void]$sb.AppendLine("        </Query>")
            }
            [void]$sb.AppendLine("      </Items>")
            [void]$sb.AppendLine("    </QueryGroup>")
        } else {
            foreach ($q in $grp.Group) {
                [void]$sb.AppendLine("    <Query Name=""$($q.name)"">")
                [void]$sb.AppendLine("      <Formula><![CDATA[$($q.formula)]]></Formula>")
                [void]$sb.AppendLine("      <LoadToReport>$($q.load_to_report.ToString().ToLower())</LoadToReport>")
                [void]$sb.AppendLine("      <IsParameterQuery>$($q.is_parameter_query.ToString().ToLower())</IsParameterQuery>")
                [void]$sb.AppendLine("      <IsDirectQuery>false</IsDirectQuery>")
                [void]$sb.AppendLine("    </Query>")
            }
        }
    }

    [void]$sb.AppendLine("  </Items>")
    [void]$sb.AppendLine("</Mashup>")
    return $sb.ToString()
}

switch ($Command) {
    "inspect" {
        $xml = Get-MashupXmlFromClipboard
        if (-not $xml) {
            Write-Host "No 'Microsoft Mashup Format' detected on clipboard." -ForegroundColor Yellow
            $txt = [System.Windows.Clipboard]::GetText()
            if ($txt -and ($txt.Contains("let") -or $txt.Contains("shared"))) {
                Write-Host "Found plain text resembling Power Query M code." -ForegroundColor Cyan
            }
            return
        }

        $parsed = Parse-MashupXml $xml
        Write-Host "Paste-Ready 'Microsoft Mashup Format' Detected!" -ForegroundColor Green
        Write-Host "Client:  $($parsed.metadata.client)"
        Write-Host "Culture: $($parsed.metadata.culture)"
        Write-Host "Queries ($($parsed.queries.Count) total):"
        foreach ($q in $parsed.queries) {
            $grpStr = if ($q.group) { " [Group: $($q.group)]" } else { "" }
            $paramStr = if ($q.is_parameter_query) { " [Param]" } else { "" }
            Write-Host "  * $($q.name)$grpStr$paramStr" -ForegroundColor Cyan
        }
    }

    "save" {
        $xml = Get-MashupXmlFromClipboard
        if (-not $xml) {
            Write-Error "No Mashup data found on clipboard to save."
            return
        }
        $parsed = Parse-MashupXml $xml
        if (-not $Output) { $Output = "queries.json" }

        if ($Output.EndsWith(".xml")) {
            $xml | Out-File -FilePath $Output -Encoding utf8
        } else {
            $parsed | ConvertTo-Json -Depth 10 | Out-File -FilePath $Output -Encoding utf8
        }
        Write-Host "Saved $($parsed.queries.Count) queries to $Output" -ForegroundColor Green
    }

    "copy" {
        if (-not (Test-Path $InputPath)) {
            Write-Error "Input file not found: $InputPath"
            return
        }

        $content = Get-Content -Path $InputPath -Raw -Encoding utf8
        if ($InputPath.EndsWith(".xml") -or $content.TrimStart().StartsWith("<Mashup")) {
            $xml = $content
            $plain = ""
        } else {
            $obj = $content | ConvertFrom-Json
            $queries = $obj.queries
            $metadata = $obj.metadata
            $xml = Build-MashupXmlFromQueries $queries $metadata
            $plain = ($queries | ForEach-Object { "// Query: $($_.name)`n$($_.formula)" }) -join "`n`n"
        }

        Set-MashupToClipboard -MashupXml $xml -PlainText $plain
        Write-Host "Successfully injected queries into clipboard as a paste-ready object!" -ForegroundColor Green
        Write-Host "Switch to Power BI / Excel and press Ctrl+V." -ForegroundColor Cyan
    }

    "scaffold" {
        $mCode = ""
        if (Test-Path $InputPath) {
            $mCode = Get-Content -Path $InputPath -Raw -Encoding utf8
            if ($Name -eq "ImportedQuery") {
                $Name = [System.IO.Path]::GetFileNameWithoutExtension($InputPath)
            }
        } else {
            $mCode = $InputPath
        }

        $isParam = $mCode.Replace(" ", "").Contains("IsParameterQuery=true")
        $loadToRep = if ($isParam) { $false } else { $true }

        $query = [PSCustomObject]@{
            name = $Name
            group = $Group
            load_to_report = $loadToRep
            is_parameter_query = $isParam
            formula = $mCode
        }

        $pkg = [PSCustomObject]@{
            metadata = [PSCustomObject]@{
                client = "PBIDesktop"
                version = "2.128.0.0"
                culture = "en-US"
            }
            queries = @($query)
        }

        if ($Output) {
            $pkg | ConvertTo-Json -Depth 10 | Out-File -FilePath $Output -Encoding utf8
            Write-Host "Saved skeleton to $Output" -ForegroundColor Green
        }

        if ($Copy) {
            $xml = Build-MashupXmlFromQueries @($query) $pkg.metadata
            Set-MashupToClipboard -MashupXml $xml -PlainText $mCode
            Write-Host "Injected paste-ready query '$Name' to clipboard!" -ForegroundColor Green
        }

        if (-not $Output -and -not $Copy) {
            $pkg | ConvertTo-Json -Depth 10
        }
    }
}
