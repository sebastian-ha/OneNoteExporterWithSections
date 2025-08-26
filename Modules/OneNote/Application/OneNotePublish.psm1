<#
    .SYNOPSIS
        Operations concerning OneNote.Application.Publish which is also worded as "export"
#>

function Invoke-OneNotePublish {
    <#
        .SYNOPSIS
            Publishes a OneNote Object
    #>
    param (
        [Parameter(Mandatory=$true)]
        [object]$OneNoteApplication,
        [string] $Id,
        [string] $Path,
        [string] $PublishFormat = 'pfWord',
        [bool] $Overwrite = $true
    )

    if ($PublishFormat -eq 'docx')
    {
        $PublishFormat = 'pfWord'
    }
    elseif ($PublishFormat -eq 'doc')
    {
        $PublishFormat = 'pfWord'
    }
    elseif ($PublishFormat -eq 'one') {
        $PublishFormat = 'pfOneNote'
    }
    elseif ($PublishFormat -eq 'onenote') {
        $PublishFormat = 'pfOneNote'
    }
    elseif ($PublishFormat -eq 'onepkg') {
        $PublishFormat = 'pfOneNotePackage'
    }
    elseif ($PublishFormat -eq 'mht') {
        $PublishFormat = 'pfMHTML'
    }
    elseif ($PublishFormat -eq 'mhtml') {
        $PublishFormat = 'pfMHTML'
    }
    elseif ($PublishFormat -eq 'pdf') {
        $PublishFormat = 'pfPDF'
    }
    elseif ($PublishFormat -eq 'xps') {
        $PublishFormat = 'pfXPS'
    }
    elseif ($PublishFormat -eq 'emf') {
        $PublishFormat = 'pfEMF'
    }
    elseif ($PublishFormat -eq 'htm') {
        $PublishFormat = 'pfHTML'
    }
    else {
        return
    }

    try {
        [bool] $fileExists = [System.IO.File]::Exists($Path)
        if ($fileExists -eq $true -and $Overwrite -eq $true) {
            Remove-Item -path $Path -Force -ErrorAction SilentlyContinue
            $fileExists = $false
        }
        if ($fileExists -eq $false) {
            Write-Host "Publishing Page: " $Path -ForegroundColor Green
            $dirPath = [IO.Path]::GetDirectoryName($Path)
            New-Item -Path $dirPath -ItemType "directory" -Force | Out-Null
            $OneNoteApplication.Publish($Id, $Path, $PublishFormat, "")
        }
        else {
            Write-Host "Skipping Page: " $Path -ForegroundColor Yellow
        }
    }
    catch {
        write-host $Id $Path $PublishFormat
        Throw
    }
}

function Get-OneNotePublishFormats {
    $publishformats = @('doc', 'docx', 'pdf', 'xml', 'one', 'onepkg', 'htm', 'mht', 'emf')
    return $publishformats
}


function Get-OneNotePageHasChildren {
    <#
        Returns true if the page has children
    #>
    param(
        [System.Array]$PageCollection,
        [string]$ID
    )
    try {
        $count = $PageCollection.Count
        for ($i = 0; $i -lt $count; $i++) {
            if ($PageCollection[$i].ID -eq $ID) {
                $currentPageLevel = $PageCollection[$i].pageLevel
                if ($PageCollection[$i + 1].pageLevel -gt $currentPageLevel) {
                    return $true;
                }
            }
        }
        return $false;
    }
    catch {
        Throw
    }
}

function Get-OneNoteEnrichPageCollection {
    <#
        Adds some extra properties to a page in page collection useful before a publish
    #>
    param(
        [System.Array]$PageCollection,
        [String]$RelativePath
    )
    $count = $PageCollection.Count
    $Dir = "empty"
    $SubDir = "empty"
    $pageArray = New-Object -TypeName "System.Collections.ArrayList"
    $namesArray = New-Object -TypeName "System.Collections.ArrayList"
    try {
        for ($i = 0; $i -lt $count; $i++) {
            $page = $PageCollection[$i]

            $hasChildren = Get-OneNotePageHasChildren -PageCollection $pageCollection -ID $page.ID;

            $path = ""
            $name = Remove-InvalidFileChars -Name $page.name
            if ($page.pageLevel -eq 3)
            {
                $path = Join-Path -Path $Dir -ChildPath $SubDir
            }
            elseif ($page.pageLevel -eq 2)
            {
                if ($hasChildren) {
                    $SubDir = $name
                    $path = Join-Path -Path $Dir -ChildPath $SubDir
                }
                else {
                    $path = $Dir
                }
            }
            elseif ($page.pageLevel -eq 1) {
                if ($hasChildren) {
                    $Dir = $name
                    $path = $Dir
                }
                else {
                    $path = ""
                }
            }
            
            $fullName = ""
            if ($null -ne $path -and "" -ne $path) {
                $fullName = Join-Path -Path $path -ChildPath $name
            }
            else {
                $fullName = $name
            }
            if ($namesArray.Contains($fullName)) {
                $postfix = 0
                $testName = $fullName
                while ($namesArray.Contains($testName)) {
                    $testName = $fullName + "-" + ($postfix++)
                }
                $fullName = $testName
            }
            $namesArray.Add($fullName) | Out-Null
            
            $page | Get-Member -MemberType Property | ForEach-Object {
                $handledProperties = 'ID', 'lastModifiedTime', 'dateTime', 'pageLevel', 'name', 'isUnread', 'Meta', 'stationeryName', 'isCurrentlyViewed', 'isCollapsed'
                if (-not ($handledProperties -contains $_.Name)) {
                    write-host "Warning, Property not yet handled: " $_.Name
                }
            }

            $pageObject = [PSCustomObject] @{
                Id               = $page.Id
                Name             = $name
                DateTime         = $page.dateTime
                LastModifiedTime = $page.lastModifiedTime
                IsUnread         = $page.isUnread
                IsCurrentlyViewed = $page.IsCurrentlyViewed
                StationeryName   = $page.stationeryName
                Meta             = $page.Meta
                IsCollapsed = $page.isCollapsed
                PageLevel        = $page.pageLevel
                HasChildren      = $hasChildren
                RelativePath     = $RelativePath
                Path             = $path
                FullName = $fullName
            }

            if ($null -ne $pageObject.IsCollapsed ) {
            }

            $pageArray.Add($pageObject) | Out-Null
        }
        return $pageArray
    }
    catch {
        Throw
    }
}

function Remove-InvalidFileChars {
    <#
        .SYNOPSIS
            remove invalid characters from a filename
    #>
    param(
        [Parameter(Mandatory = $true,
            Position = 0,
            ValueFromPipeline = $true,
            ValueFromPipelineByPropertyName = $true)]
        [string]$Name
    )
    try {
        $newName = $Name.Split([IO.Path]::GetInvalidFileNameChars()) -join '-'
        return (((($newName -replace "\s", "-") -replace "\[", "(") -replace "\]", ")").Substring(0, $(@{$true = 130; $false = $newName.length}[$newName.length -gt 150])))
    }
    catch
    {
        throw
    }
}