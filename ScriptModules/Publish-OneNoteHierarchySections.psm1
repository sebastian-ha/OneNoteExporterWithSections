<#
    .SYNOPSIS
        Publishes a complete OneNote hierarchy by section, creating correctly styled
        headings for each page title and embedding all images in the correct order.
#>
function Publish-OneNoteHierarchySections {
    param (
        [PSCustomObject]$Config
    )

    function Get-SectionPublishPaths {
        param([System.Xml.XmlElement]$SectionNode, [PSCustomObject]$Config)
        $pathSegments = @()
        $currentItem = $SectionNode
        while ($null -ne $currentItem -and $currentItem.Name -ne '#document') {
            $name = $currentItem.name | Remove-InvalidFileChars
            $pathSegments += $name
            $currentItem = $currentItem.ParentNode
        }
        [array]::Reverse($pathSegments)
        $sectionName = $pathSegments[-1]
        $parentPath = $pathSegments[0..($pathSegments.Count - 2)]
        $parentDirectory = Join-Path -Path $Config.ExportRootPath -ChildPath ($parentPath -join [IO.Path]::DirectorySeparatorChar)
        
        $attachmentDirectory = Join-Path -Path $parentDirectory -ChildPath "${sectionName}_attachments"

        $paths = [PSCustomObject]@{ 
            AttachmentPath = $attachmentDirectory 
        }
        foreach($format in $Config.ExportFormat) {
            $extension = $format
            if ($Config.PandocMdFormats -contains $format) { $extension = 'md' }
            $finalPath = Join-Path -Path $parentDirectory -ChildPath "$sectionName.$extension"
            $paths | Add-Member -Type NoteProperty -Name $format -Value $finalPath -Force
        }
        return $paths
    }

    Write-Host "Export Level: Section. Processing hierarchy by section." -ForegroundColor Green
    
    $oneNoteApp = New-Object -ComObject OneNote.Application

    try {
        [xml]$hierarchy = Get-OneNoteHierarchy -OneNoteApplication $oneNoteApp
    
        foreach ($notebook in $hierarchy.Notebooks.Notebook) {
            Write-Host "`nProcessing Notebook: $($notebook.name)" -ForegroundColor Cyan
            
            $sections = $notebook.SelectNodes(".//*[local-name()='Section']")
            foreach ($section in $sections) {
                $pages = $section.SelectNodes(".//*[local-name()='Page']")
                if ($pages.Count -eq 0) {
                    Write-Host "Skipping empty section: $($section.name)" -ForegroundColor Yellow
                    continue
                }

                Write-Host "Processing Section: $($section.name) ($($pages.Count) pages)"

                $sectionPaths = Get-SectionPublishPaths -SectionNode $section -Config $Config
                
                if ($Config.Overwrite -eq $false) {
                    $skipSection = $false
                    foreach ($format in $Config.ExportFormat) {
                        $finalPath = $sectionPaths | Select-Object -ExpandProperty $format
                        if ($finalPath -and (Test-Path -Path $finalPath)) {
                            Write-Host "Skipping section $($section.name) because output file exists: $finalPath" -ForegroundColor Yellow
                            $skipSection = $true
                            break
                        }
                    }
                    if ($skipSection) {
                        continue
                    }
                }

                $tempDir = Join-Path ([IO.Path]::GetTempPath()) ([IO.Path]::GetRandomFileName())
                New-Dir -Path $tempDir

                try {
                    $markdownFilesToMerge = [System.Collections.Generic.List[string]]::new()

                    foreach ($page in $pages) {
                        $tempDocxPath = Join-Path $tempDir "$($page.ID).docx"
                        Invoke-OneNotePublish -OneNoteApplication $oneNoteApp -Id $page.ID -Path $tempDocxPath -PublishFormat 'docx' -Overwrite $true
                        
                        if (Test-Path $tempDocxPath) {
                            $tempMdContentPath = Join-Path $tempDir "$($page.ID).md"
                            $pageMediaDir = Join-Path $tempDir ($page.ID -replace '[{}]', '')
                            
                            New-Dir -Path $pageMediaDir
                            
                            & $Config.Pandoc $tempDocxPath "-t" "markdown" "-o" $tempMdContentPath "--extract-media=$pageMediaDir"
                            
                            (Get-Content -Path $tempMdContentPath -Encoding UTF8) -replace ([char]0x00A0, '') | Select-Object -Skip 1 | Set-Content -Path $tempMdContentPath -Encoding UTF8

                            $tempMdTitlePath = Join-Path $tempDir "$($page.ID)_title.md"
                            "# $($page.name)" | Set-Content -Path $tempMdTitlePath -Encoding UTF8
                            
                            $markdownFilesToMerge.Add($tempMdTitlePath)
                            $markdownFilesToMerge.Add($tempMdContentPath)
                        }
                        
                        $finalAttachmentsPath = $sectionPaths.AttachmentPath
                        Publish-OneNotePageAttachments -OneNoteApplication $oneNoteApp -Config $Config -PageId $page.ID -FinalAttachmentsPath $finalAttachmentsPath
                    }

                    if ($markdownFilesToMerge.Count -gt 0) {
                        $currentLocation = Get-Location
                        try {
                            Set-Location -Path $tempDir

                            foreach ($format in $Config.ExportFormat) {
                                $finalOutputPath = $sectionPaths | Select-Object -ExpandProperty $format
                                if (-not ([System.IO.Path]::IsPathRooted($finalOutputPath))) {
                                     $finalOutputPath = Join-Path $currentLocation.Path $finalOutputPath
                                }
                                
                                if ($finalOutputPath) {
                                    New-Dir -Path ([System.IO.Path]::GetDirectoryName($finalOutputPath))
                                    
                                    $relativeMergeList = $markdownFilesToMerge | ForEach-Object { $_.Replace("$tempDir\", "") }

                                    & $Config.Pandoc @($relativeMergeList + "-o" + $finalOutputPath)
                                    Write-Host "Successfully created section file: $finalOutputPath" -ForegroundColor Green
                                }
                            }
                        }
                        finally {
                            Set-Location -Path $currentLocation
                        }
                    }
                }
                finally {
                    if (Test-Path $tempDir) { Remove-Item -Path $tempDir -Recurse -Force }
                }
            }
        }
    }
    finally {
        if ($null -ne $oneNoteApp) {
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($oneNoteApp) | Out-Null
        }
    }
}