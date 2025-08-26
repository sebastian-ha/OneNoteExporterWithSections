<#
    .SYNOPSIS
        publishes all attachments for a certain enriched page object

        ScriptModule: parent is responsible for including necessary modules
#>
function Publish-OneNotePageAttachments {
    param(
        [Parameter(Mandatory=$true)]
        [object]$OneNoteApplication,
        
        [Parameter(Mandatory=$true)]
        [PSCustomObject]$Config,

        # We now pass the Page ID and final path directly
        [Parameter(Mandatory=$true)]
        [string]$PageId,

        [Parameter(Mandatory=$true)]
        [string]$FinalAttachmentsPath
    )
    try {
        # The function now directly calls the worker function with the correct, pre-built path
        return Get-OneNotePageInsertedFileObjects -OneNoteApplication $OneNoteApplication -Id $PageId -AttachmentsPath $FinalAttachmentsPath -OverwriteAttachments $Config.OverWriteAttachments
    }
    catch {
        # Add more specific error context
        Write-Warning "Failed to process attachments for Page ID $PageId. Error: $($_.Exception.Message)"
    }
}