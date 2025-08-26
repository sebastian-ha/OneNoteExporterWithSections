function Get-OneNoteHierarchy {
    <#
        .SYNOPSIS
            Gets the OneNote Hierarchy
            https://docs.microsoft.com/en-us/office/client-developer/onenote/application-interface-onenote
            see: https://docs.microsoft.com/en-us/office/dev/add-ins/images/onenote-om.png for structure
            Gets the notebook node hierarchy structure, starting from the node you specify (all notebooks or a single notebook,
            section group, or section), and extending downward to all descendants at the level you specify.
    #>
    param(
        [Parameter(Mandatory=$true)]
        [object]$OneNoteApplication,

        [string]$bstrStartNodID = ""
    )
    try {
        [xml]$ObjectId = $null
        
        $OneNoteApplication.GetHierarchy($bstrStartNodID, [Microsoft.Office.InterOp.OneNote.HierarchyScope]::hsPages, [ref]$ObjectId)
        
        return $ObjectId
    }
    catch
    {
        Throw
    }
}