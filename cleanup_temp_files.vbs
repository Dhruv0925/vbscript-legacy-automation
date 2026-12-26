' cleanup_temp_files.vbs
' ---------------------------------------------------------------------------
' Purpose : Delete files older than a given number of days from temp
'           folders. Handy on shared machines and terminal servers where
'           profiles fill up with junk.
' Usage   : cscript //nologo cleanup_temp_files.vbs [Days] [/dryrun]
'           Days defaults to 7. /dryrun lists what would be deleted
'           without deleting anything. Always dry-run first.
' Example : cscript //nologo cleanup_temp_files.vbs 14 /dryrun
' Notes   : Only files are deleted, folders are left in place. Files that
'           are locked or in use are skipped and counted.
' ---------------------------------------------------------------------------
Option Explicit

Dim objFSO, objShell, arrFolders, strFolder
Dim intDays, blnDryRun, intDeleted, intSkipped, dblFreedBytes, i

intDays = 7
blnDryRun = False
For i = 0 To WScript.Arguments.Count - 1
    If LCase(WScript.Arguments(i)) = "/dryrun" Then
        blnDryRun = True
    ElseIf IsNumeric(WScript.Arguments(i)) Then
        intDays = CInt(WScript.Arguments(i))
    End If
Next

Set objFSO = CreateObject("Scripting.FileSystemObject")
Set objShell = CreateObject("WScript.Shell")

arrFolders = Array( _
    objShell.ExpandEnvironmentStrings("%TEMP%"), _
    objShell.ExpandEnvironmentStrings("%SystemRoot%\Temp") _
)

intDeleted = 0
intSkipped = 0
dblFreedBytes = 0

If blnDryRun Then WScript.Echo "DRY RUN - nothing will be deleted."
WScript.Echo "Cleaning files older than " & intDays & " day(s)..."

For Each strFolder In arrFolders
    If objFSO.FolderExists(strFolder) Then
        CleanFolder objFSO.GetFolder(strFolder)
    Else
        WScript.Echo "Skipping missing folder: " & strFolder
    End If
Next

WScript.Echo "Done. Deleted: " & intDeleted & " file(s), skipped: " & intSkipped & _
             ", space freed: " & FormatNumber(dblFreedBytes / 1048576, 1) & " MB"
WScript.Quit 0

Sub CleanFolder(objFolder)
    Dim objFile, objSubFolder, dtCutoff
    dtCutoff = DateAdd("d", -intDays, Now)

    On Error Resume Next
    For Each objFile In objFolder.Files
        If objFile.DateLastModified < dtCutoff Then
            If blnDryRun Then
                WScript.Echo "  Would delete: " & objFile.Path
                intDeleted = intDeleted + 1
                dblFreedBytes = dblFreedBytes + objFile.Size
            Else
                Dim dblSize
                dblSize = objFile.Size
                objFile.Delete True
                If Err.Number = 0 Then
                    intDeleted = intDeleted + 1
                    dblFreedBytes = dblFreedBytes + dblSize
                Else
                    intSkipped = intSkipped + 1
                    Err.Clear
                End If
            End If
        End If
    Next

    For Each objSubFolder In objFolder.SubFolders
        CleanFolder objSubFolder
    Next
    On Error GoTo 0
End Sub
