' map_network_drive.vbs
' ---------------------------------------------------------------------------
' Purpose : Map a network drive letter to a UNC share, the way logon scripts
'           have done it for years. If the letter is already mapped to a
'           different path it is removed and remapped.
' Usage   : cscript //nologo map_network_drive.vbs <DriveLetter> <UNCPath>
' Example : cscript //nologo map_network_drive.vbs Z: \\fileserver\shared
' Notes   : Mappings are per-user and persistent across logons. Run it in
'           the user's session, not as SYSTEM, or the user will not see it.
' ---------------------------------------------------------------------------
Option Explicit

Dim objNetwork, strDrive, strShare, colDrives, i, blnMapped

If WScript.Arguments.Count < 2 Then
    WScript.Echo "Usage: cscript //nologo map_network_drive.vbs <DriveLetter> <UNCPath>"
    WScript.Echo "Example: cscript //nologo map_network_drive.vbs Z: \\fileserver\shared"
    WScript.Quit 1
End If

strDrive = UCase(WScript.Arguments(0))
If Right(strDrive, 1) <> ":" Then strDrive = strDrive & ":"
strShare = WScript.Arguments(1)

Set objNetwork = CreateObject("WScript.Network")

' Check existing mappings first.
blnMapped = False
Set colDrives = objNetwork.EnumNetworkDrives
For i = 0 To colDrives.Count - 1 Step 2
    If UCase(colDrives.Item(i)) = strDrive Then
        If LCase(colDrives.Item(i + 1)) = LCase(strShare) Then
            WScript.Echo strDrive & " is already mapped to " & strShare
            WScript.Quit 0
        Else
            WScript.Echo strDrive & " is mapped to " & colDrives.Item(i + 1) & ", remapping..."
            On Error Resume Next
            objNetwork.RemoveNetworkDrive strDrive, True, True
            On Error GoTo 0
        End If
        blnMapped = True
        Exit For
    End If
Next

On Error Resume Next
' MapNetworkDrive(localName, remoteName, persistent)
objNetwork.MapNetworkDrive strDrive, strShare, True
If Err.Number <> 0 Then
    WScript.Echo "ERROR: Could not map " & strDrive & " to " & strShare & _
                 " (" & Err.Number & ": " & Err.Description & ")"
    WScript.Quit 1
End If
On Error GoTo 0

WScript.Echo "Mapped " & strDrive & " -> " & strShare
WScript.Quit 0
