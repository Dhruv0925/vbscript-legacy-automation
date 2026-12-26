' check_service_status.vbs
' ---------------------------------------------------------------------------
' Purpose : Check whether one or more Windows services are running, and
'           optionally start them if they are stopped.
' Usage   : cscript //nologo check_service_status.vbs [ServiceName ...]
'           With no arguments it checks a default list of common services.
'           Add /start to try starting any stopped service (needs admin).
' Example : cscript //nologo check_service_status.vbs Spooler W32Time /start
' Exit    : 0 = all running, 1 = at least one stopped or not found.
' ---------------------------------------------------------------------------
Option Explicit

Dim objWMIService, colServices, objService
Dim arrServices, strService, blnStart, intExitCode, i

blnStart = False
intExitCode = 0

' Collect service names from arguments; /start is a switch, not a service.
Dim arrArgs()
ReDim arrArgs(-1)
For i = 0 To WScript.Arguments.Count - 1
    If LCase(WScript.Arguments(i)) = "/start" Then
        blnStart = True
    Else
        ReDim Preserve arrArgs(UBound(arrArgs) + 1)
        arrArgs(UBound(arrArgs)) = WScript.Arguments(i)
    End If
Next

If UBound(arrArgs) < 0 Then
    arrServices = Array("Spooler", "W32Time", "BITS", "wuauserv")
Else
    arrServices = arrArgs
End If

On Error Resume Next
Set objWMIService = GetObject("winmgmts:\\.\root\cimv2")
If Err.Number <> 0 Then
    WScript.Echo "ERROR: Could not connect to WMI. " & Err.Description
    WScript.Quit 1
End If
On Error GoTo 0

For Each strService In arrServices
    Set colServices = objWMIService.ExecQuery( _
        "SELECT * FROM Win32_Service WHERE Name = '" & strService & "'")

    If colServices.Count = 0 Then
        WScript.Echo strService & " : NOT FOUND"
        intExitCode = 1
    Else
        For Each objService In colServices
            WScript.Echo objService.Name & " (" & objService.DisplayName & ") : " & _
                         objService.State & ", start mode " & objService.StartMode

            If objService.State <> "Running" Then
                intExitCode = 1
                If blnStart Then
                    On Error Resume Next
                    Dim intReturn
                    intReturn = objService.StartService()
                    If Err.Number <> 0 Or intReturn <> 0 Then
                        WScript.Echo "  -> Failed to start (code " & intReturn & "). Run as administrator."
                    Else
                        WScript.Echo "  -> Start requested."
                        intExitCode = 0
                    End If
                    On Error GoTo 0
                End If
            End If
        Next
    End If
Next

WScript.Quit intExitCode
