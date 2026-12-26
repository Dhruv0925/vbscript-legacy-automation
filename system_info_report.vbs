' system_info_report.vbs
' ---------------------------------------------------------------------------
' Purpose : Print a quick system information report for a Windows machine:
'           computer name, OS, CPU, RAM, disk space and IP addresses.
'           Useful for support calls - ask the user to run it and read
'           out or paste the output.
' Usage   : cscript //nologo system_info_report.vbs [ComputerName]
'           Defaults to the local machine. A remote name needs admin
'           rights and WMI allowed through the firewall.
' Example : cscript //nologo system_info_report.vbs
'           cscript //nologo system_info_report.vbs DESKTOP-ABC123
' ---------------------------------------------------------------------------
Option Explicit

Dim strComputer, objWMIService, colItems, objItem

If WScript.Arguments.Count > 0 Then
    strComputer = WScript.Arguments(0)
Else
    strComputer = "."
End If

On Error Resume Next
Set objWMIService = GetObject("winmgmts:\\" & strComputer & "\root\cimv2")
If Err.Number <> 0 Then
    WScript.Echo "ERROR: Could not connect to " & strComputer & " (" & Err.Description & ")"
    WScript.Quit 1
End If
On Error GoTo 0

WScript.Echo "System Information Report"
WScript.Echo String(50, "-")

' Computer system
Set colItems = objWMIService.ExecQuery("SELECT * FROM Win32_ComputerSystem")
For Each objItem In colItems
    WScript.Echo "Computer name : " & objItem.Name
    WScript.Echo "Manufacturer  : " & objItem.Manufacturer & " " & objItem.Model
    WScript.Echo "Logged on user: " & objItem.UserName
    WScript.Echo "Total RAM     : " & FormatNumber(objItem.TotalPhysicalMemory / 1073741824, 1) & " GB"
Next

' Operating system
Set colItems = objWMIService.ExecQuery("SELECT * FROM Win32_OperatingSystem")
For Each objItem In colItems
    WScript.Echo "OS            : " & objItem.Caption & " (build " & objItem.BuildNumber & ")"
    WScript.Echo "Architecture  : " & objItem.OSArchitecture
    WScript.Echo "Free RAM      : " & FormatNumber(objItem.FreePhysicalMemory / 1048576, 1) & " GB"
Next

' Processor
Set colItems = objWMIService.ExecQuery("SELECT * FROM Win32_Processor")
For Each objItem In colItems
    WScript.Echo "CPU           : " & Trim(objItem.Name) & " (" & objItem.NumberOfCores & " cores)"
Next

' Fixed disks
WScript.Echo "Disks:"
Set colItems = objWMIService.ExecQuery( _
    "SELECT * FROM Win32_LogicalDisk WHERE DriveType = 3")
For Each objItem In colItems
    Dim dblPercentFree
    If objItem.Size > 0 Then
        dblPercentFree = (objItem.FreeSpace / objItem.Size) * 100
    Else
        dblPercentFree = 0
    End If
    WScript.Echo "  " & objItem.DeviceID & " " & _
        FormatNumber(objItem.FreeSpace / 1073741824, 1) & " GB free of " & _
        FormatNumber(objItem.Size / 1073741824, 1) & " GB (" & _
        FormatNumber(dblPercentFree, 0) & "% free)"
Next

' IP addresses
WScript.Echo "IP addresses:"
Set colItems = objWMIService.ExecQuery( _
    "SELECT * FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled = True")
For Each objItem In colItems
    Dim arrIPs, strIP
    arrIPs = objItem.IPAddress
    If IsArray(arrIPs) Then
        For Each strIP In arrIPs
            ' IPv4 only, skip link-local noise
            If InStr(strIP, ".") > 0 And Left(strIP, 7) <> "169.254" Then
                WScript.Echo "  " & strIP & "  (" & objItem.Description & ")"
            End If
        Next
    End If
Next

WScript.Quit 0
