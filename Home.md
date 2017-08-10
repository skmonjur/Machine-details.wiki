Sub Button1_Click()

    Call Clear

    Dim strComputer As String
    Dim objWMIService As Object
    Dim objSoftware As Object
    Dim objAllSoftwares As Object
    Dim i As Integer

    Application.ScreenUpdating = False

    Worksheets("sheet1").Activate

    Call ComputerUser
    Call MachineName

    strComputer = "."
    Set objWMIService = GetObject("winmgmts:{impersonationLevel=impersonate}!\\" & strComputer & "\root\cimv2")
    Set objAllSoftwares = objWMIService.ExecQuery("Select * from Win32_Product")
    
    'Start at Row 2 For list of applications
    i = 2

    If objAllSoftwares.Count > 0 Then


        For Each objSoftware In objAllSoftwares
            With objSoftware
                Worksheets("sheet1").Cells(i, 1).Value = .Caption
                Worksheets("sheet1").Cells(i, 2).Value = .Version
                
            End With
            'Go to the next row.
            i = i + 1
        Next

        With Worksheets("sheet1")
            .Range("A:D").Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlYes
            .Columns("A:D").EntireColumn.AutoFit
            .Range("A2").Select
        End With

        Application.ScreenUpdating = True

        MsgBox "All applications from this computer were retrieved successfully!", vbInformation, "Done"

    Else

        Application.ScreenUpdating = True

        MsgBox "Unfortunately, applications from this computer could not be retrieved!", vbCritical, "Error"

    End If
    
End Sub

Sub Clear()
    Dim LastRow As Integer

    With Worksheets("sheet1")
        .Activate
        LastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
        If LastRow > 1 Then
            .Range("A2:e" & LastRow).Clear
        End If
        .Columns("A:e").EntireColumn.AutoFit
        .Range("A2").Select
    End With
    
End Sub

Sub ComputerUser()

    Dim objWMIService, objComputer, colComputer
    Dim strLogonUser, strLogonUser1, strComputer

    strComputer = "."
    
    Set objWMIService = GetObject("winmgmts:" _
    & "{impersonationLevel=impersonate}!\\" _
    & strComputer & "\root\cimv2")
    Set colComputer = objWMIService.ExecQuery _
    ("Select * from Win32_ComputerSystem")
    
    For Each objComputer In colComputer
    strLogonUser = Split(objComputer.UserName, "\")
    strLogonUser(1) = UCase(Left(strLogonUser(1), 1)) & Trim(Mid(strLogonUser(1), 2, 20))
    Worksheets("sheet1").Cells(1, 1).Value = strLogonUser(1)
    Next


End Sub

Sub MachineName()

    Dim sHostName As String

    ' Get Host Name / Get Computer Name
    
    sHostName = Environ$("computername")
    
    Worksheets("sheet1").Cells(1, 2).Value = sHostName

End Sub
