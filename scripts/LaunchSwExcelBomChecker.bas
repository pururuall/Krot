Option Explicit

Sub main()
    Dim exePath As String
    ' Путь к портативной папке с программой (подставьте свой путь при необходимости)
    exePath = "C:\Tools\SwExcelBomChecker\SwExcelBomChecker.exe"

    If Dir(exePath) = "" Then
        MsgBox "Не найден файл программы сверки:" & vbCrLf & exePath & vbCrLf & _
               "Проверьте путь в макросе LaunchSwExcelBomChecker.", vbExclamation, "SwExcelBomChecker"
        Exit Sub
    End If

    Shell """" & exePath & """", vbNormalFocus
End Sub
