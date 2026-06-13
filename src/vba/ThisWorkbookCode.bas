Option Explicit

Private Sub Workbook_Open()
    On Error Resume Next
    If IsSheetExists("請求入力") And IsSheetExists("自社情報") Then
        If Len(Trim$(CStr(ThisWorkbook.Worksheets("請求入力").Range("B3").Value))) = 0 Then
            ThisWorkbook.Worksheets("請求入力").Range("B3").Value = ThisWorkbook.Worksheets("自社情報").Range("B11").Value
        End If
    End If
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    On Error GoTo ExitHandler

    If Sh.Name <> "請求入力" Then Exit Sub

    Application.EnableEvents = False
    HandleInputChange Sh, Target

ExitHandler:
    Application.EnableEvents = True
End Sub
