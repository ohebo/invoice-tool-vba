Option Explicit

Private Const SHEET_COMPANY As String = "自社情報"
Private Const SHEET_CUSTOMERS As String = "顧客マスタ"
Private Const SHEET_ITEMS As String = "品目マスタ"
Private Const SHEET_INPUT As String = "請求入力"
Private Const SHEET_INVOICE As String = "請求書"
Private Const SHEET_HISTORY As String = "請求履歴"
Private Const SHEET_LOG As String = "処理ログ"

Private Const INPUT_FIRST_DETAIL_ROW As Long = 11
Private Const INPUT_LAST_DETAIL_ROW As Long = 40

Public Sub InitializeWorkbookLayout()
    On Error GoTo ErrHandler

    BuildTrace "Initialize start"
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    BuildTrace "EnsureRequiredSheets"
    EnsureRequiredSheets
    BuildTrace "SetupCompanySheet"
    SetupCompanySheet
    BuildTrace "SetupCustomerMasterSheet"
    SetupCustomerMasterSheet
    BuildTrace "SetupItemMasterSheet"
    SetupItemMasterSheet
    BuildTrace "SetupNamedRanges"
    SetupNamedRanges
    BuildTrace "SetupInputSheet"
    SetupInputSheet
    BuildTrace "SetupInvoiceSheet"
    SetupInvoiceSheet
    BuildTrace "SetupHistorySheet"
    SetupHistorySheet
    BuildTrace "SetupLogSheet"
    SetupLogSheet
    BuildTrace "RefreshNamedRanges"
    SetupNamedRanges
    BuildTrace "AddNavigationButtons"
    AddNavigationButtons

    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    BuildTrace "Initialize complete"
    Exit Sub

ErrHandler:
    BuildTrace "Initialize error " & Err.Number & ": " & Err.Description
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

Private Sub BuildTrace(ByVal message As String)
    On Error Resume Next
    Dim fso As Object
    Dim stream As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set stream = fso.OpenTextFile(Environ$("TEMP") & "\invoice_tool_vba_init.log", 8, True)
    stream.WriteLine Format(Now, "yyyy-mm-dd hh:nn:ss") & " " & message
    stream.Close
End Sub

Public Sub ResetDefaultPdfFolder()
    If Not IsSheetExists(SHEET_COMPANY) Then Exit Sub
    If Len(ThisWorkbook.Path) > 0 Then
        ThisWorkbook.Worksheets(SHEET_COMPANY).Range("B10").Value = ThisWorkbook.Path & "\PDF"
    End If
End Sub

Public Function IsSheetExists(ByVal sheetName As String) As Boolean
    On Error Resume Next
    IsSheetExists = Not ThisWorkbook.Worksheets(sheetName) Is Nothing
    On Error GoTo 0
End Function

Private Sub EnsureRequiredSheets()
    Dim names As Variant
    Dim i As Long
    Dim ws As Worksheet

    names = Array(SHEET_COMPANY, SHEET_CUSTOMERS, SHEET_ITEMS, SHEET_INPUT, SHEET_INVOICE, SHEET_HISTORY, SHEET_LOG)

    For i = LBound(names) To UBound(names)
        If Not IsSheetExists(CStr(names(i))) Then
            Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
            ws.Name = CStr(names(i))
        End If
    Next i

    For i = LBound(names) To UBound(names)
        ThisWorkbook.Worksheets(CStr(names(i))).Move After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    Next i

    For Each ws In ThisWorkbook.Worksheets
        If Left$(ws.Name, 5) = "Sheet" And WorksheetFunction.CountA(ws.Cells) = 0 And ThisWorkbook.Worksheets.Count > 1 Then
            ws.Delete
        End If
    Next ws
End Sub

Private Sub SetupCompanySheet()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_COMPANY)

    ws.Cells.ClearFormats
    ws.Range("A1:D1").Merge
    ws.Range("A1").Value = "自社情報・設定"
    ApplyTitleStyle ws.Range("A1:D1")

    ws.Range("A3:B11").ClearFormats
    ws.Range("A3:A11").Value = Application.Transpose(Array("会社名", "住所", "登録番号", "振込先", "印影画像パス（任意）", "", "丸め方式", "PDF出力先フォルダ", "次回請求書番号"))
    ws.Range("A3:A11").Font.Bold = True
    ws.Range("A3:B11").Borders.LineStyle = xlContinuous
    ws.Range("A3:A11").Interior.Color = ColorFromHex("#E8EEF7")
    ws.Range("B3:B11").Interior.Color = ColorFromHex("#FFFDF7")
    ws.Range("B6").WrapText = True

    If Len(Trim$(CStr(ws.Range("B3").Value))) = 0 Then ws.Range("B3").Value = "株式会社サンプル"
    If Len(Trim$(CStr(ws.Range("B4").Value))) = 0 Then ws.Range("B4").Value = "〒100-0001 東京都千代田区千代田1-1"
    If Len(Trim$(CStr(ws.Range("B5").Value))) = 0 Then ws.Range("B5").Value = "T1234567890123"
    If Len(Trim$(CStr(ws.Range("B6").Value))) = 0 Then ws.Range("B6").Value = "○○銀行 東京支店 普通 1234567" & vbLf & "口座名義：カ）サンプル"
    If Len(Trim$(CStr(ws.Range("B9").Value))) = 0 Then ws.Range("B9").Value = "切り捨て"
    If Len(Trim$(CStr(ws.Range("B10").Value))) = 0 Then
        If Len(ThisWorkbook.Path) > 0 Then
            ws.Range("B10").Value = ThisWorkbook.Path & "\PDF"
        Else
            ws.Range("B10").Value = CurDir$ & "\PDF"
        End If
    End If
    If Len(Trim$(CStr(ws.Range("B11").Value))) = 0 Then ws.Range("B11").Value = "INV-" & Format(Date, "yyyymm") & "-001"

    ws.Range("D3").Value = "税区分リスト"
    ws.Range("D4").Value = "標準10%"
    ws.Range("D5").Value = "軽減8%"
    ws.Range("D3:D5").Borders.LineStyle = xlContinuous
    ws.Range("D3").Interior.Color = ColorFromHex("#E8EEF7")
    ws.Range("D3").Font.Bold = True

    With ws.Range("B9").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="切り捨て,四捨五入,切り上げ"
        .IgnoreBlank = False
        .InCellDropdown = True
    End With

    ws.Columns("A").ColumnWidth = 24
    ws.Columns("B").ColumnWidth = 58
    ws.Columns("C").ColumnWidth = 4
    ws.Columns("D").ColumnWidth = 18
    ws.Rows("1").RowHeight = 30
    ws.Rows("6").RowHeight = 42
End Sub

Private Sub SetupCustomerMasterSheet()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_CUSTOMERS)

    ws.Cells.ClearFormats
    ws.Range("A1:E1").Value = Array("顧客ID", "名称", "敬称", "住所", "担当者")
    ApplyHeaderStyle ws.Range("A1:E1")

    If WorksheetFunction.CountA(ws.Range("A2:E1000")) = 0 Then
        ws.Range("A2:E2").Value = Array("C001", "株式会社青空", "御中", "〒150-0001 東京都渋谷区神宮前1-1-1", "山田様")
        ws.Range("A3:E3").Value = Array("C002", "山田商店", "御中", "〒530-0001 大阪府大阪市北区梅田1-1-1", "経理ご担当者様")
        ws.Range("A4:E4").Value = Array("C003", "佐藤デザイン事務所", "様", "〒460-0001 愛知県名古屋市中区三の丸1-1-1", "佐藤様")
    End If

    ResizeTable ws, "tblCustomers", "A1:E" & Application.Max(2, LastDataRow(ws, 1, 2))
    ws.Columns("A").ColumnWidth = 12
    ws.Columns("B").ColumnWidth = 28
    ws.Columns("C").ColumnWidth = 10
    ws.Columns("D").ColumnWidth = 48
    ws.Columns("E").ColumnWidth = 20
    ws.Rows(1).RowHeight = 24
End Sub

Private Sub SetupItemMasterSheet()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_ITEMS)

    ws.Cells.ClearFormats
    ws.Range("A1:E1").Value = Array("品目ID", "品名", "単価", "税区分", "単位")
    ApplyHeaderStyle ws.Range("A1:E1")

    If WorksheetFunction.CountA(ws.Range("A2:E1000")) = 0 Then
        ws.Range("A2:E2").Value = Array("I001", "Webサイト制作", 100000, "標準10%", "式")
        ws.Range("A3:E3").Value = Array("I002", "食品サンプル", 1333, "軽減8%", "個")
        ws.Range("A4:E4").Value = Array("I003", "保守サポート", 15000, "標準10%", "月")
        ws.Range("A5:E5").Value = Array("I004", "資料印刷", 500, "標準10%", "部")
    End If

    ResizeTable ws, "tblItems", "A1:E" & Application.Max(2, LastDataRow(ws, 1, 2))
    ws.Columns("A").ColumnWidth = 12
    ws.Columns("B").ColumnWidth = 30
    ws.Columns("C").ColumnWidth = 14
    ws.Columns("D").ColumnWidth = 14
    ws.Columns("E").ColumnWidth = 10
    ws.Columns("C").NumberFormatLocal = "#,##0"
End Sub

Private Sub SetupInputSheet()
    Dim ws As Worksheet
    Dim r As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_INPUT)
    ws.Cells.ClearFormats
    ws.Range("A1:H1").Merge
    ws.Range("A1").Value = "請求入力"
    ApplyTitleStyle ws.Range("A1:H1")

    ws.Range("A3:A8").Value = Application.Transpose(Array("請求書番号", "発行日", "支払期限", "顧客ID", "顧客名", "取引年月日"))
    ws.Range("A3:A8").Font.Bold = True
    ws.Range("A3:C8").Borders.LineStyle = xlContinuous
    ws.Range("A3:A8").Interior.Color = ColorFromHex("#E8EEF7")
    ws.Range("B3:C8").Interior.Color = ColorFromHex("#FFFDF7")

    If Len(Trim$(CStr(ws.Range("B3").Value))) = 0 Then ws.Range("B3").Value = ThisWorkbook.Worksheets(SHEET_COMPANY).Range("B11").Value
    If Len(Trim$(CStr(ws.Range("B4").Value))) = 0 Then ws.Range("B4").Value = Date
    If Len(Trim$(CStr(ws.Range("B5").Value))) = 0 Then ws.Range("B5").Value = Date + 30
    If Len(Trim$(CStr(ws.Range("B8").Value))) = 0 Then ws.Range("B8").Value = ws.Range("B4").Value
    If Len(Trim$(CStr(ws.Range("B6").Value))) = 0 Then ws.Range("B6").Value = "C001"
    FillCustomerById CStr(ws.Range("B6").Value)

    ws.Range("A10:H10").Value = Array("No", "品目ID", "品名", "数量", "単位", "単価", "税区分", "税抜金額")
    ApplyHeaderStyle ws.Range("A10:H10")
    ws.Range("A11:A40").FormulaR1C1 = "=ROW()-10"
    ws.Range("H11:H40").FormulaR1C1 = "=IF(OR(RC[-4]="""",RC[-2]=""""),"""",RC[-4]*RC[-2])"

    If WorksheetFunction.CountA(ws.Range("B11:G40")) = 0 Then
        ws.Range("B11:G11").Value = Array("I001", "Webサイト制作", 1, "式", 100000, "標準10%")
        ws.Range("B12:G12").Value = Array("I002", "食品サンプル", 3, "個", 1333, "軽減8%")
    End If

    ws.Range("A10:H40").Borders.LineStyle = xlContinuous
    ws.Range("D11:D40,F11:F40,H11:H40").NumberFormatLocal = "#,##0"
    ws.Range("B4:B5,B8").NumberFormatLocal = "yyyy/mm/dd"

    For r = INPUT_FIRST_DETAIL_ROW To INPUT_LAST_DETAIL_ROW
        If Len(Trim$(CStr(ws.Cells(r, "B").Value))) > 0 Then FillItemById r, CStr(ws.Cells(r, "B").Value)
    Next r

    ws.Columns("A").ColumnWidth = 6
    ws.Columns("B").ColumnWidth = 12
    ws.Columns("C").ColumnWidth = 28
    ws.Columns("D").ColumnWidth = 10
    ws.Columns("E").ColumnWidth = 10
    ws.Columns("F").ColumnWidth = 14
    ws.Columns("G").ColumnWidth = 14
    ws.Columns("H").ColumnWidth = 14

    SetValidationList ws.Range("B6"), "=顧客ID一覧"
    SetValidationList ws.Range("B11:B40"), "=品目ID一覧"
    SetValidationList ws.Range("G11:G40"), "=税区分一覧"

    ws.Range("J3:K9").ClearContents
    ws.Range("J3").Value = "操作"
    ws.Range("J3").Font.Bold = True
End Sub

Private Sub SetupInvoiceSheet()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_INVOICE)

    ws.Cells.Clear
    DeleteAllShapes ws
    ws.Range("A1:H1").Merge
    ws.Range("A1").Value = "請求書は「請求入力」シートのボタンで作成されます"
    ApplyTitleStyle ws.Range("A1:H1")
    ws.Columns("A:H").ColumnWidth = 14
End Sub

Private Sub SetupHistorySheet()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_HISTORY)

    ws.Cells.ClearFormats
    ws.Range("A1:L1").Value = Array("請求書番号", "顧客ID", "顧客名", "発行日", "支払期限", "税抜10%", "消費税10%", "税抜8%", "消費税8%", "合計金額", "入金ステータス", "PDFパス")
    ApplyHeaderStyle ws.Range("A1:L1")
    ws.Range("D:E").NumberFormatLocal = "yyyy/mm/dd"
    ws.Range("F:J").NumberFormatLocal = "#,##0"
    ws.Columns("A").ColumnWidth = 18
    ws.Columns("B").ColumnWidth = 12
    ws.Columns("C").ColumnWidth = 24
    ws.Columns("D:E").ColumnWidth = 13
    ws.Columns("F:J").ColumnWidth = 13
    ws.Columns("K").ColumnWidth = 14
    ws.Columns("L").ColumnWidth = 42
    SetValidationList ws.Range("K2:K1000"), "未入金,入金済,保留"

    ws.Range("N1:R1").Merge
    ws.Range("N1").Value = "ダッシュボード"
    ApplyTitleStyle ws.Range("N1:R1")
    ws.Range("N3").Value = "当月売上"
    ws.Range("O3").Formula = "=SUMIFS($J$2:$J$1000,$D$2:$D$1000,"">=""&DATE(YEAR(TODAY()),MONTH(TODAY()),1),$D$2:$D$1000,""<""&EDATE(DATE(YEAR(TODAY()),MONTH(TODAY()),1),1))"
    ws.Range("N4").Value = "未入金合計"
    ws.Range("O4").Formula = "=SUMIFS($J$2:$J$1000,$K$2:$K$1000,""未入金"")"
    ws.Range("O3:O4").NumberFormatLocal = "#,##0"
    ws.Range("N3:O4").Borders.LineStyle = xlContinuous
    ws.Range("N3:N4").Interior.Color = ColorFromHex("#E8EEF7")
    ws.Range("N3:N4").Font.Bold = True

    ws.Range("N7:O7").Value = Array("月別", "売上合計")
    ws.Range("Q7:R7").Value = Array("顧客別", "売上合計")
    ApplyHeaderStyle ws.Range("N7:O7")
    ApplyHeaderStyle ws.Range("Q7:R7")
    ws.Range("N8:N19").FormulaR1C1 = "=EDATE(DATE(YEAR(TODAY()),MONTH(TODAY())-11,1),ROW()-8)"
    ws.Range("O8:O19").FormulaR1C1 = "=SUMIFS(R2C10:R1000C10,R2C4:R1000C4,"">=""&RC[-1],R2C4:R1000C4,""<""&EDATE(RC[-1],1))"
    ws.Range("Q8:Q19").Formula = "=IF('" & SHEET_CUSTOMERS & "'!B2="""","""",'" & SHEET_CUSTOMERS & "'!B2)"
    ws.Range("Q8:Q19").FillDown
    ws.Range("R8:R19").FormulaR1C1 = "=IF(RC[-1]="""","""",SUMIFS(R2C10:R1000C10,R2C3:R1000C3,RC[-1]))"
    ws.Range("N8:N19").NumberFormatLocal = "yyyy/mm"
    ws.Range("O8:O19,R8:R19").NumberFormatLocal = "#,##0"
    ws.Range("N7:O19,Q7:R19").Borders.LineStyle = xlContinuous
    ws.Columns("N:R").ColumnWidth = 14
End Sub

Private Sub SetupLogSheet()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_LOG)

    ws.Cells.ClearFormats
    ws.Range("A1:F1").Value = Array("生成日時", "処理", "請求書番号", "顧客名", "合計額", "丸め方式")
    ApplyHeaderStyle ws.Range("A1:F1")
    ws.Columns("A").ColumnWidth = 20
    ws.Columns("B").ColumnWidth = 16
    ws.Columns("C").ColumnWidth = 18
    ws.Columns("D").ColumnWidth = 24
    ws.Columns("E").ColumnWidth = 14
    ws.Columns("F").ColumnWidth = 14
    ws.Columns("A").NumberFormatLocal = "yyyy/mm/dd hh:mm"
    ws.Columns("E").NumberFormatLocal = "#,##0"
End Sub

Private Sub SetupNamedRanges()
    AddOrReplaceName "顧客ID一覧", "=OFFSET('" & SHEET_CUSTOMERS & "'!$A$2,0,0,MAX(1,COUNTA('" & SHEET_CUSTOMERS & "'!$A:$A)-1),1)"
    AddOrReplaceName "品目ID一覧", "=OFFSET('" & SHEET_ITEMS & "'!$A$2,0,0,MAX(1,COUNTA('" & SHEET_ITEMS & "'!$A:$A)-1),1)"
    AddOrReplaceName "税区分一覧", "='" & SHEET_COMPANY & "'!$D$4:$D$5"
End Sub

Private Sub AddOrReplaceName(ByVal nameText As String, ByVal refersToText As String)
    On Error Resume Next
    ThisWorkbook.Names(nameText).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=nameText, RefersTo:=refersToText
End Sub

Private Sub AddNavigationButtons()
    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets(SHEET_INPUT)
    DeleteButtonShapes ws
    AddButton ws, "btn_create_invoice", "請求書を作成", "CreateInvoice", ws.Range("J4").Left, ws.Range("J4").Top, 130, 28, "#1F6FEB"
    AddButton ws, "btn_export_pdf", "PDF出力", "ExportInvoicePdf", ws.Range("J6").Left, ws.Range("J6").Top, 130, 28, "#17803D"
    AddButton ws, "btn_invoice_pdf", "作成＋PDF", "CreateInvoiceAndExportPdf", ws.Range("J8").Left, ws.Range("J8").Top, 130, 28, "#0F766E"
    AddButton ws, "btn_number", "次の番号を入力", "SetNextInvoiceNumber", ws.Range("L4").Left, ws.Range("L4").Top, 130, 28, "#475569"
    AddButton ws, "btn_clear", "入力をクリア", "ClearInvoiceInput", ws.Range("L6").Left, ws.Range("L6").Top, 130, 28, "#B45309"
    AddButton ws, "btn_tax_test", "税計算QA", "RunTaxCalculationSelfTest", ws.Range("L8").Left, ws.Range("L8").Top, 130, 28, "#7C3AED"
    AddButton ws, "btn_customer", "顧客追加/編集", "AddOrEditCustomer", ws.Range("J10").Left, ws.Range("J10").Top, 130, 28, "#334155"
    AddButton ws, "btn_item", "品目追加/編集", "AddOrEditItem", ws.Range("L10").Left, ws.Range("L10").Top, 130, 28, "#334155"
    AddButton ws, "btn_company", "自社情報編集", "EditCompanyInfo", ws.Range("J12").Left, ws.Range("J12").Top, 130, 28, "#334155"
    AddButton ws, "btn_mail", "メール下書き", "CreateOutlookDraft", ws.Range("L12").Left, ws.Range("L12").Top, 130, 28, "#334155"

    Set ws = ThisWorkbook.Worksheets(SHEET_COMPANY)
    DeleteButtonShapes ws
    AddButton ws, "btn_company_edit", "自社情報編集", "EditCompanyInfo", ws.Range("D8").Left, ws.Range("D8").Top, 120, 28, "#334155"

    Set ws = ThisWorkbook.Worksheets(SHEET_CUSTOMERS)
    DeleteButtonShapes ws
    AddButton ws, "btn_customer_edit", "顧客追加/編集", "AddOrEditCustomer", ws.Range("G2").Left, ws.Range("G2").Top, 130, 28, "#334155"

    Set ws = ThisWorkbook.Worksheets(SHEET_ITEMS)
    DeleteButtonShapes ws
    AddButton ws, "btn_item_edit", "品目追加/編集", "AddOrEditItem", ws.Range("G2").Left, ws.Range("G2").Top, 130, 28, "#334155"
End Sub

Public Sub HandleInputChange(ByVal ws As Worksheet, ByVal Target As Range)
    Dim rng As Range
    Dim cell As Range

    If Not Intersect(Target, ws.Range("B6")) Is Nothing Then
        FillCustomerById CStr(ws.Range("B6").Value)
    End If

    Set rng = Intersect(Target, ws.Range("B" & INPUT_FIRST_DETAIL_ROW & ":B" & INPUT_LAST_DETAIL_ROW))
    If Not rng Is Nothing Then
        For Each cell In rng.Cells
            If Len(Trim$(CStr(cell.Value))) > 0 Then
                FillItemById cell.Row, CStr(cell.Value)
            End If
        Next cell
    End If
End Sub

Private Sub FillCustomerById(ByVal customerId As String)
    Dim wsInput As Worksheet
    Dim wsCustomers As Worksheet
    Dim foundRow As Long

    Set wsInput = ThisWorkbook.Worksheets(SHEET_INPUT)
    Set wsCustomers = ThisWorkbook.Worksheets(SHEET_CUSTOMERS)
    foundRow = FindRowByKey(wsCustomers, 1, customerId, 2)

    If foundRow = 0 Then
        wsInput.Range("C6:C8").ClearContents
        Exit Sub
    End If

    wsInput.Range("C6").Value = wsCustomers.Cells(foundRow, "B").Value & " " & wsCustomers.Cells(foundRow, "C").Value
    wsInput.Range("C7").Value = wsCustomers.Cells(foundRow, "D").Value
    wsInput.Range("C8").Value = wsCustomers.Cells(foundRow, "E").Value
End Sub

Private Sub FillItemById(ByVal inputRow As Long, ByVal itemId As String)
    Dim wsInput As Worksheet
    Dim wsItems As Worksheet
    Dim foundRow As Long

    Set wsInput = ThisWorkbook.Worksheets(SHEET_INPUT)
    Set wsItems = ThisWorkbook.Worksheets(SHEET_ITEMS)
    foundRow = FindRowByKey(wsItems, 1, itemId, 2)

    If foundRow = 0 Then Exit Sub

    wsInput.Cells(inputRow, "C").Value = wsItems.Cells(foundRow, "B").Value
    If Len(Trim$(CStr(wsInput.Cells(inputRow, "D").Value))) = 0 Then wsInput.Cells(inputRow, "D").Value = 1
    wsInput.Cells(inputRow, "E").Value = wsItems.Cells(foundRow, "E").Value
    wsInput.Cells(inputRow, "F").Value = wsItems.Cells(foundRow, "C").Value
    wsInput.Cells(inputRow, "G").Value = wsItems.Cells(foundRow, "D").Value
    wsInput.Cells(inputRow, "H").FormulaR1C1 = "=IF(OR(RC[-4]="""",RC[-2]=""""),"""",RC[-4]*RC[-2])"
End Sub

Public Sub SetNextInvoiceNumber()
    Dim wsInput As Worksheet
    Dim wsCompany As Worksheet

    Set wsInput = ThisWorkbook.Worksheets(SHEET_INPUT)
    Set wsCompany = ThisWorkbook.Worksheets(SHEET_COMPANY)

    wsInput.Range("B3").Value = wsCompany.Range("B11").Value
    wsInput.Range("B4").Value = Date
    wsInput.Range("B5").Value = Date + 30
    wsInput.Range("B8").Value = Date
End Sub

Public Sub ClearInvoiceInput(Optional ByVal silent As Boolean = False)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_INPUT)

    If Not silent Then
        If MsgBox("請求入力の内容をクリアします。よろしいですか？", vbQuestion + vbYesNo, "入力をクリア") <> vbYes Then Exit Sub
    End If

    Application.EnableEvents = False
    ws.Range("B6:C8").ClearContents
    ws.Range("B11:G40").ClearContents
    ws.Range("H11:H40").FormulaR1C1 = "=IF(OR(RC[-4]="""",RC[-2]=""""),"""",RC[-4]*RC[-2])"
    SetNextInvoiceNumber
    Application.EnableEvents = True
End Sub

Public Sub CreateInvoiceAndExportPdf()
    CreateInvoice True
    ExportInvoicePdf False
End Sub

Public Function RunTaxCalculationSelfTestForQa() As String
    On Error GoTo ErrHandler
    RunTaxCalculationSelfTest True
    RunTaxCalculationSelfTestForQa = ""
    Exit Function
ErrHandler:
    RunTaxCalculationSelfTestForQa = Err.Description
End Function

Public Function CreateInvoiceForQa() As String
    On Error GoTo ErrHandler
    CreateInvoice True
    CreateInvoiceForQa = ""
    Exit Function
ErrHandler:
    CreateInvoiceForQa = Err.Description
End Function

Public Function ExportInvoicePdfForQa() As String
    On Error GoTo ErrHandler
    ExportInvoicePdfForQa = ExportInvoicePdfFile(True)
    Exit Function
ErrHandler:
    ExportInvoicePdfForQa = "ERROR: " & Err.Description
End Function

Public Sub CreateInvoice(Optional ByVal silent As Boolean = False)
    Dim message As String
    Dim invoiceNo As String
    Dim customerName As String
    Dim answer As VbMsgBoxResult
    Dim historyRow As Long

    On Error GoTo ErrHandler

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    If Not ValidateInvoiceInput(message) Then
        If silent Then Err.Raise vbObjectError + 1000, "CreateInvoice", message
        MsgBox message, vbExclamation, "入力内容を確認してください"
        GoTo FinallyExit
    End If

    invoiceNo = CStr(ThisWorkbook.Worksheets(SHEET_INPUT).Range("B3").Value)
    customerName = GetCustomerNameForInput()
    historyRow = FindRowByKey(ThisWorkbook.Worksheets(SHEET_HISTORY), 1, invoiceNo, 2)

    If Not silent Then
        If ThisWorkbook.Worksheets(SHEET_INVOICE).Range("A1").Value = "請求書" Then
            answer = MsgBox("現在の「請求書」シートを上書きして作成します。よろしいですか？", vbQuestion + vbYesNo, "請求書を作成")
            If answer <> vbYes Then GoTo FinallyExit
        End If

        If historyRow > 0 Then
            answer = MsgBox("請求履歴に同じ請求書番号があります。履歴を更新して続行しますか？", vbQuestion + vbYesNo, "請求履歴の更新")
            If answer <> vbYes Then GoTo FinallyExit
        End If
    End If

    RenderInvoiceAndStoreTotals
    AppendOrUpdateHistory invoiceNo
    AppendLog "請求書作成", invoiceNo, customerName, ThisWorkbook.Worksheets(SHEET_INVOICE).Range("K6").Value
    PrepareNextInvoiceNumber invoiceNo

    If Not silent Then MsgBox "請求書を作成しました。PDF出力する場合は「PDF出力」ボタンを押してください。", vbInformation, "完了"

FinallyExit:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If silent Then
        Err.Raise Err.Number, Err.Source, Err.Description
    Else
        MsgBox "請求書の作成中にエラーが発生しました。" & vbCrLf & Err.Description, vbCritical, "エラー"
    End If
End Sub

Public Function GetValidationMessageForCurrentInput() As String
    Dim message As String
    If ValidateInvoiceInput(message) Then
        GetValidationMessageForCurrentInput = ""
    Else
        GetValidationMessageForCurrentInput = message
    End If
End Function

Private Function ValidateInvoiceInput(ByRef message As String) As Boolean
    Dim wsInput As Worksheet
    Dim wsCompany As Worksheet
    Dim r As Long
    Dim hasDetail As Boolean
    Dim rowUsed As Boolean
    Dim taxRate As Double

    Set wsInput = ThisWorkbook.Worksheets(SHEET_INPUT)
    Set wsCompany = ThisWorkbook.Worksheets(SHEET_COMPANY)

    message = ""

    If Len(Trim$(CStr(wsCompany.Range("B3").Value))) = 0 Then AddIssue message, "自社情報の会社名が未入力です。"
    If Len(Trim$(CStr(wsCompany.Range("B4").Value))) = 0 Then AddIssue message, "自社情報の住所が未入力です。"
    If Not IsValidRegistrationNumber(CStr(wsCompany.Range("B5").Value)) Then AddIssue message, "登録番号は T + 13桁の半角数字で入力してください。"
    If Not IsValidRoundingMethod(CStr(wsCompany.Range("B9").Value)) Then AddIssue message, "丸め方式は「切り捨て」「四捨五入」「切り上げ」のいずれかを選択してください。"

    If Len(Trim$(CStr(wsInput.Range("B3").Value))) = 0 Then AddIssue message, "請求書番号が未入力です。"
    If Not IsDate(wsInput.Range("B4").Value) Then AddIssue message, "発行日を日付で入力してください。"
    If Not IsDate(wsInput.Range("B5").Value) Then AddIssue message, "支払期限を日付で入力してください。"
    If Not IsDate(wsInput.Range("B8").Value) Then AddIssue message, "取引年月日を日付で入力してください。"
    If Len(Trim$(CStr(wsInput.Range("B6").Value))) = 0 And Len(Trim$(CStr(wsInput.Range("C6").Value))) = 0 Then AddIssue message, "顧客を選択してください。"
    If Len(Trim$(CStr(wsInput.Range("B6").Value))) > 0 Then
        If FindRowByKey(ThisWorkbook.Worksheets(SHEET_CUSTOMERS), 1, CStr(wsInput.Range("B6").Value), 2) = 0 Then AddIssue message, "顧客IDが顧客マスタに存在しません。"
    End If

    For r = INPUT_FIRST_DETAIL_ROW To INPUT_LAST_DETAIL_ROW
        rowUsed = WorksheetFunction.CountA(wsInput.Range("B" & r & ":G" & r)) > 0
        If rowUsed Then
            hasDetail = True
            If Len(Trim$(CStr(wsInput.Cells(r, "C").Value))) = 0 Then AddIssue message, "明細" & (r - INPUT_FIRST_DETAIL_ROW + 1) & "行目の品名が未入力です。"
            If Not IsNumeric(wsInput.Cells(r, "D").Value) Then
                AddIssue message, "明細" & (r - INPUT_FIRST_DETAIL_ROW + 1) & "行目の数量が数値ではありません。"
            ElseIf CDbl(wsInput.Cells(r, "D").Value) <= 0 Then
                AddIssue message, "明細" & (r - INPUT_FIRST_DETAIL_ROW + 1) & "行目の数量は1以上で入力してください。"
            End If
            If Not IsNumeric(wsInput.Cells(r, "F").Value) Then
                AddIssue message, "明細" & (r - INPUT_FIRST_DETAIL_ROW + 1) & "行目の単価が数値ではありません。"
            ElseIf CDbl(wsInput.Cells(r, "F").Value) < 0 Then
                AddIssue message, "明細" & (r - INPUT_FIRST_DETAIL_ROW + 1) & "行目の単価は0以上で入力してください。"
            End If
            taxRate = TaxCategoryToRate(CStr(wsInput.Cells(r, "G").Value))
            If taxRate < 0 Then AddIssue message, "明細" & (r - INPUT_FIRST_DETAIL_ROW + 1) & "行目の税区分が不正です。標準10%または軽減8%を選択してください。"
        End If
    Next r

    If Not hasDetail Then AddIssue message, "明細を1行以上入力してください。"

    ValidateInvoiceInput = (Len(message) = 0)
End Function

Private Sub AddIssue(ByRef message As String, ByVal issueText As String)
    If Len(message) = 0 Then
        message = issueText
    Else
        message = message & vbCrLf & issueText
    End If
End Sub

Private Sub RenderInvoiceAndStoreTotals()
    Dim wsInput As Worksheet
    Dim wsCompany As Worksheet
    Dim wsInvoice As Worksheet
    Dim invoiceNo As String
    Dim issueDate As Date
    Dim dueDate As Date
    Dim transactionDate As Date
    Dim customerName As String
    Dim customerAddress As String
    Dim contactName As String
    Dim companyName As String
    Dim companyAddress As String
    Dim registrationNo As String
    Dim bankInfo As String
    Dim stampPath As String
    Dim roundingMethod As String
    Dim base10 As Currency
    Dim base8 As Currency
    Dim tax10 As Currency
    Dim tax8 As Currency
    Dim totalAmount As Currency
    Dim r As Long
    Dim outRow As Long
    Dim amount As Currency
    Dim taxRate As Double
    Dim hasReduced As Boolean
    Dim summaryStart As Long

    Set wsInput = ThisWorkbook.Worksheets(SHEET_INPUT)
    Set wsCompany = ThisWorkbook.Worksheets(SHEET_COMPANY)
    Set wsInvoice = ThisWorkbook.Worksheets(SHEET_INVOICE)

    invoiceNo = CStr(wsInput.Range("B3").Value)
    issueDate = CDate(wsInput.Range("B4").Value)
    dueDate = CDate(wsInput.Range("B5").Value)
    transactionDate = CDate(wsInput.Range("B8").Value)
    customerName = GetCustomerNameForInput()
    customerAddress = CStr(wsInput.Range("C7").Value)
    contactName = CStr(wsInput.Range("C8").Value)
    companyName = CStr(wsCompany.Range("B3").Value)
    companyAddress = CStr(wsCompany.Range("B4").Value)
    registrationNo = CStr(wsCompany.Range("B5").Value)
    bankInfo = CStr(wsCompany.Range("B6").Value)
    stampPath = CStr(wsCompany.Range("B7").Value)
    roundingMethod = CStr(wsCompany.Range("B9").Value)

    For r = INPUT_FIRST_DETAIL_ROW To INPUT_LAST_DETAIL_ROW
        If WorksheetFunction.CountA(wsInput.Range("B" & r & ":G" & r)) > 0 Then
            amount = CCur(CDbl(wsInput.Cells(r, "D").Value) * CDbl(wsInput.Cells(r, "F").Value))
            taxRate = TaxCategoryToRate(CStr(wsInput.Cells(r, "G").Value))
            If taxRate = 0.1 Then
                base10 = base10 + amount
            ElseIf taxRate = 0.08 Then
                base8 = base8 + amount
                hasReduced = True
            End If
        End If
    Next r

    ' インボイス制度の要点：消費税は明細行ごとに丸めず、税率別の合計額に対して1回だけ丸める。
    tax10 = ApplyTaxRounding(base10 * 0.1, roundingMethod)
    tax8 = ApplyTaxRounding(base8 * 0.08, roundingMethod)
    totalAmount = base10 + base8 + tax10 + tax8

    DeleteAllShapes wsInvoice
    wsInvoice.Cells.Clear
    wsInvoice.Columns("A:H").ColumnWidth = 12
    wsInvoice.Columns("B").ColumnWidth = 30
    wsInvoice.Columns("F").ColumnWidth = 14
    wsInvoice.Columns("G").ColumnWidth = 14

    wsInvoice.Range("A1:H1").Merge
    wsInvoice.Range("A1").Value = "請求書"
    wsInvoice.Range("A1").HorizontalAlignment = xlCenter
    wsInvoice.Range("A1").Font.Size = 22
    wsInvoice.Range("A1").Font.Bold = True

    wsInvoice.Range("A3").Value = "請求書番号"
    wsInvoice.Range("B3").Value = invoiceNo
    wsInvoice.Range("F3").Value = "発行日"
    wsInvoice.Range("G3").Value = issueDate
    wsInvoice.Range("F4").Value = "支払期限"
    wsInvoice.Range("G4").Value = dueDate
    wsInvoice.Range("F5").Value = "取引年月日"
    wsInvoice.Range("G5").Value = transactionDate
    wsInvoice.Range("G3:G5").NumberFormatLocal = "yyyy/mm/dd"

    wsInvoice.Range("A5").Value = customerName
    wsInvoice.Range("A5").Font.Size = 14
    wsInvoice.Range("A5").Font.Bold = True
    wsInvoice.Range("A6").Value = customerAddress
    wsInvoice.Range("A7").Value = contactName

    wsInvoice.Range("F7").Value = companyName
    wsInvoice.Range("F8").Value = companyAddress
    wsInvoice.Range("F9").Value = "登録番号：" & registrationNo
    wsInvoice.Range("F10").Value = "振込先"
    wsInvoice.Range("F11:H12").Merge
    wsInvoice.Range("F11").Value = bankInfo
    wsInvoice.Range("F11").WrapText = True

    wsInvoice.Range("A9").Value = "ご請求金額"
    wsInvoice.Range("B9:C9").Merge
    wsInvoice.Range("B9").Value = totalAmount
    wsInvoice.Range("B9").NumberFormatLocal = "¥#,##0"
    wsInvoice.Range("B9").Font.Size = 16
    wsInvoice.Range("B9").Font.Bold = True
    wsInvoice.Range("A9:C9").Borders.LineStyle = xlContinuous
    wsInvoice.Range("A9").Interior.Color = ColorFromHex("#E8EEF7")

    wsInvoice.Range("A13:H13").Value = Array("No", "品名", "数量", "単位", "単価", "税区分", "税抜金額", "備考")
    ApplyHeaderStyle wsInvoice.Range("A13:H13")

    outRow = 14
    For r = INPUT_FIRST_DETAIL_ROW To INPUT_LAST_DETAIL_ROW
        If WorksheetFunction.CountA(wsInput.Range("B" & r & ":G" & r)) > 0 Then
            taxRate = TaxCategoryToRate(CStr(wsInput.Cells(r, "G").Value))
            amount = CCur(CDbl(wsInput.Cells(r, "D").Value) * CDbl(wsInput.Cells(r, "F").Value))
            wsInvoice.Cells(outRow, "A").Value = outRow - 13
            wsInvoice.Cells(outRow, "B").Value = CStr(wsInput.Cells(r, "C").Value) & IIf(taxRate = 0.08, " ※", "")
            wsInvoice.Cells(outRow, "C").Value = CDbl(wsInput.Cells(r, "D").Value)
            wsInvoice.Cells(outRow, "D").Value = wsInput.Cells(r, "E").Value
            wsInvoice.Cells(outRow, "E").Value = CDbl(wsInput.Cells(r, "F").Value)
            wsInvoice.Cells(outRow, "F").Value = TaxLabel(taxRate)
            wsInvoice.Cells(outRow, "G").Value = amount
            If taxRate = 0.08 Then wsInvoice.Cells(outRow, "H").Value = "軽減税率対象"
            outRow = outRow + 1
        End If
    Next r

    If outRow = 14 Then outRow = 15
    wsInvoice.Range("A13:H" & outRow - 1).Borders.LineStyle = xlContinuous
    wsInvoice.Range("C14:C" & outRow - 1 & ",E14:G" & outRow - 1).NumberFormatLocal = "#,##0"

    summaryStart = outRow + 2
    wsInvoice.Range("A" & summaryStart).Value = "税率ごとの区分"
    wsInvoice.Range("A" & summaryStart).Font.Bold = True
    wsInvoice.Range("A" & summaryStart + 1 & ":D" & summaryStart + 1).Value = Array("適用税率", "税抜対価の額", "消費税額", "税込合計")
    ApplyHeaderStyle wsInvoice.Range("A" & summaryStart + 1 & ":D" & summaryStart + 1)

    outRow = summaryStart + 2
    If base10 > 0 Then
        wsInvoice.Range("A" & outRow & ":D" & outRow).Value = Array("標準10%", base10, tax10, base10 + tax10)
        outRow = outRow + 1
    End If
    If base8 > 0 Then
        wsInvoice.Range("A" & outRow & ":D" & outRow).Value = Array("軽減8%", base8, tax8, base8 + tax8)
        outRow = outRow + 1
    End If
    wsInvoice.Range("A" & summaryStart + 1 & ":D" & outRow - 1).Borders.LineStyle = xlContinuous
    wsInvoice.Range("B" & summaryStart + 2 & ":D" & outRow - 1).NumberFormatLocal = "¥#,##0"

    wsInvoice.Range("F" & summaryStart + 1).Value = "税抜合計"
    wsInvoice.Range("G" & summaryStart + 1).Value = base10 + base8
    wsInvoice.Range("F" & summaryStart + 2).Value = "消費税合計"
    wsInvoice.Range("G" & summaryStart + 2).Value = tax10 + tax8
    wsInvoice.Range("F" & summaryStart + 3).Value = "合計"
    wsInvoice.Range("G" & summaryStart + 3).Value = totalAmount
    wsInvoice.Range("F" & summaryStart + 1 & ":G" & summaryStart + 3).Borders.LineStyle = xlContinuous
    wsInvoice.Range("F" & summaryStart + 1 & ":F" & summaryStart + 3).Interior.Color = ColorFromHex("#E8EEF7")
    wsInvoice.Range("F" & summaryStart + 1 & ":F" & summaryStart + 3).Font.Bold = True
    wsInvoice.Range("G" & summaryStart + 1 & ":G" & summaryStart + 3).NumberFormatLocal = "¥#,##0"
    wsInvoice.Range("G" & summaryStart + 3).Font.Bold = True

    outRow = outRow + 1
    If hasReduced Then
        wsInvoice.Range("A" & outRow).Value = "※は軽減税率対象"
        outRow = outRow + 1
    End If
    wsInvoice.Range("A" & outRow).Value = "消費税額は税率ごとの税抜合計に税率を掛け、税率ごとに1回だけ端数処理しています。（丸め方式：" & roundingMethod & "）"
    wsInvoice.Range("A" & outRow & ":H" & outRow).Merge
    wsInvoice.Range("A" & outRow).WrapText = True

    StoreInvoiceTotals wsInvoice, base10, tax10, base8, tax8, base10 + base8, totalAmount
    InsertStampImage wsInvoice, stampPath

    With wsInvoice.PageSetup
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .LeftMargin = Application.CentimetersToPoints(1.5)
        .RightMargin = Application.CentimetersToPoints(1.5)
        .TopMargin = Application.CentimetersToPoints(1.5)
        .BottomMargin = Application.CentimetersToPoints(1.5)
        .PrintArea = "$A$1:$H$" & Application.Max(outRow + 1, summaryStart + 5)
    End With
End Sub

Private Sub StoreInvoiceTotals(ByVal ws As Worksheet, ByVal base10 As Currency, ByVal tax10 As Currency, ByVal base8 As Currency, ByVal tax8 As Currency, ByVal subtotal As Currency, ByVal totalAmount As Currency)
    ws.Range("J1:K6").ClearContents
    ws.Range("J1:K1").Value = Array("税抜10%", base10)
    ws.Range("J2:K2").Value = Array("消費税10%", tax10)
    ws.Range("J3:K3").Value = Array("税抜8%", base8)
    ws.Range("J4:K4").Value = Array("消費税8%", tax8)
    ws.Range("J5:K5").Value = Array("税抜合計", subtotal)
    ws.Range("J6:K6").Value = Array("合計金額", totalAmount)
    ws.Columns("J:K").Hidden = True
End Sub

Private Sub InsertStampImage(ByVal ws As Worksheet, ByVal stampPath As String)
    Dim shp As Shape

    If Len(Trim$(stampPath)) = 0 Then Exit Sub
    If Dir(stampPath) = "" Then Exit Sub

    Set shp = ws.Shapes.AddPicture(stampPath, msoFalse, msoTrue, ws.Range("G7").Left, ws.Range("G7").Top, 80, 80)
    shp.Name = "stamp_image"
End Sub

Private Sub AppendOrUpdateHistory(ByVal invoiceNo As String)
    Dim wsHistory As Worksheet
    Dim wsInput As Worksheet
    Dim wsInvoice As Worksheet
    Dim rowNum As Long

    Set wsHistory = ThisWorkbook.Worksheets(SHEET_HISTORY)
    Set wsInput = ThisWorkbook.Worksheets(SHEET_INPUT)
    Set wsInvoice = ThisWorkbook.Worksheets(SHEET_INVOICE)

    rowNum = FindRowByKey(wsHistory, 1, invoiceNo, 2)
    If rowNum = 0 Then rowNum = Application.Max(2, wsHistory.Cells(wsHistory.Rows.Count, "A").End(xlUp).Row + 1)

    wsHistory.Cells(rowNum, "A").Value = invoiceNo
    wsHistory.Cells(rowNum, "B").Value = wsInput.Range("B6").Value
    wsHistory.Cells(rowNum, "C").Value = GetCustomerNameForInput()
    wsHistory.Cells(rowNum, "D").Value = CDate(wsInput.Range("B4").Value)
    wsHistory.Cells(rowNum, "E").Value = CDate(wsInput.Range("B5").Value)
    wsHistory.Cells(rowNum, "F").Value = wsInvoice.Range("K1").Value
    wsHistory.Cells(rowNum, "G").Value = wsInvoice.Range("K2").Value
    wsHistory.Cells(rowNum, "H").Value = wsInvoice.Range("K3").Value
    wsHistory.Cells(rowNum, "I").Value = wsInvoice.Range("K4").Value
    wsHistory.Cells(rowNum, "J").Value = wsInvoice.Range("K6").Value
    If Len(Trim$(CStr(wsHistory.Cells(rowNum, "K").Value))) = 0 Then wsHistory.Cells(rowNum, "K").Value = "未入金"

    ResizeTable wsHistory, "tblInvoiceHistory", "A1:L" & Application.Max(2, LastDataRow(wsHistory, 1, 2))
End Sub

Private Sub PrepareNextInvoiceNumber(ByVal currentInvoiceNo As String)
    Dim wsCompany As Worksheet
    Set wsCompany = ThisWorkbook.Worksheets(SHEET_COMPANY)

    If CStr(wsCompany.Range("B11").Value) = currentInvoiceNo Then
        wsCompany.Range("B11").Value = IncrementInvoiceNumber(currentInvoiceNo)
    End If
End Sub

Private Function IncrementInvoiceNumber(ByVal invoiceNo As String) As String
    Dim pos As Long
    Dim prefix As String
    Dim suffix As String
    Dim width As Long

    pos = InStrRev(invoiceNo, "-")
    If pos > 0 Then
        prefix = Left$(invoiceNo, pos)
        suffix = Mid$(invoiceNo, pos + 1)
        If IsNumeric(suffix) Then
            width = Len(suffix)
            IncrementInvoiceNumber = prefix & Format(CLng(suffix) + 1, String$(width, "0"))
            Exit Function
        End If
    End If

    IncrementInvoiceNumber = "INV-" & Format(Date, "yyyymm") & "-001"
End Function

Public Function ExportInvoicePdfFile(Optional ByVal silent As Boolean = False) As String
    Dim wsInvoice As Worksheet
    Dim wsCompany As Worksheet
    Dim folderPath As String
    Dim invoiceNo As String
    Dim customerName As String
    Dim pdfPath As String

    On Error GoTo ErrHandler

    Set wsInvoice = ThisWorkbook.Worksheets(SHEET_INVOICE)
    Set wsCompany = ThisWorkbook.Worksheets(SHEET_COMPANY)

    If wsInvoice.Range("A1").Value <> "請求書" Then
        If silent Then Err.Raise vbObjectError + 1100, "ExportInvoicePdfFile", "請求書がまだ作成されていません。"
        MsgBox "先に「請求書を作成」を実行してください。", vbExclamation, "PDF出力"
        Exit Function
    End If

    folderPath = CStr(wsCompany.Range("B10").Value)
    If Len(Trim$(folderPath)) = 0 Then folderPath = ThisWorkbook.Path & "\PDF"
    EnsureFolderExists folderPath

    invoiceNo = CStr(wsInvoice.Range("B3").Value)
    customerName = SanitizeFileName(CStr(ThisWorkbook.Worksheets(SHEET_INPUT).Range("C6").Value))
    pdfPath = folderPath & "\請求書_" & customerName & "_" & SanitizeFileName(invoiceNo) & ".pdf"

    wsInvoice.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard, IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    UpdateHistoryPdfPath invoiceNo, pdfPath
    AppendLog "PDF出力", invoiceNo, GetCustomerNameForInput(), wsInvoice.Range("K6").Value

    ExportInvoicePdfFile = pdfPath
    Exit Function

ErrHandler:
    If silent Then
        Err.Raise Err.Number, Err.Source, Err.Description
    Else
        MsgBox "PDF出力中にエラーが発生しました。" & vbCrLf & Err.Description, vbCritical, "エラー"
    End If
End Function

Public Sub ExportInvoicePdf(Optional ByVal silent As Boolean = False)
    Dim pdfPath As String
    pdfPath = ExportInvoicePdfFile(silent)
    If Len(pdfPath) > 0 And Not silent Then MsgBox "PDFを出力しました。" & vbCrLf & pdfPath, vbInformation, "PDF出力"
End Sub

Private Sub UpdateHistoryPdfPath(ByVal invoiceNo As String, ByVal pdfPath As String)
    Dim ws As Worksheet
    Dim rowNum As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_HISTORY)
    rowNum = FindRowByKey(ws, 1, invoiceNo, 2)
    If rowNum > 0 Then ws.Cells(rowNum, "L").Value = pdfPath
End Sub

Public Sub CreateOutlookDraft()
    Dim pdfPath As String
    Dim outlookApp As Object
    Dim mailItem As Object

    On Error GoTo ErrHandler

    pdfPath = ExportInvoicePdfFile(True)
    Set outlookApp = CreateObject("Outlook.Application")
    Set mailItem = outlookApp.CreateItem(0)

    With mailItem
        .Subject = "請求書送付のご案内"
        .Body = GetCustomerNameForInput() & vbCrLf & vbCrLf & "いつもお世話になっております。" & vbCrLf & "請求書を添付いたします。ご確認のほどよろしくお願いいたします。" & vbCrLf
        .Attachments.Add pdfPath
        .Display
    End With
    Exit Sub

ErrHandler:
    MsgBox "Outlookの下書き作成中にエラーが発生しました。" & vbCrLf & "Outlookが利用できない環境では、この機能は使用できません。" & vbCrLf & Err.Description, vbExclamation, "メール下書き"
End Sub

Public Sub AddOrEditCustomer()
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim customerId As String
    Dim customerName As String
    Dim honorific As String
    Dim address As String
    Dim contact As String

    Set ws = ThisWorkbook.Worksheets(SHEET_CUSTOMERS)
    customerId = Trim$(InputBox("顧客IDを入力してください。既存IDの場合は編集します。", "顧客追加/編集"))
    If Len(customerId) = 0 Then Exit Sub

    rowNum = FindRowByKey(ws, 1, customerId, 2)
    If rowNum = 0 Then rowNum = Application.Max(2, ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1)

    customerName = InputBox("顧客名", "顧客追加/編集", CStr(ws.Cells(rowNum, "B").Value))
    If Len(Trim$(customerName)) = 0 Then
        MsgBox "顧客名は必須です。", vbExclamation, "顧客追加/編集"
        Exit Sub
    End If
    honorific = InputBox("敬称（例：御中、様）", "顧客追加/編集", IIf(Len(CStr(ws.Cells(rowNum, "C").Value)) = 0, "御中", CStr(ws.Cells(rowNum, "C").Value)))
    address = InputBox("住所", "顧客追加/編集", CStr(ws.Cells(rowNum, "D").Value))
    contact = InputBox("担当者", "顧客追加/編集", CStr(ws.Cells(rowNum, "E").Value))

    ws.Cells(rowNum, "A").Value = customerId
    ws.Cells(rowNum, "B").Value = customerName
    ws.Cells(rowNum, "C").Value = honorific
    ws.Cells(rowNum, "D").Value = address
    ws.Cells(rowNum, "E").Value = contact
    ResizeTable ws, "tblCustomers", "A1:E" & LastDataRow(ws, 1, 2)
    SetupNamedRanges
    MsgBox "顧客マスタを更新しました。", vbInformation, "顧客追加/編集"
End Sub

Public Sub AddOrEditItem()
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim itemId As String
    Dim itemName As String
    Dim unitPriceText As String
    Dim taxCategory As String
    Dim unitName As String

    Set ws = ThisWorkbook.Worksheets(SHEET_ITEMS)
    itemId = Trim$(InputBox("品目IDを入力してください。既存IDの場合は編集します。", "品目追加/編集"))
    If Len(itemId) = 0 Then Exit Sub

    rowNum = FindRowByKey(ws, 1, itemId, 2)
    If rowNum = 0 Then rowNum = Application.Max(2, ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1)

    itemName = InputBox("品名", "品目追加/編集", CStr(ws.Cells(rowNum, "B").Value))
    If Len(Trim$(itemName)) = 0 Then
        MsgBox "品名は必須です。", vbExclamation, "品目追加/編集"
        Exit Sub
    End If

    unitPriceText = InputBox("単価", "品目追加/編集", IIf(Len(CStr(ws.Cells(rowNum, "C").Value)) = 0, "0", CStr(ws.Cells(rowNum, "C").Value)))
    If Not IsNumeric(unitPriceText) Then
        MsgBox "単価は数値で入力してください。", vbExclamation, "品目追加/編集"
        Exit Sub
    End If

    taxCategory = InputBox("税区分（標準10% または 軽減8%）", "品目追加/編集", IIf(Len(CStr(ws.Cells(rowNum, "D").Value)) = 0, "標準10%", CStr(ws.Cells(rowNum, "D").Value)))
    If TaxCategoryToRate(taxCategory) < 0 Then
        MsgBox "税区分は「標準10%」または「軽減8%」で入力してください。", vbExclamation, "品目追加/編集"
        Exit Sub
    End If

    unitName = InputBox("単位", "品目追加/編集", CStr(ws.Cells(rowNum, "E").Value))

    ws.Cells(rowNum, "A").Value = itemId
    ws.Cells(rowNum, "B").Value = itemName
    ws.Cells(rowNum, "C").Value = CDbl(unitPriceText)
    ws.Cells(rowNum, "D").Value = TaxLabel(TaxCategoryToRate(taxCategory))
    ws.Cells(rowNum, "E").Value = unitName
    ResizeTable ws, "tblItems", "A1:E" & LastDataRow(ws, 1, 2)
    SetupNamedRanges
    MsgBox "品目マスタを更新しました。", vbInformation, "品目追加/編集"
End Sub

Public Sub EditCompanyInfo()
    Dim ws As Worksheet
    Dim companyName As String
    Dim address As String
    Dim registrationNo As String
    Dim bankInfo As String
    Dim stampPath As String
    Dim roundingMethod As String
    Dim pdfFolder As String

    Set ws = ThisWorkbook.Worksheets(SHEET_COMPANY)

    companyName = InputBox("会社名", "自社情報編集", CStr(ws.Range("B3").Value))
    If Len(Trim$(companyName)) = 0 Then Exit Sub
    address = InputBox("住所", "自社情報編集", CStr(ws.Range("B4").Value))
    registrationNo = InputBox("登録番号（T+13桁）", "自社情報編集", CStr(ws.Range("B5").Value))
    If Not IsValidRegistrationNumber(registrationNo) Then
        MsgBox "登録番号は T + 13桁の半角数字で入力してください。", vbExclamation, "自社情報編集"
        Exit Sub
    End If
    bankInfo = InputBox("振込先", "自社情報編集", CStr(ws.Range("B6").Value))
    stampPath = InputBox("印影画像パス（任意）", "自社情報編集", CStr(ws.Range("B7").Value))
    roundingMethod = InputBox("丸め方式（切り捨て、四捨五入、切り上げ）", "自社情報編集", CStr(ws.Range("B9").Value))
    If Not IsValidRoundingMethod(roundingMethod) Then
        MsgBox "丸め方式は「切り捨て」「四捨五入」「切り上げ」のいずれかを入力してください。", vbExclamation, "自社情報編集"
        Exit Sub
    End If
    pdfFolder = InputBox("PDF出力先フォルダ", "自社情報編集", CStr(ws.Range("B10").Value))

    ws.Range("B3").Value = companyName
    ws.Range("B4").Value = address
    ws.Range("B5").Value = registrationNo
    ws.Range("B6").Value = bankInfo
    ws.Range("B7").Value = stampPath
    ws.Range("B9").Value = roundingMethod
    ws.Range("B10").Value = pdfFolder
    MsgBox "自社情報を更新しました。", vbInformation, "自社情報編集"
End Sub

Public Sub RunTaxCalculationSelfTest(Optional ByVal silent As Boolean = False)
    Dim message As String
    Dim groupedTax As Currency

    message = ""
    If ApplyTaxRounding(1333 * 0.1, "切り捨て") <> 133 Then AddIssue message, "10% 切り捨ての税額が不正です。"
    If ApplyTaxRounding(1333 * 0.1, "四捨五入") <> 133 Then AddIssue message, "10% 四捨五入の税額が不正です。"
    If ApplyTaxRounding(1333 * 0.1, "切り上げ") <> 134 Then AddIssue message, "10% 切り上げの税額が不正です。"
    If ApplyTaxRounding(1333 * 0.08, "切り捨て") <> 106 Then AddIssue message, "8% 切り捨ての税額が不正です。"
    If ApplyTaxRounding(1333 * 0.08, "四捨五入") <> 107 Then AddIssue message, "8% 四捨五入の税額が不正です。"
    If ApplyTaxRounding(1333 * 0.08, "切り上げ") <> 107 Then AddIssue message, "8% 切り上げの税額が不正です。"

    groupedTax = ApplyTaxRounding((5 + 5) * 0.1, "切り捨て")
    If groupedTax <> 1 Then AddIssue message, "税率ごとに合算してから丸めるテストが不正です。"

    If Len(message) > 0 Then
        If silent Then Err.Raise vbObjectError + 1200, "RunTaxCalculationSelfTest", message
        MsgBox message, vbCritical, "税計算QA"
    Else
        If Not silent Then MsgBox "税計算QAは正常です。税率ごとに1回だけ丸める前提で検証しました。", vbInformation, "税計算QA"
    End If
End Sub

Private Function ApplyTaxRounding(ByVal rawTax As Double, ByVal roundingMethod As String) As Currency
    Select Case roundingMethod
        Case "四捨五入"
            ApplyTaxRounding = CCur(WorksheetFunction.Round(rawTax, 0))
        Case "切り上げ"
            ApplyTaxRounding = CCur(WorksheetFunction.RoundUp(rawTax, 0))
        Case Else
            ApplyTaxRounding = CCur(WorksheetFunction.RoundDown(rawTax, 0))
    End Select
End Function

Private Function TaxCategoryToRate(ByVal taxCategory As String) As Double
    taxCategory = Trim$(taxCategory)
    If InStr(taxCategory, "10") > 0 Or taxCategory = "標準" Then
        TaxCategoryToRate = 0.1
    ElseIf InStr(taxCategory, "8") > 0 Or taxCategory = "軽減" Then
        TaxCategoryToRate = 0.08
    Else
        TaxCategoryToRate = -1
    End If
End Function

Private Function TaxLabel(ByVal taxRate As Double) As String
    If Abs(taxRate - 0.08) < 0.0001 Then
        TaxLabel = "軽減8%"
    Else
        TaxLabel = "標準10%"
    End If
End Function

Private Function IsValidRoundingMethod(ByVal roundingMethod As String) As Boolean
    IsValidRoundingMethod = (roundingMethod = "切り捨て" Or roundingMethod = "四捨五入" Or roundingMethod = "切り上げ")
End Function

Private Function IsValidRegistrationNumber(ByVal registrationNo As String) As Boolean
    Dim i As Long
    registrationNo = Trim$(registrationNo)

    If Len(registrationNo) <> 14 Then Exit Function
    If Left$(registrationNo, 1) <> "T" Then Exit Function

    For i = 2 To 14
        If Mid$(registrationNo, i, 1) < "0" Or Mid$(registrationNo, i, 1) > "9" Then Exit Function
    Next i

    IsValidRegistrationNumber = True
End Function

Private Function GetCustomerNameForInput() As String
    Dim wsInput As Worksheet
    Dim customerId As String
    Dim foundRow As Long

    Set wsInput = ThisWorkbook.Worksheets(SHEET_INPUT)
    customerId = CStr(wsInput.Range("B6").Value)

    If Len(customerId) > 0 Then
        foundRow = FindRowByKey(ThisWorkbook.Worksheets(SHEET_CUSTOMERS), 1, customerId, 2)
        If foundRow > 0 Then
            GetCustomerNameForInput = CStr(ThisWorkbook.Worksheets(SHEET_CUSTOMERS).Cells(foundRow, "B").Value) & " " & CStr(ThisWorkbook.Worksheets(SHEET_CUSTOMERS).Cells(foundRow, "C").Value)
            Exit Function
        End If
    End If

    GetCustomerNameForInput = CStr(wsInput.Range("C6").Value)
End Function

Private Sub AppendLog(ByVal actionName As String, ByVal invoiceNo As String, ByVal customerName As String, ByVal totalAmount As Currency)
    Dim ws As Worksheet
    Dim rowNum As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_LOG)
    rowNum = Application.Max(2, ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1)
    ws.Cells(rowNum, "A").Value = Now
    ws.Cells(rowNum, "B").Value = actionName
    ws.Cells(rowNum, "C").Value = invoiceNo
    ws.Cells(rowNum, "D").Value = customerName
    ws.Cells(rowNum, "E").Value = totalAmount
    ws.Cells(rowNum, "F").Value = ThisWorkbook.Worksheets(SHEET_COMPANY).Range("B9").Value
    ResizeTable ws, "tblProcessLog", "A1:F" & Application.Max(2, LastDataRow(ws, 1, 2))
End Sub

Private Function FindRowByKey(ByVal ws As Worksheet, ByVal keyColumn As Long, ByVal keyValue As String, ByVal firstDataRow As Long) As Long
    Dim lastRow As Long
    Dim r As Long

    keyValue = Trim$(keyValue)
    If Len(keyValue) = 0 Then Exit Function

    lastRow = ws.Cells(ws.Rows.Count, keyColumn).End(xlUp).Row
    For r = firstDataRow To lastRow
        If Trim$(CStr(ws.Cells(r, keyColumn).Value)) = keyValue Then
            FindRowByKey = r
            Exit Function
        End If
    Next r
End Function

Private Function LastDataRow(ByVal ws As Worksheet, ByVal keyColumn As Long, ByVal firstDataRow As Long) As Long
    LastDataRow = ws.Cells(ws.Rows.Count, keyColumn).End(xlUp).Row
    If LastDataRow < firstDataRow Then LastDataRow = firstDataRow
End Function

Private Sub ResizeTable(ByVal ws As Worksheet, ByVal tableName As String, ByVal addressText As String)
    Dim lo As ListObject
    On Error Resume Next
    Set lo = ws.ListObjects(tableName)
    On Error GoTo 0

    If lo Is Nothing Then
        Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range(addressText), , xlYes)
        lo.Name = tableName
        lo.TableStyle = "TableStyleMedium2"
    Else
        lo.Resize ws.Range(addressText)
    End If
End Sub

Private Sub SetValidationList(ByVal targetRange As Range, ByVal listFormula As String)
    With targetRange.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=listFormula
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowError = True
    End With
End Sub

Private Sub EnsureFolderExists(ByVal folderPath As String)
    Dim fso As Object
    Dim parentPath As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(folderPath) Then Exit Sub

    parentPath = fso.GetParentFolderName(folderPath)
    If Len(parentPath) > 0 And Not fso.FolderExists(parentPath) Then EnsureFolderExists parentPath
    fso.CreateFolder folderPath
End Sub

Private Function SanitizeFileName(ByVal valueText As String) As String
    Dim invalidChars As Variant
    Dim i As Long

    invalidChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    SanitizeFileName = Trim$(valueText)
    For i = LBound(invalidChars) To UBound(invalidChars)
        SanitizeFileName = Replace(SanitizeFileName, CStr(invalidChars(i)), "_")
    Next i
    If Len(SanitizeFileName) = 0 Then SanitizeFileName = "未設定"
End Function

Private Sub DeleteAllShapes(ByVal ws As Worksheet)
    Dim i As Long
    For i = ws.Shapes.Count To 1 Step -1
        ws.Shapes(i).Delete
    Next i
End Sub

Private Sub DeleteButtonShapes(ByVal ws As Worksheet)
    Dim i As Long
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, 4) = "btn_" Then ws.Shapes(i).Delete
    Next i
End Sub

Private Sub AddButton(ByVal ws As Worksheet, ByVal shapeName As String, ByVal caption As String, ByVal macroName As String, ByVal leftPos As Double, ByVal topPos As Double, ByVal widthVal As Double, ByVal heightVal As Double, ByVal fillHex As String)
    Dim shp As Shape

    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos, topPos, widthVal, heightVal)
    shp.Name = shapeName
    shp.OnAction = macroName
    shp.Fill.ForeColor.RGB = ColorFromHex(fillHex)
    shp.Line.Visible = msoFalse
    shp.TextFrame.Characters.Text = caption
    shp.TextFrame.HorizontalAlignment = xlHAlignCenter
    shp.TextFrame.VerticalAlignment = xlVAlignCenter
    shp.TextFrame.Characters.Font.Color = vbWhite
    shp.TextFrame.Characters.Font.Bold = True
    shp.TextFrame.Characters.Font.Size = 10
End Sub

Private Sub ApplyTitleStyle(ByVal rng As Range)
    rng.Interior.Color = ColorFromHex("#1F2937")
    rng.Font.Color = vbWhite
    rng.Font.Bold = True
    rng.Font.Size = 14
    rng.HorizontalAlignment = xlCenter
    rng.VerticalAlignment = xlCenter
End Sub

Private Sub ApplyHeaderStyle(ByVal rng As Range)
    rng.Interior.Color = ColorFromHex("#334155")
    rng.Font.Color = vbWhite
    rng.Font.Bold = True
    rng.HorizontalAlignment = xlCenter
    rng.VerticalAlignment = xlCenter
    rng.Borders.LineStyle = xlContinuous
End Sub

Private Function ColorFromHex(ByVal hexColor As String) As Long
    hexColor = Replace(hexColor, "#", "")
    ColorFromHex = RGB(CInt("&H" & Mid$(hexColor, 1, 2)), CInt("&H" & Mid$(hexColor, 3, 2)), CInt("&H" & Mid$(hexColor, 5, 2)))
End Function
