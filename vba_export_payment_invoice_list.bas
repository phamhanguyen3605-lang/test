Attribute VB_Name = "modExportPaymentInvoiceList"
Option Explicit

' ================== TEMPLATE CONFIGURATION ==================
' NOTE:
' - Replace BASE_OUTPUT_PATH and DEFAULT_FILE_SUFFIX with your values.
' - Ensure sheet/headers match your workbook.
Private Const BASE_OUTPUT_PATH As String = "C:\Users\Downloads\sent"
Private Const DEFAULT_FILE_SUFFIX As String = "Payment invoice list"

' Header names (exactly as displayed in row 1)
Private Const HDR_STATUS As String = "Status (Client to pay/On-hold)"
Private Const HDR_SENT As String = "Sent to Client (Payment)"
Private Const HDR_ACCOUNT As String = "Account"

' Main entry point
Public Sub ExportPaymentInvoiceByAccount()
    Dim ws As Worksheet
    Dim headerRow As Long
    Dim colStatus As Long, colSent As Long, colAccount As Long
    Dim lastRow As Long
    Dim dataRange As Range
    Dim accountDataRange As Range

    Set ws = ActiveSheet            ' or ThisWorkbook.Worksheets("YourSheetName")
    headerRow = 1

    colStatus = GetHeaderColumn(ws, HDR_STATUS, headerRow)
    colSent = GetHeaderColumn(ws, HDR_SENT, headerRow)
    colAccount = GetHeaderColumn(ws, HDR_ACCOUNT, headerRow)

    If colStatus = 0 Or colSent = 0 Or colAccount = 0 Then
        MsgBox "Không tìm thấy một trong các cột bắt buộc (Status/Sent to Client/Account).", vbCritical
        Exit Sub
    End If

    lastRow = GetLastDataRow(ws)
    If lastRow <= headerRow Then
        MsgBox "Không có dữ liệu để xử lý.", vbInformation
        Exit Sub
    End If

    Set dataRange = ws.Range("A" & headerRow).CurrentRegion

    ' Clear existing filters and apply step 1 filter
    If ws.AutoFilterMode Then
        If ws.FilterMode Then ws.ShowAllData
    End If

    dataRange.AutoFilter Field:=colStatus - dataRange.Column + 1, Criteria1:="Ok to pay"
    dataRange.AutoFilter Field:=colSent - dataRange.Column + 1, Criteria1:="=" ' Blank only

    ' Build account list from visible rows after step 1 filter
    Set accountDataRange = ws.Range(ws.Cells(headerRow + 1, colAccount), ws.Cells(lastRow, colAccount))
    Dim accountDict As Object
    Set accountDict = CreateObject("Scripting.Dictionary")

    Dim c As Range, acc As String
    On Error Resume Next
    For Each c In accountDataRange.SpecialCells(xlCellTypeVisible)
        acc = Trim(CStr(c.Value))
        If Len(acc) > 0 Then
            If Not accountDict.Exists(acc) Then accountDict.Add acc, 1
        End If
    Next c
    On Error GoTo 0

    If accountDict.Count = 0 Then
        MsgBox "Không có Account phù hợp điều kiện lọc.", vbInformation
        ResetFilter ws
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Dim key As Variant
    For Each key In accountDict.Keys
        ExportOneAccount ws, dataRange, colAccount, CStr(key), headerRow
    Next key

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    ResetFilter ws
    MsgBox "Hoàn tất export " & accountDict.Count & " account(s).", vbInformation
End Sub

Private Sub ExportOneAccount(ByVal ws As Worksheet, ByVal dataRange As Range, _
                             ByVal colAccount As Long, ByVal accountName As String, _
                             ByVal headerRow As Long)
    Dim wbNew As Workbook
    Dim wsNew As Worksheet
    Dim exportRange As Range

    ' Step 2: Filter by account
    dataRange.AutoFilter Field:=colAccount - dataRange.Column + 1, Criteria1:=accountName

    ' Step 3: Copy A:H visible rows only (including header)
    On Error Resume Next
    Set exportRange = Union(ws.Range("A" & headerRow & ":H" & headerRow), _
                            ws.Range("A" & (headerRow + 1) & ":H" & ws.Cells(ws.Rows.Count, "H").End(xlUp).Row) _
                            .SpecialCells(xlCellTypeVisible))
    On Error GoTo 0

    If exportRange Is Nothing Then
        Exit Sub
    End If

    Set wbNew = Workbooks.Add(xlWBATWorksheet)
    Set wsNew = wbNew.Worksheets(1)
    wsNew.Name = "PaymentList"

    exportRange.Copy Destination:=wsNew.Range("A1")
    wsNew.Columns("A:H").EntireColumn.AutoFit

    SaveWorkbookByAccount wbNew, accountName

    wbNew.Close SaveChanges:=False
End Sub

Private Sub SaveWorkbookByAccount(ByVal wb As Workbook, ByVal accountName As String)
    Dim dt As Date
    Dim yearPart As String, yearMonthPart As String, datePart As String
    Dim dirPath As String, fileName As String, fullPath As String

    dt = Date
    yearPart = Format(dt, "yyyy")
    yearMonthPart = Format(dt, "yyyymm")
    datePart = Format(dt, "yyyymmdd")

    ' Path pattern:
    ' [Base]\[Account]\[Year]\[YearMonth]\[Date]_[Account]_[Suffix].xlsx
    dirPath = BASE_OUTPUT_PATH & "\" & CleanPathPart(accountName) & "\" & yearPart & "\" & yearMonthPart
    EnsureFolderExists dirPath

    fileName = datePart & "_" & CleanPathPart(accountName) & "_" & DEFAULT_FILE_SUFFIX & ".xlsx"
    fullPath = dirPath & "\" & fileName

    wb.SaveAs Filename:=fullPath, FileFormat:=xlOpenXMLWorkbook
End Sub

Private Function GetHeaderColumn(ByVal ws As Worksheet, ByVal headerText As String, _
                                 ByVal headerRow As Long) As Long
    Dim lastCol As Long, i As Long
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    For i = 1 To lastCol
        If Trim(CStr(ws.Cells(headerRow, i).Value)) = headerText Then
            GetHeaderColumn = i
            Exit Function
        End If
    Next i

    GetHeaderColumn = 0
End Function

Private Function GetLastDataRow(ByVal ws As Worksheet) As Long
    Dim lastCell As Range
    Set lastCell = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)

    If lastCell Is Nothing Then
        GetLastDataRow = 1
    Else
        GetLastDataRow = lastCell.Row
    End If
End Function

Private Sub EnsureFolderExists(ByVal fullPath As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FolderExists(fullPath) Then
        CreateFoldersRecursive fullPath
    End If
End Sub

Private Sub CreateFoldersRecursive(ByVal fullPath As String)
    Dim parts() As String
    Dim buildPath As String
    Dim i As Long

    parts = Split(fullPath, "\")

    If InStr(parts(0), ":") > 0 Then
        buildPath = parts(0) & "\"
        i = 1
    Else
        buildPath = ""
        i = 0
    End If

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    For i = i To UBound(parts)
        If Len(parts(i)) > 0 Then
            If Right(buildPath, 1) <> "\" Then buildPath = buildPath & "\"
            buildPath = buildPath & parts(i)

            If Not fso.FolderExists(buildPath) Then
                fso.CreateFolder buildPath
            End If
        End If
    Next i
End Sub

Private Function CleanPathPart(ByVal textValue As String) As String
    Dim badChars As Variant
    Dim ch As Variant

    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    CleanPathPart = Trim(textValue)

    For Each ch In badChars
        CleanPathPart = Replace(CleanPathPart, CStr(ch), "_")
    Next ch
End Function

Private Sub ResetFilter(ByVal ws As Worksheet)
    On Error Resume Next
    If ws.FilterMode Then ws.ShowAllData
    On Error GoTo 0
End Sub
