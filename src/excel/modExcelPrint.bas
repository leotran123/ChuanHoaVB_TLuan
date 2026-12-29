Attribute VB_Name = "modExcelPrint"
Option Explicit

' Chuan hoa trang in A4 cho bang bieu Excel (phu luc, bieu thong ke...).
' - Chong che mat chu: bat xuong dong cho o chu trong bang, gian hang, ke ca o gop.
' - Noi cot so dang hien ####. Hang, cot dang an giu nguyen an.
' - Chon A4 doc/ngang theo do rong bang (giu kho ngang neu nguoi dung da chon).
' - Vua 1 trang theo chieu ngang, lap dong tieu de bang, keo phan chu ky ve chung trang.
' - danh so "Trang x/y" khi tu 2 trang; canh bao chu in ra qua nho, chu bi cat o mep giay.
' - Trang tinh dang mo (NormalizePrint) hoac moi trang tinh trong tep (NormalizeAllSheets).
' - Hoan tac bang nut Hoan tac hoac Ctrl+Z ngay sau do (trong phien Excel hien tai); loi giua chung thi
'   trang tinh dang lam duoc tra lai nhu cu.

Private Const MARGIN_LEFT_CM As Double = 2
Private Const MARGIN_RIGHT_CM As Double = 1.5
Private Const MARGIN_TOP_CM As Double = 1.5
Private Const MARGIN_BOTTOM_CM As Double = 1.5
Private Const MIN_PRINT_PT As Double = 8
Private Const A4_SHORT_PT As Double = 595.28
Private Const A4_LONG_PT As Double = 841.89
Private Const FOOTER_TEXT As String = "Trang &P/&N"
' Chuan hoa moi trang tinh: bo qua trang dai hon (du lieu tho, khong phai bieu de in)
Private Const MAX_ROWS_ALL As Long = 20000
' So dong liet ke toi da o moi phan cua bao cao (hop thong bao khong cuon duoc)
Private Const MAX_LINES As Long = 14

' Trang thai cua mot trang tinh truoc khi chuan hoa (de hoan tac)
Private Type TSheetState
    ws As Worksheet
    lastRow As Long
    lastCol As Long
    dataRow As Long          ' dong, cot cuoi co du lieu luc chuan hoa: khac luc hoan tac la bang da them bot
    dataCol As Long
    colW() As Double
    rowH() As Double
    wraps As Collection      ' dia chi vung duoc bat xuong dong
    joins As Collection      ' Array(dia chi vung duoc gop, dinh dang cu tung o)
    aligns As Collection     ' "dia chi|canh le cu" tung o
    breaks As Collection     ' dong duoc chen ngat trang
    ps(1 To 15) As Variant
End Type

' Ket qua chuan hoa mot trang tinh (de lap bao cao)
Private Type TSheetResult
    orient As Long
    pages As Long
    headerRow As Long        ' dong tieu de duoc lap lai (0: khong lap)
    headerEnd As Long
    tables As Long           ' so bang ke khung co dong tieu de rieng
    wrapCount As Long
    sigMoved As Boolean
    numbered As Boolean
    joined As String         ' cac o chu dai duoc gop sang phai va xuong dong
    oldArea As String        ' vung in cu cua nguoi dung bi thay
    printPt As Double        ' co chu khi in ra
    scaleF As Double
    cutCell As String        ' cac o co chu dai qua mep giay
    noPrinter As Boolean     ' Excel khong nhan kho A4 (may chua cai may in)
End Type

' O chu go roi ngoai bang (khong gop, khong xuong dong), kem be rong chu khi viet tren mot dong
Private Type TText
    r As Long
    c As Long
    w As Double
    Done As Boolean          ' da gop o, xuong dong
End Type

' duong ke cua mot hang: duong doc (0 = mep trai cot 1) va so o co duong ngang tren, duoi
Private Type TLines
    nV As Long
    firstV As Long
    lastV As Long
    nT As Long
    nB As Long
End Type

' So o chu roi toi da duoc do be rong o mot trang tinh (do tung o cham)
Private Const MAX_MEASURE As Long = 400

Private mSt() As TSheetState
Private mCount As Long
Private mWrapCells As Collection
Private mBreaks As Collection
Private mAligns As Collection
Private mJoins As Collection
Private mWrapN As Long
Private mMeasured As Long
Private mCol1 As Long        ' cot dau, cot cuoi cua phan ke khung o dong tieu de bang
Private mCol2 As Long
Private mEvents As Boolean

Private Function XTitle() As String
    XTitle = U("Chu\u1EA9n h\u00F3a trang in")
End Function

' ============================================================ Nut bam

' Trang tinh dang mo
Public Sub NormalizePrint()
    Dim ws As Worksheet, res As TSheetResult, why As String, lastRow As Long, lastCol As Long
    If Not HasWorkbook() Then Exit Sub
    If TypeName(ActiveSheet) <> "Worksheet" Then
        msg U("H\u00E3y ch\u1ECDn m\u1ED9t trang t\u00EDnh (worksheet) c\u00F3 b\u1EA3ng c\u1EA7n in."), vbExclamation, XTitle()
        Exit Sub
    End If
    Set ws = ActiveSheet
    If ws.ProtectContents Then
        msg U("Trang t\u00EDnh \u0111ang b\u1ECB kh\u00F3a (Protect Sheet). H\u00E3y b\u1ECF kh\u00F3a r\u1ED3i chu\u1EA9n h\u00F3a l\u1EA1i."), vbExclamation, XTitle()
        Exit Sub
    End If
    If Not DataBounds(ws, lastRow, lastCol) Then
        msg U("Trang t\u00EDnh hi\u1EC7n t\u1EA1i ch\u01B0a c\u00F3 d\u1EEF li\u1EC7u."), vbExclamation, XTitle()
        Exit Sub
    End If

    mCount = 0
    BeginRun
    why = NormalizeSheet(ws, lastRow, lastCol, res)
    EndRun
    If Len(why) > 0 Then
        msg U("Kh\u00F4ng chu\u1EA9n h\u00F3a \u0111\u01B0\u1EE3c trang t\u00EDnh n\u00E0y (") & why & ")." & vbCrLf & U("Trang t\u00EDnh \u0111\u01B0\u1EE3c tr\u1EA3 l\u1EA1i nh\u01B0 c\u0169."), vbExclamation, XTitle()
        Exit Sub
    End If
    RegisterUndo
    msg SheetReport(res) & vbCrLf & vbCrLf & U("B\u1EA5m Ctrl+Z ho\u1EB7c n\u00FAt Ho\u00E0n t\u00E1c \u0111\u1EC3 tr\u1EA3 l\u1EA1i nh\u01B0 c\u0169."), vbInformation, XTitle()
End Sub

' Moi trang tinh dang hien trong tep. Trang an, trong, bi khoa, trang bieu do: bo qua va ghi vao bao cao.
Public Sub NormalizeAllSheets()
    Dim wb As Workbook, sh As Object, back As Object, ws As Worksheet, i As Long, n As Long
    Dim res As TSheetResult, why As String, lastRow As Long, lastCol As Long, note As String
    Dim Done As New Collection, skipped As New Collection, failed As New Collection, look As New Collection
    Dim nHidden As Long, s As String
    If Not HasWorkbook() Then Exit Sub
    Set wb = ActiveWorkbook
    Set back = wb.ActiveSheet
    n = wb.Sheets.Count

    mCount = 0
    BeginRun
    On Error GoTo Fail
    For i = 1 To n
        Set sh = wb.Sheets(i)
        Application.StatusBar = U("\u0110ang chu\u1EA9n h\u00F3a trang in ") & i & "/" & n & ": " & sh.name
        If sh.Visible <> xlSheetVisible Then
            nHidden = nHidden + 1
        ElseIf TypeName(sh) <> "Worksheet" Then
            skipped.Add sh.name & U(": trang bi\u1EC3u \u0111\u1ED3")
        Else
            Set ws = sh
            If ws.ProtectContents Then
                skipped.Add ws.name & U(": \u0111ang kh\u00F3a (Protect Sheet)")
            ElseIf Not DataBounds(ws, lastRow, lastCol) Then
                skipped.Add ws.name & U(": tr\u1ED1ng")
            ElseIf lastRow > MAX_ROWS_ALL Then
                skipped.Add ws.name & U(": qu\u00E1 d\u00E0i (") & lastRow & U(" d\u00F2ng); c\u1EA7n in th\u00EC m\u1EDF ri\u00EAng r\u1ED3i b\u1EA5m Chu\u1EA9n h\u00F3a trang in")
            Else
                ws.Activate                      ' xem ngat trang (keo chu ky ve chung trang) can trang tinh dang mo
                why = NormalizeSheet(ws, lastRow, lastCol, res)
                If Len(why) > 0 Then
                    failed.Add ws.name & ": " & why
                Else
                    Done.Add ws.name & ": A4 " & IIf(res.orient = xlLandscape, "ngang", U("d\u1ECDc")) & ", " & res.pages & " trang"
                    note = SheetWarning(res, False)
                    If Len(note) > 0 Then look.Add ws.name & ": " & note
                End If
            End If
        End If
    Next i
Finish:
    On Error Resume Next
    back.Activate
    EndRun
    On Error GoTo 0
    If nHidden > 0 Then skipped.Add nHidden & U(" trang t\u00EDnh \u0111ang \u1EA9n")

    If Done.Count = 0 Then
        s = U("Kh\u00F4ng c\u00F3 trang t\u00EDnh n\u00E0o \u0111\u01B0\u1EE3c chu\u1EA9n h\u00F3a.")
    Else
        RegisterUndo
        s = U("\u0110\u00E3 chu\u1EA9n h\u00F3a trang in cho ") & Done.Count & U(" trang t\u00EDnh (sheet):") & ListLines(Done)
    End If
    If look.Count > 0 Then s = s & vbCrLf & vbCrLf & U("C\u1EA7n xem l\u1EA1i:") & ListLines(look)
    If failed.Count > 0 Then s = s & vbCrLf & vbCrLf & U("Kh\u00F4ng l\u00E0m \u0111\u01B0\u1EE3c (\u0111\u00E3 tr\u1EA3 l\u1EA1i nh\u01B0 c\u0169):") & ListLines(failed)
    If skipped.Count > 0 Then s = s & vbCrLf & vbCrLf & U("B\u1ECF qua:") & ListLines(skipped)
    If Done.Count > 0 Then s = s & vbCrLf & vbCrLf & U("B\u1EA5m Ctrl+Z ho\u1EB7c n\u00FAt Ho\u00E0n t\u00E1c \u0111\u1EC3 tr\u1EA3 l\u1EA1i nh\u01B0 c\u0169 c\u1EA3 ") & Done.Count & U(" trang t\u00EDnh.")
    msg s, IIf(Done.Count = 0 Or failed.Count > 0, vbExclamation, vbInformation), XTitle()
    Exit Sub
Fail:
    failed.Add U("trang t\u00EDnh th\u1EE9 ") & i & ": " & Err.Description
    Resume Finish
End Sub

Private Function HasWorkbook() As Boolean
    Dim pv As Long
    If Not ActiveWorkbook Is Nothing Then
        HasWorkbook = True
        Exit Function
    End If
    On Error Resume Next
    pv = Application.ProtectedViewWindows.Count
    On Error GoTo 0
    If pv > 0 Then
        msg U("T\u1EC7p \u0111ang m\u1EDF \u1EDF ch\u1EBF \u0111\u1ED9 xem \u0111\u01B0\u1EE3c b\u1EA3o v\u1EC7. H\u00E3y b\u1EA5m Enable Editing (B\u1EADt ch\u1EC9nh s\u1EEDa) tr\u00EAn thanh m\u00E0u v\u00E0ng r\u1ED3i b\u1EA5m l\u1EA1i n\u00FAt n\u00E0y."), vbExclamation, XTitle()
    Else
        msg U("Ch\u01B0a m\u1EDF b\u1EA3ng t\u00EDnh n\u00E0o."), vbExclamation, XTitle()
    End If
End Function

Private Sub BeginRun()
    On Error Resume Next
    mEvents = Application.EnableEvents
    Application.EnableEvents = False      ' tep co macro: khong chay macro cua tep khi chuyen trang tinh
    Application.ScreenUpdating = False
    Application.Cursor = xlWait
End Sub

Private Sub EndRun()
    On Error Resume Next
    Application.PrintCommunication = True
    Application.StatusBar = False
    Application.Cursor = xlDefault
    Application.EnableEvents = mEvents
    Application.ScreenUpdating = True
End Sub

' ============================================================ Bao cao

Private Function ListLines(ByVal c As Collection) As String
    Dim i As Long
    For i = 1 To c.Count
        If i > MAX_LINES Then
            ListLines = ListLines & vbCrLf & U("- ... v\u00E0 ") & (c.Count - MAX_LINES) & U(" trang t\u00EDnh kh\u00E1c")
            Exit For
        End If
        ListLines = ListLines & vbCrLf & "- " & c(i)
    Next i
End Function

Private Function SheetReport(ByRef res As TSheetResult) As String
    Dim s As String, w As String
    s = U("\u0110\u00E3 chu\u1EA9n h\u00F3a trang in A4 ") & IIf(res.orient = xlLandscape, "ngang", U("d\u1ECDc")) & _
        U(", v\u1EEBa 1 trang theo chi\u1EC1u ngang (") & res.pages & " trang)."
    If res.headerRow > 0 Then
        s = s & vbCrLf & U("- L\u1EB7p l\u1EA1i d\u00F2ng ti\u00EAu \u0111\u1EC1 b\u1EA3ng (d\u00F2ng ") & res.headerRow & _
            IIf(res.headerEnd > res.headerRow, "-" & res.headerEnd, "") & U(") \u1EDF c\u00E1c trang sau.")
    ElseIf res.tables > 1 Then
        s = s & vbCrLf & U("- Trang t\u00EDnh c\u00F3 ") & res.tables & U(" b\u1EA3ng kh\u00E1c nhau n\u00EAn kh\u00F4ng l\u1EB7p d\u00F2ng ti\u00EAu \u0111\u1EC1.")
    End If
    If res.wrapCount > 0 Then s = s & vbCrLf & U("- B\u1EADt xu\u1ED1ng d\u00F2ng cho ") & res.wrapCount & U(" \u00F4/v\u00F9ng g\u1ED9p \u0111\u1EC3 kh\u00F4ng b\u1ECB che ch\u1EEF.")
    If Len(res.joined) > 0 Then s = s & vbCrLf & U("- G\u1ED9p \u00F4 sang ph\u1EA3i cho d\u00F2ng ch\u1EEF d\u00E0i qu\u00E1 trang in (") & res.joined & ")."
    If res.sigMoved Then s = s & vbCrLf & U("- K\u00E9o ph\u1EA7n ch\u1EEF k\u00FD v\u1EC1 chung trang v\u1EDBi cu\u1ED1i b\u1EA3ng.")
    If res.numbered Then s = s & vbCrLf & U("- \u0110\u00E1nh s\u1ED1 trang ""Trang x/y"" \u1EDF ch\u00E2n trang.")
    If Len(res.oldArea) > 0 Then s = s & vbCrLf & U("- V\u00F9ng in c\u0169 (") & res.oldArea & U(") \u0111\u01B0\u1EE3c thay b\u1EB1ng to\u00E0n b\u1ED9 b\u1EA3ng.")
    w = SheetWarning(res, True)
    If Len(w) > 0 Then s = s & vbCrLf & vbCrLf & U("C\u1EA3nh b\u00E1o: ") & w
    SheetReport = s
End Function

' full: cau day du (mot trang tinh); khong thi cau ngan (danh sach nhieu trang tinh)
Private Function SheetWarning(ByRef res As TSheetResult, ByVal full As Boolean) As String
    Dim s As String
    If res.noPrinter Then s = U("Excel kh\u00F4ng \u0111\u1EB7t \u0111\u01B0\u1EE3c kh\u1ED5 gi\u1EA5y A4 (m\u00E1y ch\u01B0a c\u00E0i m\u00E1y in, ho\u1EB7c m\u00E1y in m\u1EB7c \u0111\u1ECBnh kh\u00F4ng h\u1ED7 tr\u1EE3 A4). H\u00E3y ch\u1ECDn m\u00E1y in kh\u00E1c trong File > Print r\u1ED3i b\u1EA5m l\u1EA1i.")
    If res.printPt > 0 And res.printPt < MIN_PRINT_PT Then
        If Len(s) > 0 Then s = s & vbCrLf
        s = s & U("ch\u1EEF in ra ch\u1EC9 kho\u1EA3ng ") & Format(res.printPt, "0.0") & U(" pt (thu nh\u1ECF c\u00F2n ") & Format(res.scaleF * 100, "0") & "%)" & _
            IIf(full, U(". N\u00EAn thu h\u1EB9p c\u1ED9t ho\u1EB7c b\u1EDBt c\u1ED9t."), U(", n\u00EAn b\u1EDBt c\u1ED9t"))
    End If
    If Len(res.cutCell) > 0 Then
        If Len(s) > 0 Then s = s & IIf(full, vbCrLf, "; ")
        s = s & U("ch\u1EEF \u1EDF \u00F4 ") & res.cutCell & U(" d\u00E0i qu\u00E1 m\u00E9p gi\u1EA5y, khi in s\u1EBD b\u1ECB c\u1EAFt") & _
            IIf(full, U(". H\u00E3y g\u1ED9p \u00F4 (Merge) d\u00F2ng \u0111\u00F3 t\u1EEB c\u1ED9t \u0111\u1EA7u \u0111\u1EBFn c\u1ED9t cu\u1ED1i c\u1EE7a b\u1EA3ng r\u1ED3i chu\u1EA9n h\u00F3a l\u1EA1i."), "")
    End If
    SheetWarning = s
End Function

' ============================================================ Chuan hoa mot trang tinh

' Tra ve "" neu xong; nguoc lai la ly do (trang tinh da duoc tra lai nhu cu).
' lastCol: cot cuoi co du lieu (nhan dien bang theo cot nay); fullCol: tinh ca o gop keo dai qua cot do (vung in).
Private Function NormalizeSheet(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal lastCol As Long, _
                                ByRef res As TSheetResult) As String
    Dim blank As TSheetResult, saved As Boolean, c As Long, r As Long, b As Long, fullCol As Long, endRow As Long
    Dim headerRow As Long, headerEnd As Long, firstCol As Long, tableEnd As Long, lastTable As Long, sigStart As Long
    Dim orient As Long, tableW As Double, avail As Double, marginsW As Double, limit As Double
    Dim areaRow As Long, areaCol As Long, newArea As String, bordered As Boolean, showBreaks As Boolean
    Dim tx() As TText, nTx As Long, centered As Boolean

    res = blank
    On Error GoTo Fail
    ' dang hien duong ngat trang thi moi lan doi chieu cao hang Excel chia trang lai: bang vai nghin dong mat nhieu phut
    showBreaks = ws.DisplayPageBreaks
    ws.DisplayPageBreaks = False
    fullCol = ExtendByMerges(ws, lastRow, lastCol)
    SaveState ws, lastRow, fullCol, lastRow, lastCol
    saved = True

    ' --- Cau truc bang
    headerRow = DetectHeaderRow(ws, lastRow, lastCol, bordered)
    lastTable = lastRow
    endRow = lastRow
    If headerRow > 0 Then
        headerEnd = HeaderBottom(ws, headerRow, lastCol)
        firstCol = FirstCoveredCol(ws, headerRow, lastCol)
        tableEnd = headerEnd
        If bordered Then
            r = SignatureTail(ws, headerEnd, lastRow, lastCol)
            If r > 0 Then endRow = r - 1             ' ke khung ca cot xuong qua bang: phan chu ky khong thuoc bang
            Do While tableEnd < endRow
                If Not RowInTable(ws, tableEnd + 1, lastCol) Then Exit Do
                tableEnd = tableEnd + 1
            Loop
        End If
        If tableEnd = headerEnd Then
            tableEnd = lastRow
            bordered = False
        Else
            res.tables = 1
            lastTable = tableEnd
        End If
    Else
        tableEnd = lastRow
    End If

    WidenLetterHead ws, IIf(headerRow > 0, headerRow - 1, IIf(lastRow > 10, 10, lastRow)), lastCol, fullCol

    ' --- Chong che mat chu: tung bang ke khung (mot trang tinh co the co nhieu bang cach nhau bang dong trong)
    If bordered Then
        FixContent ws, headerRow, tableEnd, lastCol, False
        r = tableEnd + 1
        Do While r <= endRow
            If RowInTable(ws, r, lastCol) Then
                b = r
                Do While b < endRow
                    If Not RowInTable(ws, b + 1, lastCol) Then Exit Do
                    b = b + 1
                Loop
                If b > r Then
                    FixContent ws, r, b, lastCol, False
                    If LooksLikeHeader(ws, r, lastCol) Then res.tables = res.tables + 1
                    lastTable = b
                End If
                r = b
            End If
            r = r + 1
        Loop
        Do While lastTable > headerEnd + 1               ' hang trong ke khung sau bang
            If Not RowBlank(ws, lastTable, lastCol) Then Exit Do
            lastTable = lastTable - 1
        Loop
        For r = lastTable + 1 To lastRow
            If Not RowBlank(ws, r, lastCol) Then sigStart = r: Exit For
        Next r
    Else
        ' Bang khong ke khung: phan chu ky do tu duoi len trong 15 dong cuoi
        sigStart = FindSignatureStart(ws, IIf(headerEnd > 0, headerEnd, 1), lastRow, lastCol)
        If sigStart > 0 Then tableEnd = sigStart - 1
        lastTable = tableEnd
        ' khong thay bang (to bia, phieu, trang huong dan): chi xuong dong o bi o ben phai che
        FixContent ws, IIf(headerRow > 0, headerRow, 1), tableEnd, lastCol, headerRow = 0
    End If
    FitMergedOutside ws, headerRow, lastRow, lastCol, bordered, lastTable

    ' --- Kho giay: theo do rong bang, o gop va hinh; khong tinh cot trong them cho dong ngay thang, ten bieu dai
    areaRow = lastRow
    c = fullCol
    ExtendByShapes ws, areaRow, c
    tableW = ColRight(ws, c)
    marginsW = Application.CentimetersToPoints(MARGIN_LEFT_CM + MARGIN_RIGHT_CM)
    If ws.PageSetup.Orientation = xlLandscape Then
        orient = xlLandscape
    ElseIf tableW > (A4_SHORT_PT - marginsW) * 1.1 Then
        orient = xlLandscape
    Else
        orient = xlPortrait
    End If
    avail = IIf(orient = xlLandscape, A4_LONG_PT, A4_SHORT_PT) - marginsW

    ' --- Chu go roi (khong gop o) ngoai bang: ten bieu, ghi chu, dia danh ngay thang
    If headerRow > 1 Then MeasureTexts ws, 1, headerRow - 1, lastCol, tx, nTx
    If headerRow = 0 Then
        MeasureTexts ws, 1, lastRow, lastCol, tx, nTx
    ElseIf sigStart > 0 Then
        MeasureTexts ws, sigStart, lastRow, lastCol, tx, nTx
    End If
    limit = IIf(tableW > avail, tableW, avail)
    areaCol = JoinLongTexts(ws, tx, nTx, c, limit, res)
    If sigStart > 0 Then centered = CenterSignature(ws, sigStart, lastRow, lastCol, areaCol, tx, nTx)
    areaCol = CoverTexts(ws, tx, nTx, lastCol, areaCol, limit, res)
    If sigStart > 0 And Not centered Then SpreadSignature ws, sigStart, lastRow, lastCol, areaCol

    tableW = ColRight(ws, areaCol)
    res.scaleF = 1
    If tableW > avail Then res.scaleF = avail / tableW

    newArea = ws.Range(ws.Cells(1, 1), ws.Cells(areaRow, areaCol)).Address
    If Len(CStr(mSt(mCount).ps(12))) > 0 And CStr(mSt(mCount).ps(12)) <> newArea Then res.oldArea = Replace(CStr(mSt(mCount).ps(12)), "$", "")
    res.printPt = BaseFontSize(ws, headerRow, tableEnd, firstCol) * res.scaleF
    ' nhieu bang khac nhau tren mot trang tinh: lap tieu de cua bang dau len trang cua bang sau la sai
    If res.tables > 1 Then headerRow = 0
    res.noPrinter = Not ApplyPageSetup(ws, orient, newArea, headerRow, headerEnd, SurelyManyPages(ws, areaRow, orient, res.scaleF) And Not HasPageNumber(ws))
    res.orient = orient
    If headerRow > 0 And headerEnd - headerRow < 10 Then res.headerRow = headerRow: res.headerEnd = headerEnd

    res.pages = PageCount(ws)
    If sigStart > 0 And res.pages >= 2 Then
        KeepSignatureTogether ws, headerEnd, lastTable, sigStart, lastRow
        If mBreaks.Count > 0 Then res.pages = PageCount(ws)
    End If
    NumberPages ws, res.pages
    res.numbered = (res.pages >= 2 And ws.PageSetup.CenterFooter = FOOTER_TEXT)
    res.sigMoved = (mBreaks.Count > 0)
    res.wrapCount = mWrapN
    ws.DisplayPageBreaks = showBreaks
    Exit Function
Fail:
    NormalizeSheet = Err.Description
    If Len(NormalizeSheet) = 0 Then NormalizeSheet = U("l\u1ED7i ") & Err.Number
    If saved Then
        RestoreSheet mSt(mCount)
        mCount = mCount - 1
    End If
    ShowBreakLines ws, showBreaks
End Function

Private Sub ShowBreakLines(ByVal ws As Worksheet, ByVal show As Boolean)
    On Error Resume Next
    ws.DisplayPageBreaks = show
End Sub

' Dong, cot cuoi cung co du lieu. Trang tinh chi co bieu do / hinh: tinh la 1 o (vung in noi theo hinh).
Private Function DataBounds(ByVal ws As Worksheet, ByRef lastRow As Long, ByRef lastCol As Long) As Boolean
    Dim f As Range, r As Long, c As Long
    lastRow = 1: lastCol = 1
    Set f = ws.Cells.Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If f Is Nothing Then
        r = 1: c = 1
        ExtendByShapes ws, r, c
        DataBounds = (r > 1 Or c > 1)
        Exit Function
    End If
    lastRow = f.Row
    Set f = ws.Cells.Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    lastCol = f.Column
    DataBounds = True
End Function

Private Function ExtendByMerges(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal lastCol As Long) As Long
    Dim r As Long, ma As Range, maxCol As Long
    maxCol = lastCol
    For r = 1 To lastRow
        If ws.Cells(r, lastCol).MergeCells Then
            Set ma = ws.Cells(r, lastCol).MergeArea
            If ma.Column + ma.Columns.Count - 1 > maxCol Then maxCol = ma.Column + ma.Columns.Count - 1
        End If
        If r > 200 Then Exit For
    Next r
    ExtendByMerges = maxCol
End Function

' Noi vung in cho du bieu do, hinh anh, hop chu nam ngoai bang (truoc day bi cat mat khi in).
' Bo qua: ghi chu o (4), nut bam / danh sach chon (8, 12), hinh ti hon hoac lac qua xa du lieu (rac chep tu web).
Private Sub ExtendByShapes(ByVal ws As Worksheet, ByRef lastRow As Long, ByRef lastCol As Long)
    Dim sh As Shape, r As Long, c As Long, maxR As Long, maxC As Long, t As Long, n As Long
    On Error Resume Next
    maxR = lastRow: maxC = lastCol
    For Each sh In ws.Shapes
        n = n + 1
        If n > 500 Then Exit For
        t = 0: r = 0: c = 0
        t = sh.Type
        If sh.Visible And t <> 4 And t <> 8 And t <> 12 And sh.Width > 3 And sh.Height > 3 Then
            If sh.TopLeftCell.Row <= lastRow + 60 And sh.TopLeftCell.Column <= lastCol + 20 Then
                r = sh.BottomRightCell.Row
                c = sh.BottomRightCell.Column
                If r > maxR Then maxR = r
                If c > maxC Then maxC = c
            End If
        End If
    Next sh
    lastRow = maxR: lastCol = maxC
End Sub

' ============================================================ Nhan dien bang

Private Function CoveredCount(ByVal ws As Worksheet, ByVal r As Long, ByVal lastCol As Long, ByRef valueCount As Long) As Long
    Dim c As Long, cell As Range, topLeft As Range
    valueCount = 0
    For c = 1 To lastCol
        Set cell = ws.Cells(r, c)
        Set topLeft = cell.MergeArea.Cells(1, 1)
        If Len(CStr(topLeft.text)) > 0 Then
            CoveredCount = CoveredCount + 1
            If topLeft.Address = cell.Address Then valueCount = valueCount + 1
        End If
    Next c
End Function

' Co duong ke o canh idx. Cho mot o: tinh ca duong cua o lien ke. Cho ca hang: chi tin khi hang ke du moi o
' (ke mot phan thi Excel luc tra ve co, luc tra ve khong).
Private Function EdgeOn(ByVal rg As Range, ByVal idx As Long) As Boolean
    Dim v As Variant
    v = xlNone
    On Error Resume Next
    v = rg.Borders(idx).LineStyle
    If IsNull(v) Then EdgeOn = True Else EdgeOn = (v <> xlNone)
End Function

Private Function RowLines(ByVal ws As Worksheet, ByVal r As Long, ByVal lastCol As Long) As TLines
    Dim c As Long, q As TLines, on1 As Boolean
    q.firstV = -1
    For c = 0 To lastCol
        If c < lastCol Then on1 = EdgeOn(ws.Cells(r, c + 1), xlEdgeLeft) Else on1 = EdgeOn(ws.Cells(r, lastCol), xlEdgeRight)
        If on1 Then
            q.nV = q.nV + 1
            If q.firstV < 0 Then q.firstV = c
            q.lastV = c
        End If
    Next c
    For c = 1 To lastCol
        If EdgeOn(ws.Cells(r, c), xlEdgeTop) Then q.nT = q.nT + 1
        If EdgeOn(ws.Cells(r, c), xlEdgeBottom) Then q.nB = q.nB + 1
    Next c
    RowLines = q
End Function

' Hang r thuoc bang ke khung: tu 3 duong doc; hoac 2 duong doc hai ben (o gop ca hang); hoac duong ngang ca tren lan duoi
' (bang chi ke ngang). Vai o le co khung (ke nham ca cot A xuong cuoi trang), hang ngay tren hoac ngay duoi bang
' (dung chung mot duong ngang voi bang): khong phai hang cua bang.
Private Function RowInTable(ByVal ws As Worksheet, ByVal r As Long, ByVal lastCol As Long) As Boolean
    Dim rg As Range, q As TLines, c1 As Long, c2 As Long
    c1 = mCol1: c2 = mCol2
    If c1 < 1 Or c2 <= c1 Or c2 > lastCol Then c1 = 1: c2 = lastCol
    If c2 > c1 Then                          ' hang ke du nhu dong tieu de: khoi dem tung o (bang vai nghin dong)
        Set rg = ws.Range(ws.Cells(r, c1), ws.Cells(r, c2))
        If EdgeOn(rg, xlEdgeLeft) Then
            If EdgeOn(rg, xlEdgeRight) Then
                If EdgeOn(rg, xlEdgeBottom) Then
                    If EdgeOn(rg, xlInsideVertical) Then RowInTable = True: Exit Function
                End If
            End If
        End If
    End If
    q = RowLines(ws, r, lastCol)
    RowInTable = (q.nV >= 3 Or (q.nV = 2 And (q.lastV - q.firstV) * 2 >= lastCol) Or (q.nT * 2 >= lastCol And q.nB * 2 >= lastCol))
End Function

Private Function RowBlank(ByVal ws As Worksheet, ByVal r As Long, ByVal lastCol As Long) As Boolean
    RowBlank = (Application.WorksheetFunction.CountA(ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol))) = 0)
End Function

' Dong tieu de bang trong 25 dong dau: luot 1 tim bang ke khung (tu 2 o chu, phu 60% phan ke khung), luot 2 bang khong ke khung.
Private Function DetectHeaderRow(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal lastCol As Long, ByRef bordered As Boolean) As Long
    Dim r As Long, cov As Long, vals As Long, limit As Long, pass As Long, q As TLines
    bordered = False
    mCol1 = 0: mCol2 = 0
    limit = lastRow
    If limit > 25 Then limit = 25
    For pass = 1 To 2
        For r = 1 To limit
            cov = CoveredCount(ws, r, lastCol, vals)
            If vals >= 2 Then
                If pass = 2 Then
                    ' chi 2 o thi phai in dam: phieu "Ho va ten: ... | don vi: ..." khong phai bang
                    If cov >= 0.6 * lastCol And (vals > 2 Or LooksLikeHeader(ws, r, lastCol)) Then
                        If Not IsLetterHead(ws, r, lastCol, vals) Then DetectHeaderRow = r: Exit Function
                    End If
                ElseIf IsLetterHead(ws, r, lastCol, vals) Then
                    ' ke khung ca cot tu dong 1: ten co quan, Quoc hieu cung nam trong khung
                ElseIf RowInTable(ws, r, lastCol) Then
                    q = RowLines(ws, r, lastCol)
                    If q.nV < 2 Then q.firstV = 0: q.lastV = lastCol          ' bang chi ke ngang
                    If cov >= 0.6 * (q.lastV - q.firstV) Then
                        DetectHeaderRow = r
                        bordered = True
                        mCol1 = q.firstV + 1: mCol2 = q.lastV
                        Exit Function
                    End If
                End If
            End If
        Next r
    Next pass
End Function

' Dong ten co quan | Quoc hieu, tieu ngu o dau bieu (bang khong ke khung): khong phai dong tieu de bang.
Private Function IsLetterHead(ByVal ws As Worksheet, ByVal r As Long, ByVal lastCol As Long, ByVal vals As Long) As Boolean
    Dim s As String, w As Variant
    If vals > 3 Then Exit Function
    s = RowText(ws, r, lastCol)
    For Each w In Array(U("C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I"), U("C\u1ED8NG HO\u00C0 X\u00C3 H\u1ED8I"), U("\u0110\u1ED8C L\u1EACP"), U("\u0110\u1EA2NG C\u1ED8NG S\u1EA2N VI\u1EC6T NAM"))
        If InStr(1, s, CStr(w), vbBinaryCompare) > 0 Then IsLetterHead = True: Exit Function
    Next w
    IsLetterHead = (InStr(s, U("NG\u00C0Y")) > 0 And InStr(s, U("TH\u00C1NG")) > 0 And InStr(s, U("N\u0102M")) > 0)
End Function

' Hang dau cua mot bang khac: tu 2 o chu tro len, khong co so, o dau in dam.
Private Function LooksLikeHeader(ByVal ws As Worksheet, ByVal r As Long, ByVal lastCol As Long) As Boolean
    Dim c As Long, n As Long, first As Range, v As Variant
    For c = 1 To lastCol
        v = ws.Cells(r, c).Value
        If Not IsError(v) Then
            If Not IsEmpty(v) Then
                If VarType(v) <> vbString Then Exit Function
                n = n + 1
                If first Is Nothing Then Set first = ws.Cells(r, c)
            End If
        End If
    Next c
    If n < 2 Then Exit Function
    If Not IsNull(first.Font.Bold) Then LooksLikeHeader = first.Font.Bold
End Function

Private Function HeaderBottom(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal lastCol As Long) As Long
    Dim c As Long, ma As Range, b As Long
    HeaderBottom = headerRow
    For c = 1 To lastCol
        Set ma = ws.Cells(headerRow, c).MergeArea
        b = ma.Row + ma.rows.Count - 1
        If b > HeaderBottom Then HeaderBottom = b
    Next c
End Function

Private Function FirstCoveredCol(ByVal ws As Worksheet, ByVal r As Long, ByVal lastCol As Long) As Long
    Dim c As Long
    For c = 1 To lastCol
        If Len(CStr(ws.Cells(r, c).MergeArea.Cells(1, 1).text)) > 0 Then
            FirstCoveredCol = c
            Exit Function
        End If
    Next c
    FirstCoveredCol = 1
End Function

Private Function RowText(ByVal ws As Worksheet, ByVal r As Long, ByVal lastCol As Long) As String
    Dim c As Long, s As String
    For c = 1 To lastCol
        s = s & " " & CStr(ws.Cells(r, c).text)
    Next c
    RowText = UCase$(s)
End Function

' O thuoc phan chu ky: dia danh ngay thang, T/M, KT., TL., chuc danh. Xet dau o, khong xet giua cau:
' "Toc do tang truong", "Hoi phu nu xa" trong bang so lieu khong phai chu ky.
Private Function IsSignatureCell(ByVal s As String) As Boolean
    Dim t As String, up As String, w As Variant
    t = Trim$(s)
    If Len(t) = 0 Or Len(t) > 80 Then Exit Function
    up = UCase$(t)
    If InStr(up, U("NG\u00C0Y")) > 0 And InStr(up, U("TH\u00C1NG")) > 0 And InStr(up, U("N\u0102M")) > 0 And Len(t) <= 60 Then IsSignatureCell = True: Exit Function
    For Each w In Array("T/M", "TM.", "KT.", "K/T", "TL.", "T/L", "TUQ.", "T/UQ", U("NG\u01AF\u1EDCI L\u1EACP"), U("NG\u01AF\u1EDCI T\u1ED4NG H\u1EE2P"), U("TH\u1EE6 TR\u01AF\u1EDENG"), U("K\u1EBE TO\u00C1N TR\u01AF\u1EDENG"), U("X\u00C1C NH\u1EACN C\u1EE6A"))
        If Left$(up, Len(w)) = w Then IsSignatureCell = True: Exit Function
    Next w
    If t <> up Then Exit Function          ' chuc danh go chu thuong: co the la du lieu (danh sach can bo)
    For Each w In Array(U("NG\u01AF\u1EDCI K\u00DD"), U("CH\u1EE6 T\u1ECACH"), U("PH\u00D3 CH\u1EE6 T\u1ECACH"), U("B\u00CD TH\u01AF"), U("PH\u00D3 B\u00CD TH\u01AF"), U("GI\u00C1M \u0110\u1ED0C"), U("PH\u00D3 GI\u00C1M \u0110\u1ED0C"), U("TR\u01AF\u1EDENG"), U("PH\u00D3 TR\u01AF\u1EDENG"), U("CH\u00C1NH"), U("PH\u00D3 CH\u00C1NH"), U("HI\u1EC6U TR\u01AF\u1EDENG"), U("X\u00C1C NH\u1EACN"), U("K\u1EBE TO\u00C1N"), U("TH\u1EE6 QU\u1EF8"))
        If Left$(up, Len(w)) = w Then IsSignatureCell = True: Exit Function
    Next w
End Function

Private Function FindSignatureStart(ByVal ws As Worksheet, ByVal fromRow As Long, ByVal lastRow As Long, ByVal lastCol As Long) As Long
    Dim r As Long, c As Long
    For r = lastRow To fromRow + 1 Step -1
        If lastRow - r > 15 Then Exit For
        For c = 1 To lastCol
            If IsSignatureCell(CStr(ws.Cells(r, c).text)) Then FindSignatureStart = r: Exit For
        Next c
    Next r
End Function

' Phan ngay thang, chu ky o cuoi trang tinh, ke ca khi nguoi dung ke khung ca cot xuong qua bang. Do tu duoi len: dong trong
' hoac it o chu, khong co so; gap dong du lieu thi dung. Phai chua cho ky (tu 2 dong trong), neu khong la du lieu. 0: khong co.
Private Function SignatureTail(ByVal ws As Worksheet, ByVal fromRow As Long, ByVal lastRow As Long, ByVal lastCol As Long) As Long
    Dim r As Long, c As Long, n As Long, v As Variant, sig As Boolean, blanks As Long, first As Long
    For r = lastRow To fromRow + 1 Step -1
        If lastRow - r > 15 Then Exit For
        n = 0: sig = False
        For c = 1 To lastCol
            v = ws.Cells(r, c).Value
            If IsError(v) Then GoTo Done
            If Not IsEmpty(v) Then
                If VarType(v) <> vbString Then GoTo Done
                If Len(Trim$(v)) > 0 Then
                    n = n + 1
                    If IsSignatureCell(CStr(v)) Then sig = True
                End If
            End If
        Next c
        If n = 0 Then
            blanks = blanks + 1
        ElseIf n > 1 And n * 2 > lastCol Then
            Exit For
        ElseIf sig Then
            first = r
        End If
    Next r
Done:
    If blanks >= 2 Then SignatureTail = first
End Function

' ============================================================ Chong che chu

Private Function RowHidden(ByVal r As Long) As Boolean
    RowHidden = (mSt(mCount).rowH(r) = 0)
End Function

Private Function ColHidden(ByVal c As Long) As Boolean
    ColHidden = (mSt(mCount).colW(c) = 0)
End Function

' Cac o chua loai gia tri kind (1 so, 2 chu, 16 loi) trong vung; Nothing neu khong co.
Private Function CellsOf(ByVal area As Range, ByVal src As Long, ByVal kind As Long) As Range
    On Error Resume Next
    If area.Cells.Count = 1 Then                ' SpecialCells tren 1 o: Excel lay ca trang tinh
        If src = xlCellTypeConstants And Not IsEmpty(area.Value) Then
            If (VarType(area.Value) = vbString) = (kind = xlTextValues) Then Set CellsOf = area
        End If
    Else
        Set CellsOf = area.SpecialCells(src, kind)
    End If
End Function

' Bang tu dong r1 den r2: o chu xuong dong, cot so du rong, hang du cao, o gop du cho.
' loose: trang tinh khong co bang -> chi xuong dong o bi o ben phai che, chu tran qua o trong de nguyen.
Private Sub FixContent(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal lastCol As Long, ByVal loose As Boolean)
    Dim area As Range, cell As Range, merged As New Collection, r As Long, v As Variant, part As Range, h As Double
    If r2 < r1 Then Exit Sub
    Set area = ws.Range(ws.Cells(r1, 1), ws.Cells(r2, lastCol))

    WrapTexts CellsOf(area, xlCellTypeConstants, xlTextValues), merged, loose
    WrapTexts CellsOf(area, xlCellTypeFormulas, xlTextValues), merged, loose
    For Each v In Array(xlCellTypeConstants, xlCellTypeFormulas)
        Set part = CellsOf(area, CLng(v), xlNumbers Or xlErrors)
        If Not part Is Nothing Then
            For Each cell In part.Cells
                If NumberHidden(cell) Then
                    If Not cell.MergeCells And Not ColHidden(cell.Column) And Not RowHidden(cell.Row) Then WidenForNumber cell
                End If
            Next cell
        End If
    Next v

    ' Gian hang trong bang (khong lam hang thap di). Chi cac hang dang hien: AutoFit ca vung lam hien lai hang dang an.
    AutoFitVisible ws, r1, r2
    For r = r1 To r2
        h = mSt(mCount).rowH(r)
        If ws.rows(r).RowHeight < h Then ws.rows(r).RowHeight = h
    Next r
    For Each v In merged
        FitMerged ws.Range(CStr(v)), Not loose
    Next v
    ThisWorkbook.saved = True
End Sub

' Bat xuong dong cho cac o chu; o gop thi ghi dia chi vao merged de xu ly rieng.
' Ca vung cung chua bat thi dat mot lan (bang vai nghin dong dat tung o rat cham).
Private Sub WrapTexts(ByVal texts As Range, ByVal merged As Collection, ByVal loose As Boolean)
    Dim a As Range, c As Range, mc As Variant, w As Variant, whole As Boolean
    If texts Is Nothing Then Exit Sub
    If loose Then
        For Each c In texts.Cells
            If c.MergeCells Then
                If c.Address = c.MergeArea.Cells(1, 1).Address Then merged.Add c.MergeArea.Address
            ElseIf HiddenByNext(c) Then
                c.WrapText = True
                mWrapCells.Add c.Address
                mWrapN = mWrapN + 1
            End If
        Next c
        Exit Sub
    End If
    For Each a In texts.Areas
        whole = False
        mc = a.MergeCells
        If Not IsNull(mc) Then
            If Not mc Then
                w = a.WrapText
                If Not IsNull(w) Then
                    whole = True
                    If Not w Then
                        a.WrapText = True
                        mWrapCells.Add a.Address
                        mWrapN = mWrapN + a.Cells.Count
                    End If
                End If
            End If
        End If
        If Not whole Then
            For Each c In a.Cells
                If c.MergeCells Then
                    If c.Address = c.MergeArea.Cells(1, 1).Address Then merged.Add c.MergeArea.Address
                ElseIf Not c.WrapText And Len(CStr(c.Formula)) > 0 Then
                    c.WrapText = True
                    mWrapCells.Add c.Address
                    mWrapN = mWrapN + 1
                End If
            Next c
        End If
    Next a
End Sub

' Chu dai hon o ma o ben phai co du lieu: phan tran bi che.
Private Function HiddenByNext(ByVal c As Range) As Boolean
    If c.WrapText Or c.Column = c.Worksheet.Columns.Count Then Exit Function
    If ColHidden(c.Column) Or RowHidden(c.Row) Or mMeasured >= MAX_MEASURE Then Exit Function
    If Len(CStr(c.Offset(0, 1).Formula)) = 0 Then Exit Function
    mMeasured = mMeasured + 1
    HiddenByNext = (SingleLineWidth(c, CStr(c.text)) > c.Width + 1)
End Function

Private Sub AutoFitVisible(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    Dim vis As Range
    On Error Resume Next                ' moi hang deu an: SpecialCells bao loi
    If r2 < r1 Then Exit Sub
    If r1 = r2 Then
        If Not ws.rows(r1).Hidden Then ws.rows(r1).AutoFit
        Exit Sub
    End If
    Set vis = ws.Range(ws.rows(r1), ws.rows(r2)).SpecialCells(xlCellTypeVisible)
    If Not vis Is Nothing Then vis.EntireRow.AutoFit
End Sub

' O gop ngoai bang (ten co quan, ten bieu, ghi chu, chu ky): chi xu ly khi chu dai hon vung gop.
Private Sub FitMergedOutside(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal lastRow As Long, ByVal lastCol As Long, _
                             ByVal bordered As Boolean, ByVal lastTable As Long)
    Dim v As Variant, part As Range, c As Range, r1 As Long, r2 As Long, k As Long
    For k = 1 To 2
        If k = 1 Then
            r1 = 1: r2 = headerRow - 1
        Else
            r1 = lastTable + 1: r2 = lastRow
        End If
        If r2 >= r1 Then
            For Each v In Array(xlCellTypeConstants, xlCellTypeFormulas)
                Set part = CellsOf(ws.Range(ws.Cells(r1, 1), ws.Cells(r2, lastCol)), CLng(v), xlTextValues)
                If Not part Is Nothing Then
                    For Each c In part.Cells
                        If c.MergeCells Then
                            If c.Address = c.MergeArea.Cells(1, 1).Address And Not RowHidden(c.Row) Then FitMerged c.MergeArea, False
                        End If
                    Next c
                End If
            Next v
        End If
    Next k
End Sub

' So bi che: o chi con toan dau #, hoac bi Excel rut gon dang 1E+08 do cot hep.
' O bao loi hien du chu (#N/A, #DIV/0!) thi khong phai bi che.
Private Function NumberHidden(ByVal cell As Range) As Boolean
    Dim tx As String
    tx = CStr(cell.text)
    If Len(tx) = 0 Then Exit Function
    If Left$(tx, 1) = "#" Then
        NumberHidden = (Len(Replace(tx, "#", "")) = 0)
        Exit Function
    End If
    If InStr(1, tx, "E+", vbTextCompare) > 0 Then
        If IsError(cell.Value) Then Exit Function
        If cell.NumberFormat = "General" And IsNumeric(cell.Value) Then NumberHidden = (Abs(cell.Value) < 1E+15)
    End If
End Function

Private Sub WidenForNumber(ByVal cell As Range)
    Dim k As Long, w0 As Double
    w0 = cell.ColumnWidth
    For k = 1 To 40
        If Not NumberHidden(cell) Then Exit Sub
        If cell.ColumnWidth >= 250 Then Exit For
        cell.ColumnWidth = cell.ColumnWidth + 1
    Next k
    cell.ColumnWidth = w0                ' ngay, gio am luon hien ####: noi bao nhieu cung khong het
End Sub

Private Function ColRight(ByVal ws As Worksheet, ByVal c As Long) As Double
    ColRight = ws.Cells(1, c).Left + ws.Columns(c).Width
End Function

' ============================================================ Chu ngoai bang

' Ten co quan | Quoc hieu, tieu ngu, dong ngay thang gop o ma vung gop hep hon chu: noi cac cot cua vung gop
' neu trang giay con cho, de Quoc hieu khong bi rot dong.
Private Sub WidenLetterHead(ByVal ws As Worksheet, ByVal toRow As Long, ByVal lastCol As Long, ByVal fullCol As Long)
    Dim r As Long, c As Long, k As Long, i As Long, ma As Range, w As Double, room As Double, f As Double, s As String
    For r = 1 To toRow
        If Not RowHidden(r) Then
            If IsLetterHead(ws, r, lastCol, 0) Then
                For c = 1 To lastCol
                    Set ma = ws.Cells(r, c).MergeArea
                    s = CStr(ws.Cells(r, c).text)
                    If ma.Cells.Count > 1 And ma.Column = c And ma.Row = r And ma.Columns.Count < lastCol And Len(s) > 0 And ma.Width > 0 Then
                        w = WidestLine(ws.Cells(r, c), s)
                        room = A4_SHORT_PT - Application.CentimetersToPoints(MARGIN_LEFT_CM + MARGIN_RIGHT_CM) - ColRight(ws, fullCol)
                        If room < 0 Or ws.PageSetup.Orientation = xlLandscape Then room = room + A4_LONG_PT - A4_SHORT_PT
                        If w > ma.Width And w - ma.Width <= room Then
                            For i = 1 To 5
                                f = w / ma.Width
                                If f <= 1 Then Exit For
                                For k = ma.Column To ma.Column + ma.Columns.Count - 1
                                    If Not ColHidden(k) And ws.Columns(k).ColumnWidth * f < 250 Then ws.Columns(k).ColumnWidth = ws.Columns(k).ColumnWidth * f
                                Next k
                            Next i
                        End If
                    End If
                Next c
            End If
        End If
    Next r
End Sub

Private Function WidestLine(ByVal cell As Range, ByVal s As String) As Double
    Dim v As Variant, w As Double
    For Each v In Split(s, vbLf)
        If Len(v) > 0 Then
            w = SingleLineWidth(cell, CStr(v))
            If w > WidestLine Then WidestLine = w
        End If
    Next v
End Function

' Cac o chu go roi (khong gop, khong xuong dong) tu dong r1 den r2, them vao tx.
Private Sub MeasureTexts(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal lastCol As Long, ByRef tx() As TText, ByRef n As Long)
    Dim r As Long, c As Long, cell As Range, s As String
    For r = r1 To r2
        If Not RowHidden(r) Then
            For c = 1 To lastCol
                Set cell = ws.Cells(r, c)
                If VarType(cell.Value) = vbString And Not ColHidden(c) Then
                    s = CStr(cell.text)
                    If Len(s) > 0 And Not cell.MergeCells And Not cell.WrapText Then
                        If mMeasured >= MAX_MEASURE Then Exit Sub
                        mMeasured = mMeasured + 1
                        n = n + 1
                        ReDim Preserve tx(1 To n)
                        tx(n).r = r: tx(n).c = c: tx(n).w = SingleLineWidth(cell, s)
                    End If
                End If
            Next c
        End If
    Next r
End Sub

' Ten bieu, ghi chu dai go o mot o: chu bi cat o mep giay hoac bi o ben phai che -> gop o sang phai (chi qua o trong) roi
' cho xuong dong. Khong dung o can giua / can phai; chu ky, o sat mep giay (gop xong van chat) thi de CoverTexts noi vung in.
' Tra ve cot cuoi cua vung in (vung gop co the ra qua bang hep).
Private Function JoinLongTexts(ByVal ws As Worksheet, ByRef tx() As TText, ByVal n As Long, ByVal lastArea As Long, _
                               ByVal limit As Double, ByRef res As TSheetResult) As Long
    Dim i As Long, toCol As Long, stopCol As Long, space As Double, cell As Range, m As Long, blocked As Boolean
    JoinLongTexts = lastArea
    toCol = lastArea
    Do While toCol < lastArea + 15 And toCol < ws.Columns.Count
        If ColRight(ws, toCol + 1) > limit + 0.5 Then Exit Do
        toCol = toCol + 1
    Loop
    For i = 1 To n
        Set cell = ws.Cells(tx(i).r, tx(i).c)
        If cell.HorizontalAlignment = xlGeneral Or cell.HorizontalAlignment = xlLeft Then
            stopCol = tx(i).c
            Do While stopCol < toCol
                If ws.Cells(tx(i).r, stopCol + 1).MergeCells Then Exit Do
                If Len(CStr(ws.Cells(tx(i).r, stopCol + 1).Formula)) > 0 Then Exit Do
                stopCol = stopCol + 1
            Loop
            blocked = (stopCol < toCol)               ' bi o ben phai che; nguoc lai la tran ra mep giay
            space = ColRight(ws, stopCol) - cell.Left
            If tx(i).w > space + 1 And (blocked Or (space >= 0.3 * limit And Not IsSignatureCell(CStr(cell.text)))) Then
                If stopCol > tx(i).c Then JoinRight ws, cell, stopCol
                FitMerged cell.MergeArea, False
                tx(i).Done = True
                m = m + 1
                If m <= 3 Then res.joined = res.joined & IIf(m > 1, ", ", U("\u00F4 ")) & Replace(cell.Address, "$", "")
                If m = 4 Then res.joined = res.joined & "..."
                If stopCol > JoinLongTexts Then JoinLongTexts = stopCol
            End If
        End If
    Next i
End Function

Private Sub JoinRight(ByVal ws As Worksheet, ByVal cell As Range, ByVal stopCol As Long)
    Dim ma As Range, k As Long, f() As Variant
    Set ma = ws.Range(cell, ws.Cells(cell.Row, stopCol))
    ReDim f(1 To ma.Cells.Count)
    For k = 1 To ma.Cells.Count
        f(k) = CellFormat(ma.Cells(1, k))
    Next k
    mJoins.Add Array(ma.Address, f)
    ma.Merge
End Sub

' dinh dang cua mot o, de tra lai khi bo gop: Excel lay dinh dang o dau cho ca vung gop va bo duong ke ben trong.
Private Function CellFormat(ByVal c As Range) As Variant
    Dim v(0 To 24) As Variant, i As Long
    On Error Resume Next
    v(0) = c.HorizontalAlignment: v(1) = c.VerticalAlignment: v(2) = c.WrapText: v(3) = c.NumberFormat
    v(4) = c.Font.name: v(5) = c.Font.Size: v(6) = c.Font.Bold: v(7) = c.Font.Italic: v(8) = c.Font.Underline: v(9) = c.Font.color
    v(10) = c.Interior.Pattern: v(11) = c.Interior.color: v(12) = c.Locked
    For i = 0 To 3
        v(13 + 3 * i) = c.Borders(xlEdgeLeft + i).LineStyle
        v(14 + 3 * i) = c.Borders(xlEdgeLeft + i).Weight
        v(15 + 3 * i) = c.Borders(xlEdgeLeft + i).color
    Next i
    CellFormat = v
End Function

' Chi ghi thuoc tinh khac hien tai: ghi lai mau, phong mac dinh se thanh mau, phong co dinh.
Private Sub PutCellFormat(ByVal c As Range, ByVal v As Variant)
    Dim i As Long, k As Long
    On Error Resume Next
    If c.HorizontalAlignment <> v(0) Then c.HorizontalAlignment = v(0)
    If c.VerticalAlignment <> v(1) Then c.VerticalAlignment = v(1)
    If c.WrapText <> v(2) Then c.WrapText = v(2)
    If c.NumberFormat <> v(3) Then c.NumberFormat = v(3)
    If c.Font.name <> v(4) Then c.Font.name = v(4)
    If c.Font.Size <> v(5) Then c.Font.Size = v(5)
    If c.Font.Bold <> v(6) Then c.Font.Bold = v(6)
    If c.Font.Italic <> v(7) Then c.Font.Italic = v(7)
    If c.Font.Underline <> v(8) Then c.Font.Underline = v(8)
    If c.Font.color <> v(9) Then c.Font.color = v(9)
    If c.Interior.Pattern <> v(10) Then
        If v(10) = xlNone Then
            c.Interior.Pattern = xlNone
        Else
            c.Interior.Pattern = v(10)
            c.Interior.color = v(11)
        End If
    ElseIf v(10) <> xlNone Then
        If c.Interior.color <> v(11) Then c.Interior.color = v(11)
    End If
    If c.Locked <> v(12) Then c.Locked = v(12)
    For i = 0 To 3
        k = xlEdgeLeft + i
        If c.Borders(k).LineStyle <> v(13 + 3 * i) Then
            c.Borders(k).LineStyle = v(13 + 3 * i)
            If v(13 + 3 * i) <> xlNone Then
                c.Borders(k).Weight = v(14 + 3 * i)
                If c.Borders(k).color <> v(15 + 3 * i) Then c.Borders(k).color = v(15 + 3 * i)
            End If
        End If
    Next i
End Sub

' Mep phai cua chu tran ra ngoai o.
Private Function TextEdge(ByVal ws As Worksheet, ByRef t As TText, ByVal lastCol As Long) As Double
    Dim cell As Range, k As Long
    Set cell = ws.Cells(t.r, t.c)
    Select Case cell.HorizontalAlignment
        Case xlRight, xlFill, xlJustify, xlDistributed: TextEdge = 0
        Case xlCenter: TextEdge = cell.Left + cell.Width / 2 + t.w / 2
        Case xlCenterAcrossSelection           ' da can giua qua nhieu cot (lan chuan hoa truoc): toi cot cuoi cua dai
            k = t.c
            Do While k < lastCol + 15
                If ws.Cells(t.r, k + 1).HorizontalAlignment <> xlCenterAcrossSelection Then Exit Do
                If Len(CStr(ws.Cells(t.r, k + 1).Formula)) > 0 Then Exit Do
                k = k + 1
            Loop
            TextEdge = ColRight(ws, k)
            If (cell.Left + TextEdge) / 2 + t.w / 2 > TextEdge Then TextEdge = (cell.Left + TextEdge) / 2 + t.w / 2
        Case Else: TextEdge = cell.Left + t.w
    End Select
End Function

' Chu con tran qua cot cuoi: them cot trong vao vung in (toi het be rong trang; qua trang thi them toi da 6 cot, in thu nho lai).
' O van khong du cho ghi vao res.cutCell. Tra ve cot cuoi cua vung in.
Private Function CoverTexts(ByVal ws As Worksheet, ByRef tx() As TText, ByVal n As Long, ByVal lastCol As Long, ByVal areaCol As Long, _
                            ByVal limit As Double, ByRef res As TSheetResult) As Long
    Dim i As Long, e() As Double, edge As Double, col0 As Long, m As Long
    CoverTexts = areaCol
    If n = 0 Then Exit Function
    ReDim e(1 To n)
    For i = 1 To n
        If Not tx(i).Done Then e(i) = TextEdge(ws, tx(i), lastCol)
        If e(i) > edge Then edge = e(i)
    Next i
    col0 = areaCol
    Do While ColRight(ws, areaCol) < edge - 0.5 And areaCol < ws.Columns.Count
        If areaCol >= col0 + 6 And ColRight(ws, areaCol + 1) > limit + 0.5 Then Exit Do
        areaCol = areaCol + 1
    Loop
    edge = ColRight(ws, areaCol)
    For i = 1 To n
        If e(i) > edge + 0.5 Then
            m = m + 1
            If m <= 3 Then res.cutCell = res.cutCell & IIf(m > 1, ", ", "") & Replace(ws.Cells(tx(i).r, tx(i).c).Address, "$", "")
            If m = 4 Then res.cutCell = res.cutCell & "..."
        End If
    Next i
    CoverTexts = areaCol
End Function

' Phan chu ky ben phai (dia danh ngay thang, quyen han, ho ten) go o mot cot: can giua cho thang nhau, khong bi cat o mep phai.
' Tra ve True neu da can giua ngay tai cot do (chu tran deu hai ben, con nam trong bang): khong phai noi vung in, bang khong bi thu nho.
' Khong du cho thi de SpreadSignature can giua qua cac cot cuoi cua vung in da noi.
Private Function CenterSignature(ByVal ws As Worksheet, ByVal sigStart As Long, ByVal lastRow As Long, ByVal lastCol As Long, _
                                 ByVal lastArea As Long, ByRef tx() As TText, ByVal n As Long) As Boolean
    Dim i As Long, k As Long, startCol As Long, mid As Double, tight As Boolean, rows As New Collection, v As Variant
    startCol = SignatureCol(ws, sigStart, lastRow, lastCol)
    If startCol = 0 Then Exit Function
    mid = ws.Cells(1, startCol).Left + ws.Columns(startCol).Width / 2
    For i = 1 To n
        If tx(i).r >= sigStart And tx(i).c = startCol And Not tx(i).Done Then
            If Not AloneToRight(ws, tx(i).r, startCol, lastArea) Then Exit Function
            If ws.Cells(1, startCol).Left + tx(i).w > ColRight(ws, lastArea) + 0.5 Then tight = True
            If mid + tx(i).w / 2 > ColRight(ws, lastArea) + 0.5 Or mid - tx(i).w / 2 < 0 Then Exit Function
            For k = startCol - 1 To 1 Step -1           ' ben trai phai trong toi het cho chu tran qua
                If ws.Cells(1, k).Left + ws.Columns(k).Width <= mid - tx(i).w / 2 Then Exit For
                If ws.Cells(tx(i).r, k).MergeCells Or Len(CStr(ws.Cells(tx(i).r, k).Formula)) > 0 Then Exit Function
            Next k
            rows.Add tx(i).r
        End If
    Next i
    If Not tight Then Exit Function                     ' viet tu cot do sang phai van vua: can giua qua cac cot cuoi dep hon
    For Each v In rows
        SetAlign ws.Cells(CLng(v), startCol), xlCenter
    Next v
    CenterSignature = True
End Function

' Cot dau cua phan chu ky ben phai (nua phai cua bang). 0: khong co.
Private Function SignatureCol(ByVal ws As Worksheet, ByVal sigStart As Long, ByVal lastRow As Long, ByVal lastCol As Long) As Long
    Dim r As Long, c As Long
    For r = sigStart To lastRow
        For c = lastCol \ 2 + 1 To lastCol
            If Not ws.Cells(r, c).MergeCells And Len(CStr(ws.Cells(r, c).text)) > 0 Then
                If SignatureCol = 0 Or c < SignatureCol Then SignatureCol = c
                Exit For
            End If
        Next c
    Next r
End Function

Private Function AloneToRight(ByVal ws As Worksheet, ByVal r As Long, ByVal c1 As Long, ByVal c2 As Long) As Boolean
    If ws.Cells(r, c1).MergeCells Or Len(CStr(ws.Cells(r, c1).text)) = 0 Then Exit Function
    AloneToRight = (Application.WorksheetFunction.CountA(ws.Range(ws.Cells(r, c1), ws.Cells(r, c2))) = 1)
End Function

Private Sub SetAlign(ByVal cell As Range, ByVal how As Long)
    If cell.HorizontalAlignment = how Then Exit Sub
    mAligns.Add cell.Address & "|" & CStr(cell.HorizontalAlignment)
    cell.HorizontalAlignment = how
End Sub

Private Sub SpreadSignature(ByVal ws As Worksheet, ByVal sigStart As Long, ByVal lastRow As Long, ByVal lastCol As Long, ByVal areaCol As Long)
    Dim r As Long, startCol As Long, one As Range
    startCol = SignatureCol(ws, sigStart, lastRow, lastCol)
    If startCol = 0 Or startCol >= areaCol Then Exit Sub
    For r = sigStart To lastRow
        If AloneToRight(ws, r, startCol, areaCol) Then
            If ws.Cells(r, startCol).HorizontalAlignment <> xlCenterAcrossSelection Then
                For Each one In ws.Range(ws.Cells(r, startCol), ws.Cells(r, areaCol)).Cells
                    SetAlign one, xlCenterAcrossSelection
                Next one
            End If
        End If
    Next r
End Sub

Private Sub FitMerged(ByVal ma As Range, ByVal inTable As Boolean)
    Dim src As Range, txt As String, needed As Double, cur As Double, lastR As Range, h As Double, k As Long
    Set src = ma.Cells(1, 1)
    txt = CStr(src.text)
    If Len(txt) = 0 Or ma.Width = 0 Or ma.Height = 0 Then Exit Sub
    If Not src.WrapText Then
        If Not inTable Then
            If SingleLineWidth(src, txt) <= ma.Width Then Exit Sub
        End If
        ma.WrapText = True
        mWrapCells.Add ma.Address
        mWrapN = mWrapN + 1
    End If
    needed = MeasureHeight(src, txt, ma.Width)
    cur = ma.Height
    If needed > cur + 0.5 Then
        ' gian hang cuoi cua vung gop (hang cuoi dang an thi lay hang hien gan nhat phia tren)
        For k = ma.rows.Count To 1 Step -1
            If Not RowHidden(ma.Row + k - 1) Then Exit For
        Next k
        If k = 0 Then Exit Sub
        Set lastR = ma.rows(k).EntireRow
        h = lastR.RowHeight + (needed - cur)
        If h > 409 Then h = 409
        lastR.RowHeight = h
    End If
End Sub

Private Function Scratch() As Range
    Set Scratch = ThisWorkbook.Worksheets(1).Cells(1, 1)
End Function

Private Sub CopyFont(ByVal src As Range, ByVal dst As Range)
    With dst.Font
        If Not IsNull(src.Font.name) Then .name = src.Font.name
        If Not IsNull(src.Font.Size) Then .Size = src.Font.Size
        If Not IsNull(src.Font.Bold) Then .Bold = src.Font.Bold
        If Not IsNull(src.Font.Italic) Then .Italic = src.Font.Italic
    End With
End Sub

Private Function SingleLineWidth(ByVal src As Range, ByVal txt As String) As Double
    Dim c As Range
    Set c = Scratch()
    c.Clear
    CopyFont src, c
    c.WrapText = False
    c.NumberFormat = "@"
    c.Value = txt
    c.EntireColumn.AutoFit
    SingleLineWidth = c.EntireColumn.Width
    c.Clear
    ThisWorkbook.saved = True
End Function

Private Function MeasureHeight(ByVal src As Range, ByVal txt As String, ByVal widthPts As Double) As Double
    Dim c As Range, k As Long, cw As Double
    Set c = Scratch()
    c.Clear
    c.EntireColumn.ColumnWidth = 10
    cw = 10
    For k = 1 To 3
        cw = cw * widthPts / c.EntireColumn.Width
        If cw > 255 Then cw = 255
        If cw < 1 Then cw = 1
        c.EntireColumn.ColumnWidth = cw
    Next k
    CopyFont src, c
    c.WrapText = True
    c.NumberFormat = "@"
    c.Value = txt
    c.EntireRow.AutoFit
    MeasureHeight = c.EntireRow.RowHeight
    c.Clear
    ThisWorkbook.saved = True
End Function

Private Function BaseFontSize(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal tableEnd As Long, ByVal firstCol As Long) As Double
    Dim r As Long
    BaseFontSize = ws.Parent.Styles("Normal").Font.Size
    r = headerRow + 1
    If headerRow = 0 Then r = 1
    If firstCol = 0 Then firstCol = 1
    If r <= tableEnd Then
        If Not IsNull(ws.Cells(r, firstCol).Font.Size) Then BaseFontSize = ws.Cells(r, firstCol).Font.Size
    End If
End Function

' ============================================================ Trang in

' Moi lan Excel hoi may in (dat trang in, dem trang) co the mat 1-2 giay voi may in mang: gui gop, hoi it lan nhat.
' addNumber: chac chan tu 2 trang, chan trang dang trong -> dat luon so trang trong cung goi.
' Tra ve False neu Excel khong nhan kho giay (may chua co may in, may in khong ho tro A4).
Private Function ApplyPageSetup(ByVal ws As Worksheet, ByVal orient As Long, ByVal area As String, _
                                ByVal headerRow As Long, ByVal headerEnd As Long, ByVal addNumber As Boolean) As Boolean
    Dim k As Long
    On Error Resume Next
    For k = 1 To 2
        ' lan 1 gui gop cho nhanh; mot muc loi thi Excel bo ca goi, nen lan 2 dat tung muc
        If k = 1 Then Application.PrintCommunication = False
        With ws.PageSetup
            .PaperSize = xlPaperA4
            .Orientation = orient
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = False
            .LeftMargin = Application.CentimetersToPoints(MARGIN_LEFT_CM)
            .RightMargin = Application.CentimetersToPoints(MARGIN_RIGHT_CM)
            .TopMargin = Application.CentimetersToPoints(MARGIN_TOP_CM)
            .BottomMargin = Application.CentimetersToPoints(MARGIN_BOTTOM_CM)
            .HeaderMargin = Application.CentimetersToPoints(0.8)
            .FooterMargin = Application.CentimetersToPoints(0.8)
            .CenterHorizontally = True
            .PrintArea = area
            If headerRow > 0 And headerEnd - headerRow < 10 Then .PrintTitleRows = "$" & headerRow & ":$" & headerEnd Else .PrintTitleRows = ""
            If addNumber Then If Len(mSt(mCount).ps(14)) = 0 Then .CenterFooter = FOOTER_TEXT
        End With
        Application.PrintCommunication = True
        ApplyPageSetup = (ws.PageSetup.PaperSize = xlPaperA4 And ws.PageSetup.Orientation = orient And ws.PageSetup.Zoom = False)
        If ApplyPageSetup Then Exit For
    Next k
End Function

' Tong chieu cao cac hang (sau khi thu nho) hon han mot trang giay.
Private Function SurelyManyPages(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal orient As Long, ByVal scaleF As Double) As Boolean
    Dim h As Double
    h = IIf(orient = xlLandscape, A4_SHORT_PT, A4_LONG_PT) - Application.CentimetersToPoints(MARGIN_TOP_CM + MARGIN_BOTTOM_CM)
    SurelyManyPages = ((ws.Cells(lastRow, 1).Top + ws.rows(lastRow).Height) * scaleF > h * 1.1)
End Function

Private Function PageCount(ByVal ws As Worksheet) As Long
    On Error Resume Next
    PageCount = 0
    PageCount = ws.PageSetup.pages.Count
    If PageCount = 0 Then PageCount = ws.HPageBreaks.Count + 1
End Function

Private Function HasPageNumber(ByVal ws As Worksheet) As Boolean
    On Error Resume Next
    With ws.PageSetup
        HasPageNumber = InStr(1, .LeftHeader & .CenterHeader & .RightHeader & .LeftFooter & .CenterFooter & .RightFooter, "&P", vbTextCompare) > 0
    End With
End Function

' Tu 2 trang: danh so o giua chan trang, tru khi nguoi dung da co so trang hoac da ghi gi o chan trang.
Private Sub NumberPages(ByVal ws As Worksheet, ByVal pages As Long)
    On Error Resume Next
    If pages >= 2 Then
        If Len(ws.PageSetup.CenterFooter) = 0 And Not HasPageNumber(ws) Then ws.PageSetup.CenterFooter = FOOTER_TEXT
    ElseIf ws.PageSetup.CenterFooter = FOOTER_TEXT Then
        ws.PageSetup.CenterFooter = ""
    End If
End Sub

' Neu phan chu ky bi tach khoi cuoi bang, ngat trang truoc 3 dong cuoi bang de keo xuong chung trang.
Private Sub KeepSignatureTogether(ByVal ws As Worksheet, ByVal headerEnd As Long, ByVal tableEnd As Long, _
                                  ByVal sigStart As Long, ByVal lastRow As Long)
    Dim prevView As Long, hb As HPageBreak, need As Boolean, newBr As Long
    On Error GoTo Done
    prevView = ActiveWindow.View
    ActiveWindow.View = xlPageBreakPreview              ' xem thuong: HPageBreaks co the thieu cac trang chua hien
    For Each hb In ws.HPageBreaks
        If hb.Location.Row > tableEnd And hb.Location.Row <= lastRow Then need = True
    Next hb
    If need Then
        newBr = tableEnd - 2
        If newBr > headerEnd + 1 Then
            ws.HPageBreaks.Add Before:=ws.Cells(newBr, 1)
            mBreaks.Add newBr
        End If
    End If
Done:
    On Error Resume Next
    If prevView > 0 Then ActiveWindow.View = prevView
End Sub

' ============================================================ Hoan tac

Private Sub SaveState(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal lastCol As Long, ByVal dataRow As Long, ByVal dataCol As Long)
    Dim i As Long, k As Long
    k = mCount + 1
    If k = 1 Then ReDim mSt(1 To 1) Else ReDim Preserve mSt(1 To k)
    ReDim mSt(k).colW(1 To lastCol)
    ReDim mSt(k).rowH(1 To lastRow)
    Set mSt(k).ws = ws
    mSt(k).lastRow = lastRow
    mSt(k).lastCol = lastCol
    mSt(k).dataRow = dataRow
    mSt(k).dataCol = dataCol
    For i = 1 To lastCol
        mSt(k).colW(i) = ws.Columns(i).ColumnWidth
    Next i
    For i = 1 To lastRow
        mSt(k).rowH(i) = ws.rows(i).RowHeight
    Next i
    Set mWrapCells = New Collection
    Set mBreaks = New Collection
    Set mAligns = New Collection
    Set mJoins = New Collection
    mWrapN = 0
    mMeasured = 0
    Set mSt(k).wraps = mWrapCells
    Set mSt(k).joins = mJoins
    Set mSt(k).breaks = mBreaks
    Set mSt(k).aligns = mAligns
    On Error Resume Next
    With ws.PageSetup
        mSt(k).ps(1) = .Orientation
        mSt(k).ps(2) = .Zoom
        mSt(k).ps(3) = .FitToPagesWide
        mSt(k).ps(4) = .FitToPagesTall
        mSt(k).ps(5) = .LeftMargin
        mSt(k).ps(6) = .RightMargin
        mSt(k).ps(7) = .TopMargin
        mSt(k).ps(8) = .BottomMargin
        mSt(k).ps(9) = .HeaderMargin
        mSt(k).ps(10) = .FooterMargin
        mSt(k).ps(11) = .CenterHorizontally
        mSt(k).ps(12) = .PrintArea
        mSt(k).ps(13) = .PrintTitleRows
        mSt(k).ps(14) = .CenterFooter
        mSt(k).ps(15) = .PaperSize
    End With
    mCount = k
End Sub

Private Sub RestoreSheet(ByRef st As TSheetState)
    Dim i As Long, v As Variant, ws As Worksheet, k As Long, showBreaks As Boolean, f As Variant
    On Error Resume Next
    Set ws = st.ws
    showBreaks = ws.DisplayPageBreaks
    ws.DisplayPageBreaks = False
    For Each v In st.breaks
        ws.rows(CLng(v)).PageBreak = xlPageBreakNone
    Next v
    For Each v In st.joins
        ws.Range(CStr(v(0))).UnMerge
    Next v
    For Each v In st.wraps
        ws.Range(CStr(v)).WrapText = False
    Next v
    For Each v In st.joins
        f = v(1)
        For i = 1 To UBound(f)
            PutCellFormat ws.Range(CStr(v(0))).Cells(1, i), f(i)
        Next i
    Next v
    For Each v In st.aligns
        ws.Range(Split(CStr(v), "|")(0)).HorizontalAlignment = CLng(Split(CStr(v), "|")(1))
    Next v
    For i = 1 To st.lastCol
        If ws.Columns(i).ColumnWidth <> st.colW(i) Then ws.Columns(i).ColumnWidth = st.colW(i)
    Next i
    ' hang von tu gian thi tra ve tu gian; chi dat chieu cao co dinh cho hang khac voi muc tu gian
    AutoFitVisible ws, 1, st.lastRow
    For i = 1 To st.lastRow
        If ws.rows(i).RowHeight <> st.rowH(i) Then ws.rows(i).RowHeight = st.rowH(i)
    Next i
    For k = 1 To 2
        If k = 1 Then Application.PrintCommunication = False
        With ws.PageSetup
            .PaperSize = st.ps(15)
            .Orientation = st.ps(1)
            .Zoom = False
            .FitToPagesWide = st.ps(3)
            .FitToPagesTall = st.ps(4)
            .Zoom = st.ps(2)
            .LeftMargin = st.ps(5)
            .RightMargin = st.ps(6)
            .TopMargin = st.ps(7)
            .BottomMargin = st.ps(8)
            .HeaderMargin = st.ps(9)
            .FooterMargin = st.ps(10)
            .CenterHorizontally = st.ps(11)
            .PrintArea = st.ps(12)
            .PrintTitleRows = st.ps(13)
            .CenterFooter = st.ps(14)
        End With
        Application.PrintCommunication = True
        If ws.PageSetup.Orientation = st.ps(1) And ws.PageSetup.PrintArea = st.ps(12) And ws.PageSetup.CenterFooter = st.ps(14) Then Exit For
    Next k
    If ws.PageSetup.FitToPagesTall <> st.ps(4) Then
        ws.PageSetup.FitToPagesTall = st.ps(4)
        ws.PageSetup.Zoom = st.ps(2)
    End If
    ws.DisplayPageBreaks = showBreaks
End Sub

Private Function SheetAlive(ByVal ws As Worksheet) As Boolean
    On Error Resume Next
    SheetAlive = (Len(ws.name) > 0)
End Function

Private Sub RegisterUndo()
    On Error Resume Next
    Application.OnUndo U("Ho\u00E0n t\u00E1c chu\u1EA9n h\u00F3a trang in"), "'" & ThisWorkbook.name & "'!UndoPrintNormalization"
End Sub

Public Sub UndoPrintNormalization()
    Dim i As Long, alive As Long, changed As String, r As Long, c As Long
    If mCount = 0 Then
        msg U("Ch\u01B0a c\u00F3 l\u1EA7n chu\u1EA9n h\u00F3a trang in n\u00E0o \u0111\u1EC3 ho\u00E0n t\u00E1c (ho\u1EB7c Excel \u0111\u00E3 \u0111\u01B0\u1EE3c \u0111\u00F3ng)."), vbExclamation, XTitle()
        Exit Sub
    End If
    For i = 1 To mCount
        If SheetAlive(mSt(i).ws) Then
            alive = alive + 1
            If Not DataBounds(mSt(i).ws, r, c) Then r = 0
            If r <> mSt(i).dataRow Or c <> mSt(i).dataCol Then changed = changed & IIf(Len(changed) > 0, ", ", "") & mSt(i).ws.name
        End If
    Next i
    If alive = 0 Then
        mCount = 0
        msg U("T\u1EC7p v\u1EEBa chu\u1EA9n h\u00F3a \u0111\u00E3 \u0111\u00F3ng n\u00EAn kh\u00F4ng ho\u00E0n t\u00E1c \u0111\u01B0\u1EE3c n\u1EEFa."), vbExclamation, XTitle()
        Exit Sub
    End If
    If Len(changed) > 0 Then
        If msg(U("Sau khi chu\u1EA9n h\u00F3a, b\u1EA3ng \u0111\u00E3 th\u00EAm ho\u1EB7c b\u1EDBt d\u00F2ng, c\u1ED9t (trang t\u00EDnh: ") & changed & U("). Ho\u00E0n t\u00E1c b\u00E2y gi\u1EDD c\u00F3 th\u1EC3 l\u00E0m l\u1EC7ch \u0111\u1ED9 r\u1ED9ng c\u1ED9t, chi\u1EC1u cao h\u00E0ng.") & _
               vbCrLf & vbCrLf & U("V\u1EABn ho\u00E0n t\u00E1c?"), vbExclamation Or vbYesNo, XTitle()) <> vbYes Then Exit Sub
    End If
    BeginRun
    For i = 1 To mCount
        If SheetAlive(mSt(i).ws) Then RestoreSheet mSt(i)
    Next i
    EndRun
    mCount = 0
    msg U("\u0110\u00E3 tr\u1EA3 ") & IIf(alive > 1, alive & U(" trang t\u00EDnh"), U("trang t\u00EDnh")) & U(" v\u1EC1 nh\u01B0 tr\u01B0\u1EDBc l\u1EA7n chu\u1EA9n h\u00F3a trang in g\u1EA7n nh\u1EA5t."), vbInformation, XTitle()
End Sub
