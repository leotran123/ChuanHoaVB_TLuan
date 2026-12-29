Attribute VB_Name = "modCheck"
Option Explicit

' Nut "Chi kiem tra": so van ban dang mo voi quy dinh the thuc roi liet ke cho sai o khung ben phai (frmKiemTra).
' KHONG sua van ban dang mo. Cach lam:
'  1. Mo mot ban sao an, cho buoc chuan hoa chay tren ban sao de biet tung dong la thanh phan gi: NormalizeDocument
'     goi CheckNote (thanh phan, chu) va CheckLine (loi ve chu: thieu so 0, thua dau hai cham...). dong ban sao.
'  2. Tim dung cac dong do trong van ban goc, doc dinh dang va so voi KHOANG cho phep cua quy dinh (khong so voi tuy
'     chon rieng cua don vi): gia tri nam trong khoang thi khong neu.
' Khoi dang: HD 05-HD/VPTW ngay 27/5/2026 (Phu luc 2). Khoi Nha nuoc, MTTQ: Nd 30/2020/Nd-CP (Phu luc I).

Public Const CK_BAD As Long = 1         ' sai quy dinh
Public Const CK_SEE As Long = 2         ' nen xem lai

Public gCheckOnly As Boolean            ' NormalizeDocument dang chay tren ban sao de kiem tra
Public gCheckBlock As Long
Public gCheckDetected As Long
Public gCheckHeadOnly As Boolean        ' kho ngang: chi kiem tra phan dau
Public gCheckOldFont As Boolean         ' van ban dung phong TCVN3 (.VnTime...): chua doc duoc chu o van ban goc
Public gCheckError As String

Private Const PLACE_MAX As Long = 200
Private Const READ_MAX As Long = 9000   ' chot chan so lan doc dinh dang (van ban rat dai, dinh dang lon xon)
Private Const P_SIZE As Long = 1
Private Const P_ALIGN As Long = 2
Private Const P_FIRST As Long = 3
Private Const P_SPACE As Long = 4
Private Const P_LINE As Long = 5
Private Const P_FONT As Long = 6
Private Const P_COLOR As Long = 7
Private Const P_MARK As Long = 8
Private Const P_BOLD As Long = 9
Private Const P_ITAL As Long = 10

' Mot dong chu cua van ban goc (doan co Shift+Enter gom nhieu dong)
Private Type TLine
    p0 As Long          ' vi tri dau, cuoi cua doan
    p1 As Long
    a As Long           ' dong bat dau o ky tu thu may cua doan (tu 1)
    one As Boolean      ' doan chi co mot dong nay
    first As Boolean    ' dong dau cua doan
    raw As String
    txt As String
    key As String       ' chi chu va so, viet hoa (de so khop)
    comp As String      ' thanh phan da nhan ra
    tbl As Long         ' bang thu may (0: ngoai bang)
    al As Long          ' can le (-1: chua doc)
    hd As Boolean       ' de muc I, II, III...
End Type

' Cho cua mot thanh phan trong van ban goc: cac ky tu k1..k2 (tinh theo key) cua dong ln
Private Type TSpot
    comp As String
    ln As Long
    k1 As Long
    k2 As Long
End Type

Private Type TIssue
    kind As Long
    comp As String
    txt As String
    rule As String
    n As Long
    pos As Long
    places As Collection
End Type

Private mDoc As Document
Private mParty As Boolean
Private mL() As TLine
Private mLn As Long
Private mS() As TSpot
Private mSn As Long
Private mIs() As TIssue
Private mN As Long
Private mNotes As Collection
Private mAsked As Collection
Private mIndex As Object                ' key -> cac dong co key do
Private mParas As Object                ' key cua ca doan (doan co Shift+Enter) -> "dong dau dong cuoi"
Private mTone As Variant                ' cap van dat dau kieu moi -> kieu cu (HOA -> HOA)
Private mReads As Long
Private mTocS As Long
Private mTocE As Long
Private mShp() As Long                  ' cho neo cua cac hinh khong co chu (duong ke...)
Private mShpN As Long
Private mName As String
Private mSeconds As Single
Private mPnState As Long                ' so trang: 0 khong xet, 1 chua co, 2 o cuoi trang, 3 o dau trang
Private mPnAlign As Long
Private mPnSize As Single
Private mPnFirst As Boolean             ' trang dau dang hien so
Private mPg() As Single                 ' tung section: huong giay, rong, cao, le tren, duoi, trai (ca gay), phai
Private mPgN As Long
Private mCode() As Long                 ' vung ma cua cac truong (HYPERLINK "...", PAGE...): chu khong hien ra
Private mCodeN As Long                  ' -1: chua doc

' ============================================================ Ghi nhan tu NormalizeDocument (chay tren ban sao)

' Dong chu s la thanh phan comp (ma: xem CompName).
Public Sub CheckNote(ByVal comp As String, ByVal s As String)
    If Not gCheckOnly Then Exit Sub
    If mNotes Is Nothing Then Exit Sub
    mNotes.Add Array(comp, s)
End Sub

' Loi ve chu do buoc chuan hoa phat hien: "loai|ma thanh phan|dang sai the nao|quy dinh".
Public Sub CheckLine(ByVal chk As String)
    If Not gCheckOnly Or Len(chk) = 0 Then Exit Sub
    If mAsked Is Nothing Then Exit Sub
    mAsked.Add chk
End Sub

' ============================================================ diem vao

' Nut "Chi kiem tra" tren Ribbon.
Public Sub ShowCheckPanel()
    Dim doc As Document
    If Not GetReadableDocument(doc, U("Ki\u1EC3m tra th\u1EC3 th\u1EE9c")) Then Exit Sub
    CloseCheckPanel
    If RunCheck(doc) < 0 Then
        msg U("Ch\u01B0a ki\u1EC3m tra \u0111\u01B0\u1EE3c v\u0103n b\u1EA3n n\u00E0y: ") & gCheckError & vbCrLf & U("V\u0103n b\u1EA3n \u0111ang m\u1EDF kh\u00F4ng b\u1ECB thay \u0111\u1ED5i."), vbExclamation, U("Ki\u1EC3m tra th\u1EC3 th\u1EE9c")
        Exit Sub
    End If
    frmKiemTra.Start doc
    frmKiemTra.show vbModeless
End Sub

Public Sub CloseCheckPanel()
    Dim f As Object
    For Each f In VBA.UserForms
        If typeName(f) = "frmKiemTra" Then Unload f: Exit Sub
    Next f
End Sub

' Kiem tra co hien cua so tien trinh. Tra ve so loi; -1 neu khong kiem tra duoc.
Public Function RunCheck(ByVal doc As Document) As Long
    ProgShow doc.name, True
    RunCheck = CheckDocument(doc)
    ProgClose
End Function

' Nhu GetEditableDocument nhung nhan ca van ban dang khoa sua (chi doc, khong sua).
Public Function GetReadableDocument(ByRef doc As Document, ByVal title As String) As Boolean
    Dim pv As Object
    On Error Resume Next
    Set pv = Application.ActiveProtectedViewWindow
    On Error GoTo 0
    If Not pv Is Nothing Then
        msg U("V\u0103n b\u1EA3n \u0111ang m\u1EDF \u1EDF ch\u1EBF \u0111\u1ED9 Ch\u1EC9 xem (Protected View), add-in ch\u01B0a \u0111\u1ECDc \u0111\u01B0\u1EE3c.") & vbCrLf & _
            U("B\u1EA5m n\u00FAt Enable Editing (Cho ph\u00E9p ch\u1EC9nh s\u1EEDa) tr\u00EAn thanh m\u00E0u v\u00E0ng \u1EDF \u0111\u1EA7u v\u0103n b\u1EA3n r\u1ED3i b\u1EA5m l\u1EA1i. ") & _
            U("Add-in ch\u1EC9 ki\u1EC3m tra, kh\u00F4ng s\u1EEDa v\u0103n b\u1EA3n."), vbExclamation, title
        Exit Function
    End If
    If Documents.Count = 0 Then
        msg U("Ch\u01B0a c\u00F3 v\u0103n b\u1EA3n n\u00E0o \u0111ang m\u1EDF."), vbExclamation, title
        Exit Function
    End If
    Set doc = ActiveDocument
    GetReadableDocument = True
End Function

' Kiem tra doc, ghi ket qua vao module (doc bang cac ham Check...). Tra ve so loi; -1 neu khong kiem tra duoc.
Public Function CheckDocument(ByVal doc As Document) As Long
    Dim work As Document, path As String, wasSaved As Boolean, t0 As Single
    t0 = Timer
    mN = 0: ReDim mIs(1 To 8)
    mSn = 0: ReDim mS(1 To 32)
    mLn = 0: ReDim mL(1 To 256)
    mReads = 0: mCodeN = -1
    Set mNotes = New Collection
    Set mAsked = New Collection
    Set mDoc = doc
    mName = doc.name
    gCheckError = "": gCheckHeadOnly = False: gCheckOldFont = False: gCheckBlock = 0: gCheckDetected = 0
    wasSaved = doc.Saved
    On Error GoTo Fail
    Application.ScreenUpdating = False
    ProgStep 1
    Set work = OpenCopy(doc, path)
    ReadPageSetup work
    ReadPageNumber work
    gCheckOnly = True
    NormalizeDocument work
    gCheckOnly = False
    CloseCopy work, path
    Set work = Nothing
    BackTo doc
    If Len(gCheckError) = 0 And gCheckBlock > 0 Then
        mParty = IsPartyBlock(gCheckBlock)
        ProgStep 5
        ReadLines
        ReadShapes
        LocateNotes
        PlaceAsked
        If Not gCheckHeadOnly Then CheckPage: CheckPageNumber
        If Not gCheckOldFont Then
            CheckParts
            CheckRules
            ProgStep 6
            If Not gCheckHeadOnly Then CheckBody
            CheckSign
        End If
        CheckFonts
        CheckLeftovers
        ProgStep 7
        SortIssues
    End If
done:
    On Error Resume Next
    gCheckOnly = False
    If Not work Is Nothing Then CloseCopy work, path: BackTo doc
    If wasSaved And Not doc.Saved Then doc.Saved = True
    ReDim mL(1 To 1): Set mIndex = Nothing: Set mParas = Nothing
    Set mNotes = Nothing: Set mAsked = Nothing
    Application.ScreenUpdating = True
    mSeconds = Timer - t0
    CheckDocument = IIf(Len(gCheckError) > 0, -1, mN)
    Exit Function
Fail:
    gCheckOnly = False
    gCheckError = Err.Description & U(" (m\u00E3 ") & Err.Number & ")"
    Resume done
End Function

' Bo ket qua (khi dong khung): cac cho da ghi la Range cua van ban, giu lai lam Word phai theo doi.
Public Sub CheckRelease()
    mN = 0
    ReDim mIs(1 To 1)
    ReDim mL(1 To 1)
    Set mDoc = Nothing
End Sub

Private Sub BackTo(ByVal doc As Document)
    On Error Resume Next
    If Not ActiveDocument Is doc Then doc.Activate
End Sub

' ============================================================ Ban sao an

' Ban sao lay tu van ban dANG MO (ke ca phan chua luu), ghi ra tep tam roi mo an, tat macro.
Private Function OpenCopy(ByVal doc As Document, ByRef path As String) As Document
    Dim xml As String, st As Object, fso As Object, sec As Long, al As Long, d As Document, en As Long, ed As String
    DropOldCopies
    xml = doc.WordOpenXML
    xml = CutTag(xml, "<w:documentProtection", "/>")        ' ban sao phai sua duoc; van ban goc van khoa
    xml = CutTag(xml, "<w:writeProtection", "/>")
    xml = CutTag(xml, "<w:attachedTemplate", "/>")          ' tep mau o o mang khong con: Word cho rat lau
    xml = CutTag(xml, "<w:mailMerge>", "</w:mailMerge>")
    Set fso = CreateObject("Scripting.FileSystemObject")
    Do                                                      ' hai Word cung kiem tra mot luc: khong duoc trung ten
        path = fso.GetSpecialFolder(2).path & "\TTVB_kiemtra_" & Format$(Now, "yymmddhhnnss") & "_" & Replace(fso.GetTempName, ".tmp", "") & ".xml"
    Loop While fso.FileExists(path)
    Set st = fso.CreateTextFile(path, True, True)           ' ghi UTF-16 (co BOM), Word tu nhan
    st.Write xml
    st.Close
    xml = ""
    sec = Application.AutomationSecurity
    al = Application.DisplayAlerts
    On Error Resume Next
    Application.AutomationSecurity = 3                      ' khong chay macro co trong van ban
    Application.DisplayAlerts = wdAlertsNone
    Set d = Documents.Open(FileName:=path, ConfirmConversions:=False, ReadOnly:=False, AddToRecentFiles:=False, Visible:=False)
    en = Err.Number: ed = Err.Description
    Application.DisplayAlerts = al
    Application.AutomationSecurity = sec
    If d Is Nothing Then fso.DeleteFile path, True          ' tep tam chua noi dung van ban: khong de lai tren may
    On Error GoTo 0
    If d Is Nothing Then Err.Raise IIf(en = 0, 5, en), , IIf(Len(ed) = 0, U("kh\u00F4ng m\u1EDF \u0111\u01B0\u1EE3c b\u1EA3n sao"), ed)
    d.TrackRevisions = False
    ' Vet sua chua chap nhan: de nguyen, xem cung mot kieu voi ban goc (co hien chu da xoa hay khong) de chu hai ben khop.
    ' Khong dung AcceptAll: Word xet quyen sua theo van ban dANG CHON, ban goc khoa sua thi ban sao cung bi tu choi.
    If d.Revisions.Count > 0 Then SameMarkup d, doc
    Set OpenCopy = d
End Function

Private Sub SameMarkup(ByVal d As Document, ByVal doc As Document)
    On Error Resume Next
    d.ActiveWindow.View.ShowRevisionsAndComments = doc.ActiveWindow.View.ShowRevisionsAndComments
    d.ActiveWindow.View.RevisionsFilter.Markup = doc.ActiveWindow.View.RevisionsFilter.Markup
    d.ActiveWindow.View.RevisionsFilter.View = doc.ActiveWindow.View.RevisionsFilter.View
End Sub

Private Sub CloseCopy(ByVal d As Document, ByVal path As String)
    On Error Resume Next
    d.Close wdDoNotSaveChanges
    CreateObject("Scripting.FileSystemObject").DeleteFile path, True
End Sub

' Don ban sao con sot cua lan truoc (Word bi tat giua chung) vi co noi dung van ban; moi lan mo Word don mot lan.
' Moi chua qua 1 ngay thi de yen: co the la cua mot Word khac dang kiem tra. ShortPath: Dir khong doc duoc duong dan co dau.
Public Sub DropOldCopies()
    Static done As Boolean
    Dim fso As Object, base As String, f As String, s As String, t As Date, v As Variant, guard As Long
    If done Then Exit Sub
    done = True
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    base = fso.GetSpecialFolder(2).ShortPath & "\"
    f = Dir$(base & "*VB_kiemtra_*.xml", vbHidden)          ' ca tep khoa an ~$VB_kiemtra_... cua Word
    Do While Len(f) > 0 And guard < 500
        guard = guard + 1
        t = Now
        t = FileDateTime(base & f)                          ' khong doc duoc thi coi nhu moi
        If Now - t > 1 Then s = s & "|" & f
        f = Dir$()
    Loop
    For Each v In Split(Mid$(s, 2), "|")
        fso.DeleteFile base & v, True
    Next v
End Sub

' Bo moi doan tu chu mo dau a toi het chu b trong chuoi XML.
Private Function CutTag(ByVal s As String, ByVal a As String, ByVal b As String) As String
    Dim i As Long, j As Long, guard As Long
    i = InStr(1, s, a, vbBinaryCompare)
    Do While i > 0 And guard < 20
        guard = guard + 1
        j = InStr(i, s, b, vbBinaryCompare)
        If j = 0 Then Exit Do
        s = Left$(s, i - 1) & Mid$(s, j + Len(b))
        i = InStr(1, s, a, vbBinaryCompare)
    Loop
    CutTag = s
End Function

' Kho giay, le trang: doc o ban sao truoc khi chuan hoa (van ban dang khoa sua: Word khong cho ca dOC PageSetup).
Private Sub ReadPageSetup(ByVal d As Document)
    Dim i As Long
    mPgN = d.Sections.Count
    If mPgN > 40 Then mPgN = 40
    ReDim mPg(1 To mPgN, 1 To 7)
    For i = 1 To mPgN
        With d.Sections(i).PageSetup
            mPg(i, 1) = .Orientation
            mPg(i, 2) = ToMm(.PageWidth): mPg(i, 3) = ToMm(.PageHeight)
            mPg(i, 4) = ToMm(.TopMargin): mPg(i, 5) = ToMm(.BottomMargin)
            mPg(i, 6) = ToMm(.LeftMargin + .Gutter): mPg(i, 7) = ToMm(.RightMargin)
        End With
    Next i
End Sub

' So trang: doc o ban sao (cham vao dau trang / chan trang cua van ban goc co the lam Word tao dau trang trong).
Private Sub ReadPageNumber(ByVal d As Document)
    Dim i As Long, r As Range, hf As HeaderFooter
    mPnState = 0: mPnFirst = False
    On Error GoTo done
    If d.ComputeStatistics(wdStatisticPages) < 2 Then Exit Sub
    For i = 1 To d.Sections.Count
        If i > 10 Then Exit For
        Set hf = d.Sections(i).Headers(wdHeaderFooterPrimary)
        If FloatingNumber(hf) Then Exit Sub                 ' so trang nam trong o ve: khong ket luan vi tri
        Set r = PageField(hf)
        If Not r Is Nothing Then
            mPnAlign = r.ParagraphFormat.Alignment
            If hf.Range.Frames.Count > 0 And hf.PageNumbers.Count > 0 Then mPnAlign = hf.PageNumbers(1).Alignment    ' so trang trong khung (Insert Page Number kieu cu)
            mPnSize = r.Font.size
            mPnState = 3
            Exit For
        End If
    Next i
    If mPnState = 0 Then
        Set hf = d.Sections(1).Footers(wdHeaderFooterPrimary)
        If FloatingNumber(hf) Or Not PageField(hf) Is Nothing Then mPnState = 2 Else mPnState = 1
        Exit Sub
    End If
    If d.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = 0 Then
        Set hf = d.Sections(1).Headers(wdHeaderFooterPrimary)
    Else
        Set hf = d.Sections(1).Headers(wdHeaderFooterFirstPage)
    End If
    mPnFirst = Not (PageField(hf) Is Nothing)
    Exit Sub
done:
    mPnState = 0
End Sub

' Ket qua cua truong PAGE trong dau trang / chan trang; bo qua truong nam trong IF (tu an o trang dau).
Private Function PageField(ByVal hf As HeaderFooter) As Range
    Dim f As Field
    On Error Resume Next
    For Each f In hf.Range.Fields
        If f.Type = wdFieldIf Then Set PageField = Nothing: Exit Function
        If f.Type = wdFieldPage And PageField Is Nothing Then Set PageField = f.result
    Next f
End Function

Private Function FloatingNumber(ByVal hf As HeaderFooter) As Boolean
    Dim shp As Shape, f As Field
    On Error Resume Next
    For Each shp In hf.Range.ShapeRange
        For Each f In shp.TextFrame.TextRange.Fields
            If f.Type = wdFieldPage Then FloatingNumber = True: Exit Function
        Next f
    Next shp
End Function

' ============================================================ doc cac dong cua van ban goc

Private Sub ReadLines()
    Dim p As Paragraph, r As Range, raw As String, parts As Variant, k As Long, a As Long, n0 As Long, n1 As Long
    Dim nt As Long, i As Long, ti As Long, tb As Long, tS() As Long, tE() As Long, key As String
    nt = mDoc.Tables.Count
    ReDim tS(0 To nt): ReDim tE(0 To nt)
    For i = 1 To nt
        Set r = mDoc.Tables(i).Range
        tS(i) = r.Start: tE(i) = r.End
    Next i
    TocBounds mDoc, mTocS, mTocE
    Set mIndex = CreateObject("Scripting.Dictionary")
    Set mParas = CreateObject("Scripting.Dictionary")
    ti = 1
    For Each p In mDoc.Paragraphs
        Set r = p.Range
        n0 = r.Start: n1 = r.End
        raw = r.text
        Do While Len(raw) > 0
            If InStr(vbCr & Chr(7), Right$(raw, 1)) = 0 Then Exit Do
            raw = Left$(raw, Len(raw) - 1)
        Loop
        raw = Replace(Replace(raw, Chr(12), " "), Chr(14), " ")     ' ngat trang, ngat cot dinh trong doan: giu dung vi tri cac chu sau
        Do While ti <= nt
            If tE(ti) > n0 Then Exit Do
            ti = ti + 1
        Loop
        tb = 0
        If ti <= nt Then If n0 >= tS(ti) Then tb = ti
        If InStr(raw, Chr(11)) > 0 Then
            parts = Split(raw, Chr(11))
            key = KeyOf(raw)
            If Len(key) > 0 And Not mParas.Exists(key) Then mParas.Add key, (mLn + 1) & " " & (mLn + UBound(parts) + 1)
        Else
            parts = Array(raw)
        End If
        a = 1
        For k = 0 To UBound(parts)
            mLn = mLn + 1
            If mLn > UBound(mL) Then ReDim Preserve mL(1 To UBound(mL) * 2)
            mL(mLn).p0 = n0: mL(mLn).p1 = n1: mL(mLn).a = a
            mL(mLn).one = (UBound(parts) = 0)
            mL(mLn).first = (k = 0)
            mL(mLn).raw = parts(k)
            mL(mLn).txt = CleanText(parts(k))
            mL(mLn).comp = "": mL(mLn).tbl = tb: mL(mLn).al = -1: mL(mLn).hd = False
            key = ""
            If Len(mL(mLn).txt) > 0 And Len(mL(mLn).txt) <= 450 Then key = KeyOf(mL(mLn).txt)
            mL(mLn).key = key
            If Len(key) > 0 Then
                If mIndex.Exists(key) Then mIndex(key) = mIndex(key) & " " & mLn Else mIndex.Add key, CStr(mLn)
            End If
            a = a + Len(parts(k)) + 1
        Next k
    Next p
End Sub

' Cho neo cua cac hinh khong co chu (duong ke, hinh khoi, anh noi); o chu (Text Box) co chu thi khong tinh.
Private Sub ReadShapes()
    Dim shp As Shape, t As Boolean, a As Long, guard As Long
    mShpN = 0
    ReDim mShp(1 To 200)
    On Error Resume Next
    For Each shp In mDoc.Shapes
        guard = guard + 1
        If guard > 200 Then Exit Sub
        t = False: a = -1
        t = shp.TextFrame.HasText
        a = shp.anchor.Start
        If Not t And a >= 0 Then mShpN = mShpN + 1: mShp(mShpN) = a
    Next shp
End Sub

Private Function IsKeyChar(ByVal ch As String) As Boolean
    IsKeyChar = (UCase$(ch) <> LCase$(ch)) Or (ch >= "0" And ch <= "9")
End Function

' Khoa so khop: chi giu chu va so, viet hoa, dau thanh oa/oe/uy ve mot kieu.
Public Function KeyOf(ByVal s As String) As String
    Dim i As Long, n As Long, ch As String, up As String, low As String, buf As String, v As Variant
    If HasLooseMark(s) Then s = ComposeVn(s)
    up = UCase$(s): low = LCase$(s)
    buf = Space$(Len(s))
    For i = 1 To Len(s)
        ch = Mid$(up, i, 1)
        If ch <> Mid$(low, i, 1) Or (ch >= "0" And ch <= "9") Then
            n = n + 1
            Mid$(buf, n, 1) = ch
        End If
    Next i
    buf = Left$(buf, n)
    If n >= 2 Then
        If IsEmpty(mTone) Then mTone = TonePairs()
        For Each v In mTone
            If InStr(1, buf, v(0), vbBinaryCompare) > 0 Then buf = Replace(buf, v(0), v(1))
        Next v
    End If
    KeyOf = buf
End Function

Private Function HasLetters(ByVal s As String) As Boolean
    Dim i As Long
    For i = 1 To Len(s)
        If IsKeyChar(Mid$(s, i, 1)) Then HasLetters = True: Exit Function
    Next i
End Function

' ============================================================ Tim thanh phan trong van ban goc

' 1: phan dau (bang tieu de); 2: ten loai, trich yeu, Kinh gui; 3: Noi nhan, chu ky.
Private Function Phase(ByVal comp As String) As Long
    Select Case comp
        Case "TENLOAI", "TRICHYEU", "GHICHU", "KINHGUI", "KGDONG": Phase = 2
        Case "NNNHAN", "NNDONG", "QUYENHAN", "CHUCVU", "HOTEN", "KYGHICHU": Phase = 3
        Case Else: Phase = 1
    End Select
End Function

Private Sub LocateNotes()
    Dim v As Variant, ph As Long, ptr As Long, anchor As Long, i As Long, key As String, ln As Long, k As Long
    Dim comp As String, near As Long, w As Variant
    ptr = 1
    anchor = mLn
    For i = 1 To mLn
        If Len(mL(i).txt) > 0 And Len(mL(i).txt) < 60 Then
            If IsRecvLabel(mL(i).txt) Then
                If mL(i).tbl = 0 Then anchor = i: Exit For
                If Not IsListTable(mDoc.Tables(mL(i).tbl)) Then anchor = i: Exit For      ' khong phai bang phan phat "Noi nhan | So ban"
            End If
        End If
    Next i
    For Each v In mNotes
        comp = CStr(v(0))
        key = KeyOf(CStr(v(1)))
        If Len(key) > 0 Then
            ph = Phase(comp)
            near = Choose(ph, 1, ptr, anchor)
            ln = FindLine(key, ph, near)
            If ln > 0 Then
                AddSpot comp, ln, 1, Len(mL(ln).key)
            ElseIf mParas.Exists(key) Then
                ' ca doan (co Shift+Enter) la mot thanh phan: ghi tung dong cua doan
                w = Split(mParas(key), " ")
                For i = CLng(w(0)) To CLng(w(1))
                    If Len(mL(i).key) > 0 And Len(mL(i).comp) = 0 Then AddSpot comp, i, 1, Len(mL(i).key): ln = i
                Next i
            Else
                ln = FindPart(key, ph, near, k)
                If ln > 0 Then AddSpot comp, ln, k, k + Len(key) - 1
            End If
            If ph = 2 And ln > 0 Then ptr = ln
        End If
    Next v
End Sub

Private Sub AddSpot(ByVal comp As String, ByVal ln As Long, ByVal k1 As Long, ByVal k2 As Long)
    mSn = mSn + 1
    If mSn > UBound(mS) Then ReDim Preserve mS(1 To UBound(mS) * 2)
    mS(mSn).comp = comp: mS(mSn).ln = ln: mS(mSn).k1 = k1: mS(mSn).k2 = k2
    mL(ln).comp = comp
End Sub

' Dong co dung khoa key: phan dau lay dong gan dau van ban nhat, phan than lay dong ke tiep dong vua nhan,
' phan ky lay dong gan chu "Noi nhan" nhat.
Private Function FindLine(ByVal key As String, ByVal ph As Long, ByVal near As Long) As Long
    Dim v As Variant, i As Long, d As Long, best As Long
    If Not mIndex.Exists(key) Then Exit Function
    best = &H7FFFFFFF
    For Each v In Split(mIndex(key), " ")
        i = CLng(v)
        If Len(mL(i).comp) = 0 Then
            If ph = 3 Then d = Abs(i - near) Else d = i - near
            If ph = 1 And i > 80 Then d = -1                ' phan dau van ban khong the o xa nhu vay
            If d >= 0 And d < best Then best = d: FindLine = i
        End If
    Next v
End Function

' Dong chua khoa key (hai thanh phan go chung mot dong, cach nhau bang Tab / dau cach). k = vi tri trong khoa cua dong.
Private Function FindPart(ByVal key As String, ByVal ph As Long, ByVal near As Long, ByRef k As Long) As Long
    Dim i As Long, i1 As Long, i2 As Long, s As Long
    If Len(key) < 2 Then Exit Function
    Select Case ph
        Case 1: i1 = 1: i2 = 60
        Case 2: i1 = near: i2 = near + 60
        Case Else: i1 = near - 45: i2 = near + 45
    End Select
    If i1 < 1 Then i1 = 1
    If i2 > mLn Then i2 = mLn
    For i = i1 To i2
        If Len(mL(i).key) > Len(key) Then
            k = InStr(1, mL(i).key, key, vbBinaryCompare)
            Do While k > 0
                For s = 1 To mSn                            ' cho nay da nhan cho thanh phan khac?
                    If mS(s).ln = i And k <= mS(s).k2 And k + Len(key) - 1 >= mS(s).k1 Then Exit For
                Next s
                If s > mSn Then FindPart = i: Exit Function
                k = InStr(k + 1, mL(i).key, key, vbBinaryCompare)
            Loop
        End If
    Next i
    k = 0
End Function

' Vung chu cua cac ky tu k1..k2 (tinh theo khoa) o dong ln; Nothing neu khong xac dinh chac chan duoc.
Private Function KeyRange(ByVal ln As Long, ByVal k1 As Long, ByVal k2 As Long) As Range
    Dim i As Long, n As Long, a As Long, b As Long, r As Range, d As Long, want As String, base As Long, s As String
    If k1 < 1 Or k2 < k1 Or k2 > Len(mL(ln).key) Then Exit Function
    For i = 1 To Len(mL(ln).raw)
        If IsKeyChar(Mid$(mL(ln).raw, i, 1)) Then
            n = n + 1
            If n = k1 Then a = i
            If n = k2 Then b = i: Exit For
        End If
    Next i
    If a = 0 Or b = 0 Then Exit Function
    Do While IsLooseMark(Mid$(mL(ln).raw, b + 1, 1))        ' chu go dau roi: lay ca dau
        b = b + 1
    Loop
    want = Mid$(mL(ln).key, k1, k2 - k1 + 1)
    base = mL(ln).p0 + mL(ln).a - 1                         ' chu dau tien cua dong
    ' hinh ve neo vao doan chiem cho an: vi tri that lech vai ky tu
    For d = 0 To 4
        If base + b + d > mL(ln).p1 Then Exit For
        Set r = mDoc.Range(base + a - 1 + d, base + b + d)
        If KeyOf(r.text) = want Then Set KeyRange = r: Exit Function
    Next d
    ' co ma truong, chu an chen giua: tim theo chu trong doan
    s = Mid$(mL(ln).raw, a, b - a + 1)
    If Len(s) > 200 Or InStr(s, "^") > 0 Or InStr(s, vbTab) > 0 Then Exit Function
    Set r = mDoc.Range(mL(ln).p0, mL(ln).p1)
    With r.Find
        .ClearFormatting
        .text = s
        .Forward = True: .Wrap = wdFindStop: .Format = False
        .MatchCase = True: .MatchWildcards = False: .MatchWholeWord = False
        If .Execute Then If r.Start >= mL(ln).p0 And r.End <= mL(ln).p1 Then Set KeyRange = r
    End With
End Function

Private Function SpotRange(ByVal i As Long) As Range
    Set SpotRange = KeyRange(mS(i).ln, mS(i).k1, mS(i).k2)
End Function

' Cho dau tien cua thanh phan comp; Nothing neu van ban khong co.
Private Function CompRange(ByVal comp As String) As Range
    Dim i As Long
    For i = 1 To mSn
        If mS(i).comp = comp Then Set CompRange = SpotRange(i): Exit Function
    Next i
End Function

Private Function LineRange(ByVal ln As Long) As Range
    Set LineRange = mDoc.Range(mL(ln).p0, mL(ln).p1)
End Function

' Loi ve chu do buoc chuan hoa neu: gan vao cho cua thanh phan do.
Private Sub PlaceAsked()
    Dim v As Variant, p As Variant, bare As Boolean
    bare = True                         ' khong co phan dau nao: phu luc, tai lieu kem theo -> neu mot dong thay vi tung thu thieu
    For Each v In mNotes
        If Phase(CStr(v(0))) = 1 And CStr(v(0)) <> "DAU" Then bare = False: Exit For
    Next v
    If bare Then AddIssue CK_SEE, "PHANDAU", U("kh\u00F4ng th\u1EA5y t\u00EAn c\u01A1 quan, ") & IIf(mParty, U("ti\u00EAu \u0111\u1EC1"), U("Qu\u1ED1c hi\u1EC7u")) & U(", s\u1ED1, ng\u00E0y th\u00E1ng"), _
        U("V\u0103n b\u1EA3n ph\u1EA3i c\u00F3 \u0111\u1EE7 ph\u1EA7n \u0111\u1EA7u. N\u1EBFu t\u1EC7p n\u00E0y l\u00E0 ph\u1EE5 l\u1EE5c, t\u00E0i li\u1EC7u k\u00E8m theo th\u00EC b\u1ECF qua."), Nothing
    For Each v In mAsked
        p = Split(CStr(v), "|")
        If UBound(p) < 3 Then
        ElseIf bare And (Left$(p(2), 7) = U("ch\u01B0a c\u00F3") Or Left$(p(2), 13) = U("kh\u00F4ng nh\u1EADn ra")) Then
        Else
            AddIssue CLng(p(0)), CStr(p(1)), CStr(p(2)), CStr(p(3)), CompRange(CStr(p(1)))
        End If
    Next v
End Sub

' ============================================================ Danh sach loi

Private Sub AddIssue(ByVal kind As Long, ByVal comp As String, ByVal txt As String, ByVal rule As String, ByVal r As Range)
    Dim i As Long, last As Range
    For i = 1 To mN
        If mIs(i).kind = kind And mIs(i).comp = comp And mIs(i).txt = txt Then Exit For
    Next i
    If i > mN Then
        mN = mN + 1
        If mN > UBound(mIs) Then ReDim Preserve mIs(1 To UBound(mIs) * 2)
        i = mN
        mIs(i).kind = kind: mIs(i).comp = comp: mIs(i).txt = txt: mIs(i).rule = rule
        mIs(i).n = 0: mIs(i).pos = -1
        Set mIs(i).places = New Collection
    End If
    If r Is Nothing Then Exit Sub
    If mIs(i).places.Count > 0 And mIs(i).n = mIs(i).places.Count Then
        Set last = mIs(i).places(mIs(i).places.Count)
        If last.Start <= r.Start And last.End >= r.End Then Exit Sub            ' trung cho da ghi
        If last.End = r.Start Then
            If last.Paragraphs(1).Range.End >= r.End Then last.End = r.End: Exit Sub     ' noi tiep trong cung mot doan
        End If
    End If
    mIs(i).n = mIs(i).n + 1
    If mIs(i).pos < 0 Then mIs(i).pos = r.Start
    If mIs(i).places.Count < PLACE_MAX Then mIs(i).places.Add r.Duplicate
End Sub

' Sai quy dinh truoc, nen xem lai sau; trong moi nhom theo thu tu trong van ban (loi chung ca van ban len dau).
Private Sub SortIssues()
    Dim i As Long, j As Long, t As TIssue
    For i = 2 To mN
        t = mIs(i)
        j = i - 1
        Do While j >= 1
            If mIs(j).kind < t.kind Then Exit Do
            If mIs(j).kind = t.kind And mIs(j).pos <= t.pos Then Exit Do
            mIs(j + 1) = mIs(j)
            j = j - 1
        Loop
        mIs(j + 1) = t
    Next i
End Sub

' kind = 0: tat ca.
Public Function CheckCount(Optional ByVal kind As Long = 0) As Long
    Dim i As Long
    For i = 1 To mN
        If kind = 0 Or mIs(i).kind = kind Then CheckCount = CheckCount + 1
    Next i
End Function

Public Function CheckKind(ByVal i As Long) As Long
    CheckKind = mIs(i).kind
End Function

Public Function CheckComp(ByVal i As Long) As String
    CheckComp = CompName(mIs(i).comp)
End Function

Public Function CheckText(ByVal i As Long) As String
    CheckText = mIs(i).txt
End Function

Public Function CheckRule(ByVal i As Long) As String
    CheckRule = mIs(i).rule
End Function

' So cho mac loi (0: loi chung ca van ban) / so cho xem duoc bang CheckPlace.
Public Function CheckTimes(ByVal i As Long) As Long
    CheckTimes = mIs(i).n
End Function

Public Function CheckPlaces(ByVal i As Long) As Long
    CheckPlaces = mIs(i).places.Count
End Function

Public Function CheckPlace(ByVal i As Long, ByVal k As Long) As Range
    Set CheckPlace = mIs(i).places(k)
End Function

Public Function CheckPageOf(ByVal r As Range) As Long
    Dim e As Range
    On Error Resume Next
    Set e = r.Duplicate
    e.Collapse wdCollapseStart
    CheckPageOf = e.Information(wdActiveEndPageNumber)
End Function

Public Function CheckBlockText() As String
    CheckBlockText = U("kh\u1ED1i ") & BlockName(gCheckBlock) & IIf(mParty, " (HD 05-HD/VPTW)", U(" (N\u0110 30/2020/N\u0110-CP)"))
End Function

' dieu can luu y ve pham vi kiem tra; "" neu kiem tra du.
Public Function CheckScopeNote() As String
    If gCheckOldFont Then
        CheckScopeNote = U("V\u0103n b\u1EA3n d\u00F9ng ph\u00F4ng TCVN3 (.VnTime): ch\u01B0a so \u0111\u01B0\u1EE3c t\u1EEBng th\u00E0nh ph\u1EA7n. Chu\u1EA9n h\u00F3a \u0111\u1EC3 \u0111\u1ED5i sang Unicode r\u1ED3i ki\u1EC3m tra l\u1EA1i.")
    ElseIf gCheckHeadOnly Then
        CheckScopeNote = U("V\u0103n b\u1EA3n kh\u1ED5 ngang: ch\u1EC9 ki\u1EC3m tra ph\u1EA7n \u0111\u1EA7u.")
    ElseIf gCheckDetected = 0 Then
        CheckScopeNote = U("Kh\u00F4ng th\u1EA5y Qu\u1ED1c hi\u1EC7u ho\u1EB7c ""\u0110\u1EA2NG C\u1ED8NG S\u1EA2N VI\u1EC6T NAM"": t\u1EA1m ki\u1EC3m tra theo kh\u1ED1i ") & BlockName(gCheckBlock) & U("; ch\u1ECDn kh\u1ED1i kh\u00E1c \u1EDF \u00F4 Kh\u1ED1i r\u1ED3i ki\u1EC3m tra l\u1EA1i.")
    End If
End Function

' Ban ket qua dang chu (nut Chep ket qua, kiem thu).
Public Function CheckReport() As String
    Dim s As String, i As Long, kind As Long, k As Long
    s = U("K\u1EBET QU\u1EA2 KI\u1EC2M TRA TH\u1EC2 TH\u1EE8C") & vbCrLf & U("V\u0103n b\u1EA3n: ") & mName & vbCrLf & U("Quy \u0111\u1ECBnh \u00E1p d\u1EE5ng: ") & CheckBlockText() & vbCrLf
    If Len(CheckScopeNote()) > 0 Then s = s & U("L\u01B0u \u00FD: ") & CheckScopeNote() & vbCrLf
    If mN = 0 Then s = s & vbCrLf & U("Kh\u00F4ng ph\u00E1t hi\u1EC7n ch\u1ED7 sai th\u1EC3 th\u1EE9c.") & vbCrLf
    For kind = CK_BAD To CK_SEE
        k = 0
        For i = 1 To mN
            If mIs(i).kind = kind Then
                If k = 0 Then s = s & vbCrLf & IIf(kind = CK_BAD, U("SAI QUY \u0110\u1ECANH"), U("N\u00CAN XEM L\u1EA0I")) & vbCrLf
                k = k + 1
                s = s & k & ". " & CompName(mIs(i).comp) & ": " & mIs(i).txt & PlaceText(i) & "."
                If Len(mIs(i).rule) > 0 Then s = s & U(" Quy \u0111\u1ECBnh: ") & mIs(i).rule
                s = s & vbCrLf
            End If
        Next i
    Next kind
    CheckReport = s
End Function

' " (trang 2)", " (5 cho, dau tien o trang 2)"; "" neu la loi chung ca van ban.
Private Function PlaceText(ByVal i As Long) As String
    If mIs(i).places.Count = 0 Then Exit Function
    PlaceText = " (" & IIf(mIs(i).n > 1, mIs(i).n & U(" ch\u1ED7, \u0111\u1EA7u ti\u00EAn \u1EDF "), "") & "trang " & CheckPageOf(mIs(i).places(1)) & ")"
End Function

Public Function CheckSeconds() As Single
    CheckSeconds = mSeconds
End Function

Private Function CompName(ByVal comp As String) As String
    Select Case comp
        Case "KHOGIAY": CompName = U("Kh\u1ED5 gi\u1EA5y")
        Case "LETRANG": CompName = U("L\u1EC1 trang")
        Case "SOTRANG": CompName = U("S\u1ED1 trang")
        Case "PHONG": CompName = U("Ph\u00F4ng ch\u1EEF")
        Case "MAUCHU": CompName = U("M\u00E0u ch\u1EEF")
        Case "TONEN": CompName = U("T\u00F4 n\u1EC1n ch\u1EEF")
        Case "TIEUDE": CompName = U("Ti\u00EAu \u0111\u1EC1")
        Case "QUOCHIEU": CompName = U("Qu\u1ED1c hi\u1EC7u")
        Case "TIEUNGU": CompName = U("Ti\u00EAu ng\u1EEF")
        Case "CAPTREN": CompName = U("C\u01A1 quan c\u1EA5p tr\u00EAn")
        Case "COQUAN": CompName = U("C\u01A1 quan ban h\u00E0nh")
        Case "SO": CompName = U("S\u1ED1, k\u00FD hi\u1EC7u")
        Case "VV": CompName = U("Tr\u00EDch y\u1EBFu c\u00F4ng v\u0103n")
        Case "NGAY": CompName = U("Ng\u00E0y th\u00E1ng")
        Case "TENLOAI": CompName = U("T\u00EAn lo\u1EA1i v\u0103n b\u1EA3n")
        Case "TRICHYEU": CompName = U("Tr\u00EDch y\u1EBFu")
        Case "KINHGUI", "KGDONG": CompName = U("K\u00EDnh g\u1EEDi")
        Case "NOIDUNG": CompName = U("N\u1ED9i dung")
        Case "DEMUC": CompName = U("\u0110\u1EC1 m\u1EE5c")
        Case "PHAN": CompName = U("Ph\u1EA7n, Ch\u01B0\u01A1ng, M\u1EE5c")
        Case "DIEU": CompName = U("\u0110i\u1EC1u")
        Case "CANCU": CompName = U("C\u0103n c\u1EE9 ban h\u00E0nh")
        Case "NNNHAN", "NNDONG": CompName = U("N\u01A1i nh\u1EADn")
        Case "QUYENHAN": CompName = U("Quy\u1EC1n h\u1EA1n k\u00FD")
        Case "CHUCVU": CompName = U("Ch\u1EE9c v\u1EE5")
        Case "HOTEN": CompName = U("H\u1ECD t\u00EAn ng\u01B0\u1EDDi k\u00FD")
        Case "PHANDAU": CompName = U("Ph\u1EA7n \u0111\u1EA7u v\u0103n b\u1EA3n")
        Case "CHODIEN": CompName = U("Ch\u1ED7 c\u1EA7n \u0111i\u1EC1n")
        Case "VETSUA": CompName = U("V\u1EBFt s\u1EEDa, nh\u1EADn x\u00E9t")
        Case Else: CompName = comp
    End Select
End Function

' ============================================================ Trang

Private Function ToMm(ByVal pt As Single) As Single
    ToMm = pt * 25.4 / 72
End Function

Private Function NumText(ByVal v As Single) As String
    NumText = Replace(Format$(v, "0.##"), ".", ",")
    If Right$(NumText, 1) = "," Then NumText = Left$(NumText, Len(NumText) - 1)
End Function

Private Sub CheckPage()
    Dim i As Long, w As Single, h As Single, r As Range
    For i = 1 To mPgN
        If mPg(i, 1) = wdOrientPortrait And i <= mDoc.Sections.Count Then
            Set r = mDoc.Range(mDoc.Sections(i).Range.Start, mDoc.Sections(i).Range.Start)
            w = mPg(i, 2): h = mPg(i, 3)
            If Abs(w - 210) > 1.5 Or Abs(h - 297) > 1.5 Then
                If Not (mParty And Abs(w - 148) < 2 And Abs(h - 210) < 2) Then      ' khoi dang: bieu mau duoc dung A5
                    AddIssue CK_BAD, "KHOGIAY", U("kh\u1ED5 ") & Round(w) & " x " & Round(h) & " mm", "A4 (210 x 297 mm).", r
                End If
            End If
            OneMargin U("tr\u00EAn"), mPg(i, 4), 20, 25, 20, r
            OneMargin U("d\u01B0\u1EDBi"), mPg(i, 5), 20, 25, 20, r
            OneMargin U("tr\u00E1i"), mPg(i, 6), 30, 35, 30, r
            OneMargin U("ph\u1EA3i"), mPg(i, 7), 15, 20, 15, r
        End If
    Next i
End Sub

' Khoi Nha nuoc: khoang lo - hi. Khoi dang (HD 05) ghi dung mot so: lech ma con trong khoang lo - hi thi chi nhac xem lai.
Private Sub OneMargin(ByVal side As String, ByVal v As Single, ByVal lo As Single, ByVal hi As Single, ByVal exact As Single, ByVal r As Range)
    Dim t As String
    v = Round(Abs(v), 1)
    t = U("l\u1EC1 ") & side & " " & NumText(v) & " mm"
    If v < lo - 0.6 Or v > hi + 0.6 Then
        AddIssue CK_BAD, "LETRANG", t, U("L\u1EC1 ") & side & " " & IIf(mParty, exact, lo & " - " & hi) & " mm.", r
    ElseIf mParty And Abs(v - exact) > 0.6 Then
        AddIssue CK_SEE, "LETRANG", t, U("L\u1EC1 ") & side & " " & exact & " mm.", r
    End If
End Sub

Private Sub CheckPageNumber()
    Dim rule As String
    rule = U("Ch\u1EEF s\u1ED1 \u1EA2 R\u1EADp, \u1EDF gi\u1EEFa \u0111\u1EA7u trang, c\u1EE1 ") & IIf(mParty, "14", "13 - 14") & U(", kh\u00F4ng hi\u1EC7n \u1EDF trang \u0111\u1EA7u.")
    Select Case mPnState
        Case 1: AddIssue CK_BAD, "SOTRANG", U("ch\u01B0a \u0111\u00E1nh s\u1ED1 trang"), rule, Nothing
        Case 2: AddIssue CK_BAD, "SOTRANG", U("\u0111\u1EB7t \u1EDF cu\u1ED1i trang"), rule, Nothing
        Case 3
            If mPnAlign <> wdAlignParagraphCenter Then AddIssue CK_BAD, "SOTRANG", U("ch\u01B0a \u0111\u1EB7t \u1EDF gi\u1EEFa \u0111\u1EA7u trang"), rule, Nothing
            If mPnFirst Then AddIssue CK_BAD, "SOTRANG", U("trang \u0111\u1EA7u \u0111ang hi\u1EC7n s\u1ED1 trang"), rule, Nothing
            If mPnSize < 100 And (mPnSize < IIf(mParty, 14, 13) - 0.1 Or mPnSize > 14.1) Then AddIssue CK_SEE, "SOTRANG", U("c\u1EE1 ch\u1EEF ") & NumText(mPnSize), rule, Nothing
    End Select
End Sub

' ============================================================ Tung thanh phan

' Quy dinh cua mot thanh phan: co chu lo - hi; dam, nghieng: 1 phai co, 0 khong duoc.
Private Function PartRule(ByVal comp As String, ByRef lo As Single, ByRef hi As Single, ByRef bold As Long, _
                          ByRef ital As Long, ByRef center As Boolean, ByRef text As String) As Boolean
    PartRule = True
    bold = 0: ital = 0: center = True
    If mParty Then
        Select Case comp
            Case "TIEUDE": lo = 15: hi = 15: bold = 1: text = U("In hoa, c\u1EE1 15, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa; b\u00EAn d\u01B0\u1EDBi c\u00F3 \u0111\u01B0\u1EDDng k\u1EBB ngang.")
            Case "QUOCHIEU": lo = 12: hi = 13: bold = 1: text = U("In hoa, c\u1EE1 12 - 13, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "TIEUNGU": lo = 13: hi = 14: bold = 1: text = U("C\u1EE1 13 - 14, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "CAPTREN": lo = 14: hi = 14: text = U("In hoa, c\u1EE1 14, \u0111\u1EE9ng, kh\u00F4ng \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "COQUAN": lo = 14: hi = 14: bold = 1: text = U("In hoa, c\u1EE1 14, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa; b\u00EAn d\u01B0\u1EDBi c\u00F3 d\u1EA5u *.")
            Case "SO": lo = 14: hi = 14: text = U("C\u1EE1 14, \u0111\u1EE9ng, kh\u00F4ng \u0111\u1EADm (VD: S\u1ED1 25-BC/\u0110U).")
            Case "NGAY": lo = 14: hi = 14: ital = 1: text = U("C\u1EE1 14, nghi\u00EAng, kh\u00F4ng \u0111\u1EADm.")
            Case "VV": lo = 12: hi = 12: ital = 1: text = U("C\u1EE1 12, nghi\u00EAng, kh\u00F4ng \u0111\u1EADm, \u0111\u1EB7t d\u01B0\u1EDBi s\u1ED1, k\u00FD hi\u1EC7u.")
            Case "TENLOAI": lo = 15: hi = 16: bold = 1: text = U("In hoa, c\u1EE1 15 - 16, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "TRICHYEU": lo = 14: hi = 15: bold = 1: text = U("C\u1EE1 14 - 15, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa; b\u00EAn d\u01B0\u1EDBi c\u00F3 d\u1EA5u -----.")
            Case "QUYENHAN": lo = 14: hi = 14: bold = 1: text = U("In hoa, c\u1EE1 14, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "CHUCVU": lo = 14: hi = 14: text = U("In hoa, c\u1EE1 14, \u0111\u1EE9ng, kh\u00F4ng \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "HOTEN": lo = 14: hi = 14: bold = 1: text = U("Ch\u1EEF th\u01B0\u1EDDng, c\u1EE1 14, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "NNDONG": lo = 12: hi = 12: center = False: text = U("Danh s\u00E1ch n\u01A1i nh\u1EADn: c\u1EE1 12, \u0111\u1EE9ng, kh\u00F4ng \u0111\u1EADm.")
            Case Else: PartRule = False
        End Select
    Else
        Select Case comp
            Case "QUOCHIEU": lo = 12: hi = 13: bold = 1: text = U("In hoa, c\u1EE1 12 - 13, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "TIEUNGU": lo = 13: hi = 14: bold = 1: text = U("C\u1EE1 13 - 14, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa d\u01B0\u1EDBi Qu\u1ED1c hi\u1EC7u; b\u00EAn d\u01B0\u1EDBi c\u00F3 \u0111\u01B0\u1EDDng k\u1EBB ngang.")
            Case "TIEUDE": lo = 15: hi = 15: bold = 1: text = U("In hoa, c\u1EE1 15, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "CAPTREN": lo = 12: hi = 13: text = U("In hoa, c\u1EE1 12 - 13, \u0111\u1EE9ng, kh\u00F4ng \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "COQUAN": lo = 12: hi = 13: bold = 1: text = U("In hoa, c\u1EE1 12 - 13, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa; b\u00EAn d\u01B0\u1EDBi c\u00F3 \u0111\u01B0\u1EDDng k\u1EBB ngang.")
            Case "SO": lo = 13: hi = 13: text = U("C\u1EE1 13, \u0111\u1EE9ng, kh\u00F4ng \u0111\u1EADm (VD: S\u1ED1: 25/BC-UBND).")
            Case "NGAY": lo = 13: hi = 14: ital = 1: text = U("C\u1EE1 13 - 14, nghi\u00EAng, kh\u00F4ng \u0111\u1EADm.")
            Case "VV": lo = 12: hi = 14: text = U("C\u1EE1 12 - 13, \u0111\u1EE9ng, kh\u00F4ng \u0111\u1EADm, c\u0103n gi\u1EEFa d\u01B0\u1EDBi s\u1ED1, k\u00FD hi\u1EC7u.")
            Case "TENLOAI": lo = 13: hi = 14: bold = 1: text = U("In hoa, c\u1EE1 13 - 14, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "TRICHYEU": lo = 13: hi = 14: bold = 1: text = U("C\u1EE1 13 - 14, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa; b\u00EAn d\u01B0\u1EDBi c\u00F3 \u0111\u01B0\u1EDDng k\u1EBB ngang.")
            Case "QUYENHAN": lo = 13: hi = 14: bold = 1: text = U("In hoa, c\u1EE1 13 - 14, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "CHUCVU": lo = 13: hi = 14: bold = 1: text = U("In hoa, c\u1EE1 13 - 14, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "HOTEN": lo = 13: hi = 14: bold = 1: text = U("Ch\u1EEF th\u01B0\u1EDDng, c\u1EE1 13 - 14, \u0111\u1EE9ng, \u0111\u1EADm, c\u0103n gi\u1EEFa.")
            Case "NNDONG": lo = 11: hi = 11: center = False: text = U("Danh s\u00E1ch n\u01A1i nh\u1EADn: c\u1EE1 11, \u0111\u1EE9ng, kh\u00F4ng \u0111\u1EADm.")
            Case Else: PartRule = False
        End Select
    End If
End Function

Private Sub CheckParts()
    Dim i As Long
    For i = 1 To mSn
        Select Case mS(i).comp
            Case "KINHGUI": CheckKinhGui i
            Case "KGDONG": CheckPiece SpotRange(i), 0
            Case "NNNHAN": CheckRecvLabel i
            Case Else: CheckPart i
        End Select
    Next i
End Sub

Private Sub CheckPart(ByVal i As Long)
    Dim lo As Single, hi As Single, bold As Long, ital As Long, center As Boolean, rule As String
    Dim r As Range, bad As String, al As Long, ln As Long, kind As Long
    If Not PartRule(mS(i).comp, lo, hi, bold, ital, center, rule) Then Exit Sub
    Set r = SpotRange(i)
    If r Is Nothing Then Exit Sub
    ln = mS(i).ln
    bad = FormatFault(r, lo, hi, bold, ital)
    If mS(i).comp = "COQUAN" And InStr(bad, U("in \u0111\u1EADm ch\u01B0a \u0111\u1EC1u")) > 0 Then
        If TwoNames(r) Then
            AddIssue CK_SEE, "COQUAN", U("g\u00F5 li\u1EC1n m\u1ED9t d\u00F2ng v\u1EDBi t\u00EAn c\u01A1 quan c\u1EA5p tr\u00EAn"), U("T\u00EAn c\u01A1 quan c\u1EA5p tr\u00EAn (kh\u00F4ng \u0111\u1EADm) v\u00E0 t\u00EAn c\u01A1 quan ban h\u00E0nh (\u0111\u1EADm): m\u1ED7i t\u00EAn m\u1ED9t d\u00F2ng ri\u00EAng, b\u1EA5m Enter gi\u1EEFa hai t\u00EAn."), r
            bad = FormatFault(r, lo, hi, -1, ital)
        End If
    End If
    If Len(bad) > 0 Then
        kind = CK_BAD
        ' ten co quan dai go nhieu dong: dong tren co the van la ten co quan ban hanh -> chi nhac xem lai
        If mS(i).comp = "CAPTREN" And bad = U("\u0111ang in \u0111\u1EADm") Then kind = CK_SEE
        If mS(i).comp = "TRICHYEU" And bad = U("ch\u01B0a in \u0111\u1EADm") And InStr(mL(ln).txt, U("C\u1EE6A ")) > 0 And IsAllCaps(mL(ln).txt) Then
            kind = CK_SEE: bad = U("d\u00F2ng ""C\u1EE6A ..."" ch\u01B0a in \u0111\u1EADm")
        End If
        AddIssue kind, mS(i).comp, bad, rule, r
    End If
    If mS(i).comp = "TIEUNGU" Or mS(i).comp = "QUOCHIEU" Then CheckMotto mS(i).comp, r
    If Not center Or mS(i).k1 > 1 Or mS(i).k2 < Len(mL(ln).key) Then Exit Sub
    If mL(ln).tbl = 0 And mS(i).comp <> "TENLOAI" And mS(i).comp <> "TRICHYEU" Then Exit Sub
    al = r.ParagraphFormat.Alignment
    If al <> wdAlignParagraphCenter Then
        ' tieu de, ngay thang o o ben phai: can sat le phai van hay dung, nhin khong lech
        If (mS(i).comp = "NGAY" Or mS(i).comp = "TIEUDE") And al = wdAlignParagraphRight Then Exit Sub
        If Not LooksCentered(ln, r) Then AddIssue CK_SEE, mS(i).comp, U("ch\u01B0a c\u0103n gi\u1EEFa"), rule, r
    ElseIf mL(ln).tbl = 0 And Abs(r.ParagraphFormat.FirstLineIndent) > 9 Then
        AddIssue CK_SEE, mS(i).comp, U("c\u0103n gi\u1EEFa nh\u01B0ng c\u00F2n l\u00F9i \u0111\u1EA7u d\u00F2ng n\u00EAn b\u1ECB l\u1EC7ch"), U("B\u1ECF l\u00F9i \u0111\u1EA7u d\u00F2ng (First line) \u1EDF d\u00F2ng c\u0103n gi\u1EEFa."), r
    End If
End Sub

' Dong gom hai ten co quan go lien: phan dau khong dam (cap tren), phan cuoi dam (co quan ban hanh).
Private Function TwoNames(ByVal r As Range) As Boolean
    Dim c As Collection, a As Variant, b As Variant
    Set c = RunsOf(r, P_BOLD)
    If c.Count < 2 Then Exit Function
    a = c(1): b = c(c.Count)
    If IsMixed(a(2)) Or IsMixed(b(2)) Then Exit Function
    TwoNames = (a(2) = 0 And b(2) <> 0)
End Function

' Dong trong o bang khong dat can giua nhung chu van nam giua o: day bang dau cach, lui le, hoac chu dai gan het o.
' (Vi tri ngang o ngay dau doan: Word luon tra ve mep trai cua o, chua tinh lui le.)
Private Function LooksCentered(ByVal ln As Long, ByVal r As Range) As Boolean
    Dim a As Range, b As Range, f As ParagraphFormat, w As Single, x0 As Single, x1 As Single, x2 As Single
    On Error GoTo done
    If mL(ln).tbl = 0 Then LooksCentered = (LeadBlanks(mL(ln).raw) >= 3): Exit Function
    Set f = r.ParagraphFormat
    If f.Alignment = wdAlignParagraphRight Then Exit Function
    w = r.Cells(1).width - r.Cells(1).LeftPadding - r.Cells(1).RightPadding
    If w <= 0 Or w > 1000 Then LooksCentered = True: Exit Function          ' o gop: Word khong cho biet do rong
    Set a = mDoc.Range(mL(ln).p0 + mL(ln).a - 1, mL(ln).p0 + mL(ln).a - 1)
    Set b = r.Duplicate: b.Collapse wdCollapseEnd
    If Abs(b.Information(wdVerticalPositionRelativeToPage) - a.Information(wdVerticalPositionRelativeToPage)) > 3 Then Exit Function
    x0 = a.Information(wdHorizontalPositionRelativeToPage)
    x1 = x0 + f.leftIndent + IIf(mL(ln).first, f.FirstLineIndent, 0)
    If r.Start > a.Start Then
        Set a = r.Duplicate: a.Collapse wdCollapseStart
        x1 = a.Information(wdHorizontalPositionRelativeToPage)
    End If
    x2 = b.Information(wdHorizontalPositionRelativeToPage)
    If x0 < 0 Or x1 < 0 Or x2 < 0 Then LooksCentered = True: Exit Function
    LooksCentered = (x2 - x1 > w * 0.9) Or (Abs((x1 + x2) / 2 - (x0 + w / 2)) <= 18)
done:
End Function

' So dau cach, Tab o dau dong (nguoi soan day chu bang dau cach thay vi can giua); Tab tinh bang 8.
Public Function LeadBlanks(ByVal raw As String) As Long
    Dim i As Long
    For i = 1 To Len(raw)
        Select Case Mid$(raw, i, 1)
            Case " ", ChrW(160): LeadBlanks = LeadBlanks + 1
            Case vbTab: LeadBlanks = LeadBlanks + 8
            Case Else: Exit Function
        End Select
    Next i
End Function

' Cho sai dinh dang cua vung r: "co chu 12; chua in dam"; "" neu dung.
Private Function FormatFault(ByVal r As Range, ByVal lo As Single, ByVal hi As Single, ByVal bold As Long, ByVal ital As Long) As String
    Dim s As String, t As String
    t = SizeFault(r, lo, hi): If Len(t) > 0 Then s = s & "; " & t
    t = StyleFault(r, P_BOLD, bold, U("\u0111\u1EADm")): If Len(t) > 0 Then s = s & "; " & t
    t = StyleFault(r, P_ITAL, ital, U("nghi\u00EAng")): If Len(t) > 0 Then s = s & "; " & t
    FormatFault = Mid$(s, 3)
End Function

Private Function SizeFault(ByVal r As Range, ByVal lo As Single, ByVal hi As Single) As String
    Dim v As Variant, seen As String, t As String
    For Each v In RunsOf(r, P_SIZE)
        If Not IsMixed(v(2)) Then
            If v(2) < lo - 0.05 Or v(2) > hi + 0.05 Then
                t = NumText(CSng(v(2)))
                If InStr("|" & seen & "|", "|" & t & "|") = 0 Then seen = seen & IIf(Len(seen) > 0, "|", "") & t
            End If
        End If
    Next v
    If Len(seen) > 0 Then SizeFault = U("c\u1EE1 ch\u1EEF ") & Replace(seen, "|", U(" v\u00E0 "))
End Function

Private Function StyleFault(ByVal r As Range, ByVal prop As Long, ByVal want As Long, ByVal word As String) As String
    Dim v As Variant, y As Long, n As Long
    If want < 0 Then Exit Function                          ' khong xet
    For Each v In RunsOf(r, prop)
        If Not IsMixed(v(2)) Then
            If v(2) <> 0 Then y = y + v(1) - v(0) Else n = n + v(1) - v(0)
        End If
    Next v
    If want = 1 Then
        If n > 0 Then StyleFault = IIf(y = 0, U("ch\u01B0a in ") & word, "in " & word & U(" ch\u01B0a \u0111\u1EC1u"))
    ElseIf y > 0 Then
        StyleFault = IIf(n = 0, U("\u0111ang in ") & word, U("c\u00F3 ch\u1EEF in ") & word)
    End If
End Function

' Quoc hieu, Tieu ngu: go dung tung chu, dung chu hoa, co gach noi va dau cach.
Private Sub CheckMotto(ByVal comp As String, ByVal r As Range)
    Dim t As String, want As String
    t = CleanText(r.text)
    If comp = "QUOCHIEU" Then
        want = U("C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM")
        If KeyOf(t) <> KeyOf(want) Then
            AddIssue CK_BAD, comp, U("g\u00F5 ch\u01B0a \u0111\u00FAng ch\u1EEF"), want & ".", r
        ElseIf UCase$(t) <> t And r.Font.AllCaps = 0 Then
            AddIssue CK_BAD, comp, U("ch\u01B0a vi\u1EBFt hoa h\u1EBFt"), want & ".", r
        End If
    Else
        want = U("\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc")
        t = Replace(Replace(t, ChrW(8211), "-"), ChrW(8212), "-")
        If KeyOf(t) = KeyOf(want) And t <> want And r.Font.AllCaps = 0 Then
            AddIssue CK_BAD, comp, U("g\u00F5 ch\u01B0a \u0111\u00FAng: ") & t, want & U(" (g\u1EA1ch n\u1ED1i, c\u00F3 d\u1EA5u c\u00E1ch hai b\u00EAn)."), r
        End If
    End If
End Sub

' "Kinh gui:" (khoi dang: nghieng) va phan ten noi nhan sau dau hai cham.
Private Sub CheckKinhGui(ByVal i As Long)
    Dim n As Long, k2 As Long, w As String
    k2 = mS(i).k2
    w = KeyOf(U("K\u00EDnh tr\u00ECnh"))
    If Mid$(mL(mS(i).ln).key, mS(i).k1, Len(w)) <> w Then w = KeyOf(U("K\u00EDnh g\u1EEDi"))
    If Mid$(mL(mS(i).ln).key, mS(i).k1, Len(w)) = w Then
        n = mS(i).k1 + Len(w) - 1
        CheckPiece KeyRange(mS(i).ln, mS(i).k1, n), IIf(mParty, 1, 0)
        If k2 > n Then CheckPiece KeyRange(mS(i).ln, n + 1, k2), 0
    Else
        CheckPiece SpotRange(i), 0          ' dong noi tiep cua doan Kinh gui (Shift+Enter)
    End If
End Sub

Private Sub CheckPiece(ByVal r As Range, ByVal ital As Long)
    Dim bad As String
    If r Is Nothing Then Exit Sub
    bad = FormatFault(r, IIf(mParty, 14, 13), IIf(mParty, 15, 14), 0, ital)
    If Len(bad) = 0 Then Exit Sub
    AddIssue CK_BAD, "KINHGUI", bad & IIf(ital = 1, U(" (ch\u1EEF ""K\u00EDnh g\u1EEDi"")"), ""), _
        IIf(mParty, U("Ch\u1EEF ""K\u00EDnh g\u1EEDi"" c\u1EE1 14, nghi\u00EAng; t\u00EAn n\u01A1i nh\u1EADn c\u1EE1 14 - 15, \u0111\u1EE9ng; kh\u00F4ng \u0111\u1EADm."), U("C\u1EE1 13 - 14, \u0111\u1EE9ng, kh\u00F4ng \u0111\u1EADm.")), r
End Sub

Private Sub CheckRecvLabel(ByVal i As Long)
    Dim r As Range, bad As String, k2 As Long, drawn As Boolean
    k2 = mS(i).k1 + Len(KeyOf(U("N\u01A1i nh\u1EADn"))) - 1
    If k2 > mS(i).k2 Then k2 = mS(i).k2
    Set r = KeyRange(mS(i).ln, mS(i).k1, k2)
    If r Is Nothing Then Exit Sub
    If mShpN > 0 Then drawn = HasRecvUnderline(mDoc, r.Paragraphs(1))
    If drawn Then AddIssue CK_SEE, "NNNHAN", U("ch\u1EEF ""N\u01A1i nh\u1EADn"" g\u1EA1ch ch\u00E2n b\u1EB1ng \u0111\u01B0\u1EDDng v\u1EBD tay (Shapes)"), _
        IIf(mParty, U("B\u1ECF \u0111\u01B0\u1EDDng v\u1EBD, g\u1EA1ch ch\u00E2n b\u1EB1ng n\u00FAt U (Ctrl+U): \u0111\u01B0\u1EDDng v\u1EBD n\u1EB1m r\u1EDDi, d\u1EC5 l\u1EC7ch l\u00EAn ch\u1EEF."), U("B\u1ECF \u0111\u01B0\u1EDDng v\u1EBD: ch\u1EEF ""N\u01A1i nh\u1EADn"" \u0111\u1EADm, nghi\u00EAng, kh\u00F4ng g\u1EA1ch ch\u00E2n.")), r
    If mParty Then
        bad = FormatFault(r, 14, 14, 0, 0)
        If r.Font.Underline = wdUnderlineNone And Not drawn Then bad = bad & IIf(Len(bad) > 0, "; ", "") & U("ch\u01B0a g\u1EA1ch ch\u00E2n")
        If Len(bad) > 0 Then AddIssue CK_BAD, "NNNHAN", bad & U(" (ch\u1EEF ""N\u01A1i nh\u1EADn"")"), U("Ch\u1EEF ""N\u01A1i nh\u1EADn"": c\u1EE1 14, \u0111\u1EE9ng, g\u1EA1ch ch\u00E2n, sau c\u00F3 d\u1EA5u hai ch\u1EA5m."), r
    Else
        bad = FormatFault(r, 12, 12, 1, 1)
        If Len(bad) > 0 Then AddIssue CK_BAD, "NNNHAN", bad & U(" (ch\u1EEF ""N\u01A1i nh\u1EADn"")"), U("Ch\u1EEF ""N\u01A1i nh\u1EADn"": c\u1EE1 12, \u0111\u1EADm, nghi\u00EAng, sau c\u00F3 d\u1EA5u hai ch\u1EA5m."), r
    End If
    If InStr(mL(mS(i).ln).txt, ":") = 0 Then AddIssue CK_BAD, "NNNHAN", U("thi\u1EBFu d\u1EA5u hai ch\u1EA5m sau ch\u1EEF ""N\u01A1i nh\u1EADn"""), U("N\u01A1i nh\u1EADn:"), r
End Sub

' ============================================================ duong ke, dau * duoi cac thanh phan

Private Sub CheckRules()
    Dim i As Long, zoneEnd As Long, ln As Long, iTitle As Long, notesOnly As Boolean
    ' het phan dau: dong cuoi cung cua cac thanh phan trong bang tieu de
    For i = 1 To mSn
        If Phase(mS(i).comp) = 1 Then If mL(mS(i).ln).p1 > zoneEnd Then zoneEnd = mL(mS(i).ln).p1
    Next i
    ln = LastSpot("COQUAN")
    If ln > 0 Then
        If mParty Then
            If Not StarBelow(ln, zoneEnd) Then AddIssue CK_BAD, "COQUAN", U("thi\u1EBFu d\u1EA5u * b\u00EAn d\u01B0\u1EDBi"), U("D\u1EA5u * \u0111\u1EB7t ngay d\u01B0\u1EDBi t\u00EAn c\u01A1 quan ban h\u00E0nh."), LastRange("COQUAN")
        Else
            RuleIssue "COQUAN", ln, 0, zoneEnd + 5, True, U("\u0110\u01B0\u1EDDng k\u1EBB ngang n\u00E9t li\u1EC1n, d\u00E0i 1/3 - 1/2 d\u00F2ng ch\u1EEF, c\u00E2n \u0111\u1ED1i \u1EDF gi\u1EEFa.")
        End If
    End If
    ln = LastSpot(IIf(mParty, "TIEUDE", "TIEUNGU"))
    If ln > 0 Then RuleIssue IIf(mParty, "TIEUDE", "TIEUNGU"), ln, 0, zoneEnd + 5, True, U("\u0110\u01B0\u1EDDng k\u1EBB ngang n\u00E9t li\u1EC1n, d\u00E0i b\u1EB1ng d\u00F2ng ch\u1EEF.")
    ' trich yeu cua van ban chinh (dong cuoi, truoc khi gap ten loai khac)
    ln = 0
    For i = 1 To mSn
        If mS(i).comp = "TENLOAI" Then
            If ln > 0 Then Exit For
            iTitle = mS(i).ln
            notesOnly = True
        ElseIf (mS(i).comp = "TRICHYEU" Or mS(i).comp = "GHICHU") And iTitle > 0 Then
            ln = mS(i).ln
            If mS(i).comp = "TRICHYEU" Then notesOnly = False
        End If
    Next i
    If ln = 0 Then Exit Sub
    ' ban ke khai, phieu, don: duoi ten loai chi co ghi chu trong ngoac, khong co trich yeu -> khong can dau ngan cach
    If notesOnly Then If IsFormTitle(mL(iTitle).txt) Then Exit Sub
    If mParty Then
        Select Case RuleBelow(ln)
            Case "go", "sao"
            Case "ke": AddIssue CK_SEE, "TRICHYEU", U("b\u00EAn d\u01B0\u1EDBi l\u00E0 \u0111\u01B0\u1EDDng k\u1EBB"), U("D\u01B0\u1EDBi tr\u00EDch y\u1EBFu c\u00F3 5 g\u1EA1ch n\u1ED1i (-----)."), KeyRange(ln, 1, Len(mL(ln).key))
            Case Else
                If DrawnRule(ln, mL(iTitle).p0, mL(ln).p1 + 60) > 0 Then
                    AddIssue CK_SEE, "TRICHYEU", U("b\u00EAn d\u01B0\u1EDBi l\u00E0 \u0111\u01B0\u1EDDng k\u1EBB"), U("D\u01B0\u1EDBi tr\u00EDch y\u1EBFu c\u00F3 5 g\u1EA1ch n\u1ED1i (-----)."), KeyRange(ln, 1, Len(mL(ln).key))
                Else
                    AddIssue CK_BAD, "TRICHYEU", U("thi\u1EBFu d\u1EA5u ----- b\u00EAn d\u01B0\u1EDBi"), U("D\u01B0\u1EDBi tr\u00EDch y\u1EBFu c\u00F3 5 g\u1EA1ch n\u1ED1i (-----)."), KeyRange(ln, 1, Len(mL(ln).key))
                End If
        End Select
    Else
        RuleIssue "TRICHYEU", ln, mL(iTitle).p0, mL(ln).p1 + 60, False, U("\u0110\u01B0\u1EDDng k\u1EBB ngang n\u00E9t li\u1EC1n, d\u00E0i 1/3 - 1/2 d\u00F2ng ch\u1EEF, c\u00E2n \u0111\u1ED1i \u1EDF gi\u1EEFa.")
    End If
End Sub

Private Function LastSpot(ByVal comp As String) As Long
    Dim i As Long
    For i = 1 To mSn
        If mS(i).comp = comp And mS(i).ln > LastSpot Then LastSpot = mS(i).ln
    Next i
End Function

Private Function LastRange(ByVal comp As String) As Range
    Dim i As Long, ln As Long
    ln = LastSpot(comp)
    For i = 1 To mSn
        If mS(i).ln = ln And mS(i).comp = comp Then Set LastRange = SpotRange(i): Exit Function
    Next i
End Function

' duong ke duoi dong ln: thieu han -> sai quy dinh; go bang ky tu, gach chan chu -> nen xem lai.
' Hinh ve (duong ke tay) neo trong khoang fromPos..toPos duoc tinh; strict: phai neo cung o voi dong chu, tru khi co tu
' hai hinh tro len (ten co quan va Tieu ngu moi ben mot duong).
Private Sub RuleIssue(ByVal comp As String, ByVal ln As Long, ByVal fromPos As Long, ByVal toPos As Long, ByVal strict As Boolean, ByVal rule As String)
    Dim n As Long
    Select Case RuleBelow(ln)
        Case "ke"
        Case "go", "sao": AddIssue CK_SEE, comp, U("\u0111\u01B0\u1EDDng k\u1EBB b\u00EAn d\u01B0\u1EDBi g\u00F5 b\u1EB1ng k\u00FD t\u1EF1"), rule, LastRange(comp)
        Case Else
            n = DrawnRule(ln, fromPos, toPos)
            If n = 2 Or (n = 1 And Not strict) Then Exit Sub
            If mDoc.Range(mL(ln).p0, mL(ln).p1 - 1).Font.Underline <> wdUnderlineNone Then
                AddIssue CK_SEE, comp, U("\u0111ang g\u1EA1ch ch\u00E2n ch\u1EEF thay cho \u0111\u01B0\u1EDDng k\u1EBB"), rule, LastRange(comp)
            Else
                AddIssue IIf(n = 1, CK_SEE, CK_BAD), comp, U("kh\u00F4ng th\u1EA5y \u0111\u01B0\u1EDDng k\u1EBB ngang b\u00EAn d\u01B0\u1EDBi"), rule, LastRange(comp)
            End If
    End Select
End Sub

' Ben duoi dong ln: "ke" duong ke (vien doan, vien o), "go" go bang ky tu, "sao" dau *, "" khong thay.
Private Function RuleBelow(ByVal ln As Long) As String
    Dim j As Long
    On Error Resume Next
    If HasBorder(mL(ln).p0, wdBorderBottom) Then RuleBelow = "ke": Exit Function
    For j = ln + 1 To ln + 4
        If j > mLn Then Exit For
        If Len(mL(j).txt) = 0 Then
            If HasBorder(mL(j).p0, wdBorderBottom) Or HasBorder(mL(j).p0, wdBorderTop) Then RuleBelow = "ke": Exit Function
        Else
            If IsSeparatorLine(mL(j).txt) Then RuleBelow = IIf(Trim$(mL(j).txt) = "*", "sao", "go"): Exit Function
            If mL(j).tbl = mL(ln).tbl Then If HasBorder(mL(j).p0, wdBorderTop) Then RuleBelow = "ke"
            Exit For
        End If
    Next j
    If Len(RuleBelow) > 0 Or mL(ln).tbl = 0 Then Exit Function
    If mDoc.Tables(mL(ln).tbl).Borders.Enable <> 0 Then RuleBelow = "ke"
End Function

' Vien cua rieng doan bat dau o pos (vung rong: khong lan vien cua o bang).
Private Function HasBorder(ByVal pos As Long, ByVal side As Long) As Boolean
    On Error Resume Next
    HasBorder = IsShown(mDoc.Range(pos, pos).ParagraphFormat.Borders(side))
End Function

' Hinh ve neo trong khoang: 2 = co hinh cung o (cung cho) voi dong ln hoac co tu hai hinh; 1 = co mot hinh o cho khac; 0 = khong.
Private Function DrawnRule(ByVal ln As Long, ByVal fromPos As Long, ByVal toPos As Long) As Long
    Dim i As Long, n As Long, c0 As Long, c1 As Long
    On Error Resume Next
    c0 = mL(ln).p0 - 1: c1 = mL(ln).p1 + 5
    If mL(ln).tbl > 0 Then
        c0 = mDoc.Range(mL(ln).p0, mL(ln).p0).Cells(1).Range.Start
        c1 = mDoc.Range(mL(ln).p0, mL(ln).p0).Cells(1).Range.End
    End If
    For i = 1 To mShpN
        If mShp(i) >= fromPos And mShp(i) <= toPos Then
            n = n + 1
            If mShp(i) >= c0 And mShp(i) < c1 Then n = n + 1
        End If
    Next i
    If toPos > mDoc.Content.End Then toPos = mDoc.Content.End
    If n < 2 Then If mDoc.Range(fromPos, toPos).InlineShapes.Count > 0 Then n = n + 1
    DrawnRule = IIf(n > 2, 2, n)
End Function

' Dau * duoi ten co quan ban hanh (co the nam o o ngay duoi cua bang tieu de).
Private Function StarBelow(ByVal ln As Long, ByVal zoneEnd As Long) As Boolean
    Dim j As Long
    For j = ln + 1 To ln + 14
        If j > mLn Then Exit Function
        If mL(j).p0 > zoneEnd Then Exit Function
        If Left$(mL(j).txt, 1) = "*" Then StarBelow = True: Exit Function          ' ke ca "*  ..., ngay ... thang ..." go chung dong
    Next j
End Function

' ============================================================ Noi dung

Private Sub CheckBody()
    Dim i As Long, fromLn As Long, sgA As Long, sgB As Long, n As Long, isDecision As Boolean
    Dim ixAll() As Long, nA As Long, ixBody() As Long, nb As Long, got As Long
    ReDim ixAll(1 To mLn + 1): ReDim ixBody(1 To mLn + 1)

    ' Vung Noi nhan - chu ky go ngoai bang; het phan dau (tieu de, ten loai, trich yeu, Kinh gui cua van ban chinh)
    sgA = mLn + 1
    For i = 1 To mSn
        If mS(i).comp = "TENLOAI" Then
            n = n + 1
            If n = 1 Then isDecision = StartsText(mL(mS(i).ln).txt, U("QUY\u1EBET \u0110\u1ECANH")) Or StartsText(mL(mS(i).ln).txt, U("NGH\u1ECA QUY\u1EBET"))
        End If
        Select Case Phase(mS(i).comp)
            Case 3
                If mL(mS(i).ln).tbl = 0 Then
                    If mS(i).ln < sgA Then sgA = mS(i).ln
                    If mS(i).ln > sgB Then sgB = mS(i).ln
                End If
            Case 2: If n <= 1 And mS(i).ln > fromLn Then fromLn = mS(i).ln
            Case Else: If mS(i).ln > fromLn Then fromLn = mS(i).ln
        End Select
    Next i
    If fromLn = 0 Then
        ' khong nhan ra phan dau: bat dau tu doan van dai dau tien
        For i = 1 To mLn
            If Len(mL(i).txt) > 100 And mL(i).tbl = 0 Then Exit For
        Next i
        fromLn = i - 1
    End If

    For i = fromLn + 1 To mLn
        If i < sgA Or i > sgB Then
            got = CheckBodyLine(i, isDecision And Not mParty And (sgA > mLn Or i < sgA), sgA)
            If got > 0 Then nA = nA + 1: ixAll(nA) = i
            If got > 1 Then nb = nb + 1: ixBody(nb) = i
        End If
    Next i

    If nA > 0 Then ScanProp ixAll, 1, nA, P_SIZE: ScanBorders ixAll, 1, nA
    If nb > 0 Then
        ScanProp ixBody, 1, nb, P_ALIGN
        ScanProp ixBody, 1, nb, P_FIRST
        ScanProp ixBody, 1, nb, P_SPACE
        ScanProp ixBody, 1, nb, P_LINE
    End If
End Sub

' doan noi dung dang dong khung vien (hay dinh theo khi chep); chia doi dan toi tung doan.
Private Sub ScanBorders(ByRef ix() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim md As Long
    If mReads > READ_MAX Then Exit Sub
    mReads = mReads + 1
    If Not RangeHasBorders(mDoc.Range(mL(ix(lo)).p0, mL(ix(hi)).p1)) Then Exit Sub
    If lo < hi Then
        md = (lo + hi) \ 2
        ScanBorders ix, lo, md
        ScanBorders ix, md + 1, hi
    ElseIf ShownBorder(LineRange(ix(lo))) Then
        AddIssue CK_SEE, "NOIDUNG", U("\u0111o\u1EA1n \u0111ang \u0111\u00F3ng khung vi\u1EC1n"), U("Khung th\u01B0\u1EDDng d\u00EDnh theo khi ch\u00E9p t\u1EEB v\u0103n b\u1EA3n kh\u00E1c; n\u00EAn b\u1ECF."), LineRange(ix(lo))
    End If
End Sub

' Co vien nhin thay duoc (vien mau trang hay dinh theo khi chep tu web: khong hien ra, khong neu).
Private Function ShownBorder(ByVal r As Range) As Boolean
    Dim k As Variant
    On Error Resume Next
    For Each k In Array(wdBorderTop, wdBorderLeft, wdBorderBottom, wdBorderRight)
        If IsShown(r.ParagraphFormat.Borders(k)) Then ShownBorder = True: Exit Function
    Next k
End Function

Private Function IsShown(ByVal b As Border) As Boolean
    On Error Resume Next
    ' kieu = wdUndefined o mot doan: vien ghi "nil" trong tep, tuc la khong co vien
    IsShown = (b.LineStyle <> wdLineStyleNone And b.LineStyle <> wdUndefined And b.color <> wdColorWhite)
End Function

' Xet mot dong noi dung (loi go, de muc). Tra ve 0: khong phai noi dung; 1: chi xet co chu; 2: xet ca le, gian dong.
Private Function CheckBodyLine(ByVal i As Long, ByVal basisItalic As Boolean, ByVal sgA As Long) As Long
    Dim s As String, raw As String, r As Range, n As Long
    If mL(i).tbl > 0 Or Len(mL(i).comp) > 0 Or Not mL(i).first Then Exit Function
    If mL(i).p0 >= mTocS And mL(i).p0 < mTocE Then Exit Function
    s = mL(i).txt
    If Len(s) = 0 Then
        If BlankInside(i, sgA) Then AddIssue CK_SEE, "NOIDUNG", U("c\u00F3 d\u00F2ng tr\u1ED1ng gi\u1EEFa c\u00E1c \u0111o\u1EA1n"), U("Kho\u1EA3ng c\u00E1ch gi\u1EEFa c\u00E1c \u0111o\u1EA1n \u0111\u1EB7t b\u1EB1ng gi\u00E3n \u0111o\u1EA1n (Spacing), kh\u00F4ng g\u00F5 th\u00EAm d\u00F2ng tr\u1ED1ng."), LineRange(i)
        Exit Function
    End If
    If IsSeparatorLine(s) Or Not HasLetters(s) Then Exit Function
    CheckBodyLine = 1
    If IsAttachNote(s) Then Exit Function
    Set r = mDoc.Range(mL(i).p0, mL(i).p1 - 1)
    If IsPartHeading(s) Then
        If StyleFault(r, P_BOLD, 1, U("\u0111\u1EADm")) = U("ch\u01B0a in \u0111\u1EADm") Then AddIssue CK_BAD, "PHAN", U("ch\u01B0a in \u0111\u1EADm"), U("Ch\u1EEF ""Ph\u1EA7n, Ch\u01B0\u01A1ng, M\u1EE5c"" v\u00E0 s\u1ED1 th\u1EE9 t\u1EF1: m\u1ED9t d\u00F2ng ri\u00EAng, \u0111\u1EADm, c\u0103n gi\u1EEFa."), r
        If r.ParagraphFormat.Alignment <> wdAlignParagraphCenter Then AddIssue CK_BAD, "PHAN", U("ch\u01B0a c\u0103n gi\u1EEFa"), U("Ch\u1EEF ""Ph\u1EA7n, Ch\u01B0\u01A1ng, M\u1EE5c"" v\u00E0 s\u1ED1 th\u1EE9 t\u1EF1: m\u1ED9t d\u00F2ng ri\u00EAng, \u0111\u1EADm, c\u0103n gi\u1EEFa."), r
        Exit Function
    End If
    mL(i).hd = IsRomanHeading(s) And Len(s) <= 200
    If IsAllCaps(s) And Not mL(i).hd And Len(s) <= 150 Then
        If StyleFault(r, P_BOLD, 1, U("\u0111\u1EADm")) = U("ch\u01B0a in \u0111\u1EADm") Then
            ' "NGUOI LAP BANG" day sang phai o cuoi van ban: phan ky, khong phai de muc
            If Not IsPushedRight(LineRange(i).Paragraphs(1), s) Then AddIssue CK_SEE, "DEMUC", U("d\u00F2ng in hoa ch\u01B0a in \u0111\u1EADm"), U("T\u00EAn ph\u1EA7n, ch\u01B0\u01A1ng, \u0111\u1EC1 m\u1EE5c in hoa: \u0111\u1EADm."), r
        End If
        Exit Function
    End If
    CheckBodyLine = 2
    n = DieuPrefixLength(s)
    If n > 0 Then
        Set r = KeyRange(i, 1, Len(KeyOf(Left$(s, n))))
        If Not r Is Nothing Then If StyleFault(r, P_BOLD, 1, U("\u0111\u1EADm")) <> "" Then AddIssue CK_BAD, "DIEU", U("ch\u1EEF ""\u0110i\u1EC1u"" v\u00E0 s\u1ED1 th\u1EE9 t\u1EF1 ch\u01B0a in \u0111\u1EADm"), U("Ch\u1EEF ""\u0110i\u1EC1u"", s\u1ED1 th\u1EE9 t\u1EF1 v\u00E0 t\u00EAn c\u1EE7a \u0111i\u1EC1u: \u0111\u1EE9ng, \u0111\u1EADm."), r
    ElseIf mL(i).hd Then
        If StyleFault(r, P_BOLD, 1, U("\u0111\u1EADm")) = U("ch\u01B0a in \u0111\u1EADm") Then AddIssue CK_SEE, "DEMUC", U("\u0111\u1EC1 m\u1EE5c I, II, III... ch\u01B0a in \u0111\u1EADm"), U("\u0110\u1EC1 m\u1EE5c l\u1EDBn: \u0111\u1EADm."), r
    ElseIf basisItalic Then
        If StartsText(s, U("C\u0103n c\u1EE9")) Or StartsText(s, U("Theo \u0111\u1EC1 ngh\u1ECB")) Or StartsText(s, U("X\u00E9t \u0111\u1EC1 ngh\u1ECB")) Then
            If StyleFault(r, P_ITAL, 1, U("nghi\u00EAng")) = U("ch\u01B0a in nghi\u00EAng") Then AddIssue CK_BAD, "CANCU", U("ch\u01B0a in nghi\u00EAng"), U("C\u00E1c c\u0103n c\u1EE9 ban h\u00E0nh: ch\u1EEF nghi\u00EAng; cu\u1ED1i m\u1ED7i d\u00F2ng c\u00F3 d\u1EA5u ch\u1EA5m ph\u1EA9y, d\u00F2ng cu\u1ED1i d\u1EA5u ch\u1EA5m."), r
        End If
    End If
    ' loi go trong doan
    raw = Trim$(Replace(Replace(mL(i).raw, ChrW(160), " "), vbTab, " "))
    If FirstSpamGap(raw) > 0 And InStr(raw, "...") = 0 And InStr(raw, ChrW(8230)) = 0 And Not IsBoxLine(s) Then AddIssue CK_SEE, "NOIDUNG", U("c\u00F3 nhi\u1EC1u d\u1EA5u c\u00E1ch li\u1EC1n nhau"), U("Gi\u1EEFa hai ch\u1EEF ch\u1EC9 c\u00F3 m\u1ED9t d\u1EA5u c\u00E1ch."), LineRange(i)
    If SpaceBeforeMark(raw) Then AddIssue CK_SEE, "NOIDUNG", U("c\u00F3 d\u1EA5u c\u00E1ch tr\u01B0\u1EDBc d\u1EA5u c\u00E2u"), U("D\u1EA5u c\u00E2u g\u00F5 li\u1EC1n ngay sau ch\u1EEF, r\u1ED3i m\u1EDBi t\u1EDBi d\u1EA5u c\u00E1ch."), LineRange(i)
    If Not mL(i).one Then AddIssue CK_SEE, "NOIDUNG", U("ng\u1EAFt d\u00F2ng b\u1EB1ng Shift+Enter trong \u0111o\u1EA1n"), U("H\u1EBFt \u0111o\u1EA1n th\u00EC b\u1EA5m Enter; gi\u1EEFa c\u00E2u \u0111\u1EC3 Word t\u1EF1 xu\u1ED1ng d\u00F2ng."), LineRange(i)
    If mParty And Right$(s, 3) = "./." Then AddIssue CK_BAD, "NOIDUNG", U("k\u1EBFt th\u00FAc b\u1EB1ng ""./."""), U("Kh\u1ED1i \u0110\u1EA3ng: k\u1EBFt th\u00FAc b\u1EB1ng d\u1EA5u ch\u1EA5m (.)."), LineRange(i)
End Function

' Dong trong nam giua hai doan noi dung (khong tinh dong canh bang, canh phan ky, canh dau -----, co hinh, ngat trang).
Private Function BlankInside(ByVal i As Long, ByVal sgA As Long) As Boolean
    Dim a As Long, b As Long
    a = i - 1: b = i + 1
    If a < 1 Or b > mLn Then Exit Function
    If Len(mL(a).txt) = 0 Then Exit Function                ' chi neu dong trong dau tien cua cum
    Do While b < mLn And Len(mL(b).txt) = 0
        b = b + 1
    Loop
    If b >= sgA Or mL(a).tbl > 0 Or mL(b).tbl > 0 Or Len(mL(a).comp) > 0 Or Len(mL(b).comp) > 0 Then Exit Function
    If Len(mL(a).txt) < 40 Or Len(mL(b).txt) < 40 Then Exit Function
    If IsAllCaps(mL(a).txt) Or IsAllCaps(mL(b).txt) Then Exit Function
    If LineRange(i).InlineShapes.Count > 0 Then Exit Function
    If mDoc.Range(mL(a).p0, mL(b).p0).ShapeRange.Count > 0 Then Exit Function      ' chua cho cho hinh ve, anh noi
    If InStr(mDoc.Range(mL(i).p0, mL(b).p0 + 1).text, Chr(12)) > 0 Then Exit Function
    BlankInside = True
End Function

Private Function SpaceBeforeMark(ByVal s As String) As Boolean
    Dim k As Variant
    For Each k In Array(" ,", " ;", " :", " !", " ?", " )", "( ", " . ")
        If InStr(s, CStr(k)) > 0 Then SpaceBeforeMark = True: Exit Function
    Next k
    SpaceBeforeMark = (Right$(s, 2) = " .")
End Function

' ------------------------------------------------------------ doc dinh dang theo vung

Private Function IsMixed(ByVal v As Variant) As Boolean
    If VarType(v) = vbString Then
        IsMixed = (Len(v) = 0)
    Else
        IsMixed = (v = wdUndefined)
    End If
End Function

' Gia tri mot thuoc tinh cua ca vung; wdUndefined ("" voi phong) neu trong vung co nhieu gia tri.
Private Function PropOf(ByVal r As Range, ByVal prop As Long) As Variant
    Dim f As ParagraphFormat, a As Single, b As Single, x As Long, s As String
    mReads = mReads + 1
    PropOf = wdUndefined
    Select Case prop
        Case P_SIZE: PropOf = r.Font.size
        Case P_BOLD: PropOf = r.Font.bold
        Case P_ITAL: PropOf = r.Font.Italic
        Case P_COLOR: PropOf = r.Font.color
        Case P_MARK: PropOf = r.HighlightColorIndex
        Case P_ALIGN: PropOf = r.ParagraphFormat.Alignment
        Case P_FIRST
            Set f = r.ParagraphFormat
            a = f.leftIndent: b = f.FirstLineIndent
            If a <> wdUndefined And b <> wdUndefined Then PropOf = Round(a + b, 1)
        Case P_SPACE
            Set f = r.ParagraphFormat
            If f.SpaceBeforeAuto = wdUndefined Or f.SpaceAfterAuto = wdUndefined Then Exit Function
            a = f.SpaceBefore: b = f.SpaceAfter
            If f.SpaceBeforeAuto <> 0 Then a = 14
            If f.SpaceAfterAuto <> 0 Then b = 14
            If a <> wdUndefined And b <> wdUndefined Then PropOf = Round(a + b, 1)
        Case P_LINE
            Set f = r.ParagraphFormat
            x = f.LineSpacingRule: a = f.LineSpacing
            If x <> wdUndefined And a <> wdUndefined Then PropOf = x * 1000# + Round(a, 1)
        Case P_FONT
            s = ThemeFont(r.Font.name)
            If s = BODY_FONT Then s = ThemeFont(r.Font.NameOther)       ' chu co dau co the mang phong khac
            PropOf = s
    End Select
End Function

' Phong theo chu de cua van ban ("+Headings", "+Body") -> ten phong that.
Private Function ThemeFont(ByVal s As String) As String
    ThemeFont = s
    If Left$(s, 1) <> "+" Then Exit Function
    On Error Resume Next
    If InStr(1, s, "head", vbTextCompare) > 0 Then
        ThemeFont = mDoc.DocumentTheme.ThemeFontScheme.MajorFont(1).name
    Else
        ThemeFont = mDoc.DocumentTheme.ThemeFontScheme.MinorFont(1).name
    End If
    If Len(ThemeFont) = 0 Then ThemeFont = s
End Function

' Vung st..en nam tron trong ma cua mot truong (khong hien ra khi in).
Private Function InFieldCode(ByVal st As Long, ByVal en As Long) As Boolean
    Dim f As Field, i As Long
    If mCodeN < 0 Then
        mCodeN = 0
        ReDim mCode(1 To 2, 1 To 400)
        On Error Resume Next
        For Each f In mDoc.Fields
            If mCodeN = 400 Then Exit For
            mCodeN = mCodeN + 1
            mCode(1, mCodeN) = f.code.Start - 1: mCode(2, mCodeN) = f.code.End + 1
        Next f
        On Error GoTo 0
    End If
    For i = 1 To mCodeN
        If st >= mCode(1, i) And en <= mCode(2, i) Then InFieldCode = True: Exit Function
    Next i
End Function

' Cac doan lien nhau co cung gia tri thuoc tinh trong vung r (chi lay cho co chu): Array(dau, cuoi, gia tri).
Private Function RunsOf(ByVal r As Range, ByVal prop As Long) As Collection
    Dim c As New Collection
    SplitRuns r.Start, r.End, prop, c, 0
    Set RunsOf = c
End Function

Private Sub SplitRuns(ByVal st As Long, ByVal en As Long, ByVal prop As Long, ByVal c As Collection, ByVal depth As Long)
    Dim r As Range, v As Variant, md As Long
    If en <= st Or depth > 20 Then Exit Sub
    Set r = mDoc.Range(st, en)
    v = PropOf(r, prop)
    If Not IsMixed(v) Or en - st <= 1 Then
        If HasLetters(r.text) Then If Not InFieldCode(st, en) Then c.Add Array(st, en, v)
    ElseIf mReads < READ_MAX Then
        md = (st + en) \ 2
        SplitRuns st, md, prop, c, depth + 1
        SplitRuns md, en, prop, c, depth + 1
    End If
End Sub

' Ra mot thuoc tinh tren cac dong ix(lo..hi): doc ca vung mot lan, lan nhieu gia tri thi chia doi.
Private Sub ScanProp(ByRef ix() As Long, ByVal lo As Long, ByVal hi As Long, ByVal prop As Long)
    Dim r As Range, v As Variant, i As Long, md As Long, c As Variant, noList As Boolean
    If mReads > READ_MAX Then Exit Sub
    Set r = mDoc.Range(mL(ix(lo)).p0, mL(ix(hi)).p1)
    v = PropOf(r, prop)
    If Not IsMixed(v) Then
        If prop = P_ALIGN Then
            For i = lo To hi
                mL(ix(i)).al = v
            Next i
        End If
        If ValueFault(prop, v) = "" Then Exit Sub
        If prop = P_FIRST Then noList = (r.ListFormat.ListType = wdListNoNumbering)
        For i = lo To hi
            If LineCounts(ix(i), prop, noList) Then ReportValue prop, v, LineRange(ix(i))
        Next i
    ElseIf lo < hi Then
        md = (lo + hi) \ 2
        ScanProp ix, lo, md, prop
        ScanProp ix, md + 1, hi, prop
    ElseIf prop = P_SIZE Or prop = P_FONT Or prop = P_COLOR Or prop = P_MARK Then
        For Each c In RunsOf(r, prop)
            If Not IsMixed(c(2)) Then If ValueFault(prop, c(2)) <> "" Then ReportValue prop, c(2), mDoc.Range(c(0), c(1))
        Next c
    End If
End Sub

' Dong i co xet thuoc tinh nay khong (dong ngan khong can can deu; da lui bang Tab; muc danh so tu dong...).
Private Function LineCounts(ByVal i As Long, ByVal prop As Long, ByVal noList As Boolean) As Boolean
    LineCounts = True
    Select Case prop
        Case P_ALIGN
            LineCounts = (Len(mL(i).txt) > 100)
        Case P_FIRST
            If mL(i).hd Or mL(i).al = wdAlignParagraphCenter Or mL(i).al = wdAlignParagraphRight Then LineCounts = False: Exit Function
            If LeadBlanks(mL(i).raw) >= 3 Or Len(mL(i).txt) < 30 Then LineCounts = False: Exit Function
            If Not IsKeyChar(Left$(mL(i).txt, 1)) And InStr(U("-+*\u2022\u2013\u2014(""\u201C\u201D'\u2018\u2019"), Left$(mL(i).txt, 1)) = 0 Then LineCounts = False: Exit Function     ' o danh dau, ky hieu o dau dong
            If Not noList Then LineCounts = (LineRange(i).ListFormat.ListType = wdListNoNumbering)
        Case P_SPACE
            If i > 1 Then If Len(mL(i - 1).txt) = 0 Then LineCounts = False
            If i < mLn Then If Len(mL(i + 1).txt) = 0 Then LineCounts = False
    End Select
    If Not LineCounts Then Exit Function
    If IsFillLine(mL(i).txt) Then LineCounts = False: Exit Function                 ' dong cham de ghi tay
    ' ngay thang, chuc vu, ho ten day sang nua phai trang (cuoi ban ke khai, don), "don vi tinh: dong": khong phai doan noi dung
    If (prop = P_FIRST Or prop = P_SPACE Or prop = P_LINE) And Len(mL(i).txt) <= 90 Then
        If IsPushedRight(LineRange(i).Paragraphs(1), mL(i).txt) Then LineCounts = False: Exit Function
    End If
    If mL(i).al = -1 Then mL(i).al = LineRange(i).ParagraphFormat.Alignment          ' co chu duoc xet truoc can le
    If mL(i).al <> wdAlignParagraphCenter Then Exit Function
    ' chu thich hinh, bang; ten phu luc, bieu mau nam giua van ban ("ve ..." can giua, duoi co dau ngan cach): khong phai doan noi dung
    If prop = P_SPACE Or prop = P_LINE Or prop = P_SIZE Then LineCounts = Not IsCaption(LineRange(i).Paragraphs(1), mL(i).txt)
    If LineCounts And (prop = P_SPACE Or prop = P_LINE) Then LineCounts = Not InSubTitle(LineRange(i).Paragraphs(1), mL(i).txt)
End Function

Private Sub ReportValue(ByVal prop As Long, ByVal v As Variant, ByVal r As Range)
    Dim t As String
    t = ValueFault(prop, v)
    Select Case prop
        Case P_SIZE: AddIssue CK_BAD, "NOIDUNG", t, U("C\u1EE1 ch\u1EEF ") & IIf(mParty, "14 - 15.", "13 - 14."), r
        Case P_ALIGN: AddIssue CK_BAD, "NOIDUNG", t, U("C\u0103n \u0111\u1EC1u hai b\u00EAn (Justify)."), r
        Case P_FIRST: AddIssue CK_BAD, "NOIDUNG", t, IIf(mParty, U("Ch\u1EEF \u0111\u1EA7u \u0111o\u1EA1n l\u00F9i v\u00E0o kho\u1EA3ng 1 cm."), U("Ch\u1EEF \u0111\u1EA7u \u0111o\u1EA1n l\u00F9i v\u00E0o 1 cm ho\u1EB7c 1,27 cm.")), r
        Case P_SPACE: AddIssue CK_BAD, "NOIDUNG", t, U("Kho\u1EA3ng c\u00E1ch gi\u1EEFa c\u00E1c \u0111o\u1EA1n t\u1ED1i thi\u1EC3u 6 pt."), r
        Case P_LINE: AddIssue CK_BAD, "NOIDUNG", t, IIf(mParty, U("Gi\u00E3n d\u00F2ng Exactly 18 - 22 pt."), U("T\u1EEB d\u00F2ng \u0111\u01A1n (Single) t\u1EDBi 1,5 d\u00F2ng (1.5 lines).")), r
        Case P_FONT: AddIssue CK_BAD, "PHONG", t, U("Ph\u00F4ng Times New Roman, b\u1ED9 m\u00E3 Unicode, cho to\u00E0n v\u0103n b\u1EA3n."), r
        Case P_COLOR: AddIssue CK_SEE, "MAUCHU", t, U("Ch\u1EEF m\u00E0u \u0111en."), r
        Case P_MARK: If InStr(r.Paragraphs(1).Range.text, "[") = 0 Then AddIssue CK_SEE, "TONEN", t, U("B\u1ECF t\u00F4 n\u1EC1n tr\u01B0\u1EDBc khi tr\u00ECnh k\u00FD."), r
    End Select
End Sub

' Gia tri thuoc tinh sai the nao; "" neu nam trong khoang cho phep.
Private Function ValueFault(ByVal prop As Long, ByVal v As Variant) As String
    Dim ru As Long, sp As Single, k As Long
    Select Case prop
        Case P_SIZE
            If v < IIf(mParty, 14, 13) - 0.05 Or v > IIf(mParty, 15, 14) + 0.05 Then ValueFault = U("c\u1EE1 ch\u1EEF ") & NumText(CSng(v))
        Case P_ALIGN
            If v = wdAlignParagraphLeft Or v = wdAlignParagraphRight Then ValueFault = U("ch\u01B0a c\u0103n \u0111\u1EC1u hai b\u00EAn")
        Case P_FIRST
            If v < CmToPt(0.9) Then
                ValueFault = U("ch\u01B0a l\u00F9i \u0111\u1EA7u d\u00F2ng (ho\u1EB7c l\u00F9i qu\u00E1 \u00EDt)")
            ElseIf v > CmToPt(1.6) Then
                ValueFault = U("l\u00F9i \u0111\u1EA7u d\u00F2ng qu\u00E1 s\u00E2u")
            End If
        Case P_SPACE
            If v < 5.9 Then ValueFault = U("kho\u1EA3ng c\u00E1ch gi\u1EEFa c\u00E1c \u0111o\u1EA1n d\u01B0\u1EDBi 6 pt")
        Case P_LINE
            ru = Int(v / 1000): sp = v - ru * 1000#
            If mParty Then
                If (ru = wdLineSpaceExactly Or ru = wdLineSpaceAtLeast) And sp >= 17.9 And sp <= 22.1 Then Exit Function
            Else
                If ru = wdLineSpaceSingle Or ru = wdLineSpace1pt5 Then Exit Function
                If ru = wdLineSpaceMultiple And sp >= 11.8 And sp <= 18.2 Then Exit Function
                If ru = wdLineSpaceExactly And sp >= 14.9 And sp <= 24.6 Then Exit Function
                If ru = wdLineSpaceAtLeast And sp <= 24.6 Then Exit Function
            End If
            Select Case ru
                Case wdLineSpaceSingle: ValueFault = U("gi\u00E3n d\u00F2ng \u0111\u01A1n (Single)")
                Case wdLineSpace1pt5: ValueFault = U("gi\u00E3n 1,5 d\u00F2ng")
                Case wdLineSpaceDouble: ValueFault = U("gi\u00E3n 2 d\u00F2ng")
                Case wdLineSpaceMultiple: ValueFault = U("gi\u00E3n ") & NumText(Round(sp / 12, 2)) & U(" d\u00F2ng")
                Case wdLineSpaceExactly: ValueFault = U("gi\u00E3n d\u00F2ng Exactly ") & NumText(sp) & " pt"
                Case Else: ValueFault = U("gi\u00E3n d\u00F2ng At least ") & NumText(sp) & " pt"
            End Select
        Case P_FONT
            If v = BODY_FONT Then Exit Function
            Select Case LCase$(v)
                Case "symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings", "cambria math", "ms gothic", "segoe ui symbol", "segoe ui emoji": Exit Function
            End Select
            ValueFault = U("c\u00F3 ch\u1EEF ph\u00F4ng ") & v & IIf(LCase$(Left$(v, 3)) = ".vn", U(" (TCVN3, kh\u00F4ng ph\u1EA3i Unicode)"), "")
        Case P_COLOR
            If v = wdColorAutomatic Or v = 0 Then Exit Function
            If v < 0 Then
                k = (v And &HF000000) \ &H1000000           ' mau theo chu de: 13 = Text 1, 0 = Dark 1 (den)
                If (k = 13 Or k = 0) And (v And &HFFFF&) = &HFFFF& Then Exit Function
            End If
            ValueFault = U("c\u00F3 ch\u1EEF m\u00E0u kh\u00E1c \u0111en")
        Case P_MARK
            If v <> wdNoHighlight Then ValueFault = U("c\u00F3 ch\u1EEF \u0111ang t\u00F4 n\u1EC1n (Highlight)")
    End Select
End Function

' ============================================================ Phong, mau, chu ky, cho con do

Private Sub CheckFonts()
    Dim ix() As Long, n As Long, i As Long, lim As Long
    ReDim ix(1 To mLn + 1)
    lim = IIf(gCheckHeadOnly, LastHeadLine(), mLn)
    For i = 1 To lim
        If mL(i).first And Not (mL(i).p0 >= mTocS And mL(i).p0 < mTocE) Then
            If HasLetters(mL(i).raw) Or Not mL(i).one Then n = n + 1: ix(n) = i
        End If
    Next i
    If n = 0 Then Exit Sub
    ScanProp ix, 1, n, P_FONT
    ScanProp ix, 1, n, P_COLOR
    ScanProp ix, 1, n, P_MARK
    For i = 1 To lim
        If HasLooseMark(mL(i).raw) Then NoteLooseMarks i
        If Not gCheckOldFont Then If HasHiddenMark(mL(i).raw) Then NoteHiddenMark i     ' phong .VnTime: "u" trung ma gach noi mem
    Next i
End Sub

' Dong ln co ky tu an: chi vao chu ngay sau ky tu an dau tien.
Private Sub NoteHiddenMark(ByVal ln As Long)
    Dim i As Long, k As Long, m As Long, ch As String
    m = Len(mL(ln).key)
    If m = 0 Then Exit Sub
    For i = 1 To Len(mL(ln).raw)
        ch = Mid$(mL(ln).raw, i, 1)
        If IsKeyChar(ch) Then
            k = k + 1
        ElseIf HasHiddenMark(ch) Then
            If k < m Then k = k + 1
            AddIssue CK_SEE, "PHONG", U("c\u00F3 k\u00FD t\u1EF1 \u1EA9n l\u1EABn trong ch\u1EEF"), U("G\u1EA1ch n\u1ED1i m\u1EC1m (b\u1EA5m nh\u1EA7m Ctrl + d\u1EA5u tr\u1EEB) ho\u1EB7c k\u00FD t\u1EF1 r\u1ED9ng 0 ch\u00E9p t\u1EEB web: kh\u00F4ng nh\u00ECn th\u1EA5y ") & _
                U("nh\u01B0ng l\u00E0m t\u00ECm ki\u1EBFm kh\u00F4ng ra ch\u1EEF. N\u00FAt Chu\u1EA9n h\u00F3a b\u1ECF gi\u00FAp."), KeyRange(ln, k, k)
            Exit Sub
        End If
    Next i
End Sub

' Tung tu co chu go dau roi (Unicode to hop) trong dong ln.
Private Sub NoteLooseMarks(ByVal ln As Long)
    Dim s As String, ch As String, i As Long, k As Long, k1 As Long, hit As Boolean
    s = mL(ln).raw & " "
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If IsKeyChar(ch) Then
            k = k + 1
            If k1 = 0 Then k1 = k
        ElseIf IsLooseMark(ch) Then
            If k1 > 0 Then hit = True
        Else
            If hit Then AddIssue CK_SEE, "PHONG", U("ch\u1EEF g\u00F5 d\u1EA5u r\u1EDDi (Unicode t\u1ED5 h\u1EE3p)"), U("Nh\u00ECn nh\u01B0 ch\u1EEF th\u01B0\u1EDDng nh\u01B0ng t\u00ECm ki\u1EBFm kh\u00F4ng ra, so ch\u1EEF kh\u00F4ng kh\u1EDBp. ") & _
                U("N\u00FAt Chu\u1EA9n h\u00F3a \u0111\u1ED5i sang ch\u1EEF th\u01B0\u1EDDng d\u00F9ng; khi g\u00F5, ch\u1ECDn b\u1EA3ng m\u00E3 Unicode trong UniKey (kh\u00F4ng ch\u1ECDn Unicode t\u1ED5 h\u1EE3p)."), KeyRange(ln, k1, k)
            k1 = 0: hit = False
        End If
    Next i
End Sub

Private Function LastHeadLine() As Long
    Dim i As Long
    For i = 1 To mSn
        If mS(i).ln > LastHeadLine Then LastHeadLine = mS(i).ln
    Next i
End Function

' Phan ky: co du ho ten, khong bi tach sang hai trang, khong dung rieng mot trang.
Private Sub CheckSign()
    Dim i As Long, rA As Range, rB As Range, pA As Long, pB As Long, pN As Long, lnA As Long, below As Boolean
    For i = 1 To mSn
        Select Case mS(i).comp
            Case "QUYENHAN", "CHUCVU"
                If rA Is Nothing Then Set rA = SpotRange(i): lnA = mS(i).ln
            Case "HOTEN": Set rB = SpotRange(i)
        End Select
    Next i
    If rA Is Nothing Then Exit Sub
    If LastSpot("HOTEN") = 0 Then
        If rA.Information(wdWithInTable) Then below = NameBelow(mDoc, rA.Tables(1))        ' ho ten go ngoai bang, ngay duoi bang chu ky
        If Not below Then AddIssue CK_SEE, "HOTEN", U("ch\u01B0a c\u00F3 h\u1ECD t\u00EAn ng\u01B0\u1EDDi k\u00FD"), U("H\u1ECD t\u00EAn ng\u01B0\u1EDDi k\u00FD \u0111\u1EB7t d\u01B0\u1EDBi ch\u1EEF k\u00FD, ch\u1EEF th\u01B0\u1EDDng, \u0111\u1EADm."), rA
    End If
    If rB Is Nothing Then Exit Sub
    pA = CheckPageOf(rA): pB = CheckPageOf(rB)
    If pA > 0 And pB > pA Then AddIssue CK_SEE, "HOTEN", U("ph\u1EA7n k\u00FD b\u1ECB t\u00E1ch hai trang (ch\u1EE9c v\u1EE5 trang ") & pA & U(", h\u1ECD t\u00EAn trang ") & pB & ")", U("Quy\u1EC1n h\u1EA1n, ch\u1EE9c v\u1EE5, ch\u1EEF k\u00FD, h\u1ECD t\u00EAn n\u1EB1m tr\u00EAn c\u00F9ng m\u1ED9t trang."), rB
    ' doan noi dung cuoi cung phia tren phan ky
    For i = lnA - 1 To 1 Step -1
        If Len(mL(i).txt) > 0 Then
            If mL(i).tbl <> mL(lnA).tbl Or (mL(i).tbl = 0 And Len(mL(i).txt) > 60) Then Exit For
        End If
    Next i
    If i < 1 Then Exit Sub
    pN = CheckPageOf(mDoc.Range(mL(i).p1 - 1, mL(i).p1 - 1))
    If pN > 0 And pA > pN Then AddIssue CK_SEE, "QUYENHAN", U("ph\u1EA7n k\u00FD \u0111\u1EE9ng ri\u00EAng m\u1ED9t trang"), U("Trang c\u00F3 ch\u1EEF k\u00FD n\u00EAn c\u00F3 \u00EDt nh\u1EA5t hai d\u00F2ng n\u1ED9i dung."), rA
End Sub

Private Sub CheckLeftovers()
    Dim i As Long, k As Long, j As Long, t As String, n As Long, lim As Long
    lim = IIf(gCheckHeadOnly, LastHeadLine(), mLn)
    For i = 1 To lim
        k = InStr(mL(i).txt, "[")
        If k > 0 Then
            j = InStr(k, mL(i).txt, "]")
            If j > k + 1 Then
                t = Mid$(mL(i).txt, k + 1, j - k - 1)
                If Not IsNumeric(t) Then AddIssue CK_SEE, "CHODIEN", U("c\u00F2n ch\u1ED7 trong d\u1EA5u [ ... ] ch\u01B0a \u0111i\u1EC1n"), U("\u0110i\u1EC1n n\u1ED9i dung r\u1ED3i b\u1ECF d\u1EA5u ngo\u1EB7c vu\u00F4ng."), LineRange(i)
            End If
        End If
    Next i
    On Error Resume Next
    n = mDoc.Revisions.Count
    If n > 0 Then AddIssue CK_SEE, "VETSUA", U("c\u00F2n ") & n & U(" v\u1EBFt s\u1EEDa (Track Changes) ch\u01B0a ch\u1EA5p nh\u1EADn"), U("Ch\u1EA5p nh\u1EADn ho\u1EB7c b\u1ECF v\u1EBFt s\u1EEDa (th\u1EBB Review / Xem l\u1EA1i) tr\u01B0\u1EDBc khi tr\u00ECnh k\u00FD."), mDoc.Revisions(1).Range
    n = mDoc.Comments.Count
    If n > 0 Then AddIssue CK_SEE, "VETSUA", U("c\u00F2n ") & n & U(" nh\u1EADn x\u00E9t (Comment) b\u00EAn l\u1EC1"), U("X\u00F3a nh\u1EADn x\u00E9t tr\u01B0\u1EDBc khi tr\u00ECnh k\u00FD."), mDoc.Comments(1).Scope
End Sub
