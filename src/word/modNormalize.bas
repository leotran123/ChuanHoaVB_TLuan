Attribute VB_Name = "modNormalize"
Option Explicit

' Chuan hoa the thuc van ban dang mo theo khoi (dang / Nha nuoc).
' Quy trinh: le trang -> bang tieu de -> noi dung -> bang chu ky -> ten co quan dai
' -> so trang -> ra soat va lap bao cao. Toan bo thao tac gop thanh 1 buoc Hoan tac (Ctrl+Z).

Private Pf As TProfile
Private mBlock As Long
Private mFixes As String
Private mWarnings As String
Private mPendingRules As Collection
Private mTitle As String
Private mHeadName As String           ' ten in hoa can giua khong co trong danh sach ten loai ("BANG PHAN CONG..."): chi dung de chon loi nhac
Private mTitleStart As Long
Private mHasVv As Boolean
Private mLooseSign As Boolean
Private mNumberText As String
Private mHasDate As Boolean
Private mHeaderOnly As Boolean      ' kho ngang: chi chuan hoa phan dau
Private mHeaderEnd As Long          ' vi tri het phan ten loai / trich yeu (che do chi phan dau)
Private mAgencyBelow As Boolean     ' o cot trai dang xet chi co ten co quan, o ngay duoi con tiep ten co quan
Private mJoinedPar As Collection    ' cap tren / ten co quan cua don vi khop khi tach dong go lien (SplitJoinedAgency)
Private mJoinedAg As Collection
Private mAgencyAbove As Boolean     ' o cot trai dang xet tiep theo ten co quan o o ngay tren
Private mBelowCont As Boolean       ' o duoi mo dau bang XA, PHUONG... (cung mot ten voi o tren)
Private mDetected As Long           ' khoi nhan ra tu chinh van ban (0: khong ro)
Private mTitleLines As Collection   ' duong ke ve tay duoi trich yeu, se thay bang dau ngan cach gan lien dong chu (NoteDrawnLines)
Private mKeepLines As Collection    ' duong ke ve tay khac: giu dung khoang cach voi dong chu ngay tren (KeepLineGaps)
Private mLineOwn As Boolean         ' co duong ke ve tay nam o mot doan trong rieng, de nguyen (HasDrawnLine)
Private mKeepFloat As String        ' "|2|5|": so thu tu cac bang noi phai de nguyen (NoteFloatTables)
Private mSignGaps As Collection     ' cho chua de ky truoc khi dinh dang: Array(ho ten, cach dong chuc vu bao nhieu pt, doan, cao, trang) (NoteSignGaps)
Private mKeepHead As Range          ' phan dau go ngoai bang, khong dung duoc bang tieu de: khong don Tab, dau cach dung de chia hai ben
Private mKeepTail As Range          ' phan Noi nhan, chu ky co khung chu, con dau ve khop voi tung dong: de nguyen han (KeepTailAsIs)

Private Const PUSH_MIN As Single = 141.7    ' dong chu bat dau cach le trai tu 5 cm tro len: nguoi soan co y day sang phai (IsPushedRight)

Public LastReport As String

' ============================================================ diem vao

Public Sub NormalizeActiveDocument()
    Dim report As String, doc As Document, Track As Boolean, sel As Long, det As Long, force As Long, ans As Long
    gCheckOnly = False
    If Not GetEditableDocument(doc, U("Chu\u1EA9n h\u00F3a th\u1EC3 th\u1EE9c")) Then Exit Sub
    ' Khoi dang va khoi Nha nuoc tach rieng: van ban co Quoc hieu / "dANG CONG SAN VIET NAM" luon chuan hoa theo
    ' dung khoi cua van ban, ke ca khi o Khoi dang chon khoi kia (xem ResolveBlock) -> khong bao gio ap lan.
    force = -1
    ' dang bat Theo doi thay doi: moi cho chuan hoa thanh mot vet sua -> hoi tam tat
    Track = doc.TrackRevisions
    If Track Then
        If msg(U("V\u0103n b\u1EA3n \u0111ang b\u1EADt Theo d\u00F5i thay \u0111\u1ED5i (Track Changes). N\u1EBFu \u0111\u1EC3 b\u1EADt, m\u1ECDi ch\u1ED7 chu\u1EA9n h\u00F3a s\u1EBD th\u00E0nh v\u1EBFt s\u1EEDa.") & vbCrLf & vbCrLf & _
               U("T\u1EA1m t\u1EAFt Theo d\u00F5i thay \u0111\u1ED5i trong l\u00FAc chu\u1EA9n h\u00F3a? (Yes: t\u1EAFt t\u1EA1m r\u1ED3i b\u1EADt l\u1EA1i; No: d\u1EEBng, kh\u00F4ng chu\u1EA9n h\u00F3a)"), _
               vbYesNo + vbQuestion, U("Chu\u1EA9n h\u00F3a th\u1EC3 th\u1EE9c")) <> vbYes Then Exit Sub
        doc.TrackRevisions = False
    End If
    ProgShow doc.name
    report = NormalizeDocument(doc, force)
    ProgClose
    If Track Then doc.TrackRevisions = True
    msg report, vbInformation, U("B\u00E1o c\u00E1o chu\u1EA9n h\u00F3a th\u1EC3 th\u1EE9c")
End Sub

' Van ban dang lam viec co sua duoc khong. Tra False (va bao) khi: chua mo van ban; van ban dang o che do
' Chi xem (Protected View, hay gap voi tep tai tu Zalo, email: khi do ActiveDocument lai la van ban KHAC);
' van ban bi khoa sua (Restrict Editing).
Public Function GetEditableDocument(ByRef doc As Document, ByVal title As String) As Boolean
    Dim pv As Object
    On Error Resume Next
    Set pv = Application.ActiveProtectedViewWindow
    On Error GoTo 0
    If Not pv Is Nothing Then
        msg U("V\u0103n b\u1EA3n \u0111ang m\u1EDF \u1EDF ch\u1EBF \u0111\u1ED9 Ch\u1EC9 xem (Protected View).") & vbCrLf & _
            U("B\u1EA5m n\u00FAt Enable Editing (Cho ph\u00E9p ch\u1EC9nh s\u1EEDa) tr\u00EAn thanh m\u00E0u v\u00E0ng \u1EDF \u0111\u1EA7u v\u0103n b\u1EA3n r\u1ED3i b\u1EA5m l\u1EA1i."), vbExclamation, title
        Exit Function
    End If
    If Documents.Count = 0 Then
        msg U("Ch\u01B0a c\u00F3 v\u0103n b\u1EA3n n\u00E0o \u0111ang m\u1EDF."), vbExclamation, title
        Exit Function
    End If
    Set doc = ActiveDocument
    If doc.ProtectionType <> wdNoProtection Then
        msg U("V\u0103n b\u1EA3n \u0111ang b\u1ECB kh\u00F3a s\u1EEDa (Restrict Editing / H\u1EA1n ch\u1EBF ch\u1EC9nh s\u1EEDa).") & vbCrLf & _
            U("M\u1EDF kh\u00F3a \u1EDF th\u1EBB Review (Xem l\u1EA1i) > Restrict Editing > Stop Protection r\u1ED3i b\u1EA5m l\u1EA1i."), vbExclamation, title
        Exit Function
    End If
    GetEditableDocument = True
End Function

' Chu TCVN3 -> Unicode va kieu dat dau (tuy chon o hop Cai dat > Cau hinh). Loi o day khong lam dung chuan hoa.
Private Sub ConvertVnText(ByVal doc As Document)
    Dim n As Long, tS As Long, shown As Boolean
    On Error GoTo Fail
    shown = Application.ScreenUpdating
    Application.ScreenUpdating = False      ' sua tung chu: khong ve lai man hinh
    n = ComposeDoc(doc)
    If n > 0 Then AddFix U("\u0110\u1ED5i ") & n & U(" ch\u1EEF g\u00F5 d\u1EA5u r\u1EDDi (Unicode t\u1ED5 h\u1EE3p) sang ch\u1EEF th\u01B0\u1EDDng d\u00F9ng (Unicode d\u1EF1ng s\u1EB5n).")
    If GetConvertTcvn3() Or gCheckOnly Then
        n = ConvertTcvn3(doc)
        If n > 0 Then AddFix U("\u0110\u1ED5i ch\u1EEF TCVN3 (ph\u00F4ng .VnTime...) sang Unicode, ph\u00F4ng Times New Roman.")
        If gCheckOnly Then gCheckOldFont = (n > 0)
    End If
    If Not gCheckOnly Then
        n = DropHiddenMarks(doc)            ' sau khi doi chu TCVN3: "u" cua phong .VnTime trung ma gach noi mem
        If n > 0 Then AddFix U("B\u1ECF ") & n & U(" k\u00FD t\u1EF1 \u1EA9n l\u1EABn trong ch\u1EEF (g\u1EA1ch n\u1ED1i m\u1EC1m, kho\u1EA3ng tr\u1EAFng r\u1ED9ng 0).")
    End If
    tS = GetToneStyle()
    If tS <> TONE_KEEP And Not gCheckOnly Then
        If ApplyToneStyle(doc, tS) > 0 Then
            AddFix U("\u0110\u1EB7t d\u1EA5u thanh ") & IIf(tS = TONE_OLD, U("ki\u1EC3u c\u0169 (h\u00F2a, kh\u1ECFe, th\u1EE7y)."), U("ki\u1EC3u m\u1EDBi (ho\u00E0, kho\u1EBB, thu\u1EF7)."))
        End If
    End If
    Application.ScreenUpdating = shown
    Exit Sub
Fail:
    AddWarning U("Kh\u00F4ng \u0111\u1ED5i \u0111\u01B0\u1EE3c ch\u1EEF TCVN3, ch\u1EEF d\u1EA5u r\u1EDDi, ki\u1EC3u d\u1EA5u: ") & Err.Description
    Application.ScreenUpdating = shown
End Sub

Public Function NormalizeDocument(ByVal doc As Document, Optional ByVal forceBlock As Long = -1) As String
    Dim detected As Long, mismatch As Boolean, undoOpen As Boolean, nDraw As Long
    Dim header As Table, sign As Table

    mFixes = "": mWarnings = "": mTitle = "": mHeadName = "": mTitleStart = -1: mDetected = 0
    mHasVv = False: mLooseSign = False: mNumberText = "": mHasDate = False
    Set mPendingRules = New Collection
    Set mSignGaps = New Collection
    Set mKeepTail = Nothing
    Set mKeepHead = Nothing
    ClearShapeNotes

    On Error Resume Next
    If Not gCheckOnly Then
        nDraw = CountDrawings(doc)
        Application.UndoRecord.StartCustomRecord U("Chu\u1EA9n h\u00F3a th\u1EC3 th\u1EE9c")
        undoOpen = (Err.Number = 0)
        Err.Clear
    End If
    On Error GoTo Fail
    ConvertVnText doc                   ' TCVN3 -> Unicode, kieu dau: truoc khi nhan dien khoi (can doc duoc chu)

    If forceBlock > 0 Then
        mBlock = forceBlock
        detected = DetectBlock(doc)
    Else
        mBlock = ResolveBlock(doc, detected, mismatch)
    End If
    mDetected = detected
    If gCheckOnly Then
        Pf = DefaultProfile(mBlock)     ' nut "Chi kiem tra": theo quy dinh cua khoi, khong theo tuy chon cua don vi
        gCheckBlock = mBlock
        gCheckDetected = detected
    Else
        Pf = GetProfile(mBlock, False)
    End If
    On Error Resume Next
    If doc.Revisions.Count > 0 Then
        AddWarning U("V\u0103n b\u1EA3n c\u00F2n ") & doc.Revisions.Count & U(" v\u1EBFt s\u1EEDa (Track Changes) ch\u01B0a ch\u1EA5p nh\u1EADn: n\u00EAn Accept/Reject ") & _
                   U("(th\u1EBB Review / Xem l\u1EA1i) tr\u01B0\u1EDBc khi chu\u1EA9n h\u00F3a, v\u00EC ch\u1EEF \u0111\u00E3 x\u00F3a v\u1EABn c\u00F2n trong v\u0103n b\u1EA3n.")
    End If
    Err.Clear
    On Error GoTo Fail

    Application.ScreenUpdating = False
    ProgStep 1
    ' Van ban kho ngang (bieu mau, phu luc bang bieu): chi chuan hoa phan dau (ten co quan, tieu de,
    ' ngay thang, ten loai, trich yeu); giu nguyen le, noi dung, bang, chu ky.
    mHeaderOnly = (doc.Sections(1).PageSetup.Orientation = wdOrientLandscape)
    mHeaderEnd = 0
    ' Truoc khi doi le, gian doan: duong ke ve tay va bang noi phai xet theo vi tri dang hien thi
    SettleLayout doc
    NoteDrawnLines doc
    NoteFloatTables doc
    NoteOtherShapes doc
    NoteSignGaps doc
    If mHeaderOnly Then
        AddFix U("V\u0103n b\u1EA3n kh\u1ED5 ngang: ch\u1EC9 chu\u1EA9n h\u00F3a ph\u1EA7n \u0111\u1EA7u (t\u00EAn c\u01A1 quan, ti\u00EAu \u0111\u1EC1, ng\u00E0y th\u00E1ng, t\u00EAn lo\u1EA1i); gi\u1EEF nguy\u00EAn l\u1EC1 trang, n\u1ED9i dung v\u00E0 b\u1EA3ng bi\u1EC3u.")
    Else
        ApplyPageSetup doc
        With doc.Content.Font
            .name = BODY_FONT
            .NameAscii = BODY_FONT
            .NameOther = BODY_FONT
        End With
    End If
    ' dat ngon ngu tieng Viet: Word khong gach do ca van ban theo tu dien tieng Anh
    ' (may co bo kiem tra chinh ta tieng Viet cua Office thi Word tu gach tu sai).
    On Error Resume Next
    doc.Content.LanguageID = wdVietnamese
    ' Gian doan "Tu dong" (hay co khi chep tu web) lan at so pt dat sau -> tat de gian doan dung quy dinh
    If Not mHeaderOnly Then
        doc.Content.ParagraphFormat.SpaceBeforeAuto = False
        doc.Content.ParagraphFormat.SpaceAfterAuto = False
    End If
    ' Thut le ghi theo "ky tu", gian doan ghi theo "dong" (WPS, Word tieng Trung) cung lan at so pt dat sau
    If Not gCheckOnly Then DropUnits doc.Content.ParagraphFormat
    On Error GoTo Fail

    ' Khung vien doan chep ve: bo truoc khi nhan dien (doan trong co khung bi nhan nham la duong ke duoi trich yeu)
    If Not mHeaderOnly Then
        Dim nBorder As Long
        nBorder = ClearParaBorders(doc)
        If nBorder > 0 Then AddFix U("B\u1ECF khung vi\u1EC1n \u0111o\u1EA1n v\u0103n (Borders) \u1EDF ") & nBorder & U(" \u0111o\u1EA1n.")
        ' Bang noi (Text wrapping = Around): chu don trang thi bang chu ky, bang tieu de phu luc de len nhau
        nBorder = UnfloatTables(doc)
        If nBorder > 0 Then AddFix U("B\u1ECF ch\u1EBF \u0111\u1ED9 b\u1EA3ng n\u1ED5i (Text wrapping) \u1EDF ") & nBorder & U(" b\u1EA3ng \u0111\u1EC3 b\u1EA3ng kh\u00F4ng \u0111\u00E8 l\u00EAn ch\u1EEF.")
    End If
    ReplaceTitleLines doc               ' sau ClearParaBorders (duong ke thay vao la vien duoi cua doan)

    ProgStep 2
    Set header = FindHeaderTable(doc)
    If header Is Nothing Then
        Set header = BuildHeaderTable(doc)
    Else
        AbsorbLooseAfterHeader doc, header
    End If
    If header Is Nothing Then
        AddWarning U("Kh\u00F4ng th\u1EA5y b\u1EA3ng ti\u00EAu \u0111\u1EC1 (t\u00EAn c\u01A1 quan | ti\u00EAu \u0111\u1EC1) \u1EDF \u0111\u1EA7u v\u0103n b\u1EA3n; n\u00EAn d\u00F9ng m\u1EABu c\u1EE7a add-in.")
        SplitTitleBreaks doc, Nothing
    Else
        If mHeaderOnly Then SetFontName header.Range   ' dat phong truoc khi do do dai chu, duong ke
        SplitHeaderBreaks doc, header
        SplitTitleBreaks doc, header
        MoveKinhGuiOutOfHeader doc, header
        FormatHeaderTable doc, header
    End If
    If mHeaderOnly Then
        ProgStep 3
        FormatBody doc, header, Nothing
        If gCheckOnly Then gCheckHeadOnly = True: GoTo Cleanup
        ApplyPendingRules doc
        If Not header Is Nothing Then
            SetFontName header.Range
            If header.Range.Start > 0 Then SetFontName doc.Range(0, header.Range.Start)     ' "PHU LUC 3" dung tren bang tieu de
            If mHeaderEnd > header.Range.End Then SetFontName doc.Range(header.Range.End, mHeaderEnd)
            HandleLongNames doc, header
            ApplyTitleRules doc, header
        End If
        GoTo Cleanup
    End If
    Set sign = FindSignatureTable(doc, header)
    ConvertBodyLists doc
    If sign Is Nothing Then Set sign = BuildSignatureTable(doc, header)
    If sign Is Nothing Then Set sign = BuildTwoSignerTable(doc, header)
    SplitLooseSigners doc, header, sign

    ProgStep 3
    FormatBody doc, header, sign
    If gCheckOnly Then
        ' Chi kiem tra: da biet tung dong la thanh phan gi (CheckNote), cac buoc sap xep con lai khong can
        ProgStep 4
        If Not sign Is Nothing Then FormatSignatureTable doc, sign
        RunChecks doc, header, sign, False, detected
        GoTo Cleanup
    End If
    ApplyPendingRules doc
    ProgStep 4
    CleanCopiedText doc
    ProgStep 5
    If Not sign Is Nothing Then FormatSignatureTable doc, sign
    KeepSignGaps doc, header, sign
    KeepOtherSigns doc
    If Not sign Is Nothing Then BreakBeforeAttachments doc, sign
    If Not header Is Nothing Then HandleLongNames doc, header
    If Not header Is Nothing Then ApplyTitleRules doc, header
    If Pf.FixOrphan Then FixOrphanWords doc
    KeepLineGaps doc
    KeepShapes doc
    ProgStep 6
    AddPageNumbers doc
    ProgStep 7
    RunChecks doc, header, sign, mismatch, detected
    If CountDrawings(doc) < nDraw Then
        AddWarning U("S\u1ED1 \u1EA3nh, h\u00ECnh v\u1EBD, khung ch\u1EEF trong v\u0103n b\u1EA3n \u00EDt h\u01A1n tr\u01B0\u1EDBc khi chu\u1EA9n h\u00F3a (") & nDraw & U(" c\u00F2n ") & CountDrawings(doc) & _
            U("): xem l\u1EA1i c\u00E1c trang c\u00F3 h\u00ECnh; b\u1EA5m Ctrl+Z m\u1ED9t l\u1EA7n \u0111\u1EC3 tr\u1EA3 v\u0103n b\u1EA3n v\u1EC1 nh\u01B0 c\u0169.")
    End If
    ' Soat chinh ta: nut rieng "Soat chinh ta" (modSpell, khung frmChinhTa)

Cleanup:
    On Error Resume Next
    If gCheckOnly Then Exit Function    ' ket qua o modCheck (CheckNote, CheckLine)
    Application.ScreenUpdating = True
    If undoOpen Then Application.UndoRecord.EndCustomRecord
    LastReport = BuildReport(detected, forceBlock)
    NormalizeDocument = LastReport
    Exit Function
Fail:
    If gCheckOnly Then gCheckError = Err.Description & U(" (m\u00E3 ") & Err.Number & ")"
    AddWarning U("C\u00F3 l\u1ED7i khi chu\u1EA9n h\u00F3a: ") & Err.Description & U(" (m\u00E3 ") & Err.Number & ")."
    Resume Cleanup
End Function

' ============================================================ Trang

Private Sub ApplyPageSetup(ByVal doc As Document)
    Dim sec As section, bad As String
    For Each sec In doc.Sections
        ' Section chia cot / thut le qua lon: Word bao "margins ... too large" (5138) -> bo qua section do,
        ' khong de loi lam dung ca buoc chuan hoa.
        On Error Resume Next
        With sec.PageSetup
            If .Orientation = wdOrientLandscape Then
                .PageWidth = MmToPt(297)
                .PageHeight = MmToPt(210)
            Else
                .PageWidth = MmToPt(210)
                .PageHeight = MmToPt(297)
            End If
            .TopMargin = MmToPt(Pf.MarginTopMm)
            .BottomMargin = MmToPt(Pf.MarginBottomMm)
            .LeftMargin = MmToPt(Pf.MarginLeftMm)
            .RightMargin = MmToPt(Pf.MarginRightMm)
        End With
        If Err.Number <> 0 Then
            If Not MarginsSet(sec) Then bad = bad & IIf(Len(bad) > 0, ", ", "") & sec.index
        End If
        Err.Clear
        On Error GoTo 0
    Next sec
    If Len(bad) > 0 Then AddWarning U("Kh\u00F4ng \u0111\u1EB7t \u0111\u01B0\u1EE3c l\u1EC1 cho section ") & bad & _
        U(" (c\u00F3 chia c\u1ED9t ho\u1EB7c th\u1EE5t l\u1EC1 qu\u00E1 l\u1EDBn); ki\u1EC3m tra l\u1EA1i \u1EDF Layout > Margins / Columns.")
    AddFix U("Kh\u1ED5 A4; l\u1EC1 tr\u00EAn ") & Pf.MarginTopMm & U(", d\u01B0\u1EDBi ") & Pf.MarginBottomMm & _
           U(", tr\u00E1i ") & Pf.MarginLeftMm & U(", ph\u1EA3i ") & Pf.MarginRightMm & U(" mm; ph\u00F4ng Times New Roman.")
End Sub

' Co van ban chia cot Word bao loi giua chung nhung cuoi cung van dat duoc le: doc lai roi moi bao.
Private Function MarginsSet(ByVal sec As section) As Boolean
    On Error GoTo done
    With sec.PageSetup
        MarginsSet = Abs(.TopMargin - MmToPt(Pf.MarginTopMm)) < 1 And Abs(.BottomMargin - MmToPt(Pf.MarginBottomMm)) < 1 _
            And Abs(.LeftMargin - MmToPt(Pf.MarginLeftMm)) < 1 And Abs(.RightMargin - MmToPt(Pf.MarginRightMm)) < 1
    End With
done:
End Function

Private Function UsableWidth(ByVal doc As Document) As Single
    With doc.Sections(1).PageSetup
        UsableWidth = .PageWidth - .LeftMargin - .RightMargin
    End With
End Function

' ============================================================ Tim bang

Public Function FindHeaderTable(ByVal doc As Document) As Table
    Dim i As Long, t As Table, s As String
    For i = 1 To doc.Tables.Count
        If i > 2 Then Exit For
        Set t = doc.Tables(i)
        If t.Range.Start > 800 Then Exit For
        s = CleanText(t.Range.text)
        If IsMottoLine(s) Or IsQuocHieu(s) Or HasNumberLine(t) Then
            Set FindHeaderTable = t
            Exit Function
        End If
    Next i
End Function

' ============================================================ Phan dau khong dat trong bang
' Van ban cua don vi khac hay trinh bay phan dau bang Tab, dau cach hoac moi thanh phan mot doan.
' Nhan dien cac dong do roi dung lai bang 2 cot: trai = ten co quan, so ky hieu, trich yeu V/v;
' phai = dANG CONG SAN VIET NAM / Quoc hieu - Tieu ngu, ngay thang. Cac buoc sau (MoveDateUnderMotto,
' MoveDateToNumberRow...) sap xep tiep theo khoi nhu van ban co bang.

Private Function BuildHeaderTable(ByVal doc As Document) As Table
    Dim L As New Collection, r As New Collection, flags As String, endPos As Long, t As Table
    On Error GoTo done
    endPos = CollectLooseHeader(doc, 0, False, L, r, flags)
    If endPos = 0 Then Exit Function
    If InStr(flags, "M") = 0 Or InStr(flags, "A") = 0 Then Exit Function
    If HoldsDrawing(doc.Range(0, endPos)) Then
        AddWarning U("Ph\u1EA7n \u0111\u1EA7u v\u0103n b\u1EA3n g\u00F5 ngo\u00E0i b\u1EA3ng, c\u00F3 \u1EA3nh / khung ch\u1EEF / h\u00ECnh v\u1EBD n\u1EB1m xen gi\u1EEFa: gi\u1EEF nguy\u00EAn, kh\u00F4ng d\u1EF1ng b\u1EA3ng ti\u00EAu \u0111\u1EC1 (\u0111\u1EC3 kh\u00F4ng m\u1EA5t h\u00ECnh).")
        Exit Function
    End If
    doc.Range(0, endPos - 1).text = ""           ' giu lai mot doan trong de dat bang
    With doc.Paragraphs(1).Format
        .Alignment = wdAlignParagraphLeft
        .leftIndent = 0
        .RightIndent = 0
        .FirstLineIndent = 0
        .Borders.Enable = False
    End With
    Set t = doc.Tables.Add(doc.Paragraphs(1).Range, 1, 2)
    AppendToCell t.Cell(1, 1), L
    AppendToCell t.Cell(1, 2), r
    AddFix U("Ph\u1EA7n \u0111\u1EA7u v\u0103n b\u1EA3n kh\u00F4ng \u0111\u1EB7t trong b\u1EA3ng: t\u1EF1 d\u1EF1ng b\u1EA3ng ti\u00EAu \u0111\u1EC1 (t\u00EAn c\u01A1 quan, s\u1ED1 k\u00FD hi\u1EC7u | ti\u00EAu \u0111\u1EC1, ng\u00E0y th\u00E1ng).")
    Set BuildHeaderTable = t
done:
End Function

' Bang tieu de chi co ten co quan | tieu de; so ky hieu, V/v, ngay thang go ngoai bang ngay ben duoi
' -> dua vao hang cuoi cua bang.
Private Sub AbsorbLooseAfterHeader(ByVal doc As Document, ByVal t As Table)
    Dim L As New Collection, r As New Collection, flags As String, endPos As Long, rw As row, nc As Long
    On Error GoTo done
    nc = MaxColumnIndex(t)
    If nc <> 2 And nc <> 3 Then Exit Sub
    Set rw = t.rows(t.rows.Count)
    If rw.Cells.Count <> nc Then Exit Sub
    ' bang 3 cot: chi nhan khi cot giua de trong (cot dem)
    If nc = 3 Then If Len(CleanText(rw.Cells(2).Range.text)) > 0 Then Exit Sub
    endPos = CollectLooseHeader(doc, t.Range.End, True, L, r, flags)
    If endPos = 0 Then endPos = CollectVeLines(doc, t, rw.Cells(1), L)
    If endPos = 0 Or L.Count + r.Count = 0 Then Exit Sub
    If endPos >= doc.Content.End - 1 Then endPos = endPos - 1
    If HoldsDrawing(doc.Range(t.Range.End, endPos)) Then Exit Sub       ' xoa cac dong nay la mat anh, khung chu neo o do
    doc.Range(t.Range.End, endPos).text = ""
    AppendToCell rw.Cells(1), L
    AppendToCell rw.Cells(nc), r
    AddFix U("\u0110\u01B0a s\u1ED1, k\u00FD hi\u1EC7u / tr\u00EDch y\u1EBFu / ng\u00E0y th\u00E1ng g\u00F5 ngo\u00E0i b\u1EA3ng v\u00E0o b\u1EA3ng ti\u00EAu \u0111\u1EC1.")
done:
End Sub

' Cong van: trich yeu "Ve ..." go ngoai bang ngay duoi dong "So", co khi moi dong mot doan, roi toi "Kinh gui".
' Tra ve vi tri cuoi doan trich yeu cuoi cung (0: khong phai truong hop nay).
Private Function CollectVeLines(ByVal doc As Document, ByVal t As Table, ByVal c As Cell, ByVal L As Collection) As Long
    Dim p As Paragraph, s As String, joined As String, n As Long, k As Long, endPos As Long, closed As Boolean
    If Not IsNumberLine(PText(c.Range.Paragraphs(c.Range.Paragraphs.Count))) Then Exit Function
    Set p = doc.Range(t.Range.End, t.Range.End).Paragraphs(1)
    Do While Not p Is Nothing And k < 14
        k = k + 1
        s = PText(p)
        If Len(s) = 0 Then
            If n > 0 Then closed = True
        ElseIf KinhGuiPrefixLength(s) > 0 Then
            If n > 0 Then L.Add joined: CollectVeLines = endPos
            Exit Function
        Else
            If closed Or n >= 6 Or IsAllCaps(s) Then Exit Function
            If p.Range.Information(wdWithInTable) Then Exit Function
            If n = 0 And Not StartsText(s, U("V\u1EC1 ")) Then Exit Function
            joined = Trim$(joined & " " & s)
            If Len(joined) > 300 Or InStr(".:;", Right$(s, 1)) > 0 Then Exit Function
            n = n + 1
            endPos = p.Range.End
        End If
        Set p = p.Next
    Loop
End Function

' Gom cac dong phan dau (ngoai bang) tu vi tri startPos. Tra ve vi tri cuoi doan cuoi cung nhan duoc
' (0: khong nhan doan nao). flags: M = co tieu de/Quoc hieu, A = co ten co quan.
' afterTable = True: chi nhan so ky hieu, V/v, ngay thang (dong ngay duoi bang tieu de).
Private Function CollectLooseHeader(ByVal doc As Document, ByVal startPos As Long, ByVal afterTable As Boolean, _
                                    ByVal L As Collection, ByVal r As Collection, ByRef flags As String) As Long
    Dim p As Paragraph, n As Long, raw As String, ln As Variant, sg As Variant, segs As Collection
    Dim s As String, kind As String, ok As Boolean, isRight As Boolean, rightHint As Boolean
    Dim tL As Collection, tR As Collection, tFlags As String, tSeen As Boolean, tLast As String, tVv As Long
    Dim seenNumber As Boolean, lastKind As String, vvCount As Long, halfW As Single, v As Variant
    Dim blankSeen As Boolean

    halfW = UsableWidth(doc) / 3
    seenNumber = afterTable
    For Each p In doc.Range(startPos, doc.Content.End).Paragraphs
        n = n + 1
        If n > 20 Then Exit For
        If p.Range.Information(wdWithInTable) Then Exit For
        raw = Replace(Replace(Replace(p.Range.text, vbCr, ""), Chr(12), ""), Chr(14), "")
        If Len(CleanText(raw)) = 0 Then
            If CollectLooseHeader > 0 Then blankSeen = True
            GoTo NextP
        End If
        ' doan chi mot ky tu co chu ti hon (VD "/" co 1 giu duong ke duoi Tieu ngu, phan dau chia 2 cot):
        ' bo qua nhu dong trong, gom tiep dong ngay thang phia sau
        If Len(CleanText(raw)) = 1 And CollectLooseHeader > 0 Then
            If p.Range.Font.size > 0 And p.Range.Font.size <= 3 Then GoTo NextP
        End If
        rightHint = (p.Format.Alignment = wdAlignParagraphRight) Or (p.Format.leftIndent + p.Format.FirstLineIndent > halfW)
        Set tL = New Collection: Set tR = New Collection
        tFlags = flags: tSeen = seenNumber: tLast = lastKind: tVv = vvCount
        ok = True
        For Each ln In Split(raw, Chr(11))
            Set segs = LooseSegs(CStr(ln))
            For Each sg In segs
                s = CleanText(CStr(sg(1)))
                isRight = sg(0) Or (rightHint And segs.Count = 1)
                kind = LooseKind(s, isRight, tSeen, tLast)
                If afterTable And (kind = "motto" Or kind = "tieungu" Or kind = "agency") Then kind = ""
                ' Dong in hoa dung rieng sau dong trong, khi da co ten co quan: la ten loai / tieu de khac
                If kind = "agency" And blankSeen And InStr(tFlags, "A") > 0 And segs.Count = 1 Then kind = ""
                If kind = "vvcont" Then
                    tVv = tVv + 1
                    If tVv > 3 Then kind = ""
                End If
                Select Case kind
                    Case "": ok = False: Exit For
                    Case "agency": tL.Add s: tFlags = tFlags & "A"
                    Case "motto": tR.Add s: tFlags = tFlags & "M"
                    Case "tieungu": tR.Add s
                    Case "date": tR.Add Trim$(Replace(CStr(sg(1)), vbTab, " "))
                    Case "number": tL.Add Trim$(Replace(CStr(sg(1)), vbTab, " ")): tSeen = True   ' giu cho trong "So:      /"
                    Case "vv", "vvcont": tL.Add s
                End Select
                If kind <> "sep" Then tLast = kind
            Next sg
            If Not ok Then Exit For
        Next ln
        If Not ok Then Exit For
        For Each v In tL: L.Add v: Next v
        For Each v In tR: r.Add v: Next v
        flags = tFlags: seenNumber = tSeen: lastKind = tLast: vvCount = tVv
        CollectLooseHeader = p.Range.End
NextP:
    Next p
End Function

' Loai cua mot doan chu o phan dau; "" = khong thuoc phan dau (dung gom).
Private Function LooseKind(ByVal s As String, ByVal isRight As Boolean, ByVal seenNumber As Boolean, _
                           ByVal lastKind As String) As String
    If Len(s) = 0 Then LooseKind = "sep": Exit Function
    If KinhGuiPrefixLength(s) > 0 Then Exit Function
    If IsDocMark(s) Then Exit Function                ' "DU THAO", "MAT", "KHAN": het phan dau
    If IsMottoLine(s) Or IsQuocHieu(s) Then LooseKind = "motto": Exit Function
    If IsTieuNgu(s) Then LooseKind = "tieungu": Exit Function
    If IsDateLine(s) Then LooseKind = "date": Exit Function
    If IsSeparatorLine(s) Then LooseKind = "sep": Exit Function
    If IsNumberLine(s) Then LooseKind = "number": Exit Function
    If IsVvLine(s) And Len(s) <= 300 Then LooseKind = "vv": Exit Function
    If isRight Then Exit Function
    If IsKnownTitle(s) Then Exit Function
    If IsAllCaps(s) And Not seenNumber And Len(s) <= 80 Then LooseKind = "agency": Exit Function
    If (lastKind = "vv" Or lastKind = "vvcont") And Not IsAllCaps(s) And Len(s) <= 100 Then LooseKind = "vvcont"
End Function

' Tach mot dong thanh phan trai / phai. Khoang cach la Tab hoac >= 3 dau cach. Chon cho tach sao cho
' phan phai la tieu de, Quoc hieu, Tieu ngu hoac ngay thang; Tab / dau cach dung de chua cho trong
' ("So:   /UBND", "ngay   thang   nam") duoc giu lai thanh khoang trong.
' Moi phan: Array(ben phai?, chu).
Private Function LooseSegs(ByVal raw As String) As Collection
    Dim c As New Collection, parts As New Collection, arr As Variant, i As Long, k As Long, n As Long
    Dim s As String, ch As String, realTab As Boolean, leadW As Long, a As String, b As String

    ' do thut dau dong: dong thut >= 3 Tab (hoac tuong duong dau cach) la thuoc cot phai
    For i = 1 To Len(raw)
        ch = Mid$(raw, i, 1)
        If ch = vbTab Then
            leadW = leadW + 4
        ElseIf ch = " " Or ch = ChrW(160) Then
            leadW = leadW + 1
        Else
            Exit For
        End If
    Next i
    ' Co Tab nam giua hai phan chu (khong tinh Tab dau, cuoi dong)?
    s = Replace(raw, ChrW(160), " ")
    a = Trim$(Replace(s, vbTab, Chr(1)))
    Do While Left$(a, 1) = Chr(1) Or Left$(a, 1) = " "
        a = Mid$(a, 2)
    Loop
    Do While Right$(a, 1) = Chr(1) Or Right$(a, 1) = " "
        a = Left$(a, Len(a) - 1)
    Loop
    realTab = (InStr(a, Chr(1)) > 0)
    Do While InStr(s, "   ") > 0
        s = Replace(s, "   ", vbTab)
    Loop
    arr = Split(s, vbTab)
    For i = LBound(arr) To UBound(arr)
        If Len(Trim$(arr(i))) > 0 Then parts.Add Trim$(arr(i))
    Next i
    n = parts.Count
    If n = 0 Then Set LooseSegs = c: Exit Function

    For k = 1 To n - 1
        a = JoinParts(parts, 1, k)
        b = JoinParts(parts, k + 1, n)
        If Not IsDateLine(CleanText(a)) And IsRightPart(b) Then
            c.Add Array(False, a)
            c.Add Array(True, b)
            Set LooseSegs = c
            Exit Function
        End If
    Next k
    a = JoinParts(parts, 1, n)
    If IsRightPart(a) Or IsDateLine(CleanText(a)) Then
        c.Add Array(True, a)
    ElseIf n >= 2 And realTab Then
        c.Add Array(False, CStr(parts(1)))
        c.Add Array(True, JoinParts(parts, 2, n))
    Else
        c.Add Array(leadW >= 12, a)
    End If
    Set LooseSegs = c
End Function

Private Function IsRightPart(ByVal s As String) As Boolean
    s = CleanText(s)
    IsRightPart = IsMottoLine(s) Or IsQuocHieu(s) Or IsTieuNgu(s) Or (IsDateLine(s) And InStr(s, "/") = 0)
End Function

' Ghep cac phan; sau "So", "So:", "ngay", "thang" giu khoang trong de dien.
Private Function JoinParts(ByVal parts As Collection, ByVal i1 As Long, ByVal i2 As Long) As String
    Dim i As Long, s As String, prev As String
    For i = i1 To i2
        If i > i1 Then
            prev = LCase$(CStr(parts(i - 1)))
            If prev = U("s\u1ED1") Or prev = U("s\u1ED1:") Or Right$(prev, 5) = U(" ng\u00E0y") Or prev = U("ng\u00E0y") Or Right$(prev, 6) = U(" th\u00E1ng") Or prev = U("th\u00E1ng") Then
                s = s & "      "
            Else
                s = s & " "
            End If
        End If
        s = s & parts(i)
    Next i
    JoinParts = s
End Function

Private Sub AppendToCell(ByVal c As Cell, ByVal items As Collection)
    Dim v As Variant, r As Range
    For Each v In items
        Set r = c.Range
        r.MoveEnd wdCharacter, -1
        If Len(CleanText(r.text)) = 0 Then
            r.text = CStr(v)
        Else
            r.InsertAfter vbCr & CStr(v)
        End If
        With c.Range.Paragraphs(c.Range.Paragraphs.Count).Format
            .Borders.Enable = False
            .leftIndent = 0
            .RightIndent = 0
            .FirstLineIndent = 0
        End With
    Next v
End Sub

' Bang co mot dong la so, ky hieu van ban ("So: 12/UBND-VP", "So 25-TTr/dU"). Khong dung "co chu So va
' dau /" vi bang so lieu o dau van ban (cot "So TT", "ngay/thang") bi nhan nham la bang tieu de.
Private Function HasNumberLine(ByVal t As Table) As Boolean
    Dim p As Paragraph, n As Long, ln As Variant
    On Error Resume Next
    For Each p In t.Range.Paragraphs
        n = n + 1
        If n > 20 Then Exit Function
        For Each ln In Split(Replace(p.Range.text, Chr(11), vbCr), vbCr)
            If IsNumberLine(CleanText(CStr(ln))) Then HasNumberLine = True: Exit Function
        Next ln
    Next p
End Function

Public Function FindSignatureTable(ByVal doc As Document, ByVal header As Table) As Table
    Dim i As Long, t As Table, p As Paragraph, checked As Long, mainEnd As Long, hE As Long
    If Not header Is Nothing Then hE = header.Range.End
    mainEnd = MainEndPos(doc, hE)
    For i = doc.Tables.Count To 1 Step -1
        Set t = doc.Tables(i)
        If Not header Is Nothing Then
            If t.Range.Start = header.Range.Start Then Exit Function
        End If
        If t.Range.Start >= mainEnd Then GoTo SkipT      ' bang cua van ban kem theo sau trang ky
        ' Bang chu ky luon nho: bang lich cong tac, bang so lieu (co cot "Chu tri"...) khong phai bang chu ky
        If IsListTable(t) Then GoTo NextT
        If HasText(t.Range.text, U("N\u01A1i nh\u1EADn")) Or HasPresideLine(t) Or IsTwoSignerTable(t) Then
            Set FindSignatureTable = t
            Exit Function
        End If
        If t.Range.Paragraphs.Count <= 40 Then
            For Each p In t.Range.Paragraphs
                If IsAuthorityLine(PText(p)) Then
                    Set FindSignatureTable = t
                    Exit Function
                End If
            Next p
        End If
NextT:
        checked = checked + 1
        If checked >= 3 Then Exit Function
SkipT:
    Next i
End Function

' Cuoi phan van ban chinh: van ban kem theo (phu luc, danh sach, bieu mau...) sau trang ky bat dau o dau
' ngat trang / ngat section dau tien sau dong "Noi nhan". Cac buoc tim va dung chu ky do nguoc tu day
' (khong tu cuoi tep), de khong lac vao phan kem theo. Khong co "Noi nhan" hoac khong co ngat: cuoi tep.
Private Function MainEndPos(ByVal doc As Document, ByVal hE As Long) As Long
    Dim r As Range, anchor As Long, best As Long, n As Long, k As Long, brk As Variant
    MainEndPos = doc.Content.End
    On Error GoTo done
    Set r = doc.Range(hE, doc.Content.End)
    With r.Find
        .ClearFormatting
        .text = U("N\u01A1i nh\u1EADn")
        .MatchCase = False
        .Forward = True
        .Wrap = wdFindStop
    End With
    Do While r.Find.Execute
        n = n + 1
        If n > 50 Then Exit Function
        If IsRecvLabel(PText(r.Paragraphs(1))) Then
            If r.Information(wdWithInTable) Then
                If Not IsListTable(r.Tables(1)) Then anchor = r.Tables(1).Range.End
            Else
                anchor = r.Paragraphs(1).Range.End
            End If
            If anchor > 0 Then Exit Do
        End If
        r.Collapse wdCollapseEnd
    Loop
    If anchor = 0 Then Exit Function
    best = doc.Content.End
    For Each brk In Array("^m", "^b")
        Set r = doc.Range(anchor, doc.Content.End)
        With r.Find
            .ClearFormatting
            .text = CStr(brk)
            .Forward = True
            .Wrap = wdFindStop
            If .Execute Then If r.Start < best Then best = r.Start
        End With
    Next brk
    For k = 2 To doc.Sections.Count
        If doc.Sections(k).Range.Start >= anchor Then
            If doc.Sections(k).Range.Start < best Then best = doc.Sections(k).Range.Start
            Exit For
        End If
    Next k
    MainEndPos = best
done:
End Function

' doan cuoi cung cua phan van ban chinh (xem MainEndPos).
Private Function MainLastPara(ByVal doc As Document, ByVal hE As Long) As Paragraph
    Dim e As Long
    e = MainEndPos(doc, hE)
    If e >= doc.Content.End Then Set MainLastPara = doc.Paragraphs.last: Exit Function
    If e < 1 Then e = 1
    Set MainLastPara = doc.Range(e - 1, e - 1).Paragraphs(1)
End Function

' Bang danh sach, so lieu: khong phai bang chu ky du co chu "Noi nhan", "Chu tri".
Public Function IsListTable(ByVal t As Table) As Boolean
    If MaxColumnIndex(t) > 3 Then IsListTable = True: Exit Function
    If t.rows.Count > 6 Then If Not IsRecvRowTable(t) Then IsListTable = True: Exit Function
    IsListTable = HasNumberCell(t)
End Function

' Bang chu ky moi noi nhan mot hang (van ban do cong cu AI soan, chep tu web): hai cot, toi da 20 hang, o dau tien la "Noi nhan", dong
' chu dau tien o cot ben phai la quyen han, chuc vu in hoa.
Private Function IsRecvRowTable(ByVal t As Table) As Boolean
    Dim r As Long, s As String
    On Error GoTo done
    If t.rows.Count > 20 Or MaxColumnIndex(t) <> 2 Then Exit Function
    If Not IsRecvLabel(CleanText(t.Cell(1, 1).Range.text)) Then Exit Function
    For r = 1 To 3
        s = FirstLine(t.Cell(r, 2).Range)
        If Len(s) > 0 Then IsRecvRowTable = IsAllCaps(s) And IsPositionStart(s): Exit Function
    Next r
done:
End Function

' Bang co o chi ghi so (bang phan phat tai lieu "Noi nhan | So ban", danh sach co cot STT).
Private Function HasNumberCell(ByVal t As Table) As Boolean
    Dim c As Cell, s As String
    On Error GoTo done
    For Each c In t.Range.Cells
        If c.Range.End - c.Range.Start < 9 Then
            s = CleanText(c.Range.text)
            If s Like "*#*" And Not s Like "*[!0-9.,]*" Then HasNumberCell = True: Exit Function
        End If
    Next c
done:
End Function

' Bang 2 cot (toi da 12 hang), moi cot: dong dau in hoa (chuc danh), dong cuoi la ho ten (chu thuong) -> bang hai nguoi ky.
Private Function IsTwoSignerTable(ByVal t As Table) As Boolean
    Dim r As Long, k As Long, s As String, first As String, last As String, p As Paragraph, v As Variant
    On Error GoTo done
    If t.rows.Count > 12 Or t.Columns.Count <> 2 Or t.Range.Cells.Count <> 2 * t.rows.Count Then Exit Function
    For k = 1 To 2
        first = "": last = ""
        For r = 1 To t.rows.Count
            If t.Cell(r, k).Range.Paragraphs.Count > 20 Then Exit Function
            For Each p In t.Cell(r, k).Range.Paragraphs
                For Each v In ParaLines(p)              ' chuc danh, ho ten co khi chung mot doan, ngat bang Shift+Enter
                    s = CStr(v)
                    If Len(s) > 0 Then
                        If Len(first) = 0 Then first = s
                        last = s
                    End If
                Next v
            Next p
        Next r
        If Len(first) = 0 Or Len(first) > 60 Or Len(last) > 40 Then Exit Function
        If Not IsAllCaps(first) Or IsAllCaps(last) Then Exit Function
        If t.rows.Count = 1 Then If Not (IsPersonName(last) Or IsSignNote(last)) Then Exit Function
    Next k
    IsTwoSignerTable = True
done:
End Function

' Dong "CHU TRI" / "CHU TOA" (in hoa, dung rieng) phia tren chu ky bien ban; khong tinh chu "Chu tri" o tieu de cot.
Private Function HasPresideLine(ByVal t As Table) As Boolean
    Dim p As Paragraph, s As String
    On Error Resume Next
    For Each p In t.Range.Paragraphs
        s = PText(p)
        If Len(s) <= 40 And IsAllCaps(s) Then
            If StartsText(s, U("CH\u1EE6 TR\u00CC")) Or StartsText(s, U("CH\u1EE6 T\u1ECCA")) Or StartsText(s, U("CH\u1EE6 TO\u1EA0")) Then
                HasPresideLine = True
                Exit Function
            End If
        End If
    Next p
End Function

' ============================================================ dinh dang chung

Private Sub FmtPara(ByVal p As Paragraph, ByVal size As Single, ByVal isBold As Boolean, _
                    ByVal isItalic As Boolean, ByVal isUnderline As Boolean, ByVal align As Long)
    With p.Range.Font
        .size = size
        .bold = isBold
        .Italic = isItalic
        .Underline = IIf(isUnderline, wdUnderlineSingle, wdUnderlineNone)
    End With
    With p.Format
        .Alignment = align
        .leftIndent = 0
        .RightIndent = 0
        .FirstLineIndent = 0
        .SpaceBefore = 0
        .SpaceAfter = 0
        .LineSpacingRule = wdLineSpaceSingle
    End With
End Sub

' Thut le ghi theo so KY TU (w:leftChars, w:rightChars, w:firstLineChars), gian doan ghi theo so DONG (w:beforeLines, w:afterLines):
' WPS va Word tieng Trung hay ghi nhu vay. Con so do thi Word bo qua so pt, dat LeftIndent = 0 ma chu van lech nhu cu (ban ke khai
' 25/12/2026: "dANG CONG SAN VIET NAM" lui ra ngoai 1 ky tu, o bang thu hep lai la mat chu "d").
Public Function HasUnits(ByVal f As ParagraphFormat) As Boolean
    On Error GoTo Yes
    HasUnits = (f.CharacterUnitLeftIndent <> 0) Or (f.CharacterUnitRightIndent <> 0) Or (f.CharacterUnitFirstLineIndent <> 0) _
        Or (f.LineUnitBefore <> 0) Or (f.LineUnitAfter <> 0)
    Exit Function
Yes:
    HasUnits = True
End Function

' Bo cac so tinh theo ky tu, theo dong; so pt dang hien giu nguyen nen chu khong doi cho (thu 23 kieu ghi, .docx va .doc). dat mot
' lan cho ca vung. So cua DONG dAU phai bo truoc so lui trai: nguoc lai, doan vua lui trai vua treo dong dau bi Word tinh lai (63 pt con 21).
Public Sub DropUnits(ByVal f As ParagraphFormat)
    On Error Resume Next
    If f.CharacterUnitFirstLineIndent <> 0 Then f.CharacterUnitFirstLineIndent = 0
    If f.CharacterUnitLeftIndent <> 0 Then f.CharacterUnitLeftIndent = 0
    If f.CharacterUnitRightIndent <> 0 Then f.CharacterUnitRightIndent = 0
    If f.LineUnitBefore <> 0 Then f.LineUnitBefore = 0
    If f.LineUnitAfter <> 0 Then f.LineUnitAfter = 0
End Sub

Private Sub SetFontName(ByVal r As Range)
    With r.Font
        .name = BODY_FONT
        .NameAscii = BODY_FONT
        .NameOther = BODY_FONT
    End With
End Sub

Private Sub SetLayout(ByVal p As Paragraph, ByVal align As Long, ByVal firstIndent As Single, _
                      ByVal leftIndent As Single, ByVal SpaceBefore As Single)
    With p.Format
        .Alignment = align
        .leftIndent = leftIndent
        .RightIndent = 0
        .FirstLineIndent = firstIndent
        .SpaceBefore = SpaceBefore
        .SpaceAfter = 0
        .LineSpacingRule = wdLineSpaceSingle
    End With
End Sub

Private Function LeadOffset(ByVal raw As String) As Long
    Dim i As Long, ch As String
    i = 1
    Do While i <= Len(raw)
        ch = Mid$(raw, i, 1)
        If ch <> " " And ch <> vbTab And ch <> ChrW(160) And ch <> Chr(12) Then Exit Do
        i = i + 1
    Loop
    LeadOffset = i
End Function

' So vi tri an o dau doan: moi hinh ve neo vao doan chiem mot vi tri ma p.Range.Text khong co, nen ky tu thu k trong
' chuoi nam o p.Range.Start + HiddenLead(p) + k - 1. Hinh neo giua doan, co ma truong: tra 0 (khong doan).
Public Function HiddenLead(ByVal p As Paragraph) As Long
    Dim raw As String, t As String, st As Long, en As Long, n As Long
    On Error Resume Next
    raw = p.Range.text
    st = p.Range.Start
    en = p.Range.End
    n = en - st - Len(raw)
    If Right$(raw, 2) = vbCr & Chr(7) Then n = n + 1        ' dau cuoi o: 2 ky tu trong chuoi, 1 vi tri trong van ban
    If n <= 0 Or n > 50 Then Exit Function
    t = p.Range.Document.Range(st + n, en).text
    If t = raw Then HiddenLead = n
End Function

Private Sub MakeUpper(ByVal p As Paragraph)
    Dim r As Range, s As String
    s = PText(p)
    If s = UCase$(s) Then Exit Sub
    Set r = p.Range
    r.MoveEnd wdCharacter, -1
    r.Case = wdUpperCase
End Sub

' Tieu ngu go thieu dau cach, sai chu hoa ("doc lap-Tu do-Hanh Phuc"): go lai cho dung. Chi khi ca dong la Tieu ngu.
Private Sub FixSubMotto(ByVal doc As Document, ByVal p As Paragraph)
    Dim want As String, t As String, a As Long, b As Long, r As Range, h As Long
    want = U("\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc")
    t = PText(p)
    If Replace(Replace(t, ChrW(8211), "-"), ChrW(8212), "-") = want Or KeyOf(t) <> KeyOf(want) Then Exit Sub
    t = p.Range.text
    a = 1
    Do While a < Len(t) And Len(KeyOf(Mid$(t, a, 1))) = 0
        a = a + 1
    Loop
    b = Len(t)
    Do While b > a And Len(KeyOf(Mid$(t, b, 1))) = 0
        b = b - 1
    Loop
    h = p.Range.Start + HiddenLead(p)
    Set r = doc.Range(h + a - 1, h + b)
    If KeyOf(r.text) <> KeyOf(want) Then Exit Sub           ' co hinh neo, ma truong chen giua: de nguyen
    r.text = want
    AddFix U("G\u00F5 l\u1EA1i Ti\u00EAu ng\u1EEF cho \u0111\u00FAng: ""\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc"".")
End Sub

Private Function IsRuleParagraph(ByVal p As Paragraph) As Boolean
    If Len(PText(p)) > 0 Then Exit Function
    On Error Resume Next
    IsRuleParagraph = (p.Range.Document.Range(p.Range.Start, p.Range.Start).ParagraphFormat.Borders(wdBorderBottom).LineStyle <> wdLineStyleNone)
End Function

' Chen mot doan moi ngay sau doan p (trong cung o bang neu co), tra ve doan moi.
Private Function InsertParagraphAfter(ByVal doc As Document, ByVal p As Paragraph, ByVal text As String) As Paragraph
    Dim pos As Long
    pos = p.Range.End - 1
    doc.Range(pos, pos).InsertAfter vbCr & text
    Set InsertParagraphAfter = doc.Range(pos + 1, pos + 1).Paragraphs(1)
End Function

Private Sub FormatRule(ByVal p As Paragraph, ByVal containerWidth As Single, ByVal fraction As Single)
    Dim side As Single
    side = containerWidth * (1 - fraction) / 2
    With p.Range.Font
        .size = 4
        .bold = False
        .Italic = False
        .Underline = wdUnderlineNone
    End With
    SetLayout p, wdAlignParagraphCenter, 0, side, 0
    p.Format.RightIndent = side
    p.Format.SpaceAfter = 3
    SetParaBottomBorder p, True
End Sub

Private Function HasLineShapes(ByVal doc As Document, ByVal fromPos As Long, ByVal toPos As Long) As Boolean
    Dim shp As Shape, isLine As Boolean, a As Long
    On Error Resume Next
    For Each shp In doc.Shapes
        isLine = False
        isLine = (shp.Type = 9)
        If Not isLine Then isLine = shp.Connector
        If isLine Then
            a = -1
            a = shp.anchor.Start
            If a >= fromPos And a <= toPos Then
                HasLineShapes = True
                Exit Function
            End If
        End If
    Next shp
End Function

' ============================================================ duong ke ve tay (Insert > Shapes > Line)
' duong ve nam roi voi chu: Word chi nho no cach mep tren cua doan neo bao nhieu (ke ca phan gian doan tren), nen he
' doi gian doan, co chu, so dong la no lech cho, co khi de ngang chu. Vi vay xem no dang nam duoi dong nao TRUOC khi
' doi dinh dang (NoteDrawnLines, goi ngay dau lan chuan hoa):
'   - duoi chu "Noi nhan": bo (khoi dang: da co gach chan that; khoi Nha nuoc: khong gach chan);
'   - duoi ten loai, trich yeu: thay bang dau ngan cach cua khoi (ReplaceTitleLines);
'   - cho khac (duong ke het van ban...): giu, lam xong dua ve dung khoang cach cu voi dong chu (KeepLineGaps).
' duong ke trong bang tieu de: RemoveHeaderLineShapes. Hinh khac (o vuong danh dau, khung trang, anh, con dau): modShapes.

' above la dong cuoi cua cum ten loai + trich yeu: nguoc len toi da 7 dong, dong nao cung can giua, thi gap ten loai in hoa.
' hE: cho het bang tieu de (-1: khong co bang tieu de).
Private Function EndsTitleBlock(ByVal above As Paragraph, ByVal hE As Long) As Boolean
    Dim q As Paragraph, n As Long, k As Long, raw As String, s As String
    On Error GoTo done
    Set q = above
    Do While Not q Is Nothing
        k = k + 1
        If k > 15 Or q.Range.Start < hE Then Exit Function
        If q.Range.Information(wdWithInTable) Then Exit Function
        s = PText(q)
        If Len(s) = 0 Then
            If IsRuleParagraph(q) Or q.Range.ShapeRange.Count > 0 Then Exit Function     ' phia tren da co duong ke khac
        Else
            n = n + 1
            If n > 7 Then Exit Function
            If q.Format.Alignment <> wdAlignParagraphCenter Then Exit Function
            If IsSeparatorLine(s) Or KinhGuiPrefixLength(s) > 0 Then Exit Function
            raw = q.Range.text                                      ' ten loai va trich yeu chung mot doan (Shift+Enter)
            If InStr(raw, Chr(11)) > 0 Then s = CleanText(Left$(raw, InStr(raw, Chr(11)) - 1))
            If IsAllCaps(s) And Len(s) <= 120 And Not IsRomanHeading(s) Then
                If IsMottoLine(s) Or IsQuocHieu(s) Or IsDocMark(s) Or AuthorityPrefixLength(s) > 0 Then Exit Function
                If IsKnownTitle(s) Or StartsText(s, U("PH\u1EE4 L\u1EE4C")) Or IsFirstAfterHeader(q, hE) Then EndsTitleBlock = True: Exit Function
            End If
        End If
        Set q = q.Previous
    Loop
done:
End Function

' Dong chu dau tien duoi bang tieu de (bo qua dong trong, dau DU THAO, MAT...).
Private Function IsFirstAfterHeader(ByVal p As Paragraph, ByVal hE As Long) As Boolean
    Dim q As Paragraph, n As Long
    If hE < 0 Then Exit Function
    Set q = p.Previous
    Do While Not q Is Nothing
        n = n + 1
        If n > 8 Then Exit Function
        If q.Range.Start < hE Then IsFirstAfterHeader = True: Exit Function
        If Len(PText(q)) > 0 Then If Not IsDocMark(PText(q)) Then Exit Function
        Set q = q.Previous
    Loop
End Function

Private Sub NoteDrawnLines(ByVal doc As Document)
    Dim i As Long, cnt As Long, n As Long, nDel As Long, shp As Shape, t As Table, hE As Long
    Set mTitleLines = New Collection
    Set mKeepLines = New Collection
    mLineOwn = False
    On Error GoTo done
    cnt = doc.Shapes.Count
    If cnt = 0 Then Exit Sub
    hE = -1
    Set t = FindHeaderTable(doc)
    If Not t Is Nothing Then hE = t.Range.End
    For i = cnt To 1 Step -1
        Set shp = doc.Shapes(i)
        If IsFlatLine(shp) Then
            n = n + 1
            If n > 100 Then Exit For                    ' so do ve bang rat nhieu duong: khong xet het
            If NoteOneLine(doc, shp, hE) Then nDel = nDel + 1
        End If
    Next i
done:
    If nDel > 0 Then
        If Pf.RecvLabelUnderline Then
            AddFix U("N\u01A1i nh\u1EADn: b\u1ECF \u0111\u01B0\u1EDDng g\u1EA1ch ch\u00E2n v\u1EBD tay (Shapes), thay b\u1EB1ng g\u1EA1ch ch\u00E2n th\u1EADt, kh\u00F4ng c\u00F2n b\u1ECB l\u1EC7ch l\u00EAn ch\u1EEF.")
        Else
            AddFix U("N\u01A1i nh\u1EADn: b\u1ECF \u0111\u01B0\u1EDDng k\u1EBB v\u1EBD tay (Shapes) d\u01B0\u1EDBi ch\u1EEF; kh\u1ED1i ") & BlockName(mBlock) & U(" kh\u00F4ng g\u1EA1ch ch\u00E2n ""N\u01A1i nh\u1EADn"".")
        End If
    End If
End Sub

' Xet mot duong ke ve tay; True neu da xoa (duong gach chan chu "Noi nhan").
Private Function NoteOneLine(ByVal doc As Document, ByVal shp As Shape, ByVal hE As Long) As Boolean
    Dim p As Paragraph, above As Paragraph, own As Paragraph, gap As Single
    On Error GoTo done
    Set p = shp.anchor.Paragraphs(1)
    If p.Range.Start < hE Then Exit Function
    Set above = TextAboveLine(doc, shp, p, gap)
    ' 1. gach chan chu "Noi nhan" (chi kiem tra: khong xoa hinh o ban sao an, xem RemoveHeaderLineShapes)
    If Not gCheckOnly And Not mHeaderOnly Then
        If IsRecvUnderline(doc, shp, p, above, gap) Then
            shp.Delete
            NoteOneLine = True
            Exit Function
        End If
    End If
    If above Is Nothing Then Exit Function
    ' 2. duoi ten loai, trich yeu
    If EndsTitleBlock(above, hE) Then
        If Len(PText(p)) = 0 And above.Range.Start < p.Range.Start Then
            ' o doan trong rieng ngay duoi trich yeu: dung kieu khoi Nha nuoc, khong bi lech -> de nguyen
            If Not UseDashes() Then mLineOwn = True: Exit Function
            Set own = p
        End If
        Dim v As Variant, dup As Boolean
        For Each v In mTitleLines                       ' ve hai duong cung mot cho: duong thu hai chi viec bo
            If v(1).Range.Start = above.Range.Start Then dup = True
        Next v
        mTitleLines.Add Array(shp, above, own, dup)
        Exit Function
    End If
    If Len(PText(p)) = 0 Then mLineOwn = True: Exit Function
    ' 3. cho khac, neo vao doan co chu. doan neo nhieu hinh (so do) thi de nguyen ca cum.
    If gCheckOnly Or mHeaderOnly Then Exit Function
    If p.Range.ShapeRange.Count = 1 And gap > -20 And gap < 80 Then mKeepLines.Add Array(shp, p, above, gap)
done:
End Function

' Duoi trich yeu dung 5 gach noi: khoi dang, va chi khi khoi nhan ra tu chinh van ban (khong ro khoi thi giu kieu duong ke).
Private Function UseDashes() As Boolean
    UseDashes = Pf.isParty And mDetected > 0
End Function

' duong ve dung de gach chan chu "Noi nhan": neo vao chinh doan do (ke ca khi dang de ngang chu vi da bi lech), hoac
' neo vao dong ke ben nhung nam ngay duoi chu.
Private Function IsRecvUnderline(ByVal doc As Document, ByVal shp As Shape, ByVal p As Paragraph, ByVal above As Paragraph, ByVal gap As Single) As Boolean
    Dim y As Single, y1 As Single
    If shp.width > 160 Then Exit Function
    If IsRecvLabel(PText(p)) Then
        y = LineTop(doc, shp, p)
        y1 = TopAt(doc, p.Range.Start)
        IsRecvUnderline = (y < 0 Or y1 < 0 Or (y > y1 - 8 And y < y1 + 45))
    ElseIf Not above Is Nothing Then
        If IsRecvLabel(PText(above)) Then IsRecvUnderline = (gap < 25)
    End If
End Function

' Chu "Noi nhan" (doan p) dang gach chan bang duong ve tay, neo o chinh doan do hoac o dong ke ben. Chi doc, khong sua
' (nut Chi kiem tra goi tren van ban dang mo).
Public Function HasRecvUnderline(ByVal doc As Document, ByVal p As Paragraph) As Boolean
    Dim q As Paragraph, above As Paragraph, k As Long, i As Long, sr As ShapeRange, gap As Single, flat As Boolean
    On Error GoTo done
    Set q = p.Previous
    If q Is Nothing Then Set q = p
    For k = 1 To 5
        If q Is Nothing Then Exit Function
        If SameBox(p, q) Then
            Set sr = q.Range.ShapeRange
            For i = 1 To sr.Count
                flat = IsFlatLine(sr(i))
                If flat Then
                    Set above = TextAboveLine(doc, sr(i), q, gap)
                    If IsRecvUnderline(doc, sr(i), q, above, gap) Then HasRecvUnderline = True: Exit Function
                End If
            Next i
        End If
        Set q = q.Next
    Next k
done:
End Function

' Anh, khung chu, o vuong danh dau, khung trang: ghi cho dang nam so voi chu (modShapes). Kho ngang khong dung toi noi dung.
Private Sub NoteOtherShapes(ByVal doc As Document)
    Dim t As Table, hE As Long
    If mHeaderOnly Then Exit Sub
    hE = -1
    Set t = FindHeaderTable(doc)
    If Not t Is Nothing Then hE = t.Range.End
    NoteShapes doc, hE
End Sub

' Thay duong ke ve tay duoi trich yeu bang dau ngan cach gan lien dong chu: "-----" (khoi dang) hoac duong ke la vien doan.
Private Sub ReplaceTitleLines(ByVal doc As Document)
    Dim v As Variant, n As Long
    For Each v In mTitleLines
        If ReplaceTitleLine(doc, v(0), v(1), v(2), v(3)) Then n = n + 1
    Next v
    If n = 0 Then Exit Sub
    If UseDashes() Then
        AddFix U("Thay \u0111\u01B0\u1EDDng k\u1EBB v\u1EBD tay (Shapes) d\u01B0\u1EDBi tr\u00EDch y\u1EBFu b\u1EB1ng 5 g\u1EA1ch n\u1ED1i (-----).")
    Else
        AddFix U("Thay \u0111\u01B0\u1EDDng k\u1EBB v\u1EBD tay (Shapes) d\u01B0\u1EDBi tr\u00EDch y\u1EBFu b\u1EB1ng \u0111\u01B0\u1EDDng k\u1EBB g\u1EAFn li\u1EC1n d\u00F2ng ch\u1EEF, kh\u00F4ng c\u00F2n b\u1ECB l\u1EC7ch.")
    End If
End Sub

Private Function ReplaceTitleLine(ByVal doc As Document, ByVal shp As Shape, ByVal above As Paragraph, ByVal own As Paragraph, ByVal dup As Boolean) As Boolean
    Dim np As Paragraph, nx As Paragraph
    On Error GoTo done
    If Not gCheckOnly Then shp.Delete
    If dup Then Exit Function
    Set np = own
    If np Is Nothing Then
        Set nx = above.Next
        If Not nx Is Nothing Then
            If IsSeparatorLine(PText(nx)) Or IsRuleParagraph(nx) Then ReplaceTitleLine = True: Exit Function   ' da co
            If Len(PText(nx)) = 0 Then If IsPlainEmpty(nx) Then Set np = nx    ' dong trong san co: dung luon, khong them dong
        End If
        If np Is Nothing Then Set np = InsertParagraphAfter(doc, above, "")
    End If
    If UseDashes() Then
        np.Range.InsertBefore "-----"
        FmtPara np, Pf.BodySize, False, False, False, wdAlignParagraphCenter
    Else
        FormatRule np, UsableWidth(doc), 0.25
    End If
    ReplaceTitleLine = True
done:
End Function

' Cac duong ve tay giu lai: dinh dang xong thi dua ve dung khoang cach cu voi dong chu ngay tren.
Private Sub KeepLineGaps(ByVal doc As Document)
    Dim v As Variant
    If mKeepLines.Count > 0 Then SettleLayout doc
    For Each v In mKeepLines
        KeepLineGap doc, v(0), v(1), v(2), v(3)
    Next v
End Sub

Private Sub KeepLineGap(ByVal doc As Document, ByVal shp As Shape, ByVal p As Paragraph, ByVal above As Paragraph, ByVal gap As Single)
    Dim y As Single, y1 As Single, d As Single
    On Error GoTo done
    If PageAt(doc, p.Range.Start) <> PageAt(doc, above.Range.End - 1) Then Exit Sub
    y = LineTop(doc, shp, p)
    y1 = TopAt(doc, above.Range.End - 1)
    If y < 0 Or y1 < 0 Then Exit Sub
    d = gap - (y - y1 - 1.15 * TextSize(above))
    If Abs(d) > 1 And Abs(d) < 300 Then shp.Top = shp.Top + d
done:
End Sub

' duong ke ve tay duoc giu lai nam ngay duoi doan p.
Private Function HasKeptLine(ByVal p As Paragraph) As Boolean
    Dim v As Variant
    On Error GoTo done
    For Each v In mKeepLines
        If v(2).Range.Start = p.Range.Start Then HasKeptLine = True: Exit Function
    Next v
done:
End Function

' doan trong mang duong ke ve tay de ngan cach trich yeu voi noi dung (chi xet khi NoteDrawnLines da thay).
Private Function HasDrawnLine(ByVal p As Paragraph) As Boolean
    Dim i As Long, sr As ShapeRange
    If Not mLineOwn Then Exit Function
    On Error GoTo done
    If Len(PText(p)) > 0 Then Exit Function
    Set sr = p.Range.ShapeRange
    For i = 1 To sr.Count
        If IsFlatLine(sr(i)) Then HasDrawnLine = True: Exit Function
    Next i
done:
End Function

' Kiem thu: cac duong ke ve tay con lai, moi dong "cach chan chu bao nhieu pt | dong chu ngay tren".
Public Function DrawnLinesText(ByVal doc As Document) As String
    Dim shp As Shape, above As Paragraph, gap As Single, s As String
    For Each shp In doc.Shapes
        If IsFlatLine(shp) Then
            Set above = TextAboveLine(doc, shp, shp.anchor.Paragraphs(1), gap)
            s = "?"
            If Not above Is Nothing Then s = Format$(gap, "0") & " | " & Left$(PText(above), 60)
            DrawnLinesText = DrawnLinesText & s & vbCrLf
        End If
    Next shp
End Function

' ============================================================ Bang tieu de

' Xoa cac duong ke ngang ve tay (shape) o phan dau van ban: chung thuong lech vi tri, dai ngan
' tuy y. Thay bang gach chan chu (tieu de / tieu ngu) va duong ke duoi ten co quan do add-in tao,
' luon nam sat chan chu va dai dung nhu quy dinh.
Private Function RemoveHeaderLineShapes(ByVal doc As Document, ByVal t As Table) As Long
    Dim i As Long, shp As Shape, a As Long, isLine As Boolean
    ' Chi kiem tra: khong xoa. Xoa hinh o ban sao an thi Word ghi buoc hoan tac vao van ban dANG MO cua nguoi dung.
    If gCheckOnly Then Exit Function
    On Error Resume Next
    For i = doc.Shapes.Count To 1 Step -1
        Set shp = doc.Shapes(i)
        isLine = False
        isLine = (shp.Type = 9)
        If Not isLine Then isLine = shp.Connector
        If isLine Then
            a = -1
            a = shp.anchor.Start
            If a >= 0 And a <= t.Range.End And shp.Height <= 3 Then
                shp.Delete
                RemoveHeaderLineShapes = RemoveHeaderLineShapes + 1
            End If
        End If
    Next i
End Function

' ============================================================ duong ke duoi tieu de

' duong ke manh ngay duoi "dANG CONG SAN VIET NAM" (va Tieu ngu khoi Nha nuoc), dai dung bang
' dong chu: dung vien duoi cua doan, thu le trai/phai de vien chi dai bang chu.
Private Sub ApplyTitleRules(ByVal doc As Document, ByVal t As Table)
    Dim c As Cell, p As Paragraph, s As String
    For Each c In t.Range.Cells
        If Not IsSpanCell(c) Then
            For Each p In c.Range.Paragraphs
                s = PText(p)
                If IsMottoLine(s) Or IsTieuNgu(s) Then DrawRuleUnder p, c
            Next p
        End If
    Next c
End Sub

Private Function TextWidthOf(ByVal p As Paragraph) As Single
    Dim r As Range, e As Range, x1 As Single, x2 As Single
    On Error Resume Next
    Set r = p.Range.Duplicate
    r.MoveEnd wdCharacter, -1
    Do While r.End > r.Start And Right$(r.text, 1) = " "
        r.MoveEnd wdCharacter, -1
    Loop
    x1 = -1: x2 = -1
    x1 = r.Characters(1).Information(wdHorizontalPositionRelativeToPage)
    Set e = r.Duplicate
    e.Collapse wdCollapseEnd
    x2 = e.Information(wdHorizontalPositionRelativeToPage)
    If x1 >= 0 And x2 > x1 Then
        TextWidthOf = x2 - x1
    Else
        ' uoc luong khi Word khong tra duoc vi tri
        TextWidthOf = Len(r.text) * p.Range.Font.size * 0.68
    End If
End Function

' dat / bo vien duoi cho rieng doan van. Dung vung rong o dau doan: neu dung p.Borders voi doan
' cuoi cung trong o bang, Word se ke vien cho ca o.
Private Sub SetParaBottomBorder(ByVal p As Paragraph, ByVal turnOn As Boolean)
    Dim r As Range
    On Error Resume Next
    Set r = p.Range.Document.Range(p.Range.Start, p.Range.Start)
    With r.ParagraphFormat.Borders
        .item(wdBorderTop).LineStyle = wdLineStyleNone
        .item(wdBorderLeft).LineStyle = wdLineStyleNone
        .item(wdBorderRight).LineStyle = wdLineStyleNone
        If turnOn Then
            .item(wdBorderBottom).LineStyle = wdLineStyleSingle
            .item(wdBorderBottom).LineWidth = wdLineWidth050pt
            .item(wdBorderBottom).color = wdColorAutomatic
            .DistanceFromBottom = 1
        Else
            .item(wdBorderBottom).LineStyle = wdLineStyleNone
        End If
    End With
End Sub

Private Sub DrawRuleUnder(ByVal p As Paragraph, ByVal c As Cell)
    Dim inner As Single, textW As Single, side As Single, pad As Single, k As Long
    On Error Resume Next
    p.Format.leftIndent = 0
    p.Format.RightIndent = 0
    p.Range.Font.Underline = wdUnderlineNone
    p.Format.Alignment = wdAlignParagraphCenter
    pad = c.LeftPadding + c.RightPadding
    If pad <= 0 Then pad = 10.8
    inner = c.width - pad
    textW = TextWidthOf(p)
    side = 0
    If textW > 0 And textW < inner Then side = (inner - textW) / 2 - 2
    If side < 0 Then side = 0
    p.Format.leftIndent = side
    p.Format.RightIndent = side
    ' do hut lam chu rot dong thi noi ra
    k = 0
    Do While LinesOf(p) > 1 And side > 0 And k < 30
        side = side - 1
        If side < 0 Then side = 0
        p.Format.leftIndent = side
        p.Format.RightIndent = side
        k = k + 1
    Loop
    ' thu toi khi vua khit chu: do nhi phan giua "side" (chu con 1 dong) va nua o (chac chan rot dong),
    ' dung ca khi uoc luong ban dau lech nhieu (cot rong o van ban kho ngang)
    Dim lo As Single, hi As Single, md As Single
    lo = side
    hi = inner / 2
    k = 0
    Do While hi - lo > 0.5 And k < 20
        md = (lo + hi) / 2
        p.Format.leftIndent = md
        p.Format.RightIndent = md
        If LinesOf(p) > 1 Then hi = md Else lo = md
        k = k + 1
    Loop
    p.Format.leftIndent = lo
    p.Format.RightIndent = lo
    ' chot an toan: van rot dong thi noi ra
    k = 0
    Do While LinesOf(p) > 1 And lo > 0 And k < 60
        lo = lo - 2
        If lo < 0 Then lo = 0
        p.Format.leftIndent = lo
        p.Format.RightIndent = lo
        k = k + 1
    Loop
    SetParaBottomBorder p, True
End Sub
Private Function IsSpanCell(ByVal c As Cell) As Boolean
    On Error Resume Next
    IsSpanCell = (c.row.Cells.Count = 1)
End Function

Private Sub FormatHeaderTable(ByVal doc As Document, ByVal t As Table)
    Dim c As Cell, hasLines As Boolean
    CleanHeaderSpaces doc, t
    MergeSplitAgency doc, t
    MoveDocMarkIntoHeader doc, t
    RemoveHeaderBlankLines doc, t       ' truoc khi doi ngay thang: cac buoc sau xet dung cau truc o
    If Pf.isParty Then
        MoveDateUnderMotto t
    Else
        MoveDateToNumberRow doc, t
    End If
    If RemoveHeaderLineShapes(doc, t) > 0 Then
        AddFix U("Thay \u0111\u01B0\u1EDDng k\u1EBB v\u1EBD tay \u1EDF ph\u1EA7n \u0111\u1EA7u b\u1EB1ng \u0111\u01B0\u1EDDng k\u1EBB m\u1EA3nh s\u00E1t ch\u00E2n ch\u1EEF, d\u00E0i \u0111\u00FAng b\u1EB1ng d\u00F2ng ch\u1EEF.")
    End If
    RemoveTypedRules doc, t
    RemoveHeaderBlankLines doc, t       ' lan 2: dong trong con lai sau khi bo duong ke
    hasLines = HasLineShapes(doc, 0, t.Range.End)
    On Error Resume Next
    t.Borders.Enable = False
    On Error GoTo 0
    Set mJoinedPar = Nothing: Set mJoinedAg = Nothing
    SplitJoinedAgency doc, t
    For Each c In t.Range.Cells
        SetAgencyNeighbors t, c
        FormatHeaderCell doc, c, hasLines
    Next c
    mAgencyBelow = False: mAgencyAbove = False: mBelowCont = False
    If Not Pf.isParty Then SpaceNumberRow t
End Sub

' Ten co quan chia ra 2 hang o cot trai (hang 1: "dANG BO TINH...", hang 2: "dANG UY XA...", "*", "So"):
' chuyen cac dong ten co quan (va "*", "-----") cua o duoi len cuoi o tren, bo "*" thua giua hai phan ten,
' de ten co quan lien mot khoi, khong bi hang ben phai day cach ra.
Private Sub MergeSplitAgency(ByVal doc As Document, ByVal t As Table)
    Dim r As Long, c As Cell, cb As Cell, p As Paragraph, s As String, lines As String, guard As Long
    Dim moved As Boolean, i As Long, tgt As Range
    On Error GoTo done
    For r = 1 To t.rows.Count - 1
        Set c = Nothing: Set cb = Nothing
        On Error Resume Next
        Set c = t.Cell(r, 1)
        Set cb = t.Cell(r + 1, 1)
        On Error GoTo done
        If Not c Is Nothing And Not cb Is Nothing Then
            If Not IsSpanCell(c) And Not IsSpanCell(cb) And CellOnlyAgency(c) And Len(FirstAgencyLine(cb)) > 0 Then
                ' bo "*" thua o o tren (nam duoi ten cap tren)
                For i = c.Range.Paragraphs.Count To 1 Step -1
                    If Trim$(PText(c.Range.Paragraphs(i))) = "*" Then DeleteCellParagraph doc, c, c.Range.Paragraphs(i)
                Next i
                ' lay dan cac dong dau o duoi: dong trong, ten co quan, "*", "-----"
                lines = "": guard = 0
                Do
                    guard = guard + 1
                    If guard > 10 Then Exit Do
                    Set p = t.Cell(r + 1, 1).Range.Paragraphs(1)
                    s = PText(p)
                    If Len(s) > 0 And Not (IsAgencyLike(s) Or Trim$(s) = "*" Or IsSeparatorLine(s)) Then Exit Do
                    If Len(s) > 0 Then lines = lines & vbCr & s
                    If t.Cell(r + 1, 1).Range.Paragraphs.Count = 1 Then
                        p.Range.text = ""                       ' o duoi het chu
                        Exit Do
                    End If
                    p.Range.Delete
                Loop
                If Len(lines) > 0 Then
                    Set tgt = t.Cell(r, 1).Range
                    tgt.MoveEnd wdCharacter, -1                  ' truoc dau ket thuc o
                    tgt.Collapse wdCollapseEnd
                    tgt.InsertAfter lines
                    moved = True
                End If
                ' o duoi da het chu ma hang ke tiep con "*", "So..." o cot trai (bang 3 hang: cap tren | co quan |
                ' * + so): keo phan do len o trong, "*" gop vao o ten co quan, bo hang thua
                If Len(lines) > 0 Then
                    ' khoi Nha nuoc: Quoc hieu o hang tren, Tieu ngu o hang duoi -> keo Tieu ngu len theo,
                    ' neu khong hang tren cao 2 dong (ten co quan) day Tieu ngu cach xa Quoc hieu
                    PullMottoUp doc, t, r
                    PullNumberRowUp doc, t, r
                    If t.rows.Count > r Then
                        If Len(CleanText(t.rows(r + 1).Range.text)) = 0 And OnlyLineShapes(t.rows(r + 1).Range) Then t.rows(r + 1).Delete
                    End If
                End If
            End If
        End If
    Next r
    If moved Then AddFix U("Gom t\u00EAn c\u01A1 quan \u0111ang chia 2 h\u00E0ng \u1EDF c\u1ED9t tr\u00E1i v\u1EC1 c\u00F9ng m\u1ED9t \u00F4.")
done:
End Sub

' Vung khong co hinh nao khac ngoai duong ke (duong ke o phan dau se duoc thay bang duong ke chuan).
Private Function OnlyLineShapes(ByVal r As Range) As Boolean
    Dim i As Long, sr As Object
    On Error GoTo done
    Set sr = r.ShapeRange
    For i = 1 To sr.Count
        If sr(i).Type <> msoLine Then
            If sr(i).Type <> msoAutoShape Then Exit Function
            If sr(i).Height > 3 And sr(i).width > 3 Then Exit Function
        End If
    Next i
    OnlyLineShapes = True
done:
End Function

' O phai hang r chi co Quoc hieu, o phai hang r+1 mo dau bang Tieu ngu: chuyen Tieu ngu (va dong ke "-----")
' len cuoi o hang r.
Private Sub PullMottoUp(ByVal doc As Document, ByVal t As Table, ByVal r As Long)
    Dim cq As Cell, cm As Cell, p As Paragraph, s As String, lines As String, guard As Long, n As Long, tgt As Range
    On Error GoTo done
    If t.rows(r).Cells.Count <> 2 Or t.rows(r + 1).Cells.Count <> 2 Then Exit Sub
    Set cq = t.Cell(r, 2)
    Set cm = t.Cell(r + 1, 2)
    For Each p In cq.Range.Paragraphs
        s = PText(p)
        If Len(s) > 0 Then
            If Not IsQuocHieu(s) Then Exit Sub
            n = n + 1
        End If
    Next p
    If n <> 1 Then Exit Sub
    s = ""
    For Each p In cm.Range.Paragraphs
        s = PText(p)
        If Len(s) > 0 Then Exit For
    Next p
    If Not IsTieuNgu(s) Then Exit Sub
    Do
        guard = guard + 1
        If guard > 6 Then Exit Do
        Set p = t.Cell(r + 1, 2).Range.Paragraphs(1)
        s = PText(p)
        If Len(s) > 0 And Not (IsTieuNgu(s) Or IsSeparatorLine(s)) Then Exit Do
        If Len(s) > 0 Then lines = lines & vbCr & s
        If t.Cell(r + 1, 2).Range.Paragraphs.Count = 1 Then
            p.Range.text = ""
            Exit Do
        End If
        p.Range.Delete
    Loop
    If Len(lines) = 0 Then Exit Sub
    ' bo dong trong cuoi o Quoc hieu roi noi Tieu ngu vao
    Do While cq.Range.Paragraphs.Count > 1
        If Len(PText(cq.Range.Paragraphs(cq.Range.Paragraphs.Count))) > 0 Then Exit Do
        If HoldsDrawing(cq.Range.Paragraphs(cq.Range.Paragraphs.Count).Range) Then Exit Do
        DeleteCellParagraph doc, cq, cq.Range.Paragraphs(cq.Range.Paragraphs.Count)
    Loop
    Set tgt = t.Cell(r, 2).Range
    tgt.MoveEnd wdCharacter, -1
    tgt.Collapse wdCollapseEnd
    tgt.InsertAfter lines
    AddFix U("Gom Qu\u1ED1c hi\u1EC7u v\u00E0 Ti\u00EAu ng\u1EEF \u0111ang chia 2 h\u00E0ng v\u1EC1 c\u00F9ng m\u1ED9t \u00F4.")
done:
End Sub

' Sau khi gom ten co quan tu hang r+1 len hang r: neu o trai hang r+1 trong, o trai hang r+2 bat dau bang "*" hoac
' dong so, ky hieu va o phai hang r+2 trong thi chuyen noi dung (giu dinh dang) len o trai hang r+1, xoa hang r+2.
' Dau "*" dau o duoc bo (o ten co quan da co hoac se duoc them "*" dung cho).
Private Sub PullNumberRowUp(ByVal doc As Document, ByVal t As Table, ByVal r As Long)
    Dim cE As Cell, cS As Cell, cR As Cell, s As String, guard As Long, src As Range, dst As Range
    On Error GoTo done
    If t.rows.Count < r + 2 Then Exit Sub
    Set cE = t.Cell(r + 1, 1)
    Set cS = t.Cell(r + 2, 1)
    Set cR = t.Cell(r + 2, 2)
    If IsSpanCell(cS) Then Exit Sub
    If Len(CleanText(cE.Range.text)) > 0 Or Len(CleanText(cR.Range.text)) > 0 Then Exit Sub
    If HoldsDrawing(t.rows(r + 1).Range) Or HoldsDrawing(t.rows(r + 2).Range) Then Exit Sub
    s = PText(cS.Range.Paragraphs(1))
    If Trim$(s) <> "*" And Not IsNumberLine(s) Then Exit Sub
    ' bo dong trong, dau "*" o dau o
    Do While cS.Range.Paragraphs.Count > 1
        guard = guard + 1
        If guard > 6 Then Exit Do
        s = Trim$(PText(cS.Range.Paragraphs(1)))
        If Len(s) > 0 And s <> "*" Then Exit Do
        cS.Range.Paragraphs(1).Range.Delete
    Loop
    If Trim$(PText(cS.Range.Paragraphs(1))) = "*" Then
        ' o chi con "*" (dong "So" o hang duoi nua): bo ca hang nay ("*" duoc dat lai ngay duoi ten co quan),
        ' roi bo luon hang r+1 neu da trong ca hai o; neu khong van ban co 2 dau * va mot hang trong
        If cS.Range.Paragraphs.Count = 1 Then
            t.rows(r + 2).Delete
            If t.rows.Count > r + 1 Then
                If Len(CleanText(t.rows(r + 1).Range.text)) = 0 Then
                    t.rows(r + 1).Delete
                Else
                    ' hang r+1 con ngay thang o o phai: keo tiep dong "So" len o trai dang trong, neu khong khi ngay thang
                    ' duoc dua len duoi tieu de thi con mot hang trong giua "*" va "So" (moi lan goi bot mot hang)
                    PullNumberRowUp doc, t, r
                End If
            End If
        End If
        Exit Sub
    End If
    Set src = cS.Range
    src.MoveEnd wdCharacter, -1
    Set dst = cE.Range
    dst.MoveEnd wdCharacter, -1
    dst.FormattedText = src.FormattedText
    t.rows(r + 2).Delete
done:
End Sub

' Cap tren va ten co quan go lien mot dong ("dANG UY XA KON PLONG VAN PHONG", o hep tu xuong dong):
' neu trung "cap tren + ten co quan" cua mot don vi trong Cai dat thi tach dung cho thanh cac dong rieng.
Private Sub SplitJoinedAgency(ByVal doc As Document, ByVal t As Table)
    Dim c As Cell, p As Paragraph, key As String, uIdx As Variant, par As Collection, ag As Collection
    Dim lines As Collection, v As Variant, raw As String, i As Long, nw As Long, cut As Long, k As Long
    Dim cuts As New Collection, st As Long
    On Error GoTo done
    If mBlock < BLOCK_DANG Then Exit Sub
    For Each c In t.Range.Cells
        If c.ColumnIndex = 1 And Not IsSpanCell(c) Then
            For Each p In c.Range.Paragraphs
                raw = PText(p)
                If Len(raw) > 0 And IsAllCaps(raw) And InStr(p.Range.text, Chr(11)) = 0 Then
                    key = ToneKey(raw)
                    For Each uIdx In UnitOrder(mBlock)
                        Set par = SplitLines(GetUnitAt(mBlock, CLng(uIdx), "CAPTREN"))
                        Set ag = SplitLines(GetUnitAt(mBlock, CLng(uIdx), "COQUAN"))
                        If par.Count > 0 And ag.Count > 0 Then
                            Set lines = New Collection
                            For Each v In par: lines.Add v: Next v
                            For Each v In ag: lines.Add v: Next v
                            If JoinKey(lines) = key Then
                                ' vi tri cat: sau so tu cua tung dong (tru dong cuoi)
                                raw = p.Range.text
                                st = p.Range.Start + HiddenLead(p)
                                nw = 0
                                For i = 1 To lines.Count - 1
                                    nw = nw + WordCount(CStr(lines(i)))
                                    cut = NthWordEnd(raw, nw)
                                    If cut > 0 Then cuts.Add st + cut
                                Next i
                                For k = cuts.Count To 1 Step -1
                                    If doc.Range(cuts(k), cuts(k) + 1).text = " " Then doc.Range(cuts(k), cuts(k) + 1).text = vbCr
                                Next k
                                Set mJoinedPar = par: Set mJoinedAg = ag
                                AddFix U("T\u00E1ch c\u1EA5p tr\u00EAn v\u00E0 t\u00EAn c\u01A1 quan g\u00F5 li\u1EC1n m\u1ED9t d\u00F2ng theo C\u00E0i \u0111\u1EB7t \u0111\u01A1n v\u1ECB ") & UnitLabel(mBlock, CLng(uIdx)) & ".", _
                                    U("2|COQUAN|g\u00F5 li\u1EC1n m\u1ED9t d\u00F2ng v\u1EDBi c\u1EA5p tr\u00EAn|C\u01A1 quan c\u1EA5p tr\u00EAn \u1EDF d\u00F2ng tr\u00EAn, c\u01A1 quan ban h\u00E0nh \u1EDF d\u00F2ng d\u01B0\u1EDBi.")
                                Exit Sub
                            End If
                        End If
                    Next uIdx
                End If
            Next p
        End If
    Next c
done:
End Sub

Private Function WordCount(ByVal s As String) As Long
    Dim w As Variant
    For Each w In Split(Replace(Replace(s, vbTab, " "), ChrW(160), " "), " ")
        If Len(w) > 0 Then WordCount = WordCount + 1
    Next w
End Function

' Vi tri (tinh tu 0) cua dau cach ngay sau tu thu n trong chuoi; 0 neu khong co.
Private Function NthWordEnd(ByVal s As String, ByVal n As Long) As Long
    Dim i As Long, inWord As Boolean, cnt As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = " " Or ch = vbTab Or ch = ChrW(160) Or ch = vbCr Or ch = Chr(7) Then
            If inWord Then
                cnt = cnt + 1
                If cnt = n Then
                    If ch = " " Then NthWordEnd = i - 1
                    Exit Function
                End If
            End If
            inWord = False
        Else
            inWord = True
        End If
    Next i
End Function

' Ten co quan chia ra nhieu hang o cot trai (hang 1: "dANG BO TINH...", hang 2: "dANG UY XA...", "*", "So"):
' xet nhu mot khoi lien de dong cap tren khong bi in dam, khong bi them "*".
Private Sub SetAgencyNeighbors(ByVal t As Table, ByVal c As Cell)
    Dim cb As Cell, ca As Cell
    mAgencyBelow = False: mAgencyAbove = False: mBelowCont = False
    If c.ColumnIndex <> 1 Or IsSpanCell(c) Then Exit Sub
    ' Bang mot hang: t.Cell(hang + 1, 1) co khi tra ve chinh o dang xet (khong bao loi) -> xoa nham dau *
    On Error Resume Next
    If c.RowIndex < t.rows.Count Then Set cb = t.Cell(c.RowIndex + 1, 1)
    If c.RowIndex > 1 Then Set ca = t.Cell(c.RowIndex - 1, 1)
    On Error GoTo 0
    If Not cb Is Nothing Then
        If cb.Range.Start = c.Range.Start Then Set cb = Nothing
    End If
    If Not ca Is Nothing Then
        If ca.Range.Start = c.Range.Start Then Set ca = Nothing
    End If
    If Not cb Is Nothing Then
        If Not IsSpanCell(cb) And CellOnlyAgency(c) And Len(FirstAgencyLine(cb)) > 0 Then
            mAgencyBelow = True
            mBelowCont = IsNameContinuation(FirstAgencyLine(cb))
        End If
    End If
    If Not ca Is Nothing Then
        If Not IsSpanCell(ca) And CellOnlyAgency(ca) And Len(FirstAgencyLine(c)) > 0 Then mAgencyAbove = True
    End If
End Sub

Private Function IsAgencyLike(ByVal s As String) As Boolean
    If Len(s) = 0 Or Not IsAllCaps(s) Or Len(s) > 80 Then Exit Function
    If IsNumberLine(s) Or IsMottoLine(s) Or IsQuocHieu(s) Or IsSeparatorLine(s) Or IsKnownTitle(s) Or IsDocMark(s) Then Exit Function
    IsAgencyLike = True
End Function

' O chi gom dong in hoa ten co quan (cho phep dong trong va dau * thua).
Private Function CellOnlyAgency(ByVal c As Cell) As Boolean
    Dim p As Paragraph, s As String, n As Long
    For Each p In c.Range.Paragraphs
        s = PText(p)
        If Len(s) > 0 And Trim$(s) <> "*" Then
            If Not IsAgencyLike(s) Then Exit Function
            n = n + 1
        End If
    Next p
    CellOnlyAgency = (n > 0)
End Function

' Dong chu dau tien cua o neu la ten co quan, nguoc lai "".
Private Function FirstAgencyLine(ByVal c As Cell) As String
    Dim p As Paragraph, s As String
    For Each p In c.Range.Paragraphs
        s = PText(p)
        If Len(s) > 0 Then
            If IsAgencyLike(s) Then FirstAgencyLine = s
            Exit Function
        End If
    Next p
End Function

' Khoi Nha nuoc: ngay thang dat o o phai hang duoi, ngang dong "So:" (o trai). Neu ngay thang dang nam
' cuoi o Quoc hieu - Tieu ngu ma o phai hang duoi trong thi chuyen xuong.
Private Sub MoveDateToNumberRow(ByVal doc As Document, ByVal t As Table)
    Dim c1 As Cell, c2 As Cell, p As Paragraph, raw As String, guard As Long
    On Error GoTo done
    If t.rows.Count = 1 Then SplitNumberRow doc, t
    If t.rows.Count < 2 Then Exit Sub
    Set c1 = t.Cell(1, 2)
    Set c2 = t.Cell(2, 2)
    If c1.Range.Paragraphs.Count < 2 Then Exit Sub
    If Len(CleanText(c2.Range.text)) > 0 Then Exit Sub
    If Not IsNumberLine(CleanText(t.Cell(2, 1).Range.Paragraphs(1).Range.text)) Then Exit Sub
    Set p = c1.Range.Paragraphs(c1.Range.Paragraphs.Count)
    If Not IsDateLine(CleanText(p.Range.text)) Then Exit Sub
    raw = Trim$(Replace(Replace(Replace(p.Range.text, Chr(13) & Chr(7), ""), vbCr, ""), Chr(7), ""))   ' giu khoang trong "ngay      thang"
    doc.Range(p.Range.Start - 1, p.Range.End - 1).text = ""
    ' bo cac doan trong con sot o cuoi o Tieu ngu
    Do While c1.Range.Paragraphs.Count > 1
        guard = guard + 1
        If guard > 5 Then Exit Do
        Set p = c1.Range.Paragraphs(c1.Range.Paragraphs.Count)
        If Len(CleanText(p.Range.text)) > 0 Then Exit Do
        doc.Range(p.Range.Start - 1, p.Range.End - 1).text = ""
    Loop
    c2.Range.text = raw
    AddFix U("\u0110\u01B0a \u0111\u1ECBa danh, ng\u00E0y th\u00E1ng xu\u1ED1ng h\u00E0ng d\u01B0\u1EDBi, ngang d\u00F2ng s\u1ED1, k\u00FD hi\u1EC7u."), _
        U("2|NGAY|ch\u01B0a ngang h\u00E0ng v\u1EDBi d\u00F2ng s\u1ED1, k\u00FD hi\u1EC7u|\u0110\u1ECBa danh, ng\u00E0y th\u00E1ng \u0111\u1EB7t c\u00F9ng m\u1ED9t h\u00E0ng v\u1EDBi s\u1ED1, k\u00FD hi\u1EC7u v\u0103n b\u1EA3n.")
done:
End Sub

' Bang tieu de mot hang, "So:" (va trich yeu V/v) nam chung o voi ten co quan, ngay thang nam cuoi o
' Quoc hieu: them hang 2 va chuyen phan "So:" tro xuong sang o trai hang 2.
Private Sub SplitNumberRow(ByVal doc As Document, ByVal t As Table)
    Dim cl As Cell, cR As Cell, k As Long, i As Long, src As Range, dst As Range
    On Error GoTo done
    If t.Columns.Count <> 2 Then Exit Sub
    Set cl = t.Cell(1, 1)
    Set cR = t.Cell(1, 2)
    If Not IsDateLine(CleanText(cR.Range.Paragraphs(cR.Range.Paragraphs.Count).Range.text)) Then Exit Sub
    For i = 2 To cl.Range.Paragraphs.Count
        If IsNumberLine(CleanText(cl.Range.Paragraphs(i).Range.text)) Then k = i: Exit For
    Next i
    If k = 0 Then Exit Sub
    Set src = doc.Range(cl.Range.Paragraphs(k).Range.Start, cl.Range.End - 1)
    t.rows.Add
    Set dst = t.Cell(2, 1).Range
    dst.MoveEnd wdCharacter, -1
    dst.FormattedText = src.FormattedText
    doc.Range(src.Start - 1, src.End).text = ""
done:
End Sub

' Khoi Nha nuoc: hang so, ky hieu va ngay thang cach hang ten co quan / Quoc hieu mot khoang.
Private Sub SpaceNumberRow(ByVal t As Table)
    Dim c As Cell, s As String
    On Error Resume Next
    If t.rows.Count < 2 Then Exit Sub
    For Each c In t.rows(2).Cells
        s = CleanText(c.Range.Paragraphs(1).Range.text)
        If IsNumberLine(s) Or IsDateLine(s) Then
            c.Range.Paragraphs(1).SpaceBefore = Pf.DateSpaceBefore
            ' o "So" them dong "DU THAO" (2 dong): o ngay thang can giua theo chieu doc bi tut xuong -> canh tren
            c.VerticalAlignment = wdCellAlignVerticalTop
        End If
    Next c
End Sub

' duong ke go bang ky tu ("????", "______", "-----") trong o ten co quan / tieu de: bo di, add-in ke lai
' dung chuan (dau * khoi dang, duong ke manh duoi ten co quan, duoi tieu de). Giu dau "*"; bo qua hang gop o
' (ten loai, trich yeu, "-----").
Private Sub RemoveTypedRules(ByVal doc As Document, ByVal t As Table)
    Dim c As Cell, i As Long, p As Paragraph, s As String, n As Long
    On Error Resume Next
    For Each c In t.Range.Cells
        If Not IsSpanCell(c) Then
            For i = c.Range.Paragraphs.Count To 1 Step -1
                Set p = c.Range.Paragraphs(i)
                s = PText(p)
                If IsSeparatorLine(s) And Replace(s, " ", "") <> "*" Then
                    If i > 1 Then
                        doc.Range(p.Range.Start - 1, p.Range.End - 1).text = ""
                    Else
                        doc.Range(p.Range.Start, p.Range.End - 1).text = ""
                    End If
                    n = n + 1
                End If
            Next i
        End If
    Next c
    If n > 0 Then AddFix U("B\u1ECF ") & n & U(" \u0111\u01B0\u1EDDng k\u1EBB g\u00F5 b\u1EB1ng k\u00FD t\u1EF1 \u1EDF ph\u1EA7n \u0111\u1EA7u, k\u1EBB l\u1EA1i \u0111\u00FAng chu\u1EA9n.")
End Sub

' Ten loai va trich yeu chung mot doan, ngat bang Shift+Enter ("BAN TU dANH GIA..." + "Quy IV nam 2026"):
' tach thanh doan rieng de nhan dung ten loai / trich yeu.
Private Sub SplitTitleBreaks(ByVal doc As Document, ByVal header As Table)
    Dim p As Paragraph, n As Long, raw As String, k As Long, first As String, st As Long, ok As Boolean
    On Error GoTo done
    If Not header Is Nothing Then st = header.Range.End
    For Each p In doc.Range(st, doc.Content.End).Paragraphs
        If p.Range.Information(wdWithInTable) Then GoTo NextP
        raw = p.Range.text
        If Len(CleanText(raw)) = 0 Then GoTo NextP
        n = n + 1
        If n > 4 Then Exit For
        k = InStr(raw, Chr(11))
        If k > 0 Then
            first = CleanText(Left$(raw, k - 1))
            ok = IsAllCaps(first) And Len(first) <= 120 And Not IsRomanHeading(first)
            ' khong co bang tieu de: dong in hoa co the la ten co quan go ngoai bang -> chi tach khi chac la ten loai
            If ok And header Is Nothing Then ok = IsKnownTitle(first) Or StartsText(first, U("PH\u1EE4 L\u1EE4C"))
            If ok Then
                SplitLineBreaks doc, p
                AddFix U("T\u00E1ch t\u00EAn lo\u1EA1i v\u0103n b\u1EA3n v\u00E0 tr\u00EDch y\u1EBFu (\u0111ang ng\u1EAFt b\u1EB1ng Shift+Enter) th\u00E0nh \u0111o\u1EA1n ri\u00EAng.")
                Exit For
            End If
        End If
NextP:
    Next p
done:
End Sub

' doi tung cho ngat dong Shift+Enter cua doan p thanh het doan. Khong dung Replace All: Word hoan tac khong tron
' (Undo bao False, bam Ctrl+Z them lan nua thi van ban thanh lan lon).
' keepNames (o chu ky): de nguyen cho ngat ma dong sau la phan tiep cua ten co quan ("T/M BAN CHAP HANH dANG BO" / "XA ...").
Private Function SplitLineBreaks(ByVal doc As Document, ByVal p As Paragraph, Optional ByVal keepNames As Boolean = False) As Long
    Dim r As Range, pos As Long, en As Long, guard As Long, nxt As String, skip As Boolean
    pos = p.Range.Start
    en = p.Range.End - 1
    Do While pos < en
        guard = guard + 1
        If guard > 100 Then Exit Do
        Set r = doc.Range(pos, en)
        With r.Find
            .ClearFormatting
            .text = "^l"
            .MatchWildcards = False
            .Forward = True
            .Wrap = wdFindStop
        End With
        If Not r.Find.Execute Then Exit Do
        If r.Start < pos Or r.End > en Then Exit Do
        skip = False
        If keepNames Then
            nxt = CleanText(Split(doc.Range(r.End, en).text & Chr(11), Chr(11))(0))
            If Len(nxt) > 0 Then skip = IsAllCaps(nxt) And Not IsPositionStart(nxt)
        End If
        If Not skip Then r.text = vbCr: SplitLineBreaks = SplitLineBreaks + 1
        pos = r.End
    Loop
End Function

' Ngat dong Shift+Enter trong bang tieu de (VD "dANG CONG SAN VIET NAM" + ngay thang chung mot doan)
' -> tach thanh doan rieng de moi dong duoc dinh dang dung thanh phan cua no.
' Tim trong tung o: Find tren vung bat dau giua mot o va keo qua o khac thi Word quay lai tim tu dau bang (gap mai cho
' ngat dong dau tien, bo sot cac cho sau).
Private Sub SplitHeaderBreaks(ByVal doc As Document, ByVal t As Table)
    Dim c As Cell, r As Range, nxt As Paragraph, guard As Long, n As Long, pos As Long
    For Each c In t.Range.Cells
        If InStr(c.Range.text, Chr(11)) > 0 Then
            pos = c.Range.Start
            Do
                guard = guard + 1
                If guard > 100 Or pos >= c.Range.End - 1 Then Exit Do
                Set r = doc.Range(pos, c.Range.End - 1)
                With r.Find
                    .ClearFormatting
                    .text = "^l"
                    .MatchWildcards = False
                    .Forward = True
                    .Wrap = wdFindStop
                End With
                If Not r.Find.Execute Then Exit Do
                If r.Start < pos Or r.End > c.Range.End Then Exit Do
                ' Chi tach khi hai ben la hai thanh phan khac nhau; giu ngat dong trong ten co quan dai.
                If IsBreakBetweenParts(doc, r) Then
                    r.text = vbCr
                    Set nxt = doc.Range(r.End, r.End).Paragraphs(1)
                    With nxt.Format
                        .Borders.Enable = False
                        .leftIndent = 0
                        .RightIndent = 0
                        .FirstLineIndent = 0
                    End With
                    TrimLeadingBlanks doc, nxt
                    n = n + 1
                End If
                pos = r.End
            Loop
        End If
    Next c
    If n > 0 Then AddFix U("T\u00E1ch ") & n & U(" ch\u1ED7 ng\u1EAFt d\u00F2ng Shift+Enter \u1EDF ph\u1EA7n \u0111\u1EA7u v\u0103n b\u1EA3n th\u00E0nh \u0111o\u1EA1n ri\u00EAng.")
End Sub

Private Function IsBreakBetweenParts(ByVal doc As Document, ByVal br As Range) As Boolean
    Dim pr As Range, a As String, b As String, k As Long
    Set pr = br.Paragraphs(1).Range
    a = doc.Range(pr.Start, br.Start).text
    k = InStrRev(a, Chr(11))
    If k > 0 Then a = Mid$(a, k + 1)
    b = doc.Range(br.End, pr.End).text
    k = InStr(b, Chr(11))
    If k > 0 Then b = Left$(b, k - 1)
    a = CleanText(a): b = CleanText(b)
    ' Dong sau la mot thanh phan rieng (ngay thang, so ky hieu, Tieu ngu, trich yeu...), hoac mot ben la
    ' duong ke go tay ("????", "-----"), hoac hai dong ten co quan in hoa o cot trai (cap tren / co quan
    ' ban hanh can dinh dang dam nhat rieng).
    If Len(a) = 0 Or Len(b) = 0 Then Exit Function
    IsBreakBetweenParts = IsDateLine(b) Or IsNumberLine(b) Or IsTieuNgu(b) Or IsVvLine(b) Or IsMottoLine(b) Or _
                          IsQuocHieu(b) Or IsSeparatorLine(a) Or IsSeparatorLine(b) Or IsDocMark(a) Or IsDocMark(b)
    If IsBreakBetweenParts Then Exit Function
    On Error Resume Next
    If br.Cells(1).ColumnIndex = 1 And Not IsSpanCell(br.Cells(1)) Then
        IsBreakBetweenParts = IsAllCaps(a) And IsAllCaps(b) And Not IsKnownTitle(b)
        ' ten co quan dai da ngat dong truoc "XA / HUYEN / TINH..." (lan chuan hoa truoc), ca doan cung kieu
        ' dam / nhat: giu nguyen, khong tach (tach roi lan sau lai phai ngat -> bao sua mai)
        ' Tuong tu khi dong sau khong mo dau bang ten mot loai co quan ("... dOI MOI SANG TAO" + "VA CHUYEN dOI SO")
        If IsBreakBetweenParts And (IsAdminUnitStart(b) Or Not IsOrgStart(b)) Then
            If br.Paragraphs(1).Range.Font.bold <> wdUndefined Then IsBreakBetweenParts = False
        End If
    End If
End Function

' Ngay thang dat ngay duoi "dANG CONG SAN VIET NAM" / Tieu ngu (cung o), o ben phai hang duoi de trong.
' Ap dung khi bang tieu de co hang 2 ma o phai chi chua dong ngay thang.
Private Sub MoveDateUnderMotto(ByVal t As Table)
    Dim c1 As Cell, c2 As Cell, s As String, s1 As String, raw As String, r As Range
    On Error GoTo done
    If t.rows.Count < 2 Then Exit Sub
    Set c1 = t.Cell(1, 2)
    Set c2 = t.Cell(2, 2)
    s = CleanText(c2.Range.text)                         ' de nhan dien
    raw = Trim$(Replace(Replace(Replace(c2.Range.text, Chr(13) & Chr(7), ""), vbCr, ""), Chr(7), ""))   ' giu khoang trong "ngay      thang"
    If Not IsDateLine(s) Or c2.Range.Paragraphs.Count > 1 Then Exit Sub
    s1 = CleanText(c1.Range.text)
    If Not IsMottoLine(s1) And Not IsQuocHieu(s1) Then Exit Sub
    If IsDateLine(CleanText(c1.Range.Paragraphs(c1.Range.Paragraphs.Count).Range.text)) Then Exit Sub
    Set r = c1.Range
    r.MoveEnd wdCharacter, -1
    r.InsertAfter vbCr & raw
    ' doan moi ke thua dinh dang dong Tieu ngu (duong ke duoi, thut le) -> bo di
    With c1.Range.Paragraphs(c1.Range.Paragraphs.Count).Format
        .Borders.Enable = False
        .leftIndent = 0
        .RightIndent = 0
        .FirstLineIndent = 0
    End With
    c2.Range.text = ""
    AddFix U("\u0110\u01B0a ng\u00E0y th\u00E1ng l\u00EAn ngay d\u01B0\u1EDBi ti\u00EAu \u0111\u1EC1 (\u0110\u1EA2NG C\u1ED8NG S\u1EA2N VI\u1EC6T NAM / Qu\u1ED1c hi\u1EC7u - Ti\u00EAu ng\u1EEF).")
done:
End Sub

' "Kinh gui:" | danh sach noi nhan dat trong mot hang cua bang tieu de: chuyen ra thanh cac dong ngay
' duoi bang ("Kinh gui: - A;" / "- B;" ...) de dinh dang nhu Kinh gui thong thuong (canh giua trong bang
' lam lech hang). Chi lam khi cac hang phia sau hang do deu trong; bo luon cac hang trong o cuoi bang.
Private Sub MoveKinhGuiOutOfHeader(ByVal doc As Document, ByVal t As Table)
    Dim k As Long, i As Long, n As Long, c As Cell, p As Paragraph, s As String
    Dim prefix As String, items As New Collection, txt As String, v As Variant, pos As Long
    On Error GoTo done
    n = t.rows.Count
    For i = 1 To n
        s = RowText(t, i)
        If KinhGuiPrefixLength(s) > 0 Then k = i: Exit For
    Next i
    If k < 2 Then Exit Sub
    For i = k + 1 To n
        If Len(RowText(t, i)) > 0 Then Exit Sub
    Next i
    If HoldsDrawing(doc.Range(t.rows(k).Range.Start, t.Range.End)) Then Exit Sub    ' xoa cac hang nay la mat anh, khung chu
    ' Gom chu cua hang: doan dau tien co "Kinh gui" la tien to, cac doan con lai la noi nhan
    For Each c In t.rows(k).Cells
        For Each p In c.Range.Paragraphs
            s = PText(p)
            If Len(s) > 0 Then
                If Len(prefix) = 0 And KinhGuiPrefixLength(s) > 0 Then
                    prefix = Left$(s, KinhGuiPrefixLength(s))
                    s = Trim$(Mid$(s, KinhGuiPrefixLength(s) + 1))
                    If Len(s) > 0 Then items.Add s
                Else
                    items.Add s
                End If
            End If
        Next p
    Next c
    If Len(prefix) = 0 Then Exit Sub
    txt = prefix
    For Each v In items
        If txt = prefix Then
            txt = txt & " " & v
        Else
            txt = txt & vbCr & v
        End If
    Next v
    ' Chen ngay sau bang (dau doan ke tiep), roi xoa hang Kinh gui va cac hang trong o cuoi bang
    pos = t.Range.End
    doc.Range(pos, pos).InsertBefore txt & vbCr
    For i = n To k Step -1
        t.rows(i).Delete
    Next i
    Do While t.rows.Count > 1
        If Len(RowText(t, t.rows.Count)) > 0 Then Exit Do
        t.rows(t.rows.Count).Delete
    Loop
    AddFix U("\u0110\u01B0a ph\u1EA7n K\u00EDnh g\u1EEDi ra kh\u1ECFi b\u1EA3ng ti\u00EAu \u0111\u1EC1 \u0111\u1EC3 canh th\u1EB3ng h\u00E0ng c\u00E1c n\u01A1i nh\u1EADn.")
done:
End Sub

Private Function RowText(ByVal t As Table, ByVal i As Long) As String
    Dim c As Cell, s As String
    On Error Resume Next
    For Each c In t.rows(i).Cells
        s = s & " " & CleanText(c.Range.text)
    Next c
    RowText = Trim$(s)
End Function

' Danh sach danh so / gach dau dong tu dong trong phan noi dung -> so, dau go tay ("1. ", "a) ", "- "),
' vi so tu dong mang le treo rieng lam cac muc lech so voi doan van. Bo qua doan trong bang.
Private Sub ConvertBodyLists(ByVal doc As Document)
    Dim p As Paragraph, items As New Collection, v As Variant, lt As Long, ls As String, n As Long
    On Error Resume Next
    For Each p In doc.Paragraphs
        lt = p.Range.ListFormat.ListType
        If lt <> wdListNoNumbering Then
            If Not p.Range.Information(wdWithInTable) Then
                ls = p.Range.ListFormat.ListString
                If lt = wdListBullet Or lt = wdListPictureBullet Or Len(ls) = 0 Then
                    ls = "-"
                ElseIf (AscW(Left$(ls, 1)) And &HFFFF&) > 127 And Not IsVietLetter(Left$(ls, 1)) Then
                    ' dau Symbol/Wingdings (U+F0B7...): AscW tra so am nen phai lay And &HFFFF&
                    ls = "-"
                End If
                items.Add Array(p.Range.Duplicate, ls)
            End If
        End If
    Next p
    For Each v In items
        v(0).ListFormat.RemoveNumbers
        doc.Range(v(0).Start, v(0).Start).InsertBefore v(1) & " "
        n = n + 1
    Next v
    If n > 0 Then AddFix U("\u0110\u1ED5i ") & n & U(" m\u1EE5c \u0111\u00E1nh s\u1ED1 / g\u1EA1ch \u0111\u1EA7u d\u00F2ng t\u1EF1 \u0111\u1ED9ng th\u00E0nh g\u00F5 tay \u0111\u1EC3 th\u1EB3ng l\u1EC1 nh\u01B0 \u0111o\u1EA1n v\u0103n.")
End Sub

Private Function IsVietLetter(ByVal ch As String) As Boolean
    IsVietLetter = (UCase$(ch) <> LCase$(ch))
End Function

Private Sub FormatHeaderCell(ByVal doc As Document, ByVal c As Cell, ByVal hasLines As Boolean)
    Dim p As Paragraph, s As String, caps As New Collection, stray As New Collection, v As Variant, strayAg As New Collection
    Dim stopAgency As Boolean, lastKind As String, prevEmpty As Boolean
    For Each p In c.Range.Paragraphs
        s = PText(p)
        ' dau cach / Tab go o dau dong de day chu vao giua: bo (chu da can giua, thua thi rot dong)
        If Len(s) > 0 And InStr(" " & vbTab & ChrW(160), Left$(p.Range.text, 1)) > 0 Then TrimLeadingBlanks doc, p
        If Len(s) = 0 Then
            ' giu nguyen doan trong / duong ke
            prevEmpty = True
            GoTo NextHeaderPara
        ElseIf IsKnownTitle(s) And IsAllCaps(s) And Not IsMottoLine(s) Then
            ' Ten loai van ban nam trong bang tieu de (hang gop o)
            CheckNote "TENLOAI", s
            FmtPara p, Pf.TitleSize, True, False, False, wdAlignParagraphCenter
            p.Format.SpaceBefore = 12
            If Len(mTitle) = 0 Then mTitle = UCase$(s)
            stopAgency = True
            lastKind = "title"
        ElseIf IsDocMark(s) Then
            ' "DU THAO", "MAT", "KHAN" trong bang tieu de: in dam, can giua, khong doi loai dong dang xet;
            ' "(Du thao)" viet thuong trong ngoac: in nghieng, khong dam
            CheckNote "DAU", s
            If IsSoftMark(s) Then
                FmtPara p, Pf.NumberSize, False, True, False, wdAlignParagraphCenter
            Else
                FmtPara p, Pf.NumberSize, True, False, False, wdAlignParagraphCenter
            End If
            If lastKind = "number" Then p.Format.SpaceBefore = 3    ' cach dong "So" mot chut, khong dinh sat
        ElseIf Trim$(s) = "*" And lastKind = "title" Then
            ' dau * thua ngay duoi ten loai van ban
            stray.Add p
        ElseIf Trim$(s) = "*" And mAgencyBelow Then
            ' dau * thua duoi ten co quan cap tren (ten co quan ban hanh nam o o duoi)
            strayAg.Add p
        ElseIf IsSeparatorLine(s) And (lastKind = "title" Or lastKind = "extract") Then
            FmtPara p, Pf.BodySize, False, False, False, wdAlignParagraphCenter
            lastKind = "sep"
        ElseIf lastKind = "title" Or lastKind = "extract" Then
            ' trich yeu: moi dong giua ten loai va "-----" in dam
            CheckNote "TRICHYEU", s
            FmtPara p, Pf.ExtractSize, True, False, False, wdAlignParagraphCenter
            lastKind = "extract"
        ElseIf IsMottoLine(s) Then
            CheckNote "TIEUDE", s
            FmtPara p, Pf.MottoSize, True, False, False, wdAlignParagraphCenter
            lastKind = "motto"
        ElseIf IsQuocHieu(s) Then
            CheckNote "QUOCHIEU", s
            MakeUpper p
            FmtPara p, Pf.MottoSize, True, False, False, wdAlignParagraphCenter
            lastKind = "motto"
        ElseIf IsTieuNgu(s) Then
            CheckNote "TIEUNGU", s
            FixSubMotto doc, p
            FmtPara p, Pf.SubMottoSize, True, False, False, wdAlignParagraphCenter
            lastKind = "motto"
        ElseIf IsNumberLine(s) Then
            CheckNote "SO", s
            FixNumberLine doc, p
            mNumberText = PText(p)
            FmtPara p, Pf.NumberSize, False, False, False, wdAlignParagraphCenter
            stopAgency = True
            lastKind = "number"
        ElseIf IsVvLine(s) Then
            CheckNote "VV", s
            FmtPara p, Pf.VvSize, False, Pf.VvItalic, False, wdAlignParagraphCenter
            mHasVv = True
            stopAgency = True
            lastKind = "vv"
        ElseIf IsDateLine(s) Then
            CheckNote "NGAY", s
            FixDateLine doc, p
            FmtPara p, Pf.DateSize, False, True, False, wdAlignParagraphCenter
            ' Khoi Nha nuoc: cach Tieu ngu mot khoang, tru khi van ban da co san dong trong o giua
            If lastKind = "motto" And Not prevEmpty Then p.Format.SpaceBefore = Pf.DateSpaceBefore
            mHasDate = True
            lastKind = "date"
        ElseIf IsSeparatorLine(s) Then
            FmtPara p, Pf.AgencySize, False, False, False, wdAlignParagraphCenter
            stopAgency = True
            lastKind = "sep"
        ElseIf IsAllCaps(s) And Not stopAgency And c.ColumnIndex = 1 And Not IsSpanCell(c) Then
            caps.Add p
            lastKind = "agency"
        ElseIf c.ColumnIndex = 1 And (lastKind = "number" Or lastKind = "vv") And Not IsAllCaps(s) Then
            ' Trich yeu duoi so, ky hieu (cong van), ke ca khi khong mo dau bang "V/v", "ve viec".
            CheckNote "VV", s
            FmtPara p, Pf.VvSize, False, Pf.VvItalic, False, wdAlignParagraphCenter
            mHasVv = True
            lastKind = "vv"
        ElseIf lastKind = "vv" Then
            CheckNote "VV", s
            FmtPara p, Pf.VvSize, False, Pf.VvItalic, False, wdAlignParagraphCenter
        Else
            CheckNote "PHANDAU", s
            FmtPara p, Pf.NumberSize, (IsAllCaps(s)), False, False, wdAlignParagraphCenter
        End If
        prevEmpty = False
NextHeaderPara:
    Next p
    For Each v In stray
        v.Range.Delete
        AddFix U("B\u1ECF d\u1EA5u * th\u1EEBa d\u01B0\u1EDBi t\u00EAn lo\u1EA1i v\u0103n b\u1EA3n."), U("1|TENLOAI|th\u1EEBa d\u1EA5u * b\u00EAn d\u01B0\u1EDBi|D\u01B0\u1EDBi t\u00EAn lo\u1EA1i l\u00E0 tr\u00EDch y\u1EBFu, kh\u00F4ng c\u00F3 d\u1EA5u *.")
    Next v
    For Each v In strayAg
        DeleteCellParagraph doc, c, v
        AddFix U("B\u1ECF d\u1EA5u * th\u1EEBa d\u01B0\u1EDBi t\u00EAn c\u01A1 quan c\u1EA5p tr\u00EAn."), U("1|CAPTREN|th\u1EEBa d\u1EA5u * b\u00EAn d\u01B0\u1EDBi|D\u1EA5u * ch\u1EC9 \u0111\u1EB7t d\u01B0\u1EDBi t\u00EAn c\u01A1 quan ban h\u00E0nh.")
    Next v
    If caps.Count > 0 Then FormatAgencyLines doc, c, caps, hasLines
End Sub

' Xoa han mot doan trong o (ke ca khi la doan cuoi o: xoa dau xuong doan phia truoc de khong con dong trong).
' Dau "*" go o dau o ngay duoi o ten co quan (cung o voi "So ..."): bo di, vi dau * duoc dat lai
' ngay duoi ten co quan; neu khong van ban co 2 dau *.
Private Sub DropStarBelow(ByVal doc As Document, ByVal c As Cell)
    Dim t As Table, cb As Cell, p As Paragraph, s As String, r As Long
    On Error GoTo done
    Set t = c.Range.Tables(1)
    ' o duoi gan nhat co chu (bo qua toi da 2 o trong o giua)
    For r = c.RowIndex + 1 To c.RowIndex + 3
        If r > t.rows.Count Then Exit Sub
        Set cb = t.Cell(r, c.ColumnIndex)
        If cb.Range.Start = c.Range.Start Then Exit Sub
        If Len(CleanText(cb.Range.text)) > 0 Then Exit For
    Next r
    If Len(CleanText(cb.Range.text)) = 0 Then Exit Sub
    For Each p In cb.Range.Paragraphs
        s = Trim$(PText(p))
        If Len(s) > 0 Then
            If Replace(s, " ", "") = "*" Then
                DeleteCellParagraph doc, cb, p
                AddFix U("D\u1EA5u * g\u00F5 \u1EDF h\u00E0ng d\u01B0\u1EDBi (c\u00F9ng \u00F4 v\u1EDBi s\u1ED1 k\u00FD hi\u1EC7u): chuy\u1EC3n l\u00EAn ngay d\u01B0\u1EDBi t\u00EAn c\u01A1 quan.")
            End If
            Exit Sub
        End If
    Next p
done:
End Sub

Private Sub DeleteCellParagraph(ByVal doc As Document, ByVal c As Cell, ByVal p As Paragraph)
    Dim r As Range, a As Long
    Set r = p.Range
    If HoldsDrawing(r) Then                                 ' co anh, khung chu neo vao: chi bo chu, giu doan
        a = r.Start + HiddenLead(p)
        If r.End - 1 > a Then doc.Range(a, r.End - 1).text = ""
        Exit Sub
    End If
    If r.End >= c.Range.End - 1 And r.Start > c.Range.Start Then
        doc.Range(r.Start - 1, r.End - 1).Delete
    Else
        r.Delete
    End If
End Sub

Private Function IsNameContinuation(ByVal s As String) As Boolean
    Dim w As Variant
    For Each w In Array(U("X\u00C3 "), U("PH\u01AF\u1EDCNG "), U("TH\u1ECA TR\u1EA4N "), U("\u0110\u1EB6C KHU "), U("HUY\u1EC6N "), U("QU\u1EACN "), U("TH\u1ECA X\u00C3 "), U("TH\u00C0NH PH\u1ED0 "), U("T\u1EC8NH "), U("T\u1ED4 QU\u1ED0C "))
        If StartsText(s, CStr(w)) Then
            IsNameContinuation = True
            Exit Function
        End If
    Next w
End Function

' Dong in hoa mo dau bang ten mot loai co quan, don vi (la mot co quan rieng), khac voi phan tiep theo cua mot ten dai
' ("KHOA HOC, CONG NGHE", "VA CHUYEN dOI SO"). Danh sach co y rong: nhan nham la co quan thi chi tach dong nhu truoc nay.
Private Function IsOrgStart(ByVal s As String) As Boolean
    Dim w As Variant, key As String
    key = ToneKey(s) & " "
    For Each w In Array(U("T\u1ED4 CH\u1EE8C"), U("PH\u00D2NG CH\u1ED0NG"), U("PH\u00D2NG, CH\u1ED0NG"), U("PH\u00D2NG TH\u1EE6"), U("PH\u00D2NG CH\u00C1Y"), U("S\u1EDE H\u1EEEU"), U("H\u1ED8I NH\u1EACP"), U("\u0110O\u00C0N K\u1EBET"), U("NH\u00C0 N\u01AF\u1EDAC"), U("B\u1ED8 M\u00C1Y"))
        If Left$(key, Len(w) + 1) = ToneKey(CStr(w)) & " " Then Exit Function
    Next w
    For Each w In Array(U("\u0110\u1EA2NG"), U("\u0110\u1EA2NG B\u1ED8"), "BAN", U("TI\u1EC2U BAN"), U("CHI B\u1ED8"), U("CHI \u1EE6Y"), U("T\u1EC8NH \u1EE6Y"), U("HUY\u1EC6N \u1EE6Y"), U("TH\u00C0NH \u1EE6Y"), U("TH\u1ECA \u1EE6Y"), U("QU\u1EACN \u1EE6Y"), _
            U("V\u0102N PH\u00D2NG"), U("\u1EE6Y BAN"), U("TH\u01AF\u1EDCNG TR\u1EF0C"), U("TH\u01AF\u1EDCNG V\u1EE4"), "UBKT", U("BC\u0110"), "BCH", "BTV", "BTC", "BQL", "BCS", U("T\u1ED4"), U("\u0110O\u00C0N"), U("H\u1ED8I"), U("HI\u1EC6P H\u1ED8I"), _
            "UBND", U("H\u0110ND"), "UBMTTQ", "UBMTTQVN", "MTTQ", U("M\u1EB6T TR\u1EACN"), U("LI\u00CAN"), U("LI\u00CAN \u0110O\u00C0N"), U("T\u1EACP \u0110O\u00C0N"), U("C\u00C2U L\u1EA0C B\u1ED8"), "CLB", U("QU\u1ED0C H\u1ED8I"), U("CH\u00CDNH PH\u1EE6"))
        If Left$(key, Len(w) + 1) = ToneKey(CStr(w)) & " " Then IsOrgStart = True: Exit Function
    Next w
    For Each w In Array(U("B\u1ED8"), U("S\u1EDE"), U("PH\u00D2NG"), U("C\u1EE4C"), U("T\u1ED4NG C\u1EE4C"), U("CHI C\u1EE4C"), U("V\u1EE4"), U("VI\u1EC6N"), U("H\u1ECCC VI\u1EC6N"), U("B\u1EC6NH VI\u1EC6N"), U("TH\u01AF VI\u1EC6N"), U("TR\u01AF\u1EDCNG"), U("TR\u1EA0M"), _
            U("TRUNG T\u00C2M"), U("TRUNG \u0110O\u00C0N"), "THANH TRA", U("KI\u1EC2M TO\u00C1N"), U("KI\u1EC2M L\u00C2M"), U("T\u00D2A"), U("TO\u00C0"), U("C\u00D4NG AN"), U("C\u00D4NG \u0110O\u00C0N"), U("C\u00D4NG TY"), U("T\u1ED4NG C\u00D4NG TY"), _
            U("T\u1ED4NG"), U("QU\u00C2N"), U("QU\u00C2N KHU"), U("S\u01AF \u0110O\u00C0N"), U("L\u1EEE \u0110O\u00C0N"), U("TI\u1EC2U \u0110O\u00C0N"), U("\u0110\u1EA0I \u0110\u1ED8I"), U("BINH \u0110O\u00C0N"), U("\u0110\u1ED2N"), U("H\u1EA0T"), U("\u0110\u1ED8I"), U("C\u1EA2NH S\u00C1T"), U("H\u1EA2I QUAN"), U("THU\u1EBE"), U("C\u1EA2NG"))
        If Left$(key, Len(w) + 1) = ToneKey(CStr(w)) & " " Then IsOrgStart = True: Exit Function
    Next w
    For Each w In Array(U("KHO B\u1EA0C"), U("NG\u00C2N H\u00C0NG"), U("B\u1EA2O HI\u1EC2M"), U("B\u1EA2O T\u00C0NG"), U("CHI NH\u00C1NH"), U("PH\u00C2N HI\u1EC6U"), U("QU\u1EF8"), U("H\u1EE2P T\u00C1C X\u00C3"), "HTX", U("DOANH NGHI\u1EC6P"), _
            U("X\u00CD NGHI\u1EC6P"), U("NH\u00C0"), U("\u0110\u00C0I"), U("B\u00C1O"), U("T\u1EA0P CH\u00CD"), U("N\u00D4NG TR\u01AF\u1EDCNG"), U("L\u00C2M TR\u01AF\u1EDCNG"), U("V\u01AF\u1EDCN"), "KHU", U("C\u1EE4M"), U("KH\u1ED0I"), "KHOA", U("TH\u00D4N"), U("L\u00C0NG"), U("B\u1EA2N"), _
            U("X\u00D3M"), U("\u1EA4P"), U("BU\u00D4N"), U("C\u01A0 QUAN"), U("\u0110\u01A0N V\u1ECA"), U("T\u00CAN"), U("C\u00C1C"))
        If w <> "KHOA" Or Left$(key, 8) <> U("KHOA H\u1ECCC") Then
            If Left$(key, Len(w) + 1) = ToneKey(CStr(w)) & " " Then IsOrgStart = True: Exit Function
        End If
    Next w
End Function

' So dong co quan cap tren khi van ban goc phan biet ro dam nhat: tu hai dong dau tro len khong dam, cac dong con lai deu
' dam va mo dau bang ten mot loai co quan (BAN CHI dAO TINH / VE PHAT TRIEN ... / CO QUAN THUONG TRUC). Khong ro rang: 0.
Private Function LightParentLines(ByVal doc As Document, ByVal caps As Collection) As Long
    Dim i As Long, k As Long, b As Long, p As Paragraph
    On Error GoTo done
    For i = 1 To caps.Count
        Set p = caps(i)
        b = doc.Range(p.Range.Start, p.Range.End - 1).Font.bold      ' khong tinh dau xuong doan
        If b = 0 Then
            If k < i - 1 Then Exit Function
            k = i
        ElseIf b = wdUndefined Then
            Exit Function
        End If
    Next i
    If k < 2 Or k >= caps.Count Then Exit Function
    If IsOrgStart(PText(caps(k + 1))) Then LightParentLines = k
done:
End Function

Private Function InParts(ByVal s As String, ByVal parts As Collection) As Boolean
    Dim v As Variant
    For Each v In parts
        If ToneKey(CStr(v)) = ToneKey(s) Then
            InParts = True
            Exit Function
        End If
    Next v
End Function

Private Function JoinKey(ByVal parts As Collection) As String
    Dim v As Variant, s As String
    For Each v In parts
        s = s & " " & CStr(v)
    Next v
    JoinKey = ToneKey(s)
End Function

' Thu tu xet cac don vi cua khoi: don vi dang chon truoc, roi cac don vi khac.
Private Function UnitOrder(ByVal block As Long) As Collection
    Dim c As New Collection, cur As Long, i As Long
    cur = CurrentUnit(block)
    c.Add cur
    For i = 1 To UnitCount(block)
        If i <> cur Then c.Add i
    Next i
    Set UnitOrder = c
End Function

' Ten co quan ban hanh trong van ban (cac dong in hoa) trung ten co quan cua mot don vi trong Cai dat ma chua co
' dong cap tren -> them cap tren cua don vi do (VD: dANG BO TINH QUANG NGAI phia tren dANG UY XA KON PLONG).
Private Sub AddParentFromConfig(ByVal doc As Document, ByVal caps As Collection, _
                                ByRef parentParts As Collection, ByRef agencyParts As Collection)
    Dim key As String, uIdx As Variant, ag As Collection, par As Collection, i As Long, s As String
    Dim st As Long, p As Paragraph
    On Error GoTo done
    If caps.Count = 0 Or mBlock < BLOCK_DANG Then Exit Sub
    For i = 1 To caps.Count
        key = key & " " & PText(caps(i))
    Next i
    key = ToneKey(key)
    For Each uIdx In UnitOrder(mBlock)
        Set ag = SplitLines(GetUnitAt(mBlock, CLng(uIdx), "COQUAN"))
        If ag.Count > 0 Then
            If JoinKey(ag) = key Then
                Set par = SplitLines(GetUnitAt(mBlock, CLng(uIdx), "CAPTREN"))
                If par.Count = 0 Then Exit Sub
                If JoinKey(par) = key Then Exit Sub
                s = ""
                For i = 1 To par.Count
                    s = s & UCase$(CStr(par(i))) & vbCr
                Next i
                ' Ghi lai vi tri cac dong ten co quan, chen cap tren phia tren, roi dung lai danh sach doan
                Dim starts As New Collection, v As Variant
                For i = 1 To caps.Count
                    starts.Add caps(i).Range.Start
                Next i
                st = starts(1)
                doc.Range(st, st).InsertBefore s
                Do While caps.Count > 0
                    caps.Remove 1
                Loop
                Set p = doc.Range(st, st).Paragraphs(1)
                For i = 1 To par.Count
                    caps.Add p
                    Set p = p.Next
                Next i
                For Each v In starts
                    caps.Add doc.Range(CLng(v) + Len(s), CLng(v) + Len(s)).Paragraphs(1)
                Next v
                Set parentParts = par
                Set agencyParts = ag
                AddFix U("Th\u00EAm t\u00EAn c\u01A1 quan c\u1EA5p tr\u00EAn """) & Trim$(Replace(s, vbCr, " ")) & U(""" theo C\u00E0i \u0111\u1EB7t \u0111\u01A1n v\u1ECB ") & _
                       UnitLabel(mBlock, CLng(uIdx)) & ".", U("2|COQUAN|ch\u01B0a c\u00F3 t\u00EAn c\u01A1 quan c\u1EA5p tr\u00EAn|Theo C\u00E0i \u0111\u1EB7t \u0111\u01A1n v\u1ECB ") & _
                       UnitLabel(mBlock, CLng(uIdx)) & ": " & Trim$(Replace(s, vbCr, " ")) & "."
                Exit Sub
            End If
        End If
    Next uIdx
done:
End Sub

Private Sub FormatAgencyLines(ByVal doc As Document, ByVal c As Cell, ByVal caps As Collection, ByVal hasLines As Boolean)
    Dim n As Long, i As Long, s As String, isAgency As Boolean
    Dim parentParts As Collection, agencyParts As Collection
    Dim p As Paragraph, nx As Paragraph, np As Paragraph, nxText As String, nLight As Long

    If Not mAgencyBelow And Not mAgencyAbove Then nLight = LightParentLines(doc, caps)
    n = caps.Count
    Set parentParts = SplitLines(GetUnit(mBlock, "CAPTREN"))
    Set agencyParts = SplitLines(GetUnit(mBlock, "COQUAN"))
    If Not mJoinedPar Is Nothing Then
        ' vua tach dong go lien theo mot don vi: dung dung cap tren / ten co quan cua don vi do
        Set parentParts = mJoinedPar
        Set agencyParts = mJoinedAg
    ElseIf Not mAgencyBelow And Not mAgencyAbove Then
        AddParentFromConfig doc, caps, parentParts, agencyParts
    End If
    If caps.Count <> n Then nLight = 0          ' vua them dong cap tren theo Cai dat
    n = caps.Count

    ' Dong dau la co quan cap tren (in hoa, dung, khong dam); cac dong sau la co quan ban hanh (dam).
    ' Khong giu dinh dang dam/nhat co san trong van ban vi thuong bi go sai.
    ' Ngoai le: dong 2 bat dau bang XA, PHUONG, HUYEN... la phan tiep theo cua cung mot ten
    ' (VD: UY BAN NHAN DAN / XA ...) nen ca hai dong deu la co quan ban hanh.
    For i = 1 To n
        Set p = caps(i)
        s = PText(p)
        If mAgencyBelow Then
            ' O tren cua ten co quan chia nhieu hang: la cap tren, tru khi o duoi la phan tiep cua cung ten
            ' (UY BAN NHAN DAN / XA ...) hoac dong trung ten co quan cua don vi dang chon.
            isAgency = mBelowCont Or (InParts(s, agencyParts) And Not InParts(s, parentParts))
        ElseIf i = n Then
            ' Dong in hoa cuoi cung luon la co quan ban hanh (in dam), ke ca khi trung "cap tren" cua
            ' don vi dang chon (VD dang chon Ban Xay dung dang ma chuan hoa van ban cua chinh dang uy xa).
            isAgency = True
        ElseIf InParts(s, agencyParts) And InParts(PText(caps(i + 1)), agencyParts) Then
            ' ca dong nay va dong duoi deu thuoc ten don vi dang chon (ten dai go nhieu dong). Chi dong nay trung
            ' (VD dang chon dang uy xa, van ban cua dANG UY XA / VAN PHONG) thi no la cap tren: xet tiep o duoi
            isAgency = True
        ElseIf nLight > 0 Then
            isAgency = (i > nLight)
        ElseIf InParts(s, parentParts) Then
            isAgency = False
        ElseIf i = 1 And n >= 2 And Not mAgencyAbove Then
            isAgency = IsNameContinuation(PText(caps(2)))
        Else
            isAgency = True
        End If
        If isAgency Then
            CheckNote "COQUAN", s
            FmtPara p, Pf.AgencySize, True, False, False, wdAlignParagraphCenter
        Else
            CheckNote "CAPTREN", s
            FmtPara p, Pf.ParentSize, False, False, False, wdAlignParagraphCenter
        End If
    Next i

    ' Dau * (khoi dang) hoac duong ke ngang (khoi Nha nuoc) duoi ten co quan: chi duoi dong cuoi cua ca khoi,
    ' khong dat o o tren khi ten co quan con tiep o o duoi.
    If mAgencyBelow Then Exit Sub
    Set p = caps(n)
    Set nx = p.Next
    nxText = ""
    If Not nx Is Nothing Then
        If nx.Range.Start >= c.Range.End Then
            Set nx = Nothing
        Else
            nxText = PText(nx)
        End If
    End If
    If Pf.isParty Then
        If nx Is Nothing Then
            DropStarBelow doc, c
            Set np = InsertParagraphAfter(doc, p, "*")
            FmtPara np, Pf.AgencySize, False, False, False, wdAlignParagraphCenter
            AddFix U("Th\u00EAm d\u1EA5u * d\u01B0\u1EDBi t\u00EAn c\u01A1 quan ban h\u00E0nh.")
        ElseIf Replace(nxText, " ", "") = "*" Then
            ' o da co "*" o cuoi, o duoi lai mo dau bang "*": bo dau o o duoi
            If nx.Range.End >= c.Range.End - 1 Then DropStarBelow doc, c
        ElseIf Not IsSeparatorLine(nxText) Then
            Set np = InsertParagraphAfter(doc, p, "*")
            FmtPara np, Pf.AgencySize, False, False, False, wdAlignParagraphCenter
            AddFix U("Th\u00EAm d\u1EA5u * d\u01B0\u1EDBi t\u00EAn c\u01A1 quan ban h\u00E0nh.")
        End If
    ElseIf Not hasLines Then
        If nx Is Nothing Then
            Set np = InsertParagraphAfter(doc, p, "")
            FormatRule np, c.width, 0.4
            AddFix U("Th\u00EAm \u0111\u01B0\u1EDDng k\u1EBB ngang d\u01B0\u1EDBi t\u00EAn c\u01A1 quan ban h\u00E0nh.")
        ElseIf IsRuleParagraph(nx) Then
            FormatRule nx, c.width, 0.4
        ElseIf Not IsSeparatorLine(nxText) Then
            Set np = InsertParagraphAfter(doc, p, "")
            FormatRule np, c.width, 0.4
            AddFix U("Th\u00EAm \u0111\u01B0\u1EDDng k\u1EBB ngang d\u01B0\u1EDBi t\u00EAn c\u01A1 quan ban h\u00E0nh.")
        End If
    End If
End Sub

' "So" khoi dang khong co dau hai cham (So 25-BC/dU); khoi Nha nuoc co (So: 25/BC-UBND).
Private Sub FixNumberLine(ByVal doc As Document, ByVal p As Paragraph)
    Dim raw As String, st As Long, i As Long, j As Long, k As Long, hasColon As Boolean
    raw = p.Range.text
    st = p.Range.Start + HiddenLead(p)
    i = LeadOffset(raw)
    j = i + 2
    k = j
    Do While Mid$(raw, k, 1) = " " Or Mid$(raw, k, 1) = vbTab
        k = k + 1
    Loop
    hasColon = (Mid$(raw, k, 1) = ":")
    If Pf.isParty And hasColon Then
        If doc.Range(st + k - 1, st + k).text <> ":" Then Exit Sub   ' vi tri lech (doan co truong): khong sua
        If Mid$(raw, k + 1, 1) = " " Or Mid$(raw, k + 1, 1) = vbTab Then
            doc.Range(st + k - 1, st + k).Delete
        Else
            doc.Range(st + k - 1, st + k).text = " "
        End If
        AddFix U("S\u1ED1, k\u00FD hi\u1EC7u kh\u1ED1i \u0110\u1EA3ng: b\u1ECF d\u1EA5u hai ch\u1EA5m sau ch\u1EEF ""S\u1ED1""."), U("1|SO|th\u1EEBa d\u1EA5u hai ch\u1EA5m sau ch\u1EEF ""S\u1ED1""|Kh\u1ED1i \u0110\u1EA3ng vi\u1EBFt: S\u1ED1 25-BC/\u0110U.")
    ElseIf Not Pf.isParty And Not hasColon Then
        doc.Range(st + j - 1, st + j - 1).text = ":"
        AddFix U("S\u1ED1, k\u00FD hi\u1EC7u kh\u1ED1i Nh\u00E0 n\u01B0\u1EDBc: th\u00EAm d\u1EA5u hai ch\u1EA5m sau ch\u1EEF ""S\u1ED1""."), U("1|SO|thi\u1EBFu d\u1EA5u hai ch\u1EA5m sau ch\u1EEF ""S\u1ED1""|Kh\u1ED1i Nh\u00E0 n\u01B0\u1EDBc vi\u1EBFt: S\u1ED1: 25/BC-UBND.")
    End If

    ' So van ban nho hon 10 phai ghi so 0 phia truoc (HD 05 muc 3.2.2; Nd 30).
    Dim d As Long, digits As String
    raw = p.Range.text
    d = LeadOffset(raw) + 2
    Do While Mid$(raw, d, 1) = " " Or Mid$(raw, d, 1) = ":" Or Mid$(raw, d, 1) = vbTab
        d = d + 1
    Loop
    Do While IsDigitChar(Mid$(raw, d + Len(digits), 1))
        digits = digits & Mid$(raw, d + Len(digits), 1)
    Loop
    If Len(digits) = 1 And digits <> "0" Then
        doc.Range(st + d - 1, st + d - 1).text = "0"
        AddFix U("S\u1ED1 v\u0103n b\u1EA3n nh\u1ECF h\u01A1n 10: th\u00EAm s\u1ED1 0 ph\u00EDa tr\u01B0\u1EDBc."), U("1|SO|s\u1ED1 nh\u1ECF h\u01A1n 10 ch\u01B0a ghi s\u1ED1 0 ph\u00EDa tr\u01B0\u1EDBc|VD: 05, 09.")
    End If
End Sub

' dang: T/M, K/T, T/L. Nha nuoc (Nd 30): TM., KT., TL.
Private Function MapAuthority(ByVal pre As String, ByVal party As Boolean) As String
    pre = UCase$(Trim$(pre))
    If party Then
        Select Case pre
            Case "TM.", "TM": MapAuthority = "T/M"
            Case "KT.", "KT": MapAuthority = "K/T"
            Case "TL.": MapAuthority = "T/L"
        End Select
    Else
        Select Case pre
            Case "T/M": MapAuthority = "TM."
            Case "K/T": MapAuthority = "KT."
            Case "T/L": MapAuthority = "TL."
        End Select
    End If
End Function

Private Sub ApplyLineSpacing(ByVal p As Paragraph)
    If Pf.LineExactly > 0 Then
        p.Format.LineSpacingRule = wdLineSpaceExactly
        p.Format.LineSpacing = Pf.LineExactly
    ElseIf Pf.LineMultiple > 1 Then
        p.Format.LineSpacingRule = wdLineSpaceMultiple
        p.Format.LineSpacing = LinesToPoints(Pf.LineMultiple)
    Else
        p.Format.LineSpacingRule = wdLineSpaceSingle
    End If
End Sub

' Dong can cu ban hanh: "- Can cu ...", "- Theo de nghi ...", "- Xet de nghi ...".
Private Function IsBasisLine(ByVal s As String) As Boolean
    Dim t As String
    t = Trim$(Mid$(s, 2))
    IsBasisLine = StartsText(t, U("C\u0103n c\u1EE9")) Or StartsText(t, U("Theo \u0111\u1EC1 ngh\u1ECB")) Or StartsText(t, U("X\u00E9t \u0111\u1EC1 ngh\u1ECB")) Or _
                  StartsText(t, U("Th\u1EF1c hi\u1EC7n"))
End Function

' Khoang tu dau "Kinh gui:" toi diem dung Tab (noi bat dau ten noi nhan). Tinh theo co chu
' thay vi do tren trang: Word dang hien thi co the tra ve vi tri sai lam cac dong lech nhau.
' Times New Roman: trung binh ~0,45 co chu moi ky tu, cong them 0,25 cm khoang trong sau dau ":".
Private Function KinhGuiHangFixed(ByVal prefixLen As Long) As Single
    KinhGuiHangFixed = prefixLen * Pf.KinhGuiSize * 0.45 + CmToPt(0.25)
End Function

' Dong liet ke "- ..." / "+ ...".
Private Function IsDashItem(ByVal t As String) As Boolean
    Dim c As String
    c = Left$(t, 1)
    IsDashItem = (c = "-" Or c = "+" Or c = ChrW(8211) Or c = ChrW(8226)) And Mid$(t, 2, 1) = " "
End Function

' do rong "- " (gach ngang 0,333 + dau cach 0,25 co chu) de dong tran thang hang voi chu sau dau gach.
Private Function DashWidthFixed() As Single
    DashWidthFixed = Pf.KinhGuiSize * 0.583
End Function

' Sau dau ":" cua "Kinh gui:": bo cac dau cach / tab roi dat dung mot dau Tab (neu con chu phia sau).
Private Sub SetTabAfterPrefix(ByVal doc As Document, ByVal pos As Long)
    Dim n As Long, ch As String
    Do While n < 50
        ch = doc.Range(pos + n, pos + n + 1).text
        If ch <> " " And ch <> vbTab And ch <> ChrW(160) Then Exit Do
        n = n + 1
    Loop
    If ch = vbCr Or ch = "" Then
        If n > 0 Then doc.Range(pos, pos + n).text = ""
    ElseIf n = 1 And doc.Range(pos, pos + 1).text = vbTab Then
        ' da dung
    Else
        doc.Range(pos, pos + n).text = vbTab
    End If
End Sub

' Vi tri that cua "Kinh gui" / "Kinh trinh" (kst) va ngay sau dau ":" (kEnd) trong doan; giu nguyen neu khong tim thay.
Private Sub KinhGuiColonSpan(ByVal p As Paragraph, ByRef kst As Long, ByRef kEnd As Long)
    Dim r As Range, pre As Variant, st As Long, en As Long
    On Error GoTo done
    en = p.Range.End
    If en > p.Range.Start + 60 Then en = p.Range.Start + 60
    For Each pre In Array(U("K\u00EDnh g\u1EEDi"), U("K\u00EDnh tr\u00ECnh"))
        Set r = p.Range.Document.Range(p.Range.Start, en)
        With r.Find
            .ClearFormatting
            .text = CStr(pre)
            .MatchCase = False
            .MatchWildcards = False
            .Forward = True
            .Wrap = wdFindStop
            If .Execute Then
                st = r.Start
                Set r = p.Range.Document.Range(r.End, en)
                With r.Find
                    .ClearFormatting
                    .text = ":"
                    .MatchWildcards = False
                    .Forward = True
                    .Wrap = wdFindStop
                    If .Execute Then
                        If r.Start - st <= Len(pre) + 3 Then kst = st: kEnd = r.End
                    End If
                End With
                Exit Sub
            End If
        End With
    Next pre
done:
End Sub

' "Kinh gui:" dung rieng: noi doan ke tiep (noi nhan dau tien) len cung dong.
Private Sub JoinNextRecipient(ByVal doc As Document, ByVal p As Paragraph)
    Dim nx As Paragraph, pos As Long
    Set nx = p.Next
    If nx Is Nothing Then Exit Sub
    If nx.Range.Information(wdWithInTable) Then Exit Sub
    If Len(PText(nx)) = 0 Or KinhGuiPrefixLength(PText(nx)) > 0 Then Exit Sub
    pos = p.Range.End - 1
    doc.Range(pos, pos + 1).Delete
    If doc.Range(pos, pos + 1).text <> vbCr Then doc.Range(pos, pos).InsertAfter " "
End Sub

' Bo dau cach, tab o dau doan.
Private Sub TrimLeadingBlanks(ByVal doc As Document, ByVal p As Paragraph)
    Dim s As String, n As Long, st As Long
    s = p.Range.text
    Do While n < Len(s)
        Select Case Mid$(s, n + 1, 1)
            Case " ", vbTab, ChrW(160): n = n + 1
            Case Else: Exit Do
        End Select
    Loop
    If n = 0 Then Exit Sub
    st = p.Range.Start + HiddenLead(p)      ' hinh ve neo o dau doan: khong xoa nham hinh
    doc.Range(st, st + n).text = ""
End Sub

' Tra ve do dai "Kinh gui:" / "Kinh trinh:" (gom dau hai cham neu co), 0 neu khong phai.
Private Function KinhGuiPrefixLength(ByVal s As String) As Long
    Dim pre As Variant
    For Each pre In Array(U("K\u00EDnh g\u1EEDi"), U("K\u00EDnh tr\u00ECnh"))
        If StartsText(s, CStr(pre)) Then
            ' chi nhan khi co dau ":" ngay sau (tranh cau "Kinh trinh ... xem xet, quyet dinh.")
            If Mid$(s, Len(pre) + 1, 1) = ":" Then
                KinhGuiPrefixLength = Len(pre) + 1
            ElseIf Mid$(s, Len(pre) + 1, 2) = " :" Then
                KinhGuiPrefixLength = Len(pre) + 2
            End If
            Exit Function
        End If
    Next pre
End Function

' Ngay duoi 10 va thang 1, 2 ghi them so 0 phia truoc.
Private Sub FixDateLine(ByVal doc As Document, ByVal p As Paragraph)
    Dim changed As Boolean, raw As String, k As Long
    ' "Kon Plong,ngay" -> "Kon Plong, ngay"
    raw = p.Range.text
    k = InStr(1, raw, ",")
    If k > 0 And k < Len(raw) Then
        If Mid$(raw, k + 1, 1) <> " " Then
            k = p.Range.Start + HiddenLead(p) + k
            doc.Range(k, k).InsertAfter " "
            AddFix U("Ng\u00E0y th\u00E1ng: th\u00EAm d\u1EA5u c\u00E1ch sau d\u1EA5u ph\u1EA9y."), U("2|NGAY|thi\u1EBFu d\u1EA5u c\u00E1ch sau d\u1EA5u ph\u1EA9y|VD: Ia Ly, ng\u00E0y 05 th\u00E1ng 02 n\u0103m 2026.")
        End If
    End If
    If PadNumberAfter(doc, p, U("th\u00E1ng "), True) Then changed = True
    If PadNumberAfter(doc, p, U("ng\u00E0y "), False) Then changed = True
    If changed Then AddFix U("Ng\u00E0y th\u00E1ng: th\u00EAm s\u1ED1 0 tr\u01B0\u1EDBc ng\u00E0y d\u01B0\u1EDBi 10 v\u00E0 th\u00E1ng 1, 2."), _
        U("1|NGAY|ng\u00E0y d\u01B0\u1EDBi 10, th\u00E1ng 1, 2 ch\u01B0a ghi s\u1ED1 0 ph\u00EDa tr\u01B0\u1EDBc|VD: Ia Ly, ng\u00E0y 05 th\u00E1ng 02 n\u0103m 2026.")
    If CloseDateGaps(doc, p) Then AddFix U("Ng\u00E0y th\u00E1ng: b\u1ECF d\u1EA5u c\u00E1ch th\u1EEBa c\u1EA1nh s\u1ED1 ng\u00E0y, th\u00E1ng, n\u0103m."), _
        U("2|NGAY|th\u1EEBa d\u1EA5u c\u00E1ch c\u1EA1nh s\u1ED1 ng\u00E0y, th\u00E1ng, n\u0103m|VD: Ia Ly, ng\u00E0y 05 th\u00E1ng 02 n\u0103m 2026.")
End Sub

' Dau cach thua canh con so da dien ("ngay 11  thang 02", van ban that 24/12/2026): de lai mot dau cach. Cho trong cho dien
' ("ngay      thang") nam giua hai chu: giu nguyen.
Private Function CloseDateGaps(ByVal doc As Document, ByVal p As Paragraph) As Boolean
    Dim raw As String, k As Long, i As Long, j As Long, st As Long, nx As String, r As Range
    raw = Replace(p.Range.text, ChrW(160), " ")
    k = InStr(1, raw, ",")
    If k = 0 Then k = 1
    k = InStr(k, LCase$(raw), U("ng\u00E0y "), vbBinaryCompare)
    If k = 0 Then Exit Function
    st = p.Range.Start + HiddenLead(p)
    i = Len(raw)
    Do While i > k
        If Mid$(raw, i, 1) = " " Then
            j = i                                           ' chuoi dau cach tu chu thu j toi i
            Do While Mid$(raw, j - 1, 1) = " "
                j = j - 1
            Loop
            nx = Mid$(raw, i + 1, 1)
            If i > j And (IsDigitChar(nx) Or (IsDigitChar(Mid$(raw, j - 1, 1)) And Len(PlainLetter(nx)) > 0)) Then
                Set r = doc.Range(st + j, st + i)
                If Len(r.text) = i - j And Len(Trim$(Replace(r.text, ChrW(160), " "))) = 0 Then r.text = "": CloseDateGaps = True
            End If
            i = j
        End If
        i = i - 1
    Loop
End Function

Private Function PadNumberAfter(ByVal doc As Document, ByVal p As Paragraph, ByVal word As String, _
                                ByVal monthRule As Boolean) As Boolean
    Dim raw As String, low As String, k As Long, d As Long, startComma As Long, digits As String
    raw = p.Range.text
    low = LCase$(raw)
    startComma = InStr(1, raw, ",")
    If startComma = 0 Then startComma = 1
    k = InStr(startComma, low, LCase$(word), vbBinaryCompare)
    If k = 0 Then Exit Function
    d = k + Len(word)
    Do While Mid$(raw, d, 1) = " "
        d = d + 1
    Loop
    Do While IsDigitChar(Mid$(raw, d + Len(digits), 1))
        digits = digits & Mid$(raw, d + Len(digits), 1)
    Loop
    If Len(digits) <> 1 Then Exit Function
    If digits = "0" Then Exit Function
    If monthRule And digits <> "1" And digits <> "2" Then Exit Function
    d = p.Range.Start + HiddenLead(p) + d - 1
    doc.Range(d, d).text = "0"
    PadNumberAfter = True
End Function

' ============================================================ Noi dung

Private Sub FormatBody(ByVal doc As Document, ByVal header As Table, ByVal sign As Table)
    Dim hS As Long, hE As Long, sS As Long, sE As Long
    Dim p As Paragraph, s As String, st As Long, idx As Long
    Dim seenTitle As Boolean, expectExtract As Boolean, extractCount As Long, forcedExtract As Long
    Dim inRecipients As Boolean, afterKinhGui As Boolean, isDecision As Boolean, inSign As Boolean
    Dim lastExtract As Paragraph, strayStars As New Collection, sv As Variant, kgHang As Single
    Dim lastRecipient As String
    Dim tS As Long, tE As Long
    ' Dong trong nguoi soan go giua bang tieu de va ten loai: bo, khoang cach da co gian doan tren ten loai
    Dim preTitleBlanks As New Collection, dropBlanks As Boolean
    ' Dong trong go giua trich yeu va dau ngan cach co san ("-----", doan ke vien): bo, khong them dau ngan cach thu hai
    Dim sepBlanks As New Collection
    Dim attachPending As Boolean, inAttach As Boolean, noteOpen As Boolean
    ' formDoc: bieu mau (ban ke khai, phieu, don); noExtract: duoi ten loai cua bieu mau moi chi co ghi chu trong ngoac;
    ' headSeen: da qua mot ten in hoa dai can giua ("BANG PHAN CONG TRUC TET...") khong co trong danh sach ten loai
    Dim formDoc As Boolean, noExtract As Boolean, headSeen As Boolean, isTitle As Boolean

    hS = -1: hE = -1: sS = -1: sE = -1
    If Not header Is Nothing Then hS = header.Range.Start: hE = header.Range.End
    If Not sign Is Nothing Then sS = sign.Range.Start: sE = sign.Range.End
    seenTitle = (Len(mTitle) > 0)   ' ten loai nam trong bang tieu de
    TocBounds doc, tS, tE
    Dim dEnd As Long
    dEnd = doc.Content.End
    If dEnd < 1 Then dEnd = 1

    For Each p In doc.Paragraphs
        st = p.Range.Start
        ProgSub st / dEnd
        ' Dong nam tren bang tieu de ("PHU LUC 3", "Mau so 01"...): giu nguyen, khong phai ten loai
        If st < hS Then GoTo NextP
        If mHeaderOnly Then
            ' Kho ngang: dung khi het ten loai / trich yeu
            If seenTitle And Not expectExtract And st >= hE Then mHeaderEnd = st: Exit For
            If idx > 12 Then Exit For
        End If
        If st >= hS And st < hE Then GoTo NextP
        If st >= sS And st < sE Then GoTo NextP
        If InKeptTail(st) Then GoTo NextP
        If p.Range.Information(wdWithInTable) Then
            ' bang tieu de cua van ban kem theo (Phuong an, Quy che... sau chu ky): nhan lai ten loai, trich yeu
            If sE >= 0 And st >= sE And Not attachPending Then
                If IsAttachHeaderStart(p) Then attachPending = True
            End If
            GoTo NextP
        End If
        If st >= tS And st < tE Then GoTo NextP   ' muc luc
        If attachPending Then
            attachPending = False: inAttach = True
            seenTitle = False: expectExtract = False: extractCount = 0: idx = 0: noteOpen = False: headSeen = False
            Set lastExtract = Nothing
        End If

        s = PText(p)
        If Len(s) = 0 Then
            If IsRuleParagraph(p) Then
                If expectExtract Then
                    expectExtract = False
                    Set lastExtract = Nothing
                End If
                GoTo NextP
            End If
            If Not seenTitle And Not inAttach And Not header Is Nothing And st >= hE Then
                If Not HoldsDrawing(p.Range) Then preTitleBlanks.Add p      ' co anh, khung chu neo vao: xoa dong la mat hinh
            End If
            If expectExtract And extractCount > 0 And extractCount >= forcedExtract Then
                If SeparatorAhead(p) Then
                    If Not HoldsDrawing(p.Range) And InStr(p.Range.text, Chr(12)) = 0 Then sepBlanks.Add p
                Else
                    If Not noExtract Then QueueRule doc, lastExtract
                    expectExtract = False
                    Set lastExtract = Nothing
                End If
            End If
            If mHeaderOnly Then GoTo NextP
            If IsHeldBlank(p) Then GoTo NextP       ' dong trong chua cho cho hinh ve: giu nguyen chieu cao
            If p.Range.InlineShapes.Count = 0 Then
                ' dong trong nho (co 6-8, nguoi soan co y dung de gian it) thi giu; chi dua dong trong to ve co noi dung
                If p.Range.Font.size > Pf.BodySize Or p.Range.Font.size < 1 Then p.Range.Font.size = Pf.BodySize
                SetLayout p, p.Format.Alignment, 0, 0, 0
            End If
            GoTo NextP
        End If
        If Len(s) > 1 And InStr(s, Chr(14)) > 0 Then s = Trim$(Replace(s, Chr(14), ""))      ' ngat cot dinh dau dong "T/M ..."
        idx = idx + 1

        ' --- Phan dau khong dung bang
        '     ("PHU LUC" + ten phu luc + "-----" o dau tep: la ten loai, khong phai phan dau)
        If Not seenTitle And header Is Nothing And IsLooseHeaderLine(s) _
           And Not (StartsText(s, U("PH\u1EE4 L\u1EE4C")) And IsTitleBySeparator(p, s)) Then
            CheckNote LooseComp(s), s
            FormatLooseHeaderLine doc, p, s
            GoTo NextP
        End If

        ' --- Dau "DU THAO", "MAT", "KHAN", "HOA TOC"... phia tren ten loai: giu nguyen, khong nhan la ten loai
        If Not seenTitle And IsDocMark(s) Then
            CheckNote "DAU", s
            If Not mHeaderOnly And Not IsSoftMark(s) Then p.Range.Font.bold = True
            GoTo NextP
        End If

        ' --- Ten loai van ban
        isTitle = False
        If Not seenTitle And idx <= 12 Then
            isTitle = IsTitleCandidate(s, header Is Nothing Or headSeen) Or IsTitleBySeparator(p, s)
            ' van ban ngan: "NGUOI LAP BANG" o phan ky (day sang phai) cung nam trong 12 dong dau, khong phai ten loai
            If isTitle Then If Not IsKnownTitle(s) Then If IsPushedRight(p, s) Then isTitle = False
            If Not isTitle And Len(s) > 25 Then
                If IsAllCaps(s) And p.Format.Alignment = wdAlignParagraphCenter Then
                    headSeen = True
                    If Not inAttach And Len(mHeadName) = 0 Then mHeadName = UCase$(s)
                End If
            End If
        End If
        If isTitle Then
            CheckNote "TENLOAI", s
            FmtPara p, Pf.TitleSize, True, False, False, wdAlignParagraphCenter
            p.Format.SpaceBefore = 12
            seenTitle = True
            expectExtract = True
            extractCount = 0
            If Not inAttach Then mTitle = UCase$(s)     ' ten loai cua van ban chinh (bao cao cuoi)
            mTitleStart = st
            isDecision = StartsText(s, U("QUY\u1EBET \u0110\u1ECANH")) Or StartsText(s, U("NGH\u1ECA QUY\u1EBET"))
            formDoc = IsFormTitle(s)
            noExtract = formDoc
            forcedExtract = LinesBeforeSeparator(p)
            If Not inAttach Then dropBlanks = (preTitleBlanks.Count > 0)
            GoTo NextP
        End If
        ' gap chu khac truoc ten loai (cong van...): dong trong phia tren khong thuoc truong hop nay
        If Not seenTitle And Not inAttach And preTitleBlanks.Count > 0 Then Set preTitleBlanks = New Collection

        ' --- Trich yeu: moi dong giua ten loai va "-----" (hoac duong ke) deu in dam;
        '     neu khong co dau ngan cach thi nhan 1-2 dong ngay duoi ten loai.
        If expectExtract Then
            If Trim$(s) = "*" And extractCount = 0 Then
                strayStars.Add p   ' dau * thua ngay duoi ten loai van ban
                GoTo NextP
            End If
            ' ghi chu trong ngoac bi ngat nhieu dong: "(Kem theo To trinh so ... nam 2026" / "cua Uy ban nhan dan xa)"
            If noteOpen Or (extractCount >= 1 And Left$(s, 1) = "(" And InStr(s, ")") = 0 And Len(s) <= 220) Then
                CheckNote "GHICHU", s
                FmtPara p, Pf.ExtractSize, (p.Range.Font.bold = True), True, False, wdAlignParagraphCenter
                noteOpen = (InStr(s, ")") = 0) And (extractCount < 6)
                extractCount = extractCount + 1
                Set lastExtract = p
                GoTo NextP
            End If
            If IsSeparatorLine(s) Then
                FmtPara p, Pf.BodySize, False, False, False, wdAlignParagraphCenter
                expectExtract = False
                Set lastExtract = Nothing
                GoTo NextP
            End If
            If extractCount < forcedExtract Then
                CheckNote IIf(Left$(s, 1) = "(" And Right$(s, 1) = ")", "GHICHU", "TRICHYEU"), s
                If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then
                    ' dong ghi chu trong ngoac duoi ten loai: nghieng, khong dam, can giua
                    FmtPara p, Pf.ExtractSize, False, True, False, wdAlignParagraphCenter
                Else
                    FmtPara p, Pf.ExtractSize, True, False, False, wdAlignParagraphCenter
                    noExtract = False
                End If
                extractCount = extractCount + 1
                Set lastExtract = p
                GoTo NextP
            End If
            ' trich yeu xuong dong bang Enter (moi dong mot doan, in dam / can giua nhu dong tren, bat dau bang chu
            ' thuong noi cau dong tren): nhan tiep toi 6 dong (truoc day dong 3 tro di bi coi la noi dung)
            If extractCount >= 1 And extractCount < 6 And forcedExtract = 0 Then
                If IsExtractContinuation(p, s, lastExtract) Then
                    CheckNote "TRICHYEU", s
                    FmtPara p, Pf.ExtractSize, True, False, False, wdAlignParagraphCenter
                    noExtract = False
                    extractCount = extractCount + 1
                    Set lastExtract = p
                    GoTo NextP
                End If
            End If
            ' trich yeu dai (Nghi quyet...): dong dau ngay duoi ten loai, ban goc in dam hoac can giua -> nhan toi 400 ky tu
            If extractCount < 2 And forcedExtract = 0 And (IsExtractCandidate(s) Or (extractCount = 0 And LongExtractLook(p) And IsExtractCandidate(s, 400)) _
               Or (extractCount = 0 And StartsText(s, U("Th\u1EF1c hi\u1EC7n")) And StrongExtractLook(p) And IsExtractCandidate(Mid$(s, 10), 400))) Then
                If (extractCount = 0 Or SecondExtractOk(p, s)) And Not (formDoc And IsFieldLine(p, s)) Then
                    CheckNote IIf(Left$(s, 1) = "(" And Right$(s, 1) = ")", "GHICHU", "TRICHYEU"), s
                    If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then
                        ' dong ghi chu trong ngoac ("(Tu ngay ... den ngay ...)"): nghieng, giu dam nhu ban goc
                        FmtPara p, Pf.ExtractSize, (p.Range.Font.bold = True), True, False, wdAlignParagraphCenter
                    Else
                        FmtPara p, Pf.ExtractSize, True, False, False, wdAlignParagraphCenter
                        noExtract = False
                    End If
                    extractCount = extractCount + 1
                    Set lastExtract = p
                    GoTo NextP
                End If
            End If
            If extractCount > 0 And Not noExtract Then QueueRule doc, lastExtract
            expectExtract = False
            Set lastExtract = Nothing
        End If
        ' Kho ngang: phan con lai la noi dung -> khong dung toi
        If mHeaderOnly Then
            If seenTitle Then mHeaderEnd = st: Exit For
            GoTo NextP
        End If

        ' --- Kinh gui (cong van) / Kinh trinh (to trinh): "Kinh gui:" co 14 (khoi dang: nghieng), cach le trai 5 cm;
        '     phan sau dau ":" co 14, chu thuong; cac dong tiep theo thang hang voi chu sau dau ":".
        If KinhGuiPrefixLength(s) > 0 Then
            Dim kr As Range, kst As Long, kEnd As Long, dashW As Single, kgOrigLeft As Single
            CheckNote "KINHGUI", s
            kgOrigLeft = p.Format.leftIndent
            TrimLeadingBlanks doc, p         ' Tab / dau cach go o dau de day "Kinh gui" sang phai
            ' "Kinh gui:" mot minh mot dong: keo noi nhan dau tien len cung dong
            If Len(PText(p)) <= KinhGuiPrefixLength(PText(p)) + 1 Then JoinNextRecipient doc, p
            s = PText(p)
            With p.Range.Font
                .size = Pf.KinhGuiSize
                .Italic = False
                .bold = False
                .Underline = wdUnderlineNone
            End With
            kst = p.Range.Start + LeadOffset(p.Range.text) - 1
            kEnd = kst + KinhGuiPrefixLength(s)
            ' Hinh ve neo vao doan chiem mot vi tri an: vi tri tinh theo chuoi chu bi lech -> tim thang dau ":"
            KinhGuiColonSpan p, kst, kEnd
            Set kr = p.Range.Duplicate
            kr.SetRange kst, kEnd
            kr.Font.Italic = Pf.KinhGuiItalic
            ' Sau dau ":" la mot dau Tab toi diem dung co dinh -> moi dong noi nhan thang hang,
            ' khong phu thuoc viec do vi tri chu (Word dang hien thi co the do sai).
            SetTabAfterPrefix doc, kEnd
            kgHang = KinhGuiHangFixed(KinhGuiPrefixLength(s))
            dashW = 0
            If IsDashItem(Trim$(Mid$(PText(p), KinhGuiPrefixLength(s) + 1))) Then dashW = DashWidthFixed()
            SetLayout p, wdAlignParagraphLeft, -(kgHang + dashW), CmToPt(KINHGUI_LEFT_CM) + kgHang + dashW, Pf.SpaceBefore
            With p.Format.TabStops
                .ClearAll
                .Add Position:=CmToPt(KINHGUI_LEFT_CM) + kgHang, Alignment:=wdAlignTabLeft
            End With
            ApplyLineSpacing p
            ' mot noi nhan, rot vai chu xuong dong 2 ("... lan thu" / "5."): lui le trai cho vua mot dong
            If Not IsDashItem(Trim$(Mid$(PText(p), KinhGuiPrefixLength(s) + 1))) And InStr(";,", Right$(PText(p), 1)) = 0 Then
                If Not NextIsDashItem(p) Then FitKinhGuiOneLine p, kgHang, kgOrigLeft
            End If
            afterKinhGui = True
            lastRecipient = PText(p)
            GoTo NextP
        End If
        If afterKinhGui Then
            ' Noi nhan tiep theo: dong bat dau bang "-", "+" hoac dong truoc con do (ket thuc bang ";" ",")
            If (IsDashItem(s) Or InStr(";,", Right$(lastRecipient, 1)) > 0) And Not IsBasisLine(s) _
               And Len(s) <= 200 And KinhGuiPrefixLength(s) = 0 Then
                CheckNote "KGDONG", s
                TrimLeadingBlanks doc, p
                s = PText(p)
                With p.Range.Font
                    .size = Pf.KinhGuiSize
                    .Italic = False
                    .bold = False
                End With
                dashW = 0
                If IsDashItem(s) Then dashW = DashWidthFixed()
                SetLayout p, wdAlignParagraphLeft, -dashW, CmToPt(KINHGUI_LEFT_CM) + kgHang + dashW, 0
                p.Format.TabStops.ClearAll
                ApplyLineSpacing p
                lastRecipient = s
                GoTo NextP
            End If
            afterKinhGui = False
        End If
        ' --- Noi nhan / chu ky khong dat trong bang
        If IsRecvLabel(s) Then
            CheckNote "NNNHAN", s
            FormatRecipientLabel p
            p.Format.SpaceBefore = 12
            inRecipients = True
            GoTo NextP
        End If
        If inRecipients Then
            If Left$(s, 1) = "-" Or Left$(s, 1) = "+" Then
                CheckNote "NNDONG", s
                FmtPara p, Pf.RecvListSize, False, False, False, wdAlignParagraphLeft
                GoTo NextP
            End If
            inRecipients = False
        End If
        If seenTitle Or idx > 3 Then
            If IsAuthorityLine(s) Then
                CheckNote "QUYENHAN", s
                FixAuthority doc, p
                p.Range.Font.size = Pf.SignSize
                p.Range.Font.bold = True
                inSign = True
                mLooseSign = True
                GoTo NextP
            End If
        End If
        If inSign Then
            If Len(s) <= 60 Then
                CheckNote IIf(IsSignNote(s), "KYGHICHU", IIf(IsAllCaps(s), "CHUCVU", "HOTEN")), s
                p.Range.Font.size = Pf.SignSize
                If IsSignNote(s) Then
                    p.Range.Font.bold = False
                    p.Range.Font.Italic = True
                Else
                    p.Range.Font.bold = (Pf.PositionBold Or Not IsAllCaps(s))       ' chuc vu | ho ten
                    If Not gCheckOnly And IsPersonName(s) Then KeepLooseSigner p
                End If
                GoTo NextP
            End If
            inSign = False
        End If

        FormatBodyPara doc, p, s, isDecision
NextP:
    Next p
    If expectExtract And extractCount > 0 And Not noExtract Then QueueRule doc, lastExtract
    For Each sv In strayStars
        sv.Range.Delete
        AddFix U("B\u1ECF d\u1EA5u * th\u1EEBa d\u01B0\u1EDBi t\u00EAn lo\u1EA1i v\u0103n b\u1EA3n."), U("1|TENLOAI|th\u1EEBa d\u1EA5u * b\u00EAn d\u01B0\u1EDBi|D\u01B0\u1EDBi t\u00EAn lo\u1EA1i l\u00E0 tr\u00EDch y\u1EBFu, kh\u00F4ng c\u00F3 d\u1EA5u *.")
    Next sv
    Dim nb As Long
    If sepBlanks.Count > 0 Then
        For nb = sepBlanks.Count To 1 Step -1
            sepBlanks(nb).Range.Delete
        Next nb
        AddFix U("B\u1ECF ") & sepBlanks.Count & U(" d\u00F2ng tr\u1ED1ng gi\u1EEFa tr\u00EDch y\u1EBFu v\u00E0 d\u1EA5u ng\u0103n c\u00E1ch b\u00EAn d\u01B0\u1EDBi.")
    End If
    If dropBlanks Then
        For nb = preTitleBlanks.Count To 1 Step -1
            preTitleBlanks(nb).Range.Delete
        Next nb
        AddFix U("B\u1ECF ") & preTitleBlanks.Count & U(" d\u00F2ng tr\u1ED1ng gi\u1EEFa ph\u1EA7n \u0111\u1EA7u v\u00E0 t\u00EAn lo\u1EA1i v\u0103n b\u1EA3n (kho\u1EA3ng c\u00E1ch \u0111\u00E3 c\u00F3 s\u1EB5n ph\u00EDa tr\u00EAn t\u00EAn lo\u1EA1i).")
    End If
End Sub

Private Function IsLooseHeaderLine(ByVal s As String) As Boolean
    If IsKnownTitle(s) Then Exit Function
    If IsRomanHeading(s) Or (IsDigitChar(Left$(s, 1)) And IsListMarkerStart(s)) Then Exit Function    ' "I. dAC dIEM", "1. NOI DUNG"
    IsLooseHeaderLine = IsMottoLine(s) Or IsQuocHieu(s) Or IsTieuNgu(s) Or IsNumberLine(s) Or _
                        IsDateLine(s) Or IsVvLine(s) Or IsSeparatorLine(s) Or IsAllCaps(s)
End Function

' Ma thanh phan (nut "Chi kiem tra") cua mot dong phan dau go ngoai bang.
Private Function LooseComp(ByVal s As String) As String
    LooseComp = "PHANDAU"
    If IsMottoLine(s) Then
        LooseComp = "TIEUDE"
    ElseIf IsQuocHieu(s) Then
        LooseComp = "QUOCHIEU"
    ElseIf IsTieuNgu(s) Then
        LooseComp = "TIEUNGU"
    ElseIf IsNumberLine(s) Then
        LooseComp = "SO"
    ElseIf IsDateLine(s) Then
        LooseComp = "NGAY"
    ElseIf IsVvLine(s) Then
        LooseComp = "VV"
    End If
End Function

Private Sub FormatLooseHeaderLine(ByVal doc As Document, ByVal p As Paragraph, ByVal s As String)
    If IsMottoLine(s) Then
        p.Range.Font.size = Pf.MottoSize: p.Range.Font.bold = True
    ElseIf IsQuocHieu(s) Then
        MakeUpper p
        p.Range.Font.size = Pf.MottoSize: p.Range.Font.bold = True
    ElseIf IsTieuNgu(s) Then
        FixSubMotto doc, p
        p.Range.Font.size = Pf.SubMottoSize: p.Range.Font.bold = True
    ElseIf IsNumberLine(s) Then
        FixNumberLine doc, p
        mNumberText = PText(p)
        p.Range.Font.size = Pf.NumberSize
    ElseIf IsDateLine(s) Then
        FixDateLine doc, p
        p.Range.Font.size = Pf.DateSize: p.Range.Font.Italic = True
        mHasDate = True
    ElseIf IsVvLine(s) Then
        p.Range.Font.size = Pf.VvSize: p.Range.Font.Italic = Pf.VvItalic
        mHasVv = True
    Else
        p.Range.Font.size = Pf.AgencySize
    End If
    p.Format.FirstLineIndent = 0
    p.Format.SpaceBefore = 0
    p.Format.SpaceAfter = 0
    If Not gCheckOnly Then Set mKeepHead = doc.Range(0, p.Range.End)
End Sub

' Dau ghi chu tren van ban: "DU THAO", "DU THAO LAN 2", "(Du thao)", do mat, do khan.
' Dau viet thuong trong ngoac: "(Du thao)", "(du thao lan 2)" -> giu in nghieng
Private Function IsSoftMark(ByVal s As String) As Boolean
    Dim t As String
    t = Trim$(s)
    IsSoftMark = (Left$(t, 1) = "(" And Not IsAllCaps(t))
End Function

Private Function IsDocMark(ByVal s As String) As Boolean
    Dim t As String, w As Variant
    t = Replace(Replace(s, "(", ""), ")", "")
    t = Replace(Replace(Replace(Replace(t, ChrW(8220), ""), ChrW(8221), ""), Chr(34), ""), "'", "")   ' ?DU THAO?, "DU THAO"
    t = UCase$(Trim$(t))
    If Len(t) = 0 Or Len(t) > 25 Then Exit Function
    If StartsText(t, U("D\u1EF0 TH\u1EA2O")) Then IsDocMark = True: Exit Function
    For Each w In Array(U("M\u1EACT"), U("T\u1ED0I M\u1EACT"), U("TUY\u1EC6T M\u1EACT"), U("KH\u1EA8N"), U("TH\u01AF\u1EE2NG KH\u1EA8N"), U("H\u1ECEA T\u1ED0C"), U("HO\u1EA2 T\u1ED0C"), U("H\u1ECEA T\u1ED0C H\u1EB8N GI\u1EDC"))
        If t = CStr(w) Then IsDocMark = True: Exit Function
    Next w
End Function

Private Function IsTitleCandidate(ByVal s As String, ByVal requireKnown As Boolean) As Boolean
    If Not IsAllCaps(s) Then Exit Function
    If Len(s) > 80 Then Exit Function
    If IsRomanHeading(s) Or IsMottoLine(s) Or IsQuocHieu(s) Or IsSeparatorLine(s) Then Exit Function
    If AuthorityPrefixLength(s) > 0 Then Exit Function
    If IsDigitChar(Left$(s, 1)) Then Exit Function
    If IsKnownTitle(s) Then
        IsTitleCandidate = True
    ElseIf Not requireKnown Then
        IsTitleCandidate = (Len(s) <= 25)
    End If
End Function

' Dong in hoa chua co trong danh sach ten loai nhung ngay ben duoi (trong vai dong) co "-----" / duong ke
' -> la ten loai van ban; cac dong giua no va "-----" la trich yeu, can giua.
Private Function IsTitleBySeparator(ByVal p As Paragraph, ByVal s As String) As Boolean
    Dim nx As Paragraph
    If Not IsAllCaps(s) Or Len(s) > 120 Then Exit Function
    If IsRomanHeading(s) Or IsMottoLine(s) Or IsQuocHieu(s) Or IsSeparatorLine(s) Then Exit Function
    If AuthorityPrefixLength(s) > 0 Or IsDigitChar(Left$(s, 1)) Then Exit Function
    If LinesBeforeSeparator(p) > 0 Then IsTitleBySeparator = True: Exit Function
    ' "-----" ngay dong ke tiep (trich yeu 0 dong)
    Set nx = p.Next
    If nx Is Nothing Then Exit Function
    IsTitleBySeparator = IsSeparatorLine(PText(nx)) Or IsRuleParagraph(nx) Or HasDrawnLine(nx)
End Function

' dem so doan co chu giua ten loai van ban va dau ngan cach "-----" / duong ke (xet toi da 6 doan).
' Tra ve 0 neu khong thay dau ngan cach. duong ke ve tay o doan trong cung la dau ngan cach, mien la cac dong phia tren no
' deu can giua.
Private Function LinesBeforeSeparator(ByVal titlePara As Paragraph) As Long
    Dim nx As Paragraph, t As String, n As Long, k As Long, centered As Boolean
    centered = True
    Set nx = titlePara.Next
    Do While Not nx Is Nothing And k < 8
        t = PText(nx)
        If IsSeparatorLine(t) Or IsRuleParagraph(nx) Then
            LinesBeforeSeparator = n
            Exit Function
        End If
        If Len(t) > 0 Then
            n = n + 1
            If n > 6 Then Exit Function
            If nx.Format.Alignment <> wdAlignParagraphCenter Or KinhGuiPrefixLength(t) > 0 Then centered = False
        ElseIf centered Then
            If HasDrawnLine(nx) Then LinesBeforeSeparator = n: Exit Function
        End If
        k = k + 1
        Set nx = nx.Next
    Loop
End Function

' Duoi dong trong p (cung lam them vai dong trong nua) da co san "-----" hoac doan ke vien.
Private Function SeparatorAhead(ByVal p As Paragraph) As Boolean
    Dim q As Paragraph, n As Long, t As String
    On Error GoTo done
    Set q = p.Next
    Do While Not q Is Nothing And n < 4
        n = n + 1
        If q.Range.Information(wdWithInTable) Then Exit Function
        t = PText(q)
        If IsSeparatorLine(t) Or IsRuleParagraph(q) Then SeparatorAhead = True: Exit Function
        If Len(t) > 0 Then Exit Function
        Set q = q.Next
    Loop
done:
End Function

Private Function IsExtractCandidate(ByVal s As String, Optional ByVal maxLen As Long = 220) As Boolean
    Dim lastCh As String
    If Len(s) > maxLen Then Exit Function
    If StartsText(s, U("K\u00EDnh g\u1EEDi")) Or StartsText(s, U("C\u0103n c\u1EE9")) Or StartsText(s, U("Th\u1EF1c hi\u1EC7n")) Then Exit Function
    If StartsText(s, "- ") Or Left$(s, 1) = "+" Or IsDigitChar(Left$(s, 1)) Then Exit Function
    If IsRomanHeading(s) Or DieuPrefixLength(s) > 0 Then Exit Function
    If IsAllCaps(s) Then Exit Function
    lastCh = Right$(s, 1)
    If lastCh = "." Or lastCh = ":" Or lastCh = ";" Then Exit Function
    IsExtractCandidate = True
End Function

' Bieu mau: "Ho va ten: ...", "Ngay sinh: ...", "don vi cong tac: ..." ngay duoi ten loai la o de dien, khong phai trich yeu
' (trich yeu that thi nguoi soan can giua, hoac mo dau bang "ve viec").
Private Function IsFieldLine(ByVal p As Paragraph, ByVal s As String) As Boolean
    Dim k As Long
    k = InStr(s, ":")
    If k < 3 Or k > 40 Then Exit Function
    If StartsText(s, U("V\u1EC1 ")) Or StartsText(s, "V/v") Then Exit Function
    IsFieldLine = (p.Format.Alignment <> wdAlignParagraphCenter)
End Function

Private Function LongExtractLook(ByVal p As Paragraph) As Boolean
    On Error Resume Next
    LongExtractLook = (p.Range.Font.bold = True) Or (p.Format.Alignment = wdAlignParagraphCenter)
End Function

' doan dau cua bang tieu de van ban kem theo: 2 o dau co Quoc hieu / "dANG CONG SAN VIET NAM"
Private Function IsAttachHeaderStart(ByVal p As Paragraph) As Boolean
    Dim t As Table, s As String
    On Error GoTo done
    Set t = p.Range.Tables(1)
    If t.NestingLevel <> 1 Or p.Range.Start <> t.Range.Start Then Exit Function
    s = t.Range.Cells(1).Range.text
    If t.Range.Cells.Count >= 2 Then s = s & " " & t.Range.Cells(2).Range.text
    s = CleanText(s)
    IsAttachHeaderStart = IsQuocHieu(s) Or IsMottoLine(s)
done:
End Function

Private Function IsExtractContinuation(ByVal p As Paragraph, ByVal s As String, ByVal prev As Paragraph) As Boolean
    Dim t As String, ch As String
    If prev Is Nothing Then Exit Function
    If Len(s) > 220 Or KinhGuiPrefixLength(s) > 0 Then Exit Function
    If IsListMarkerStart(s) Then Exit Function                            ' "1. ...", "a) ..." la de muc noi dung
    ch = Left$(s, 1)
    ' chu thuong dau dong, hoac chu so noi cau dong tren ("... Ket luan so" / "04/5/2025 cua Bo Chinh tri")
    If (ch = LCase$(ch) And ch <> UCase$(ch)) Or IsDigitChar(ch) Then Else Exit Function
    t = PText(prev)
    If Len(t) = 0 Then Exit Function
    If InStr(".:;!?", Right$(t, 1)) > 0 Then Exit Function               ' dong tren da het cau
    IsExtractContinuation = LongExtractLook(p)                            ' ban goc in dam hoac can giua
End Function

' Dong mo dau bang so / chu thu tu cua de muc: "1.", "1)", "1/ ", "1.1.", "a)", "b." (khong phai ngay "04/5/2025", nam "2026 - 2030").
Private Function IsListMarkerStart(ByVal s As String) As Boolean
    Dim i As Long, c2 As String
    i = 1
    Do While i <= Len(s)
        If Not IsDigitChar(Mid$(s, i, 1)) Then Exit Do
        i = i + 1
    Loop
    If i = 1 Then
        c2 = Mid$(s, 2, 1)
        IsListMarkerStart = (c2 = ")" Or c2 = ".")
        Exit Function
    End If
    c2 = Mid$(s, i, 1)
    If c2 = "." Or c2 = ")" Then
        IsListMarkerStart = True
    ElseIf c2 = "/" Then
        If i < Len(s) Then IsListMarkerStart = Not IsDigitChar(Mid$(s, i + 1, 1))
    End If
End Function

Private Function NextIsDashItem(ByVal p As Paragraph) As Boolean
    Dim nx As Paragraph
    On Error Resume Next
    Set nx = p.Next
    If nx Is Nothing Then Exit Function
    NextIsDashItem = IsDashItem(PText(nx))
End Function

' "Kinh gui: <mot noi nhan>" cach le 5 cm bi rot mot vai chu xuong dong: lui dan le trai (toi 2 cm) cho vua mot dong.
Private Sub FitKinhGuiOneLine(ByVal p As Paragraph, ByVal hang As Single, ByVal origLeft As Single)
    Dim cm As Single, lf As Single
    On Error GoTo done
    If LinesOf(p) <> 2 Then Exit Sub
    For cm = KINHGUI_LEFT_CM - 0.5 To 1.99 Step -0.5
        lf = CmToPt(cm) + hang
        p.Format.leftIndent = lf
        p.Format.FirstLineIndent = -hang
        p.Format.TabStops.ClearAll
        p.Format.TabStops.Add Position:=lf, Alignment:=wdAlignTabLeft
        If LinesOf(p) = 1 Then
            If Abs(origLeft - lf) > 1 Then AddFix U("K\u00EDnh g\u1EEDi m\u1ED9t n\u01A1i nh\u1EADn: l\u00F9i l\u1EC1 tr\u00E1i \u0111\u1EC3 n\u1EB1m g\u1ECDn tr\u00EAn m\u1ED9t d\u00F2ng.")
            Exit Sub
        End If
    Next cm
    lf = CmToPt(KINHGUI_LEFT_CM) + hang
    p.Format.leftIndent = lf
    p.Format.FirstLineIndent = -hang
    p.Format.TabStops.ClearAll
    p.Format.TabStops.Add Position:=lf, Alignment:=wdAlignTabLeft
done:
End Sub

' trich yeu bat dau bang "Thuc hien..." (Ke hoach): chi nhan khi ban goc vua dam vua can giua
Private Function StrongExtractLook(ByVal p As Paragraph) As Boolean
    On Error Resume Next
    StrongExtractLook = (p.Range.Font.bold = True) And (p.Format.Alignment = wdAlignParagraphCenter)
End Function

Private Function SecondExtractOk(ByVal p As Paragraph, ByVal s As String) As Boolean
    Dim nx As Paragraph, t As String
    If Len(s) > 150 Then Exit Function
    Set nx = p.Next
    If nx Is Nothing Then Exit Function
    t = PText(nx)
    SecondExtractOk = (Len(t) = 0 Or IsSeparatorLine(t) Or StartsText(t, U("K\u00EDnh g\u1EEDi")) Or IsAllCaps(t))
End Function

Private Sub QueueRule(ByVal doc As Document, ByVal p As Paragraph)
    If p Is Nothing Then Exit Sub
    If mTitleStart >= 0 Then
        If HasLineShapes(doc, mTitleStart, p.Range.End + 50) Then Exit Sub
    End If
    mPendingRules.Add p
End Sub

Private Sub ApplyPendingRules(ByVal doc As Document)
    Dim v As Variant, p As Paragraph, np As Paragraph
    For Each v In mPendingRules
        Set p = v
        If Pf.isParty Then
            Set np = InsertParagraphAfter(doc, p, "-----")
            FmtPara np, Pf.BodySize, False, False, False, wdAlignParagraphCenter
            AddFix U("Th\u00EAm d\u1EA5u g\u1EA1ch ngang ""-----"" d\u01B0\u1EDBi tr\u00EDch y\u1EBFu.")
        Else
            Set np = InsertParagraphAfter(doc, p, "")
            FormatRule np, UsableWidth(doc), 0.25
            AddFix U("Th\u00EAm \u0111\u01B0\u1EDDng k\u1EBB ngang d\u01B0\u1EDBi tr\u00EDch y\u1EBFu.")
        End If
    Next v
End Sub

Private Sub FormatBodyPara(ByVal doc As Document, ByVal p As Paragraph, ByVal s As String, ByVal isDecision As Boolean)
    Dim n As Long, r As Range, st As Long, center As Boolean, isCap As Boolean, isSub As Boolean, isName As Boolean, pushed As Boolean
    If gCheckOnly Then Exit Sub             ' phan noi dung: modCheck doc thang o van ban goc

    ' Dong cham de ghi tay: cho bat dau dong, co chu nhu ban goc (thut vao hay to hon la thua vai dau cham xuong dong)
    If IsFillLine(s) Then
        p.Format.SpaceBefore = Pf.SpaceBefore
        p.Format.SpaceAfter = 0
        ApplyLineSpacing p
        Exit Sub
    End If

    center = (p.Format.Alignment = wdAlignParagraphCenter)      ' doc mot lan (van ban 4.000 doan): ba loai dong duoi day deu can giua
    If center Then isCap = IsCaption(p, s)

    ' Chu thich hinh, bang: can giua, co chu nhu ban goc
    If isCap Then
        If p.Range.Font.size > Pf.BodySize Then p.Range.Font.size = Pf.BodySize
        SetLayout p, wdAlignParagraphCenter, 0, 0, Pf.SpaceBefore
        ApplyLineSpacing p
        Exit Sub
    End If
    p.Range.Font.size = Pf.BodySize

    ' "(Ban hanh kem theo Quyet dinh so ...)" duoi ten loai: can giua, in nghieng
    If IsAttachNote(s) Then
        p.Range.Font.bold = False
        p.Range.Font.Italic = True
        SetLayout p, wdAlignParagraphCenter, 0, 0, 0
        ApplyLineSpacing p
        Exit Sub
    End If

    ' Ngay thang, chuc vu, ho ten day sang nua phai trang (cuoi ban ke khai, don), "don vi tinh: dong"; ho ten go duoi bang chu ky:
    ' dung nguyen cho cu. Mot dong thi can trai hay can deu deu nhu nhau; can trai de cac buoc don chu, noi dong khong dung toi.
    pushed = IsPushedRight(p, s)
    If Not pushed And Not center Then If IsPersonName(s) Then pushed = Not SignTableAbove(p) Is Nothing
    If pushed Then
        If p.Format.Alignment = wdAlignParagraphJustify Then p.Format.Alignment = wdAlignParagraphLeft
        If p.Range.InlineShapes.Count = 0 Then ApplyLineSpacing p
        If IsPersonName(s) Then KeepLooseSigner p
        Exit Sub
    End If

    If (IsAllCaps(s) And Not IsRomanHeading(s) And Len(s) <= 150) Or IsPartHeading(s) Then
        ' Dong giua trang: tham quyen ban hanh, "QUYET dINH:", "Phan I", "Chuong II", "Muc 1", ten phan...
        p.Range.Font.bold = True
        SetLayout p, wdAlignParagraphCenter, 0, 0, Pf.SpaceBefore
        ApplyLineSpacing p
        Exit Sub
    End If

    ' Trich yeu cua phu luc, bieu mau nam giua van ban: giu can giua (dam nhat nhu ban goc)
    If center Then isSub = InSubTitle(p, s)
    If isSub Then
        p.Range.Font.size = Pf.ExtractSize
        SetLayout p, wdAlignParagraphCenter, 0, 0, 0
        ApplyLineSpacing p
        Exit Sub
    End If

    If p.Range.InlineShapes.Count > 0 And Len(s) < 3 Then Exit Sub

    If center Then isName = IsLooseSigner(p, s)
    If isName Then
        p.Range.Font.size = Pf.SignSize
        p.Range.Font.bold = True
        SetLayout p, wdAlignParagraphCenter, 0, 0, 0
        ApplyLineSpacing p
        KeepLooseSigner p
        Exit Sub
    End If

    If p.Range.ListFormat.ListType = wdListNoNumbering Then
        SetLayout p, wdAlignParagraphJustify, CmToPt(Pf.FirstIndentCm), 0, Pf.SpaceBefore
    Else
        With p.Format
            .Alignment = wdAlignParagraphJustify
            .RightIndent = 0
            .SpaceBefore = Pf.SpaceBefore
            .SpaceAfter = 0
        End With
    End If
    ApplyLineSpacing p

    If IsRomanHeading(s) Then
        p.Range.Font.bold = True
    End If
    n = DieuPrefixLength(s)
    If n > 0 Then
        Set r = p.Range.Duplicate
        st = p.Range.Start + HiddenLead(p) + LeadOffset(p.Range.text) - 1
        r.SetRange st, st + n
        r.Font.bold = True
    End If
    If isDecision And Not Pf.isParty And (StartsText(s, U("C\u0103n c\u1EE9")) Or StartsText(s, U("Theo \u0111\u1EC1 ngh\u1ECB")) Or StartsText(s, U("X\u00E9t \u0111\u1EC1 ngh\u1ECB"))) Then
        p.Range.Font.Italic = True
    End If
End Sub

' Dong ngan nguoi soan day han sang phai (can phai, lui le, Tab, dau cach): dia danh ngay thang, chuc vu, ho ten o cuoi ban ke khai,
' don, bien ban; "don vi tinh: dong" tren bang so lieu. Dong in hoa day bang dau cach cho vao giua trang thi khong tinh (se can giua).
Public Function IsPushedRight(ByVal p As Paragraph, ByVal s As String) As Boolean
    Dim doc As Document, f As ParagraphFormat, raw As String, n As Long, st As Long, x0 As Single, x1 As Single
    If Len(s) < 2 Or Len(s) > 90 Then Exit Function
    If StartsText(s, U("PH\u1EE4 L\u1EE4C")) Then Exit Function
    On Error GoTo done
    Set f = p.Format
    x0 = f.leftIndent + f.FirstLineIndent
    If f.Alignment = wdAlignParagraphRight Then IsPushedRight = True: Exit Function
    If f.Alignment = wdAlignParagraphCenter Then IsPushedRight = (x0 >= PUSH_MIN): Exit Function    ' can giua trong nua phai trang
    raw = p.Range.text
    n = LeadBlanks(raw)
    If x0 < PUSH_MIN And n < 12 Then Exit Function
    If p.Range.ListFormat.ListType <> wdListNoNumbering Then Exit Function
    Set doc = p.Range.Document
    st = p.Range.Start + HiddenLead(p) + LeadOffset(raw) - 1
    If n > 0 Then x0 = XAt(doc, st)
    If x0 < PUSH_MIN Then Exit Function
    If Not IsAllCaps(s) Then IsPushedRight = True: Exit Function
    x1 = XAt(doc, p.Range.End - 1)
    If x1 <= x0 Then x1 = x0 + Len(s) * 9
    IsPushedRight = ((x0 + x1) / 2 > UsableWidth(doc) * 0.56)
done:
End Function

' Chu thich hinh, bang dang can giua ("Hinh 1. Mo hinh...", "Bang 2: So lieu..."), dong can giua ngay duoi anh.
Public Function IsCaption(ByVal p As Paragraph, ByVal s As String) As Boolean
    Dim v As Variant, q As Paragraph
    If Len(s) = 0 Or Len(s) > 200 Then Exit Function
    If p.Format.Alignment <> wdAlignParagraphCenter Then Exit Function
    For Each v In Array(U("H\u00ECnh "), U("\u1EA2nh "), U("B\u1EA3ng "), U("Bi\u1EC3u \u0111\u1ED3 "), U("S\u01A1 \u0111\u1ED3 "), U("\u0110\u1ED3 th\u1ECB "))
        If StartsText(s, CStr(v)) Then
            If IsDigitChar(Mid$(s, Len(v) + 1, 1)) Then IsCaption = True: Exit Function
        End If
    Next v
    Set q = p.Previous
    If q Is Nothing Then Exit Function
    If q.Range.InlineShapes.Count = 0 Then Exit Function
    IsCaption = (Len(PText(q)) < 3)
End Function

' Ho ten nguoi ky go ngoai bang: can giua, ngay duoi dong chuc vu in hoa cung can giua ("PHO CHANH VAN PHONG" / "Bui Thi Mai").
Private Function IsLooseSigner(ByVal p As Paragraph, ByVal s As String) As Boolean
    Dim q As Paragraph, n As Long, t As String
    If p.Format.Alignment <> wdAlignParagraphCenter Then Exit Function
    If Not IsPersonName(s) Then Exit Function
    Set q = p.Previous
    Do While Not q Is Nothing
        n = n + 1
        If n > 9 Then Exit Function
        If q.Range.Information(wdWithInTable) Then IsLooseSigner = Not SignTableAbove(p) Is Nothing: Exit Function
        t = PText(q)
        If Len(t) > 0 Then
            If q.Format.Alignment <> wdAlignParagraphCenter Then Exit Function
            If Not IsSignNote(t) Then IsLooseSigner = IsAllCaps(t) And Len(t) <= 80 And Not IsRomanHeading(t) And Not IsKnownTitle(t): Exit Function
        End If
        Set q = q.Previous
    Loop
End Function

' Bang ngay tren doan p (chi cach vai dong trong) ma dong cuoi cua mot o la chuc vu in hoa hoac "(Ky, ghi ro ho ten)": ho ten nguoi ky
' go duoi bang. Nothing neu khong phai.
Private Function SignTableAbove(ByVal p As Paragraph) As Table
    Dim q As Paragraph, n As Long, t As Table, c As Cell, cp As Paragraph, v As Variant, s As String
    On Error GoTo done
    Set q = p.Previous
    Do While Not q Is Nothing
        n = n + 1
        If n > 10 Then Exit Function
        If q.Range.Information(wdWithInTable) Then Exit Do
        If Len(PText(q)) > 0 Then Exit Function
        Set q = q.Previous
    Loop
    If q Is Nothing Then Exit Function
    Set t = q.Range.Tables(1)
    If t.rows.Count > 6 Or t.Range.End - t.Range.Start > 900 Then Exit Function
    For Each c In t.Range.Cells
        s = ""
        For Each cp In c.Range.Paragraphs
            For Each v In ParaLines(cp)
                If Len(CStr(v)) > 0 Then s = CStr(v)
            Next v
        Next cp
        If (IsAllCaps(s) And Len(s) <= 80) Or IsSignNote(s) Then Set SignTableAbove = t: Exit Function
    Next c
done:
End Function

' Chuc vu, cho ky, ho ten go ngoai bang: di lien nhau, khong de ho ten (doan p) roi mot minh sang trang sau.
Private Sub KeepLooseSigner(ByVal p As Paragraph)
    Dim q As Paragraph, n As Long, s As String, caps As Boolean, last As Boolean, t As Table
    On Error GoTo done
    Set q = p.Previous
    Do While Not q Is Nothing And Not last
        n = n + 1
        If n > 12 Then Exit Do
        If q.Range.Information(wdWithInTable) Then
            If Not caps Then Set t = SignTableAbove(p)          ' chuc vu o trong bang, ho ten go duoi bang
            If Not t Is Nothing Then
                If t.rows.AllowBreakAcrossPages <> False Then t.rows.AllowBreakAcrossPages = False
                t.Range.ParagraphFormat.KeepWithNext = True
            End If
            Exit Do
        End If
        s = PText(q)
        If Len(s) = 0 Then
            If caps Then Exit Do                        ' het khoi
        ElseIf IsAllCaps(s) Then
            caps = True
        ElseIf caps And IsDateLine(s) Then
            last = True                                 ' "Kon Plong, ngay ... thang ... nam ..." tren cung
        ElseIf caps Or Not IsSignNote(s) Then
            Exit Do
        End If
        If q.Format.KeepWithNext <> True Then q.Format.KeepWithNext = True
        Set q = q.Previous
    Loop
done:
End Sub

' Dong can giua nam giua mot ten in hoa can giua (phia tren) va dau ngan cach (phia duoi), cac dong xen giua cung can giua:
' trich yeu cua phu luc, bieu mau, khong phai doan noi dung. Khong co dau ngan cach thi chi nhan dong ngay duoi ten in hoa
' ("BANG PHAN CONG TRUC TET CUA CAC CO QUAN" / "Tu ngay ... den ngay ...") va ghi chu trong ngoac ("(Ngay 31 thang 12 nam 2026)").
Public Function InSubTitle(ByVal p As Paragraph, ByVal s As String) As Boolean
    Dim q As Paragraph, n As Long, k As Long, t As String, found As Boolean
    If p.Format.Alignment <> wdAlignParagraphCenter Or Len(s) > 220 Then Exit Function
    If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then InSubTitle = True: Exit Function
    Set q = p.Previous
    Do While Not q Is Nothing
        k = k + 1
        If k > 8 Then Exit Function
        If q.Range.Information(wdWithInTable) Then Exit Function
        t = PText(q)
        If Len(t) = 0 Then
            If IsRuleParagraph(q) Or HasDrawnLine(q) Then Exit Function
        Else
            n = n + 1
            If n > 5 Or q.Format.Alignment <> wdAlignParagraphCenter Or IsSeparatorLine(t) Then Exit Function
            If IsAllCaps(t) And Len(t) <= 120 And Not IsRomanHeading(t) Then found = True: Exit Do
        End If
        Set q = q.Previous
    Loop
    If Not found Then Exit Function
    If n = 1 And Right$(t, 1) <> ":" And IsExtractCandidate(s) Then If Not IsPersonName(s) Then InSubTitle = True: Exit Function
    Set q = p
    n = 0: k = 0
    Do While Not q Is Nothing
        k = k + 1
        If k > 8 Then Exit Function
        If q.Range.Information(wdWithInTable) Then Exit Function
        t = PText(q)
        If Len(t) = 0 Then
            If IsRuleParagraph(q) Or HasDrawnLine(q) Then InSubTitle = True: Exit Function
        Else
            If IsSeparatorLine(t) Then InSubTitle = True: Exit Function
            n = n + 1
            If n > 5 Or q.Format.Alignment <> wdAlignParagraphCenter Then Exit Function
            If HasKeptLine(q) Then InSubTitle = True: Exit Function
        End If
        Set q = q.Next
    Loop
End Function

' ============================================================ Chu ky, noi nhan

Private Sub FormatRecipientLabel(ByVal p As Paragraph)
    Dim r As Range, st As Long
    FmtPara p, Pf.RecvLabelSize, Pf.RecvLabelBold, Pf.RecvLabelItalic, False, wdAlignParagraphLeft
    If Pf.RecvLabelUnderline Then
        st = p.Range.Start + HiddenLead(p) + LeadOffset(p.Range.text) - 1
        Set r = p.Range.Duplicate
        r.SetRange st, st + Len(U("N\u01A1i nh\u1EADn"))
        r.Font.Underline = wdUnderlineSingle
    End If
End Sub

' Van ban kem theo sau chu ky (bang tieu de moi co Quoc hieu / "dANG CONG SAN VIET NAM") ma con chung trang voi
' phan truoc: sang trang moi (Page break before o doan dau bang). Truoc day bang noi tu day sang trang sau.
Private Sub BreakBeforeAttachments(ByVal doc As Document, ByVal sign As Table)
    Dim t As Table, s As String, guard As Long, n As Long, pA As Long, pB As Long, gap As String
    On Error GoTo done
    For Each t In doc.Tables
        guard = guard + 1
        If guard > 300 Then Exit For
        If t.Range.Start > sign.Range.End And t.NestingLevel = 1 Then
            s = t.Cell(1, 1).Range.text
            If t.Range.Cells.Count >= 2 Then s = s & " " & t.Range.Cells(2).Range.text
            s = CleanText(s)
            If IsQuocHieu(s) Or IsMottoLine(s) Then
                gap = doc.Range(sign.Range.End, t.Range.Start).text
                If InStr(gap, Chr(12)) = 0 And Len(CleanText(gap)) = 0 And Not t.Range.Paragraphs(1).PageBreakBefore Then
                    pA = doc.Range(t.Range.Start - 1, t.Range.Start - 1).Information(wdActiveEndPageNumber)
                    pB = doc.Range(t.Range.Start, t.Range.Start).Information(wdActiveEndPageNumber)
                    If pA = pB Then
                        t.Range.Paragraphs(1).PageBreakBefore = True
                        n = n + 1
                    End If
                End If
                Set sign = t            ' van ban kem theo tiep theo: xet tu bang nay tro di
            End If
        End If
    Next t
done:
    If n > 0 Then AddFix U("V\u0103n b\u1EA3n k\u00E8m theo (Quy ch\u1EBF, Ph\u1EE5 l\u1EE5c c\u00F3 Qu\u1ED1c hi\u1EC7u) b\u1EAFt \u0111\u1EA7u \u1EDF trang m\u1EDBi: ") & n & U(" ch\u1ED7.")
End Sub

' Bang noi ma chu go SAU bang lai dang hien PHIA TREN bang (cung trang; VD de muc nam tren bang nhung go sau bang):
' doi thanh bang thuong thi bang nhay len tren chu do -> nho lai de giu nguyen la bang noi (tru bang tieu de).
Private Sub NoteFloatTables(ByVal doc As Document)
    Dim t As Table, hd As Table, n As Long, hS As Long, isFloat As Boolean
    mKeepFloat = "|"
    If mHeaderOnly Then Exit Sub
    On Error Resume Next
    hS = -1
    Set hd = FindHeaderTable(doc)
    If Not hd Is Nothing Then hS = hd.Range.Start
    For Each t In doc.Tables
        n = n + 1
        If n > 500 Then Exit For
        isFloat = False
        isFloat = t.rows.WrapAroundText
        If isFloat And t.Range.Start <> hS Then
            If TextAfterIsAbove(doc, t) Then mKeepFloat = mKeepFloat & n & "|"
        End If
    Next t
End Sub

Private Function TextAfterIsAbove(ByVal doc As Document, ByVal t As Table) As Boolean
    Dim q As Paragraph, k As Long, y As Single, yq As Single, pg As Long
    On Error GoTo done
    y = TopAt(doc, t.Range.Start)
    pg = PageAt(doc, t.Range.Start)
    If y < 0 Then Exit Function
    Set q = doc.Range(t.Range.End, t.Range.End).Paragraphs(1)
    For k = 1 To 6
        If q Is Nothing Then Exit Function
        If q.Range.Information(wdWithInTable) Then Exit Function
        If Len(PText(q)) > 0 Then
            yq = TopAt(doc, q.Range.Start)
            If yq > 0 And yq < y - 3 And PageAt(doc, q.Range.Start) = pg Then TextAfterIsAbove = True: Exit Function
        End If
        Set q = q.Next
    Next k
done:
End Function

' Bang noi trong than van ban -> bang thuong (nam theo dong chu). Tra ve so bang da doi.
Private Function UnfloatTables(ByVal doc As Document) As Long
    Dim t As Table, guard As Long
    On Error Resume Next
    For Each t In doc.Tables
        guard = guard + 1
        If guard > 500 Then Exit For
        If InStr(mKeepFloat, "|" & guard & "|") = 0 Then
            If t.rows.WrapAroundText Then
                t.rows.WrapAroundText = False
                If Err.Number = 0 Then UnfloatTables = UnfloatTables + 1
                Err.Clear
            End If
        End If
    Next t
End Function

' Bang chu ky chia nhieu hang ("Noi nhan:" | "TM. ..." o hang 1; danh sach | chuc vu, ho ten o hang duoi):
' noi tung cot ve hang 1 (giu dinh dang), bo cac hang duoi -> moi cot la mot khoi nhu bang chu ky chuan.
Private Sub MergeSignRows(ByVal doc As Document, ByVal t As Table)
    Dim r As Long, k As Long, src As Range, dst As Range, gap As Long, named As Boolean
    On Error GoTo done
    If t.rows.Count < 2 Or t.rows.Count > 20 Then Exit Sub
    For r = 1 To t.rows.Count
        If t.rows(r).Cells.Count <> 2 Then Exit Sub
    Next r
    If Not IsRecvLabel(CleanText(t.Cell(1, 1).Range.text)) Then Exit Sub
    ' con dau, anh chu ky de noi, neo o hang duoi: chep o sang khong mang theo hinh duoc -> giu bang nhieu hang
    If HoldsFloating(doc.Range(t.rows(2).Range.Start, t.Range.End)) Then Exit Sub
    For r = 2 To t.rows.Count
        For k = 1 To 2
            Set src = t.Cell(r, k).Range
            src.MoveEnd wdCharacter, -1
            If Len(CleanText(src.text)) > 0 Or HoldsDrawing(src) Then       ' o chi co anh chu ky, con dau: cung phai chep
                named = (k = 2 And Not IsAllCaps(FirstLine(src)))           ' ho ten: dong trong, hang trong phia tren la cho de ky
                ' bo dong trong cuoi o dich roi noi
                Do While t.Cell(1, k).Range.Paragraphs.Count > 1 And Not named
                    If Len(PText(t.Cell(1, k).Range.Paragraphs(t.Cell(1, k).Range.Paragraphs.Count))) > 0 Then Exit Do
                    If HoldsDrawing(t.Cell(1, k).Range.Paragraphs(t.Cell(1, k).Range.Paragraphs.Count).Range) Then Exit Do
                    DeleteCellParagraph doc, t.Cell(1, k), t.Cell(1, k).Range.Paragraphs(t.Cell(1, k).Range.Paragraphs.Count)
                Loop
                Set dst = t.Cell(1, k).Range
                dst.MoveEnd wdCharacter, -1
                dst.Collapse wdCollapseEnd
                dst.InsertAfter String$(IIf(named, gap, 0) + 1, vbCr)
                dst.Collapse wdCollapseEnd
                dst.FormattedText = src.FormattedText
                If k = 2 Then gap = 0
            ElseIf k = 2 And gap < 5 Then
                gap = gap + 1
            End If
        Next k
    Next r
    For r = t.rows.Count To 2 Step -1
        t.rows(r).Delete
    Next r
    AddFix U("Gom b\u1EA3ng ch\u1EEF k\u00FD \u0111ang chia nhi\u1EC1u h\u00E0ng v\u1EC1 m\u1ED9t h\u00E0ng (N\u01A1i nh\u1EADn b\u00EAn tr\u00E1i, ch\u1EE9c v\u1EE5 v\u00E0 h\u1ECD t\u00EAn b\u00EAn ph\u1EA3i).")
done:
End Sub

' Dong chu dau tien trong vung (ke ca dong ngat bang Shift+Enter).
Private Function FirstLine(ByVal r As Range) As String
    Dim p As Paragraph, v As Variant
    For Each p In r.Paragraphs
        For Each v In ParaLines(p)
            If Len(CStr(v)) > 0 Then FirstLine = CStr(v): Exit Function
        Next v
    Next p
End Function

' O chu ky go "T/M BAN THUONG VU", "BI THU", dong trong, ho ten chung mot doan bang Shift+Enter: tach moi dong mot doan, de
' chuc vu, ho ten, "(Ky, ghi ro ho ten)" duoc dinh dang dung thanh phan cua no (van ban that, 24/12/2026: hon 30 tep).
Private Sub SplitSignBreaks(ByVal doc As Document, ByVal t As Table)
    Dim c As Cell, i As Long, n As Long, guard As Long
    On Error GoTo done
    If InStr(t.Range.text, Chr(11)) = 0 Then Exit Sub
    For Each c In t.Range.Cells
        If InStr(c.Range.text, Chr(11)) > 0 And Not HasText(c.Range.text, U("N\u01A1i nh\u1EADn")) Then
            i = 1
            Do While i <= c.Range.Paragraphs.Count
                guard = guard + 1
                If guard > 300 Then Exit Do
                If InStr(c.Range.Paragraphs(i).Range.text, Chr(11)) > 0 Then n = n + SplitLineBreaks(doc, c.Range.Paragraphs(i), True)
                i = i + 1
            Loop
        End If
    Next c
done:
    If n > 0 Then AddFix U("Ch\u1EEF k\u00FD: t\u00E1ch ") & n & U(" ch\u1ED7 ng\u1EAFt d\u00F2ng Shift+Enter, \u0111\u1EC3 quy\u1EC1n h\u1EA1n, ch\u1EE9c v\u1EE5, h\u1ECD t\u00EAn m\u1ED7i d\u00F2ng m\u1ED9t \u0111o\u1EA1n.")
End Sub

' doan dau tien cua phan chu ky go ngoai bang: ngay duoi bang chu ky; khong co bang thi lui back doan tu cuoi phan van ban chinh.
Private Function LooseSignStart(ByVal doc As Document, ByVal header As Table, ByVal sign As Table, ByVal back As Long) As Paragraph
    Dim p As Paragraph, n As Long, hE As Long
    If Not sign Is Nothing Then
        If sign.Range.End < doc.Content.End Then Set LooseSignStart = doc.Range(sign.Range.End, sign.Range.End).Paragraphs(1)
        Exit Function
    End If
    If Not header Is Nothing Then hE = header.Range.End
    Set p = MainLastPara(doc, hE)
    For n = 1 To back
        If p.Previous Is Nothing Then Exit For
        If p.Previous.Range.Start < hE Then Exit For
        Set p = p.Previous
    Next n
    Set LooseSignStart = p
End Function

' Khoi xac nhan, chu ky go ngoai bang chung mot doan can giua, ngat bang Shift+Enter ("XAC NHAN CUA..." / "PHO CHANH VAN PHONG" /
' dong trong / ho ten): tach moi dong mot doan, neu khong buoc don chu noi ca khoi thanh mot dong.
Private Sub SplitLooseSigners(ByVal doc As Document, ByVal header As Table, ByVal sign As Table)
    Dim p As Paragraph, n As Long, k As Long, v As Variant, first As String, last As String
    On Error GoTo done
    Set p = LooseSignStart(doc, header, sign, 12)
    Do While Not p Is Nothing
        n = n + 1
        If n > 25 Then Exit Do
        If p.Range.Information(wdWithInTable) Then
            If Not sign Is Nothing Then Exit Do
        ElseIf InStr(p.Range.text, Chr(11)) > 0 And p.Format.Alignment = wdAlignParagraphCenter And Not InKeptTail(p.Range.Start) Then
            first = "": last = ""
            For Each v In ParaLines(p)
                If Len(CStr(v)) > 0 Then
                    If Len(first) = 0 Then first = CStr(v)
                    last = CStr(v)
                End If
            Next v
            If IsAllCaps(first) And IsPersonName(last) Then k = k + SplitLineBreaks(doc, p, True)
        End If
        Set p = p.Next
    Loop
done:
    If k > 0 Then AddFix U("Ch\u1EEF k\u00FD g\u00F5 ngo\u00E0i b\u1EA3ng: t\u00E1ch ") & k & U(" ch\u1ED7 ng\u1EAFt d\u00F2ng Shift+Enter, \u0111\u1EC3 ch\u1EE9c v\u1EE5, h\u1ECD t\u00EAn m\u1ED7i d\u00F2ng m\u1ED9t \u0111o\u1EA1n.")
End Sub

' ------------------------------------------------------------ Cho chua de ky
' Cho ky, dong dau giua chuc vu va ho ten nhieu khi tao bang gian doan ("truoc 45 pt"), chieu cao hang chu khong phai dong trong:
' dinh dang lai la mat, ho ten dinh ngay duoi chuc vu. do khoang do truoc khi dinh dang (NoteSignGaps), xong thi bu lai bang gian
' doan tren cua ho ten (KeepSignGaps).

Private Sub NoteSignGaps(ByVal doc As Document)
    Dim t As Table, hd As Table
    If gCheckOnly Or mHeaderOnly Then Exit Sub
    On Error GoTo done
    Set hd = FindHeaderTable(doc)
    Set t = FindSignatureTable(doc, hd)
    Set mSignGaps = SignerGaps(doc, hd, t)
done:
End Sub

Private Sub KeepSignGaps(ByVal doc As Document, ByVal header As Table, ByVal sign As Table)
    Dim L As Collection, v As Variant, w As Variant, k As Long, i As Long, used As String, want As Single, org() As Long
    On Error GoTo done
    If mSignGaps.Count = 0 Then Exit Sub
    SettleLayout doc
    Set L = SignerGaps(doc, header, sign)
    If L.Count = 0 Then Exit Sub
    ReDim org(1 To L.Count)
    For i = 1 To L.Count
        v = L(i)
        For k = 1 To mSignGaps.Count
            w = mSignGaps(k)
            If w(0) = v(0) And InStr(used, "|" & k & "|") = 0 Then
                used = used & "|" & k & "|"
                org(i) = k
                want = w(1)
                If want > 110 Then want = 110                   ' cao hon 7 dong: do o ben trai dai, khong phai chua de ky
                If v(1) < want - 4 And PText(v(2)) = v(0) Then LowerPara v(2), want - v(1)
                Exit For
            End If
        Next k
    Next i
    If L.Count > 1 Then KeepNamesLevel doc, header, sign, org
done:
End Sub

' Bien ban hai ben ky: ho ten trong ban goc ngang hang nhau ma gio ben cao ben thap thi ha ben cao xuong cho bang.
' org(i): ho ten thu i bay gio la ho ten thu may trong mSignGaps.
Private Sub KeepNamesLevel(ByVal doc As Document, ByVal header As Table, ByVal sign As Table, ByRef org() As Long)
    Dim L As Collection, i As Long, j As Long, d As Single, more As Single, v As Variant, w As Variant
    SettleLayout doc
    Set L = SignerGaps(doc, header, sign)
    If L.Count <> UBound(org) Then Exit Sub
    For i = 1 To L.Count
        v = L(i)
        more = 0
        For j = 1 To L.Count
            If i <> j And org(i) > 0 And org(j) > 0 Then
                w = L(j)
                If mSignGaps(org(i))(4) = mSignGaps(org(j))(4) And Abs(mSignGaps(org(i))(3) - mSignGaps(org(j))(3)) < 1.5 And v(4) = w(4) Then
                    d = w(3) - v(3)
                    If d > more And d < 60 Then more = d
                End If
            End If
        Next j
        If more > 1 And PText(v(2)) = v(0) Then LowerPara v(2), more
    Next i
End Sub

' Ha doan p xuong d pt. "Gian sau" cua doan tren va "gian truoc" khong cong don: phai tang tu so lon hon trong hai so.
Private Sub LowerPara(ByVal p As Paragraph, ByVal d As Single)
    Dim q As Paragraph, sa As Single, sb As Single
    sb = p.SpaceBefore
    Set q = p.Previous
    If Not q Is Nothing Then If Right$(q.Range.text, 1) <> Chr(7) Then sa = q.SpaceAfter     ' Chr(7): doan tren nam o o khac
    p.SpaceBefore = IIf(sa > sb, sa, sb) + d
End Sub

' Tung ho ten nguoi ky: Array(ho ten, cach dong chuc vu hoac "(Ky, ghi ro ho ten)" ngay tren bao nhieu pt, doan ho ten).
' Xet tung cot cua bang chu ky va phan go ngoai bang ngay duoi; khong co bang thi xet 45 doan cuoi phan van ban chinh.
Private Function SignerGaps(ByVal doc As Document, ByVal header As Table, ByVal sign As Table) As Collection
    Dim c As Cell, p As Paragraph, above As Range, k As Long, n As Long, L As New Collection
    Set SignerGaps = L
    On Error GoTo done
    If Not sign Is Nothing Then
        For k = 1 To MaxColumnIndex(sign)
            Set above = Nothing
            For Each c In sign.Range.Cells
                If c.ColumnIndex = k Then
                    For Each p In c.Range.Paragraphs
                        AddSigner doc, p, above, L
                    Next p
                End If
            Next c
        Next k
    End If
    ' cot cuoi chi co chuc vu, "(Ky, ghi ro ho ten)", ho ten go duoi bang: do tiep tu dong do (above con giu)
    Set p = LooseSignStart(doc, header, sign, 45)
    Do While Not p Is Nothing
        n = n + 1
        If n > IIf(sign Is Nothing, 46, 25) Then Exit Do
        If p.Range.Information(wdWithInTable) Then
            If Not sign Is Nothing Then Exit Do
            AddSigner doc, p, above, L, True            ' bang khac: chi nho dong chuc vu, ho ten trong bang thi de nguyen
        Else
            AddSigner doc, p, above, L
        End If
        Set p = p.Next
    Loop
done:
End Function

' Kiem thu: cho chua de ky cua tung ho ten. VD "Nguyen Van An=64|".
Public Function SignRoomText(ByVal doc As Document) As String
    Dim hd As Table, v As Variant
    Set hd = FindHeaderTable(doc)
    For Each v In SignerGaps(doc, hd, FindSignatureTable(doc, hd))
        SignRoomText = SignRoomText & v(0) & "=" & Format$(v(1), "0") & "|"
    Next v
End Function

' Xet tung dong chu cua doan p, ke ca dong ngat bang Shift+Enter ("T/M BAN THUONG VU" / "PHO BI THU" chung mot doan): chuc vu in hoa,
' "(Ky, ghi ro ho ten)" thi nho lam moc (above: chu cai cuoi dong); ho ten ngay duoi moc thi do khoang cach.
' marksOnly: chi nho moc, khong ghi ho ten.
Private Sub AddSigner(ByVal doc As Document, ByVal p As Paragraph, ByRef above As Range, ByVal L As Collection, Optional ByVal marksOnly As Boolean = False)
    Dim raw As String, s As String, st As Long, a As Long, b As Long, e As Long, y1 As Single, y2 As Single, Z As Single, apart As Boolean
    raw = p.Range.text
    If Len(raw) > 600 Then Set above = Nothing: Exit Sub       ' doan van dai: khong phai phan ky
    st = p.Range.Start + HiddenLead(p)
    a = 1
    Do While a <= Len(raw)
        b = InStr(a, raw, Chr(11))
        If b = 0 Then b = Len(raw) + 1
        s = CleanText(Mid$(raw, a, b - a))
        If Len(s) > 0 Then
            If (IsAllCaps(s) And Len(s) <= 80) Or IsSignNote(s) Then
                e = b - 1
                Do While e > a
                    If Len(CleanText(Mid$(raw, e, 1))) > 0 Then Exit Do
                    e = e - 1
                Loop
                Set above = doc.Range(st + e - 1, st + e)
            ElseIf Not above Is Nothing Then
                If IsPersonName(s) And Not marksOnly Then
                    y1 = TopAt(doc, above.Start)
                    y2 = TopAt(doc, st + a - 1)
                    apart = (PageAt(doc, above.Start) <> PageAt(doc, st + a - 1))
                    Z = 0
                    ' hai hang khac nhau cua bang co cot "Noi nhan": cot do cao lam hang tren cao theo, do tren trang thanh thua
                    If apart Then
                        Z = RoomByFormat(doc, above.Start, st + a - 1)
                    ElseIf InStr(doc.Range(above.Start, st + a - 1).text, Chr(7)) > 0 Then
                        If HasText(above.Tables(1).Range.text, U("N\u01A1i nh\u1EADn")) Then Z = RoomByFormat(doc, above.Start, st + a - 1)
                    End If
                    If Z >= 30 Or (apart And Z > 0) Then
                        L.Add Array(s, Z, p, y2, PageAt(doc, st + a - 1))
                    ElseIf Not apart And y1 > 0 And y2 > y1 Then
                        L.Add Array(s, y2 - y1 - LineHeight(above), p, y2, PageAt(doc, st + a - 1))
                    End If
                End If
                Set above = Nothing
            End If
        End If
        a = b + 1
    Loop
End Sub

' Chieu cao mot dong chu de dong don.
Private Function LineHeight(ByVal r As Range) As Single
    Dim Z As Single
    Z = r.Font.size
    If Z <= 0 Or Z > 100 Then Z = 14
    LineHeight = 1.15 * Z
End Function

' Chuc vu o cuoi trang nay, ho ten o dau trang sau: khong do duoc tren trang -> cong chieu cao cac dong trong va gian doan nam giua.
' a: chu cuoi dong chuc vu, b: chu dau cua ho ten. Bang nhieu hang (hang giua de trong lam cho ky): cong chieu cao cac hang nam giua.
Private Function RoomByFormat(ByVal doc As Document, ByVal a As Long, ByVal b As Long) As Single
    Dim t As Table, c1 As Cell, c2 As Cell, r As Long, sum As Single
    On Error GoTo done
    sum = -LineHeight(doc.Range(a, a + 1))
    If InStr(doc.Range(a, b).text, Chr(7)) = 0 Then RoomByFormat = sum + LinesHeight(doc, a, b): Exit Function
    Set c1 = doc.Range(a, a).Cells(1)
    Set c2 = doc.Range(b, b).Cells(1)
    If c1.ColumnIndex <> c2.ColumnIndex Or c2.RowIndex <= c1.RowIndex Then Exit Function
    Set t = doc.Range(a, a).Tables(1)
    ' phan duoi dong chuc vu trong o do, cong phan o ben canh (khong phai Noi nhan) cao hon lam hang cao them
    sum = sum + LinesHeight(doc, a, c1.Range.End) + c1.Range.Paragraphs.last.SpaceAfter + RowRoom(doc, t, c1.RowIndex, True) - CellRoom(doc, c1)
    For r = c1.RowIndex + 1 To c2.RowIndex - 1
        sum = sum + RowRoom(doc, t, r, False)
    Next r
    RoomByFormat = sum + c2.Range.Paragraphs(1).SpaceBefore + LinesHeight(doc, c2.Range.Start, b)
done:
End Function

' Chieu cao chu trong o, ke ca gian doan o mep tren, mep duoi o (Word tinh ca hai vao chieu cao hang).
Private Function CellRoom(ByVal doc As Document, ByVal c As Cell) As Single
    CellRoom = c.Range.Paragraphs(1).SpaceBefore + LinesHeight(doc, c.Range.Start, c.Range.End) + c.Range.Paragraphs.last.SpaceAfter
End Function

' Chieu cao hang r: theo o cao nhat, hoac so dat san. skipRecv: khong tinh cot "Noi nhan" (dai vi nhieu noi nhan, khong phai chua cho ky).
Private Function RowRoom(ByVal doc As Document, ByVal t As Table, ByVal r As Long, ByVal skipRecv As Boolean) As Single
    Dim c As Cell, h As Single, x As Single
    If t.rows(r).HeightRule <> wdRowHeightAuto Then h = t.rows(r).Height
    If h > 300 Then h = 0                       ' 9999999: khong xac dinh
    For Each c In t.rows(r).Cells
        x = 0
        If Not skipRecv Then
            x = CellRoom(doc, c)
        ElseIf Not InRecvColumn(t, c) Then
            x = CellRoom(doc, c)
        End If
        If x > h Then h = x
    Next c
    RowRoom = h
End Function

' O c nam o cot co phan "Noi nhan".
Private Function InRecvColumn(ByVal t As Table, ByVal c As Cell) As Boolean
    Dim x As Cell
    For Each x In t.Range.Cells
        If x.ColumnIndex = c.ColumnIndex Then If IsRecvLabel(CleanText(x.Range.text)) Then InRecvColumn = True: Exit Function
    Next x
End Function

' Chieu cao cac dong chu trong vung (a, b): moi dau xuong doan, Shift+Enter, cuoi o la mot dong; ke ca gian doan o giua.
Private Function LinesHeight(ByVal doc As Document, ByVal a As Long, ByVal b As Long) As Single
    Dim p As Paragraph, t As String, n As Long, lines As Long, h As Single, one As Single, sum As Single, sa As Single, e As Long, last As Long
    On Error GoTo done
    If b <= a Then Exit Function
    For Each p In doc.Range(a, b).Paragraphs
        n = n + 1
        If n > 30 Then Exit For
        e = IIf(p.Range.End < b, p.Range.End, b)
        t = doc.Range(IIf(n = 1, a, p.Range.Start), e).text
        lines = Len(t) - Len(Replace(Replace(t, vbCr, ""), Chr(11), ""))
        one = LineHeight(p.Range)
        Select Case p.Format.LineSpacingRule
            Case wdLineSpaceExactly: h = p.Format.LineSpacing
            Case wdLineSpaceAtLeast: h = IIf(p.Format.LineSpacing > one, p.Format.LineSpacing, one)
            Case Else: h = one * p.Format.LineSpacing / 12
        End Select
        If n > 1 Then sum = sum + IIf(sa > p.Format.SpaceBefore, sa, p.Format.SpaceBefore)
        sa = p.Format.SpaceAfter
        sum = sum + lines * h
        last = p.Range.Start
    Next p
    Set p = doc.Range(b, b).Paragraphs(1)               ' ho ten o ngay dau doan: vung (a, b) chua tinh toi doan do
    If p.Range.Start > last And p.Range.Start = b Then
        If Not (t Like "*" & Chr(7)) Then sum = sum + IIf(sa > p.Format.SpaceBefore, sa, p.Format.SpaceBefore)
    End If
    LinesHeight = sum
done:
End Function

Private Sub FormatSignatureTable(ByVal doc As Document, ByVal t As Table)
    Dim c As Cell, two As Boolean
    On Error Resume Next
    t.Borders.Enable = False
    On Error GoTo 0
    MergeSignRows doc, t
    SplitSignBreaks doc, t
    two = IsTwoSignerTable(t)     ' hai nguoi ky: da du ho ten, moi dong mot o -> khong tu dien theo Cai dat
    For Each c In t.Range.Cells
        If HasText(c.Range.text, U("N\u01A1i nh\u1EADn")) Then
            FormatRecipientsCell c
        Else
            If Not two And Not gCheckOnly Then If Len(ColumnText(t, c, 1)) = 0 Then If Not NameBelow(doc, t) Then FillSignFromConfig doc, c
            FormatSignCell doc, c, IsAllCaps(ColumnText(t, c, -1))
        End If
        If c.RowIndex = 1 Then c.Range.Paragraphs(1).SpaceBefore = 12
    Next c
    If Not gCheckOnly Then KeepSignTogether doc, t
End Sub

' Ho ten nguoi ky go ngoai bang, ngay duoi bang chu ky (cach vai dong trong): khong dien them ho ten theo Cai dat.
Public Function NameBelow(ByVal doc As Document, ByVal t As Table) As Boolean
    Dim p As Paragraph, n As Long, s As String
    On Error GoTo done
    If t.Range.End >= doc.Content.End Then Exit Function
    Set p = doc.Range(t.Range.End, t.Range.End).Paragraphs(1)
    Do While Not p Is Nothing
        n = n + 1
        If n > 10 Then Exit Function
        If p.Range.Information(wdWithInTable) Or InStr(p.Range.text, Chr(12)) > 0 Then Exit Function
        s = PText(p)
        If Len(s) > 0 Then NameBelow = IsPersonName(s): Exit Function
        Set p = p.Next
    Loop
done:
End Function

' Bang chu ky khong bi cat ngang trang (ho ten nguoi ky roi sang trang sau), va keo doan cuoi noi dung di
' cung trang voi chu ky (Nd 30: trang chu ky phai co phan noi dung, khong de chu ky dung rieng mot trang).
Private Sub KeepSignTogether(ByVal doc As Document, ByVal t As Table)
    Dim p As Paragraph, pA As Long, pB As Long, broke As Boolean
    On Error GoTo done
    If t.rows.Count > 4 Then Exit Sub
    pA = doc.Range(t.Range.Start, t.Range.Start).Information(wdActiveEndPageNumber)
    pB = doc.Range(t.Range.End - 1, t.Range.End - 1).Information(wdActiveEndPageNumber)
    broke = (pB > pA)
    If t.rows.AllowBreakAcrossPages <> False Then t.rows.AllowBreakAcrossPages = False
    KeepRowsTogether doc, t
    Set p = t.Range.Paragraphs(1).Previous
    Do While Not p Is Nothing
        If Len(PText(p)) > 0 Then Exit Do
        Set p = p.Previous
    Loop
    If Not p Is Nothing Then
        If Not p.Range.Information(wdWithInTable) Then
            ' doan cuoi va cac dong trong phia sau di lien voi bang chu ky
            Do While Not p Is Nothing
                If p.Range.Start >= t.Range.Start Then Exit Do
                If Not p.Format.KeepWithNext Then p.Format.KeepWithNext = True
                Set p = p.Next
            Loop
        End If
    End If
    If broke Then
        pB = doc.Range(t.Range.End - 1, t.Range.End - 1).Information(wdActiveEndPageNumber)
        pA = doc.Range(t.Range.Start, t.Range.Start).Information(wdActiveEndPageNumber)
        If pA = pB Then AddFix U("Gi\u1EEF b\u1EA3ng ch\u1EEF k\u00FD tr\u00EAn c\u00F9ng m\u1ED9t trang (tr\u01B0\u1EDBc \u0111\u00E2y h\u1ECD t\u00EAn ng\u01B0\u1EDDi k\u00FD r\u01A1i sang trang sau).")
    End If
done:
End Sub

' Chuc vu o hang 1, ho ten o hang 2, 3: moi hang tru hang cuoi di lien voi hang duoi.
Private Sub KeepRowsTogether(ByVal doc As Document, ByVal t As Table)
    On Error Resume Next
    If t.rows.Count > 1 Then doc.Range(t.Range.Start, t.rows(t.rows.Count).Range.Start).ParagraphFormat.KeepWithNext = True
End Sub

' Cac bang chu ky khac trong van ban (ban kiem diem, phieu danh gia co nhieu noi ky): chuc vu va ho ten khong nam o hai trang.
Private Sub KeepOtherSigns(ByVal doc As Document)
    Dim t As Table, p As Paragraph, s As String, caps As Boolean, n As Long, k As Long
    On Error GoTo done
    For Each t In doc.Tables
        k = k + 1
        If k > 60 Then Exit For
        If t.Range.End - t.Range.Start < 700 Then
            caps = False: n = 0
            For Each p In t.Range.Paragraphs
                n = n + 1
                If n > 40 Then Exit For
                s = PText(p)
                If Len(s) > 0 Then
                    If caps And IsPersonName(s) Then
                        If t.rows.Count <= 3 Then
                            If t.rows.AllowBreakAcrossPages <> False Then t.rows.AllowBreakAcrossPages = False
                            KeepRowsTogether doc, t
                        End If
                        Exit For
                    End If
                    If Not IsSignNote(s) Then caps = IsAllCaps(s)
                End If
            Next p
        End If
    Next t
done:
End Sub

' ------------------------------------------------------------ Chu ky go ngoai bang
' Van ban chep tu noi khac hay mat bang chu ky: "Noi nhan" + cac muc "- ...", roi "T/M ..." / chuc vu / ho ten
' thanh cac doan lien nhau. Dung lai bang 2 cot: trai = Noi nhan, phai = tham quyen, chuc vu, ho ten.

Private Function ParaLines(ByVal p As Paragraph) As Collection
    Dim c As New Collection, v As Variant, raw As String
    raw = Replace(Replace(Replace(p.Range.text, vbCr, ""), Chr(12), ""), Chr(7), "")
    For Each v In Split(raw, Chr(11))
        c.Add CleanText(CStr(v))
    Next v
    Set ParaLines = c
End Function

Private Function IsRecvItem(ByVal s As String) As Boolean
    IsRecvItem = (Left$(s, 1) = "-" Or Left$(s, 1) = "+" Or Left$(s, 1) = ChrW(8211))
End Function

Private Sub AddParaLines(ByVal p As Paragraph, ByVal dest As Collection, ByVal keepEmpty As Boolean)
    Dim v As Variant, lines As Collection
    Set lines = ParaLines(p)
    ' dong trong chua cho ky (giua chuc vu va ho ten) cung giu lai
    If keepEmpty And lines.Count = 0 Then dest.Add "": Exit Sub
    For Each v In lines
        If keepEmpty Or Len(CStr(v)) > 0 Then dest.Add CStr(v)
    Next v
End Sub

' "T/M BAN THUONG VU PHO BI THU" tren mot dong: tach theo tham quyen ky cua don vi trong Cai dat.
Private Function SplitAuthLine(ByVal s As String) As Collection
    Dim c As New Collection, uIdx As Variant, a As String, k As String
    s = CleanText(s)
    Set SplitAuthLine = c
    If mBlock >= BLOCK_DANG Then
        k = ToneKey(s)
        For Each uIdx In UnitOrder(mBlock)
            a = JoinKey(SplitLines(GetUnitAt(mBlock, CLng(uIdx), "THAMQUYEN")))
            If Len(a) > 0 And Len(k) > Len(a) + 1 Then
                If Left$(k, Len(a) + 1) = a & " " Then
                    c.Add Left$(s, Len(a))           ' ToneKey giu nguyen do dai chu
                    c.Add Trim$(Mid$(s, Len(a) + 1))
                    Exit Function
                End If
            End If
        Next uIdx
    End If
    c.Add s
End Function

' Noi nhan va chu ky go chung dong, day sang phai bang nhieu dau cach / Tab:
'   "Noi nhan:<cach>CHANH VAN PHONG", "- Mat tran ...;<cach>Nguyen Van Tuan"
' Cat phan ben phai ra, dat ngay duoi muc Noi nhan cuoi cung (chuc vu, dong trong, ho ten) de dung bang chu ky.
Private Sub SplitSpacedSignature(ByVal doc As Document, ByVal hE As Long)
    Dim p As Paragraph, recv As Paragraph, lastItem As Paragraph, n As Long, s As String, raw As String
    Dim gap As Long, rightTxt As String, parts As New Collection, cuts As New Collection, k As Long, ins As String, cv As Variant
    Dim h As Long
    On Error GoTo done
    Set p = MainLastPara(doc, hE)
    Do While Not p Is Nothing
        n = n + 1
        If n > 40 Or p.Range.Start < hE Then Exit Sub
        If Not p.Range.Information(wdWithInTable) Then
            If IsRecvLabel(PText(p)) Then Set recv = p: Exit Do
        End If
        Set p = p.Previous
    Loop
    If recv Is Nothing Then Exit Sub
    SplitLabelItem recv
    Set recv = doc.Range(recv.Range.Start, recv.Range.Start).Paragraphs(1)
    ' dong "Noi nhan" va cac muc phia duoi
    Set p = recv
    n = 0
    Do While Not p Is Nothing
        n = n + 1
        If n > 30 Then Exit Do
        If p.Range.Information(wdWithInTable) Then Exit Do
        s = PText(p)
        If p.Range.Start <> recv.Range.Start Then
            If Len(s) = 0 Then Exit Do
            If Not IsRecvItem(s) Then Exit Do
        End If
        raw = p.Range.text
        If Right$(raw, 1) = vbCr Then raw = Left$(raw, Len(raw) - 1)
        gap = SignGap(raw)
        If gap > 0 Then
            rightTxt = CleanText(Mid$(raw, gap))
            If Len(rightTxt) > 0 And Len(rightTxt) <= 60 Then
                parts.Add rightTxt
                h = p.Range.Start + HiddenLead(p)
                cuts.Add Array(h + gap - 1, h + Len(raw))
            End If
        End If
        Set lastItem = p
        Set p = p.Next
    Loop
    If parts.Count = 0 Or lastItem Is Nothing Then Exit Sub
    If Not IsAllCaps(CStr(parts(1))) Then Exit Sub     ' dong dau ben phai phai la tham quyen / chuc vu
    If HoldsDrawing(doc.Range(recv.Range.Start, lastItem.Range.End)) Then Exit Sub      ' se khong dung duoc bang (BuildSignatureTable)
    ' chen phan chu ky duoi muc cuoi (truoc khi cat, vi tri muc cuoi chua doi), roi cat tu duoi len
    For k = 1 To parts.Count
        If k = parts.Count And k > 1 And Not IsAllCaps(CStr(parts(k))) Then ins = ins & vbCr & vbCr & vbCr
        ins = ins & vbCr & CStr(parts(k))
    Next k
    doc.Range(lastItem.Range.End - 1, lastItem.Range.End - 1).InsertAfter ins
    For k = cuts.Count To 1 Step -1
        cv = cuts(k)
        doc.Range(cv(0), cv(1)).text = ""
    Next k
    AddFix U("Ph\u1EA7n ch\u1EEF k\u00FD g\u00F5 chung d\u00F2ng v\u1EDBi N\u01A1i nh\u1EADn (\u0111\u1EA9y sang ph\u1EA3i b\u1EB1ng d\u1EA5u c\u00E1ch): t\u00E1ch ra \u0111\u1EC3 d\u1EF1ng b\u1EA3ng ch\u1EEF k\u00FD.")
done:
End Sub

' Vi tri (1-based) bat dau khoang trong dai (>= 4 dau cach hoac co Tab) giua chu ben trai va chu ben phai; 0 neu khong co.
Private Function SignGap(ByVal raw As String) As Long
    Dim i As Long, j As Long, ch As String, seenText As Boolean
    i = 1
    Do While i <= Len(raw)
        ch = Mid$(raw, i, 1)
        If ch = " " Or ch = vbTab Or ch = ChrW(160) Then
            j = i
            Do While j <= Len(raw)
                ch = Mid$(raw, j, 1)
                If ch <> " " And ch <> vbTab And ch <> ChrW(160) Then Exit Do
                j = j + 1
            Loop
            If seenText And j <= Len(raw) And Len(Trim$(Left$(raw, i - 1))) >= 4 And (j - i >= 4 Or InStr(Mid$(raw, i, j - i), vbTab) > 0) Then
                SignGap = i
                Exit Function
            End If
            i = j
        Else
            seenText = True
            i = i + 1
        End If
    Loop
End Function

' Ky truc tiep (khong co T/M, K/T...): dong in hoa ngan ngay sau danh sach Noi nhan la chuc vu nguoi ky
' (VD "CHANH VAN PHONG", "TRUONG BAN", "BI THU").
Private Function DirectSignAfterRecipients(ByVal doc As Document, ByVal hE As Long) As Paragraph
    Dim p As Paragraph, recv As Paragraph, n As Long, s As String
    Set p = MainLastPara(doc, hE)
    Do While Not p Is Nothing
        n = n + 1
        If n > 40 Or p.Range.Start < hE Then Exit Function
        If Not p.Range.Information(wdWithInTable) Then
            If IsRecvLabel(PText(p)) Then Set recv = p: Exit Do
        End If
        Set p = p.Previous
    Loop
    If recv Is Nothing Then Exit Function
    Set p = recv.Next
    n = 0
    Do While Not p Is Nothing
        n = n + 1
        If n > 25 Then Exit Function
        If p.Range.Information(wdWithInTable) Then Exit Function
        s = PText(p)
        If Len(s) > 0 And Not IsRecvItem(s) Then
            If IsAllCaps(s) And Len(s) <= 60 And Not IsKnownTitle(s) Then Set DirectSignAfterRecipients = p
            Exit Function
        End If
        Set p = p.Next
    Loop
End Function

Private Function BuildSignatureTable(ByVal doc As Document, ByVal header As Table) As Table
    Dim p As Paragraph, q As Paragraph, auth As Paragraph, lastP As Paragraph, recv As Paragraph, recvEnd As Paragraph
    Dim s As String, n As Long, hE As Long, st As Long, en As Long, seenName As Boolean, recvBefore As Boolean
    Dim L As New Collection, r As New Collection, v As Variant, t As Table, lines As Collection
    On Error GoTo done
    If Not header Is Nothing Then hE = header.Range.End
    SplitSpacedSignature doc, hE

    ' 1. Dong tham quyen ky (T/M, K/T, TM., KT....) cuoi cung, ngoai bang, trong 40 doan cuoi
    Set p = MainLastPara(doc, hE)
    Do While Not p Is Nothing
        n = n + 1
        If n > 40 Then Exit Do
        If p.Range.Start < hE Then Exit Do
        If Not p.Range.Information(wdWithInTable) Then
            Set lines = ParaLines(p)
            s = "": If lines.Count > 0 Then s = lines(1)
            If IsAuthorityLine(s) And Len(s) <= 80 Then Set auth = p: Exit Do
        End If
        Set p = p.Previous
    Loop
    If auth Is Nothing Then Set auth = DirectSignAfterRecipients(doc, hE)
    If auth Is Nothing Then Exit Function

    ' 2. Chuc vu (in hoa), dong trong, "(da ky)", ho ten
    Set lastP = auth
    Set q = auth.Next
    n = 0
    Do While Not q Is Nothing
        n = n + 1
        If n > 12 Or seenName Then Exit Do
        If q.Range.Information(wdWithInTable) Or q.Format.PageBreakBefore Then Exit Do
        If InStr(q.Range.text, Chr(12)) > 0 Then Exit Do
        s = PText(q)
        If Len(s) = 0 Then
            ' dong trong chua cho ky: nhan neu con dong chu ky phia sau
        ElseIf IsRecvLabel(s) Or IsRecvItem(s) Then
            Exit Do
        ElseIf IsAllCaps(s) And Len(s) <= 60 Then
            Set lastP = q
        ElseIf IsSignNote(s) Then
            Set lastP = q
        ElseIf Len(s) <= 40 Then
            Set lastP = q
            seenName = True
        Else
            Exit Do
        End If
        Set q = q.Next
    Loop

    ' 3. Noi nhan: ngay phia tren (chi co cac muc "- ...") hoac ngay phia duoi phan chu ky
    Set q = auth.Previous
    n = 0
    Do While Not q Is Nothing
        n = n + 1
        If n > 30 Then Exit Do
        If q.Range.Information(wdWithInTable) Then Exit Do
        s = PText(q)
        If IsRecvLabel(s) Then Set recv = q: recvBefore = True: Exit Do
        If Len(s) > 0 And Not IsRecvItem(s) Then Exit Do
        Set q = q.Previous
    Loop
    If recv Is Nothing Then
        Set q = lastP.Next
        n = 0
        Do While Not q Is Nothing
            n = n + 1
            If n > 4 Then Exit Do
            If q.Range.Information(wdWithInTable) Then Exit Do
            s = PText(q)
            If IsRecvLabel(s) Then Set recv = q: Exit Do
            If Len(s) > 0 Then Exit Do
            Set q = q.Next
        Loop
        If Not recv Is Nothing Then
            Set recvEnd = recv
            Set q = recv.Next
            n = 0
            Do While Not q Is Nothing
                n = n + 1
                If n > 25 Then Exit Do
                If q.Range.Information(wdWithInTable) Then Exit Do
                s = PText(q)
                If Len(s) > 0 And Not IsRecvItem(s) Then Exit Do
                If Len(s) > 0 Then Set recvEnd = q
                Set q = q.Next
            Loop
        End If
    End If

    ' 4. Gom chu
    If Not recv Is Nothing Then
        Set q = recv
        Do While Not q Is Nothing
            AddParaLines q, L, False
            If recvBefore Then
                If q.Next.Range.Start >= auth.Range.Start Then Exit Do
            ElseIf q.Range.Start >= recvEnd.Range.Start Then
                Exit Do
            End If
            Set q = q.Next
        Loop
    End If
    Set q = auth
    Do While Not q Is Nothing
        If q.Range.Start = auth.Range.Start And InStr(q.Range.text, Chr(11)) = 0 Then
            For Each v In SplitAuthLine(PText(q))
                r.Add CStr(v)
            Next v
        Else
            AddParaLines q, r, True
        End If
        If q.Range.Start >= lastP.Range.Start Then Exit Do
        Set q = q.Next
    Loop

    ' 5. Thay cac doan bang bang
    If recvBefore Then st = recv.Range.Start Else st = auth.Range.Start
    If Not recv Is Nothing And Not recvBefore Then en = recvEnd.Range.End Else en = lastP.Range.End
    If HoldsDrawing(doc.Range(st, en)) Then
        AddWarning U("Ph\u1EA7n N\u01A1i nh\u1EADn, ch\u1EEF k\u00FD g\u00F5 ngo\u00E0i b\u1EA3ng, c\u00F3 \u1EA3nh / khung ch\u1EEF / con d\u1EA5u (h\u00ECnh) n\u1EB1m \u1EDF \u0111\u00F3: gi\u1EEF nguy\u00EAn, kh\u00F4ng d\u1EF1ng b\u1EA3ng ch\u1EEF k\u00FD (\u0111\u1EC3 kh\u00F4ng m\u1EA5t h\u00ECnh).")
        If doc.Range(st, st).PageSetup.TextColumns.Count > 1 Or HoldsTextBox(doc.Range(st, en)) Then KeepTailAsIs doc, st, en
        Exit Function
    End If
    doc.Range(st, en - 1).text = ""
    Set p = doc.Range(st, st).Paragraphs(1)
    p.Range.ListFormat.RemoveNumbers
    With p.Format
        .Alignment = wdAlignParagraphLeft
        .leftIndent = 0
        .RightIndent = 0
        .FirstLineIndent = 0
        .SpaceBefore = 0
        .SpaceAfter = 0
        .Borders.Enable = False
    End With
    ' Ngay tren la mot bang khac (bang lich, so lieu): chua mot dong trong, neu khong Word nhap hai bang lam mot
    If st > 0 Then
        If doc.Range(st - 1, st - 1).Information(wdWithInTable) Then
            doc.Range(st, st).InsertParagraphBefore
            Set p = doc.Range(st + 1, st + 1).Paragraphs(1)
        End If
    End If
    Set t = doc.Tables.Add(p.Range, 1, 2)
    t.Borders.Enable = False
    AppendToCell t.Cell(1, 1), L
    AppendToCell t.Cell(1, 2), r
    AddFix U("Ph\u1EA7n N\u01A1i nh\u1EADn, ch\u1EEF k\u00FD g\u00F5 ngo\u00E0i b\u1EA3ng: d\u1EF1ng b\u1EA3ng ch\u1EEF k\u00FD (tr\u00E1i: N\u01A1i nh\u1EADn; ph\u1EA3i: th\u1EA9m quy\u1EC1n, ch\u1EE9c v\u1EE5, h\u1ECD t\u00EAn).")
    Set BuildSignatureTable = t
done:
End Function

' Phan chu ky chia cot, ten nguoi ky nam trong khung chu ve (van ban chuyen tu PDF), hoac hai cot go bang dau cach: tung dong da duoc
' dat khop voi hinh bang tay, doi co chu hay gian dong la chong len nhau -> khong dung toi.
Private Sub KeepTailAsIs(ByVal doc As Document, ByVal st As Long, ByVal en As Long)
    If gCheckOnly Then Exit Sub             ' chi kiem tra: van can nhan ra tung dong la thanh phan gi
    Set mKeepTail = doc.Range(st, en)
    mLooseSign = True
End Sub

Private Function InKeptTail(ByVal pos As Long) As Boolean
    If mKeepTail Is Nothing Then Exit Function
    InKeptTail = (pos >= mKeepTail.Start And pos < mKeepTail.End)
End Function

' ------------------------------------------------------------ Hai nguoi ky go bang dau cach / Tab
' VD bang cham diem: "XAC NHAN CUA THUONG TRUC CAP UY      CHANH VAN PHONG", "      PHO BI THU", dong trong,
' "      Nguyen Van A <Tab><Tab>     Tran Van B". Don khoang trang se don hai ten vao nhau -> dung bang 2 cot
' khong vien: moi doan la mot dong cua ca hai cot (de ho ten hai ben ngang nhau), chua 3 dong trong de ky.
Private Function BuildTwoSignerTable(ByVal doc As Document, ByVal header As Table) As Table
    Dim p As Paragraph, lastP As Paragraph, head As Paragraph, n As Long, hE As Long
    Dim L As New Collection, r As New Collection, lp As String, rp As String, lead As Long, k As Long
    Dim blankRun As Long, i As Long, st As Long, en As Long, t As Table, nL As Long, nR As Long
    On Error GoTo done
    If Not header Is Nothing Then hE = header.Range.End
    Set lastP = MainLastPara(doc, hE)
    ' bo cac doan trong cuoi
    Do While Not lastP Is Nothing
        n = n + 1
        If n > 10 Or lastP.Range.Start < hE Then Exit Function
        If lastP.Range.Information(wdWithInTable) Then Exit Function
        If Len(PText(lastP)) > 0 Then Exit Do
        Set lastP = lastP.Previous
    Loop
    If lastP Is Nothing Then Exit Function
    ' do nguoc len: dong dau khoi la dong co 2 phan in hoa cach nhau bang khoang trang lon
    Set p = lastP
    n = 0
    Do While Not p Is Nothing
        n = n + 1
        If n > 15 Or p.Range.Start < hE Then Exit Do
        If p.Range.Information(wdWithInTable) Then Exit Do
        If Len(PText(p)) > 0 Then
            k = SplitSignLine(p.Range.text, lp, rp, lead)
            If k = 0 Then Exit Do
            If k = 2 And IsAllCaps(lp) And IsAllCaps(rp) Then Set head = p
        End If
        Set p = p.Previous
    Loop
    If head Is Nothing Then Exit Function
    If head.Range.Start = lastP.Range.Start Then Exit Function
    ' gom tung doan thanh mot dong cua hai cot
    Set p = head
    Do While Not p Is Nothing
        If Len(PText(p)) = 0 Then
            L.Add "": r.Add "": blankRun = blankRun + 1
        Else
            k = SplitSignLine(p.Range.text, lp, rp, lead)
            If k = 1 Then
                If lead >= 30 Or p.Format.Alignment = wdAlignParagraphRight Then rp = lp: lp = "" Else rp = ""
            End If
            ' ho ten (chu thuong): chua du 3 dong trong de ky
            If (Len(lp) > 0 And Not IsAllCaps(lp) And Not IsSignNote(lp)) Or (Len(rp) > 0 And Not IsAllCaps(rp) And Not IsSignNote(rp)) Then
                For i = blankRun + 1 To 3
                    L.Add "": r.Add ""
                Next i
            End If
            L.Add lp: r.Add rp: blankRun = 0
            If Len(lp) > 0 Then nL = nL + 1
            If Len(rp) > 0 Then nR = nR + 1
        End If
        If p.Range.Start >= lastP.Range.Start Then Exit Do
        Set p = p.Next
    Loop
    If nL < 2 Or nR < 2 Then Exit Function          ' moi ben it nhat chuc danh + ho ten
    ' bo dong trong thua o cuoi hai cot
    Do While L.Count > 0
        If Len(L(L.Count)) > 0 Or Len(r(r.Count)) > 0 Then Exit Do
        L.Remove L.Count: r.Remove r.Count
    Loop
    st = head.Range.Start
    en = lastP.Range.End
    If HoldsDrawing(doc.Range(st, en)) Then
        AddWarning U("Ph\u1EA7n ch\u1EEF k\u00FD c\u1EE7a hai ng\u01B0\u1EDDi g\u00F5 b\u1EB1ng d\u1EA5u c\u00E1ch / Tab, c\u00F3 \u1EA3nh / khung ch\u1EEF / con d\u1EA5u (h\u00ECnh) n\u1EB1m \u1EDF \u0111\u00F3: gi\u1EEF nguy\u00EAn, kh\u00F4ng d\u1EF1ng b\u1EA3ng ch\u1EEF k\u00FD (\u0111\u1EC3 kh\u00F4ng m\u1EA5t h\u00ECnh).")
        KeepTailAsIs doc, st, en
        Exit Function
    End If
    doc.Range(st, en - 1).text = ""
    Set p = doc.Range(st, st).Paragraphs(1)
    p.Range.ListFormat.RemoveNumbers
    With p.Format
        .Alignment = wdAlignParagraphLeft
        .leftIndent = 0
        .RightIndent = 0
        .FirstLineIndent = 0
        .SpaceBefore = 0
        .SpaceAfter = 0
        .Borders.Enable = False
    End With
    ' ngay tren la mot bang khac (bang cham diem): chua mot dong trong, neu khong Word nhap hai bang lam mot
    If st > 0 Then
        If doc.Range(st - 1, st - 1).Information(wdWithInTable) Then
            doc.Range(st, st).InsertParagraphBefore
            Set p = doc.Range(st + 1, st + 1).Paragraphs(1)
        End If
    End If
    ' moi dong mot hang: dong chuc danh dai tu xuong dong thi ca hang cao len, ho ten hai ben van ngang nhau
    Set t = doc.Tables.Add(p.Range, L.Count, 2)
    t.Borders.Enable = False
    For i = 1 To L.Count
        t.Cell(i, 1).Range.text = L(i)
        t.Cell(i, 2).Range.text = r(i)
    Next i
    AddFix U("Ph\u1EA7n hai ng\u01B0\u1EDDi k\u00FD g\u00F5 b\u1EB1ng d\u1EA5u c\u00E1ch / Tab: d\u1EF1ng b\u1EA3ng ch\u1EEF k\u00FD 2 c\u1ED9t (h\u1ECD t\u00EAn hai b\u00EAn ngang nhau).")
    Set BuildTwoSignerTable = t
done:
End Function

' Mot dong chu ky go tay: 2 = hai phan cach nhau bang khoang trang lon (lp | rp), 1 = mot phan (lp; lead = do thut
' dau dong tinh bang so dau cach, Tab = 8), 0 = khong phai dong chu ky (qua dai, hon 2 phan).
Private Function SplitSignLine(ByVal raw As String, ByRef lp As String, ByRef rp As String, ByRef lead As Long) As Long
    Dim i As Long, ch As String, core As String, g As Long
    lp = "": rp = "": lead = 0
    raw = Replace(Replace(Replace(raw, vbCr, ""), Chr(7), ""), ChrW(160), " ")
    For i = 1 To Len(raw)
        ch = Mid$(raw, i, 1)
        If ch = " " Then
            lead = lead + 1
        ElseIf ch = vbTab Then
            lead = lead + 8
        Else
            Exit For
        End If
    Next i
    core = Trim$(Replace(Mid$(raw, i), vbTab, "    "))
    If Len(core) = 0 Then Exit Function
    g = SignGap(core)
    If g > 0 Then
        lp = CleanText(Left$(core, g - 1))
        rp = Trim$(Mid$(core, g))
        If SignGap(rp) > 0 Then Exit Function
        rp = CleanText(rp)
        If Len(lp) > 60 Or Len(rp) > 60 Or Len(rp) = 0 Then Exit Function
        SplitSignLine = 2
    Else
        lp = CleanText(core)
        If Len(lp) > 60 Then Exit Function
        SplitSignLine = 1
    End If
End Function
' O chu ky moi co tham quyen / chuc vu, chua co ho ten: neu khop mot don vi trong Cai dat thi them chuc vu
' (khi thieu) va ho ten nguoi ky cua don vi do.
Private Sub FillSignFromConfig(ByVal doc As Document, ByVal c As Cell)
    Dim p As Paragraph, s As String, capsKey As String, lastCaps As Paragraph, uIdx As Variant
    Dim a As String, pz As String, nm As String, addPos As String, posC As Collection, txt As String
    Dim r As Range, v As Variant
    On Error GoTo done
    If mBlock < BLOCK_DANG Then Exit Sub
    For Each p In c.Range.Paragraphs
        s = PText(p)
        If Len(s) > 0 Then
            If Not IsAllCaps(s) Then Exit Sub          ' da co ho ten / ghi chu: giu nguyen
            capsKey = capsKey & " " & s
            Set lastCaps = p
        End If
    Next p
    If lastCaps Is Nothing Then Exit Sub
    capsKey = ToneKey(capsKey)
    For Each uIdx In UnitOrder(mBlock)
        a = JoinKey(SplitLines(GetUnitAt(mBlock, CLng(uIdx), "THAMQUYEN")))
        Set posC = SplitLines(GetUnitAt(mBlock, CLng(uIdx), "CHUCVU"))
        pz = JoinKey(posC)
        nm = Trim$(GetUnitAt(mBlock, CLng(uIdx), "HOTEN"))
        addPos = ""
        If Len(a) + Len(pz) = 0 Then GoTo NextU
        If capsKey = Trim$(a & " " & pz) Then
            ' du tham quyen va chuc vu
        ElseIf Len(a) > 0 And Len(pz) > 0 And capsKey = a Then
            For Each v In posC
                addPos = addPos & vbCr & UCase$(CStr(v))
            Next v
        Else
            GoTo NextU
        End If
        If Len(nm) = 0 And Len(addPos) = 0 Then Exit Sub
        txt = addPos
        If Len(nm) > 0 Then txt = txt & vbCr & vbCr & vbCr & vbCr & vbCr & nm
        ' bo dong trong thua cuoi o roi them chuc vu / 4 dong trong / ho ten
        If lastCaps.Range.End < c.Range.End Then doc.Range(lastCaps.Range.End - 1, c.Range.End - 1).text = ""
        Set r = c.Range
        r.MoveEnd wdCharacter, -1
        r.InsertAfter txt
        AddFix U("Th\u00EAm ") & IIf(Len(addPos) > 0, U("ch\u1EE9c v\u1EE5") & IIf(Len(nm) > 0, ", ", ""), "") & _
               IIf(Len(nm) > 0, U("h\u1ECD t\u00EAn ng\u01B0\u1EDDi k\u00FD (") & nm & ")", "") & U(" theo C\u00E0i \u0111\u1EB7t \u0111\u01A1n v\u1ECB ") & UnitLabel(mBlock, CLng(uIdx)) & "."
        Exit Sub
NextU:
    Next uIdx
done:
End Sub

Private Sub FormatRecipientsCell(ByVal c As Cell)
    Dim p As Paragraph, s As String
    SplitCellLineBreaks c
    For Each p In c.Range.Paragraphs
        If IsRecvLabel(PText(p)) Then SplitLabelItem p: Exit For
    Next p
    TidyRecipients c
    For Each p In c.Range.Paragraphs
        s = PText(p)
        If Len(s) > 0 Then CheckNote IIf(IsRecvLabel(s), "NNNHAN", "NNDONG"), s
        If IsRecvLabel(s) Then
            FormatRecipientLabel p
        Else
            FmtPara p, Pf.RecvListSize, False, False, False, wdAlignParagraphLeft
        End If
    Next p
End Sub

' "Noi nhan:      - Ban Noi chinh Tinh uy," chung mot doan (muc dau tien viet lien, hoac day xuong dong bang dau cach): tach
' muc do thanh dong rieng, neu khong no mang dinh dang cua chu "Noi nhan:" (to hon cac muc duoi).
Private Sub SplitLabelItem(ByVal p As Paragraph)
    Dim doc As Document, raw As String, ch As String, a As Long, b As Long, h As Long
    On Error GoTo done
    Set doc = p.Range.Document
    raw = p.Range.text
    a = LeadOffset(raw) + Len(U("N\u01A1i nh\u1EADn"))               ' ky tu ngay sau chu "Noi nhan" (roi sau dau hai cham)
    b = a
    Do While b <= Len(raw)
        ch = Mid$(raw, b, 1)
        If ch = ":" Then
            a = b + 1
        ElseIf ch <> " " And ch <> vbTab And ch <> ChrW(160) Then
            Exit Do
        End If
        b = b + 1
    Loop
    If b > Len(raw) Then Exit Sub
    If ch <> "-" And ch <> "+" And ch <> ChrW(8211) Then Exit Sub
    If Len(CleanText(Mid$(raw, b + 1))) < 2 Then Exit Sub
    If Mid$(raw, a - 1, 1) <> ":" And b - a < 4 Then Exit Sub       ' "Noi nhan - ..." khong co dau hai cham: khong chac
    h = p.Range.Start + HiddenLead(p)
    If doc.Range(h + b - 1, h + b).text <> ch Then Exit Sub         ' doan co truong, hinh neo giua doan: vi tri lech
    doc.Range(h + a - 1, h + b - 1).text = vbCr
    AddFix U("N\u01A1i nh\u1EADn: t\u00E1ch m\u1EE5c \u0111\u1EA7u ti\u00EAn (g\u00F5 chung d\u00F2ng v\u1EDBi ch\u1EEF ""N\u01A1i nh\u1EADn:"") th\u00E0nh d\u00F2ng ri\u00EAng."), _
        U("2|NNDONG|m\u1EE5c \u0111\u1EA7u ti\u00EAn g\u00F5 chung d\u00F2ng v\u1EDBi ch\u1EEF ""N\u01A1i nh\u1EADn:""|Ch\u1EEF ""N\u01A1i nh\u1EADn:"" \u0111\u1EE9ng ri\u00EAng m\u1ED9t d\u00F2ng, m\u1ED7i n\u01A1i nh\u1EADn m\u1ED9t d\u00F2ng b\u00EAn d\u01B0\u1EDBi.")
done:
End Sub

' Noi nhan xuong dong bang Shift+Enter (ca danh sach la mot doan, bi dinh dang dam nghieng nhu chu "Noi nhan:"):
' doi moi cho ngat dong thanh ngat doan. Tim tung cho (khong ReplaceAll) de giu Ctrl+Z.
Private Sub SplitCellLineBreaks(ByVal c As Cell)
    Dim r As Range, n As Long, guard As Long
    On Error GoTo done
    If InStr(c.Range.text, Chr(11)) = 0 Then Exit Sub
    Do
        guard = guard + 1
        If guard > 80 Then Exit Do
        Set r = c.Range.Duplicate
        With r.Find
            .ClearFormatting
            .text = "^l"
            .Forward = True
            .Wrap = wdFindStop
            .MatchWildcards = False
        End With
        If Not r.Find.Execute Then Exit Do
        If r.Start < c.Range.Start Or r.End > c.Range.End Then Exit Do
        r.text = vbCr
        n = n + 1
    Loop
    If n > 0 Then AddFix U("N\u01A1i nh\u1EADn: t\u00E1ch ") & n & U(" ch\u1ED7 ng\u1EAFt d\u00F2ng Shift+Enter th\u00E0nh t\u1EEBng d\u00F2ng.")
done:
End Sub

' Danh sach Noi nhan ve dang chuan: "- " go tay sat le trai (khong dung gach dau dong tu dong, khong
' Tab), bo muc trong, cac muc ket thuc bang ";", muc cuoi bang ".". Sua dung tung ky tu de giu Ctrl+Z.
' Ca khoi dang cung dung ";" (khong dung "," nhu mau HD 05): nguoi dung da chon ngay 17/12/2026.
Private Sub TidyRecipients(ByVal c As Cell)
    Dim doc As Document, p As Paragraph, s As String, raw As String, i As Long, k As Long, st As Long
    Dim lt As Long, ls As String, nList As Long, nEmpty As Long, nPunct As Long, lastIdx As Long
    Dim ch As String, isLast As Boolean, r As Range, seen As Boolean
    On Error Resume Next
    Set doc = c.Range.Document
    ' 1. gach dau dong / so tu dong -> go tay
    For Each p In c.Range.Paragraphs
        lt = p.Range.ListFormat.ListType
        If lt <> wdListNoNumbering Then
            ls = p.Range.ListFormat.ListString
            If lt = wdListBullet Or lt = wdListPictureBullet Or Len(ls) = 0 Then
                ls = "-"
            ElseIf (AscW(Left$(ls, 1)) And &HFFFF&) > 127 And Not IsVietLetter(Left$(ls, 1)) Then
                ls = "-"
            End If
            p.Range.ListFormat.RemoveNumbers
            s = PText(p)
            st = p.Range.Start + HiddenLead(p)
            If Len(s) > 0 And Not IsRecvLabel(s) Then doc.Range(st, st).InsertBefore ls & " "
            nList = nList + 1
        End If
    Next p
    ' 2. muc trong (chi co dau gach hoac rong) sau "Noi nhan"
    For i = c.Range.Paragraphs.Count To 2 Step -1
        Set p = c.Range.Paragraphs(i)
        s = PText(p)
        ' dong trong mang hinh ve (dau ngoac moc...): xoa dong la mat hinh -> de nguyen
        If (Len(s) = 0 Or s = "-" Or s = "+") And p.Range.InlineShapes.Count = 0 And p.Range.ShapeRange.Count = 0 Then
            If i = c.Range.Paragraphs.Count Then
                ' doan cuoi o: xoa dau xuong dong cua doan truoc (dau cuoi o khong xoa duoc)
                doc.Range(c.Range.Paragraphs(i - 1).Range.End - 1, p.Range.End - 1).text = ""
            Else
                p.Range.text = ""
            End If
            ' chi kiem tra: dong trong o cuoi danh sach khong phai la loi
            If Len(s) > 0 Or seen Or Not gCheckOnly Then nEmpty = nEmpty + 1
        ElseIf Len(s) > 0 Then
            seen = True
        End If
    Next i
    ' 3. "-<Tab>", "-   ", "-Nhu" -> "- "; dau cau cuoi muc
    For i = 1 To c.Range.Paragraphs.Count
        If Len(PText(c.Range.Paragraphs(i))) > 0 Then lastIdx = i
    Next i
    For i = 2 To c.Range.Paragraphs.Count
        Set p = c.Range.Paragraphs(i)
        If IsRecvLabel(PText(p)) Then GoTo NextItem
        TrimLeadingBlanks doc, p
        raw = p.Range.text
        ch = Left$(raw, 1)
        If ch <> "-" And ch <> "+" Then GoTo NextItem
        st = p.Range.Start + HiddenLead(p)
        k = 1
        Do While k < Len(raw)
            Select Case Mid$(raw, k + 1, 1)
                Case " ", vbTab, ChrW(160): k = k + 1
                Case Else: Exit Do
            End Select
        Loop
        If Mid$(raw, 2, k - 1) <> " " Then doc.Range(st + 1, st + k).text = " "
        ' dau cuoi muc
        raw = p.Range.text
        Do While Len(raw) > 0 And InStr(vbCr & Chr(7) & " " & ChrW(160) & vbTab, Right$(raw, 1)) > 0
            raw = Left$(raw, Len(raw) - 1)
        Loop
        If Len(raw) < 3 Then GoTo NextItem
        isLast = (i = lastIdx)
        ch = Right$(raw, 1)
        Set r = doc.Range(st + Len(raw) - 1, st + Len(raw))
        If r.text <> ch Then GoTo NextItem
        If isLast Then
            If ch = "," Or ch = ";" Then
                r.text = ".": nPunct = nPunct + 1
            ElseIf InStr(".:!?", ch) = 0 Then
                r.InsertAfter ".": nPunct = nPunct + 1
            End If
        Else
            If ch = "," Then
                r.text = ";": nPunct = nPunct + 1
            ElseIf InStr(".:;!?", ch) = 0 Then
                r.InsertAfter ";": nPunct = nPunct + 1
            End If
        End If
NextItem:
    Next i
    If nEmpty > 0 Then CheckLine U("2|NNDONG|c\u00F3 ") & nEmpty & U(" m\u1EE5c tr\u1ED1ng|B\u1ECF c\u00E1c d\u00F2ng ch\u1EC9 c\u00F3 d\u1EA5u g\u1EA1ch ho\u1EB7c \u0111\u1EC3 tr\u1ED1ng.")
    If nPunct > 0 Then CheckLine U("1|NNDONG|d\u1EA5u cu\u1ED1i ") & nPunct & U(" m\u1EE5c ch\u01B0a \u0111\u00FAng|C\u00E1c m\u1EE5c k\u1EBFt th\u00FAc b\u1EB1ng d\u1EA5u "";"", m\u1EE5c cu\u1ED1i b\u1EB1ng d\u1EA5u ""."".")
    If nList > 0 Or nEmpty > 0 Or nPunct > 0 Then
        s = ""
        If nList > 0 Then s = s & U(", \u0111\u1ED5i g\u1EA1ch \u0111\u1EA7u d\u00F2ng t\u1EF1 \u0111\u1ED9ng th\u00E0nh g\u00F5 tay")
        If nEmpty > 0 Then s = s & U(", b\u1ECF ") & nEmpty & U(" m\u1EE5c tr\u1ED1ng")
        If nPunct > 0 Then s = s & U(", s\u1EEDa d\u1EA5u cu\u1ED1i ") & nPunct & U(" m\u1EE5c (c\u00E1c m\u1EE5c "";"", m\u1EE5c cu\u1ED1i ""."")")
        AddFix U("N\u01A1i nh\u1EADn: ") & Mid$(s, 3) & "."
    End If
End Sub

' Dong in hoa dau tien la quyen han ky (T/M..., K/T..., hoac chuc vu khi ky truc tiep): in dam.
' Cac dong chuc vu tiep theo: khoi dang in hoa dung (HD 05), khoi Nha nuoc in dam.
' Ho ten: in thuong, dam. "(chu ky)", "(da ky)": nghieng. "kiem": thuong.
' Bang chu ky nhieu hang: dong chu gan nhat trong cung cot o cac hang phia tren (side = -1) hoac phia duoi (side = 1) o c.
Private Function ColumnText(ByVal t As Table, ByVal c As Cell, ByVal side As Long) As String
    Dim x As Cell, p As Paragraph, s As String
    On Error GoTo done
    If t.rows.Count = 1 Then Exit Function
    For Each x In t.Range.Cells
        If x.ColumnIndex = c.ColumnIndex And Sgn(x.RowIndex - c.RowIndex) = side Then
            For Each p In x.Range.Paragraphs
                s = PText(p)
                If Len(s) > 0 Then ColumnText = s: If side = 1 Then Exit Function
            Next p
        End If
    Next x
done:
End Function

' afterCaps: dong ngay tren (o hang tren, cung cot) la chuc danh in hoa -> dong in hoa trong o nay la chuc vu, khong phai quyen han.
Private Sub FormatSignCell(ByVal doc As Document, ByVal c As Cell, ByVal afterCaps As Boolean)
    Dim p As Paragraph, s As String, seenFirst As Boolean, Z As Single
    seenFirst = afterCaps
    For Each p In c.Range.Paragraphs
        s = PText(p)
        If Len(s) = 0 Then
            Z = p.Range.Font.size                       ' dong trong nguoi soan thu nho cho vua trang: giu, khong thi cho ky rong ra
            If Z <= 0 Or Z > Pf.SignSize Then Z = Pf.SignSize
            FmtPara p, Z, False, False, False, wdAlignParagraphCenter
        ElseIf IsSignNote(s) Then
            CheckNote "KYGHICHU", s
            FmtPara p, Pf.SignSize, False, True, False, wdAlignParagraphCenter
        ElseIf LCase$(s) = U("ki\u00EAm") Then
            FmtPara p, Pf.SignSize, False, False, False, wdAlignParagraphCenter
        ElseIf IsDateLine(s) Then               ' "Kon Plong, ngay ... thang ... nam ..." ngay tren chu ky (ban tu danh gia, bien ban)
            CheckNote "KYGHICHU", s
            FmtPara p, Pf.DateSize, False, True, False, wdAlignParagraphCenter
        ElseIf IsAllCaps(s) Then
            CheckNote IIf(Not seenFirst Or AuthorityPrefixLength(s) > 0, "QUYENHAN", "CHUCVU"), s
            If AuthorityPrefixLength(s) > 0 Then FixAuthority doc, p
            If Not seenFirst Or AuthorityPrefixLength(s) > 0 Then
                FmtPara p, Pf.SignSize, True, False, False, wdAlignParagraphCenter
            Else
                FmtPara p, Pf.SignSize, Pf.PositionBold, False, False, wdAlignParagraphCenter
            End If
            seenFirst = True
        Else
            CheckNote "HOTEN", s
            FmtPara p, Pf.SignSize, True, False, False, wdAlignParagraphCenter
        End If
    Next p
End Sub

Private Sub FixAuthority(ByVal doc As Document, ByVal p As Paragraph)
    Dim s As String, n As Long, pre As String, st As Long, newPre As String
    s = PText(p)
    n = AuthorityPrefixLength(s)
    If n = 0 Then Exit Sub
    pre = UCase$(Left$(s, n))
    ' Theo co quan dung sau: "T/M dANG UY", "T/M CHI BO" giu cach viet dang; "TM. UY BAN NHAN DAN" theo
    ' Nha nuoc, ke ca khi van ban thuoc khoi khac (ban kiem diem co phan nhan xet cua chi bo, dang uy).
    Dim org As String, party As Boolean
    org = UCase$(CleanText(Mid$(s, n + 1)))
    If InStr(org, U("NH\u00C2N D\u00C2N")) > 0 Then
        party = False
    ElseIf InStr(org, U("\u0110\u1EA2NG")) > 0 Or StartsText(org, U("CHI \u1EE6Y")) Or StartsText(org, U("CHI U\u1EF6")) Or StartsText(org, U("CHI B\u1ED8")) Then
        party = True                ' ten ro la cua dang (BAN THUONG VU, BAN CHAP HANH... thi theo khoi van ban)
    Else
        party = Pf.isParty
    End If
    newPre = MapAuthority(pre, party)
    If Len(newPre) = 0 Or newPre = pre Then Exit Sub
    st = p.Range.Start + HiddenLead(p) + LeadOffset(p.Range.text) - 1
    doc.Range(st, st + n).text = newPre
    AddFix U("Quy\u1EC1n h\u1EA1n k\u00FD: \u0111\u1ED5i """) & pre & U(""" th\u00E0nh """) & newPre & U(""" theo kh\u1ED1i ") & BlockName(mBlock) & ".", _
        "1|QUYENHAN|ghi """ & pre & U(""", ph\u1EA3i l\u00E0 """) & newPre & """|" & IIf(party, U("Kh\u1ED1i \u0110\u1EA3ng ghi: T/M, K/T, T/L."), U("Kh\u1ED1i Nh\u00E0 n\u01B0\u1EDBc ghi: TM., KT., TL., TUQ., Q."))
End Sub

' ============================================================ Ten co quan dai

' So dong hien thi cua doan. Bo ky tu cuoi (dau doan / dau cuoi o) vi voi doan cuoi trong o bang
' Word tra ve 0 neu tinh ca dau cuoi o.
Private Function LinesOf(ByVal p As Paragraph) As Long
    Dim r As Range, n As Long
    On Error Resume Next
    Set r = p.Range.Duplicate
    r.MoveEnd wdCharacter, -1
    If r.End <= r.Start Then
        LinesOf = 1
        Exit Function
    End If
    n = r.ComputeStatistics(wdStatisticLines)
    If n < 1 Then n = 1
    LinesOf = n
End Function

Private Function MaxColumnIndex(ByVal t As Table) As Long
    Dim c As Cell
    For Each c In t.Range.Cells
        If c.ColumnIndex > MaxColumnIndex Then MaxColumnIndex = c.ColumnIndex
    Next c
End Function

Private Sub SetHeaderCols(ByVal t As Table, ByVal leftW As Single, ByVal totalW As Single)
    Dim c As Cell
    On Error Resume Next
    For Each c In t.Range.Cells
        If IsSpanCell(c) Then
            ' hang gop o (ten loai, trich yeu): giu nguyen
        ElseIf c.ColumnIndex = 1 Then
            c.width = leftW
        ElseIf c.ColumnIndex = 2 Then
            c.width = totalW - leftW
        End If
    Next c
End Sub

Private Function IsAgencyPara(ByVal s As String) As Boolean
    IsAgencyPara = IsAllCaps(s) And Not IsSeparatorLine(s) And Not IsNumberLine(s)
End Function

Private Function AgencyWraps(ByVal t As Table) As Boolean
    Dim c As Cell, p As Paragraph, s As String
    For Each c In t.Range.Cells
        If c.ColumnIndex = 1 And Not IsSpanCell(c) Then
            For Each p In c.Range.Paragraphs
                s = PText(p)
                If IsAgencyPara(s) Then
                    If LinesOf(p) > BreakCount(p) + 1 Then
                        AgencyWraps = True
                        Exit Function
                    End If
                End If
            Next p
        End If
    Next c
End Function

Private Function MottoFits(ByVal t As Table) As Boolean
    Dim c As Cell, p As Paragraph, s As String
    MottoFits = True
    For Each c In t.Range.Cells
        If c.ColumnIndex = 2 And Not IsSpanCell(c) Then
            For Each p In c.Range.Paragraphs
                s = PText(p)
                If IsMottoLine(s) Or IsQuocHieu(s) Or IsTieuNgu(s) Or IsDateLine(s) Then
                    If LinesOf(p) > BreakCount(p) + 1 Then
                        MottoFits = False
                        Exit Function
                    End If
                End If
            Next p
        End If
    Next c
End Function

Private Sub WidenLeft(ByVal t As Table, ByRef leftW As Single, ByVal totalW As Single)
    Dim stepW As Single
    stepW = MmToPt(2)
    Do While AgencyWraps(t)
        If leftW + stepW > totalW - MmToPt(60) Then Exit Do
        leftW = leftW + stepW
        SetHeaderCols t, leftW, totalW
        If Not MottoFits(t) Then
            leftW = leftW - stepW
            SetHeaderCols t, leftW, totalW
            Exit Do
        End If
    Loop
End Sub

Private Sub HandleLongNames(ByVal doc As Document, ByVal t As Table)
    Dim totalW As Single, leftW As Single, extra As Single
    Dim origW As Single, origL As Single
    If MaxColumnIndex(t) <> 2 Then Exit Sub
    totalW = UsableWidth(doc)
    On Error Resume Next
    origL = t.Cell(1, 1).width
    origW = origL + t.Cell(1, 2).width
    t.rows.leftIndent = 0
    On Error GoTo 0
    leftW = MmToPt(Pf.LeftColMm)
    SetHeaderCols t, leftW, totalW
    BalanceColumns t, leftW, totalW
    If Not MottoFits(t) Then FitMottoIntoMargin t, leftW, totalW, origW
    If Not AgencyWraps(t) Then Exit Sub

    ' 1) Noi cot ten co quan (khong de tieu de / Quoc hieu, ngay thang bi rot dong).
    WidenLeft t, leftW, totalW
    If Not AgencyWraps(t) Then
        If Abs(origL - leftW) > 1 Then AddFix U("T\u00EAn c\u01A1 quan d\u00E0i: n\u1EDBi r\u1ED9ng c\u1ED9t t\u00EAn c\u01A1 quan.")
        Exit Sub
    End If

    ' 2) Tach ten thanh nhieu dong tai XA, HUYEN, TINH... (cach trinh bay thong dung).
    SplitWrappingAgency doc, t
    If Not AgencyWraps(t) Then
        ' ten da ngat gon: chia lai hai cot tu dau (nhu lan chuan hoa sau se lam), neu khong cot trai van rong nhu luc ten con dai
        ' va dong ngay thang o cot phai bi rot dong
        leftW = MmToPt(Pf.LeftColMm)
        SetHeaderCols t, leftW, totalW
        BalanceColumns t, leftW, totalW
        If Not MottoFits(t) Then FitMottoIntoMargin t, leftW, totalW, origW
        If AgencyWraps(t) Then WidenLeft t, leftW, totalW
        Exit Sub
    End If

    ' 3) Van dai: theo lua chon o o "Ten dai".
    If GetLongNameMode() = LONGNAME_MARGIN Then
        extra = MmToPt(15)
        t.rows.leftIndent = -extra
        totalW = totalW + extra
        leftW = leftW + extra
        SetHeaderCols t, leftW, totalW
        WidenLeft t, leftW, totalW
        AddFix U("T\u00EAn c\u01A1 quan d\u00E0i: cho b\u1EA3ng ti\u00EAu \u0111\u1EC1 l\u1EA5n l\u1EC1 tr\u00E1i (t\u1ED1i \u0111a 15 mm), gi\u1EEF c\u1EE1 ch\u1EEF.")
    ElseIf Not Pf.isParty Then
        Pf = GetProfile(mBlock, True)
        FormatHeaderTable doc, t
        SetHeaderCols t, leftW, totalW
        WidenLeft t, leftW, totalW
        AddFix U("T\u00EAn c\u01A1 quan d\u00E0i: h\u1EA1 c\u1EE1 ch\u1EEF ph\u1EA7n \u0111\u1EA7u (Qu\u1ED1c hi\u1EC7u 12, Ti\u00EAu ng\u1EEF 13, t\u00EAn c\u01A1 quan 12).")
    End If
    If AgencyWraps(t) Then
        SplitWrappingAgency doc, t
        If AgencyWraps(t) Then AddWarning U("T\u00EAn c\u01A1 quan qu\u00E1 d\u00E0i, v\u1EABn b\u1ECB r\u1EDBt d\u00F2ng: n\u00EAn r\u00FAt g\u1ECDn ho\u1EB7c t\u1EF1 ng\u1EAFt d\u00F2ng (Shift+Enter).")
    End If
End Sub

' Quoc hieu van rot dong sau khi thu hep cot trai (tep .doc cu, che do tuong thich Word 2003 do chu rong hon):
' cho cot phai lan le phai tung 1 mm, toi da 10 mm. Khong duoc thi tra lai nhu cu.
Private Sub FitMottoIntoMargin(ByVal t As Table, ByVal leftW As Single, ByVal totalW As Single, ByVal origW As Single)
    Dim k As Long
    On Error GoTo done
    t.rows.Alignment = wdAlignRowLeft
    For k = 1 To 10
        SetHeaderCols t, leftW, totalW + MmToPt(k)
        If MottoFits(t) Then
            If Abs(origW - (totalW + MmToPt(k))) > 1 Then AddFix U("Qu\u1ED1c hi\u1EC7u b\u1ECB r\u1EDBt d\u00F2ng: cho b\u1EA3ng ti\u00EAu \u0111\u1EC1 l\u1EA5n l\u1EC1 ph\u1EA3i ") & k & " mm."
            Exit Sub
        End If
    Next k
    SetHeaderCols t, leftW, totalW
done:
End Sub

' Thu hep cot trai khi tieu de / Quoc hieu / ngay thang o cot phai bi rot dong.
Private Sub BalanceColumns(ByVal t As Table, ByRef leftW As Single, ByVal totalW As Single)
    Dim stepW As Single
    stepW = MmToPt(2)
    Do While Not MottoFits(t)
        If leftW - stepW < MmToPt(50) Then Exit Do
        leftW = leftW - stepW
        SetHeaderCols t, leftW, totalW
        If AgencyWraps(t) Then
            leftW = leftW + stepW
            SetHeaderCols t, leftW, totalW
            Exit Do
        End If
    Loop
End Sub

Private Sub SplitWrappingAgency(ByVal doc As Document, ByVal t As Table)
    Dim c As Cell, p As Paragraph, pos As Long, guard As Long, changed As Boolean
    For Each c In t.Range.Cells
        If c.ColumnIndex = 1 And Not IsSpanCell(c) Then
            For Each p In c.Range.Paragraphs
                If IsAgencyPara(PText(p)) Then
                    changed = False
                    guard = 0
                    Do While LinesOf(p) > BreakCount(p) + 1 And BreakCount(p) < 3 And guard < 4
                        pos = ChooseSplit(p.Range.text)
                        If pos <= 1 Then Exit Do
                        ' chi thay dung dau cach (doan co truong thi vi tri chuoi lech vi tri van ban)
                        pos = p.Range.Start + HiddenLead(p) + pos
                        If doc.Range(pos - 1, pos).text <> " " Then Exit Do
                        doc.Range(pos - 1, pos).text = Chr(11)
                        changed = True
                        guard = guard + 1
                    Loop
                    If changed Then AddFix U("T\u00EAn c\u01A1 quan d\u00E0i: t\u1EF1 ng\u1EAFt d\u00F2ng (") & PText(p) & ")."
                End If
            Next p
        End If
    Next c
End Sub

' Chon dau cach de ngat dong trong doan (da ngat) dai nhat: uu tien truoc XA, HUYEN, TINH...
' gan giua doan nhat; neu khong co thi dau cach gan giua nhat.
Private Function IsAdminUnitStart(ByVal s As String) As Boolean
    Dim w As Variant, up As String
    up = UCase$(Trim$(s)) & " "
    For Each w In Array(U("X\u00C3 "), U("PH\u01AF\u1EDCNG "), U("TH\u1ECA TR\u1EA4N "), U("\u0110\u1EB6C KHU "), U("HUY\u1EC6N "), U("QU\u1EACN "), U("TH\u1ECA X\u00C3 "), U("TH\u00C0NH PH\u1ED0 "), U("T\u1EC8NH "))
        If Left$(up, Len(w)) = w Then IsAdminUnitStart = True: Exit Function
    Next w
End Function

Private Function ChooseSplit(ByVal raw As String) As Long
    Dim words As Variant, i As Long, k As Long, best As Long, bestScore As Long, midPos As Long
    Dim up As String, n As Long, a As Long, b As Long, segStart As Long, j As Long

    n = Len(raw)
    Do While n > 0 And (Mid$(raw, n, 1) = vbCr Or Mid$(raw, n, 1) = Chr(7))
        n = n - 1
    Loop
    ' doan dai nhat giua cac dau ngat dong Chr(11)
    segStart = 1
    For j = 1 To n + 1
        If j = n + 1 Or Mid$(raw, j, 1) = Chr(11) Then
            If (j - segStart) > (b - a + 1) Then a = segStart: b = j - 1
            segStart = j + 1
        End If
    Next j
    If b - a < 4 Then Exit Function

    up = UCase$(raw)
    midPos = (a + b) \ 2
    bestScore = 100000
    words = Array(U(" X\u00C3 "), U(" PH\u01AF\u1EDCNG "), U(" TH\u1ECA TR\u1EA4N "), U(" \u0110\u1EB6C KHU "), U(" HUY\u1EC6N "), U(" QU\u1EACN "), U(" TH\u1ECA X\u00C3 "), U(" TH\u00C0NH PH\u1ED0 "), U(" T\u1EC8NH "))
    For i = LBound(words) To UBound(words)
        k = InStr(a, up, CStr(words(i)), vbBinaryCompare)
        Do While k > 0 And k + Len(words(i)) - 1 <= b
            If k > a + 2 Then
                If Abs(k - midPos) < bestScore Then bestScore = Abs(k - midPos): best = k
            End If
            k = InStr(k + 1, up, CStr(words(i)), vbBinaryCompare)
        Loop
    Next i
    If best = 0 Then
        For k = a + 1 To b - 1
            If Mid$(raw, k, 1) = " " Then
                If Abs(k - midPos) < bestScore Then bestScore = Abs(k - midPos): best = k
            End If
        Next k
    End If
    ChooseSplit = best
End Function
' ============================================================ Don van ban sao chep

' Van ban chep tu web, PDF, Zalo... hay bi: ngat dong thu cong (Shift+Enter) giua cau lam
' gian chu khi can deu; moi dong thanh mot doan; dong trong chen giua cac doan; khoang trang
' thua, dau cach cung, tab, gach noi mem; dau cach truoc dau cau; chu bi co gian, nang ha.
' Chi xu ly cac doan noi dung da duoc can deu (khong dung bang tieu de, bang chu ky,
' ten loai, trich yeu, muc luc), nen chay sau FormatBody.
Private Sub CleanCopiedText(ByVal doc As Document)
    Dim nBreak As Long, nJoin As Long, nSpace As Long, nEmpty As Long, s As String
    Dim nBorder As Long, nMark As Long
    On Error GoTo done
    nBreak = FixManualBreaks(doc)
    nEmpty = RemoveEmptyBodyParagraphs(doc)         ' truoc khi noi: cau bi tach doi co khi con chen dong trong o giua
    nJoin = JoinBrokenLines(doc)
    nSpace = CleanSpaces(doc)
    If Pf.isParty Then nMark = PartyEndMarks(doc)
done:
    If nMark > 0 Then AddFix U("Kh\u1ED1i \u0110\u1EA3ng: cu\u1ED1i v\u0103n b\u1EA3n d\u00F9ng d\u1EA5u ch\u1EA5m, \u0111\u1ED5i ""./."" th\u00E0nh ""."" (") & nMark & U(" ch\u1ED7).")
    If nBreak > 0 Then s = s & U(", b\u1ECF ") & nBreak & U(" d\u1EA5u ng\u1EAFt d\u00F2ng th\u1EE7 c\u00F4ng gi\u1EEFa c\u00E2u")
    If nJoin > 0 Then s = s & U(", n\u1ED1i ") & nJoin & U(" d\u00F2ng b\u1ECB t\u00E1ch th\u00E0nh \u0111o\u1EA1n ri\u00EAng")
    If nSpace > 0 Then s = s & U(", d\u1ECDn kho\u1EA3ng tr\u1EAFng th\u1EEBa \u1EDF ") & nSpace & U(" \u0111o\u1EA1n")
    If nEmpty > 0 Then s = s & U(", b\u1ECF ") & nEmpty & U(" d\u00F2ng tr\u1ED1ng")
    If Len(s) > 0 Then AddFix U("D\u1ECDn v\u0103n b\u1EA3n sao ch\u00E9p: ") & Mid$(s, 3) & "."
End Sub

' Khung vien doan (Borders: Box, Shadow...) dinh theo khi chep tu van ban khac: lam doan bi cach xa,
' co khung khi in. Bo het, tru duong ke do add-in tao (doan rong chi co vien duoi, xem FormatRule).
' Chi xet doan ngoai bang: trong bang, vien doan cuoi o la vien cua o.
' Nhanh: bo qua cac bang; vung nao ca vung khong co vien (doc mot lan cho ca vung) thi bo qua, con lai chia doi
' dan toi vung nho moi xet tung doan (van ban 4.000 doan nhieu bang: tu ~55 giay con vai giay).
Private Function ClearParaBorders(ByVal doc As Document) As Long
    Dim t As Table, pos As Long, n As Long
    On Error Resume Next
    For Each t In doc.Tables
        If t.Range.Start > pos Then ClearBordersIn doc, pos, t.Range.Start, n, 0
        If t.Range.End > pos Then pos = t.Range.End
    Next t
    ClearBordersIn doc, pos, doc.Content.End, n, 0
    ClearParaBorders = n
End Function

Public Function RangeHasBorders(ByVal r As Range) As Boolean
    On Error GoTo Yes
    With r.ParagraphFormat.Borders
        RangeHasBorders = (.item(wdBorderTop).LineStyle <> wdLineStyleNone) Or (.item(wdBorderLeft).LineStyle <> wdLineStyleNone) _
            Or (.item(wdBorderRight).LineStyle <> wdLineStyleNone) Or (.item(wdBorderBottom).LineStyle <> wdLineStyleNone)
    End With
    Exit Function
Yes:
    RangeHasBorders = True
End Function

Private Sub ClearBordersIn(ByVal doc As Document, ByVal st As Long, ByVal en As Long, ByRef n As Long, ByVal depth As Long)
    Dim r As Range, m As Long, pr As Range
    On Error Resume Next
    If en <= st Then Exit Sub
    Set r = doc.Range(st, en)
    If Not RangeHasBorders(r) Then Exit Sub
    If en - st > 2000 And depth < 30 Then
        m = (st + en) \ 2
        Set pr = doc.Range(m, m).Paragraphs(1).Range
        m = pr.Start
        If m <= st Then m = pr.End
        If m > st And m < en Then
            ClearBordersIn doc, st, m, n, depth + 1
            ClearBordersIn doc, m, en, n, depth + 1
            Exit Sub
        End If
    End If
    n = n + ClearBordersParas(r)
End Sub

Private Function ClearBordersParas(ByVal r As Range) As Long
    Dim p As Paragraph, sides As Boolean, bottom As Boolean
    On Error Resume Next
    For Each p In r.Paragraphs
        With p.Borders
            sides = (.item(wdBorderTop).LineStyle <> wdLineStyleNone) Or (.item(wdBorderLeft).LineStyle <> wdLineStyleNone) _
                Or (.item(wdBorderRight).LineStyle <> wdLineStyleNone)
            bottom = (.item(wdBorderBottom).LineStyle <> wdLineStyleNone)
        End With
        If sides Or (bottom And Len(PText(p)) > 0) Then
            If Not p.Range.Information(wdWithInTable) Then
                p.Borders.Enable = False
                ClearBordersParas = ClearBordersParas + 1
            End If
        End If
    Next p
End Function

' Khoi dang: ket thuc van ban bang dau cham, khong dung "./." nhu van ban khoi Nha nuoc.
' Sua dung 2 ky tu "/." o cuoi doan (ngoai bang), khong dung phan con lai de giu hoan tac Ctrl+Z.
Private Function PartyEndMarks(ByVal doc As Document) As Long
    Dim p As Paragraph, raw As String, st As Long, r As Range
    On Error Resume Next
    For Each p In doc.Paragraphs
        raw = p.Range.text
        If InStr(raw, "/.") > 0 Then
            If Right$(raw, 1) = vbCr Then raw = Left$(raw, Len(raw) - 1)
            raw = RTrim$(raw)
            If Right$(raw, 3) = "./." And Right$(raw, 4) <> "/./." Then
                If Not p.Range.Information(wdWithInTable) Then
                    st = p.Range.Start + HiddenLead(p) + Len(raw) - 2
                    Set r = doc.Range(st, st + 2)
                    If r.text = "/." Then
                        r.text = ""
                        PartyEndMarks = PartyEndMarks + 1
                    End If
                End If
            End If
        End If
    Next p
End Function

' doan noi dung: can deu, ngoai bang, ngoai muc luc, khong chua truong hay hinh.
Private Function IsBodyText(ByVal p As Paragraph, ByVal tS As Long, ByVal tE As Long) As Boolean
    If p Is Nothing Then Exit Function
    If p.Range.Start >= tS And p.Range.Start < tE Then Exit Function
    If InKeptTail(p.Range.Start) Then Exit Function
    If Not mKeepHead Is Nothing Then If p.Range.Start < mKeepHead.End Then Exit Function
    If p.Format.Alignment <> wdAlignParagraphJustify Then Exit Function
    If p.Range.Information(wdWithInTable) Then Exit Function
    If p.Range.Fields.Count > 0 Or p.Range.InlineShapes.Count > 0 Then Exit Function
    IsBodyText = True
End Function

' Shift+Enter: sau dau ket cau (. ! ? : ;) thi thanh xuong doan, giua cau thi thanh dau cach.
Private Function FixManualBreaks(ByVal doc As Document) As Long
    Dim p As Paragraph, s As String, i As Long, j As Long, ch As String, st As Long, tS As Long, tE As Long
    Dim items As New Collection, v As Variant
    TocBounds doc, tS, tE
    For Each p In doc.Paragraphs
        If InStr(p.Range.text, Chr(11)) > 0 Then
            If IsBodyText(p, tS, tE) Then items.Add p.Range.Duplicate
        End If
    Next p
    ' Tim tung dau ngat that trong Word (khong tinh vi tri theo chuoi: doan co truong, khung noi dung...
    ' thi vi tri trong chuoi lech so voi vi tri trong van ban, se xoa nham chu dung truoc).
    Dim r As Range, guard As Long, vEnd As Long, nxt As String, k As Long
    For Each v In items
        st = v.Start
        vEnd = v.End
        Set r = doc.Range(st, vEnd)
        guard = 0
        Do
            guard = guard + 1
            If guard > 2000 Then Exit Do                        ' chot chan an toan
            With r.Find
                .ClearFormatting
                .text = "^l"
                .Forward = True
                .Wrap = wdFindStop
                .MatchWildcards = False
                If Not .Execute Then Exit Do
            End With
            If r.End > vEnd Or r.text <> Chr(11) Then Exit Do
            s = doc.Range(st, r.Start).text
            j = Len(s)
            ch = ""
            Do While j > 0
                ch = Mid$(s, j, 1)
                If ch <> " " And ch <> Chr(11) And ch <> ChrW(160) Then Exit Do
                j = j - 1
            Loop
            nxt = LTrim$(Replace(doc.Range(r.End, vEnd).text, ChrW(160), " "))
            ' sau dau ket cau; truoc mot dong trong (hai Shift+Enter lien nhau); truoc gach dau dong / muc
            If (j > 0 And InStr(".!?:;", ch) > 0) Or Left$(nxt, 1) = Chr(11) Or StartsListItem(nxt) Then
                r.text = vbCr
                ' "5. Nhan xet khac......" / "............": dong cham phia duoi bat dau sat le nhu cu
                k = InStr(nxt, Chr(11))
                If k = 0 Then k = Len(nxt) + 1
                If IsFillLine(CleanText(Left$(nxt, k - 1))) Then doc.Range(r.End, r.End).ParagraphFormat.FirstLineIndent = 0
            Else
                r.text = " "
            End If
            FixManualBreaks = FixManualBreaks + 1
            r.Collapse wdCollapseEnd
            r.End = vEnd
        Loop
    Next v
End Function

' Dong bat dau bang gach dau dong (- + * ?) hoac muc danh so "1.", "2)", "a)", "b." (bo khoang trang dau).
Private Function StartsListItem(ByVal s As String) As Boolean
    Dim i As Long, c As String, n As Long
    i = 1
    Do While i <= Len(s)
        c = Mid$(s, i, 1)
        If c <> " " And c <> vbTab And c <> ChrW(160) Then Exit Do
        i = i + 1
    Loop
    If i > Len(s) Then Exit Function
    c = Mid$(s, i, 1)
    If InStr("-+*" & ChrW(8226) & ChrW(8211) & ChrW(8212), c) > 0 Then StartsListItem = True: Exit Function
    Do While i + n <= Len(s)
        If Not IsDigitChar(Mid$(s, i + n, 1)) Then Exit Do
        n = n + 1
    Loop
    If n = 0 Then
        If LCase$(c) <> UCase$(c) Then n = 1           ' mot chu cai: a) b.
    End If
    If n > 0 And n <= 3 Then
        c = Mid$(s, i + n, 1)
        StartsListItem = (c = ")" Or (c = "." And Mid$(s, i + n + 1, 1) = " "))
    End If
End Function

' Moi dong bi tach thanh mot doan (chep tu PDF): doan chua ket cau ma doan sau bat dau
' bang chu thuong thi noi lai.
Private Function JoinBrokenLines(ByVal doc As Document) As Long
    Dim p As Paragraph, nx As Paragraph, s As String, t As String, tS As Long, tE As Long, last As String
    Dim st As Long, pos As Long, guard As Long
    TocBounds doc, tS, tE
    Set p = doc.Paragraphs(1)
    Do While Not p Is Nothing
        guard = guard + 1
        If guard > 100000 Then Exit Do                          ' chot chan an toan
        Set nx = p.Next
        If nx Is Nothing Then Exit Do
        ' loc nhanh bang chu (da so doan ket thuc bang dau cau): chi doan co the noi moi xet IsBodyText (cham)
        s = p.Range.text
        If Right$(s, 1) = vbCr Then s = Left$(s, Len(s) - 1)
        s = RTrim$(s)
        If Len(s) < 30 Then GoTo SkipP
        If InStr(".!?:;", Right$(s, 1)) > 0 Then GoTo SkipP
        If Not StartsLower(LTrim$(Replace(Replace(nx.Range.text, vbTab, " "), ChrW(160), " "))) Then GoTo SkipP
        If IsBodyText(p, tS, tE) And IsBodyText(nx, tS, tE) Then
            s = PText(p)
            t = PText(nx)
            If Len(s) >= 30 And Len(t) > 0 And InStr(p.Range.text, Chr(12)) = 0 Then
                last = Right$(s, 1)
                If InStr(".!?:;", last) = 0 And StartsLower(t) Then
                    st = p.Range.Start
                    pos = p.Range.End - 1
                    doc.Range(pos, pos + 1).Delete                      ' bo dau xuong doan
                    If doc.Range(pos, pos + 1).text <> vbCr Then         ' da noi duoc
                        doc.Range(pos, pos).InsertAfter " "
                        JoinBrokenLines = JoinBrokenLines + 1
                        Set p = doc.Range(st, st).Paragraphs(1)
                        If tE > 0 Then TocBounds doc, tS, tE
                        GoTo NextLoop
                    End If
                End If
            End If
        End If
SkipP:
        Set p = nx
NextLoop:
    Loop
End Function

' Bat dau bang chu thuong, nhung khong phai muc "a)", "b." (liet ke).
Private Function StartsLower(ByVal t As String) As Boolean
    Dim c As String, c2 As String
    c = Left$(t, 1)
    If c = UCase$(c) Then Exit Function                  ' chu hoa, so, dau
    c2 = Mid$(t, 2, 1)
    If c2 = ")" Or c2 = "." Then Exit Function
    StartsLower = True
End Function

' Khoang trang: dau cach cung, tab, gach noi mem, ky tu vo hinh; nhieu dau cach lien nhau;
' dau cach truoc , . ; : ! ? ) va sau ( ; dau, cuoi doan. dong thoi tra co gian / nang ha chu ve chuan.
Private Function CleanSpaces(ByVal doc As Document) As Long
    Dim p As Paragraph, tS As Long, tE As Long, t As Table, pos As Long
    TocBounds doc, tS, tE
    ' 1. khoang trang: loc bang chu truoc, chi doan can don moi xet IsBodyText (cham)
    For Each p In doc.Paragraphs
        If NeedsSpaceFix(p.Range.text) Then
            If IsBodyText(p, tS, tE) Then
                ' dong co o vuong ve tay ("Co neu guong [ ]    Chua neu guong [ ]"): khoang trang dai la cho cua o
                If Not IsBoxLine(PText(p)) Then If FixParaSpaces(doc, p) Then CleanSpaces = CleanSpaces + 1
            End If
        End If
    Next p
    ' 2. co gian / nang ha / gian chu: ngoai bang, vung nao doc mot lan thay binh thuong thi bo qua
    On Error Resume Next
    pos = 0
    For Each t In doc.Tables
        If t.Range.Start > pos Then FixFontIn doc, pos, t.Range.Start, tS, tE, 0
        If t.Range.End > pos Then pos = t.Range.End
    Next t
    FixFontIn doc, pos, doc.Content.End, tS, tE, 0
End Function

Private Function FontOdd(ByVal f As Font) As Boolean
    On Error GoTo Yes
    ' co gian chu la (khong phai do gom chu le, toi da -0,5pt) thi tra ve 0
    FontOdd = (f.Scaling <> 100) Or (f.Position <> 0) Or (f.Spacing > 0) Or (f.Spacing < -0.5)
    Exit Function
Yes:
    FontOdd = True
End Function

Private Sub FixFontIn(ByVal doc As Document, ByVal st As Long, ByVal en As Long, ByVal tS As Long, ByVal tE As Long, ByVal depth As Long)
    Dim r As Range, m As Long, pr As Range, p As Paragraph
    On Error Resume Next
    If en <= st Then Exit Sub
    Set r = doc.Range(st, en)
    If Not FontOdd(r.Font) Then Exit Sub
    If en - st > 2000 And depth < 30 Then
        m = (st + en) \ 2
        Set pr = doc.Range(m, m).Paragraphs(1).Range
        m = pr.Start
        If m <= st Then m = pr.End
        If m > st And m < en Then
            FixFontIn doc, st, m, tS, tE, depth + 1
            FixFontIn doc, m, en, tS, tE, depth + 1
            Exit Sub
        End If
    End If
    For Each p In r.Paragraphs
        If FontOdd(p.Range.Font) Then
            If IsBodyText(p, tS, tE) Then
                With p.Range.Font
                    If .Scaling <> 100 Then .Scaling = 100
                    If .Position <> 0 Then .Position = 0
                    If .Spacing > 0 Or .Spacing < -0.5 Then .Spacing = 0
                End With
            End If
        End If
    Next p
End Sub

Private Function NeedsSpaceFix(ByVal s As String) As Boolean
    Dim k As Variant
    If Left$(s, 1) = " " Or InStr(s, " " & vbCr) > 0 Then NeedsSpaceFix = True: Exit Function
    For Each k In Array("  ", ChrW(160), vbTab, Chr(31), ChrW(8203), " ,", " .", " ;", " :", " !", " ?", " )", "( ")
        If InStr(s, CStr(k)) > 0 Then NeedsSpaceFix = True: Exit Function
    Next k
End Function

' Chu cua doan sau khi don khoang trang (chi bo ky tu hoac doi dau cach cung / Tab thanh dau cach).
Private Function CleanSpaceString(ByVal s As String) As String
    Dim k As Variant
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, Chr(31), "")                 ' gach noi mem
    s = Replace(s, ChrW(8203), "")              ' ky tu vo hinh
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    For Each k In Array(",", ";", ":", "!", "?", ")")
        s = Replace(s, " " & k, k)
    Next k
    s = Replace(s, " . ", ". ")                 ' giu nguyen dau ba cham " ..."
    s = Replace(s, "( ", "(")
    s = RTrim$(s)
    If Right$(s, 4) = " ./." And Right$(s, 5) <> "../." Then
        s = Left$(s, Len(s) - 4) & "./."
    ElseIf Right$(s, 2) = " ." And Right$(s, 3) <> ".." Then
        s = Left$(s, Len(s) - 2) & "."
    End If
    CleanSpaceString = LTrim$(s)
End Function

' Ghi mot cho sua (vi tri, so ky tu, " " = doi thanh dau cach / "" = bo); gop voi cho ngay truoc neu lien nhau.
Private Sub AddSpaceOp(ByVal ops As Collection, ByVal pos As Long, ByVal kind As String)
    Dim last As Variant
    If ops.Count > 0 Then
        last = ops(ops.Count)
        If last(2) = kind And last(0) + last(1) = pos Then
            ops.Remove ops.Count
            ops.Add Array(last(0), last(1) + 1, kind)
            Exit Sub
        End If
    End If
    ops.Add Array(pos, 1, kind)
End Sub

' Don khoang trang mot doan bang cach sua dung tung ky tu can sua (khong dung Tim & Thay tat ca:
' Replace All tren tung doan rat cham va lam Word xoa sach lich su hoan tac Ctrl+Z).
' doan co o noi dung / ky tu khong lo ra trong Text (vi tri lech) thi bo qua.
Private Function FixParaSpaces(ByVal doc As Document, ByVal p As Paragraph) As Boolean
    Dim orig As String, st As Long
    On Error GoTo done
    orig = p.Range.text
    st = p.Range.Start + HiddenLead(p)
    If Len(orig) <> p.Range.End - st Then Exit Function
    If Right$(orig, 1) = vbCr Then orig = Left$(orig, Len(orig) - 1)
    FixParaSpaces = ApplySpaceFix(doc, st, orig, CleanSpaceString(orig))
done:
End Function

' Dau cach thua o cac dong phan dau (dANG CONG SAN VIET NAM, Quoc hieu, ten co quan...): bo dau cach
' dau / cuoi dong, nhieu dau cach lien nhau con mot. Khong dung dong "So ..." va dong ngay thang
' (dau cach o do la cho chua de dien so, ngay).
Private Sub CleanHeaderSpaces(ByVal doc As Document, ByVal t As Table)
    Dim p As Paragraph, raw As String, s As String, cl As String, n As Long, names As String, trimmed As Boolean, st As Long
    On Error GoTo done
    For Each p In t.Range.Paragraphs
        ' dau cach / Tab o dau, cuoi dong: xoa theo vi tri that (hinh ve neo vao doan lam lech vi tri tinh theo chuoi)
        trimmed = False
        cl = CleanText(p.Range.text)
        If Not IsNumberLine(cl) And Not HasText(cl, U("ng\u00E0y")) Then trimmed = TrimParaEnds(p)
        If trimmed Then
            n = n + 1
            If n <= 3 Then names = names & IIf(n > 1, "; ", "") & CleanText(p.Range.text)
        End If
        raw = p.Range.text
        Do While Len(raw) > 0 And (Right$(raw, 1) = Chr(7) Or Right$(raw, 1) = vbCr)
            raw = Left$(raw, Len(raw) - 1)
        Loop
        s = Trim$(Replace(raw, ChrW(160), " "))
        If Len(s) = 0 Or p.Range.Fields.Count > 0 Then GoTo NextP
        If IsNumberLine(s) Or HasText(s, U("ng\u00E0y")) Then GoTo NextP
        cl = Replace(raw, ChrW(160), " ")
        Do While InStr(cl, "  ") > 0
            cl = Replace(cl, "  ", " ")
        Loop
        cl = Trim$(cl)
        If cl <> raw Then
            st = p.Range.Start + HiddenLead(p)
            If doc.Range(st, st + Len(raw)).text = raw Then
                If ApplySpaceFix(doc, st, raw, cl) And Not trimmed Then
                    n = n + 1
                    If n <= 3 Then names = names & IIf(n > 1, "; ", "") & cl
                End If
            End If
        End If
NextP:
    Next p
done:
    If n > 0 Then AddFix U("B\u1ECF d\u1EA5u c\u00E1ch th\u1EEBa \u1EDF ") & n & U(" d\u00F2ng ph\u1EA7n \u0111\u1EA7u v\u0103n b\u1EA3n (") & names & IIf(n > 3, "...", "") & ")."
End Sub

' Bo dau cach, dau cach cung, Tab o dau va cuoi doan (doan co chu). Tra True neu co xoa.
Private Function TrimParaEnds(ByVal p As Paragraph) As Boolean
    Dim r As Range, e As Range, guard As Long, blanks As String
    On Error GoTo done
    blanks = " " & ChrW(160) & vbTab
    If Len(CleanText(p.Range.text)) = 0 Then Exit Function
    Set r = p.Range.Duplicate
    Do While r.End > r.Start
        guard = guard + 1
        If guard > 4 Then Exit Do
        If Right$(r.text, 1) = vbCr Or Right$(r.text, 1) = Chr(7) Then r.MoveEnd wdCharacter, -1 Else Exit Do
    Loop
    ' cuoi dong
    Set e = r.Document.Range(r.End, r.End)
    e.MoveStartWhile Cset:=blanks, Count:=wdBackward
    If e.End > e.Start And e.Start > r.Start Then
        e.text = ""
        TrimParaEnds = True
    End If
    ' dau dong
    Set e = r.Document.Range(r.Start, r.Start)
    e.MoveEndWhile Cset:=blanks, Count:=wdForward
    If e.End > e.Start And e.End < p.Range.End - 1 Then
        e.text = ""
        TrimParaEnds = True
    End If
done:
End Function

' Sua chu orig (bat dau o vi tri st) thanh cl: cl phai la orig bo bot ky tu / doi dau cach cung, Tab thanh
' dau cach. Sua dung tung cho, tu cuoi len de giu hoan tac.
Private Function ApplySpaceFix(ByVal doc As Document, ByVal st As Long, ByVal orig As String, ByVal cl As String) As Boolean
    Dim i As Long, j As Long, n As Long, a As String, b As String
    Dim ops As New Collection, k As Long, op As Variant, r As Range
    On Error GoTo done
    If cl = orig Then Exit Function
    ' Dong hang: chu sach la chu goc bo bot ky tu (dau cach cung / Tab co the thanh dau cach)
    i = 1: j = 1
    n = Len(orig)
    Do While i <= n
        a = Mid$(orig, i, 1)
        b = Mid$(cl, j, 1)
        If j <= Len(cl) And a = b Then
            j = j + 1
        ElseIf j <= Len(cl) And b = " " And (a = ChrW(160) Or a = vbTab) Then
            AddSpaceOp ops, i, " "               ' doi thanh dau cach
            j = j + 1
        Else
            AddSpaceOp ops, i, ""                ' bo ky tu
        End If
        i = i + 1
    Loop
    If j <= Len(cl) Then Exit Function          ' khong dong duoc: giu nguyen
    ' Sua tu cuoi len dau de vi tri phia truoc khong doi
    For k = ops.Count To 1 Step -1
        op = ops(k)
        Set r = doc.Range(st + op(0) - 1, st + op(0) - 1 + op(1))
        If r.text = Mid$(orig, op(0), op(1)) Then
            If op(2) = " " Then r.text = Space$(op(1)) Else r.text = ""
        End If
    Next k
    ApplySpaceFix = True
done:
End Function

' Canh bao cac doan con nhieu dau cach lien nhau giua chu ma buoc don tu dong khong sua (trong bang,
' doan can giua / trai / phai, chu ky...). Bo qua dong "So ...", ngay thang (cho chua de dien) va bang tieu de.
Private Sub ReportSpaceRuns(ByVal doc As Document, ByVal header As Table)
    Dim p As Paragraph, s As String, k As Long, n As Long, lst As String, hS As Long, hE As Long, tS As Long, tE As Long
    On Error Resume Next
    hS = -1: hE = -1
    If Not header Is Nothing Then hS = header.Range.Start: hE = header.Range.End
    TocBounds doc, tS, tE
    For Each p In doc.Paragraphs
        If p.Range.Start >= hS And p.Range.Start < hE Then GoTo NextP
        If p.Range.Start >= tS And p.Range.Start < tE Then GoTo NextP
        s = p.Range.text                                ' loc nhanh: da so doan khong co 2 dau cach lien
        If InStr(s, "  ") = 0 And InStr(s, ChrW(160)) = 0 Then GoTo NextP
        s = RawParaText(p)
        k = FirstSpamGap(s)
        If k = 0 Then GoTo NextP
        If IsBoxLine(PText(p)) Then GoTo NextP
        If IsNumberLine(s) Or (HasText(s, U("ng\u00E0y")) And HasText(s, U("th\u00E1ng"))) Then GoTo NextP
        If InStr(s, "...") > 0 Or InStr(s, ChrW(8230)) > 0 Then GoTo NextP    ' cho chua dien "...   ..."
        n = n + 1
        If n <= 8 Then lst = lst & vbCrLf & "    + trang " & p.Range.Information(wdActiveEndAdjustedPageNumber) & _
            IIf(p.Range.Information(wdWithInTable), U(" (trong b\u1EA3ng)"), "") & ": """ & SpaceExcerpt(s, k) & """"
NextP:
    Next p
    If n > 0 Then
        AddWarning U("C\u00F2n ") & n & U(" \u0111o\u1EA1n c\u00F3 nhi\u1EC1u d\u1EA5u c\u00E1ch li\u1EC1n nhau gi\u1EEFa ch\u1EEF (d\u1EA5u c\u00E1ch d\u00F9ng \u0111\u1EC3 c\u0103n ch\u1EEF, ") & _
            U("n\u00EAn d\u00F9ng Tab ho\u1EB7c c\u0103n l\u1EC1); ki\u1EC3m tra, x\u00F3a b\u1EDBt:") & lst & IIf(n > 8, vbCrLf & U("    + ... v\u00E0 ") & (n - 8) & U(" \u0111o\u1EA1n kh\u00E1c"), "")
    End If
End Sub

' Vi tri cum ? 2 dau cach dau tien khong phai cho chua de dien; 0 neu khong co. Cho chua dien: sau chu
' "so", "ngay", "thang", "nam" hoac ngay truoc "-" / "/" (VD "Bao cao so     -BC/dU ngay     /12/2026").
Public Function FirstSpamGap(ByVal s As String) As Long
    Dim k As Long, j As Long, w As String, nx As String, sp As Long
    k = InStr(s, "  ")
    Do While k > 0
        j = k
        Do While j <= Len(s) And Mid$(s, j, 1) = " "
            j = j + 1
        Loop
        nx = Mid$(s, j, 1)
        sp = InStrRev(s, " ", k - 1)
        w = LCase$(Mid$(s, sp + 1, k - sp - 1))
        If Right$(w, 1) = ":" Then w = Left$(w, Len(w) - 1)
        If nx <> "-" And nx <> "/" And w <> U("s\u1ED1") And w <> U("ng\u00E0y") And w <> U("th\u00E1ng") And w <> U("n\u0103m") Then
            FirstSpamGap = k
            Exit Function
        End If
        k = InStr(j, s, "  ")
    Loop
End Function

' Chu cua doan giu nguyen dau cach (PText gop dau cach): bo chu an, ma truong, dau cuoi doan / o;
' dau cach cung thanh dau cach; bo dau cach dau, cuoi.
Private Function RawParaText(ByVal p As Paragraph) As String
    Dim r As Range, s As String
    Set r = p.Range.Duplicate
    r.TextRetrievalMode.IncludeHiddenText = False
    r.TextRetrievalMode.IncludeFieldCodes = False
    s = r.text
    s = Replace(Replace(Replace(s, vbCr, ""), Chr(7), ""), Chr(12), "")
    s = Replace(Replace(s, Chr(11), " "), ChrW(160), " ")
    RawParaText = Trim$(s)
End Function

' doan trich quanh cho co nhieu dau cach dau tien (vi tri k): moi cum dau cach hien la "[n dau cach]".
Private Function SpaceExcerpt(ByVal s As String, ByVal k As Long) As String
    Dim a As Long, i As Long, j As Long, out As String, ex As String
    a = k - 25: If a < 1 Then a = 1
    ex = Mid$(s, a, 60)
    i = 1
    Do While i <= Len(ex)
        If Mid$(ex, i, 2) = "  " Then
            j = i
            Do While j <= Len(ex) And Mid$(ex, j, 1) = " "
                j = j + 1
            Loop
            out = out & " [" & (j - i) & U(" d\u1EA5u c\u00E1ch] ")
            i = j
        Else
            out = out & Mid$(ex, i, 1)
            i = i + 1
        End If
    Loop
    If a > 1 Then out = "..." & out
    If a + 60 <= Len(s) Then out = out & "..."
    SpaceExcerpt = out
End Function

' Dong ghi chu tai lieu kem theo, dat trong ngoac don: "(Ban hanh kem theo Quyet dinh so ...)",
' "(Kem theo Ke hoach so ...)", "(co danh sach trich ngang kem theo)"... -> canh giua, in nghieng.
Public Function IsAttachNote(ByVal s As String) As Boolean
    Dim t As String
    t = Trim$(s)
    If Right$(t, 1) = "." Then t = Left$(t, Len(t) - 1)
    If Len(t) > 250 Or Left$(t, 1) <> "(" Or Right$(t, 1) <> ")" Then Exit Function
    IsAttachNote = HasText(t, U("k\u00E8m theo"))
End Function

' Dong trong chen giua cac doan noi dung (khoang cach doan da do gian doan dam nhiem).
' Giu dong trong canh bang, co hinh, co ngat trang / section, co duong ke.
Private Function RemoveEmptyBodyParagraphs(ByVal doc As Document) As Long
    Dim p As Paragraph, items As New Collection, v As Variant, tS As Long, tE As Long
    Dim a As Paragraph, b As Paragraph
    TocBounds doc, tS, tE
    For Each p In doc.Paragraphs
        If Len(PText(p)) = 0 Then
            If IsPlainEmpty(p) Then
                Set a = p.Previous
                Do While Not a Is Nothing
                    If Len(PText(a)) > 0 Or Not IsPlainEmpty(a) Then Exit Do
                    Set a = a.Previous
                Loop
                Set b = p.Next
                Do While Not b Is Nothing
                    If Len(PText(b)) > 0 Or Not IsPlainEmpty(b) Then Exit Do
                    Set b = b.Next
                Loop
                If IsBodyText(a, tS, tE) And IsBodyText(b, tS, tE) Then
                    If Not IsHeldBlank(p) Then items.Add p.Range.Duplicate      ' dong trong chua cho cho hinh ve de len trang: giu
                End If
            End If
        End If
    Next p
    For Each v In items
        v.Delete
        RemoveEmptyBodyParagraphs = RemoveEmptyBodyParagraphs + 1
    Next v
End Function

Private Function IsPlainEmpty(ByVal p As Paragraph) As Boolean
    Dim t As String
    t = p.Range.text
    If InStr(t, Chr(12)) > 0 Or InStr(t, Chr(13) & Chr(7)) > 0 Then Exit Function
    If p.Range.Information(wdWithInTable) Then Exit Function
    If p.Range.InlineShapes.Count > 0 Or p.Range.ShapeRange.Count > 0 Or p.Range.Fields.Count > 0 Then Exit Function
    If p.Range.End >= p.Range.Document.Content.End Then Exit Function
    If IsRuleParagraph(p) Then Exit Function
    If p.Range.Sections(1).Range.End = p.Range.End Then Exit Function    ' doan mang ngat section
    IsPlainEmpty = True
End Function

' ============================================================ Gom chu le cuoi doan

' doan van can deu co dong cuoi chi con 1 chu: co khoang cach chu tung 0,1 pt (toi da 0,5 pt)
' cho toi khi chu do len duoc dong tren; khong duoc thi tra lai nhu cu.
Private Sub FixOrphanWords(ByVal doc As Document)
    Dim p As Paragraph, s As String, sp As Long, wordPos As Long, spacePos As Long
    Dim k As Long, orig As Single, n As Long, tS As Long, tE As Long, ok As Boolean
    On Error GoTo done
    TocBounds doc, tS, tE
    For Each p In doc.Paragraphs
        If p.Range.Start >= tS And p.Range.Start < tE Then GoTo NextP
        s = p.Range.text                                    ' loc bang chu truoc (nhanh)
        If Right$(s, 1) = vbCr Then s = Left$(s, Len(s) - 1)
        s = RTrim$(s)
        If Len(s) < 40 Or InStr(s, Chr(11)) > 0 Then GoTo NextP
        If p.Format.Alignment <> wdAlignParagraphJustify Then GoTo NextP
        If p.Range.Information(wdWithInTable) Then GoTo NextP
        If p.Range.Fields.Count > 0 Or p.Range.InlineShapes.Count > 0 Then GoTo NextP
        sp = InStrRev(s, " ")
        If sp < 2 Then GoTo NextP
        spacePos = p.Range.Start + HiddenLead(p) + sp - 1
        wordPos = spacePos + 1
        If Not IsOrphan(doc, spacePos, wordPos) Then GoTo NextP
        orig = p.Range.Font.Spacing
        If orig > 100 Or orig < -100 Then GoTo NextP          ' khoang cach chu khong dong nhat
        ok = False
        For k = 1 To 5
            If orig - k / 10 < -0.51 Then Exit For        ' tong cong khong co qua 0,5 pt
            p.Range.Font.Spacing = orig - k / 10
            If Not IsOrphan(doc, spacePos, wordPos) Then ok = True: Exit For
        Next k
        If ok Then
            n = n + 1
        Else
            p.Range.Font.Spacing = orig
        End If
NextP:
    Next p
    If n > 0 Then AddFix U("Gom ch\u1EEF l\u1EBB cu\u1ED1i \u0111o\u1EA1n: co nh\u1EB9 kho\u1EA3ng c\u00E1ch ch\u1EEF \u1EDF ") & n & U(" \u0111o\u1EA1n.")
done:
End Sub

' Chu cuoi bat dau o dong khac voi dau cach truoc no (tuc la mot minh mot dong).
Private Function IsOrphan(ByVal doc As Document, ByVal spacePos As Long, ByVal wordPos As Long) As Boolean
    IsOrphan = (doc.Range(wordPos, wordPos).Information(wdFirstCharacterLineNumber) <> _
                doc.Range(spacePos, spacePos).Information(wdFirstCharacterLineNumber))
End Function

' ============================================================ So trang

Private Sub AddPageNumbers(ByVal doc As Document)
    Dim lines() As String, i As Long, s As String
    On Error GoTo Fail
    If doc.ComputeStatistics(wdStatisticPages) < 2 Then Exit Sub
    lines = Split(ApplyPageNumbering(doc, Pf.PageNumSize), vbCrLf)
    For i = LBound(lines) To UBound(lines)
        s = lines(i)
        If Left$(s, 2) = "- " Then AddFix Mid$(s, 3)
    Next i
    lines = Split(PageNumberWarnings(), vbCrLf)
    For i = LBound(lines) To UBound(lines)
        s = lines(i)
        If Left$(s, 2) = "- " Then AddWarning Mid$(s, 3)
    Next i
    Exit Sub
Fail:
    AddWarning U("C\u00F3 l\u1ED7i khi \u0111\u00E1nh s\u1ED1 trang: ") & Err.Description & U(" (m\u00E3 ") & Err.Number & ")."
End Sub

' ============================================================ Ra soat, bao cao

Private Sub RunChecks(ByVal doc As Document, ByVal header As Table, ByVal sign As Table, _
                      ByVal mismatch As Boolean, ByVal detected As Long)
    Dim headTxt As String, slash As Long, n As Long, allText As String, attached As Boolean, loose As Boolean
    If Not header Is Nothing Then
        headTxt = CleanText(header.Range.text)
    Else
        headTxt = Left$(CleanText(doc.Content.text), 1500)
    End If

    If Pf.isParty Then
        If Not IsMottoLine(headTxt) Then AddWarning U("Ch\u01B0a c\u00F3 ti\u00EAu \u0111\u1EC1 ""\u0110\u1EA2NG C\u1ED8NG S\u1EA2N VI\u1EC6T NAM""."), _
            U("1|TIEUDE|ch\u01B0a c\u00F3 ti\u00EAu \u0111\u1EC1 ""\u0110\u1EA2NG C\u1ED8NG S\u1EA2N VI\u1EC6T NAM""|\u0110\u1EB7t \u1EDF ph\u00EDa tr\u00EAn, b\u00EAn ph\u1EA3i trang \u0111\u1EA7u.")
    Else
        If Not IsQuocHieu(headTxt) Then AddWarning U("Ch\u01B0a c\u00F3 Qu\u1ED1c hi\u1EC7u ""C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM""."), _
            U("1|QUOCHIEU|ch\u01B0a c\u00F3 Qu\u1ED1c hi\u1EC7u (ho\u1EB7c g\u00F5 sai ch\u1EEF)|C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM, \u0111\u1EB7t \u1EDF ph\u00EDa tr\u00EAn, b\u00EAn ph\u1EA3i trang \u0111\u1EA7u.")
        If Not HasText(headTxt, U("\u0110\u1ED9c l\u1EADp")) Then AddWarning U("Ch\u01B0a c\u00F3 Ti\u00EAu ng\u1EEF ""\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc""."), _
            U("1|TIEUNGU|ch\u01B0a c\u00F3 Ti\u00EAu ng\u1EEF|\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc, \u0111\u1EB7t ngay d\u01B0\u1EDBi Qu\u1ED1c hi\u1EC7u.")
    End If

    ' Van ban ban hanh kem theo quyet dinh (quy che, quy dinh...): khong co so, ngay, Noi nhan.
    attached = HasText(Left$(doc.Content.text, 3000), U("Ban h\u00E0nh k\u00E8m theo"))
    loose = OftenUnnumbered(mTitle) Or (Len(mTitle) = 0 And OftenUnnumbered(mHeadName))

    If attached Then
    ElseIf Len(mNumberText) = 0 Then
        AddWarning U("Ch\u01B0a c\u00F3 s\u1ED1, k\u00FD hi\u1EC7u v\u0103n b\u1EA3n."), _
            IIf(loose, "2", "1") & U("|SO|ch\u01B0a c\u00F3 s\u1ED1, k\u00FD hi\u1EC7u v\u0103n b\u1EA3n|") & IIf(Pf.isParty, U("VD: S\u1ED1 25-BC/\u0110U."), U("VD: S\u1ED1: 25/BC-UBND.")) & _
            IIf(loose, U(" T\u00E0i li\u1EC7u h\u1ECDp, gi\u1EA5y t\u1EDD n\u1ED9i b\u1ED9 kh\u00F4ng \u0111\u00E1nh s\u1ED1 th\u00EC b\u1ECF qua."), "")
    Else
        slash = InStr(mNumberText, "/")
        If Pf.isParty Then
            If slash = 0 Or InStr(mNumberText, "-") = 0 Or InStr(mNumberText, "-") > slash Then
                AddWarning U("S\u1ED1, k\u00FD hi\u1EC7u ch\u01B0a \u0111\u00FAng m\u1EABu kh\u1ED1i \u0110\u1EA3ng (VD: S\u1ED1 25-BC/\u0110U): ") & mNumberText, _
                    U("1|SO|k\u00FD hi\u1EC7u ch\u01B0a \u0111\u00FAng m\u1EABu kh\u1ED1i \u0110\u1EA3ng|VD: S\u1ED1 25-BC/\u0110U (s\u1ED1, g\u1EA1ch n\u1ED1i, t\u00EAn lo\u1EA1i vi\u1EBFt t\u1EAFt, g\u1EA1ch ch\u00E9o, c\u01A1 quan vi\u1EBFt t\u1EAFt).")
            End If
        Else
            If slash = 0 Or InStr(slash, mNumberText, "-") = 0 Then
                AddWarning U("S\u1ED1, k\u00FD hi\u1EC7u ch\u01B0a \u0111\u00FAng m\u1EABu kh\u1ED1i Nh\u00E0 n\u01B0\u1EDBc (VD: S\u1ED1: 25/BC-UBND): ") & mNumberText, _
                    U("1|SO|k\u00FD hi\u1EC7u ch\u01B0a \u0111\u00FAng m\u1EABu kh\u1ED1i Nh\u00E0 n\u01B0\u1EDBc|VD: S\u1ED1: 25/BC-UBND (s\u1ED1, g\u1EA1ch ch\u00E9o, t\u00EAn lo\u1EA1i vi\u1EBFt t\u1EAFt, g\u1EA1ch n\u1ED1i, c\u01A1 quan vi\u1EBFt t\u1EAFt).")
            End If
        End If
    End If
    If Not mHasDate And Not attached Then AddWarning U("Ch\u01B0a c\u00F3 \u0111\u1ECBa danh, ng\u00E0y th\u00E1ng ban h\u00E0nh."), _
        IIf(loose, "2", "1") & U("|NGAY|ch\u01B0a c\u00F3 \u0111\u1ECBa danh, ng\u00E0y th\u00E1ng ban h\u00E0nh|VD: Ia Ly, ng\u00E0y 05 th\u00E1ng 02 n\u0103m 2026.") & _
        IIf(loose, U(" \u0110\u01A1n, b\u1EA3n k\u00EA khai ghi ng\u00E0y th\u00E1ng \u1EDF cu\u1ED1i th\u00EC b\u1ECF qua."), "")
    If Len(mTitle) = 0 And Not mHasVv Then
        AddWarning U("Ch\u01B0a nh\u1EADn di\u1EC7n \u0111\u01B0\u1EE3c t\u00EAn lo\u1EA1i v\u0103n b\u1EA3n (B\u00C1O C\u00C1O, K\u1EBE HO\u1EA0CH...) ho\u1EB7c tr\u00EDch y\u1EBFu ""V/v""."), _
            U("2|TENLOAI|kh\u00F4ng nh\u1EADn ra t\u00EAn lo\u1EA1i v\u0103n b\u1EA3n ho\u1EB7c tr\u00EDch y\u1EBFu ""V/v""|V\u0103n b\u1EA3n c\u00F3 t\u00EAn lo\u1EA1i (B\u00C1O C\u00C1O, K\u1EBE HO\u1EA0CH...); c\u00F4ng v\u0103n c\u00F3 tr\u00EDch y\u1EBFu d\u01B0\u1EDBi s\u1ED1, k\u00FD hi\u1EC7u.")
    End If

    allText = doc.Content.text
    If sign Is Nothing And Not mLooseSign Then AddWarning U("Ch\u01B0a nh\u1EADn di\u1EC7n \u0111\u01B0\u1EE3c ph\u1EA7n ch\u1EEF k\u00FD (th\u1EA9m quy\u1EC1n, ch\u1EE9c v\u1EE5, h\u1ECD t\u00EAn)."), _
        U("2|QUYENHAN|kh\u00F4ng nh\u1EADn ra ph\u1EA7n ch\u1EEF k\u00FD|Cu\u1ED1i v\u0103n b\u1EA3n c\u00F3 quy\u1EC1n h\u1EA1n, ch\u1EE9c v\u1EE5, h\u1ECD t\u00EAn ng\u01B0\u1EDDi k\u00FD.")
    If Not HasText(allText, U("N\u01A1i nh\u1EADn")) And Not StartsText(mTitle, U("BI\u00CAN B\u1EA2N")) And Not attached Then
        AddWarning U("Ch\u01B0a c\u00F3 ph\u1EA7n ""N\u01A1i nh\u1EADn""."), IIf(loose, "2", "1") & U("|NNNHAN|ch\u01B0a c\u00F3 ph\u1EA7n ""N\u01A1i nh\u1EADn""|\u0110\u1EB7t cu\u1ED1i v\u0103n b\u1EA3n, b\u00EAn tr\u00E1i, ngang ph\u1EA7n ch\u1EEF k\u00FD.") & _
            IIf(loose, U(" T\u00E0i li\u1EC7u h\u1ECDp, gi\u1EA5y t\u1EDD n\u1ED9i b\u1ED9 th\u00EC b\u1ECF qua."), "")
    End If

    If gCheckOnly Then Exit Sub             ' cho can dien, dau cach thua: modCheck tim thang o van ban goc
    n = CountPlaceholders(allText)
    If n > 0 Then AddWarning U("C\u00F2n ") & n & U(" ch\u1ED7 c\u1EA7n \u0111i\u1EC1n trong d\u1EA5u [ ... ] (t\u00F4 v\u00E0ng).")
    ReportSpaceRuns doc, header

    If mismatch Then
        AddWarning U("L\u1EC7ch kh\u1ED1i: v\u0103n b\u1EA3n mang th\u1EC3 th\u1EE9c kh\u1ED1i ") & BlockName(detected) & _
                   U(" nh\u01B0ng \u00F4 Kh\u1ED1i \u0111ang ch\u1ECDn ") & BlockName(mBlock) & U(". Ki\u1EC3m tra l\u1EA1i \u00F4 Kh\u1ED1i.")
    End If
End Sub

' Loai van ban hay soan lam tai lieu hop, giay to noi bo: thuong khong danh so, khong co Noi nhan -> chi nhac xem lai.
Private Function OftenUnnumbered(ByVal title As String) As Boolean
    Dim v As Variant
    For Each v In Array(U("BI\u00CAN B\u1EA2N"), U("CH\u01AF\u01A0NG TR\u00CCNH"), U("L\u1ECACH"), U("B\u1EA2N "), U("B\u1EA2NG "), U("DANH S\u00C1CH"), U("PHI\u1EBEU"), U("GI\u1EA4Y"), U("TH\u01AF "), U("\u0110\u1EC0 C\u01AF\u01A0NG"), U("K\u1ECACH B\u1EA2N"), U("B\u00C0I "), U("N\u1ED8I DUNG"), U("PH\u1EE4 L\u1EE4C"), U("M\u1EAAU "), U("\u0110\u01A0N "), _
                     U("T\u1EDC KHAI"), U("S\u01A0 Y\u1EBEU L\u00DD L\u1ECACH"))
        If StartsText(title, CStr(v)) Then OftenUnnumbered = True: Exit Function
    Next v
End Function

Private Function CountPlaceholders(ByVal s As String) As Long
    Dim p As Long, q As Long
    p = InStr(1, s, "[")
    Do While p > 0
        q = InStr(p + 1, s, "]")
        If q = 0 Then Exit Do
        CountPlaceholders = CountPlaceholders + 1
        p = InStr(q + 1, s, "[")
    Loop
End Function

' chk: cach noi cua loi do o nut "Chi kiem tra" (xem CheckLine o modCheck); trong = khong phai loi the thuc, khong neu.
Private Sub AddFix(ByVal s As String, Optional ByVal chk As String = "")
    If gCheckOnly Then CheckLine chk: Exit Sub
    If InStr(1, mFixes, s, vbBinaryCompare) = 0 Then mFixes = mFixes & "- " & s & vbCrLf
End Sub

Private Sub AddWarning(ByVal s As String, Optional ByVal chk As String = "")
    If gCheckOnly Then CheckLine chk: Exit Sub
    If InStr(1, mWarnings, s, vbBinaryCompare) = 0 Then mWarnings = mWarnings & "- " & s & vbCrLf
End Sub

Private Function BuildReport(ByVal detected As Long, ByVal forceBlock As Long) As String
    Dim s As String
    s = U("Kh\u1ED1i \u00E1p d\u1EE5ng: ") & BlockName(mBlock)
    If forceBlock <= 0 And GetSelectedBlock() <> BLOCK_AUTO And mBlock <> GetSelectedBlock() Then
        s = s & U(" (theo v\u0103n b\u1EA3n; \u00F4 Kh\u1ED1i \u0111ang ch\u1ECDn ") & BlockName(GetSelectedBlock()) & ")"
    ElseIf forceBlock <= 0 And GetSelectedBlock() = BLOCK_AUTO Then
        If detected <> 0 Then
            s = s & U(" (t\u1EF1 nh\u1EADn di\u1EC7n)")
        Else
            s = s & U(" (kh\u00F4ng \u0111\u1EE7 d\u1EA5u hi\u1EC7u, d\u00F9ng kh\u1ED1i g\u1EA7n nh\u1EA5t)")
        End If
    End If
    s = s & vbCrLf & vbCrLf & U("\u0110\u00C3 CHU\u1EA8N H\u00D3A:") & vbCrLf & mFixes & vbCrLf & _
        U("C\u1EA6N KI\u1EC2M TRA TR\u01AF\u1EDAC KHI TR\u00CCNH K\u00DD:") & vbCrLf
    If Len(mWarnings) = 0 Then
        s = s & U("- Kh\u00F4ng ph\u00E1t hi\u1EC7n v\u1EA5n \u0111\u1EC1.") & vbCrLf
    Else
        s = s & mWarnings
    End If
    s = s & vbCrLf & U("B\u1EA5m Ctrl+Z \u0111\u1EC3 ho\u00E0n t\u00E1c to\u00E0n b\u1ED9.")
    BuildReport = s
End Function

' "DU THAO" / "MAT" / "KHAN" go ngay sau bang tieu de (truoc ten loai): dua vao o trai, ngay duoi dong "So"
' (giu nguyen chu va kieu chu nguoi dung go). Bo cac dong trong nam giua bang va dau do.
Private Sub MoveDocMarkIntoHeader(ByVal doc As Document, ByVal t As Table)
    Dim c As Cell, numCell As Cell, p As Paragraph, s As String, guard As Long, blanks As New Collection
    Dim src As Range, dst As Range, v As Variant
    On Error GoTo done
    For Each c In t.Range.Cells
        If c.ColumnIndex = 1 And Not IsSpanCell(c) Then
            For Each p In c.Range.Paragraphs
                If IsNumberLine(PText(p)) Then Set numCell = c
            Next p
        End If
    Next c
    If numCell Is Nothing Then Exit Sub
    If t.Range.End >= doc.Content.End - 1 Then Exit Sub
    Set p = doc.Range(t.Range.End, t.Range.End).Paragraphs(1)
    Do
        guard = guard + 1
        If guard > 4 Or p Is Nothing Then Exit Sub
        If p.Range.Information(wdWithInTable) Then Exit Sub
        s = PText(p)
        If Len(s) > 0 Then Exit Do
        If Not HoldsDrawing(p.Range) Then blanks.Add p
        Set p = p.Next
    Loop
    If Not IsDocMark(s) Then Exit Sub
    If HoldsDrawing(p.Range) Then Exit Sub
    ' chep sang cuoi o co dong "So" (doan moi ke thua can giua cua o), roi bo doan goc va dong trong phia tren
    Set dst = numCell.Range
    dst.MoveEnd wdCharacter, -1
    dst.Collapse wdCollapseEnd
    dst.InsertAfter vbCr
    Set dst = numCell.Range
    dst.MoveEnd wdCharacter, -1
    dst.Collapse wdCollapseEnd
    Set src = doc.Range(p.Range.Start, p.Range.End - 1)
    ' bo dau cach / Tab go quanh chu (buoc don dau cach phan dau da chay truoc khi chuyen)
    src.MoveEndWhile Cset:=" " & ChrW(160) & vbTab, Count:=wdBackward
    src.MoveStartWhile Cset:=" " & ChrW(160) & vbTab, Count:=wdForward
    If src.End <= src.Start Then Set src = doc.Range(p.Range.Start, p.Range.End - 1)
    dst.FormattedText = src.FormattedText
    With numCell.Range.Paragraphs(numCell.Range.Paragraphs.Count).Format
        .leftIndent = 0: .RightIndent = 0: .FirstLineIndent = 0
        .Alignment = wdAlignParagraphCenter
        .SpaceBefore = 3
    End With
    p.Range.Delete
    For Each v In blanks
        v.Range.Delete
    Next v
    AddFix U("\u0110\u01B0a d\u00F2ng """) & Trim$(s) & U(""" v\u00E0o ngay d\u01B0\u1EDBi s\u1ED1, k\u00FD hi\u1EC7u v\u0103n b\u1EA3n.")
done:
End Sub

' Dong trong (go Enter) trong cac o cua bang tieu de: bo het (khoang cach da do gian doan dam nhiem).
' Giu: o chi co mot doan, doan co duong ke / hinh ve gan vao, hang gop o (ten loai, trich yeu).
Private Sub RemoveHeaderBlankLines(ByVal doc As Document, ByVal t As Table)
    Dim c As Cell, i As Long, p As Paragraph, n As Long, k As Long
    On Error Resume Next
    For Each c In t.Range.Cells
        If Not IsSpanCell(c) Then
            For i = c.Range.Paragraphs.Count To 1 Step -1
                If c.Range.Paragraphs.Count <= 1 Then Exit For
                Set p = c.Range.Paragraphs(i)
                k = -1                                  ' loi khi dem hinh -> giu nguyen doan
                k = p.Range.ShapeRange.Count + p.Range.InlineShapes.Count
                ' doan trong co vien duoi = duong ke duoi ten co quan (lan chuan hoa truoc) -> giu
                If Len(PText(p)) = 0 And k = 0 And Not IsRuleParagraph(p) Then
                    DeleteCellParagraph doc, c, p
                    n = n + 1
                End If
            Next i
        End If
    Next c
    If n > 0 Then AddFix U("B\u1ECF ") & n & U(" d\u00F2ng tr\u1ED1ng (g\u00F5 Enter) trong b\u1EA3ng ti\u00EAu \u0111\u1EC1.")
End Sub

