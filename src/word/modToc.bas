Attribute VB_Name = "modToc"
Option Explicit

' Tao / cap nhat muc luc cho van ban dai (bao cao, de an, quy dinh...).
' Nhan dien de muc theo noi dung (khong can dung style Heading):
'   Phan / Chuong / Muc, de muc La Ma "I.", "dieu 1.", de muc so "1." in dam; tieu de PHU LUC.
' Moi de muc duoc danh dau bang truong TC ( M, khong hien ra chu) o cuoi doan, khong doi chu hay dinh dang;
' muc luc la truong TOC \f M. Bam lai nut de do lai de muc va cap nhat so trang.

Private Const TOC_ID As String = "M"
Private Const MAX_LEVELS As Long = 3

' Thu tu cap de muc, tu lon toi nho.
Private Const K_PHAN As Long = 0
Private Const K_CHUONG As Long = 1
Private Const K_MUC As Long = 2
Private Const K_LAMA As Long = 3
Private Const K_DIEU As Long = 4
Private Const K_SO As Long = 5
Private Const K_COUNT As Long = 6

Public Sub CreateTableOfContents()
    Dim doc As Document, undoOpen As Boolean, toc As Field, n As Long, s As String, isNew As Boolean
    If Not GetEditableDocument(doc, U("T\u1EA1o m\u1EE5c l\u1EE5c")) Then Exit Sub

    Set toc = FindToc(doc)
    If toc Is Nothing Then
        If Selection.Information(wdWithInTable) Or Selection.StoryType <> wdMainTextStory Then
            msg U("\u0110\u1EB7t con tr\u1ECF v\u00E0o ch\u1ED7 mu\u1ED1n ch\u00E8n m\u1EE5c l\u1EE5c (ngo\u00E0i b\u1EA3ng, trong ph\u1EA7n n\u1ED9i dung) r\u1ED3i b\u1EA5m l\u1EA1i."), vbExclamation, U("T\u1EA1o m\u1EE5c l\u1EE5c")
            Exit Sub
        End If
    End If

    On Error Resume Next
    Application.UndoRecord.StartCustomRecord U("T\u1EA1o m\u1EE5c l\u1EE5c")
    undoOpen = (Err.Number = 0)
    Err.Clear
    On Error GoTo Fail
    Application.ScreenUpdating = False

    n = MarkHeadings(doc)
    If n = 0 Then
        s = U("Kh\u00F4ng t\u00ECm th\u1EA5y \u0111\u1EC1 m\u1EE5c n\u00E0o (Ph\u1EA7n, Ch\u01B0\u01A1ng, M\u1EE5c, I., \u0110i\u1EC1u 1., 1. in \u0111\u1EADm, PH\u1EE4 L\u1EE4C) \u0111\u1EC3 l\u1EADp m\u1EE5c l\u1EE5c.")
        GoTo Cleanup
    End If
    SetupTocStyles doc
    If toc Is Nothing Then
        isNew = True
        Set toc = InsertToc(doc, Selection.Range.Start)
    End If
    UpdateToc doc, toc
    FormatTocResult toc
    s = IIf(isNew, U("\u0110\u00E3 t\u1EA1o m\u1EE5c l\u1EE5c"), U("\u0110\u00E3 c\u1EADp nh\u1EADt m\u1EE5c l\u1EE5c")) & U(" g\u1ED3m ") & n & U(" \u0111\u1EC1 m\u1EE5c.") & vbCrLf & vbCrLf & _
        U("S\u1EEDa n\u1ED9i dung xong, b\u1EA5m l\u1EA1i n\u00FAt T\u1EA1o m\u1EE5c l\u1EE5c \u0111\u1EC3 c\u1EADp nh\u1EADt \u0111\u1EC1 m\u1EE5c v\u00E0 s\u1ED1 trang.") & vbCrLf & _
        U("B\u1EA5m Ctrl+Z \u0111\u1EC3 ho\u00E0n t\u00E1c.")

Cleanup:
    On Error Resume Next
    Application.ScreenUpdating = True
    If undoOpen Then Application.UndoRecord.EndCustomRecord
    msg s, vbInformation, U("T\u1EA1o m\u1EE5c l\u1EE5c")
    Exit Sub
Fail:
    s = U("C\u00F3 l\u1ED7i khi t\u1EA1o m\u1EE5c l\u1EE5c: ") & Err.Description & U(" (m\u00E3 ") & Err.Number & ")."
    Resume Cleanup
End Sub

' Truong TOC do add-in tao (TOC \f M); Nothing neu chua co.
Public Function FindToc(ByVal doc As Document) As Field
    Dim f As Field
    For Each f In doc.Fields
        If f.Type = wdFieldTOC Then
            If IsOurCode(f.code.text) Then Set FindToc = f: Exit Function
        End If
    Next f
End Function

' Vi tri phan ket qua muc luc (de Chuan hoa bo qua); tS = tE = -1 neu khong co.
Public Sub TocBounds(ByVal doc As Document, ByRef tS As Long, ByRef tE As Long)
    Dim f As Field, t As TableOfContents, p As Range
    tS = -1: tE = -1
    On Error Resume Next
    Set f = FindToc(doc)
    If f Is Nothing Then Exit Sub
    tS = f.code.Start - 1                       ' ky tu mo truong
    tE = f.result.End + 1
    ' Field.Result cua truong TOC khong phai luc nao cung phu het cac dong: lay theo TablesOfContents.
    For Each t In doc.TablesOfContents
        If t.Range.Start >= tS And t.Range.Start <= f.code.End + 2 Then
            If t.Range.End + 1 > tE Then tE = t.Range.End + 1
        End If
    Next t
    ' Ke ca dong tieu de "MUC LUC" ngay tren
    If tS > 0 Then
        Set p = doc.Range(tS - 1, tS - 1).Paragraphs(1).Range
        If UCase$(CleanText(p.text)) = UCase$(U("M\u1EE4C L\u1EE4C")) Then tS = p.Start
    End If
End Sub

' Truong TC danh dau de muc do add-in tao.
Public Function IsOurEntry(ByVal f As Field) As Boolean
    Dim c As String
    c = UCase$(Trim$(f.code.text))
    If Left$(c, 3) = "TC " Then IsOurEntry = IsOurCode(c)
End Function

Private Function IsOurCode(ByVal code As String) As Boolean
    code = " " & UCase$(Replace(code, vbTab, " ")) & " "
    IsOurCode = InStr(code, " \F " & TOC_ID & " ") > 0 Or InStr(code, " \F """ & TOC_ID & """ ") > 0
End Function

' ============================================================ de muc

Private Function MarkHeadings(ByVal doc As Document) As Long
    Dim p As Paragraph, s As String, k As Long, i As Long, f As Field
    Dim used(0 To K_COUNT - 1) As Boolean, lvl(0 To K_COUNT - 1) As Long, nxt As Long
    Dim startPos As Long, bodyEnd As Long, tS As Long, tE As Long
    Dim items As New Collection, it As Variant, txt As String, hdr As Table

    ' Xoa danh dau cu
    For i = doc.Fields.Count To 1 Step -1
        Set f = doc.Fields(i)
        If IsOurEntry(f) Then f.Delete
    Next i

    Set hdr = FindHeaderTable(doc)
    If Not hdr Is Nothing Then startPos = hdr.Range.End
    bodyEnd = RecipientsStart(doc)
    TocBounds doc, tS, tE

    For Each p In doc.Paragraphs
        If p.Range.Start < startPos Then GoTo NextP
        If p.Range.Start >= tS And p.Range.Start < tE Then GoTo NextP
        If p.Range.Information(wdWithInTable) Then GoTo NextP
        s = Trim$(Replace(PText(p), Chr(12), ""))
        If Len(s) = 0 Then GoTo NextP
        If StartsText(s, U("PH\u1EE4 L\u1EE4C")) And Len(s) <= 80 And (IsAllCaps(s) Or (bodyEnd >= 0 And p.Range.Start >= bodyEnd)) Then
            items.Add Array(p.Range.Duplicate, -1, WithNextCaps(p, s))
        ElseIf bodyEnd < 0 Or p.Range.Start < bodyEnd Then
            k = HeadingKind(p, s)
            If k >= 0 Then
                txt = s
                If k <= K_MUC Then txt = WithNextCaps(p, s)
                items.Add Array(p.Range.Duplicate, k, txt)
                used(k) = True
            End If
        End If
NextP:
    Next p

    ' Cap muc luc theo cac loai de muc thuc co (toi da MAX_LEVELS cap)
    nxt = 1
    For k = 0 To K_COUNT - 1
        If used(k) Then lvl(k) = nxt: nxt = nxt + 1
    Next k

    For Each it In items
        If it(1) < 0 Then
            AddEntry doc, it(0), it(2), 1
            MarkHeadings = MarkHeadings + 1
        ElseIf lvl(it(1)) <= MAX_LEVELS Then
            AddEntry doc, it(0), it(2), lvl(it(1))
            MarkHeadings = MarkHeadings + 1
        End If
    Next it
End Function

Private Function HeadingKind(ByVal p As Paragraph, ByVal s As String) As Long
    HeadingKind = -1
    If IsPartHeading(s) Then
        If StartsText(s, U("Ph\u1EA7n")) Then
            HeadingKind = K_PHAN
        ElseIf StartsText(s, U("Ch\u01B0\u01A1ng")) Then
            HeadingKind = K_CHUONG
        Else
            HeadingKind = K_MUC
        End If
    ElseIf Len(s) > 200 Then
        Exit Function
    ElseIf IsRomanHeading(s) Then
        HeadingKind = K_LAMA
    ElseIf DieuPrefixLength(s) > 0 Then
        HeadingKind = K_DIEU
    ElseIf IsNumberHeading(s) And Len(s) <= 150 Then
        If p.Range.Characters(1).bold Then HeadingKind = K_SO
    End If
End Function

' "1. Cong tac ..." (chi mot cap so, khong tinh "1.1.").
Private Function IsNumberHeading(ByVal s As String) As Boolean
    Dim i As Long
    i = 1
    Do While i <= Len(s) And IsDigitChar(Mid$(s, i, 1))
        i = i + 1
    Loop
    If i = 1 Or i > 3 Then Exit Function
    IsNumberHeading = (Mid$(s, i, 2) = ". ")
End Function

' "Chuong I" + dong ten chuong in hoa ngay sau -> "Chuong I. QUY dINH CHUNG".
Private Function WithNextCaps(ByVal p As Paragraph, ByVal s As String) As String
    Dim q As Paragraph, t As String, n As Long
    WithNextCaps = s
    Set q = p.Next
    Do While Not q Is Nothing And n < 3
        t = PText(q)
        If Len(t) > 0 Then
            If IsAllCaps(t) And Len(t) <= 200 And Not q.Range.Information(wdWithInTable) _
               And Not IsPartHeading(t) And Not IsRomanHeading(t) And Not StartsText(t, U("PH\u1EE4 L\u1EE4C")) Then
                If Right$(s, 1) = "." Or Right$(s, 1) = ":" Then
                    WithNextCaps = s & " " & t
                Else
                    WithNextCaps = s & ". " & t
                End If
            End If
            Exit Function
        End If
        n = n + 1
        Set q = q.Next
    Loop
End Function

' Vi tri "Noi nhan" dau tien (het phan noi dung chinh); -1 neu khong co.
Private Function RecipientsStart(ByVal doc As Document) As Long
    Dim r As Range
    RecipientsStart = -1
    Set r = doc.Content
    With r.Find
        .ClearFormatting
        .text = U("N\u01A1i nh\u1EADn")
        .MatchCase = False
        .Forward = True
        .Wrap = wdFindStop
        If .Execute Then
            If r.Information(wdWithInTable) Then
                RecipientsStart = r.Tables(1).Range.Start
            Else
                RecipientsStart = r.Start
            End If
        End If
    End With
End Function

Private Sub AddEntry(ByVal doc As Document, ByVal pr As Range, ByVal txt As String, ByVal level As Long)
    Dim r As Range
    txt = Replace(txt, """", "'")
    If Len(txt) > 250 Then txt = Left$(txt, 247) & "..."
    Set r = doc.Range(pr.Paragraphs(1).Range.End - 1, pr.Paragraphs(1).Range.End - 1)
    ' Chen truong trong voi ma "TC ...": them bang kieu wdFieldTOCEntry thi Word luu ra truong hong.
    doc.Fields.Add r, wdFieldEmpty, "TC """ & txt & """ \f " & TOC_ID & " \l " & level, False
End Sub

' ============================================================ Chen, trinh bay

Private Function InsertToc(ByVal doc As Document, ByVal pos As Long) As Field
    Dim p As Range, r As Range
    Set p = doc.Range(pos, pos).Paragraphs(1).Range
    If Len(CleanText(p.text)) > 0 Then pos = p.Start
    doc.Range(pos, pos).InsertBefore U("M\u1EE4C L\u1EE4C") & vbCr & vbCr
    Set r = doc.Range(pos, pos).Paragraphs(1).Range
    With r
        .Font.name = BODY_FONT
        .Font.size = 14
        .Font.bold = True
        .Font.Italic = False
        DropUnits .ParagraphFormat
        With .ParagraphFormat
            .Alignment = wdAlignParagraphCenter
            .leftIndent = 0
            .FirstLineIndent = 0
            .SpaceBefore = 0
            .SpaceAfter = 12
        End With
    End With
    Set r = r.Next(wdParagraph, 1)
    r.Collapse wdCollapseStart
    Set InsertToc = doc.Fields.Add(r, wdFieldTOC, "\f " & TOC_ID & " \h \z", False)
End Function

Private Sub SetupTocStyles(ByVal doc As Document)
    Dim i As Long, w As Single, st As style
    With doc.Sections(1).PageSetup
        w = .PageWidth - .LeftMargin - .RightMargin
    End With
    On Error Resume Next
    For i = 1 To MAX_LEVELS
        Set st = doc.Styles(wdStyleTOC1 - (i - 1))
        With st.Font
            .name = BODY_FONT
            .size = 14
            .bold = (i = 1)
            .Italic = False
        End With
        DropUnits st.ParagraphFormat            ' kieu TOC cua WPS lui le theo "ky tu"
        With st.ParagraphFormat
            .leftIndent = CmToPt(0.5 * (i - 1))
            .FirstLineIndent = 0
            .RightIndent = 0
            .SpaceBefore = 0
            .SpaceAfter = 6
            .LineSpacingRule = wdLineSpaceSingle
            .Alignment = wdAlignParagraphLeft
            .TabStops.ClearAll
            .TabStops.Add Position:=w, Alignment:=wdAlignTabRight, Leader:=wdTabLeaderDots
        End With
    Next i
End Sub

' Cap nhat qua doi tuong TableOfContents (Field.Update tren muc luc da co lam hong
' lien ket so trang: "Bookmark not defined").
Private Sub UpdateToc(ByVal doc As Document, ByVal toc As Field)
    Dim t As TableOfContents, s As Long
    s = toc.code.Start - 1
    For Each t In doc.TablesOfContents
        If t.Range.Start >= s And t.Range.Start <= toc.code.End + 2 Then
            t.Update
            Exit Sub
        End If
    Next t
    toc.Update
End Sub

' Bo dinh dang truc tiep (do Chuan hoa ap vao) de muc luc theo dung style TOC.
Private Sub FormatTocResult(ByVal toc As Field)
    On Error Resume Next
    toc.result.ParagraphFormat.Reset
    toc.result.Font.Reset
End Sub
