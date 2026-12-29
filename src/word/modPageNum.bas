Attribute VB_Name = "modPageNum"
Option Explicit

' danh so trang theo huong dan the thuc (HD 05-HD/VPTW, Nd 30/2020/Nd-CP):
' - Chu so A-rap, o giua dau trang, cach mep tren 10 mm, cach deu hai le phan co chu;
'   khong hien so o trang thu nhat.
' - So trang cua phu luc ghi rieng cho tung phu luc: moi phu luc la mot section rieng,
'   danh lai tu 1 (trang dau phu luc cung khong hien so, nhu trang dau van ban).
' So trang cu o chan trang / dau trang duoc thay the; dau trang co noi dung khac thi giu nguyen va canh bao.

Private mWarn As String

' Canh bao cua lan chay gan nhat (dung cho bao cao chuan hoa).
Public Function PageNumberWarnings() As String
    PageNumberWarnings = mWarn
End Function

' ============================================================ Thuc hien

' Tra ve cac dong "- ..." mo ta viec da lam; canh bao lay qua PageNumberWarnings().
Public Function ApplyPageNumbering(ByVal doc As Document, ByVal fontSize As Single) As String
    Dim heads As Collection, r As Variant, i As Long, n As Long
    Dim isStart() As Boolean, sec As section, out As String

    mWarn = ""
    Set heads = FindAppendixHeadings(doc)
    For Each r In heads
        If MakeSectionStart(doc, r) Then n = n + 1
    Next r

    ReDim isStart(1 To doc.Sections.Count)
    isStart(1) = True
    For Each r In heads
        isStart(doc.Range(r.End - 1, r.End - 1).Sections(1).index) = True
    Next r

    For i = 1 To doc.Sections.Count
        Set sec = doc.Sections(i)
        SetupSection doc, sec, isStart(i), fontSize
    Next i

    out = U("- S\u1ED1 trang ch\u1EEF s\u1ED1 \u1EA2-r\u1EADp, \u1EDF gi\u1EEFa \u0111\u1EA7u trang, c\u00E1ch m\u00E9p tr\u00EAn 10 mm; trang \u0111\u1EA7u kh\u00F4ng hi\u1EC7n s\u1ED1.") & vbCrLf
    If heads.Count > 0 Then
        out = out & U("- \u0110\u00E1nh s\u1ED1 ri\u00EAng cho ") & heads.Count & U(" ph\u1EE5 l\u1EE5c (m\u1ED7i ph\u1EE5 l\u1EE5c \u0111\u00E1nh l\u1EA1i t\u1EEB 1, trang \u0111\u1EA7u ph\u1EE5 l\u1EE5c kh\u00F4ng hi\u1EC7n s\u1ED1)")
        If n > 0 Then out = out & U("; \u0111\u00E3 ch\u00E8n ") & n & U(" ng\u1EAFt section tr\u01B0\u1EDBc ph\u1EE5 l\u1EE5c")
        out = out & "." & vbCrLf
    End If
    ApplyPageNumbering = out
End Function

' Cac doan tieu de "PHU LUC ..." nam sau phan "Noi nhan" (hoac o dau mot trang neu khong co "Noi nhan").
Private Function FindAppendixHeadings(ByVal doc As Document) As Collection
    Dim c As New Collection, p As Paragraph, s As String, boundary As Long
    boundary = MainBodyEnd(doc)
    For Each p In doc.Paragraphs
        If p.Range.Start >= boundary Or boundary < 0 Then
            s = Trim$(Replace(PText(p), Chr(12), ""))
            If IsAppendixHeading(s) Then
                If Not p.Range.Information(wdWithInTable) Then
                    If boundary >= 0 Or AtPageStart(doc, p.Range.Start) Then c.Add p.Range.Duplicate
                End If
            End If
        End If
    Next p
    Set FindAppendixHeadings = c
End Function

Private Function IsAppendixHeading(ByVal s As String) As Boolean
    Dim rest As String
    If Len(s) > 80 Or Not StartsText(s, U("PH\u1EE4 L\u1EE4C")) Then Exit Function
    rest = Mid$(s, Len(U("PH\u1EE4 L\u1EE4C")) + 1, 1)
    If rest <> "" And rest <> " " And rest <> ":" And rest <> "." Then Exit Function
    Select Case Right$(s, 1)
        Case ";", ",": Exit Function
    End Select
    IsAppendixHeading = True
End Function

' Vi tri ket thuc phan chinh van ban: cuoi doan / bang chua "Noi nhan" dau tien; -1 neu khong co.
Private Function MainBodyEnd(ByVal doc As Document) As Long
    Dim r As Range
    MainBodyEnd = -1
    Set r = doc.Content
    With r.Find
        .ClearFormatting
        .text = U("N\u01A1i nh\u1EADn")
        .MatchCase = False
        .Forward = True
        .Wrap = wdFindStop
        If Not .Execute Then Exit Function
    End With
    If r.Information(wdWithInTable) Then
        MainBodyEnd = r.Tables(1).Range.End
    Else
        MainBodyEnd = r.Paragraphs(1).Range.End
    End If
End Function

' doan bat dau o dau section, hoac ngay sau dau ngat trang (bo qua cac doan trong).
Private Function AtPageStart(ByVal doc As Document, ByVal pos As Long) As Boolean
    AtPageStart = (FindBreakBefore(doc, pos) >= 0)
End Function

' Tim dau ngat trang / ngat section ngay truoc pos (chi cach boi doan trong, khoang trang).
' Tra ve vi tri ky tu ngat; = pos neu pos da la dau section; -1 neu khong co.
Private Function FindBreakBefore(ByVal doc As Document, ByVal pos As Long) As Long
    Dim k As Long, ch As String
    FindBreakBefore = -1
    If doc.Range(pos, pos).Sections(1).Range.Start = pos Then FindBreakBefore = pos: Exit Function
    k = pos - 1
    Do While k >= 0
        ch = doc.Range(k, k + 1).text
        Select Case ch
            Case Chr(12): FindBreakBefore = k: Exit Function
            Case vbCr, " ", vbTab, ChrW(160)
                k = k - 1
                If pos - k > 200 Then Exit Function
            Case Else: Exit Function
        End Select
    Loop
End Function

' dua doan phu luc ve dau mot section moi (ngat section sang trang moi). True neu co chen.
Private Function MakeSectionStart(ByVal doc As Document, ByVal head As Range) As Boolean
    Dim pos As Long, bk As Long, q As Range, insPos As Long
    pos = head.Start
    ' "\fPHU LUC": dau ngat trang dinh dau doan -> bo di, thay bang ngat section
    If doc.Range(pos, pos + 1).text = Chr(12) Then
        doc.Range(pos, pos + 1).Delete
        If doc.Range(pos, pos).Sections(1).Range.Start = pos Then Exit Function
        doc.Range(pos, pos).InsertBreak wdSectionBreakNextPage
        MakeSectionStart = True
        Exit Function
    End If
    bk = FindBreakBefore(doc, pos)
    If bk = pos Then Exit Function                                 ' da o dau section
    If bk >= 0 Then
        If doc.Range(bk, bk + 1).Sections(1).Range.End = bk + 1 Then Exit Function   ' la ngat section
        Set q = doc.Range(bk, bk).Paragraphs(1).Range
        If q.Start = head.Start Then
            ' "\fPHU LUC": bo ngat trang, chen ngat section tai do
            doc.Range(bk, bk + 1).Delete
            insPos = bk
        ElseIf Len(CleanText(Replace(q.text, Chr(12), ""))) = 0 Then
            ' ngat trang nam rieng mot doan: thay ca doan bang ngat section
            insPos = q.Start
            q.Delete
        Else
            ' ngat trang o cuoi mot doan co chu
            doc.Range(bk, bk + 1).Delete
            insPos = doc.Range(bk, bk).Paragraphs(1).Range.End
        End If
    Else
        insPos = pos
    End If
    doc.Range(insPos, insPos).InsertBreak wdSectionBreakNextPage
    MakeSectionStart = True
End Function

Private Sub SetupSection(ByVal doc As Document, ByVal sec As section, ByVal isStart As Boolean, ByVal fontSize As Single)
    Dim hdr As HeaderFooter, i As Long

    ' Section co le / chia cot / thut le qua lon (loi 5138): Word khong cho doi PageSetup -> bo qua thuoc tinh do
    On Error Resume Next
    sec.PageSetup.OddAndEvenPagesHeaderFooter = False
    sec.PageSetup.HeaderDistance = MmToPt(10)          ' cach mep tren 10 mm
    If Err.Number <> 0 Then AddWarn "Section " & sec.index & U(": kh\u00F4ng \u0111\u1EB7t \u0111\u01B0\u1EE3c kho\u1EA3ng c\u00E1ch \u0111\u1EA7u trang 10 mm (l\u1EC1 ho\u1EB7c chia c\u1ED9t qu\u00E1 l\u1EDBn).")
    Err.Clear
    sec.PageSetup.DifferentFirstPageHeaderFooter = isStart
    If Err.Number <> 0 Then AddWarn "Section " & sec.index & U(": kh\u00F4ng \u0111\u1EB7t \u0111\u01B0\u1EE3c ""trang \u0111\u1EA7u kh\u00E1c"" cho s\u1ED1 trang; ki\u1EC3m tra l\u1EA1i.")
    Err.Clear
    On Error GoTo 0

    ' So trang cu o chan trang
    For i = 1 To 3
        ClearOldNumbers sec.Footers(i)
    Next i

    With sec.Headers(wdHeaderFooterPrimary).PageNumbers
        .NumberStyle = wdPageNumberStyleArabic
        .RestartNumberingAtSection = isStart
        If isStart Then .StartingNumber = 1
    End With

    Set hdr = sec.Headers(wdHeaderFooterPrimary)
    If sec.index > 1 Then hdr.LinkToPrevious = False
    If ClearOldNumbers(hdr) Then
        PutPageField doc, hdr, fontSize
    Else
        AddWarn U("\u0110\u1EA7u trang section ") & sec.index & U(" \u0111ang c\u00F3 n\u1ED9i dung kh\u00E1c, ch\u01B0a \u0111\u1EB7t s\u1ED1 trang; ki\u1EC3m tra l\u1EA1i.")
    End If

    If isStart Then
        Set hdr = sec.Headers(wdHeaderFooterFirstPage)
        If sec.index > 1 Then hdr.LinkToPrevious = False
        If Not ClearOldNumbers(hdr) Then
            AddWarn U("\u0110\u1EA7u trang th\u1EE9 nh\u1EA5t (section ") & sec.index & U(") \u0111ang c\u00F3 n\u1ED9i dung kh\u00E1c; ki\u1EC3m tra l\u1EA1i.")
        End If
    End If
End Sub

' Xoa noi dung dau/chan trang neu chi la so trang (hoac trong). True neu da trong sau khi xu ly.
Private Function ClearOldNumbers(ByVal hf As HeaderFooter) As Boolean
    Dim i As Long, f As Field, hasNum As Boolean, r As Range
    On Error Resume Next
    hasNum = (hf.PageNumbers.Count > 0)
    For i = hf.PageNumbers.Count To 1 Step -1
        hf.PageNumbers(i).Delete
    Next i
    On Error GoTo 0
    Set r = hf.Range
    For Each f In r.Fields
        Select Case f.Type
            Case wdFieldPage, wdFieldNumPages, wdFieldSectionPages: hasNum = True
        End Select
    Next f
    If Len(CleanText(r.text)) = 0 And r.ShapeRange.Count = 0 And r.InlineShapes.Count = 0 Then
        ' Luon ghi lai chu trong: sau khi xoa khung so trang cu, Word co the de dau trang o trang thai
        ' khong chen duoc truong (loi 4605 "This command is not available").
        r.text = ""
        ClearOldNumbers = True
        Exit Function
    End If
    If r.ShapeRange.Count > 0 Or r.InlineShapes.Count > 0 Then Exit Function
    If hasNum Or IsNumberOnly(CleanText(r.text)) Then
        r.text = ""
        ClearOldNumbers = True
    End If
End Function

' Chuoi chi gom so trang: "2", "- 2 -", "Trang 2", "2/5", "Page 2 of 5"...
Private Function IsNumberOnly(ByVal s As String) As Boolean
    Dim w As Variant
    s = UCase$(s)
    For Each w In Array("TRANG", "PAGE", "OF", U("C\u1EE6A"), "-", "/", ".", " ")
        s = Replace(s, CStr(w), "")
    Next w
    If Len(s) = 0 Then IsNumberOnly = True: Exit Function   ' chi con "Trang", "-"...
    Dim i As Long
    For i = 1 To Len(s)
        If Not IsDigitChar(Mid$(s, i, 1)) Then Exit Function
    Next i
    IsNumberOnly = True
End Function

Private Sub PutPageField(ByVal doc As Document, ByVal hdr As HeaderFooter, ByVal fontSize As Single)
    Dim r As Range, n As Long, en As Long, ed As String
    Set r = hdr.Range
    r.Collapse wdCollapseStart
    On Error Resume Next
    r.Fields.Add r, wdFieldPage, "", False
    If Err.Number <> 0 Then
        ' Loi 4605: ghi mot ky tu tam de Word tao lai dau trang roi chen lai
        Err.Clear
        hdr.Range.text = " "
        Set r = hdr.Range
        r.Collapse wdCollapseStart
        r.Fields.Add r, wdFieldPage, "", False
        If Err.Number = 0 Then
            Set r = hdr.Range
            n = r.Characters.Count
            If n >= 2 Then
                If r.Characters(n - 1).text = " " Then r.Characters(n - 1).text = ""
            End If
        End If
    End If
    If Err.Number <> 0 Then
        ' Van khong chen duoc truong: dung khung so trang co san cua Word (PageNumbers.Add),
        ' roi tra lai thiet lap "trang dau khac" vi lenh nay tu doi no.
        Dim sec As section, dfp As Boolean
        Err.Clear
        Set sec = hdr.Range.Sections(1)
        dfp = sec.PageSetup.DifferentFirstPageHeaderFooter
        hdr.Range.text = ""
        hdr.PageNumbers.Add wdAlignPageNumberCenter, True
        If Err.Number = 0 Then
            sec.PageSetup.DifferentFirstPageHeaderFooter = dfp
            hdr.Range.Font.name = BODY_FONT
            hdr.Range.Font.size = fontSize
            Err.Clear
            On Error GoTo 0
            Exit Sub                                      ' khung so trang da can giua, khong dinh dang lai doan
        End If
    End If
    If Err.Number <> 0 Then
        en = Err.Number: ed = Err.Description
        On Error GoTo 0
        Err.Raise en, , ed
    End If
    On Error GoTo 0
    With hdr.Range
        .Font.name = BODY_FONT
        .Font.size = fontSize
        .Font.bold = False
        .Font.Italic = False
        DropUnits .ParagraphFormat
        With .ParagraphFormat
            .Alignment = wdAlignParagraphCenter
            .leftIndent = 0
            .RightIndent = 0
            .FirstLineIndent = 0
            .SpaceBefore = 0
            .SpaceAfter = 0
            .LineSpacingRule = wdLineSpaceSingle
        End With
    End With
End Sub

Private Sub AddWarn(ByVal s As String)
    If InStr(1, mWarn, s, vbBinaryCompare) = 0 Then mWarn = mWarn & "- " & s & vbCrLf
End Sub
