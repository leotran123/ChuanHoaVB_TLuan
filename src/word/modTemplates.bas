Attribute VB_Name = "modTemplates"
Option Explicit

' Tao van ban mau: dung noi dung (bang tieu de, ten loai, trich yeu, noi dung, bang chu ky)
' tu Thong tin don vi dang chon, sau do goi NormalizeDocument de ap the thuc - dung chung mot
' bo quy tac voi nut Chuan hoa. Cho can dien dat trong [ ... ] va to vang.
' Danh sach mau: modRules.TemplateList (nhom DANG, NHA_NUOC, MTTQ).

Public Sub CreateTemplateFromRibbon(ByVal grp As String, ByVal idx As Long)
    Dim doc As Document
    Set doc = CreateTemplate(grp, idx)
    If Not doc Is Nothing Then doc.Activate
End Sub

Public Function CreateTemplate(ByVal grp As String, ByVal idx As Long) As Document
    Dim block As Long, label As String, typeName As String, code As String, kind As String
    Select Case grp
        Case "DANG": block = BLOCK_DANG
        Case "MTTQ": block = BLOCK_MTTQ
        Case Else
            block = UnitBlock()
            If IsPartyBlock(block) Or block = BLOCK_MTTQ Then block = BLOCK_CHINH_QUYEN
    End Select
    GetTemplateInfo grp, idx, label, typeName, code, kind
    If Len(typeName) = 0 Then Exit Function
    Set CreateTemplate = BuildTemplate(block, typeName, code, kind)
End Function

Private Function UnitOr(ByVal block As Long, ByVal key As String, ByVal placeholder As String) As String
    UnitOr = GetUnit(block, key)
    If Len(Trim$(UnitOr)) = 0 Then UnitOr = placeholder
End Function

Private Function JoinUpper(ByVal parts As Collection) As String
    Dim v As Variant, s As String
    For Each v In parts
        If Len(s) > 0 Then s = s & vbCr
        s = s & UCase$(CStr(v))
    Next v
    JoinUpper = s
End Function

Private Function BuildTemplate(ByVal block As Long, ByVal typeName As String, ByVal code As String, _
                               ByVal kind As String) As Document
    Dim doc As Document, isParty As Boolean, isLetter As Boolean, isMinutes As Boolean, attached As Boolean
    Dim t As Table, s As String, vt As String, lines As Variant, i As Long, r As Range
    Dim parents As Collection, agencies As Collection

    isParty = IsPartyBlock(block)
    isLetter = (kind = "CV")
    isMinutes = (kind = "BB")
    attached = (kind = "KEMQD")       ' van ban ban hanh kem theo quyet dinh: khong co so, ngay

    Application.ScreenUpdating = False
    Set doc = Documents.Add
    PrepareStyles doc

    ' ---- Bang tieu de 2 x 2
    Set t = doc.Tables.Add(doc.Paragraphs(1).Range, 2, 2)
    Set parents = SplitLines(GetUnit(block, "CAPTREN"))
    Set agencies = SplitLines(GetUnit(block, "COQUAN"))
    If parents.Count = 0 And isParty Then parents.Add U("[\u0110\u1EA2NG B\u1ED8 C\u1EA4P TR\u00CAN]")
    If agencies.Count = 0 Then agencies.Add IIf(isParty, U("[T\u00CAN C\u1EA4P \u1EE6Y BAN H\u00C0NH]"), U("[T\u00CAN C\u01A0 QUAN BAN H\u00C0NH]"))
    s = JoinUpper(parents)
    If Len(s) > 0 Then s = s & vbCr
    t.Cell(1, 1).Range.text = s & JoinUpper(agencies)
    If isParty Then
        t.Cell(1, 2).Range.text = U("\u0110\u1EA2NG C\u1ED8NG S\u1EA2N VI\u1EC6T NAM")
    Else
        t.Cell(1, 2).Range.text = U("C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM") & vbCr & U("\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc")
    End If

    If attached Then
        t.rows(2).Delete
    Else
        vt = UnitOr(block, "VIETTAT", U("[VI\u1EBET T\u1EAET]"))
        If isParty Then
            s = U("S\u1ED1      -") & code & "/" & vt
        ElseIf isLetter Then
            s = U("S\u1ED1:      /") & vt & U("-[VT \u0111\u01A1n v\u1ECB so\u1EA1n th\u1EA3o]")
        Else
            s = U("S\u1ED1:      /") & code & "-" & vt
        End If
        If isLetter Then
            If isParty Then
                s = s & vbCr & U("v\u1EC1 vi\u1EC7c [tr\u00EDch y\u1EBFu n\u1ED9i dung c\u00F4ng v\u0103n]")
            Else
                s = s & vbCr & U("V/v [tr\u00EDch y\u1EBFu n\u1ED9i dung c\u00F4ng v\u0103n]")
            End If
        End If
        t.Cell(2, 1).Range.text = s
        s = UnitOr(block, "DIADANH", U("[\u0110\u1ECBa danh]")) & U(", ng\u00E0y      th\u00E1ng      n\u0103m ") & Year(Date)
        If isParty Then
            ' dang: ngay thang ngay duoi dANG CONG SAN VIET NAM, o duoi de trong
            Set r = t.Cell(1, 2).Range
            r.MoveEnd wdCharacter, -1
            r.InsertAfter vbCr & s
        Else
            ' Nha nuoc: ngay thang o hang duoi, ngang dong so, ky hieu
            t.Cell(2, 2).Range.text = s
        End If
    End If

    ' ---- Noi dung
    lines = TemplateBody(kind, typeName, isParty, UnitOr(block, "VIETTAT", U("[VI\u1EBET T\u1EAET]")))
    For i = LBound(lines) To UBound(lines)
        AppendParagraph doc, CStr(lines(i))
    Next i

    ' ---- Bang chu ky
    Set t = doc.Tables.Add(doc.Paragraphs.last.Range, 1, 2)
    If isMinutes Then
        If isParty Then
            t.Cell(1, 1).Range.text = U("NG\u01AF\u1EDCI GHI BI\u00CAN B\u1EA2N") & vbCr & vbCr & vbCr & vbCr & vbCr & U("[H\u1ECD v\u00E0 t\u00EAn]")
            t.Cell(1, 2).Range.text = U("CH\u1EE6 TR\u00CC H\u1ED8I NGH\u1ECA") & vbCr & vbCr & vbCr & vbCr & vbCr & U("[H\u1ECD v\u00E0 t\u00EAn]")
        Else
            t.Cell(1, 1).Range.text = U("TH\u01AF K\u00DD") & vbCr & vbCr & vbCr & vbCr & vbCr & U("[H\u1ECD v\u00E0 t\u00EAn]")
            t.Cell(1, 2).Range.text = U("CH\u1EE6 T\u1ECCA") & vbCr & vbCr & vbCr & vbCr & vbCr & U("[H\u1ECD v\u00E0 t\u00EAn]")
        End If
    Else
        If attached Then
            ' Van ban kem theo quyet dinh: chi co chu ky, khong co Noi nhan
        ElseIf isParty Then
            t.Cell(1, 1).Range.text = U("N\u01A1i nh\u1EADn:") & vbCr & IIf(kind = "CV" Or kind = "TTR", U("- Nh\u01B0 tr\u00EAn;"), U("- [N\u01A1i nh\u1EADn];")) & vbCr & "- [...];" & vbCr & U("- L\u01B0u V\u0103n ph\u00F2ng [c\u1EA5p \u1EE7y].")
        Else
            t.Cell(1, 1).Range.text = U("N\u01A1i nh\u1EADn:") & vbCr & U("- Nh\u01B0 tr\u00EAn;") & vbCr & "- [...];" & vbCr & U("- L\u01B0u: VT, [...].")
        End If
        t.Cell(1, 2).Range.text = SignatureText(block)
    End If

    NormalizeDocument doc, block
    HighlightPlaceholders doc
    doc.Range(0, 0).Select
    Application.ScreenUpdating = True
    Set BuildTemplate = doc
End Function

Private Function SignatureText(ByVal block As Long) As String
    Dim s As String, auth As Collection, pos As Collection, signer As String
    Set auth = SplitLines(GetUnit(block, "THAMQUYEN"))
    Set pos = SplitLines(GetUnit(block, "CHUCVU"))
    If pos.Count = 0 Then pos.Add U("[CH\u1EE8C V\u1EE4 NG\u01AF\u1EDCI K\u00DD]")
    signer = GetUnit(block, "HOTEN")
    If Len(signer) = 0 Then signer = U("[H\u1ECD v\u00E0 t\u00EAn]")
    s = JoinUpper(auth)
    If Len(s) > 0 Then s = s & vbCr
    s = s & JoinUpper(pos) & vbCr & vbCr & vbCr & vbCr & vbCr & signer
    SignatureText = s
End Function

Private Sub AppendParagraph(ByVal doc As Document, ByVal text As String)
    Dim r As Range
    Set r = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
    r.InsertAfter text & vbCr
End Sub

Private Sub PrepareStyles(ByVal doc As Document)
    On Error Resume Next
    With doc.Styles(wdStyleNormal)
        .Font.name = BODY_FONT
        .Font.size = 14
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
        .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
    End With
End Sub

Public Sub HighlightPlaceholders(ByVal doc As Document)
    Dim r As Range
    Set r = doc.Content
    With r.Find
        .ClearFormatting
        .text = "\[*\]"
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop
    End With
    Do While r.Find.Execute
        r.HighlightColorIndex = wdYellow
        r.Collapse wdCollapseEnd
    Loop
End Sub

' Noi dung mau theo dang van ban. Dong dau la ten loai (tru cong van), dong sau la trich yeu.
Private Function TemplateBody(ByVal kind As String, ByVal typeName As String, ByVal isParty As Boolean, _
                              ByVal vt As String) As Variant
    Dim ve As String
    ve = IIf(isParty, U("v\u1EC1"), U("V\u1EC1"))          ' trich yeu: khoi dang viet thuong, Nha nuoc viet hoa chu dau
    Select Case kind
        Case "NQ"
            TemplateBody = Array(typeName, U("[v\u1EC1 ...]"), _
                U("- C\u0103n c\u1EE9 \u0110i\u1EC1u l\u1EC7 \u0110\u1EA3ng;"), _
                U("- C\u0103n c\u1EE9 [Quy ch\u1EBF l\u00E0m vi\u1EC7c c\u1EE7a ...];"), _
                U("- C\u0103n c\u1EE9 [...],"), _
                U("[T\u00CAN C\u1EA4P \u1EE6Y] QUY\u1EBET NGH\u1ECA:"), _
                U("1. [N\u1ED9i dung ngh\u1ECB quy\u1EBFt]."), _
                U("2. [T\u1ED5 ch\u1EE9c th\u1EF1c hi\u1EC7n]."))
        Case "QD"
            If isParty Then
                TemplateBody = Array(typeName, U("[v\u1EC1 vi\u1EC7c ...]"), _
                    U("[BAN TH\u01AF\u1EDCNG V\u1EE4 \u0110\u1EA2NG \u1EE6Y ...]"), _
                    U("- C\u0103n c\u1EE9 \u0110i\u1EC1u l\u1EC7 \u0110\u1EA3ng;"), _
                    U("- C\u0103n c\u1EE9 [Quy ch\u1EBF l\u00E0m vi\u1EC7c c\u1EE7a ...];"), _
                    U("- X\u00E9t \u0111\u1EC1 ngh\u1ECB c\u1EE7a [...],"), _
                    U("QUY\u1EBET \u0110\u1ECANH"), _
                    U("\u0110i\u1EC1u 1. [N\u1ED9i dung quy\u1EBFt \u0111\u1ECBnh]."), _
                    U("\u0110i\u1EC1u 2. [Hi\u1EC7u l\u1EF1c thi h\u00E0nh]."), _
                    U("\u0110i\u1EC1u 3. [C\u00E1c c\u01A1 quan, \u0111\u01A1n v\u1ECB v\u00E0 c\u00E1 nh\u00E2n c\u00F3 li\u00EAn quan] c\u0103n c\u1EE9 Quy\u1EBFt \u0111\u1ECBnh thi h\u00E0nh."))
            Else
                TemplateBody = Array(typeName, U("[V\u1EC1 vi\u1EC7c ...]"), _
                    U("[TH\u1EA8M QUY\u1EC0N BAN H\u00C0NH, VD: CH\u1EE6 T\u1ECACH \u1EE6Y BAN NH\u00C2N D\u00C2N X\u00C3 ...]"), _
                    U("C\u0103n c\u1EE9 [Lu\u1EADt T\u1ED5 ch\u1EE9c ch\u00EDnh quy\u1EC1n \u0111\u1ECBa ph\u01B0\u01A1ng ...];"), _
                    U("C\u0103n c\u1EE9 [...];"), _
                    U("Theo \u0111\u1EC1 ngh\u1ECB c\u1EE7a [...]."), _
                    U("QUY\u1EBET \u0110\u1ECANH:"), _
                    U("\u0110i\u1EC1u 1. [N\u1ED9i dung quy\u1EBFt \u0111\u1ECBnh]."), _
                    U("\u0110i\u1EC1u 2. Quy\u1EBFt \u0111\u1ECBnh n\u00E0y c\u00F3 hi\u1EC7u l\u1EF1c k\u1EC3 t\u1EEB ng\u00E0y k\u00FD."), _
                    U("\u0110i\u1EC1u 3. [Ch\u00E1nh V\u0103n ph\u00F2ng, ...] ch\u1ECBu tr\u00E1ch nhi\u1EC7m thi h\u00E0nh Quy\u1EBFt \u0111\u1ECBnh n\u00E0y./."))
            End If
        Case "QDBH"
            TemplateBody = Array(typeName, U("Ban h\u00E0nh [Quy ch\u1EBF / Quy \u0111\u1ECBnh ...]"), _
                U("[TH\u1EA8M QUY\u1EC0N BAN H\u00C0NH, VD: CH\u1EE6 T\u1ECACH \u1EE6Y BAN NH\u00C2N D\u00C2N X\u00C3 ...]"), _
                U("C\u0103n c\u1EE9 [Lu\u1EADt T\u1ED5 ch\u1EE9c ch\u00EDnh quy\u1EC1n \u0111\u1ECBa ph\u01B0\u01A1ng ...];"), _
                U("C\u0103n c\u1EE9 [...];"), _
                U("Theo \u0111\u1EC1 ngh\u1ECB c\u1EE7a [...]."), _
                U("QUY\u1EBET \u0110\u1ECANH:"), _
                U("\u0110i\u1EC1u 1. Ban h\u00E0nh k\u00E8m theo Quy\u1EBFt \u0111\u1ECBnh n\u00E0y [Quy ch\u1EBF / Quy \u0111\u1ECBnh ...]."), _
                U("\u0110i\u1EC1u 2. Quy\u1EBFt \u0111\u1ECBnh n\u00E0y c\u00F3 hi\u1EC7u l\u1EF1c k\u1EC3 t\u1EEB ng\u00E0y k\u00FD."), _
                U("\u0110i\u1EC1u 3. [Ch\u00E1nh V\u0103n ph\u00F2ng, ...] ch\u1ECBu tr\u00E1ch nhi\u1EC7m thi h\u00E0nh Quy\u1EBFt \u0111\u1ECBnh n\u00E0y./."))
        Case "QDUQ"
            TemplateBody = Array(typeName, U("V\u1EC1 vi\u1EC7c \u1EE7y quy\u1EC1n [...]"), _
                U("[TH\u1EA8M QUY\u1EC0N BAN H\u00C0NH, VD: CH\u1EE6 T\u1ECACH \u1EE6Y BAN NH\u00C2N D\u00C2N X\u00C3 ...]"), _
                U("C\u0103n c\u1EE9 [Lu\u1EADt T\u1ED5 ch\u1EE9c ch\u00EDnh quy\u1EC1n \u0111\u1ECBa ph\u01B0\u01A1ng ...];"), _
                U("C\u0103n c\u1EE9 [...];"), _
                U("Theo \u0111\u1EC1 ngh\u1ECB c\u1EE7a [...]."), _
                U("QUY\u1EBET \u0110\u1ECANH:"), _
                U("\u0110i\u1EC1u 1. \u1EE6y quy\u1EC1n cho [\u00F4ng/b\u00E0 ...], [ch\u1EE9c v\u1EE5 ...] th\u1EF1c hi\u1EC7n [n\u1ED9i dung \u1EE7y quy\u1EC1n]."), _
                U("\u0110i\u1EC1u 2. Th\u1EDDi h\u1EA1n \u1EE7y quy\u1EC1n: t\u1EEB ng\u00E0y [...] \u0111\u1EBFn ng\u00E0y [...]. Ng\u01B0\u1EDDi \u0111\u01B0\u1EE3c \u1EE7y quy\u1EC1n kh\u00F4ng \u0111\u01B0\u1EE3c \u1EE7y quy\u1EC1n l\u1EA1i cho ng\u01B0\u1EDDi kh\u00E1c."), _
                U("\u0110i\u1EC1u 3. Quy\u1EBFt \u0111\u1ECBnh n\u00E0y c\u00F3 hi\u1EC7u l\u1EF1c k\u1EC3 t\u1EEB ng\u00E0y k\u00FD. [Ch\u00E1nh V\u0103n ph\u00F2ng, ...] v\u00E0 [\u00F4ng/b\u00E0 ...] ch\u1ECBu tr\u00E1ch nhi\u1EC7m thi h\u00E0nh Quy\u1EBFt \u0111\u1ECBnh n\u00E0y./."))
        Case "KEMQD"
            TemplateBody = Array(typeName, U("[tr\u00EDch y\u1EBFu n\u1ED9i dung]"), _
                U("(Ban h\u00E0nh k\u00E8m theo Quy\u1EBFt \u0111\u1ECBnh s\u1ED1      /Q\u0110-") & vt & U(" ng\u00E0y      th\u00E1ng      n\u0103m ") & Year(Date) & U(" c\u1EE7a [...])"), _
                U("Ch\u01B0\u01A1ng I"), U("QUY \u0110\u1ECANH CHUNG"), _
                U("\u0110i\u1EC1u 1. Ph\u1EA1m vi \u0111i\u1EC1u ch\u1EC9nh v\u00E0 \u0111\u1ED1i t\u01B0\u1EE3ng \u00E1p d\u1EE5ng"), "[...].", _
                U("\u0110i\u1EC1u 2. [Nguy\u00EAn t\u1EAFc ...]"), "[...].", _
                U("Ch\u01B0\u01A1ng II"), U("[N\u1ED8I DUNG C\u1EE4 TH\u1EC2]"), _
                U("\u0110i\u1EC1u 3. [...]"), "[...].", _
                U("Ch\u01B0\u01A1ng III"), U("T\u1ED4 CH\u1EE8C TH\u1EF0C HI\u1EC6N"), _
                U("\u0110i\u1EC1u 4. Tr\u00E1ch nhi\u1EC7m thi h\u00E0nh"), "[...]./.")
        Case "NQCB"
            TemplateBody = Array(typeName, U("[V\u1EC1 ...]"), _
                U("H\u1ED8I \u0110\u1ED2NG NH\u00C2N D\u00C2N [X\u00C3 ...]"), U("KH\u00D3A [...], K\u1EF2 H\u1ECCP TH\u1EE8 [...]"), _
                U("C\u0103n c\u1EE9 [Lu\u1EADt T\u1ED5 ch\u1EE9c ch\u00EDnh quy\u1EC1n \u0111\u1ECBa ph\u01B0\u01A1ng ...];"), _
                U("X\u00E9t [T\u1EDD tr\u00ECnh s\u1ED1 ... ng\u00E0y ... c\u1EE7a ...]; B\u00E1o c\u00E1o th\u1EA9m tra c\u1EE7a [...]; \u00FD ki\u1EBFn th\u1EA3o lu\u1EADn c\u1EE7a \u0111\u1EA1i bi\u1EC3u H\u1ED9i \u0111\u1ED3ng nh\u00E2n d\u00E2n t\u1EA1i k\u1EF3 h\u1ECDp."), _
                U("QUY\u1EBET NGH\u1ECA:"), _
                U("\u0110i\u1EC1u 1. [N\u1ED9i dung ngh\u1ECB quy\u1EBFt]."), _
                U("\u0110i\u1EC1u 2. T\u1ED5 ch\u1EE9c th\u1EF1c hi\u1EC7n"), "[...].", _
                U("Ngh\u1ECB quy\u1EBFt n\u00E0y \u0111\u00E3 \u0111\u01B0\u1EE3c H\u1ED9i \u0111\u1ED3ng nh\u00E2n d\u00E2n [x\u00E3 ...] kh\u00F3a [...], k\u1EF3 h\u1ECDp th\u1EE9 [...] th\u00F4ng qua ng\u00E0y [...] v\u00E0 c\u00F3 hi\u1EC7u l\u1EF1c t\u1EEB ng\u00E0y [...]./."))
        Case "NQHN"
            TemplateBody = Array(typeName, U("H\u1ED9i ngh\u1ECB [...]"), _
                U("Ng\u00E0y [...], [\u1EE6y ban M\u1EB7t tr\u1EADn T\u1ED5 qu\u1ED1c Vi\u1EC7t Nam x\u00E3 ...] t\u1ED5 ch\u1EE9c H\u1ED9i ngh\u1ECB [...]."), _
                U("Sau khi nghe [b\u00E1o c\u00E1o ...] v\u00E0 th\u1EA3o lu\u1EADn, H\u1ED9i ngh\u1ECB th\u1ED1ng nh\u1EA5t:"), _
                U("QUY\u1EBET NGH\u1ECA"), _
                U("1. [N\u1ED9i dung ngh\u1ECB quy\u1EBFt]."), _
                U("2. [T\u1ED5 ch\u1EE9c th\u1EF1c hi\u1EC7n]."))
        Case "KH"
            TemplateBody = Array(typeName, U("[tr\u00EDch y\u1EBFu n\u1ED9i dung k\u1EBF ho\u1EA1ch]"), _
                U("Th\u1EF1c hi\u1EC7n [...], [c\u01A1 quan] x\u00E2y d\u1EF1ng K\u1EBF ho\u1EA1ch [...] nh\u01B0 sau:"), _
                U("I. M\u1EE4C \u0110\u00CDCH, Y\u00CAU C\u1EA6U"), U("1. M\u1EE5c \u0111\u00EDch"), "[...].", U("2. Y\u00EAu c\u1EA7u"), "[...].", _
                U("II. N\u1ED8I DUNG"), "[...].", _
                U("III. T\u1ED4 CH\u1EE8C TH\u1EF0C HI\u1EC6N"), "[...].")
        Case "BC"
            TemplateBody = Array(typeName, U("[tr\u00EDch y\u1EBFu n\u1ED9i dung b\u00E1o c\u00E1o]"), _
                U("Th\u1EF1c hi\u1EC7n [...], [c\u01A1 quan] b\u00E1o c\u00E1o [...] nh\u01B0 sau:"), _
                U("I. [K\u1EBET QU\u1EA2 TH\u1EF0C HI\u1EC6N]"), "[...].", _
                U("II. [H\u1EA0N CH\u1EBE, KHUY\u1EBET \u0110I\u1EC2M V\u00C0 NGUY\u00CAN NH\u00C2N]"), "[...].", _
                U("III. [PH\u01AF\u01A0NG H\u01AF\u1EDANG, NHI\u1EC6M V\u1EE4 TH\u1EDCI GIAN T\u1EDAI]"), "[...].")
        Case "TB"
            TemplateBody = Array(typeName, U("[tr\u00EDch y\u1EBFu n\u1ED9i dung th\u00F4ng b\u00E1o]"), _
                U("[N\u1ED9i dung th\u00F4ng b\u00E1o]."))
        Case "TTR"
            TemplateBody = Array(typeName, "[" & ve & " ...]", _
                IIf(isParty, U("K\u00EDnh tr\u00ECnh: - [...];"), U("K\u00EDnh g\u1EEDi: - [...];")), "- [...].", _
                U("[S\u1EF1 c\u1EA7n thi\u1EBFt, c\u0103n c\u1EE9 \u0111\u1EC1 xu\u1EA5t]."), _
                U("[N\u1ED9i dung \u0111\u1EC1 ngh\u1ECB]."), _
                U("K\u00EDnh tr\u00ECnh [...] xem x\u00E9t, quy\u1EBFt \u0111\u1ECBnh."))
        Case "CV"
            TemplateBody = Array(U("K\u00EDnh g\u1EEDi: - [...];"), "- [...].", _
                U("[N\u1ED9i dung c\u00F4ng v\u0103n]."), _
                IIf(isParty, U("[\u0110\u1EC1 ngh\u1ECB ...]."), U("[\u0110\u1EC1 ngh\u1ECB ...]./.")))
        Case "GM"
            TemplateBody = Array(typeName, U("[d\u1EF1 ...]"), _
                U("[T\u00EAn c\u01A1 quan] tr\u00E2n tr\u1ECDng k\u00EDnh m\u1EDDi: [\u0111\u1ED3ng ch\u00ED ...]."), _
                U("D\u1EF1: [...]."), _
                U("Th\u1EDDi gian: [...] gi\u1EDD [...], ng\u00E0y [...]."), _
                U("\u0110\u1ECBa \u0111i\u1EC3m: [...]."), _
                U("[\u0110\u1EC1 ngh\u1ECB ...]."))
        Case "BB"
            TemplateBody = Array(typeName, U("[tr\u00EDch y\u1EBFu n\u1ED9i dung bi\u00EAn b\u1EA3n]"), _
                U("Th\u1EDDi gian b\u1EAFt \u0111\u1EA7u: [...] gi\u1EDD [...], ng\u00E0y [...]."), _
                U("\u0110\u1ECBa \u0111i\u1EC3m: [...]."), _
                U("Th\u00E0nh ph\u1EA7n tham d\u1EF1: [...]."), _
                U("Ch\u1EE7 tr\u00EC: [...]; Th\u01B0 k\u00FD: [...]."), _
                U("N\u1ED8I DUNG"), _
                U("[Di\u1EC5n bi\u1EBFn, \u00FD ki\u1EBFn, k\u1EBFt lu\u1EADn]."), _
                U("Cu\u1ED9c h\u1ECDp k\u1EBFt th\u00FAc l\u00FAc [...] gi\u1EDD [...] c\u00F9ng ng\u00E0y."))
        Case "QDI", "QC"
            TemplateBody = Array(typeName, U("[v\u1EC1 ...]"), _
                U("- C\u0103n c\u1EE9 \u0110i\u1EC1u l\u1EC7 \u0110\u1EA3ng;"), _
                U("- C\u0103n c\u1EE9 [Quy ch\u1EBF l\u00E0m vi\u1EC7c c\u1EE7a ...];"), _
                U("- X\u00E9t \u0111\u1EC1 ngh\u1ECB c\u1EE7a [...],"), _
                U("[BAN TH\u01AF\u1EDCNG V\u1EE4 \u0110\u1EA2NG \u1EE6Y ...] ") & IIf(kind = "QC", U("BAN H\u00C0NH QUY CH\u1EBE"), U("QUY \u0110\u1ECANH")) & ":", _
                U("Ch\u01B0\u01A1ng I"), U("QUY \u0110\u1ECANH CHUNG"), _
                U("\u0110i\u1EC1u 1. Ph\u1EA1m vi \u0111i\u1EC1u ch\u1EC9nh, \u0111\u1ED1i t\u01B0\u1EE3ng \u00E1p d\u1EE5ng"), "[...].", _
                U("Ch\u01B0\u01A1ng II"), U("[N\u1ED8I DUNG C\u1EE4 TH\u1EC2]"), _
                U("\u0110i\u1EC1u 2. [...]"), "[...].", _
                U("Ch\u01B0\u01A1ng III"), U("T\u1ED4 CH\u1EE8C TH\u1EF0C HI\u1EC6N"), _
                U("\u0110i\u1EC1u 3. Hi\u1EC7u l\u1EF1c thi h\u00E0nh"), "[...].")
        Case "CT"
            TemplateBody = Array(typeName, "[" & ve & " ...]", _
                U("[\u0110\u00E1nh gi\u00E1 t\u00ECnh h\u00ECnh, n\u00EAu l\u00FD do ban h\u00E0nh ch\u1EC9 th\u1ECB]."), _
                U("\u0110\u1EC3 [...], [Ban Th\u01B0\u1EDDng v\u1EE5 / Ch\u1EE7 t\u1ECBch ...] y\u00EAu c\u1EA7u:"), _
                U("1. [Nhi\u1EC7m v\u1EE5, gi\u1EA3i ph\u00E1p]."), _
                "2. [...].", _
                U("3. [T\u1ED5 ch\u1EE9c th\u1EF1c hi\u1EC7n]."))
        Case "KL"
            TemplateBody = Array(typeName, U("[c\u1EE7a Ban Th\u01B0\u1EDDng v\u1EE5 v\u1EC1 ...]"), _
                U("Ng\u00E0y [...], [Ban Th\u01B0\u1EDDng v\u1EE5 \u0110\u1EA3ng \u1EE7y ...] \u0111\u00E3 h\u1ECDp, nghe [...] b\u00E1o c\u00E1o [...]. Sau khi th\u1EA3o lu\u1EADn, Ban Th\u01B0\u1EDDng v\u1EE5 k\u1EBFt lu\u1EADn nh\u01B0 sau:"), _
                U("1. [\u0110\u00E1nh gi\u00E1]."), _
                U("2. [Nhi\u1EC7m v\u1EE5, gi\u1EA3i ph\u00E1p]."), _
                U("3. [T\u1ED5 ch\u1EE9c th\u1EF1c hi\u1EC7n]."))
        Case "HD"
            TemplateBody = Array(typeName, U("[tr\u00EDch y\u1EBFu n\u1ED9i dung h\u01B0\u1EDBng d\u1EABn]"), _
                U("Th\u1EF1c hi\u1EC7n [...], [c\u01A1 quan] h\u01B0\u1EDBng d\u1EABn [...] nh\u01B0 sau:"), _
                U("I. [M\u1EE4C \u0110\u00CDCH, Y\u00CAU C\u1EA6U]"), "[...].", _
                U("II. [N\u1ED8I DUNG H\u01AF\u1EDANG D\u1EAAN]"), "[...].", _
                U("III. T\u1ED4 CH\u1EE8C TH\u1EF0C HI\u1EC6N"), "[...].")
        Case "CTR"
            TemplateBody = Array(typeName, U("[tr\u00EDch y\u1EBFu n\u1ED9i dung ch\u01B0\u01A1ng tr\u00ECnh]"), _
                U("Th\u1EF1c hi\u1EC7n [...], [c\u01A1 quan] ban h\u00E0nh Ch\u01B0\u01A1ng tr\u00ECnh [...] nh\u01B0 sau:"), _
                U("I. M\u1EE4C \u0110\u00CDCH, Y\u00CAU C\u1EA6U"), "[...].", _
                U("II. N\u1ED8I DUNG, NHI\u1EC6M V\u1EE4"), "[...].", _
                U("III. T\u1ED4 CH\u1EE8C TH\u1EF0C HI\u1EC6N"), "[...].")
        Case "CTRPH"
            TemplateBody = Array(typeName, U("[gi\u1EEFa ... v\u00E0 ... v\u1EC1 ...]"), _
                U("C\u0103n c\u1EE9 [...], [\u1EE6y ban M\u1EB7t tr\u1EADn T\u1ED5 qu\u1ED1c Vi\u1EC7t Nam x\u00E3 ...] v\u00E0 [c\u01A1 quan ph\u1ED1i h\u1EE3p] th\u1ED1ng nh\u1EA5t Ch\u01B0\u01A1ng tr\u00ECnh ph\u1ED1i h\u1EE3p [...] nh\u01B0 sau:"), _
                U("I. M\u1EE4C \u0110\u00CDCH, Y\u00CAU C\u1EA6U"), "[...].", _
                U("II. N\u1ED8I DUNG PH\u1ED0I H\u1EE2P"), "[...].", _
                U("III. PH\u01AF\u01A0NG TH\u1EE8C PH\u1ED0I H\u1EE2P"), "[...].", _
                U("IV. T\u1ED4 CH\u1EE8C TH\u1EF0C HI\u1EC6N"), "[...].")
        Case "TTRI"
            TemplateBody = Array(typeName, U("[v\u1EC1 ...]"), _
                U("[N\u1ED9i dung th\u00F4ng tri]."), _
                U("[Y\u00EAu c\u1EA7u c\u00E1c c\u1EA5p \u1EE7y, t\u1ED5 ch\u1EE9c \u0111\u1EA3ng th\u1EF1c hi\u1EC7n ...]."))
        Case "DA"
            TemplateBody = Array(typeName, U("[tr\u00EDch y\u1EBFu n\u1ED9i dung \u0111\u1EC1 \u00E1n]"), _
                U("I. S\u1EF0 C\u1EA6N THI\u1EBET, C\u0102N C\u1EE8 X\u00C2Y D\u1EF0NG \u0110\u1EC0 \u00C1N"), "[...].", _
                U("II. M\u1EE4C TI\u00CAU, NHI\u1EC6M V\u1EE4"), "[...].", _
                U("III. N\u1ED8I DUNG, GI\u1EA2I PH\u00C1P"), "[...].", _
                U("IV. KINH PH\u00CD TH\u1EF0C HI\u1EC6N"), "[...].", _
                U("V. T\u1ED4 CH\u1EE8C TH\u1EF0C HI\u1EC6N"), "[...].")
        Case "GGT"
            TemplateBody = Array(typeName, _
                U("[T\u00EAn c\u01A1 quan] tr\u00E2n tr\u1ECDng gi\u1EDBi thi\u1EC7u: [\u00F4ng/b\u00E0, \u0111\u1ED3ng ch\u00ED ...]"), _
                U("Ch\u1EE9c v\u1EE5: [...]."), _
                U("\u0110\u01B0\u1EE3c c\u1EED \u0111\u1EBFn: [...]."), _
                U("V\u1EC1 vi\u1EC7c: [...]."), _
                U("\u0110\u1EC1 ngh\u1ECB [Qu\u00FD c\u01A1 quan] t\u1EA1o \u0111i\u1EC1u ki\u1EC7n \u0111\u1EC3 [\u00F4ng/b\u00E0, \u0111\u1ED3ng ch\u00ED] c\u00F3 t\u00EAn \u1EDF tr\u00EAn ho\u00E0n th\u00E0nh nhi\u1EC7m v\u1EE5."), _
                U("Gi\u1EA5y n\u00E0y c\u00F3 gi\u00E1 tr\u1ECB \u0111\u1EBFn h\u1EBFt ng\u00E0y [...]."))
        Case "GNP"
            TemplateBody = Array(typeName, _
                U("X\u00E9t [\u0110\u01A1n \u0111\u1EC1 ngh\u1ECB ngh\u1EC9 ph\u00E9p ng\u00E0y ... c\u1EE7a \u00F4ng/b\u00E0 ...],"), _
                U("[Th\u1EE7 tr\u01B0\u1EDFng c\u01A1 quan] c\u1EA5p cho: [\u00F4ng/b\u00E0 ...]"), _
                U("Ch\u1EE9c v\u1EE5: [...]; \u0110\u01A1n v\u1ECB c\u00F4ng t\u00E1c: [...]."), _
                U("\u0110\u01B0\u1EE3c ngh\u1EC9 ph\u00E9p n\u0103m [...] trong th\u1EDDi gian [...] ng\u00E0y, k\u1EC3 t\u1EEB ng\u00E0y [...] \u0111\u1EBFn h\u1EBFt ng\u00E0y [...]."), _
                U("T\u1EA1i: [n\u01A1i ngh\u1EC9 ph\u00E9p]."))
        Case "CD"
            TemplateBody = Array(typeName, U("[V\u1EC1 vi\u1EC7c ...]"), _
                U("[CH\u1EE6 T\u1ECACH \u1EE6Y BAN NH\u00C2N D\u00C2N X\u00C3 ...] \u0111i\u1EC7n:"), _
                U("- [Th\u1EE7 tr\u01B0\u1EDFng c\u00E1c c\u01A1 quan, \u0111\u01A1n v\u1ECB ...];"), _
                U("[N\u1ED9i dung c\u00F4ng \u0111i\u1EC7n]."))
        Case "PC"
            TemplateBody = Array(typeName, U("[tr\u00EDch y\u1EBFu n\u1ED9i dung v\u0103n b\u1EA3n \u0111\u01B0\u1EE3c chuy\u1EC3n]"), _
                U("[T\u00EAn c\u01A1 quan] chuy\u1EC3n [v\u0103n b\u1EA3n / h\u1ED3 s\u01A1 ...] \u0111\u1EBFn [c\u01A1 quan, \u0111\u01A1n v\u1ECB ...] \u0111\u1EC3 [xem x\u00E9t, gi\u1EA3i quy\u1EBFt theo th\u1EA9m quy\u1EC1n]."))
        Case Else
            TemplateBody = Array(U("[N\u1ED9i dung]."))
    End Select
End Function
