Attribute VB_Name = "modVnText"
Option Explicit

' Chu tieng Viet khi Chuan hoa:
'  1. doi chu TCVN3 (bang ma ABC, phong .VnTime, .VnTimeH, .VnArial...) sang Unicode, phong Times New Roman / Arial.
'     Phong duoi "H" (.VnTimeH) la phong chu hoa: doi xong viet hoa ca doan chu do.
'  2. Kieu dat dau thanh voi van oa, oe, uy cuoi tu: kieu cu "hoa, khoe, thuy" / kieu moi "hoa, khoe, thuy".
'  3. Chu go dau roi (Unicode to hop) -> chu dung san (ComposeDoc, ComposeVn o cuoi module).
' Ca ba viec deu sua tung chu tai cho (chu nao giu in dam, nghieng... cua chu do), KHONG dung Replace All: van ban co duong ke, hinh
' ve (Shapes) thi Word tat ngang (24/12/2026, lap lai duoc voi mau LOOSE22, LOOSE36).

Public Const TONE_KEEP As Long = 0
Public Const TONE_OLD As Long = 1
Public Const TONE_NEW As Long = 2

Private mMarks As String            ' 8 dau roi: huyen, hoi, nga, sac, nang, mu, trang, moc
Private mVow As String              ' 12 nguyen am x 6 thanh (ngang, huyen, hoi, nga, sac, nang), chu thuong
Private mCode(0 To 255) As Long     ' ma TCVN3 -> ma Unicode (0: khong doi)

' Ma TCVN3 (byte) -> Unicode, tung cap "XX:YYYY"
Private Function Tcvn3Table() As String
    Tcvn3Table = _
        "A1:0102 A2:00C2 A3:00CA A4:00D4 A5:01A0 A6:01AF A7:0110 " & _
        "A8:0103 A9:00E2 AA:00EA AB:00F4 AC:01A1 AD:01B0 AE:0111 " & _
        "B5:00E0 B6:1EA3 B7:00E3 B8:00E1 B9:1EA1 " & _
        "BB:1EB1 BC:1EB3 BD:1EB5 BE:1EAF C6:1EB7 " & _
        "C7:1EA7 C8:1EA9 C9:1EAB CA:1EA5 CB:1EAD " & _
        "CC:00E8 CE:1EBB CF:1EBD D0:00E9 D1:1EB9 " & _
        "D2:1EC1 D3:1EC3 D4:1EC5 D5:1EBF D6:1EC7 " & _
        "D7:00EC D8:1EC9 DC:0129 DD:00ED DE:1ECB " & _
        "DF:00F2 E1:1ECF E2:00F5 E3:00F3 E4:1ECD " & _
        "E5:1ED3 E6:1ED5 E7:1ED7 E8:1ED1 E9:1ED9 " & _
        "EA:1EDD EB:1EDF EC:1EE1 ED:1EDB EE:1EE3 " & _
        "EF:00F9 F1:1EE7 F2:0169 F3:00FA F4:1EE5 " & _
        "F5:1EEB F6:1EED F7:1EEF F8:1EE9 F9:1EF1 " & _
        "FA:1EF3 FB:1EF7 FC:1EF9 FD:00FD FE:1EF5"
End Function

' Phong TCVN3 hay gap (them cac phong ".Vn..." tim thay o cap doan van)
Private Function Tcvn3Fonts() As String
    Tcvn3Fonts = ".VnTime|.VnTimeH|.VnArial|.VnArialH|.VnArial Narrow|.VnArial NarrowH|.VnBook-Antiqua|" & _
        ".VnBook-AntiquaH|.VnCentury Schoolbook|.VnCentury SchoolbookH|.VnCourier New|.VnCourier NewH|" & _
        ".VnHelvetIns|.VnHelvetInsH|.VnAvant|.VnAvantH|.VnBahamasB|.VnBahamasBH|.VnBlack|.VnBlackH|" & _
        ".VnClarendon|.VnClarendonH|.VnCooper|.VnCooperH|.VnFree|.VnFreeH|.VnGothic|.VnGothicH|" & _
        ".VnLinus|.VnLinusH|.VnLucida sans|.VnLucida sansH|.VnMonotype corsiva|.VnRevue|.VnRevueH|" & _
        ".VnShelley Allegro|.VnSouthern|.VnSouthernH|.VnStamp|.VnTeknical|.VnUniverse|.VnUniverseH"
End Function

' doi moi chu o phong TCVN3 sang Unicode. Tra ve so phong TCVN3 da doi (0: van ban khong co chu TCVN3).
Public Function ConvertTcvn3(ByVal doc As Document) As Long
    Dim p As Paragraph, L As Collection, v As Variant, done As Object, last As Long
    If Not HasTcvnFont(doc) Then Exit Function
    Set done = CreateObject("Scripting.Dictionary")
    done.CompareMode = 1
    For Each p In doc.Paragraphs
        last = p.Range.End - 1                              ' khong ke dau xuong doan, dau cuoi o
        If last > p.Range.Start Then
            Set L = New Collection
            FontRuns doc, p.Range.Start, last, L
            For Each v In L
                If IsVnFont(v(2)) Then If ConvertRun(doc, p, v(0), v(1), v(2)) Then done(v(2)) = True
            Next v
        ElseIf IsVnFont(p.Range.Font.name) Then
            p.Range.Font.name = "Times New Roman"           ' dong trong: chu go them vao sau nay khong bi phong cu, khong tinh la da doi
        End If
    Next p
    ConvertTcvn3 = done.Count
End Function

Private Function IsVnFont(ByVal nm As String) As Boolean
    IsVnFont = (LCase$(Left$(nm, 3)) = ".vn")
End Function

' Van ban co dung phong TCVN3 khong (do nhanh; phong chu chau A, kieu doan mang ten .VnTime cung tinh: ConvertTcvn3 xem lai tung doan).
Private Function HasTcvnFont(ByVal doc As Document) As Boolean
    Dim p As Paragraph, nm As Variant, guard As Long
    For Each p In doc.Paragraphs
        guard = guard + 1
        If guard > 400 Then Exit For        ' phong la ngoai danh sach: chi do 400 doan dau (van ban dai: do cham)
        If IsVnFont(p.Range.Font.name) Then HasTcvnFont = True: Exit Function
    Next p
    For Each nm In Split(Tcvn3Fonts(), "|")
        If HasFont(doc, CStr(nm)) Then HasTcvnFont = True: Exit Function
    Next nm
End Function

Private Function HasFont(ByVal doc As Document, ByVal fontName As String) As Boolean
    Dim r As Range
    Set r = doc.Content
    With r.Find
        .ClearFormatting
        .text = ""
        .Format = True
        .Font.name = fontName
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        HasFont = .Execute
    End With
End Function

' Chia doan chu o vi tri a toi b theo phong: them vao L cac Array(dau, cuoi, ten phong). Phong cua chu co dau co khi o NameOther.
Private Sub FontRuns(ByVal doc As Document, ByVal a As Long, ByVal b As Long, ByVal L As Collection)
    Dim nm As String, nmO As String, m As Long, v As Variant
    With doc.Range(a, b).Font
        nm = .name
        nmO = .NameOther
    End With
    If b - a > 1 And (Len(nm) = 0 Or Len(nmO) = 0) Then     ' lan nhieu phong: chia doi
        m = (a + b) \ 2
        FontRuns doc, a, m, L
        FontRuns doc, m, b, L
        Exit Sub
    End If
    If Not IsVnFont(nm) Then If IsVnFont(nmO) Then nm = nmO
    If L.Count > 0 Then
        v = L(L.Count)
        If v(1) = a And StrComp(v(2), nm, vbTextCompare) = 0 Then a = v(0): L.Remove L.Count
    End If
    L.Add Array(a, b, nm)
End Sub

' doi doan chu cung mot phong TCVN3 (vi tri a toi b cua doan p) sang Unicode, viet hoa neu la phong chu hoa, dat phong Unicode.
' Chu TCVN3 chi dung ma duoi 256: da co chu Unicode tieng Viet (u, o, d, a...) la van ban Unicode, khong duoc doi (tra ve False).
Private Function ConvertRun(ByVal doc As Document, ByVal p As Paragraph, ByVal a As Long, ByVal b As Long, ByVal fontName As String) As Boolean
    Dim t As String, i As Long, k As Long, codes As Collection, f As Field, caps As Boolean, target As String
    t = doc.Range(a, b).text
    For i = 1 To Len(t)
        k = AscW(Mid$(t, i, 1)) And &HFFFF&
        If (k >= &H100 And k <= &H24F) Or (k >= &H1EA0 And k <= &H1EF9) Then Exit Function
    Next i
    If Len(t) <> b - a Then                                 ' co hinh neo, ma truong o giua: khong sua chu trong ma truong
        Set codes = New Collection
        For Each f In p.Range.Fields
            codes.Add Array(f.code.Start, f.code.End)
        Next f
    End If
    caps = (UCase$(Right$(fontName, 1)) = "H")              ' .VnTimeH: chu go thuong hien thanh hoa -> viet hoa that
    ConvertPiece doc, a, b, caps, codes
    target = "Times New Roman"
    If InStr(1, fontName, "Arial", vbTextCompare) > 0 Or InStr(1, fontName, "Helvet", vbTextCompare) > 0 Then target = "Arial"
    If b = p.Range.End - 1 Then b = b + 1                   ' ca dau xuong doan
    doc.Range(a, b).Font.name = target
    ConvertRun = True
End Function

' Sua tung chu (moi chu TCVN3 thanh dung mot chu Unicode nen vi tri khong doi). KHONG thay ca cum mot lan: Word bo qua dau cach khi
' tra loi "ca vung cung dinh dang", thay xong ca cum mang dinh dang cua dau cach dau. KHONG dung Replace All (xem dau module).
Private Sub ConvertPiece(ByVal doc As Document, ByVal a As Long, ByVal b As Long, ByVal caps As Boolean, ByVal codes As Collection)
    Dim t As String, c As String, i As Long, m As Long, v As Variant, whole As Boolean
    t = doc.Range(a, b).text
    c = TcvnText(t, caps)
    If c = t Then Exit Sub
    whole = (Len(t) = b - a)
    If Not codes Is Nothing Then
        For Each v In codes
            If a < v(1) And b > v(0) Then whole = False
        Next v
    End If
    If whole Then
        For i = Len(t) To 1 Step -1
            If Mid$(c, i, 1) <> Mid$(t, i, 1) Then PutText doc.Range(a + i - 1, a + i), Mid$(c, i, 1)
        Next i
    ElseIf b - a > 1 Then
        m = (a + b) \ 2
        ConvertPiece doc, a, m, caps, codes
        ConvertPiece doc, m, b, caps, codes
    End If
End Sub

' Chuoi chu TCVN3 -> Unicode, tung chu mot (do dai khong doi); caps: phong chu hoa.
Private Function TcvnText(ByVal s As String, ByVal caps As Boolean) As String
    Dim i As Long, k As Long, v As Variant, res As String
    If mCode(&HA1) = 0 Then
        For Each v In Split(Tcvn3Table(), " ")
            mCode(CLng("&H" & Left$(v, 2))) = CLng("&H" & Mid$(v, 4))
        Next v
    End If
    res = s
    For i = 1 To Len(s)
        k = AscW(Mid$(s, i, 1)) And &HFFFF&
        If k = 31 Then k = &HAD                             ' "u" (ma AD): Word hieu la gach noi mem
        If k < 256 Then If mCode(k) <> 0 Then Mid$(res, i, 1) = ChrW(mCode(k))
    Next i
    If caps Then res = UCase$(res)
    TcvnText = res
End Function

' Cho kiem thu: doi ca van ban sang chu TCVN3 nhu van ban soan tu nhung nam 2000 (phong .VnTime; dong in hoa: phong .VnTimeH go
' chu thuong).
Public Sub MakeTcvn3(ByVal doc As Document)
    Dim p As Paragraph, st As Long, codes As Object, v As Variant
    Set codes = CreateObject("Scripting.Dictionary")
    For Each v In Split(Tcvn3Table(), " ")
        codes(ChrW(CLng("&H" & Mid$(v, 4)))) = ChrW(CLng("&H" & Left$(v, 2)))
    Next v
    For Each p In doc.Paragraphs
        st = p.Range.Start + HiddenLead(p)
        p.Range.Font.name = ".VnTime"
        For Each v In Split(Replace(p.Range.text, vbCr, ""), Chr(11))
            LineToTcvn3 doc, st, CStr(v), codes
            st = st + Len(v) + 1
        Next v
    Next p
End Sub

Private Sub LineToTcvn3(ByVal doc As Document, ByVal st As Long, ByVal s As String, ByVal codes As Object)
    Dim i As Long, ch As String, caps As Boolean
    caps = IsAllCaps(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If caps Then
            ch = LCase$(ch)
            If codes.Exists(ch) Then ch = codes(ch)
        ElseIf codes.Exists(ch) Then
            ch = codes(ch)
        ElseIf codes.Exists(LCase$(ch)) Then
            ch = codes(LCase$(ch))                          ' chu hoa co dau: phong .VnTime khong co
        End If
        If ch <> Mid$(s, i, 1) Then doc.Range(st + i - 1, st + i).text = ch
    Next i
    If caps Then doc.Range(st, st + Len(s)).Font.name = ".VnTimeH"
End Sub

' ============================================================ Kieu dat dau thanh

' Nguyen am v (a, e, o, u, y) mang thanh t (1 huyen, 2 hoi, 3 nga, 4 sac, 5 nang)
Private Function Toned(ByVal v As String, ByVal t As Long) As String
    Dim s As String
    Select Case v
        Case "a": s = "00E0 1EA3 00E3 00E1 1EA1"
        Case "e": s = "00E8 1EBB 1EBD 00E9 1EB9"
        Case "o": s = "00F2 1ECF 00F5 00F3 1ECD"
        Case "u": s = "00F9 1EE7 0169 00FA 1EE5"
        Case "y": s = "1EF3 1EF7 1EF9 00FD 1EF5"
    End Select
    Toned = ChrW(CLng("&H" & Split(s, " ")(t - 1)))
End Function

' doi kieu dat dau voi van oa, oe, uy o cuoi tu (khong dung "hoan", "quy"...). Tra ve so chu da doi.
' Sua dung tung chu. KHONG dung Replace All voi ky tu dai dien: van ban co duong ke, hinh ve thi Word tat ngang (24/12/2026).
Public Function ApplyToneStyle(ByVal doc As Document, ByVal style As Long) As Long
    Dim p As Paragraph, raw As String, neu As String, i As Long, st As Long, n As Long, r As Range, miss As Boolean
    If style <> TONE_OLD And style <> TONE_NEW Then Exit Function
    raw = doc.Content.text
    If ToneText(raw, style) = raw Then Exit Function
    For Each p In doc.Paragraphs
        raw = p.Range.text
        neu = ToneText(raw, style)
        If neu <> raw Then
            st = p.Range.Start + HiddenLead(p)
            miss = False
            i = Len(raw)
            Do While i > 1
                If Mid$(neu, i, 1) <> Mid$(raw, i, 1) Then
                    Set r = doc.Range(st + i - 2, st + i)
                    If r.text = Mid$(raw, i - 1, 2) Then
                        If PutPair(doc, st + i - 2, Mid$(neu, i - 1, 2)) Then n = n + 1
                    Else
                        miss = True
                    End If
                    i = i - 1
                End If
                i = i - 1
            Loop
            If miss Then n = n + ToneSlow(doc, p, style)
        End If
    Next p
    ApplyToneStyle = n
End Function

' doan co ma truong, chu an, hinh neo giua doan: vi tri trong chuoi khong khop vi tri that -> do tung vi tri tu cuoi doan len.
Private Function ToneSlow(ByVal doc As Document, ByVal p As Paragraph, ByVal style As Long) As Long
    Dim pos As Long, st As Long, en As Long, a As Long, Z As Long, w As String, x As String, neu As String
    st = p.Range.Start: en = p.Range.End
    If en - st > 20000 Then Exit Function
    For pos = en - 2 To st Step -1
        w = doc.Range(pos, pos + 2).text
        If Len(w) = 2 Then
            If Len(TonePair(Left$(w, 1), Right$(w, 1), style)) > 0 Then
                a = IIf(pos > st, pos - 1, st)                      ' kem chu lien truoc ("qu"), lien sau (cuoi tu)
                Z = IIf(pos + 3 < en, pos + 3, en)
                x = doc.Range(a, Z).text
                If Mid$(x, pos - a + 1, 2) <> w Then a = pos: x = doc.Range(a, Z).text
                neu = Mid$(ToneText(x, style), pos - a + 1, 2)
                If neu <> w And Not InFieldCode(p, pos) Then
                    If PutPair(doc, pos, neu) Then ToneSlow = ToneSlow + 1
                End If
            End If
        End If
    Next pos
End Function

' Vi tri pos nam trong ma cua mot truong (dia chi lien ket...): khong sua chu o do.
Private Function InFieldCode(ByVal p As Paragraph, ByVal pos As Long) As Boolean
    Dim f As Field
    On Error Resume Next
    For Each f In p.Range.Fields
        If pos >= f.code.Start And pos < f.code.End Then InFieldCode = True: Exit Function
    Next f
End Function

' Thay hai chu lien nhau o vi tri pos, tung chu mot (moi chu giu dinh dang cua no).
Private Function PutPair(ByVal doc As Document, ByVal pos As Long, ByVal s As String) As Boolean
    PutPair = PutText(doc.Range(pos + 1, pos + 2), Mid$(s, 2, 1))
    If PutPair Then PutPair = PutText(doc.Range(pos, pos + 1), Left$(s, 1))
End Function

' Thay chu trong r; False neu Word khong cho sua cho do (o noi dung bi khoa...).
Private Function PutText(ByVal r As Range, ByVal s As String) As Boolean
    On Error Resume Next
    r.text = s
    PutText = (Err.Number = 0)
End Function

' Chuoi sau khi doi kieu dat dau o van oa, oe, uy cuoi tu (do dai khong doi).
Public Function ToneText(ByVal s As String, ByVal style As Long) As String
    Dim i As Long, a As String, c As String, nx As String, firsts As String, res As String
    InitMarks
    If style = TONE_OLD Then
        firsts = "oOuU"
    Else
        firsts = Mid$(mVow, 38, 5) & Mid$(mVow, 56, 5)              ' o, u mang dau thanh
        firsts = firsts & UCase$(firsts)
    End If
    res = s
    For i = 1 To Len(s) - 1
        a = Mid$(s, i, 1)
        If InStr(1, firsts, a, vbBinaryCompare) > 0 Then
            c = TonePair(a, Mid$(s, i + 1, 1), style)
            If Len(c) > 0 Then
                nx = Mid$(s, i + 2, 1)
                If Len(PlainLetter(nx)) > 0 Or nx Like "#" Then c = ""                          ' "hoan": chua het tu
                If i > 1 And style = TONE_OLD Then If LCase$(Mid$(s, i - 1, 1)) = "q" Then c = ""   ' "quy, quy": u thuoc "qu"
                If Len(c) > 0 Then Mid$(res, i, 2) = c
            End If
        End If
    Next i
    ToneText = res
End Function

' Hai chu a, b la van oa, oe, uy mang dau theo kieu kia -> hai chu theo kieu style (giu hoa, thuong); "" neu khong phai.
Private Function TonePair(ByVal a As String, ByVal b As String, ByVal style As Long) As String
    Dim p As Long, q As Long, v1 As Long, v2 As Long, t1 As Long, t2 As Long
    InitMarks
    p = InStr(1, mVow, LCase$(a), vbBinaryCompare)
    q = InStr(1, mVow, LCase$(b), vbBinaryCompare)
    If p = 0 Or q = 0 Then Exit Function
    v1 = (p - 1) \ 6: t1 = (p - 1) Mod 6
    v2 = (q - 1) \ 6: t2 = (q - 1) Mod 6
    If Not ((v1 = 6 And (v2 = 0 Or v2 = 3)) Or (v1 = 9 And v2 = 11)) Then Exit Function
    If style = TONE_OLD Then
        If t1 <> 0 Or t2 = 0 Then Exit Function                     ' hoa -> hoa
        t1 = t2: t2 = 0
    Else
        If t1 = 0 Or t2 <> 0 Then Exit Function                     ' hoa -> hoa
        t2 = t1: t1 = 0
    End If
    TonePair = SameCase(Mid$(mVow, v1 * 6 + t1 + 1, 1), a) & SameCase(Mid$(mVow, v2 * 6 + t2 + 1, 1), b)
End Function

Private Function SameCase(ByVal s As String, ByVal model As String) As String
    If model <> LCase$(model) Then SameCase = UCase$(s) Else SameCase = s
End Function

' Cho kiem thu: doi chuoi theo kieu dau (khong can van ban)
Public Function ToneStyleOf(ByVal s As String, ByVal style As Long) As String
    Dim doc As Document
    Set doc = Documents.Add(Visible:=False)
    doc.Content.text = s
    ApplyToneStyle doc, style
    ToneStyleOf = Replace(doc.Content.text, vbCr, "")
    doc.Close False
End Function

' Cac cap chu in hoa: van oa, oe, uy dat dau kieu moi (HOA) -> kieu cu (HOA).
Public Function TonePairs() As Variant
    Dim pr As Variant, k As Long, t As Long, v1 As String, v2 As String, res(0 To 14) As Variant
    pr = Array("oa", "oe", "uy")
    For k = 0 To 2
        v1 = Left$(pr(k), 1): v2 = Right$(pr(k), 1)
        For t = 1 To 5
            res(k * 5 + t - 1) = Array(UCase$(v1 & Toned(v2, t)), UCase$(Toned(v1, t) & v2))
        Next t
    Next k
    TonePairs = res
End Function

' Khoa so sanh: in hoa, gon dau cach, dau thanh van oa/oe/uy dua ve kieu cu (UY = UY, HOA = HOA).
' Dung de so chu trong van ban voi thong tin don vi trong Cai dat.
Public Function ToneKey(ByVal s As String) As String
    Dim v As Variant
    s = UCase$(CleanText(s))
    For Each v In TonePairs()
        s = Replace(s, v(0), v(1))
    Next v
    ToneKey = s
End Function

' ============================================================ Dau roi (Unicode to hop)
' Chu "U" co hai cach luu: mot ky tu dung san, hoac "U" kem mot ky tu dau hoi roi (chu chep tu web, PDF, may Mac, UniKey chon
' nham "Unicode to hop"). Nhin giong het nhau nhung so chu khong khop: tim kiem khong ra, add-in khong nhan ra Quoc hieu, ten
' loai... (van ban that cua UBND, 24/12/2026: "CHU NGHIA" co dau hoi roi nen bi nhan nham khoi).

Private Sub InitMarks()
    If Len(mMarks) > 0 Then Exit Sub
    mVow = U("a\u00E0\u1EA3\u00E3\u00E1\u1EA1\u0103\u1EB1\u1EB3\u1EB5\u1EAF\u1EB7\u00E2\u1EA7\u1EA9\u1EAB\u1EA5\u1EADe\u00E8\u1EBB\u1EBD\u00E9\u1EB9\u00EA\u1EC1\u1EC3\u1EC5\u1EBF\u1EC7i\u00EC\u1EC9\u0129\u00ED\u1ECBo\u00F2\u1ECF\u00F5\u00F3\u1ECD\u00F4\u1ED3\u1ED5\u1ED7\u1ED1\u1ED9\u01A1\u1EDD\u1EDF\u1EE1\u1EDB\u1EE3u\u00F9\u1EE7\u0169\u00FA\u1EE5\u01B0\u1EEB\u1EED\u1EEF\u1EE9\u1EF1y\u1EF3\u1EF7\u1EF9\u00FD\u1EF5")
    mMarks = ChrW(&H300) & ChrW(&H309) & ChrW(&H303) & ChrW(&H301) & ChrW(&H323) & ChrW(&H302) & ChrW(&H306) & ChrW(&H31B)
End Sub

' Chuoi co dau roi khong.
Public Function HasLooseMark(ByVal s As String) As Boolean
    Dim i As Long
    InitMarks
    For i = 1 To 8
        If InStr(1, s, Mid$(mMarks, i, 1), vbBinaryCompare) > 0 Then HasLooseMark = True: Exit Function
    Next i
End Function

Public Function IsLooseMark(ByVal ch As String) As Boolean
    InitMarks
    If Len(ch) = 1 Then IsLooseMark = (InStr(1, mMarks, ch, vbBinaryCompare) > 0)
End Function

' Ghep dau roi thu m vao chu ch (chu co the da mang mu, moc hoac thanh); "" neu tieng Viet khong co chu do.
Private Function AddMark(ByVal ch As String, ByVal m As Long) As String
    Dim p As Long, v As Long, t As Long, low As String
    low = LCase$(ch)
    p = InStr(1, mVow, low, vbBinaryCompare)
    If p = 0 Then Exit Function
    v = (p - 1) \ 6: t = (p - 1) Mod 6
    Select Case m
        Case 1 To 5
            If t > 0 Then Exit Function
            t = m
        Case 6                                      ' mu: a, e, o
            If v = 0 Then
                v = 2
            ElseIf v = 3 Or v = 6 Then
                v = v + 1
            Else
                Exit Function
            End If
        Case 7                                      ' trang: a
            If v <> 0 Then Exit Function
            v = 1
        Case 8                                      ' moc: o, u
            If v = 6 Then
                v = 8
            ElseIf v = 9 Then
                v = 10
            Else
                Exit Function
            End If
    End Select
    AddMark = Mid$(mVow, v * 6 + t + 1, 1)
    If ch <> low Then AddMark = UCase$(AddMark)
End Function

' doi chu go dau roi trong chuoi thanh chu dung san; dau khong ghep duoc thi giu nguyen.
Public Function ComposeVn(ByVal s As String) As String
    Dim i As Long, n As Long, ch As String, c As String, buf As String
    If Not HasLooseMark(s) Then ComposeVn = s: Exit Function
    buf = Space$(Len(s))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        c = ""
        If n > 0 Then If IsLooseMark(ch) Then c = AddMark(Mid$(buf, n, 1), InStr(1, mMarks, ch, vbBinaryCompare))
        If Len(c) = 0 Then n = n + 1: c = ch
        Mid$(buf, n, 1) = c
    Next i
    ComposeVn = Left$(buf, n)
End Function

' Cho kiem thu: tach chu dung san thanh chu + dau roi; toneFirst: dau thanh dung truoc dau mu, moc.
Public Function LooseVn(ByVal s As String, Optional ByVal toneFirst As Boolean = False) As String
    Dim i As Long, p As Long, v As Long, t As Long, ch As String, b As String, q As String, tn As String
    InitMarks
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        p = InStr(1, mVow, LCase$(ch), vbBinaryCompare)
        If p > 0 Then
            v = (p - 1) \ 6: t = (p - 1) Mod 6
            b = Mid$("aaaeeiooouuy", v + 1, 1)
            If ch <> LCase$(ch) Then b = UCase$(b)
            q = "": tn = ""
            Select Case v
                Case 2, 4, 7: q = Mid$(mMarks, 6, 1)
                Case 1: q = Mid$(mMarks, 7, 1)
                Case 8, 10: q = Mid$(mMarks, 8, 1)
            End Select
            If t > 0 Then tn = Mid$(mMarks, t, 1)
            ch = b & IIf(toneFirst, tn & q, q & tn)
        End If
        LooseVn = LooseVn & ch
    Next i
End Function

' Cho kiem thu: so chu ghep lai dung / tong so (moi chu co dau, ca hai thu tu dau, thuong va hoa).
Public Function LooseTest() As String
    Dim k As Long, a As String, ok As Long, n As Long, i As Long
    InitMarks
    For k = 0 To 3
        For i = 1 To Len(mVow)
            a = Mid$(mVow, i, 1)
            If k >= 2 Then a = UCase$(a)
            n = n + 1
            If ComposeVn("t" & LooseVn(a, k Mod 2 = 1) & "n") = "t" & a & "n" Then ok = ok + 1
        Next i
    Next k
    LooseTest = ok & "/" & n
End Function

' Chu cai khong dau, in hoa ("u" -> "U", "d" -> "D"); "" neu khong phai chu cai.
Public Function PlainLetter(ByVal ch As String) As String
    Dim a As Long, p As Long
    If Len(ch) = 0 Then Exit Function
    a = AscW(ch) And &HFFFF&
    If (a >= 65 And a <= 90) Or (a >= 97 And a <= 122) Then PlainLetter = UCase$(ch): Exit Function
    If a < 192 Then Exit Function
    If a = &H110 Or a = &H111 Or a = &HD0 Then PlainLetter = "D": Exit Function     ' 00D0: chu d cua bang ma cu
    InitMarks
    p = InStr(1, mVow, LCase$(ch), vbBinaryCompare)
    If p > 0 Then PlainLetter = Mid$("AAAEEIOOOUUY", (p - 1) \ 6 + 1, 1)
End Function

' Bo ky tu an lan trong chu (HasHiddenMark: gach noi mem, khoang trang rong 0...). Tra ve so ky tu da bo.
Public Function DropHiddenMarks(ByVal doc As Document) As Long
    Dim p As Paragraph, raw As String, ch As String, k As Long, st As Long, n As Long, r As Range
    If Not HasHiddenMark(doc.Content.text) Then Exit Function
    For Each p In doc.Paragraphs
        raw = p.Range.text
        If HasHiddenMark(raw) Then
            st = p.Range.Start + HiddenLead(p)
            For k = Len(raw) To 1 Step -1
                ch = Mid$(raw, k, 1)
                If HasHiddenMark(ch) Then
                    Set r = doc.Range(st + k - 1, st + k)
                    If r.text = ch Then                         ' doan co ma truong, hinh neo giua doan: vi tri lech -> de nguyen
                        ' phong .VnTime khong doi sang Unicode (tat trong Cai dat): ma nay la chu "u"
                        If Not (ch = Chr(31) And IsVnFont(r.Font.name)) Then If PutText(r, "") Then n = n + 1
                    End If
                End If
            Next k
        End If
    Next p
    DropHiddenMarks = n
End Function

' doi moi chu go dau roi trong phan chinh cua van ban thanh chu dung san. Tra ve so chu da doi.
' Sua tung chu (giu dinh dang cua chu do), tu cuoi doan len dau de vi tri phia truoc khong doi.
Public Function ComposeDoc(ByVal doc As Document) As Long
    Dim p As Paragraph, raw As String, c As String, i As Long, j As Long, st As Long, n As Long, r As Range, miss As Boolean
    If Not HasLooseMark(doc.Content.text) Then Exit Function
    For Each p In doc.Paragraphs
        raw = p.Range.text
        If HasLooseMark(raw) Then
            st = p.Range.Start + HiddenLead(p)
            miss = False
            i = Len(raw)
            Do While i > 1
                If IsLooseMark(Mid$(raw, i, 1)) Then
                    j = i
                    Do While i > 1 And IsLooseMark(Mid$(raw, i, 1))
                        i = i - 1
                    Loop
                    c = ComposeVn(Mid$(raw, i, j - i + 1))
                    If Len(c) < j - i + 1 Then
                        Set r = doc.Range(st + i - 1, st + j)
                        If r.text = Mid$(raw, i, j - i + 1) Then
                            If PutText(r, c) Then n = n + 1
                        Else
                            miss = True
                        End If
                    End If
                End If
                i = i - 1
            Loop
            If miss Then n = n + ComposeSlow(doc, p)
        End If
    Next p
    ComposeDoc = n
End Function

' doan co ma truong, chu an, hinh neo giua doan: vi tri trong chuoi khong khop vi tri that -> do tung vi tri tu cuoi doan len.
Private Function ComposeSlow(ByVal doc As Document, ByVal p As Paragraph) As Long
    Dim pos As Long, st As Long, en As Long, r As Range, c As String
    st = p.Range.Start
    pos = p.Range.End - 1
    If pos - st > 20000 Then Exit Function
    Do While pos > st
        If IsLooseMark(doc.Range(pos, pos + 1).text) Then
            en = pos + 1
            Do While pos > st And IsLooseMark(doc.Range(pos, pos + 1).text)
                pos = pos - 1
            Loop
            Set r = doc.Range(pos, en)
            c = ComposeVn(r.text)
            If Len(c) > 0 And Len(c) < Len(r.text) Then
                If PutText(r, c) Then ComposeSlow = ComposeSlow + 1
            End If
        End If
        pos = pos - 1
    Loop
End Function
