Attribute VB_Name = "modSpell"
Option Explicit

' Soat chinh ta (nut rieng "Soat chinh ta"): tim tu nghi sai, liet ke o khung ben phai (frmChinhTa);
' nguoi dung bam tung dong de xem, Sua / Sua tat ca / Bo qua. Khong tu sua khi chua bam.
' Ba cach nhan dien:
'  1. Am tiet viet thuong khong dung cau tao tieng Viet: nghanh, ngiem, kan, quyet, go sot Telex (ddoongf)...
'  2. Cum tu hay viet sai: su ly, tap chung, sat nhap, chan trong...
'  3. Hu tu lap lien nhau: cua cua, va va...
' Tu viet hoa (ten rieng, ten dia danh dan toc thieu so, chu viet tat) khong xet cau tao am tiet.

Private Const MAX_MARKS As Long = 300
Private Const MAX_SCAN As Long = 400
' Nhom cho nghi sai (khung Soat chinh ta): Loi (chac chan sai) / Nen sua (doan theo cum, dia danh) / Luu y (khong co goi y)
Public Const KIND_ERR As Long = 1
Public Const KIND_SUGGEST As Long = 2
Public Const KIND_NOTE As Long = 3

Private mReady As Boolean
Private mVowels As String       ' 12 nguyen am x 6 thanh
Private mBases As String
Private mRhymes As String       ' van hop le (khong thanh), cach nhau boi dau cach
Private mQuRhymes As String     ' van chi di sau "qu"
Private mAllow As String        ' tu viet thuong duoc bo qua (tu muon, don vi do)
Private mFuncWords As String    ' hu tu: lap lien nhau la loi go
Private mWrong As Collection    ' cum sai -> cum dung
Private mWrongKeys As Collection

Private mFound As Collection    ' khoa: chu sai (phan biet hoa thuong); gia tri: Array(chu, goi y, phan biet hoa thuong)
Private mFoundKeys As Collection
Private mHits As Collection     ' tung cho sai theo thu tu trong van ban: Array(Range, chu sai, goi y)
Private mAbbrevDot As String    ' viet tat chi hop le khi co dau cham sau
Private mPairs As Object        ' cum 2 chu dung hay dung: "can bo" -> True
Private mByFirst As Object      ' chu dau -> "|chu sau|chu sau|"
Private mBySecond As Object     ' chu sau -> "|chu dau|..."
Private mPlaceWords As Object   ' chu co trong ten tinh, xa, phuong, dac khu (modPlaces): khong bao sai
Private mPlaceExact As Object   ' ten dia danh (chu thuong) -> True
Private mPlaceIdx As Object     ' "so chu|vi tri|chu" -> "|chi so ten|..." (do ten go sai)
Private mPlaceList As Collection ' ten dia danh viet hoa dung (goi y sua)

' Tac gia ghi chu chinh ta cua ban 1.1.3 (de xoa ghi chu cu con sot trong van ban).
Public Function SpellAuthor() As String
    SpellAuthor = U("Ki\u1EC3m tra ch\u00EDnh t\u1EA3")
End Function

' Mo khung "Soat chinh ta" ben phai cua so Word.
Public Sub ShowSpellPanel()
    Dim f As Object, doc As Document
    If Not GetEditableDocument(doc, U("So\u00E1t ch\u00EDnh t\u1EA3")) Then Exit Sub
    For Each f In VBA.UserForms
        If typeName(f) = "frmChinhTa" Then Unload f
    Next f
    frmChinhTa.Start doc
    frmChinhTa.show vbModeless
End Sub

' Ra van ban, ghi nhan moi cho nghi sai. Tra ve so cho.
Public Function SpellScan(ByVal doc As Document) As Long
    Dim r As Range, s As String, i As Long, item As Variant

    InitSpell
    RemoveSpellComments doc            ' ghi chu ben le cua ban cu: khong dung nua
    Set mFound = New Collection
    Set mFoundKeys = New Collection
    Set mHits = New Collection
    Set r = doc.Content.Duplicate
    r.TextRetrievalMode.IncludeHiddenText = False
    r.TextRetrievalMode.IncludeFieldCodes = False
    s = r.text

    ScanPhrases s
    ScanPlaces s                       ' ten dia danh go sai (truoc, de goi y theo ten day du)
    ScanWords s

    For i = 1 To mFoundKeys.Count
        If mHits.Count >= MAX_MARKS Then Exit For
        item = mFound(mFoundKeys(i))
        CollectAll doc, CStr(item(0)), CStr(item(1)), CBool(item(2)), CLng(item(3))
    Next i
    SpellScan = mHits.Count
End Function

Public Function SpellHitCount() As Long
    If Not mHits Is Nothing Then SpellHitCount = mHits.Count
End Function

Public Function SpellHitRange(ByVal i As Long) As Range
    Set SpellHitRange = mHits(i)(0)
End Function

' Chu sai dung nhu trong van ban (giu hoa thuong).
Public Function SpellHitWrong(ByVal i As Long) As String
    On Error Resume Next
    SpellHitWrong = mHits(i)(0).text
    If Len(SpellHitWrong) = 0 Then SpellHitWrong = mHits(i)(1)
End Function

' Goi y sua, viet hoa theo chu goc ("Su ly" -> "Xu ly"); "" neu khong co goi y.
Public Function SpellHitSuggest(ByVal i As Long) As String
    Dim sug As String, orig As String
    Dim ow As Variant, sw As Variant, j As Long
    sug = mHits(i)(2)
    If Len(sug) = 0 Then Exit Function
    orig = SpellHitWrong(i)
    If Len(orig) > 1 And UCase$(orig) = orig And LCase$(orig) <> orig Then
        sug = UCase$(sug)
    Else
        ow = Split(orig, " "): sw = Split(sug, " ")
        If UBound(ow) = UBound(sw) Then
            ' viet hoa theo tung chu cua chu goc: "Kon Plong" -> "Kon Plong"
            For j = 0 To UBound(sw)
                If IsUpperFirst(CStr(ow(j))) Then sw(j) = UCase$(Left$(sw(j), 1)) & Mid$(sw(j), 2)
            Next j
            sug = Join(sw, " ")
        ElseIf IsUpperFirst(orig) Then
            sug = UCase$(Left$(sug, 1)) & Mid$(sug, 2)
        End If
    End If
    SpellHitSuggest = sug
End Function

Private Function IsUpperFirst(ByVal s As String) As Boolean
    Dim c As String
    c = Left$(s, 1)
    IsUpperFirst = (Len(c) > 0 And UCase$(c) = c And LCase$(c) <> c)
End Function

' Sua mot cho theo goi y, bo khoi danh sach.
Public Function SpellFix(ByVal i As Long) As Boolean
    Dim sug As String
    sug = SpellHitSuggest(i)
    If Len(sug) = 0 Then Exit Function
    mHits(i)(0).text = sug
    mHits.Remove i
    SpellFix = True
End Function

' Sua moi cho cung chu sai voi dong i. Tra ve so cho da sua.
Public Function SpellFixAll(ByVal i As Long) As Long
    Dim key As String, j As Long
    key = LCase$(mHits(i)(1))
    For j = mHits.Count To 1 Step -1
        If LCase$(mHits(j)(1)) = key Then
            If SpellFix(j) Then SpellFixAll = SpellFixAll + 1
        End If
    Next j
End Function

' Bo qua (khong sua) cho i.
Public Sub SpellIgnore(ByVal i As Long)
    mHits.Remove i
End Sub

' Nhom cua cho i: KIND_ERR / KIND_SUGGEST / KIND_NOTE (khong co goi y thi luon la Luu y).
Public Function SpellHitKind(ByVal i As Long) As Long
    If Len(mHits(i)(2)) = 0 Then
        SpellHitKind = KIND_NOTE
    Else
        SpellHitKind = mHits(i)(3)
    End If
End Function

' doan chu quanh cho i trong cung doan van: Array(phan truoc, chu sai, phan sau), moi ben toi da ~ width ky tu,
' cat o ranh gioi tu, them "?" neu bi cat.
Public Function SpellHitContext(ByVal i As Long, ByVal width As Long) As Variant
    Dim r As Range, p As Range, pre As String, post As String, k As Long
    On Error GoTo Fail
    Set r = mHits(i)(0)
    Set p = r.Paragraphs(1).Range
    pre = Replace(r.Document.Range(p.Start, r.Start).text, vbCr, " ")
    post = Replace(r.Document.Range(r.End, p.End).text, vbCr, "")
    pre = Replace(pre, vbTab, " "): post = Replace(post, vbTab, " ")
    If Len(pre) > width Then
        pre = Right$(pre, width)
        k = InStr(pre, " ")
        If k > 0 And k < Len(pre) Then pre = Mid$(pre, k + 1)
        pre = ChrW(8230) & pre
    End If
    If Len(post) > width Then
        post = Left$(post, width)
        k = InStrRev(post, " ")
        If k > 1 Then post = Left$(post, k - 1)
        post = post & ChrW(8230)
    End If
    SpellHitContext = Array(pre, r.text, post)
    Exit Function
Fail:
    SpellHitContext = Array("", SpellHitWrong(i), "")
End Function

' Sua nhieu cho mot lan (idx: danh sach so thu tu cho sai, thu tu bat ky). Mot lan Ctrl+Z hoan tac ca luot.
' Tra ve so cho da sua.
Public Function SpellFixMany(ByVal idx As Collection) As Long
    Dim a() As Long, i As Long, j As Long, t As Long, ur As Object, ok As Boolean
    If idx.Count = 0 Then Exit Function
    ReDim a(1 To idx.Count)
    For i = 1 To idx.Count
        a(i) = idx(i)
    Next i
    ' sua tu cho co so lon toi nho: SpellFix xoa cho khoi danh sach, so thu tu phia sau dich len
    For i = 1 To UBound(a) - 1
        For j = i + 1 To UBound(a)
            If a(j) > a(i) Then t = a(i): a(i) = a(j): a(j) = t
        Next j
    Next i
    On Error Resume Next
    Set ur = Application.UndoRecord
    ur.StartCustomRecord U("S\u1EEDa ch\u00EDnh t\u1EA3")
    For i = 1 To UBound(a)          ' cho hong (van ban da sua tay) thi bo qua, khong dung giua chung
        If a(i) >= 1 And a(i) <= mHits.Count Then
            ok = False
            ok = SpellFix(a(i))
            If ok Then SpellFixMany = SpellFixMany + 1
        End If
    Next i
    On Error Resume Next
    If Not ur Is Nothing Then ur.EndCustomRecord
End Function

' Bo qua nhieu cho mot lan.
Public Sub SpellIgnoreMany(ByVal idx As Collection)
    Dim i As Long, j As Long, a() As Long, t As Long
    If idx.Count = 0 Then Exit Sub
    ReDim a(1 To idx.Count)
    For i = 1 To idx.Count
        a(i) = idx(i)
    Next i
    For i = 1 To UBound(a) - 1
        For j = i + 1 To UBound(a)
            If a(j) > a(i) Then t = a(i): a(i) = a(j): a(j) = t
        Next j
    Next i
    For i = 1 To UBound(a)
        If a(i) >= 1 And a(i) <= mHits.Count Then mHits.Remove a(i)
    Next i
End Sub

' Danh sach dang chu (dung cho kiem thu): moi dong "chu sai -> goi y".
Public Function SpellReport(ByVal doc As Document) As String
    Dim n As Long, i As Long, s As String
    n = SpellScan(doc)
    s = U("S\u1ED1 ch\u1ED7 nghi sai: ") & n
    For i = 1 To n
        s = s & vbCrLf & "- " & SpellHitWrong(i) & " -> " & SpellHitSuggest(i)
    Next i
    SpellReport = s
End Function

Public Sub RemoveSpellComments(ByVal doc As Document)
    Dim i As Long, a As String
    a = SpellAuthor()
    On Error Resume Next
    For i = doc.Comments.Count To 1 Step -1
        If doc.Comments(i).Author = a Then doc.Comments(i).Delete
    Next i
End Sub

' ============================================================ Ghi nhan cho sai

Private Sub AddFound(ByVal wrongText As String, ByVal suggest As String, ByVal caseSensitive As Boolean, _
                     ByVal kind As Long)
    Dim k As String
    If mFoundKeys.Count >= MAX_SCAN Then Exit Sub
    If caseSensitive Then k = "C" & wrongText Else k = "I" & LCase$(wrongText)
    k = KeyOf(k)
    On Error Resume Next
    mFound.Add Array(wrongText, suggest, caseSensitive, kind), k
    If Err.Number = 0 Then mFoundKeys.Add k
    Err.Clear
End Sub

' Khoa Collection khong phan biet hoa thuong: ma hoa tung ky tu.
Private Function KeyOf(ByVal s As String) As String
    Dim i As Long
    For i = 1 To Len(s)
        KeyOf = KeyOf & Hex$(AscW(Mid$(s, i, 1))) & "."
    Next i
End Function

' Tim moi cho xuat hien (dung nguyen chu, dung rieng), them vao mHits theo thu tu vi tri trong van ban.
Private Sub CollectAll(ByVal doc As Document, ByVal wrongText As String, ByVal suggest As String, _
                       ByVal caseSensitive As Boolean, ByVal kind As Long)
    Dim r As Range, guard As Long, txt As String, k As Long
    Set r = doc.Content.Duplicate
    With r.Find
        .ClearFormatting
        .text = wrongText
        .MatchCase = caseSensitive
        .MatchWholeWord = False
        .MatchWildcards = False
        .Forward = True
        .Wrap = wdFindStop
    End With
    Do While r.Find.Execute
        guard = guard + 1
        If guard > 500 Then Exit Do
        txt = r.text
        If caseSensitive Then
            If txt <> wrongText Then GoTo NextHit
        Else
            If LCase$(txt) <> LCase$(wrongText) Then GoTo NextHit
        End If
        If IsWordChar(CharAt(doc, r.Start - 1)) Or IsWordChar(CharAt(doc, r.End)) Then GoTo NextHit
        ' chen dung thu tu vi tri (danh sach di tu dau toi cuoi van ban)
        k = mHits.Count
        Do While k >= 1
            If mHits(k)(0).Start < r.Start Then Exit Do
            If mHits(k)(0).Start = r.Start Then GoTo NextHit    ' da ghi nhan cho nay
            k = k - 1
        Loop
        If k = mHits.Count Then
            mHits.Add Array(r.Duplicate, wrongText, suggest, kind)
        ElseIf k = 0 Then
            mHits.Add Array(r.Duplicate, wrongText, suggest, kind), before:=1
        Else
            mHits.Add Array(r.Duplicate, wrongText, suggest, kind), after:=k
        End If
        If mHits.Count >= MAX_MARKS Then Exit Do
NextHit:
        r.Collapse wdCollapseEnd
    Loop
End Sub

Private Function CharAt(ByVal doc As Document, ByVal pos As Long) As String
    If pos < 0 Or pos >= doc.Content.End Then Exit Function
    CharAt = doc.Range(pos, pos + 1).text
End Function

Private Function IsWordChar(ByVal ch As String) As Boolean
    Dim a As Long
    If Len(ch) = 0 Then Exit Function
    a = AscW(ch)
    If a >= &H300 And a <= &H36F Then IsWordChar = True: Exit Function   ' dau to hop
    IsWordChar = (UCase$(ch) <> LCase$(ch)) Or (ch >= "0" And ch <= "9")
End Function

' ============================================================ Quet cum tu sai, hu tu lap

Private Sub ScanPhrases(ByVal s As String)
    Dim low As String, i As Long, k As String, p As Long, guard As Long, okL As Boolean
    low = LCase$(s)
    For i = 1 To mWrongKeys.Count
        k = mWrongKeys(i)
        p = InStr(1, low, k, vbBinaryCompare)
        guard = 0
        Do While p > 0 And guard < 200
            guard = guard + 1
            okL = (p = 1)
            If Not okL Then okL = Not IsWordChar(Mid$(low, p - 1, 1))
            If okL And Not IsWordChar(Mid$(low, p + Len(k), 1)) Then
                AddFound k, mWrong(KeyOf(k)), False, KIND_ERR
                Exit Do
            End If
            p = InStr(p + 1, low, k, vbBinaryCompare)
        Loop
    Next i
End Sub

' ============================================================ Quet tung tu

Private Sub ScanWords(ByVal s As String)
    Dim i As Long, n As Long, st As Long, w As String, prevW As String, prevEnd As Long
    Dim before As String, after As String, after2 As String, sug As String, pairHit As Boolean
    Dim adjacent As Boolean, prev2 As String, pendText As String, pendSug As String, pendB As String
    n = Len(s)
    i = 1
    Do While i <= n
        If IsLetterChar(Mid$(s, i, 1)) Then
            st = i
            Do While i <= n
                If Not IsLetterChar(Mid$(s, i, 1)) Then Exit Do
                i = i + 1
            Loop
            w = Mid$(s, st, i - st)
            If st > 1 Then before = Mid$(s, st - 1, 1) Else before = ""
            If i <= n Then after = Mid$(s, i, 1) Else after = ""
            If i < n Then after2 = Mid$(s, i + 1, 1) Else after2 = ""

            pairHit = False
            adjacent = (Len(prevW) > 0 And prevEnd = st - 1 And before = " ")
            ' Cap nghi sai dang cho: bo neu chu sau cua no cung chu nay tao thanh cum dung
            ' ("van ban hanh chinh": "ban hanh" khong phai loi vi "hanh chinh" la cum dung)
            If Len(pendText) > 0 Then
                If Not (adjacent And mPairs.Exists(pendB & " " & LCase$(w))) Then AddFound pendText, pendSug, True, KIND_SUGGEST
                pendText = ""
            End If
            ' Hu tu lap: "cua cua" (cach nhau dung mot dau cach)
            If adjacent Then
                If w = prevW And w = LCase$(w) Then
                    If InStr(1, mFuncWords, " " & w & " ", vbBinaryCompare) > 0 Then AddFound w & " " & w, w, True, KIND_ERR
                End If
                ' Cum 2 chu gan giong cum hay dung: "ca bo" -> "can bo", "dang vien" -> "dang vien"
                If Not InTechContext(before, after, after2) Then
                    sug = PairSuggest(prevW, w)
                    If Len(sug) > 0 Then
                        pairHit = True
                        ' chu truoc da thuoc cum dung voi chu dung truoc no: khong phai loi
                        If Len(prev2) = 0 Or Not mPairs.Exists(LCase$(prev2) & " " & LCase$(prevW)) Then
                            pendText = prevW & " " & w: pendSug = sug: pendB = LCase$(w)
                        End If
                    End If
                End If
            End If

            If Not pairHit And Not InTechContext(before, after, after2) Then
                If ShouldCheck(w) Then
                    If InStr(1, mAbbrevDot, " " & w & " ", vbBinaryCompare) > 0 And after = "." Then
                        ' viet tat co dau cham: tr. 5, tp. Quang Ngai
                    ElseIf Not SyllableOk(w, sug) Then
                        If Not mPlaceWords.Exists(w) Then AddFound w, sug, True, KIND_ERR   ' chu trong ten dia danh: bo qua
                    End If
                End If
            End If
            If adjacent Then prev2 = prevW Else prev2 = ""
            prevW = w: prevEnd = i
            If after <> " " Then prevW = ""
        Else
            If Mid$(s, i, 1) <> " " Then prevW = ""
            i = i + 1
        End If
    Loop
    If Len(pendText) > 0 Then AddFound pendText, pendSug, True, KIND_SUGGEST
End Sub

Private Function IsLetterChar(ByVal ch As String) As Boolean
    Dim a As Long
    a = AscW(ch)
    If a >= &H300 And a <= &H36F Then IsLetterChar = True: Exit Function
    IsLetterChar = (UCase$(ch) <> LCase$(ch))
End Function

' Bo qua chu trong dia chi thu, trang web, ma so, ten tep...
Private Function InTechContext(ByVal before As String, ByVal after As String, ByVal after2 As String) As Boolean
    If Len(before) > 0 Then
        If InStr("@._/\:'" & ChrW(8217), before) > 0 Then InTechContext = True: Exit Function
        If before >= "0" And before <= "9" Then InTechContext = True: Exit Function
    End If
    If Len(after) > 0 Then
        If InStr("@_/\'" & ChrW(8217), after) > 0 Then InTechContext = True: Exit Function
        If after >= "0" And after <= "9" Then InTechContext = True: Exit Function
        If after = "." And Len(after2) > 0 Then
            If IsLetterChar(after2) Then InTechContext = True
        End If
    End If
End Function

Private Function ShouldCheck(ByVal w As String) As Boolean
    Dim i As Long, a As Long
    If Len(w) < 2 Then Exit Function
    If w <> LCase$(w) Then Exit Function                    ' viet hoa: ten rieng, viet tat
    For i = 1 To Len(w)
        a = AscW(Mid$(w, i, 1))
        If a >= &H300 And a <= &H36F Then Exit Function      ' bang ma to hop: khong xet
    Next i
    If InStr(1, mAllow, " " & w & " ", vbBinaryCompare) > 0 Then Exit Function
    ShouldCheck = True
End Function

' ============================================================ Cau tao am tiet

' w: chu thuong. Tra False neu khong phai am tiet tieng Viet; sug nhan goi y sua (neu doan duoc).
Public Function SyllableOk(ByVal w As String, ByRef sug As String) As Boolean
    Dim i As Long, ch As String, p As Long, b As String, tone As Long, t As Long
    Dim onset As String, rhyme As String, f As String, nb As String

    InitSpell
    sug = ""
    For i = 1 To Len(w)
        ch = Mid$(w, i, 1)
        p = InStr(1, mVowels, ch, vbBinaryCompare)
        If p > 0 Then
            t = (p - 1) Mod 6
            If t > 0 Then
                If tone > 0 Then Exit Function              ' hai dau thanh
                tone = t
            End If
            b = b & Mid$(mBases, (p - 1) \ 6 + 1, 1)
        ElseIf InStr(1, "bcdghklmnpqrstvx" & ChrW(273), ch, vbBinaryCompare) > 0 Then
            b = b & ch
        Else
            Exit Function                                    ' f, j, w, z...
        End If
    Next i

    onset = OnsetOf(b)
    rhyme = Mid$(b, Len(onset) + 1)
    If onset = "gi" Then
        If Len(rhyme) = 0 Then
            onset = "g": rhyme = "i"
        ElseIf Not IsBaseVowel(Left$(rhyme, 1)) Then
            onset = "g": rhyme = "i" & rhyme
        ElseIf Left$(rhyme, 1) = ChrW(234) Then
            rhyme = "i" & rhyme                              ' gieng
        End If
    End If
    If Len(rhyme) = 0 Then Exit Function

    If onset = "qu" Then
        rhyme = "u" & rhyme
        If InStr(1, mRhymes & mQuRhymes, " " & rhyme & " ", vbBinaryCompare) = 0 Then Exit Function
    Else
        If InStr(1, mRhymes, " " & rhyme & " ", vbBinaryCompare) = 0 Then Exit Function
    End If

    ' Phu am dau theo nguyen am dung sau
    f = Left$(rhyme, 1)
    Select Case onset
        Case "c"
            If InStr(1, "ie" & ChrW(234) & "y", f, vbBinaryCompare) > 0 Then nb = "k"
        Case "k"
            If InStr(1, "ie" & ChrW(234) & "y", f, vbBinaryCompare) = 0 Then nb = "c"
        Case "g"
            If InStr(1, "e" & ChrW(234), f, vbBinaryCompare) > 0 Then nb = "gh"
        Case "gh"
            If InStr(1, "ie" & ChrW(234), f, vbBinaryCompare) = 0 Then nb = "g"
        Case "ng"
            If InStr(1, "ie" & ChrW(234), f, vbBinaryCompare) > 0 Then nb = "ngh"
        Case "ngh"
            If InStr(1, "ie" & ChrW(234), f, vbBinaryCompare) = 0 Then nb = "ng"
    End Select
    If Len(nb) > 0 Then
        sug = nb & Mid$(w, Len(onset) + 1)
        Exit Function
    End If

    ' "ye" chi dung dau am tiet (yen), "ie" phai co phu am dau (tien)
    If Left$(rhyme, 2) = "y" & ChrW(234) And Len(onset) > 0 Then Exit Function
    If Left$(rhyme, 2) = "i" & ChrW(234) And Len(onset) = 0 Then Exit Function

    ' Van tan cung c, ch, p, t chi mang thanh sac hoac nang
    Select Case Right$(rhyme, 1)
        Case "c", "p", "t", "h"
            If Right$(rhyme, 2) <> "nh" Then
                If tone <> 2 And tone <> 5 Then Exit Function    ' 2 = sac, 5 = nang
            End If
    End Select
    SyllableOk = True
End Function

Private Function OnsetOf(ByVal b As String) As String
    Dim lst As Variant, i As Long
    lst = Array("ngh", "ng", "gh", "gi", "kh", "nh", "ph", "th", "tr", "ch", "qu", _
                "b", "c", "d", ChrW(273), "g", "h", "k", "l", "m", "n", "p", "r", "s", "t", "v", "x")
    For i = 0 To UBound(lst)
        If Left$(b, Len(lst(i))) = lst(i) Then
            OnsetOf = lst(i)
            Exit Function
        End If
    Next i
End Function

Private Function IsBaseVowel(ByVal ch As String) As Boolean
    IsBaseVowel = InStr(1, mBases, ch, vbBinaryCompare) > 0
End Function

' ============================================================ Cum 2 chu hay dung

' Cap chu lien nhau a b (goc trong van ban) gan giong mot cum hay dung ma ban than khong phai cum do:
' tra ve cum dung, "" neu khong nghi sai. "Gan giong": mot chu trung, chu kia thieu 1 chu cai hoac sai
' dau thanh (ca/can, dang/dang, tr/tri); hoac ca hai chu chi sai dau thanh (can bo / can bo).
Private Function PairSuggest(ByVal a As String, ByVal b As String) As String
    Dim la As String, lb As String, lst As Variant, i As Long
    la = LCase$(a): lb = LCase$(b)
    If mPairs.Exists(la & " " & lb) Then Exit Function
    If mByFirst.Exists(la) Then
        lst = Split(mByFirst(la), "|")
        For i = 0 To UBound(lst)
            If Len(lst(i)) > 0 Then
                If NearWord(lb, CStr(lst(i))) Then PairSuggest = la & " " & lst(i): Exit Function
            End If
        Next i
    End If
    If mBySecond.Exists(lb) Then
        lst = Split(mBySecond(lb), "|")
        For i = 0 To UBound(lst)
            If Len(lst(i)) > 0 Then
                If NearWord(la, CStr(lst(i))) Then PairSuggest = lst(i) & " " & lb: Exit Function
            End If
        Next i
    End If
    ' ca hai chu chi sai dau thanh (go thieu dau: "can bo", "chinh tri")
    Dim right2 As Variant, k As String
    ' chi xet khi ca hai chu go hoan toan khong dau ("can bo"); "noi dung", "co quan" la chu co dau, dung
    If la <> PlainOf(la) Or lb <> PlainOf(lb) Then Exit Function
    k = "~" & PlainOf(la) & " " & PlainOf(lb)
    If mPairs.Exists(k) Then
        right2 = Split(mPairs(k), " ")
        ' chi khac vi tri dat dau (dang uy / dang uy, hoa giai / hoa giai): khong phai loi
        If StripTone(la) = StripTone(CStr(right2(0))) And StripTone(lb) = StripTone(CStr(right2(1))) And _
           ToneOf(la) = ToneOf(CStr(right2(0))) And ToneOf(lb) = ToneOf(CStr(right2(1))) Then Exit Function
        PairSuggest = right2(0) & " " & right2(1)
    End If
End Function

' x khac y nhung chi thieu 1 chu cai, hoac chi khac dau thanh (khong tinh khac vi tri dat dau: uy / uy).
Private Function NearWord(ByVal x As String, ByVal y As String) As Boolean
    Dim i As Long
    If x = y Or Len(x) = 0 Then Exit Function
    If Len(x) = Len(y) Then
        If StripTone(x) = StripTone(y) Then NearWord = (ToneOf(x) <> ToneOf(y))
    ElseIf Len(x) = Len(y) - 1 Then
        For i = 1 To Len(y)
            If Left$(y, i - 1) & Mid$(y, i + 1) = x Then NearWord = True: Exit Function
        Next i
    End If
End Function

' Bo dau thanh, giu chu cai (a a e o o u d giu nguyen).
Private Function StripTone(ByVal w As String) As String
    Dim i As Long, ch As String, p As Long
    For i = 1 To Len(w)
        ch = Mid$(w, i, 1)
        p = InStr(1, mVowels, ch, vbBinaryCompare)
        If p > 0 Then ch = Mid$(mBases, (p - 1) \ 6 + 1, 1)
        StripTone = StripTone & ch
    Next i
End Function

' Bo het dau (thanh, mu, moc, d -> d): "can bo" -> "can bo" (so voi chu go thieu dau).
Private Function PlainOf(ByVal w As String) As String
    Dim i As Long, ch As String
    w = StripTone(w)
    For i = 1 To Len(w)
        ch = Mid$(w, i, 1)
        Select Case ch
            Case U("\u0103"), U("\u00E2"): ch = "a"
            Case U("\u00EA"): ch = "e"
            Case U("\u00F4"), U("\u01A1"): ch = "o"
            Case U("\u01B0"): ch = "u"
            Case U("\u0111"): ch = "d"
        End Select
        PlainOf = PlainOf & ch
    Next i
End Function

' Dau thanh cua chu: 0 ngang, 1 huyen, 2 sac, 3 hoi, 4 nga, 5 nang.
Private Function ToneOf(ByVal w As String) As Long
    Dim i As Long, p As Long
    For i = 1 To Len(w)
        p = InStr(1, mVowels, Mid$(w, i, 1), vbBinaryCompare)
        If p > 0 Then
            If (p - 1) Mod 6 > 0 Then ToneOf = (p - 1) Mod 6: Exit Function
        End If
    Next i
End Function

Private Sub AddPhrases(ByVal list As String)
    Dim items As Variant, i As Long, ws As Variant, a As String, b As String
    items = Split(list, ",")
    For i = 0 To UBound(items)
        ws = Split(Trim$(items(i)), " ")
        If UBound(ws) = 1 Then
            a = ws(0): b = ws(1)
            If Not mPairs.Exists(a & " " & b) Then
                mPairs(a & " " & b) = True
                mPairs("~" & PlainOf(a) & " " & PlainOf(b)) = a & " " & b
                mByFirst(a) = mByFirst(a) & "|" & b & "|"
                mBySecond(b) = mBySecond(b) & "|" & a & "|"
            End If
        End If
    Next i
End Sub

' Cum dung nhung gan giong mot cum trong danh sach (khong dung lam goi y sua): khoa hoc / khoa hoc...
Private Sub AddOk(ByVal list As String)
    Dim items As Variant, i As Long
    items = Split(list, ",")
    For i = 0 To UBound(items)
        If Len(Trim$(items(i))) > 0 Then mPairs(Trim$(items(i))) = True
    Next i
End Sub

' Cum hay dung trong van ban dang, chinh quyen. Khong dua cum co "anh em" gan giong cung dung
' (VD "nguoi dan" / "nguoi dan", "cac bo" / "can bo" khong bi coi la gan giong vi khac phu am).
Private Sub InitPhrases()
    Set mPairs = CreateObject("Scripting.Dictionary")
    Set mByFirst = CreateObject("Scripting.Dictionary")
    Set mBySecond = CreateObject("Scripting.Dictionary")
    AddPhrases U("c\u00E1n b\u1ED9, \u0111\u1EA3ng vi\u00EAn, ch\u00EDnh tr\u1ECB, nh\u00E2n d\u00E2n, nhi\u1EC7m v\u1EE5, th\u1EF1c hi\u1EC7n, k\u1EBF ho\u1EA1ch, b\u00E1o c\u00E1o, quy\u1EBFt \u0111\u1ECBnh, ch\u1EC9 \u0111\u1EA1o")
    AddPhrases U("l\u00E3nh \u0111\u1EA1o, t\u1ED5 ch\u1EE9c, ki\u1EC3m tra, gi\u00E1m s\u00E1t, c\u00F4ng t\u00E1c, \u0111\u01A1n v\u1ECB, c\u01A1 quan, \u0111\u1ECBa ph\u01B0\u01A1ng, ph\u00E1t tri\u1EC3n, kinh t\u1EBF")
    AddPhrases U("x\u00E3 h\u1ED9i, an ninh, qu\u1ED1c ph\u00F2ng, tr\u1EADt t\u1EF1, an to\u00E0n, chi b\u1ED9, \u0111\u1EA3ng b\u1ED9, c\u1EA5p \u1EE7y, \u1EE7y ban, h\u1ED9i \u0111\u1ED3ng")
    AddPhrases U("th\u01B0\u1EDDng v\u1EE5, th\u01B0\u1EDDng tr\u1EF1c, b\u00ED th\u01B0, ch\u1EE7 t\u1ECBch, ngh\u1ECB quy\u1EBFt, ch\u1EC9 th\u1ECB, k\u1EBFt lu\u1EADn, h\u01B0\u1EDBng d\u1EABn, quy \u0111\u1ECBnh, th\u00F4ng b\u00E1o")
    AddPhrases U("t\u1EDD tr\u00ECnh, c\u00F4ng v\u0103n, v\u0103n b\u1EA3n, v\u0103n ph\u00F2ng, tuy\u00EAn truy\u1EC1n, tuy\u00EAn gi\u00E1o, d\u00E2n v\u1EADn, m\u1EB7t tr\u1EADn, \u0111o\u00E0n th\u1EC3, thanh ni\u00EAn")
    AddPhrases U("ph\u1EE5 n\u1EEF, n\u00F4ng d\u00E2n, chi\u1EBFn binh, h\u1ECDc t\u1EADp, t\u01B0 t\u01B0\u1EDFng, \u0111\u1EA1o \u0111\u1EE9c, phong c\u00E1ch, n\u00EAu g\u01B0\u01A1ng, k\u1EF7 lu\u1EADt, k\u1EF7 c\u01B0\u01A1ng")
    AddPhrases U("tr\u00E1ch nhi\u1EC7m, \u0111o\u00E0n k\u1EBFt, d\u00E2n ch\u1EE7, ph\u00EA b\u00ECnh, \u0111\u00E1nh gi\u00E1, x\u1EBFp lo\u1EA1i, ho\u00E0n th\u00E0nh, xu\u1EA5t s\u1EAFc, ti\u00EAu ch\u00ED, n\u1ED9i dung")
    AddPhrases U("k\u1EBFt qu\u1EA3, h\u1EA1n ch\u1EBF, khuy\u1EBFt \u0111i\u1EC3m, nguy\u00EAn nh\u00E2n, gi\u1EA3i ph\u00E1p, ph\u01B0\u01A1ng h\u01B0\u1EDBng, t\u00ECnh h\u00ECnh, tri\u1EC3n khai, qu\u00E1n tri\u1EC7t, sinh ho\u1EA1t")
    AddPhrases U("\u0111\u1EA3ng ph\u00ED, h\u1ED3 s\u01A1, t\u00E0i li\u1EC7u, th\u00F4ng tin, chuy\u1EC3n \u0111\u1ED5i, khoa h\u1ECDc, c\u00F4ng ngh\u1EC7, gi\u00E1o d\u1EE5c, \u0111\u00E0o t\u1EA1o, y t\u1EBF")
    AddPhrases U("v\u0103n h\u00F3a, du l\u1ECBch, n\u00F4ng nghi\u1EC7p, x\u00E2y d\u1EF1ng, giao th\u00F4ng, t\u00E0i ch\u00EDnh, ng\u00E2n s\u00E1ch, \u0111\u1EA7u t\u01B0, d\u1EF1 \u00E1n, qu\u1EA3n l\u00FD")
    AddPhrases U("h\u00E0nh ch\u00EDnh, c\u1EA3i c\u00E1ch, th\u1EE7 t\u1EE5c, doanh nghi\u1EC7p, \u0111\u1ED3ng ch\u00ED, \u0111\u1EC1 ngh\u1ECB, \u0111\u1EC1 xu\u1EA5t, ki\u1EBFn ngh\u1ECB, xem x\u00E9t, ph\u00EA duy\u1EC7t")
    AddPhrases U("ban h\u00E0nh, thi h\u00E0nh, ch\u1EA5p h\u00E0nh, th\u1EDDi gian, th\u1EDDi h\u1EA1n, ch\u01B0\u01A1ng tr\u00ECnh, phong tr\u00E0o, thi \u0111ua, khen th\u01B0\u1EDFng, m\u1EE5c ti\u00EAu")
    AddPhrases U("ch\u1EC9 ti\u00EAu, nhi\u1EC7m k\u1EF3, \u0111\u1EA1i h\u1ED9i, h\u1ED9i ngh\u1ECB, cu\u1ED9c h\u1ECDp, bi\u00EAn b\u1EA3n, t\u1EADp th\u1EC3, c\u00E1 nh\u00E2n, c\u00F4ng ch\u1EE9c, vi\u00EAn ch\u1EE9c")
    AddPhrases U("lao \u0111\u1ED9ng, chuy\u00EAn m\u00F4n, nghi\u1EC7p v\u1EE5, n\u0103ng l\u1EF1c, ph\u1EA9m ch\u1EA5t, l\u1ED1i s\u1ED1ng, b\u1EA3n l\u0129nh, ki\u00EAn \u0111\u1ECBnh, trung th\u00E0nh, g\u01B0\u01A1ng m\u1EABu")
    AddPhrases U("d\u00E2n t\u1ED9c, t\u00F4n gi\u00E1o, bi\u00EAn gi\u1EDBi, m\u00F4i tr\u01B0\u1EDDng, t\u00E0i nguy\u00EAn, \u0111\u1EA5t \u0111ai, nh\u00E0 \u1EDF, vi\u1EC7c l\u00E0m, gi\u1EA3m ngh\u00E8o, an sinh")
    AddPhrases U("ch\u00EDnh s\u00E1ch, ph\u00E1p lu\u1EADt, hi\u1EBFn ph\u00E1p, nh\u00E0 n\u01B0\u1EDBc, ch\u00EDnh quy\u1EC1n, \u0111\u1EA3ng \u1EE7y, m\u1EB7t tr\u1EADn, h\u1ED9i vi\u00EAn, \u0111o\u00E0n vi\u00EAn, c\u1EF1u chi\u1EBFn")
    AddPhrases U("b\u1EA3o \u0111\u1EA3m, b\u1EA3o v\u1EC7, b\u1EA3o hi\u1EC3m, t\u0103ng c\u01B0\u1EDDng, n\u00E2ng cao, \u0111\u1ED5i m\u1EDBi, s\u00E1ng t\u1EA1o, hi\u1EC7u qu\u1EA3, ch\u1EA5t l\u01B0\u1EE3ng, ti\u1EBFn \u0111\u1ED9")
    AddPhrases U("k\u1ECBp th\u1EDDi, nghi\u00EAm t\u00FAc, \u0111\u1EA7y \u0111\u1EE7, ch\u00EDnh x\u00E1c, c\u1EE5 th\u1EC3, th\u1ED1ng nh\u1EA5t, ph\u1ED1i h\u1EE3p, tham m\u01B0u, gi\u00FAp vi\u1EC7c, theo d\u00F5i")
    AddPhrases U("ki\u1EC7n to\u00E0n, b\u1ED5 nhi\u1EC7m, \u0111i\u1EC1u \u0111\u1ED9ng, lu\u00E2n chuy\u1EC3n, quy ho\u1EA1ch, b\u1EA7u c\u1EED, \u1EE9ng c\u1EED, \u0111\u1EC1 c\u1EED, gi\u1EDBi thi\u1EC7u, k\u1EBFt n\u1EA1p")
    AddPhrases U("chuy\u1EC3n \u0111\u1EA3ng, d\u1EF1 b\u1ECB, ch\u00EDnh th\u1EE9c, sinh ho\u1EA1t, t\u1ED5ng k\u1EBFt, s\u01A1 k\u1EBFt, \u0111\u1ECBnh k\u1EF3, \u0111\u1ED9t xu\u1EA5t, th\u01B0\u1EDDng xuy\u00EAn, chuy\u00EAn \u0111\u1EC1")
    AddPhrases U("t\u01B0 ph\u00E1p, c\u00F4ng an, qu\u00E2n s\u1EF1, d\u00E2n qu\u00E2n, t\u1EF1 v\u1EC7, thanh tra, khi\u1EBFu n\u1EA1i, t\u1ED1 c\u00E1o, ti\u1EBFp d\u00E2n, h\u00F2a gi\u1EA3i")
    AddPhrases U("c\u1ED9ng h\u00F2a, \u0111\u1ED9c l\u1EADp, t\u1EF1 do, h\u1EA1nh ph\u00FAc, vi\u1EC7t nam, qu\u1EA3ng ng\u00E3i, kon pl\u00F4ng, gia lai, ia ly, k\u00EDnh g\u1EEDi, n\u01A1i nh\u1EADn, l\u01B0u tr\u1EEF")
    AddPhrases U("\u0111i\u1EC7n t\u1EED, c\u01A1 s\u1EDF, b\u1EAFt \u0111\u1EA7u, quy m\u00F4, \u0111a d\u1EA1ng, k\u1EBFt n\u1ED1i, k\u1EBFt h\u1EE3p, ti\u1EBFn h\u00E0nh")
    AddOk U("chi ti\u00EAu, v\u0103n phong, vi\u1EC7c l\u00E0, c\u01A1 s\u1ED1, \u0111i\u1EC7n t\u1EEB")
    AddOk U("kh\u00F3a h\u1ECDc, kho\u00E1 h\u1ECDc, c\u00E1c b\u1ED9, ng\u01B0\u1EDDi d\u1EABn, \u0111\u00F4ng ch\u00ED, c\u00F4ng t\u1EAFc, t\u1EF1 v\u1EC1, b\u1EA3o v\u1EC1, b\u1EA3n \u0111\u1ED3, b\u1EA3n th\u00E2n, b\u1EA3n ch\u1EA5t")
    AddOk U("c\u0103n b\u1EA3n, c\u01A1 b\u1EA3n, b\u1EA3n sao, b\u1EA3n ch\u00EDnh, d\u00E2n d\u1EE5ng, chi ph\u00ED, ch\u1EC9 s\u1ED1, s\u1ED1 li\u1EC7u, th\u1EDDi k\u1EF3, nh\u00E0 v\u0103n")
    AddOk U("quan \u0111i\u1EC3m, quan h\u1EC7, quan t\u00E2m, quan tr\u1ECDng, quan s\u00E1t, quan li\u00EAu, quan ni\u1EC7m, l\u1EDDi n\u00F3i, n\u00F3i \u0111\u00FAng, c\u00F3 quan")
    Set mPlaceWords = CreateObject("Scripting.Dictionary")
    Set mPlaceExact = CreateObject("Scripting.Dictionary")
    Set mPlaceIdx = CreateObject("Scripting.Dictionary")
    Set mPlaceList = New Collection
    LoadPlaceNames                  ' modPlaces: 34 tinh, 3.321 xa, phuong, dac khu
End Sub

' Goi tu modPlaces: "Ba dinh|Ngoc Ha|Kon Plong|dak Ro Wa|...". Moi chu trong ten khong bi bao sai cau tao
' am tiet; hai chu lien nhau trong ten la cum dung (khong so khop nham thanh cum hay dung). Ten duoc
' danh chi muc theo (so chu, vi tri, chu) de do ten go sai (ScanPlaces).
Public Sub SpellAddPlaces(ByVal list As String)
    Dim names As Variant, i As Long, ws As Variant, j As Long, k As Long, nm As String, key As String
    names = Split(list, "|")
    For i = 0 To UBound(names)
        nm = Trim$(names(i))
        ws = Split(LCase$(nm), " ")
        k = UBound(ws) + 1
        For j = 0 To UBound(ws)
            mPlaceWords(ws(j)) = True
            If j > 0 Then mPairs(ws(j - 1) & " " & ws(j)) = True
        Next j
        If Not mPlaceExact.Exists(LCase$(nm)) And k >= 2 And k <= 4 Then
            mPlaceExact(LCase$(nm)) = True
            mPlaceList.Add nm
            For j = 0 To UBound(ws)
                key = k & "|" & j & "|" & ws(j)
                mPlaceIdx(key) = mPlaceIdx(key) & mPlaceList.Count & "|"
            Next j
        End If
    Next i
End Sub

' Do ten dia danh go sai o hai cho:
'  - ngay sau xa / phuong / tinh / huyen / dac khu / thanh pho / thi tran: "xa Kon Plong", "xa dak Ro Va";
'  - truoc ", ngay" o dong dia danh, ngay thang: "Kon Plong, ngay 20 thang 11 nam 2026".
' Khong xet cho khac de khong bao nham ten nguoi.
Private Sub ScanPlaces(ByVal s As String)
    Dim wds As New Collection, i As Long, n As Long, st As Long, ch As String, j As Long, lw As String, pv As String
    Dim m As Long, idx(1 To 4) As Long
    ' Tach chu: Array(chu, vi tri dau, vi tri sau chu)
    n = Len(s): i = 1
    Do While i <= n
        ch = Mid$(s, i, 1)
        If IsLetterChar(ch) Then
            st = i
            Do While i <= n
                ch = Mid$(s, i, 1)
                If IsLetterChar(ch) Then
                    i = i + 1
                ElseIf (ch = "'" Or ch = ChrW(8217)) And i < n Then
                    If IsLetterChar(Mid$(s, i + 1, 1)) And i > st Then i = i + 1 Else Exit Do   ' Ea H'Leo
                Else
                    Exit Do
                End If
            Loop
            wds.Add Array(Mid$(s, st, i - st), st, i)
            If wds.Count > 20000 Then Exit Do
        Else
            i = i + 1
        End If
    Loop

    For j = 1 To wds.Count
        lw = LCase$(wds(j)(0))
        If j > 1 Then pv = LCase$(wds(j - 1)(0)) Else pv = ""
        ' Sau chu chi cap hanh chinh: lay toi da 4 chu lien nhau (cach dung 1 dau cach)
        If IsUnitWord(lw, pv) And j < wds.Count Then
            If lw = U("x\u00E3") And LCase$(wds(j + 1)(0)) = U("h\u1ED9i") Then GoTo NextWord    ' "xa hoi", khong phai cap xa
            m = 0
            Do While m < 4 And j + m + 1 <= wds.Count
                If Mid$(s, wds(j + m)(2), 1) <> " " Or wds(j + m + 1)(1) <> wds(j + m)(2) + 1 Then Exit Do
                m = m + 1
                idx(m) = j + m
            Loop
            If m >= 2 Then CheckPlaceSpan s, wds, idx, m, True
        End If
        ' Dong ngay thang: "<dia danh>, ngay"
        If lw = U("ng\u00E0y") And j > 2 Then
            If Mid$(s, wds(j - 1)(2), 2) = ", " And wds(j)(1) = wds(j - 1)(2) + 2 Then
                m = 1: idx(1) = j - 1
                Do While m < 4 And j - m - 1 >= 1
                    If Mid$(s, wds(j - m - 1)(2), 1) <> " " Or wds(j - m)(1) <> wds(j - m - 1)(2) + 1 Then Exit Do
                    m = m + 1
                Loop
                ' idx theo thu tu trai -> phai
                For i = 1 To m
                    idx(i) = j - m - 1 + i
                Next i
                If m >= 2 Then CheckPlaceSpan s, wds, idx, m, False
            End If
        End If
NextWord:
    Next j
End Sub

Private Function IsUnitWord(ByVal lw As String, ByVal pv As String) As Boolean
    Select Case lw
        Case U("x\u00E3"), U("ph\u01B0\u1EDDng"), U("t\u1EC9nh"), U("huy\u1EC7n"): IsUnitWord = True
        Case "khu": IsUnitWord = (pv = U("\u0111\u1EB7c"))
        Case U("ph\u1ED1"): IsUnitWord = (pv = U("th\u00E0nh"))
        Case U("tr\u1EA5n"): IsUnitWord = (pv = U("th\u1ECB"))
    End Select
End Function

' m chu idx(1..m) dung sau chu cap hanh chinh (fromStart = True: ten la k chu dau) hoac dung truoc ", ngay"
' (fromStart = False: ten la k chu cuoi). Co ten dung voi k nao do thi thoi; khong thi tim ten co that gan giong
' (uu tien ten dai hon) va bao.
Private Sub CheckPlaceSpan(ByVal s As String, ByVal wds As Collection, idx() As Long, ByVal m As Long, ByVal fromStart As Boolean)
    Dim k As Long, a As Long, b As Long, i As Long, cand As String, sug As String
    For k = IIf(m > 4, 4, m) To 2 Step -1
        If fromStart Then a = 1 Else a = m - k + 1
        cand = ""
        For i = a To a + k - 1
            cand = cand & IIf(Len(cand) > 0, " ", "") & LCase$(wds(idx(i))(0))
        Next i
        If mPlaceExact.Exists(cand) Then Exit Sub
    Next k
    For k = IIf(m > 4, 4, m) To 2 Step -1
        If fromStart Then a = 1 Else a = m - k + 1
        cand = ""
        For i = a To a + k - 1
            cand = cand & IIf(Len(cand) > 0, " ", "") & LCase$(wds(idx(i))(0))
        Next i
        ' ten dia danh viet hoa: cum chu thuong sau "xa", "phuong" ("xa tien hanh") khong so voi ten
        sug = ""
        If Left$(wds(idx(a))(0), 1) <> LCase$(Left$(wds(idx(a))(0), 1)) Then sug = NearPlaceName(cand, k)
        If Len(sug) > 0 Then
            b = a + k - 1
            AddFound Mid$(s, wds(idx(a))(1), wds(idx(b))(2) - wds(idx(a))(1)), sug, True, KIND_SUGGEST
            Exit Sub
        End If
    Next k
End Sub

' Ten co that (k chu) khac cand dung 1 chu, chu do gan giong: thieu 1 chu cai, khac dau (thanh, mu, moc, d),
' hoac (ten tu 3 chu) khac 1 chu cai (Wa / Va). Tra ten dung (viet hoa nhu danh sach), "" neu khong co.
Private Function NearPlaceName(ByVal cand As String, ByVal k As Long) As String
    Dim cw As Variant, p As Long, lst As Variant, i As Long, nm As String, nw As Variant, j As Long
    Dim diff As Long, dpos As Long
    cw = Split(cand, " ")
    For p = 0 To k - 1
        If mPlaceIdx.Exists(k & "|" & p & "|" & cw(p)) Then
            lst = Split(mPlaceIdx(k & "|" & p & "|" & cw(p)), "|")
            For i = 0 To UBound(lst)
                If Len(lst(i)) > 0 Then
                    nm = mPlaceList(CLng(lst(i)))
                    nw = Split(LCase$(nm), " ")
                    diff = 0
                    For j = 0 To k - 1
                        If nw(j) <> cw(j) Then diff = diff + 1: dpos = j
                    Next j
                    If diff = 1 Then
                        If NearPlace(CStr(cw(dpos)), CStr(nw(dpos))) Or (k >= 3 And OneLetterDiff(CStr(cw(dpos)), CStr(nw(dpos)))) Then
                            NearPlaceName = nm
                            Exit Function
                        End If
                    End If
                End If
            Next i
        End If
    Next p
End Function

Private Function NearPlace(ByVal x As String, ByVal y As String) As Boolean
    If x = y Then Exit Function
    If PlainOf(x) = PlainOf(y) Then
        ' chi khac vi tri dat dau (Hoa / Hoa): khong phai loi
        NearPlace = Not (StripTone(x) = StripTone(y) And ToneOf(x) = ToneOf(y))
    Else
        NearPlace = NearWord(x, y)
    End If
End Function

Private Function OneLetterDiff(ByVal x As String, ByVal y As String) As Boolean
    Dim i As Long, d As Long
    If Len(x) <> Len(y) Or Len(x) < 2 Then Exit Function
    For i = 1 To Len(x)
        If Mid$(x, i, 1) <> Mid$(y, i, 1) Then d = d + 1
    Next i
    OneLetterDiff = (d = 1)
End Function


' ============================================================ Du lieu

Private Sub InitSpell()
    If mReady Then Exit Sub
    mVowels = U("a\u00E0\u00E1\u1EA3\u00E3\u1EA1\u0103\u1EB1\u1EAF\u1EB3\u1EB5\u1EB7\u00E2\u1EA7\u1EA5\u1EA9\u1EAB\u1EADe\u00E8\u00E9\u1EBB\u1EBD\u1EB9\u00EA\u1EC1\u1EBF\u1EC3\u1EC5\u1EC7i\u00EC\u00ED\u1EC9\u0129\u1ECBo\u00F2\u00F3\u1ECF\u00F5\u1ECD\u00F4\u1ED3\u1ED1\u1ED5\u1ED7\u1ED9\u01A1\u1EDD\u1EDB\u1EDF\u1EE1\u1EE3u\u00F9\u00FA\u1EE7\u0169\u1EE5\u01B0\u1EEB\u1EE9\u1EED\u1EEF\u1EF1y\u1EF3\u00FD\u1EF7\u1EF9\u1EF5")
    mBases = U("a\u0103\u00E2e\u00EAio\u00F4\u01A1u\u01B0y")

    mRhymes = U(" a ac ach ai am an ang anh ao ap at au ay \u0103c \u0103m \u0103n \u0103ng \u0103p \u0103t \u00E2c \u00E2m \u00E2n \u00E2ng \u00E2p \u00E2t \u00E2u \u00E2y") & _
              U(" e ec em en eng eo ep et \u00EA \u00EAch \u00EAm \u00EAn \u00EAnh \u00EAp \u00EAt \u00EAu") & _
              U(" i ia ich im in inh ip it iu i\u00EAc i\u00EAm i\u00EAn i\u00EAng i\u00EAp i\u00EAt i\u00EAu y y\u00EAm y\u00EAn y\u00EAt y\u00EAu")
    mRhymes = mRhymes & " o oc oi om on ong op ot oo ooc oong oa oac oach oai oam oan oang oanh oao oap oat oay" & _
              U(" o\u0103c o\u0103m o\u0103n o\u0103ng o\u0103t oe oen oeo oet \u00F4 \u00F4c \u00F4i \u00F4m \u00F4n \u00F4ng \u00F4p \u00F4t \u01A1 \u01A1i \u01A1m \u01A1n \u01A1p \u01A1t")
    mRhymes = mRhymes & U(" u ua uc ui um un ung up ut u\u00E2n u\u00E2t u\u00E2ng u\u00E2y u\u00EA u\u00EAch u\u00EAnh u\u01A1 uy uych uya uy\u00EAn uy\u00EAt uyn uynh uyt uyu") & _
              U(" u\u00F4c u\u00F4i u\u00F4m u\u00F4n u\u00F4ng u\u00F4t \u01B0 \u01B0a \u01B0c \u01B0i \u01B0m \u01B0ng \u01B0t \u01B0u \u01B0\u01A1c \u01B0\u01A1i \u01B0\u01A1m \u01B0\u01A1n \u01B0\u01A1ng \u01B0\u01A1p \u01B0\u01A1t \u01B0\u01A1u ")
    mQuRhymes = U(" uac uach uai uam uan uang uanh uao uat uay u\u0103c u\u0103m u\u0103n u\u0103ng u\u0103t ue uen ueo uet uit ")

    mAllow = " email internet online offline website web zalo facebook youtube tiktok google video clip file wifi" & _
             " camera covid virus vaccine logo slogan pdf word excel smartphone laptop app ok km kg cm mm ml kw kwh" & _
             U(" ha vn\u0111 hz nt logic logistics marketing startup robot server data digital smart blockchain") & _
             " cloud chatbot hotline fanpage livestream email gmail zoom teams mobile iot gps qr" & _
             " ii iii iv vii viii ix xi xii xiii xiv xv xvi xvii xviii xix xx" & _
             " http https www token photocopy fax scan mail backup prompt live stream off sandbox px spin onetouch" & _
             " check upload download update admin password user account link share post comment group chat sms" & _
             " usb pc pin sim otp ip lan vpn wifi modem router firewall malware phishing hacker antivirus ransomware" & _
             " ioffice egov log list chip access mini pentest hosting cabin poster font serial tour carbon homestay" & _
             " kpi ai menu tab icon desktop online "
    ' Viet tat chi bo qua khi co dau cham ngay sau ("tr. 5", "tp. Quang Ngai"); "chinh tr" van bi bao
    mAbbrevDot = " tr tp tt ts ths pgs gs bs ks "
    InitPhrases
    mFuncWords = U(" c\u1EE7a c\u00E1c v\u00E0 l\u00E0 \u0111\u01B0\u1EE3c nh\u1EEFng cho trong v\u1EDBi \u0111\u1EC3 \u0111\u00E3 s\u1EBD \u0111ang c\u00F3 kh\u00F4ng n\u00E0y theo v\u1EC1 m\u1ED9t th\u00EC m\u00E0 \u1EDF t\u1EA1i \u0111\u1EBFn b\u1ECB do v\u00EC n\u00EAn ho\u1EB7c ")

    Set mWrong = New Collection
    Set mWrongKeys = New Collection
    w U("s\u1EED l\u00FD"), U("x\u1EED l\u00FD")
    w U("x\u1EED d\u1EE5ng"), U("s\u1EED d\u1EE5ng")
    w U("s\u00E1t nh\u1EADp"), U("s\u00E1p nh\u1EADp")
    w U("chu\u1EA9n \u0111o\u00E1n"), U("ch\u1EA9n \u0111o\u00E1n")
    w U("t\u1EADp chung"), U("t\u1EADp trung")
    w U("tr\u00FA tr\u1ECDng"), U("ch\u00FA tr\u1ECDng")
    w U("tr\u01B0\u01A1ng tr\u00ECnh"), U("ch\u01B0\u01A1ng tr\u00ECnh")
    w U("ch\u00E2n tr\u1ECDng"), U("tr\u00E2n tr\u1ECDng")
    w U("tr\u00E2n th\u00E0nh"), U("ch\u00E2n th\u00E0nh")
    w U("ch\u1EE7 ch\u00EC"), U("ch\u1EE7 tr\u00EC")
    w U("ch\u1EE7 ch\u01B0\u01A1ng"), U("ch\u1EE7 tr\u01B0\u01A1ng")
    w U("tuy\u00EAn chuy\u1EC1n"), U("tuy\u00EAn truy\u1EC1n")
    w U("chuy\u1EC1n th\u1ED1ng"), U("truy\u1EC1n th\u1ED1ng")
    w U("ph\u00E1t chi\u1EC3n"), U("ph\u00E1t tri\u1EC3n")
    w U("chi\u1EC3n khai"), U("tri\u1EC3n khai")
    w U("tri\u1EC5n khai"), U("tri\u1EC3n khai")
    w U("chao \u0111\u1ED5i"), U("trao \u0111\u1ED5i")
    w U("tr\u1EA5n ch\u1EC9nh"), U("ch\u1EA5n ch\u1EC9nh")
    w U("tr\u1EA5p h\u00E0nh"), U("ch\u1EA5p h\u00E0nh")
    w U("t\u1ED5 tr\u1EE9c"), U("t\u1ED5 ch\u1EE9c")
    w U("n\u0103ng xu\u1EA5t"), U("n\u0103ng su\u1EA5t")
    w U("s\u1EA3n su\u1EA5t"), U("s\u1EA3n xu\u1EA5t")
    w U("\u0111\u1EC1 su\u1EA5t"), U("\u0111\u1EC1 xu\u1EA5t")
    w U("x\u00E1c xu\u1EA5t"), U("x\u00E1c su\u1EA5t")
    w U("s\u01A1 xu\u1EA5t"), U("s\u01A1 su\u1EA5t")
    w U("su\u1EA5t s\u1EAFc"), U("xu\u1EA5t s\u1EAFc")
    w U("xu\u1EA5t x\u1EAFc"), U("xu\u1EA5t s\u1EAFc")
    w U("s\u1EAFc x\u1EA3o"), U("s\u1EAFc s\u1EA3o")
    w U("x\u00E2u s\u1EAFc"), U("s\u00E2u s\u1EAFc")
    w U("xa s\u00FAt"), U("sa s\u00FAt")
    w U("x\u1EAFp x\u1EBFp"), U("s\u1EAFp x\u1EBFp")
    w U("s\u1EAFp s\u1EBFp"), U("s\u1EAFp x\u1EBFp")
    w U("xem s\u00E9t"), U("xem x\u00E9t")
    w U("sem x\u00E9t"), U("xem x\u00E9t")
    w U("ki\u1EC3m xo\u00E1t"), U("ki\u1EC3m so\u00E1t")
    w U("gi\u00E1m x\u00E1t"), U("gi\u00E1m s\u00E1t")
    w U("r\u00E0 xo\u00E1t"), U("r\u00E0 so\u00E1t")
    w U("d\u00E0 so\u00E1t"), U("r\u00E0 so\u00E1t")
    w U("c\u1ECD s\u00E1t"), U("c\u1ECD x\u00E1t")
    w U("b\u1ED5 xung"), U("b\u1ED5 sung")
    w U("th\u01B0\u1EDDng suy\u00EAn"), U("th\u01B0\u1EDDng xuy\u00EAn")
    w U("xuy\u00EAn xu\u1ED1t"), U("xuy\u00EAn su\u1ED1t")
    w U("xinh ho\u1EA1t"), U("sinh ho\u1EA1t")
    w U("s\u00E2y d\u1EF1ng"), U("x\u00E2y d\u1EF1ng")
    w U("ch\u00EDnh s\u00E1t"), U("ch\u00EDnh x\u00E1c")
    w U("th\u0103m quan"), "tham quan"
    w U("ch\u1EA9n b\u1ECB"), U("chu\u1EA9n b\u1ECB")
    w U("ch\u1EC9nh chu"), U("ch\u1EC9n chu")
    w U("d\u00E3i b\u00E0y"), U("gi\u00E3i b\u00E0y")
    w U("gi\u00E0nh d\u1EE5m"), U("d\u00E0nh d\u1EE5m")
    w U("tranh d\u00E0nh"), U("tranh gi\u00E0nh")
    w U("d\u00E0nh gi\u1EADt"), U("gi\u00E0nh gi\u1EADt")
    w U("d\u00E0nh m\u1EA1ch"), U("r\u00E0nh m\u1EA1ch")
    w U("r\u1EE7i do"), U("r\u1EE7i ro")
    w U("giao \u0111\u1ED9ng"), U("dao \u0111\u1ED9ng")
    w U("d\u1EEF g\u00ECn"), U("gi\u1EEF g\u00ECn")
    w U("gi\u1EEF li\u1EC7u"), U("d\u1EEF li\u1EC7u")
    w U("d\u00E1o d\u1EE5c"), U("gi\u00E1o d\u1EE5c")
    w U("d\u1EA5y t\u1EDD"), U("gi\u1EA5y t\u1EDD")
    w U("bi\u1EC3u gi\u01B0\u01A1ng"), U("bi\u1EC3u d\u01B0\u01A1ng")
    w U("d\u1EE9c \u0111i\u1EC3m"), U("d\u1EE9t \u0111i\u1EC3m")
    w U("s\u00E1ng l\u1EA1n"), U("x\u00E1n l\u1EA1n")
    w U("ch\u00EDn m\u00F9i"), U("ch\u00EDn mu\u1ED3i")
    w U("v\u00F4 h\u00ECnh chung"), U("v\u00F4 h\u00ECnh trung")
    w U("khuy\u1EBFch tr\u01B0\u01A1ng"), U("khu\u1EBFch tr\u01B0\u01A1ng")
    w U("b\u1EE9t x\u00FAc"), U("b\u1EE9c x\u00FAc")
    w U("b\u1EE9c ph\u00E1"), U("b\u1EE9t ph\u00E1")
    w U("chi\u1EBFn l\u01B0\u1EE3t"), U("chi\u1EBFn l\u01B0\u1EE3c")
    w U("l\u1EA7n l\u01B0\u1EE3c"), U("l\u1EA7n l\u01B0\u1EE3t")
    w U("ki\u1EC7n to\u00E0ng"), U("ki\u1EC7n to\u00E0n")
    w U("\u0111o\u00E0ng k\u1EBFt"), U("\u0111o\u00E0n k\u1EBFt")
    w U("n\u1ED5 l\u1EF1c"), U("n\u1ED7 l\u1EF1c")
    w U("s\u1EEFa ch\u1EEFa"), U("s\u1EEDa ch\u1EEFa")
    w U("s\u1EEFa \u0111\u1ED5i"), U("s\u1EEDa \u0111\u1ED5i")
    w U("c\u1ED7 v\u0169"), U("c\u1ED5 v\u0169")
    w U("k\u1EF7 l\u01B0\u1EE1ng"), U("k\u1EF9 l\u01B0\u1EE1ng")
    w U("k\u1EF9 lu\u1EADt"), U("k\u1EF7 lu\u1EADt")
    w U("k\u1EF9 ni\u1EC7m"), U("k\u1EF7 ni\u1EC7m")
    w U("k\u1EF7 thu\u1EADt"), U("k\u1EF9 thu\u1EADt")
    w U("k\u1EF7 n\u0103ng"), U("k\u1EF9 n\u0103ng")
    w U("gi\u00E3i quy\u1EBFt"), U("gi\u1EA3i quy\u1EBFt")
    w U("l\u1EA3nh \u0111\u1EA1o"), U("l\u00E3nh \u0111\u1EA1o")
    w U("l\u1ED7 h\u1ECFng"), U("l\u1ED7 h\u1ED5ng")
    w U("gi\u00FAp \u0111\u1EDF"), U("gi\u00FAp \u0111\u1EE1")
    w U("c\u01A1 s\u1EE1"), U("c\u01A1 s\u1EDF")
    w U("s\u1EE1 d\u0129"), U("s\u1EDF d\u0129")
    w U("\u0111\u1EABy m\u1EA1nh"), U("\u0111\u1EA9y m\u1EA1nh")
    w U("\u0111\u1EA7y \u0111\u0169"), U("\u0111\u1EA7y \u0111\u1EE7")
    w U("v\u1EEDng m\u1EA1nh"), U("v\u1EEFng m\u1EA1nh")
    w U("ki\u1EC5m tra"), U("ki\u1EC3m tra")
    w U("th\u1EABm quy\u1EC1n"), U("th\u1EA9m quy\u1EC1n")
    w U("th\u1EABm \u0111\u1ECBnh"), U("th\u1EA9m \u0111\u1ECBnh")
    w U("r\u1ECF r\u00E0ng"), U("r\u00F5 r\u00E0ng")
    w U("ngh\u0129 ng\u01A1i"), U("ngh\u1EC9 ng\u01A1i")
    w U("suy ngh\u1EC9"), U("suy ngh\u0129")
    w U("b\u1ED3i d\u01B0\u1EDFng"), U("b\u1ED3i d\u01B0\u1EE1ng")
    ' Bo sung 22/12/2026: loi hay gap trong van ban hanh chinh (s/x, ch/tr, d/gi/r, dau hoi/nga, n/ng, c/t)
    w U("c\u1EADp nh\u1EADp"), U("c\u1EADp nh\u1EADt")
    w U("s\u1EB3n s\u00E0ng"), U("s\u1EB5n s\u00E0ng")
    w U("s\u1EB3n c\u00F3"), U("s\u1EB5n c\u00F3")
    w U("\u0111\u1ED9t su\u1EA5t"), U("\u0111\u1ED9t xu\u1EA5t")
    w U("th\u1EF1c ti\u1EC3n"), U("th\u1EF1c ti\u1EC5n")
    w U("h\u01B0\u1EDBng d\u1EA9n"), U("h\u01B0\u1EDBng d\u1EABn")
    w U("tr\u00ECnh b\u1EA7y"), U("tr\u00ECnh b\u00E0y")
    w U("b\u1EA7y t\u1ECF"), U("b\u00E0y t\u1ECF")
    w U("ch\u1EB7t ch\u1EBB"), U("ch\u1EB7t ch\u1EBD")
    w U("s\u1EED ph\u1EA1t"), U("x\u1EED ph\u1EA1t")
    w U("v\u1EEFng ch\u1EAFt"), U("v\u1EEFng ch\u1EAFc")
    w U("ch\u1EAFc ch\u1EAFng"), U("ch\u1EAFc ch\u1EAFn")
    w U("nghi\u00EAm kh\u1EAFt"), U("nghi\u00EAm kh\u1EAFc")
    w U("kh\u1EAFt ph\u1EE5c"), U("kh\u1EAFc ph\u1EE5c")
    w U("d\u1EE9c kho\u00E1t"), U("d\u1EE9t kho\u00E1t")
    w U("su\u1EA5t ph\u00E1t"), U("xu\u1EA5t ph\u00E1t")
    w U("su\u1EA5t hi\u1EC7n"), U("xu\u1EA5t hi\u1EC7n")
    w U("su\u1EA5t tr\u00ECnh"), U("xu\u1EA5t tr\u00ECnh")
    w U("su\u1ED1ng c\u1EA5p"), U("xu\u1ED1ng c\u1EA5p")
    w U("s\u00FAc ti\u1EBFn"), U("x\u00FAc ti\u1EBFn")
    w U("x\u00E2u r\u1ED9ng"), U("s\u00E2u r\u1ED9ng")
    w U("s\u00E9t duy\u1EC7t"), U("x\u00E9t duy\u1EC7t")
    w U("s\u00E9t x\u1EED"), U("x\u00E9t x\u1EED")
    w U("x\u1EAFp t\u1EDBi"), U("s\u1EAFp t\u1EDBi")
    w U("x\u00E1t h\u1EA1ch"), U("s\u00E1t h\u1EA1ch")
    w U("kh\u1EA3o x\u00E1t"), U("kh\u1EA3o s\u00E1t")
    w U("quan x\u00E1t"), U("quan s\u00E1t")
    w U("x\u00E1t sao"), U("s\u00E1t sao")
    w U("xai ph\u1EA1m"), U("sai ph\u1EA1m")
    w U("xuy tho\u00E1i"), U("suy tho\u00E1i")
    w U("d\u00E8n luy\u1EC7n"), U("r\u00E8n luy\u1EC7n")
    w U("duy ch\u00EC"), U("duy tr\u00EC")
    w U("ch\u00EC tr\u1EC7"), U("tr\u00EC tr\u1EC7")
    w U("tr\u1EE7 \u0111\u1ED9ng"), U("ch\u1EE7 \u0111\u1ED9ng")
    w U("tr\u1EE7 y\u1EBFu"), U("ch\u1EE7 y\u1EBFu")
    w U("ch\u01B0\u1EDDng h\u1EE3p"), U("tr\u01B0\u1EDDng h\u1EE3p")
    w U("truy\u00EAn tr\u00E1ch"), U("chuy\u00EAn tr\u00E1ch")
    w U("ch\u00E1ch nhi\u1EC7m"), U("tr\u00E1ch nhi\u1EC7m")
    w U("tr\u1EC9 \u0111\u1EA1o"), U("ch\u1EC9 \u0111\u1EA1o")
    w U("tr\u1EA5t l\u01B0\u1EE3ng"), U("ch\u1EA5t l\u01B0\u1EE3ng")
    w U("tr\u1EBF \u0111\u1ED9"), U("ch\u1EBF \u0111\u1ED9")
    w U("chi\u1EC7u t\u1EADp"), U("tri\u1EC7u t\u1EADp")
    w U("ch\u00ED tu\u1EC7"), U("tr\u00ED tu\u1EC7")
    w U("ch\u00EDnh ch\u1ECB"), U("ch\u00EDnh tr\u1ECB")
    w "sung phong", "xung phong"
    w U("c\u1EA3nh gi\u00E1t"), U("c\u1EA3nh gi\u00E1c")
    w U("b\u00E0ng giao"), U("b\u00E0n giao")
    w U("li\u00EAng quan"), U("li\u00EAn quan")
    w U("quy\u1EBFt \u0111\u1ECBng"), U("quy\u1EBFt \u0111\u1ECBnh")
    w U("ki\u1EBFn ngh\u0129"), U("ki\u1EBFn ngh\u1ECB")
    w U("\u0111\u1EC1 ngh\u0129"), U("\u0111\u1EC1 ngh\u1ECB")
    w U("ngh\u0129 quy\u1EBFt"), U("ngh\u1ECB quy\u1EBFt")
    w U("h\u1ED9i ngh\u0129"), U("h\u1ED9i ngh\u1ECB")
    w U("nghi\u00EAm t\u00FAt"), U("nghi\u00EAm t\u00FAc")
    w U("h\u01B0\u1EDFng \u1EEDng"), U("h\u01B0\u1EDFng \u1EE9ng")
    w U("\u0169ng h\u1ED9"), U("\u1EE7ng h\u1ED9")
    w U("d\u1EF1 ch\u00F9"), U("d\u1EF1 tr\u00F9")
    w U("t\u1EA1m \u1EEDng"), U("t\u1EA1m \u1EE9ng")
    w U("an to\u00E0ng"), U("an to\u00E0n")
    w U("khen th\u01B0\u1EE1ng"), U("khen th\u01B0\u1EDFng")
    w U("d\u1EA5y ph\u00E9p"), U("gi\u1EA5y ph\u00E9p")
    w U("gi\u1EA3m thi\u1EC5u"), U("gi\u1EA3m thi\u1EC3u")
    w U("t\u1ED1i thi\u1EC5u"), U("t\u1ED1i thi\u1EC3u")
    w U("d\u1EA3n d\u1ECB"), U("gi\u1EA3n d\u1ECB")
    w U("\u0111\u01A1n d\u1EA3n"), U("\u0111\u01A1n gi\u1EA3n")
    w U("d\u1EDBi thi\u1EC7u"), U("gi\u1EDBi thi\u1EC7u")
    w U("d\u1EA3i tr\u00ECnh"), U("gi\u1EA3i tr\u00ECnh")
    w U("d\u1EEF v\u1EEFng"), U("gi\u1EEF v\u1EEFng")
    w U("l\u1ED7 l\u1EF1c"), U("n\u1ED7 l\u1EF1c")
    w U("x\u1EE9 m\u1EC7nh"), U("s\u1EE9 m\u1EC7nh")
    w U("tham kh\u00E3o"), U("tham kh\u1EA3o")
    mReady = True
End Sub

Private Sub w(ByVal wrongText As String, ByVal rightText As String)
    On Error Resume Next
    mWrong.Add rightText, KeyOf(wrongText)
    If Err.Number = 0 Then mWrongKeys.Add wrongText
    Err.Clear
End Sub

