Attribute VB_Name = "modShapes"
Option Explicit

' Hinh ve noi trong van ban (Insert > Shapes, khung chu, anh de che do noi): do xem hinh dang nam o dau so voi chu.
' Word chi nho hinh cach mep tren cua doan neo (hoac cua trang) bao nhieu, khong nho hinh dang nam canh chu nao: doi le, co chu,
' gian doan, bo dong trong la hinh lech cho, co khi de len chu. Vi vay:
'   - NoteShapes (dau lan chuan hoa, TRUOC khi doi dinh dang): ghi tung hinh dang canh chu nao, cach bao nhieu;
'   - KeepShapes (cuoi lan chuan hoa): dua hinh ve dung cho do.
' duong ke manh (gach chan "Noi nhan", duong duoi trich yeu...) co y nghia rieng: xet o modNormalize (NoteDrawnLines).

Private Const BOX_SIZE As Single = 45       ' hinh co hai canh khong qua so nay (pt): o vuong danh dau, khoanh tron...

Private mMarks As Collection        ' Array(hinh, chu cai lam moc, tinh tu mep phai chu do, lech ngang, lech doc, co giu chieu ngang)
Private mFrames As Collection       ' khung, anh co ca trang: Array(hinh, cach mep trai trang, cach mep tren trang)
Private mRooms As Collection        ' hinh de len cac dong trong: Array(hinh, doan chu ngay duoi hinh, khoang cach)
Private mGlued As Collection        ' hinh di theo doan neo: Array(hinh, do toi chu cua chinh doan neo?, khoang cach) (GapOf)
Private mHold As Collection         ' cac dong trong chua cho cho hinh: khong bo
Private mBoxText As String          ' chu cua cac dong co o vuong danh dau: "|...|...|"

' ============================================================ do vi tri

' Dan trang lai cho xong roi moi do: vua doi dinh dang ma doc vi tri ngay thi co khi Word tra so cua lan dan trang truoc.
Public Sub SettleLayout(ByVal doc As Document)
    On Error Resume Next
    doc.Repaginate
End Sub

' duong ke ngang ve tay. doc tung thuoc tinh ra bien truoc: loi ngay trong dieu kien If thi phan than If van chay.
Public Function IsFlatLine(ByVal shp As Shape) As Boolean
    Dim k As Long, con As Boolean, h As Single, w As Single
    On Error Resume Next
    k = -1: h = 999
    k = shp.Type
    con = shp.Connector
    h = shp.Height
    w = shp.width
    IsFlatLine = (k = 9 Or con) And h <= 3 And w >= 15
End Function

' Hinh manh nhu soi chi (duong ke ngang, doc): mat cung khong mat noi dung.
Private Function IsThinShape(ByVal shp As Shape) As Boolean
    Dim h As Single, w As Single
    On Error Resume Next
    h = 999: w = 999
    h = shp.Height
    w = shp.width
    IsThinShape = (h <= 3 Or w <= 3)
End Function

' Dong chu chua vi tri pos cach mep tren trang bao nhieu pt (khong ke gian doan tren); -1 neu Word khong tinh duoc.
Public Function TopAt(ByVal doc As Document, ByVal pos As Long) As Single
    Dim y As Single
    On Error Resume Next
    y = -1
    y = doc.Range(pos, pos).Information(wdVerticalPositionRelativeToPage)
    If y <= 0 Then y = -1
    TopAt = y
End Function

' Vi tri pos cach mep trai vung chu (le trai, cot bao, o bang) bao nhieu pt; -999 neu Word khong tinh duoc.
' Khong dung wdHorizontalPositionRelativeToPage: lan doc dau tren mot dong, Word tra ve so KHONG tinh phan thut le, can giua
' (do 24/12/2026: cung mot vi tri, lan doc sau moi dung); so so voi vung chu thi lan nao cung dung.
Public Function XAt(ByVal doc As Document, ByVal pos As Long) As Single
    Dim x As Single
    On Error Resume Next
    x = -999
    x = doc.Range(pos, pos).Information(wdHorizontalPositionRelativeToTextBoundary)
    XAt = x
End Function

Public Function PageAt(ByVal doc As Document, ByVal pos As Long) As Long
    On Error Resume Next
    PageAt = doc.Range(pos, pos).Information(wdActiveEndPageNumber)
End Function

Public Function TextSize(ByVal p As Paragraph) As Single
    On Error Resume Next
    TextSize = p.Range.Font.size
    If TextSize <= 0 Or TextSize > 100 Then TextSize = p.Range.Characters(1).Font.size
    If TextSize <= 0 Or TextSize > 100 Then TextSize = 14
End Function

' Phan gian doan nam giua mep tren cua doan (cho Word tinh vi tri hinh neo) va dong chu dau. Mac dinh Word khong cong don
' "gian sau" cua doan tren voi "gian truoc" cua doan nay ma lay so lon hon, va chi phan vuot qua "gian sau" cua doan tren
' moi nam trong doan (do tren trang in 24/12/2026: sau 5, truoc 12 -> 7; sau 12, truoc 5 -> 0).
Private Function SpaceInside(ByVal doc As Document, ByVal p As Paragraph) As Single
    Dim q As Paragraph, sb As Single, addUp As Boolean, same As Boolean
    On Error Resume Next
    sb = p.Format.SpaceBefore
    SpaceInside = sb
    If sb <= 0 Then Exit Function
    addUp = doc.Compatibility(wdDontUseHTMLParagraphAutoSpacing)
    If addUp Then Exit Function
    Set q = p.Previous
    If q Is Nothing Then Exit Function
    same = SameBox(p, q)
    If same Then sb = sb - q.Format.SpaceAfter
    If sb < 0 Then sb = 0
    SpaceInside = sb
End Function

' Mep tren cua o bang chua doan p cach mep tren trang bao nhieu pt; -1 neu khong ro (o can giua / can duoi).
Private Function CellTop(ByVal doc As Document, ByVal p As Paragraph) As Single
    Dim c As Cell, f As Paragraph, y As Single, v As Long
    On Error Resume Next
    CellTop = -1
    v = -1
    Set c = p.Range.Cells(1)
    If c Is Nothing Then Exit Function
    v = c.VerticalAlignment
    If v <> wdCellAlignVerticalTop Then Exit Function
    Set f = c.Range.Paragraphs(1)
    y = TopAt(doc, f.Range.Start)
    If y > 0 Then CellTop = y - SpaceInside(doc, f)
End Function

' Mep tren cua hinh (neo vao doan p) dang cach mep tren trang bao nhieu pt; -1 neu khong ro.
' Trong o bang, hinh dat vi tri "theo trang", "theo le" van duoc Word tinh tu mep tren cua o (Layout in table cell, mac dinh bat).
Public Function LineTop(ByVal doc As Document, ByVal shp As Shape, ByVal p As Paragraph) As Single
    Dim y As Single
    y = RawTop(doc, shp, p)
    If y > 0 And y < 9000 Then LineTop = y Else LineTop = -1
End Function

' Nhu tren nhung nhan ca so am (hinh troi len khoi mep tren trang giay); 9999 neu khong ro.
Private Function RawTop(ByVal doc As Document, ByVal shp As Shape, ByVal p As Paragraph) As Single
    Dim rel As Long, tp As Single, y As Single, inCell As Boolean
    On Error Resume Next
    RawTop = 9999
    rel = -1: tp = 99999
    rel = shp.RelativeVerticalPosition
    tp = shp.Top
    If Abs(tp) > 3000 Then Exit Function                ' canh theo kieu "giua trang": khong phai so pt
    If p.Range.Information(wdWithInTable) Then inCell = shp.LayoutInCell
    If inCell And (rel = wdRelativeVerticalPositionPage Or rel = wdRelativeVerticalPositionMargin) Then
        y = CellTop(doc, p)
        If y > 0 Then RawTop = y + tp
        Exit Function
    End If
    Select Case rel
        Case wdRelativeVerticalPositionParagraph, wdRelativeVerticalPositionLine
            y = TopAt(doc, p.Range.Start)
            If y < 0 Then Exit Function
            If rel = wdRelativeVerticalPositionParagraph Then y = y - SpaceInside(doc, p)
        Case wdRelativeVerticalPositionPage
            y = 0
        Case wdRelativeVerticalPositionMargin
            y = p.Range.Sections(1).PageSetup.TopMargin
        Case Else
            Exit Function
    End Select
    RawTop = y + tp
End Function

' Mep trai cua hinh (neo vao doan p, ngoai bang) cach mep trai vung chu bao nhieu pt; -999 neu khong ro.
Private Function ShapeX(ByVal shp As Shape, ByVal p As Paragraph) As Single
    Dim rel As Long, x As Single, m As Single, cols As Long
    On Error Resume Next
    ShapeX = -999
    rel = -1: x = 99999: cols = 1
    rel = shp.RelativeHorizontalPosition
    x = shp.Left
    If Abs(x) > 900 Then Exit Function                  ' canh theo kieu "giua le", "sat phai": khong phai so pt
    If rel = wdRelativeHorizontalPositionColumn Then ShapeX = x: Exit Function
    m = p.Range.Sections(1).PageSetup.LeftMargin
    cols = p.Range.Sections(1).PageSetup.TextColumns.Count
    If cols > 1 Then Exit Function
    If rel = wdRelativeHorizontalPositionMargin Then ShapeX = x
    If rel = wdRelativeHorizontalPositionPage Then ShapeX = x - m
End Function

' Hai doan cung nam ngoai bang, hoac cung mot o.
Public Function SameBox(ByVal p As Paragraph, ByVal q As Paragraph) As Boolean
    Dim a As Boolean, b As Boolean
    a = p.Range.Information(wdWithInTable)
    b = q.Range.Information(wdWithInTable)
    If a <> b Then Exit Function
    If a Then SameBox = (p.Range.Cells(1).Range.Start = q.Range.Cells(1).Range.Start) Else SameBox = True
End Function

' doan co chu nam ngay tren duong ve (neo vao doan p), theo vi tri dang hien thi. gap: duong ve cach chan dong chu cuoi
' cua doan do bao nhieu pt. Nothing: phia tren (cung o, cung trang) khong co chu, hoac khong tinh duoc.
Public Function TextAboveLine(ByVal doc As Document, ByVal shp As Shape, ByVal p As Paragraph, ByRef gap As Single) As Paragraph
    Dim y As Single, y1 As Single, q As Paragraph, above As Paragraph, n As Long, pg As Long
    On Error GoTo done
    y = LineTop(doc, shp, p)
    If y < 0 Then Exit Function
    pg = PageAt(doc, p.Range.Start)
    ' doan neo va cac doan duoi no: lay doan cuoi cung co dong chu dau nam phia tren duong ve
    Set q = p
    Do While Not q Is Nothing
        n = n + 1
        If n > 12 Then Exit Do
        If n > 1 Then If Not SameBox(p, q) Then Exit Do
        If Len(PText(q)) > 0 Then
            If PageAt(doc, q.Range.Start) <> pg Then Exit Do
            y1 = TopAt(doc, q.Range.Start)
            If y1 < 0 Or y1 + 0.6 * TextSize(q) > y Then Exit Do
            Set above = q
        End If
        Set q = q.Next
    Loop
    ' khong co: doan co chu gan nhat phia tren doan neo
    If above Is Nothing Then
        Set q = p.Previous
        n = 0
        Do While Not q Is Nothing
            n = n + 1
            If n > 6 Then Exit Do
            If Not SameBox(p, q) Then Exit Do
            If Len(PText(q)) > 0 Then Set above = q: Exit Do
            Set q = q.Previous
        Loop
    End If
    If above Is Nothing Then Exit Function
    If PageAt(doc, above.Range.End - 1) <> pg Then Exit Function
    y1 = TopAt(doc, above.Range.End - 1)
    If y1 < 0 Then Exit Function
    gap = y - y1 - 1.15 * TextSize(above)
    Set TextAboveLine = above
done:
End Function

' ============================================================ Ghi nhan truoc khi chuan hoa

Public Sub ClearShapeNotes()
    DropNotes
    mBoxText = "|"
End Sub

Private Sub DropNotes()
    Set mMarks = New Collection
    Set mFrames = New Collection
    Set mRooms = New Collection
    Set mGlued = New Collection
    Set mHold = New Collection
End Sub

' hE: cho het bang tieu de (-1: khong co). Hinh trong phan dau, trong bang di theo o chua no: khong xet.
Public Sub NoteShapes(ByVal doc As Document, ByVal hE As Long)
    Dim i As Long, j As Long, cnt As Long, a As Long, shp As Shape, p As Paragraph, r As Range, big As Boolean, glued As Boolean
    Dim anc() As Long, y() As Single, yMin As Single
    ClearShapeNotes
    On Error GoTo done
    cnt = doc.Shapes.Count
    If cnt = 0 Then Exit Sub
    If cnt > 150 Then cnt = 150                         ' so do ve bang rat nhieu hinh: khong xet het
    ReDim anc(1 To cnt)
    ReDim y(1 To cnt)
    For i = 1 To cnt
        anc(i) = -1
        Set shp = doc.Shapes(i)
        Set p = BodyAnchor(shp)
        If Not p Is Nothing Then
            If Not NoteFrame(doc, shp, p) And p.Range.Start >= hE Then
                If Not NoteBox(doc, shp, p) Then
                    anc(i) = p.Range.Start
                    y(i) = LineTop(doc, shp, p)
                    If Not gCheckOnly Then NoteRoom doc, shp, p, y(i)
                End If
            End If
        End If
    Next i
    If gCheckOnly Then DropNotes: Exit Sub              ' chi kiem tra: chi can biet dong nao co o vuong (IsBoxLine)
    For i = 1 To cnt
        If anc(i) >= 0 Then If OnTextFrame(doc, doc.Shapes(i), y(i)) Then anc(i) = -1
    Next i
    ' Hinh lon: cac hinh cung neo vao mot doan la mot cum (so do, con dau de chu ky...), lay chung mot dong chu lam moc
    For i = 1 To cnt
        If anc(i) >= 0 Then
            a = anc(i): yMin = 99999: big = False: glued = True
            For j = i To cnt
                If anc(j) = a Then
                    If y(j) >= 0 And y(j) < yMin Then yMin = y(j)
                    If Not IsFlatLine(doc.Shapes(j)) Then big = True
                    If doc.Shapes(j).RelativeVerticalPosition <> wdRelativeVerticalPositionParagraph Then glued = False
                End If
            Next j
            Set r = Nothing
            If big And yMin < 99999 Then Set r = LineAbove(doc, doc.Range(a, a).Paragraphs(1), yMin, glued)
            For j = i To cnt
                If anc(j) = a Then
                    If r Is Nothing Then
                        If big Then NoteGlued doc, doc.Shapes(j), doc.Range(a, a).Paragraphs(1)
                    ElseIf y(j) >= 0 Then
                        mMarks.Add Array(doc.Shapes(j), r, False, 0, y(j) + doc.Shapes(j).Height / 2 - LineMid(doc, r), False)
                    End If
                    anc(j) = -1
                End If
            Next j
        End If
    Next i
done:
End Sub

' doan neo cua hinh; Nothing neu hinh o trong bang.
Private Function BodyAnchor(ByVal shp As Shape) As Paragraph
    Dim p As Paragraph
    On Error GoTo done
    Set p = shp.anchor.Paragraphs(1)
    If p.Range.Information(wdWithInTable) Then Exit Function
    Set BodyAnchor = p
done:
End Function

' Khung vien trang, anh chup ca trang: phai dung yen tren trang giay du doi le.
Private Function NoteFrame(ByVal doc As Document, ByVal shp As Shape, ByVal p As Paragraph) As Boolean
    Dim x As Single, y As Single, m As Single
    On Error GoTo done
    With p.Range.Sections(1).PageSetup
        If shp.width < 0.6 * .PageWidth Or shp.Height < 0.6 * .PageHeight Then Exit Function
        m = .LeftMargin
    End With
    NoteFrame = True
    x = ShapeX(shp, p)
    y = RawTop(doc, shp, p)
    If x > -900 And y < 9000 Then mFrames.Add Array(shp, x + m, y)
done:
End Function

' Hinh, duong ke ve de len mot khung chu co ca trang (mau phieu co khung vien, chu go trong khung): dung yen cung voi khung.
Private Function OnTextFrame(ByVal doc As Document, ByVal shp As Shape, ByVal y As Single) As Boolean
    Dim v As Variant, p As Paragraph, x As Single, hasTxt As Boolean, fr As Shape
    On Error GoTo done
    If mFrames.Count = 0 Or y < 0 Then Exit Function
    Set p = shp.anchor.Paragraphs(1)
    x = ShapeX(shp, p)
    If x < -900 Then Exit Function
    x = x + p.Range.Sections(1).PageSetup.LeftMargin
    For Each v In mFrames
        Set fr = v(0)
        hasTxt = fr.TextFrame.HasText
        If hasTxt And y > v(2) - 5 And y + shp.Height < v(2) + fr.Height + 5 And x > v(1) - 5 And x + shp.width < v(1) + fr.width + 5 Then
            If PageAt(doc, fr.anchor.Start) = PageAt(doc, p.Range.Start) Then
                mFrames.Add Array(shp, x, y)
                OnTextFrame = True
                Exit Function
            End If
        End If
    Next v
done:
End Function

' Hinh day chu ra xung quanh (Square, Tight, Through, Top and Bottom).
Private Function PushesText(ByVal shp As Shape) As Boolean
    Dim k As Long
    On Error Resume Next
    k = wdWrapNone
    k = shp.WrapFormat.Type
    PushesText = (k = wdWrapSquare Or k = wdWrapTight Or k = wdWrapThrough Or k = wdWrapTopBottom)
End Function

' Dong dau cua doan p bi mot hinh day xuong thap: tu dong chu khong suy ra duoc mep tren cua doan.
Private Function IsPushedDown(ByVal doc As Document, ByVal p As Paragraph) As Boolean
    Dim q As Paragraph, a As Single, b As Single
    Set q = p.Previous
    If q Is Nothing Then Exit Function
    If Not SameBox(p, q) Then Exit Function
    If PageAt(doc, q.Range.End - 1) <> PageAt(doc, p.Range.Start) Then Exit Function
    a = TopAt(doc, q.Range.End - 1)
    b = TopAt(doc, p.Range.Start)
    IsPushedDown = (a > 0 And b - a > p.Format.SpaceBefore + q.Format.SpaceAfter + 45)
End Function

' Hinh tinh vi tri theo doan neo p, trong doan neo khong co chu o phia tren hinh: di theo doan la gan dung cho, nhung doi gian
' doan thi khoang cach toi dong chu thay doi (hinh day chu cham dong tren la dong do bi xe ra hai ben hinh).
Private Sub NoteGlued(ByVal doc As Document, ByVal shp As Shape, ByVal p As Paragraph)
    Dim own As Boolean
    On Error GoTo done
    If shp.RelativeVerticalPosition <> wdRelativeVerticalPositionParagraph Or Abs(shp.Top) > 3000 Then Exit Sub
    own = (Len(PText(p)) > 0)
    If own Then own = Not PushesText(shp)
    mGlued.Add Array(shp, own, GapOf(doc, p, own))
done:
End Sub

' own: tu mep tren cua doan p toi dong chu dau cua no; khong: tu chan doan tren toi mep tren cua doan p (dung bang "gian sau" cua
' doan tren, du gian truoc cua p bao nhieu). Tinh tu thuoc tinh, khong do tren trang: hinh day chu lam so do sai.
Private Function GapOf(ByVal doc As Document, ByVal p As Paragraph, ByVal own As Boolean) As Single
    Dim q As Paragraph, same As Boolean
    On Error Resume Next
    If own Then GapOf = SpaceInside(doc, p): Exit Function
    Set q = p.Previous
    If q Is Nothing Then Exit Function
    same = SameBox(p, q)
    If same Then GapOf = q.Format.SpaceAfter
End Function

' O vuong danh dau ("Co neu guong [ ]", "[ ] Hoan thanh tot nhiem vu"), khoanh tron: nam ngang dong nao, sat chu nao.
' False: hinh to hon, hoac khong thay chu o ben canh.
Private Function NoteBox(ByVal doc As Document, ByVal shp As Shape, ByVal p As Paragraph) As Boolean
    Dim w As Single, h As Single, x As Single, y As Single, q As Paragraph, raw As String, st As Long, r As Range
    Dim a As Long, b As Long, k As Long, i As Long, posL As Long, posR As Long, dL As Single, dR As Single, byRight As Boolean
    On Error GoTo done
    w = shp.width: h = shp.Height
    If w < 4 Or h < 4 Or w > BOX_SIZE Or h > BOX_SIZE Then Exit Function
    x = ShapeX(shp, p)
    y = LineTop(doc, shp, p)
    If x < -900 Or y < 0 Then Exit Function
    Set q = ParaAtHeight(doc, p, y + h / 2)
    If q Is Nothing Then Exit Function
    raw = q.Range.text
    st = q.Range.Start + HiddenLead(q)
    If Len(raw) <> q.Range.End - st Then Exit Function      ' co ma truong, hinh neo giua doan: khong doan vi tri
    LineBounds doc, st, q.Range.End - 1, y + h / 2, PageAt(doc, p.Range.Start), a, b
    k = LastLeftOf(doc, a, b, x + w / 2)
    posL = -1: posR = -1
    For i = k To a Step -1
        If Not IsGapChar(Mid$(raw, i - st + 1, 1)) Then posL = i: Exit For
    Next i
    For i = k + 1 To b
        If Not IsGapChar(Mid$(raw, i - st + 1, 1)) Then posR = i: Exit For
    Next i
    If posL < 0 And posR < 0 Then Exit Function
    If posL >= 0 Then dL = x - CharX(doc, doc.Range(posL, posL + 1), True)
    If posR >= 0 Then dR = XAt(doc, posR) - (x + w)
    byRight = (posR < 0) Or (posL >= 0 And dL <= dR)
    If byRight Then
        Set r = doc.Range(posL, posL + 1)
    Else
        Set r = doc.Range(posR, posR + 1)
        dL = dR
    End If
    ' o o tit xa (cot o vuong thang hang ben le phai): giu nguyen chieu ngang, chi giu ngang hang voi dong chu
    mMarks.Add Array(shp, r, byRight, x - CharX(doc, r, byRight), y + h / 2 - LineMid(doc, r), dL <= 40)
    mBoxText = mBoxText & PText(q) & "|"
    NoteBox = True
done:
End Function

' Hinh ma cho cua no la cac dong trong nguoi soan go (de len hoac nam ben canh): khong bo cac dong do, va ghi dong chu ngay duoi hinh.
Private Sub NoteRoom(ByVal doc As Document, ByVal shp As Shape, ByVal p As Paragraph, ByVal y1 As Single)
    Dim q As Paragraph, k As Long, n As Long, held As Long, y2 As Single, yq As Single, pg As Long
    On Error GoTo done
    If y1 < 0 Or shp.Height <= BOX_SIZE Then Exit Sub
    k = shp.WrapFormat.Type
    If k = wdWrapTopBottom Or k = wdWrapInline Then Exit Sub
    If PushesText(shp) Then If IsPushedDown(doc, p) Then Exit Sub
    y2 = y1 + shp.Height
    pg = PageAt(doc, p.Range.Start)
    Set q = p
    Do While Not q Is Nothing
        n = n + 1
        If n > 80 Then Exit Do
        If q.Range.Information(wdWithInTable) Then Exit Do
        If PageAt(doc, q.Range.Start) <> pg Then Exit Do
        yq = TopAt(doc, q.Range.Start)
        If Len(PText(q)) = 0 Then
            If yq > y1 - 20 And yq < y2 Then mHold.Add q.Range.Duplicate: held = held + 1
        ElseIf yq >= y2 - 4 Then
            If held > 0 Then mRooms.Add Array(shp, q, yq - y2)
            Exit Do
        End If
        Set q = q.Next
    Loop
done:
End Sub

' doan co dong chu chay ngang do cao yc (cung trang voi doan neo p): xet doan neo, cac doan duoi, roi cac doan tren.
Private Function ParaAtHeight(ByVal doc As Document, ByVal p As Paragraph, ByVal yc As Single) As Paragraph
    Dim q As Paragraph, n As Long, k As Long, pg As Long, d As Single, best As Single
    pg = PageAt(doc, p.Range.Start)
    best = 9                                            ' lech khoi dong chu qua so nay (pt): khong phai o cua dong do
    For k = 1 To 2
        n = 0
        If k = 1 Then Set q = p Else Set q = p.Previous
        Do While Not q Is Nothing
            n = n + 1
            If n > IIf(k = 1, 8, 3) Then Exit Do
            If q.Range.Information(wdWithInTable) Then Exit Do
            If Len(PText(q)) > 0 Then
                d = OffPara(doc, q, yc, pg)
                If d < best Then best = d: Set ParaAtHeight = q
                If d <= 0 Then Exit Function
            End If
            If k = 1 Then Set q = q.Next Else Set q = q.Previous
        Loop
    Next k
End Function

' do cao yc (tren trang pg) cach phan chu cua doan q bao nhieu pt; 0 neu nam trong doan.
Private Function OffPara(ByVal doc As Document, ByVal q As Paragraph, ByVal yc As Single, ByVal pg As Long) As Single
    Dim y1 As Single, y2 As Single
    y1 = LevelAt(doc, q.Range.Start, pg)
    y2 = LevelAt(doc, q.Range.End - 1, pg) + 1.2 * TextSize(q)
    If yc < y1 Then
        OffPara = y1 - yc
    ElseIf yc > y2 Then
        OffPara = yc - y2
    End If
End Function

' Mep tren cua dong chu o vi tri pos, so voi trang pg: o trang sau thi coi nhu rat thap, trang truoc thi rat cao.
Private Function LevelAt(ByVal doc As Document, ByVal pos As Long, ByVal pg As Long) As Single
    Dim k As Long
    k = PageAt(doc, pos)
    If k > pg Then
        LevelAt = 99999
    ElseIf k < pg Then
        LevelAt = -99999
    Else
        LevelAt = TopAt(doc, pos)
    End If
End Function

' Dong chu (tu a toi b) nam ngang do cao yc, trong doan co chu tu st toi en.
Private Sub LineBounds(ByVal doc As Document, ByVal st As Long, ByVal en As Long, ByVal yc As Single, ByVal pg As Long, _
                       ByRef a As Long, ByRef b As Long)
    Dim lo As Long, hi As Long, m As Long, tp As Single
    lo = st: hi = en
    Do While lo < hi                                    ' vi tri cuoi cung co mep tren dong khong thap hon yc
        m = (lo + hi + 1) \ 2
        If LevelAt(doc, m, pg) <= yc Then lo = m Else hi = m - 1
    Loop
    b = lo
    tp = LevelAt(doc, b, pg)
    lo = st: hi = b
    Do While lo < hi                                    ' vi tri dau tien cung dong voi b
        m = (lo + hi) \ 2
        If LevelAt(doc, m, pg) >= tp - 1 Then hi = m Else lo = m + 1
    Loop
    a = lo
End Sub

' Vi tri cuoi cung tren dong (a toi b) co mep trai nam ben trai xc; a - 1 neu ca dong nam ben phai.
Private Function LastLeftOf(ByVal doc As Document, ByVal a As Long, ByVal b As Long, ByVal xc As Single) As Long
    Dim lo As Long, hi As Long, m As Long
    LastLeftOf = a - 1
    If XAt(doc, a) > xc Then Exit Function
    lo = a: hi = b
    Do While lo < hi
        m = (lo + hi + 1) \ 2
        If XAt(doc, m) <= xc Then lo = m Else hi = m - 1
    Loop
    LastLeftOf = lo
End Function

Private Function IsGapChar(ByVal ch As String) As Boolean
    IsGapChar = (ch = "" Or ch = " " Or ch = vbTab Or ch = ChrW(160) Or ch = vbCr Or ch = Chr(11) Or ch = Chr(12) Or ch = Chr(7))
End Function

' Mep phai (byRight) hoac mep trai cua chu cai r, so voi mep trai vung chu.
Private Function CharX(ByVal doc As Document, ByVal r As Range, ByVal byRight As Boolean) As Single
    If byRight Then
        If Abs(TopAt(doc, r.End) - TopAt(doc, r.Start)) < 1 Then
            CharX = XAt(doc, r.End)
        Else
            CharX = XAt(doc, r.Start) + 0.5 * SizeOf(r)     ' chu cuoi dong: vi tri ke tiep da o dau dong duoi
        End If
    Else
        CharX = XAt(doc, r.Start)
    End If
End Function

' Giua dong chu co chu cai r, cach mep tren trang.
Private Function LineMid(ByVal doc As Document, ByVal r As Range) As Single
    LineMid = TopAt(doc, r.Start) + 0.575 * SizeOf(r)
End Function

Private Function SizeOf(ByVal r As Range) As Single
    On Error Resume Next
    SizeOf = r.Font.size
    If SizeOf <= 0 Or SizeOf > 100 Then SizeOf = 14
End Function

' Chu cai cuoi cua dong chu ngay tren do cao y. glued: moi hinh trong cum tinh theo doan neo p; khi do neu cum bat dau tu
' dong chu dau cua p (hoac cao hon) thi di theo p la dung cho roi -> Nothing.
Private Function LineAbove(ByVal doc As Document, ByVal p As Paragraph, ByVal y As Single, ByVal glued As Boolean) As Range
    Dim q As Paragraph, above As Paragraph, n As Long, pg As Long, y1 As Single, a As Long, b As Long, st As Long, raw As String
    On Error GoTo done
    pg = PageAt(doc, p.Range.Start)
    Set q = p
    Do While Not q Is Nothing
        n = n + 1
        If n > 12 Then Exit Do
        If q.Range.Information(wdWithInTable) Then Exit Do
        If Len(PText(q)) > 0 Then
            If PageAt(doc, q.Range.Start) <> pg Then Exit Do
            y1 = TopAt(doc, q.Range.Start)
            If y1 < 0 Or y1 + 0.6 * TextSize(q) > y Then Exit Do
            Set above = q
        End If
        Set q = q.Next
    Loop
    If above Is Nothing Then
        If glued Then Exit Function
        Set q = p.Previous
        n = 0
        Do While Not q Is Nothing
            n = n + 1
            If n > 6 Then Exit Do
            If q.Range.Information(wdWithInTable) Then Exit Do
            If Len(PText(q)) > 0 Then
                If PageAt(doc, q.Range.End - 1) <> pg Then Exit Do
                y1 = TopAt(doc, q.Range.End - 1) + 1.15 * TextSize(q)
                If y - y1 < 40 Then Set above = q       ' hinh dat co dinh tren trang, o xa chu: khong di theo chu
                Exit Do
            End If
            Set q = q.Previous
        Loop
    End If
    If above Is Nothing Then Exit Function
    raw = above.Range.text
    st = above.Range.Start + HiddenLead(above)
    If Len(raw) <> above.Range.End - st Then Exit Function
    LineBounds doc, st, above.Range.End - 1, y - 0.6 * TextSize(above), pg, a, b
    Do While b > a
        If Not IsGapChar(Mid$(raw, b - st + 1, 1)) Then Exit Do
        b = b - 1
    Loop
    Set LineAbove = doc.Range(b, b + 1)
done:
End Function

' ============================================================ dua hinh ve cho cu

Public Sub KeepShapes(ByVal doc As Document)
    Dim v As Variant
    If mMarks Is Nothing Then Exit Sub
    If mMarks.Count + mFrames.Count + mRooms.Count + mGlued.Count = 0 Then DropNotes: Exit Sub
    For Each v In mGlued
        KeepGlued doc, v(0), v(1), v(2)
    Next v
    SettleLayout doc
    For Each v In mMarks
        TieToText doc, v(0), v(1)
    Next v
    For Each v In mMarks
        KeepMark doc, v(0), v(1), v(2), v(3), v(4), v(5)
    Next v
    For Each v In mFrames
        KeepFrame doc, v(0), v(1), v(2)
    Next v
    For Each v In mRooms
        KeepRoom doc, v(0), v(1), v(2)
    Next v
    DropNotes
End Sub

' Hinh luon o cung trang voi doan neo: dong chu lam moc bi day sang trang khac thi giu hai doan di lien nhau.
Private Sub TieToText(ByVal doc As Document, ByVal shp As Shape, ByVal r As Range)
    Dim p As Paragraph, q As Paragraph, t As Paragraph, n As Long, e As Long
    On Error GoTo done
    If Len(r.text) <> 1 Then Exit Sub
    Set p = shp.anchor.Paragraphs(1)
    If PageAt(doc, p.Range.Start) = PageAt(doc, r.Start) Then Exit Sub
    Set t = r.Paragraphs(1)
    If t.Range.Start > p.Range.Start Then
        Set q = p: e = t.Range.Start
    Else
        Set q = t: e = p.Range.Start
    End If
    Do While Not q Is Nothing
        n = n + 1
        If n > 6 Or q.Range.Start >= e Then Exit Do
        q.Format.KeepTogether = True
        q.Format.KeepWithNext = True
        Set q = q.Next
    Loop
done:
End Sub

Private Sub KeepGlued(ByVal doc As Document, ByVal shp As Shape, ByVal own As Boolean, ByVal v0 As Single)
    Dim d As Single
    On Error GoTo done
    d = GapOf(doc, shp.anchor.Paragraphs(1), own)
    If own Then
        d = d - v0
    Else
        d = v0 - d
        If d < 0 Then Exit Sub                          ' cach chu phia tren xa hon truoc: khong sao
    End If
    If Abs(d) > 0.5 And Abs(d) < 60 Then shp.Top = shp.Top + d
done:
End Sub

Private Sub KeepMark(ByVal doc As Document, ByVal shp As Shape, ByVal r As Range, ByVal byRight As Boolean, _
                     ByVal dx As Single, ByVal dy As Single, ByVal alongX As Boolean)
    Dim p As Paragraph, x As Single, y As Single, d As Single
    On Error GoTo done
    If Len(r.text) <> 1 Then Exit Sub                   ' chu lam moc da bi thay
    Set p = shp.anchor.Paragraphs(1)
    If PageAt(doc, p.Range.Start) <> PageAt(doc, r.Start) Then Exit Sub
    y = RawTop(doc, shp, p)
    If y > 9000 Then Exit Sub
    d = LineMid(doc, r) + dy - (y + shp.Height / 2)
    If Abs(d) > 1.2 And Abs(d) < 500 Then shp.Top = shp.Top + d
    If Not alongX Then Exit Sub
    x = ShapeX(shp, p)
    If x < -900 Then Exit Sub
    d = CharX(doc, r, byRight) + dx - x
    If Abs(d) > 1.2 And Abs(d) < 500 Then shp.Left = shp.Left + d
done:
End Sub

Private Sub KeepFrame(ByVal doc As Document, ByVal shp As Shape, ByVal x0 As Single, ByVal y0 As Single)
    Dim p As Paragraph, x As Single, y As Single, m As Single, d As Single
    On Error GoTo done
    Set p = shp.anchor.Paragraphs(1)
    m = p.Range.Sections(1).PageSetup.LeftMargin
    x = ShapeX(shp, p)
    If x > -900 Then
        d = x0 - (x + m)
        If Abs(d) > 0.5 And Abs(d) < 500 Then shp.Left = shp.Left + d
    End If
    y = RawTop(doc, shp, p)
    If y < 9000 Then
        d = y0 - y
        If Abs(d) > 0.5 And Abs(d) < 500 Then shp.Top = shp.Top + d
    End If
done:
End Sub

' Cac dong trong duoi hinh da thu nho lai: day doan chu ngay duoi xuong cho khoi bi hinh de.
Private Sub KeepRoom(ByVal doc As Document, ByVal shp As Shape, ByVal q As Paragraph, ByVal gap As Single)
    Dim p As Paragraph, b As Paragraph, y As Single, yq As Single, need As Single, sa As Single, sb As Single
    On Error GoTo done
    Set p = shp.anchor.Paragraphs(1)
    If PageAt(doc, p.Range.Start) <> PageAt(doc, q.Range.Start) Then Exit Sub
    y = LineTop(doc, shp, p)
    yq = TopAt(doc, q.Range.Start)
    If y < 0 Or yq < 0 Then Exit Sub
    If PushesText(shp) Then
        ' Hinh day chu con chiem them phan bong do, vien quanh hinh (khoang 8 pt), va gian doan tren cua dong chu cung bi tinh la chu:
        ' cham vao do la dong chu bi xe ra hai ben hinh -> noi "gian sau" cua dong trong phia tren, tinh toi mep tren cua doan.
        Set b = q.Previous
        need = y + shp.Height + 10 - (yq - SpaceInside(doc, q))
        If need > 0.5 And need < 400 Then b.Format.SpaceAfter = b.Format.SpaceAfter + need
        Exit Sub
    End If
    If gap > 6 Then gap = 6
    need = y + shp.Height + gap - yq
    If need > 1.2 And need < 400 Then
        ' "gian sau" cua doan tren va "gian truoc" cua doan nay khong cong don: tang them tren so lon hon
        sa = GapOf(doc, q, False)
        sb = q.Format.SpaceBefore
        q.Format.SpaceBefore = IIf(sa > sb, sa, sb) + need
    End If
done:
End Sub

' ============================================================ Dung o cac buoc khac

' Dong co o vuong danh dau: cac khoang trang dai la cho chua cho o, khong don.
Public Function IsBoxLine(ByVal s As String) As Boolean
    If Len(mBoxText) < 3 Or Len(s) = 0 Then Exit Function
    IsBoxLine = InStr(1, mBoxText, "|" & s & "|", vbBinaryCompare) > 0
End Function

' Dong trong chua cho cho hinh.
Public Function IsHeldBlank(ByVal p As Paragraph) As Boolean
    Dim v As Variant, st As Long
    If mHold Is Nothing Then Exit Function
    If mHold.Count = 0 Then Exit Function
    st = p.Range.Start
    For Each v In mHold
        If v.Start = st Then IsHeldBlank = True: Exit Function
    Next v
End Function

' Vung chu co anh, khung chu, hinh ve nam trong hoac neo vao: xoa vung nay la mat hinh (khong ke duong ke manh).
Public Function HoldsDrawing(ByVal r As Range) As Boolean
    Dim i As Long, n As Long, k As Long
    On Error Resume Next
    n = r.InlineShapes.Count
    For i = 1 To n
        k = 0
        k = r.InlineShapes(i).Type
        If k <> wdInlineShapeHorizontalLine Then HoldsDrawing = True: Exit Function
    Next i
    HoldsDrawing = HoldsFloating(r)
End Function

' Hinh noi (con dau, khung chu, anh de che do noi) neo vao vung chu, khong ke duong ke manh.
Public Function HoldsFloating(ByVal r As Range) As Boolean
    Dim i As Long, n As Long, sr As ShapeRange
    On Error Resume Next
    Set sr = r.ShapeRange
    n = sr.Count
    For i = 1 To n
        If Not IsThinShape(sr(i)) Then HoldsFloating = True: Exit Function
    Next i
End Function

' Vung chu co khung chu (Text Box, hoac nhom hinh co chu) neo vao.
Public Function HoldsTextBox(ByVal r As Range) As Boolean
    Dim i As Long, j As Long, n As Long, m As Long, sr As ShapeRange, b As Boolean
    On Error Resume Next
    Set sr = r.ShapeRange
    n = sr.Count
    For i = 1 To n
        b = False
        b = sr(i).TextFrame.HasText
        If b Then HoldsTextBox = True: Exit Function
        m = 0
        If sr(i).Type = 6 Then m = sr(i).GroupItems.Count       ' 6 = nhom hinh (msoGroup)
        For j = 1 To m
            b = False
            b = sr(i).GroupItems(j).TextFrame.HasText
            If b Then HoldsTextBox = True: Exit Function
        Next j
    Next i
End Function

' So anh, khung chu, hinh ve trong van ban (khong ke duong ke manh): so truoc va sau khi chuan hoa xem co mat hinh nao khong.
Public Function CountDrawings(ByVal doc As Document) As Long
    Dim i As Long, n As Long, m As Long
    On Error Resume Next
    n = doc.InlineShapes.Count
    m = doc.Shapes.Count
    For i = 1 To m
        If Not IsThinShape(doc.Shapes(i)) Then n = n + 1
    Next i
    CountDrawings = n
End Function

' Kiem thu: tung hinh dang nam o dau so voi chu. VD "25x21|sau|guong|10|1" = o 25 x 21 pt nam sau chu "guong", cach 10 pt, lech
' khoi giua dong 1 pt; "250x140|duoi|xa.|..|63"; "khung|29|20" = khung ca trang, cach mep trai 29, mep tren 20.
Public Function ShapesText(ByVal doc As Document, ByVal hE As Long) As String
    Dim v As Variant, s As String, w As String, a As Single
    NoteShapes doc, hE
    For Each v In mMarks
        If v(5) Or v(0).width <= BOX_SIZE Then
            a = v(3): If Not v(2) Then a = -(v(3) + v(0).width)
            w = IIf(v(2), "sau", "truoc") & IIf(v(5), "", " (xa)")
        Else
            a = 0: w = "duoi"
        End If
        s = s & Format$(v(0).width, "0") & "x" & Format$(v(0).Height, "0") & "|" & w & "|" & WordAt(v(1)) & "|" & Format$(a, "0") & "|" & _
            Format$(v(4), "0") & vbCrLf
    Next v
    For Each v In mFrames
        s = s & "khung|" & Format$(v(1), "0") & "|" & Format$(v(2), "0") & vbCrLf
    Next v
    For Each v In mRooms
        s = s & "cho|" & Left$(PText(v(1)), 20) & "|" & Format$(v(2), "0") & vbCrLf
    Next v
    For Each v In mGlued
        s = s & "theodoan|" & Format$(v(0).width, "0") & "x" & Format$(v(0).Height, "0") & "|" & IIf(v(1), "chu cua doan neo", "doan tren") & "|" & _
            Format$(IIf(v(1), v(0).Top - v(2), v(0).Top + v(2)), "0") & vbCrLf
    Next v
    ShapesText = s
End Function

Private Function WordAt(ByVal r As Range) As String
    Dim t As Range
    On Error Resume Next
    Set t = r.Duplicate
    t.Expand wdWord
    WordAt = CleanText(t.text)
End Function

' Kiem thu hoan tac: vi tri, kich thuoc moi hinh noi.
Public Function ShapesKey(ByVal doc As Document) As String
    Dim i As Long, s As String
    On Error Resume Next
    For i = 1 To doc.Shapes.Count
        With doc.Shapes(i)
            s = s & .name & "@" & .anchor.Paragraphs(1).Range.Start & ":" & Format$(.Left, "0") & "," & Format$(.Top, "0") & "," & _
                Format$(.width, "0") & "x" & Format$(.Height, "0") & "|"
        End With
    Next i
    ShapesKey = s
End Function
