Attribute VB_Name = "modDetect"
Option Explicit

' Tu nhan dien khoi theo phan dau van ban:
' - Co "dANG CONG SAN VIET NAM"  -> khoi dang (ke ca cap uy trong Cong an, Quan doi).
' - Co Quoc hieu, Tieu ngu        -> Chinh quyen / Cong an / Quan doi / MTTQ theo ten co quan.
' Hai dau hieu so theo chu KHONG DAU, bo dau cach, xuong dong: go kieu dau nao, dau roi, sai mot dau cung nhan ra.
' Tra ve 0 neu khong du dau hieu.

Public Function DetectBlock(ByVal doc As Document) As Long
    Dim raw As String, plain As String, at() As Long, head As String, agency As String, pos As Long, pD As Long, p2 As Long
    raw = HeadText(doc)
    plain = PlainMap(raw, at)
    head = CleanHead(raw)
    ' dau hieu nao dung truoc thi theo dau hieu do: van ban UBND co cau "Can cu dieu le dang Cong san Viet Nam"
    ' (sau Quoc hieu) khong bi nhan la khoi dang
    pD = InStr(1, plain, "DANGCONGSANVIETNAM", vbBinaryCompare)
    If pD > 0 Then pD = at(pD)
    pos = InStr(1, plain, "CONGHOAXAHOICHUNGHIA", vbBinaryCompare)
    If pos > 0 Then pos = at(pos)
    p2 = MottoPos(raw)
    If p2 > 0 And (pos = 0 Or p2 < pos) Then pos = p2
    If pD > 0 And (pos = 0 Or pD < pos) Then
        DetectBlock = BLOCK_DANG
        Exit Function
    End If
    If pos = 0 Then Exit Function

    ' Trong bang tieu de, o ten co quan dung truoc o Quoc hieu.
    agency = CleanHead(Left$(raw, pos - 1))
    If Len(agency) < 3 Then agency = head
    If ContainsAny(agency, Array(U("C\u00D4NG AN"))) Then
        DetectBlock = BLOCK_CONG_AN
    ElseIf ContainsAny(agency, Array(U("QU\u00C2N S\u1EF0"), U("QU\u00C2N \u0110\u1ED8I"), U("B\u1ED8 \u0110\u1ED8I"), U("BI\u00CAN PH\u00D2NG"), U("QU\u00C2N KHU"), _
                                      U("QU\u00C2N \u0110O\u00C0N"), U("S\u01AF \u0110O\u00C0N"), U("L\u1EEE \u0110O\u00C0N"), U("TRUNG \u0110O\u00C0N"), U("TI\u1EC2U \u0110O\u00C0N"), _
                                      U("B\u1ED8 QU\u1ED0C PH\u00D2NG"), U("B\u1ED8 CH\u1EC8 HUY"), U("BAN CH\u1EC8 HUY"))) Then
        DetectBlock = BLOCK_QUAN_DOI
    ElseIf ContainsAny(agency, Array(U("M\u1EB6T TR\u1EACN T\u1ED4 QU\u1ED0C"), "MTTQ", U("H\u1ED8I LI\u00CAN HI\u1EC6P PH\u1EE4 N\u1EEE"), U("H\u1ED8I N\u00D4NG D\u00C2N"), _
                                      U("H\u1ED8I C\u1EF0U CHI\u1EBEN BINH"), U("LI\u00CAN \u0110O\u00C0N LAO \u0110\u1ED8NG"), U("C\u00D4NG \u0110O\u00C0N"), _
                                      U("\u0110O\u00C0N TNCS"), U("\u0110O\u00C0N THANH NI\u00CAN"))) Then
        DetectBlock = BLOCK_MTTQ
    Else
        DetectBlock = BLOCK_CHINH_QUYEN
    End If
End Function

Private Function HeadText(ByVal doc As Document) As String
    Dim endPos As Long
    endPos = doc.Content.End
    If endPos > 2500 Then endPos = 2500
    HeadText = ComposeVn(doc.Range(0, endPos).text)
End Function

Private Function CleanHead(ByVal s As String) As String
    CleanHead = UCase$(CleanText(Replace(s, vbCr, " ")))
End Function

' Chi giu chu cai, khong dau, in hoa; at(i) = vi tri cua chu thu i trong chuoi goc.
Private Function PlainMap(ByVal s As String, ByRef at() As Long) As String
    Dim i As Long, n As Long, c As String, buf As String
    ReDim at(1 To Len(s) + 1)
    buf = Space$(Len(s))
    For i = 1 To Len(s)
        c = PlainLetter(Mid$(s, i, 1))
        If Len(c) > 0 Then n = n + 1: at(n) = i: Mid$(buf, n, 1) = c
    Next i
    PlainMap = Left$(buf, n)
End Function

' Vi tri dong Tieu ngu "doc lap - Tu do - Hanh phuc" (ca dong, khong tinh cau van co nhac den); 0 neu khong co.
Private Function MottoPos(ByVal s As String) As Long
    Dim v As Variant, pos As Long, none() As Long
    pos = 1
    For Each v In Split(Replace(Replace(Replace(s, Chr(7), vbCr), Chr(11), vbCr), Chr(12), vbCr), vbCr)
        If Len(v) >= 18 And Len(v) < 120 Then If PlainMap(CStr(v), none) = "DOCLAPTUDOHANHPHUC" Then MottoPos = pos: Exit Function
        pos = pos + Len(v) + 1
    Next v
End Function

Private Function ContainsAny(ByVal text As String, ByVal words As Variant) As Boolean
    Dim i As Long
    For i = LBound(words) To UBound(words)
        If InStr(1, text, UCase$(words(i)), vbBinaryCompare) > 0 Then
            ContainsAny = True
            Exit Function
        End If
    Next i
End Function

' Xac dinh khoi ap dung: theo o Khoi tren Ribbon hoac tu nhan dien.
' mismatch = True khi chon co dinh mot khoi nhung van ban mang dau hieu khoi khac loai the thuc.
Public Function ResolveBlock(ByVal doc As Document, ByRef detected As Long, ByRef mismatch As Boolean) As Long
    Dim selected As Long
    selected = GetSelectedBlock()
    detected = DetectBlock(doc)
    mismatch = False
    If selected = BLOCK_AUTO Then
        If detected <> 0 Then
            ResolveBlock = detected
            If Not gCheckOnly Then SetLastBlock detected
        Else
            ResolveBlock = GetLastBlock()
        End If
    ElseIf detected <> 0 And IsPartyBlock(detected) <> IsPartyBlock(selected) Then
        ' dang <-> Nha nuoc: theo van ban, khong ap the thuc dang cho van ban co Quoc hieu va nguoc lai
        ResolveBlock = detected
    Else
        ResolveBlock = selected
    End If
End Function
