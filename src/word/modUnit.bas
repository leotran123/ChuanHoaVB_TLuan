Attribute VB_Name = "modUnit"
Option Explicit

' "Lay tu van ban dang mo": doc ten co quan, ky hieu, dia danh, nguoi ky tu mot van ban
' da dung the thuc roi luu vao Thong tin don vi cua khoi tuong ung.

Public Sub ReadUnitFromActiveDocument()
    Dim doc As Document, block As Long, info As Object, emsg As String, k As Variant, s As String
    If Documents.Count = 0 Then
        msg U("Ch\u01B0a c\u00F3 v\u0103n b\u1EA3n n\u00E0o \u0111ang m\u1EDF."), vbExclamation
        Exit Sub
    End If
    Set doc = ActiveDocument
    emsg = ReadUnitInfo(doc, block, info)
    If Len(emsg) > 0 Then
        msg emsg, vbExclamation
        Exit Sub
    End If
    For Each k In info.Keys
        SetUnit block, CStr(k), info(k)
    Next k

    If GetSelectedBlock() = BLOCK_AUTO Then SetLastBlock block
    InvalidateRibbon

    s = U("\u0110\u00E3 l\u1EA5y th\u00F4ng tin \u0111\u01A1n v\u1ECB t\u1EEB v\u0103n b\u1EA3n \u0111ang m\u1EDF:") & vbCrLf & vbCrLf & UnitSummary(block)
    If GetSelectedBlock() <> BLOCK_AUTO And GetSelectedBlock() <> block Then
        s = s & vbCrLf & vbCrLf & U("L\u01B0u \u00FD: th\u00F4ng tin \u0111\u01B0\u1EE3c l\u01B0u cho kh\u1ED1i ") & BlockName(block) & _
            U(", kh\u00E1c v\u1EDBi kh\u1ED1i \u0111ang ch\u1ECDn tr\u00EAn Ribbon.")
    End If
    msg s, vbInformation
End Sub

' doc thong tin don vi tu van ban (bang tieu de + bang chu ky). Tra "" neu doc duoc, nguoc lai la loi bao loi.
' block: khoi nhan ra tu van ban; info: Dictionary cac khoa doc duoc (CAPTREN, COQUAN, VIETTAT, DIADANH,
' THAMQUYEN, CHUCVU, HOTEN). Khong luu gi vao cau hinh.
Public Function ReadUnitInfo(ByVal doc As Document, ByRef block As Long, ByRef info As Object) As String
    Dim header As Table, sign As Table
    Dim c As Cell, p As Paragraph, s As String, stopAgency As Boolean
    Dim parents As New Collection, agencies As New Collection
    Dim auth As New Collection, positions As New Collection
    Dim vt As String, place As String, signer As String, signCell As Cell

    Set info = CreateObject("Scripting.Dictionary")
    block = DetectBlock(doc)
    If block = 0 Then block = UnitBlock()

    Set header = FindHeaderTable(doc)
    If header Is Nothing Then
        ReadUnitInfo = U("Kh\u00F4ng t\u00ECm th\u1EA5y b\u1EA3ng ti\u00EAu \u0111\u1EC1 (t\u00EAn c\u01A1 quan | ti\u00EAu \u0111\u1EC1) \u1EDF \u0111\u1EA7u v\u0103n b\u1EA3n.") & vbCrLf & _
                       U("H\u00E3y m\u1EDF m\u1ED9t v\u0103n b\u1EA3n \u0111\u00E3 \u0111\u00FAng th\u1EC3 th\u1EE9c c\u1EE7a \u0111\u01A1n v\u1ECB.")
        Exit Function
    End If

    For Each c In header.Range.Cells
        stopAgency = False
        For Each p In c.Range.Paragraphs
            s = PText(p)
            If Len(s) = 0 Then
            ElseIf IsNumberLine(s) Then
                vt = ExtractAbbrev(s, IsPartyBlock(block))
                stopAgency = True
            ElseIf IsDateLine(s) Then
                place = Trim$(Left$(s, InStr(s, ",") - 1))
            ElseIf IsVvLine(s) Or IsSeparatorLine(s) Then
                stopAgency = True
            ElseIf c.ColumnIndex = 1 And Not stopAgency And IsAllCaps(s) And Not IsMottoLine(s) And Not IsQuocHieu(s) Then
                If p.Range.Font.bold = True Then
                    agencies.Add s
                Else
                    parents.Add s
                End If
            End If
        Next p
    Next c
    If agencies.Count = 0 And parents.Count > 0 Then
        agencies.Add parents(parents.Count)
        parents.Remove parents.Count
    End If

    Set sign = FindSignatureTable(doc, header)
    If Not sign Is Nothing Then
        For Each c In sign.Range.Cells
            If Not HasText(c.Range.text, U("N\u01A1i nh\u1EADn")) Then Set signCell = c
        Next c
    End If
    If Not signCell Is Nothing Then
        For Each p In signCell.Range.Paragraphs
            s = PText(p)
            If Len(s) = 0 Or IsSignNote(s) Then
            ElseIf AuthorityPrefixLength(s) > 0 And IsAllCaps(s) Then
                auth.Add s
            ElseIf IsAllCaps(s) Then
                positions.Add s
            Else
                signer = s
            End If
        Next p
    End If

    If agencies.Count > 0 Then
        info("CAPTREN") = JoinParts(parents)
        info("COQUAN") = JoinParts(agencies)
    End If
    If Len(vt) > 0 Then info("VIETTAT") = vt
    If Len(place) > 0 Then info("DIADANH") = place
    If Not signCell Is Nothing Then
        info("THAMQUYEN") = JoinParts(auth)
        info("CHUCVU") = JoinParts(positions)
        If Len(signer) > 0 And Left$(signer, 1) <> "[" Then info("HOTEN") = signer
    End If
End Function

Private Function JoinParts(ByVal parts As Collection) As String
    Dim v As Variant, s As String
    For Each v In parts
        If Len(s) > 0 Then s = s & " | "
        s = s & CStr(v)
    Next v
    JoinParts = s
End Function

' dang: "So 25-BC/dU" -> "dU". Nha nuoc: "So: 25/BC-UBND" -> "UBND"; cong van "So: 25/UBND-VP" -> "UBND".
Public Function ExtractAbbrev(ByVal s As String, ByVal isParty As Boolean) As String
    Dim slash As Long, tail As String, dash As Long, head As String, codes As Variant, i As Long
    slash = InStrRev(s, "/")
    If slash = 0 Then Exit Function
    tail = Trim$(Mid$(s, slash + 1))
    If isParty Then
        ExtractAbbrev = tail
        Exit Function
    End If
    dash = InStr(tail, "-")
    If dash = 0 Then
        ExtractAbbrev = tail
        Exit Function
    End If
    head = Left$(tail, dash - 1)
    codes = Array("NQ", U("Q\u0110"), "CT", "QC", U("QY\u0110"), "TB", "HD", "CTr", "KH", "PA", U("\u0110A"), "DA", "BC", "BB", _
                  "TTr", U("H\u0110"), U("C\u0110"), "GM", "GGT", "GUQ", "GNP", "PG", "PC", "PB", "KL", "TC", "CV")
    For i = LBound(codes) To UBound(codes)
        If UCase$(head) = UCase$(codes(i)) Then
            ExtractAbbrev = Trim$(Mid$(tail, dash + 1))
            Exit Function
        End If
    Next i
    ExtractAbbrev = head
End Function
