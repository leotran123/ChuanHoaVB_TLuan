Attribute VB_Name = "modText"
Option Explicit

' Nhan dien cac thanh phan the thuc theo noi dung dong chu.
' Khong dung VBScript.RegExp (dang bi Windows loai bo dan).

Private mHidden As String           ' cac ky tu an (HasHiddenMark)

' Ky tu an lan trong chu: gach noi mem (bam nham Ctrl + dau tru), khoang trang rong 0, dau doi chieu chu (chep tu web). Khong nhin
' thay nhung lam add-in khong nhan ra "Noi nhan" (van ban that, 24/12/2026), tim kiem khong ra chu.
Public Function HasHiddenMark(ByVal s As String) As Boolean
    Dim i As Long
    If Len(mHidden) = 0 Then mHidden = Chr(31) & ChrW(&H200B) & ChrW(&H200C) & ChrW(&H200D) & ChrW(&H200E) & ChrW(&H200F) & _
        ChrW(&H202A) & ChrW(&H202B) & ChrW(&H202C) & ChrW(&H202D) & ChrW(&H202E) & ChrW(&H2060) & ChrW(&HFEFF)
    For i = 1 To Len(mHidden)
        If InStr(1, s, Mid$(mHidden, i, 1), vbBinaryCompare) > 0 Then HasHiddenMark = True: Exit Function
    Next i
End Function

Private Function StripHidden(ByVal s As String) As String
    Dim i As Long
    For i = 1 To Len(mHidden)
        s = Replace(s, Mid$(mHidden, i, 1), "", , , vbBinaryCompare)
    Next i
    StripHidden = s
End Function

Public Function CleanText(ByVal s As String) As String
    If HasHiddenMark(s) Then s = StripHidden(s)
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Replace(s, Chr(7), "")
    s = Replace(s, Chr(11), " ")
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, vbTab, " ")
    If HasLooseMark(s) Then s = ComposeVn(s)            ' chu go dau roi (Unicode to hop): so nhu chu dung san
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    CleanText = Trim$(s)
End Function

Public Function PText(ByVal p As Paragraph) As String
    Dim r As Range
    Set r = p.Range.Duplicate
    r.TextRetrievalMode.IncludeHiddenText = False   ' bo truong danh dau muc luc (TC an)
    r.TextRetrievalMode.IncludeFieldCodes = False
    PText = CleanText(r.text)
End Function

Public Function StartsText(ByVal s As String, ByVal prefix As String) As Boolean
    StartsText = (UCase$(Left$(s, Len(prefix))) = UCase$(prefix))
End Function

' Dong "Noi nhan" (bo qua dau ngat trang Chr(12) dinh dau doan: bang chu ky ngay sau ngat trang)
Public Function IsRecvLabel(ByVal s As String) As Boolean
    IsRecvLabel = StartsText(Trim$(Replace(s, Chr(12), "")), U("N\u01A1i nh\u1EADn"))
End Function

Public Function HasText(ByVal s As String, ByVal part As String) As Boolean
    HasText = InStr(1, UCase$(s), UCase$(part), vbBinaryCompare) > 0
End Function

Public Function IsAllCaps(ByVal s As String) As Boolean
    Dim i As Long, ch As String, letters As Long
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If UCase$(ch) <> LCase$(ch) Then
            If ch <> UCase$(ch) Then Exit Function
            letters = letters + 1
        End If
    Next i
    IsAllCaps = letters >= 2
End Function

Public Function IsDigitChar(ByVal ch As String) As Boolean
    IsDigitChar = (Len(ch) = 1 And ch >= "0" And ch <= "9")
End Function

Public Function IsMottoLine(ByVal s As String) As Boolean
    IsMottoLine = HasText(s, U("\u0110\u1EA2NG C\u1ED8NG S\u1EA2N VI\u1EC6T NAM"))
End Function

Public Function IsQuocHieu(ByVal s As String) As Boolean
    IsQuocHieu = HasText(s, U("C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A")) Or HasText(s, U("C\u1ED8NG HO\u00C0 X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A"))
End Function

Public Function IsTieuNgu(ByVal s As String) As Boolean
    IsTieuNgu = StartsText(s, U("\u0110\u1ED9c l\u1EADp")) And HasText(s, U("H\u1EA1nh ph\u00FAc"))
End Function

Public Function IsNumberLine(ByVal s As String) As Boolean
    Dim rest As String
    If Not StartsText(s, U("S\u1ED1")) Then Exit Function
    If Len(s) > 80 Then Exit Function
    rest = Mid$(s, 3, 1)
    If rest <> ":" And rest <> " " Then Exit Function
    IsNumberLine = (InStr(s, "/") > 0) Or (rest = ":")
End Function

Public Function IsVvLine(ByVal s As String) As Boolean
    IsVvLine = StartsText(s, "V/v ") Or StartsText(s, "V/v:") Or StartsText(s, U("v\u1EC1 vi\u1EC7c "))
End Function

Public Function IsDateLine(ByVal s As String) As Boolean
    If Len(s) > 120 Then Exit Function
    IsDateLine = HasText(s, U("ng\u00E0y")) And HasText(s, U("th\u00E1ng")) And HasText(s, U("n\u0103m")) And InStr(s, ",") > 0
End Function

' Dong chi gom ky tu trang tri: "*", "-----", "_____", "===".
Public Function IsSeparatorLine(ByVal s As String) As Boolean
    Dim i As Long, ch As String, marks As Long
    s = Trim$(s)
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        Select Case ch
            Case "-", "_", "=", "*", "~", ChrW(8211), ChrW(8212), ChrW(8213), ChrW(175), ChrW(8254), _
                 ChrW(9472), ChrW(9473), ChrW(9552): marks = marks + 1   ' ke ca ky tu ke khung "????", "???"
            Case " ", ".": ' bo qua
            Case Else: Exit Function
        End Select
    Next i
    IsSeparatorLine = marks > 0
End Function

Public Function IsRomanHeading(ByVal s As String) As Boolean
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("IVXLC", ch) = 0 Then Exit For
    Next i
    If i = 1 Or i > Len(s) Then Exit Function
    ch = Mid$(s, i, 1)
    IsRomanHeading = (ch = "." Or ch = ")" Or ch = "-")
End Function

' Tra ve do dai tien to "dieu 12." (0 neu khong phai dong dieu).
Public Function DieuPrefixLength(ByVal s As String) As Long
    Dim i As Long
    If Not StartsText(s, U("\u0110i\u1EC1u ")) Then Exit Function
    i = 6
    If Not IsDigitChar(Mid$(s, i, 1)) Then Exit Function
    Do While IsDigitChar(Mid$(s, i, 1))
        i = i + 1
    Loop
    If Mid$(s, i, 1) = "." Or Mid$(s, i, 1) = ":" Then DieuPrefixLength = i
End Function

Public Function AuthorityPrefixLength(ByVal s As String) As Long
    Dim prefixes As Variant, i As Long, pre As String, nxt As String
    prefixes = Array("T/M", "K/T", "T/L", "TM.", "KT.", "TL.", "TUQ.", "Q.", "TM ", "KT ", U("THAY M\u1EB6T"), U("TH\u1EEAA L\u1EC6NH"), U("TH\u1EEAA \u1EE6Y QUY\u1EC0N"), U("TH\u1EEAA U\u1EF6 QUY\u1EC0N"))
    For i = LBound(prefixes) To UBound(prefixes)
        pre = prefixes(i)
        If StartsText(s, pre) Then
            nxt = Mid$(s, Len(pre) + 1, 1)
            If nxt = "" Or nxt = " " Or Right$(pre, 1) = " " Then
                AuthorityPrefixLength = Len(Trim$(pre))
                Exit Function
            End If
        End If
    Next i
End Function

' Dong in hoa mo dau bang chuc vu hoac quyen han ky ("BI THU", "PHO CHU TICH", "K/T CHANH VAN PHONG"...).
Public Function IsPositionStart(ByVal s As String) As Boolean
    Dim v As Variant
    If AuthorityPrefixLength(s) > 0 Then IsPositionStart = True: Exit Function
    For Each v In Array(U("B\u00CD TH\u01AF"), U("PH\u00D3 "), U("CH\u00C1NH "), U("CH\u1EE6 "), U("TR\u01AF\u1EDENG "), U("GI\u00C1M \u0110\u1ED0C"), U("HI\u1EC6U TR\u01AF\u1EDENG"), U("T\u1ED4 TR\u01AF\u1EDENG"), U("\u0110\u1ED8I TR\u01AF\u1EDENG"), U("TH\u1EE6 TR\u01AF\u1EDENG"), _
                        U("VI\u1EC6N TR\u01AF\u1EDENG"), U("CH\u1EC8 HUY"), U("CH\u00CDNH TR\u1ECA VI\u00CAN"), U("TH\u01AF K\u00DD"), U("\u1EE6Y VI\u00CAN"), U("U\u1EF6 VI\u00CAN"), U("CHUY\u00CAN VI\u00CAN"), U("K\u1EBE TO\u00C1N"), U("TH\u1EE6 QU\u1EF8"), U("T\u1ED4NG "), U("QUY\u1EC0N "), U("NG\u01AF\u1EDCI "))
        If StartsText(s, CStr(v)) Then IsPositionStart = True: Exit Function
    Next v
End Function

Public Function IsAuthorityLine(ByVal s As String) As Boolean
    IsAuthorityLine = AuthorityPrefixLength(s) > 0 And IsAllCaps(s)
End Function

' Ghi chu chu ky: "(Ky, ghi ro ho ten)", "(da ky)", "[Chu ky]".
Public Function IsSignNote(ByVal s As String) As Boolean
    Dim first As String
    first = Left$(s, 1)
    If first <> "(" And first <> "[" Then Exit Function
    IsSignNote = HasText(s, U("k\u00FD")) Or HasText(s, U("d\u1EA5u"))
End Function

' Ho ten nguoi ky ("Nguyen Van An", "dai ta Tran Van Binh"): 2 toi 8 chu, chu nao cung viet hoa chu cai dau (cho phep mot chu
' thuong), khong co so, dau cau.
Public Function IsPersonName(ByVal s As String) As Boolean
    Dim v As Variant, w As String, ch As String, n As Long, low As Long
    If Len(s) < 4 Or Len(s) > 45 Or IsAllCaps(s) Then Exit Function
    For Each v In Split(s, " ")
        w = CStr(v)
        If Len(w) > 0 Then
            ch = Left$(w, 1)
            If LCase$(ch) = UCase$(ch) Then Exit Function               ' so, gach dau dong, dau ngoac
            If InStr(",;:!?/)", Right$(w, 1)) > 0 Then Exit Function
            n = n + 1
            If ch <> UCase$(ch) Then low = low + 1
        End If
    Next v
    If n < 2 Or n > 8 Or low > 1 Then Exit Function
    IsPersonName = (ch = UCase$(ch)) And Right$(s, 1) <> "."            ' chu cuoi la ten: viet hoa
End Function

' Dong chi co dau cham (hoac gach duoi) de ghi tay.
Public Function IsFillLine(ByVal s As String) As Boolean
    If Len(s) < 8 Then Exit Function
    IsFillLine = (Len(Replace(Replace(Replace(Replace(s, ".", ""), ChrW(8230), ""), "_", ""), " ", "")) = 0)
End Function

Public Function IsKnownTitle(ByVal s As String) As Boolean
    Dim titles As Variant, i As Long
    titles = Array(U("NGH\u1ECA QUY\u1EBET"), U("QUY\u1EBET \u0110\u1ECANH"), U("CH\u1EC8 TH\u1ECA"), U("K\u1EBET LU\u1EACN"), U("QUY \u0110\u1ECANH"), U("QUY CH\u1EBE"), _
                   U("H\u01AF\u1EDANG D\u1EAAN"), U("TH\u00D4NG B\u00C1O"), U("TH\u00D4NG TRI"), U("TH\u00D4NG C\u00C1O"), U("B\u00C1O C\u00C1O"), U("K\u1EBE HO\u1EA0CH"), _
                   U("CH\u01AF\u01A0NG TR\u00CCNH"), U("T\u1EDC TR\u00CCNH"), U("\u0110\u1EC0 \u00C1N"), U("\u0110\u1EC0 C\u01AF\u01A0NG"), U("PH\u01AF\u01A0NG \u00C1N"), U("D\u1EF0 \u00C1N"), U("GI\u1EA4Y M\u1EDCI"), _
                   U("GI\u1EA4Y GI\u1EDAI THI\u1EC6U"), U("GI\u1EA4Y NGH\u1EC8 PH\u00C9P"), U("GI\u1EA4Y \u1EE6Y QUY\u1EC0N"), U("BI\u00CAN B\u1EA2N"), U("C\u00D4NG \u0110I\u1EC6N"), _
                   U("L\u1EDCI K\u00CAU G\u1ECCI"), U("\u0110I\u1EC0U L\u1EC6"), U("QUY TR\u00CCNH"), U("H\u1EE2P \u0110\u1ED2NG"), U("B\u1EA2N GHI NH\u1EDA"), U("B\u1EA2N TH\u1ECEA THU\u1EACN"), _
                   U("PHI\u1EBEU G\u1EECI"), U("PHI\u1EBEU CHUY\u1EC2N"), U("PHI\u1EBEU B\u00C1O"), U("TH\u01AF C\u00D4NG"), U("DI\u1EC4N V\u0102N"), U("C\u00D4NG V\u0102N"), _
                   U("C\u01AF\u01A0NG L\u0128NH"), U("CHI\u1EBEN L\u01AF\u1EE2C"), U("TUY\u00CAN B\u1ED0"), U("QUY HO\u1EA0CH"), U("GI\u1EA4Y CH\u1EE8NG NH\u1EACN"), U("GI\u1EA4Y \u0110I \u0110\u01AF\u1EDCNG"), _
                   U("B\u1EA2N T\u1EF0 "), U("B\u1EA2N KI\u1EC2M \u0110I\u1EC2M"), U("B\u1EA2N CAM K\u1EBET"), U("B\u1EA2N NH\u1EACN X\u00C9T"), U("B\u1EA2N \u0110\u0102NG K\u00DD"), U("B\u1EA2N T\u01AF\u1EDCNG TR\u00CCNH"), _
                   U("B\u1EA2N K\u00CA "), U("B\u1EA2NG K\u00CA "), U("B\u1EA2N GI\u1EA2I TR\u00CCNH"), U("B\u1EA2N THUY\u1EBET MINH"), U("B\u1EA2N T\u1ED4NG H\u1EE2P"), U("B\u1EA2NG T\u1ED4NG H\u1EE2P"), _
                   U("DANH S\u00C1CH"), U("T\u1EDC KHAI"), U("PHI\u1EBEU "), U("L\u1ECACH C\u00D4NG T\u00C1C"), U("\u0110\u01A0N \u0110\u1EC0 NGH\u1ECA"), U("\u0110\u01A0N XIN"), U("S\u01A0 Y\u1EBEU L\u00DD L\u1ECACH"), _
                   U("\u0110\u01A0N KI\u1EBEN NGH\u1ECA"), U("\u0110\u01A0N KHI\u1EBEU N\u1EA0I"), U("\u0110\u01A0N T\u1ED0 C\u00C1O"), U("GI\u1EA4Y X\u00C1C NH\u1EACN"), U("GI\u1EA4Y BI\u00CAN NH\u1EACN"))
    For i = LBound(titles) To UBound(titles)
        If StartsText(s, titles(i)) Then
            IsKnownTitle = True
            Exit Function
        End If
    Next i
End Function

' Bieu mau de ke khai, dien ("BAN KE KHAI TAI SAN, THU NHAP", "PHIEU ...", "dON ..."): duoi ten loai hay chi co ghi chu trong ngoac
' "(Ngay 31 thang 12 nam 2026)" hoac vao thang "Ho va ten: ...", khong co trich yeu.
Public Function IsFormTitle(ByVal s As String) As Boolean
    Dim v As Variant
    For Each v In Array(U("B\u1EA2N "), U("B\u1EA2NG K\u00CA "), U("T\u1EDC KHAI"), U("PHI\u1EBEU "), U("\u0110\u01A0N "), U("S\u01A0 Y\u1EBEU L\u00DD L\u1ECACH"), U("GI\u1EA4Y "))
        If StartsText(s, CStr(v)) Then IsFormTitle = True: Exit Function
    Next v
End Function

' "Phan I", "Phan thu nhat", "Chuong II", "Muc 1" (HD 05 muc 6.2.4): trinh bay giua, in dam.
Public Function IsPartHeading(ByVal s As String) As Boolean
    Dim words As Variant, w As Variant, rest As String
    If Len(s) > 40 Then Exit Function
    words = Array(U("Ph\u1EA7n "), U("Ch\u01B0\u01A1ng "), U("M\u1EE5c "))
    For Each w In words
        If StartsText(s, CStr(w)) Then
            rest = Mid$(s, Len(w) + 1)
            If IsDigitChar(Left$(rest, 1)) Or IsRomanHeading(rest & ".") Or StartsText(rest, U("th\u1EE9 ")) Then
                IsPartHeading = True
                Exit Function
            End If
        End If
    Next w
End Function

' So luong dau ngat dong thu cong (Shift+Enter) trong doan.
Public Function BreakCount(ByVal p As Paragraph) As Long
    BreakCount = Len(p.Range.text) - Len(Replace(p.Range.text, Chr(11), ""))
End Function
