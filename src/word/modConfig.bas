Attribute VB_Name = "modConfig"
Option Explicit

' Luu cau hinh trong HKCU\Software\VB and VBA Program Settings\TheThucVanBan (AppKey trong modUI).
' Gia tri tieng Viet duoc ma hoa \uXXXX vi SaveSetting/GetSetting khong ho tro Unicode.

' Chi so trung voi thu tu muc trong o "Khoi" tren Ribbon.
Public Const BLOCK_AUTO As Long = 0
Public Const BLOCK_DANG As Long = 1
Public Const BLOCK_CHINH_QUYEN As Long = 2
Public Const BLOCK_CONG_AN As Long = 3
Public Const BLOCK_QUAN_DOI As Long = 4
Public Const BLOCK_MTTQ As Long = 5

Public Const LONGNAME_REDUCE As Long = 0
Public Const LONGNAME_MARGIN As Long = 1

' So don vi ban hanh toi da trong mot khoi.
Public Const MAX_UNITS As Long = 9

Public Function BlockKey(ByVal block As Long) As String
    BlockKey = Choose(block + 1, "AUTO", "DANG", "CHINH_QUYEN", "CONG_AN", "QUAN_DOI", "MTTQ")
End Function

Public Function BlockName(ByVal block As Long) As String
    Select Case block
        Case BLOCK_DANG: BlockName = U("\u0110\u1EA3ng")
        Case BLOCK_CHINH_QUYEN: BlockName = U("Ch\u00EDnh quy\u1EC1n")
        Case BLOCK_CONG_AN: BlockName = U("C\u00F4ng an")
        Case BLOCK_QUAN_DOI: BlockName = U("Qu\u00E2n \u0111\u1ED9i")
        Case BLOCK_MTTQ: BlockName = U("MTTQ v\u00E0 t\u1ED5 ch\u1EE9c CT-XH")
        Case Else: BlockName = U("T\u1EF1 \u0111\u1ED9ng nh\u1EADn di\u1EC7n")
    End Select
End Function

Public Function IsPartyBlock(ByVal block As Long) As Boolean
    IsPartyBlock = (block = BLOCK_DANG)
End Function

Private Function ReadValue(ByVal section As String, ByVal key As String, ByVal def As String) As String
    ReadValue = U(GetSetting(AppKey(), section, key, EncodeU(def)))
End Function

Private Sub WriteValue(ByVal section As String, ByVal key As String, ByVal value As String)
    SaveSetting AppKey(), section, key, EncodeU(value)
End Sub

Public Function GetSelectedBlock() As Long
    Dim v As Long
    v = CLng(Val(ReadValue("TuyChon", "Khoi", "0")))
    If v < BLOCK_AUTO Or v > BLOCK_MTTQ Then v = BLOCK_AUTO
    GetSelectedBlock = v
End Function

Public Sub SetSelectedBlock(ByVal block As Long)
    WriteValue "TuyChon", "Khoi", CStr(block)
End Sub

' Khoi duoc dung gan nhat (khi Tu dong nhan dien ma van ban khong co dau hieu ro rang).
Public Function GetLastBlock() As Long
    Dim v As Long
    v = CLng(Val(ReadValue("TuyChon", "KhoiGanNhat", CStr(BLOCK_CHINH_QUYEN))))
    If v < BLOCK_DANG Or v > BLOCK_MTTQ Then v = BLOCK_CHINH_QUYEN
    GetLastBlock = v
End Function

Public Sub SetLastBlock(ByVal block As Long)
    If block >= BLOCK_DANG And block <= BLOCK_MTTQ Then WriteValue "TuyChon", "KhoiGanNhat", CStr(block)
End Sub

' Khoi co thong tin don vi dang hien thi tren Ribbon.
Public Function UnitBlock() As Long
    Dim b As Long
    b = GetSelectedBlock()
    If b = BLOCK_AUTO Then b = GetLastBlock()
    UnitBlock = b
End Function

Public Function GetShowOnHome() As Boolean
    GetShowOnHome = (ReadValue("TuyChon", "HienHome", "1") <> "0")
End Function

Public Sub SetShowOnHome(ByVal show As Boolean)
    WriteValue "TuyChon", "HienHome", IIf(show, "1", "0")
End Sub

' Chuan hoa tu doi chu TCVN3 (.VnTime...) sang Unicode (mac dinh: co)
Public Function GetConvertTcvn3() As Boolean
    GetConvertTcvn3 = (ReadValue("TuyChon", "TCVN3", "1") <> "0")
End Function

Public Sub SetConvertTcvn3(ByVal on_ As Boolean)
    WriteValue "TuyChon", "TCVN3", IIf(on_, "1", "0")
End Sub

' Kieu dat dau thanh khi Chuan hoa: TONE_KEEP giu nguyen, TONE_OLD hoa/thuy, TONE_NEW hoa/thuy
Public Function GetToneStyle() As Long
    Dim v As Long
    v = CLng(Val(ReadValue("TuyChon", "KieuDau", "0")))
    If v < TONE_KEEP Or v > TONE_NEW Then v = TONE_KEEP
    GetToneStyle = v
End Function

Public Sub SetToneStyle(ByVal v As Long)
    WriteValue "TuyChon", "KieuDau", CStr(v)
End Sub

Public Function GetLongNameMode() As Long
    GetLongNameMode = IIf(Val(ReadValue("TuyChon", "TenDai", "0")) = 1, LONGNAME_MARGIN, LONGNAME_REDUCE)
End Function

Public Sub SetLongNameMode(ByVal mode As Long)
    WriteValue "TuyChon", "TenDai", CStr(mode)
End Sub

' ============================================================ don vi ban hanh
' Moi khoi co 1..MAX_UNITS don vi ban hanh (VD khoi dang: dang uy xa, Van phong, cac ban).
' don vi 1 dung muc "DonVi_<KHOI>" (tuong thich ban cu), don vi i >= 2 dung "DonVi_<KHOI>_i".
' Moi don vi luu thong tin (TEN, CAPTREN, COQUAN...) va tuy chon the thuc rieng (OPT_*).


Private Function UnitSection(ByVal block As Long, ByVal idx As Long) As String
    UnitSection = "DonVi_" & BlockKey(block)
    If idx > 1 Then UnitSection = UnitSection & "_" & idx
End Function

' Cac khoa luu cho mot don vi (de chep / don khi them, xoa).
Public Function UnitKeys() As Variant
    UnitKeys = Array("TEN", "CAPTREN", "COQUAN", "VIETTAT", "DIADANH", "THAMQUYEN", "CHUCVU", "HOTEN", _
                     "OPT_BODY", "OPT_TITLE", "OPT_EXTRACT", "OPT_VV", "OPT_MOTTO", "OPT_AGENCY", _
                     "OPT_MTOP", "OPT_MBOTTOM", "OPT_MLEFT", "OPT_MRIGHT", "OPT_INDENT", _
                     "OPT_LINE", "OPT_SPACE", "OPT_ORPHAN")
End Function

Public Function UnitCount(ByVal block As Long) As Long
    Dim n As Long
    If block < BLOCK_DANG Or block > BLOCK_MTTQ Then UnitCount = 1: Exit Function
    EnsureUnits block
    n = CLng(Val(ReadValue("DS_" & BlockKey(block), "SoDonVi", "1")))
    If n < 1 Then n = 1
    If n > MAX_UNITS Then n = MAX_UNITS
    UnitCount = n
End Function

Public Function CurrentUnit(ByVal block As Long) As Long
    Dim i As Long
    i = CLng(Val(ReadValue("DS_" & BlockKey(block), "DangChon", "1")))
    If i < 1 Or i > UnitCount(block) Then i = 1
    CurrentUnit = i
End Function

Public Sub SetCurrentUnit(ByVal block As Long, ByVal idx As Long)
    If idx >= 1 And idx <= UnitCount(block) Then WriteValue "DS_" & BlockKey(block), "DangChon", CStr(idx)
End Sub

Public Function GetUnitAt(ByVal block As Long, ByVal idx As Long, ByVal key As String) As String
    GetUnitAt = ReadValue(UnitSection(block, idx), key, vbNullString)
End Function

Public Sub SetUnitAt(ByVal block As Long, ByVal idx As Long, ByVal key As String, ByVal value As String)
    WriteValue UnitSection(block, idx), key, Trim$(value)
End Sub

' Thong tin cua don vi dang chon trong khoi.
Public Function GetUnit(ByVal block As Long, ByVal key As String) As String
    GetUnit = GetUnitAt(block, CurrentUnit(block), key)
End Function

Public Sub SetUnit(ByVal block As Long, ByVal key As String, ByVal value As String)
    SetUnitAt block, CurrentUnit(block), key, value
End Sub

' Ten hien thi trong danh sach: ten goi, neu chua co thi ten co quan.
Public Function UnitLabel(ByVal block As Long, ByVal idx As Long) As String
    Dim s As String
    s = GetUnitAt(block, idx, "TEN")
    If Len(s) = 0 Then s = Replace(GetUnitAt(block, idx, "COQUAN"), "|", " ")
    If Len(s) = 0 Then s = U("\u0110\u01A1n v\u1ECB ") & idx
    UnitLabel = s
End Function

' Them don vi moi, chep san thong tin cua don vi dang chon. Tra ve so thu tu, 0 neu da du.
Public Function AddUnit(ByVal block As Long) As Long
    Dim n As Long, cur As Long, k As Variant
    n = UnitCount(block)
    If n >= MAX_UNITS Then Exit Function
    cur = CurrentUnit(block)
    n = n + 1
    ClearUnitSection block, n
    For Each k In UnitKeys()
        SetUnitAt block, n, CStr(k), GetUnitAt(block, cur, CStr(k))
    Next k
    SetUnitAt block, n, "TEN", U("\u0110\u01A1n v\u1ECB m\u1EDBi")
    WriteValue "DS_" & BlockKey(block), "SoDonVi", CStr(n)
    SetCurrentUnit block, n
    AddUnit = n
End Function

' Xoa don vi dang chon (luon giu lai it nhat 1). True neu da xoa.
Public Function DeleteCurrentUnit(ByVal block As Long) As Boolean
    Dim n As Long, cur As Long, i As Long, k As Variant
    n = UnitCount(block)
    If n <= 1 Then Exit Function
    cur = CurrentUnit(block)
    For i = cur To n - 1
        ClearUnitSection block, i
        For Each k In UnitKeys()
            SetUnitAt block, i, CStr(k), GetUnitAt(block, i + 1, CStr(k))
        Next k
    Next i
    ClearUnitSection block, n
    WriteValue "DS_" & BlockKey(block), "SoDonVi", CStr(n - 1)
    If cur > n - 1 Then cur = n - 1
    WriteValue "DS_" & BlockKey(block), "DangChon", CStr(cur)
    DeleteCurrentUnit = True
End Function

' Xoa don vi thu idx (khong can dang chon); giu don vi dang dung (don so thu tu neu can).
Public Function DeleteUnitAt(ByVal block As Long, ByVal idx As Long) As Boolean
    Dim cur As Long
    cur = CurrentUnit(block)
    If idx < 1 Or idx > UnitCount(block) Then Exit Function
    SetCurrentUnit block, idx
    If Not DeleteCurrentUnit(block) Then
        SetCurrentUnit block, cur
        Exit Function
    End If
    If cur > idx Then
        cur = cur - 1
    ElseIf cur = idx Then
        cur = 1                       ' xoa dung don vi dang dung: chuyen ve don vi dau
    End If
    If cur > UnitCount(block) Then cur = UnitCount(block)
    SetCurrentUnit block, cur
    DeleteUnitAt = True
End Function

' ============================================================ Xuat / nhap cau hinh
' Tep van ban dang [muc] / khoa=gia tri (gia tri giu nguyen dang ma hoa \uXXXX nen chi co chu ASCII).
' Gom: tuy chon chung, danh sach va thong tin cac don vi cua 5 khoi. Khong gom ngay kiem tra cap nhat.

Private Function ConfigSections() As Collection
    Dim c As New Collection, b As Long, i As Long
    c.Add "TuyChon"
    For b = BLOCK_DANG To BLOCK_MTTQ
        c.Add "DS_" & BlockKey(b)
        For i = 1 To MAX_UNITS
            c.Add "DonVi_" & BlockKey(b) & IIf(i > 1, "_" & i, "")
        Next i
    Next b
    Set ConfigSections = c
End Function

' Tra ve so gia tri da ghi.
Public Function ExportConfig(ByVal path As String) As Long
    Dim sec As Variant, arr As Variant, i As Long, n As Long, s As String
    s = "; Cau hinh add-in The thuc van ban - phien ban " & APP_VERSION
    For Each sec In ConfigSections()
        arr = Empty
        On Error Resume Next
        arr = GetAllSettings(AppKey(), CStr(sec))
        On Error GoTo 0
        If IsArray(arr) Then
            s = s & vbCr & "[" & sec & "]"
            For i = LBound(arr, 1) To UBound(arr, 1)
                s = s & vbCr & arr(i, 0) & "=" & arr(i, 1)
                n = n + 1
            Next i
        End If
    Next sec
    SaveText path, s
    ExportConfig = n
End Function

' Ghi de cac muc co trong tep (muc cua khoi nao thi xoa sach roi ghi lai). Tra ve so gia tri da nap, -1 neu tep sai.
Public Function ImportConfig(ByVal path As String) As Long
    Dim x As Variant, ln As String, sec As String, k As Long, n As Long, valid As Collection, v As Variant, ok As Boolean
    Set valid = ConfigSections()
    For Each x In Split(Replace(Replace(LoadText(path), vbCrLf, vbCr), vbLf, vbCr), vbCr)     ' Word de sot Chr(10) o dau moi dong
        ln = Trim$(x)
        If Left$(ln, 1) = "[" And Right$(ln, 1) = "]" Then
            sec = Mid$(ln, 2, Len(ln) - 2)
            ok = False
            For Each v In valid
                If StrComp(CStr(v), sec, vbTextCompare) = 0 Then ok = True: Exit For
            Next v
            If ok Then
                On Error Resume Next
                DeleteSetting AppKey(), sec
                On Error GoTo 0
            Else
                sec = ""
            End If
        ElseIf Len(sec) > 0 And Len(ln) > 0 And Left$(ln, 1) <> ";" Then
            k = InStr(ln, "=")
            If k > 1 Then
                SaveSetting AppKey(), sec, Left$(ln, k - 1), Mid$(ln, k + 1)
                n = n + 1
            End If
        End If
    Next x
    ImportConfig = IIf(n = 0, -1, n)
End Function

' Ghi, doc tep chu thuan bang chinh Word (nhu Save As > Plain Text) tren van ban an: luu duoc ca vao thu muc co dau tieng Viet,
' lenh tep cua VBA thi bao loi 52.
Private Sub SaveText(ByVal path As String, ByVal s As String)
    Dim d As Document, keep As Document, al As Long, n As Long, e As String
    al = Application.DisplayAlerts
    On Error Resume Next
    If Documents.Count > 0 Then Set keep = ActiveDocument
    Err.Clear
    Set d = Documents.Add(Visible:=False)
    If Not d Is Nothing Then
        d.Activate
        d.Content.text = s
        ' Kieu Normal cua may co danh so, thut dau dong thi Word ghi thanh so thu tu, dau cach o dau dong: bo het
        d.Content.ListFormat.RemoveNumbers
        With d.Content.ParagraphFormat
            .CharacterUnitFirstLineIndent = 0: .CharacterUnitLeftIndent = 0
            .FirstLineIndent = 0: .leftIndent = 0
        End With
        Application.DisplayAlerts = wdAlertsNone            ' khong hoi chuyen mat dinh dang khi luu thanh chu thuan
        Err.Clear
        d.SaveAs2 FileName:=path, FileFormat:=wdFormatText, AddToRecentFiles:=False
    End If
    n = Err.Number: e = Err.Description
    If Not d Is Nothing Then d.Close wdDoNotSaveChanges
    Application.DisplayAlerts = al
    If Not keep Is Nothing Then keep.Activate
    On Error GoTo 0
    If n <> 0 Then Err.Raise n, , e
End Sub

Private Function LoadText(ByVal path As String) As String
    Dim d As Document, x As Document, keep As Document, n As Long, e As String
    For Each x In Documents                                 ' dang mo san trong Word: doc luon, khong dong cua nguoi dung
        If StrComp(x.FullName, path, vbTextCompare) = 0 Then LoadText = x.Content.text: Exit Function
    Next x
    On Error Resume Next
    If Documents.Count > 0 Then Set keep = ActiveDocument
    Err.Clear
    Set d = Documents.Open(FileName:=path, ConfirmConversions:=False, ReadOnly:=True, AddToRecentFiles:=False, _
        Format:=wdOpenFormatText, Visible:=False, NoEncodingDialog:=True)
    n = Err.Number: e = Err.Description
    If Not d Is Nothing Then
        d.Activate
        LoadText = d.Content.text
        d.Close wdDoNotSaveChanges
    End If
    If Not keep Is Nothing Then keep.Activate
    On Error GoTo 0
    If n <> 0 Then Err.Raise n, , e
End Function

Private Sub ClearUnitSection(ByVal block As Long, ByVal idx As Long)
    On Error Resume Next
    DeleteSetting AppKey(), UnitSection(block, idx)
End Sub

' Lan dau: khoi dang tao san 4 don vi thuong gap o cap xa; khoi khac 1 don vi.
Private Sub EnsureUnits(ByVal block As Long)
    Dim sec As String
    sec = "DS_" & BlockKey(block)
    If Len(GetSetting(AppKey(), sec, "SoDonVi", "")) > 0 Then Exit Sub
    Select Case block
        Case BLOCK_CHINH_QUYEN
            SeedUnit block, 1, U("UBND x\u00E3 Ia Ly"), "", U("\u1EE6Y BAN NH\u00C2N D\u00C2N X\u00C3 IA LY"), "UBND", "Ia Ly", "", U("CH\u1EE6 T\u1ECACH")
            SeedUnit block, 2, U("Ph\u00F2ng Kinh t\u1EBF"), U("\u1EE6Y BAN NH\u00C2N D\u00C2N X\u00C3 IA LY"), U("PH\u00D2NG KINH T\u1EBE"), "PKT", "Ia Ly", "", U("TR\u01AF\u1EDENG PH\u00D2NG")
            SetUnitAt block, 2, "HOTEN", U("Nguy\u1EC5n Ti\u1EBFn Ho\u00E0n")
            SeedUnit block, 3, U("V\u0103n ph\u00F2ng H\u0110ND - UBND"), U("\u1EE6Y BAN NH\u00C2N D\u00C2N X\u00C3 IA LY"), U("V\u0102N PH\u00D2NG H\u0110ND - UBND"), "VP", "Ia Ly", "", U("CH\u00C1NH V\u0102N PH\u00D2NG")
            SeedUnit block, 4, U("Ph\u00F2ng V\u0103n h\u00F3a - X\u00E3 h\u1ED9i"), U("\u1EE6Y BAN NH\u00C2N D\u00C2N X\u00C3 IA LY"), U("PH\u00D2NG V\u0102N H\u00D3A - X\u00C3 H\u1ED8I"), "PVHXH", "Ia Ly", "", U("TR\u01AF\u1EDENG PH\u00D2NG")
            SeedUnit block, 5, U("TT Ph\u1EE5c v\u1EE5 H\u00E0nh ch\u00EDnh c\u00F4ng"), U("\u1EE6Y BAN NH\u00C2N D\u00C2N X\u00C3 IA LY"), U("TRUNG T\u00C2M PH\u1EE4C V\u1EE4 H\u00C0NH CH\u00CDNH C\u00D4NG"), "TTPVHCC", "Ia Ly", "", U("GI\u00C1M \u0110\u1ED0C")
            WriteValue sec, "SoDonVi", "5"
            WriteValue sec, "DangChon", "1"
        Case BLOCK_DANG
            SeedUnit block, 1, U("\u0110\u1EA3ng \u1EE7y x\u00E3 Ia Ly"), U("\u0110\u1EA2NG B\u1ED8 T\u1EC8NH GIA LAI"), U("\u0110\u1EA2NG \u1EE6Y X\u00C3 IA LY"), U("\u0110U"), "Ia Ly", U("T/M \u0110\u1EA2NG \u1EE6Y"), U("B\u00CD TH\u01AF")
            SeedUnit block, 2, U("V\u0103n ph\u00F2ng \u0110\u1EA3ng \u1EE7y"), U("\u0110\u1EA2NG \u1EE6Y X\u00C3 IA LY"), U("V\u0102N PH\u00D2NG"), U("VP\u0110U"), "Ia Ly", "", U("CH\u00C1NH V\u0102N PH\u00D2NG")
            SeedUnit block, 3, U("Ban X\u00E2y d\u1EF1ng \u0110\u1EA3ng"), U("\u0110\u1EA2NG \u1EE6Y X\u00C3 IA LY"), U("BAN X\u00C2Y D\u1EF0NG \u0110\u1EA2NG"), U("BXD\u0110"), "Ia Ly", "", U("TR\u01AF\u1EDENG BAN")
            SeedUnit block, 4, U("\u1EE6y ban Ki\u1EC3m tra"), U("\u0110\u1EA2NG \u1EE6Y X\u00C3 IA LY"), U("\u1EE6Y BAN KI\u1EC2M TRA"), U("UBKT\u0110U"), "Ia Ly", U("T/M \u1EE6Y BAN KI\u1EC2M TRA"), U("CH\u1EE6 NHI\u1EC6M")
            WriteValue sec, "SoDonVi", "4"
            WriteValue sec, "DangChon", "1"
        Case BLOCK_MTTQ
            SeedUnit block, 1, U("UBMTTQ Vi\u1EC7t Nam x\u00E3 Ia Ly"), "", U("\u1EE6Y BAN MTTQ VI\u1EC6T NAM X\u00C3 IA LY"), "MTTQ", "Ia Ly", U("TM. BAN TH\u01AF\u1EDCNG TR\u1EF0C"), U("CH\u1EE6 T\u1ECACH")
            WriteValue sec, "SoDonVi", "1"
            WriteValue sec, "DangChon", "1"
        Case BLOCK_CONG_AN
            SeedUnit block, 1, U("C\u00F4ng an x\u00E3 Ia Ly"), U("C\u00D4NG AN T\u1EC8NH GIA LAI"), U("C\u00D4NG AN X\u00C3 IA LY"), "CAX", "Ia Ly", "", U("TR\u01AF\u1EDENG C\u00D4NG AN X\u00C3")
            WriteValue sec, "SoDonVi", "1"
            WriteValue sec, "DangChon", "1"
        Case BLOCK_QUAN_DOI
            SeedUnit block, 1, U("Ban CHQS x\u00E3 Ia Ly"), U("\u1EE6Y BAN NH\u00C2N D\u00C2N X\u00C3 IA LY"), U("BAN CH\u1EC8 HUY QU\u00C2N S\u1EF0 X\u00C3 IA LY"), "BCHQS", "Ia Ly", "", U("CH\u1EC8 HUY TR\u01AF\u1EDENG")
            WriteValue sec, "SoDonVi", "1"
            WriteValue sec, "DangChon", "1"
        Case Else
            WriteValue sec, "SoDonVi", "1"
    End Select
End Sub

Private Sub SeedUnit(ByVal block As Long, ByVal idx As Long, ByVal ten As String, ByVal parent As String, _
                     ByVal agency As String, ByVal vt As String, ByVal place As String, _
                     ByVal auth As String, ByVal pos As String)
    ClearUnitSection block, idx
    SetUnitAt block, idx, "TEN", ten
    SetUnitAt block, idx, "CAPTREN", parent
    SetUnitAt block, idx, "COQUAN", agency
    SetUnitAt block, idx, "VIETTAT", vt
    SetUnitAt block, idx, "DIADANH", place
    SetUnitAt block, idx, "THAMQUYEN", auth
    SetUnitAt block, idx, "CHUCVU", pos
End Sub

' Tach gia tri nhieu dong theo dau |, bo dong trong.
Public Function SplitLines(ByVal value As String) As Collection
    Dim parts() As String, i As Long, result As New Collection
    If Len(Trim$(value)) > 0 Then
        parts = Split(value, "|")
        For i = LBound(parts) To UBound(parts)
            If Len(Trim$(parts(i))) > 0 Then result.Add Trim$(parts(i))
        Next i
    End If
    Set SplitLines = result
End Function

Public Function UnitSummary(ByVal block As Long) As String
    UnitSummary = U("Kh\u1ED1i: ") & BlockName(block) & vbCrLf & _
                  U("\u0110\u01A1n v\u1ECB: ") & UnitLabel(block, CurrentUnit(block)) & vbCrLf & _
                  U("C\u1EA5p tr\u00EAn: ") & GetUnit(block, "CAPTREN") & vbCrLf & _
                  U("C\u01A1 quan: ") & GetUnit(block, "COQUAN") & vbCrLf & _
                  U("Vi\u1EBFt t\u1EAFt: ") & GetUnit(block, "VIETTAT") & vbCrLf & _
                  U("\u0110\u1ECBa danh: ") & GetUnit(block, "DIADANH") & vbCrLf & _
                  U("Th\u1EA9m quy\u1EC1n: ") & GetUnit(block, "THAMQUYEN") & vbCrLf & _
                  U("Ch\u1EE9c v\u1EE5: ") & GetUnit(block, "CHUCVU") & vbCrLf & _
                  U("Ng\u01B0\u1EDDi k\u00FD: ") & GetUnit(block, "HOTEN")
End Function

