Attribute VB_Name = "frmChinhTa"
Attribute VB_Base = "0{C37F342B-1343-4945-AF9B-F2280F791E8D}{2FFA5CCA-15BE-4D64-BF8E-6E00E416403C}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Khung "Soat chinh ta" giao dien kinh, hien ben phai cua so Word (khong chan viec go van ban).
' Nhom: Tat ca / Loi / Nen sua / Luu y; danh sach co o tich de sua nhieu cho mot lan; the duoi cho xem cau
' truoc va sau khi sua. Anh nen "ct" o tools/ui/art.html (toa do cac o duoi day PHAI khop).
' build.ps1 tao UserForm trong ten frmChinhTa roi nap ma nay; cac o duoc tao khi mo. Du lieu o modSpell.
Option Explicit

Private Const C_BLUE As Long = &HD96F1E
Private Const C_TEXT As Long = &H33261F
Private Const C_MUTED As Long = &H85736B
Private Const C_RED As Long = &H2F3AD9
Private Const C_ORANGE As Long = &H1F7FE0
Private Const C_GREEN As Long = &H3F7A1F
Private Const C_WHITE As Long = &HFFFFFF
Private Const C_FALLBG As Long = &HFBF3EE
Private Const SEG_X As Single = 14
Private Const SEG_W As Single = 68

Private imgBg As MSForms.Image
Private mArt As Boolean
Private lblTitle As MSForms.label
Private lblInfo As MSForms.label
Private WithEvents seg0 As MSForms.label
Attribute seg0.VB_VarHelpID = -1
Private WithEvents seg1 As MSForms.label
Attribute seg1.VB_VarHelpID = -1
Private WithEvents seg2 As MSForms.label
Attribute seg2.VB_VarHelpID = -1
Private WithEvents seg3 As MSForms.label
Attribute seg3.VB_VarHelpID = -1
Private lblBar As MSForms.label
Private WithEvents lst As MSForms.ListBox
Attribute lst.VB_VarHelpID = -1
Private WithEvents lnkAll As MSForms.label
Attribute lnkAll.VB_VarHelpID = -1
Private WithEvents lnkNone As MSForms.label
Attribute lnkNone.VB_VarHelpID = -1
Private lblPicked As MSForms.label
Private lblKind As MSForms.label
Private lblBefore As MSForms.label
Private lblAfterCap As MSForms.label
Private lblAfter As MSForms.label
Private WithEvents btnFix As MSForms.label
Attribute btnFix.VB_VarHelpID = -1
Private WithEvents btnSkip As MSForms.label
Attribute btnSkip.VB_VarHelpID = -1
Private WithEvents btnRescan As MSForms.label
Attribute btnRescan.VB_VarHelpID = -1
Private WithEvents btnClose As MSForms.label
Attribute btnClose.VB_VarHelpID = -1

Private mDoc As Document
Private mTitled As Boolean
Private mFilter As Long          ' 0 tat ca, 1 Loi, 2 Nen sua, 3 Luu y
Private mMap() As Long           ' dong danh sach (0..) -> so thu tu cho sai trong modSpell
Private mChk() As Boolean        ' cho sai i da tich chua
Private mBusy As Boolean
Private mMsg As String           ' thong bao sau khi sua (hien thay cau dem)

Public Sub Start(ByVal doc As Document)
    Set mDoc = doc
    Rescan
End Sub

' ============================================================ Dung khung

Private Sub UserForm_Initialize()
    mBusy = True                        ' danh sach phat su kien Change ngay khi tao, luc cac o khac chua co
    Me.Caption = "TTVB_ChinhTa"
    Me.BackColor = C_FALLBG
    Me.width = 300 + (Me.width - Me.InsideWidth)
    Me.Height = 548 + (Me.Height - Me.InsideHeight)

    Set imgBg = Me.Controls.Add("Forms.Image.1")
    With imgBg
        .Left = 0: .Top = 0: .width = 300: .Height = 548
        .BorderStyle = fmBorderStyleNone
        .PictureSizeMode = fmPictureSizeModeStretch
        .BackStyle = fmBackStyleTransparent
    End With
    mArt = LoadArt(imgBg, "ct")

    Set lblTitle = AddLbl("", 16, 12, 268, 22, U("So\u00E1t ch\u00EDnh t\u1EA3"), 13.5, True, C_TEXT)
    Set lblInfo = AddLbl("lblInfo", 16, 34, 268, 14, "", 7.5, False, C_MUTED)

    Set seg0 = AddSeg(0, U("T\u1EA5t c\u1EA3"))
    Set seg1 = AddSeg(1, U("L\u1ED7i"))
    Set seg2 = AddSeg(2, U("N\u00EAn s\u1EEDa"))
    Set seg3 = AddSeg(3, U("L\u01B0u \u00FD"))
    Set lblBar = AddLbl("", SEG_X, 77, 40, 2, "", 1.5, False, C_TEXT)
    lblBar.BackStyle = fmBackStyleOpaque

    Set lst = Me.Controls.Add("Forms.ListBox.1", "lst")
    With lst
        .Left = 17: .Top = 95: .width = 266: .Height = 226
        .MultiSelect = fmMultiSelectMulti
        .ListStyle = fmListStyleOption
        .ColumnCount = 2
        .ColumnWidths = "96 pt;150 pt"
        .BackColor = C_WHITE
        .ForeColor = C_TEXT
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = IIf(mArt, fmBorderStyleNone, fmBorderStyleSingle)
    End With
    SetFont lst, "Segoe UI", 9, False

    Set lnkAll = AddLbl("", 16, 332, 56, 14, U("Ch\u1ECDn h\u1EBFt"), 7.5, True, C_BLUE)
    Set lnkNone = AddLbl("", 74, 332, 60, 14, U("B\u1ECF ch\u1ECDn"), 7.5, True, C_BLUE)
    Set lblPicked = AddLbl("", 140, 332, 144, 14, "", 7.5, False, C_MUTED)
    lblPicked.TextAlign = fmTextAlignRight

    Set lblKind = AddLbl("", 24, 363, 252, 14, "", 7.5, True, C_MUTED)
    AddLbl "", 24, 379, 252, 12, U("Trong v\u0103n b\u1EA3n"), 7.5, False, C_MUTED
    Set lblBefore = AddLbl("", 24, 391, 252, 30, "", 9, False, C_TEXT)
    lblBefore.WordWrap = True
    Set lblAfterCap = AddLbl("", 24, 422, 252, 12, U("Sau khi s\u1EEDa"), 7.5, False, C_MUTED)
    Set lblAfter = AddLbl("", 24, 434, 252, 30, "", 9, False, C_GREEN)
    lblAfter.WordWrap = True

    Set btnFix = AddBtn("btnFix", 12, 476, 276, 28, U("S\u1EEDa c\u00E1c m\u1EE5c \u0111\u00E3 ch\u1ECDn"), True)
    Set btnSkip = AddBtn("btnSkip", 12, 512, 86, 26, U("B\u1ECF qua"), False)
    Set btnRescan = AddBtn("btnRescan", 107, 512, 86, 26, U("So\u00E1t l\u1EA1i"), False)
    Set btnClose = AddBtn("btnClose", 202, 512, 86, 26, U("\u0110\u00F3ng"), False)

    ' dat khung sat mep phai cua so Word
    On Error Resume Next
    Me.StartUpPosition = 0
    Me.Left = Application.Left + Application.width - Me.width - 24
    Me.Top = Application.Top + 110
    If Me.Left < 0 Then Me.Left = 0
    If Me.Top < 0 Then Me.Top = 0
    mBusy = False
End Sub

Private Sub UserForm_Activate()
    If mTitled Then Exit Sub
    mTitled = True
    StyleFormWindow Me.Caption, U("So\u00E1t ch\u00EDnh t\u1EA3")
End Sub

' ============================================================ Danh sach

Private Sub Rescan()
    On Error GoTo Fail
    Application.ScreenUpdating = False
    SpellScan mDoc
    Application.ScreenUpdating = True
    mMsg = ""
    ResetChecks
    FillList 0
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    lblInfo.Caption = U("C\u00F3 l\u1ED7i khi so\u00E1t ch\u00EDnh t\u1EA3: ") & Err.Description
End Sub

Private Sub ResetChecks()
    Dim n As Long
    n = SpellHitCount()
    If n > 0 Then ReDim mChk(1 To n) Else ReDim mChk(0 To 0)
End Sub

' Dung lai danh sach theo nhom dang chon; chon dong thu selectRow (neu con).
Private Sub FillList(ByVal selectRow As Long)
    Dim i As Long, n As Long, k As Long, sug As String, cnt(0 To 3) As Long, row As Long
    mBusy = True
    lst.Clear
    n = SpellHitCount()
    If n > 0 Then ReDim mMap(0 To n - 1) Else ReDim mMap(0 To 0)
    For i = 1 To n
        k = SpellHitKind(i)
        cnt(0) = cnt(0) + 1
        cnt(k) = cnt(k) + 1
        If mFilter = 0 Or mFilter = k Then
            lst.AddItem SpellHitWrong(i)
            sug = SpellHitSuggest(i)
            If Len(sug) > 0 Then
                lst.list(row, 1) = ChrW(8594) & " " & sug
            Else
                lst.list(row, 1) = U("(ki\u1EC3m tra l\u1EA1i)")
            End If
            mMap(row) = i
            lst.selected(row) = mChk(i)
            row = row + 1
        End If
    Next i
    seg0.Caption = U("T\u1EA5t c\u1EA3 ") & cnt(0)
    seg1.Caption = U("L\u1ED7i ") & cnt(1)
    seg2.Caption = U("N\u00EAn s\u1EEDa ") & cnt(2)
    seg3.Caption = U("L\u01B0u \u00FD ") & cnt(3)
    SegLook

    If Len(mMsg) > 0 Then
        lblInfo.Caption = mMsg
    ElseIf n = 0 Then
        lblInfo.Caption = U("Kh\u00F4ng th\u1EA5y t\u1EEB nghi sai ch\u00EDnh t\u1EA3.")
    Else
        lblInfo.Caption = U("C\u00F3 ") & n & U(" ch\u1ED7 nghi sai ch\u00EDnh t\u1EA3. B\u1EA5m v\u00E0o t\u1EEBng d\u00F2ng \u0111\u1EC3 xem trong v\u0103n b\u1EA3n.")
    End If
    If row > 0 Then
        If selectRow > row - 1 Then selectRow = row - 1
        If selectRow < 0 Then selectRow = 0
        lst.ListIndex = selectRow
    End If
    mBusy = False
    If row > 0 Then ShowDetail mMap(lst.ListIndex) Else ShowDetail 0
    UpdateButtons
End Sub

' Bam mot dong: tich / bo tich dong do, xem cau chua no va nhay toi cho do trong van ban.
Private Sub lst_Change()
    Dim r As Long, i As Long
    If mBusy Then Exit Sub
    For r = 0 To lst.ListCount - 1
        mChk(mMap(r)) = lst.selected(r)
    Next r
    mMsg = ""
    r = lst.ListIndex
    If r >= 0 Then
        i = mMap(r)
        ShowDetail i
        GoToHit i
    End If
    UpdateButtons
End Sub

Private Sub GoToHit(ByVal i As Long)
    Dim r As Range
    On Error GoTo Fail
    Set r = SpellHitRange(i)
    If Not mDoc Is ActiveDocument Then mDoc.Activate
    r.Select
    ActiveWindow.ScrollIntoView r, True
    Exit Sub
Fail:
    lblKind.Caption = U("Kh\u00F4ng m\u1EDF \u0111\u01B0\u1EE3c ch\u1ED7 n\u00E0y (v\u0103n b\u1EA3n \u0111\u00E3 \u0111\u00F3ng ho\u1EB7c \u0111\u00E3 s\u1EEDa). B\u1EA5m So\u00E1t l\u1EA1i.")
    lblKind.ForeColor = C_RED
End Sub

' The chi tiet: nhom, cau trong van ban, cau sau khi sua.
Private Sub ShowDetail(ByVal i As Long)
    Dim ctx As Variant, sug As String, k As Long
    If i < 1 Or i > SpellHitCount() Then
        lblKind.Caption = "": lblBefore.Caption = "": lblAfter.Caption = ""
        lblAfterCap.Visible = False
        Exit Sub
    End If
    k = SpellHitKind(i)
    sug = SpellHitSuggest(i)
    ctx = SpellHitContext(i, 34)
    Select Case k
        Case KIND_ERR: lblKind.Caption = U("L\u1ED6I \u00B7 vi\u1EBFt sai ch\u00EDnh t\u1EA3"): lblKind.ForeColor = C_RED
        Case KIND_SUGGEST: lblKind.Caption = U("N\u00CAN S\u1EECA \u00B7 nghi g\u00F5 nh\u1EA7m"): lblKind.ForeColor = C_ORANGE
        Case Else: lblKind.Caption = U("L\u01AFU \u00DD \u00B7 kh\u00F4ng ph\u1EA3i \u00E2m ti\u1EBFt ti\u1EBFng Vi\u1EC7t"): lblKind.ForeColor = C_BLUE
    End Select
    lblBefore.Caption = ctx(0) & ChrW(8220) & ctx(1) & ChrW(8221) & ctx(2)
    lblAfterCap.Visible = True
    If Len(sug) > 0 Then
        lblAfterCap.Caption = U("Sau khi s\u1EEDa")
        lblAfter.Caption = ctx(0) & ChrW(8220) & sug & ChrW(8221) & ctx(2)
        lblAfter.ForeColor = C_GREEN
    Else
        lblAfterCap.Caption = U("G\u1EE3i \u00FD")
        lblAfter.Caption = U("Kh\u00F4ng c\u00F3 g\u1EE3i \u00FD: t\u00EAn ri\u00EAng, t\u1EEB m\u01B0\u1EE3n th\u00EC B\u1ECF qua; g\u00F5 nh\u1EA7m th\u00EC s\u1EEDa tay trong v\u0103n b\u1EA3n.")
        lblAfter.ForeColor = C_MUTED
    End If
End Sub

' Cac cho dang tich (chi tinh cho dang hien trong nhom dang xem); neu chua tich cho nao: cho dang xem.
Private Function PickedHits(ByVal fixableOnly As Boolean) As Collection
    Dim c As New Collection, r As Long, i As Long
    For r = 0 To lst.ListCount - 1
        i = mMap(r)
        If mChk(i) Then
            If Not fixableOnly Or Len(SpellHitSuggest(i)) > 0 Then c.Add i
        End If
    Next r
    If c.Count = 0 And lst.ListIndex >= 0 Then
        i = mMap(lst.ListIndex)
        If Not fixableOnly Or Len(SpellHitSuggest(i)) > 0 Then c.Add i
    End If
    Set PickedHits = c
End Function

Private Function CheckedCount() As Long
    Dim r As Long
    For r = 0 To lst.ListCount - 1
        If mChk(mMap(r)) Then CheckedCount = CheckedCount + 1
    Next r
End Function

Private Sub UpdateButtons()
    Dim nFix As Long, nChk As Long
    nChk = CheckedCount()
    nFix = PickedHits(True).Count
    If nChk > 0 Then
        lblPicked.Caption = U("\u0110\u00E3 ch\u1ECDn ") & nChk & "/" & lst.ListCount
        SetBtnText btnFix, U("S\u1EEDa ") & nFix & U(" m\u1EE5c \u0111\u00E3 ch\u1ECDn")
    Else
        lblPicked.Caption = IIf(lst.ListCount > 0, U("B\u1EA5m d\u00F2ng \u0111\u1EC3 ch\u1ECDn"), "")
        SetBtnText btnFix, U("S\u1EEDa m\u1EE5c \u0111ang xem")
    End If
    btnFix.Enabled = (nFix > 0)
    btnSkip.Enabled = (lst.ListCount > 0)
    lnkAll.Enabled = (lst.ListCount > 0)
    lnkNone.Enabled = (nChk > 0)
    ButtonLook btnFix: ButtonLook btnSkip
End Sub

' ============================================================ Nhom

Private Function AddSeg(ByVal k As Long, ByVal cap As String) As MSForms.label
    Dim c As MSForms.label
    Set c = AddLbl("seg" & k, SEG_X + k * SEG_W, 59, SEG_W, 16, cap, 9, False, C_MUTED)
    c.TextAlign = fmTextAlignCenter
    Set AddSeg = c
End Function

Private Function SegLabel(ByVal k As Long) As MSForms.label
    Select Case k
        Case 0: Set SegLabel = seg0
        Case 1: Set SegLabel = seg1
        Case 2: Set SegLabel = seg2
        Case Else: Set SegLabel = seg3
    End Select
End Function

Private Function SegColor(ByVal k As Long) As Long
    Select Case k
        Case 1: SegColor = C_RED
        Case 2: SegColor = C_ORANGE
        Case Else: SegColor = C_BLUE
    End Select
End Function

Private Sub SegLook()
    Dim k As Long, c As MSForms.label
    For k = 0 To 3
        Set c = SegLabel(k)
        SetFont c, "Segoe UI", 9, (k = mFilter)
        c.ForeColor = IIf(k = mFilter, SegColor(k), C_MUTED)
    Next k
    lblBar.Left = SEG_X + mFilter * SEG_W + 12
    lblBar.width = SEG_W - 24
    lblBar.BackColor = SegColor(mFilter)
End Sub

Private Sub SetFilter(ByVal k As Long)
    If k = mFilter Then Exit Sub
    mFilter = k
    mMsg = ""
    FillList 0
End Sub

Private Sub seg0_Click()
    SetFilter 0
End Sub
Private Sub seg1_Click()
    SetFilter 1
End Sub
Private Sub seg2_Click()
    SetFilter 2
End Sub
Private Sub seg3_Click()
    SetFilter 3
End Sub

' ============================================================ Nut

Private Sub lnkAll_Click()
    Dim r As Long
    For r = 0 To lst.ListCount - 1
        mChk(mMap(r)) = True
    Next r
    FillList lst.ListIndex
End Sub

Private Sub lnkNone_Click()
    Dim r As Long
    For r = 0 To lst.ListCount - 1
        mChk(mMap(r)) = False
    Next r
    FillList lst.ListIndex
End Sub

Private Sub btnFix_Click()
    Dim picks As Collection, n As Long, row As Long
    If Not btnFix.Enabled Then Exit Sub
    On Error GoTo Fail
    Set picks = PickedHits(True)
    If picks.Count = 0 Then Exit Sub
    row = lst.ListIndex
    n = SpellFixMany(picks)
    mMsg = U("\u0110\u00E3 s\u1EEDa ") & n & U(" ch\u1ED7. Kh\u00F4ng \u01B0ng \u00FD: b\u1EA5m Ctrl+Z trong v\u0103n b\u1EA3n \u0111\u1EC3 ho\u00E0n t\u00E1c.")
    ResetChecks
    FillList row
    Exit Sub
Fail:
    lblInfo.Caption = U("Kh\u00F4ng s\u1EEDa \u0111\u01B0\u1EE3c: ") & Err.Description
End Sub

Private Sub btnSkip_Click()
    Dim picks As Collection, row As Long
    If Not btnSkip.Enabled Then Exit Sub
    Set picks = PickedHits(False)
    If picks.Count = 0 Then Exit Sub
    row = lst.ListIndex
    SpellIgnoreMany picks
    mMsg = U("\u0110\u00E3 b\u1ECF qua ") & picks.Count & U(" ch\u1ED7.")
    ResetChecks
    FillList row
End Sub

Private Sub btnRescan_Click()
    Dim doc As Document
    If Not GetEditableDocument(doc, U("So\u00E1t ch\u00EDnh t\u1EA3")) Then Exit Sub
    Set mDoc = doc
    Rescan
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' Cho kiem thu: so cho theo nhom, tich het roi dem so cho sua duoc
Public Function SelfTest() As String
    Dim s As String
    s = seg0.Caption & " | " & seg1.Caption & " | " & seg2.Caption & " | " & seg3.Caption
    lnkAll_Click
    s = s & " | " & lblPicked.Caption & " | " & BtnText(btnFix) & " | art=" & mArt
    SetFilter 3
    s = s & " | luuy=" & lst.ListCount & " | " & lblKind.Caption
    SetFilter 1
    lnkAll_Click
    btnFix_Click
    s = s & vbCrLf & "Sua nhom Loi: " & lblInfo.Caption & " | con lai: " & seg0.Caption & " | " & seg1.Caption
    SelfTest = s
End Function

' ============================================================ Tien ich tao o

Private Function AddLbl(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                        ByVal cap As String, ByVal sz As Single, ByVal isBold As Boolean, ByVal color As Long) As MSForms.label
    Dim c As MSForms.label
    If Len(nm) > 0 Then
        Set c = Me.Controls.Add("Forms.Label.1", nm)
    Else
        Set c = Me.Controls.Add("Forms.Label.1")
    End If
    With c
        .Left = x: .Top = y: .width = w: .Height = h
        .Caption = cap
        .BackStyle = fmBackStyleTransparent
        .WordWrap = False
        .ForeColor = color
    End With
    SetFont c, "Segoe UI", sz, isBold
    Set AddLbl = c
End Function

' Nut = nhan chu can giua (duoi) + nhan trong suot phu ca nut (tren, nhan bam chuot); nen nut ve o anh nen.
Private Function AddBtn(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                        ByVal cap As String, ByVal primary As Boolean) As MSForms.label
    Dim cap1 As MSForms.label, hit As MSForms.label
    Set cap1 = AddLbl(nm & "_cap", x, y + (h - 15) / 2, w, 15, cap, 9, True, C_TEXT)
    cap1.TextAlign = fmTextAlignCenter
    cap1.Tag = IIf(primary, "P", "")
    If Not mArt Then
        cap1.Top = y: cap1.Height = h
        cap1.BackStyle = fmBackStyleOpaque
        cap1.BackColor = IIf(primary, C_BLUE, C_WHITE)
        cap1.BorderStyle = fmBorderStyleSingle
    End If
    Set hit = AddLbl(nm, x, y, w, h, "", 1.5, False, C_TEXT)
    hit.Tag = cap1.name
    ButtonLook hit
    Set AddBtn = hit
End Function

Private Function BtnText(ByVal hit As MSForms.label) As String
    BtnText = Me.Controls(hit.Tag).Caption
End Function

Private Sub SetBtnText(ByVal hit As MSForms.label, ByVal s As String)
    Me.Controls(hit.Tag).Caption = s
End Sub

Private Sub ButtonLook(ByVal hit As MSForms.label)
    Dim c As MSForms.label
    Set c = Me.Controls(hit.Tag)
    If c.Tag = "P" Then
        c.ForeColor = IIf(hit.Enabled, C_WHITE, &HF0E0D0)
    Else
        c.ForeColor = IIf(hit.Enabled, C_TEXT, &HBDB5AE)
    End If
End Sub

' Gan phong MOI cho o (MSForms dung chung doi tuong phong giua cac o giong nhau; sua truc tiep lay sang o khac)
Private Sub SetFont(ByVal c As Object, ByVal fname As String, ByVal sz As Single, ByVal isBold As Boolean)
    Dim f As StdFont
    Set f = New StdFont
    f.name = fname
    f.size = PixelSize(sz)
    f.bold = isBold
    Set c.Font = f
End Sub


