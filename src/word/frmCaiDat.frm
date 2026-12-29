Attribute VB_Name = "frmCaiDat"
Attribute VB_Base = "0{DDB72DE1-0638-49FA-8014-50F0DD9788D1}{DD231136-A820-47FF-B448-8B7801A2CFCE}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Hop "Cai dat" giao dien kinh: the don vi ban hanh (danh sach Dung / Sua / Xoa; sua co trang A4 xem truoc),
' Tuy chon the thuc (cua don vi dang dung), Cau hinh (tab Home, xuat / nhap cau hinh, cap nhat).
' Anh nen moi trang ve san o tools/ui/art.html (frmAnh); toa do cac o duoi day PHAI khop voi art.html.
' build.ps1 tao UserForm trong ten frmCaiDat roi nap ma nay; cac o duoc tao khi mo.
Option Explicit

' Mau (BGR)
Private Const C_BLUE As Long = &HD96F1E
Private Const C_TEXT As Long = &H33261F
Private Const C_MUTED As Long = &H85736B
Private Const C_RED As Long = &H2F3AD9
Private Const C_GREEN As Long = &H3F7A1F
Private Const C_GREENBG As Long = &HEAF6E3
Private Const C_SEL As Long = &HFCEBDD
Private Const C_SEP As Long = &HF3EDE9
Private Const C_YELLOW As Long = &HB0F3FF
Private Const C_BAR As Long = &HEDE9E6
Private Const C_WHITE As Long = &HFFFFFF
Private Const C_FALLBG As Long = &HFBF3EE
Private Const PV_FONT As String = "Times New Roman"
Private Const N_OPT As Long = 13
Private Const N_ROWS As Long = 9
Private Const ROW_Y As Single = 184
Private Const ROW_H As Single = 22
' He so phong: toa do trong ma (va art.html) viet theo khung 760 x 500, khi tao o nhan voi UI_S
Private Const UI_S As Single = 1.15
Private Const N_POP As Long = 10          ' so dong toi da cua danh sach xo xuong

Private imgBg As MSForms.Image
Private mArt As Boolean
Private txtSink As MSForms.TextBox   ' o nam ngoai vung nhin thay, giu con tro de o chon khong bi boi xanh

' Khung chung
Private WithEvents cboKhoi As MSForms.ComboBox
Attribute cboKhoi.VB_VarHelpID = -1
Private WithEvents btnTab1 As MSForms.label
Attribute btnTab1.VB_VarHelpID = -1
Private WithEvents btnTab2 As MSForms.label
Attribute btnTab2.VB_VarHelpID = -1
Private WithEvents btnTab3 As MSForms.label
Attribute btnTab3.VB_VarHelpID = -1
Private WithEvents btnClose As MSForms.label
Attribute btnClose.VB_VarHelpID = -1
Private lblStatus As MSForms.label

' Nhom o theo trang: 1 danh sach, 2 tuy chon, 3 cau hinh, 4 sua don vi
Private mPage(1 To 4) As Collection
Private mCur As Collection
Private mPageNow As Long

' Trang 1: danh sach
Private lblCount As MSForms.label
Private WithEvents btnAdd As MSForms.label
Attribute btnAdd.VB_VarHelpID = -1
Private WithEvents btnUse As MSForms.label
Attribute btnUse.VB_VarHelpID = -1
Private WithEvents btnEdit As MSForms.label
Attribute btnEdit.VB_VarHelpID = -1
Private WithEvents btnDel As MSForms.label
Attribute btnDel.VB_VarHelpID = -1
Private mRowSel(1 To N_ROWS) As MSForms.label
Private mRowCol(1 To N_ROWS, 0 To 4) As MSForms.label
Private mRowChip(1 To N_ROWS) As MSForms.label
Private mRowSep(1 To N_ROWS) As MSForms.label
Private WithEvents hit1 As MSForms.label
Attribute hit1.VB_VarHelpID = -1
Private WithEvents hit2 As MSForms.label
Attribute hit2.VB_VarHelpID = -1
Private WithEvents hit3 As MSForms.label
Attribute hit3.VB_VarHelpID = -1
Private WithEvents hit4 As MSForms.label
Attribute hit4.VB_VarHelpID = -1
Private WithEvents hit5 As MSForms.label
Attribute hit5.VB_VarHelpID = -1
Private WithEvents hit6 As MSForms.label
Attribute hit6.VB_VarHelpID = -1
Private WithEvents hit7 As MSForms.label
Attribute hit7.VB_VarHelpID = -1
Private WithEvents hit8 As MSForms.label
Attribute hit8.VB_VarHelpID = -1
Private WithEvents hit9 As MSForms.label
Attribute hit9.VB_VarHelpID = -1
Private mSelRow As Long

' Trang 4: sua don vi
Private WithEvents lnkBack As MSForms.label
Attribute lnkBack.VB_VarHelpID = -1
Private lblEditTitle As MSForms.label
Private WithEvents txtTEN As MSForms.TextBox
Attribute txtTEN.VB_VarHelpID = -1
Private WithEvents txtCAPTREN As MSForms.TextBox
Attribute txtCAPTREN.VB_VarHelpID = -1
Private WithEvents txtCOQUAN As MSForms.TextBox
Attribute txtCOQUAN.VB_VarHelpID = -1
Private WithEvents txtVIETTAT As MSForms.TextBox
Attribute txtVIETTAT.VB_VarHelpID = -1
Private WithEvents txtDIADANH As MSForms.TextBox
Attribute txtDIADANH.VB_VarHelpID = -1
Private WithEvents txtTHAMQUYEN As MSForms.TextBox
Attribute txtTHAMQUYEN.VB_VarHelpID = -1
Private WithEvents txtCHUCVU As MSForms.TextBox
Attribute txtCHUCVU.VB_VarHelpID = -1
Private WithEvents txtHOTEN As MSForms.TextBox
Attribute txtHOTEN.VB_VarHelpID = -1
Private WithEvents btnEdRead As MSForms.label
Attribute btnEdRead.VB_VarHelpID = -1
Private WithEvents btnEdCancel As MSForms.label
Attribute btnEdCancel.VB_VarHelpID = -1
Private WithEvents btnEdSave As MSForms.label
Attribute btnEdSave.VB_VarHelpID = -1
Private pvParent As MSForms.label
Private pvAgency As MSForms.label
Private pvStar As MSForms.label
Private pvRule As MSForms.label
Private pvNumber As MSForms.label
Private pvMotto1 As MSForms.label
Private pvMotto2 As MSForms.label
Private pvDate As MSForms.label
Private pvAuth As MSForms.label
Private pvPos As MSForms.label
Private pvName As MSForms.label

' Trang 2: tuy chon
Private lblOptUnit As MSForms.label
Private mOptKeys As Variant
Private mOptCbo(1 To N_OPT) As MSForms.ComboBox
Private chkOrphan As MSForms.CheckBox
Private cboTenDai As MSForms.ComboBox
Private WithEvents btnOptReset As MSForms.label
Attribute btnOptReset.VB_VarHelpID = -1
Private WithEvents btnOptSave As MSForms.label
Attribute btnOptSave.VB_VarHelpID = -1

' Trang 3: cau hinh
Private WithEvents chkHome As MSForms.CheckBox
Attribute chkHome.VB_VarHelpID = -1
Private WithEvents chkTcvn As MSForms.CheckBox
Attribute chkTcvn.VB_VarHelpID = -1
Private WithEvents cboTone As MSForms.ComboBox
Attribute cboTone.VB_VarHelpID = -1
Private WithEvents btnExport As MSForms.label
Attribute btnExport.VB_VarHelpID = -1
Private WithEvents btnImport As MSForms.label
Attribute btnImport.VB_VarHelpID = -1
Private WithEvents btnUpdate As MSForms.label
Attribute btnUpdate.VB_VarHelpID = -1

Private mBlock As Long
Private mEditIdx As Long          ' don vi dang sua; 0 = them moi
Private mDelArmed As Long         ' da bam Xoa lan 1 cho don vi nay
Private mLoading As Boolean
Private mTitled As Boolean
Private mPvX As Single            ' goc trang A4 xem truoc
Private mPvY As Single

' Danh sach xo xuong kieu moi (thay danh sach cu cua ComboBox)
Private mHits As Collection         ' clsUiHit: nhan tao bang ma can nhan bam chuot
Private mCbos As Collection         ' Array(ComboBox, x, y, w, h) theo toa do goc
Private mPopCatch As MSForms.label  ' lop phu ca form khi dang mo: bam ra ngoai la dong
Private mPopShadow As MSForms.label
Private mPopBg As MSForms.label
Private mPopRow(1 To N_POP) As MSForms.label
Private mPopTxt(1 To N_POP) As MSForms.label
Private mPopMark As MSForms.label
Private mPopFor As Long             ' o chon dang mo (0: dang dong)
Private mPopN As Long

' ============================================================ Dung giao dien

Private Sub UserForm_Initialize()
    Dim b As Long, i As Long
    mLoading = True
    Me.Caption = "TTVB_CaiDat"
    Set mHits = New Collection
    Set mCbos = New Collection
    Me.BackColor = C_FALLBG
    Me.width = Z(760) + (Me.width - Me.InsideWidth)
    Me.Height = Z(500) + (Me.Height - Me.InsideHeight)

    Set imgBg = Me.Controls.Add("Forms.Image.1")
    With imgBg
        .Left = 0: .Top = 0: .width = Z(760): .Height = Z(500)
        .BorderStyle = fmBorderStyleNone
        .PictureSizeMode = fmPictureSizeModeStretch
        .BackStyle = fmBackStyleTransparent
    End With
    mArt = LoadArt(imgBg, "cd_list")
    Set txtSink = Me.Controls.Add("Forms.TextBox.1")
    txtSink.Left = -300: txtSink.Top = -300: txtSink.width = 10: txtSink.Height = 10

    For i = 1 To 4
        Set mPage(i) = New Collection
    Next i
    Set mCur = Nothing

    ' Tieu de, chon khoi, the, nut dong, dong trang thai
    AddLbl 22, 14, 300, 26, U("C\u00E0i \u0111\u1EB7t"), 18, True, C_TEXT
    AddLbl 22, 42, 420, 14, U("Th\u1EC3 th\u1EE9c v\u0103n b\u1EA3n \u00B7 phi\u00EAn b\u1EA3n ") & APP_VERSION, 8.5, False, C_MUTED
    AddLbl 544, 24, 30, 16, U("Kh\u1ED1i"), 9.5, True, C_TEXT
    Set cboKhoi = AddCbo(576, 17, 168, 28)
    For b = BLOCK_DANG To BLOCK_MTTQ
        cboKhoi.AddItem BlockName(b)
    Next b
    Set btnTab1 = AddBtn(26, 70, 126, 26, U("\u0110\u01A1n v\u1ECB ban h\u00E0nh"), False)
    Set btnTab2 = AddBtn(156, 70, 130, 26, U("T\u00F9y ch\u1ECDn th\u1EC3 th\u1EE9c"), False)
    Set btnTab3 = AddBtn(290, 70, 90, 26, U("C\u1EA5u h\u00ECnh"), False)
    Set btnClose = AddBtn(648, 450, 90, 28, U("\u0110\u00F3ng"), True)
    Set lblStatus = AddLbl(22, 457, 610, 16, "", 8.5, False, C_MUTED)

    Set mCur = mPage(1): BuildList
    Set mCur = mPage(4): BuildEdit
    Set mCur = mPage(2): BuildOptions
    Set mCur = mPage(3): BuildConfig
    Set mCur = Nothing
    BuildPopup                          ' tao sau cung de nam tren moi o

    mBlock = UnitBlock()
    cboKhoi.ListIndex = mBlock - 1
    mLoading = False
    LoadBlock
    ShowPage 1

    On Error Resume Next
    Me.StartUpPosition = 0
    Me.Left = Application.Left + (Application.width - Me.width) / 2
    Me.Top = Application.Top + (Application.Height - Me.Height) / 2
    If Me.Left < 0 Then Me.Left = 0
    If Me.Top < 0 Then Me.Top = 0
End Sub

Private Sub UserForm_Activate()
    If mTitled Then Exit Sub
    mTitled = True
    StyleFormWindow Me.Caption, U("C\u00E0i \u0111\u1EB7t - Th\u1EC3 th\u1EE9c v\u0103n b\u1EA3n")
    If mPageNow <> 4 Then FocusOn txtSink
End Sub

Private Sub BuildList()
    Dim i As Long, r As Long, x As Variant, heads As Variant, y As Single, hl As MSForms.label
    Set lblCount = AddLbl(40, 122, 500, 18, "", 11, True, C_TEXT)
    AddLbl 40, 141, 540, 14, U("B\u1EA5m v\u00E0o m\u1ED9t d\u00F2ng \u0111\u1EC3 ch\u1ECDn, b\u1EA5m \u0111\u00FAp \u0111\u1EC3 s\u1EEDa. B\u1EA5m D\u00F9ng \u0111\u1EC3 ch\u1ECDn \u0111\u01A1n v\u1ECB \u0111\u1EE9ng t\u00EAn v\u0103n b\u1EA3n."), 8.5, False, C_MUTED
    Set btnAdd = AddBtn(598, 122, 122, 28, U("+ Th\u00EAm \u0111\u01A1n v\u1ECB"), True)
    heads = Array("#", U("T\u00EAn g\u1ECDi"), U("C\u01A1 quan ban h\u00E0nh"), U("Vi\u1EBFt t\u1EAFt"), U("Ng\u01B0\u1EDDi k\u00FD"))
    x = Array(44, 66, 206, 420, 478)
    For i = 0 To 4
        AddLbl CSng(x(i)), 166, 150, 13, CStr(heads(i)), 8, True, C_MUTED
    Next i
    For r = 1 To N_ROWS
        y = ROW_Y + (r - 1) * ROW_H
        Set mRowSel(r) = AddLbl(38, y, 684, ROW_H, "", 1, False, C_TEXT)
        mRowSel(r).BackColor = C_SEL
        Set mRowCol(r, 0) = AddLbl(44, y + 4, 20, 14, "", 9.5, False, C_TEXT)
        Set mRowCol(r, 1) = AddLbl(66, y + 4, 136, 14, "", 9.5, True, C_TEXT)
        Set mRowCol(r, 2) = AddLbl(206, y + 4, 210, 14, "", 9.5, False, C_TEXT)
        Set mRowCol(r, 3) = AddLbl(420, y + 4, 56, 14, "", 9.5, False, C_TEXT)
        Set mRowCol(r, 4) = AddLbl(478, y + 4, 160, 14, "", 9.5, False, C_TEXT)
        Set mRowChip(r) = AddLbl(642, y + 3, 76, 15, "", 8.5, True, C_GREEN)
        mRowChip(r).BackStyle = fmBackStyleOpaque
        mRowChip(r).BackColor = C_GREENBG
        mRowChip(r).TextAlign = fmTextAlignCenter
        Set mRowSep(r) = AddLbl(38, y + ROW_H - 1, 684, 1, "", 1, False, C_TEXT)
        mRowSep(r).BackStyle = fmBackStyleOpaque: mRowSep(r).BackColor = C_SEP
        Set hl = AddLbl(38, y, 684, ROW_H, "", 1, False, C_TEXT)   ' lop tren cung nhan bam chuot
        Select Case r
            Case 1: Set hit1 = hl
            Case 2: Set hit2 = hl
            Case 3: Set hit3 = hl
            Case 4: Set hit4 = hl
            Case 5: Set hit5 = hl
            Case 6: Set hit6 = hl
            Case 7: Set hit7 = hl
            Case 8: Set hit8 = hl
            Case 9: Set hit9 = hl
        End Select
    Next r
    Set btnUse = AddBtn(40, 400, 70, 28, U("D\u00F9ng"), False)
    Set btnEdit = AddBtn(116, 400, 70, 28, U("S\u1EEDa"), False)
    Set btnDel = AddBtn(192, 400, 150, 28, U("X\u00F3a"), False)
End Sub

Private Sub BuildEdit()
    Dim lb As MSForms.label, i As Long, y As Single
    Set lnkBack = AddLbl(40, 118, 200, 14, ChrW(8592) & U(" Danh s\u00E1ch \u0111\u01A1n v\u1ECB"), 9, False, C_BLUE)
    Set lblEditTitle = AddLbl(40, 132, 400, 20, "", 12.5, True, C_TEXT)
    AddLbl 40, 156, 200, 12, U("C\u01A0 QUAN"), 7.5, True, C_BLUE
    Set txtTEN = AddField(U("T\u00EAn g\u1ECDi (ch\u1EC9 hi\u1EC7n trong danh s\u00E1ch)"), 40, 182, 404)
    Set txtCAPTREN = AddField(U("C\u01A1 quan c\u1EA5p tr\u00EAn (\u0111\u1EC3 tr\u1ED1ng n\u1EBFu kh\u00F4ng c\u00F3)"), 40, 218, 404)
    Set txtCOQUAN = AddField(U("C\u01A1 quan ban h\u00E0nh (xu\u1ED1ng d\u00F2ng: g\u00F5 d\u1EA5u |)"), 40, 254, 404)
    Set txtVIETTAT = AddField(U("Vi\u1EBFt t\u1EAFt"), 40, 290, 140)
    Set txtDIADANH = AddField(U("\u0110\u1ECBa danh (d\u00F2ng ng\u00E0y th\u00E1ng)"), 190, 290, 254)
    AddLbl 40, 314, 200, 12, U("NG\u01AF\u1EDCI K\u00DD"), 7.5, True, C_BLUE
    Set txtTHAMQUYEN = AddField(U("Th\u1EA9m quy\u1EC1n (VD: T/M BAN TH\u01AF\u1EDCNG V\u1EE4; tr\u1ED1ng n\u1EBFu k\u00FD th\u1EB3ng)"), 40, 340, 404)
    Set txtCHUCVU = AddField(U("Ch\u1EE9c v\u1EE5"), 40, 376, 197)
    Set txtHOTEN = AddField(U("H\u1ECD t\u00EAn"), 247, 376, 197)
    Set btnEdRead = AddBtn(40, 408, 150, 24, U("L\u1EA5y t\u1EEB v\u0103n b\u1EA3n \u0111ang m\u1EDF"), False)
    Set btnEdCancel = AddBtn(298, 408, 70, 24, U("H\u1EE7y"), False)
    Set btnEdSave = AddBtn(374, 408, 70, 24, U("L\u01B0u"), True)

    ' Trang A4 xem truoc (to giay trang ve o anh nen: 508,138 - 198 x 280)
    AddLbl 488, 120, 240, 12, U("XEM TR\u01AF\u1EDAC TR\u00CAN V\u0102N B\u1EA2N"), 7.5, True, C_MUTED
    mPvX = 508: mPvY = 138
    If Not mArt Then
        Set lb = AddLbl(mPvX, mPvY, 198, 280, "", 1, False, C_TEXT)
        lb.BackStyle = fmBackStyleOpaque: lb.BackColor = C_WHITE: lb.BorderStyle = fmBorderStyleSingle
    End If
    Set pvParent = AddPv(4, 10, 94, 7, 4.5, False)
    Set pvAgency = AddPv(4, 17, 94, 7, 4.5, True)
    Set pvStar = AddPv(4, 24, 94, 7, 4.5, False)
    Set pvRule = AddLbl(mPvX + 37, mPvY + 26, 24, 0.75, "", 1, False, C_TEXT)
    pvRule.BackStyle = fmBackStyleOpaque: pvRule.BackColor = C_TEXT
    Set pvNumber = AddPv(4, 31, 94, 7, 4.5, False)
    Set pvMotto1 = AddPv(100, 10, 94, 7, 4.5, True)
    Set pvMotto2 = AddPv(100, 17, 94, 7, 4.5, True)
    Set pvDate = AddPv(100, 26, 94, 7, 4.2, False)
    RestyleFont pvDate, True, False
    Set lb = AddPv(8, 62, 182, 9, 6, True)
    lb.Caption = U("T\u00CAN LO\u1EA0I V\u0102N B\u1EA2N")
    Set lb = AddPv(8, 70, 182, 8, 4.8, True)
    lb.Caption = U("Tr\u00EDch y\u1EBFu n\u1ED9i dung v\u0103n b\u1EA3n")
    For i = 0 To 9
        y = mPvY + 88 + i * 8
        Set lb = AddLbl(mPvX + IIf(i Mod 5 = 0, 18, 10), y, IIf(i Mod 5 = 4, 104, 178 - IIf(i Mod 5 = 0, 8, 0)), 3, "", 1, False, C_TEXT)
        lb.BackStyle = fmBackStyleOpaque: lb.BackColor = C_BAR
    Next i
    Set lb = AddPv(6, 176, 80, 7, 4.5, True)
    lb.Caption = U("N\u01A1i nh\u1EADn:"): lb.TextAlign = fmTextAlignLeft: RestyleFont lb, True, False
    Set lb = AddPv(6, 183, 80, 14, 4, False)
    lb.Caption = U("- Nh\u01B0 tr\u00EAn;") & vbLf & U("- L\u01B0u: VT."): lb.TextAlign = fmTextAlignLeft
    Set pvAuth = AddPv(100, 176, 94, 7, 4.5, True)
    Set pvPos = AddPv(100, 183, 94, 7, 4.5, True)
    Set pvName = AddPv(100, 210, 94, 7, 4.5, True)
    Set lb = AddLbl(474, 424, 264, 12, U("Ph\u1EA7n t\u00F4 v\u00E0ng l\u00E0 n\u1ED9i dung \u0111ang nh\u1EADp."), 7.5, False, C_MUTED)
    lb.TextAlign = fmTextAlignCenter
End Sub

Private Sub BuildOptions()
    Dim i As Long, x As Single, y As Single, names As Variant
    mOptKeys = Array("OPT_BODY", "OPT_TITLE", "OPT_EXTRACT", "OPT_VV", "OPT_MOTTO", "OPT_AGENCY", _
                     "OPT_MTOP", "OPT_MBOTTOM", "OPT_MLEFT", "OPT_MRIGHT", "OPT_INDENT", "OPT_LINE", "OPT_SPACE")
    names = Array(U("C\u1EE1 ch\u1EEF n\u1ED9i dung"), U("C\u1EE1 ch\u1EEF t\u00EAn lo\u1EA1i"), U("C\u1EE1 ch\u1EEF tr\u00EDch y\u1EBFu"), U("C\u1EE1 tr\u00EDch y\u1EBFu V/v"), U("C\u1EE1 Qu\u1ED1c hi\u1EC7u"), U("C\u1EE1 t\u00EAn c\u01A1 quan"), _
                  U("L\u1EC1 tr\u00EAn"), U("L\u1EC1 d\u01B0\u1EDBi"), U("L\u1EC1 tr\u00E1i"), U("L\u1EC1 ph\u1EA3i"), U("L\u00F9i \u0111\u1EA7u d\u00F2ng"), U("Gi\u00E3n d\u00F2ng"), U("Gi\u00E3n \u0111o\u1EA1n"))
    Set lblOptUnit = AddLbl(40, 122, 680, 18, "", 11, True, C_TEXT)
    AddLbl 40, 141, 680, 14, U("Ch\u1EC9 ch\u1ECDn \u0111\u01B0\u1EE3c trong kho\u1EA3ng quy \u0111\u1ECBnh cho ph\u00E9p; ""M\u1EB7c \u0111\u1ECBnh"" l\u00E0 th\u00F4ng s\u1ED1 chu\u1EA9n c\u1EE7a kh\u1ED1i."), 8.5, False, C_MUTED
    AddLbl 40, 162, 200, 12, U("C\u1EE0 CH\u1EEE"), 7.5, True, C_BLUE
    AddLbl 400, 162, 200, 12, U("TRANG, \u0110O\u1EA0N"), 7.5, True, C_BLUE
    For i = 1 To N_OPT
        If i <= 6 Then
            x = 40: y = 177 + (i - 1) * 26
        Else
            x = 400: y = 177 + (i - 7) * 26
        End If
        AddLbl x, y + 4, 126, 15, CStr(names(i - 1)), 9.5, False, C_TEXT
        Set mOptCbo(i) = AddCbo(x + 130, y, 196, 22)
    Next i
    AddLbl 40, 177 + 6 * 26 + 4, 126, 15, U("T\u00EAn c\u01A1 quan d\u00E0i"), 9.5, False, C_TEXT
    Set cboTenDai = AddCbo(170, 177 + 6 * 26, 196, 22)
    cboTenDai.AddItem U("H\u1EA1 c\u1EE1 ch\u1EEF (khuy\u00EAn d\u00F9ng)")
    cboTenDai.AddItem U("L\u1EA5n l\u1EC1 tr\u00E1i (gi\u1EEF c\u1EE1 ch\u1EEF)")
    Set chkOrphan = AddChk(40, 366, 400, U("Gom ch\u1EEF l\u1EBB cu\u1ED1i \u0111o\u1EA1n (co nh\u1EB9 kho\u1EA3ng c\u00E1ch ch\u1EEF)"))
    Set btnOptReset = AddBtn(40, 400, 110, 28, U("V\u1EC1 m\u1EB7c \u0111\u1ECBnh"), False)
    Set btnOptSave = AddBtn(156, 400, 110, 28, U("L\u01B0u t\u00F9y ch\u1ECDn"), True)
End Sub

Private Sub BuildConfig()
    Dim lb As MSForms.label
    ' cot trai: giao dien, sao luu, phien ban; cot phai: chu viet
    AddLbl 40, 124, 300, 12, U("GIAO DI\u1EC6N"), 7.5, True, C_BLUE
    Set chkHome = AddChk(40, 140, 330, U("Hi\u1EC7n nh\u00F3m n\u00FAt TH\u1EC2 TH\u1EE8C V\u0102N B\u1EA2N \u1EDF tab Home"))
    Set lb = AddLbl(58, 160, 312, 26, U("B\u1ECF t\u00EDch n\u1EBFu mu\u1ED1n tab Home g\u1ECDn h\u01A1n; c\u00E1c n\u00FAt v\u1EABn c\u00F3 \u1EDF tab TH\u1EC2 TH\u1EE8C V\u0102N B\u1EA2N."), 7.5, False, C_MUTED)
    lb.WordWrap = True
    AddLbl 40, 200, 300, 12, U("SAO L\u01AFU, CHUY\u1EC2N SANG M\u00C1Y KH\u00C1C"), 7.5, True, C_BLUE
    Set lb = AddLbl(40, 216, 330, 40, U("Xu\u1EA5t danh s\u00E1ch \u0111\u01A1n v\u1ECB v\u00E0 t\u00F9y ch\u1ECDn ra t\u1EC7p \u0111\u1EC3 c\u1EA5t gi\u1EEF ho\u1EB7c ch\u00E9p sang m\u00E1y kh\u00E1c; m\u00E1y kia b\u1EA5m Nh\u1EADp c\u1EA5u h\u00ECnh \u0111\u1EC3 d\u00F9ng ngay."), 9, False, C_TEXT)
    lb.WordWrap = True
    Set btnExport = AddBtn(40, 262, 120, 28, U("Xu\u1EA5t c\u1EA5u h\u00ECnh..."), False)
    Set btnImport = AddBtn(168, 262, 120, 28, U("Nh\u1EADp c\u1EA5u h\u00ECnh..."), False)
    AddLbl 40, 310, 300, 12, U("PHI\u00CAN B\u1EA2N"), 7.5, True, C_BLUE
    AddLbl 40, 326, 330, 14, U("\u0110ang d\u00F9ng phi\u00EAn b\u1EA3n ") & APP_VERSION & ".", 9, False, C_TEXT
    Set btnUpdate = AddBtn(40, 344, 130, 28, U("C\u1EADp nh\u1EADt b\u1EA3n m\u1EDBi"), False)
    AddLbl 400, 124, 300, 12, U("CH\u1EEE VI\u1EBET (\u00C1P D\u1EE4NG KHI B\u1EA4M CHU\u1EA8N H\u00D3A)"), 7.5, True, C_BLUE
    Set chkTcvn = AddChk(400, 140, 320, U("\u0110\u1ED5i ch\u1EEF TCVN3 (.VnTime) sang Unicode"))
    Set lb = AddLbl(418, 160, 302, 26, U("V\u0103n b\u1EA3n c\u0169 g\u00F5 ph\u00F4ng .VnTime, .VnTimeH: t\u1EF1 \u0111\u1ED5i sang ch\u1EEF Unicode, ph\u00F4ng Times New Roman."), 7.5, False, C_MUTED)
    lb.WordWrap = True
    AddLbl 400, 200, 300, 14, U("Ki\u1EC3u \u0111\u1EB7t d\u1EA5u thanh"), 9, True, C_TEXT
    Set cboTone = AddCbo(400, 216, 220, 22)
    cboTone.AddItem U("Gi\u1EEF nguy\u00EAn nh\u01B0 v\u0103n b\u1EA3n")
    cboTone.AddItem U("Ki\u1EC3u c\u0169: h\u00F2a, kh\u1ECFe, th\u1EE7y")
    cboTone.AddItem U("Ki\u1EC3u m\u1EDBi: ho\u00E0, kho\u1EBB, thu\u1EF7")
    Set lb = AddLbl(400, 244, 320, 40, U("Ch\u1EC9 \u0111\u1ED5i v\u1EA7n oa, oe, uy \u1EDF cu\u1ED1i t\u1EEB; kh\u00F4ng \u0111\u1EE5ng c\u00E1c t\u1EEB nh\u01B0 ho\u00E0n, qu\u00FD. V\u0103n b\u1EA3n h\u00E0nh ch\u00EDnh hay d\u00F9ng ki\u1EC3u c\u0169."), 7.5, False, C_MUTED)
    lb.WordWrap = True
End Sub

' ============================================================ Trang

Private Sub ShowPage(ByVal n As Long)
    Dim i As Long, c As Variant, art As String
    ClosePop
    For i = 1 To 4
        For Each c In mPage(i)
            c.Visible = (i = n)
        Next c
    Next i
    mPageNow = n
    Select Case n
        Case 1: art = "cd_list"
        Case 2: art = "cd_opt"
        Case 3: art = "cd_cfg"
        Case 4: art = "cd_edit"
    End Select
    If mArt Then LoadArt imgBg, art
    BtnColor btnTab1, IIf(n = 1 Or n = 4, C_BLUE, C_MUTED)
    BtnColor btnTab2, IIf(n = 2, C_BLUE, C_MUTED)
    BtnColor btnTab3, IIf(n = 3, C_BLUE, C_MUTED)
    If n = 1 Then RefreshRows
    If n = 2 Then LoadOptions
    If n = 3 Then LoadConfigPage
    If n <> 4 Then FocusOn txtSink
End Sub

Private Sub btnTab1_Click()
    ShowPage 1
    SetStatus "", False
End Sub

Private Sub btnTab2_Click()
    ShowPage 2
    SetStatus "", False
End Sub

Private Sub btnTab3_Click()
    ShowPage 3
    SetStatus "", False
End Sub

Private Sub cboKhoi_Change()
    If mLoading Or cboKhoi.ListIndex < 0 Then Exit Sub
    mBlock = cboKhoi.ListIndex + 1
    mSelRow = 0
    LoadBlock
    If mPageNow = 4 Then ShowPage 1
    If mPageNow = 2 Then LoadOptions
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub SetStatus(ByVal s As String, ByVal isError As Boolean)
    If Len(s) = 0 Then
        lblStatus.ForeColor = C_MUTED
        lblStatus.Caption = U("\u0110\u01A1n v\u1ECB \u0111ang d\u00F9ng l\u00E0 c\u01A1 quan \u0111\u1EE9ng t\u00EAn khi t\u1EA1o m\u1EABu v\u00E0 Chu\u1EA9n h\u00F3a.")
    Else
        lblStatus.ForeColor = IIf(isError, C_RED, C_GREEN)
        lblStatus.Caption = s
    End If
End Sub

' ============================================================ Trang 1: danh sach

Private Sub LoadBlock()
    Dim n As Long
    n = UnitCount(mBlock)
    If mSelRow < 1 Or mSelRow > n Then mSelRow = CurrentUnit(mBlock)
    lblCount.Caption = BlockName(mBlock) & ": " & n & U(" \u0111\u01A1n v\u1ECB (t\u1ED1i \u0111a ") & MAX_UNITS & ")"
    DisarmDelete
    If mPageNow = 1 Or mPageNow = 0 Then RefreshRows
    SetStatus "", False
End Sub

Private Sub RefreshRows()
    Dim r As Long, n As Long, cur As Long, signer As String, k As Long
    n = UnitCount(mBlock)
    cur = CurrentUnit(mBlock)
    For r = 1 To N_ROWS
        For k = 0 To 4
            mRowCol(r, k).Visible = (r <= n)
        Next k
        mRowSep(r).Visible = (r <= n)
        mRowSel(r).Visible = (r <= n)
        mRowSel(r).BackStyle = IIf(r = mSelRow, fmBackStyleOpaque, fmBackStyleTransparent)
        mRowChip(r).Visible = (r <= n And r = cur)
        HitLabel(r).Visible = (r <= n)
        If r <= n Then
            mRowCol(r, 0).Caption = CStr(r)
            mRowCol(r, 1).Caption = Fit(UnitLabel(mBlock, r), 22)
            mRowCol(r, 2).Caption = Fit(Replace(GetUnitAt(mBlock, r, "COQUAN"), "|", " "), 30)
            mRowCol(r, 3).Caption = Fit(GetUnitAt(mBlock, r, "VIETTAT"), 8)
            signer = Trim$(Replace(GetUnitAt(mBlock, r, "CHUCVU"), "|", " "))
            If Len(GetUnitAt(mBlock, r, "HOTEN")) > 0 Then
                If Len(signer) > 0 Then signer = signer & U(" \u00B7 ")
                signer = signer & GetUnitAt(mBlock, r, "HOTEN")
            End If
            mRowCol(r, 4).Caption = Fit(signer, 26)
            mRowChip(r).Caption = ChrW(10003) & U(" \u0110ang d\u00F9ng")
        End If
    Next r
    btnUse.Enabled = (mSelRow >= 1)
    btnEdit.Enabled = (mSelRow >= 1)
    btnDel.Enabled = (mSelRow >= 1 And n > 1)
    btnAdd.Enabled = (n < MAX_UNITS)
    ButtonLook btnUse: ButtonLook btnEdit: ButtonLook btnDel: ButtonLook btnAdd
End Sub

' Cat chu dai cho vua cot, them dau "?"
Private Function Fit(ByVal s As String, ByVal n As Long) As String
    If Len(s) > n Then Fit = Left$(s, n - 1) & ChrW(8230) Else Fit = s
End Function

Private Function HitLabel(ByVal r As Long) As MSForms.label
    Select Case r
        Case 1: Set HitLabel = hit1
        Case 2: Set HitLabel = hit2
        Case 3: Set HitLabel = hit3
        Case 4: Set HitLabel = hit4
        Case 5: Set HitLabel = hit5
        Case 6: Set HitLabel = hit6
        Case 7: Set HitLabel = hit7
        Case 8: Set HitLabel = hit8
        Case 9: Set HitLabel = hit9
    End Select
End Function

Private Sub RowClick(ByVal r As Long)
    If r > UnitCount(mBlock) Then Exit Sub
    mSelRow = r
    DisarmDelete
    RefreshRows
    SetStatus "", False
End Sub

Private Sub RowDbl(ByVal r As Long)
    If r > UnitCount(mBlock) Then Exit Sub
    mSelRow = r
    OpenEditor r
End Sub

Private Sub hit1_Click()
    RowClick 1
End Sub

Private Sub hit2_Click()
    RowClick 2
End Sub

Private Sub hit3_Click()
    RowClick 3
End Sub

Private Sub hit4_Click()
    RowClick 4
End Sub

Private Sub hit5_Click()
    RowClick 5
End Sub

Private Sub hit6_Click()
    RowClick 6
End Sub

Private Sub hit7_Click()
    RowClick 7
End Sub

Private Sub hit8_Click()
    RowClick 8
End Sub

Private Sub hit9_Click()
    RowClick 9
End Sub

Private Sub hit1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    RowDbl 1
End Sub

Private Sub hit2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    RowDbl 2
End Sub

Private Sub hit3_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    RowDbl 3
End Sub

Private Sub hit4_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    RowDbl 4
End Sub

Private Sub hit5_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    RowDbl 5
End Sub

Private Sub hit6_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    RowDbl 6
End Sub

Private Sub hit7_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    RowDbl 7
End Sub

Private Sub hit8_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    RowDbl 8
End Sub

Private Sub hit9_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    RowDbl 9
End Sub

Private Sub btnUse_Click()
    If mSelRow < 1 Then Exit Sub
    SetCurrentUnit mBlock, mSelRow
    InvalidateRibbon
    RefreshRows
    SetStatus U("\u0110\u00E3 ch\u1ECDn """) & UnitLabel(mBlock, mSelRow) & U(""" l\u00E0m \u0111\u01A1n v\u1ECB \u0111\u1EE9ng t\u00EAn v\u0103n b\u1EA3n."), False
End Sub

Private Sub btnEdit_Click()
    If mSelRow < 1 Then Exit Sub
    OpenEditor mSelRow
End Sub

Private Sub btnAdd_Click()
    If UnitCount(mBlock) >= MAX_UNITS Then Exit Sub
    OpenEditor 0
End Sub

' Xoa: bam hai lan (lan dau nut doi thanh "Bam lan nua de xoa")
Private Sub btnDel_Click()
    Dim nm As String
    If mSelRow < 1 Or UnitCount(mBlock) <= 1 Then Exit Sub
    If mDelArmed <> mSelRow Then
        mDelArmed = mSelRow
        SetBtnText btnDel, U("B\u1EA5m l\u1EA7n n\u1EEFa \u0111\u1EC3 x\u00F3a")
        BtnColor btnDel, C_RED
        SetStatus U("X\u00F3a """) & UnitLabel(mBlock, mSelRow) & U("""? B\u1EA5m n\u00FAt X\u00F3a l\u1EA7n n\u1EEFa \u0111\u1EC3 x\u00E1c nh\u1EADn."), True
        Exit Sub
    End If
    nm = UnitLabel(mBlock, mSelRow)
    DeleteUnitAt mBlock, mSelRow
    InvalidateRibbon
    mSelRow = 0
    LoadBlock
    RefreshRows
    SetStatus U("\u0110\u00E3 x\u00F3a """) & nm & """.", False
End Sub

Private Sub DisarmDelete()
    mDelArmed = 0
    If btnDel Is Nothing Then Exit Sub
    SetBtnText btnDel, U("X\u00F3a")
    ButtonLook btnDel
End Sub

' ============================================================ Trang 4: sua don vi

Private Sub OpenEditor(ByVal idx As Long)
    Dim src As Long
    mEditIdx = idx
    src = IIf(idx = 0, CurrentUnit(mBlock), idx)
    mLoading = True
    txtTEN.text = IIf(idx = 0, U("\u0110\u01A1n v\u1ECB m\u1EDBi"), GetUnitAt(mBlock, src, "TEN"))
    txtCAPTREN.text = GetUnitAt(mBlock, src, "CAPTREN")
    txtCOQUAN.text = GetUnitAt(mBlock, src, "COQUAN")
    txtVIETTAT.text = GetUnitAt(mBlock, src, "VIETTAT")
    txtDIADANH.text = GetUnitAt(mBlock, src, "DIADANH")
    txtTHAMQUYEN.text = GetUnitAt(mBlock, src, "THAMQUYEN")
    txtCHUCVU.text = GetUnitAt(mBlock, src, "CHUCVU")
    txtHOTEN.text = GetUnitAt(mBlock, src, "HOTEN")
    mLoading = False
    If idx = 0 Then
        lblEditTitle.Caption = U("Th\u00EAm \u0111\u01A1n v\u1ECB \u00B7 kh\u1ED1i ") & BlockName(mBlock)
    Else
        lblEditTitle.Caption = U("S\u1EEDa \u0111\u01A1n v\u1ECB \u00B7 kh\u1ED1i ") & BlockName(mBlock)
    End If
    ShowPage 4
    UpdatePreview
    If idx = 0 Then
        SetStatus U("\u0110\u00E3 ch\u00E9p s\u1EB5n th\u00F4ng tin \u0111\u01A1n v\u1ECB \u0111ang d\u00F9ng; s\u1EEDa l\u1EA1i r\u1ED3i b\u1EA5m L\u01B0u."), False
    Else
        SetStatus "", False
    End If
    FocusOn txtTEN
End Sub

Private Sub lnkBack_Click()
    ShowPage 1
    SetStatus "", False
End Sub

Private Sub btnEdCancel_Click()
    ShowPage 1
    SetStatus "", False
End Sub

Private Sub btnEdSave_Click()
    Dim idx As Long
    If Len(Trim$(txtCOQUAN.text)) = 0 Then
        SetStatus U("Ch\u01B0a nh\u1EADp t\u00EAn c\u01A1 quan ban h\u00E0nh."), True
        FocusOn txtCOQUAN
        Exit Sub
    End If
    idx = mEditIdx
    If idx = 0 Then
        idx = AddUnit(mBlock)
        If idx = 0 Then
            SetStatus U("M\u1ED7i kh\u1ED1i c\u00F3 t\u1ED1i \u0111a ") & MAX_UNITS & U(" \u0111\u01A1n v\u1ECB."), True
            Exit Sub
        End If
    End If
    SetUnitAt mBlock, idx, "TEN", Trim$(txtTEN.text)
    SetUnitAt mBlock, idx, "CAPTREN", UCase$(Trim$(txtCAPTREN.text))
    SetUnitAt mBlock, idx, "COQUAN", UCase$(Trim$(txtCOQUAN.text))
    SetUnitAt mBlock, idx, "VIETTAT", Trim$(txtVIETTAT.text)
    SetUnitAt mBlock, idx, "DIADANH", Trim$(txtDIADANH.text)
    SetUnitAt mBlock, idx, "THAMQUYEN", UCase$(Trim$(txtTHAMQUYEN.text))
    SetUnitAt mBlock, idx, "CHUCVU", UCase$(Trim$(txtCHUCVU.text))
    SetUnitAt mBlock, idx, "HOTEN", Trim$(txtHOTEN.text)
    InvalidateRibbon
    mSelRow = idx
    LoadBlock
    ShowPage 1
    SetStatus U("\u0110\u00E3 l\u01B0u """) & UnitLabel(mBlock, idx) & """.", False
End Sub

Private Sub btnEdRead_Click()
    Dim info As Object, blk As Long, emsg As String
    If Documents.Count = 0 Then
        SetStatus U("Ch\u01B0a c\u00F3 v\u0103n b\u1EA3n n\u00E0o \u0111ang m\u1EDF."), True
        Exit Sub
    End If
    On Error GoTo Fail
    emsg = ReadUnitInfo(ActiveDocument, blk, info)
    If Len(emsg) > 0 Then
        SetStatus Replace(emsg, vbCrLf, " "), True
        Exit Sub
    End If
    mLoading = True
    If info.Exists("CAPTREN") Then txtCAPTREN.text = info("CAPTREN")
    If info.Exists("COQUAN") Then txtCOQUAN.text = info("COQUAN")
    If info.Exists("VIETTAT") Then txtVIETTAT.text = info("VIETTAT")
    If info.Exists("DIADANH") Then txtDIADANH.text = info("DIADANH")
    If info.Exists("THAMQUYEN") Then txtTHAMQUYEN.text = info("THAMQUYEN")
    If info.Exists("CHUCVU") Then txtCHUCVU.text = info("CHUCVU")
    If info.Exists("HOTEN") Then txtHOTEN.text = info("HOTEN")
    mLoading = False
    UpdatePreview
    If blk = mBlock Then
        SetStatus U("\u0110\u00E3 l\u1EA5y th\u00F4ng tin t\u1EEB v\u0103n b\u1EA3n \u0111ang m\u1EDF. Ki\u1EC3m tra l\u1EA1i r\u1ED3i b\u1EA5m L\u01B0u."), False
    Else
        SetStatus U("V\u0103n b\u1EA3n \u0111ang m\u1EDF thu\u1ED9c kh\u1ED1i ") & BlockName(blk) & U(", kh\u00E1c kh\u1ED1i \u0111ang s\u1EEDa; ki\u1EC3m tra k\u1EF9."), True
    End If
    Exit Sub
Fail:
    mLoading = False
    SetStatus U("Kh\u00F4ng \u0111\u1ECDc \u0111\u01B0\u1EE3c v\u0103n b\u1EA3n \u0111ang m\u1EDF: ") & Err.Description, True
End Sub

Private Sub txtTEN_Change()
    UpdatePreview
End Sub

Private Sub txtCAPTREN_Change()
    UpdatePreview
End Sub

Private Sub txtCOQUAN_Change()
    UpdatePreview
End Sub

Private Sub txtVIETTAT_Change()
    UpdatePreview
End Sub

Private Sub txtDIADANH_Change()
    UpdatePreview
End Sub

Private Sub txtTHAMQUYEN_Change()
    UpdatePreview
End Sub

Private Sub txtCHUCVU_Change()
    UpdatePreview
End Sub

Private Sub txtHOTEN_Change()
    UpdatePreview
End Sub

Private Sub FocusOn(ByVal c As Object)
    On Error Resume Next             ' form chua hien (kiem thu) thi khong dat con tro duoc
    c.SetFocus
End Sub

' Ve lai trang A4 nho theo khoi va noi dung dang nhap (phan nhap to vang)
Private Sub UpdatePreview()
    Dim party As Boolean, vt As String, place As String, y As Single
    If mLoading Then Exit Sub
    party = IsPartyBlock(mBlock)
    vt = Trim$(txtVIETTAT.text)
    place = Trim$(txtDIADANH.text)
    SetPv pvParent, UCase$(Replace(Trim$(txtCAPTREN.text), "|", vbLf)), True
    pvAgency.Top = pvParent.Top + IIf(Len(pvParent.Caption) > 0, pvParent.Height, 0)
    SetPv pvAgency, UCase$(Replace(Trim$(txtCOQUAN.text), "|", vbLf)), True
    y = pvAgency.Top + pvAgency.Height
    pvStar.Top = y
    pvStar.Caption = IIf(party, "*", "")
    pvRule.Visible = (Not party) And (mPageNow = 4)
    pvRule.Top = y + Z(1)
    pvNumber.Top = y + Z(IIf(party, 7, 5))
    If party Then
        pvNumber.Caption = U("S\u1ED1    -CV/") & IIf(Len(vt) > 0, vt, "...")
        pvMotto1.Caption = U("\u0110\u1EA2NG C\u1ED8NG S\u1EA2N VI\u1EC6T NAM")
        RestyleFont pvMotto1, pvMotto1.Font.Italic, True
        pvMotto2.Caption = ""
        RestyleFont pvMotto2, pvMotto2.Font.Italic, False
        pvDate.Top = Z(mPvY + 18)
    Else
        pvNumber.Caption = U("S\u1ED1:    /UBND-") & IIf(Len(vt) > 0, vt, "...")
        pvMotto1.Caption = U("C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM")
        RestyleFont pvMotto1, pvMotto1.Font.Italic, False
        pvMotto2.Caption = U("\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc")
        RestyleFont pvMotto2, pvMotto2.Font.Italic, True
        pvDate.Top = Z(mPvY + 31)
    End If
    SetPv pvDate, IIf(Len(place) > 0, place, "...") & U(", ng\u00E0y ... th\u00E1ng ... n\u0103m ") & Year(Date), Len(place) > 0
    SetPv pvAuth, UCase$(Replace(Trim$(txtTHAMQUYEN.text), "|", vbLf)), True
    pvPos.Top = pvAuth.Top + IIf(Len(pvAuth.Caption) > 0, pvAuth.Height, 0)
    SetPv pvPos, UCase$(Replace(Trim$(txtCHUCVU.text), "|", vbLf)), True
    SetPv pvName, Trim$(txtHOTEN.text), True
End Sub

Private Sub SetPv(ByVal lb As MSForms.label, ByVal s As String, ByVal mark As Boolean)
    Dim lines As Long
    lb.Caption = s
    lines = 1 + Len(s) - Len(Replace(s, vbLf, ""))
    If lb Is pvAgency Or lb Is pvParent Or lb Is pvAuth Or lb Is pvPos Then lb.Height = Z(7 * lines)
    lb.BackStyle = IIf(mark And Len(s) > 0, fmBackStyleOpaque, fmBackStyleTransparent)
    lb.BackColor = C_YELLOW
End Sub

' ============================================================ Trang 2: tuy chon

Private Sub LoadOptions()
    Dim i As Long, lst As Variant, v As String, k As Long, party As Boolean
    party = IsPartyBlock(mBlock)
    lblOptUnit.Caption = U("T\u00F9y ch\u1ECDn c\u1EE7a ") & UnitLabel(mBlock, CurrentUnit(mBlock)) & U(" (kh\u1ED1i ") & BlockName(mBlock) & ")"
    For i = 1 To N_OPT
        With mOptCbo(i)
            .Clear
            .AddItem U("M\u1EB7c \u0111\u1ECBnh (") & OptionText(mOptKeys(i - 1), OptionDefault(mBlock, mOptKeys(i - 1))) & ")"
            lst = OptionChoices(mOptKeys(i - 1), party)
            v = OptionValue(mBlock, mOptKeys(i - 1))
            .ListIndex = 0
            If UBound(lst) >= 0 Then
                For k = 0 To UBound(lst)
                    .AddItem OptionText(mOptKeys(i - 1), CStr(lst(k)))
                    If CStr(lst(k)) = v Then .ListIndex = k + 1
                Next k
                .Enabled = True
            Else
                .Enabled = False
            End If
        End With
    Next i
    chkOrphan.value = (GetUnit(mBlock, "OPT_ORPHAN") <> "0")
    cboTenDai.ListIndex = GetLongNameMode()
End Sub

Private Sub btnOptSave_Click()
    Dim i As Long, lst As Variant
    For i = 1 To N_OPT
        If mOptCbo(i).Enabled Then
            If mOptCbo(i).ListIndex <= 0 Then
                SetUnit mBlock, mOptKeys(i - 1), ""
            Else
                lst = OptionChoices(mOptKeys(i - 1), IsPartyBlock(mBlock))
                SetUnit mBlock, mOptKeys(i - 1), CStr(lst(mOptCbo(i).ListIndex - 1))
            End If
        End If
    Next i
    SetUnit mBlock, "OPT_ORPHAN", IIf(chkOrphan.value, "", "0")
    If cboTenDai.ListIndex >= 0 Then SetLongNameMode cboTenDai.ListIndex
    InvalidateRibbon
    SetStatus U("\u0110\u00E3 l\u01B0u t\u00F9y ch\u1ECDn cho ") & UnitLabel(mBlock, CurrentUnit(mBlock)) & ".", False
End Sub

Private Sub btnOptReset_Click()
    ResetUnitOptions mBlock
    InvalidateRibbon
    LoadOptions
    SetStatus U("\u0110\u00E3 tr\u1EA3 t\u00F9y ch\u1ECDn v\u1EC1 m\u1EB7c \u0111\u1ECBnh c\u1EE7a kh\u1ED1i."), False
End Sub

' ============================================================ Trang 3: cau hinh

Private Sub LoadConfigPage()
    Dim was As Boolean
    was = mLoading
    mLoading = True
    chkHome.value = GetShowOnHome()
    chkTcvn.value = GetConvertTcvn3()
    cboTone.ListIndex = GetToneStyle()
    mLoading = was
End Sub

Private Sub chkTcvn_Click()
    If mLoading Then Exit Sub
    SetConvertTcvn3 chkTcvn.value
    SetStatus IIf(chkTcvn.value, U("Chu\u1EA9n h\u00F3a s\u1EBD t\u1EF1 \u0111\u1ED5i ch\u1EEF TCVN3 sang Unicode."), U("Chu\u1EA9n h\u00F3a gi\u1EEF nguy\u00EAn ch\u1EEF TCVN3.")), False
End Sub

Private Sub cboTone_Change()
    If mLoading Or cboTone.ListIndex < 0 Then Exit Sub
    SetToneStyle cboTone.ListIndex
    SetStatus U("\u0110\u00E3 l\u01B0u ki\u1EC3u \u0111\u1EB7t d\u1EA5u: ") & cboTone.text & ".", False
End Sub

Private Sub chkHome_Click()
    SetShowOnHome chkHome.value
    InvalidateRibbon
End Sub

Private Sub btnExport_Click()
    Dim fd As Object, path As String, n As Long
    On Error GoTo Fail
    Set fd = Application.FileDialog(msoFileDialogSaveAs)
    fd.title = U("Xu\u1EA5t c\u1EA5u h\u00ECnh")
    fd.InitialFileName = Options.DefaultFilePath(wdDocumentsPath) & "\CauHinh_TheThucVanBan.txt"
    If fd.show <> -1 Then Exit Sub
    path = fd.SelectedItems(1)
    ' hop Luu cua Word co the tu gan duoi van ban (.docx, .doc...): bo di, dung .txt
    If InStrRev(path, ".") > InStrRev(path, "\") Then
        If LCase$(Mid$(path, InStrRev(path, "."))) <> ".txt" Then path = Left$(path, InStrRev(path, ".") - 1)
    End If
    If LCase$(Right$(path, 4)) <> ".txt" Then path = path & ".txt"
    n = ExportConfig(path)
    SetStatus U("\u0110\u00E3 xu\u1EA5t ") & n & U(" m\u1EE5c ra t\u1EC7p ") & path, False
    Exit Sub
Fail:
    SetStatus U("Kh\u00F4ng xu\u1EA5t \u0111\u01B0\u1EE3c: ") & Err.Description, True
End Sub

Private Sub btnImport_Click()
    Dim fd As Object, n As Long
    On Error GoTo Fail
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.title = U("Nh\u1EADp c\u1EA5u h\u00ECnh")
    fd.AllowMultiSelect = False
    fd.Filters.Clear
    fd.Filters.Add U("C\u1EA5u h\u00ECnh"), "*.txt"
    If fd.show <> -1 Then Exit Sub
    n = ImportConfig(fd.SelectedItems(1))
    If n < 0 Then
        SetStatus U("T\u1EC7p n\u00E0y kh\u00F4ng ph\u1EA3i t\u1EC7p c\u1EA5u h\u00ECnh c\u1EE7a add-in."), True
        Exit Sub
    End If
    InvalidateRibbon
    mSelRow = 0
    LoadBlock
    SetStatus U("\u0110\u00E3 nh\u1EADp ") & n & U(" m\u1EE5c c\u1EA5u h\u00ECnh; danh s\u00E1ch \u0111\u01A1n v\u1ECB v\u00E0 t\u00F9y ch\u1ECDn \u0111\u00E3 c\u1EADp nh\u1EADt."), False
    Exit Sub
Fail:
    SetStatus U("Kh\u00F4ng nh\u1EADp \u0111\u01B0\u1EE3c: ") & Err.Description, True
End Sub

Private Sub btnUpdate_Click()
    ShowUpdateGuide
End Sub

' ============================================================ Kiem thu

' Cho xem thu giao dien: 1 danh sach, 2 tuy chon, 3 cau hinh, 4 sua don vi 1
Public Sub DemoPage(ByVal n As Long)
    If n = 5 Then
        ShowPage 1: OpenPop 1                   ' danh sach Khoi dang mo
    ElseIf n = 6 Then
        ShowPage 2: OpenPop 2                   ' danh sach tuy chon dau tien
    ElseIf n = 4 Then
        OpenEditor 1
    Else
        ShowPage n
    End If
End Sub

' Cho kiem thu: so dong | chu o trang xem truoc | so o tuy chon dang bat | co anh nen
Public Function SelfTest() As String
    Dim i As Long, n As Long, rows As Long
    For i = 1 To N_ROWS
        If mRowCol(i, 0).Visible Then rows = rows + 1
    Next i
    OpenEditor 1
    txtVIETTAT.text = "TEST"
    ShowPage 2
    For i = 1 To N_OPT
        If mOptCbo(i).Enabled Then n = n + 1
    Next i
    SelfTest = "rows=" & rows & " | agency=" & pvAgency.Caption & " | number=" & pvNumber.Caption & _
               " | opts=" & n & " | art=" & mArt & " | tab1=" & BtnText(btnTab1)
End Function

' ============================================================ Tien ich tao o (ghi nhan vao trang dang dung)

Private Sub Track(ByVal c As Object)
    If Not mCur Is Nothing Then mCur.Add c
End Sub

Private Function AddLbl(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                        ByVal cap As String, ByVal sz As Single, ByVal bold As Boolean, ByVal color As Long) As MSForms.label
    Dim c As MSForms.label
    Set c = Me.Controls.Add("Forms.Label.1")
    SetFont c, "Segoe UI", sz, bold
    With c
        .Left = Z(x): .Top = Z(y): .width = Z(w): .Height = Z(h)
        .Caption = cap
        .BackStyle = fmBackStyleTransparent
        .WordWrap = False
        .ForeColor = color
    End With
    Track c
    Set AddLbl = c
End Function

' Nhan chu tren trang xem truoc (toa do trong to giay, phong van ban, can giua)
Private Function AddPv(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                       ByVal sz As Single, ByVal bold As Boolean) As MSForms.label
    Dim c As MSForms.label
    Set c = AddLbl(mPvX + x, mPvY + y, w, h, "", sz, bold, C_TEXT)
    SetFont c, PV_FONT, sz, bold
    c.TextAlign = fmTextAlignCenter
    c.WordWrap = True
    Set AddPv = c
End Function

' Nut: nen nut ve o anh nen, nut trong suot nam tren. Khong co anh thi tu to mau.
Private Function AddBtn(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                        ByVal cap As String, ByVal primary As Boolean) As MSForms.label
    ' Nut = nhan chu can giua (nam duoi) + nhan trong suot phu ca nut (nam tren, nhan bam chuot).
    ' Khong dung CommandButton vi luon ve vien noi, khong trong suot duoc tren anh nen.
    Dim cap1 As MSForms.label, hit As MSForms.label
    Set cap1 = AddLbl(x, y + (h - 15) / 2, w, 15, cap, 9.5, True, C_TEXT)
    cap1.TextAlign = fmTextAlignCenter
    cap1.Tag = IIf(primary, "P", "")
    If Not mArt Then
        cap1.Top = Z(y): cap1.Height = Z(h)
        cap1.BackStyle = fmBackStyleOpaque
        cap1.BackColor = IIf(primary, C_BLUE, C_WHITE)
        cap1.BorderStyle = fmBorderStyleSingle
    End If
    Set hit = AddLbl(x, y, w, h, "", 1, False, C_TEXT)
    hit.Tag = cap1.name
    ButtonLook hit
    Set AddBtn = hit
End Function

Private Function BtnCap(ByVal hit As MSForms.label) As MSForms.label
    Set BtnCap = Me.Controls(hit.Tag)
End Function

Private Function BtnText(ByVal hit As MSForms.label) As String
    BtnText = BtnCap(hit).Caption
End Function

Private Sub SetBtnText(ByVal hit As MSForms.label, ByVal s As String)
    BtnCap(hit).Caption = s
End Sub

Private Sub BtnColor(ByVal hit As MSForms.label, ByVal color As Long)
    BtnCap(hit).ForeColor = color
End Sub

' Mau chu nut theo loai (chinh / phu) va trang thai bat / tat
Private Sub ButtonLook(ByVal hit As MSForms.label)
    Dim c As MSForms.label
    Set c = BtnCap(hit)
    If c.Tag = "P" Then
        c.ForeColor = IIf(hit.Enabled, C_WHITE, &HF0E0D0)
    Else
        c.ForeColor = IIf(hit.Enabled, C_TEXT, &HBDB5AE)
    End If
End Sub

' O chon khong vien dat trong khung trang bo goc cua anh nen (x, y, w, h la khung)
Private Function AddCbo(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single) As MSForms.ComboBox
    Dim c As MSForms.ComboBox, arrow As MSForms.label
    Set c = Me.Controls.Add("Forms.ComboBox.1")
    With c
        .Left = Z(x + 5): .Top = Z(y + (h - 18) / 2): .width = Z(w - 9): .Height = Z(18)
        .style = fmStyleDropDownList
        .BackColor = C_WHITE
        .ForeColor = C_TEXT
        If mArt Then
            ' bo vien va nut mui ten kieu cu; bam vao chu la mo danh sach, dau ? ve rieng o mep phai
            .BorderStyle = fmBorderStyleNone
            .SpecialEffect = fmSpecialEffectFlat
            .ShowDropButtonWhen = fmShowDropButtonWhenNever
            .width = Z(w - 26)
        End If
    End With
    SetFont c, "Segoe UI", 9.5, False
    Track c
    If mArt Then
        Set arrow = AddLbl(x + w - 20, y + (h - 14) / 2, 14, 14, ChrW(&H25BE), 9, False, C_MUTED)
        SetFont arrow, "Segoe UI Symbol", 9, False
        arrow.TextAlign = fmTextAlignCenter
    End If
    ' lop trong suot phu ca khung: bam vao mo danh sach xo xuong kieu moi (OpenPop) thay danh sach cu cua Windows
    AddHit AddLbl(x, y, w, h, "", 1, False, C_TEXT), "cbo:" & mCbos.Count + 1
    mCbos.Add Array(c, x, y, w, h)
    Set AddCbo = c
End Function

Private Function AddChk(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal cap As String) As MSForms.CheckBox
    Dim c As MSForms.CheckBox
    Set c = Me.Controls.Add("Forms.CheckBox.1")
    With c
        .Left = Z(x): .Top = Z(y): .width = Z(w): .Height = Z(18)
        .Caption = cap
        .ForeColor = C_TEXT
        .BackStyle = fmBackStyleTransparent
    End With
    SetFont c, "Segoe UI", 9.5, False
    Track c
    Set AddChk = c
End Function

' Nhan nho + o nhap khong vien dat trong khung trang bo goc cua anh nen (x, y, w la khung cao 20)
Private Function AddField(ByVal cap As String, ByVal x As Single, ByVal y As Single, ByVal w As Single) As MSForms.TextBox
    Dim t As MSForms.TextBox
    AddLbl x, y - 13, w, 12, cap, 7.5, False, C_MUTED
    Set t = Me.Controls.Add("Forms.TextBox.1")
    With t
        .Left = Z(x + 5): .Top = Z(y + 2): .width = Z(w - 10): .Height = Z(16)
        .ForeColor = C_TEXT
        .BackColor = C_WHITE
        .SpecialEffect = fmSpecialEffectFlat
        If mArt Then
            .BorderStyle = fmBorderStyleNone
        Else
            .BorderStyle = fmBorderStyleSingle
        End If
    End With
    SetFont t, "Segoe UI", 9.5, False
    Track t
    Set AddField = t
End Function

' Gan cho o mot phong MOI (khong sua phong cu): MSForms dung chung mot doi tuong phong cho cac o co phong
' giong nhau, sua .Font.Bold/.Size cua o nay lay sang o khac (danh sach don vi tung hien chu dam, to nho lan lon).
Private Sub SetFont(ByVal c As Object, ByVal fname As String, ByVal sz As Single, ByVal isBold As Boolean, _
                    Optional ByVal isItalic As Boolean = False, Optional ByVal isUnder As Boolean = False)
    Dim f As StdFont
    Set f = New StdFont
    f.name = fname
    f.size = PixelSize(sz * UI_S)
    f.bold = isBold
    f.Italic = isItalic
    f.Underline = isUnder
    Set c.Font = f
End Sub

' doi nghieng / gach chan ma giu phong, co, dam hien co (cung bang phong moi)
Private Sub RestyleFont(ByVal c As Object, ByVal isItalic As Boolean, ByVal isUnder As Boolean)
    SetFont c, c.Font.name, c.Font.size / UI_S, c.Font.bold, isItalic, isUnder
End Sub

' ============================================================ Danh sach xo xuong kieu moi

' Toa do goc -> toa do that, lam tron boi 1,5 pt (so diem anh nguyen o man hinh 100% va 150%: vi tri le
' diem anh lam chu cung co hien to nho khac nhau)
Private Function Z(ByVal v As Single) As Single
    Z = Round(v * UI_S / 1.5) * 1.5
End Function

' Gan bo nhan bam chuot cho nhan (key: "cbo:k", "pop:i", "catch")
Private Sub AddHit(ByVal lb As MSForms.label, ByVal key As String)
    Dim h As clsUiHit
    Set h = New clsUiHit
    Set h.Lbl = lb
    Set h.Owner = Me
    h.key = key
    mHits.Add h
End Sub

Private Sub BuildPopup()
    Dim i As Long
    Set mPopCatch = AddLbl(0, 0, 760, 500, "", 1.5, False, C_TEXT)
    AddHit mPopCatch, "catch"
    Set mPopShadow = AddLbl(0, 0, 10, 10, "", 1.5, False, C_TEXT)
    mPopShadow.BackStyle = fmBackStyleOpaque
    mPopShadow.BackColor = &HE3DAD3
    Set mPopBg = AddLbl(0, 0, 10, 10, "", 1.5, False, C_TEXT)
    mPopBg.BackStyle = fmBackStyleOpaque
    mPopBg.BackColor = C_WHITE
    mPopBg.BorderStyle = fmBorderStyleSingle
    mPopBg.BorderColor = &HDDD2C9
    For i = 1 To N_POP
        Set mPopRow(i) = AddLbl(0, 0, 10, 10, "", 1.5, False, C_TEXT)
        mPopRow(i).BackColor = C_SEL
        AddHit mPopRow(i), "pop:" & i
        Set mPopTxt(i) = AddLbl(0, 0, 10, 10, "", 9.5, False, C_TEXT)
        AddHit mPopTxt(i), "pop:" & i
    Next i
    Set mPopMark = AddLbl(0, 0, 14, 16, ChrW(10003), 9, True, C_BLUE)
    mPopMark.TextAlign = fmTextAlignCenter
    ShowPop False
End Sub

Private Sub ShowPop(ByVal on_ As Boolean)
    Dim i As Long
    mPopCatch.Visible = on_
    mPopShadow.Visible = on_
    mPopBg.Visible = on_
    mPopMark.Visible = on_
    For i = 1 To N_POP
        mPopRow(i).Visible = on_ And i <= mPopN
        mPopTxt(i).Visible = on_ And i <= mPopN
        mPopRow(i).BackStyle = fmBackStyleTransparent
    Next i
    If Not on_ Then mPopFor = 0
End Sub

' Mo danh sach cua o chon thu k ngay duoi khung (khong du cho thi mo len tren)
Private Sub OpenPop(ByVal k As Long)
    Dim a As Variant, c As MSForms.ComboBox, x As Single, y As Single, w As Single, ht As Single, i As Long
    Const ROWH As Single = 24
    a = mCbos(k)
    Set c = a(0)
    If Not c.Enabled Or c.ListCount = 0 Then Exit Sub
    mPopN = c.ListCount
    If mPopN > N_POP Then mPopN = N_POP
    x = a(1): w = a(3)
    If w < 150 Then w = 150
    ht = mPopN * ROWH + 8
    y = a(2) + a(4) + 4
    If y + ht > 492 Then y = a(2) - ht - 4
    mPopBg.Left = Z(x): mPopBg.Top = Z(y): mPopBg.width = Z(w): mPopBg.Height = Z(ht)
    mPopShadow.Left = Z(x + 2): mPopShadow.Top = Z(y + 3): mPopShadow.width = Z(w): mPopShadow.Height = Z(ht)
    For i = 1 To mPopN
        With mPopRow(i)
            .Left = Z(x + 4): .Top = Z(y + 4 + (i - 1) * ROWH): .width = Z(w - 8): .Height = Z(ROWH)
        End With
        With mPopTxt(i)
            .Left = Z(x + 14): .Top = Z(y + 4 + (i - 1) * ROWH + 5): .width = Z(w - 44): .Height = Z(15)
            .Caption = c.list(i - 1)
        End With
        SetFont mPopTxt(i), "Segoe UI", 9.5, (i - 1 = c.ListIndex)
        mPopTxt(i).ForeColor = IIf(i - 1 = c.ListIndex, C_BLUE, C_TEXT)
    Next i
    If c.ListIndex >= 0 And c.ListIndex < mPopN Then
        mPopMark.Left = Z(x + w - 26): mPopMark.Top = Z(y + 4 + c.ListIndex * ROWH + 4)
        mPopMark.Height = Z(16)
    Else
        mPopMark.Left = -100
    End If
    mPopFor = k
    ShowPop True
End Sub

Private Sub ClosePop()
    If mPopFor <> 0 Then ShowPop False
End Sub

' Goi tu clsUiHit
Public Sub UiHitClick(ByVal key As String)
    Dim k As Long, c As MSForms.ComboBox
    If Left$(key, 4) = "cbo:" Then
        k = CLng(Mid$(key, 5))
        If mPopFor = k Then ClosePop Else OpenPop k
    ElseIf Left$(key, 4) = "pop:" Then
        k = CLng(Mid$(key, 5))
        If mPopFor = 0 Then Exit Sub
        Set c = mCbos(mPopFor)(0)
        ClosePop
        If k - 1 <> c.ListIndex Then c.ListIndex = k - 1     ' phat su kien _Change nhu chon bang chuot
    Else
        ClosePop
    End If
End Sub

Public Sub UiHitHover(ByVal key As String)
    Dim i As Long, k As Long
    If mPopFor = 0 Then Exit Sub
    If Left$(key, 4) = "pop:" Then k = CLng(Mid$(key, 5))
    For i = 1 To mPopN
        mPopRow(i).BackStyle = IIf(i = k, fmBackStyleOpaque, fmBackStyleTransparent)
    Next i
End Sub

' Bo tham chieu vong form <-> clsUiHit khi dong
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ReleaseHits
End Sub

Private Sub UserForm_Terminate()
    ReleaseHits
End Sub

Private Sub ReleaseHits()
    Dim h As Variant
    On Error Resume Next
    For Each h In mHits
        Set h.Owner = Nothing
    Next h
    Set mHits = Nothing
End Sub

' Cho kiem thu: mo danh sach o Khoi, dem dong, dong lai
Public Function PopTest() As String
    OpenPop 1
    PopTest = "pop=" & mPopFor & " n=" & mPopN & " dong1=" & mPopTxt(1).Caption & " chon=" & mPopTxt(mCbos(1)(0).ListIndex + 1).Font.bold
    UiHitClick "catch"
    PopTest = PopTest & " | dong=" & (mPopFor = 0) & " an=" & (Not mPopBg.Visible)
End Function


