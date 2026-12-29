Attribute VB_Name = "frmThongTin"
Attribute VB_Base = "0{7B8F1D51-1ECB-48A2-A4E7-3D70FFCAB9FC}{E6C0C87D-45EF-4C82-BA3D-0FF6B48BB98B}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Cua so thong tin dung chung Word, Excel: Cap nhat (tb_cn), Gop y (tb_gy), Ung ho (tb_uh). Mo tu modUpdate.
' Anh nen cung ten o tools/ui/art.html (toa do cac o duoi day PHAI khop); anh ma QR: src/shared/anh/qrUngHo.jpg.
' build.ps1 tao UserForm trong ten frmThongTin roi nap ma nay; cac o duoc tao khi goi Setup.
Option Explicit

Private Const C_BLUE As Long = &HD96F1E
Private Const C_TEXT As Long = &H33261F
Private Const C_MUTED As Long = &H85736B
Private Const C_RED As Long = &H2F3AD9
Private Const C_WHITE As Long = &HFFFFFF
Private Const C_FALLBG As Long = &HFBF3EE

Private mWhich As String
Private mInfo As String
Private mTitle As String
Private mTitled As Boolean
Private mArt As Boolean
Private imgBg As MSForms.Image
Private txt As MSForms.TextBox
Private lblHint As MSForms.Label
Private WithEvents btnMain As MSForms.Label
Attribute btnMain.VB_VarHelpID = -1
Private WithEvents btnSide As MSForms.Label
Attribute btnSide.VB_VarHelpID = -1
Private WithEvents btnClose As MSForms.Label
Attribute btnClose.VB_VarHelpID = -1
Private WithEvents btnEsc As MSForms.CommandButton
Attribute btnEsc.VB_VarHelpID = -1

' which: ten anh nen = loai cua so; appInfo: "Word 16.0" / "Excel 16.0" (Gop y)
Public Sub Setup(ByVal which As String, ByVal appInfo As String)
    Dim img As MSForms.Image, esc As Object
    If Len(mWhich) > 0 Then                 ' cua so dang mo san: dung lai tu dau
        Set btnMain = Nothing: Set btnSide = Nothing: Set btnClose = Nothing: Set btnEsc = Nothing
        Set txt = Nothing: Set lblHint = Nothing: Set imgBg = Nothing
        Me.Controls.Clear
    End If
    mWhich = which: mInfo = appInfo: mTitled = False
    Me.Caption = "TTVB_ThongTin"
    Me.BackColor = C_FALLBG
    Select Case which
        Case "tb_cn"
            DrawFrame 500, 400, U("C\u1EADp nh\u1EADt b\u1EA3n m\u1EDBi"), U("\u0110ang d\u00F9ng b\u1EA3n ") & APP_VERSION & U(". Th\u00F4ng tin \u0111\u01A1n v\u1ECB v\u00E0 t\u00F9y ch\u1ECDn \u0111\u01B0\u1EE3c gi\u1EEF nguy\u00EAn khi c\u1EADp nh\u1EADt.")
            AddText 22, 66, 458, 218, True
            txt.text = UpdateSteps(): txt.SelStart = 0
            Set lblHint = AddLbl("lblHint", 18, 300, 466, 50, U("Add-in kh\u00F4ng d\u00F9ng m\u1EA1ng: kh\u00F4ng t\u1EF1 ki\u1EC3m tra, kh\u00F4ng t\u1EF1 t\u1EA3i, kh\u00F4ng t\u1EF1 c\u00E0i b\u1EA3n m\u1EDBi."), 9, False, C_MUTED)
            Set btnMain = AddBtn("btnMain", 246, 358, 140, 28, U("M\u1EDF trang t\u1EA3i"), True)
            Set btnClose = AddBtn("btnClose", 396, 358, 90, 28, U("\u0110\u1EC3 sau"), False)
        Case "tb_gy"
            DrawFrame 500, 330, U("G\u00F3p \u00FD, b\u00E1o l\u1ED7i"), U("G\u00F5 g\u00F3p \u00FD ho\u1EB7c m\u00F4 t\u1EA3 l\u1ED7i: v\u0103n b\u1EA3n n\u00E0o, b\u1EA5m n\u00FAt g\u00EC, sai \u1EDF \u0111\u00E2u.")
            AddText 22, 70, 456, 144, False
            Set lblHint = AddLbl("lblHint", 18, 230, 466, 48, HintText(), 9, False, C_MUTED)
            Set btnSide = AddBtn("btnSide", 14, 288, 130, 28, U("Ch\u00E9p s\u1ED1 Zalo"), False)
            Set btnMain = AddBtn("btnMain", 246, 288, 140, 28, U("G\u1EEDi qua Zalo"), True)
            Set btnClose = AddBtn("btnClose", 396, 288, 90, 28, U("\u0110\u00F3ng"), False)
        Case Else
            DrawFrame 360, 474, U("\u1EE6ng h\u1ED9 t\u00E1c gi\u1EA3"), U("Qu\u00E9t m\u00E3 QR b\u1EB1ng \u1EE9ng d\u1EE5ng ng\u00E2n h\u00E0ng. Xin ch\u00E2n th\u00E0nh c\u1EA3m \u01A1n!")
            Set img = Me.Controls.Add("Forms.Image.1", "imgQr")
            With img
                .Left = 56: .Top = 82: .Width = 248: .Height = 286
                .BorderStyle = fmBorderStyleNone
                .PictureSizeMode = fmPictureSizeModeZoom
                .BackStyle = fmBackStyleTransparent
            End With
            LoadArt img, "qrUngHo"
            Set lblHint = AddLbl("lblHint", 14, 392, 332, 32, U("S\u1ED1 t\u00E0i kho\u1EA3n: ") & DONATE_ACC & vbCrLf & DONATE_NAME, 10.5, True, C_TEXT)
            lblHint.TextAlign = fmTextAlignCenter
            Set btnSide = AddBtn("btnSide", 14, 432, 150, 28, U("Ch\u00E9p s\u1ED1 t\u00E0i kho\u1EA3n"), False)
            Set btnClose = AddBtn("btnClose", 256, 432, 90, 28, U("\u0110\u00F3ng"), True)
    End Select
    Set btnEsc = Me.Controls.Add("Forms.CommandButton.1", "btnEsc")     ' phim Esc dong cua so (nut nam ngoai khung)
    Set esc = btnEsc                        ' Cancel, TabStop la thuoc tinh cua khung chua: phai goi qua Object
    esc.Left = -60: esc.Top = 0: esc.Width = 20: esc.Height = 10
    esc.TabStop = False
    esc.Cancel = True
End Sub

' Cho kiem thu: bam nut phu (Chep so tai khoan) -> chu tren nut sau khi bam
Public Function PressSide() As String
    btnSide_Click
    PressSide = btnSide.Caption
End Function

' Cho kiem thu: loai | nap duoc anh nen | anh QR | chu trong o | dong ghi chu
Public Function Summary() As String
    Dim qr As Boolean
    On Error Resume Next
    qr = (Me.Controls("imgQr").Picture.Width > 0)
    On Error GoTo 0
    Summary = mWhich & "|" & mArt & "|" & qr & "|"
    If Not txt Is Nothing Then Summary = Summary & txt.text
    Summary = Summary & "|"
    If Not lblHint Is Nothing Then Summary = Summary & lblHint.Caption
End Function

' Noi dung gui di: them so phien ban, Word / Excel de tac gia de tim loi
Private Function FeedbackText() As String
    FeedbackText = U("[G\u00F3p \u00FD Th\u1EC3 th\u1EE9c v\u0103n b\u1EA3n - b\u1EA3n ") & APP_VERSION & ", " & mInfo & "]" & vbCrLf & Trim$(txt.text)
End Function

Private Function HintText() As String
    HintText = U("B\u1EA5m G\u1EEDi qua Zalo: n\u1ED9i dung \u0111\u01B0\u1EE3c ch\u00E9p s\u1EB5n v\u00E0 Zalo m\u1EDF cu\u1ED9c tr\u00F2 chuy\u1EC7n v\u1EDBi t\u00E1c gi\u1EA3 (") & FEEDBACK_ZALO & "). " & _
               U("B\u1EA5m Ctrl+V r\u1ED3i Enter \u0111\u1EC3 g\u1EEDi, c\u00F3 th\u1EC3 g\u1EEDi th\u00EAm \u1EA3nh ch\u1EE5p l\u1ED7i. V\u0103n b\u1EA3n \u0111ang m\u1EDF KH\u00D4NG \u0111\u01B0\u1EE3c g\u1EEDi k\u00E8m.")
End Function

Private Sub btnMain_Click()
    If mWhich = "tb_cn" Then                ' dong khung nay de luu van ban, dong Word duoc
        Unload Me
        OpenUrl "https://github.com/" & UPDATE_REPO & "/releases/latest"
        Exit Sub
    End If
    If Len(Trim$(txt.text)) = 0 Then
        lblHint.ForeColor = C_RED
        lblHint.Caption = U("B\u1EA1n ch\u01B0a g\u00F5 n\u1ED9i dung g\u00F3p \u00FD.")
        txt.SetFocus
        Exit Sub
    End If
    If CopyTextToClipboard(Me, FeedbackText()) Then
        lblHint.ForeColor = C_BLUE
        lblHint.Caption = U("\u0110\u00E3 ch\u00E9p n\u1ED9i dung. Trong Zalo, b\u1EA5m v\u00E0o \u00F4 nh\u1EAFn tin, Ctrl+V r\u1ED3i Enter \u0111\u1EC3 g\u1EEDi. Xin c\u1EA3m \u01A1n!")
    Else
        lblHint.ForeColor = C_RED
        lblHint.Caption = U("Ch\u01B0a ch\u00E9p \u0111\u01B0\u1EE3c n\u1ED9i dung. H\u00E3y b\u00F4i \u0111en, b\u1EA5m Ctrl+C, r\u1ED3i d\u00E1n v\u00E0o Zalo.")
    End If
    OpenUrl "https://zalo.me/" & FEEDBACK_ZALO
End Sub

Private Sub btnSide_Click()
    If CopyTextToClipboard(Me, IIf(mWhich = "tb_gy", FEEDBACK_ZALO, DONATE_ACC)) Then
        btnSide.Caption = U("\u0110\u00E3 ch\u00E9p")
    Else
        btnSide.Caption = U("Kh\u00F4ng ch\u00E9p \u0111\u01B0\u1EE3c")
    End If
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub btnEsc_Click()
    Unload Me
End Sub

Private Sub UserForm_Activate()
    If mTitled Then Exit Sub
    mTitled = True
    StyleFormWindow Me.Caption, mTitle & U(" - Th\u1EC3 th\u1EE9c v\u0103n b\u1EA3n")
    If mWhich = "tb_gy" Then txt.SetFocus
End Sub

' ============================================================ Dung khung

Private Sub DrawFrame(ByVal w As Single, ByVal h As Single, ByVal title As String, ByVal subText As String)
    Me.Width = w + (Me.Width - Me.InsideWidth)
    Me.Height = h + (Me.Height - Me.InsideHeight)
    Set imgBg = Me.Controls.Add("Forms.Image.1", "imgBg")
    With imgBg
        .Left = 0: .Top = 0: .Width = w: .Height = h
        .BorderStyle = fmBorderStyleNone
        .PictureSizeMode = fmPictureSizeModeStretch
        .BackStyle = fmBackStyleTransparent
    End With
    mArt = LoadArt(imgBg, mWhich)
    mTitle = title
    AddLbl "", 18, 11, w - 36, 22, title, 13.5, True, C_TEXT
    AddLbl "", 18, 35, w - 32, 14, subText, 9, False, C_MUTED
    On Error Resume Next
    Me.StartUpPosition = 0
    Me.Left = Application.Left + (Application.Width - Me.Width) / 2
    Me.Top = Application.Top + (Application.Height - Me.Height) / 2
    If Me.Left < 0 Then Me.Left = 0
    If Me.Top < 0 Then Me.Top = 0
End Sub

Private Sub AddText(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, ByVal isLocked As Boolean)
    Set txt = Me.Controls.Add("Forms.TextBox.1", "txt")
    With txt
        .Left = x: .Top = y: .Width = w: .Height = h
        .MultiLine = True
        .WordWrap = True
        .EnterKeyBehavior = True
        .ScrollBars = fmScrollBarsVertical
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = C_WHITE
        .ForeColor = C_TEXT
        .Locked = isLocked
    End With
    SetFont txt, 10.5, False
End Sub

Private Function AddLbl(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                        ByVal cap As String, ByVal sz As Single, ByVal isBold As Boolean, ByVal color As Long) As MSForms.Label
    Dim c As MSForms.Label
    If Len(nm) > 0 Then Set c = Me.Controls.Add("Forms.Label.1", nm) Else Set c = Me.Controls.Add("Forms.Label.1")
    With c
        .Left = x: .Top = y: .Width = w: .Height = h
        .BackStyle = fmBackStyleTransparent
        .WordWrap = True
        .ForeColor = color
        .Caption = cap
    End With
    SetFont c, sz, isBold
    Set AddLbl = c
End Function

' Nut: nen da ve san trong anh, o chu trong suot nhan bam chuot
Private Function AddBtn(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                        ByVal cap As String, ByVal primary As Boolean) As MSForms.Label
    Dim hit As MSForms.Label
    If Not mArt Then
        Set hit = AddLbl("", x, y, w, h, "", 9, False, C_TEXT)
        hit.BackStyle = fmBackStyleOpaque
        hit.BackColor = IIf(primary, C_BLUE, C_WHITE)
    End If
    Set hit = AddLbl(nm, x, y + (h - 14) / 2, w, h - (h - 14) / 2, cap, 9, primary, IIf(primary, C_WHITE, C_TEXT))
    hit.TextAlign = fmTextAlignCenter
    Set AddBtn = hit
End Function

' Gan phong MOI cho o (MSForms dung chung doi tuong phong giua cac o giong nhau; sua truc tiep se lay sang o khac)
Private Sub SetFont(ByVal c As Object, ByVal sz As Single, ByVal isBold As Boolean)
    Dim f As StdFont
    Set f = New StdFont
    f.name = "Segoe UI"
    f.Size = PixelSize(sz)
    f.Bold = isBold
    Set c.Font = f
End Sub


