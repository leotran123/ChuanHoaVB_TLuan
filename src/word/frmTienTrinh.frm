Attribute VB_Name = "frmTienTrinh"
Attribute VB_Base = "0{748BD4C1-FEE4-4036-80D4-24A288CE977F}{742DA62D-1D71-4C3D-A04D-456A820AE430}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Cua so tien trinh "Chuan hoa the thuc" giao dien kinh: thanh phan tram + danh sach buoc (modProgress dieu khien).
' Anh nen "tt" o tools/ui/art.html (the kinh 16,16 - 388 x 196; ranh thanh 34,76 - 352 x 8).
' build.ps1 tao UserForm trong ten frmTienTrinh roi nap ma nay; cac o duoc tao khi mo.
Option Explicit

Private Const C_BLUE As Long = &HD96F1E        ' xanh duong (BGR)
Private Const C_GREEN As Long = &H4C8A1F       ' xanh la
Private Const C_GREY As Long = &HB1A29A        ' xam
Private Const C_TEXT As Long = &H33261F        ' chu dam
Private Const C_MUTED As Long = &H85736B
Private Const C_TRACK As Long = &HEEE9E5
Private Const BAR_X As Single = 34
Private Const BAR_W As Single = 352

Private imgBg As MSForms.Image
Private lblTitle As MSForms.label
Private lblDoc As MSForms.label
Private lblTrack As MSForms.label
Private lblFill As MSForms.label
Private lblStep As MSForms.label
Private lblPct As MSForms.label
Private lblNote As MSForms.label
Private mMarks(1 To 7) As MSForms.label
Private mNames(1 To 7) As MSForms.label
Private mTitled As Boolean
Private mCheck As Boolean       ' Chi kiem tra, khong sua van ban

Private Sub UserForm_Initialize()
    Dim i As Long, names As Variant, x As Single, y As Single, art As Boolean
    Me.Caption = "TTVB_TienTrinh"
    Me.BackColor = &HFFFFFF
    Me.width = 420 + (Me.width - Me.InsideWidth)
    Me.Height = 250 + (Me.Height - Me.InsideHeight)

    Set imgBg = Me.Controls.Add("Forms.Image.1")
    With imgBg
        .Left = 0: .Top = 0: .width = 420: .Height = 250
        .BorderStyle = fmBorderStyleNone
        .PictureSizeMode = fmPictureSizeModeStretch
        .BackStyle = fmBackStyleTransparent
    End With
    art = LoadArt(imgBg, "tt")

    Set lblTitle = AddLabel(34, 30, 352, 20, 12.5, True, C_TEXT)
    lblTitle.Caption = U("\u0110ang chu\u1EA9n h\u00F3a th\u1EC3 th\u1EE9c v\u0103n b\u1EA3n")
    Set lblDoc = AddLabel(34, 52, 352, 14, 8.5, False, C_MUTED)

    If Not art Then
        Set lblTrack = AddLabel(BAR_X, 76, BAR_W, 8, 1, False, C_TEXT)
        lblTrack.BackStyle = fmBackStyleOpaque: lblTrack.BackColor = C_TRACK
    End If
    Set lblFill = AddLabel(BAR_X, 76, 2, 8, 1, False, C_TEXT)
    lblFill.BackStyle = fmBackStyleOpaque: lblFill.BackColor = C_BLUE

    Set lblStep = AddLabel(34, 90, 260, 15, 9, False, C_TEXT)
    Set lblPct = AddLabel(300, 90, 86, 15, 9, True, C_TEXT)
    lblPct.TextAlign = fmTextAlignRight

    names = ProgStepNames()
    For i = 1 To 7
        x = IIf(i <= 4, 34, 214)
        y = 114 + ((i - 1) Mod 4) * 21
        Set mMarks(i) = AddLabel(x, y - 1, 14, 16, 10, True, C_GREY)
        Set mNames(i) = AddLabel(x + 15, y, 160, 16, 9.5, False, C_GREY)
        mNames(i).Caption = names(i - 1)
    Next i

    Set lblNote = AddLabel(18, 222, 384, 14, 8, False, C_MUTED)
    lblNote.Caption = U("Xong s\u1EBD hi\u1EC7n b\u00E1o c\u00E1o. Kh\u00F4ng \u01B0ng \u00FD: b\u1EA5m Ctrl+Z m\u1ED9t l\u1EA7n \u0111\u1EC3 ho\u00E0n t\u00E1c.")
    SetFont lblNote, 8, False, True
    SetStep 0, 0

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
    StyleFormWindow Me.Caption, IIf(mCheck, U("Ki\u1EC3m tra th\u1EC3 th\u1EE9c"), U("Chu\u1EA9n h\u00F3a th\u1EC3 th\u1EE9c"))
End Sub

' Khong cho dong giua chung bang nut X (viec chuan hoa van dang chay)
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then Cancel = True
End Sub

' Cho kiem thu: phan tram | buoc dang lam
Public Function Summary() As String
    Summary = lblPct.Caption & " | " & lblStep.Caption
End Function

Public Sub Init(ByVal docName As String, Optional ByVal checkOnly As Boolean = False)
    lblDoc.Caption = docName
    mCheck = checkOnly
    If checkOnly Then
        lblTitle.Caption = U("\u0110ang ki\u1EC3m tra th\u1EC3 th\u1EE9c")
        lblNote.Caption = U("Ch\u1EC9 \u0111\u1ECDc, kh\u00F4ng s\u1EEDa v\u0103n b\u1EA3n. Xong s\u1EBD hi\u1EC7n danh s\u00E1ch ch\u1ED7 c\u1EA7n s\u1EEDa.")
    End If
End Sub

' Buoc idx (1..7) dang lam, frac = tien do trong buoc (0..1); idx > 7: xong het.
Public Sub SetStep(ByVal idx As Long, ByVal frac As Single)
    Dim i As Long, pct As Long
    If frac < 0 Then frac = 0
    If frac > 1 Then frac = 1
    If idx > 7 Then
        pct = 100
    ElseIf idx < 1 Then
        pct = 0
    Else
        pct = Int(((idx - 1) + frac) / 7 * 100)
    End If
    lblFill.width = IIf(pct < 1, 2, BAR_W * pct / 100)
    lblPct.Caption = pct & "%"
    For i = 1 To 7
        If i < idx Then
            mMarks(i).Caption = ChrW(10003): mMarks(i).ForeColor = C_GREEN
            mNames(i).ForeColor = C_GREEN: SetFont mNames(i), 9.5, False, False
        ElseIf i = idx Then
            mMarks(i).Caption = ChrW(9679): mMarks(i).ForeColor = C_BLUE
            mNames(i).ForeColor = C_BLUE: SetFont mNames(i), 9.5, True, False
        Else
            mMarks(i).Caption = ChrW(9675): mMarks(i).ForeColor = C_GREY
            mNames(i).ForeColor = C_GREY: SetFont mNames(i), 9.5, False, False
        End If
    Next i
    If idx >= 1 And idx <= 7 Then
        lblStep.Caption = mNames(idx).Caption
    ElseIf idx > 7 Then
        lblStep.Caption = U("Ho\u00E0n t\u1EA5t")
    Else
        lblStep.Caption = U("Chu\u1EA9n b\u1ECB...")
    End If
End Sub

Private Function AddLabel(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                          ByVal sz As Single, ByVal bold As Boolean, ByVal color As Long) As MSForms.label
    Dim c As MSForms.label
    Set c = Me.Controls.Add("Forms.Label.1")
    With c
        .Left = x: .Top = y: .width = w: .Height = h
        .BackStyle = fmBackStyleTransparent
        .WordWrap = False
        .ForeColor = color
    End With
    SetFont c, sz, bold, False
    Set AddLabel = c
End Function

' Gan phong MOI cho o (MSForms dung chung doi tuong phong giua cac o giong nhau; sua truc tiep se lay sang o khac)
Private Sub SetFont(ByVal c As Object, ByVal sz As Single, ByVal isBold As Boolean, ByVal isItalic As Boolean)
    Dim f As StdFont
    Set f = New StdFont
    f.name = "Segoe UI"
    f.size = PixelSize(sz)
    f.bold = isBold
    f.Italic = isItalic
    Set c.Font = f
End Sub


