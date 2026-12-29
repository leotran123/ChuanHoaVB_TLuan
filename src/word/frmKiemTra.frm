Attribute VB_Name = "frmKiemTra"
Attribute VB_Base = "0{7C12F534-1028-4855-9851-AB0371D175EC}{135B6857-2C70-4B4F-AA25-336DD7FE8BEA}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Khung "Kiem tra the thuc" giao dien kinh, hien ben phai cua so Word (khong chan viec go van ban, khong sua van ban).
' Nhom: Tat ca / Sai quy dinh / Nen xem lai; bam mot dong thi chon cho do trong van ban, the duoi ghi dang sai the nao
' va quy dinh. Dung chung anh nen "ct" voi frmChinhTa (tools/ui/art.html; toa do cac o duoi day PHAI khop).
' build.ps1 tao UserForm trong ten frmKiemTra roi nap ma nay; cac o duoc tao khi mo. Du lieu o modCheck.
Option Explicit

Private Const C_BLUE As Long = &HD96F1E
Private Const C_TEXT As Long = &H33261F
Private Const C_MUTED As Long = &H85736B
Private Const C_RED As Long = &H2F3AD9
Private Const C_ORANGE As Long = &H1F7FE0
Private Const C_GREEN As Long = &H3F7A1F
Private Const C_WHITE As Long = &HFFFFFF
Private Const C_FALLBG As Long = &HFBF3EE
Private Const SEG_X As Single = 15
Private Const SEG_W As Single = 90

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
Private lblBar As MSForms.label
Private WithEvents lst As MSForms.ListBox
Attribute lst.VB_VarHelpID = -1
Private WithEvents lnkPrev As MSForms.label
Attribute lnkPrev.VB_VarHelpID = -1
Private WithEvents lnkNext As MSForms.label
Attribute lnkNext.VB_VarHelpID = -1
Private lblPlace As MSForms.label
Private lblKind As MSForms.label
Private lblWrong As MSForms.label
Private lblRuleCap As MSForms.label
Private lblRule As MSForms.label
Private WithEvents btnFix As MSForms.label
Attribute btnFix.VB_VarHelpID = -1
Private WithEvents btnCopy As MSForms.label
Attribute btnCopy.VB_VarHelpID = -1
Private WithEvents btnAgain As MSForms.label
Attribute btnAgain.VB_VarHelpID = -1
Private WithEvents btnClose As MSForms.label
Attribute btnClose.VB_VarHelpID = -1

Private mDoc As Document
Private mTitled As Boolean
Private mFilter As Long          ' 0 tat ca, 1 sai quy dinh, 2 nen xem lai
Private mMap() As Long           ' dong danh sach (0..) -> so thu tu loi trong modCheck; 0: dong luu y ve pham vi kiem tra
Private mPlace As Long           ' dang xem cho thu may cua loi dang chon
Private mBusy As Boolean
Private mMsg As String

' Hien ket qua cua lan kiem tra vua chay (modCheck.RunCheck).
Public Sub Start(ByVal doc As Document)
    Set mDoc = doc
    mFilter = 0
    mMsg = ""
    FillList
End Sub

' ============================================================ Dung khung

Private Sub UserForm_Initialize()
    mBusy = True                        ' danh sach phat su kien Change ngay khi tao, luc cac o khac chua co
    Me.Caption = "TTVB_KiemTra"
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

    Set lblTitle = AddLbl("", 16, 12, 268, 22, U("Ki\u1EC3m tra th\u1EC3 th\u1EE9c"), 13.5, True, C_TEXT)
    Set lblInfo = AddLbl("lblInfo", 16, 34, 268, 14, "", 7.5, False, C_MUTED)

    Set seg0 = AddSeg(0)
    Set seg1 = AddSeg(1)
    Set seg2 = AddSeg(2)
    Set lblBar = AddLbl("", SEG_X, 77, 40, 2, "", 1.5, False, C_TEXT)
    lblBar.BackStyle = fmBackStyleOpaque

    Set lst = Me.Controls.Add("Forms.ListBox.1", "lst")
    With lst
        .Left = 17: .Top = 95: .width = 266: .Height = 226
        .ColumnCount = 3
        .ColumnWidths = "17 pt;82 pt;148 pt"
        .BackColor = C_WHITE
        .ForeColor = C_TEXT
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = IIf(mArt, fmBorderStyleNone, fmBorderStyleSingle)
    End With
    SetFont lst, "Segoe UI", 9, False

    Set lnkPrev = AddLbl("", 16, 332, 62, 14, ChrW(8249) & U(" Ch\u1ED7 tr\u01B0\u1EDBc"), 7.5, True, C_BLUE)
    Set lnkNext = AddLbl("", 80, 332, 56, 14, U("Ch\u1ED7 sau ") & ChrW(8250), 7.5, True, C_BLUE)
    Set lblPlace = AddLbl("", 140, 332, 144, 14, "", 7.5, False, C_MUTED)
    lblPlace.TextAlign = fmTextAlignRight

    Set lblKind = AddLbl("", 24, 363, 252, 14, "", 7.5, True, C_MUTED)
    Set lblWrong = AddLbl("", 24, 377, 252, 40, "", 9, False, C_TEXT)
    lblWrong.WordWrap = True
    Set lblRuleCap = AddLbl("", 24, 417, 252, 12, U("Quy \u0111\u1ECBnh"), 7.5, False, C_MUTED)
    Set lblRule = AddLbl("", 24, 429, 252, 36, "", 9, False, C_GREEN)
    lblRule.WordWrap = True

    Set btnFix = AddBtn("btnFix", 12, 476, 276, 28, U("Chu\u1EA9n h\u00F3a v\u0103n b\u1EA3n n\u00E0y"), True)
    Set btnCopy = AddBtn("btnCopy", 12, 512, 86, 26, U("Ch\u00E9p k\u1EBFt qu\u1EA3"), False)
    Set btnAgain = AddBtn("btnAgain", 107, 512, 86, 26, U("Ki\u1EC3m tra l\u1EA1i"), False)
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
    StyleFormWindow Me.Caption, U("Ki\u1EC3m tra th\u1EC3 th\u1EE9c")
End Sub

Private Sub UserForm_Terminate()
    CheckRelease
End Sub

' ============================================================ Danh sach

Private Sub FillList()
    Dim i As Long, n As Long, row As Long, nBad As Long, nSee As Long
    mBusy = True
    lst.Clear
    n = CheckCount()
    nBad = CheckCount(CK_BAD): nSee = CheckCount(CK_SEE)
    ReDim mMap(0 To n + 1)
    If Len(CheckScopeNote()) > 0 And mFilter = 0 Then AddRow row, 0, "i", U("L\u01B0u \u00FD"), CheckScopeNote()
    For i = 1 To n
        If mFilter = 0 Or mFilter = CheckKind(i) Then
            AddRow row, i, ChrW(IIf(CheckKind(i) = CK_BAD, 9679, 9675)), CheckComp(i), CheckText(i)
        End If
    Next i
    seg0.Caption = U("T\u1EA5t c\u1EA3 ") & n
    seg1.Caption = U("Sai quy \u0111\u1ECBnh ") & nBad
    seg2.Caption = U("N\u00EAn xem l\u1EA1i ") & nSee
    SegLook
    If Len(mMsg) > 0 Then
        lblInfo.Caption = mMsg
    ElseIf n = 0 Then
        lblInfo.Caption = U("Kh\u00F4ng ph\u00E1t hi\u1EC7n ch\u1ED7 sai. \u00C1p d\u1EE5ng ") & CheckBlockText() & "."
    Else
        lblInfo.Caption = U("\u00C1p d\u1EE5ng ") & CheckBlockText() & U(". B\u1EA5m t\u1EEBng d\u00F2ng \u0111\u1EC3 xem.")
    End If
    If row > 0 Then lst.ListIndex = 0
    mBusy = False
    mPlace = 1
    If row > 0 Then ShowDetail mMap(0) Else ShowDetail -1
End Sub

Private Sub AddRow(ByRef row As Long, ByVal i As Long, ByVal mark As String, ByVal comp As String, ByVal txt As String)
    lst.AddItem mark
    lst.list(row, 1) = comp
    lst.list(row, 2) = txt
    mMap(row) = i
    row = row + 1
End Sub

' Bam mot dong: xem quy dinh va nhay toi cho do trong van ban.
Private Sub lst_Change()
    If mBusy Then Exit Sub
    If lst.ListIndex < 0 Then Exit Sub
    mPlace = 1
    ShowDetail mMap(lst.ListIndex)
    GoToPlace
End Sub

Private Function CurrentIssue() As Long
    CurrentIssue = -1
    If lst.ListIndex >= 0 Then CurrentIssue = mMap(lst.ListIndex)
End Function

' The chi tiet cua loi i (0: luu y ve pham vi kiem tra; -1: danh sach trong).
Private Sub ShowDetail(ByVal i As Long)
    Dim n As Long
    lblRuleCap.Visible = (i > 0)
    lnkPrev.Visible = False: lnkNext.Visible = False: lblPlace.Caption = ""
    lblRule.Caption = ""
    If i < 1 Then
        lblKind.ForeColor = IIf(i = 0, C_BLUE, C_GREEN)
        lblKind.Caption = IIf(i = 0, U("L\u01AFU \u00DD"), IIf(CheckCount() = 0, U("\u0110\u1EA0T"), ""))
        lblWrong.Caption = IIf(i = 0, CheckScopeNote(), IIf(CheckCount() = 0, U("Kh\u00F4ng ph\u00E1t hi\u1EC7n ch\u1ED7 sai th\u1EC3 th\u1EE9c. N\u1ED9i dung, s\u1ED1 li\u1EC7u v\u1EABn c\u1EA7n ng\u01B0\u1EDDi \u0111\u1ECDc l\u1EA1i."), ""))
        Exit Sub
    End If
    If CheckKind(i) = CK_BAD Then
        lblKind.Caption = U("SAI QUY \u0110\u1ECANH \u00B7 ") & CheckComp(i): lblKind.ForeColor = C_RED
    Else
        lblKind.Caption = U("N\u00CAN XEM L\u1EA0I \u00B7 ") & CheckComp(i): lblKind.ForeColor = C_ORANGE
    End If
    lblWrong.Caption = UCase$(Left$(CheckText(i), 1)) & Mid$(CheckText(i), 2) & "."
    lblRule.Caption = CheckRule(i)
    n = CheckPlaces(i)
    lnkPrev.Visible = (n > 1): lnkNext.Visible = (n > 1)
    PlaceText i
End Sub

Private Sub PlaceText(ByVal i As Long)
    Dim n As Long
    n = CheckPlaces(i)
    If n = 0 Then
        lblPlace.Caption = U("Chung c\u1EA3 v\u0103n b\u1EA3n")
    Else
        lblPlace.Caption = IIf(n > 1, U("Ch\u1ED7 ") & mPlace & "/" & CheckTimes(i) & U(" \u00B7 "), "") & "trang " & CheckPageOf(CheckPlace(i, mPlace))
    End If
End Sub

Private Sub GoToPlace()
    Dim i As Long, r As Range
    i = CurrentIssue()
    If i < 1 Then Exit Sub
    If CheckPlaces(i) = 0 Then Exit Sub
    On Error GoTo Fail
    Set r = CheckPlace(i, mPlace)
    If Not mDoc Is ActiveDocument Then mDoc.Activate
    r.Select
    ActiveWindow.ScrollIntoView r, True
    Exit Sub
Fail:
    lblKind.Caption = U("Kh\u00F4ng m\u1EDF \u0111\u01B0\u1EE3c ch\u1ED7 n\u00E0y (v\u0103n b\u1EA3n \u0111\u00E3 \u0111\u00F3ng ho\u1EB7c \u0111\u00E3 s\u1EEDa). B\u1EA5m Ki\u1EC3m tra l\u1EA1i.")
    lblKind.ForeColor = C_RED
End Sub

Private Sub StepPlace(ByVal d As Long)
    Dim i As Long, n As Long
    i = CurrentIssue()
    If i < 1 Then Exit Sub
    n = CheckPlaces(i)
    If n < 2 Then Exit Sub
    mPlace = mPlace + d
    If mPlace > n Then mPlace = 1
    If mPlace < 1 Then mPlace = n
    PlaceText i
    GoToPlace
End Sub

Private Sub lnkPrev_Click()
    StepPlace -1
End Sub

Private Sub lnkNext_Click()
    StepPlace 1
End Sub

' ============================================================ Nhom

Private Function AddSeg(ByVal k As Long) As MSForms.label
    Dim c As MSForms.label
    Set c = AddLbl("seg" & k, SEG_X + k * SEG_W, 59, SEG_W, 16, "", 9, False, C_MUTED)
    c.TextAlign = fmTextAlignCenter
    Set AddSeg = c
End Function

Private Function SegColor(ByVal k As Long) As Long
    SegColor = Choose(k + 1, C_BLUE, C_RED, C_ORANGE)
End Function

Private Sub SegLook()
    Dim k As Long, c As Object
    For k = 0 To 2
        Set c = Me.Controls("seg" & k)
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
    FillList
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

' ============================================================ Nut

' dong khung roi chuan hoa dung van ban vua kiem tra.
Private Sub btnFix_Click()
    Dim d As Document
    Set d = mDoc
    On Error GoTo Fail
    d.Activate
    Unload Me
    NormalizeActiveDocument
    Exit Sub
Fail:
    lblInfo.Caption = U("V\u0103n b\u1EA3n \u0111\u00E3 \u0111\u00F3ng. M\u1EDF l\u1EA1i r\u1ED3i b\u1EA5m Ki\u1EC3m tra l\u1EA1i.")
End Sub

Private Sub btnCopy_Click()
    If CopyTextToClipboard(Me, CheckReport()) Then
        lblInfo.Caption = U("\u0110\u00E3 ch\u00E9p k\u1EBFt qu\u1EA3. D\u00E1n v\u00E0o Zalo, email ho\u1EB7c Word b\u1EB1ng Ctrl+V.")
    Else
        lblInfo.Caption = U("Ch\u01B0a ch\u00E9p \u0111\u01B0\u1EE3c, b\u1EA5m l\u1EA1i l\u1EA7n n\u1EEFa.")
    End If
End Sub

Private Sub btnAgain_Click()
    Dim doc As Document
    If Not GetReadableDocument(doc, U("Ki\u1EC3m tra th\u1EC3 th\u1EE9c")) Then Exit Sub
    If RunCheck(doc) < 0 Then
        lblInfo.Caption = U("Ch\u01B0a ki\u1EC3m tra \u0111\u01B0\u1EE3c: ") & gCheckError
        Exit Sub
    End If
    Start doc
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' Cho script chup anh: chon dong thu r (tu 0)
Public Sub Pick(ByVal r As Long)
    If r < lst.ListCount Then lst.ListIndex = r
End Sub

' Cho kiem thu: so loi theo nhom, chi tiet dong dau, bam qua tung nhom va tung cho
Public Function SelfTest() As String
    Dim s As String, r As Long
    s = seg0.Caption & " | " & seg1.Caption & " | " & seg2.Caption & " | dong=" & lst.ListCount & " | art=" & mArt
    For r = 0 To lst.ListCount - 1
        lst.ListIndex = r
        lnkNext_Click
        lnkPrev_Click
        If InStr(lblKind.Caption, U("Kh\u00F4ng m\u1EDF")) > 0 Then s = s & " | ERROR " & lblKind.Caption
    Next r
    s = s & " | " & lblKind.Caption & " | " & lblWrong.Caption & " | " & lblPlace.Caption
    SetFilter 2
    s = s & " | xemlai=" & lst.ListCount
    SetFilter 1
    s = s & " | sai=" & lst.ListCount
    SetFilter 0
    SelfTest = s & " | " & lblInfo.Caption      ' khong bam thu Chep ket qua: se xoa thu nguoi dung dang chep
End Function

' ============================================================ Tien ich tao o (nhu frmChinhTa)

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
    Dim cap1 As MSForms.label
    Set cap1 = AddLbl(nm & "_cap", x, y + (h - 15) / 2, w, 15, cap, 9, True, IIf(primary, C_WHITE, C_TEXT))
    cap1.TextAlign = fmTextAlignCenter
    If Not mArt Then
        cap1.Top = y: cap1.Height = h
        cap1.BackStyle = fmBackStyleOpaque
        cap1.BackColor = IIf(primary, C_BLUE, C_WHITE)
        cap1.BorderStyle = fmBorderStyleSingle
    End If
    Set AddBtn = AddLbl(nm, x, y, w, h, "", 1.5, False, C_TEXT)
End Function

' Gan phong MOI cho o (MSForms dung chung doi tuong phong giua cac o giong nhau; sua truc tiep lay sang o khac)
Private Sub SetFont(ByVal c As Object, ByVal fname As String, ByVal sz As Single, ByVal isBold As Boolean)
    Dim f As StdFont
    Set f = New StdFont
    f.name = fname
    f.size = PixelSize(sz)
    f.bold = isBold
    Set c.Font = f
End Sub


