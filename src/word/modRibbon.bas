Attribute VB_Name = "modRibbon"
Option Explicit

' Cac ham goi lai (callback) cua Ribbon Word - xem src\word\customUI.xml.

Public gRibbon As Object

Public Sub RibbonOnLoad(ByVal ribbon As Object)
    Set gRibbon = ribbon
End Sub

Public Sub InvalidateRibbon()
    On Error Resume Next
    If Not gRibbon Is Nothing Then gRibbon.Invalidate
End Sub

' ============================================================ Chuan hoa, muc luc, cap nhat

Public Sub RibbonChuanHoa(ByVal control As Object)
    NormalizeActiveDocument
    InvalidateRibbon
End Sub

Public Sub RibbonChinhTa(ByVal control As Object)
    ShowSpellPanel
End Sub

Public Sub RibbonKiemTra(ByVal control As Object)
    ShowCheckPanel
End Sub

Public Sub RibbonMucLuc(ByVal control As Object)
    CreateTableOfContents
End Sub

Public Sub RibbonCapNhat(ByVal control As Object)
    ShowUpdateGuide
End Sub

Public Sub RibbonPhienBan(ByVal control As Object)
    ShowVersionHistory
End Sub

Public Sub RibbonUngHo(ByVal control As Object)
    ShowDonate
End Sub

Public Sub RibbonGopY(ByVal control As Object)
    ShowFeedback "Word " & Application.Version
End Sub

' ============================================================ Khoi, ten dai, tab Home

Public Sub RibbonKhoi_GetIndex(ByVal control As Object, ByRef returnedVal)
    returnedVal = GetSelectedBlock()
End Sub

Public Sub RibbonKhoi_OnAction(ByVal control As Object, ByVal selectedId As String, ByVal selectedIndex As Integer)
    SetSelectedBlock selectedIndex
    InvalidateRibbon
End Sub

Public Sub RibbonTenDai_GetIndex(ByVal control As Object, ByRef returnedVal)
    returnedVal = GetLongNameMode()
End Sub

Public Sub RibbonTenDai_OnAction(ByVal control As Object, ByVal selectedId As String, ByVal selectedIndex As Integer)
    SetLongNameMode selectedIndex
End Sub

Public Sub RibbonHome_GetVisible(ByVal control As Object, ByRef returnedVal)
    returnedVal = GetShowOnHome()
End Sub

Public Sub RibbonHienHome_GetPressed(ByVal control As Object, ByRef returnedVal)
    returnedVal = GetShowOnHome()
End Sub

Public Sub RibbonHienHome_OnAction(ByVal control As Object, ByVal pressed As Boolean)
    SetShowOnHome pressed
    InvalidateRibbon
End Sub

' ============================================================ Mau van ban (menu dong)

Public Sub RibbonMau_GetVisible(ByVal control As Object, ByRef returnedVal)
    Dim sel As Long
    sel = GetSelectedBlock()
    Select Case control.Tag
        Case "DANG": returnedVal = (sel = BLOCK_AUTO Or sel = BLOCK_DANG)
        Case "MTTQ": returnedVal = (sel = BLOCK_AUTO Or sel = BLOCK_MTTQ)
        Case Else: returnedVal = (sel = BLOCK_AUTO Or (sel >= BLOCK_CHINH_QUYEN And sel <= BLOCK_QUAN_DOI))
    End Select
End Sub

Public Sub RibbonMau_GetLabel(ByVal control As Object, ByRef returnedVal)
    If GetSelectedBlock() = BLOCK_AUTO Then
        Select Case control.Tag
            Case "DANG": returnedVal = U("M\u1EABu kh\u1ED1i \u0110\u1EA3ng")
            Case "MTTQ": returnedVal = U("M\u1EABu kh\u1ED1i MTTQ")
            Case Else: returnedVal = U("M\u1EABu kh\u1ED1i Nh\u00E0 n\u01B0\u1EDBc")
        End Select
    Else
        returnedVal = U("T\u1EA1o v\u0103n b\u1EA3n m\u1EABu")
    End If
End Sub

Public Sub RibbonMau_GetContent(ByVal control As Object, ByRef returnedVal)
    Dim s As String, i As Long, label As String, typeName As String, code As String, kind As String
    s = "<menu xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">"
    For i = 1 To TemplateCount(control.Tag)
        GetTemplateInfo control.Tag, i, label, typeName, code, kind
        s = s & "<button id=""" & control.ID & "_" & i & """ label=""" & XmlEsc(label) & _
            """ tag=""" & control.Tag & "|" & i & """ onAction=""RibbonTaoMau"" />"
    Next i
    returnedVal = s & "</menu>"
End Sub

Private Function XmlEsc(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    XmlEsc = Replace(s, """", "&quot;")
End Function

Public Sub RibbonTaoMau(ByVal control As Object)
    Dim parts() As String
    parts = Split(control.Tag, "|")
    CreateTemplateFromRibbon parts(0), CLng(parts(1))
End Sub

' ============================================================ don vi ban hanh

Public Sub RibbonDV_GetCount(ByVal control As Object, ByRef returnedVal)
    returnedVal = UnitCount(UnitBlock())
End Sub

Public Sub RibbonDV_GetLabel(ByVal control As Object, ByVal index As Integer, ByRef returnedVal)
    returnedVal = UnitLabel(UnitBlock(), index + 1)
End Sub

Public Sub RibbonDV_GetID(ByVal control As Object, ByVal index As Integer, ByRef returnedVal)
    returnedVal = control.ID & "_" & index
End Sub

Public Sub RibbonDV_GetIndex(ByVal control As Object, ByRef returnedVal)
    returnedVal = CurrentUnit(UnitBlock()) - 1
End Sub

Public Sub RibbonDV_OnAction(ByVal control As Object, ByVal selectedId As String, ByVal selectedIndex As Integer)
    SetCurrentUnit UnitBlock(), selectedIndex + 1
    InvalidateRibbon
End Sub

Public Sub RibbonDV_Them(ByVal control As Object)
    If AddUnit(UnitBlock()) = 0 Then
        msg U("M\u1ED7i kh\u1ED1i c\u00F3 t\u1ED1i \u0111a ") & MAX_UNITS & U(" \u0111\u01A1n v\u1ECB ban h\u00E0nh."), vbExclamation
    Else
        InvalidateRibbon
        msg U("\u0110\u00E3 th\u00EAm \u0111\u01A1n v\u1ECB m\u1EDBi (ch\u00E9p t\u1EEB \u0111\u01A1n v\u1ECB \u0111ang ch\u1ECDn). S\u1EEDa T\u00EAn g\u1ECDi v\u00E0 th\u00F4ng tin \u1EDF c\u00E1c \u00F4 b\u00EAn ph\u1EA3i."), vbInformation
    End If
End Sub

Public Sub RibbonDV_Xoa(ByVal control As Object)
    Dim b As Long
    b = UnitBlock()
    If UnitCount(b) <= 1 Then
        msg U("Ph\u1EA3i gi\u1EEF l\u1EA1i \u00EDt nh\u1EA5t m\u1ED9t \u0111\u01A1n v\u1ECB ban h\u00E0nh."), vbExclamation
        Exit Sub
    End If
    If msg(U("X\u00F3a \u0111\u01A1n v\u1ECB """) & UnitLabel(b, CurrentUnit(b)) & U(""" kh\u1ECFi kh\u1ED1i ") & BlockName(b) & "?", _
           vbQuestion Or vbYesNo) <> vbYes Then Exit Sub
    DeleteCurrentUnit b
    InvalidateRibbon
End Sub

Public Sub RibbonUnit_GetText(ByVal control As Object, ByRef returnedVal)
    returnedVal = GetUnit(UnitBlock(), control.Tag)
End Sub

Public Sub RibbonUnit_OnChange(ByVal control As Object, ByVal text As String)
    SetUnit UnitBlock(), control.Tag, text
    If control.Tag = "TEN" Or control.Tag = "COQUAN" Then InvalidateRibbon   ' cap nhat ten trong danh sach
End Sub

Public Sub RibbonUnitGroup_GetLabel(ByVal control As Object, ByRef returnedVal)
    returnedVal = U("\u0110\u01A1n v\u1ECB ban h\u00E0nh - kh\u1ED1i ") & BlockName(UnitBlock())
End Sub

Public Sub RibbonVersion_GetLabel(ByVal control As Object, ByRef returnedVal)
    returnedVal = U("Phi\u00EAn b\u1EA3n ") & APP_VERSION
End Sub

Public Sub RibbonLayDonVi(ByVal control As Object)
    ReadUnitFromActiveDocument
End Sub

Public Sub RibbonCaiDat(ByVal control As Object)
    On Error GoTo Fail
    frmCaiDat.show vbModal
    InvalidateRibbon
    Exit Sub
Fail:
    msg U("Kh\u00F4ng m\u1EDF \u0111\u01B0\u1EE3c h\u1ED9p C\u00E0i \u0111\u1EB7t: ") & Err.Description, vbExclamation
End Sub

Public Sub RibbonMoDonVi(ByVal control As Object)
    On Error GoTo Fallback
    gRibbon.ActivateTab "tabTheThucVB"
    Exit Sub
Fallback:
    msg UnitSummary(UnitBlock()), vbInformation, U("Th\u00F4ng tin \u0111\u01A1n v\u1ECB")
End Sub

' ============================================================ Tuy chon the thuc (don vi dang chon)

Private Function OptList(ByVal control As Object) As Variant
    OptList = OptionChoices(control.Tag, IsPartyBlock(UnitBlock()))
End Function

Public Sub RibbonOpt_GetCount(ByVal control As Object, ByRef returnedVal)
    returnedVal = UBound(OptList(control)) + 2          ' + muc "Mac dinh"
End Sub

Public Sub RibbonOpt_GetLabel(ByVal control As Object, ByVal index As Integer, ByRef returnedVal)
    Dim lst As Variant
    If index = 0 Then
        returnedVal = U("M\u1EB7c \u0111\u1ECBnh (") & OptionText(control.Tag, OptionDefault(UnitBlock(), control.Tag)) & ")"
    Else
        lst = OptList(control)
        returnedVal = OptionText(control.Tag, CStr(lst(index - 1)))
    End If
End Sub

Public Sub RibbonOpt_GetID(ByVal control As Object, ByVal index As Integer, ByRef returnedVal)
    returnedVal = control.ID & "_" & index
End Sub

Public Sub RibbonOpt_GetIndex(ByVal control As Object, ByRef returnedVal)
    Dim lst As Variant, v As String, i As Long
    returnedVal = 0
    v = OptionValue(UnitBlock(), control.Tag)
    If Len(v) = 0 Then Exit Sub
    lst = OptList(control)
    For i = 0 To UBound(lst)
        If CStr(lst(i)) = v Then returnedVal = i + 1: Exit Sub
    Next i
End Sub

Public Sub RibbonOpt_OnAction(ByVal control As Object, ByVal selectedId As String, ByVal selectedIndex As Integer)
    Dim lst As Variant
    If selectedIndex = 0 Then
        SetUnit UnitBlock(), control.Tag, ""
    Else
        lst = OptList(control)
        SetUnit UnitBlock(), control.Tag, CStr(lst(selectedIndex - 1))
    End If
End Sub

Public Sub RibbonOpt_GetEnabled(ByVal control As Object, ByRef returnedVal)
    returnedVal = (UBound(OptList(control)) >= 0)
End Sub

Public Sub RibbonOrphan_GetPressed(ByVal control As Object, ByRef returnedVal)
    returnedVal = (GetUnit(UnitBlock(), "OPT_ORPHAN") <> "0")
End Sub

Public Sub RibbonOrphan_OnAction(ByVal control As Object, ByVal pressed As Boolean)
    SetUnit UnitBlock(), "OPT_ORPHAN", IIf(pressed, "", "0")
End Sub

Public Sub RibbonOpt_Reset(ByVal control As Object)
    ResetUnitOptions UnitBlock()
    InvalidateRibbon
End Sub
