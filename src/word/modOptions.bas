Attribute VB_Name = "modOptions"
Option Explicit

' Tuy chon the thuc cua tung don vi ban hanh: chi cho chon trong khoang ma quy dinh cho phep.
' - Khoi dang (HD cua Van phong Trung uong): noi dung 14-15, ten loai 15-16, trich yeu 14-15,
'   gian dong chinh xac 18-22pt.
' - Khoi Nha nuoc (Nd 30/2020): noi dung 13-14, ten loai 13-14, trich yeu 13-14, Quoc hieu 12-13,
'   ten co quan 12-13; gian dong tu dong don toi 1,5 dong; gian doan toi thieu 6pt.
' - Chung: le tren, duoi 20-25 mm; trai 30-35 mm; phai 15-20 mm; lui dau dong 1-1,27 cm.
' Gia tri trong = mac dinh cua khoi; gia tri doc duoc ma khong nam trong danh sach thi bo qua.

Private mSkip As Boolean

Public Function OptionChoices(ByVal key As String, ByVal isParty As Boolean) As Variant
    Select Case key
        Case "OPT_BODY", "OPT_EXTRACT": OptionChoices = IIf(isParty, Array("14", "15"), Array("13", "14"))
        Case "OPT_TITLE": OptionChoices = IIf(isParty, Array("15", "16"), Array("13", "14"))
        Case "OPT_MOTTO", "OPT_AGENCY": OptionChoices = IIf(isParty, Array(), Array("12", "13"))
        Case "OPT_VV": OptionChoices = IIf(isParty, Array(), Array("13", "14"))
        Case "OPT_MTOP", "OPT_MBOTTOM": OptionChoices = Array("20", "22", "25")
        Case "OPT_MLEFT": OptionChoices = Array("30", "32", "35")
        Case "OPT_MRIGHT": OptionChoices = Array("15", "18", "20")
        Case "OPT_INDENT": OptionChoices = Array("1", "1.27")
        Case "OPT_SPACE": OptionChoices = Array("6", "9", "12")
        Case "OPT_LINE"
            If isParty Then
                OptionChoices = Array("E18", "E19", "E20", "E21", "E22")
            Else
                OptionChoices = Array("S", "M1.15", "M1.2", "M1.3", "M1.5", "E17", "E18")
            End If
        Case Else: OptionChoices = Array()
    End Select
End Function

' Gia tri dang luu cho don vi (da kiem tra hop le); "" neu dung mac dinh.
Public Function OptionValue(ByVal block As Long, ByVal key As String) As String
    Dim v As String, c As Variant
    v = GetUnit(block, key)
    If Len(v) = 0 Then Exit Function
    For Each c In OptionChoices(key, IsPartyBlock(block))
        If CStr(c) = v Then OptionValue = v: Exit Function
    Next c
End Function

Public Function OptionText(ByVal key As String, ByVal code As String) As String
    Select Case key
        Case "OPT_MTOP", "OPT_MBOTTOM", "OPT_MLEFT", "OPT_MRIGHT": OptionText = code & " mm"
        Case "OPT_INDENT": OptionText = Replace(code, ".", ",") & " cm"
        Case "OPT_SPACE": OptionText = code & " pt"
        Case "OPT_LINE"
            Select Case Left$(code, 1)
                Case "S": OptionText = U("D\u00F2ng \u0111\u01A1n")
                Case "M": OptionText = Replace(Mid$(code, 2), ".", ",") & U(" d\u00F2ng")
                Case "E": OptionText = U("Ch\u00EDnh x\u00E1c ") & Mid$(code, 2) & " pt"
            End Select
        Case Else: OptionText = code
    End Select
End Function

' Gia tri mac dinh cua khoi, dang ma nhu OptionChoices (de hien "Mac dinh (...)").
Public Function OptionDefault(ByVal block As Long, ByVal key As String) As String
    Dim f As TProfile
    mSkip = True
    f = GetProfile(block, False)
    mSkip = False
    Select Case key
        Case "OPT_BODY": OptionDefault = CStr(f.BodySize)
        Case "OPT_TITLE": OptionDefault = CStr(f.TitleSize)
        Case "OPT_EXTRACT": OptionDefault = CStr(f.ExtractSize)
        Case "OPT_VV": OptionDefault = CStr(f.VvSize)
        Case "OPT_MOTTO": OptionDefault = CStr(f.MottoSize)
        Case "OPT_AGENCY": OptionDefault = CStr(f.AgencySize)
        Case "OPT_MTOP": OptionDefault = CStr(f.MarginTopMm)
        Case "OPT_MBOTTOM": OptionDefault = CStr(f.MarginBottomMm)
        Case "OPT_MLEFT": OptionDefault = CStr(f.MarginLeftMm)
        Case "OPT_MRIGHT": OptionDefault = CStr(f.MarginRightMm)
        Case "OPT_INDENT": OptionDefault = Replace(CStr(f.FirstIndentCm), ",", ".")
        Case "OPT_SPACE": OptionDefault = CStr(f.SpaceBefore)
        Case "OPT_LINE"
            If f.LineExactly > 0 Then
                OptionDefault = "E" & f.LineExactly
            Else
                OptionDefault = "S"
            End If
    End Select
End Function

' Thong so mac dinh cua khoi, khong tinh tuy chon cua don vi (nut "Chi kiem tra").
Public Function DefaultProfile(ByVal block As Long) As TProfile
    mSkip = True
    DefaultProfile = GetProfile(block, False)
    mSkip = False
End Function

' Goi tu GetProfile: ap cac tuy chon da luu cua don vi dang chon trong khoi.
Public Sub ApplyUnitOptions(ByRef f As TProfile)
    Dim v As String
    If mSkip Then Exit Sub
    If f.block < BLOCK_DANG Or f.block > BLOCK_MTTQ Then Exit Sub
    On Error GoTo done

    v = OptionValue(f.block, "OPT_BODY")
    If Len(v) > 0 Then
        f.BodySize = Num(v)
        ' khoi dang: Kinh gui, quyen han, chuc vu, ho ten luon co 14 (HD 05), ke ca khi noi dung co 15
        If Not f.isParty Then f.KinhGuiSize = f.BodySize: f.SignSize = f.BodySize
    End If
    v = OptionValue(f.block, "OPT_TITLE"): If Len(v) > 0 Then f.TitleSize = Num(v)
    v = OptionValue(f.block, "OPT_EXTRACT"): If Len(v) > 0 Then f.ExtractSize = Num(v)
    v = OptionValue(f.block, "OPT_VV"): If Len(v) > 0 Then f.VvSize = Num(v)
    If Not f.reduced Then
        ' Ten co quan dai da ha co thi giu co da ha
        v = OptionValue(f.block, "OPT_MOTTO"): If Len(v) > 0 Then f.MottoSize = Num(v)
        v = OptionValue(f.block, "OPT_AGENCY"): If Len(v) > 0 Then f.AgencySize = Num(v): f.ParentSize = Num(v)
    End If
    v = OptionValue(f.block, "OPT_MTOP"): If Len(v) > 0 Then f.MarginTopMm = Num(v)
    v = OptionValue(f.block, "OPT_MBOTTOM"): If Len(v) > 0 Then f.MarginBottomMm = Num(v)
    v = OptionValue(f.block, "OPT_MLEFT"): If Len(v) > 0 Then f.MarginLeftMm = Num(v)
    v = OptionValue(f.block, "OPT_MRIGHT"): If Len(v) > 0 Then f.MarginRightMm = Num(v)
    v = OptionValue(f.block, "OPT_INDENT"): If Len(v) > 0 Then f.FirstIndentCm = Num(v)
    v = OptionValue(f.block, "OPT_SPACE"): If Len(v) > 0 Then f.SpaceBefore = Num(v)
    v = OptionValue(f.block, "OPT_LINE")
    Select Case Left$(v, 1)
        Case "S": f.LineExactly = 0: f.LineMultiple = 0
        Case "M": f.LineExactly = 0: f.LineMultiple = Num(Mid$(v, 2))
        Case "E": f.LineExactly = Num(Mid$(v, 2)): f.LineMultiple = 0
    End Select
    f.FixOrphan = (GetUnit(f.block, "OPT_ORPHAN") <> "0")
done:
End Sub

' Val() doc dau cham thap phan bat ke cai dat vung cua Windows.
Private Function Num(ByVal s As String) As Single
    Num = CSng(Val(s))
End Function

Public Sub ResetUnitOptions(ByVal block As Long)
    Dim k As Variant
    For Each k In UnitKeys()
        If Left$(CStr(k), 4) = "OPT_" Then SetUnit block, CStr(k), ""
    Next k
End Sub
