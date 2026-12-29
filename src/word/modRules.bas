Attribute VB_Name = "modRules"
Option Explicit

' Toan bo thong so the thuc tap trung tai day de de doi chieu, sua khi van ban huong dan thay doi.
' - Khoi dang: HD 05-HD/VPTW ngay 27/5/2026 (Phu luc 2) va Qd 399-Qd/TW ngay 09/01/2026.
' - Chinh quyen, Cong an, Quan doi, MTTQ: Nghi dinh 30/2020/Nd-CP (Phu luc I).
' don vi: le tinh bang mm, co chu tinh bang pt.

Public Const BODY_FONT As String = "Times New Roman"
' Vi tri chu "Kinh gui:" / "Kinh trinh:" tinh tu le trai (cm), theo yeu cau don vi.
Public Const KINHGUI_LEFT_CM As Double = 5

Public Type TProfile
    block As Long
    isParty As Boolean
    reduced As Boolean
    MarginTopMm As Single
    MarginBottomMm As Single
    MarginLeftMm As Single
    MarginRightMm As Single
    BodySize As Single
    FirstIndentCm As Single
    SpaceBefore As Single
    MottoSize As Single         ' dANG CONG SAN VIET NAM / Quoc hieu
    SubMottoSize As Single      ' Tieu ngu (chi khoi Nha nuoc)
    ParentSize As Single        ' Ten co quan cap tren
    AgencySize As Single        ' Ten co quan ban hanh
    NumberSize As Single        ' So, ky hieu
    DateSize As Single          ' dia danh, ngay thang
    DateSpaceBefore As Single   ' Khoang cach tren dong ngay thang (duoi Tieu ngu)
    TitleSize As Single         ' Ten loai van ban
    ExtractSize As Single       ' Trich yeu
    VvSize As Single            ' Trich yeu cong van (V/v)
    VvItalic As Boolean
    KinhGuiSize As Single
    SignSize As Single
    RecvLabelSize As Single     ' "Noi nhan:"
    RecvLabelBold As Boolean
    RecvLabelItalic As Boolean
    RecvLabelUnderline As Boolean
    RecvListSize As Single
    LeftColMm As Single         ' do rong mac dinh cot ten co quan trong bang tieu de
    PageNumSize As Single
    LineExactly As Single       ' > 0: gian dong Exactly (pt); 0: dong don
    LineMultiple As Single      ' > 0: gian dong boi so (VD 1.15 dong)
    FixOrphan As Boolean        ' gom chu le cuoi doan
    KinhGuiItalic As Boolean
    PositionBold As Boolean     ' Chuc vu nguoi ky in dam?
End Type

Public Function GetProfile(ByVal block As Long, ByVal reduced As Boolean) As TProfile
    Dim f As TProfile
    f.block = block
    f.isParty = IsPartyBlock(block)
    f.reduced = reduced

    f.MarginTopMm = 20
    f.MarginBottomMm = 20
    f.MarginLeftMm = 30
    f.MarginRightMm = 15
    f.BodySize = 14
    f.FirstIndentCm = 1.27
    f.SpaceBefore = 6
    f.KinhGuiSize = 14
    f.SignSize = 14
    f.PageNumSize = 14

    If f.isParty Then
        f.MottoSize = 15
        f.SubMottoSize = 15
        f.ParentSize = 14
        f.AgencySize = 14
        f.NumberSize = 14
        f.DateSize = 14
        f.TitleSize = 15
        f.ExtractSize = 14
        f.FirstIndentCm = 1          ' HD 05: lui dau dong khoang 10 mm
        f.LineExactly = 18           ' HD 05: gian dong 18-22pt Exactly
        f.KinhGuiItalic = True       ' "Kinh gui", "Kinh trinh": in thuong, nghieng
        f.PositionBold = False       ' Chuc vu nguoi ky: in hoa, dung (khong dam)
        f.VvSize = 12
        f.VvItalic = True
        f.RecvLabelSize = 14
        f.RecvLabelBold = False
        f.RecvLabelItalic = False
        f.RecvLabelUnderline = True
        f.RecvListSize = 12
        f.LeftColMm = 80
    Else
        f.MottoSize = IIf(reduced, 12, 13)
        f.SubMottoSize = IIf(reduced, 13, 14)
        f.ParentSize = IIf(reduced, 12, 13)
        f.AgencySize = IIf(reduced, 12, 13)
        f.NumberSize = 13
        f.DateSize = IIf(reduced, 13, 14)
        f.TitleSize = 14
        f.ExtractSize = 14
        f.LineExactly = 0
        f.KinhGuiItalic = False
        f.PositionBold = True
        f.VvSize = 13                ' trich yeu duoi so (V/v): co 13 (chon 13-14 o Tuy chon), dung
        f.VvItalic = False
        f.DateSpaceBefore = 6        ' hang so + ngay thang cach hang tren 6pt (16pt cong duong ke duoi Tieu ngu thi qua xa: 22/12/2026)
        f.RecvLabelSize = 12
        f.RecvLabelBold = True
        f.RecvLabelItalic = True
        f.RecvLabelUnderline = False
        f.RecvListSize = 11
        f.LeftColMm = 62
    End If
    f.FixOrphan = True
    ApplyUnitOptions f              ' tuy chon the thuc cua don vi dang chon (modOptions)
    GetProfile = f
End Function

Public Function MmToPt(ByVal mm As Double) As Single
    MmToPt = mm * 72# / 25.4
End Function

Public Function CmToPt(ByVal cm As Double) As Single
    CmToPt = cm * 72# / 2.54
End Function

' ============================================================ Mau van ban
' Moi dong: Nhan tren menu | TEN LOAI | ky hieu (trong so van ban) | dang noi dung (xem modTemplates).
' Ky hieu theo Phu luc III Nd 30/2020/Nd-CP va huong dan cua dang (Quy dinh: Qdi, Thong tri: TT).

Private Function TemplateList(ByVal grp As String) As Variant
    Select Case grp
        Case "DANG"
            TemplateList = Array( _
                U("Ngh\u1ECB quy\u1EBFt|NGH\u1ECA QUY\u1EBET|NQ|NQ"), U("Quy\u1EBFt \u0111\u1ECBnh|QUY\u1EBET \u0110\u1ECANH|Q\u0110|QD"), U("K\u1EBF ho\u1EA1ch|K\u1EBE HO\u1EA0CH|KH|KH"), _
                U("B\u00E1o c\u00E1o|B\u00C1O C\u00C1O|BC|BC"), U("Th\u00F4ng b\u00E1o|TH\u00D4NG B\u00C1O|TB|TB"), U("T\u1EDD tr\u00ECnh|T\u1EDC TR\u00CCNH|TTr|TTR"), _
                U("C\u00F4ng v\u0103n|C\u00D4NG V\u0102N|CV|CV"), U("Gi\u1EA5y m\u1EDDi|GI\u1EA4Y M\u1EDCI|GM|GM"), U("Bi\u00EAn b\u1EA3n|BI\u00CAN B\u1EA2N|BB|BB"), _
                U("Quy \u0111\u1ECBnh|QUY \u0110\u1ECANH|Q\u0110i|QDI"), U("Quy ch\u1EBF|QUY CH\u1EBE|QC|QC"), U("Ch\u1EC9 th\u1ECB|CH\u1EC8 TH\u1ECA|CT|CT"), _
                U("K\u1EBFt lu\u1EADn|K\u1EBET LU\u1EACN|KL|KL"), U("H\u01B0\u1EDBng d\u1EABn|H\u01AF\u1EDANG D\u1EAAN|HD|HD"), U("Ch\u01B0\u01A1ng tr\u00ECnh|CH\u01AF\u01A0NG TR\u00CCNH|CTr|CTR"), _
                U("Th\u00F4ng tri|TH\u00D4NG TRI|TT|TTRI"), U("\u0110\u1EC1 \u00E1n|\u0110\u1EC0 \u00C1N|\u0110A|DA"), U("Gi\u1EA5y gi\u1EDBi thi\u1EC7u|GI\u1EA4Y GI\u1EDAI THI\u1EC6U|GGT|GGT"))
        Case "MTTQ"
            TemplateList = Array( _
                U("K\u1EBF ho\u1EA1ch|K\u1EBE HO\u1EA0CH|KH|KH"), U("B\u00E1o c\u00E1o|B\u00C1O C\u00C1O|BC|BC"), U("Th\u00F4ng b\u00E1o|TH\u00D4NG B\u00C1O|TB|TB"), _
                U("C\u00F4ng v\u0103n|C\u00D4NG V\u0102N|CV|CV"), U("Gi\u1EA5y m\u1EDDi|GI\u1EA4Y M\u1EDCI|GM|GM"), U("T\u1EDD tr\u00ECnh|T\u1EDC TR\u00CCNH|TTr|TTR"), _
                U("Quy\u1EBFt \u0111\u1ECBnh|QUY\u1EBET \u0110\u1ECANH|Q\u0110|QD"), U("Ch\u01B0\u01A1ng tr\u00ECnh ph\u1ED1i h\u1EE3p|CH\u01AF\u01A0NG TR\u00CCNH PH\u1ED0I H\u1EE2P|CTrPH|CTRPH"), _
                U("H\u01B0\u1EDBng d\u1EABn|H\u01AF\u1EDANG D\u1EAAN|HD|HD"), U("Ngh\u1ECB quy\u1EBFt h\u1ED9i ngh\u1ECB|NGH\u1ECA QUY\u1EBET|NQ|NQHN"), _
                U("Bi\u00EAn b\u1EA3n|BI\u00CAN B\u1EA2N|BB|BB"), U("Gi\u1EA5y gi\u1EDBi thi\u1EC7u|GI\u1EA4Y GI\u1EDAI THI\u1EC6U|GGT|GGT"))
        Case Else
            TemplateList = Array( _
                U("Quy\u1EBFt \u0111\u1ECBnh|QUY\u1EBET \u0110\u1ECANH|Q\u0110|QD"), U("K\u1EBF ho\u1EA1ch|K\u1EBE HO\u1EA0CH|KH|KH"), U("B\u00E1o c\u00E1o|B\u00C1O C\u00C1O|BC|BC"), _
                U("Th\u00F4ng b\u00E1o|TH\u00D4NG B\u00C1O|TB|TB"), U("T\u1EDD tr\u00ECnh|T\u1EDC TR\u00CCNH|TTr|TTR"), U("C\u00F4ng v\u0103n|C\u00D4NG V\u0102N|CV|CV"), _
                U("Gi\u1EA5y m\u1EDDi|GI\u1EA4Y M\u1EDCI|GM|GM"), U("Bi\u00EAn b\u1EA3n|BI\u00CAN B\u1EA2N|BB|BB"), _
                U("Quy\u1EBFt \u0111\u1ECBnh ban h\u00E0nh, ph\u00EA duy\u1EC7t v\u0103n b\u1EA3n|QUY\u1EBET \u0110\u1ECANH|Q\u0110|QDBH"), _
                U("Quy \u0111\u1ECBnh k\u00E8m theo quy\u1EBFt \u0111\u1ECBnh|QUY \u0110\u1ECANH||KEMQD"), U("Quy ch\u1EBF k\u00E8m theo quy\u1EBFt \u0111\u1ECBnh|QUY CH\u1EBE||KEMQD"), _
                U("H\u01B0\u1EDBng d\u1EABn|H\u01AF\u1EDANG D\u1EAAN|HD|HD"), U("Ch\u01B0\u01A1ng tr\u00ECnh|CH\u01AF\u01A0NG TR\u00CCNH|CTr|CTR"), _
                U("Quy\u1EBFt \u0111\u1ECBnh \u1EE7y quy\u1EC1n|QUY\u1EBET \u0110\u1ECANH|Q\u0110|QDUQ"), U("Gi\u1EA5y gi\u1EDBi thi\u1EC7u|GI\u1EA4Y GI\u1EDAI THI\u1EC6U|GGT|GGT"), _
                U("C\u00F4ng \u0111i\u1EC7n|C\u00D4NG \u0110I\u1EC6N|C\u0110|CD"), U("Phi\u1EBFu chuy\u1EC3n|PHI\u1EBEU CHUY\u1EC2N|PC|PC"), _
                U("Ngh\u1ECB quy\u1EBFt (c\u00E1 bi\u1EC7t)|NGH\u1ECA QUY\u1EBET|NQ|NQCB"), U("Ch\u1EC9 th\u1ECB|CH\u1EC8 TH\u1ECA|CT|CT"), _
                U("Gi\u1EA5y ngh\u1EC9 ph\u00E9p|GI\u1EA4Y NGH\u1EC8 PH\u00C9P|GNP|GNP"))
    End Select
End Function

Public Function TemplateCount(ByVal grp As String) As Long
    TemplateCount = UBound(TemplateList(grp)) + 1
End Function

Public Sub GetTemplateInfo(ByVal grp As String, ByVal idx As Long, ByRef label As String, _
                           ByRef typeName As String, ByRef code As String, ByRef kind As String)
    Dim lst As Variant, parts() As String
    label = "": typeName = "": code = "": kind = ""
    lst = TemplateList(grp)
    If idx < 1 Or idx > UBound(lst) + 1 Then Exit Sub
    parts = Split(lst(idx - 1), "|")
    label = parts(0): typeName = parts(1): code = parts(2): kind = parts(3)
End Sub
