Attribute VB_Name = "modProgress"
Option Explicit

' Cua so tien trinh khi Chuan hoa, Chi kiem tra (frmTienTrinh): phan tram + tung buoc dang lam.
' Chi hien khi nguoi dung bam nut (khong hien khi chay kiem thu, gSilent = True).
' NormalizeDocument goi ProgStep khi sang buoc moi, ProgSub(ti le) trong buoc dai (noi dung van ban).

Private mOn As Boolean
Private mStep As Long
Private mLast As Single
Private mCheck As Boolean           ' dang Chi kiem tra (khong phai Chuan hoa)

' Ten cac buoc, theo dung thu tu goi trong NormalizeDocument (Chi kiem tra: NormalizeDocument roi CheckDocument).
Public Function ProgStepNames() As Variant
    If mCheck Then
        ProgStepNames = Array(U("\u0110\u1ECDc b\u1EA3n sao \u1EA9n"), U("Ph\u1EA7n \u0111\u1EA7u v\u0103n b\u1EA3n"), U("N\u1ED9i dung v\u0103n b\u1EA3n"), U("Ch\u1EEF k\u00FD, n\u01A1i nh\u1EADn"), _
                              U("So c\u1EE1 ch\u1EEF, ki\u1EC3u ch\u1EEF"), U("So l\u1EC1, gi\u00E3n d\u00F2ng"), U("L\u1EADp danh s\u00E1ch"))
        Exit Function
    End If
    ProgStepNames = Array(U("Trang in, ph\u00F4ng ch\u1EEF"), U("B\u1EA3ng ti\u00EAu \u0111\u1EC1"), U("N\u1ED9i dung v\u0103n b\u1EA3n"), U("D\u1ECDn v\u0103n b\u1EA3n sao ch\u00E9p"), _
                          U("Ch\u1EEF k\u00FD, n\u01A1i nh\u1EADn"), U("S\u1ED1 trang"), U("R\u00E0 so\u00E1t th\u1EC3 th\u1EE9c"))
End Function

Public Sub ProgShow(ByVal docName As String, Optional ByVal checkOnly As Boolean = False)
    mOn = False
    mCheck = checkOnly
    mStep = 0
    mLast = 0
    If gSilent Then Exit Sub
    On Error GoTo Fail
    frmTienTrinh.Init docName, checkOnly
    frmTienTrinh.show vbModeless
    frmTienTrinh.Repaint
    mOn = True
    Exit Sub
Fail:
    mOn = False
End Sub

' Sang buoc thu idx (1..7).
Public Sub ProgStep(ByVal idx As Long)
    If Not mOn Then Exit Sub
    mStep = idx
    mLast = 0
    On Error Resume Next
    frmTienTrinh.SetStep idx, 0
    Refresh
End Sub

' Tien do trong buoc hien tai (0..1). Chi ve lai khi tang du 3% de khong lam cham.
Public Sub ProgSub(ByVal frac As Single)
    If Not mOn Then Exit Sub
    If frac < mLast + 0.03 And frac < 1 Then Exit Sub
    mLast = frac
    On Error Resume Next
    frmTienTrinh.SetStep mStep, frac
    Refresh
End Sub

Public Sub ProgClose()
    If Not mOn Then Exit Sub
    mOn = False
    On Error Resume Next
    frmTienTrinh.SetStep 99, 1
    Refresh
    Unload frmTienTrinh
End Sub

Private Sub Refresh()
    frmTienTrinh.Repaint
    DoEvents
End Sub
