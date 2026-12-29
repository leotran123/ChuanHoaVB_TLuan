Attribute VB_Name = "modUiWin"
Option Explicit

' Trang tri cua so UserForm: tieu de co dau (SetWindowTextW), Windows 11: bo tron goc, thanh tieu de cung mau nen
' (DwmSetWindowAttribute; Windows 10 khong ho tro thi bo qua, khong bao loi).

Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
' Cua so UserForm la cua so ANSI: SetWindowTextW van doi chu co dau thanh "?". Gui thang WM_SETTEXT qua
' DefWindowProcW thi giu duoc Unicode.
Private Declare PtrSafe Function DefWindowProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal msg As Long, _
                                                              ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Const WM_SETTEXT As Long = &HC
Private Declare PtrSafe Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hWnd As LongPtr, ByVal attr As Long, _
                                                                     ByRef pv As Long, ByVal cb As Long) As Long

Private Const DWMWA_WINDOW_CORNER_PREFERENCE As Long = 33
Private Const DWMWA_BORDER_COLOR As Long = 34
Private Const DWMWA_CAPTION_COLOR As Long = 35
Private Const DWMWA_TEXT_COLOR As Long = 36
Private Const DWMWCP_ROUND As Long = 2

Public Const UI_CAPTION_BG As Long = &HFBF1EA      ' mau thanh tieu de (BGR), hop nen kinh
Public Const UI_CAPTION_TEXT As Long = &H33261F

' asciiCaption: Caption tam (khong dau) dat cho form de tim cua so; title: tieu de hien thi (co dau).
Public Sub StyleFormWindow(ByVal asciiCaption As String, ByVal title As String)
    Dim h As LongPtr, v As Long
    On Error Resume Next
    h = FindWindowA("ThunderDFrame", asciiCaption)
    If h = 0 Then h = FindWindowA(vbNullString, asciiCaption)
    If h = 0 Then Exit Sub
    DefWindowProcW h, WM_SETTEXT, 0, StrPtr(title)
    v = DWMWCP_ROUND: DwmSetWindowAttribute h, DWMWA_WINDOW_CORNER_PREFERENCE, v, 4
    v = UI_CAPTION_BG: DwmSetWindowAttribute h, DWMWA_CAPTION_COLOR, v, 4
    v = UI_CAPTION_TEXT: DwmSetWindowAttribute h, DWMWA_TEXT_COLOR, v, 4
    v = &HE6DCD2: DwmSetWindowAttribute h, DWMWA_BORDER_COLOR, v, 4
End Sub

' Chep chu vao bo nho tam (de dan bang Ctrl+V) qua mot o chu phu nam ngoai khung cua cua so f, roi dan thu de chac la da chep duoc.
' f phai dANG HIEN: o chu tren cua so chua hien thi Copy khong lam gi ma cung khong bao loi.
' Bo nho tam vua doi la chuong trinh khac (gia lap dien thoai, dieu khien tu xa...) mo ra doc trong choc lat, Copy / Paste dung luc do bao
' "OpenClipboard Failed" -> cho roi lam lai, toi da khoang 2 giay. (MSForms.DataObject tren Windows 10/11 hay chep ra chuoi rong.)
Public Function CopyTextToClipboard(ByVal f As Object, ByVal s As String) As Boolean
    Static busy As Boolean
    Dim a As MSForms.TextBox, b As MSForms.TextBox, i As Long, t As Single, copied As Boolean, got As String
    If busy Then Exit Function          ' bam lan nua trong luc dang cho
    busy = True
    On Error Resume Next
    Set a = f.Controls.Add("Forms.TextBox.1", "tChep")
    Set b = f.Controls.Add("Forms.TextBox.1", "tDan")
    a.Left = -500: b.Left = -500
    a.MultiLine = True: b.MultiLine = True
    a.text = s
    For i = 1 To 40
        If Not copied Then
            Err.Clear
            a.SelStart = 0
            a.SelLength = a.TextLength
            a.Copy
            copied = (Err.Number = 0)
        End If
        If copied Then
            Err.Clear
            b.text = ""
            b.Paste
            If Err.Number = 0 Then
                got = b.text
                If got = a.text Then CopyTextToClipboard = True: Exit For
                copied = False          ' dan ra chu khac: chua chep duoc, chep lai
            End If
        End If
        t = Timer
        Do
            DoEvents
        Loop Until Timer - t > 0.05 Or Timer < t
    Next i
    f.Controls.Remove "tChep"
    f.Controls.Remove "tDan"
    busy = False
End Function

' Lay anh nen cho o Image. Anh (src/<app>/anh, src/shared/anh) duoc build.ps1 dat san vao form frmAnh, moi anh mot o cung ten.
Public Function LoadArt(ByVal img As Object, ByVal name As String) As Boolean
    On Error GoTo Fail
    Set img.Picture = frmAnh.Controls(name).Picture
    LoadArt = True
    Exit Function
Fail:
    LoadArt = False
End Function

' Co chu cho o tren form: lam tron ve boi so 1,5 pt (= so diem anh nguyen o man hinh 100% va 150%).
' Co le nhu 9,5 pt thanh 19,5 diem anh o 150%, Windows lam tron luc len luc xuong: cung co ma dong to dong nho.
Public Function PixelSize(ByVal sz As Single) As Single
    PixelSize = Round(sz / 1.5) * 1.5
    If PixelSize < 1.5 Then PixelSize = 1.5
End Function
