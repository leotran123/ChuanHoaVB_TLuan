Attribute VB_Name = "modUI"
Option Explicit

' Tien ich dung chung cho Word va Excel:
' - U(): giai ma chuoi tieng Viet do build.ps1 ma hoa dang \uXXXX
'   (VBA chi luu ma nguon theo bang ma ANSI nen khong chua truc tiep tieng Viet).
' - Msg(): hop thoai Unicode (MsgBox cua VBA khong hien thi duoc tieng Viet).
' - EncodeU(): ma hoa chuoi Unicode de luu an toan bang SaveSetting.

#If VBA7 Then
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr
#Else
Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As Long, ByVal lpText As Long, ByVal lpCaption As Long, ByVal uType As Long) As Long
Private Declare Function GetActiveWindow Lib "user32" () As Long
#End If

' Khi gSilent = True (chay kiem thu tu dong) khong hien hop thoai nao.
Public gSilent As Boolean
Public gLastMessage As String
Public gSettingsKey As String           ' rong: ngan that "TheThucVanBan"; ban kiem thu dat sang ngan rieng (TTVB_UseSettings)

' Ngan cau hinh cua add-in: HKCU\Software\VB and VBA Program Settings\<AppKey>.
' Kiem thu chuyen sang ngan rieng (TheThucVanBan_<duoi>) de khong bao gio dung toi Cai dat that cua nguoi dung.
Public Function AppKey() As String
    If Len(gSettingsKey) = 0 Then gSettingsKey = "TheThucVanBan"
    AppKey = gSettingsKey
End Function

Public Function U(ByVal s As String) As String
    Dim p As Long, q As Long, res As String
    q = InStr(1, s, "\u", vbBinaryCompare)
    If q = 0 Then
        U = s
        Exit Function
    End If
    p = 1
    Do
        q = InStr(p, s, "\u", vbBinaryCompare)
        If q = 0 Then
            res = res & Mid$(s, p)
            Exit Do
        End If
        res = res & Mid$(s, p, q - p) & ChrW(CLng("&H" & Mid$(s, q + 2, 4)))
        p = q + 6
    Loop
    U = res
End Function

Public Function EncodeU(ByVal s As String) As String
    Dim i As Long, code As Long, ch As String, res As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        code = AscW(ch) And &HFFFF&
        If code > 126 Or code = 92 Then
            res = res & "\u" & Right$("000" & Hex$(code), 4)
        Else
            res = res & ch
        End If
    Next i
    EncodeU = res
End Function

Public Function msg(ByVal text As String, Optional ByVal flags As Long = vbInformation, _
                    Optional ByVal title As String = "") As Long
    If Len(title) = 0 Then title = AppTitle()
    text = text & vbCrLf & vbCrLf & "---" & vbCrLf & AppCredit()
    gLastMessage = text
    If gSilent Then
        If (flags And 7) = vbYesNo Or (flags And 7) = vbYesNoCancel Then
            msg = vbNo
        Else
            msg = vbOK
        End If
        Exit Function
    End If
    msg = MessageBoxW(GetActiveWindow(), StrPtr(text), StrPtr(title), flags Or &H10000)
End Function
