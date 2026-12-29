Attribute VB_Name = "modUpdate"
Option Explicit

' Nut Cap nhat, Cac phien ban, Ung ho, Gop y (cua so frmThongTin).
' Tu ban 2.6.0 add-in KHONG dung mang: khong hoi ban moi, khong tai, khong tu cai (phan mem diet virus coi do la dau hieu xau).
' Cac nut chi mo trang web bang trinh duyet, nguoi dung tu xem, tu tai. dung them lai, xem CLAUDE.md.

' Tai khoan nhan ung ho (hien duoi ma QR o nut Ung ho)
Public Const DONATE_ACC As String = ""
Public Const DONATE_NAME As String = "T'LUAN"
Public Const FEEDBACK_ZALO As String = "0903533468"

' Huong dan cac buoc cap nhat va nut mo trang tai.
Public Sub ShowUpdateGuide()
    If frmThongTin.Visible Then Unload frmThongTin
    frmThongTin.Setup "tb_cn", ""
    frmThongTin.show vbModal
End Sub

Public Function UpdateSteps() As String
    UpdateSteps = U("1. B\u1EA5m M\u1EDF trang t\u1EA3i. Tr\u00ECnh duy\u1EC7t m\u1EDF trang ph\u00E1t h\u00E0nh, c\u00F3 ghi s\u1ED1 v\u00E0 n\u1ED9i dung c\u1EE7a b\u1EA3n m\u1EDBi nh\u1EA5t.") & vbCrLf & vbCrLf & _
                  U("2. S\u1ED1 b\u1EA3n tr\u00EAn trang l\u1EDBn h\u01A1n ") & APP_VERSION & U(" th\u00EC t\u1EA3i t\u1EC7p ChuanHoaVB_TLuan.zip \u1EDF m\u1EE5c Assets.") & vbCrLf & vbCrLf & _
                  U("3. Chu\u1ED9t ph\u1EA3i v\u00E0o t\u1EC7p v\u1EEBa t\u1EA3i > Properties > t\u00EDch Unblock > OK, r\u1ED3i chu\u1ED9t ph\u1EA3i > Extract All \u0111\u1EC3 gi\u1EA3i n\u00E9n.") & vbCrLf & vbCrLf & _
                  U("4. L\u01B0u v\u0103n b\u1EA3n, \u0111\u00F3ng h\u1EBFt Word v\u00E0 Excel.") & vbCrLf & vbCrLf & _
                  U("5. B\u1EA5m hai l\u1EA7n v\u00E0o t\u1EC7p CaiDat trong th\u01B0 m\u1EE5c v\u1EEBa gi\u1EA3i n\u00E9n. Th\u1EA5y ""Cai dat xong"" l\u00E0 \u0111\u01B0\u1EE3c.")
End Function

' ============================================================ Cac phien ban, Ung ho, Gop y (nut tren Ribbon Word va Excel)

Public Sub ShowVersionHistory()
    OpenUrl "https://github.com/" & UPDATE_REPO & "/releases"
End Sub

Public Sub ShowDonate()
    frmThongTin.Setup "tb_uh", ""
    frmThongTin.show vbModeless
End Sub

' Gop y: go noi dung -> sao chep (kem phien ban, Word / Excel) -> mo Zalo cua tac gia, nguoi dung dan (Ctrl+V) roi gui.
' Khong gui kem van ban dang mo (van ban co quan co the co noi dung noi bo).
Public Sub ShowFeedback(ByVal appInfo As String)
    frmThongTin.Setup "tb_gy", appInfo
    frmThongTin.show vbModeless
End Sub

' Mo trang web bang trinh duyet mac dinh.
Public Sub OpenUrl(ByVal url As String)
    On Error Resume Next
    CreateObject("Shell.Application").ShellExecute url
End Sub

