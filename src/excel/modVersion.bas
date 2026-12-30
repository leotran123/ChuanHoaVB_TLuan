Attribute VB_Name = "modVersion"
Option Explicit

' Tep nay duoc build.ps1 dien phien ban va kho phat hanh khi dong goi.
Public Const APP_VERSION As String = "2.6.1"
' Kho GitHub chua ban phat hanh, dang "chu-so-huu/ten-kho" (cac nut mo trang phat hanh).
Public Const UPDATE_REPO As String = "leotran123/ChuanHoaVB_TLuan"

Public Function AppTitle() As String
    AppTitle = U("Th\u1EC3 th\u1EE9c v\u0103n b\u1EA3n")
End Function

' Dong ghi tac gia, hien o cuoi moi hop thong bao cua add-in.
Public Function AppCredit() As String
    AppCredit = U("T'Luan 0903533468 - Ph\u00F2ng Kinh t\u1EBF, UBND x\u00E3 Ia Ly")
End Function
