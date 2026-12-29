Attribute VB_Name = "modExcelRibbon"
Option Explicit

Private mRibbon As Object

Public Sub RibbonOnLoad(ByVal ribbon As Object)
    Set mRibbon = ribbon
End Sub

Public Sub RibbonChuanHoaIn(ByVal control As Object)
    NormalizePrint
End Sub

Public Sub RibbonChuanHoaMoiSheet(ByVal control As Object)
    NormalizeAllSheets
End Sub

Public Sub RibbonHoanTacIn(ByVal control As Object)
    UndoPrintNormalization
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
    ShowFeedback "Excel " & Application.Version
End Sub
