Attribute VB_Name = "clsUiHit"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' Nhan bam chuot / re chuot cua mot nhan tao bang ma tren form (so nhan thay doi nen khong khai bao WithEvents
' tung cai trong form). Goi lai form: Owner.UiHitClick Key / Owner.UiHitHover Key.

Public WithEvents Lbl As MSForms.label
Attribute Lbl.VB_VarHelpID = -1
Public Owner As Object
Public key As String

Private Sub Lbl_Click()
    If Not Owner Is Nothing Then Owner.UiHitClick key
End Sub

Private Sub Lbl_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    If Not Owner Is Nothing Then Owner.UiHitHover key
End Sub
