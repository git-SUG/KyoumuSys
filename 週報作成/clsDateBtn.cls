VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsDateBtn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' frmDatePick の日付ボタン1つ分（クリックをフォームに伝える）
Public WithEvents Btn As MSForms.CommandButton
Public Owner As frmDatePick

Private Sub Btn_Click()
    Owner.DayClicked CLng(Btn.Tag)
End Sub
