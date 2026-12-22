VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDatePick 
   Caption         =   "週報作成：週の開始日"
   ClientHeight    =   4200
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4500
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "frmDatePick"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'===============================================================================
' 週の開始日を選ぶカレンダー（コントロールは実行時に作るので、部品の配置は不要）
'   ＜ ＞ で月を移動し、日付をクリックすると決定。月曜日は太字、最初の日付は黄色。
'===============================================================================
Private Const CELL_W As Single = 40
Private Const CELL_H As Single = 26
Private Const LEFT0 As Single = 10

Public Picked As Boolean
Public PickedDate As Date

Private viewMonth As Date                    ' 表示中の月の1日
Private initialDate As Date
Private lblPrompt As MSForms.Label
Private lblTitle As MSForms.Label
Private WithEvents btnPrev As MSForms.CommandButton
Private WithEvents btnNext As MSForms.CommandButton
Private WithEvents btnCancel As MSForms.CommandButton
Private dayBtns(1 To 42) As clsDateBtn
Private built As Boolean

' 初期の日付と案内文を渡す（Show の前に呼ぶ）
Public Sub Setup(ByVal initial As Date, ByVal prompt As String)
    Dim i As Long, lb As MSForms.Label, names As Variant
    initialDate = initial
    viewMonth = DateSerial(Year(initial), Month(initial), 1)
    Picked = False
    If Not built Then
        Me.Width = LEFT0 * 2 + CELL_W * 7 + 12
        Me.Height = 330
        Set lblPrompt = Me.Controls.Add("Forms.Label.1", "lblPrompt")
        lblPrompt.Move LEFT0, 8, CELL_W * 7, 44
        Set btnPrev = Me.Controls.Add("Forms.CommandButton.1", "btnPrev")
        btnPrev.Move LEFT0, 58, CELL_W, 22: btnPrev.Caption = "＜"
        Set lblTitle = Me.Controls.Add("Forms.Label.1", "lblTitle")
        lblTitle.Move LEFT0 + CELL_W, 60, CELL_W * 5, 20
        lblTitle.TextAlign = fmTextAlignCenter
        lblTitle.Font.Bold = True: lblTitle.Font.Size = 12
        Set btnNext = Me.Controls.Add("Forms.CommandButton.1", "btnNext")
        btnNext.Move LEFT0 + CELL_W * 6, 58, CELL_W, 22: btnNext.Caption = "＞"
        names = Array("月", "火", "水", "木", "金", "土", "日")
        For i = 0 To 6
            Set lb = Me.Controls.Add("Forms.Label.1", "lblWd" & i)
            lb.Move LEFT0 + CELL_W * i, 86, CELL_W, 16
            lb.Caption = names(i): lb.TextAlign = fmTextAlignCenter
            If i = 5 Then lb.ForeColor = RGB(0, 0, 200)
            If i = 6 Then lb.ForeColor = RGB(200, 0, 0)
        Next i
        For i = 1 To 42
            Set dayBtns(i) = New clsDateBtn
            Set dayBtns(i).Btn = Me.Controls.Add("Forms.CommandButton.1", "btnDay" & i)
            dayBtns(i).Btn.Move LEFT0 + CELL_W * ((i - 1) Mod 7), 104 + CELL_H * ((i - 1) \ 7), CELL_W, CELL_H
            Set dayBtns(i).Owner = Me
        Next i
        Set btnCancel = Me.Controls.Add("Forms.CommandButton.1", "btnCancel")
        btnCancel.Move LEFT0 + CELL_W * 5, 104 + CELL_H * 6 + 10, CELL_W * 2, 24
        btnCancel.Caption = "キャンセル": btnCancel.Cancel = True
        built = True
    End If
    lblPrompt.Caption = prompt
    ShowMonth
End Sub

' 表示中の月の日付を並べる（月曜はじまり・6週分）
Private Sub ShowMonth()
    Dim first As Date, d As Date, i As Long
    lblTitle.Caption = Year(viewMonth) & "年" & Month(viewMonth) & "月"
    first = viewMonth - (Weekday(viewMonth, vbMonday) - 1)
    For i = 1 To 42
        d = first + i - 1
        With dayBtns(i).Btn
            .Caption = Day(d)
            .Tag = CStr(CLng(d))
            .Font.Bold = (Weekday(d, vbMonday) = 1)
            If Month(d) <> Month(viewMonth) Then
                .ForeColor = RGB(160, 160, 160)
            ElseIf Weekday(d, vbMonday) = 7 Then
                .ForeColor = RGB(200, 0, 0)
            ElseIf Weekday(d, vbMonday) = 6 Then
                .ForeColor = RGB(0, 0, 200)
            Else
                .ForeColor = vbButtonText
            End If
            If d = initialDate Then .BackColor = RGB(255, 242, 150) Else .BackColor = vbButtonFace
        End With
    Next i
End Sub

Public Sub DayClicked(ByVal serial As Long)
    PickedDate = CDate(serial)
    Picked = True
    Me.Hide
End Sub

Private Sub btnPrev_Click()
    viewMonth = DateAdd("m", -1, viewMonth)
    ShowMonth
End Sub

Private Sub btnNext_Click()
    viewMonth = DateAdd("m", 1, viewMonth)
    ShowMonth
End Sub

Private Sub btnCancel_Click()
    Picked = False
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then    ' 右上の×：キャンセル扱い
        Cancel = True
        Picked = False
        Me.Hide
    End If
End Sub
