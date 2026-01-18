VERSION 5.00
Begin VB.Form p_debug
  Caption = "ThuGie's Habbo-v1 Server - Mysql DB"
  ScaleMode = 1
  AutoRedraw = False
  FontTransparent = True
  BorderStyle = 2 'Sizable
  LinkTopic = "Form1"
  ClientLeft = 150
  ClientTop = 720
  ClientWidth = 7200
  ClientHeight = 4800
  StartUpPosition = 3 'Windows Default
  Begin VB.TextBox debuger
    Left = 0
    Top = 0
    Width = 7200
    Height = 4800
    TabIndex = 0
    MultiLine = -1  'True
    ScrollBars = 3  'Both
    Text = ""
  End
End

Attribute VB_Name = "p_debug"

Private Sub debuger_Change()
    ' Debug text changed
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    debuger.Width = Me.ScaleWidth
    debuger.Height = Me.ScaleHeight
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Cancel = 1
    Me.Hide
End Sub
