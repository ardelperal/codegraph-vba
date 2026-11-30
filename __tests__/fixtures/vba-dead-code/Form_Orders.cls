VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Orders"
Option Compare Database
Option Explicit

' Form-level event: wired to the form-layout node.
Private Sub Form_Load()
    Dim book As Ledger
    Set book = New Ledger
    Me.cmdSave.Caption = "Save"
End Sub

' Control event: wired to the cmdSave control.
Private Sub cmdSave_Click()
    Me.cmdSave.Caption = "Saved"
End Sub

' Control event procedure for a control the layout does not declare.
Private Sub txtGhost_AfterUpdate()
    Debug.Print "ghost"
End Sub
