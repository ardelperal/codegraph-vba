VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Circle"
Option Compare Database
Option Explicit

Implements IShape

Private WithEvents m_btn As CommandButton

' Class event: VBA calls it when the object is created.
Private Sub Class_Initialize()
    Set m_btn = Nothing
End Sub

' Implements member: reached through IShape.Draw, never by its own name.
Private Sub IShape_Draw()
    Debug.Print "circle"
End Sub

' WithEvents handler for a control class outside the project.
Private Sub m_btn_Click()
    Debug.Print "click"
End Sub
