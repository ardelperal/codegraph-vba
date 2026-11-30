Attribute VB_Name = "Test_ModMain"
Option Compare Database
Option Explicit

' Dysflow test-harness module: everything here is test code.

Public Sub Test_Entry()
    ArrangeHelper
End Sub

Private Sub ArrangeHelper()
    Debug.Print "arrange"
End Sub

Private Sub UnusedTestHelper()
    Debug.Print "unused"
End Sub
