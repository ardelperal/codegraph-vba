Attribute VB_Name = "ModMain"
Option Compare Database
Option Explicit

' Issue #344 fixture: the standard module. See __tests__/vba-dead-code.test.ts
' for what each procedure covers.

Public Sub Entry()
    Dim shape As IShape
    Set shape = New Circle
    shape.Draw
    UsedHelper
    Dim anything As Object
    Debug.Print anything.LateBalance
End Sub

Private Sub UsedHelper()
    Debug.Print "used"
End Sub

Private Sub TrulyDead(ByVal count As Long)
    On Error GoTo Fail
    Debug.Print count
    Exit Sub
Fail:
    Debug.Print "fail"
End Sub

Public Function CalcTotal(ByVal id As Long) As Double
    CalcTotal = id * 2
End Function

Public Function CustomerLabel(ByVal id As Long) As String
    CustomerLabel = "C" & id
End Function

Public Function OpenOrders() As Boolean
    OpenOrders = True
End Function

' A dead Function that assigns its own return value and names itself in its
' error message: only its own body writes the name, so it is still dead.
Private Function SelfNamed() As String
    On Error GoTo Fail
    SelfNamed = "x"
    Exit Function
Fail:
    SelfNamed = "El metodo SelfNamed ha fallado"
End Function

' Only a comment names this one elsewhere: a comment is not a call.
' SelfCommented
Private Sub SelfCommented()
    Debug.Print "comment"
End Sub

' Called by Application.Run from a string, which the mention rule still honours.
Private Sub RunByName()
    Debug.Print "run"
End Sub

Public Sub Runner()
    Application.Run "RunByName"
End Sub

' No access modifier: in a standard module that is Public by default.
Sub Implicita()
    Debug.Print "implicit"
End Sub

' A comment that continues onto the next line with " _" is still a comment, _
  so this line naming ContinuedTarget is not a call.
Private Sub ContinuedTarget()
    Debug.Print "continued": Rem RemTarget is named only in this Rem comment
End Sub

Private Sub RemTarget()
    Debug.Print "rem"
End Sub

' Called only from the code of Form_Orphan.form.txt, which has no .cls of its own.
Public Sub OrphanTarget()
    Debug.Print "orphan"
End Sub
