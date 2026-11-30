VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Ledger"
Option Compare Database
Option Explicit

' Read late-bound from ModMain, which declares no Ledger: no edge, and ModMain
' is not one of this file's dependents. Still a use.
Public Property Get LateBalance() As Double
    LateBalance = 1
End Property
