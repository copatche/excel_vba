Attribute VB_Name = "HelloWorld"
Option Explicit

' Simple Hello World Macro for Excel VBA
' This subroutine displays a message box with "Hello World!"

Sub HelloWorld()
    MsgBox "Hello World!", vbInformation, "Hello World Program"
End Sub

' Alternative: Write to a cell
Sub HelloWorldToCell()
    ' Writes "Hello World!" to cell A1 of the active sheet
    ActiveSheet.Range("A1").Value = "Hello World!"
    ActiveSheet.Range("A1").Font.Bold = True
    ActiveSheet.Range("A1").Font.Size = 14
End Sub

' Alternative: Write to Immediate Window (for debugging)
Sub HelloWorldDebug()
    Debug.Print "Hello World!"
End Sub
