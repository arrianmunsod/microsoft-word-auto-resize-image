VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisDocument"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True

Option Explicit

' =========================================================
' WORD APPLICATION EVENT LISTENER
' =========================================================

Private WithEvents WordApp As Word.Application
Attribute WordApp.VB_VarHelpID = -1

' =========================================================
' INITIALIZE EVENTS
' =========================================================

Public Sub InitializeEvents()

    Set WordApp = Word.Application

End Sub

' =========================================================
' DETECT SELECTION CHANGES
' =========================================================

Private Sub WordApp_WindowSelectionChange(ByVal Sel As Selection)

    On Error Resume Next

    If Not ImageAutoResizeEnabled() Then Exit Sub

    If Sel.InlineShapes.Count > 0 Then

        FitSelectedImageInTableCell Sel

    End If

End Sub

