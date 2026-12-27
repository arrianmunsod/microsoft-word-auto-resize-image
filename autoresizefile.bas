Attribute VB_Name = "Module1"

Option Explicit

' =========================================================
' WORD IMAGE AUTO-RESIZE
' SINGLE MODULE IMPLEMENTATION
' =========================================================

Private Const APP_NAME As String = "WordImageAutoResize"
Private Const SECTION_NAME As String = "Settings"
Private Const KEY_NAME As String = "Enabled"

' =========================================================
' STARTUP
' =========================================================

Public Sub AutoExec()

    InitializeImageAutoResize

End Sub

Public Sub InitializeImageAutoResize()

    ThisDocument.InitializeEvents

End Sub

' =========================================================
' TOGGLE SETTINGS
' =========================================================

Public Function ImageAutoResizeEnabled() As Boolean

    ImageAutoResizeEnabled = _
        (GetSetting(APP_NAME, SECTION_NAME, KEY_NAME, "1") = "1")

End Function

Public Sub ToggleImageAutoResize()

    If ImageAutoResizeEnabled() Then

        SaveSetting APP_NAME, SECTION_NAME, KEY_NAME, "0"

        MsgBox "Image Auto-Resize is now OFF.", _
            vbInformation, "Image Auto-Resize"

    Else

        SaveSetting APP_NAME, SECTION_NAME, KEY_NAME, "1"

        MsgBox "Image Auto-Resize is now ON.", _
            vbInformation, "Image Auto-Resize"

    End If

End Sub

' =========================================================
' AUTOMATIC IMAGE RESIZING
' =========================================================

Public Sub FitSelectedImageInTableCell(ByVal Sel As Selection)

    Static IsBusy As Boolean

    On Error GoTo SafeExit

    If IsBusy Then Exit Sub
    If Not ImageAutoResizeEnabled() Then Exit Sub
    If Sel.InlineShapes.Count = 0 Then Exit Sub

    Dim shp As InlineShape
    Dim tblCell As Cell

    Dim cellW As Single
    Dim cellH As Single

    Dim availW As Single
    Dim availH As Single

    Dim margin As Single

    Dim ratio As Double
    Dim newW As Single
    Dim newH As Single

    Dim cellRange As Range

    IsBusy = True

    ' Get selected picture
    Set shp = Sel.InlineShapes(1)

    ' Ensure picture is inside a table
    If shp.Range.Cells.Count = 0 Then GoTo SafeExit

    Set tblCell = shp.Range.Cells(1)

    ' Get cell dimensions
    cellW = tblCell.Width
    cellH = tblCell.Height

    ' 1.5-point margin
    margin = 1.5

    ' Available space
    availW = cellW - (margin * 2)
    availH = cellH - (margin * 2)

    If availW <= 0 Or availH <= 0 Then GoTo SafeExit

    ' Preserve aspect ratio
    ratio = shp.Width / shp.Height

    ' Determine limiting dimension
    If (availW / availH) < ratio Then

        newW = availW
        newH = newW / ratio

    Else

        newH = availH
        newW = newH * ratio

    End If

    ' Resize picture
    With shp

        .LockAspectRatio = msoTrue
        .Width = newW
        .Height = newH

    End With

    ' Center horizontally
    Set cellRange = shp.Range.Paragraphs(1).Range

    cellRange.ParagraphFormat.Alignment = _
        wdAlignParagraphCenter

    ' Center vertically
    tblCell.VerticalAlignment = wdCellAlignVerticalCenter

SafeExit:

    IsBusy = False

End Sub


