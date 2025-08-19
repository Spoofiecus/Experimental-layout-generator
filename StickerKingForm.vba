' StickerKingForm.vba
' This is the code-behind for the StickerKingForm UserForm.
' To use this code:
' 1. In the CorelDraw VBA Editor, create a UserForm and name it "StickerKingForm".
' 2. Add all the controls as specified in the implementation instructions.
' 3. Double-click the form to open its code view.
' 4. Copy and paste this entire file's content into that code window.

Option Explicit

' --- Form Initialization ---
' This code runs when the calculator form is opened.
Private Sub UserForm_Initialize()
    ' Set default values for the input fields
    Me.txtVinylCost.Value = "460.00"
    Me.txtVatRate.Value = "15"
    Me.txtStickerQuantity.Value = "1"

    ' Populate the material dropdown list
    With Me.cboMaterial
        .AddItem "Unspecified"
        .AddItem "Gloss"
        .AddItem "MATT"
        .ListIndex = 0 ' Set "Unspecified" as the default selection
    End With

    ' Define the column widths for the sticker list to keep it organized.
    Me.lstStickers.ColumnWidths = "60;60;60"
End Sub


' --- Sticker List Management ---

' Handles the "Add Sticker" button click
Private Sub btnAddSticker_Click()
    Dim width As String, height As String, quantity As String

    width = Me.txtStickerWidth.Value
    height = Me.txtStickerHeight.Value
    quantity = Me.txtStickerQuantity.Value

    ' Basic validation to ensure inputs are numbers greater than zero
    If Not IsNumeric(width) Or CDbl(width) <= 0 Then
        MsgBox "Please enter a valid width.", vbExclamation, "Invalid Input"
        Me.txtStickerWidth.SetFocus
        Exit Sub
    End If

    If Not IsNumeric(height) Or CDbl(height) <= 0 Then
        MsgBox "Please enter a valid height.", vbExclamation, "Invalid Input"
        Me.txtStickerHeight.SetFocus
        Exit Sub
    End If

    If Not IsNumeric(quantity) Or CLng(quantity) <= 0 Then
        MsgBox "Please enter a valid quantity.", vbExclamation, "Invalid Input"
        Me.txtStickerQuantity.SetFocus
        Exit Sub
    End If

    ' Add the new sticker's dimensions and quantity to the list
    With Me.lstStickers
        .AddItem
        .List(.ListCount - 1, 0) = width
        .List(.ListCount - 1, 1) = height
        .List(.ListCount - 1, 2) = quantity
    End With

    ' Clear the input fields to prepare for the next entry
    Me.txtStickerWidth.Value = ""
    Me.txtStickerHeight.Value = ""
    Me.txtStickerQuantity.Value = "1"
    Me.txtStickerWidth.SetFocus
End Sub

' Handles the "Remove Selected Sticker" button click
Private Sub btnRemoveSticker_Click()
    ' Check if a sticker is actually selected
    If Me.lstStickers.ListIndex = -1 Then
        MsgBox "Please select a sticker from the list to remove.", vbInformation, "No Selection"
        Exit Sub
    End If

    ' Remove the selected item from the list
    Me.lstStickers.RemoveItem Me.lstStickers.ListIndex
End Sub


' --- Main Actions ---

' Handles the "Calculate Prices" button click
Private Sub btnCalculate_Click()
    ' --- 1. Data Collection and Validation ---
    Dim stickers As New Collection
    Dim i As Long

    If Me.lstStickers.ListCount = 0 Then
        MsgBox "Please add at least one sticker to calculate.", vbInformation, "No Stickers"
        Exit Sub
    End If

    ' Collect all sticker data from the listbox into a Collection object
    For i = 0 To Me.lstStickers.ListCount - 1
        ' Combine sticker data into a semicolon-delimited string for easy processing
        Dim stickerData As String
        stickerData = Me.lstStickers.List(i, 0) & ";" & Me.lstStickers.List(i, 1) & ";" & Me.lstStickers.List(i, 2)
        stickers.Add stickerData
    Next i

    Dim vinylCost As Double, vatRate As Double
    If IsNumeric(Me.txtVinylCost.Value) Then
        vinylCost = CDbl(Me.txtVinylCost.Value)
    Else
        MsgBox "Invalid Vinyl Cost.", vbExclamation, "Invalid Input"
        Exit Sub
    End If

    If IsNumeric(Me.txtVatRate.Value) Then
        vatRate = CDbl(Me.txtVatRate.Value)
    Else
        MsgBox "Invalid VAT Rate.", vbExclamation, "Invalid Input"
        Exit Sub
    End If

    Dim includeVat As Boolean, roundedCorners As Boolean
    includeVat = Me.chkIncludeVat.Value
    roundedCorners = Me.chkRoundedCorners.Value

    Dim material As String
    material = Me.cboMaterial.Value

    ' --- 2. Call the Logic Module to Generate the Quote ---
    Dim quote As String
    ' The actual calculation is done by the GenerateQuote function in the StickerKingLogic module
    quote = StickerKingLogic.GenerateQuote(stickers, vinylCost, vatRate, includeVat, material, roundedCorners)

    ' --- 3. Display Results ---
    Me.txtResults.Value = quote
End Sub

' Handles the "Copy Quote to Clipboard" button click
Private Sub btnCopyQuote_Click()
    If Me.txtResults.Value = "" Then
        MsgBox "There is no quote to copy. Please calculate first.", vbInformation, "Nothing to Copy"
        Exit Sub
    End If

    ' To copy to the clipboard, we use the MSForms.DataObject
    Dim clipboard As New MSForms.DataObject
    clipboard.SetText Me.txtResults.Value
    clipboard.PutInClipboard

    MsgBox "Quote copied to clipboard!", vbInformation, "Success"
End Sub

' Note: To use the MSForms.DataObject for clipboard operations, you may need to
' enable the 'Microsoft Forms 2.0 Object Library'. In the VBA Editor, go to
' Tools -> References and check the box next to it. If you can't find it,
' the clipboard functionality might not work on your system.
