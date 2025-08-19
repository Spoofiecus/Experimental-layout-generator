' Sticker King Calculator - Logic Module
' This module contains the core business logic for calculating sticker prices
' and generating quotes. It is designed to be called from the UserForm.

Option Explicit

' Define a custom type to return multiple values from the CalculatePrice function
Public Type PriceResult
    Price As Double
    StickersPerRow As Long
    ErrorMessage As String
End Type

' Constants from the original script
Private Const ROLL_WIDTH As Long = 650
Private Const BLEED As Long = 1
Private Const MIN_PRICE_PER_STICKER As Double = 0.2

' Custom Ceiling function as VBA doesn't have a built-in one.
' It rounds a number up to the next integer.
Private Function Ceiling(ByVal value As Double) As Long
    If value = Int(value) Then
        Ceiling = value
    Else
        Ceiling = Int(value) + 1
    End If
End Function

' The core price calculation logic, translated from JavaScript.
' It determines the most cost-effective orientation (horizontal vs. vertical)
' for cutting a sticker from a roll of vinyl.
Public Function CalculateStickerPrice(ByVal width As Double, ByVal height As Double, ByVal vinylCost As Double) As PriceResult
    Dim W As Double, H As Double
    Dim W_bleed_horizontal As Double, S_raw_horizontal As Double, decimal_part_horizontal As Double
    Dim S_rounded_horizontal As Long, H_meters_horizontal As Double, Area_horizontal As Double
    Dim Row_Cost_horizontal As Double, P_horizontal As Double

    Dim H_bleed_vertical As Double, S_raw_vertical As Double, decimal_part_vertical As Double
    Dim S_rounded_vertical As Long, W_meters_vertical As Double, Area_vertical As Double
    Dim Row_Cost_vertical As Double, P_vertical As Double

    Dim price As Double, adjustedPrice As Double, stickersPerRow As Long
    Dim result As PriceResult

    W = width
    H = height

    If W <= 0 Or H <= 0 Then
        result.ErrorMessage = "Invalid dimensions"
        CalculateStickerPrice = result
        Exit Function
    End If

    ' --- Horizontal Orientation Calculation ---
    W_bleed_horizontal = W + BLEED
    S_raw_horizontal = ROLL_WIDTH / W_bleed_horizontal
    decimal_part_horizontal = S_raw_horizontal - Int(S_raw_horizontal)
    If decimal_part_horizontal >= 0.95 Then
        S_rounded_horizontal = Ceiling(S_raw_horizontal)
    Else
        S_rounded_horizontal = Int(S_raw_horizontal)
    End If

    H_meters_horizontal = H / 1000
    Area_horizontal = 0.65 * H_meters_horizontal ' Roll width is 650mm or 0.65m
    Row_Cost_horizontal = Area_horizontal * vinylCost

    If S_rounded_horizontal > 0 Then
        P_horizontal = Row_Cost_horizontal / S_rounded_horizontal
    Else
        P_horizontal = 1.79769313486231E+308 ' Represents Infinity
    End If

    ' --- Vertical Orientation Calculation ---
    H_bleed_vertical = H + BLEED
    S_raw_vertical = ROLL_WIDTH / H_bleed_vertical
    decimal_part_vertical = S_raw_vertical - Int(S_raw_vertical)
    If decimal_part_vertical >= 0.95 Then
        S_rounded_vertical = Ceiling(S_raw_vertical)
    Else
        S_rounded_vertical = Int(S_raw_vertical)
    End If

    W_meters_vertical = W / 1000
    Area_vertical = 0.65 * W_meters_vertical
    Row_Cost_vertical = Area_vertical * vinylCost

    If S_rounded_vertical > 0 Then
        P_vertical = Row_Cost_vertical / S_rounded_vertical
    Else
        P_vertical = 1.79769313486231E+308 ' Represents Infinity
    End If

    ' --- Determine Best Price ---
    If P_horizontal < P_vertical Then
        price = P_horizontal
        stickersPerRow = S_rounded_horizontal
    Else
        price = P_vertical
        stickersPerRow = S_rounded_vertical
    End If

    ' Apply minimum price per sticker
    If price < MIN_PRICE_PER_STICKER Then
        adjustedPrice = MIN_PRICE_PER_STICKER
    Else
        adjustedPrice = price
    End If

    ' --- Return the result ---
    result.Price = adjustedPrice
    result.StickersPerRow = stickersPerRow
    result.ErrorMessage = ""

    CalculateStickerPrice = result
End Function

' This function generates the full quote string.
' It takes all necessary inputs that would come from the UserForm.
Public Function GenerateQuote(ByVal stickersData As Collection, ByVal vinylCost As Double, ByVal vatRate As Double, ByVal includeVat As Boolean, ByVal material As String, ByVal roundedCorners As Boolean) As String
    Dim quote As String
    Dim totalCostExclVat As Double
    Dim MIN_ORDER_AMOUNT As Double
    MIN_ORDER_AMOUNT = 100

    Dim i As Integer
    Dim sticker As Variant
    Dim width As Double, height As Double, quantity As Long
    Dim calcResult As PriceResult
    Dim rows As Long, totalStickers As Long, totalPriceExclVatPerSticker As Double, totalPriceInclVat As Double

    If material = "Unspecified" Then
        GenerateQuote = "Quote not generated. Reason: no Material specified."
        Exit Function
    End If

    quote = "Dear Customer. Thank you for reaching out to us." & vbCrLf & "Below is your Quote based on your request:" & vbCrLf & vbCrLf
    quote = quote & "Material: " & material & vbCrLf & vbCrLf

    totalCostExclVat = 0
    i = 1

    For Each sticker In stickersData
        ' Sticker data is stored in a Collection as strings: "width;height;quantity"
        Dim parts() As String
        parts = Split(sticker, ";")
        width = CDbl(parts(0))
        height = CDbl(parts(1))
        quantity = CLng(parts(2))

        calcResult = CalculateStickerPrice(width, height, vinylCost)

        If calcResult.ErrorMessage <> "" Then
            quote = quote & "Sticker " & i & " (" & width & "x" & height & "mm): " & calcResult.ErrorMessage & vbCrLf
        Else
            If calcResult.StickersPerRow > 0 Then
                rows = Ceiling(quantity / calcResult.StickersPerRow)
            Else
                rows = 0 ' Avoid division by zero
            End If
            totalStickers = rows * calcResult.StickersPerRow
            totalPriceExclVatPerSticker = calcResult.Price * totalStickers

            quote = quote & width & "x" & height & "mm - R" & Format(calcResult.Price, "0.00") & " excl VAT per sticker (" & calcResult.StickersPerRow & " stickers per row)" & vbCrLf
            quote = quote & rows & " rows - " & totalStickers & " stickers" & vbCrLf
            quote = quote & "R" & Format(totalPriceExclVatPerSticker, "0.00") & " Excl VAT" & vbCrLf

            If includeVat Then
                totalPriceInclVat = totalPriceExclVatPerSticker * (1 + (vatRate / 100))
                quote = quote & "Incl VAT: R" & Format(totalPriceInclVat, "0.00") & vbCrLf
            End If

            totalCostExclVat = totalCostExclVat + totalPriceExclVatPerSticker
            quote = quote & vbCrLf
        End If
        i = i + 1
    Next sticker

    If totalCostExclVat > 0 Then
        Dim totalCostInclVat As Double
        totalCostInclVat = totalCostExclVat * (1 + (vatRate / 100))

        Dim totalTextExcl As String
        totalTextExcl = "Total: R" & Format(totalCostExclVat, "0.00") & " Exclusive of VAT"
        quote = quote & totalTextExcl & vbCrLf

        If includeVat Then
            Dim totalTextIncl As String
            totalTextIncl = "Total Incl VAT: R" & Format(totalCostInclVat, "0.00") & ". the complete order total"
            quote = quote & totalTextIncl & vbCrLf
        End If

        If totalCostExclVat < MIN_ORDER_AMOUNT Then
            Dim minimumMessage As String
            minimumMessage = "YOUR ORDER IS UNDER R100.00 EXCL VAT. WE HAVE A MINIMUM ORDER AMOUNT OF R100.00 EXCL VAT"
            quote = quote & vbCrLf & minimumMessage & vbCrLf
        End If

        If roundedCorners Then
            quote = quote & vbCrLf & "Cutline with rounded Corners" & vbCrLf
        End If

        quote = quote & vbCrLf & "Please let us know if this quote is accepted so we can proceed with printing."
    End If

    GenerateQuote = quote
End Function
