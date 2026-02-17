Attribute VB_Name = "modUtilities"
Option Explicit

Public Sub LogError(ByVal sSource As String, ByVal lErrNum As Long, ByVal sErrDesc As String)
    Dim sLogFile As String
    Dim iFile As Integer
    Dim sLogEntry As String
    
    On Error Resume Next
    
    sLogFile = App.Path & "\error.log"
    iFile = FreeFile
    
    sLogEntry = Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & _
                "Source: " & sSource & " | " & _
                "Error #" & CStr(lErrNum) & " | " & _
                sErrDesc
    
    Open sLogFile For Append As #iFile
    Print #iFile, sLogEntry
    Close #iFile
End Sub

Public Function FormatCurrencyValue(ByVal curValue As Currency) As String
    FormatCurrencyValue = Format$(curValue, "$#,##0.00")
End Function

Public Function IsValidSKU(ByVal sSKU As String) As Boolean
    Dim i As Integer
    Dim sChar As String
    
    If Len(sSKU) < 3 Or Len(sSKU) > 20 Then
        IsValidSKU = False
        Exit Function
    End If
    
    For i = 1 To Len(sSKU)
        sChar = Mid$(sSKU, i, 1)
        If Not (sChar Like "[A-Z]" Or sChar Like "[0-9]" Or sChar = "-") Then
            IsValidSKU = False
            Exit Function
        End If
    Next i
    
    IsValidSKU = True
End Function

Public Function IsValidPrice(ByVal sPrice As String) As Boolean
    On Error GoTo InvalidPrice
    
    Dim curPrice As Currency
    curPrice = CCur(sPrice)
    
    IsValidPrice = (curPrice >= MIN_PRICE And curPrice <= MAX_PRICE)
    Exit Function

InvalidPrice:
    IsValidPrice = False
End Function

Public Function IsValidQuantity(ByVal sQuantity As String) As Boolean
    On Error GoTo InvalidQuantity
    
    Dim lQty As Long
    lQty = CLng(sQuantity)
    
    IsValidQuantity = (lQty >= MIN_QUANTITY And lQty <= MAX_QUANTITY)
    Exit Function

InvalidQuantity:
    IsValidQuantity = False
End Function

Public Function GetCategoryName(ByVal eCategory As ProductCategory) As String
    Select Case eCategory
        Case catElectronics
            GetCategoryName = "Electronics"
        Case catClothing
            GetCategoryName = "Clothing"
        Case catFood
            GetCategoryName = "Food & Beverages"
        Case catFurniture
            GetCategoryName = "Furniture"
        Case catOfficeSupplies
            GetCategoryName = "Office Supplies"
        Case catOther
            GetCategoryName = "Other"
        Case Else
            GetCategoryName = "Unknown"
    End Select
End Function

Public Function SimpleHash(ByVal sInput As String) As String
    Dim lHash As Long
    Dim i As Integer
    
    lHash = 5381
    
    For i = 1 To Len(sInput)
        lHash = ((lHash * 33) Xor Asc(Mid$(sInput, i, 1))) And &H7FFFFFFF
    Next i
    
    SimpleHash = Hex$(lHash)
End Function

Public Function SafeString(ByVal sInput As String) As String
    SafeString = Replace(sInput, "'", "''")
End Function

Public Function TrimAndClean(ByVal sInput As String) As String
    Dim sResult As String
    sResult = Trim$(sInput)
    sResult = Replace(sResult, vbTab, " ")
    sResult = Replace(sResult, vbCrLf, " ")
    sResult = Replace(sResult, vbCr, " ")
    sResult = Replace(sResult, vbLf, " ")
    TrimAndClean = sResult
End Function

Public Function GenerateSKU(ByVal sCategory As String) As String
    Dim sPrefix As String
    
    Select Case UCase$(Left$(sCategory, 3))
        Case "ELE": sPrefix = "EL"
        Case "CLO": sPrefix = "CL"
        Case "FOO": sPrefix = "FD"
        Case "FUR": sPrefix = "FR"
        Case "OFF": sPrefix = "OS"
        Case Else: sPrefix = "OT"
    End Select
    
    GenerateSKU = sPrefix & "-" & Format$(Now, "YYYYMMDD") & "-" & Format$(Int(Rnd * 9000) + 1000, "0000")
End Function

Public Sub ShowStatusMessage(ByVal frm As Form, ByVal sMessage As String)
    frm.Caption = APP_NAME & " - " & sMessage
End Sub

Public Function ConfirmAction(ByVal sMessage As String) As Boolean
    ConfirmAction = (MsgBox(sMessage, vbQuestion + vbYesNo, APP_NAME) = vbYes)
End Function
