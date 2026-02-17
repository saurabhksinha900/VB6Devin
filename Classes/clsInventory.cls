VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsInventory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Products As Collection

Public Property Get Count() As Long
    Count = m_Products.Count
End Property

Public Property Get Item(ByVal Index As Variant) As clsProduct
    Set Item = m_Products(Index)
End Property

Public Function LoadAll(Optional ByVal bActiveOnly As Boolean = True) As Boolean
    On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim sSQL As String
    Dim oProduct As clsProduct
    
    Set m_Products = New Collection
    
    sSQL = "SELECT * FROM Products"
    If bActiveOnly Then
        sSQL = sSQL & " WHERE IsActive = True"
    End If
    sSQL = sSQL & " ORDER BY ProductName"
    
    Set rs = ExecuteQuery(sSQL)
    
    If rs Is Nothing Then
        LoadAll = False
        Exit Function
    End If
    
    Do While Not rs.EOF
        Set oProduct = New clsProduct
        oProduct.PopulateFromRecordset rs
        m_Products.Add oProduct, CStr(oProduct.ProductID)
        rs.MoveNext
    Loop
    
    rs.Close
    Set rs = Nothing
    LoadAll = True
    Exit Function

ErrorHandler:
    LogError "clsInventory.LoadAll", Err.Number, Err.Description
    LoadAll = False
End Function

Public Function SearchByName(ByVal sSearchTerm As String) As Collection
    On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim sSQL As String
    Dim oProduct As clsProduct
    Dim colResults As New Collection
    
    sSQL = "SELECT * FROM Products WHERE IsActive = True " & _
           "AND ProductName LIKE '%" & SafeString(sSearchTerm) & "%' " & _
           "ORDER BY ProductName"
    
    Set rs = ExecuteQuery(sSQL)
    
    If Not rs Is Nothing Then
        Do While Not rs.EOF
            Set oProduct = New clsProduct
            oProduct.PopulateFromRecordset rs
            colResults.Add oProduct
            rs.MoveNext
        Loop
        rs.Close
        Set rs = Nothing
    End If
    
    Set SearchByName = colResults
    Exit Function

ErrorHandler:
    LogError "clsInventory.SearchByName", Err.Number, Err.Description
    Set SearchByName = New Collection
End Function

Public Function SearchByCategory(ByVal eCategory As ProductCategory) As Collection
    On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim sSQL As String
    Dim oProduct As clsProduct
    Dim colResults As New Collection
    
    sSQL = "SELECT * FROM Products WHERE IsActive = True " & _
           "AND Category = " & CStr(eCategory) & " " & _
           "ORDER BY ProductName"
    
    Set rs = ExecuteQuery(sSQL)
    
    If Not rs Is Nothing Then
        Do While Not rs.EOF
            Set oProduct = New clsProduct
            oProduct.PopulateFromRecordset rs
            colResults.Add oProduct
            rs.MoveNext
        Loop
        rs.Close
        Set rs = Nothing
    End If
    
    Set SearchByCategory = colResults
    Exit Function

ErrorHandler:
    LogError "clsInventory.SearchByCategory", Err.Number, Err.Description
    Set SearchByCategory = New Collection
End Function

Public Function GetLowStockProducts() As Collection
    On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim sSQL As String
    Dim oProduct As clsProduct
    Dim colResults As New Collection
    
    sSQL = "SELECT * FROM Products WHERE IsActive = True " & _
           "AND QuantityInStock <= ReorderLevel " & _
           "ORDER BY QuantityInStock ASC"
    
    Set rs = ExecuteQuery(sSQL)
    
    If Not rs Is Nothing Then
        Do While Not rs.EOF
            Set oProduct = New clsProduct
            oProduct.PopulateFromRecordset rs
            colResults.Add oProduct
            rs.MoveNext
        Loop
        rs.Close
        Set rs = Nothing
    End If
    
    Set GetLowStockProducts = colResults
    Exit Function

ErrorHandler:
    LogError "clsInventory.GetLowStockProducts", Err.Number, Err.Description
    Set GetLowStockProducts = New Collection
End Function

Public Function GetTotalInventoryValue() As Currency
    On Error GoTo ErrorHandler
    
    Dim vResult As Variant
    vResult = ExecuteScalar("SELECT SUM(UnitPrice * QuantityInStock) FROM Products WHERE IsActive = True")
    
    If IsNull(vResult) Then
        GetTotalInventoryValue = 0
    Else
        GetTotalInventoryValue = CCur(vResult)
    End If
    
    Exit Function

ErrorHandler:
    LogError "clsInventory.GetTotalInventoryValue", Err.Number, Err.Description
    GetTotalInventoryValue = 0
End Function

Public Function GetProductCount() As Long
    On Error GoTo ErrorHandler
    
    Dim vResult As Variant
    vResult = ExecuteScalar("SELECT COUNT(*) FROM Products WHERE IsActive = True")
    
    If IsNull(vResult) Then
        GetProductCount = 0
    Else
        GetProductCount = CLng(vResult)
    End If
    
    Exit Function

ErrorHandler:
    LogError "clsInventory.GetProductCount", Err.Number, Err.Description
    GetProductCount = 0
End Function

Private Sub Class_Initialize()
    Set m_Products = New Collection
End Sub

Private Sub Class_Terminate()
    Set m_Products = Nothing
End Sub
