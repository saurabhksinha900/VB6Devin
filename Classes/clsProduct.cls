VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsProduct"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_ProductID As Long
Private m_SKU As String
Private m_ProductName As String
Private m_Description As String
Private m_Category As ProductCategory
Private m_UnitPrice As Currency
Private m_QuantityInStock As Long
Private m_ReorderLevel As Long
Private m_DateAdded As Date
Private m_LastModified As Date
Private m_IsActive As Boolean

Public Property Get ProductID() As Long
    ProductID = m_ProductID
End Property

Public Property Let ProductID(ByVal lValue As Long)
    m_ProductID = lValue
End Property

Public Property Get SKU() As String
    SKU = m_SKU
End Property

Public Property Let SKU(ByVal sValue As String)
    If Not IsValidSKU(UCase$(sValue)) Then
        Err.Raise ERR_INVALID_INPUT, "clsProduct.SKU", "Invalid SKU format. Use uppercase letters, numbers, and hyphens (3-20 chars)."
    End If
    m_SKU = UCase$(sValue)
End Property

Public Property Get ProductName() As String
    ProductName = m_ProductName
End Property

Public Property Let ProductName(ByVal sValue As String)
    If Len(Trim$(sValue)) = 0 Or Len(sValue) > MAX_PRODUCT_NAME_LEN Then
        Err.Raise ERR_INVALID_INPUT, "clsProduct.ProductName", "Product name must be 1-" & MAX_PRODUCT_NAME_LEN & " characters."
    End If
    m_ProductName = Trim$(sValue)
End Property

Public Property Get Description() As String
    Description = m_Description
End Property

Public Property Let Description(ByVal sValue As String)
    If Len(sValue) > MAX_DESCRIPTION_LEN Then
        Err.Raise ERR_INVALID_INPUT, "clsProduct.Description", "Description must not exceed " & MAX_DESCRIPTION_LEN & " characters."
    End If
    m_Description = sValue
End Property

Public Property Get Category() As ProductCategory
    Category = m_Category
End Property

Public Property Let Category(ByVal eValue As ProductCategory)
    m_Category = eValue
End Property

Public Property Get UnitPrice() As Currency
    UnitPrice = m_UnitPrice
End Property

Public Property Let UnitPrice(ByVal curValue As Currency)
    If curValue < MIN_PRICE Or curValue > MAX_PRICE Then
        Err.Raise ERR_INVALID_INPUT, "clsProduct.UnitPrice", "Price must be between " & FormatCurrencyValue(MIN_PRICE) & " and " & FormatCurrencyValue(MAX_PRICE) & "."
    End If
    m_UnitPrice = curValue
End Property

Public Property Get QuantityInStock() As Long
    QuantityInStock = m_QuantityInStock
End Property

Public Property Let QuantityInStock(ByVal lValue As Long)
    If lValue < MIN_QUANTITY Or lValue > MAX_QUANTITY Then
        Err.Raise ERR_INVALID_INPUT, "clsProduct.QuantityInStock", "Quantity must be between " & MIN_QUANTITY & " and " & MAX_QUANTITY & "."
    End If
    m_QuantityInStock = lValue
End Property

Public Property Get ReorderLevel() As Long
    ReorderLevel = m_ReorderLevel
End Property

Public Property Let ReorderLevel(ByVal lValue As Long)
    m_ReorderLevel = lValue
End Property

Public Property Get DateAdded() As Date
    DateAdded = m_DateAdded
End Property

Public Property Let DateAdded(ByVal dtValue As Date)
    m_DateAdded = dtValue
End Property

Public Property Get LastModified() As Date
    LastModified = m_LastModified
End Property

Public Property Let LastModified(ByVal dtValue As Date)
    m_LastModified = dtValue
End Property

Public Property Get IsActive() As Boolean
    IsActive = m_IsActive
End Property

Public Property Let IsActive(ByVal bValue As Boolean)
    m_IsActive = bValue
End Property

Public Property Get IsLowStock() As Boolean
    IsLowStock = (m_QuantityInStock <= m_ReorderLevel)
End Property

Public Property Get TotalValue() As Currency
    TotalValue = m_UnitPrice * m_QuantityInStock
End Property

Public Function Save() As Boolean
    On Error GoTo ErrorHandler
    
    Dim sSQL As String
    
    m_LastModified = Now
    
    If m_ProductID = 0 Then
        m_DateAdded = Now
        sSQL = "INSERT INTO Products (SKU, ProductName, Description, Category, " & _
               "UnitPrice, QuantityInStock, ReorderLevel, DateAdded, LastModified, IsActive) " & _
               "VALUES ('" & SafeString(m_SKU) & "', " & _
               "'" & SafeString(m_ProductName) & "', " & _
               "'" & SafeString(m_Description) & "', " & _
               CStr(m_Category) & ", " & _
               CStr(m_UnitPrice) & ", " & _
               CStr(m_QuantityInStock) & ", " & _
               CStr(m_ReorderLevel) & ", " & _
               "#" & Format$(m_DateAdded, "yyyy-mm-dd hh:nn:ss") & "#, " & _
               "#" & Format$(m_LastModified, "yyyy-mm-dd hh:nn:ss") & "#, " & _
               "True)"
    Else
        sSQL = "UPDATE Products SET " & _
               "SKU = '" & SafeString(m_SKU) & "', " & _
               "ProductName = '" & SafeString(m_ProductName) & "', " & _
               "Description = '" & SafeString(m_Description) & "', " & _
               "Category = " & CStr(m_Category) & ", " & _
               "UnitPrice = " & CStr(m_UnitPrice) & ", " & _
               "QuantityInStock = " & CStr(m_QuantityInStock) & ", " & _
               "ReorderLevel = " & CStr(m_ReorderLevel) & ", " & _
               "LastModified = #" & Format$(m_LastModified, "yyyy-mm-dd hh:nn:ss") & "#, " & _
               "IsActive = " & CStr(m_IsActive) & " " & _
               "WHERE ProductID = " & CStr(m_ProductID)
    End If
    
    Save = (ExecuteNonQuery(sSQL) >= 0)
    
    If m_ProductID = 0 And Save Then
        m_ProductID = CLng(ExecuteScalar("SELECT MAX(ProductID) FROM Products"))
    End If
    
    Exit Function

ErrorHandler:
    LogError "clsProduct.Save", Err.Number, Err.Description
    Save = False
End Function

Public Function Delete() As Boolean
    On Error GoTo ErrorHandler
    
    If m_ProductID = 0 Then
        Delete = False
        Exit Function
    End If
    
    Dim sSQL As String
    sSQL = "UPDATE Products SET IsActive = False WHERE ProductID = " & CStr(m_ProductID)
    Delete = (ExecuteNonQuery(sSQL) > 0)
    
    Exit Function

ErrorHandler:
    LogError "clsProduct.Delete", Err.Number, Err.Description
    Delete = False
End Function

Public Function LoadByID(ByVal lProductID As Long) As Boolean
    On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim sSQL As String
    
    sSQL = "SELECT * FROM Products WHERE ProductID = " & CStr(lProductID)
    Set rs = ExecuteQuery(sSQL)
    
    If rs Is Nothing Then
        LoadByID = False
        Exit Function
    End If
    
    If rs.EOF Then
        rs.Close
        Set rs = Nothing
        LoadByID = False
        Exit Function
    End If
    
    PopulateFromRecordset rs
    
    rs.Close
    Set rs = Nothing
    LoadByID = True
    Exit Function

ErrorHandler:
    LogError "clsProduct.LoadByID", Err.Number, Err.Description
    LoadByID = False
End Function

Public Sub PopulateFromRecordset(ByVal rs As ADODB.Recordset)
    m_ProductID = rs!ProductID
    m_SKU = rs!SKU & ""
    m_ProductName = rs!ProductName & ""
    m_Description = rs!Description & ""
    m_Category = rs!Category
    m_UnitPrice = rs!UnitPrice
    m_QuantityInStock = rs!QuantityInStock
    m_ReorderLevel = rs!ReorderLevel
    m_DateAdded = rs!DateAdded
    m_LastModified = rs!LastModified
    m_IsActive = rs!IsActive
End Sub

Private Sub Class_Initialize()
    m_ProductID = 0
    m_SKU = ""
    m_ProductName = ""
    m_Description = ""
    m_Category = catOther
    m_UnitPrice = 0
    m_QuantityInStock = 0
    m_ReorderLevel = LOW_STOCK_THRESHOLD
    m_DateAdded = Now
    m_LastModified = Now
    m_IsActive = True
End Sub
