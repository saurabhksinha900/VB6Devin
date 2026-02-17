Attribute VB_Name = "modConstants"
Option Explicit

Public Const APP_NAME As String = "Inventory Management System"
Public Const APP_VERSION As String = "1.0.0"
Public Const APP_COMPANY As String = "Sample Corp"

Public Const DB_NAME As String = "InventoryDB.mdb"
Public Const DB_PROVIDER As String = "Microsoft.Jet.OLEDB.4.0"

Public Const MAX_PRODUCT_NAME_LEN As Integer = 100
Public Const MAX_DESCRIPTION_LEN As Integer = 500
Public Const MIN_PRICE As Currency = 0.01
Public Const MAX_PRICE As Currency = 999999.99
Public Const MIN_QUANTITY As Long = 0
Public Const MAX_QUANTITY As Long = 999999

Public Const LOW_STOCK_THRESHOLD As Long = 10

Public Enum ProductCategory
    catElectronics = 1
    catClothing = 2
    catFood = 3
    catFurniture = 4
    catOfficeSupplies = 5
    catOther = 6
End Enum

Public Enum UserRole
    roleAdmin = 1
    roleManager = 2
    roleClerk = 3
End Enum

Public Enum SortOrder
    sortAscending = 1
    sortDescending = 2
End Enum

Public Const ERR_DB_CONNECTION As Long = 1001
Public Const ERR_DB_QUERY As Long = 1002
Public Const ERR_INVALID_INPUT As Long = 1003
Public Const ERR_PRODUCT_NOT_FOUND As Long = 1004
Public Const ERR_DUPLICATE_SKU As Long = 1005
Public Const ERR_AUTH_FAILED As Long = 1006
