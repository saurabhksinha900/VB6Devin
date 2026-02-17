VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMain 
   Caption         =   "Inventory Management System"
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10800
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   10800
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.Frame fraSearch 
      Caption         =   "Search"
      Height          =   855
      Left            =   120
      TabIndex        =   8
      Top             =   0
      Width           =   10575
      Begin VB.ComboBox cboCategory 
         Height          =   315
         Left            =   5760
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   360
         Width           =   2175
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "&Search"
         Height          =   375
         Left            =   8160
         TabIndex        =   11
         Top             =   320
         Width           =   1095
      End
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "&Refresh"
         Height          =   375
         Left            =   9360
         TabIndex        =   10
         Top             =   320
         Width           =   1095
      End
      Begin VB.TextBox txtSearch 
         Height          =   315
         Left            =   1080
         TabIndex        =   9
         Top             =   360
         Width           =   2775
      End
      Begin VB.Label lblCategory 
         Caption         =   "Category:"
         Height          =   255
         Left            =   4680
         TabIndex        =   14
         Top             =   400
         Width           =   975
      End
      Begin VB.Label lblSearch 
         Caption         =   "Search:"
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   400
         Width           =   735
      End
   End
   Begin MSComctlLib.ListView lvwProducts 
      Height          =   4575
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   10575
      _ExtentX        =   18653
      _ExtentY        =   8070
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.Frame fraActions 
      Caption         =   "Actions"
      Height          =   855
      Left            =   120
      TabIndex        =   1
      Top             =   5640
      Width           =   10575
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add Product"
         Height          =   375
         Left            =   240
         TabIndex        =   2
         Top             =   320
         Width           =   1575
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "&Edit Product"
         Height          =   375
         Left            =   2040
         TabIndex        =   3
         Top             =   320
         Width           =   1575
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Delete Product"
         Height          =   375
         Left            =   3840
         TabIndex        =   4
         Top             =   320
         Width           =   1575
      End
      Begin VB.CommandButton cmdReport 
         Caption         =   "&Reports"
         Height          =   375
         Left            =   5640
         TabIndex        =   5
         Top             =   320
         Width           =   1575
      End
      Begin VB.CommandButton cmdAbout 
         Caption         =   "A&bout"
         Height          =   375
         Left            =   7440
         TabIndex        =   6
         Top             =   320
         Width           =   1575
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "E&xit"
         Height          =   375
         Left            =   9240
         TabIndex        =   7
         Top             =   320
         Width           =   1215
      End
   End
   Begin VB.Label lblStatus 
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   120
      TabIndex        =   15
      Top             =   6600
      Width           =   10575
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_Inventory As clsInventory
Private m_CurrentUser As clsUser

Public Property Set CurrentUser(ByVal oUser As clsUser)
    Set m_CurrentUser = oUser
End Property

Public Property Get CurrentUser() As clsUser
    Set CurrentUser = m_CurrentUser
End Property

Private Sub Form_Load()
    Set m_Inventory = New clsInventory
    
    InitializeListView
    InitializeCategoryCombo
    LoadProducts
    UpdateStatusBar
    ApplyPermissions
    
    Me.Caption = APP_NAME & " - Logged in as: " & m_CurrentUser.FullName & " (" & m_CurrentUser.RoleName & ")"
End Sub

Private Sub InitializeListView()
    With lvwProducts
        .ColumnHeaders.Clear
        .ColumnHeaders.Add , "colID", "ID", 600
        .ColumnHeaders.Add , "colSKU", "SKU", 1200
        .ColumnHeaders.Add , "colName", "Product Name", 2400
        .ColumnHeaders.Add , "colCategory", "Category", 1500
        .ColumnHeaders.Add , "colPrice", "Unit Price", 1200, lvwColumnRight
        .ColumnHeaders.Add , "colQty", "Qty In Stock", 1200, lvwColumnRight
        .ColumnHeaders.Add , "colReorder", "Reorder Level", 1200, lvwColumnRight
        .ColumnHeaders.Add , "colValue", "Total Value", 1500, lvwColumnRight
        .ColumnHeaders.Add , "colStatus", "Status", 1000
    End With
End Sub

Private Sub InitializeCategoryCombo()
    With cboCategory
        .Clear
        .AddItem "All Categories"
        .AddItem "Electronics"
        .AddItem "Clothing"
        .AddItem "Food & Beverages"
        .AddItem "Furniture"
        .AddItem "Office Supplies"
        .AddItem "Other"
        .ListIndex = 0
    End With
End Sub

Private Sub LoadProducts()
    Dim i As Long
    Dim oProduct As clsProduct
    Dim li As ListItem
    
    lvwProducts.ListItems.Clear
    
    If Not m_Inventory.LoadAll() Then
        MsgBox "Error loading products from database.", vbExclamation, APP_NAME
        Exit Sub
    End If
    
    For i = 1 To m_Inventory.Count
        Set oProduct = m_Inventory.Item(i)
        Set li = lvwProducts.ListItems.Add(, "K" & oProduct.ProductID, CStr(oProduct.ProductID))
        li.SubItems(1) = oProduct.SKU
        li.SubItems(2) = oProduct.ProductName
        li.SubItems(3) = GetCategoryName(oProduct.Category)
        li.SubItems(4) = FormatCurrencyValue(oProduct.UnitPrice)
        li.SubItems(5) = CStr(oProduct.QuantityInStock)
        li.SubItems(6) = CStr(oProduct.ReorderLevel)
        li.SubItems(7) = FormatCurrencyValue(oProduct.TotalValue)
        
        If oProduct.IsLowStock Then
            li.SubItems(8) = "LOW STOCK"
            li.ForeColor = vbRed
        Else
            li.SubItems(8) = "OK"
        End If
    Next i
    
    UpdateStatusBar
End Sub

Private Sub UpdateStatusBar()
    Dim lCount As Long
    Dim curTotal As Currency
    
    lCount = m_Inventory.GetProductCount()
    curTotal = m_Inventory.GetTotalInventoryValue()
    
    lblStatus.Caption = " Products: " & lCount & _
                        " | Total Inventory Value: " & FormatCurrencyValue(curTotal) & _
                        " | Last Refresh: " & Format$(Now, "hh:nn:ss AM/PM")
End Sub

Private Sub ApplyPermissions()
    cmdEdit.Enabled = m_CurrentUser.CanEditProducts
    cmdDelete.Enabled = m_CurrentUser.CanDeleteProducts
    cmdAdd.Enabled = m_CurrentUser.CanEditProducts
End Sub

Private Sub cmdAdd_Click()
    frmProduct.EditMode = False
    frmProduct.ProductID = 0
    frmProduct.Show vbModal, Me
    LoadProducts
End Sub

Private Sub cmdEdit_Click()
    If lvwProducts.SelectedItem Is Nothing Then
        MsgBox "Please select a product to edit.", vbExclamation, APP_NAME
        Exit Sub
    End If
    
    frmProduct.EditMode = True
    frmProduct.ProductID = CLng(lvwProducts.SelectedItem.Text)
    frmProduct.Show vbModal, Me
    LoadProducts
End Sub

Private Sub cmdDelete_Click()
    If lvwProducts.SelectedItem Is Nothing Then
        MsgBox "Please select a product to delete.", vbExclamation, APP_NAME
        Exit Sub
    End If
    
    Dim lProductID As Long
    Dim sProductName As String
    Dim oProduct As clsProduct
    
    lProductID = CLng(lvwProducts.SelectedItem.Text)
    sProductName = lvwProducts.SelectedItem.SubItems(2)
    
    If Not ConfirmAction("Are you sure you want to delete '" & sProductName & "'?") Then
        Exit Sub
    End If
    
    Set oProduct = New clsProduct
    If oProduct.LoadByID(lProductID) Then
        If oProduct.Delete() Then
            MsgBox "Product deleted successfully.", vbInformation, APP_NAME
            LoadProducts
        Else
            MsgBox "Error deleting product.", vbExclamation, APP_NAME
        End If
    End If
    Set oProduct = Nothing
End Sub

Private Sub cmdSearch_Click()
    Dim sSearch As String
    Dim colResults As Collection
    Dim oProduct As clsProduct
    Dim li As ListItem
    Dim i As Long
    
    sSearch = Trim$(txtSearch.Text)
    
    lvwProducts.ListItems.Clear
    
    If Len(sSearch) = 0 And cboCategory.ListIndex = 0 Then
        LoadProducts
        Exit Sub
    End If
    
    If cboCategory.ListIndex > 0 Then
        Set colResults = m_Inventory.SearchByCategory(CInt(cboCategory.ListIndex))
    Else
        Set colResults = m_Inventory.SearchByName(sSearch)
    End If
    
    For i = 1 To colResults.Count
        Set oProduct = colResults(i)
        Set li = lvwProducts.ListItems.Add(, "K" & oProduct.ProductID, CStr(oProduct.ProductID))
        li.SubItems(1) = oProduct.SKU
        li.SubItems(2) = oProduct.ProductName
        li.SubItems(3) = GetCategoryName(oProduct.Category)
        li.SubItems(4) = FormatCurrencyValue(oProduct.UnitPrice)
        li.SubItems(5) = CStr(oProduct.QuantityInStock)
        li.SubItems(6) = CStr(oProduct.ReorderLevel)
        li.SubItems(7) = FormatCurrencyValue(oProduct.TotalValue)
        
        If oProduct.IsLowStock Then
            li.SubItems(8) = "LOW STOCK"
            li.ForeColor = vbRed
        Else
            li.SubItems(8) = "OK"
        End If
    Next i
    
    lblStatus.Caption = " Search Results: " & colResults.Count & " product(s) found"
End Sub

Private Sub cmdRefresh_Click()
    txtSearch.Text = ""
    cboCategory.ListIndex = 0
    LoadProducts
End Sub

Private Sub cmdReport_Click()
    frmReport.Show vbModal, Me
End Sub

Private Sub cmdAbout_Click()
    frmAbout.Show vbModal, Me
End Sub

Private Sub cmdExit_Click()
    If ConfirmAction("Are you sure you want to exit?") Then
        CloseDatabase
        Unload Me
        End
    End If
End Sub

Private Sub lvwProducts_DblClick()
    If m_CurrentUser.CanEditProducts Then
        cmdEdit_Click
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    CloseDatabase
    Set m_Inventory = Nothing
    Set m_CurrentUser = Nothing
End Sub
