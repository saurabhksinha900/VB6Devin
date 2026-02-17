VERSION 5.00
Begin VB.Form frmProduct 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Product Details"
   ClientHeight    =   5400
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5880
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5400
   ScaleWidth      =   5880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   3360
      TabIndex        =   15
      Top             =   4920
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "&Save"
      Default         =   -1  'True
      Height          =   375
      Left            =   1440
      TabIndex        =   14
      Top             =   4920
      Width           =   1215
   End
   Begin VB.CheckBox chkActive 
      Caption         =   "Active"
      Height          =   255
      Left            =   1680
      TabIndex        =   13
      Top             =   4440
      Value           =   1  'Checked
      Width           =   1215
   End
   Begin VB.TextBox txtReorderLevel 
      Height          =   315
      Left            =   1680
      TabIndex        =   11
      Top             =   3960
      Width           =   1695
   End
   Begin VB.TextBox txtQuantity 
      Height          =   315
      Left            =   1680
      TabIndex        =   9
      Top             =   3480
      Width           =   1695
   End
   Begin VB.TextBox txtPrice 
      Height          =   315
      Left            =   1680
      TabIndex        =   7
      Top             =   3000
      Width           =   1695
   End
   Begin VB.ComboBox cboCategory 
      Height          =   315
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   2520
      Width           =   3735
   End
   Begin VB.TextBox txtDescription 
      Height          =   615
      Left            =   1680
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   1680
      Width           =   3735
   End
   Begin VB.TextBox txtProductName 
      Height          =   315
      Left            =   1680
      TabIndex        =   1
      Top             =   1200
      Width           =   3735
   End
   Begin VB.TextBox txtSKU 
      Height          =   315
      Left            =   1680
      TabIndex        =   16
      Top             =   720
      Width           =   2175
   End
   Begin VB.CommandButton cmdGenerateSKU 
      Caption         =   "Auto"
      Height          =   315
      Left            =   4080
      TabIndex        =   17
      Top             =   720
      Width           =   735
   End
   Begin VB.Label lblTitle 
      Alignment       =   2  'Center
      Caption         =   "Add New Product"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   375
      Left            =   240
      TabIndex        =   18
      Top             =   120
      Width           =   5415
   End
   Begin VB.Label lblSKU 
      Caption         =   "SKU:"
      Height          =   255
      Left            =   360
      TabIndex        =   19
      Top             =   760
      Width           =   1215
   End
   Begin VB.Label lblProductName 
      Caption         =   "Product Name:"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   1240
      Width           =   1215
   End
   Begin VB.Label lblDescription 
      Caption         =   "Description:"
      Height          =   255
      Left            =   360
      TabIndex        =   2
      Top             =   1720
      Width           =   1215
   End
   Begin VB.Label lblCategory 
      Caption         =   "Category:"
      Height          =   255
      Left            =   360
      TabIndex        =   4
      Top             =   2560
      Width           =   1215
   End
   Begin VB.Label lblPrice 
      Caption         =   "Unit Price ($):"
      Height          =   255
      Left            =   360
      TabIndex        =   6
      Top             =   3040
      Width           =   1215
   End
   Begin VB.Label lblQuantity 
      Caption         =   "Qty In Stock:"
      Height          =   255
      Left            =   360
      TabIndex        =   8
      Top             =   3520
      Width           =   1215
   End
   Begin VB.Label lblReorderLevel 
      Caption         =   "Reorder Level:"
      Height          =   255
      Left            =   360
      TabIndex        =   10
      Top             =   4000
      Width           =   1215
   End
   Begin VB.Label lblActive 
      Caption         =   "Status:"
      Height          =   255
      Left            =   360
      TabIndex        =   12
      Top             =   4480
      Width           =   1215
   End
End
Attribute VB_Name = "frmProduct"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_EditMode As Boolean
Private m_ProductID As Long
Private m_Product As clsProduct

Public Property Let EditMode(ByVal bValue As Boolean)
    m_EditMode = bValue
End Property

Public Property Get EditMode() As Boolean
    EditMode = m_EditMode
End Property

Public Property Let ProductID(ByVal lValue As Long)
    m_ProductID = lValue
End Property

Public Property Get ProductID() As Long
    ProductID = m_ProductID
End Property

Private Sub Form_Load()
    InitializeCategoryCombo
    
    If m_EditMode And m_ProductID > 0 Then
        lblTitle.Caption = "Edit Product"
        LoadProductData
    Else
        lblTitle.Caption = "Add New Product"
        txtReorderLevel.Text = CStr(LOW_STOCK_THRESHOLD)
    End If
End Sub

Private Sub InitializeCategoryCombo()
    With cboCategory
        .Clear
        .AddItem "Electronics"
        .AddItem "Clothing"
        .AddItem "Food & Beverages"
        .AddItem "Furniture"
        .AddItem "Office Supplies"
        .AddItem "Other"
        .ListIndex = 0
    End With
End Sub

Private Sub LoadProductData()
    Set m_Product = New clsProduct
    
    If Not m_Product.LoadByID(m_ProductID) Then
        MsgBox "Error loading product data.", vbExclamation, APP_NAME
        Unload Me
        Exit Sub
    End If
    
    txtSKU.Text = m_Product.SKU
    txtProductName.Text = m_Product.ProductName
    txtDescription.Text = m_Product.Description
    cboCategory.ListIndex = m_Product.Category - 1
    txtPrice.Text = Format$(m_Product.UnitPrice, "0.00")
    txtQuantity.Text = CStr(m_Product.QuantityInStock)
    txtReorderLevel.Text = CStr(m_Product.ReorderLevel)
    chkActive.Value = IIf(m_Product.IsActive, 1, 0)
End Sub

Private Sub cmdGenerateSKU_Click()
    If cboCategory.ListIndex >= 0 Then
        txtSKU.Text = GenerateSKU(cboCategory.Text)
    Else
        MsgBox "Please select a category first.", vbExclamation, APP_NAME
    End If
End Sub

Private Sub cmdSave_Click()
    If Not ValidateInput() Then
        Exit Sub
    End If
    
    If m_Product Is Nothing Then
        Set m_Product = New clsProduct
    End If
    
    On Error GoTo SaveError
    
    m_Product.SKU = UCase$(Trim$(txtSKU.Text))
    m_Product.ProductName = Trim$(txtProductName.Text)
    m_Product.Description = Trim$(txtDescription.Text)
    m_Product.Category = CInt(cboCategory.ListIndex + 1)
    m_Product.UnitPrice = CCur(txtPrice.Text)
    m_Product.QuantityInStock = CLng(txtQuantity.Text)
    m_Product.ReorderLevel = CLng(txtReorderLevel.Text)
    m_Product.IsActive = (chkActive.Value = 1)
    
    If m_Product.Save() Then
        MsgBox "Product saved successfully!", vbInformation, APP_NAME
        Unload Me
    Else
        MsgBox "Error saving product. Please try again.", vbExclamation, APP_NAME
    End If
    
    Exit Sub

SaveError:
    MsgBox "Error: " & Err.Description, vbExclamation, APP_NAME
End Sub

Private Function ValidateInput() As Boolean
    ValidateInput = False
    
    If Len(Trim$(txtSKU.Text)) = 0 Then
        MsgBox "Please enter a SKU.", vbExclamation, APP_NAME
        txtSKU.SetFocus
        Exit Function
    End If
    
    If Not IsValidSKU(UCase$(Trim$(txtSKU.Text))) Then
        MsgBox "Invalid SKU format. Use uppercase letters, numbers, and hyphens (3-20 characters).", vbExclamation, APP_NAME
        txtSKU.SetFocus
        Exit Function
    End If
    
    If Len(Trim$(txtProductName.Text)) = 0 Then
        MsgBox "Please enter a product name.", vbExclamation, APP_NAME
        txtProductName.SetFocus
        Exit Function
    End If
    
    If cboCategory.ListIndex < 0 Then
        MsgBox "Please select a category.", vbExclamation, APP_NAME
        cboCategory.SetFocus
        Exit Function
    End If
    
    If Not IsValidPrice(txtPrice.Text) Then
        MsgBox "Please enter a valid price between " & FormatCurrencyValue(MIN_PRICE) & " and " & FormatCurrencyValue(MAX_PRICE) & ".", vbExclamation, APP_NAME
        txtPrice.SetFocus
        Exit Function
    End If
    
    If Not IsValidQuantity(txtQuantity.Text) Then
        MsgBox "Please enter a valid quantity between " & MIN_QUANTITY & " and " & MAX_QUANTITY & ".", vbExclamation, APP_NAME
        txtQuantity.SetFocus
        Exit Function
    End If
    
    If Not IsValidQuantity(txtReorderLevel.Text) Then
        MsgBox "Please enter a valid reorder level.", vbExclamation, APP_NAME
        txtReorderLevel.SetFocus
        Exit Function
    End If
    
    ValidateInput = True
End Function

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set m_Product = Nothing
End Sub
