VERSION 5.00
Begin VB.Form frmReport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Inventory Reports"
   ClientHeight    =   5400
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7200
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   5400
   ScaleWidth      =   7200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExport 
      Caption         =   "&Export to CSV"
      Height          =   375
      Left            =   4680
      TabIndex        =   4
      Top             =   4920
      Width           =   1455
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   4920
      Width           =   1215
   End
   Begin VB.Frame fraReportType 
      Caption         =   "Report Type"
      Height          =   1215
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6975
      Begin VB.CommandButton cmdGenerate 
         Caption         =   "&Generate"
         Height          =   375
         Left            =   5520
         TabIndex        =   7
         Top             =   480
         Width           =   1215
      End
      Begin VB.OptionButton optLowStock 
         Caption         =   "Low Stock Alert"
         Height          =   255
         Left            =   3720
         TabIndex        =   6
         Top             =   360
         Width           =   1695
      End
      Begin VB.OptionButton optByCategory 
         Caption         =   "By Category"
         Height          =   255
         Left            =   2040
         TabIndex        =   5
         Top             =   360
         Width           =   1455
      End
      Begin VB.OptionButton optSummary 
         Caption         =   "Summary"
         Height          =   255
         Left            =   360
         TabIndex        =   1
         Top             =   360
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.OptionButton optValueReport 
         Caption         =   "Inventory Value"
         Height          =   255
         Left            =   360
         TabIndex        =   8
         Top             =   720
         Width           =   1455
      End
   End
   Begin VB.TextBox txtReport 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3375
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   2
      Top             =   1440
      Width           =   6975
   End
End
Attribute VB_Name = "frmReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_ReportData As String

Private Sub Form_Load()
    m_ReportData = ""
    txtReport.Text = "Select a report type and click Generate."
End Sub

Private Sub cmdGenerate_Click()
    Screen.MousePointer = vbHourglass
    
    If optSummary.Value Then
        GenerateSummaryReport
    ElseIf optByCategory.Value Then
        GenerateCategoryReport
    ElseIf optLowStock.Value Then
        GenerateLowStockReport
    ElseIf optValueReport.Value Then
        GenerateValueReport
    End If
    
    Screen.MousePointer = vbDefault
End Sub

Private Sub GenerateSummaryReport()
    Dim oInventory As New clsInventory
    Dim sReport As String
    Dim lCount As Long
    Dim curTotal As Currency
    
    lCount = oInventory.GetProductCount()
    curTotal = oInventory.GetTotalInventoryValue()
    
    sReport = String$(60, "=") & vbCrLf
    sReport = sReport & "        INVENTORY SUMMARY REPORT" & vbCrLf
    sReport = sReport & "        Generated: " & Format$(Now, "mm/dd/yyyy hh:nn:ss AM/PM") & vbCrLf
    sReport = sReport & String$(60, "=") & vbCrLf & vbCrLf
    sReport = sReport & "Total Active Products:    " & CStr(lCount) & vbCrLf
    sReport = sReport & "Total Inventory Value:    " & FormatCurrencyValue(curTotal) & vbCrLf & vbCrLf
    
    Dim colLow As Collection
    Set colLow = oInventory.GetLowStockProducts()
    sReport = sReport & "Low Stock Items:          " & CStr(colLow.Count) & vbCrLf
    sReport = sReport & String$(60, "-") & vbCrLf
    
    If colLow.Count > 0 Then
        sReport = sReport & vbCrLf & "LOW STOCK ITEMS:" & vbCrLf
        Dim oProduct As clsProduct
        Dim i As Long
        For i = 1 To colLow.Count
            Set oProduct = colLow(i)
            sReport = sReport & "  - " & oProduct.ProductName & " (Qty: " & oProduct.QuantityInStock & ")" & vbCrLf
        Next i
    End If
    
    sReport = sReport & vbCrLf & String$(60, "=") & vbCrLf
    sReport = sReport & "End of Report"
    
    m_ReportData = sReport
    txtReport.Text = sReport
    Set oInventory = Nothing
End Sub

Private Sub GenerateCategoryReport()
    Dim oInventory As New clsInventory
    Dim sReport As String
    Dim eCategory As ProductCategory
    Dim colProducts As Collection
    Dim oProduct As clsProduct
    Dim i As Long
    
    sReport = String$(60, "=") & vbCrLf
    sReport = sReport & "        CATEGORY REPORT" & vbCrLf
    sReport = sReport & "        Generated: " & Format$(Now, "mm/dd/yyyy hh:nn:ss AM/PM") & vbCrLf
    sReport = sReport & String$(60, "=") & vbCrLf & vbCrLf
    
    For eCategory = catElectronics To catOther
        Set colProducts = oInventory.SearchByCategory(eCategory)
        
        sReport = sReport & GetCategoryName(eCategory) & " (" & colProducts.Count & " items)" & vbCrLf
        sReport = sReport & String$(40, "-") & vbCrLf
        
        If colProducts.Count > 0 Then
            For i = 1 To colProducts.Count
                Set oProduct = colProducts(i)
                sReport = sReport & "  " & oProduct.SKU & "  " & _
                           Left$(oProduct.ProductName & Space$(30), 30) & _
                           FormatCurrencyValue(oProduct.UnitPrice) & _
                           "  Qty: " & oProduct.QuantityInStock & vbCrLf
            Next i
        Else
            sReport = sReport & "  (No products)" & vbCrLf
        End If
        
        sReport = sReport & vbCrLf
    Next eCategory
    
    sReport = sReport & String$(60, "=") & vbCrLf
    sReport = sReport & "End of Report"
    
    m_ReportData = sReport
    txtReport.Text = sReport
    Set oInventory = Nothing
End Sub

Private Sub GenerateLowStockReport()
    Dim oInventory As New clsInventory
    Dim sReport As String
    Dim colLow As Collection
    Dim oProduct As clsProduct
    Dim i As Long
    
    Set colLow = oInventory.GetLowStockProducts()
    
    sReport = String$(60, "=") & vbCrLf
    sReport = sReport & "        LOW STOCK ALERT REPORT" & vbCrLf
    sReport = sReport & "        Generated: " & Format$(Now, "mm/dd/yyyy hh:nn:ss AM/PM") & vbCrLf
    sReport = sReport & String$(60, "=") & vbCrLf & vbCrLf
    
    If colLow.Count = 0 Then
        sReport = sReport & "No low stock items found. All items are above reorder levels." & vbCrLf
    Else
        sReport = sReport & "WARNING: " & colLow.Count & " item(s) at or below reorder level!" & vbCrLf & vbCrLf
        sReport = sReport & Left$("SKU" & Space$(15), 15) & _
                   Left$("Product Name" & Space$(25), 25) & _
                   Left$("Stock" & Space$(8), 8) & _
                   "Reorder Lvl" & vbCrLf
        sReport = sReport & String$(60, "-") & vbCrLf
        
        For i = 1 To colLow.Count
            Set oProduct = colLow(i)
            sReport = sReport & Left$(oProduct.SKU & Space$(15), 15) & _
                       Left$(oProduct.ProductName & Space$(25), 25) & _
                       Left$(CStr(oProduct.QuantityInStock) & Space$(8), 8) & _
                       CStr(oProduct.ReorderLevel) & vbCrLf
        Next i
    End If
    
    sReport = sReport & vbCrLf & String$(60, "=") & vbCrLf
    sReport = sReport & "End of Report"
    
    m_ReportData = sReport
    txtReport.Text = sReport
    Set oInventory = Nothing
End Sub

Private Sub GenerateValueReport()
    Dim oInventory As New clsInventory
    Dim sReport As String
    Dim oProduct As clsProduct
    Dim i As Long
    Dim curGrandTotal As Currency
    
    oInventory.LoadAll
    
    sReport = String$(70, "=") & vbCrLf
    sReport = sReport & "        INVENTORY VALUE REPORT" & vbCrLf
    sReport = sReport & "        Generated: " & Format$(Now, "mm/dd/yyyy hh:nn:ss AM/PM") & vbCrLf
    sReport = sReport & String$(70, "=") & vbCrLf & vbCrLf
    
    sReport = sReport & Left$("Product" & Space$(25), 25) & _
               Left$("Price" & Space$(12), 12) & _
               Left$("Qty" & Space$(8), 8) & _
               "Total Value" & vbCrLf
    sReport = sReport & String$(70, "-") & vbCrLf
    
    curGrandTotal = 0
    
    For i = 1 To oInventory.Count
        Set oProduct = oInventory.Item(i)
        sReport = sReport & Left$(oProduct.ProductName & Space$(25), 25) & _
                   Left$(FormatCurrencyValue(oProduct.UnitPrice) & Space$(12), 12) & _
                   Left$(CStr(oProduct.QuantityInStock) & Space$(8), 8) & _
                   FormatCurrencyValue(oProduct.TotalValue) & vbCrLf
        curGrandTotal = curGrandTotal + oProduct.TotalValue
    Next i
    
    sReport = sReport & String$(70, "-") & vbCrLf
    sReport = sReport & Left$("GRAND TOTAL" & Space$(45), 45) & _
               FormatCurrencyValue(curGrandTotal) & vbCrLf
    
    sReport = sReport & vbCrLf & String$(70, "=") & vbCrLf
    sReport = sReport & "End of Report"
    
    m_ReportData = sReport
    txtReport.Text = sReport
    Set oInventory = Nothing
End Sub

Private Sub cmdExport_Click()
    If Len(m_ReportData) = 0 Then
        MsgBox "Please generate a report first.", vbExclamation, APP_NAME
        Exit Sub
    End If
    
    Dim sFileName As String
    Dim iFile As Integer
    
    sFileName = App.Path & "\Report_" & Format$(Now, "YYYYMMDD_HHnnss") & ".txt"
    iFile = FreeFile
    
    On Error GoTo ExportError
    
    Open sFileName For Output As #iFile
    Print #iFile, m_ReportData
    Close #iFile
    
    MsgBox "Report exported to:" & vbCrLf & sFileName, vbInformation, APP_NAME
    Exit Sub

ExportError:
    MsgBox "Error exporting report: " & Err.Description, vbExclamation, APP_NAME
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub
