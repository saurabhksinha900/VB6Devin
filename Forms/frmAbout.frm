VERSION 5.00
Begin VB.Form frmAbout 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "About"
   ClientHeight    =   2760
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2760
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   1680
      TabIndex        =   0
      Top             =   2280
      Width           =   1215
   End
   Begin VB.Label lblAppName 
      Alignment       =   2  'Center
      Caption         =   "Inventory Management System"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   4215
   End
   Begin VB.Label lblVersion 
      Alignment       =   2  'Center
      Caption         =   "Version 1.0.0"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   720
      Width           =   4215
   End
   Begin VB.Label lblCopyright 
      Alignment       =   2  'Center
      Caption         =   "Copyright 2024 Sample Corp"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   1080
      Width           =   4215
   End
   Begin VB.Label lblDescription 
      Alignment       =   2  'Center
      Caption         =   "A complete inventory management solution built with Visual Basic 6.0. Manages products, stock levels, and generates reports."
      Height          =   615
      Left            =   360
      TabIndex        =   4
      Top             =   1440
      Width           =   3975
      WordWrap        =   -1  'True
   End
End
Attribute VB_Name = "frmAbout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    lblVersion.Caption = "Version " & APP_VERSION
    lblCopyright.Caption = "Copyright " & Year(Now) & " " & APP_COMPANY
End Sub

Private Sub cmdOK_Click()
    Unload Me
End Sub
