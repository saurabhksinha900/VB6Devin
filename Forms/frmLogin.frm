VERSION 5.00
Begin VB.Form frmLogin 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Inventory Manager - Login"
   ClientHeight    =   3015
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3015
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   2520
      TabIndex        =   5
      Top             =   2400
      Width           =   1215
   End
   Begin VB.CommandButton cmdLogin 
      Caption         =   "&Login"
      Default         =   -1  'True
      Height          =   375
      Left            =   960
      TabIndex        =   4
      Top             =   2400
      Width           =   1215
   End
   Begin VB.TextBox txtPassword 
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   1440
      PasswordChar    =   "*"
      TabIndex        =   3
      Top             =   1680
      Width           =   2775
   End
   Begin VB.TextBox txtUsername 
      Height          =   315
      Left            =   1440
      TabIndex        =   1
      Top             =   1080
      Width           =   2775
   End
   Begin VB.Label lblTitle 
      Alignment       =   2  'Center
      Caption         =   "Inventory Management System"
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
      TabIndex        =   6
      Top             =   360
      Width           =   4215
   End
   Begin VB.Label lblPassword 
      Caption         =   "Password:"
      Height          =   255
      Left            =   360
      TabIndex        =   2
      Top             =   1720
      Width           =   975
   End
   Begin VB.Label lblUsername 
      Caption         =   "Username:"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   1120
      Width           =   975
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_User As clsUser
Private m_LoginAttempts As Integer

Private Sub Form_Load()
    m_LoginAttempts = 0
    
    If Not OpenDatabase() Then
        MsgBox "Unable to connect to database. Please check the database file.", vbCritical, APP_NAME
        Unload Me
        Exit Sub
    End If
    
    InitializeDatabase
    txtUsername.SetFocus
End Sub

Private Sub cmdLogin_Click()
    Dim sUsername As String
    Dim sPassword As String
    
    sUsername = Trim$(txtUsername.Text)
    sPassword = txtPassword.Text
    
    If Len(sUsername) = 0 Then
        MsgBox "Please enter your username.", vbExclamation, APP_NAME
        txtUsername.SetFocus
        Exit Sub
    End If
    
    If Len(sPassword) = 0 Then
        MsgBox "Please enter your password.", vbExclamation, APP_NAME
        txtPassword.SetFocus
        Exit Sub
    End If
    
    Set m_User = New clsUser
    
    If m_User.Authenticate(sUsername, sPassword) Then
        Me.Hide
        Set frmMain.CurrentUser = m_User
        frmMain.Show
        Unload Me
    Else
        m_LoginAttempts = m_LoginAttempts + 1
        
        If m_LoginAttempts >= 3 Then
            MsgBox "Too many failed login attempts. Application will now close.", vbCritical, APP_NAME
            CloseDatabase
            Unload Me
            End
        End If
        
        MsgBox "Invalid username or password. You have " & (3 - m_LoginAttempts) & " attempt(s) remaining.", _
               vbExclamation, APP_NAME
        txtPassword.Text = ""
        txtPassword.SetFocus
    End If
End Sub

Private Sub cmdCancel_Click()
    CloseDatabase
    Unload Me
    End
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set m_User = Nothing
End Sub
