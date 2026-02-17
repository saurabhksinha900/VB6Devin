VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_UserID As Long
Private m_Username As String
Private m_FullName As String
Private m_Role As UserRole
Private m_IsActive As Boolean
Private m_LastLogin As Date

Public Property Get UserID() As Long
    UserID = m_UserID
End Property

Public Property Get Username() As String
    Username = m_Username
End Property

Public Property Let Username(ByVal sValue As String)
    m_Username = Trim$(sValue)
End Property

Public Property Get FullName() As String
    FullName = m_FullName
End Property

Public Property Let FullName(ByVal sValue As String)
    m_FullName = Trim$(sValue)
End Property

Public Property Get Role() As UserRole
    Role = m_Role
End Property

Public Property Let Role(ByVal eValue As UserRole)
    m_Role = eValue
End Property

Public Property Get IsActive() As Boolean
    IsActive = m_IsActive
End Property

Public Property Get LastLogin() As Date
    LastLogin = m_LastLogin
End Property

Public Property Get RoleName() As String
    Select Case m_Role
        Case roleAdmin
            RoleName = "Administrator"
        Case roleManager
            RoleName = "Manager"
        Case roleClerk
            RoleName = "Clerk"
        Case Else
            RoleName = "Unknown"
    End Select
End Property

Public Property Get CanEditProducts() As Boolean
    CanEditProducts = (m_Role = roleAdmin Or m_Role = roleManager)
End Property

Public Property Get CanDeleteProducts() As Boolean
    CanDeleteProducts = (m_Role = roleAdmin)
End Property

Public Property Get CanManageUsers() As Boolean
    CanManageUsers = (m_Role = roleAdmin)
End Property

Public Function Authenticate(ByVal sUsername As String, ByVal sPassword As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim sSQL As String
    Dim sHashedPassword As String
    
    sHashedPassword = SimpleHash(sPassword)
    
    sSQL = "SELECT * FROM Users WHERE Username = '" & SafeString(sUsername) & "' " & _
           "AND PasswordHash = '" & sHashedPassword & "' " & _
           "AND IsActive = True"
    
    Set rs = ExecuteQuery(sSQL)
    
    If rs Is Nothing Then
        Authenticate = False
        Exit Function
    End If
    
    If rs.EOF Then
        rs.Close
        Set rs = Nothing
        Authenticate = False
        Exit Function
    End If
    
    m_UserID = rs!UserID
    m_Username = rs!Username & ""
    m_FullName = rs!FullName & ""
    m_Role = rs!Role
    m_IsActive = rs!IsActive
    m_LastLogin = Now
    
    rs.Close
    Set rs = Nothing
    
    ExecuteNonQuery "UPDATE Users SET LastLogin = #" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & "# " & _
                    "WHERE UserID = " & CStr(m_UserID)
    
    Authenticate = True
    Exit Function

ErrorHandler:
    LogError "clsUser.Authenticate", Err.Number, Err.Description
    Authenticate = False
End Function

Public Function ChangePassword(ByVal sOldPassword As String, ByVal sNewPassword As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim sOldHash As String
    Dim sNewHash As String
    Dim sCurrentHash As String
    
    sOldHash = SimpleHash(sOldPassword)
    sCurrentHash = ExecuteScalar("SELECT PasswordHash FROM Users WHERE UserID = " & CStr(m_UserID)) & ""
    
    If sOldHash <> sCurrentHash Then
        ChangePassword = False
        Exit Function
    End If
    
    If Len(sNewPassword) < 6 Then
        ChangePassword = False
        Exit Function
    End If
    
    sNewHash = SimpleHash(sNewPassword)
    ChangePassword = (ExecuteNonQuery("UPDATE Users SET PasswordHash = '" & sNewHash & "' " & _
                                      "WHERE UserID = " & CStr(m_UserID)) > 0)
    Exit Function

ErrorHandler:
    LogError "clsUser.ChangePassword", Err.Number, Err.Description
    ChangePassword = False
End Function

Private Sub Class_Initialize()
    m_UserID = 0
    m_Username = ""
    m_FullName = ""
    m_Role = roleClerk
    m_IsActive = True
    m_LastLogin = Now
End Sub
