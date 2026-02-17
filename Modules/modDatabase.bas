Attribute VB_Name = "modDatabase"
Option Explicit

Private m_Connection As ADODB.Connection
Private m_DbPath As String

Public Function OpenDatabase() As Boolean
    On Error GoTo ErrorHandler
    
    m_DbPath = App.Path & "\" & DB_NAME
    
    If m_Connection Is Nothing Then
        Set m_Connection = New ADODB.Connection
    End If
    
    If m_Connection.State = adStateOpen Then
        OpenDatabase = True
        Exit Function
    End If
    
    m_Connection.Provider = DB_PROVIDER
    m_Connection.ConnectionString = "Data Source=" & m_DbPath
    m_Connection.Open
    
    OpenDatabase = True
    Exit Function

ErrorHandler:
    LogError "modDatabase.OpenDatabase", Err.Number, Err.Description
    OpenDatabase = False
End Function

Public Sub CloseDatabase()
    On Error Resume Next
    
    If Not m_Connection Is Nothing Then
        If m_Connection.State = adStateOpen Then
            m_Connection.Close
        End If
        Set m_Connection = Nothing
    End If
End Sub

Public Function GetConnection() As ADODB.Connection
    If m_Connection Is Nothing Then
        OpenDatabase
    ElseIf m_Connection.State <> adStateOpen Then
        OpenDatabase
    End If
    Set GetConnection = m_Connection
End Function

Public Function ExecuteQuery(ByVal sSQL As String) As ADODB.Recordset
    On Error GoTo ErrorHandler
    
    Dim rs As New ADODB.Recordset
    Dim conn As ADODB.Connection
    
    Set conn = GetConnection()
    
    rs.Open sSQL, conn, adOpenStatic, adLockReadOnly
    Set ExecuteQuery = rs
    
    Exit Function

ErrorHandler:
    LogError "modDatabase.ExecuteQuery", Err.Number, Err.Description
    Set ExecuteQuery = Nothing
End Function

Public Function ExecuteNonQuery(ByVal sSQL As String) As Long
    On Error GoTo ErrorHandler
    
    Dim conn As ADODB.Connection
    Dim lRecordsAffected As Long
    
    Set conn = GetConnection()
    conn.Execute sSQL, lRecordsAffected
    
    ExecuteNonQuery = lRecordsAffected
    Exit Function

ErrorHandler:
    LogError "modDatabase.ExecuteNonQuery", Err.Number, Err.Description
    ExecuteNonQuery = -1
End Function

Public Function ExecuteScalar(ByVal sSQL As String) As Variant
    On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Set rs = ExecuteQuery(sSQL)
    
    If Not rs Is Nothing Then
        If Not rs.EOF Then
            ExecuteScalar = rs.Fields(0).Value
        End If
        rs.Close
        Set rs = Nothing
    End If
    
    Exit Function

ErrorHandler:
    LogError "modDatabase.ExecuteScalar", Err.Number, Err.Description
    ExecuteScalar = Null
End Function

Public Sub InitializeDatabase()
    On Error GoTo ErrorHandler
    
    Dim conn As ADODB.Connection
    Set conn = GetConnection()
    
    conn.Execute "CREATE TABLE IF NOT EXISTS Products (" & _
                 "ProductID AUTOINCREMENT PRIMARY KEY, " & _
                 "SKU VARCHAR(50) NOT NULL, " & _
                 "ProductName VARCHAR(100) NOT NULL, " & _
                 "Description VARCHAR(500), " & _
                 "Category INTEGER NOT NULL, " & _
                 "UnitPrice CURRENCY NOT NULL, " & _
                 "QuantityInStock LONG NOT NULL, " & _
                 "ReorderLevel LONG DEFAULT 10, " & _
                 "DateAdded DATETIME DEFAULT NOW(), " & _
                 "LastModified DATETIME DEFAULT NOW(), " & _
                 "IsActive BIT DEFAULT TRUE)"
    
    conn.Execute "CREATE TABLE IF NOT EXISTS Users (" & _
                 "UserID AUTOINCREMENT PRIMARY KEY, " & _
                 "Username VARCHAR(50) NOT NULL, " & _
                 "PasswordHash VARCHAR(255) NOT NULL, " & _
                 "FullName VARCHAR(100), " & _
                 "Role INTEGER NOT NULL, " & _
                 "IsActive BIT DEFAULT TRUE, " & _
                 "LastLogin DATETIME)"
    
    conn.Execute "CREATE TABLE IF NOT EXISTS AuditLog (" & _
                 "LogID AUTOINCREMENT PRIMARY KEY, " & _
                 "UserID LONG, " & _
                 "Action VARCHAR(50), " & _
                 "TableName VARCHAR(50), " & _
                 "RecordID LONG, " & _
                 "Details VARCHAR(500), " & _
                 "LogDate DATETIME DEFAULT NOW())"
    
    Exit Sub

ErrorHandler:
    LogError "modDatabase.InitializeDatabase", Err.Number, Err.Description
End Sub
