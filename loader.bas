Attribute VB_Name = "loader"
Option Explicit

' MySQL connection object
Public mysql_connection As Object

' API Declarations for process management
Private Declare Function ShellExecuteA Lib "shell32.dll" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Private Declare Function CreateProcess Lib "kernel32" Alias "CreateProcessA" (ByVal lpApplicationName As String, ByVal lpCommandLine As String, lpProcessAttributes As Any, lpThreadAttributes As Any, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, lpEnvironment As Any, ByVal lpCurrentDirectory As String, lpStartupInfo As Any, lpProcessInformation As Any) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As Long, ByVal uExitCode As Long) As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Const PROCESS_TERMINATE = &H1
Private Const SW_HIDE = 0
Private Const SW_SHOW = 1

Private mysql_process_id As Long

' Start MySQL server
Public Sub start_mysql_server()
    On Error GoTo start_mysql_server_Err

    Dim sMySQLPath As String

    sMySQLPath = App.Path & "\mysql\bin\mysqld-xp.exe"

    Call add_status("Starting MySQL server...")

    ' Check if MySQL executable exists
    If Dir(sMySQLPath) = "" Then
        Call add_status("Error: MySQL server not found at " & sMySQLPath)
        Exit Sub
    End If

    ' Start MySQL process
    mysql_process_id = Shell(sMySQLPath, vbHide)

    ' Wait for MySQL to start
    Dim i As Integer
    For i = 1 To 10
        DoEvents
        Call Sleep(500)
    Next i

    Call add_status("MySQL server started.")

    ' Connect to MySQL
    Call connect_mysql

    Exit Sub

start_mysql_server_Err:
    Call add_status("Error starting MySQL: " & Err.Description)
End Sub

' Close MySQL server
Public Sub close_mysql_server()
    On Error Resume Next

    ' Close MySQL connection
    If Not mysql_connection Is Nothing Then
        mysql_connection.Close
        Set mysql_connection = Nothing
    End If

    Call add_status("MySQL connection closed.")
End Sub

' Connect to MySQL database
Public Sub connect_mysql()
    On Error GoTo connect_mysql_Err

    Dim sConnectionString As String

    Set mysql_connection = CreateObject("ADODB.Connection")

    sConnectionString = "DRIVER={MySQL ODBC 3.51 Driver};"
    sConnectionString = sConnectionString & "SERVER=" & mysql_host & ";"
    sConnectionString = sConnectionString & "DATABASE=" & mysql_database & ";"
    sConnectionString = sConnectionString & "UID=" & mysql_username & ";"
    sConnectionString = sConnectionString & "PWD=" & mysql_password & ";"
    sConnectionString = sConnectionString & "PORT=" & mysql_port & ";"
    sConnectionString = sConnectionString & "OPTION=3;"

    mysql_connection.Open sConnectionString

    Call add_status("Connected to MySQL database: " & mysql_database)

    ' Initialize data
    Call load_chat_filter
    Call load_rooms
    Call reset_user_online

    Exit Sub

connect_mysql_Err:
    Call add_status("Error connecting to MySQL: " & Err.Description)
End Sub

' Execute MySQL query (no return)
Public Sub mysql_execute(ByVal sSQL As String)
    On Error GoTo mysql_execute_Err

    If mysql_connection Is Nothing Then Exit Sub
    If mysql_connection.State <> 1 Then Exit Sub ' adStateOpen

    mysql_connection.Execute sSQL

    Exit Sub

mysql_execute_Err:
    Call log_error("SQL: " & sSQL, "mysql_execute", "loader.bas", Err.Description, CStr(Err.Number), Erl)
End Sub

' Execute MySQL query with return value
Public Function mysql_query(ByVal sSQL As String) As Integer
    On Error GoTo mysql_query_Err

    Dim rs As Object

    If mysql_connection Is Nothing Then
        mysql_query = 0
        Exit Function
    End If

    If mysql_connection.State <> 1 Then ' adStateOpen
        mysql_query = 0
        Exit Function
    End If

    Set rs = mysql_connection.Execute(sSQL)

    If rs.EOF Then
        mysql_query = 0
    Else
        mysql_query = 1
    End If

    rs.Close
    Set rs = Nothing

    Exit Function

mysql_query_Err:
    Call log_error("SQL: " & sSQL, "mysql_query", "loader.bas", Err.Description, CStr(Err.Number), Erl)
    mysql_query = 0
End Function

' Get single field value from MySQL
Public Function mysql_get_field(ByVal sSQL As String) As String
    On Error GoTo mysql_get_field_Err

    Dim rs As Object

    If mysql_connection Is Nothing Then
        mysql_get_field = ""
        Exit Function
    End If

    If mysql_connection.State <> 1 Then ' adStateOpen
        mysql_get_field = ""
        Exit Function
    End If

    Set rs = mysql_connection.Execute(sSQL)

    If rs.EOF Then
        mysql_get_field = ""
    Else
        mysql_get_field = rs.Fields(0).Value & ""
    End If

    rs.Close
    Set rs = Nothing

    Exit Function

mysql_get_field_Err:
    Call log_error("SQL: " & sSQL, "mysql_get_field", "loader.bas", Err.Description, CStr(Err.Number), Erl)
    mysql_get_field = ""
End Function

' Load chat filter words from database
Public Sub load_chat_filter()
    On Error GoTo load_chat_filter_Err

    Dim rs As Object
    Dim i As Integer

    Call add_status("Loading chat filter...")

    Set rs = mysql_connection.Execute("SELECT word FROM chat_filter")

    i = 0
    ReDim g_chat_filter_words(0)

    Do While Not rs.EOF
        ReDim Preserve g_chat_filter_words(i)
        g_chat_filter_words(i) = rs.Fields("word").Value & ""
        i = i + 1
        rs.MoveNext
        DoEvents
    Loop

    rs.Close
    Set rs = Nothing

    Call add_status("Loaded " & CStr(i) & " chat filter words.")

    Exit Sub

load_chat_filter_Err:
    Call add_status("Error loading chat filter: " & Err.Description)
End Sub

' Load rooms from database
Public Sub load_rooms()
    On Error GoTo load_rooms_Err

    Dim rs As Object
    Dim i As Integer

    Call add_status("Loading private rooms...")

    Set rs = mysql_connection.Execute("SELECT id, name, password, model, wallpaper, floor, owner, status, details FROM priv_rooms")

    i = 0

    Do While Not rs.EOF
        ' Load room data into prive_rooms control array
        If i >= habbov1.prive_rooms.Count Then
            Load habbov1.prive_rooms(i)
        End If

        habbov1.prive_rooms(i).SetRoom _
            rs.Fields("name").Value & "", _
            rs.Fields("password").Value & "", _
            CInt(rs.Fields("model").Value), _
            CInt(rs.Fields("wallpaper").Value), _
            CInt(rs.Fields("floor").Value), _
            rs.Fields("owner").Value & "", _
            rs.Fields("status").Value & "", _
            rs.Fields("details").Value & ""

        ' Load furniture for this room
        Call load_room_furniture(i, CInt(rs.Fields("id").Value))

        i = i + 1
        rs.MoveNext
        DoEvents
    Loop

    rs.Close
    Set rs = Nothing

    Call add_status("Loaded " & CStr(i) & " private rooms.")

    Exit Sub

load_rooms_Err:
    Call add_status("Error loading rooms: " & Err.Description)
End Sub

' Load furniture for a room
Public Sub load_room_furniture(ByVal iRoomIndex As Integer, ByVal iRoomID As Integer)
    On Error GoTo load_room_furniture_Err

    Dim rs As Object

    Set rs = mysql_connection.Execute("SELECT sprite, location, rotation, height, color, name, details, walk, otype, ovalue, weight FROM priv_objects WHERE room_id = " & CStr(iRoomID))

    Do While Not rs.EOF
        habbov1.prive_rooms(iRoomIndex).AddFurni _
            rs.Fields("sprite").Value & "", _
            rs.Fields("location").Value & "", _
            CInt(rs.Fields("rotation").Value), _
            CSng(rs.Fields("height").Value), _
            rs.Fields("color").Value & "", _
            rs.Fields("name").Value & "", _
            rs.Fields("details").Value & "", _
            CBool(rs.Fields("walk").Value), _
            rs.Fields("otype").Value & "", _
            rs.Fields("ovalue").Value & "", _
            CInt(rs.Fields("weight").Value)

        rs.MoveNext
        DoEvents
    Loop

    rs.Close
    Set rs = Nothing

    Exit Sub

load_room_furniture_Err:
    Call log_error("RoomIndex: " & CStr(iRoomIndex) & " RoomID: " & CStr(iRoomID), "load_room_furniture", "loader.bas", Err.Description, CStr(Err.Number), Erl)
End Sub

' Reset all users to offline
Public Sub reset_user_online()
    On Error GoTo reset_user_online_Err

    Call add_status("Resetting user online counter...")

    mysql_connection.Execute "UPDATE users SET online = '0'"

    Call add_status("User online counter reset.")

    Exit Sub

reset_user_online_Err:
    Call add_status("Error resetting online counter: " & Err.Description)
End Sub

' Start the Habbo server
Public Sub start_server()
    On Error GoTo start_server_Err

    Dim iPort As Integer
    Dim i As Integer

    iPort = CInt(server_port)

    Call add_status("Starting Server on port " & CStr(iPort) & "...")

    ' Initialize user data array
    max_connections = 100
    ReDim user_data(max_connections)

    ' Load winsock controls for connections
    For i = 1 To max_connections
        If i >= habbov1.Listen.Count Then
            Load habbov1.Listen(i)
        End If
        habbov1.Listen(i).Close
        DoEvents
    Next i

    ' Set up listener
    habbov1.Listen(0).LocalPort = iPort
    habbov1.Listen(0).Listen

    ' Enable timer for periodic checks
    habbov1.fast_check.Enabled = True

    Call add_status("Server running on port " & CStr(iPort) & ".")

    Exit Sub

start_server_Err:
    If Err.Number = 10048 Then
        Call add_status("Error: Port " & server_port & " already in use!")
    Else
        Call add_status("Error starting server: " & Err.Description)
    End If
End Sub
