Attribute VB_Name = "bfunctions"
Option Explicit

' Global Variables
Public mysql_host As String
Public mysql_database As String
Public mysql_username As String
Public mysql_password As String
Public mysql_port As String
Public server_port As String
Public debug_mode As String

Public g_chat_filter_words() As String
Public max_connections As Integer
Public user_sockets(10) As Object

' User Data Type
Public Type UserData
    name As String
    in_room As String
    room_number As Integer
    sex As String
    figure As String
    badge As String
    has_special_rights As Integer
    credits As Long
    info As String
    x As Integer
    y As Integer
    z As Single
    rotation As Integer
    head_rotation As Integer
    mission As String
    dance As Integer
    typing As Boolean
    walk_target_x As Integer
    walk_target_y As Integer
    is_walking As Boolean
    last_activity As Long
End Type

Public user_data() As UserData

' API Declarations
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As Any, ByVal lpFileName As String) As Long
Private Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long

' Chat filter function - filters out bad words
Public Function chat_filter(ByVal sData As String) As String
    On Error GoTo chat_filter_Err

    Dim i As Integer
    Dim sResult As String

    sResult = Replace(sData, "#", "")
    sResult = Replace(sResult, Chr$(10), "")
    sResult = Replace(sResult, Chr$(13), "")

    For i = 0 To UBound(g_chat_filter_words)
        sResult = Replace(sResult, g_chat_filter_words(i), "bobba", 1, -1, vbTextCompare)
        DoEvents
    Next i

    chat_filter = sResult
    Exit Function

chat_filter_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Data: " & sData, "chat_filter", "bfunctions.bas", ErrDesc, CStr(ErrNum), ErrLine)
    chat_filter = sData
End Function

' SQL filter function - prevents SQL injection
Public Function sql_filter(ByVal sData As Variant) As String
    On Error GoTo sql_filter_Err

    Dim sResult As String

    sResult = Replace(CStr(sData), "#", "")
    sResult = Replace(sResult, "'", "\'")
    sResult = Replace(sResult, Chr$(10), "")
    sResult = Replace(sResult, Chr$(13), "")

    sql_filter = sResult
    Exit Function

sql_filter_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Data: " & CStr(sData), "sql_filter", "bfunctions.bas", ErrDesc, CStr(ErrNum), ErrLine)
    sql_filter = CStr(sData)
End Function

' Error logging function
Public Sub log_error(ByVal sData As String, ByVal sProcName As String, ByVal sFileName As String, ByVal sErrDesc As String, ByVal sErrNum As String, ByVal iErrLine As Integer)
    On Error Resume Next

    Dim sLogPath As String
    Dim sLogEntry As String

    sLogPath = App.Path & "\HabboLog.log"

    Open sLogPath For Append As #1

    sLogEntry = vbCrLf & "----------------------------------------------------------------------"
    sLogEntry = sLogEntry & Date & " - " & Time & vbCrLf
    sLogEntry = sLogEntry & "File: " & sFileName & vbCrLf
    sLogEntry = sLogEntry & "Procedure: " & sProcName & vbCrLf
    sLogEntry = sLogEntry & "Error Number: " & sErrNum & vbCrLf
    sLogEntry = sLogEntry & "Error Description: " & sErrDesc & vbCrLf
    sLogEntry = sLogEntry & "Error Line: " & CStr(iErrLine) & vbCrLf
    sLogEntry = sLogEntry & "Data: " & sData & vbCrLf
    sLogEntry = sLogEntry & "----------------------------------------------------------------------" & vbCrLf

    Print #1, sLogEntry

    Close #1
End Sub

' Read INI file function
Public Function read_ini(ByVal sSection As String, ByVal sKey As String, ByVal sFilePath As String) As String
    On Error Resume Next

    Dim sResult As String
    Dim lRetVal As Long

    sResult = String(255, Chr$(0))
    lRetVal = GetPrivateProfileString(sSection, sKey, "", sResult, 255, sFilePath)

    read_ini = Left$(sResult, lRetVal)
End Function

' Write INI file function
Public Sub write_ini(ByVal sSection As String, ByVal sKey As String, ByVal sValue As String, ByVal sFilePath As String)
    On Error Resume Next
    Call WritePrivateProfileString(sSection, sKey, sValue, sFilePath)
End Sub

' Get free socket index
Public Function get_free_socket() As Integer
    On Error Resume Next

    Dim i As Integer

    For i = 1 To max_connections
        If habbov1.Listen(i).State = sckClosed Then
            get_free_socket = i
            Exit Function
        End If
        DoEvents
    Next i

    get_free_socket = 0
End Function

' Unload socket and clean up user data
Public Sub unload_socket(ByVal Index As Integer)
    On Error Resume Next

    Dim sUserName As String

    If Index < 1 Or Index > max_connections Then Exit Sub

    sUserName = user_data(Index).name

    If sUserName <> "" Then
        Call mysql_execute("UPDATE users SET online = '0' WHERE name = '" & sUserName & "'")
        Call remove_user_from_room(Index)
    End If

    habbov1.Listen(Index).Close

    user_data(Index).name = ""
    user_data(Index).in_room = ""
    user_data(Index).room_number = 0
    user_data(Index).sex = ""
    user_data(Index).figure = ""
    user_data(Index).badge = ""
    user_data(Index).has_special_rights = 0
    user_data(Index).credits = 0
    user_data(Index).info = ""
    user_data(Index).x = 0
    user_data(Index).y = 0
    user_data(Index).z = 0
    user_data(Index).rotation = 0
    user_data(Index).head_rotation = 0
    user_data(Index).mission = ""
    user_data(Index).dance = 0
    user_data(Index).typing = False
    user_data(Index).walk_target_x = 0
    user_data(Index).walk_target_y = 0
    user_data(Index).is_walking = False

    If Not user_sockets(Index) Is Nothing Then
        Set user_sockets(Index) = Nothing
    End If
End Sub

' Remove user from room
Public Sub remove_user_from_room(ByVal Index As Integer)
    On Error Resume Next

    Dim sRoomName As String
    Dim i As Integer

    sRoomName = user_data(Index).in_room

    If sRoomName = "" Then Exit Sub

    ' Notify other users in room that this user left
    For i = 1 To max_connections
        If user_data(i).name <> "" And user_data(i).in_room = sRoomName Then
            If i <> Index Then
                Call send_data(i, "LOGOUT " & user_data(Index).name & Chr$(13))
            End If
        End If
        DoEvents
    Next i

    user_data(Index).in_room = ""
    user_data(Index).room_number = 0
End Sub

' Check user activity
Public Sub check_user_activity(ByVal Index As Integer)
    On Error Resume Next

    Dim CurrentTime As Long

    CurrentTime = GetTickCount()

    ' Add activity check logic here if needed
End Sub

' Generate room HTML
Public Function generate_room_html() As String
    On Error Resume Next

    Dim sHTML As String
    Dim i As Integer

    sHTML = "<html><head><title>H-Retro Room List</title></head><body>"
    sHTML = sHTML & "<h1>H-Retro Room List</h1>"

    ' Add room list generation logic here

    sHTML = sHTML & "</body></html>"

    generate_room_html = sHTML
End Function
