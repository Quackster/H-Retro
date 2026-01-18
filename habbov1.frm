VERSION 5.00
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.Form habbov1
  Caption = "ThuGie's H-Retro - Mysql DB"
  ScaleMode = 1
  AutoRedraw = False
  FontTransparent = True
  BorderStyle = 3 'Fixed Dialog
  Icon = "habbov1.frx":0000
  LinkTopic = "Form1"
  MaxButton = 0   'False
  MinButton = 0   'False
  ClientLeft = 150
  ClientTop = 720
  ClientWidth = 7335
  ClientHeight = 3765
  StartUpPosition = 3 'Windows Default
  Begin Habbo.prive_room prive_rooms
    Index = 0
    Left = 1440
    Top = 4200
    Width = 1455
    Height = 495
    TabIndex = 2
    OleObjectBlob = "habbov1.frx":0ECA
  End
  Begin VB.TextBox htmlfile
    Left = 0
    Top = 3840
    Width = 7335
    Height = 285
    Visible = 0   'False
    Text = "habbov1.frx":0F2A
    TabIndex = 1
    MultiLine = -1  'True
    ScrollBars = 2
  End
  Begin VB.ListBox status
    Left = 0
    Top = 0
    Width = 7335
    Height = 3765
    TabIndex = 0
  End
  Begin VB.Timer fast_check
    Enabled = 0   'False
    Interval = 400
    Left = 0
    Top = 4200
  End
  Begin MSWinsockLib.Winsock Listen
    Index = 0
    OleObjectBlob = "habbov1.frx":140C
    Left = 960
    Top = 4200
  End
  Begin VB.Menu File
    Caption = "File"
    Begin VB.Menu s_server
      Caption = "Start Server"
      Enabled = 0   'False
      Shortcut = ^S
    End
    Begin VB.Menu mnuExit
      Caption = "Exit"
    End
  End
  Begin VB.Menu Extra
    Caption = "Extra"
    Begin VB.Menu view_p
      Visible = 0   'False
      Caption = "View Protocol"
    End
    Begin VB.Menu tt
      Caption = "Generate HTML!"
    End
  End
End

Attribute VB_Name = "habbov1"

Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As Any, ByVal lpFileName As String) As Long
Private Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long

Private Sub mnuExit_Click()
    On Error Resume Next
    Unload Me
End Sub

Private Sub Listen_Error(Index As Integer, ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
    On Error Resume Next
    Call unload_socket(Index)
    On Error GoTo Listen_Error_Err
    Exit Sub
Listen_Error_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Description: " & Description, "listen_Error", "habbov1.frm", ErrDesc, CStr(ErrNum), ErrLine)
    Call unload_socket(Index)
End Sub

Private Sub Listen_DataArrival(Index As Integer, ByVal bytesTotal As Long)
    On Error GoTo Listen_DataArrival_Err
    Dim sData As String
    Dim sCleanData As String

    Listen(Index).GetData sData

    sCleanData = Replace(sData, Chr$(9), "")
    sCleanData = Replace(sCleanData, Chr$(10), "")
    sCleanData = Replace(sCleanData, Chr$(13), "")

    If debug_mode = "True" Then
        p_debug.debuger.Text = p_debug.debuger.Text & "Client: " & sCleanData & vbCrLf
        p_debug.debuger.SelStart = Len(p_debug.debuger.Text)
    End If

    DoEvents
    Call process_data(Index, sData)
    Exit Sub

Listen_DataArrival_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data : " & sData, "listen_DataArrival", "habbov1.frm", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

Private Sub Listen_ConnectionRequest(Index As Integer, ByVal requestID As Long)
    On Error GoTo Listen_ConnectionRequest_Err
    Dim freeSocket As Integer
    Dim sIP As String
    Dim sBanSQL As String
    Dim BanResult As Integer

    freeSocket = get_free_socket()

    If freeSocket <> 0 Then
        Call add_status("Accepting Socket " & CStr(freeSocket) & ".")

        Listen(freeSocket).Accept requestID

        sIP = Listen(freeSocket).RemoteHostIP
        sBanSQL = "SELECT ip FROM userban WHERE ip = '" & sIP & "'"
        BanResult = mysql_query(sBanSQL)

        If BanResult > 0 Then
            ' IP is banned
            Call unload_socket(freeSocket)
        Else
            Call send_data(freeSocket, "SECRET_KEY " & Chr$(13))
        End If
    End If
    Exit Sub

Listen_ConnectionRequest_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Request: " & CStr(requestID), "listen_ConnectionRequest", "habbov1.frm", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

Private Sub Listen_Close(Index As Integer)
    On Error GoTo Listen_Close_Err
    Call unload_socket(Index)
    Exit Sub

Listen_Close_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "listen_Close", "habbov1.frm", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

Private Sub Form_Load()
    Dim sSettingsPath As String
    Dim MajorVer As Integer
    Dim MinorVer As Integer
    Dim RevisionVer As Integer

    MajorVer = App.Major
    MinorVer = App.Minor
    RevisionVer = App.Revision

    Me.Caption = App.Title & " - Running v" & CStr(MajorVer) & "." & CStr(MinorVer) & " Build: " & CStr(RevisionVer)

    If App.PrevInstance = True Then
        status.AddItem "Server already running!"
        End
    End If

    status.AddItem "Loading config file."

    sSettingsPath = App.Path & "\settings.ini"

    mysql_host = read_ini("MySQL", "Host", sSettingsPath)
    mysql_database = read_ini("MySQL", "Database", sSettingsPath)
    mysql_username = read_ini("MySQL", "Username", sSettingsPath)
    mysql_password = read_ini("MySQL", "Password", sSettingsPath)
    mysql_port = read_ini("MySQL", "Port", sSettingsPath)
    server_port = read_ini("Habbo", "Port", sSettingsPath)
    debug_mode = read_ini("Debug", "Mode", sSettingsPath)

    status.AddItem "Config file loaded."

    Call start_mysql_server

    s_server.Enabled = True

    If debug_mode = "True" Then
        p_debug.Show
    End If
End Sub

Private Sub Form_Activate()
    ' Form activated
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next

    Call close_mysql_server

    Dim i As Integer
    For i = 0 To UBound(user_data)
        If user_data(i).name <> "" Then
            Call mysql_execute("UPDATE users SET online = '0' WHERE name = '" & user_data(i).name & "'")
        End If
    Next i

    Cancel = 0
    Unload Me
    End
End Sub

Private Sub s_server_Click()
    On Error GoTo s_server_Click_Err

    Call start_server
    Exit Sub

s_server_Click_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    ErrNum = Err.Number
    ErrDesc = Err.Description
    status.AddItem "Error starting server: " & ErrDesc
End Sub

Private Sub fast_check_Timer()
    On Error Resume Next

    Dim i As Integer
    Dim CurrentTime As Long

    CurrentTime = GetTickCount()

    For i = 1 To max_connections
        If user_data(i).name <> "" Then
            If user_data(i).in_room <> "" Then
                ' Check user activity
                Call check_user_activity(i)
            End If
        End If
    Next i

    DoEvents
End Sub

Private Sub view_p_Click()
    p_debug.Show
End Sub

Private Sub tt_Click()
    ' Generate HTML functionality
    On Error Resume Next

    Dim sHTML As String
    sHTML = generate_room_html()
    htmlfile.Text = sHTML
End Sub
