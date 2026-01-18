Attribute VB_Name = "protocol"
Option Explicit

' Process incoming data from client
Public Sub process_data(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_data_Err

    Dim sCommand As String
    Dim sParts() As String

    ' Split data by space
    sParts = Split(sData, " ")

    If UBound(sParts) < 0 Then Exit Sub

    sCommand = sParts(0)

    ' Handle different protocol commands
    Select Case sCommand
        Case "client002"
            Call process_versioncheck(Index, sData)
        Case "@"
            Call process_login(Index, sData)
        Case "REGISTER"
            Call process_register(Index, sData)
        Case "INFORETRIEVE"
            Call process_inforetrieve(Index)
        Case "GETCREDITS"
            Call process_getcredits(Index)
        Case "INITUNITLISTENER"
            Call process_initunitlistener(Index)
        Case "GETAVAILABLESETS"
            Call process_getavailablesets(Index)
        Case "APPROVENAME"
            Call process_approvename(Index, sData)
        Case "MESSENGERINIT"
            Call process_messengerinit(Index)
        Case "MESSENGER_ASSIGNPERSMSG"
            Call process_assignpersmsg(Index, sData)
        Case "MESSENGER_SENDMSG"
            Call process_sendmsg(Index, sData)
        Case "MESSENGER_GETBUDDY"
            Call process_getbuddy(Index, sData)
        Case "MESSENGER_ACCEPTBUDDY"
            Call accept_buddy(Index, sParts(1))
        Case "MESSENGER_DECLINEBUDDY"
            Call reject_buddy(Index, sParts(1))
        Case "MESSENGER_REQUESTBUDDY"
            Call send_buddy_request(Index, sParts(1))
        Case "MESSENGER_REMOVEBUDDY"
            Call remove_buddy(Index, sParts(1))
        Case "GETFLATINFO"
            Call process_getflatinfo(Index, sData)
        Case "SEARCHBUSYFLATS"
            Call process_searchbusyflats(Index)
        Case "GOTOFLAT"
            Call process_gotoflat(Index, sData)
        Case "LETUSERIN"
            Call process_letuserin(Index, sData)
        Case "GOAWAY"
            Call leave_room(Index)
        Case "CHAT"
            Call process_room_chat(Index, Right$(sData, Len(sData) - 5))
        Case "SHOUT"
            Call process_room_shout(Index, Right$(sData, Len(sData) - 6))
        Case "WHISPER"
            Call process_whisper(Index, sData)
        Case "Move"
            Call process_move(Index, sData)
        Case "Dance"
            Call process_dance(Index, sData)
        Case "Wave"
            Call process_wave(Index)
        Case "CarryDrink"
            Call process_carrydrink(Index, sData)
        Case "STOP"
            Call process_stop(Index)
        Case "GETSTRIP"
            Call process_getstrip(Index)
        Case "GETORDERINFO"
            Call process_getorderinfo(Index)
        Case "PURCHASE"
            Call process_purchase(Index, sData)
        Case "PLACESTUFF"
            Call process_placestuff(Index, sData)
        Case "MOVESTUFF"
            Call process_movestuff(Index, sData)
        Case "SETSTUFFDATA"
            Call process_setstuffdata(Index, sData)
        Case "PICKUPSTUFF"
            Call process_pickupstuff(Index, sData)
        Case "SETFLATINFO"
            Call process_setflatinfo(Index, sData)
        Case "UPDATE"
            Call process_update(Index, sData)
        Case "QUIT"
            Call unload_socket(Index)
        Case "CRY_FOR_HELP"
            Call process_cryforhelp(Index, sData)
        Case "PICK_CRYFORHELP"
            Call process_pickcryforhelp(Index, sData)
        Case Else
            ' Unknown command - log it
            If debug_mode = "True" Then
                Call add_status("Unknown command: " & sCommand)
            End If
    End Select

    Exit Sub

process_data_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "process_data", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process version check
Public Sub process_versioncheck(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_versioncheck_Err

    If sData = "client002" Then
        Call send_data(Index, "ENCRYPTION_OFF" & Chr$(13))
        Call send_data(Index, "SECRET_KEY " & "0123456789" & Chr$(13))
    Else
        Call send_data(Index, "ERROR: Version not correct" & Chr$(13))
    End If

    Exit Sub

process_versioncheck_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "VERSIONCHECK", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process login
Public Sub process_login(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_login_Err

    Dim sParts() As String
    Dim sUsername As String
    Dim sPassword As String
    Dim sDBPassword As String
    Dim sBanned As String

    sParts = Split(sData, " ")

    If UBound(sParts) < 2 Then Exit Sub

    sUsername = sql_filter(sParts(1))
    sPassword = sql_filter(sParts(2))

    ' Check if user exists
    If mysql_query("SELECT id FROM users WHERE name = '" & sUsername & "'") = 0 Then
        Call send_data(Index, "ERROR: User not found" & Chr$(13))
        Exit Sub
    End If

    ' Check password
    sDBPassword = mysql_get_field("SELECT password FROM users WHERE name = '" & sUsername & "'")

    If sDBPassword <> sPassword Then
        Call send_data(Index, "ERROR: Password incorrect" & Chr$(13))
        Exit Sub
    End If

    ' Check if banned
    sBanned = mysql_get_field("SELECT banned FROM users WHERE name = '" & sUsername & "'")

    If sBanned = "1" Or sBanned = "2" Then
        Call send_data(Index, "ERROR: Account banned" & Chr$(13))
        Exit Sub
    End If

    ' Set user data
    user_data(Index).name = sUsername
    user_data(Index).in_room = "main"

    ' Load user data from database
    Call load_user_data(Index)

    ' Update online status
    Call mysql_execute("UPDATE users SET online = '1' WHERE name = '" & sUsername & "'")

    ' Send login success
    Call send_data(Index, "USEROBJECT " & build_userobject(Index) & Chr$(13))

    Exit Sub

process_login_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "LOGIN", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Load user data from database
Public Sub load_user_data(ByVal Index As Integer)
    On Error GoTo load_user_data_Err

    Dim rs As Object
    Dim sSQL As String

    sSQL = "SELECT figure, sex, mission, badge, credits FROM users WHERE name = '" & user_data(Index).name & "'"

    Set rs = mysql_connection.Execute(sSQL)

    If Not rs.EOF Then
        user_data(Index).figure = rs.Fields("figure").Value & ""
        user_data(Index).sex = rs.Fields("sex").Value & ""
        user_data(Index).mission = rs.Fields("mission").Value & ""
        user_data(Index).badge = rs.Fields("badge").Value & ""
        user_data(Index).credits = CLng(rs.Fields("credits").Value)
    End If

    rs.Close
    Set rs = Nothing

    Exit Sub

load_user_data_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "load_user_data", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Build userobject string
Public Function build_userobject(ByVal Index As Integer) As String
    On Error Resume Next

    Dim sResult As String

    sResult = user_data(Index).name & Chr$(9)
    sResult = sResult & user_data(Index).figure & Chr$(9)
    sResult = sResult & user_data(Index).sex & Chr$(9)
    sResult = sResult & user_data(Index).mission & Chr$(9)
    sResult = sResult & CStr(user_data(Index).credits)

    build_userobject = sResult
End Function

' Process registration
Public Sub process_register(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_register_Err

    Dim sParts() As String
    Dim sUsername As String
    Dim sPassword As String
    Dim sFigure As String
    Dim sSex As String
    Dim sEmail As String

    sParts = Split(sData, Chr$(9))

    If UBound(sParts) < 4 Then Exit Sub

    sUsername = sql_filter(sParts(1))
    sPassword = sql_filter(sParts(2))
    sFigure = sql_filter(sParts(3))
    sSex = sql_filter(sParts(4))

    If UBound(sParts) >= 5 Then
        sEmail = sql_filter(sParts(5))
    Else
        sEmail = ""
    End If

    ' Check if username exists
    If mysql_query("SELECT id FROM users WHERE name = '" & sUsername & "'") > 0 Then
        Call send_data(Index, "ERROR: Username already exists" & Chr$(13))
        Exit Sub
    End If

    ' Determine sex string
    If sSex = "M" Then
        sSex = "Male"
    Else
        sSex = "Female"
    End If

    ' Insert new user
    Call mysql_execute("INSERT INTO users (name, password, figure, sex, email, credits, mission) VALUES ('" & sUsername & "', '" & sPassword & "', '" & sFigure & "', '" & sSex & "', '" & sEmail & "', '100', '')")

    ' Set user data and log in
    user_data(Index).name = sUsername
    user_data(Index).figure = sFigure
    user_data(Index).sex = sSex
    user_data(Index).credits = 100
    user_data(Index).mission = ""
    user_data(Index).in_room = "main"

    ' Update online status
    Call mysql_execute("UPDATE users SET online = '1' WHERE name = '" & sUsername & "'")

    ' Send success
    Call send_data(Index, "USEROBJECT " & build_userobject(Index) & Chr$(13))

    Exit Sub

process_register_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "REGISTER", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process info retrieve
Public Sub process_inforetrieve(ByVal Index As Integer)
    On Error GoTo process_inforetrieve_Err

    Call send_data(Index, "USEROBJECT " & build_userobject(Index) & Chr$(13))

    Exit Sub

process_inforetrieve_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "INFORETRIEVE", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process get credits
Public Sub process_getcredits(ByVal Index As Integer)
    On Error GoTo process_getcredits_Err

    Call send_data(Index, "WALLETBALANCE " & CStr(user_data(Index).credits) & Chr$(13))

    Exit Sub

process_getcredits_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "GETCREDITS", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process init unit listener
Public Sub process_initunitlistener(ByVal Index As Integer)
    On Error GoTo process_initunitlistener_Err

    ' Send available figures
    Call send_data(Index, "AVAILABLESETS 11,11,11,11,11,11,11,11,11" & Chr$(13))

    Exit Sub

process_initunitlistener_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "INITUNITLISTENER", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process get available sets
Public Sub process_getavailablesets(ByVal Index As Integer)
    On Error GoTo process_getavailablesets_Err

    Call send_data(Index, "AVAILABLESETS 11,11,11,11,11,11,11,11,11" & Chr$(13))

    Exit Sub

process_getavailablesets_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "GETAVAILABLESETS", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process approve name
Public Sub process_approvename(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_approvename_Err

    Dim sParts() As String
    Dim sName As String

    sParts = Split(sData, " ")

    If UBound(sParts) < 1 Then Exit Sub

    sName = sql_filter(sParts(1))

    ' Check if name exists
    If mysql_query("SELECT id FROM users WHERE name = '" & sName & "'") > 0 Then
        Call send_data(Index, "NAME " & sName & Chr$(9) & "0" & Chr$(13))
    Else
        Call send_data(Index, "NAME_APPROVED " & sName & Chr$(13))
    End If

    Exit Sub

process_approvename_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "APPROVENAME", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process messenger init
Public Sub process_messengerinit(ByVal Index As Integer)
    On Error GoTo process_messengerinit_Err

    Dim sMessage As String

    sMessage = mysql_get_field("SELECT mission FROM users WHERE name = '" & user_data(Index).name & "'")

    Call send_data(Index, "MESSENGERSMSACCOUNT noaccount" & Chr$(13))
    Call send_data(Index, "MESSENGERREADY " & Chr$(13))
    Call send_data(Index, "MYPERSISTENTMSG " & sMessage & Chr$(13))

    ' Send buddy requests
    Call send_buddy_requests(Index)

    ' Send buddy list
    Call send_buddy_list(Index)

    Exit Sub

process_messengerinit_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "MESSENGERINIT", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process assign personal message
Public Sub process_assignpersmsg(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_assignpersmsg_Err

    Dim sMessage As String

    sMessage = sql_filter(Right$(sData, Len(sData) - 24))

    user_data(Index).mission = sMessage

    Call mysql_execute("UPDATE users SET mission = '" & sMessage & "' WHERE name = '" & user_data(Index).name & "'")

    Call send_data(Index, "MYPERSISTENTMSG " & sMessage & Chr$(13))

    Exit Sub

process_assignpersmsg_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "MESSENGER_ASSIGNPERSMSG", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process send message
Public Sub process_sendmsg(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_sendmsg_Err

    Dim sParts() As String
    Dim sTarget As String
    Dim sMessage As String
    Dim iTargetIndex As Integer

    sParts = Split(sData, " ")

    If UBound(sParts) < 2 Then Exit Sub

    sTarget = sParts(1)
    sMessage = Right$(sData, Len(sData) - Len(sParts(0)) - Len(sParts(1)) - 2)

    iTargetIndex = get_user_index(sTarget)

    If iTargetIndex > 0 Then
        Call send_data(iTargetIndex, "MESSENGER_MSG " & user_data(Index).name & " " & sMessage & Chr$(13))
    End If

    Exit Sub

process_sendmsg_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "MESSENGER_SENDMSG", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process get buddy
Public Sub process_getbuddy(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_getbuddy_Err

    Call send_buddy_list(Index)

    Exit Sub

process_getbuddy_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "MESSENGER_GETBUDDY", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process get flat info
Public Sub process_getflatinfo(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_getflatinfo_Err

    Dim sParts() As String
    Dim iRoomID As Integer

    sParts = Split(sData, "/")

    If UBound(sParts) < 1 Then Exit Sub

    iRoomID = CInt(sParts(1))

    If iRoomID >= 0 And iRoomID < habbov1.prive_rooms.Count Then
        Call send_data(Index, "FLATINFO " & habbov1.prive_rooms(iRoomID).GetName & Chr$(9) & habbov1.prive_rooms(iRoomID).GetOwner & Chr$(9) & habbov1.prive_rooms(iRoomID).GetStatus & Chr$(13))
    End If

    Exit Sub

process_getflatinfo_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "GETFLATINFO", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process search busy flats
Public Sub process_searchbusyflats(ByVal Index As Integer)
    On Error GoTo process_searchbusyflats_Err

    Dim sResult As String
    Dim i As Integer

    sResult = ""

    For i = 0 To habbov1.prive_rooms.Count - 1
        If habbov1.prive_rooms(i).GetLoaded Then
            If habbov1.prive_rooms(i).GetUsers > 0 Then
                sResult = sResult & CStr(i) & Chr$(9)
                sResult = sResult & habbov1.prive_rooms(i).GetName & Chr$(9)
                sResult = sResult & habbov1.prive_rooms(i).GetOwner & Chr$(9)
                sResult = sResult & habbov1.prive_rooms(i).GetStatus & Chr$(9)
                sResult = sResult & CStr(habbov1.prive_rooms(i).GetUsers) & Chr$(13)
            End If
        End If
        DoEvents
    Next i

    Call send_data(Index, "BUSY_FLAT_RESULTS " & sResult)

    Exit Sub

process_searchbusyflats_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "SEARCHBUSYFLATS", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process carry drink
Public Sub process_carrydrink(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_carrydrink_Err

    Dim sParts() As String
    Dim sDrink As String

    sParts = Split(sData, " ")

    If UBound(sParts) >= 1 Then
        sDrink = sParts(1)
    Else
        sDrink = "1"
    End If

    Call send_room(user_data(Index).in_room, "STATUS " & user_data(Index).name & " CarryDrink/" & sDrink & Chr$(13))

    Exit Sub

process_carrydrink_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "CarryDrink", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process stop
Public Sub process_stop(ByVal Index As Integer)
    On Error GoTo process_stop_Err

    user_data(Index).is_walking = False
    user_data(Index).dance = 0

    Call send_user_status(Index)

    Exit Sub

process_stop_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "STOP", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process get strip (hand items)
Public Sub process_getstrip(ByVal Index As Integer)
    On Error GoTo process_getstrip_Err

    Dim rs As Object
    Dim sStrip As String

    sStrip = ""

    Set rs = mysql_connection.Execute("SELECT id, sprite, color FROM user_items WHERE user_id = (SELECT id FROM users WHERE name = '" & user_data(Index).name & "') AND in_room = 0")

    Do While Not rs.EOF
        sStrip = sStrip & rs.Fields("id").Value & Chr$(9)
        sStrip = sStrip & rs.Fields("sprite").Value & Chr$(9)
        sStrip = sStrip & rs.Fields("color").Value & Chr$(13)
        rs.MoveNext
        DoEvents
    Loop

    rs.Close
    Set rs = Nothing

    Call send_data(Index, "STRIPINFO " & sStrip)

    Exit Sub

process_getstrip_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "GETSTRIP", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process get order info
Public Sub process_getorderinfo(ByVal Index As Integer)
    On Error GoTo process_getorderinfo_Err

    Dim rs As Object
    Dim sOrder As String

    sOrder = ""

    Set rs = mysql_connection.Execute("SELECT id, name, sprite, price FROM catalog_items ORDER BY id")

    Do While Not rs.EOF
        sOrder = sOrder & rs.Fields("id").Value & Chr$(9)
        sOrder = sOrder & rs.Fields("name").Value & Chr$(9)
        sOrder = sOrder & rs.Fields("sprite").Value & Chr$(9)
        sOrder = sOrder & rs.Fields("price").Value & Chr$(13)
        rs.MoveNext
        DoEvents
    Loop

    rs.Close
    Set rs = Nothing

    Call send_data(Index, "ORDERINFO " & sOrder)

    Exit Sub

process_getorderinfo_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "GETORDERINFO", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process purchase
Public Sub process_purchase(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_purchase_Err

    Dim sParts() As String
    Dim iItemID As Integer
    Dim iPrice As Integer
    Dim sSprite As String
    Dim sColor As String

    sParts = Split(sData, " ")

    If UBound(sParts) < 1 Then Exit Sub

    iItemID = CInt(sParts(1))

    ' Get item info
    iPrice = CInt(mysql_get_field("SELECT price FROM catalog_items WHERE id = " & CStr(iItemID)))
    sSprite = mysql_get_field("SELECT sprite FROM catalog_items WHERE id = " & CStr(iItemID))
    sColor = mysql_get_field("SELECT color FROM catalog_items WHERE id = " & CStr(iItemID))

    ' Check if user has enough credits
    If user_data(Index).credits < iPrice Then
        Call send_data(Index, "PURCHASE_NOBALANCE " & Chr$(13))
        Exit Sub
    End If

    ' Deduct credits
    user_data(Index).credits = user_data(Index).credits - iPrice
    Call mysql_execute("UPDATE users SET credits = " & CStr(user_data(Index).credits) & " WHERE name = '" & user_data(Index).name & "'")

    ' Add item to user
    Call mysql_execute("INSERT INTO user_items (user_id, sprite, color, in_room) VALUES ((SELECT id FROM users WHERE name = '" & user_data(Index).name & "'), '" & sSprite & "', '" & sColor & "', 0)")

    ' Send success
    Call send_data(Index, "PURCHASE_OK " & Chr$(13))
    Call send_data(Index, "WALLETBALANCE " & CStr(user_data(Index).credits) & Chr$(13))
    Call send_data(Index, "ADDSTRIPITEM " & sSprite & Chr$(9) & sColor & Chr$(13))

    Exit Sub

process_purchase_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "PURCHASE", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
    Call send_data(Index, "PURCHASE_ERROR " & Chr$(13))
End Sub

' Process place stuff
Public Sub process_placestuff(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_placestuff_Err

    Dim sParts() As String
    Dim iItemID As Integer
    Dim iX As Integer
    Dim iY As Integer
    Dim iRotation As Integer

    sParts = Split(sData, " ")

    If UBound(sParts) < 4 Then Exit Sub

    iItemID = CInt(sParts(1))
    iX = CInt(sParts(2))
    iY = CInt(sParts(3))
    iRotation = CInt(sParts(4))

    ' Update item location
    Call mysql_execute("UPDATE user_items SET in_room = " & CStr(user_data(Index).room_number) & ", x = " & CStr(iX) & ", y = " & CStr(iY) & ", rotation = " & CStr(iRotation) & " WHERE id = " & CStr(iItemID))

    ' Send active object update
    Call send_room(user_data(Index).in_room, "ACTIVEOBJECT_UPDATE " & CStr(iItemID) & " " & CStr(iX) & " " & CStr(iY) & " " & CStr(iRotation) & Chr$(13))

    Exit Sub

process_placestuff_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "PLACESTUFF", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process move stuff
Public Sub process_movestuff(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_movestuff_Err

    ' Similar to place stuff
    Call process_placestuff(Index, sData)

    Exit Sub

process_movestuff_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "MOVESTUFF", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process set stuff data
Public Sub process_setstuffdata(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_setstuffdata_Err

    Dim sParts() As String
    Dim iItemID As Integer
    Dim sValue As String

    sParts = Split(sData, " ")

    If UBound(sParts) < 2 Then Exit Sub

    iItemID = CInt(sParts(1))
    sValue = sParts(2)

    ' Update item data
    Call mysql_execute("UPDATE user_items SET ovalue = '" & sql_filter(sValue) & "' WHERE id = " & CStr(iItemID))

    ' Check for switch on/off
    If sValue = "ON" Then
        Call send_room(user_data(Index).in_room, "ACTIVEOBJECT_UPDATE " & CStr(iItemID) & " ON" & Chr$(13))
    ElseIf sValue = "OFF" Then
        Call send_room(user_data(Index).in_room, "ACTIVEOBJECT_UPDATE " & CStr(iItemID) & " OFF" & Chr$(13))
    ElseIf sValue = "TRUE" Then
        Call send_room(user_data(Index).in_room, "ACTIVEOBJECT_UPDATE " & CStr(iItemID) & " TRUE" & Chr$(13))
    ElseIf sValue = "FALSE" Then
        Call send_room(user_data(Index).in_room, "ACTIVEOBJECT_UPDATE " & CStr(iItemID) & " FALSE" & Chr$(13))
    End If

    Exit Sub

process_setstuffdata_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "SETSTUFFDATA", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process pickup stuff
Public Sub process_pickupstuff(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_pickupstuff_Err

    Dim sParts() As String
    Dim iItemID As Integer

    sParts = Split(sData, " ")

    If UBound(sParts) < 1 Then Exit Sub

    iItemID = CInt(sParts(1))

    ' Move item back to hand
    Call mysql_execute("UPDATE user_items SET in_room = 0 WHERE id = " & CStr(iItemID))

    ' Send update
    Call send_room(user_data(Index).in_room, "ACTIVE_OBJECTS " & Chr$(13))

    Exit Sub

process_pickupstuff_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "PICKUPSTUFF", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process set flat info
Public Sub process_setflatinfo(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_setflatinfo_Err

    Dim sParts() As String
    Dim iRoomID As Integer
    Dim sStatus As String

    sParts = Split(sData, "/")

    If UBound(sParts) < 2 Then Exit Sub

    iRoomID = user_data(Index).room_number
    sStatus = sParts(2)

    ' Update room status
    Call mysql_execute("UPDATE priv_rooms SET status = '" & sql_filter(sStatus) & "' WHERE id = " & CStr(iRoomID))

    Call send_data(Index, "SETFLATINFO " & CStr(iRoomID) & "/" & sStatus & Chr$(13))

    Exit Sub

process_setflatinfo_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "SETFLATINFO", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process update (figure/look)
Public Sub process_update(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_update_Err

    Dim sParts() As String
    Dim sFigure As String
    Dim sSex As String

    sParts = Split(sData, Chr$(9))

    If UBound(sParts) < 1 Then Exit Sub

    sFigure = sql_filter(sParts(1))

    If UBound(sParts) >= 2 Then
        sSex = sql_filter(sParts(2))
    Else
        sSex = user_data(Index).sex
    End If

    user_data(Index).figure = sFigure
    user_data(Index).sex = sSex

    Call mysql_execute("UPDATE users SET figure = '" & sFigure & "', sex = '" & sSex & "' WHERE name = '" & user_data(Index).name & "'")

    Call send_data(Index, "USEROBJECT " & build_userobject(Index) & Chr$(13))

    Exit Sub

process_update_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "UPDATE", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process cry for help
Public Sub process_cryforhelp(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_cryforhelp_Err

    Dim sMessage As String
    Dim i As Integer

    sMessage = Right$(sData, Len(sData) - 13)

    ' Send to all moderators
    For i = 1 To max_connections
        If user_data(i).name <> "" Then
            If user_data(i).badge <> "" Then
                Call send_data(i, "CRYFORHELP " & user_data(Index).name & " " & sMessage & Chr$(13))
            End If
        End If
        DoEvents
    Next i

    Exit Sub

process_cryforhelp_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "CRY_FOR_HELP", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process pick cry for help
Public Sub process_pickcryforhelp(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_pickcryforhelp_Err

    Dim sParts() As String
    Dim sUserName As String
    Dim iUserIndex As Integer

    sParts = Split(sData, " ")

    If UBound(sParts) < 1 Then Exit Sub

    sUserName = sParts(1)
    iUserIndex = get_user_index(sUserName)

    If iUserIndex > 0 Then
        Call send_data(iUserIndex, "PICKED_CRY " & user_data(Index).name & Chr$(13))
    End If

    Exit Sub

process_pickcryforhelp_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "PICK_CRYFORHELP", "protocol.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

