Attribute VB_Name = "talking"
Option Explicit

' Process special talk commands (whisper)
Public Sub process_whisper(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_whisper_Err

    Dim sMessage As String
    Dim iResult As Integer

    sMessage = Right$(sData, Len(sData) - 8) ' Remove "WHISPER " prefix

    iResult = special_talk(Index, sMessage)

    If iResult Then
        ' Send whisper message
        Call send_data(Index, "WHISPER " & user_data(Index).name & " " & sMessage & Chr$(13))
    End If

    Exit Sub

process_whisper_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "process_whisper", "talking.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process special talk commands
Public Function special_talk(ByVal Index As Integer, ByRef sData As String) As Integer
    On Error GoTo special_talk_Err

    Dim sWords() As String
    Dim sCommand As String
    Dim iTargetIndex As Integer
    Dim i As Integer

    special_talk = -1

    sWords = Split(sData, " ")

    If UBound(sWords) < 1 Then Exit Function

    iTargetIndex = get_user_index_by_name(sWords(1))

    sCommand = LCase$(sWords(0))

    ' :alert command - system broadcast
    If sCommand = ":alert" Then
        If user_data(Index).badge <> "" Then ' Check if admin
            If UBound(sWords) > 1 And iTargetIndex > 0 Then
                Call send_broadcast("SYSTEMBROADCAST " & Right$(sData, Len(sData) - Len(sWords(0)) - Len(sWords(1)) - 2) & Chr$(13))
            End If
        End If
        special_talk = -1
        Exit Function
    End If

    ' :credits command - give credits
    If sCommand = ":credits" Then
        If user_data(Index).badge <> "" Then ' Check if admin
            If UBound(sWords) = 2 And iTargetIndex > 0 Then
                If CDbl(sWords(2)) > 0 Then
                    If CDbl(sWords(2)) > 100 Then
                        sWords(2) = "100"
                    End If
                    user_data(iTargetIndex).credits = CInt(sWords(2))
                    Call mysql_execute("UPDATE users SET credits='" & CStr(user_data(iTargetIndex).credits) & "' WHERE name = '" & user_data(iTargetIndex).name & "'")
                    Call send_data(iTargetIndex, "WALLETBALANCE " & CStr(user_data(iTargetIndex).credits) & Chr$(13))
                End If
            End If
        End If
        special_talk = -1
        Exit Function
    End If

    ' :ban command
    If sCommand = ":ban" Then
        If user_data(Index).badge = "mod A/" Or user_data(Index).badge <> "" Then
            If iTargetIndex > 0 Then
                If UBound(sWords) >= 1 Then
                    Call mysql_execute("UPDATE users SET banned='1' WHERE name = '" & sWords(1) & "'")
                    Call send_data(iTargetIndex, "KILLUSER " & Chr$(13))
                    Call send_broadcast("SYSTEMBROADCAST User " & sWords(1) & " has been banned." & Chr$(13))
                End If
            End If
        End If
        special_talk = -1
        Exit Function
    End If

    ' :superban command
    If sCommand = ":superban" Then
        If user_data(Index).badge = "mod A/" Or user_data(Index).badge <> "" Then
            If iTargetIndex > 0 Then
                If UBound(sWords) >= 1 Then
                    Call mysql_execute("UPDATE users SET banned='2' WHERE name = '" & sWords(1) & "'")
                    Call send_data(iTargetIndex, "KILLUSER " & Chr$(13))
                    Call send_broadcast("SYSTEMBROADCAST User " & sWords(1) & " has been super banned." & Chr$(13))
                End If
            End If
        End If
        special_talk = -1
        Exit Function
    End If

    ' :kick command
    If sCommand = ":kick" Then
        If user_data(Index).badge = "mod A/" Or user_data(Index).badge <> "" Then
            If iTargetIndex > 0 Then
                Call send_data(iTargetIndex, "KILLUSER " & Chr$(13))
            End If
        End If
        special_talk = -1
        Exit Function
    End If

    ' :create command
    If sCommand = ":create" Then
        If user_data(Index).badge <> "" Then ' Check if admin
            If UBound(sWords) >= 1 Then
                Call send_broadcast("SYSTEMBROADCAST Room creation command received." & Chr$(13))
            End If
        End If
        special_talk = -1
        Exit Function
    End If

    Exit Function

special_talk_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "special_talk", "talking.bas", ErrDesc, CStr(ErrNum), ErrLine)
    special_talk = 0
End Function

' Get user index by name (case insensitive)
Public Function get_user_index_by_name(ByVal sUserName As String) As Integer
    On Error Resume Next

    Dim i As Integer

    For i = 1 To max_connections
        If LCase$(user_data(i).name) = LCase$(sUserName) Then
            get_user_index_by_name = i
            Exit Function
        End If
        DoEvents
    Next i

    get_user_index_by_name = 0
End Function

' Process chat message
Public Sub process_chat(ByVal Index As Integer, ByVal sMessage As String)
    On Error GoTo process_chat_Err

    Dim sFilteredMessage As String

    sFilteredMessage = chat_filter(sMessage)

    ' Send chat message to room
    Call send_room(user_data(Index).in_room, "CHAT " & user_data(Index).name & " " & sFilteredMessage & Chr$(13))

    Exit Sub

process_chat_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Message: " & sMessage, "process_chat", "talking.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process shout message
Public Sub process_shout(ByVal Index As Integer, ByVal sMessage As String)
    On Error GoTo process_shout_Err

    Dim sFilteredMessage As String

    sFilteredMessage = chat_filter(sMessage)

    ' Send shout message to room
    Call send_room(user_data(Index).in_room, "SHOUT " & user_data(Index).name & " " & sFilteredMessage & Chr$(13))

    Exit Sub

process_shout_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Message: " & sMessage, "process_shout", "talking.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send buddy list to user
Public Sub send_buddy_list(ByVal Index As Integer)
    On Error GoTo send_buddy_list_Err

    Dim rs As Object
    Dim sBuddyList As String

    Set rs = mysql_connection.Execute("SELECT buddy FROM buddy WHERE name = '" & user_data(Index).name & "'")

    sBuddyList = ""

    Do While Not rs.EOF
        sBuddyList = sBuddyList & rs.Fields("buddy").Value & Chr$(9)
        rs.MoveNext
        DoEvents
    Loop

    rs.Close
    Set rs = Nothing

    Call send_data(Index, "BUDDYLIST " & sBuddyList & Chr$(13))

    Exit Sub

send_buddy_list_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "send_buddy_list", "talking.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send buddy requests to user
Public Sub send_buddy_requests(ByVal Index As Integer)
    On Error GoTo send_buddy_requests_Err

    Dim rs As Object
    Dim sRequests As String

    Set rs = mysql_connection.Execute("SELECT request FROM buddy_requests WHERE name = '" & user_data(Index).name & "'")

    sRequests = ""

    Do While Not rs.EOF
        sRequests = sRequests & rs.Fields("request").Value & Chr$(9)
        rs.MoveNext
        DoEvents
    Loop

    rs.Close
    Set rs = Nothing

    Call send_data(Index, "BUDDYADDREQUESTS " & sRequests & Chr$(13))

    Exit Sub

send_buddy_requests_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "send_buddy_requests", "talking.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send phone tickets to user
Public Sub send_phone_tickets(ByVal Index As Integer)
    On Error GoTo send_phone_tickets_Err

    Dim sTickets As String

    sTickets = mysql_get_field("SELECT tickets FROM users WHERE name = '" & user_data(Index).name & "'")

    Call send_data(Index, "PH_TICKETS " & sTickets & Chr$(13))

    Exit Sub

send_phone_tickets_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "send_phone_tickets", "talking.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

