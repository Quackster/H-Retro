Attribute VB_Name = "all_sends"
Option Explicit

' Send data to a specific user by name
Public Sub send_user(ByVal sUserName As String, ByVal sData As String)
    On Error GoTo send_user_Err

    Dim i As Integer
    Dim iFound As Integer

    iFound = 0

    For i = 0 To max_connections
        If user_data(i).name = sUserName Then
            iFound = i
            Exit For
        End If
        DoEvents
    Next i

    If iFound = 0 Then Exit Sub

    If habbov1.Listen(iFound).State = 7 Then ' sckConnected
        If debug_mode = "True" Then
            p_debug.debuger.Text = p_debug.debuger.Text & "Server|User|" & sUserName & ": " & sData & vbCrLf
            p_debug.debuger.SelStart = Len(p_debug.debuger.Text)
        End If

        habbov1.Listen(iFound).SendData "# " & sData & Chr$(13) & "#" & "#"
    End If

    Exit Sub

send_user_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("User: " & sUserName & vbCrLf & "Data: " & sData, "send_user", "all_sends.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send data to all users in a room
Public Sub send_room(ByVal sRoomName As String, ByVal sData As String)
    On Error GoTo send_room_Err

    Dim i As Integer

    For i = 0 To max_connections
        If user_data(i).name <> "" Then
            If user_data(i).in_room = sRoomName Then
                If habbov1.Listen(i).State = 7 Then ' sckConnected
                    If debug_mode = "True" Then
                        p_debug.debuger.Text = p_debug.debuger.Text & "Server|Room|" & sRoomName & ": " & sData & vbCrLf
                        p_debug.debuger.SelStart = Len(p_debug.debuger.Text)
                    End If

                    habbov1.Listen(i).SendData "# " & sData & Chr$(13) & "#" & "#"
                End If
            End If
        End If
        DoEvents
    Next i

    Exit Sub

send_room_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Room: " & sRoomName & vbCrLf & "Data: " & sData, "send_room", "all_sends.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send data directly to a socket by index
Public Sub send_data(ByVal Index As Integer, ByVal sData As String)
    On Error GoTo send_data_Err

    If Index < 0 Or Index > max_connections Then Exit Sub

    If habbov1.Listen(Index).State = 7 Then ' sckConnected
        If debug_mode = "True" Then
            If user_data(Index).name <> "" Then
                p_debug.debuger.Text = p_debug.debuger.Text & "Server|Socket|" & CStr(Index) & "|" & user_data(Index).name & ": " & sData & vbCrLf
            Else
                p_debug.debuger.Text = p_debug.debuger.Text & "Server|Socket|" & CStr(Index) & ": " & sData & vbCrLf
            End If
            p_debug.debuger.SelStart = Len(p_debug.debuger.Text)
        End If

        habbov1.Listen(Index).SendData sData
    End If

    Exit Sub

send_data_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "send_data", "all_sends.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send data to all connected users (broadcast)
Public Sub send_all(ByVal sData As String)
    On Error GoTo send_all_Err

    Dim i As Integer

    For i = 0 To max_connections
        If user_data(i).name <> "" Then
            If habbov1.Listen(i).State = 7 Then ' sckConnected
                habbov1.Listen(i).SendData "# " & sData & Chr$(13) & "#" & "#"
            End If
        End If
        DoEvents
    Next i

    Exit Sub

send_all_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Data: " & sData, "send_all", "all_sends.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send room users status
Public Sub send_room_users(ByVal sRoomName As String)
    On Error GoTo send_room_users_Err

    Dim i As Integer
    Dim sUsers As String

    sUsers = ""

    For i = 0 To max_connections
        If user_data(i).name <> "" Then
            If user_data(i).in_room = sRoomName Then
                sUsers = sUsers & user_data(i).name & Chr$(9)
                sUsers = sUsers & user_data(i).figure & Chr$(9)
                sUsers = sUsers & user_data(i).sex & Chr$(9)
                sUsers = sUsers & user_data(i).mission & Chr$(9)
                sUsers = sUsers & CStr(user_data(i).x) & Chr$(9)
                sUsers = sUsers & CStr(user_data(i).y) & Chr$(9)
                sUsers = sUsers & CStr(user_data(i).z) & Chr$(13)
            End If
        End If
        DoEvents
    Next i

    If sUsers <> "" Then
        Call send_room(sRoomName, "USERS " & sUsers)
    End If

    Exit Sub

send_room_users_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Room: " & sRoomName, "send_room_users", "all_sends.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send system broadcast to all users
Public Sub send_broadcast(ByVal sMessage As String)
    On Error GoTo send_broadcast_Err

    Dim i As Integer

    For i = 0 To max_connections
        If user_data(i).name <> "" Then
            If habbov1.Listen(i).State = 7 Then ' sckConnected
                habbov1.Listen(i).SendData "# SYSTEMBROADCAST " & sMessage & Chr$(13) & "#" & "#"
            End If
        End If
        DoEvents
    Next i

    Exit Sub

send_broadcast_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Message: " & sMessage, "send_broadcast", "all_sends.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub
