Attribute VB_Name = "priv_rooms"
Option Explicit

' Process GOTOFLAT command - enter a private room
Public Sub process_gotoflat(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_gotoflat_Err

    Dim sParts() As String
    Dim iRoomID As Integer
    Dim sPassword As String
    Dim bPasswordMatch As Boolean
    Dim i As Integer

    ' Check if user is already in a room
    If user_data(Index).in_room <> "" Then
        Call remove_user_from_room(Index)
    End If

    DoEvents

    ' Parse room ID from data
    sParts = Split(sData, "/")
    iRoomID = CInt(sParts(1))

    ' Check if room exists
    If get_room_index(iRoomID) = -1 Then Exit Sub

    ' Get room password
    sPassword = habbov1.prive_rooms(iRoomID).GetPassword

    ' Check if password protected
    If sPassword <> "password" Then
        bPasswordMatch = False
    Else
        bPasswordMatch = True
    End If

    ' Get password from request if provided
    If UBound(sParts) >= 2 Then
        If sParts(2) = habbov1.prive_rooms(iRoomID).GetPassword Then
            bPasswordMatch = True
        End If
    End If

    ' Check room status
    If Not bPasswordMatch Then
        If habbov1.prive_rooms(iRoomID).GetStatus = "closed" Then
            ' Room is closed, ring doorbell
            Call ring_doorbell(Index, iRoomID)
            Exit Sub
        ElseIf habbov1.prive_rooms(iRoomID).GetStatus = "open" Then
            bPasswordMatch = True
        End If
    End If

    ' Let user into room
    If bPasswordMatch Then
        Call enter_room(Index, iRoomID)
    End If

    Exit Sub

process_gotoflat_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "GOTOFLAT", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Ring doorbell for closed room
Public Sub ring_doorbell(ByVal Index As Integer, ByVal iRoomID As Integer)
    On Error GoTo ring_doorbell_Err

    Dim i As Integer
    Dim sOwner As String

    sOwner = habbov1.prive_rooms(iRoomID).GetOwner

    ' Find owner and notify them
    For i = 1 To max_connections
        If user_data(i).name = sOwner Then
            Call send_data(i, "DOORBELL_RINGING " & user_data(Index).name & Chr$(13))
            Exit For
        End If
        DoEvents
    Next i

    Exit Sub

ring_doorbell_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & " RoomID: " & CStr(iRoomID), "ring_doorbell", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Let user into room (owner response to doorbell)
Public Sub process_letuserin(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_letuserin_Err

    Dim sParts() As String
    Dim sUserName As String
    Dim iRoomID As Integer
    Dim iUserIndex As Integer

    sParts = Split(sData, " ")

    If UBound(sParts) < 1 Then Exit Sub

    sUserName = sParts(1)
    iUserIndex = get_user_index(sUserName)

    If iUserIndex > 0 Then
        iRoomID = user_data(Index).room_number
        Call send_data(iUserIndex, "FLAT_LETIN " & CStr(iRoomID) & Chr$(13))
    End If

    Exit Sub

process_letuserin_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "LETUSERIN", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Enter room
Public Sub enter_room(ByVal Index As Integer, ByVal iRoomID As Integer)
    On Error GoTo enter_room_Err

    Dim sRoomName As String

    sRoomName = "priv" & CStr(iRoomID)

    user_data(Index).in_room = sRoomName
    user_data(Index).room_number = iRoomID

    ' Send room ready
    Call send_data(Index, "ROOM_READY " & sRoomName & Chr$(13))

    ' Send flat properties
    Call send_flat_properties(Index, iRoomID)

    ' Send heightmap
    Call send_heightmap(Index, iRoomID)

    ' Send objects
    Call send_objects(Index, iRoomID)

    ' Send active objects
    Call send_active_objects(Index, iRoomID)

    ' Check if user is owner
    If habbov1.prive_rooms(iRoomID).GetOwner = user_data(Index).name Then
        Call send_data(Index, "YOUAREOWNER " & Chr$(13))
    End If

    ' Send users in room
    Call send_room_users(sRoomName)

    ' Set initial position
    user_data(Index).x = 3
    user_data(Index).y = 5
    user_data(Index).z = 0
    user_data(Index).rotation = 2
    user_data(Index).head_rotation = 2

    ' Send status update
    Call send_user_status(Index)

    Exit Sub

enter_room_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & " RoomID: " & CStr(iRoomID), "enter_room", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send flat properties
Public Sub send_flat_properties(ByVal Index As Integer, ByVal iRoomID As Integer)
    On Error GoTo send_flat_properties_Err

    Call send_data(Index, "FLATPROPERTY wallpaper/" & CStr(habbov1.prive_rooms(iRoomID).GetWallpaper) & Chr$(13))
    Call send_data(Index, "FLATPROPERTY floor/" & CStr(habbov1.prive_rooms(iRoomID).GetFloor) & Chr$(13))

    Exit Sub

send_flat_properties_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & " RoomID: " & CStr(iRoomID), "send_flat_properties", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send heightmap
Public Sub send_heightmap(ByVal Index As Integer, ByVal iRoomID As Integer)
    On Error GoTo send_heightmap_Err

    Dim sHeightmap As String
    Dim iModel As Integer

    iModel = habbov1.prive_rooms(iRoomID).GetModel

    ' Generate heightmap based on model
    Select Case iModel
        Case 0
            sHeightmap = "xxxxxxxxxxxx|xxxx00000000|xxxx00000000|xxxx00000000|xxxx00000000|xxxx00000000|xxxx00000000|xxxx00000000|xxxx00000000|xxxxxxxxxxxx"
        Case 1
            sHeightmap = "xxxxxxxxxxxxxxxx|x00000000000000x|x00000000000000x|x00000000000000x|x00000000000000x|x00000000000000x|x00000000000000x|x00000000000000x|xxxxxxxxxxxxxxxx"
        Case 2
            sHeightmap = "xxxxxxxxxxxx|xxxx00000000|xxxx00000000|xxxx00000000|xxxx00000000|xxx000000000|xxx000000000|xxx000000000|xxx000000000|xxxxxxxxxxxx"
        Case Else
            sHeightmap = "xxxxxxxxxxxx|xxxx00000000|xxxx00000000|xxxx00000000|xxxx00000000|xxxx00000000|xxxx00000000|xxxx00000000|xxxx00000000|xxxxxxxxxxxx"
    End Select

    Call send_data(Index, "HEIGHTMAP " & sHeightmap & Chr$(13))

    Exit Sub

send_heightmap_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & " RoomID: " & CStr(iRoomID), "send_heightmap", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send objects in room
Public Sub send_objects(ByVal Index As Integer, ByVal iRoomID As Integer)
    On Error GoTo send_objects_Err

    Dim sObjects As String
    Dim i As Integer
    Dim iFurniCount As Integer

    sObjects = ""
    iFurniCount = habbov1.prive_rooms(iRoomID).GetFurniCount

    For i = 0 To iFurniCount - 1
        sObjects = sObjects & habbov1.prive_rooms(iRoomID).GetFurni_Sprite(i) & " "
        sObjects = sObjects & habbov1.prive_rooms(iRoomID).GetFurni_Location(i) & " "
        sObjects = sObjects & CStr(habbov1.prive_rooms(iRoomID).GetFurni_Rotation(i)) & " "
        sObjects = sObjects & CStr(habbov1.prive_rooms(iRoomID).GetFurni_Height(i)) & Chr$(13)
        DoEvents
    Next i

    If sObjects <> "" Then
        Call send_data(Index, "OBJECTS_WORLD " & sObjects)
    End If

    Exit Sub

send_objects_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & " RoomID: " & CStr(iRoomID), "send_objects", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send active objects in room
Public Sub send_active_objects(ByVal Index As Integer, ByVal iRoomID As Integer)
    On Error GoTo send_active_objects_Err

    Dim sObjects As String
    Dim i As Integer
    Dim iFurniCount As Integer

    sObjects = ""
    iFurniCount = habbov1.prive_rooms(iRoomID).GetFurniCount

    For i = 0 To iFurniCount - 1
        If habbov1.prive_rooms(iRoomID).GetFurni_OType(i) <> "" Then
            sObjects = sObjects & CStr(i) & " "
            sObjects = sObjects & habbov1.prive_rooms(iRoomID).GetFurni_Sprite(i) & " "
            sObjects = sObjects & habbov1.prive_rooms(iRoomID).GetFurni_Location(i) & " "
            sObjects = sObjects & habbov1.prive_rooms(iRoomID).GetFurni_OType(i) & " "
            sObjects = sObjects & habbov1.prive_rooms(iRoomID).GetFurni_OValue(i) & Chr$(13)
        End If
        DoEvents
    Next i

    If sObjects <> "" Then
        Call send_data(Index, "ACTIVE_OBJECTS " & sObjects)
    End If

    Exit Sub

send_active_objects_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & " RoomID: " & CStr(iRoomID), "send_active_objects", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send user status
Public Sub send_user_status(ByVal Index As Integer)
    On Error GoTo send_user_status_Err

    Dim sStatus As String

    sStatus = user_data(Index).name & " "
    sStatus = sStatus & CStr(user_data(Index).x) & ","
    sStatus = sStatus & CStr(user_data(Index).y) & ","
    sStatus = sStatus & CStr(user_data(Index).z) & ","
    sStatus = sStatus & CStr(user_data(Index).head_rotation) & ","
    sStatus = sStatus & CStr(user_data(Index).rotation) & "/"

    Call send_room(user_data(Index).in_room, "STATUS " & sStatus & Chr$(13))

    Exit Sub

send_user_status_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "send_user_status", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Get room index by ID
Public Function get_room_index(ByVal iRoomID As Integer) As Integer
    On Error Resume Next

    Dim i As Integer

    For i = 0 To habbov1.prive_rooms.Count - 1
        If habbov1.prive_rooms(i).GetLoaded Then
            get_room_index = i
            Exit Function
        End If
        DoEvents
    Next i

    get_room_index = -1
End Function

' Process room chat message
Public Sub process_room_chat(ByVal Index As Integer, ByVal sMessage As String)
    On Error GoTo process_room_chat_Err

    Dim sFilteredMessage As String

    sFilteredMessage = chat_filter(sMessage)

    Call send_room(user_data(Index).in_room, "CHAT " & user_data(Index).name & " " & sFilteredMessage & Chr$(13))

    Exit Sub

process_room_chat_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Message: " & sMessage, "process_room_chat", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process room shout message
Public Sub process_room_shout(ByVal Index As Integer, ByVal sMessage As String)
    On Error GoTo process_room_shout_Err

    Dim sFilteredMessage As String

    sFilteredMessage = chat_filter(sMessage)

    Call send_room(user_data(Index).in_room, "SHOUT " & user_data(Index).name & " " & sFilteredMessage & Chr$(13))

    Exit Sub

process_room_shout_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Message: " & sMessage, "process_room_shout", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process user movement
Public Sub process_move(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_move_Err

    Dim sParts() As String
    Dim iX As Integer
    Dim iY As Integer

    sParts = Split(sData, " ")

    If UBound(sParts) >= 2 Then
        iX = CInt(sParts(1))
        iY = CInt(sParts(2))

        user_data(Index).walk_target_x = iX
        user_data(Index).walk_target_y = iY
        user_data(Index).is_walking = True
    End If

    Exit Sub

process_move_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "process_move", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Update user positions (called by timer)
Public Sub update_positions()
    On Error Resume Next

    Dim i As Integer
    Dim dX As Integer
    Dim dY As Integer

    For i = 1 To max_connections
        If user_data(i).name <> "" Then
            If user_data(i).is_walking Then
                dX = user_data(i).walk_target_x - user_data(i).x
                dY = user_data(i).walk_target_y - user_data(i).y

                If dX <> 0 Then
                    If dX > 0 Then
                        user_data(i).x = user_data(i).x + 1
                    Else
                        user_data(i).x = user_data(i).x - 1
                    End If
                End If

                If dY <> 0 Then
                    If dY > 0 Then
                        user_data(i).y = user_data(i).y + 1
                    Else
                        user_data(i).y = user_data(i).y - 1
                    End If
                End If

                ' Update rotation
                user_data(i).rotation = calculate_rotation(dX, dY)
                user_data(i).head_rotation = user_data(i).rotation

                ' Send status update
                Call send_user_status(i)

                ' Check if reached target
                If user_data(i).x = user_data(i).walk_target_x And user_data(i).y = user_data(i).walk_target_y Then
                    user_data(i).is_walking = False
                End If
            End If
        End If
        DoEvents
    Next i
End Sub

' Calculate rotation based on direction
Public Function calculate_rotation(ByVal dX As Integer, ByVal dY As Integer) As Integer
    On Error Resume Next

    If dX = 0 And dY < 0 Then
        calculate_rotation = 0
    ElseIf dX > 0 And dY < 0 Then
        calculate_rotation = 1
    ElseIf dX > 0 And dY = 0 Then
        calculate_rotation = 2
    ElseIf dX > 0 And dY > 0 Then
        calculate_rotation = 3
    ElseIf dX = 0 And dY > 0 Then
        calculate_rotation = 4
    ElseIf dX < 0 And dY > 0 Then
        calculate_rotation = 5
    ElseIf dX < 0 And dY = 0 Then
        calculate_rotation = 6
    ElseIf dX < 0 And dY < 0 Then
        calculate_rotation = 7
    Else
        calculate_rotation = 2
    End If
End Function

' Process dance command
Public Sub process_dance(ByVal Index As Integer, ByRef sData As String)
    On Error GoTo process_dance_Err

    Dim sParts() As String
    Dim iDance As Integer

    sParts = Split(sData, " ")

    If UBound(sParts) >= 1 Then
        iDance = CInt(sParts(1))
        user_data(Index).dance = iDance
        Call send_user_status(Index)
    End If

    Exit Sub

process_dance_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Data: " & sData, "process_dance", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Process wave command
Public Sub process_wave(ByVal Index As Integer)
    On Error GoTo process_wave_Err

    Call send_room(user_data(Index).in_room, "STATUS " & user_data(Index).name & " wave" & Chr$(13))

    Exit Sub

process_wave_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "process_wave", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Leave room
Public Sub leave_room(ByVal Index As Integer)
    On Error GoTo leave_room_Err

    If user_data(Index).in_room = "" Then Exit Sub

    Call remove_user_from_room(Index)

    Exit Sub

leave_room_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "leave_room", "priv_rooms.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

