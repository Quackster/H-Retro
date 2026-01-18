Attribute VB_Name = "console"
Option Explicit

' Add status message to the status list
Public Sub add_status(ByVal sMessage As String)
    On Error Resume Next
    habbov1.status.AddItem sMessage
    habbov1.status.ListIndex = habbov1.status.ListCount - 1
End Sub

' Accept buddy request
Public Sub accept_buddy(ByVal Index As Integer, ByVal sBuddyName As String)
    On Error GoTo accept_buddy_Err

    Dim sResult As String
    Dim i As Integer
    Dim iBuddyIndex As Integer

    sResult = sql_filter(sBuddyName)
    sBuddyName = Split(sResult, " ")(1)

    iBuddyIndex = get_user_index(sBuddyName)

    If iBuddyIndex = -1 Then Exit Sub

    ' Add buddy relationship to database
    Call mysql_execute("INSERT INTO buddy (name,buddy)VALUES('" & user_data(Index).name & "','" & sBuddyName & "')")

    ' Remove the buddy request
    Call mysql_execute("DELETE FROM buddy_requests WHERE name = '" & user_data(Index).name & "' AND request ='" & sBuddyName & "'")

    ' Notify both users
    For i = 1 To max_connections
        If user_data(i).name = sBuddyName Then
            Exit For
        End If
        DoEvents
    Next i

    Call send_buddy_update(Index)

    Exit Sub

accept_buddy_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Buddy: " & sBuddyName, "accept_buddy", "console.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Reject buddy request
Public Sub reject_buddy(ByVal Index As Integer, ByVal sBuddyName As String)
    On Error GoTo reject_buddy_Err

    Dim sResult As String

    sResult = sql_filter(sBuddyName)
    sBuddyName = Split(sResult, " ")(1)

    ' Check if request exists
    Dim iResult As Integer
    iResult = mysql_query("SELECT id FROM buddy_requests WHERE name = '" & user_data(Index).name & "' AND request ='" & sBuddyName & "'")

    If iResult > 0 Then
        ' Remove the buddy request
        Call mysql_execute("DELETE FROM buddy_requests WHERE name = '" & user_data(Index).name & "' AND request ='" & sBuddyName & "'")
    End If

    Exit Sub

reject_buddy_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Buddy: " & sBuddyName, "reject_buddy", "console.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Send buddy list update to user
Public Sub send_buddy_update(ByVal Index As Integer)
    On Error GoTo send_buddy_update_Err

    Dim sBuddyList As String
    Dim sSQL As String
    Dim vResult As Variant

    sSQL = "SELECT buddy FROM buddy WHERE name = '" & user_data(Index).name & "'"

    ' Build buddy list and send to user
    Call send_data(Index, "BUDDYLIST " & sBuddyList & Chr$(13))

    Exit Sub

send_buddy_update_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index), "send_buddy_update", "console.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Get user index by name
Public Function get_user_index(ByVal sUserName As String) As Integer
    On Error Resume Next

    Dim i As Integer

    For i = 0 To max_connections
        If user_data(i).name = sUserName Then
            get_user_index = i
            Exit Function
        End If
        DoEvents
    Next i

    get_user_index = -1
End Function

' Send buddy request
Public Sub send_buddy_request(ByVal Index As Integer, ByVal sBuddyName As String)
    On Error GoTo send_buddy_request_Err

    Dim sResult As String
    Dim iBuddyIndex As Integer

    sResult = sql_filter(sBuddyName)

    iBuddyIndex = get_user_index(sResult)

    ' Check if user exists
    If mysql_query("SELECT id FROM users WHERE name = '" & sResult & "'") = 0 Then
        Call send_data(Index, "ERROR User not found" & Chr$(13))
        Exit Sub
    End If

    ' Check if already buddies
    If mysql_query("SELECT id FROM buddy WHERE name = '" & user_data(Index).name & "' AND buddy = '" & sResult & "'") > 0 Then
        Call send_data(Index, "ERROR Already buddies" & Chr$(13))
        Exit Sub
    End If

    ' Check if request already sent
    If mysql_query("SELECT id FROM buddy_requests WHERE name = '" & sResult & "' AND request = '" & user_data(Index).name & "'") > 0 Then
        Call send_data(Index, "ERROR Request already sent" & Chr$(13))
        Exit Sub
    End If

    ' Add buddy request to database
    Call mysql_execute("INSERT INTO buddy_requests (name, request) VALUES ('" & sResult & "', '" & user_data(Index).name & "')")

    ' Notify the other user if online
    If iBuddyIndex > 0 Then
        Call send_data(iBuddyIndex, "BUDDY_REQUEST " & user_data(Index).name & Chr$(13))
    End If

    Exit Sub

send_buddy_request_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Buddy: " & sBuddyName, "send_buddy_request", "console.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub

' Remove buddy
Public Sub remove_buddy(ByVal Index As Integer, ByVal sBuddyName As String)
    On Error GoTo remove_buddy_Err

    Dim sResult As String

    sResult = sql_filter(sBuddyName)

    ' Remove buddy from database
    Call mysql_execute("DELETE FROM buddy WHERE name = '" & user_data(Index).name & "' AND buddy = '" & sResult & "'")
    Call mysql_execute("DELETE FROM buddy WHERE name = '" & sResult & "' AND buddy = '" & user_data(Index).name & "'")

    Call send_buddy_update(Index)

    Exit Sub

remove_buddy_Err:
    Dim ErrNum As Long
    Dim ErrDesc As String
    Dim ErrLine As Integer
    ErrNum = Err.Number
    ErrDesc = Err.Description
    ErrLine = Erl
    Call log_error("Index: " & CStr(Index) & vbCrLf & "Buddy: " & sBuddyName, "remove_buddy", "console.bas", ErrDesc, CStr(ErrNum), ErrLine)
End Sub
