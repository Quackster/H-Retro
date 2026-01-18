VERSION 5.00
Begin VB.UserControl prive_room
  ScaleMode = 1
  AutoRedraw = False
  FontTransparent = True
  ClientLeft = 0
  ClientTop = 0
  ClientWidth = 1455
  ClientHeight = 480
  Begin VB.Label Label1
    Caption = "Private Rooms Handler"
    Left = 0
    Top = 0
    Width = 1455
    Height = 495
    TabIndex = 0
    Alignment = 2 'Center
  End
End

Attribute VB_Name = "prive_room"

' Room Properties
Private m_Name As String
Private m_Password As String
Private m_Model As Integer
Private m_Wallpaper As Integer
Private m_Floor As Integer
Private m_Owner As String
Private m_Status As String
Private m_Details As String
Private m_Users As Integer
Private m_Loaded As Boolean

' Furniture Storage
Private Type FurnitureItem
    ID As Integer
    Sprite As String
    Location As String
    Rotation As Integer
    Height As Single
    Color As String
    Name As String
    Details As String
    Walk As Boolean
    OType As String
    OValue As String
    Weight As Integer
End Type

Private m_Furniture() As FurnitureItem
Private m_FurniCount As Integer

' Properties
Public Property Get GetName() As String
    GetName = m_Name
End Property

Public Property Get GetPassword() As String
    GetPassword = m_Password
End Property

Public Property Get GetModel() As Integer
    GetModel = m_Model
End Property

Public Property Get GetWallpaper() As Integer
    GetWallpaper = m_Wallpaper
End Property

Public Property Get GetFloor() As Integer
    GetFloor = m_Floor
End Property

Public Property Get GetOwner() As String
    GetOwner = m_Owner
End Property

Public Property Get GetStatus() As String
    GetStatus = m_Status
End Property

Public Property Get GetDetails() As String
    GetDetails = m_Details
End Property

Public Property Get GetUsers() As Integer
    GetUsers = m_Users
End Property

Public Property Get GetLoaded() As Boolean
    GetLoaded = m_Loaded
End Property

' Furniture Accessors
Public Property Get GetFurni_Sprite(Index As Integer) As String
    On Error Resume Next
    If Index >= 0 And Index < m_FurniCount Then
        GetFurni_Sprite = m_Furniture(Index).Sprite
    End If
End Property

Public Property Get GetFurni_Location(Index As Integer) As String
    On Error Resume Next
    If Index >= 0 And Index < m_FurniCount Then
        GetFurni_Location = m_Furniture(Index).Location
    End If
End Property

Public Property Get GetFurni_Rotation(Index As Integer) As Integer
    On Error Resume Next
    If Index >= 0 And Index < m_FurniCount Then
        GetFurni_Rotation = m_Furniture(Index).Rotation
    End If
End Property

Public Property Get GetFurni_Height(Index As Integer) As Single
    On Error Resume Next
    If Index >= 0 And Index < m_FurniCount Then
        GetFurni_Height = m_Furniture(Index).Height
    End If
End Property

Public Property Get GetFurni_Color(Index As Integer) As String
    On Error Resume Next
    If Index >= 0 And Index < m_FurniCount Then
        GetFurni_Color = m_Furniture(Index).Color
    End If
End Property

Public Property Get GetFurni_Name(Index As Integer) As String
    On Error Resume Next
    If Index >= 0 And Index < m_FurniCount Then
        GetFurni_Name = m_Furniture(Index).Name
    End If
End Property

Public Property Get GetFurni_Details(Index As Integer) As String
    On Error Resume Next
    If Index >= 0 And Index < m_FurniCount Then
        GetFurni_Details = m_Furniture(Index).Details
    End If
End Property

Public Property Get GetFurni_Walk(Index As Integer) As Boolean
    On Error Resume Next
    If Index >= 0 And Index < m_FurniCount Then
        GetFurni_Walk = m_Furniture(Index).Walk
    End If
End Property

Public Property Get GetFurni_OType(Index As Integer) As String
    On Error Resume Next
    If Index >= 0 And Index < m_FurniCount Then
        GetFurni_OType = m_Furniture(Index).OType
    End If
End Property

Public Property Get GetFurni_OValue(Index As Integer) As String
    On Error Resume Next
    If Index >= 0 And Index < m_FurniCount Then
        GetFurni_OValue = m_Furniture(Index).OValue
    End If
End Property

Public Property Get GetFurni_Weight(Index As Integer) As Integer
    On Error Resume Next
    If Index >= 0 And Index < m_FurniCount Then
        GetFurni_Weight = m_Furniture(Index).Weight
    End If
End Property

Public Property Get GetFurniCount() As Integer
    GetFurniCount = m_FurniCount
End Property

' Methods
Public Sub SetRoom(ByVal sName As String, ByVal sPassword As String, ByVal iModel As Integer, ByVal iWallpaper As Integer, ByVal iFloor As Integer, ByVal sOwner As String, ByVal sStatus As String, ByVal sDetails As String)
    m_Name = sName
    m_Password = sPassword
    m_Model = iModel
    m_Wallpaper = iWallpaper
    m_Floor = iFloor
    m_Owner = sOwner
    m_Status = sStatus
    m_Details = sDetails
    m_Loaded = True
End Sub

Public Sub SetUsers(ByVal iUsers As Integer)
    m_Users = iUsers
End Sub

Public Sub AddFurni(ByVal sSprite As String, ByVal sLocation As String, ByVal iRotation As Integer, ByVal fHeight As Single, ByVal sColor As String, ByVal sName As String, ByVal sDetails As String, ByVal bWalk As Boolean, ByVal sOType As String, ByVal sOValue As String, ByVal iWeight As Integer)
    On Error Resume Next

    ReDim Preserve m_Furniture(m_FurniCount)

    m_Furniture(m_FurniCount).ID = m_FurniCount
    m_Furniture(m_FurniCount).Sprite = sSprite
    m_Furniture(m_FurniCount).Location = sLocation
    m_Furniture(m_FurniCount).Rotation = iRotation
    m_Furniture(m_FurniCount).Height = fHeight
    m_Furniture(m_FurniCount).Color = sColor
    m_Furniture(m_FurniCount).Name = sName
    m_Furniture(m_FurniCount).Details = sDetails
    m_Furniture(m_FurniCount).Walk = bWalk
    m_Furniture(m_FurniCount).OType = sOType
    m_Furniture(m_FurniCount).OValue = sOValue
    m_Furniture(m_FurniCount).Weight = iWeight

    m_FurniCount = m_FurniCount + 1
End Sub

Public Sub ClearFurni()
    m_FurniCount = 0
    Erase m_Furniture
End Sub

Public Sub ClearRoom()
    m_Name = ""
    m_Password = ""
    m_Model = 0
    m_Wallpaper = 0
    m_Floor = 0
    m_Owner = ""
    m_Status = ""
    m_Details = ""
    m_Users = 0
    m_Loaded = False
    Call ClearFurni
End Sub

Private Sub UserControl_Initialize()
    m_FurniCount = 0
    m_Loaded = False
End Sub

Private Sub UserControl_Terminate()
    Call ClearRoom
End Sub
