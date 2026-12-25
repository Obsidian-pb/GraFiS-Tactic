VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "c_Node"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'---------Класс узла графа путей эвакуации-----------
Public number As String
Public shp As Visio.Shape
Public edges As Collection
Public x_meters As Double
Public y_meters As Double
Public area As Double
Public is_door As Boolean         ' True for door nodes: zero area, never inspected


Private Sub Class_Initialize()
    Set edges = New Collection
End Sub

Public Function Activate(nmbr As String, shp_a As Visio.Shape) As c_Node
    Me.number = nmbr
    Set Me.shp = shp_a
    Me.x_meters = cellVal(shp_a, "PinX", visMeters)
    Me.y_meters = cellVal(shp_a, "PinY", visMeters)
    Me.area = shp_a.AreaIU
    ' A door copy carries the user cell User.IsDoor. Such a node is never inspected,
    ' so its area is zeroed and the is_door flag is set for the simulation
    If shp_a.CellExistsU("User.IsDoor", 0) Then
        If shp_a.CellsU("User.IsDoor").ResultIU <> 0 Then
            Me.is_door = True
            Me.area = 0
        End If
    End If

    Set Activate = Me
End Function

Public Function AddEdge(edge As c_Edge) As c_Node
    AddUniqueCollectionItem Me.edges, edge, edge.number
End Function
