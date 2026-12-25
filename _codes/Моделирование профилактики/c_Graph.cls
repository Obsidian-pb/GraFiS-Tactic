VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "c_Graph"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'---------Класс графа путей перемещения-----------

Public nodes As Collection
Public edges As Collection


Private Sub Class_Initialize()
    Set edges = New Collection
    Set nodes = New Collection
End Sub


Public Sub AddEdge(ByRef edge As c_Edge)
    If Not IsEdgeExists(edge) Then
        AddUniqueCollectionItem edges, edge, edge.number
        AddUniqueCollectionItem nodes, edge.node1, edge.node1.number
        AddUniqueCollectionItem nodes, edge.node2, edge.node2.number
        edge.node1.AddEdge edge
        edge.node2.AddEdge edge
    End If
End Sub

Private Function IsEdgeExists(edge As c_Edge) As Boolean
Dim edge2 As c_Edge

    For Each edge2 In Me.edges
        If (edge2.node1.number = edge.node1.number And edge2.node2.number = edge.node2.number) Or _
           (edge2.node1.number = edge.node2.number And edge2.node2.number = edge.node1.number) Then
            IsEdgeExists = True
            Exit Function
        End If
    Next edge2
    
IsEdgeExists = False
End Function
