VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "c_Edge"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'---------Класс ребра графа путей эвакуации-----------
Public number As String

Public node1 As c_Node
Public node2 As c_Node
Public length As Single


Public Function Activate(nmbr As String, n1 As c_Node, n2 As c_Node) As c_Edge
Dim l As Single
Dim x1 As Double, x2 As Double, y1 As Double, y2 As Double

    Me.number = nmbr
    Set Me.node1 = n1
    Set Me.node2 = n2
    
    x1 = cellVal(n1.shp, "PinX", visMeters)
    x2 = cellVal(n2.shp, "PinX", visMeters)
    y1 = cellVal(n1.shp, "PinY", visMeters)
    y2 = cellVal(n2.shp, "PinY", visMeters)
    
    l = Sqr((x1 - x2) ^ 2 + (y1 - y2) ^ 2)
    Me.length = l
    
Set Activate = Me
End Function





