Attribute VB_Name = "m_graph"
Option Explicit

Const TMP_LAYER = "tmp"
Const MAX_DISTANCE = 0.1



Public Function BuildGraph() As c_Graph
Dim col As Collection
Dim nodes As Collection
Dim node1 As c_Node
Dim node2 As c_Node
Dim shp As Visio.Shape
Dim nbr As Visio.Shape
Dim nmbr As Integer
Dim ngbrs As Collection
Dim edge As c_Edge
Dim G As c_Graph

Dim x As Double
Dim y As Double

    Set nodes = New Collection
    Set ngbrs = New Collection
    Set col = CopyPlaceGeometryAndDoorRectangles()
    
    nmbr = 0
    Set G = New c_Graph
    For Each shp In col
        Set node1 = New c_Node
        Set node1 = node1.Activate(CStr(shp.ID), shp)
        nodes.Add node1, "n" & CStr(shp.ID)
    Next shp

    For Each shp In col
        Set node1 = nodes.item("n" & CStr(shp.ID))

        Set ngbrs = GetNeighbours(col, shp)
        For Each nbr In ngbrs
            Set node2 = nodes.item("n" & CStr(nbr.ID))
            
            Set edge = New c_Edge
            Set edge = edge.Activate(str(nmbr), node1, node2)
            nmbr = nmbr + 1
            
            G.AddEdge edge
        Next nbr
               
        
    Next shp
    
    
    Debug.Print "Ребер: " & G.edges.count & ", Узлов: " & G.nodes.count
    
    ' draw graph
    DrawGraph G
    
    ' Clear temp layer
    ClearLayer TMP_LAYER
    
Set BuildGraph = G
End Function

Private Sub DrawGraph(graph As c_Graph)
' draw graph edges
Dim edge As c_Edge
Dim shp As Visio.Shape

    For Each edge In graph.edges
        Set shp = ActivePage.DrawLine(cellVal(edge.node1.shp, "PinX", visInches), cellVal(edge.node1.shp, "Piny", visInches), cellVal(edge.node2.shp, "PinX", visInches), cellVal(edge.node2.shp, "PinY", visInches))
        shp.AddSection visSectionProp
        shp.AddRow visSectionProp, visRowLast, visTagDefault
        shp.CellsSRC(visSectionProp, 0, visCustPropsValue).FormulaForceU = "0"
        shp.CellsSRC(visSectionProp, 0, visCustPropsPrompt).FormulaForceU = """"""
        shp.CellsSRC(visSectionProp, 0, visCustPropsLabel).FormulaForceU = """"""
        shp.CellsSRC(visSectionProp, 0, visCustPropsFormat).FormulaForceU = """"""
        shp.CellsSRC(visSectionProp, 0, visCustPropsSortKey).FormulaForceU = """"""
        shp.CellsSRC(visSectionProp, 0, visCustPropsType).FormulaForceU = "0"
        shp.CellsSRC(visSectionProp, 0, visCustPropsInvis).FormulaForceU = "FALSE"
        shp.CellsSRC(visSectionProp, 0, visCustPropsAsk).FormulaForceU = "FALSE"
        shp.CellsSRC(visSectionProp, 0, visCustPropsLangID).FormulaForceU = "1049"
        shp.CellsSRC(visSectionProp, 0, visCustPropsCalendar).FormulaForceU = "0"
    
        shp.CellsSRC(visSectionProp, 0, visCustPropsValue).RowNameU = "Len"
        shp.CellsSRC(visSectionProp, 0, visCustPropsLabel).FormulaU = """Длина"""
        SetCellVal shp, "Prop.Len.Value", str(edge.length)
    Next edge
End Sub

Private Function GetNeighbours(col As Collection, shp As Visio.Shape) As Collection
' Find neighbour shapes shapes
Dim col2 As Collection
Dim shp2 As Visio.Shape
Dim distance As Double
    
    Set col2 = New Collection
    
    For Each shp2 In col
        If Not shp2 Is shp Then
            distance = shp.DistanceFrom(shp2, visSpatialBackToFront)
            If distance <= MAX_DISTANCE Then
                AddUniqueCollectionItem col2, shp2, shp2.ID
'                Debug.Print shp.Name & "->" & shp2.Name
            End If
        End If
    Next shp2
    
Set GetNeighbours = col2
End Function



' Block shapes generation

' Copies evaluated geometry from the two named layers on the active page.
' Door rectangles use the local width and height of the original shape.
' Returns a collection containing every newly created shape (places first, then doors).
' On failure the returned collection is empty because the operation is rolled back.
Public Function CopyPlaceGeometryAndDoorRectangles() As Collection
    Dim pg As Visio.Page
    Dim shp As Visio.Shape
    Dim places As New Collection
    Dim doors As New Collection
    Dim created As New Collection
    Dim item As Variant
    Dim newShape As Visio.Shape
    Dim scopeID As Long
    Dim scopeOpen As Boolean
    Dim errText As String

    ' The caller always receives a valid collection, even if the operation fails
    Set CopyPlaceGeometryAndDoorRectangles = created

    On Error GoTo Failed
    Set pg = Application.ActivePage
    If pg Is Nothing Then Err.Raise vbObjectError + 1000, , "No active page."
    If Not LayerExists(pg, "Место") Or Not LayerExists(pg, "Дверь") Then
        Err.Raise vbObjectError + 1001, , "Both layers, Место and Дверь, must exist on the active page."
    End If

    ' Collect the originals before creating any new shapes
    For Each shp In pg.Shapes
        CollectLayerShapes shp, False, places, doors
    Next shp

    scopeID = Application.BeginUndoScope("Copy geometry and door rectangles")
    scopeOpen = True
    For Each item In places
        ' Keep every created shape so the caller can identify the results
        Set newShape = CopyEvaluatedGeometry(pg, item)
        newShape.CellsSRC(visSectionObject, visRowLayerMem, visLayerMember).FormulaForceU = GetLayerNumber(TMP_LAYER)
        created.Add newShape
    Next item
    For Each item In doors
        ' Door copies are plain rectangles, also added to the result collection
        Set newShape = CopyDoorRectangle(pg, item)
        newShape.CellsSRC(visSectionObject, visRowLayerMem, visLayerMember).FormulaForceU = GetLayerNumber(TMP_LAYER)
        created.Add newShape
    Next item
    Application.EndUndoScope scopeID, True
    scopeOpen = False
    Debug.Print "Готово. Фигур места: " & places.count & _
           "; прямоугольников дверей: " & doors.count & _
           "; всего вброшено: " & created.count, vbInformation
    Exit Function

Failed:
    errText = Err.Description
    On Error Resume Next
    If scopeOpen Then Application.EndUndoScope scopeID, False
    On Error GoTo 0
    ' The undo scope removed all created shapes, so drop the stale references
    Do While created.count > 0
        created.Remove 1
    Loop
    MsgBox "Операция отменена: " & errText, vbExclamation
End Function

Private Function LayerExists(ByVal pg As Visio.Page, ByVal layerName As String) As Boolean
    Dim lyr As Visio.layer
    For Each lyr In pg.Layers
        If StrComp(lyr.Name, layerName, vbTextCompare) = 0 Then
            LayerExists = True
            Exit Function
        End If
    Next lyr
End Function

Private Function IsOnLayer(ByVal shp As Visio.Shape, ByVal layerName As String) As Boolean
    Dim i As Integer
    For i = 1 To shp.LayerCount
        If StrComp(shp.layer(i).Name, layerName, vbTextCompare) = 0 Then
            IsOnLayer = True
            Exit Function
        End If
    Next i
End Function

Private Sub CollectLayerShapes(ByVal shp As Visio.Shape, ByVal parentIsPlace As Boolean, _
                               ByVal places As Collection, ByVal doors As Collection)
    Dim isPlace As Boolean
    Dim child As Visio.Shape

    ' A door takes precedence over a place; do not duplicate its group members
    If IsOnLayer(shp, "Дверь") Then
        doors.Add shp
        Exit Sub
    End If
    isPlace = parentIsPlace Or IsOnLayer(shp, "Место")
    If isPlace And shp.SectionExists(visSectionFirstComponent, 0) Then places.Add shp
    If shp.Type = visTypeGroup Then
        For Each child In shp.Shapes
            CollectLayerShapes child, isPlace, places, doors
        Next child
    End If
End Sub

' Creates a copy of the source geometry and returns the new shape
Private Function CopyEvaluatedGeometry(ByVal pg As Visio.Page, ByVal src As Visio.Shape) As Visio.Shape
    Dim dst As Visio.Shape
    Dim sec As Integer, row As Integer, col As Integer
    Dim newRow As Integer
    Dim f As String

    Set dst = pg.DrawRectangle(0, 0, 1, 1)
    SetPageTransform src, dst

    ' Reuse the first geometry section and remove the rectangle's geometry rows
    For row = dst.RowCount(visSectionFirstComponent) - 1 To 1 Step -1
        dst.DeleteRow visSectionFirstComponent, row
    Next row

    sec = visSectionFirstComponent
    Do While src.SectionExists(sec, 0)
        If sec <> visSectionFirstComponent Then dst.AddSection sec
        For row = 1 To src.RowCount(sec) - 1
            newRow = dst.AddRow(sec, visRowLast, src.RowType(sec, row))
        Next row
        For row = 0 To src.RowCount(sec) - 1
            col = 0
            Do While col < 256
                If Not src.CellsSRCExists(sec, row, col, 0) Then Exit Do
                If Not dst.CellsSRCExists(sec, row, col, 0) Then
                    Err.Raise vbObjectError + 1002, , "Unsupported geometry row in shape ID " & src.ID
                End If
                f = UCase$(src.CellsSRC(sec, row, col).FormulaU)
                If InStr(1, f, "NURBS(", vbBinaryCompare) > 0 Or _
                   InStr(1, f, "POLYLINE(", vbBinaryCompare) > 0 Then
                    Err.Raise vbObjectError + 1003, , _
                        "NURBS/POLYLINE geometry cannot be copied safely as numeric values; shape ID " & src.ID
                End If
                dst.CellsSRC(sec, row, col).ResultIU = src.CellsSRC(sec, row, col).ResultIU
                col = col + 1
            Loop
        Next row
        sec = sec + 1
    Loop
    ' Hand the new shape back to the calling routine
    Set CopyEvaluatedGeometry = dst
End Function

' Creates a door rectangle matching the source size and position and returns it
Private Function CopyDoorRectangle(ByVal pg As Visio.Page, ByVal src As Visio.Shape) As Visio.Shape
    Dim dst As Visio.Shape
    Set dst = pg.DrawRectangle(0, 0, 1, 1)
    SetPageTransform src, dst
    ' Mark the copy as a door with a user cell. The node built from this shape gets
    ' zero area and is never inspected by the agent, it is only used as a transit node
    dst.AddNamedRow visSectionUser, "IsDoor", visTagDefault
    dst.CellsU("User.IsDoor").FormulaU = "1"
    Set CopyDoorRectangle = dst
End Function

Private Sub SetPageTransform(ByVal src As Visio.Shape, ByVal dst As Visio.Shape)
    Dim x0 As Double, y0 As Double
    Dim xx As Double, yx As Double, xy As Double, yy As Double
    Dim px As Double, py As Double, lx As Double, ly As Double
    Dim dx As Double, dy As Double, det As Double
    Const PI As Double = 3.14159265358979

    ' Transform the local basis into page coordinates, including group transforms
    src.XYToPage 0#, 0#, x0, y0
    src.XYToPage 1#, 0#, xx, yx
    src.XYToPage 0#, 1#, xy, yy
    dx = xx - x0: dy = yx - y0
    det = dx * (yy - y0) - dy * (xy - x0)
    If Abs(det) < 0.0000000001 Then
        Err.Raise vbObjectError + 1004, , "Degenerate transform in shape ID " & src.ID
    End If
    If Abs(dx * dx + dy * dy - 1#) > 0.0000001 Or _
       Abs((xy - x0) ^ 2 + (yy - y0) ^ 2 - 1#) > 0.0000001 Or _
       Abs(dx * (xy - x0) + dy * (yy - y0)) > 0.0000001 Then
        Err.Raise vbObjectError + 1005, , "Scaled or skewed group transform in shape ID " & src.ID
    End If

    lx = src.CellsU("LocPinX").ResultIU
    ly = src.CellsU("LocPinY").ResultIU
    src.XYToPage lx, ly, px, py
    dst.CellsU("Width").ResultIU = src.CellsU("Width").ResultIU
    dst.CellsU("Height").ResultIU = src.CellsU("Height").ResultIU
    dst.CellsU("LocPinX").ResultIU = lx
    dst.CellsU("LocPinY").ResultIU = ly
    dst.CellsU("FlipX").ResultIU = 0
    If det < 0 Then
        dst.CellsU("FlipY").ResultIU = 1
    Else
        dst.CellsU("FlipY").ResultIU = 0
    End If
    If Abs(dx) < 0.000000000001 Then
        If dy >= 0 Then
            dst.CellsU("Angle").ResultIU = PI / 2#
        Else
            dst.CellsU("Angle").ResultIU = -PI / 2#
        End If
    ElseIf dx > 0 Then
        dst.CellsU("Angle").ResultIU = Atn(dy / dx)
    ElseIf dy >= 0 Then
        dst.CellsU("Angle").ResultIU = Atn(dy / dx) + PI
    Else
        dst.CellsU("Angle").ResultIU = Atn(dy / dx) - PI
    End If
    dst.CellsU("PinX").ResultIU = px
    dst.CellsU("PinY").ResultIU = py
End Sub

