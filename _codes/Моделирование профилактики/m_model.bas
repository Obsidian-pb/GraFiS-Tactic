Attribute VB_Name = "m_model"
Option Explicit


Private Type SYSTEMTIME
  wYear As Integer
  wMonth As Integer
  wDayOfWeek As Integer
  wDay As Integer
  wHour As Integer
  wMinute As Integer
  wSecond As Integer
  wMilliseconds As Integer
End Type
 
Private Declare Sub GetSystemTime Lib "kernel32" (st As SYSTEMTIME)


Public Const SLEEPTIME = 0.1          ' Delay between the simulation steps (seconds)
Public Const MAX_ITERS = 100000       ' Safety limit: max iterations before the forced exit
Public Const ITER_TIME = 10           ' Seconds of the simulated time per one iteration
Public Const MOVE_SPEED = 20          ' Inspector movement speed, m/min
Public Const INSP_SPEED = 10          ' Node inspection speed, sq m/min
Public Const ANIM_STEPS = 20          ' Visual sub-steps of the inspector movement per iteration
Public Const ANIM_DELAY = SLEEPTIME   ' Duration of the visual glide per iteration, seconds


Public Sub play()

' Timer variables
Dim cur_time As Double
Dim prev_time As Double
Dim i As Long                    ' Iteration counter (Long, so the safety limit is reachable)

' Execution variables
Dim G As c_Graph
Dim insp As Visio.Shape
Dim node_size As Integer         ' Work volume of the node inspection

' Simulation state variables
Dim visited As Collection        ' Inspected nodes (key = node number)
Dim pathNodes As Collection      ' Route to follow: list of nodes
Dim targetNode As c_Node         ' Node the inspector is moving to
Dim curNode As c_Node            ' Node the inspector is working in
Dim pathIdx As Integer           ' Index of the current route node
Dim state As Integer             ' Inspector state: 1 = moving, 2 = inspecting
Dim started As Boolean           ' Flag: simulation variables are initialized
Dim done As Boolean              ' Flag: all nodes are inspected
Dim insp_x As Double             ' Inspector position on the page, meters
Dim insp_y As Double             ' Inspector position on the page, meters
Dim vis_x As Double              ' Inspector position already drawn on the page, meters
Dim vis_y As Double              ' Inspector position already drawn on the page, meters
Dim dx As Double                 ' Offset to the target node, meters
Dim dy As Double                 ' Offset to the target node, meters
Dim dist As Double               ' Distance to the target node, meters
Dim rem_inspect As Double        ' Remaining inspection time, minutes
Dim node_area As Double          ' Node area, square meters
Dim inspected_count As Integer   ' Number of the inspected nodes
Dim sim_time As Double           ' Elapsed simulated time, seconds

' Simulated time of one iteration, minutes
Const MINUTES_PER_ITER = ITER_TIME / 60
' Distance passed by the inspector for one iteration, meters
Const STEP_METERS = MOVE_SPEED * ITER_TIME / 60
' Square inches to square meters
Const SQIN_TO_SQM = 0.00064516


    node_size = 100   ' Test value, later it should be taken from the node area
    
    ' Preliminary actions
    Set G = BuildGraph
    
    ' Find the inspector shape (the shape named Actor)
    Set insp = ActivePage.Shapes.ItemU("Actor")
    insp.BringToFront
    
    ' The inspector starts from its current position and inspects nothing yet
    Set visited = New Collection
    Set pathNodes = New Collection
    state = 0
    started = False
    done = False
    ' Door nodes need no inspection: they are marked as done before the loop starts
    inspected_count = PreloadDoorNodes(G, visited)
    
    ' Simulation loop start
    Do
        
        ' Pause
        cur_time = NowSeconds()
        If cur_time - prev_time >= SLEEPTIME Then
            
            ' Program body
            '==========================================================
            
            ' One time initialization: the inspector stays where it is now
            If Not started Then
                started = True
                insp_x = cellVal(insp, "PinX", visMeters)
                insp_y = cellVal(insp, "PinY", visMeters)
                ' The shape already stands there, so this is the first drawn position
                vis_x = insp_x
                vis_y = insp_y
                ' The nearest not inspected node is the first target of the inspector
                Set targetNode = NearestUnvisitedNode(G, visited, insp_x, insp_y)
                If targetNode Is Nothing Then
                    ' There is nothing to inspect on this page
                    done = True
                Else
                    pathNodes.Add targetNode
                    pathIdx = 1
                    state = 1
                End If
            End If
            
            ' Moving: the inspector moves to the current node of the route
            ' and passes STEP_METERS (MOVE_SPEED) for one iteration
            If state = 1 Then
                Set targetNode = pathNodes(pathIdx)
                dx = targetNode.x_meters - insp_x
                dy = targetNode.y_meters - insp_y
                dist = Sqr(dx * dx + dy * dy)
                
                If dist <= STEP_METERS Then
                    ' The node is reached, the inspector stands in the node
                    insp_x = targetNode.x_meters
                    insp_y = targetNode.y_meters
                    Set curNode = targetNode
                    pathIdx = pathIdx + 1
                    
                    ' The node is inspected only once
                    If Not IsKeyInCollection(visited, curNode.number) Then
                        If curNode.area > 0 Then
                            node_area = curNode.area * SQIN_TO_SQM
                        Else
                            node_area = node_size
                        End If
                        ' Time needed to inspect the node area with INSP_SPEED, minutes
                        rem_inspect = node_area / INSP_SPEED
                        state = 2
                    End If
                Else
                    ' Move the inspector by MOVE_SPEED towards the node
                    insp_x = insp_x + dx / dist * STEP_METERS
                    insp_y = insp_y + dy / dist * STEP_METERS
                End If
                
            ' Inspecting: the inspector spends the time the node area needs
            ElseIf state = 2 Then
                rem_inspect = rem_inspect - MINUTES_PER_ITER
                
                If rem_inspect <= 0 Then
                    ' The node is inspected, mark it as visited
                    AddUniqueCollectionItem visited, curNode, curNode.number
                    inspected_count = inspected_count + 1
                    
                    If visited.count >= G.nodes.count Then
                        ' All nodes are inspected
                        done = True
                    Else
                        ' Build a route to the nearest not inspected node
                        If FindPathToUnvisited(curNode, visited, pathNodes) Then
                            pathIdx = 1
                            state = 1
                        Else
                            ' There is no route from the current node, for example because the
                            ' graph is split into components. Move straight to the nearest node
                            ' that is still not inspected, so that every node is covered in the end
                            Set targetNode = NearestUnvisitedNode(G, visited, insp_x, insp_y)
                            If targetNode Is Nothing Then
                                ' Nothing is left to inspect
                                done = True
                            Else
                                Debug.Print "No route to node " & targetNode.number & _
                                            "; moving straight to it!"
                                pathNodes.Add targetNode
                                pathIdx = 1
                                state = 1
                            End If
                        End If
                    End If
                End If
            End If
            
            ' Show the inspector on the page
            ' PinX and PinY are numeric cells: write them through ResultIU (internal units, inches).
            ' The shape glides from the last drawn position to the new one through intermediate
            ' frames, so the movement looks continuous instead of a single jump per iteration
            MoveInspectorSmoothly insp, vis_x, vis_y, insp_x, insp_y, STEP_METERS, ANIM_STEPS, ANIM_DELAY
            ' Remember the position that is already shown on the page
            vis_x = insp_x
            vis_y = insp_y

            ' Current inspector state: iteration, elapsed time, inspected nodes
            sim_time = (i + 1) * ITER_TIME
            Debug.Print "Iteration " & (i + 1) & "; time: " & Format$(sim_time, "0") & " s (" & _
                        Format$(sim_time / 60, "0.0") & " min); nodes done: " & _
                        inspected_count & " of " & G.nodes.count

            '==========================================================
        
        
            prev_time = cur_time
            i = i + 1
        End If
        
        ' Safety net: stop the run if it takes longer than the allowed limit.
        ' Every iteration makes progress, so this branch should never be taken
        If i > MAX_ITERS Then
            Exit Do
        End If
        
        
        DoEvents
        
    Loop While Not done
    
    ' Final output: elapsed simulation time and inspected nodes
    Debug.Print "=== Simulation finished ==="
    If done Then
        Debug.Print "All nodes are inspected."
    Else
        Debug.Print "Safety exit: iteration limit reached, not all nodes are inspected."
    End If
    Debug.Print "Iterations: " & i & "; elapsed time: " & Format$(i * ITER_TIME, "0") & " s (" & _
                Format$(i * ITER_TIME / 60, "0.0") & " min)"
    Debug.Print "Nodes done: " & inspected_count & " of " & G.nodes.count
End Sub


Private Function FindPathToUnvisited(ByVal startNode As c_Node, ByVal visited As Collection, _
                                     ByRef pathNodes As Collection) As Boolean
' Searches the shortest route from startNode to the nearest not inspected node.
' Returns True when the route is found; pathNodes is filled with the route nodes
' (the first one is the node next to startNode, the last one is the target node).
Dim queue As Collection
Dim seen As Collection
Dim parent As Collection
Dim cur As c_Node
Dim nb As c_Node
Dim found As c_Node
Dim edge As c_Edge
Dim revPath As Collection         ' Route nodes in reverse order
Dim i As Integer                  ' Loop counter for the route reversal

    Set pathNodes = New Collection
    Set revPath = New Collection
    Set queue = New Collection
    Set seen = New Collection
    Set parent = New Collection

    ' Breadth first search from the start node
    AddUniqueCollectionItem seen, startNode, startNode.number
    queue.Add startNode
    
    Do While queue.count > 0
        Set cur = queue(1)
        queue.Remove 1
        For Each edge In cur.edges
            If edge.node1.number = cur.number Then
                Set nb = edge.node2
            Else
                Set nb = edge.node1
            End If
            If Not IsKeyInCollection(seen, nb.number) Then
                AddUniqueCollectionItem seen, nb, nb.number
                ' Remember the parent node to restore the route
                AddUniqueCollectionItem parent, cur, nb.number
                If Not IsKeyInCollection(visited, nb.number) Then
                    Set found = nb
                    Exit For
                End If
                queue.Add nb
            End If
        Next edge
        If Not found Is Nothing Then Exit Do
    Loop
    
    If found Is Nothing Then
        ' There is no route to a not inspected node
        FindPathToUnvisited = False
        Exit Function
    End If
    
    ' Restore the route from the found node back to the start node
    ' The chain is walked from the target node towards the start node, so the nodes
    ' are collected into a temporary collection first and reversed afterwards.
    ' Collection.Add with Before:=1 raises error 5 (invalid procedure call) while
    ' the target collection is still empty, so direct prepending into pathNodes fails
    Set cur = found
    Do While cur.number <> startNode.number
        revPath.Add cur
        Set cur = parent(cur.number)
    Loop
    For i = revPath.count To 1 Step -1
        pathNodes.Add revPath(i)
    Next i
    
    FindPathToUnvisited = True
End Function


Private Sub MoveInspectorSmoothly(ByRef insp As Visio.Shape, ByVal x0 As Double, ByVal y0 As Double, _
                                  ByVal x1 As Double, ByVal y1 As Double, ByVal stepLen As Double, _
                                  ByVal maxSteps As Integer, ByVal totalSec As Double)
' Moves the shape from (x0, y0) to (x1, y1) given in meters through intermediate points.
' The number of sub-steps is proportional to the distance, so a full step and a partial step
' (arrival at a node) look equally fast. The sub-steps are timed by absolute deadlines, so the
' glide keeps the requested duration even on a coarse Windows timer. This removes the visual
' teleporting that appears when a whole simulation iteration is drawn as one position jump.
Dim k As Integer
Dim steps As Integer
Dim px As Double
Dim py As Double
Dim frame As Double
Dim moved As Double
Dim frame_time As Double
Dim anim_start As Double

    moved = Sqr((x1 - x0) ^ 2 + (y1 - y0) ^ 2)
    ' Nothing to animate when the position did not change (for example while inspecting)
    If moved < 0.0000000001 Then
        insp.CellsU("PinX").ResultIU = meters_to_inches(x1)
        insp.CellsU("PinY").ResultIU = meters_to_inches(y1)
        Exit Sub
    End If

    ' Split the movement into sub-steps: the further the shape goes, the more frames it gets
    steps = maxSteps
    If stepLen > 0 Then steps = Int(moved / stepLen * maxSteps + 0.5)
    If steps < 1 Then steps = 1
    If steps > maxSteps Then steps = maxSteps

    anim_start = NowSeconds()
    frame_time = totalSec / steps

    For k = 1 To steps
        frame = k / steps                      ' Portion of the movement covered by this sub-step
        px = x0 + (x1 - x0) * frame
        py = y0 + (y1 - y0) * frame
        insp.CellsU("PinX").ResultIU = meters_to_inches(px)
        insp.CellsU("PinY").ResultIU = meters_to_inches(py)
        DoEvents
        ' Wait until the show time of this sub-step, so the whole glide takes totalSec
        Do While NowSeconds() < anim_start + frame_time * k
            DoEvents
        Loop
    Next k
End Sub


Private Function NowSeconds() As Double
' Current system time in seconds, measured from the start of the day
Dim t As SYSTEMTIME

    GetSystemTime t
    NowSeconds = t.wHour * 3600 + t.wMinute * 60 + t.wSecond + t.wMilliseconds / 1000
End Function


Private Function NearestUnvisitedNode(ByVal G As c_Graph, ByVal visited As Collection, _
                                      ByVal x_m As Double, ByVal y_m As Double) As c_Node
' Returns the nearest node to the point (x_m, y_m) given in meters that is not inspected yet.
' Nodes that are already inspected are skipped, so no node is processed twice.
' Returns Nothing when every node of the graph is already inspected.
Dim node As c_Node
Dim dist As Double
Dim best As Double
Dim bestNode As c_Node

    best = 1E+30
    For Each node In G.nodes
        If Not IsKeyInCollection(visited, node.number) Then
            dist = Sqr((node.x_meters - x_m) ^ 2 + (node.y_meters - y_m) ^ 2)
            If dist < best Then
                best = dist
                Set bestNode = node
            End If
        End If
    Next node
    Set NearestUnvisitedNode = bestNode
End Function


Private Function PreloadDoorNodes(ByVal G As c_Graph, ByVal visited As Collection) As Integer
' Door nodes have zero area and are never inspected by the agent. They are marked as
' finished before the simulation loop starts, so the agent only walks through them as
' transit nodes and never stops there for inspection. Returns the number of door nodes
' that were marked.
Dim node As c_Node
Dim count As Integer

    For Each node In G.nodes
        If node.is_door Then
            AddUniqueCollectionItem visited, node, node.number
            count = count + 1
        End If
    Next node
    PreloadDoorNodes = count
End Function

